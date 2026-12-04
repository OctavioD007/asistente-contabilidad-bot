import asyncio
import logging
import os
from pathlib import Path
import threading

from dotenv import load_dotenv
from telegram import Update
from telegram.ext import ApplicationBuilder, CommandHandler, ContextTypes, MessageHandler, filters

from procesar_ticket import (
    actualizar_ticket_por_texto,
    establecer_ruta_activa,
    obtener_ruta_activa,
    procesar_ticket,
    reemplazar_desde_plantilla,
)

# 1. Rutas y configuración portable (funciona en local y en la nube)
CARPETA_PROYECTO = Path(__file__).resolve().parent
load_dotenv(CARPETA_PROYECTO / ".env")

ruta_temp_env = (os.getenv("CARPETA_TEMP") or "").strip()
CARPETA_TEMP = Path(ruta_temp_env) if ruta_temp_env else (CARPETA_PROYECTO / "tickets_temp")
CARPETA_TEMP.mkdir(parents=True, exist_ok=True)

ADMIN_ID = 8958378726
# La ruta del Excel ya no es fija: se lee en cada uso con obtener_ruta_activa()
# (la puede cambiar el admin con /ruta sin reiniciar el worker).


def obtener_telegram_token() -> str:
    """Obtiene TELEGRAM_BOT_TOKEN desde el entorno o el archivo .env local."""
    token = (os.getenv("TELEGRAM_BOT_TOKEN") or "").strip()
    if not token:
        raise ValueError(
            "No se encontró TELEGRAM_BOT_TOKEN en el entorno ni en el archivo .env"
        )
    return token


logging.basicConfig(
    format="%(asctime)s - %(name)s - %(levelname)s - %(message)s",
    level=logging.INFO,
)

# Candado para que si llegan varias fotos a la vez, se procesen de una en una
LOCK_PROCESO = threading.Lock()


async def start(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    if not update.message:
        return
    await update.message.reply_text(
        "¡Listo! Mándame la foto de un ticket o comprobante y lo registro en Contabilidad.xlsx.\n"
        "Tip: puedes agregar texto en la foto (ej. 'prestamo', 'por pagar', 'pagado TCK-123' o 'caja no')."
    )


async def descargar_excel(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    """Envía el archivo Contabilidad.xlsx al usuario autorizado."""
    if not update.effective_user or update.effective_user.id != ADMIN_ID:
        return
    if not update.message:
        return

    ruta_objetivo = obtener_ruta_activa()
    if not ruta_objetivo.exists():
        respaldo_local = CARPETA_PROYECTO / "Contabilidad.xlsx"
        if respaldo_local.exists():
            ruta_objetivo = respaldo_local
        else:
            await update.message.reply_text(f"No encontré el archivo en {ruta_objetivo}.")
            return

    try:
        with open(ruta_objetivo, "rb") as f:
            await update.message.reply_document(document=f, filename="Contabilidad.xlsx")
    except Exception as e:
        logging.exception("Error al enviar Contabilidad.xlsx por Telegram")
        await update.message.reply_text(f"❌ Error al enviar el archivo:\n{e}")


async def manejar_foto(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    if not update.message or not update.message.photo:
        return

    mensaje_espera = await update.message.reply_text("Procesando ticket, un momento...")

    # Texto opcional escrito junto con la foto en Telegram
    nota_usuario = (update.message.caption or "").strip()

    # Tomamos la foto de mayor resolución
    foto = update.message.photo[-1]
    archivo_tg = await foto.get_file()
    ruta_temp = CARPETA_TEMP / f"{foto.file_unique_id}.jpg"
    await archivo_tg.download_to_drive(custom_path=str(ruta_temp))

    try:
        # Ejecutamos la función síncrona en un hilo separado para no bloquear el bot
        with LOCK_PROCESO:
            resultado = await asyncio.to_thread(
                procesar_ticket,
                ruta_temp,
                ruta_excel=obtener_ruta_activa(),
                nota_usuario=nota_usuario,
            )

        datos = resultado["datos"]
        fila = resultado["fila"]
        accion = resultado.get("accion", "guardado")

        resumen = (
            f"✅ Ticket {accion} en fila {fila}:\n"
            f"• Ticket ID: {datos.get('ticket')}\n"
            f"• Nombre: {datos.get('nombre')}\n"
            f"• Tipo: {datos.get('tipo')}\n"
            f"• Monto: {datos.get('monto')}\n"
            f"• Fecha: {datos.get('fecha')}\n"
            f"• Hora: {datos.get('hora')}\n"
            f"• Categoría: {datos.get('categoria')}\n"
            f"• Descripción: {datos.get('descripcion')}\n"
            f"• Método: {datos.get('metodo')}\n"
            f"• Estado: {datos.get('estado')}\n"
            f"• Ingresado en caja: {datos.get('ingresado_en_caja')}"
        )
        await mensaje_espera.edit_text(resumen)

    except Exception as e:
        logging.exception("Error al procesar ticket desde Telegram")
        await mensaje_espera.edit_text(f"❌ Hubo un error al procesar el ticket:\n{e}")

    finally:
        if ruta_temp.exists():
            try:
                ruta_temp.unlink()
            except OSError:
                pass


async def manejar_texto(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    """Actualiza Estado / Ingresado en caja de un ticket existente a partir de un texto."""
    if not update.message or not update.message.text:
        return

    try:
        with LOCK_PROCESO:
            r = await asyncio.to_thread(
                actualizar_ticket_por_texto, update.message.text, obtener_ruta_activa()
            )
    except Exception as e:
        logging.exception("Error al actualizar ticket por texto")
        await update.message.reply_text(f"❌ No pude actualizar el ticket:\n{e}")
        return

    est = r["estado"]
    if est == "actualizado":
        await update.message.reply_text(
            f"✅ Ticket {r['ticket']} actualizado en fila {r['fila']}:\n"
            f"• Estado: {r['estado_ticket']}\n"
            f"• Ingresado en caja: {r['ingresado_en_caja']}"
        )
    elif est == "no_encontrado":
        await update.message.reply_text(f"No encontré el ticket {r['ticket']} en Movimientos.")
    elif est == "sin_cambios":
        await update.message.reply_text(
            f"Encontré {r['ticket']} (fila {r['fila']}), pero no indicaste qué cambiar. "
            "Ej: 'pagado TCK-001', 'por pagar TCK-001', 'prestamo TCK-001' o 'caja si TCK-001'."
        )
    else:
        await update.message.reply_text(
            "Mándame una foto de ticket, o un texto con el Ticket ID y el cambio. "
            "Ej: 'pagado TCK-001' o 'TCK-001 caja no'."
        )


def _es_admin(update: Update) -> bool:
    return bool(update.effective_user and update.effective_user.id == ADMIN_ID and update.message)


async def cmd_ruta(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    """/ruta -> muestra la ruta activa. /ruta /data/otro.xlsx -> la cambia (solo admin)."""
    if not _es_admin(update):
        return
    if not context.args:
        await update.message.reply_text(
            f"Ruta activa: {obtener_ruta_activa()}\n"
            "Para cambiarla: /ruta /data/NuevoArchivo.xlsx (si no existe, se crea desde la plantilla)."
        )
        return
    try:
        with LOCK_PROCESO:
            anterior = obtener_ruta_activa()
            nueva = await asyncio.to_thread(establecer_ruta_activa, " ".join(context.args))
    except Exception as e:
        await update.message.reply_text(f"❌ No cambié la ruta:\n{e}")
        return
    await update.message.reply_text(f"✅ Ruta activa cambiada.\nAntes: {anterior}\nAhora: {nueva}")


async def cmd_reiniciar_excel(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    """/reiniciar_excel confirmar -> respalda y reemplaza el Excel activo por la plantilla base (solo admin)."""
    if not _es_admin(update):
        return
    ruta = obtener_ruta_activa()
    if not context.args or context.args[0].lower() != "confirmar":
        await update.message.reply_text(
            f"Esto reemplaza {ruta} por la plantilla base vacía, tras guardar un respaldo.\n"
            "Para continuar: /reiniciar_excel confirmar"
        )
        return
    try:
        with LOCK_PROCESO:
            ruta, respaldo = await asyncio.to_thread(reemplazar_desde_plantilla, ruta)
    except Exception as e:
        logging.exception("Error al reemplazar Excel desde plantilla")
        await update.message.reply_text(f"❌ No reemplacé el archivo:\n{e}")
        return
    await update.message.reply_text(
        f"✅ {ruta} reemplazado desde la plantilla.\n"
        f"Respaldo: {respaldo if respaldo else 'no había archivo previo'}"
    )


def main() -> None:
    telegram_token = obtener_telegram_token()
    app = ApplicationBuilder().token(telegram_token).build()
    app.add_handler(CommandHandler("start", start))
    app.add_handler(CommandHandler("excel", descargar_excel))
    app.add_handler(CommandHandler("ruta", cmd_ruta))
    app.add_handler(CommandHandler("reiniciar_excel", cmd_reiniciar_excel))
    app.add_handler(MessageHandler(filters.PHOTO, manejar_foto))
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, manejar_texto))

    print("Bot de Telegram corriendo. Envía una foto de ticket al bot...")
    app.run_polling()


if __name__ == "__main__":
    main()
