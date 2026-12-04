import asyncio
import logging
import os
from pathlib import Path
import threading

from dotenv import load_dotenv
from telegram import Update
from telegram.ext import ApplicationBuilder, CommandHandler, ContextTypes, MessageHandler, filters

from procesar_ticket import procesar_ticket

# 1. Rutas y configuración portable (funciona en local y en la nube)
CARPETA_PROYECTO = Path(__file__).resolve().parent
load_dotenv(CARPETA_PROYECTO / ".env")

ruta_temp_env = (os.getenv("CARPETA_TEMP") or "").strip()
CARPETA_TEMP = Path(ruta_temp_env) if ruta_temp_env else (CARPETA_PROYECTO / "tickets_temp")
CARPETA_TEMP.mkdir(parents=True, exist_ok=True)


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
    await update.message.reply_text(
        "¡Listo! Mándame la foto de un ticket o comprobante y lo registro en Contabilidad.xlsx."
    )


async def manejar_foto(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    if not update.message or not update.message.photo:
        return

    mensaje_espera = await update.message.reply_text("Procesando ticket, un momento...")

    # Tomamos la foto de mayor resolución
    foto = update.message.photo[-1]
    archivo_tg = await foto.get_file()
    ruta_temp = CARPETA_TEMP / f"{foto.file_unique_id}.jpg"
    await archivo_tg.download_to_drive(custom_path=str(ruta_temp))

    try:
        # Ejecutamos la función síncrona en un hilo separado para no bloquear el bot
        with LOCK_PROCESO:
            resultado = await asyncio.to_thread(procesar_ticket, ruta_temp)

        datos = resultado["datos"]
        fila = resultado["fila"]

        resumen = (
            f"✅ Ticket guardado en fila {fila}:\n"
            f"• Nombre: {datos.get('nombre')}\n"
            f"• Tipo: {datos.get('tipo')}\n"
            f"• Monto: {datos.get('monto')}\n"
            f"• Fecha: {datos.get('fecha')}\n"
            f"• Categoría: {datos.get('categoria')}\n"
            f"• Descripción: {datos.get('descripcion')}\n"
            f"• Método: {datos.get('metodo')}"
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


def main() -> None:
    telegram_token = obtener_telegram_token()
    app = ApplicationBuilder().token(telegram_token).build()
    app.add_handler(CommandHandler("start", start))
    app.add_handler(MessageHandler(filters.PHOTO, manejar_foto))

    print("Bot de Telegram corriendo. Envía una foto de ticket al bot...")
    app.run_polling()


if __name__ == "__main__":
    main()