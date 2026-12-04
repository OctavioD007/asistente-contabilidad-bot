import json
import os
import shutil
import threading
from datetime import datetime
from pathlib import Path

from dotenv import load_dotenv
from google import genai
from google.genai import types
import openpyxl
from PIL import Image, ImageEnhance

# 1. Rutas y configuración portable (funciona en local y en la nube)
CARPETA_PROYECTO = Path(__file__).resolve().parent
ARCHIVO_BASE_EXCEL = CARPETA_PROYECTO / "Contabilidad.xlsx"
load_dotenv(CARPETA_PROYECTO / ".env")


def obtener_api_key(api_key: str | None = None) -> str:
    """Obtiene GEMINI_API_KEY desde parámetro o desde el entorno."""
    clave = (api_key or os.getenv("GEMINI_API_KEY") or "").strip()
    if not clave:
        raise ValueError(
            "No se encontró GEMINI_API_KEY en el entorno ni en el archivo .env"
        )
    return clave


def preparar_ruta_excel(ruta_excel: str | Path | None = None) -> Path:
    """Resuelve la ruta de Excel y copia la plantilla base si aún no existe."""
    if ruta_excel is not None:
        ruta_destino = Path(ruta_excel)
    else:
        ruta_env = (os.getenv("RUTA_CONTABILIDAD") or "").strip()
        # Cambia la extensión a .xlsm si tu archivo tiene macros
        ruta_destino = Path(ruta_env) if ruta_env else ARCHIVO_BASE_EXCEL

    ruta_destino.parent.mkdir(parents=True, exist_ok=True)

    # Si el volumen o carpeta destino aún no tiene el archivo, copia la base del repo
    if not ruta_destino.exists() and ruta_destino.resolve() != ARCHIVO_BASE_EXCEL.resolve():
        if ARCHIVO_BASE_EXCEL.exists():
            shutil.copy2(ARCHIVO_BASE_EXCEL, ruta_destino)

    return ruta_destino


def obtener_ruta_excel(ruta_excel: str | Path | None = None) -> Path:
    """Devuelve la ruta de Contabilidad.xlsx asegurando que exista si hay plantilla base."""
    return preparar_ruta_excel(ruta_excel)


CARPETA_PRUEBAS = Path(
    os.getenv("CARPETA_PRUEBAS") or (CARPETA_PROYECTO / "tickets_prueba")
)
RUTA_IMAGEN_PRUEBA = CARPETA_PRUEBAS / "ticket1.jpeg"

PROMPT_TICKET = """
Analiza este comprobante o ticket de un negocio pequeño y extrae los datos en JSON.
Se incluye la imagen completa y un acercamiento de la zona superior donde suele ir la fecha.
Reglas:
- Devuelve ÚNICAMENTE un objeto JSON válido (sin markdown ni texto extra).
- "tipo": debe ser "venta" o "gasto".
- "monto": número decimal (por ejemplo 250.50). Si no es claro, usa null.
- "fecha": formato "YYYY-MM-DD". En comprobantes locales suele escribirse como día/mes/año (DD/MM/YYYY); revisa con mucho cuidado los trazos manuscritos en el acercamiento y en la imagen completa (por ejemplo, distinguir bien entre 5, 9 y 6, o 4 y 9) antes de convertirla a YYYY-MM-DD. Si no es clara, usa null.
- "categoria": categoría corta y clara (ej. "Mostrador", "Insumos", "Servicios", "Transporte", "Otro").
- "descripcion": resumen breve de lo que indica el ticket.
- "nombre": nombre de la persona o cliente/proveedor que aparece en el ticket. Si no aparece o no es claro, usa null.
- "metodo": medio o forma de pago/operación indicada en el ticket (ej. "efectivo", "transferencia", "tarjeta", "deposito"). Si no se menciona o no es claro, usa null.
"""

# Evita escrituras simultáneas en Contabilidad.xlsx si llegan varios tickets seguidos
LOCK_EXCEL = threading.Lock()


def parsear_fecha_excel(fecha_valor):
    """Convierte una fecha en texto a objeto date de Python para Excel."""
    fecha_texto = (str(fecha_valor) if fecha_valor is not None else "").strip()
    if not fecha_texto:
        return None

    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y"):
        try:
            return datetime.strptime(fecha_texto, fmt).date()
        except ValueError:
            continue
    return None


def extraer_datos_ticket(
    ruta_imagen: str | Path,
    api_key: str | None = None,
) -> dict:
    """Recorta la zona de fecha, mejora contraste/nitidez y extrae los datos con Gemini."""
    ruta_img = Path(ruta_imagen)
    if not ruta_img.exists():
        raise FileNotFoundError(f"No se encontró la imagen en: {ruta_img}")

    clave_gemini = obtener_api_key(api_key)

    with Image.open(ruta_img) as img:
        imagen = img.convert("RGB")

    ancho, alto = imagen.size
    zona_fecha = imagen.crop((0, 0, ancho, int(alto * 0.35)))
    zona_fecha = ImageEnhance.Contrast(zona_fecha).enhance(1.8)
    zona_fecha = ImageEnhance.Sharpness(zona_fecha).enhance(2.0)

    client = genai.Client(api_key=clave_gemini)
    response = client.models.generate_content(
        model="gemini-3.5-flash-lite",
        contents=[imagen, zona_fecha, PROMPT_TICKET],
        config=types.GenerateContentConfig(
            response_mime_type="application/json",
            temperature=0.0,
        ),
    )

    return json.loads(response.text)


def guardar_en_excel(
    datos: dict,
    ruta_excel: str | Path | None = None,
    nombre_hoja: str = "Movimientos",
) -> int:
    """Agrega una fila en columnas B:H de Movimientos y expande la tabla si aplica."""
    fecha_excel = parsear_fecha_excel(datos.get("fecha"))

    with LOCK_EXCEL:
        ruta_xlsx = preparar_ruta_excel(ruta_excel)
        if not ruta_xlsx.exists():
            raise FileNotFoundError(f"No se encontró el archivo Excel en: {ruta_xlsx}")

        wb = openpyxl.load_workbook(ruta_xlsx)
        if nombre_hoja not in wb.sheetnames:
            raise KeyError(f"No se encontró la hoja '{nombre_hoja}' en el archivo.")

        ws = wb[nombre_hoja]

        # Busca la última fila con datos en las columnas B (2) a H (8)
        ultima_fila = 1
        for fila in range(2, ws.max_row + 1):
            if any(
                ws.cell(row=fila, column=col).value is not None
                for col in range(2, 9)
            ):
                ultima_fila = fila

        nueva_fila = ultima_fila + 1 if ultima_fila >= 2 else 2

        # Mapeo exacto: B=nombre, C=tipo, D=monto, E=fecha, F=categoria, G=descripcion, H=metodo
        ws.cell(row=nueva_fila, column=2, value=datos.get("nombre"))
        ws.cell(row=nueva_fila, column=3, value=datos.get("tipo"))
        ws.cell(row=nueva_fila, column=4, value=datos.get("monto"))

        celda_fecha = ws.cell(row=nueva_fila, column=5, value=fecha_excel)
        if fecha_excel is not None:
            celda_fecha.number_format = "DD/MM/YYYY"

        ws.cell(row=nueva_fila, column=6, value=datos.get("categoria"))
        ws.cell(row=nueva_fila, column=7, value=datos.get("descripcion"))
        ws.cell(row=nueva_fila, column=8, value=datos.get("metodo"))

        # Si hay una tabla de Excel en Movimientos, expandir su rango hasta nueva_fila
        for tabla in ws.tables.values():
            inicio, fin = tabla.ref.split(":")
            col_inicio = "".join(ch for ch in inicio if ch.isalpha())
            fila_inicio = int("".join(ch for ch in inicio if ch.isdigit()))
            col_fin = "".join(ch for ch in fin if ch.isalpha())
            fila_fin = int("".join(ch for ch in fin if ch.isdigit()))
            if nueva_fila > fila_fin:
                tabla.ref = f"{col_inicio}{fila_inicio}:{col_fin}{nueva_fila}"

        wb.save(ruta_xlsx)
        return nueva_fila


def procesar_ticket(
    ruta_imagen: str | Path,
    ruta_excel: str | Path | None = None,
    api_key: str | None = None,
) -> dict:
    """Flujo completo para un ticket: extrae datos y los guarda en Contabilidad.xlsx."""
    datos = extraer_datos_ticket(ruta_imagen, api_key=api_key)
    fila_guardada = guardar_en_excel(datos, ruta_excel=ruta_excel)
    return {"fila": fila_guardada, "datos": datos}


if __name__ == "__main__":
    ruta_excel_actual = obtener_ruta_excel()
    if not ruta_excel_actual.exists():
        raise FileNotFoundError(
            f"No se encontró el archivo Excel en: {ruta_excel_actual}"
        )
    if not RUTA_IMAGEN_PRUEBA.exists():
        raise FileNotFoundError(
            f"No se encontró la imagen en: {RUTA_IMAGEN_PRUEBA}"
        )

    resultado = procesar_ticket(RUTA_IMAGEN_PRUEBA, ruta_excel=ruta_excel_actual)
