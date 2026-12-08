import json
import os
import re
import shutil
import threading
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

from dotenv import load_dotenv
from google import genai
from google.genai import types
import openpyxl
from openpyxl.utils import column_index_from_string
from openpyxl.worksheet.table import TableColumn
from PIL import Image, ImageEnhance

ZONA_HORARIA = ZoneInfo("America/Mexico_City")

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


RUTA_EXCEL_DEFECTO = Path("/data/Contabilidad.xlsx")
ARCHIVO_CONFIG = Path(os.getenv("CONFIG_BOT") or "/data/config_bot.json")
LOCK_CONFIG = threading.Lock()


def _ruta_excel_inicial() -> Path:
    ruta_env = (os.getenv("RUTA_CONTABILIDAD") or "").strip()
    return Path(ruta_env) if ruta_env else RUTA_EXCEL_DEFECTO


def obtener_ruta_activa() -> Path:
    """Ruta activa del Excel: la guardada por el admin en config_bot.json o, si no hay, la de entorno/defecto."""
    with LOCK_CONFIG:
        try:
            datos = json.loads(ARCHIVO_CONFIG.read_text(encoding="utf-8"))
            ruta = (datos.get("ruta_excel") or "").strip()
            if ruta:
                return Path(ruta)
        except (OSError, ValueError, AttributeError):
            pass
    return _ruta_excel_inicial()


def establecer_ruta_activa(nueva_ruta: str | Path) -> Path:
    """Cambia la ruta activa (persistente). Si el archivo no existe, lo crea desde la plantilla base."""
    ruta = Path(str(nueva_ruta).strip())
    if not ruta.is_absolute():
        raise ValueError("La ruta debe ser absoluta (ej. /data/Contabilidad.xlsx).")
    if ruta.suffix.lower() != ".xlsx":
        raise ValueError("La ruta debe terminar en .xlsx")
    if ruta.exists() and ruta.is_dir():
        raise ValueError("La ruta apunta a una carpeta, no a un archivo.")
    if not ARCHIVO_BASE_EXCEL.exists():
        raise FileNotFoundError("No se encontró la plantilla base Contabilidad.xlsx en el repo.")

    with LOCK_EXCEL:
        ruta.parent.mkdir(parents=True, exist_ok=True)
        if not ruta.exists():
            shutil.copy2(ARCHIVO_BASE_EXCEL, ruta)
        else:
            wb = openpyxl.load_workbook(ruta, read_only=True)
            try:
                if "Movimientos" not in wb.sheetnames:
                    raise KeyError(f"El archivo {ruta} no tiene la hoja 'Movimientos'.")
            finally:
                wb.close()

    with LOCK_CONFIG:
        ARCHIVO_CONFIG.parent.mkdir(parents=True, exist_ok=True)
        tmp = ARCHIVO_CONFIG.with_suffix(".tmp")
        tmp.write_text(json.dumps({"ruta_excel": str(ruta)}), encoding="utf-8")
        os.replace(tmp, ARCHIVO_CONFIG)
    return ruta


def reemplazar_desde_plantilla(ruta_excel: str | Path | None = None) -> tuple[Path, Path | None]:
    """Respalda el Excel activo y lo reemplaza por la plantilla base. Devuelve (ruta, ruta_respaldo)."""
    ruta = Path(ruta_excel) if ruta_excel is not None else obtener_ruta_activa()
    if not ARCHIVO_BASE_EXCEL.exists():
        raise FileNotFoundError("No se encontró la plantilla base Contabilidad.xlsx en el repo.")

    with LOCK_EXCEL:
        ruta.parent.mkdir(parents=True, exist_ok=True)
        respaldo = None
        if ruta.exists():
            marca = datetime.now(ZONA_HORARIA).strftime("%Y%m%d_%H%M%S")
            respaldo = ruta.with_name(f"{ruta.stem}_respaldo_{marca}{ruta.suffix}")
            shutil.copy2(ruta, respaldo)
        tmp = ruta.with_name(ruta.name + ".tmp")
        shutil.copy2(ARCHIVO_BASE_EXCEL, tmp)
        os.replace(tmp, ruta)
    return ruta, respaldo


def preparar_ruta_excel(ruta_excel: str | Path | None = None) -> Path:
    """Resuelve la ruta de Excel y copia la plantilla base si aún no existe."""
    if ruta_excel is not None:
        ruta_destino = Path(ruta_excel)
    else:
        ruta_env = (os.getenv("RUTA_CONTABILIDAD") or "").strip()
        ruta_destino = Path(ruta_env) if ruta_env else ARCHIVO_BASE_EXCEL

    ruta_destino.parent.mkdir(parents=True, exist_ok=True)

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
- "estado": debe ser uno de estos valores exactos: "Pagado", "Por pagar" o "Préstamo". Si el comprobante menciona préstamo, prestado o fiado como préstamo, usa "Préstamo"; si indica que queda pendiente/por cobrar/por pagar, usa "Por pagar"; si ya está pagado o cubierto, usa "Pagado".
- "ingresado_en_caja": debe ser "Sí" o "No". Si es un pago ya cubierto ("Pagado") y se entiende que ya entró o está en caja, usa "Sí"; si es "Préstamo", "Por pagar" o aún no ingresa a caja, usa "No".
- "ticket": folio, número de ticket, ID o referencia visible en el comprobante. Si no tiene ID visible, usa null.
- "litros": cantidad de litros (número decimal, por ejemplo 120.5) si el comprobante indica litros de combustible u otro líquido. Si no hay cantidad de litros o no aplica, usa null.

Lectura cuidadosa de dígitos (aplica a montos, fechas y folios/IDs):
- Ten especial cuidado al distinguir entre 4, 5 y 9. Fíjate en estos rasgos:
  * 9: tiene un lazo o cierre superior (el círculo arriba se cierra) y un palo que baja a la derecha.
  * 5: tiene un trazo horizontal superior y luego una panza abierta abajo; no hay lazo cerrado arriba.
  * 4: tiene un vértice o ángulo abierto arriba (a veces con el trazo superior sin cerrar) y un trazo horizontal que cruza la vertical; no forma un lazo redondo.
- Revisa cada uno de esos dígitos en la imagen completa y en el acercamiento antes de decidir.
- Si un dígito es dudoso, no adivines a la ligera: evalúalo con el contexto de la foto. Por ejemplo, el formato de la fecha (día entre 01 y 31, mes entre 01 y 12, año plausible y cercano al actual), que el monto sea consistente con el total, los precios o importes que aparecen en el ticket, y que el folio siga el patrón o la longitud de otros números del mismo comprobante.
- Elige la lectura más coherente con ese contexto; si aun así no se puede determinar con razonable certeza, usa null en ese campo en lugar de inventar el dato.
"""

LOCK_EXCEL = threading.Lock()

COL_LITROS = 13  # Columna M
LITROS_NO_APLICA = "No aplica"


def normalizar_litros(litros_raw, nota_usuario: str = ""):
    """Devuelve un número (litros) o 'No aplica'. Usa la nota/caption si el dato no vino."""
    def _a_numero(v):
        if v is None or isinstance(v, bool):
            return None
        if isinstance(v, (int, float)):
            return float(v) if v > 0 else None
        m = re.search(r"\d+(?:[.,]\d+)?", str(v))
        if not m:
            return None
        n = float(m.group(0).replace(",", "."))
        return n if n > 0 else None

    n = _a_numero(litros_raw)
    if n is None and nota_usuario:
        m = re.search(r"(\d+(?:[.,]\d+)?)\s*(?:litros?|lts?|l)\b", nota_usuario, re.IGNORECASE)
        if m:
            n = _a_numero(m.group(1))
    if n is None:
        return LITROS_NO_APLICA
    return int(n) if n == int(n) else n


def _asegurar_columna_litros(ws) -> None:
    """Pone el encabezado 'Litros' en M2 y amplía las tablas hasta la columna M si terminan en L."""
    if ws.cell(row=2, column=COL_LITROS).value in (None, ""):
        ws.cell(row=2, column=COL_LITROS, value="Litros")
    for tabla in ws.tables.values():
        inicio, fin = tabla.ref.split(":")
        col_fin = "".join(ch for ch in fin if ch.isalpha())
        if column_index_from_string(col_fin) == COL_LITROS - 1:
            fila_fin = int("".join(ch for ch in fin if ch.isdigit()))
            tabla.ref = f"{inicio}:M{fila_fin}"
            if tabla.autoFilter is not None:
                tabla.autoFilter.ref = tabla.ref
            if len(tabla.tableColumns) < COL_LITROS - column_index_from_string(
                "".join(ch for ch in inicio if ch.isalpha())
            ) + 1:
                tabla.tableColumns.append(
                    TableColumn(id=max(c.id for c in tabla.tableColumns) + 1, name="Litros")
                )


def parsear_fecha_excel(fecha_valor, ahora: datetime):
    """Convierte una fecha en texto a objeto date de Python para Excel."""
    fecha_texto = (str(fecha_valor) if fecha_valor is not None else "").strip()
    if not fecha_texto or fecha_texto.lower() == "null":
        return ahora.date()

    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y"):
        try:
            return datetime.strptime(fecha_texto, fmt).date()
        except ValueError:
            continue
    return ahora.date()


def normalizar_estado(estado_raw, tipo_raw, descripcion_raw, nota_usuario: str = "") -> str:
    """Normaliza el estado a: 'Pagado', 'Por pagar' o 'Préstamo'."""
    nota = (nota_usuario or "").lower()
    if "prestamo" in nota or "préstamo" in nota:
        return "Préstamo"
    if any(p in nota for p in ("por pagar", "por cobrar", "pendiente", "debe")):
        return "Por pagar"
    if "pagado" in nota:
        return "Pagado"

    texto = f"{estado_raw or ''} {tipo_raw or ''} {descripcion_raw or ''}".lower()
    if "prestamo" in texto or "préstamo" in texto:
        return "Préstamo"
    if any(p in texto for p in ("por pagar", "por cobrar", "pendiente", "abono pendiente", "debe")):
        return "Por pagar"
    return "Pagado"


def normalizar_ingresado_en_caja(caja_raw, estado: str, tipo_raw, nota_usuario: str = "") -> str:
    """Determina 'Sí' o 'No' para Ingresado en caja."""
    nota = (nota_usuario or "").lower()
    if any(k in nota for k in ("caja no", "no en caja", "sin caja")):
        return "No"
    if any(k in nota for k in ("caja si", "caja sí", "en caja", "ya en caja")):
        return "Sí" if estado == "Pagado" else "No"

    texto_caja = (str(caja_raw) if caja_raw is not None else "").strip().lower()
    if texto_caja in ("si", "sí", "true", "1", "yes"):
        return "Sí" if estado == "Pagado" else "No"
    if texto_caja in ("no", "false", "0"):
        return "No"

    tipo = (str(tipo_raw) if tipo_raw is not None else "").strip().lower()
    if estado == "Pagado" and tipo in ("venta", "ingreso", "cobro", ""):
        return "Sí"
    return "No"


def extraer_id_de_nota(nota_usuario: str) -> str | None:
    """Busca un ID tipo TCK-... o código alfanumérico en la nota del usuario."""
    if not nota_usuario:
        return None
    match_tck = re.search(r"\bTCK-[A-Z0-9_-]+\b", nota_usuario.upper())
    if match_tck:
        return match_tck.group(0)
    match_id = re.search(r"\bID[:\s#-]*([A-Z0-9_-]{3,})\b", nota_usuario.upper())
    if match_id:
        return match_id.group(1)
    return None


def normalizar_ticket_id(ticket_raw, ahora: datetime, nota_usuario: str = "") -> str:
    """Limpia el ID del ticket, toma el de la nota si aplica o genera uno único."""
    limpio = re.sub(r"\s+", "", (str(ticket_raw) if ticket_raw is not None else "").strip())
    if limpio and limpio.lower() != "null":
        return limpio.upper()

    id_nota = extraer_id_de_nota(nota_usuario)
    if id_nota:
        return id_nota

    sufijo = f"{ahora.microsecond:06d}"[-4:]
    return f"TCK-{ahora.strftime('%Y%m%d%H%M%S')}-{sufijo}"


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
    nota_usuario: str = "",
) -> tuple[int, str, dict]:
    """
    Inserta o actualiza una fila en Movimientos (columnas B=2 a M=13):
    B: Empleado | C: Tipo | D: Monto | E: Fecha | F: Hora | G: Categoria |
    H: Descripcion | I: Metodo | J: Estado | K: Ingresado en caja | L: Ticket | M: Litros (número o 'No aplica')
    """
    ahora = datetime.now(ZONA_HORARIA)
    fecha_excel = parsear_fecha_excel(datos.get("fecha"), ahora)
    hora_local = ahora.strftime("%H:%M:%S")
    estado = normalizar_estado(
        datos.get("estado"), datos.get("tipo"), datos.get("descripcion"), nota_usuario
    )
    en_caja = normalizar_ingresado_en_caja(
        datos.get("ingresado_en_caja"), estado, datos.get("tipo"), nota_usuario
    )
    ticket_id = normalizar_ticket_id(datos.get("ticket"), ahora, nota_usuario)
    litros = normalizar_litros(datos.get("litros"), nota_usuario)

    datos_enriquecidos = dict(datos)
    datos_enriquecidos["fecha"] = fecha_excel.strftime("%Y-%m-%d")
    datos_enriquecidos["hora"] = hora_local
    datos_enriquecidos["estado"] = estado
    datos_enriquecidos["ingresado_en_caja"] = en_caja
    datos_enriquecidos["ticket"] = ticket_id
    datos_enriquecidos["litros"] = litros

    with LOCK_EXCEL:
        ruta_xlsx = preparar_ruta_excel(ruta_excel)
        if not ruta_xlsx.exists():
            raise FileNotFoundError(f"No se encontró el archivo Excel en: {ruta_xlsx}")

        wb = openpyxl.load_workbook(ruta_xlsx)
        if nombre_hoja not in wb.sheetnames:
            raise KeyError(f"No se encontró la hoja '{nombre_hoja}' en el archivo.")

        ws = wb[nombre_hoja]
        _asegurar_columna_litros(ws)

        fila_existente = None
        ultima_fila = 1
        for fila in range(2, ws.max_row + 1):
            if any(
                ws.cell(row=fila, column=col).value is not None
                for col in range(2, COL_LITROS + 1)
            ):
                ultima_fila = fila
                valor_ticket = ws.cell(row=fila, column=12).value
                if (
                    fila >= 3
                    and valor_ticket is not None
                    and str(valor_ticket).strip().upper() == ticket_id.upper()
                ):
                    fila_existente = fila

        if fila_existente is not None:
            fila_objetivo = fila_existente
            accion = "actualizado"
        else:
            fila_objetivo = ultima_fila + 1 if ultima_fila >= 2 else 2
            accion = "guardado"

        if datos.get("nombre") is not None or fila_existente is None:
            ws.cell(row=fila_objetivo, column=2, value=datos.get("nombre"))
        if datos.get("tipo") is not None or fila_existente is None:
            ws.cell(row=fila_objetivo, column=3, value=datos.get("tipo"))
        if datos.get("monto") is not None or fila_existente is None:
            ws.cell(row=fila_objetivo, column=4, value=datos.get("monto"))

        celda_fecha = ws.cell(row=fila_objetivo, column=5, value=fecha_excel)
        if fecha_excel is not None:
            celda_fecha.number_format = "DD/MM/YYYY"

        ws.cell(row=fila_objetivo, column=6, value=hora_local)

        if datos.get("categoria") is not None or fila_existente is None:
            ws.cell(row=fila_objetivo, column=7, value=datos.get("categoria"))
        if datos.get("descripcion") is not None or fila_existente is None:
            ws.cell(row=fila_objetivo, column=8, value=datos.get("descripcion"))
        if datos.get("metodo") is not None or fila_existente is None:
            ws.cell(row=fila_objetivo, column=9, value=datos.get("metodo"))

        ws.cell(row=fila_objetivo, column=10, value=estado)
        ws.cell(row=fila_objetivo, column=11, value=en_caja)
        ws.cell(row=fila_objetivo, column=12, value=ticket_id)
        if litros != LITROS_NO_APLICA or fila_existente is None:
            ws.cell(row=fila_objetivo, column=COL_LITROS, value=litros)

        for tabla in ws.tables.values():
            inicio, fin = tabla.ref.split(":")
            col_inicio = "".join(ch for ch in inicio if ch.isalpha())
            fila_inicio = int("".join(ch for ch in inicio if ch.isdigit()))
            col_fin = "".join(ch for ch in fin if ch.isalpha())
            fila_fin = int("".join(ch for ch in fin if ch.isdigit()))
            if fila_inicio <= fila_objetivo > fila_fin:
                tabla.ref = f"{col_inicio}{fila_inicio}:{col_fin}{fila_objetivo}"

        wb.save(ruta_xlsx)
        return fila_objetivo, accion, datos_enriquecidos


def interpretar_cambios_texto(texto: str) -> tuple[str | None, str | None]:
    """Devuelve (estado, caja) pedidos en el texto; None si no se mencionan."""
    t = (texto or "").lower()
    estado = None
    if "prestamo" in t or "préstamo" in t:
        estado = "Préstamo"
    elif any(p in t for p in ("por pagar", "por cobrar", "pendiente")):
        estado = "Por pagar"
    elif "pagado" in t:
        estado = "Pagado"

    caja = None
    if any(k in t for k in ("caja no", "no en caja", "sin caja")):
        caja = "No"
    elif any(k in t for k in ("caja si", "caja sí", "en caja", "ya en caja")):
        caja = "Sí"
    return estado, caja


def actualizar_ticket_por_texto(
    texto: str,
    ruta_excel: str | Path | None = None,
    nombre_hoja: str = "Movimientos",
) -> dict:
    """
    Busca el Ticket ID del texto en la columna L y actualiza Estado (J) y/o
    Ingresado en caja (K) de esa fila, sin crear filas nuevas.
    Devuelve {"estado": "actualizado"|"sin_id"|"no_encontrado"|"sin_cambios", ...}.
    """
    estado_nuevo, caja_nueva = interpretar_cambios_texto(texto)
    ticket_id = extraer_id_de_nota(texto)

    with LOCK_EXCEL:
        ruta_xlsx = preparar_ruta_excel(ruta_excel)
        if not ruta_xlsx.exists():
            raise FileNotFoundError(f"No se encontró el archivo Excel en: {ruta_xlsx}")

        wb = openpyxl.load_workbook(ruta_xlsx)
        if nombre_hoja not in wb.sheetnames:
            raise KeyError(f"No se encontró la hoja '{nombre_hoja}' en el archivo.")
        ws = wb[nombre_hoja]

        filas = {}
        for fila in range(3, ws.max_row + 1):  # fila 2 = encabezados
            v = ws.cell(row=fila, column=12).value
            if v is not None and str(v).strip():
                filas[str(v).strip().upper()] = fila

        if ticket_id is None:
            # Último recurso: algún token del texto coincide con un ID existente
            for token in re.findall(r"[A-Za-z0-9_-]+", texto or ""):
                if token.upper() in filas:
                    ticket_id = token.upper()
                    break
        if ticket_id is None:
            return {"estado": "sin_id"}

        fila = filas.get(ticket_id.upper())
        if fila is None:
            return {"estado": "no_encontrado", "ticket": ticket_id}
        if estado_nuevo is None and caja_nueva is None:
            return {"estado": "sin_cambios", "ticket": ticket_id, "fila": fila}

        estado_final = estado_nuevo or ws.cell(row=fila, column=10).value
        if estado_nuevo is not None:
            ws.cell(row=fila, column=10, value=estado_nuevo)
            if estado_nuevo != "Pagado" and caja_nueva is None:
                caja_nueva = "No"
        if caja_nueva is not None:
            if caja_nueva == "Sí" and estado_final != "Pagado":
                caja_nueva = "No"
            ws.cell(row=fila, column=11, value=caja_nueva)

        wb.save(ruta_xlsx)
        return {
            "estado": "actualizado",
            "ticket": ticket_id,
            "fila": fila,
            "estado_ticket": ws.cell(row=fila, column=10).value,
            "ingresado_en_caja": ws.cell(row=fila, column=11).value,
        }


def _buscar_fila_ticket(ws, ticket_id: str) -> int | None:
    objetivo = (ticket_id or "").strip().upper()
    if not objetivo:
        return None
    for fila in range(3, ws.max_row + 1):  # fila 2 = encabezados
        v = ws.cell(row=fila, column=12).value
        if v is not None and str(v).strip().upper() == objetivo:
            return fila
    return None


def _datos_fila(ws, fila: int) -> dict:
    fecha = ws.cell(row=fila, column=5).value
    if hasattr(fecha, "strftime"):
        fecha = fecha.strftime("%Y-%m-%d")
    return {
        "fila": fila,
        "ticket": ws.cell(row=fila, column=12).value,
        "fecha": fecha,
        "tipo": ws.cell(row=fila, column=3).value,
        "monto": ws.cell(row=fila, column=4).value,
        "descripcion": ws.cell(row=fila, column=8).value,
        "litros": ws.cell(row=fila, column=COL_LITROS).value,
    }


def buscar_ticket(
    ticket_id: str,
    ruta_excel: str | Path | None = None,
    nombre_hoja: str = "Movimientos",
) -> dict | None:
    """Busca el Ticket ID en la columna L y devuelve sus datos, o None si no existe."""
    with LOCK_EXCEL:
        ruta_xlsx = preparar_ruta_excel(ruta_excel)
        if not ruta_xlsx.exists():
            raise FileNotFoundError(f"No se encontró el archivo Excel en: {ruta_xlsx}")
        wb = openpyxl.load_workbook(ruta_xlsx, read_only=True)
        try:
            if nombre_hoja not in wb.sheetnames:
                raise KeyError(f"No se encontró la hoja '{nombre_hoja}' en el archivo.")
            ws = wb[nombre_hoja]
            objetivo = (ticket_id or "").strip().upper()
            if not objetivo:
                return None
            for fila, row in enumerate(ws.iter_rows(min_row=3, min_col=2, max_col=12), start=3):
                v = row[10].value
                if v is not None and str(v).strip().upper() == objetivo:
                    fecha = row[3].value
                    if hasattr(fecha, "strftime"):
                        fecha = fecha.strftime("%Y-%m-%d")
                    return {
                        "fila": fila,
                        "ticket": v,
                        "fecha": fecha,
                        "tipo": row[1].value,
                        "monto": row[2].value,
                        "descripcion": row[6].value,
                    }
            return None
        finally:
            wb.close()


def eliminar_ticket(
    ticket_id: str,
    ruta_excel: str | Path | None = None,
    nombre_hoja: str = "Movimientos",
) -> dict | None:
    """
    Elimina la fila del Ticket ID (columna L) de Movimientos, sin tocar encabezados,
    ajusta el rango de las tablas de Excel y guarda. Devuelve los datos borrados o None si no existe.
    """
    with LOCK_EXCEL:
        ruta_xlsx = preparar_ruta_excel(ruta_excel)
        if not ruta_xlsx.exists():
            raise FileNotFoundError(f"No se encontró el archivo Excel en: {ruta_xlsx}")
        wb = openpyxl.load_workbook(ruta_xlsx)
        if nombre_hoja not in wb.sheetnames:
            raise KeyError(f"No se encontró la hoja '{nombre_hoja}' en el archivo.")
        ws = wb[nombre_hoja]
        _asegurar_columna_litros(ws)

        fila = _buscar_fila_ticket(ws, ticket_id)
        if fila is None:
            return None
        borrado = _datos_fila(ws, fila)

        ws.delete_rows(fila, 1)

        for tabla in ws.tables.values():
            inicio, fin = tabla.ref.split(":")
            col_inicio = "".join(ch for ch in inicio if ch.isalpha())
            fila_inicio = int("".join(ch for ch in inicio if ch.isdigit()))
            col_fin = "".join(ch for ch in fin if ch.isalpha())
            fila_fin = int("".join(ch for ch in fin if ch.isdigit()))
            if fila_inicio < fila <= fila_fin:
                # La tabla necesita al menos una fila de datos además del encabezado
                nuevo_fin = max(fila_fin - 1, fila_inicio + 1)
                tabla.ref = f"{col_inicio}{fila_inicio}:{col_fin}{nuevo_fin}"
                if tabla.autoFilter is not None:
                    tabla.autoFilter.ref = tabla.ref

        wb.save(ruta_xlsx)
        return borrado


def procesar_ticket(
    ruta_imagen: str | Path,
    ruta_excel: str | Path | None = None,
    api_key: str | None = None,
    nota_usuario: str = "",
) -> dict:
    """Flujo completo para un ticket: extrae datos y los guarda/actualiza en Contabilidad.xlsx."""
    datos_extraidos = extraer_datos_ticket(ruta_imagen, api_key=api_key)
    fila_guardada, accion, datos_finales = guardar_en_excel(
        datos_extraidos,
        ruta_excel=ruta_excel,
        nota_usuario=nota_usuario,
    )
    return {
        "fila": fila_guardada,
        "accion": accion,
        "datos": datos_finales,
    }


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
