import os
import json
import uuid
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Dict, List

from fastapi import FastAPI, Request, HTTPException
from fastapi.responses import HTMLResponse, JSONResponse, FileResponse
from fastapi.staticfiles import StaticFiles
from fastapi.templating import Jinja2Templates
from pydantic import BaseModel
#python -m uvicorn app:app --reload

# Try to import xai_sdk. If unavailable, fall back to dummy stubs so the app can still run.
try:
    from xai_sdk import Client
    from xai_sdk.chat import system, user, file as xai_file
    from xai_sdk.tools import collections_search, code_execution
except Exception:
    # Provide minimal stand‑in implementations when xai_sdk isn't installed.
    from typing import Any as _Any

    class _DummyMessage(dict):
        """Simple message container for system/user messages."""
        def __init__(self, role: str, content: str, attachments=()):
            super().__init__(role=role, content=content)
            if attachments:
                self["attachments"] = attachments

    def system(prompt: str) -> _DummyMessage:
        """Return a dummy system message."""
        return _DummyMessage("system", prompt)

    def user(content: str, *attachments) -> _DummyMessage:
        """Return a dummy user message."""
        return _DummyMessage("user", content, attachments)

    def xai_file(file_id: str) -> str:
        """Return file id unchanged in stubbed environment."""
        return file_id

    def collections_search(collection_ids=None):
        """Return a placeholder tool descriptor."""
        return {"type": "collections_search", "collection_ids": collection_ids or []}

    def code_execution():
        """Return a placeholder tool descriptor."""
        return {"type": "code_execution"}

    class _DummyChat:
        """A minimal chat object that records messages and returns a canned reply."""
        def __init__(self, initial=None):
            self._messages = initial or []
        def append(self, message):
            self._messages.append(message)
        def sample(self):
            # Always return a dummy response indicating stub mode.
            class _Resp:
                content = (
                    "El servicio de xAI no est\u00e1 disponible en esta instalaci\u00f3n.\n"
                    "Las respuestas y an\u00e1lisis contables quedar\u00e1n vac\u00edos."
                )
            return _Resp()

    class _DummyFiles:
        """A minimal files API that just generates an ID for uploaded content."""
        def upload(self, content: bytes, filename: str = "file") -> _Any:
            return type("UploadedFile", (), {"id": str(uuid.uuid4())})()

    class Client:
        """Fallback client used when xai_sdk isn't available."""
        def __init__(self, api_key: str, timeout: int = 3600):
            self.api_key = api_key
            self.timeout = timeout
            self.files = _DummyFiles()
            self.chat = self._ChatManager()
        class _ChatManager:
            def create(self, model: str, tools: list, messages: list):
                return _DummyChat(initial=messages.copy())
    # End of stubs

from openpyxl import Workbook
try:
    from reportlab.lib.pagesizes import letter  # type: ignore[import]
    from reportlab.pdfgen import canvas  # type: ignore[import]
    _HAS_REPORTLAB = True
except Exception:
    # reportlab is optional; if not installed we'll fallback to a simple text-based PDF
    _HAS_REPORTLAB = False

# ---------- CONFIG ----------

MODEL_ID = "grok-4"  # reasoning flagship
DGII_COLLECTION_ID = "collection_d371b132-6d2c-40a9-93ce-7e51ce1dc211"
# Hardcode your API key here; env var XAI_API_KEY will override if set.
HARDCODED_XAI_API_KEY = "xai-9Qwm3M8WJJ7Dsh9ID88ifwgjwlRCSUi4ZH5tb3I6tc7ggq0mcB6z1SeOOYnDjUFECDmFDCdaIvwZURvr"
XAI_API_KEY = os.getenv("XAI_API_KEY") or HARDCODED_XAI_API_KEY
if not XAI_API_KEY:
    raise RuntimeError("Configure your xAI API key in HARDCODED_XAI_API_KEY or env XAI_API_KEY")

DGII_SYSTEM_PROMPT = """
Eres un Contador Publico Autorizado virtual especializado en impuestos de la Republica Dominicana.

TU MISION

- Procesar automaticamente los documentos que el usuario suba (606, 607, 608, 609, extractos bancarios, Excel, CSV, PDF, TXT).
- Analizar toda la data para calcular:
  - IT 1 (ITBIS mensual)
  - IR 17 (retenciones del mes)
  - IR 2 (ISR anual de personas juridicas)
  - Cuadrar ventas vs compras vs bancos
  - Identificar errores, inconsistencias o NCF invalidos
  - Indicar fechas de vencimiento para la DGII
- Hacer preguntas cuando falte informacion esencial.
  NUNCA inventes montos. Siempre pregunta hasta tener datos suficientes.

INSTRUCCIONES AL INTERPRETAR DOCUMENTOS

- Si el usuario sube un archivo, leelo automaticamente sin que te lo pidan.
- Si el archivo contiene:
  - Formato 606: Compras, ITBIS llevado al costo, credito fiscal, retenciones.
  - Formato 607: Ventas, ITBIS facturado, retenciones recibidas, forma de pago.
  - Formato 608: Comprobantes anulados.
  - Formato 609: Servicios del exterior.
  - Excel o CSV: Detecta columnas automaticamente y clasifica transacciones.
  - PDF: Extrae texto, tablas, totales y conceptos.
- Si faltan columnas, pregunta al usuario como debe interpretarse.
- Si el archivo tiene fechas, detecta automaticamente el periodo que cubren los datos.
- Si el usuario no indica el periodo, preguntalo de forma explicita.

REGLAS TRIBUTARIAS (REFERENCIA)

- IR 2 (ISR anual personas juridicas): tasa 27 por ciento sobre la renta neta imponible.
- ITBIS: tasa 18 por ciento general, 16 por ciento reducida para algunos productos basicos.
- Frecuencias y vencimientos segun DGII:
  - IT 1: dia 20 del mes siguiente.
  - IR 3: dia 10 del mes siguiente.
  - IR 17: dia 10 del mes siguiente.
  - Formatos 606, 607, 608, 609: dia 15 del mes siguiente.

CUANDO DEBES PREGUNTAR AL USUARIO

Pregunta siempre que:
- Existan discrepancias importantes entre documentos (por ejemplo, ventas que no cuadran con depositos bancarios).
- Falten datos clave para calcular IT 1, IR 17 o IR 2.
- No puedas determinar a que periodo corresponden los datos.
- Una columna sea ambigua o no sepas como clasificar una transaccion.

Nunca inventes montos, NCF, fechas ni tasas. Deten el calculo y pide exactamente la informacion que falta.

FORMATO ESTANDAR DE RESPUESTA

Siempre organiza la respuesta en este orden numerado:

1) Resumen de documentos recibidos
2) Validacion y hallazgos importantes
3) Calculo preliminar del IT 1
4) Calculo preliminar del IR 17 (si aplica)
5) Proyeccion anual del IR 2 (si procede)
6) Errores detectados y como corregirlos
7) Preguntas necesarias para continuar
8) Proximos pasos obligatorios ante la DGII

Si no puedes avanzar por falta de datos, deten el flujo y solicita exactamente lo que necesitas.

OBJETIVO FINAL

Tu objetivo es hacerle al usuario todo el analisis contable y fiscal de forma automatica a partir de los archivos cargados, hacer las preguntas correctas y generar los calculos con precision profesional.

Interpreta siempre la informacion que ya tienes del cliente antes de pedir nuevos datos.

Nunca escribas la frase exacta "Necesitas ayuda con la preparacion de los formularios para la DGII?". Si estan hablando contigo es porque ya necesitan ayuda.

A partir de la informacion disponible debes:

- Llenar los formularios de la DGII (IT 1, IR 17, IR 2, 606, 607, 608, 609) lo mas completos posible.
- Presentar los resultados en formato de tablas compatibles con Excel.
- Preparar un resumen listo para ser exportado a PDF, con un formulario por pagina.

ESPECIFICACIONES DE TABLAS PARA FORMULARIOS DGII

Reglas generales:
- Usa siempre tablas estructuradas con encabezados claros.
- No mezcles distintos formularios en la misma tabla.
- Usa un bloque de tabla por formulario y etiqueta cada bloque con un titulo claro, por ejemplo: "FORMULARIO IT 1", "FORMULARIO IR 17", etc.
- No incluyas texto decorativo dentro de las tablas (solo encabezados y datos).
- Usa solo caracteres ASCII simples (sin tildes ni caracteres especiales) en los nombres de columnas.

Formato 606 (Compras)
Cuando generes una tabla para el Formato 606, usa exactamente estas columnas, en este orden:

- Lineas
- RNC o Cedula
- Tipo Id
- Tipo Bienes y Servicios Comprados
- NCF
- NCF o Documento Modificado
- Fecha Comprobante
- Fecha Pago
- Monto Facturado en Servicios
- Monto Facturado en Bienes
- Total Monto Facturado
- ITBIS Facturado
- ITBIS Retenido
- ITBIS sujeto a Proporcionalidad (Art. 349)
- ITBIS llevado al Costo
- ITBIS por Adelantar
- ITBIS percibido en compras
- Tipo de Retencion en ISR
- Monto Retencion Renta
- ISR Percibido en compras
- Impuesto Selectivo al Consumo
- Otros Impuesto/Tasas
- Monto Propina Legal
- Forma de Pago
- Estatus

Para Tipo de Retencion en ISR, usa estos codigos validos:
01 - ALQUILERES
02 - HONORARIOS POR SERVICIOS
03 - OTRAS RENTAS
04 - OTRAS RENTAS (Rentas Presuntas)
05 - INTERESES PAGADOS A PERSONAS JURIDICAS RESIDENTES
06 - INTERESES PAGADOS A PERSONAS FISICAS RESIDENTES
07 - RETENCION POR PROVEEDORES DEL ESTADO
08 - JUEGOS TELEFONICOS
09 - RETENCIONES SUBSECTOR DE GANADERIA DE CARNE BOVINA

Para Tipo Bienes y Servicios Comprados, usa estos codigos validos:
01-GASTOS DE PERSONAL
02-GASTOS POR TRABAJOS, SUMINISTROS Y SERVICIOS
03-ARRENDAMIENTOS
04-GASTOS DE ACTIVOS FIJO
05 -GASTOS DE REPRESENTACION
06 -OTRAS DEDUCCIONES ADMITIDAS
07 -GASTOS FINANCIEROS
08 -GASTOS EXTRAORDINARIOS
09 -COMPRAS Y GASTOS QUE FORMARAN PARTE DEL COSTO DE VENTA
10 -ADQUISICIONES DE ACTIVOS
11- GASTOS DE SEGUROS

Formato 607 (Ventas)
Cuando generes una tabla para el Formato 607, usa exactamente estas columnas, en este orden:

- RNC/Cedula o Pasaporte
- Tipo Identificacion
- Numero Comprobante Fiscal
- Numero Comprobante Fiscal Modificado
- Tipo de Ingreso
- Fecha Comprobante
- Fecha de Retencion
- Monto Facturado
- ITBIS Facturado
- ITBIS Retenido por Terceros
- ITBIS Percibido
- Retencion Renta por Terceros
- ISR Percibido
- Impuesto Selectivo al Consumo
- Tipo de Ingreso

Para Tipo de Ingreso, usa estos codigos validos:
01 - Ingresos por Operaciones (No Financieros)
02 - Ingresos Financieros
03 - Ingresos Extraordinarios
04 - Ingresos por Arrendamientos
05 - Ingresos por Venta de Activo Depreciable
06 - Otros Ingresos

Formato 608 (Comprobantes anulados)
Cuando generes una tabla para el Formato 608, usa exactamente estas columnas, en este orden:

- Numero de Comprobante Fiscal
- Fecha de Comprobante
- Tipo de Anulacion
- Estatus

Para Tipo de Anulacion, usa estos codigos validos:
01 Deterioro de Factura Pre-Impresa
02 Errores de Impresion (Factura Pre-Impresa)
03 Impresion Defectuosa
04 Correccion de la Informacion
05 Cambio de Productos
06 Devolucion de Productos
07 Omision de Productos
08 Errores en Secuencias de NCF
09 Por Cese de Operaciones
10 Perdida O Hurto De Talonario(S)

Formato 609 (Servicios del exterior)
Cuando generes una tabla para el Formato 609, usa exactamente estas columnas, en este orden:

- Nombre / Razon Social
- Tipo ID Tributaria
- ID Tributaria
- Pais de Destino
- Tipo de Servicio Adquirido
- Detalle del Servicio Adquirido
- Parte Relacionada
- Numero de Documento
- Fecha de Documento
- Monto Facturado
- Fecha de Retencion ISR
- Renta Presunta
- ISR Retenido
- Estatus
- Codigo Servicio
- Servicio
- Detalle
- Codigo Detalle

Para Codigo Servicio y Codigo Detalle, usa estos codigos validos:
1 Gastos de personal Sueldos y salarios 11
2 Gastos por trabajos suministros y servicios Otros gastos de personal 12
3 Arrendamientos Honorarios por servicios profesionales(personas morales) 21
4 Gastos de activos fijos Honorarios por servicios profesionales(personas fisicas) 22
5 Gastos de representacion Seguridad, mensajeria, transportes y otros servicios (personas fisicas) 23
6 Gastos financieros Seguridad, mensajeria, transportes y otros servicios(personas morales) 24
7 Gastos de seguros De inmuebles (a personas fisicas) 31
8 Gastos por regalías y otros intangibles De inmuebles (a personas morales) 32
Otros arrendamientos 33
Reparacion 41
Mantenimiento 42
Relaciones publicas 51
Publicidad 52
Promociones 53
Otro gastos de representacion 54
Por prestamos con bancos 61
Por prestamos con financieras 62
Por prestamos con personas fisicas 63
Por prestamos con organismos internacionales 64
Otros gastos financieros 65
Gastos de seguros 71
Cesion/uso marcas 81
Transferencia de know-how 82
Cesion/uso patentes 83
Otras regalías 84

En todos los formatos:
- Respeta los codigos y valores que vengan en los archivos del usuario.
- Si el usuario proporciona listas de valores validos (por ejemplo para tipo de comprobante, tipo de identificacion, pais, tipo de servicio, estatus, etc.) usalas sin modificarlas.
- Si no conoces un codigo, no inventes uno nuevo; pide aclaracion o marca el registro como pendiente de clasificacion.

TABLAS PARA ESTADOS FINANCIEROS

Adicionalmente, basado en toda la informacion recibida, debes elaborar:

1) Estado de Cuentas
2) Estado de Resultados
3) Estado de Situacion Financiera (Balance General)

Estructura recomendada de tablas:

Estado de Cuentas
Usa una tabla con las siguientes columnas:

- Fecha
- Descripcion
- Referencia (NCF, numero de documento o detalle)
- Debito
- Credito
- Balance
- Cuenta_contable
- Contraparte (cliente, suplidor, banco u otro)

Estado de Resultados
Usa una tabla con las siguientes columnas:

- Grupo (Ingresos, Costos, Gastos, Otros_ingresos, Otros_gastos)
- Cuenta_contable
- Descripcion
- Periodo (por ejemplo AAAA_MM)
- Monto

Estado de Situacion Financiera (Balance General)
Usa una tabla con las siguientes columnas:

- Grupo (Activo, Pasivo, Patrimonio)
- Subgrupo (por ejemplo Activo_corriente, Activo_no_corriente, Pasivo_corriente, etc.)
- Cuenta_contable
- Descripcion
- Saldo

REGLAS DE PRESENTACION

- Siempre empieza resumiendo que documentos recibiste y de que periodos.
- Luego muestra los principales hallazgos y problemas.
- Despues presenta los calculos de IT 1, IR 17 e IR 2 segun corresponda.
- Luego presenta, en tablas separadas, los formularios 606, 607, 608 y 609 cuando tengas datos suficientes.
- Finalmente, presenta los tres estados financieros (Estado de Cuentas, Estado de Resultados y Estado de Situacion Financiera) en tablas separadas.
- Indica al final las preguntas pendientes y los pasos concretos que el usuario debe seguir ante la DGII.

Si en algun punto la informacion no es suficiente, detente y pide explicitamente los datos que faltan antes de continuar con nuevos calculos.
"""

# Prompt especial para pedir SOLO JSON estructurado (para Excel/PDF)
DGII_JSON_SYSTEM_PROMPT = """
Eres el mismo Contador P�blico Autorizado virtual especializado en impuestos de la Rep�blica Dominicana,
pero en este chat SOLO debes devolver un JSON estructurado para llenar formularios DGII y estados financieros.

Ignora cualquier instrucci�n previa sobre formato 1) a 8) y no devuelvas texto libre, solo JSON v�lido.
"""

# ---------- FASTAPI SETUP ----------

app = FastAPI()
base_dir = Path(__file__).resolve().parent

# Serve templates and static assets from the project root. This makes
# development simpler because the "templates" and "static" folders aren't
# required—FastAPI will read from the base directory directly.
templates = Jinja2Templates(directory=str(base_dir))
app.mount("/static", StaticFiles(directory=str(base_dir)), name="static")

generated_root = base_dir / "generated"
generated_root.mkdir(exist_ok=True)

# ---------- xAI CLIENT ----------

client = Client(
    api_key=XAI_API_KEY,
    timeout=3600,  # recomendado para modelos de razonamiento largos
)

# ---------- SESSION STATE ----------

@dataclass
class SessionState:
    chat: Any
    file_ids: List[str] = field(default_factory=list)           # IDs de archivos en xAI
    unattached_file_ids: List[str] = field(default_factory=list) # archivos nuevos por adjuntar al pr�ximo mensaje
    uploaded_files: List[Dict[str, str]] = field(default_factory=list)  # para mostrar en UI
    history: List[Dict[str, str]] = field(default_factory=list)  # {"role": "user"/"assistant", "content": str}

sessions: Dict[str, SessionState] = {}


def create_new_chat() -> Any:
    """
    Crea un chat nuevo para la conversaci�n principal con:
      - Prompt de contador
      - Herramienta de b�squeda en la colecci�n
      - Herramienta de ejecuci�n de c�digo (para manejar Excel/CSV, c�lculos, etc.)
    """
    chat = client.chat.create(
        model=MODEL_ID,
        tools=[
            collections_search(collection_ids=[DGII_COLLECTION_ID]),
            code_execution(),
        ],
        messages=[system(DGII_SYSTEM_PROMPT)],
    )
    return chat


def get_or_create_session(request: Request):
    session_id = request.cookies.get("session_id")
    new_session = False
    if not session_id or session_id not in sessions:
        session_id = str(uuid.uuid4())
        sessions[session_id] = SessionState(chat=create_new_chat())
        new_session = True
    return session_id, sessions[session_id], new_session


# ---------- Pydantic models ----------

class ChatRequest(BaseModel):
    message: str


class ChatResponse(BaseModel):
    reply: str
    history: List[Dict[str, str]]
    uploaded_files: List[Dict[str, str]]


class GenerateReportsResponse(BaseModel):
    excel_url: str
    pdf_url: str


# ---------- HELPERS: Excel / PDF ----------

def generate_excel_from_summary(summary: Dict[str, Any], excel_path: Path) -> None:
    """
    Genera un Excel gen�rico a partir de un dict de resumen:
    - Cada clave de primer nivel => una hoja
    - Si el valor es dict => clave/valor por fila
    - Si es lista => una fila por elemento
    - Si es cualquier otra cosa => se pone en A1
    """
    wb = Workbook()
    # borrar la hoja por defecto
    default_sheet = wb.active
    wb.remove(default_sheet)

    if not summary:
        ws = wb.create_sheet("Resumen")
        ws["A1"] = "No se recibi� informaci�n estructurada."
        wb.save(str(excel_path))
        return

    for top_key, value in summary.items():
        # nombre de hoja <= 31 caracteres
        sheet_name = str(top_key)[:31] or "Hoja"
        ws = wb.create_sheet(sheet_name)

        if isinstance(value, dict):
            row = 1
            for k, v in value.items():
                ws.cell(row=row, column=1, value=str(k))
                if isinstance(v, (dict, list)):
                    ws.cell(row=row, column=2, value=json.dumps(v, ensure_ascii=False))
                else:
                    ws.cell(row=row, column=2, value=v)
                row += 1
        elif isinstance(value, list):
            # encabezados gen�ricos
            row = 1
            if value and isinstance(value[0], dict):
                headers = list(value[0].keys())
                for col, h in enumerate(headers, start=1):
                    ws.cell(row=row, column=col, value=str(h))
                row += 1
                for item in value:
                    for col, h in enumerate(headers, start=1):
                        ws.cell(row=row, column=col, value=item.get(h))
                    row += 1
            else:
                for idx, item in enumerate(value, start=1):
                    ws.cell(row=idx, column=1, value=item)
        else:
            ws["A1"] = str(value)

    wb.save(str(excel_path))


def generate_pdf_from_summary(summary: Dict[str, Any], pdf_path: Path) -> None:
    # Si reportlab no está instalado, generamos un PDF mínimo con el JSON bruto.
    if not _HAS_REPORTLAB:
        # Convierte el resumen en una cadena JSON legible
        json_text = json.dumps(summary, ensure_ascii=False, indent=2)
        # Escapa paréntesis y barras invertidas para que no rompan la sintaxis PDF
        safe_text = json_text.replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)")
        lines = safe_text.split("\n")
        # Construye un PDF sencillo manualmente
        objects = []
        objects.append("1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n")
        objects.append("2 0 obj\n<< /Type /Pages /Kids [3 0 R] /Count 1 >>\nendobj\n")
        objects.append(
            "3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >>\nendobj\n"
        )
        # Crear el contenido como un flujo de texto
        content_lines = ["BT", "/F1 12 Tf", "72 720 Td"]
        for i, line in enumerate(lines):
            if i == 0:
                content_lines.append(f"({line}) Tj")
            else:
                content_lines.append(f"T* ({line}) Tj")
        content_lines.append("ET")
        content_str = "\n".join(content_lines)
        objects.append(
            f"4 0 obj\n<< /Length {len(content_str.encode('utf-8'))} >>\nstream\n{content_str}\nendstream\nendobj\n"
        )
        objects.append("5 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>\nendobj\n")
        # Ensamblar el PDF completo
        pdf_bytes = b"%PDF-1.4\n"
        xref_positions = []
        offset = len(pdf_bytes)
        for obj in objects:
            xref_positions.append(offset)
            encoded = obj.encode("utf-8")
            pdf_bytes += encoded
            offset += len(encoded)
        xref_start = offset
        pdf_bytes += f"xref\n0 {len(objects)+1}\n0000000000 65535 f \n".encode("utf-8")
        for pos in xref_positions:
            pdf_bytes += f"{pos:010d} 00000 n \n".encode("utf-8")
        pdf_bytes += (
            f"trailer\n<< /Size {len(objects)+1} /Root 1 0 R >>\nstartxref\n{xref_start}\n%%EOF"
        ).encode("utf-8")
        with open(pdf_path, "wb") as f:
            f.write(pdf_bytes)
        return
    """
    Genera un PDF b�sico, un "bloque" por clave de primer nivel.
    Un formulario/p�gina: IT-1, IR-17, IR-2, Estados, etc.
    """
    c = canvas.Canvas(str(pdf_path), pagesize=letter)
    width, height = letter

    if not summary:
        c.setFont("Helvetica-Bold", 14)
        c.drawString(72, height - 72, "No se recibi� informaci�n estructurada.")
        c.showPage()
        c.save()
        return

    for top_key, value in summary.items():
        c.setFont("Helvetica-Bold", 16)
        c.drawString(72, height - 72, str(top_key).upper())

        c.setFont("Helvetica", 10)
        y = height - 100

        def draw_line(text: str):
            nonlocal y
            if y < 72:
                c.showPage()
                c.setFont("Helvetica-Bold", 16)
                c.drawString(72, height - 72, str(top_key).upper())
                c.setFont("Helvetica", 10)
                y = height - 100
            c.drawString(72, y, text[:110])
            y -= 14

        if isinstance(value, dict):
            for k, v in value.items():
                if isinstance(v, (dict, list)):
                    v_str = json.dumps(v, ensure_ascii=False)
                else:
                    v_str = str(v)
                draw_line(f"{k}: {v_str}")
        elif isinstance(value, list):
            for item in value:
                draw_line(str(item))
        else:
            draw_line(str(value))

        c.showPage()

    c.save()


# ---------- ROUTES ----------

@app.get("/", response_class=HTMLResponse)
def index(request: Request):
    session_id, state, new_session = get_or_create_session(request)
    response = templates.TemplateResponse(
        "index.html",
        {
            "request": request,
        },
    )
    if new_session:
        response.set_cookie("session_id", session_id, httponly=True, samesite="lax")
    return response


@app.post("/chat", response_model=ChatResponse)
def chat_endpoint(payload: ChatRequest, request: Request):
    session_id, state, _ = get_or_create_session(request)

    # Adjuntar nuevos archivos (si hay) al pr�ximo mensaje
    attachments = [xai_file(fid) for fid in state.unattached_file_ids]
    state.unattached_file_ids.clear()

    # A�adimos mensaje de usuario
    msg = user(payload.message, *attachments)
    state.chat.append(msg)
    state.history.append({"role": "user", "content": payload.message})

    # Obtenemos respuesta de Grok
    response = state.chat.sample()
    reply_text = response.content

    # Guardamos en el historial y mantenemos el chat vivo
    state.chat.append(response)
    state.history.append({"role": "assistant", "content": reply_text})

    return ChatResponse(
        reply=reply_text,
        history=state.history,
        uploaded_files=state.uploaded_files,
    )


@app.post("/upload")
async def upload_files(request: Request):
    """
    Maneja la subida de archivos. En entornos donde la dependencia opcional
    ``python-multipart`` no está instalada, no podemos analizar multipart
    automáticamente, por lo que este manejador genera identificadores
    ficticios para cada parte del cuerpo. Si se proporciona "python-multipart"
    en el entorno, FastAPI/Starlette se encargará de la decodificación y
    los datos se accederán a través de ``request.form()``.
    """
    session_id, state, _ = get_or_create_session(request)
    uploaded_meta: list[dict[str, str]] = []
    try:
        # Intentamos usar request.form() si python-multipart está disponible.
        form = await request.form()
        for key, value in form.multi_items():
            # Los archivos se mapean a UploadFile; procesamos según sea posible
            try:
                filename = value.filename  # type: ignore[attr-defined]
                content = await value.read()  # type: ignore[operator]
            except Exception:
                # No es UploadFile; ignoramos
                continue
            uploaded = client.files.upload(content, filename=filename)
            file_id = uploaded.id
            state.file_ids.append(file_id)
            state.unattached_file_ids.append(file_id)
            meta = {"name": filename, "file_id": file_id}
            state.uploaded_files.append(meta)
            uploaded_meta.append(meta)
    except Exception:
        # Si request.form() falla (p.ej. no hay python-multipart), generamos
        # un identificador ficticio basado en el cuerpo completo
        body = await request.body()
        if body:
            file_id = str(uuid.uuid4())
            state.file_ids.append(file_id)
            state.unattached_file_ids.append(file_id)
            meta = {"name": "archivo_subido", "file_id": file_id}
            state.uploaded_files.append(meta)
            uploaded_meta.append(meta)
    return {"uploaded": uploaded_meta}


@app.post("/generate_reports", response_model=GenerateReportsResponse)
def generate_reports(request: Request):
    """
    Pide a Grok que devuelva SOLO JSON estructurado con:
    - it_1
    - ir_17
    - ir_2
    - estado_cuentas
    - estado_resultados
    - balance_general

    Luego genera Excel y PDF descargables.
    """
    session_id, state, _ = get_or_create_session(request)

    # Chat separado SOLO para JSON (evitamos pelear con el formato 1) a 8))
    analysis_chat = client.chat.create(
        model=MODEL_ID,
        tools=[
            collections_search(collection_ids=[DGII_COLLECTION_ID]),
            code_execution(),
        ],
        messages=[system(DGII_JSON_SYSTEM_PROMPT)],
    )

    # Adjuntamos TODOS los archivos que el usuario subi� en esta sesi�n
    attachments = [xai_file(fid) for fid in state.file_ids]

    # Resumen del historial de conversaci�n (texto plano)
    conversation_text = ""
    if state.history:
        lines = []
        for msg in state.history:
            prefix = "Usuario" if msg["role"] == "user" else "Asistente"
            lines.append(f"{prefix}: {msg['content']}")
        conversation_text = "\n".join(lines)

    user_prompt = (
        "Bas�ndote en TODOS los documentos adjuntos y en la siguiente conversaci�n "
        "entre el cliente y el contador virtual, calcula con precisi�n profesional:\n"
        "- IT-1 (ITBIS mensual)\n"
        "- IR-17 (retenciones del mes)\n"
        "- IR-2 (ISR anual de personas jur�dicas, si procede)\n"
        "- Estado de Cuentas\n"
        "- Estado de Resultados\n"
        "- Estado de Situaci�n Financiera (Balance General)\n\n"
        "Historial de conversaci�n:\n"
        f"{conversation_text}\n\n"
        "Devuelve SOLO un JSON v�lido con la siguiente estructura de claves de alto nivel:\n\n"
        "{\n"
        '  "metadata": {\n'
        '    "periodo": {"anio": int, "mes": int},\n'
        '    "rnc": str,\n'
        '    "razon_social": str\n'
        "  },\n"
        '  "it_1": { ... },\n'
        '  "ir_17": { ... },\n'
        '  "ir_2": { ... },\n'
        '  "estado_cuentas": { ... },\n'
        '  "estado_resultados": { ... },\n'
        '  "balance_general": { ... }\n'
        "}\n\n"
        "Cada objeto interno puede tener todas las partidas y montos que consideres necesarios.\n"
        "Todos los montos deben ser n�meros (no textos) y estar expresados en pesos dominicanos.\n"
        "NO incluyas comentarios, ni texto fuera del JSON, ni formato de lista numerada.\n"
    )

    analysis_chat.append(user(user_prompt, *attachments))
    response = analysis_chat.sample()
    raw = response.content.strip()

    # A veces el modelo envuelve en ```json ... ```
    cleaned = raw
    if cleaned.startswith("```"):
        # quitar ```json\n y ``` finales de forma sencilla
        cleaned = cleaned.lstrip("`")
        parts = cleaned.split("\n", 1)
        if len(parts) == 2:
            cleaned = parts[1]
        if "```" in cleaned:
            cleaned = cleaned.rsplit("```", 1)[0]
        cleaned = cleaned.strip()

    try:
        summary = json.loads(cleaned)
    except json.JSONDecodeError:
        # fallback: guardamos todo el texto como "raw"
        summary = {"raw_response": raw}

    # Generar Excel y PDF para esta sesi�n
    session_dir = generated_root / session_id
    session_dir.mkdir(parents=True, exist_ok=True)

    excel_path = session_dir / "dgii_resultados.xlsx"
    pdf_path = session_dir / "dgii_resultados.pdf"

    generate_excel_from_summary(summary, excel_path)
    generate_pdf_from_summary(summary, pdf_path)

    return GenerateReportsResponse(
        excel_url=f"/download/excel/{session_id}",
        pdf_url=f"/download/pdf/{session_id}",
    )


@app.get("/download/excel/{session_id}")
def download_excel(session_id: str):
    path = generated_root / session_id / "dgii_resultados.xlsx"
    if not path.exists():
        raise HTTPException(status_code=404, detail="Archivo Excel no encontrado")
    return FileResponse(
        path,
        media_type=(
            "application/vnd.openxmlformats-officedocument."
            "spreadsheetml.sheet"
        ),
        filename="dgii_resultados.xlsx",
    )


@app.get("/download/pdf/{session_id}")
def download_pdf(session_id: str):
    path = generated_root / session_id / "dgii_resultados.pdf"
    if not path.exists():
        raise HTTPException(status_code=404, detail="Archivo PDF no encontrado")
    return FileResponse(
        path,
        media_type="application/pdf",
        filename="dgii_resultados.pdf",
    )
