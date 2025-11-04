# actas_gui.py
# Gestor de Sociedades - CustomTkinter
#
# Requiere:
#   pip install customtkinter openpyxl python-docx pillow
#
# Mantiene:
#   - empresas.xlsx (ruta en config.json)
#   - actas.xlsx
#   - personas.xlsx por empresa (con la nueva estructura)
#   - plantillas/<tipo>/*.txt o .docx
#   - exporta en C:\Exportaciones\ACTAS

import customtkinter as ctk
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog
from openpyxl import Workbook, load_workbook
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
import os
import json
import datetime

# ------------------ CONSTANTES ------------------
APP_TITLE = "Gestor de Sociedades"
CONFIG_FILE = "config.json"
BASE_DIR = os.path.dirname(__file__)
THEMES_DIR = os.path.join(BASE_DIR, "themes")
os.makedirs(THEMES_DIR, exist_ok=True)

EXPORT_BASE = r"C:\Exportaciones\ACTAS"
PLANTILLAS_DIR = os.path.join(BASE_DIR, "plantillas")
ORDENES_DIR = os.path.join(PLANTILLAS_DIR, "ordenes_dia")
DB_ACTAS = os.path.join(BASE_DIR, "actas.xlsx")
LOGS_DIR = os.path.join(BASE_DIR, "logs")

# tipos de acta
TIPOS_ACTA_FRIENDLY = {
    "asamblea": "Acta de Asamblea",
    "consejo": "Acta de Consejo",
    "directorio": "Acta de Directorio",
}
TIPOS_ACTA_KEYS = list(TIPOS_ACTA_FRIENDLY.keys())

SPANISH_MONTHS = [
    "Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio",
    "Julio", "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre",
]

PRESET_CARGOS = [
    "Presidente", "Vicepresidente", "Director Titular", "Director Suplente",
    "Síndico Titular", "Síndico Suplente", "Socio", "Secretario", "Tesorero",
    "Asociado", "Gerente",
]

# nueva estructura de personas.xlsx
PERSONAS_HEADERS = [
    "N° Legajo",
    "Nombre y Apellido",
    "DNI",
    "CUIT",
    "Domicilio",
    "Localidad",
    "Provincia",
    "Clave Fiscal",
    "Nacionalidad",
    "Estado Civil",
    "Fecha Nacimiento",
    "Carácter del Socio",
    "Cuotas",
    "Fecha Ingreso",
    "Acta Ingreso",
    "Fecha Egreso",
    "Condición ARCA",
    "Cargo",
    "Fecha Inicio Cargo",
    "Fecha Fin Cargo",
    "Tipo Persona",
]

# temas: primero los que pusiste en /themes si existen,
# si no, caemos a los built-in de CTk
CUSTOM_THEME_FILES = {
    "Midnight": os.path.join(THEMES_DIR, "midnight.json"),
    "Autumn": os.path.join(THEMES_DIR, "autumn.json"),
    "Metal": os.path.join(THEMES_DIR, "metal.json"),
    "Red": os.path.join(THEMES_DIR, "red.json"),
    "Rime": os.path.join(THEMES_DIR, "rime.json"),
    "Breeze": os.path.join(THEMES_DIR, "breeze.json"),
}
FALLBACK_THEMES = {
    "Midnight": "dark-blue",
    "Ocean": "blue",
    "Emerald": "green",
}

# plantilla por defecto
DEFAULT_ASAMBLEA_TEMPLATE = """ACTA DE ASAMBLEA Nº {numero}: En la Ciudad Autónoma de Buenos Aires, a los {dia} días del mes de {mes} de {anio}, siendo las {hora_asamblea} horas, se reúnen los Sres. Accionistas de "{razon_social}", en su sede social sita en {domicilio}, bajo la Presidencia del Sr. {presidente}.

Orden del día:
{orden_dia}

No habiendo más asuntos que tratar, se levanta la sesión siendo las {hora_cierre} horas.-

{firmantes}
"""

# ------------------ UTIL LOG ------------------
def asegurar_logs_dir():
    os.makedirs(LOGS_DIR, exist_ok=True)


def log_event(texto: str):
    asegurar_logs_dir()
    ruta = os.path.join(LOGS_DIR, "app.log")
    try:
        with open(ruta, "a", encoding="utf-8") as f:
            now = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            f.write(f"[{now}] {texto}\n")
    except Exception:
        pass

# ------------------ CONFIG JSON ------------------
def guardar_config(db_path=None, theme=None):
    conf = {}
    if os.path.exists(CONFIG_FILE):
        try:
            with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
                if isinstance(data, dict):
                    conf.update(data)
                else:
                    conf["db_path"] = data
        except Exception:
            conf = {}
    if db_path is not None:
        conf["db_path"] = db_path
    if theme is not None:
        conf["theme"] = theme
    with open(CONFIG_FILE, "w", encoding="utf-8") as f:
        json.dump(conf, f, indent=2, ensure_ascii=False)


def cargar_config():
    if os.path.exists(CONFIG_FILE):
        try:
            with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
            if isinstance(data, dict):
                return data.get("db_path"), data.get("theme")
            return data, None
        except Exception:
            return None, None
    return None, None


def cargar_tema_guardado():
    _, tema = cargar_config()
    if tema:
        return tema
    return "Midnight"

# ------------------ ESTRUCTURA ------------------
def asegurar_estructura_local():
    os.makedirs(PLANTILLAS_DIR, exist_ok=True)
    os.makedirs(ORDENES_DIR, exist_ok=True)
    os.makedirs(EXPORT_BASE, exist_ok=True)
    asegurar_logs_dir()
    for k in TIPOS_ACTA_KEYS:
        os.makedirs(os.path.join(PLANTILLAS_DIR, k), exist_ok=True)


def seleccionar_o_crear_db():
    ruta_guardada, tema = cargar_config()
    if ruta_guardada and os.path.exists(ruta_guardada):
        return ruta_guardada
    messagebox.showinfo(APP_TITLE, "Seleccioná la base de datos Excel (empresas.xlsx) o una carpeta para crearla.")
    ruta = filedialog.askopenfilename(
        title="Seleccionar base de datos Excel",
        filetypes=[("Archivos Excel", "*.xlsx")]
    )
    if not ruta:
        carpeta = filedialog.askdirectory(title="Seleccionar carpeta para crear la base")
        if not carpeta:
            carpeta = os.getcwd()
        ruta = os.path.join(carpeta, "empresas.xlsx")
    guardar_config(db_path=ruta, theme=tema)
    return ruta

# se evalúa al cargar
DB_PATH = seleccionar_o_crear_db()
os.makedirs(os.path.dirname(DB_PATH), exist_ok=True)
asegurar_estructura_local()

# ------------------ EXCEL EMPRESAS / ACTAS ------------------
def inicializar_excel_empresas():
    if not os.path.exists(DB_PATH):
        wb = Workbook()
        ws = wb.active
        ws.title = "Empresas"
        ws.append([
            "Empresa", "Domicilio", "CUIT", "TipoSociedad", "FechaCierre",
            "Presidente", "Vicepresidente", "DirectorTitular", "DirectorSuplente",
            "SindicoTitular", "SindicoSuplente", "Secretario", "Tesorero", "Gerente",
            "UltimaActaConsejo", "FechaUltimaActaConsejo",
            "UltimaActaAsamblea", "FechaUltimaActaAsamblea",
        ])
        wb.save(DB_PATH)
        log_event("Base de empresas creada")


def inicializar_excel_actas():
    if not os.path.exists(DB_ACTAS):
        wb = Workbook()
        ws = wb.active
        ws.title = "Actas"
        ws.append(["Empresa", "Numero", "Tipo", "FechaGeneracion", "Archivo"])
        wb.save(DB_ACTAS)
        log_event("Base de actas creada")

def cargar_empresas():
    empresas = []
    if not os.path.exists(DB_PATH):
        return empresas
    wb = load_workbook(DB_PATH)
    ws = wb["Empresas"]
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0]:
            empresas.append({
                "nombre": row[0],
                "domicilio": row[1],
                "cuit": row[2],
                "tipo_sociedad": row[3],
                "fecha_cierre": row[4],
                "presidente": row[5],
                "vicepresidente": row[6],
                "director_titular": row[7],
                "director_suplente": row[8],
                "sindico_titular": row[9],
                "sindico_suplente": row[10],
                "secretario": row[11],
                "tesorero": row[12],
                "gerente": row[13],
                "ultima_acta_consejo": row[14],
                "fecha_acta_consejo": row[15],
                "ultima_acta_asamblea": row[16],
                "fecha_acta_asamblea": row[17],
            })
    wb.close()
    return empresas

def agregar_empresa(datos):
    wb = load_workbook(DB_PATH)
    ws = wb["Empresas"]
    ws.append([
        datos.get("nombre",""), datos.get("domicilio",""), datos.get("cuit",""),
        datos.get("tipo_sociedad",""), datos.get("fecha_cierre",""),
        datos.get("presidente",""), datos.get("vicepresidente",""),
        datos.get("director_titular",""), datos.get("director_suplente",""),
        datos.get("sindico_titular",""), datos.get("sindico_suplente",""),
        datos.get("secretario",""), datos.get("tesorero",""), datos.get("gerente",""),
        "", "", "", ""
    ])
    wb.save(DB_PATH)
    wb.close()

    # crear carpeta empresa y personas.xlsx con nueva estructura
    carpeta_empresa = os.path.join(EXPORT_BASE, datos.get("nombre") or "sin_nombre")
    os.makedirs(carpeta_empresa, exist_ok=True)
    ruta_personas = os.path.join(carpeta_empresa, "personas.xlsx")
    if not os.path.exists(ruta_personas):
        wb_p = Workbook()
        ws_p = wb_p.active
        ws_p.title = "Personas"
        ws_p.append(PERSONAS_HEADERS)
        wb_p.save(ruta_personas)
    log_event(f"Nueva empresa agregada: {datos.get('nombre','')}")

def actualizar_numero_en_base(empresa_nombre, tipo, numero):
    if not os.path.exists(DB_PATH):
        return
    wb = load_workbook(DB_PATH)
    ws = wb["Empresas"]
    fecha_actual = datetime.datetime.now().strftime("%d/%m/%Y")
    for row in ws.iter_rows(min_row=2):
        if row[0].value == empresa_nombre:
            tipo_low = str(tipo).lower()
            if "asamblea" in tipo_low:
                row[16].value = numero
                row[17].value = fecha_actual
            else:
                row[14].value = numero
                row[15].value = fecha_actual
            break
    wb.save(DB_PATH)
    wb.close()

# ------------------ PERSONAS ------------------
def ruta_personas_para_empresa(nombre_empresa):
    carpeta = os.path.join(EXPORT_BASE, nombre_empresa)
    os.makedirs(carpeta, exist_ok=True)
    return os.path.join(carpeta, "personas.xlsx")

def asegurar_personas_existe(nombre_empresa):
    ruta = ruta_personas_para_empresa(nombre_empresa)
    if not os.path.exists(ruta):
        wb = Workbook()
        ws = wb.active
        ws.title = "Personas"
        ws.append(PERSONAS_HEADERS)
        wb.save(ruta)
    return ruta

def cargar_personas(nombre_empresa):
    ruta = asegurar_personas_existe(nombre_empresa)
    personas = []
    wb = load_workbook(ruta)
    ws = wb["Personas"]
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[1]:  # Nombre y Apellido
            personas.append({
                "legajo": row[0],
                "nombre": row[1],
                "dni": row[2],
                "cuit": row[3],
                "domicilio": row[4],
                "localidad": row[5],
                "provincia": row[6],
                "cargo": row[17],
                "tipo_persona": row[20],
            })
    wb.close()
    return personas

def agregar_persona_a_empresa(nombre_empresa, persona_dict):
    ruta = asegurar_personas_existe(nombre_empresa)
    wb = load_workbook(ruta)
    ws = wb["Personas"]
    # armamos la fila con los 21 campos
    fila = [
        persona_dict.get("legajo",""),
        persona_dict.get("nombre",""),
        persona_dict.get("dni",""),
        persona_dict.get("cuit",""),
        persona_dict.get("domicilio",""),
        persona_dict.get("localidad",""),
        persona_dict.get("provincia",""),
        persona_dict.get("clave_fiscal",""),
        persona_dict.get("nacionalidad",""),
        persona_dict.get("estado_civil",""),
        persona_dict.get("fecha_nacimiento",""),
        persona_dict.get("caracter_socio",""),
        persona_dict.get("cuotas",""),
        persona_dict.get("fecha_ingreso",""),
        persona_dict.get("acta_ingreso",""),
        persona_dict.get("fecha_egreso",""),
        persona_dict.get("condicion_arca",""),
        persona_dict.get("cargo",""),
        persona_dict.get("fecha_inicio_cargo",""),
        persona_dict.get("fecha_fin_cargo",""),
        persona_dict.get("tipo_persona",""),
    ]
    ws.append(fila)
    wb.save(ruta)
    wb.close()

# ------------------ PLANTILLAS ------------------
def listar_ordenes_dia():
    os.makedirs(ORDENES_DIR, exist_ok=True)
    return [f for f in os.listdir(ORDENES_DIR) if f.endswith(".txt")]

def obtener_plantillas_por_tipo(tipo_key):
    tipo_dir = os.path.join(PLANTILLAS_DIR, tipo_key)
    os.makedirs(tipo_dir, exist_ok=True)
    return [f for f in os.listdir(tipo_dir) if f.endswith(".txt") or f.endswith(".docx")]

def cargar_plantilla_ruta(ruta):
    if ruta.endswith(".txt"):
        if not os.path.exists(ruta):
            with open(ruta, "w", encoding="utf-8") as f:
                f.write("ACTA Nº {numero}\n\n{orden_dia}\n\n{firmantes}")
        with open(ruta, "r", encoding="utf-8") as f:
            return f.read()
    elif ruta.endswith(".docx"):
        doc = Document(ruta)
        return "\n".join([p.text for p in doc.paragraphs]) or ""
    else:
        return ""

def guardar_plantilla_ruta(ruta, contenido):
    with open(ruta, "w", encoding="utf-8") as f:
        f.write(contenido)

# ------------------ NUMERACIÓN ------------------
def obtener_proximo_numero(empresa, tipo):
    if not empresa:
        return 1
    tlow = str(tipo).lower()
    if "asamblea" in tlow:
        v = empresa.get("ultima_acta_asamblea")
    else:
        v = empresa.get("ultima_acta_consejo")
    try:
        return int(v) + 1 if v else 1
    except Exception:
        return 1

# ------------------ ACTAS ------------------
def registrar_acta(empresa, numero, tipo, ruta_archivo):
    wb = load_workbook(DB_ACTAS)
    ws = wb["Actas"]
    fecha = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    ws.append([empresa, numero, tipo, fecha, ruta_archivo])
    wb.save(DB_ACTAS)
    wb.close()

def generar_docx_desde_texto(texto, carpeta_empresa, nombre_archivo):
    os.makedirs(carpeta_empresa, exist_ok=True)
    archivo_salida = os.path.join(carpeta_empresa, nombre_archivo)
    doc = Document()
    for par in texto.split("\n\n"):
        doc.add_paragraph(par.strip())
    doc.save(archivo_salida)
    return archivo_salida

def generar_acta_desde_plantilla(tipo_key, plantilla_file, datos, empresa_dict, firmantes, texto_previo=None):
    tipo_dir = os.path.join(PLANTILLAS_DIR, tipo_key)
    ruta_plantilla = os.path.join(tipo_dir, plantilla_file) if plantilla_file else None

    if ruta_plantilla and os.path.exists(ruta_plantilla):
        plantilla_raw = cargar_plantilla_ruta(ruta_plantilla)
    else:
        plantilla_raw = DEFAULT_ASAMBLEA_TEMPLATE

    datos_pl = datos.copy()
    datos_pl["firmantes"] = ""

    try:
        texto = plantilla_raw.format(**datos_pl)
    except Exception:
        texto = plantilla_raw
        for k, v in datos_pl.items():
            texto = texto.replace("{" + k + "}", str(v))

    if texto_previo is not None:
        texto = texto_previo

    carpeta_empresa = os.path.join(EXPORT_BASE, empresa_dict.get("nombre") or "sin_nombre")
    os.makedirs(carpeta_empresa, exist_ok=True)
    nombre_docx = f"Acta_{datos['numero']}_{tipo_key}.docx"
    archivo_salida = generar_docx_desde_texto(texto, carpeta_empresa, nombre_docx)

    # firmantes -> tabla
    if firmantes:
        doc = Document(archivo_salida)
        n = len(firmantes)
        cols = 2
        filas = (n + cols - 1) // cols
        tabla = doc.add_table(rows=filas * 2, cols=cols)
        tabla.autofit = True
        idx = 0
        for fil in range(filas):
            for col in range(cols):
                if idx < n:
                    cell = tabla.cell(fil * 2, col)
                    p = cell.paragraphs[0]
                    p.add_run("_________________________")
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    p.space_after = Pt(0)
                    idx += 1
            for col in range(cols):
                i = fil * cols + col
                if i < n:
                    f = firmantes[i]
                    cell = tabla.cell(fil * 2 + 1, col)
                    p = cell.paragraphs[0]
                    nombre_f = f.get("nombre","")
                    cargo_f = f.get("cargo","")
                    if cargo_f:
                        p.add_run(f"{nombre_f}\n{cargo_f}")
                    else:
                        p.add_run(nombre_f)
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    p.space_before = Pt(0)
        doc.save(archivo_salida)

    registrar_acta(empresa_dict.get("nombre") or "sin_nombre", datos["numero"], tipo_key, archivo_salida)
    actualizar_numero_en_base(empresa_dict.get("nombre") or "sin_nombre", tipo_key, datos["numero"])
    return archivo_salida

# ------------------ APP ------------------
class App(ctk.CTk):
    def __init__(self):
        super().__init__()

        # apariencia inicial
        ctk.set_appearance_mode("dark")
        tema_guardado = cargar_tema_guardado()
        if tema_guardado in CUSTOM_THEME_FILES and os.path.exists(CUSTOM_THEME_FILES[tema_guardado]):
            ctk.set_default_color_theme(CUSTOM_THEME_FILES[tema_guardado])
        else:
            ctk.set_default_color_theme(FALLBACK_THEMES.get(tema_guardado, "dark-blue"))

        self.title(APP_TITLE)
        try:
            self.state("zoomed")
        except Exception:
            self.geometry("1200x750")
        self.minsize(1024, 700)

        inicializar_excel_empresas()
        inicializar_excel_actas()

        self.empresas = cargar_empresas()
        self.firmantes = []

        # layout base
        self.grid_columnconfigure(0, weight=0)
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)

        self._build_sidebar()
        self._build_main()

    # ---------- SIDEBAR ----------
    def _build_sidebar(self):
        self.sidebar = ctk.CTkFrame(self, width=210, corner_radius=0)
        self.sidebar.grid(row=0, column=0, sticky="nsw")
        self.sidebar.grid_rowconfigure(10, weight=1)

        ctk.CTkLabel(self.sidebar, text="Menú", font=ctk.CTkFont(size=18, weight="bold")).grid(
            row=0, column=0, padx=15, pady=(15, 10), sticky="w"
        )

        ctk.CTkButton(self.sidebar, text="Generar Acta", command=self.show_actas_panel).grid(
            row=1, column=0, padx=15, pady=4, sticky="ew"
        )
        ctk.CTkButton(self.sidebar, text="Empresas", command=self.show_empresas_panel).grid(
            row=2, column=0, padx=15, pady=4, sticky="ew"
        )
        ctk.CTkButton(self.sidebar, text="Editar Plantillas", command=self.edit_plantillas_window).grid(
            row=3, column=0, padx=15, pady=4, sticky="ew"
        )
        ctk.CTkButton(self.sidebar, text="📂 Carpeta ACTAS", command=self.open_export_folder).grid(
            row=4, column=0, padx=15, pady=4, sticky="ew"
        )

        # claro/oscuro
        self.switch_tema = ctk.CTkSwitch(self.sidebar, text="Modo claro / oscuro", command=self.toggle_appearance)
        self.switch_tema.select()
        self.switch_tema.grid(row=6, column=0, padx=15, pady=(20, 5), sticky="w")

        # combo tema
        ctk.CTkLabel(self.sidebar, text="Tema visual:").grid(row=7, column=0, padx=15, pady=(10, 0), sticky="w")
        # mezclamos los json que tengas + los built-in
        temas_disp = list(CUSTOM_THEME_FILES.keys()) + [t for t in FALLBACK_THEMES.keys() if t not in CUSTOM_THEME_FILES]
        self.combo_tema = ctk.CTkComboBox(self.sidebar, values=temas_disp, command=self.on_theme_select)
        self.combo_tema.set(cargar_tema_guardado())
        self.combo_tema.grid(row=8, column=0, padx=15, pady=5, sticky="ew")

        ctk.CTkButton(self.sidebar, text="Salir", fg_color="#a33", command=self.quit).grid(
            row=11, column=0, padx=15, pady=10, sticky="ew"
        )

    def on_theme_select(self, value):
        self.cambiar_tema(value)

    # ---------- MAIN ----------
    def _build_main(self):
        self.main = ctk.CTkFrame(self, corner_radius=0)
        self.main.grid(row=0, column=1, sticky="nsew")
        self.main.grid_columnconfigure(0, weight=1)
        self.main.grid_rowconfigure(0, weight=1)
        self.show_actas_panel()

    # ---------- PANEL ACTAS ----------
    def show_actas_panel(self):
        for w in self.main.winfo_children():
            w.destroy()

        frame = ctk.CTkFrame(self.main)
        frame.grid(row=0, column=0, sticky="nsew", padx=15, pady=15)
        frame.grid_columnconfigure(1, weight=1)
        frame.grid_rowconfigure(6, weight=1)

        # empresa
        ctk.CTkLabel(frame, text="Empresa:").grid(row=0, column=0, padx=5, pady=5, sticky="e")
        self.cb_empresa = ctk.CTkComboBox(
            frame,
            values=[e["nombre"] for e in self.empresas],
            command=lambda _: self.actualizar_proximo_label()
        )
        self.cb_empresa.grid(row=0, column=1, padx=5, pady=5, sticky="ew")

        # tipo acta
        ctk.CTkLabel(frame, text="Tipo de Acta:").grid(row=1, column=0, padx=5, pady=5, sticky="e")
        self.cb_tipo = ctk.CTkComboBox(
            frame,
            values=list(TIPOS_ACTA_FRIENDLY.values()),
            command=lambda _: self._on_tipo_change()
        )
        self.cb_tipo.grid(row=1, column=1, padx=5, pady=5, sticky="ew")
        self.cb_tipo.set(TIPOS_ACTA_FRIENDLY["asamblea"])

        # plantilla
        ctk.CTkLabel(frame, text="Plantilla:").grid(row=2, column=0, padx=5, pady=5, sticky="e")
        self.cb_plantilla = ctk.CTkComboBox(frame, values=[])
        self.cb_plantilla.grid(row=2, column=1, padx=5, pady=5, sticky="ew")

        # prox nro
        self.lbl_proximo = ctk.CTkLabel(frame, text="Próximo número: -", font=ctk.CTkFont(size=13, weight="bold"))
        self.lbl_proximo.grid(row=1, column=2, padx=5, pady=5, sticky="w")

        # fecha
        ctk.CTkLabel(frame, text="Fecha (dd/mm/aaaa):").grid(row=3, column=0, padx=5, pady=5, sticky="e")
        hoy = datetime.date.today().strftime("%d/%m/%Y")
        self.entry_fecha = ctk.CTkEntry(frame)
        self.entry_fecha.insert(0, hoy)
        self.entry_fecha.grid(row=3, column=1, padx=5, pady=5, sticky="w")

        # horas
        ctk.CTkLabel(frame, text="Hora inicio:").grid(row=4, column=0, padx=5, pady=5, sticky="e")
        self.entry_hora_ini = ctk.CTkEntry(frame, width=120)
        self.entry_hora_ini.grid(row=4, column=1, padx=5, pady=5, sticky="w")

        ctk.CTkLabel(frame, text="Hora cierre:").grid(row=4, column=2, padx=5, pady=5, sticky="e")
        self.entry_hora_fin = ctk.CTkEntry(frame, width=120)
        self.entry_hora_fin.grid(row=4, column=3, padx=5, pady=5, sticky="w")

        # orden del día
        ctk.CTkLabel(frame, text="Orden del día:").grid(row=5, column=0, padx=5, pady=5, sticky="ne")
        self.cb_orden = ctk.CTkComboBox(frame, values=listar_ordenes_dia(), width=280)
        self.cb_orden.grid(row=5, column=1, padx=5, pady=5, sticky="w")
        ctk.CTkButton(frame, text="Editar / Escribir Orden", command=self.editar_orden_window).grid(
            row=5, column=2, padx=5, pady=5, sticky="w"
        )

        # firmantes
        ctk.CTkLabel(frame, text="Firmantes:").grid(row=6, column=0, padx=5, pady=5, sticky="ne")
        self.list_firmantes = tk.Listbox(frame, height=6)
        self.list_firmantes.grid(row=6, column=1, padx=5, pady=5, sticky="nsew")

        btn_firm = ctk.CTkFrame(frame, fg_color="transparent")
        btn_firm.grid(row=6, column=2, padx=5, pady=5, sticky="n")
        ctk.CTkButton(btn_firm, text="➕", width=40, command=self.agregar_firmante_window).pack(pady=2)
        ctk.CTkButton(btn_firm, text="✏️", width=40, command=self.editar_firmante_window).pack(pady=2)
        ctk.CTkButton(btn_firm, text="🗑️", width=40, command=self.eliminar_firmante).pack(pady=2)

        # botones
        ctk.CTkButton(frame, text="Generar Acta", command=self.generar_acta_click).grid(
            row=7, column=1, padx=5, pady=10, sticky="w"
        )
        ctk.CTkButton(frame, text="Previsualizar / Editar", command=self.previsualizar_acta_window).grid(
            row=7, column=2, padx=5, pady=10, sticky="w"
        )

        self._actualizar_plantilla_combo()
        self.actualizar_proximo_label()

    # ---------- PANEL EMPRESAS ----------
    def show_empresas_panel(self):
        for w in self.main.winfo_children():
            w.destroy()
        frame = ctk.CTkFrame(self.main)
        frame.grid(row=0, column=0, sticky="nsew", padx=15, pady=15)
        frame.grid_columnconfigure(0, weight=1)
        frame.grid_rowconfigure(1, weight=1)

        ctk.CTkLabel(frame, text="Empresas", font=ctk.CTkFont(size=16, weight="bold")).grid(
            row=0, column=0, sticky="w", padx=5, pady=5
        )

        self.list_emp = tk.Listbox(frame, height=20)
        self.list_emp.grid(row=1, column=0, sticky="nsew", padx=5, pady=5)
        self._refill_empresas_listbox()

        btns = ctk.CTkFrame(frame, fg_color="transparent")
        btns.grid(row=2, column=0, sticky="w", padx=5, pady=5)
        ctk.CTkButton(btns, text="Nueva empresa", command=self.nueva_empresa_window).grid(row=0, column=0, padx=4)
        ctk.CTkButton(btns, text="Editar empresa", command=self.editar_empresa_window).grid(row=0, column=1, padx=4)
        ctk.CTkButton(btns, text="Base Personas", command=self.abrir_personas_empresa).grid(row=0, column=2, padx=4)

    def _refill_empresas_listbox(self):
        if hasattr(self, "list_emp") and self.list_emp.winfo_exists():
            self.list_emp.delete(0, tk.END)
            for e in self.empresas:
                self.list_emp.insert(tk.END, e["nombre"])

    # ---------- CAMBIO APARIENCIA ----------
    def toggle_appearance(self):
        if self.switch_tema.get() == 1:
            ctk.set_appearance_mode("dark")
        else:
            ctk.set_appearance_mode("light")

    def cambiar_tema(self, nuevo_tema):
        # intenta json primero
        if nuevo_tema in CUSTOM_THEME_FILES and os.path.exists(CUSTOM_THEME_FILES[nuevo_tema]):
            ctk.set_default_color_theme(CUSTOM_THEME_FILES[nuevo_tema])
        else:
            ctk.set_default_color_theme(FALLBACK_THEMES.get(nuevo_tema, "dark-blue"))

        guardar_config(db_path=DB_PATH, theme=nuevo_tema)
        # pequeña animación
        self.attributes("-alpha", 0.9)
        self.after(120, lambda: self.attributes("-alpha", 1.0))
        messagebox.showinfo("Tema aplicado", f"Se aplicó el tema: {nuevo_tema}")

    def open_export_folder(self):
        try:
            os.startfile(EXPORT_BASE)
        except Exception:
            messagebox.showinfo(APP_TITLE, f"Carpeta: {EXPORT_BASE}")

    # ---------- helpers de acta ----------
    def _on_tipo_change(self):
        self._actualizar_plantilla_combo()
        self.actualizar_proximo_label()

    def _actualizar_plantilla_combo(self):
        tipo_key = self.tipo_key_actual()
        pls = obtener_plantillas_por_tipo(tipo_key)
        if hasattr(self, "cb_plantilla") and self.cb_plantilla.winfo_exists():
            self.cb_plantilla.configure(values=pls)
            if pls:
                self.cb_plantilla.set(pls[0])
            else:
                self.cb_plantilla.set("")

    def tipo_key_actual(self):
        val = self.cb_tipo.get()
        for k, v in TIPOS_ACTA_FRIENDLY.items():
            if v == val:
                return k
        return "asamblea"

    def actualizar_proximo_label(self):
        if not hasattr(self, "cb_empresa") or not self.cb_empresa.winfo_exists():
            return
        nombre = self.cb_empresa.get().strip()
        if not nombre:
            self.lbl_proximo.configure(text="Próximo número: -")
            return
        empresa = next((e for e in self.empresas if e["nombre"] == nombre), None)
        if not empresa:
            self.lbl_proximo.configure(text="Próximo número: -")
            return
        tipo = self.cb_tipo.get().strip()
        prox = obtener_proximo_numero(empresa, tipo)
        self.lbl_proximo.configure(text=f"Próximo número: {prox}")

    # ---------- ORDEN DEL DÍA ----------
    def editar_orden_window(self):
        win = ctk.CTkToplevel(self)
        win.title("Editar / Crear Orden del día")
        win.geometry("900x700")

        txt = ctk.CTkTextbox(win)
        txt.pack(expand=True, fill="both", padx=10, pady=10)

        archivo = self.cb_orden.get().strip()
        if archivo:
            ruta = os.path.join(ORDENES_DIR, archivo)
            if os.path.exists(ruta):
                with open(ruta, "r", encoding="utf-8") as f:
                    txt.insert("1.0", f.read())

        def guardar():
            contenido = txt.get("1.0", "end").strip()
            if not contenido:
                messagebox.showwarning(APP_TITLE, "El orden está vacío.")
                return
            nombre = simpledialog.askstring("Nombre del archivo", "ej: orden_generica.txt", parent=win)
            if not nombre:
                return
            if not nombre.endswith(".txt"):
                nombre += ".txt"
            ruta = os.path.join(ORDENES_DIR, nombre)
            with open(ruta, "w", encoding="utf-8") as f:
                f.write(contenido)
            self.cb_orden.configure(values=listar_ordenes_dia())
            self.cb_orden.set(nombre)
            win.destroy()
            log_event(f"Orden guardada: {ruta}")

        ctk.CTkButton(win, text="Guardar", command=guardar).pack(pady=5)

    # ---------- FIRMANTES ----------
    def agregar_firmante_window(self):
        nombre_emp = self.cb_empresa.get().strip()
        if not nombre_emp:
            messagebox.showwarning(APP_TITLE, "Seleccioná una empresa primero.")
            return

        personas = cargar_personas(nombre_emp)
        opciones = [f"{p['nombre']} — {p.get('cargo','')} — {p.get('dni','') or ''}" for p in personas]

        win = ctk.CTkToplevel(self)
        win.title("Agregar Firmante")
        win.geometry("520x350")

        ctk.CTkLabel(win, text="Elegir persona existente:").pack(anchor="w", padx=10, pady=(10,2))
        cb_exist = ctk.CTkComboBox(win, values=opciones, width=480)
        cb_exist.pack(padx=10, pady=5)

        ctk.CTkLabel(win, text="o cargar manualmente:").pack(anchor="w", padx=10, pady=(10,2))

        entry_nombre = ctk.CTkEntry(win, placeholder_text="Nombre completo")
        entry_nombre.pack(padx=10, pady=3, fill="x")

        cb_cargo = ctk.CTkComboBox(win, values=PRESET_CARGOS)
        cb_cargo.set("")
        cb_cargo.pack(padx=10, pady=3, fill="x")

        entry_dni = ctk.CTkEntry(win, placeholder_text="DNI / CUIL")
        entry_dni.pack(padx=10, pady=3, fill="x")

        def add():
            sel = cb_exist.get().strip()
            if sel:
                parts = [x.strip() for x in sel.split("—")]
                nombre = parts[0] if len(parts) > 0 else ""
                cargo = parts[1] if len(parts) > 1 else ""
                dni = parts[2] if len(parts) > 2 else ""
                self.firmantes.append({"nombre": nombre, "cargo": cargo, "dni": dni})
                self.list_firmantes.insert(tk.END, f"{nombre} - {cargo} - {dni}")
                win.destroy()
                return

            nombre = entry_nombre.get().strip()
            cargo = cb_cargo.get().strip()
            dni = entry_dni.get().strip()
            if not nombre:
                messagebox.showwarning(APP_TITLE, "Ingresá el nombre del firmante.")
                return
            self.firmantes.append({"nombre": nombre, "cargo": cargo, "dni": dni})
            self.list_firmantes.insert(tk.END, f"{nombre} - {cargo} - {dni}")

            # si no está en personas.xlsx la agregamos con la nueva estructura
            ya = [p["nombre"] for p in personas]
            if nombre not in ya:
                agregar_persona_a_empresa(nombre_emp, {
                    "nombre": nombre,
                    "dni": dni,
                    "cargo": cargo,
                    "tipo_persona": "Firmante",
                })
            win.destroy()

        ctk.CTkButton(win, text="Agregar", command=add).pack(pady=10)

    def editar_firmante_window(self):
        sel = self.list_firmantes.curselection()
        if not sel:
            messagebox.showwarning(APP_TITLE, "Seleccioná un firmante.")
            return
        idx = sel[0]
        f = self.firmantes[idx]

        win = ctk.CTkToplevel(self)
        win.title("Editar firmante")
        win.geometry("500x250")

        entry_nombre = ctk.CTkEntry(win)
        entry_nombre.insert(0, f.get("nombre",""))
        entry_nombre.pack(padx=10, pady=5, fill="x")

        cb_cargo = ctk.CTkComboBox(win, values=PRESET_CARGOS)
        cb_cargo.set(f.get("cargo",""))
        cb_cargo.pack(padx=10, pady=5, fill="x")

        entry_dni = ctk.CTkEntry(win)
        entry_dni.insert(0, f.get("dni",""))
        entry_dni.pack(padx=10, pady=5, fill="x")

        def guardar():
            nombre = entry_nombre.get().strip()
            cargo = cb_cargo.get().strip()
            dni = entry_dni.get().strip()
            if not nombre:
                messagebox.showwarning(APP_TITLE, "El firmante necesita nombre.")
                return
            self.firmantes[idx] = {"nombre": nombre, "cargo": cargo, "dni": dni}
            self.list_firmantes.delete(idx)
            self.list_firmantes.insert(idx, f"{nombre} - {cargo} - {dni}")
            win.destroy()

        ctk.CTkButton(win, text="Guardar", command=guardar).pack(pady=10)

    def eliminar_firmante(self):
        sel = self.list_firmantes.curselection()
        if not sel:
            return
        idx = sel[0]
        if messagebox.askyesno(APP_TITLE, "¿Eliminar firmante?"):
            del self.firmantes[idx]
            self.list_firmantes.delete(idx)

    # ---------- PREVISUALIZAR ----------
    def previsualizar_acta_window(self):
        nombre_empresa = self.cb_empresa.get().strip()
        if not nombre_empresa:
            messagebox.showwarning(APP_TITLE, "Seleccioná una empresa.")
            return
        empresa = next((e for e in self.empresas if e["nombre"] == nombre_empresa), None)
        if not empresa:
            messagebox.showerror(APP_TITLE, "Empresa no encontrada.")
            return

        tipo_key = self.tipo_key_actual()
        plantilla_file = self.cb_plantilla.get().strip()
        numero = obtener_proximo_numero(empresa, tipo_key)

        fecha_str = self.entry_fecha.get().strip()
        try:
            d, m, a = fecha_str.split("/")
            fecha_date = datetime.date(int(a), int(m), int(d))
        except Exception:
            fecha_date = datetime.date.today()

        datos = {
            "numero": numero,
            "dia": fecha_date.day,
            "mes": SPANISH_MONTHS[fecha_date.month - 1],
            "anio": fecha_date.year,
            "hora_asamblea": self.entry_hora_ini.get().strip(),
            "hora_cierre": self.entry_hora_fin.get().strip(),
            "razon_social": empresa["nombre"],
            "domicilio": empresa["domicilio"],
            "presidente": empresa.get("presidente", ""),
            "porcentaje_capital": "",
            "orden_dia": "",
        }

        # orden
        orden_nombre = self.cb_orden.get().strip()
        if orden_nombre:
            ruta = os.path.join(ORDENES_DIR, orden_nombre)
            if os.path.exists(ruta):
                with open(ruta, "r", encoding="utf-8") as f:
                    datos["orden_dia"] = f.read()
            else:
                datos["orden_dia"] = orden_nombre
        else:
            datos["orden_dia"] = "Sin orden del día definido."

        texto_base = DEFAULT_ASAMBLEA_TEMPLATE
        if plantilla_file:
            ruta_sel = os.path.join(PLANTILLAS_DIR, tipo_key, plantilla_file)
            if os.path.exists(ruta_sel):
                texto_base = cargar_plantilla_ruta(ruta_sel)

        datos_plantilla = datos.copy()
        datos_plantilla["firmantes"] = "\n".join([f"{f['nombre']} - {f.get('cargo','')}" for f in self.firmantes])

        try:
            texto_final = texto_base.format(**datos_plantilla)
        except Exception:
            texto_final = texto_base
            for k, v in datos_plantilla.items():
                texto_final = texto_final.replace("{" + k + "}", str(v))

        win = ctk.CTkToplevel(self)
        win.title("Previsualización / edición")
        win.geometry("980x720")

        txt = ctk.CTkTextbox(win)
        txt.pack(expand=True, fill="both", padx=10, pady=10)
        txt.insert("1.0", texto_final)

        def guardar_docx():
            texto_editado = txt.get("1.0", "end").strip()
            archivo = generar_acta_desde_plantilla(
                tipo_key,
                plantilla_file,
                datos,
                empresa,
                self.firmantes,
                texto_previo=texto_editado
            )
            messagebox.showinfo(APP_TITLE, f"Acta guardada en:\n{archivo}")
            # refrescar empresas en UI sin romper combos
            self.empresas = cargar_empresas()
            self._safe_refresh_empresas(nombre_empresa)
            try:
                os.startfile(os.path.dirname(archivo))
            except Exception:
                pass

        ctk.CTkButton(win, text="Guardar DOCX", command=guardar_docx).pack(pady=5)

    # ---------- GENERAR DIRECTO ----------
    def generar_acta_click(self):
        nombre_empresa = self.cb_empresa.get().strip()
        if not nombre_empresa:
            messagebox.showwarning(APP_TITLE, "Seleccioná empresa.")
            return
        empresa = next((e for e in self.empresas if e["nombre"] == nombre_empresa), None)
        if not empresa:
            messagebox.showerror(APP_TITLE, "Empresa no encontrada.")
            return

        tipo_key = self.tipo_key_actual()
        plantilla_file = self.cb_plantilla.get().strip()
        numero = obtener_proximo_numero(empresa, tipo_key)

        fecha_str = self.entry_fecha.get().strip()
        try:
            d, m, a = fecha_str.split("/")
            fecha_date = datetime.date(int(a), int(m), int(d))
        except Exception:
            fecha_date = datetime.date.today()

        datos = {
            "numero": numero,
            "dia": fecha_date.day,
            "mes": SPANISH_MONTHS[fecha_date.month - 1],
            "anio": fecha_date.year,
            "hora_asamblea": self.entry_hora_ini.get().strip(),
            "hora_cierre": self.entry_hora_fin.get().strip(),
            "razon_social": empresa["nombre"],
            "domicilio": empresa["domicilio"],
            "presidente": empresa.get("presidente", ""),
            "porcentaje_capital": "",
            "orden_dia": "",
        }

        orden_nombre = self.cb_orden.get().strip()
        if orden_nombre:
            ruta = os.path.join(ORDENES_DIR, orden_nombre)
            if os.path.exists(ruta):
                with open(ruta, "r", encoding="utf-8") as f:
                    datos["orden_dia"] = f.read()
            else:
                datos["orden_dia"] = orden_nombre
        else:
            datos["orden_dia"] = "Sin orden del día definido."

        try:
            archivo = generar_acta_desde_plantilla(
                tipo_key,
                plantilla_file,
                datos,
                empresa,
                self.firmantes
            )
            messagebox.showinfo(APP_TITLE, f"Acta generada:\n{archivo}")
            self.empresas = cargar_empresas()
            self._safe_refresh_empresas(nombre_empresa)
            try:
                os.startfile(os.path.dirname(archivo))
            except Exception:
                pass
        except Exception as e:
            messagebox.showerror(APP_TITLE, f"Error al generar acta:\n{e}")

    def _safe_refresh_empresas(self, nombre_empresa_seleccionada=""):
        # refresca combo de empresa si sigue vivo
        if hasattr(self, "cb_empresa") and self.cb_empresa.winfo_exists():
            self.cb_empresa.configure(values=[e["nombre"] for e in self.empresas])
            if nombre_empresa_seleccionada:
                self.cb_empresa.set(nombre_empresa_seleccionada)
        # refresca listbox si estás en panel empresas
        self._refill_empresas_listbox()
        # y actualiza el label
        if hasattr(self, "lbl_proximo") and self.lbl_proximo.winfo_exists():
            self.actualizar_proximo_label()

    # ---------- empresas ----------
    def nueva_empresa_window(self):
        win = ctk.CTkToplevel(self)
        win.title("Nueva empresa")
        win.geometry("600x360")

        entries = {}
        campos = [
            ("nombre","Razón social"),
            ("domicilio","Domicilio"),
            ("cuit","CUIT"),
            ("tipo_sociedad","Tipo de sociedad"),
            ("fecha_cierre","Fecha de cierre"),
        ]
        y = 10
        for key, label in campos:
            ctk.CTkLabel(win, text=label+":").place(x=20, y=y)
            e = ctk.CTkEntry(win, width=400)
            e.place(x=160, y=y)
            entries[key] = e
            y += 40

        def guardar():
            datos = {k: e.get().strip() for k, e in entries.items()}
            if not datos["nombre"]:
                messagebox.showwarning(APP_TITLE, "El nombre es obligatorio.")
                return
            agregar_empresa(datos)
            self.empresas = cargar_empresas()
            self._safe_refresh_empresas(datos["nombre"])
            messagebox.showinfo(APP_TITLE, "Empresa creada.")
            win.destroy()

        ctk.CTkButton(win, text="Guardar", command=guardar).place(x=160, y=240)
        ctk.CTkButton(win, text="Cancelar", command=win.destroy).place(x=280, y=240)

    def editar_empresa_window(self):
        nombre_sel = None
        if hasattr(self, "list_emp") and self.list_emp.winfo_exists():
            sel = self.list_emp.curselection()
            if sel:
                nombre_sel = self.list_emp.get(sel[0])

        if not nombre_sel and hasattr(self, "cb_empresa") and self.cb_empresa.winfo_exists():
            nombre_sel = self.cb_empresa.get().strip()

        if not nombre_sel:
            messagebox.showwarning(APP_TITLE, "Seleccioná una empresa.")
            return

        empresa = next((e for e in self.empresas if e["nombre"] == nombre_sel), None)
        if not empresa:
            messagebox.showerror(APP_TITLE, "Empresa no encontrada.")
            return

        win = ctk.CTkToplevel(self)
        win.title("Editar empresa")
        win.geometry("600x360")

        entries = {}
        campos = [
            ("nombre","Razón social"),
            ("domicilio","Domicilio"),
            ("cuit","CUIT"),
            ("tipo_sociedad","Tipo de sociedad"),
            ("fecha_cierre","Fecha de cierre"),
        ]
        y = 10
        for key, label in campos:
            ctk.CTkLabel(win, text=label+":").place(x=20, y=y)
            e = ctk.CTkEntry(win, width=400)
            e.insert(0, empresa.get(key,"") or "")
            e.place(x=160, y=y)
            entries[key] = e
            y += 40

        def guardar():
            wb = load_workbook(DB_PATH)
            ws = wb["Empresas"]
            for row in ws.iter_rows(min_row=2):
                if row[0].value == nombre_sel:
                    for j, (k, _) in enumerate(campos):
                        row[j].value = entries[k].get().strip()
                    break
            wb.save(DB_PATH)
            wb.close()
            self.empresas = cargar_empresas()
            self._safe_refresh_empresas(entries["nombre"].get().strip())
            messagebox.showinfo(APP_TITLE, "Empresa actualizada.")
            win.destroy()

        def abrir_personas():
            ruta = asegurar_personas_existe(nombre_sel)
            try:
                os.startfile(ruta)
            except Exception:
                messagebox.showinfo(APP_TITLE, f"Ruta: {ruta}")

        ctk.CTkButton(win, text="Guardar", command=guardar).place(x=160, y=240)
        ctk.CTkButton(win, text="Base de datos Personas", command=abrir_personas).place(x=240, y=240)
        ctk.CTkButton(win, text="Cerrar", command=win.destroy).place(x=430, y=240)

    def abrir_personas_empresa(self):
        if hasattr(self, "list_emp") and self.list_emp.winfo_exists():
            sel = self.list_emp.curselection()
            if not sel:
                messagebox.showwarning(APP_TITLE, "Seleccioná una empresa.")
                return
            nombre = self.list_emp.get(sel[0])
        else:
            nombre = self.cb_empresa.get().strip()
            if not nombre:
                messagebox.showwarning(APP_TITLE, "Seleccioná una empresa.")
                return
        ruta = asegurar_personas_existe(nombre)
        try:
            os.startfile(ruta)
        except Exception:
            messagebox.showinfo(APP_TITLE, f"Ruta: {ruta}")

    # ---------- editor de plantillas ----------
    def edit_plantillas_window(self):
        win = ctk.CTkToplevel(self)
        win.title("Editar plantillas")
        win.geometry("1100x720")

        # lista de tipos
        frame_left = ctk.CTkFrame(win, width=200)
        frame_left.pack(side="left", fill="y", padx=5, pady=5)
        ctk.CTkLabel(frame_left, text="Tipos de acta").pack(pady=5)
        list_tipos = tk.Listbox(frame_left, height=20)
        list_tipos.pack(expand=True, fill="both", padx=5, pady=5)

        tipo_items = [(k, v) for k, v in TIPOS_ACTA_FRIENDLY.items()]
        for _, v in tipo_items:
            list_tipos.insert(tk.END, v)

        frame_mid = ctk.CTkFrame(win, width=300)
        frame_mid.pack(side="left", fill="y", padx=5, pady=5)
        ctk.CTkLabel(frame_mid, text="Plantillas").pack(pady=5)
        list_pl = tk.Listbox(frame_mid, height=20)
        list_pl.pack(expand=True, fill="both", padx=5, pady=5)

        frame_right = ctk.CTkFrame(win)
        frame_right.pack(side="left", expand=True, fill="both", padx=5, pady=5)
        ctk.CTkLabel(frame_right, text="Contenido").pack(pady=5)
        txt = ctk.CTkTextbox(frame_right)
        txt.pack(expand=True, fill="both", padx=5, pady=5)

        win.selected_tipo = None
        win.selected_ruta = None

        def cargar_plantillas_de_tipo(_=None):
            sel = list_tipos.curselection()
            if not sel:
                return
            idx = sel[0]
            tipo_key = tipo_items[idx][0]
            win.selected_tipo = tipo_key
            list_pl.delete(0, tk.END)
            pls = obtener_plantillas_por_tipo(tipo_key)
            for p in pls:
                list_pl.insert(tk.END, p)
            txt.delete("1.0", "end")
            win.selected_ruta = None

        def cargar_plantilla(_=None):
            sel = list_pl.curselection()
            if not sel:
                return
            idx = sel[0]
            nombre = list_pl.get(idx)
            ruta = os.path.join(PLANTILLAS_DIR, win.selected_tipo, nombre)
            win.selected_ruta = ruta
            if ruta.endswith(".txt"):
                with open(ruta, "r", encoding="utf-8") as f:
                    contenido = f.read()
                txt.delete("1.0", "end")
                txt.insert("1.0", contenido)
            else:
                txt.delete("1.0", "end")
                txt.insert("1.0", "(DOCX: abrir en Word)")

        list_tipos.bind("<<ListboxSelect>>", cargar_plantillas_de_tipo)
        list_pl.bind("<<ListboxSelect>>", cargar_plantilla)

        btn_frame = ctk.CTkFrame(win)
        btn_frame.pack(side="bottom", fill="x", pady=5)

        def guardar():
            ruta = getattr(win, "selected_ruta", None)
            if not ruta:
                messagebox.showwarning(APP_TITLE, "No hay plantilla seleccionada.")
                return
            if ruta.endswith(".txt"):
                contenido = txt.get("1.0", "end").strip()
                guardar_plantilla_ruta(ruta, contenido)
                messagebox.showinfo(APP_TITLE, "Plantilla guardada.")
            else:
                messagebox.showinfo(APP_TITLE, "Es DOCX. Abrilo en Word.")

        def agregar():
            tipo_key = getattr(win, "selected_tipo", None)
            if not tipo_key:
                messagebox.showwarning(APP_TITLE, "Seleccioná un tipo primero.")
                return
            nombre = simpledialog.askstring("Nueva plantilla", "Nombre (sin extensión):", parent=win)
            if not nombre:
                return
            ruta = os.path.join(PLANTILLAS_DIR, tipo_key, nombre + ".txt")
            if os.path.exists(ruta):
                messagebox.showwarning(APP_TITLE, "Ya existe.")
                return
            with open(ruta, "w", encoding="utf-8") as f:
                f.write(DEFAULT_ASAMBLEA_TEMPLATE)
            list_pl.insert(tk.END, os.path.basename(ruta))
            messagebox.showinfo(APP_TITLE, "Plantilla creada.")

        def abrir_word():
            ruta = getattr(win, "selected_ruta", None)
            if not ruta:
                return
            try:
                os.startfile(ruta)
            except Exception:
                messagebox.showinfo(APP_TITLE, f"Ruta: {ruta}")

        ctk.CTkButton(btn_frame, text="Guardar", command=guardar).pack(side="left", padx=5)
        ctk.CTkButton(btn_frame, text="Agregar", command=agregar).pack(side="left", padx=5)
        ctk.CTkButton(btn_frame, text="Abrir en Word", command=abrir_word).pack(side="left", padx=5)
        ctk.CTkButton(btn_frame, text="Cerrar", command=win.destroy).pack(side="right", padx=5)


# ------------------ MAIN ------------------
if __name__ == "__main__":
    try:
        app = App()
        app.mainloop()
    except Exception as e:
        try:
            messagebox.showerror(APP_TITLE, f"Error crítico al iniciar la aplicación:\n{e}")
        except Exception:
            print("Error crítico al iniciar la aplicación:", e)
