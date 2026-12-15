import difflib
import io
import math
import re
import unicodedata
from datetime import datetime
import pandas as pd
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

st.set_page_config(
    page_title="Generador de Reportes - CEAA",
    page_icon="📄",
    layout="wide"
)

# ---------------------------------------------------------
# 0. CATÁLOGO OFICIAL DE LOS 84 MUNICIPIOS DE HIDALGO
# ---------------------------------------------------------
MUNICIPIOS_84 = [
    "Acatlán", "Acaxochitlán", "Actopan", "Agua Blanca de Iturbide", "Ajacuba",
    "Alfajayucan", "Almoloya", "Apan", "Atitalaquia", "Atlapexco",
    "Atotonilco de Tula", "Atotonilco el Grande", "Calnali", "Cardonal", "Chapantongo",
    "Chapulhuacán", "Chilcuautla", "Cuautepec de Hinojosa", "El Arenal", "Eloxochitlán",
    "Emiliano Zapata", "Epazoyucan", "Francisco I. Madero", "Huasca de Ocampo", "Huautla",
    "Huazalingo", "Huehuetla", "Huejutla de Reyes", "Huichapan", "Ixmiquilpan",
    "Jacala de Ledezma", "Jaltocán", "Juárez Hidalgo", "La Misión", "Lolotla",
    "Metepec", "Metztitlán", "Mineral de la Reforma", "Mineral del Chico", "Mineral del Monte",
    "Mixquiahuala de Juárez", "Molango de Escamilla", "Nicolás Flores", "Nopala de Villagrán", "Omitlán de Juárez",
    "Pachuca de Soto", "Pacula", "Pisaflores", "Progreso de Obregón", "San Agustín Metzquititlán",
    "San Agustín Tlaxiaca", "San Bartolo Tutotepec", "San Felipe Orizatlán", "San Salvador", "Santiago de Anaya",
    "Santiago Tulantepec de Lugo Guerrero", "Singuilucan", "Tasquillo", "Tecozautla", "Tenango de Doria",
    "Tepeapulco", "Tepehuacán de Guerrero", "Tepeji del Río de Ocampo", "Tepetitlán", "Tetepango",
    "Tezontepec de Aldama", "Tianguistengo", "Tizayuca", "Tlahuelilpan", "Tlahuiltepa",
    "Tlanalapa", "Tlanchinol", "Tlaxcoapan", "Tolcayuca", "Tula de Allende",
    "Tulancingo de Bravo", "Villa de Tezontepec", "Xochiatipan", "Xochicoatlán", "Yahualica",
    "Zacualtipán de Ángeles", "Zapotlán de Juárez", "Zempoala", "Zimapán"
]

# ---------------------------------------------------------
# 1. UTILIDADES DE NORMALIZACIÓN Y LIMPIEZA
# ---------------------------------------------------------
def limpiar_celda_texto(valor):
    """Convierte cualquier valor de celda a texto limpio, evitando errores con vacíos o booleanos."""
    if valor is None or pd.isna(valor) or isinstance(valor, bool):
        return ""
    texto = str(valor).strip()
    return "" if texto.lower() in ("nan", "none", "nat") else texto

def normalizar_texto(texto):
    s = limpiar_celda_texto(texto).upper()
    if not s:
        return ""
    s = "".join(c for c in unicodedata.normalize("NFD", s) if unicodedata.category(c) != "Mn")
    s = re.sub(r"[^A-Z0-9\s]", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s

# Diccionario de búsqueda ordenado de mayor a menor longitud para evitar coincidencias parciales
ALIAS_MUNICIPIOS = [(normalizar_texto(m), m) for m in MUNICIPIOS_84] + [
    ("PACHUCA", "Pachuca de Soto"),
    ("TULA", "Tula de Allende"),
    ("TULANCINGO", "Tulancingo de Bravo"),
    ("SANTIAGO TULANTEPEC", "Santiago Tulantepec de Lugo Guerrero"),
    ("TEPEJI DEL RIO", "Tepeji del Río de Ocampo"),
    ("AGUA BLANCA", "Agua Blanca de Iturbide"),
    ("MIXQUIAHUALA", "Mixquiahuala de Juárez"),
    ("NOPALA", "Nopala de Villagrán"),
    ("ZACUALTIPAN", "Zacualtipán de Ángeles"),
    ("JACALA", "Jacala de Ledezma"),
    ("MOLANGO", "Molango de Escamilla"),
    ("OMITLAN", "Omitlán de Juárez"),
    ("SAN AGUSTIN METZQUITITLAN", "San Agustín Metzquititlán"),
]
ALIAS_MUNICIPIOS.sort(key=lambda x: len(x[0]), reverse=True)

def rescatar_ubicacion_desde_obra(obra_limpia):
    """Nivel 4: Extrae localidad y/o municipio directamente del texto del proyecto."""
    obra_up = limpiar_celda_texto(obra_limpia).upper()
    obra_n = normalizar_texto(obra_limpia)
    if not obra_n:
        return "n/a"

    mun_encontrado = ""
    for alias_n, nombre_oficial in ALIAS_MUNICIPIOS:
        if re.search(rf"\b{re.escape(alias_n)}\b", obra_n):
            mun_encontrado = nombre_oficial
            break

    loc_encontrada = ""
    m_loc = re.search(
        r"\b(?:EN\s+LA\s+)?LOCALIDAD\s+(?:DE\s+|DEL\s+)?([A-ZÁÉÍÓÚÑ0-9\s]+?)(?=\s*(?:,|\(|-|EN\s+EL\s+MUNICIPIO|MUNICIPIO\s+DE|HIDALGO|HGO|$))",
        obra_up
    )
    if m_loc:
        candidato = m_loc.group(1).strip().title()
        if normalizar_texto(candidato) != normalizar_texto(mun_encontrado):
            loc_encontrada = candidato
    elif re.search(r"\bCABECERA\s+MUNICIPAL\b", obra_n):
        loc_encontrada = "Cabecera Municipal"

    return formatear_localidad(loc_encontrada, mun_encontrado)

def limpiar_obra(texto):
    s = limpiar_celda_texto(texto)
    if not s:
        return ""
    # Quita prefijos como "2026/FOFIR-00877 - " o "2026/FOFIR - - "
    limpio = re.sub(r"^\d{4}/[A-Za-z0-9]+\s*-\s*(?:\d+\s*-\s*|-\s*)", "", s)
    return limpio.strip()

def extraer_clave_obra(texto):
    s = limpiar_celda_texto(texto)
    if not s:
        return ""
    m = re.match(r"^(\d{4}/[A-Za-z0-9]+-\d+)", s)
    return m.group(1).upper() if m else ""

def extraer_expediente_base(exp):
    s = limpiar_celda_texto(exp)
    if not s:
        return ""
    m = re.match(r"^([A-Za-z0-9]+/\d{2}/\d{2}-\d{4})", s)
    return m.group(1).upper() if m else ""

def extraer_importe(valor):
    if valor is None or pd.isna(valor) or isinstance(valor, bool):
        return 0.0
    if isinstance(valor, (int, float)):
        return float(valor)
    numeros = re.findall(r"[\d,]+\.\d+", str(valor))
    for n in numeros:
        num = float(n.replace(",", ""))
        if num > 0:
            return num
    return 0.0

def limpiar_movimiento(texto):
    s = limpiar_celda_texto(texto)
    return s.split("/")[0].strip() if s else ""

def separar_estado(texto):
    s = limpiar_celda_texto(texto)
    if not s:
        return "", "", ""
    match = re.match(r"^(.*?)\s+(\d{2}/\d{2}/\d{4})\s+(\d{2}:\d{2}:\d{2})$", s)
    if match:
        return match.group(1).strip(), match.group(2), match.group(3)
    return s, "", ""

def separar_fecha_hora(valor):
    if valor is None or pd.isna(valor) or isinstance(valor, bool):
        return "", ""
    if isinstance(valor, (pd.Timestamp, datetime)):
        return valor.strftime("%d/%m/%Y"), valor.strftime("%H:%M:%S")
    partes = limpiar_celda_texto(valor).split(" ")
    fecha = partes[0] if len(partes) > 0 else ""
    hora = partes[1] if len(partes) > 1 else ""
    return fecha, hora

def formatear_localidad(loc, mun):
    l_str = limpiar_celda_texto(loc)
    m_str = limpiar_celda_texto(mun)
    if not l_str and not m_str:
        return "n/a"
    if l_str and not m_str:
        return l_str
    if m_str and not l_str:
        return m_str
    if normalizar_texto(l_str) == normalizar_texto(m_str):
        return l_str
    return f"{l_str}, {m_str}"

def inferir_instancia(programa, movimiento):
    prog_n = normalizar_texto(programa)
    mov_n = normalizar_texto(movimiento)
    if "DGP" in mov_n:
        return "Programación"
    if "VAGUADA" in prog_n and ("1ER" in prog_n or "3ER" in prog_n):
        return "Programación"
    return "Programación"

# ---------------------------------------------------------
# 2. CARGA Y MOTOR DE CRUCE (4 NIVELES)
# ---------------------------------------------------------
def cargar_catalogo_obras(archivo_bd):
    xls = pd.ExcelFile(archivo_bd)
    hojas_objetivo = [h for h in ["SIDET", "SIDET_2"] if h in xls.sheet_names]
    if not hojas_objetivo:
        hojas_objetivo = [xls.sheet_names[0]]

    frames = []
    for h in hojas_objetivo:
        df_h = pd.read_excel(archivo_bd, sheet_name=h)
        if "NOMBRE DEL PROYECTO" in df_h.columns:
            df_h = df_h[df_h["NOMBRE DEL PROYECTO"].notna()].copy()
            frames.append(df_h)

    if not frames:
        raise ValueError(
            "El archivo de Base de Datos de Obras no contiene la columna 'NOMBRE DEL PROYECTO' en las hojas SIDET."
        )

    df_cat = pd.concat(frames, ignore_index=True)
    catalogo = []

    for _, r in df_cat.iterrows():
        exp_base = extraer_expediente_base(r.get("EXPEDIENTE TÉCNICO"))
        clave = (
            extraer_clave_obra(r.get("CLAVE DE OBRA"))
            or extraer_clave_obra(r.get("CLAVE DE OBRA.1"))
            or extraer_clave_obra(r.get("CLAVE DE OBRA.2"))
        )

        nombre_raw = r.get("NOMBRE DEL PROYECTO") if pd.notna(r.get("NOMBRE DEL PROYECTO")) else r.get("NOMBRE DE LA OBRA")
        nombre_norm = normalizar_texto(limpiar_obra(nombre_raw))

        programa = limpiar_celda_texto(r.get("PROGRAMA")) or limpiar_celda_texto(r.get("PROGRAMA.1"))
        localidad_fmt = formatear_localidad(r.get("LOCALIDAD"), r.get("MUNICIPIO"))

        score = sum(bool(x) for x in [exp_base, clave, programa, localidad_fmt != "n/a"])
        catalogo.append({
            "exp_base": exp_base,
            "clave": clave,
            "nombre_norm": nombre_norm,
            "localidad": localidad_fmt,
            "programa": programa,
            "score": score,
        })

    catalogo.sort(key=lambda x: x["score"], reverse=True)
    return catalogo

def buscar_en_catalogo(exp_base, clave, obra_limpia, catalogo):
    loc_res = "n/a"
    prog_res = ""
    etiqueta = ""

    if catalogo:
        # Nivel 1: Expediente Técnico Raíz exacto
        if exp_base:
            for item in catalogo:
                if item["exp_base"] and item["exp_base"] == exp_base:
                    loc_res, prog_res, etiqueta = item["localidad"], item["programa"], "🟢 Exacto (Exp.)"
                    break

        # Nivel 2: Clave de Obra exacta
        if not etiqueta and clave:
            for item in catalogo:
                if item["clave"] and item["clave"] == clave:
                    loc_res, prog_res, etiqueta = item["localidad"], item["programa"], "🟢 Exacto (Clave)"
                    break

        # Nivel 3: Similitud de Nombre del Proyecto (>= 0.85)
        if not etiqueta:
            obra_norm = normalizar_texto(obra_limpia)
            if obra_norm:
                mejor_item = None
                mejor_ratio = 0.0
                for item in catalogo:
                    if not item["nombre_norm"]:
                        continue
                    ratio = difflib.SequenceMatcher(None, obra_norm, item["nombre_norm"]).ratio()
                    if ratio > mejor_ratio:
                        mejor_ratio = ratio
                        mejor_item = item
                if mejor_item and mejor_ratio >= 0.85:
                    loc_res = mejor_item["localidad"]
                    prog_res = mejor_item["programa"]
                    etiqueta = f"🟡 Nombre ({int(mejor_ratio*100)}%)"

    # Nivel 4: Rescate textual desde el nombre de la Obra si localidad quedó vacía / n/a
    if loc_res == "n/a":
        loc_texto = rescatar_ubicacion_desde_obra(obra_limpia)
        if loc_texto != "n/a":
            loc_res = loc_texto
            if etiqueta:
                etiqueta += " + Loc. texto"
            else:
                etiqueta = "🔵 Rescate texto"

    if not etiqueta:
        etiqueta = "🔴 Manual" if catalogo else "🔴 Sin BD"

    return loc_res, prog_res, etiqueta

# ---------------------------------------------------------
# 3. PROCESAMIENTO PRINCIPAL SIFAP + CRUCE
# ---------------------------------------------------------
def procesar_sifap(df_raw, catalogo):
    columnas_requeridas = ["Folio", "Obra", "Tipo de Movimiento"]
    faltantes = [c for c in columnas_requeridas if c not in df_raw.columns]
    if faltantes:
        raise ValueError(
            f"La hoja seleccionada no parece ser del SIFAP (faltan las columnas: {', '.join(faltantes)})."
        )

    df_valido = df_raw[df_raw["Folio"].notna()].copy()
    registros = []

    for idx, row in df_valido.iterrows():
        fecha_reg, hora_reg = separar_fecha_hora(row.get("Fecha Registro"))
        est_txt, est_fecha, est_hora = separar_estado(row.get("Estado de Solicitud"))
        fecha_acuse, hora_acuse = separar_fecha_hora(row.get("Fecha de Acuse"))

        obra_raw = row.get("Obra")
        obra_limpia = limpiar_obra(obra_raw)
        clave_obra = extraer_clave_obra(obra_raw)
        exp_val = limpiar_celda_texto(row.get("Id_Expediente_Val"))
        exp_base = extraer_expediente_base(exp_val)
        movimiento = limpiar_movimiento(row.get("Tipo de Movimiento"))

        loc_match, prog_match, estado_cruce = buscar_en_catalogo(exp_base, clave_obra, obra_limpia, catalogo)

        registros.append({
            "Incluir": True,
            "Cruce BD": estado_cruce,
            "Cvo.": len(registros) + 1,
            "Folio": limpiar_celda_texto(row.get("Folio")),
            "Clave de obra": exp_val,
            "Fecha Registro": fecha_reg,
            "Hora de Registro": hora_reg,
            "Obra": obra_limpia,
            "CRI (Rubro de Ingreso)": limpiar_celda_texto(row.get("Rubro de Ingreso")),
            "Importe": extraer_importe(row.get("Importe")),
            "Tipo de Movimiento": movimiento,
            "Estado de Solicitud": est_txt,
            "Fecha de Estado de solicitud": est_fecha,
            "Hora de Estado de solicitud": est_hora,
            "Instancia en Turno": inferir_instancia(prog_match, movimiento),
            "Localidad": loc_match,
            "Programa de la Obra/Acción": prog_match,
            "Oficio de Obra": limpiar_celda_texto(row.get("Oficio de Obra")),
            "Fecha de Acuse": fecha_acuse,
            "Hora de Acuse": hora_acuse,
        })
    return pd.DataFrame(registros)

# ---------------------------------------------------------
# 4. GENERACIÓN DE EXCEL: REPORTE FINAL (LISTO PARA IMPRIMIR)
# ---------------------------------------------------------
def generar_reporte_excel(df_editado, fecha_reporte, anio_inversion):
    wb = Workbook()
    ws = wb.active
    ws.title = fecha_reporte.strftime("%d-%m-%Y")

    font_titulo = Font(name="Montserrat", size=18, bold=True, color="000000")
    font_seccion = Font(name="Montserrat", size=14, bold=True, color="000000")
    font_header = Font(name="Montserrat", size=10, bold=True, color="FFFFFF")
    font_celda = Font(name="Montserrat", size=10, bold=False, color="000000")
    font_celda_bold = Font(name="Montserrat", size=10, bold=True, color="000000")
    font_tipo = Font(name="Montserrat", size=9, bold=False, color="000000")

    fill_dorado = PatternFill(start_color="B38E5D", end_color="B38E5D", fill_type="solid")
    thin = Side(border_style="thin", color="000000")
    borde = Border(left=thin, right=thin, top=thin, bottom=thin)

    align_center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    align_left = Alignment(horizontal="left", vertical="center", wrap_text=True)
    align_right = Alignment(horizontal="right", vertical="center")
    formato_moneda = '_-"$"* #,##0.00_-;\\-"$"* #,##0.00_-;_-"$"* "-"??_-;_-@_-'

    titulos = [
        (2, "Comisión Estatal del Agua y Alcantarillado"),
        (3, f"Inversión {anio_inversion}"),
        (4, "Folios de solicitud de oficios de autorización pendientes"),
    ]
    for fila_t, texto in titulos:
        ws.merge_cells(start_row=fila_t, start_column=2, end_row=fila_t, end_column=8)
        celda = ws.cell(row=fila_t, column=2, value=texto)
        celda.font = font_titulo
        celda.alignment = align_center
        ws.row_dimensions[fila_t].height = 24

    secciones = [
        {
            "clave": "Programación",
            "titulo": "PROGRAMACIÓN",
            "headers": ["No.", "Proyecto", "Localidad", "Programa", "Monto", "Tipo de Oficio", "Folio"],
        },
        {
            "clave": "Coordinación",
            "titulo": "Coordinación de Planeación Financiera",
            "headers": ["No.", "Proyecto", "Clasificación", "Programa", "Monto", "Tipo de Oficio", "Folio/Oficio"],
        },
        {
            "clave": "SIPDUS",
            "titulo": "SIPDUS",
            "headers": ["No.", "Proyecto", "Localidad", "Programa", "Monto", "Tipo de Oficio", "No. de Folio"],
        },
    ]

    df_activos = df_editado[df_editado["Incluir"] == True].copy()
    fila_actual = 6

    for sec in secciones:
        ws.merge_cells(start_row=fila_actual, start_column=2, end_row=fila_actual, end_column=8)
        c_sec = ws.cell(row=fila_actual, column=2, value=sec["titulo"])
        c_sec.font = font_seccion
        c_sec.alignment = align_center
        for col in range(2, 9):
            ws.cell(row=fila_actual, column=col).border = borde
        ws.row_dimensions[fila_actual].height = 22
        fila_actual += 1

        for idx_h, h_text in enumerate(sec["headers"], start=2):
            c_h = ws.cell(row=fila_actual, column=idx_h, value=h_text)
            c_h.font = font_header
            c_h.fill = fill_dorado
            c_h.alignment = align_center
            c_h.border = borde
        ws.row_dimensions[fila_actual].height = 28
        fila_actual += 1

        sub_df = df_activos[df_activos["Instancia en Turno"] == sec["clave"]]
        for num, (_, r) in enumerate(sub_df.iterrows(), start=1):
            proyecto = limpiar_celda_texto(r["Obra"])
            localidad = limpiar_celda_texto(r["Localidad"]) or "n/a"
            programa = limpiar_celda_texto(r["Programa de la Obra/Acción"])
            monto = float(r["Importe"]) if pd.notna(r["Importe"]) else 0.0
            tipo_oficio = limpiar_celda_texto(r["Tipo de Movimiento"])
            folio = limpiar_celda_texto(r["Folio"])

            valores = [num, proyecto, localidad, programa, monto, tipo_oficio, folio]
            for idx_v, val in enumerate(valores, start=2):
                c = ws.cell(row=fila_actual, column=idx_v, value=val)
                c.border = borde
                if idx_v == 3:
                    c.font = font_celda
                    c.alignment = align_left
                elif idx_v == 6:
                    c.font = font_celda
                    c.alignment = align_right
                    c.number_format = formato_moneda
                elif idx_v == 7:
                    c.font = font_tipo
                    c.alignment = align_center
                elif idx_v == 8:
                    c.font = font_celda_bold
                    c.alignment = align_center
                else:
                    c.font = font_celda
                    c.alignment = align_center

            lineas = max(2, math.ceil(len(proyecto) / 42))
            ws.row_dimensions[fila_actual].height = max(32, lineas * 15)
            fila_actual += 1

        fila_actual += 2

    anchos = {"A": 3, "B": 7, "C": 46, "D": 20, "E": 22, "F": 17, "G": 18, "H": 13}
    for col_letra, ancho in anchos.items():
        ws.column_dimensions[col_letra].width = ancho

    ws.page_setup.orientation = ws.ORIENTATION_PORTRAIT
    ws.page_setup.paperSize = ws.PAPERSIZE_LETTER
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0

    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return buffer

def generar_bd_excel(df_editado):
    buffer = io.BytesIO()
    df_export = df_editado.drop(columns=["Incluir", "Cruce BD"], errors="ignore")
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df_export.to_excel(writer, index=False, sheet_name="BD")
        ws = writer.sheets["BD"]
        for i, col in enumerate(df_export.columns, start=1):
            ws.column_dimensions[get_column_letter(i)].width = max(15, min(len(col) + 6, 45))
    buffer.seek(0)
    return buffer

# ---------------------------------------------------------
# 5. INTERFAZ STREAMLIT
# ---------------------------------------------------------
st.title("📄 Generador de Reportes de Oficios de Autorización")
st.caption("Sube el archivo del SIFAP y opcionalmente la Base de Datos de Obras y Acciones para autocompletar Localidad y Programa.")

col_up1, col_up2, col_cfg = st.columns([2, 2, 1])
with col_up1:
    archivo_sifap = st.file_uploader("1️⃣ Archivo del SIFAP (.xlsx)", type=["xlsx"])
with col_up2:
    archivo_bd = st.file_uploader("2️⃣ BD Obras y Acciones (.xlsm / .xlsx) [Opcional]", type=["xlsm", "xlsx"])
with col_cfg:
    fecha_rep = st.date_input("Fecha del reporte", value=datetime.now())
    anio_inv = st.text_input("Año de inversión", value=str(fecha_rep.year))

if archivo_sifap is not None:
    try:
        xls = pd.ExcelFile(archivo_sifap)
        hoja_default = "SIFAP" if "SIFAP" in xls.sheet_names else xls.sheet_names[0]
        hoja_sel = st.selectbox("Hoja de origen del SIFAP", xls.sheet_names, index=xls.sheet_names.index(hoja_default))

        catalogo = []
        if archivo_bd is not None:
            try:
                catalogo = cargar_catalogo_obras(archivo_bd)
            except Exception as err_bd:
                st.warning(f"⚠️ No se pudo leer el archivo de Obras y Acciones: {err_bd}. Se aplicará rescate desde el texto de las obras.")

        df_raw = pd.read_excel(archivo_sifap, sheet_name=hoja_sel)
        df_limpio = procesar_sifap(df_raw, catalogo)

        exactos = df_limpio["Cruce BD"].str.startswith("🟢").sum()
        similares = df_limpio["Cruce BD"].str.startswith("🟡").sum()
        rescate_txt = df_limpio["Cruce BD"].str.startswith("🔵").sum()
        manuales = df_limpio["Cruce BD"].str.startswith("🔴").sum()
        st.success(
            f"Procesamiento completado: **{exactos}** exactos en BD, **{similares}** por nombre en BD, "
            f"**{rescate_txt}** rescatados del texto de la obra y **{manuales}** para revisión manual."
        )

        st.subheader("3. Valida y ajusta los registros antes de exportar")
        st.info("Revisa las filas marcadas en **🟡 Nombre**, **🔵 Rescate texto** o **🔴 Manual**, asigna la **Instancia en Turno** y desmarca lo que no deba incluirse.")

        cols_editor = [
            "Incluir", "Cruce BD", "Folio", "Instancia en Turno", "Obra", "Localidad",
            "Programa de la Obra/Acción", "Importe", "Tipo de Movimiento", "Estado de Solicitud"
        ]

        df_editado_vista = st.data_editor(
            df_limpio[cols_editor],
            use_container_width=True,
            num_rows="fixed",
            hide_index=True,
            column_config={
                "Incluir": st.column_config.CheckboxColumn("Incluir", default=True),
                "Cruce BD": st.column_config.TextColumn("Cruce BD", disabled=True),
                "Folio": st.column_config.TextColumn("Folio", disabled=True),
                "Instancia en Turno": st.column_config.SelectboxColumn(
                    "Instancia en Turno",
                    options=["Programación", "Coordinación", "SIPDUS"],
                    required=True,
                ),
                "Obra": st.column_config.TextColumn("Proyecto / Obra", width="large"),
                "Localidad": st.column_config.TextColumn("Localidad / Clasificación"),
                "Programa de la Obra/Acción": st.column_config.TextColumn("Programa"),
                "Importe": st.column_config.NumberColumn("Monto", format="$ %.2f"),
                "Tipo de Movimiento": st.column_config.TextColumn("Tipo de Oficio"),
                "Estado de Solicitud": st.column_config.TextColumn("Estado", disabled=True),
            },
        )

        df_final = df_limpio.copy()
        for col in cols_editor:
            df_final[col] = df_editado_vista[col]

        st.divider()
        st.subheader("4. Descargar archivos")

        c_btn1, c_btn2 = st.columns(2)
        with c_btn1:
            excel_reporte = generar_reporte_excel(df_final, fecha_rep, anio_inv)
            st.download_button(
                label="📥 Descargar Reporte.xlsx (Listo para imprimir)",
                data=excel_reporte,
                file_name=f"Reporte_{fecha_rep.strftime('%d-%m-%Y')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                use_container_width=True,
            )
        with c_btn2:
            excel_bd = generar_bd_excel(df_final)
            st.download_button(
                label="📊 Descargar BD_Limpia.xlsx",
                data=excel_bd,
                file_name=f"BD_Limpia_{fecha_rep.strftime('%d-%m-%Y')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )

    except ValueError as ve:
        st.warning(f"⚠️ {ve}")
    except Exception:
        st.error(
            "⚠️ No fue posible procesar el archivo cargado. Por favor verifica que:\n"
            "1. El archivo **1️⃣ Archivo del SIFAP** sea el exportado directamente del sistema SIFAP (`.xlsx`).\n"
            "2. Hayas elegido la pestaña correcta en el selector **Hoja de origen del SIFAP**.\n"
            "3. El archivo no esté protegido con contraseña ni dañado."
        )
