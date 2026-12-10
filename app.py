import io
import math
import re
from datetime import datetime
import pandas as pd
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

st.set_page_config(
    page_title="Generador de Reportes - CEAA",
    page_icon="📊",
    layout="wide"
)

# ---------------------------------------------------------
# 1. FUNCIONES DE LIMPIEZA (SIFAP -> BD)
# ---------------------------------------------------------
def limpiar_obra(texto):
    if pd.isna(texto):
        return ""
    texto = str(texto).strip()
    # Quita prefijos como "2026/FOFIR-00877 - " o "2026/FOFIR - - "
    limpio = re.sub(r"^\d{4}/[A-Za-z0-9]+\s*-\s*(?:\d+\s*-\s*|-\s*)", "", texto)
    return limpio.strip()

def extraer_importe(valor):
    if pd.isna(valor):
        return 0.0
    if isinstance(valor, (int, float)):
        return float(valor)
    # Busca montos en cadenas como "A: 3,715,467.09 R: 0.00" o "A: 0.00 R: 384.69"
    numeros = re.findall(r"[\d,]+\.\d+", str(valor))
    for n in numeros:
        num = float(n.replace(",", ""))
        if num > 0:
            return num
    return 0.0

def limpiar_movimiento(texto):
    if pd.isna(texto):
        return ""
    return str(texto).split("/")[0].strip()

def separar_estado(texto):
    if pd.isna(texto):
        return "", "", ""
    texto = str(texto).strip()
    match = re.match(r"^(.*?)\s+(\d{2}/\d{2}/\d{4})\s+(\d{2}:\d{2}:\d{2})$", texto)
    if match:
        return match.group(1).strip(), match.group(2), match.group(3)
    return texto, "", ""

def separar_fecha_hora(valor):
    if pd.isna(valor):
        return "", ""
    if isinstance(valor, (pd.Timestamp, datetime)):
        return valor.strftime("%d/%m/%Y"), valor.strftime("%H:%M:%S")
    partes = str(valor).strip().split(" ")
    fecha = partes[0] if len(partes) > 0 else ""
    hora = partes[1] if len(partes) > 1 else ""
    return fecha, hora

def procesar_sifap(df_raw):
    registros = []
    for idx, row in df_raw.iterrows():
        fecha_reg, hora_reg = separar_fecha_hora(row.get("Fecha Registro"))
        est_txt, est_fecha, est_hora = separar_estado(row.get("Estado de Solicitud"))
        fecha_acuse, hora_acuse = separar_fecha_hora(row.get("Fecha de Acuse"))

        registros.append({
            "Incluir": True,
            "Cvo.": idx + 1,
            "Folio": str(row.get("Folio", "")).strip(),
            "Clave de obra": str(row.get("Id_Expediente_Val", "")).strip() if pd.notna(row.get("Id_Expediente_Val")) else "",
            "Fecha Registro": fecha_reg,
            "Hora de Registro": hora_reg,
            "Obra": limpiar_obra(row.get("Obra")),
            "CRI (Rubro de Ingreso)": str(row.get("Rubro de Ingreso", "")).strip() if pd.notna(row.get("Rubro de Ingreso")) else "",
            "Importe": extraer_importe(row.get("Importe")),
            "Tipo de Movimiento": limpiar_movimiento(row.get("Tipo de Movimiento")),
            "Estado de Solicitud": est_txt,
            "Fecha de Estado de solicitud": est_fecha,
            "Hora de Estado de solicitud": est_hora,
            "Instancia en Turno": "Programación",
            "Localidad": "",
            "Programa de la Obra/Acción": "",
            "Oficio de Obra": str(row.get("Oficio de Obra", "")).strip() if pd.notna(row.get("Oficio de Obra")) else "",
            "Fecha de Acuse": fecha_acuse,
            "Hora de Acuse": hora_acuse,
        })
    return pd.DataFrame(registros)

# ---------------------------------------------------------
# 2. GENERACIÓN DE EXCEL: REPORTE FINAL (LISTO PARA IMPRIMIR)
# ---------------------------------------------------------
def generar_reporte_excel(df_editado, fecha_reporte, anio_inversion):
    wb = Workbook()
    ws = wb.active
    ws.title = fecha_reporte.strftime("%d-%m-%Y")

    # Estilos exactos del formato oficial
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

    # Encabezado principal (B2:H4)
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

    # Configuración de las 3 secciones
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
        # Título de sección
        ws.merge_cells(start_row=fila_actual, start_column=2, end_row=fila_actual, end_column=8)
        c_sec = ws.cell(row=fila_actual, column=2, value=sec["titulo"])
        c_sec.font = font_seccion
        c_sec.alignment = align_center
        for col in range(2, 9):
            ws.cell(row=fila_actual, column=col).border = borde
        ws.row_dimensions[fila_actual].height = 22
        fila_actual += 1

        # Encabezados de tabla
        for idx_h, h_text in enumerate(sec["headers"], start=2):
            c_h = ws.cell(row=fila_actual, column=idx_h, value=h_text)
            c_h.font = font_header
            c_h.fill = fill_dorado
            c_h.alignment = align_center
            c_h.border = borde
        ws.row_dimensions[fila_actual].height = 28
        fila_actual += 1

        # Filas de datos filtradas por instancia
        sub_df = df_activos[df_activos["Instancia en Turno"] == sec["clave"]]
        for num, (_, r) in enumerate(sub_df.iterrows(), start=1):
            proyecto = str(r["Obra"] or "").strip()
            localidad = str(r["Localidad"] or "").strip() or "n/a"
            programa = str(r["Programa de la Obra/Acción"] or "").strip()
            monto = float(r["Importe"]) if pd.notna(r["Importe"]) else 0.0
            tipo_oficio = str(r["Tipo de Movimiento"] or "").strip()
            folio = str(r["Folio"] or "").strip()

            valores = [num, proyecto, localidad, programa, monto, tipo_oficio, folio]
            for idx_v, val in enumerate(valores, start=2):
                c = ws.cell(row=fila_actual, column=idx_v, value=val)
                c.border = borde
                if idx_v == 3:  # Proyecto
                    c.font = font_celda
                    c.alignment = align_left
                elif idx_v == 6:  # Monto
                    c.font = font_celda
                    c.alignment = align_right
                    c.number_format = formato_moneda
                elif idx_v == 7:  # Tipo de Oficio
                    c.font = font_tipo
                    c.alignment = align_center
                elif idx_v == 8:  # Folio
                    c.font = font_celda_bold
                    c.alignment = align_center
                else:
                    c.font = font_celda
                    c.alignment = align_center

            # Altura dinámica según longitud del nombre del proyecto
            lineas = max(2, math.ceil(len(proyecto) / 42))
            ws.row_dimensions[fila_actual].height = max(32, lineas * 15)
            fila_actual += 1

        # Espacio en blanco entre secciones
        fila_actual += 2

    # Anchos de columna iguales a Reporte.xlsx
    anchos = {"A": 3, "B": 7, "C": 46, "D": 18, "E": 18, "F": 17, "G": 16, "H": 13}
    for col_letra, ancho in anchos.items():
        ws.column_dimensions[col_letra].width = ancho

    # Configuración de impresión (ajustar a 1 página de ancho)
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
    df_export = df_editado.drop(columns=["Incluir"], errors="ignore")
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df_export.to_excel(writer, index=False, sheet_name="BD")
        ws = writer.sheets["BD"]
        for i, col in enumerate(df_export.columns, start=1):
            ws.column_dimensions[get_column_letter(i)].width = max(15, min(len(col) + 6, 45))
    buffer.seek(0)
    return buffer

# ---------------------------------------------------------
# 3. INTERFAZ STREAMLIT
# ---------------------------------------------------------
st.title("📄 Generador de Reportes de Oficios de Autorización")
st.caption("Sube el archivo exportado del SIFAP, asigna Instancia, Localidad y Programa, y descarga el reporte listo para imprimir.")

col_cfg1, col_cfg2 = st.columns([2, 1])
with col_cfg1:
    archivo_subido = st.file_uploader("Sube tu archivo Excel del SIFAP (.xlsx)", type=["xlsx"])
with col_cfg2:
    fecha_rep = st.date_input("Fecha del reporte", value=datetime.now())
    anio_inv = st.text_input("Año de inversión", value=str(fecha_rep.year))

if archivo_subido is not None:
    try:
        xls = pd.ExcelFile(archivo_subido)
        hoja_default = "SIFAP" if "SIFAP" in xls.sheet_names else xls.sheet_names[0]
        hoja_sel = st.selectbox("Hoja de origen", xls.sheet_names, index=xls.sheet_names.index(hoja_default))

        df_raw = pd.read_excel(archivo_subido, sheet_name=hoja_sel)
        df_limpio = procesar_sifap(df_raw)

        st.subheader("1. Completa y valida los registros")
        st.info("Puedes desmarcar filas en **Incluir** si no deben salir en el reporte, o ajustar el **Importe** en trámites DGP.")

        # Mostrar columnas clave primero en el editor para agilizar la captura
        cols_editor = [
            "Incluir", "Folio", "Instancia en Turno", "Obra", "Localidad",
            "Programa de la Obra/Acción", "Importe", "Tipo de Movimiento", "Estado de Solicitud"
        ]
        cols_ocultas = [c for c in df_limpio.columns if c not in cols_editor]

        df_editado_vista = st.data_editor(
            df_limpio[cols_editor],
            use_container_width=True,
            num_rows="fixed",
            hide_index=True,
            column_config={
                "Incluir": st.column_config.CheckboxColumn("Incluir", default=True),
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

        # Reintegrar columnas editadas con el resto de la BD
        df_final = df_limpio.copy()
        for col in cols_editor:
            df_final[col] = df_editado_vista[col]

        st.divider()
        st.subheader("2. Descargar archivos")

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

    except Exception as e:
        st.error(f"No se pudo procesar el archivo. Verifica que tenga las columnas del SIFAP. Detalle: {e}")