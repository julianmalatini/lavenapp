"""
app.py — Gestión de Lotes de Exportación de Maní
Requiere: pip install streamlit pandas
"""

import io
import sqlite3
import pandas as pd
import streamlit as st
from datetime import datetime
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ─────────────────────────────────────────────
# Configuración de página
# ─────────────────────────────────────────────
st.set_page_config(
    page_title="Gestión de Lotes — Maní Export",
    page_icon="🥜",
    layout="wide",
)

# ─────────────────────────────────────────────
# CSS personalizado
# ─────────────────────────────────────────────
st.markdown("""
<style>
    @import url('https://fonts.googleapis.com/css2?family=IBM+Plex+Mono:wght@400;600&family=IBM+Plex+Sans:wght@300;400;600&display=swap');

    html, body, [class*="css"] {
        font-family: 'IBM Plex Sans', sans-serif;
    }
    h1, h2, h3 {
        font-family: 'IBM Plex Mono', monospace !important;
        letter-spacing: -0.5px;
    }
    .main { background-color: #f5f3ee; }
    .block-container { padding-top: 2rem; padding-bottom: 2rem; }

    /* Header banner */
    .app-header {
        background: linear-gradient(135deg, #1a1a2e 0%, #16213e 60%, #0f3460 100%);
        border-radius: 12px;
        padding: 2rem 2.5rem;
        margin-bottom: 2rem;
        display: flex;
        align-items: center;
        gap: 1.5rem;
    }
    .app-header .emoji { font-size: 3rem; }
    .app-header h1 { color: #e8d5a3 !important; margin: 0; font-size: 1.8rem; }
    .app-header p { color: #a0b4c8; margin: 0.2rem 0 0 0; font-size: 0.9rem; }

    /* Metric cards */
    .metric-row { display: flex; gap: 1rem; margin-bottom: 1.5rem; flex-wrap: wrap; }
    .metric-card {
        background: white;
        border-radius: 10px;
        padding: 1.1rem 1.6rem;
        flex: 1;
        min-width: 160px;
        box-shadow: 0 2px 8px rgba(0,0,0,0.07);
        border-left: 4px solid #0f3460;
    }
    .metric-card .label { font-size: 0.75rem; color: #888; text-transform: uppercase; letter-spacing: 1px; }
    .metric-card .value { font-size: 1.8rem; font-weight: 600; color: #1a1a2e; font-family: 'IBM Plex Mono', monospace; }

    /* Badge de estado */
    .badge {
        display: inline-block;
        padding: 3px 10px;
        border-radius: 20px;
        font-size: 0.78rem;
        font-weight: 600;
        letter-spacing: 0.3px;
    }
    .badge-proceso  { background: #fff3cd; color: #856404; }
    .badge-cert     { background: #d1e7dd; color: #0a3622; }
    .badge-desp     { background: #cfe2ff; color: #084298; }
    .badge-rechazo  { background: #f8d7da; color: #58151c; }

    /* Form card */
    .form-card {
        background: white;
        border-radius: 12px;
        padding: 1.8rem;
        box-shadow: 0 2px 12px rgba(0,0,0,0.08);
        margin-bottom: 1.5rem;
    }
    .section-title {
        font-family: 'IBM Plex Mono', monospace;
        font-size: 0.85rem;
        font-weight: 600;
        text-transform: uppercase;
        letter-spacing: 1.5px;
        color: #0f3460;
        border-bottom: 2px solid #e8d5a3;
        padding-bottom: 0.5rem;
        margin-bottom: 1rem;
    }

    /* Botón primario */
    div[data-testid="stButton"] > button {
        background: #0f3460 !important;
        color: white !important;
        border: none !important;
        border-radius: 8px !important;
        font-family: 'IBM Plex Mono', monospace !important;
        font-weight: 600 !important;
        padding: 0.5rem 1.5rem !important;
        transition: background 0.2s !important;
    }
    div[data-testid="stButton"] > button:hover {
        background: #16213e !important;
    }

    /* Tabla */
    .dataframe-wrapper {
        background: white;
        border-radius: 12px;
        padding: 1.2rem;
        box-shadow: 0 2px 12px rgba(0,0,0,0.07);
    }
    .stDataFrame { border: none !important; }

    /* Success / error messages */
    .stSuccess, .stError, .stWarning, .stInfo {
        border-radius: 8px !important;
    }

    /* Sidebar */
    [data-testid="stSidebar"] { background: #1a1a2e; }
    [data-testid="stSidebar"] * { color: #c8d8e8 !important; }
    [data-testid="stSidebar"] .section-title { color: #e8d5a3 !important; border-color: #0f3460 !important; }
</style>
""", unsafe_allow_html=True)

# ─────────────────────────────────────────────
# Base de datos SQLite
# ─────────────────────────────────────────────
DB_PATH = Path("lotes_mani.db")

def get_connection():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn

def init_db():
    with get_connection() as conn:
        conn.execute("""
            CREATE TABLE IF NOT EXISTS lotes (
                id              INTEGER PRIMARY KEY AUTOINCREMENT,
                numero_lote     TEXT    NOT NULL UNIQUE,
                numero_legajo   TEXT    NOT NULL,
                ubicacion       TEXT    NOT NULL,
                kg_totales      REAL    NOT NULL,
                estado          TEXT    NOT NULL,
                fecha_ingreso   TEXT    NOT NULL
            )
        """)
        conn.commit()

def insertar_lote(numero_lote, numero_legajo, ubicacion, kg_totales, estado):
    fecha = datetime.now().strftime("%Y-%m-%d %H:%M")
    with get_connection() as conn:
        conn.execute("""
            INSERT INTO lotes (numero_lote, numero_legajo, ubicacion, kg_totales, estado, fecha_ingreso)
            VALUES (?, ?, ?, ?, ?, ?)
        """, (numero_lote, numero_legajo, ubicacion, kg_totales, estado, fecha))
        conn.commit()

def actualizar_estado(numero_lote, nuevo_estado):
    with get_connection() as conn:
        conn.execute("UPDATE lotes SET estado = ? WHERE numero_lote = ?", (nuevo_estado, numero_lote))
        conn.commit()

def eliminar_lote(numero_lote):
    with get_connection() as conn:
        conn.execute("DELETE FROM lotes WHERE numero_lote = ?", (numero_lote,))
        conn.commit()

def cargar_lotes():
    with get_connection() as conn:
        df = pd.read_sql_query("SELECT * FROM lotes ORDER BY id DESC", conn)
    return df

def legajo_existente(numero_legajo: str) -> str | None:
    """Devuelve el número de lote asociado si el legajo ya existe, o None."""
    with get_connection() as conn:
        row = conn.execute(
            "SELECT numero_lote FROM lotes WHERE LOWER(numero_legajo) = LOWER(?)",
            (numero_legajo.strip(),)
        ).fetchone()
    return row["numero_lote"] if row else None

def stock_por_ubicacion() -> pd.DataFrame:
    """Retorna un DataFrame con la suma de kg agrupada por ubicación."""
    with get_connection() as conn:
        df = pd.read_sql_query(
            "SELECT ubicacion, SUM(kg_totales) AS kg_totales FROM lotes GROUP BY ubicacion ORDER BY kg_totales DESC",
            conn,
        )
    return df

# ─────────────────────────────────────────────
# Generador de Excel formateado
# ─────────────────────────────────────────────
def generar_excel(df: pd.DataFrame, titulo: str = "Lotes de Exportación") -> bytes:
    """Genera un archivo Excel formateado en memoria y devuelve los bytes."""

    # Colores corporativos
    COLOR_HEADER_BG  = "1A1A2E"   # azul oscuro
    COLOR_HEADER_FG  = "E8D5A3"   # dorado arena
    COLOR_SUBHEADER  = "0F3460"   # azul medio
    COLOR_ALT_ROW    = "EEF2F7"   # gris azulado suave
    COLOR_TOTAL_BG   = "16213E"   # azul noche
    COLOR_BORDER     = "C5CDD9"

    # Paleta de estados
    ESTADO_COLORS = {
        "En Proceso":  ("FFF3CD", "856404"),
        "Certificado": ("D1E7DD", "0A3622"),
        "Despachado":  ("CFE2FF", "084298"),
        "Rechazado":   ("F8D7DA", "58151C"),
    }

    thin = Side(style="thin", color=COLOR_BORDER)
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    wb = Workbook()
    ws = wb.active
    ws.title = "Lotes"
    ws.sheet_view.showGridLines = False

    col_names = ["N° Lote", "N° Legajo", "Ubicación", "Kg Totales", "Estado", "Fecha Ingreso"]
    col_widths = [18, 18, 22, 16, 16, 20]

    # ── Fila 1: Título principal ──
    ws.merge_cells(f"A1:{get_column_letter(len(col_names))}1")
    title_cell = ws["A1"]
    title_cell.value = titulo
    title_cell.font = Font(name="Arial", size=14, bold=True, color=COLOR_HEADER_FG)
    title_cell.fill = PatternFill("solid", fgColor=COLOR_HEADER_BG)
    title_cell.alignment = Alignment(horizontal="center", vertical="center")
    title_cell.border = border
    ws.row_dimensions[1].height = 36

    # ── Fila 2: Metadatos ──
    ws.merge_cells(f"A2:{get_column_letter(len(col_names))}2")
    meta_cell = ws["A2"]
    meta_cell.value = (
        f"Generado: {datetime.now().strftime('%d/%m/%Y %H:%M')}   |   "
        f"Total de lotes: {len(df)}   |   "
        f"Kg totales: {df['kg_totales'].sum():,.0f} kg"
    )
    meta_cell.font = Font(name="Arial", size=9, italic=True, color="FFFFFF")
    meta_cell.fill = PatternFill("solid", fgColor=COLOR_SUBHEADER)
    meta_cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 20

    # ── Fila 3: Encabezados de columna ──
    for col_idx, name in enumerate(col_names, start=1):
        cell = ws.cell(row=3, column=col_idx, value=name)
        cell.font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor=COLOR_SUBHEADER)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border
    ws.row_dimensions[3].height = 26

    # ── Filas de datos ──
    col_map = ["numero_lote", "numero_legajo", "ubicacion", "kg_totales", "estado", "fecha_ingreso"]
    for row_idx, (_, record) in enumerate(df.iterrows(), start=4):
        is_alt = (row_idx % 2 == 0)
        row_bg = COLOR_ALT_ROW if is_alt else "FFFFFF"

        for col_idx, field in enumerate(col_map, start=1):
            value = record[field]
            cell  = ws.cell(row=row_idx, column=col_idx)
            cell.border = border
            cell.font = Font(name="Arial", size=10)

            # Kg: número real, formato con separador de miles
            if field == "kg_totales":
                cell.value = float(value)
                cell.number_format = '#,##0.0 "kg"'
                cell.alignment = Alignment(horizontal="right", vertical="center")
                cell.fill = PatternFill("solid", fgColor=row_bg)

            # Estado: badge de color
            elif field == "estado":
                cell.value = value
                cell.alignment = Alignment(horizontal="center", vertical="center")
                bg, fg = ESTADO_COLORS.get(str(value), ("F0F0F0", "333333"))
                cell.fill = PatternFill("solid", fgColor=bg)
                cell.font = Font(name="Arial", size=10, bold=True, color=fg)

            else:
                cell.value = value
                cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
                cell.fill = PatternFill("solid", fgColor=row_bg)

        ws.row_dimensions[row_idx].height = 20

    # ── Fila de totales ──
    total_row = len(df) + 4
    ws.merge_cells(f"A{total_row}:C{total_row}")
    total_label = ws[f"A{total_row}"]
    total_label.value = f"TOTAL  ({len(df)} lote{'s' if len(df) != 1 else ''})"
    total_label.font = Font(name="Arial", size=10, bold=True, color=COLOR_HEADER_FG)
    total_label.fill = PatternFill("solid", fgColor=COLOR_TOTAL_BG)
    total_label.alignment = Alignment(horizontal="right", vertical="center")
    total_label.border = border

    kg_col_letter = get_column_letter(col_map.index("kg_totales") + 1)
    total_kg_cell = ws.cell(row=total_row, column=col_map.index("kg_totales") + 1)
    total_kg_cell.value = f"=SUM({kg_col_letter}4:{kg_col_letter}{total_row - 1})"
    total_kg_cell.number_format = '#,##0.0 "kg"'
    total_kg_cell.font = Font(name="Arial", size=10, bold=True, color=COLOR_HEADER_FG)
    total_kg_cell.fill = PatternFill("solid", fgColor=COLOR_TOTAL_BG)
    total_kg_cell.alignment = Alignment(horizontal="right", vertical="center")
    total_kg_cell.border = border

    for col_idx in [col_map.index("estado") + 1, col_map.index("fecha_ingreso") + 1]:
        cell = ws.cell(row=total_row, column=col_idx)
        cell.fill = PatternFill("solid", fgColor=COLOR_TOTAL_BG)
        cell.border = border

    ws.row_dimensions[total_row].height = 22

    # ── Anchos de columna ──
    for col_idx, width in enumerate(col_widths, start=1):
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    # ── Hoja 2: Resumen por ubicación ──
    ws2 = wb.create_sheet("Stock por Ubicación")
    ws2.sheet_view.showGridLines = False

    ws2.merge_cells("A1:C1")
    ws2["A1"].value = "Resumen de Stock por Ubicación"
    ws2["A1"].font = Font(name="Arial", size=12, bold=True, color=COLOR_HEADER_FG)
    ws2["A1"].fill = PatternFill("solid", fgColor=COLOR_HEADER_BG)
    ws2["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws2["A1"].border = border
    ws2.row_dimensions[1].height = 30

    for col_idx, hdr in enumerate(["Ubicación", "Kg Totales", "% del Total"], start=1):
        cell = ws2.cell(row=2, column=col_idx, value=hdr)
        cell.font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor=COLOR_SUBHEADER)
        cell.alignment = Alignment(horizontal="center")
        cell.border = border

    stock_df = df.groupby("ubicacion")["kg_totales"].sum().reset_index().sort_values("kg_totales", ascending=False)
    total_kg_val = stock_df["kg_totales"].sum()

    for r, (_, srow) in enumerate(stock_df.iterrows(), start=3):
        ws2.cell(row=r, column=1, value=srow["ubicacion"]).border = border
        ws2.cell(row=r, column=1).font = Font(name="Arial", size=10)
        ws2.cell(row=r, column=1).alignment = Alignment(indent=1)

        kg_cell = ws2.cell(row=r, column=2, value=float(srow["kg_totales"]))
        kg_cell.number_format = '#,##0.0 "kg"'
        kg_cell.alignment = Alignment(horizontal="right")
        kg_cell.border = border
        kg_cell.font = Font(name="Arial", size=10)

        pct_cell = ws2.cell(row=r, column=3)
        pct_cell.value = f"=B{r}/B{len(stock_df)+3}"
        pct_cell.number_format = "0.0%"
        pct_cell.alignment = Alignment(horizontal="center")
        pct_cell.border = border
        pct_cell.font = Font(name="Arial", size=10)

        if r % 2 == 0:
            for c in range(1, 4):
                ws2.cell(row=r, column=c).fill = PatternFill("solid", fgColor=COLOR_ALT_ROW)

    total_r = len(stock_df) + 3
    ws2.cell(row=total_r, column=1, value="TOTAL").font = Font(name="Arial", size=10, bold=True, color=COLOR_HEADER_FG)
    ws2.cell(row=total_r, column=1).fill = PatternFill("solid", fgColor=COLOR_TOTAL_BG)
    ws2.cell(row=total_r, column=1).border = border

    total_sum = ws2.cell(row=total_r, column=2, value=f"=SUM(B3:B{total_r-1})")
    total_sum.number_format = '#,##0.0 "kg"'
    total_sum.font = Font(name="Arial", size=10, bold=True, color=COLOR_HEADER_FG)
    total_sum.fill = PatternFill("solid", fgColor=COLOR_TOTAL_BG)
    total_sum.alignment = Alignment(horizontal="right")
    total_sum.border = border

    ws2.cell(row=total_r, column=3, value="100.0%").font = Font(name="Arial", size=10, bold=True, color=COLOR_HEADER_FG)
    ws2.cell(row=total_r, column=3).fill = PatternFill("solid", fgColor=COLOR_TOTAL_BG)
    ws2.cell(row=total_r, column=3).number_format = "0.0%"
    ws2.cell(row=total_r, column=3).border = border

    ws2.column_dimensions["A"].width = 24
    ws2.column_dimensions["B"].width = 18
    ws2.column_dimensions["C"].width = 14

    # ── Serializar a bytes en memoria ──
    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return buffer.getvalue()

init_db()

# ─────────────────────────────────────────────
# Sidebar — Resumen de Stock por Ubicación
# ─────────────────────────────────────────────
with st.sidebar:
    st.markdown("""
    <div style="padding: 1.2rem 0 0.5rem 0;">
        <span style="font-size:1.8rem;">🥜</span>
        <span style="font-family:'IBM Plex Mono',monospace; font-size:1rem;
                     font-weight:600; color:#e8d5a3; margin-left:8px;">
            Maní Export
        </span>
    </div>
    """, unsafe_allow_html=True)

    st.markdown('<div class="section-title">📦 Resumen de Stock</div>', unsafe_allow_html=True)

    df_stock = stock_por_ubicacion()

    if df_stock.empty:
        st.info("Sin datos de stock aún.")
    else:
        total_stock = df_stock["kg_totales"].sum()

        for _, row in df_stock.iterrows():
            pct     = row["kg_totales"] / total_stock if total_stock > 0 else 0
            pct_str = f"{pct * 100:.1f}%"
            kg_str  = f"{row['kg_totales']:,.0f} kg"

            st.markdown(f"""
            <div style="margin-bottom: 0.9rem;">
                <div style="display:flex; justify-content:space-between;
                            font-size:0.8rem; margin-bottom:3px;">
                    <span style="font-weight:600; color:#e8d5a3;">{row['ubicacion']}</span>
                    <span style="color:#a0b4c8;">{kg_str}</span>
                </div>
                <div style="background:#0f3460; border-radius:4px; height:7px; overflow:hidden;">
                    <div style="width:{pct_str}; background:#e8d5a3; height:100%; border-radius:4px;"></div>
                </div>
                <div style="text-align:right; font-size:0.7rem; color:#6c8aa0; margin-top:2px;">{pct_str}</div>
            </div>
            """, unsafe_allow_html=True)

        st.markdown("---")
        st.markdown(f"""
        <div style="background:#0f3460; border-radius:8px; padding:0.8rem 1rem; text-align:center;">
            <div style="font-size:0.7rem; color:#a0b4c8; text-transform:uppercase; letter-spacing:1px;">Total General</div>
            <div style="font-family:'IBM Plex Mono',monospace; font-size:1.4rem; font-weight:600; color:#e8d5a3;">
                {total_stock:,.0f} kg
            </div>
        </div>
        """, unsafe_allow_html=True)

    st.markdown("<br>", unsafe_allow_html=True)
    st.markdown(
        f'<div style="font-size:0.7rem; color:#4a6a80; text-align:center;">'
        f'Actualizado: {datetime.now().strftime("%d/%m/%Y %H:%M")}</div>',
        unsafe_allow_html=True,
    )


# ─────────────────────────────────────────────
st.markdown("""
<div class="app-header">
    <div class="emoji">🥜</div>
    <div>
        <h1>Gestión de Lotes — Maní Export</h1>
        <p>Sistema de trazabilidad y control de lotes para exportación</p>
    </div>
</div>
""", unsafe_allow_html=True)

# ─────────────────────────────────────────────
# Métricas resumen
# ─────────────────────────────────────────────
df_all = cargar_lotes()

total_lotes   = len(df_all)
total_kg      = df_all["kg_totales"].sum() if not df_all.empty else 0
cert          = len(df_all[df_all["estado"] == "Certificado"])  if not df_all.empty else 0
despachados   = len(df_all[df_all["estado"] == "Despachado"])   if not df_all.empty else 0

col1, col2, col3, col4 = st.columns(4)
with col1:
    st.metric("🗃️ Total de Lotes",      total_lotes)
with col2:
    st.metric("⚖️ Kg Totales",          f"{total_kg:,.0f} kg")
with col3:
    st.metric("✅ Certificados",         cert)
with col4:
    st.metric("🚢 Despachados",          despachados)

st.markdown("---")

# ─────────────────────────────────────────────
# Layout principal: formulario | tabla
# ─────────────────────────────────────────────
col_form, col_tabla = st.columns([1, 2], gap="large")

# ── FORMULARIO ──────────────────────────────
with col_form:
    st.markdown('<div class="section-title">➕ Nuevo Lote</div>', unsafe_allow_html=True)

    with st.form("form_nuevo_lote", clear_on_submit=True):
        numero_lote   = st.text_input("Número de Lote *", placeholder="Ej: L-2024-001")
        numero_legajo = st.text_input("N° Legajo de Análisis *", placeholder="Ej: LA-7821")
        ubicacion     = st.selectbox("Ubicación", [
            "Planta A", "Planta B", "Depósito 1", "Depósito 2",
            "Depósito 3", "Cámara Frigorífica", "Área de Cuarentena"
        ])
        kg_totales    = st.number_input("Kilogramos Totales *", min_value=0.0, step=100.0, format="%.1f",
                                        help="Debe ser un valor mayor a 0.")
        estado        = st.selectbox("Estado del Lote", [
            "En Proceso", "Certificado", "Despachado", "Rechazado"
        ])
        # Fecha automática (solo lectura visual)
        fecha_auto = datetime.now().strftime("%d/%m/%Y  %H:%M")
        st.text_input(
            "📅 Fecha de Ingreso",
            value=fecha_auto,
            disabled=True,
            help="Se registra automáticamente al guardar el lote.",
        )

        submitted = st.form_submit_button("💾 Registrar Lote", use_container_width=True)

        if submitted:
            errores = []

            # Validación 1: campos vacíos
            if not numero_lote.strip():
                errores.append("El **Número de Lote** es obligatorio.")
            if not numero_legajo.strip():
                errores.append("El **N° Legajo de Análisis** es obligatorio.")

            # Validación 2: kg estrictamente positivos
            if kg_totales <= 0:
                errores.append("Los **Kilogramos Totales** deben ser un número positivo mayor a 0.")

            if errores:
                for e in errores:
                    st.error(f"⚠️ {e}")
            else:
                # Validación 3: legajo duplicado (advertencia, no bloqueo)
                lote_con_legajo = legajo_existente(numero_legajo.strip())
                if lote_con_legajo:
                    st.warning(
                        f"⚠️ El N° Legajo **{numero_legajo.strip()}** ya está asignado al lote "
                        f"**{lote_con_legajo}**. Verificá si es un error antes de continuar."
                    )

                try:
                    insertar_lote(numero_lote.strip(), numero_legajo.strip(), ubicacion, kg_totales, estado)
                    st.success(f"✅ Lote **{numero_lote.strip()}** registrado correctamente.")
                    st.rerun()
                except sqlite3.IntegrityError:
                    st.error(f"❌ El N° de Lote **{numero_lote.strip()}** ya existe en el sistema.")

    # ── Actualizar estado ──
    st.markdown('<div class="section-title" style="margin-top:1.5rem">✏️ Actualizar Estado</div>', unsafe_allow_html=True)
    if not df_all.empty:
        lotes_existentes = df_all["numero_lote"].tolist()
        lote_sel  = st.selectbox("Seleccionar Lote", lotes_existentes, key="upd_lote")
        nuevo_est = st.selectbox("Nuevo Estado", ["En Proceso", "Certificado", "Despachado", "Rechazado"], key="upd_est")
        if st.button("🔄 Actualizar", use_container_width=True):
            actualizar_estado(lote_sel, nuevo_est)
            st.success(f"Estado de **{lote_sel}** actualizado a **{nuevo_est}**.")
            st.rerun()
    else:
        st.info("No hay lotes cargados aún.")

    # ── Eliminar lote ──
    st.markdown('<div class="section-title" style="margin-top:1.5rem">🗑️ Eliminar Lote</div>', unsafe_allow_html=True)
    if not df_all.empty:
        lote_del = st.selectbox("Seleccionar Lote a Eliminar", df_all["numero_lote"].tolist(), key="del_lote")
        if st.button("❌ Eliminar Lote", use_container_width=True):
            eliminar_lote(lote_del)
            st.warning(f"Lote **{lote_del}** eliminado.")
            st.rerun()

# ── TABLA ────────────────────────────────────
with col_tabla:
    st.markdown('<div class="section-title">📋 Lotes Registrados</div>', unsafe_allow_html=True)

    # Filtros
    fc1, fc2, fc3 = st.columns([2, 2, 1])
    with fc1:
        filtro_lote = st.text_input("🔍 Buscar por N° de Lote", placeholder="Ej: L-2024")
    with fc2:
        opciones_ub = ["Todas"] + (df_all["ubicacion"].unique().tolist() if not df_all.empty else [])
        filtro_ub   = st.selectbox("📍 Filtrar por Ubicación", opciones_ub)
    with fc3:
        opciones_est = ["Todos", "En Proceso", "Certificado", "Despachado", "Rechazado"]
        filtro_est   = st.selectbox("🏷️ Estado", opciones_est)

    # Aplicar filtros
    df_show = df_all.copy()
    if filtro_lote:
        df_show = df_show[df_show["numero_lote"].str.contains(filtro_lote, case=False, na=False)]
    if filtro_ub != "Todas":
        df_show = df_show[df_show["ubicacion"] == filtro_ub]
    if filtro_est != "Todos":
        df_show = df_show[df_show["estado"] == filtro_est]

    # Renombrar columnas para mostrar
    if not df_show.empty:
        df_display = df_show.rename(columns={
            "id":             "ID",
            "numero_lote":    "N° Lote",
            "numero_legajo":  "N° Legajo",
            "ubicacion":      "Ubicación",
            "kg_totales":     "Kg Totales",
            "estado":         "Estado",
            "fecha_ingreso":  "Fecha Ingreso",
        }).drop(columns=["ID"])

        df_display["Kg Totales"] = df_display["Kg Totales"].map(lambda x: f"{x:,.0f} kg")

        st.dataframe(
            df_display,
            use_container_width=True,
            height=420,
            hide_index=True,
        )
        st.caption(f"Mostrando **{len(df_show)}** de **{total_lotes}** lotes  |  "
                   f"Peso filtrado: **{df_show['kg_totales'].sum():,.0f} kg**")
    else:
        st.info("No se encontraron lotes con los filtros seleccionados.")

    # Exportar
    st.markdown("---")
    if not df_all.empty:
        # Determinar qué df exportar: el filtrado o todos
        df_export = df_show if not df_show.empty else df_all
        export_label = "filtrados" if (filtro_lote or filtro_ub != "Todas" or filtro_est != "Todos") else "todos"
        timestamp = datetime.now().strftime("%Y%m%d_%H%M")

        exp_col1, exp_col2 = st.columns(2)

        with exp_col1:
            excel_bytes = generar_excel(
                df_export,
                titulo=f"Lotes de Exportación — Maní ({export_label.capitalize()})"
            )
            st.download_button(
                label="📊 Descargar Excel (lotes filtrados)",
                data=excel_bytes,
                file_name=f"lotes_mani_{export_label}_{timestamp}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                help="Genera un Excel formateado con los lotes visibles según los filtros activos.",
            )

        with exp_col2:
            csv_data = df_export.to_csv(index=False).encode("utf-8")
            st.download_button(
                label="📄 Descargar CSV (lotes filtrados)",
                data=csv_data,
                file_name=f"lotes_mani_{export_label}_{timestamp}.csv",
                mime="text/csv",
                use_container_width=True,
                help="Exporta los lotes visibles en formato CSV plano.",
            )
