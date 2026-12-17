import io
import sqlite3
from datetime import date, datetime, timedelta
import pandas as pd
import streamlit as st
from openpyxl.styles import Font, PatternFill, Alignment

# ==========================================
# CONFIGURACIÓN DE PÁGINA
# ==========================================
st.set_page_config(
    page_title="Matriz de Riesgos Fiscales SV",
    page_icon="⚖️",
    layout="wide",
)

DB_PATH = "matriz_fiscal_sv.db"

# Asuetos fijos anuales en El Salvador (se pueden ampliar en UI si hay decretos)
ASUETOS_FIJOS_SV = [
    (1, 1),   # Año Nuevo
    (5, 1),   # Día del Trabajo
    (5, 10),  # Día de la Madre
    (6, 17),  # Día del Padre
    (8, 6),   # Divino Salvador del Mundo
    (9, 15),  # Independencia
    (11, 2),  # Día de los Difuntos
    (12, 25), # Navidad
]


# ==========================================
# FUNCIONES DE CALENDARIO HÁBIL SV
# ==========================================
def es_dia_habil(d: date) -> bool:
    if d.weekday() >= 5:  # Sábado (5) o Domingo (6)
        return False
    if (d.month, d.day) in ASUETOS_FIJOS_SV:
        return False
    return True


def sumar_dias_habiles(fecha_inicio: date, dias_habiles: int) -> date:
    """Devuelve la fecha correspondiente al n-ésimo día hábil a partir de fecha_inicio."""
    contador = 0
    actual = fecha_inicio
    while True:
        if es_dia_habil(actual):
            contador += 1
            if contador == dias_habiles:
                return actual
        actual += timedelta(days=1)


def calcular_vencimiento_mensual(anio: int, mes: int, tipo_regla: str, valor_regla: int) -> date:
    """
    Calcula la fecha de vencimiento del mes siguiente o del mes indicado.
    tipo_regla: 'DIAS_HABILES_MES_SIG' o 'DIA_CALENDARIO_MES_SIG'
    """
    if mes == 12:
        anio_sig, mes_sig = anio + 1, 1
    else:
        anio_sig, mes_sig = anio, mes + 1

    if tipo_regla == "DIAS_HABILES_MES_SIG":
        primer_dia = date(anio_sig, mes_sig, 1)
        return sumar_dias_habiles(primer_dia, valor_regla)
    elif tipo_regla == "DIA_CALENDARIO_MES_SIG":
        ultimo_dia = (date(anio_sig, mes_sig + 1, 1) - timedelta(days=1)).day if mes_sig < 12 else 31
        dia = min(valor_regla, ultimo_dia)
        fecha_base = date(anio_sig, mes_sig, dia)
        # Si cae en fin de semana o asueto, corre al siguiente día hábil
        while not es_dia_habil(fecha_base):
            fecha_base += timedelta(days=1)
        return fecha_base
    return date(anio_sig, mes_sig, 10)


# ==========================================
# BASE DE DATOS SQLITE
# ==========================================
def init_db():
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()

    # Tabla de Empresas
    c.execute("""
        CREATE TABLE IF NOT EXISTS empresas (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            nombre TEXT UNIQUE NOT NULL,
            nit TEXT,
            municipio TEXT,
            clasificacion TEXT,
            obligado_auditoria INTEGER DEFAULT 0
        )
    """)

    # Catálogo base de obligaciones
    c.execute("""
        CREATE TABLE IF NOT EXISTS obligaciones (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            entidad TEXT NOT NULL,
            codigo TEXT NOT NULL,
            nombre TEXT NOT NULL,
            frecuencia TEXT NOT NULL,
            tipo_regla TEXT NOT NULL,
            valor_regla INTEGER NOT NULL,
            mes_anual INTEGER,
            nivel_riesgo TEXT NOT NULL,
            base_legal TEXT
        )
    """)

    # Registro de cumplimiento por empresa y periodo
    c.execute("""
        CREATE TABLE IF NOT EXISTS control_cumplimiento (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            empresa_id INTEGER NOT NULL,
            obligacion_id INTEGER NOT NULL,
            periodo TEXT NOT NULL,
            fecha_vencimiento TEXT NOT NULL,
            estado TEXT DEFAULT 'Pendiente',
            fecha_presentacion TEXT,
            comprobante TEXT,
            observaciones TEXT,
            UNIQUE(empresa_id, obligacion_id, periodo),
            FOREIGN KEY(empresa_id) REFERENCES empresas(id),
            FOREIGN KEY(obligacion_id) REFERENCES obligaciones(id)
        )
    """)

    # Pre-cargar catálogo si está vacío
    c.execute("SELECT COUNT(*) FROM obligaciones")
    if c.fetchone()[0] == 0:
        obligaciones_iniciales = [
            # Ministerio de Hacienda - Mensuales
            ("Ministerio de Hacienda", "F-07", "Declaración y Pago de IVA", "Mensual", "DIAS_HABILES_MES_SIG", 10, None, "Alto", "Arts. 93 y 94 Ley de IVA"),
            ("Ministerio de Hacienda", "F-14", "Pago a Cuenta e Impuestos Retenidos", "Mensual", "DIAS_HABILES_MES_SIG", 10, None, "Alto", "Art. 152 Código Tributario"),
            ("Ministerio de Hacienda", "F-930", "Informe Retención/Percepción IVA", "Mensual", "DIAS_HABILES_MES_SIG", 15, None, "Medio", "Código Tributario"),
            ("Ministerio de Hacienda", "F-935", "Informe Retención Agentes Extranjeros", "Mensual", "DIAS_HABILES_MES_SIG", 15, None, "Medio", "Código Tributario"),
            # Otras Dependencias - Mensuales
            ("ISSS / AFP", "SPU", "Planilla Única de Cotizaciones (ISSS/AFP)", "Mensual", "DIA_CALENDARIO_MES_SIG", 10, None, "Alto", "Ley ISSS / Ley Sistema Ahorro Pensiones"),
            # Anuales
            ("Ministerio de Hacienda", "F-910", "Informe Anual de Retenciones Renta", "Anual", "FIJO_ANUAL", 31, 1, "Alto", "Art. 123 Código Tributario"),
            ("Ministerio de Hacienda", "F-915", "Informe Utilidades, Dividendos y Socios", "Anual", "FIJO_ANUAL", 31, 1, "Medio", "Art. 124 Código Tributario"),
            ("Ministerio de Hacienda", "F-983", "Informe de Inventario Físico", "Anual", "FIJO_ANUAL", 28, 2, "Alto", "Art. 142 Código Tributario"),
            ("Ministerio de Hacienda", "F-11", "Declaración Anual Impuesto sobre la Renta", "Anual", "FIJO_ANUAL", 30, 4, "Alto", "Art. 48 Ley de ISR"),
            ("Ministerio de Hacienda", "F-971", "Balance General y Estado de Resultados", "Anual", "FIJO_ANUAL", 30, 4, "Medio", "Art. 91 Código Tributario"),
            ("Ministerio de Hacienda", "AUD", "Nombramiento de Auditor Fiscal", "Anual", "FIJO_ANUAL", 31, 5, "Alto", "Art. 131 Código Tributario"),
            ("Ministerio de Hacienda", "DICT", "Dictamen e Informe Fiscal", "Anual", "FIJO_ANUAL", 31, 5, "Alto", "Art. 134 Código Tributario"),
            ("Alcaldía Municipal", "ALC-DEC", "Declaración Anual de Impuestos Municipales", "Anual", "FIJO_ANUAL", 31, 3, "Alto", "Ley General Tributaria Municipal"),
            ("CNR / Registro Comercio", "CNR-MAT", "Renovación Matrícula de Empresa", "Anual", "FIJO_ANUAL", 31, 5, "Medio", "Código de Comercio"),
        ]
        c.executemany("""
            INSERT INTO obligaciones (entidad, codigo, nombre, frecuencia, tipo_regla, valor_regla, mes_anual, nivel_riesgo, base_legal)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
        """, obligaciones_iniciales)

    conn.commit()
    conn.close()


def generar_obligaciones_periodo(anio: int, mes: int):
    """Genera los registros de control para todas las empresas en el periodo indicado."""
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()

    empresas = c.execute("SELECT id FROM empresas").fetchall()
    obligaciones = c.execute("SELECT id, frecuencia, tipo_regla, valor_regla, mes_anual FROM obligaciones").fetchall()

    periodo_str = f"{anio}-{mes:02d}"
    hoy_anio = anio

    for (emp_id,) in empresas:
        for (ob_id, freq, tipo_regla, val_regla, mes_anual) in obligaciones:
            if freq == "Mensual":
                f_venc = calcular_vencimiento_mensual(anio, mes, tipo_regla, val_regla)
                c.execute("""
                    INSERT OR IGNORE INTO control_cumplimiento (empresa_id, obligacion_id, periodo, fecha_vencimiento)
                    VALUES (?, ?, ?, ?)
                """, (emp_id, ob_id, periodo_str, f_venc.isoformat()))
            elif freq == "Anual" and mes == mes_anual:
                f_venc = date(hoy_anio, mes_anual, val_regla)
                while not es_dia_habil(f_venc):
                    f_venc += timedelta(days=1)
                c.execute("""
                    INSERT OR IGNORE INTO control_cumplimiento (empresa_id, obligacion_id, periodo, fecha_vencimiento)
                    VALUES (?, ?, ?, ?)
                """, (emp_id, ob_id, f"ANUAL-{hoy_anio}", f_venc.isoformat()))

    conn.commit()
    conn.close()


def obtener_matriz(periodo_filtro=None) -> pd.DataFrame:
    conn = sqlite3.connect(DB_PATH)
    query = """
        SELECT 
            cc.id,
            e.nombre AS Empresa,
            e.municipio AS Municipio,
            o.entidad AS Entidad,
            o.codigo AS Formulario,
            o.nombre AS Obligacion,
            cc.periodo AS Periodo,
            cc.fecha_vencimiento AS Vencimiento,
            o.nivel_riesgo AS Riesgo,
            cc.estado AS Estado,
            COALESCE(cc.comprobante, '') AS Comprobante,
            COALESCE(cc.observaciones, '') AS Observaciones,
            o.base_legal AS Base_Legal
        FROM control_cumplimiento cc
        JOIN empresas e ON cc.empresa_id = e.id
        JOIN obligaciones o ON cc.obligacion_id = o.id
    """
    params = []
    if periodo_filtro:
        query += " WHERE cc.periodo = ? OR cc.periodo LIKE ?"
        params = [periodo_filtro, f"ANUAL-{periodo_filtro[:4]}"]

    df = pd.read_sql_query(query, conn, params=params)
    conn.close()

    if not df.empty:
        hoy = date.today()
        df["Venc_Date"] = pd.to_datetime(df["Vencimiento"]).dt.date
        df["Dias_Restantes"] = df["Venc_Date"].apply(lambda d: (d - hoy).days)

        def calcular_alerta(row):
            if row["Estado"] == "Presentado":
                return "🔵 Presentado"
            elif row["Dias_Restantes"] < 0:
                return f"🔴 Vencido ({abs(row['Dias_Restantes'])}d)"
            elif row["Dias_Restantes"] <= 3:
                return f"🔴 Crítico ({row['Dias_Restantes']}d)"
            elif row["Dias_Restantes"] <= 7:
                return f"🟡 Próximo ({row['Dias_Restantes']}d)"
            else:
                return f"🟢 A tiempo ({row['Dias_Restantes']}d)"

        df["Semaforo"] = df.apply(calcular_alerta, axis=1)
        df = df.sort_values(by=["Estado", "Venc_Date"], ascending=[True, True])
    return df


def exportar_excel(df: pd.DataFrame) -> bytes:
    output = io.BytesIO()
    cols = ["Empresa", "Municipio", "Entidad", "Formulario", "Obligacion", "Periodo", "Vencimiento", "Semaforo", "Riesgo", "Estado", "Comprobante", "Observaciones", "Base_Legal"]
    df_exp = df[cols].copy()

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df_exp.to_excel(writer, index=False, sheet_name="Matriz Fiscal")
        ws = writer.sheets["Matriz Fiscal"]

        header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
        header_font = Font(color="FFFFFF", bold=True)

        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center")

        for col in ws.columns:
            max_len = max(len(str(cell.value or "")) for cell in col) + 3
            ws.column_dimensions[col[0].column_letter].width = min(max_len, 45)

    return output.getvalue()


# ==========================================
# INTERFAZ PRINCIPAL
# ==========================================
init_db()

st.title("⚖️ Matriz de Riesgos y Control Fiscal Multi-empresa (El Salvador)")

# Sidebar: Selección de periodo y generación
st.sidebar.header("⚙️ Control de Periodo")
hoy = date.today()
anio_sel = st.sidebar.number_input("Año", min_value=2024, max_value=2030, value=hoy.year)
mes_sel = st.sidebar.selectbox("Mes de obligaciones", list(range(1, 13)), index=hoy.month - 1)
periodo_actual = f"{anio_sel}-{mes_sel:02d}"

if st.sidebar.button("🔄 Generar Obligaciones del Mes"):
    generar_obligaciones_periodo(anio_sel, mes_sel)
    st.sidebar.success(f"Obligaciones generadas para {periodo_actual}")

tab1, tab2, tab3 = st.tabs(["📊 Dashboard y Alertas", "🏢 Gestión de Empresas", "✏️ Actualizar Estados"])

# --- TAB 1: DASHBOARD ---
with tab1:
    df = obtener_matriz(periodo_actual)
    if df.empty:
        st.info("No hay obligaciones registradas para este periodo. Primero agrega tus empresas en la pestaña **Gestión de Empresas** y luego pulsa **Generar Obligaciones del Mes** en la barra lateral.")
    else:
        col_f1, col_f2, col_f3 = st.columns(3)
        with col_f1:
            emp_filter = st.multiselect("Filtrar por Empresa", options=df["Empresa"].unique())
        with col_f2:
            ent_filter = st.multiselect("Filtrar por Entidad", options=df["Entidad"].unique())
        with col_f3:
            est_filter = st.multiselect("Filtrar por Estado", options=df["Estado"].unique(), default=["Pendiente"])

        df_view = df.copy()
        if emp_filter:
            df_view = df_view[df_view["Empresa"].isin(emp_filter)]
        if ent_filter:
            df_view = df_view[df_view["Entidad"].isin(ent_filter)]
        if est_filter:
            df_view = df_view[df_view["Estado"].isin(est_filter)]

        # KPIs
        vencidos = len(df[(df["Estado"] == "Pendiente") & (df["Dias_Restantes"] < 0)])
        criticos = len(df[(df["Estado"] == "Pendiente") & (df["Dias_Restantes"].between(0, 7))])
        presentados = len(df[df["Estado"] == "Presentado"])

        k1, k2, k3, k4 = st.columns(4)
        k1.metric("Total Obligaciones", len(df))
        k2.metric("🔴 Vencidas", vencidos)
        k3.metric("🟡 Próximas (≤ 7 días)", criticos)
        k4.metric("🔵 Presentadas", presentados)

        st.dataframe(
            df_view[["Semaforo", "Empresa", "Entidad", "Formulario", "Obligacion", "Vencimiento", "Riesgo", "Estado", "Comprobante"]],
            use_container_width=True,
            hide_index=True,
        )

        excel_bytes = exportar_excel(df)
        st.download_button(
            label="📥 Exportar Matriz a Excel (.xlsx)",
            data=excel_bytes,
            file_name=f"Matriz_Riesgos_Fiscales_{periodo_actual}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

# --- TAB 2: EMPRESAS ---
with tab2:
    st.subheader("Registrar Nueva Empresa")
    with st.form("form_empresa"):
        c1, c2 = st.columns(2)
        nombre_emp = c1.text_input("Razón Social / Nombre")
        nit_emp = c2.text_input("NIT / NRC")
        mun_emp = c1.text_input("Municipio (Alcaldía)", value="San Salvador Centro")
        clasif = c2.selectbox("Clasificación MH", ["Otros Contribuyentes", "Mediano Contribuyente", "Gran Contribuyente"])
        submitted = st.form_submit_button("Guardar Empresa")

        if submitted and nombre_emp:
            try:
                conn = sqlite3.connect(DB_PATH)
                conn.execute(
                    "INSERT INTO empresas (nombre, nit, municipio, clasificacion) VALUES (?, ?, ?, ?)",
                    (nombre_emp.strip(), nit_emp.strip(), mun_emp.strip(), clasif),
                )
                conn.commit()
                conn.close()
                st.success(f"Empresa '{nombre_emp}' registrada correctamente.")
            except sqlite3.IntegrityError:
                st.warning("Ya existe una empresa con ese nombre.")

    conn = sqlite3.connect(DB_PATH)
    df_emp = pd.read_sql_query("SELECT id, nombre AS Empresa, nit AS NIT, municipio AS Municipio, clasificacion AS Clasificacion FROM empresas", conn)
    conn.close()
    st.dataframe(df_emp, use_container_width=True, hide_index=True)

# --- TAB 3: ACTUALIZAR ESTADOS ---
with tab3:
    st.subheader("Registrar Presentación o Pago")
    df_upd = obtener_matriz(periodo_actual)
    if df_upd.empty:
        st.info("Genera primero las obligaciones del periodo.")
    else:
        opciones = {f"[{r['Empresa']}] {r['Formulario']} - {r['Obligacion']} ({r['Estado']})": r["id"] for _, r in df_upd.iterrows()}
        sel_label = st.selectbox("Selecciona la obligación a actualizar", list(opciones.keys()))
        sel_id = opciones[sel_label]

        with st.form("form_upd"):
            nuevo_estado = st.selectbox("Estado", ["Pendiente", "Presentado", "No Aplica"])
            comprobante = st.text_input("N° de Confirmación / Mandamiento / DTE")
            obs = st.text_area("Observaciones / Riesgos identificados")
            btn_upd = st.form_submit_button("Guardar Cambio")

            if btn_upd:
                f_pres = date.today().isoformat() if nuevo_estado == "Presentado" else None
                conn = sqlite3.connect(DB_PATH)
                conn.execute(
                    "UPDATE control_cumplimiento SET estado = ?, fecha_presentacion = ?, comprobante = ?, observaciones = ? WHERE id = ?",
                    (nuevo_estado, f_pres, comprobante, obs, sel_id),
                )
                conn.commit()
                conn.close()
                st.success("Estado actualizado. Refresca la pestaña del Dashboard para ver el semáforo actualizado.")