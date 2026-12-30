import os
import sqlite3
from datetime import datetime
import pandas as pd
import streamlit as st
from google import genai

DB_NAME = "gestion_personal.db"
EXCEL_NAME = "carga_real.xlsx"

st.set_page_config(page_title="RRHH - Gestión y Chat IA", layout="wide")


def obtener_api_key():
    # 1. Leer desde Streamlit Community Cloud Secrets
    try:
        if "GEMINI_API_KEY" in st.secrets and str(st.secrets["GEMINI_API_KEY"]).strip():
            return str(st.secrets["GEMINI_API_KEY"]).strip()
    except Exception:
        pass

    # 2. Leer desde variable de entorno
    env_key = os.environ.get("GEMINI_API_KEY", "").strip()
    if env_key:
        return env_key

    # 3. Respaldo manual en la barra lateral
    return st.text_input(
        "Tu Gemini API Key",
        type="password",
        help="Pega tu clave de Google AI Studio si no está configurada en Secrets"
    )


# --- 1. BASE DE DATOS ---
def conectar():
    return sqlite3.connect(DB_NAME)


def inicializar_bd():
    with conectar() as conn:
        cur = conn.cursor()
        cur.execute("""
            CREATE TABLE IF NOT EXISTS personal (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                cedula TEXT NOT NULL,
                nombre TEXT NOT NULL,
                categoria TEXT NOT NULL,
                cargo TEXT,
                fecha_ingreso TEXT NOT NULL,
                fecha_egreso TEXT,
                estatus TEXT DEFAULT 'Activo'
            )
        """)
        cur.execute("""
            CREATE TABLE IF NOT EXISTS vacaciones (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                cedula TEXT NOT NULL,
                periodo TEXT NOT NULL,
                fecha_vencimiento TEXT,
                disfrutado TEXT DEFAULT 'NO',
                fecha_inicio TEXT,
                fecha_fin TEXT,
                dias_correspondientes INTEGER DEFAULT 0,
                dias_disfrutados INTEGER DEFAULT 0,
                dias_pendientes INTEGER DEFAULT 0
            )
        """)
        conn.commit()


def vaciar_bd():
    with conectar() as conn:
        conn.execute("DELETE FROM vacaciones")
        conn.execute("DELETE FROM personal")
        conn.commit()


def bd_tiene_personal():
    with conectar() as conn:
        cur = conn.cursor()
        cur.execute("SELECT COUNT(*) FROM personal")
        total = cur.fetchone()[0]
        return total > 0


def _limpiar_fecha(val):
    if pd.isna(val) or str(val).strip() in ("", "0", "None", "NaT", "nan"):
        return None
    dt = pd.to_datetime(val, dayfirst=True, errors="coerce")
    return dt.strftime("%Y-%m-%d") if pd.notna(dt) else None


def _a_entero(val, por_defecto=0):
    if pd.isna(val) or str(val).strip() in ("", "None", "nan"):
        return por_defecto
    try:
        return int(float(val))
    except Exception:
        return por_defecto


def importar_excel_real(ruta_excel=EXCEL_NAME):
    df_p = pd.read_excel(ruta_excel, sheet_name="PERSONAL")
    df_p.columns = [str(c).strip().upper() for c in df_p.columns]

    col_egreso = "FECHA DE EGRESO" if "FECHA DE EGRESO" in df_p.columns else (
        "DECHA DE EGRESO" if "DECHA DE EGRESO" in df_p.columns else None
    )

    with conectar() as conn:
        for _, r in df_p.iterrows():
            cedula = str(r.get("CEDULA", "")).strip()
            nombre = str(r.get("NOMBRE", "")).strip()
            if not cedula or cedula.lower() == "nan" or not nombre or nombre.lower() == "nan":
                continue

            categoria = str(r.get("CATEGORIA", "")).strip()
            cargo = str(r.get("CARGO", "")).strip() if pd.notna(r.get("CARGO")) else ""
            f_ing = _limpiar_fecha(r.get("FECHA DE INGRESO")) or datetime.today().strftime("%Y-%m-%d")
            f_egr = _limpiar_fecha(r.get(col_egreso)) if col_egreso else None
            estatus = "Egresado" if f_egr else "Activo"

            conn.execute("""
                INSERT INTO personal (cedula, nombre, categoria, cargo, fecha_ingreso, fecha_egreso, estatus)
                VALUES (?, ?, ?, ?, ?, ?, ?)
            """, (cedula, nombre, categoria, cargo, f_ing, f_egr, estatus))

        df_v = pd.read_excel(ruta_excel, sheet_name="VACACIONES")
        df_v.columns = [str(c).strip().upper() for c in df_v.columns]

        for _, v in df_v.iterrows():
            cedula = str(v.get("CEDULA", "")).strip()
            periodo = str(v.get("PERIODO", "")).strip()
            if not cedula or cedula.lower() == "nan" or not periodo or periodo.lower() == "nan":
                continue

            f_venc = _limpiar_fecha(v.get("FECHA DE VENCIMIENTO"))
            disf_raw = str(v.get("DISFRUTADO", "NO")).strip().upper()
            disfrutado = "SI" if disf_raw in ("SI", "SÍ", "S", "YES", "1", "TRUE") else "NO"

            f_ini = _limpiar_fecha(v.get("FECHA INICIO"))
            f_fin = _limpiar_fecha(v.get("FECHA FIN"))

            dias_corr = _a_entero(v.get("DIAS CORRESPONDIENTES"), 0)
            dias_disf = _a_entero(v.get("DIAS DISFRUTADOS"), 0)

            if "DIAS PENDIENTES" in df_v.columns and pd.notna(v.get("DIAS PENDIENTES")) and str(v.get("DIAS PENDIENTES")).strip() != "":
                dias_pend = _a_entero(v.get("DIAS PENDIENTES"), 0)
            else:
                dias_pend = 0 if disfrutado == "SI" else max(dias_corr - dias_disf, 0)

            if disfrutado == "SI" and dias_pend > 0 and dias_disf == 0 and dias_corr > 0:
                dias_disf = dias_corr
                dias_pend = 0

            conn.execute("""
                INSERT INTO vacaciones (
                    cedula, periodo, fecha_vencimiento, disfrutado,
                    fecha_inicio, fecha_fin, dias_correspondientes,
                    dias_disfrutados, dias_pendientes
                )
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, (
                cedula, periodo, f_venc, disfrutado,
                f_ini, f_fin, dias_corr, dias_disf, dias_pend
            ))

        conn.commit()


def obtener_personal():
    with conectar() as conn:
        return pd.read_sql_query("SELECT * FROM personal ORDER BY nombre, cedula", conn)


def obtener_vacaciones_con_estado():
    with conectar() as conn:
        df_v = pd.read_sql_query("""
            SELECT id, cedula, periodo, fecha_vencimiento, disfrutado,
                   fecha_inicio, fecha_fin, dias_correspondientes,
                   dias_disfrutados, dias_pendientes
            FROM vacaciones
            ORDER BY cedula, periodo
        """, conn)
        df_p = pd.read_sql_query("""
            SELECT cedula, nombre, categoria, cargo, estatus
            FROM personal
        """, conn)

    if df_v.empty:
        return df_v

    df_p_unico = df_p.drop_duplicates(subset=["cedula"], keep="first")
    df = df_v.merge(df_p_unico, on="cedula", how="left")
    df["nombre"] = df["nombre"].fillna("Sin registro en PERSONAL")
    df["categoria"] = df["categoria"].fillna("")
    df["estatus"] = df["estatus"].fillna("Activo")

    hoy = pd.Timestamp(datetime.today().date())
    dt_venc = pd.to_datetime(df["fecha_vencimiento"], errors="coerce")

    def calcular_estado(fila, idx):
        if fila["disfrutado"] == "SI":
            return "DISFRUTADO"
        venc = dt_venc.iloc[idx]
        if pd.notna(venc) and venc < hoy:
            return "VENCIDO"
        return "POR VENCER"

    df["estado"] = [calcular_estado(fila, i) for i, fila in df.iterrows()]
    df["dias_a_disfrutar_vencido"] = df.apply(
        lambda r: int(r["dias_pendientes"]) if r["estado"] == "VENCIDO" else 0,
        axis=1
    )
    return df


# --- 2. INICIALIZACIÓN ---
inicializar_bd()
if not bd_tiene_personal() and os.path.exists(EXCEL_NAME):
    try:
        importar_excel_real(EXCEL_NAME)
    except Exception:
        pass

st.title("Gestión de Personal y Vacaciones")

with st.sidebar:
    st.header("Configuración de IA")
    api_key = obtener_api_key()

    st.divider()
    st.header("Carga desde Excel")
    st.caption(f"Archivo esperado en `C:\\RRHH_App`: `{EXCEL_NAME}`")

    if st.button("🔄 Reemplazar BD con carga_real.xlsx", use_container_width=True):
        try:
            vaciar_bd()
            importar_excel_real(EXCEL_NAME)
            st.success("Base de datos actualizada desde carga_real.xlsx.")
            st.rerun()
        except Exception as e:
            st.error(f"Error al importar: {e}")

    if st.button("🗑️ Vaciar base de datos", use_container_width=True):
        vaciar_bd()
        st.warning("Base de datos vaciada.")
        st.rerun()

tab_vac, tab_per, tab_chat = st.tabs(["🏖️ Vacaciones", "👥 Personal", "🤖 Asistente IA"])

# --- PESTAÑA 1: VACACIONES ---
with tab_vac:
    st.subheader("Control de Periodos y Días por Vencimiento")
    df_vac = obtener_vacaciones_con_estado()

    if not df_vac.empty:
        vencidos = df_vac[df_vac["estado"] == "VENCIDO"]
        c1, c2, c3, c4 = st.columns(4)
        c1.metric("Periodos Vencidos", int(len(vencidos)))
        c2.metric("Días Vencidos por Disfrutar", int(vencidos["dias_a_disfrutar_vencido"].sum()))
        c3.metric("Por Vencer / Vigentes", int((df_vac["estado"] == "POR VENCER").sum()))
        c4.metric("Disfrutados", int((df_vac["estado"] == "DISFRUTADO").sum()))

        st.dataframe(
            df_vac[[
                "id", "cedula", "nombre", "periodo", "fecha_vencimiento",
                "disfrutado", "estado", "dias_correspondientes",
                "dias_disfrutados", "dias_pendientes", "dias_a_disfrutar_vencido"
            ]],
            use_container_width=True,
            hide_index=True
        )

        st.divider()
        st.markdown("#### Actualizar disfrute de un periodo")
        opciones = {
            f"ID {r['id']} - {r['nombre']} ({r['cedula']}) | {r['periodo']} [{r['estado']}]": int(r["id"])
            for _, r in df_vac.iterrows()
        }
        seleccion = st.selectbox("Selecciona el periodo", list(opciones.keys()))
        nuevo_disfrutado = st.radio("¿Ya lo disfrutó?", ["SI", "NO"], horizontal=True)
        f_ini = st.date_input("Fecha inicio (opcional)", value=None)
        f_fin = st.date_input("Fecha fin (opcional)", value=None)
        dias_disf_ing = st.number_input("Días disfrutados", min_value=0, max_value=90, value=0)
        dias_pend_ing = st.number_input("Días pendientes", min_value=0, max_value=90, value=0)

        if st.button("Guardar cambio de vacación"):
            with conectar() as conn:
                conn.execute("""
                    UPDATE vacaciones
                    SET disfrutado = ?, fecha_inicio = ?, fecha_fin = ?,
                        dias_disfrutados = ?, dias_pendientes = ?
                    WHERE id = ?
                """, (
                    nuevo_disfrutado,
                    f_ini.strftime("%Y-%m-%d") if f_ini else None,
                    f_fin.strftime("%Y-%m-%d") if f_fin else None,
                    int(dias_disf_ing),
                    int(dias_pend_ing),
                    opciones[seleccion]
                ))
                conn.commit()
            st.success("Periodo actualizado.")
            st.rerun()
    else:
        st.info("No hay registros de vacaciones aún. Haz clic en 'Reemplazar BD con carga_real.xlsx' en la barra lateral.")

# --- PESTAÑA 2: PERSONAL ---
with tab_per:
    st.subheader("Maestro de Personal")
    df_p = obtener_personal()
    if not df_p.empty:
        c1, c2 = st.columns(2)
        c1.metric("Registros en Personal", int(len(df_p)))
        c2.metric("Cédulas únicas", int(df_p["cedula"].nunique()))
        st.dataframe(df_p, use_container_width=True, hide_index=True)
    else:
        st.info("No hay personal cargado aún. Usa el botón de la barra lateral para importar `carga_real.xlsx`.")

# --- PESTAÑA 3: ASISTENTE IA ---
with tab_chat:
    st.subheader("Pregúntale a tu base de datos")

    if "mensajes" not in st.session_state:
        st.session_state.mensajes = []

    for msg in st.session_state.mensajes:
        with st.chat_message(msg["role"]):
            st.markdown(msg["content"])

    pregunta = st.chat_input("Ej: ¿Quiénes tienen periodos vencidos y cuántos días debe disfrutar cada uno?")
    if pregunta:
        st.session_state.mensajes.append({"role": "user", "content": pregunta})
        with st.chat_message("user"):
            st.markdown(pregunta)

        with st.chat_message("assistant"):
            if not api_key:
                respuesta = "Por favor, configura `GEMINI_API_KEY` en Secrets o pégala en la barra lateral izquierda para activar el chat."
            else:
                try:
                    txt_personal = obtener_personal().to_csv(index=False)
                    df_v_actual = obtener_vacaciones_con_estado()
                    txt_vacaciones = df_v_actual.to_csv(index=False)
                    fecha_hoy = datetime.today().strftime("%Y-%m-%d")

                    prompt = f"""
Eres un asistente de Recursos Humanos. Hoy es {fecha_hoy}.
Responde la pregunta del usuario ÚNICAMENTE usando los datos reales de la base de datos que te paso a continuación.
Si te preguntan por periodos vencidos o días que debe disfrutar un trabajador según un periodo vencido, fíjate en las columnas 'estado' (VENCIDO), 'periodo', 'dias_pendientes' y 'dias_a_disfrutar_vencido', y resume tanto por periodo como el total por persona cuando aplique.
Si un dato no aparece en las tablas, dilo claramente sin inventar.

TABLA PERSONAL (CSV):
{txt_personal}

TABLA VACACIONES CON ESTADO Y DÍAS (CSV):
{txt_vacaciones}

PREGUNTA DEL USUARIO:
{pregunta}
"""
                    client = genai.Client(api_key=api_key)
                    resp = client.models.generate_content(
                        model="gemini-3.5-flash-lite",
                        contents=prompt
                    )
                    respuesta = resp.text
                except Exception as e:
                    respuesta = f"Ocurrió un error al consultar la IA: {e}"

            st.markdown(respuesta)
            st.session_state.mensajes.append({"role": "assistant", "content": respuesta})
