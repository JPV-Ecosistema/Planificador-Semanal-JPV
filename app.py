# ---------------------------------------------------------
# IMPORTACIONES DEL SISTEMA
# ---------------------------------------------------------
import streamlit as st
import pandas as pd
import os
import json
import uuid
import gspread
from google.oauth2.service_account import Credentials
from datetime import datetime, timedelta

# ---------------------------------------------------------
# BLOQUE 0: CONFIGURACIÓN GENERAL Y PERSISTENCIA
# ---------------------------------------------------------
import streamlit as st
import pandas as pd
import os
import json
import uuid
from datetime import datetime, timedelta
import gspread
from google.oauth2.service_account import Credentials

st.set_page_config(page_title="JPV - OpsControl", layout="wide")

PERSISTENCE_DIR = "persistence"

def init_system():
    os.makedirs(PERSISTENCE_DIR, exist_ok=True)

def ahora_chile():
    """Hora actual en la zona horaria de los usuarios (America/Santiago), no la del
    servidor (Streamlit Cloud corre en UTC). Usar siempre esta función -y no
    datetime.now()- para cualquier fecha/hora que se compare contra "hoy" o se
    muestre como "cuándo pasó esto"."""
    import pytz
    return datetime.now(pytz.timezone('America/Santiago'))

def parsear_fecha_flexible(val):
    """Parsea una fecha de la Base Maestra (texto, serial de Excel o ya un valor
    ausente) a un date de Python, o None si no se puede. Acepta dd-mm-aaaa con
    dayfirst=True, PERO protege el formato ISO (aaaa-mm-dd, como guarda "Creado en"
    y "Último movimiento"): sin esa protección, pd.to_datetime(dayfirst=True) invierte
    día y mes incluso en fechas que empiezan con un año de 4 cifras (ej. "2026-11-05"
    se lee como 11 de mayo en vez de 5 de noviembre)."""
    try:
        if val is None or str(val).strip() in ('', 'nan', 'NaT', 'None'):
            return None
        s = str(val).strip()
        if s.isdigit() or (s.replace('.', '', 1).isdigit() and '.' in s):
            serial = int(float(s))
            if 30000 < serial < 60000:  # rango razonable de fechas Excel
                return (pd.Timestamp('1899-12-30') + pd.Timedelta(days=serial)).date()
        if len(s) >= 10 and s[4] == '-' and s[7] == '-':
            parsed = pd.to_datetime(s, errors='coerce')
        else:
            parsed = pd.to_datetime(s, dayfirst=True, errors='coerce')
        return parsed.date() if pd.notna(parsed) else None
    except Exception:
        return None

def calcular_caja_wip(df_realizados):
    """Separa las tareas Realizadas entre 'Caja' (IFL / Carta de Cobertura Rechazo:
    ingreso real) y 'WIP' (resto de categoría Operativa: trabajo en curso, sin
    ingreso todavía), contando cada caso una sola vez en cada grupo. Si un caso ya
    tiene una acción facturable, sus OTRAS acciones operativas realizadas no cuentan
    de nuevo como WIP: antes la clasificación era por fila y no por caso, así que el
    mismo honorario del caso se sumaba a la vez en Caja y en WIP."""
    if df_realizados.empty:
        vacio = df_realizados.iloc[0:0]
        return vacio, vacio
    cond_facturable = df_realizados['accion'].str.contains(
        r'Informe Final de Liquidación|Carta de Cobertura \(Rechazo\)', case=False, na=False
    )
    df_facturable = df_realizados[cond_facturable].drop_duplicates(subset=['Ajustador', 'numero_caso'])
    claves_facturables = set(zip(df_facturable['Ajustador'], df_facturable['numero_caso']))
    ya_facturable = pd.Series(
        [k in claves_facturables for k in zip(df_realizados['Ajustador'], df_realizados['numero_caso'])],
        index=df_realizados.index,
    )
    cond_wip = (df_realizados['categoria'] == 'Operativa') & (~cond_facturable) & (~ya_facturable)
    df_wip = df_realizados[cond_wip].drop_duplicates(subset=['Ajustador', 'numero_caso'])
    return df_facturable, df_wip

def calcular_conciliacion_mensual(ajustadores_validos, target_month_id, df_mes):
    """Para cada ajustador, concilia lo comprometido en su Plan Mensual con lo
    ejecutado en la semana que nunca pasó por ese plan ("Fuera del Plan"). La
    usan tanto la vista en vivo (renderizar_reporte_mensual_hitos) como el
    reporte Word/PPTX del mes, para que ambos muestren siempre los mismos
    números. Devuelve una lista de dicts, uno por ajustador con Plan Mensual
    registrado para ese mes."""
    import pandas as pd
    import pytz
    from datetime import datetime

    hoy_dt = datetime.now(pytz.timezone('America/Santiago')).date()
    if df_mes is None:
        df_mes = pd.DataFrame()

    # Un hito cuyo caso ya está Cerrado en la Base Maestra cuenta como Realizado aunque
    # nunca se haya marcado explícitamente (ej. el caso cerró directo con el Informe
    # Final sin pasar por un Informe Intermedio que sí estaba planificado). Sin esto,
    # ese hito queda "vencido sin agendar" para siempre y baja el % de Cumplimiento del
    # ajustador de forma permanente por un caso que ya no requiere ninguna acción.
    dict_estado_caso = cargar_dict_estado_caso()

    def _hito_cumplido(t):
        return t.get('estado_cumplimiento') == 'Realizado' or caso_esta_cerrado(dict_estado_caso, t.get('numero_caso'))

    def _fuera_de_plan_ajustador(ajustador):
        """Honorarios (UF) de casos Operativos Realizados en la semana para este
        ajustador, dentro del mes, que NUNCA pasaron por el Plan Mensual (sin
        id_mcl_origen válido). Se deduplica por caso: si un mismo caso tuvo más de
        una acción Realizada en el mes, su honorario no debe contarse dos veces
        -mismo criterio que calcular_caja_wip()-."""
        if df_mes.empty or 'Ajustador' not in df_mes.columns:
            return 0.0, 0, 0.0, 0
        df_aj = df_mes[
            (df_mes['Ajustador'].astype(str).str.strip().str.lower() == str(ajustador).strip().lower()) &
            (df_mes['categoria'] == 'Operativa') &
            (df_mes['estado_cumplimiento'] == 'Realizado')
        ]
        if df_aj.empty:
            return 0.0, 0, 0.0, 0
        if 'id_mcl_origen' in df_aj.columns:
            tiene_origen = df_aj['id_mcl_origen'].apply(_campo_valido)
        else:
            tiene_origen = pd.Series(False, index=df_aj.index)
        df_fuera = df_aj[~tiene_origen].drop_duplicates(subset=['numero_caso'])
        if df_fuera.empty:
            return 0.0, 0, 0.0, 0
        es_mcl = df_fuera['tramo_uf'].astype(str).str.contains('MCL|> 5', case=False, na=False)
        uf_total = float(pd.to_numeric(df_fuera['honorarios_estimados'], errors='coerce').fillna(0).sum())
        uf_mcl = float(pd.to_numeric(df_fuera[es_mcl]['honorarios_estimados'], errors='coerce').fillna(0).sum())
        return uf_total, len(df_fuera), uf_mcl, int(es_mcl.sum())

    filas = []
    for ajustador in ajustadores_validos:
        plan_mes = load_plan_mensual_local(ajustador, explicit_month_id=target_month_id)
        if not plan_mes:
            continue

        comprometidos = len(plan_mes)
        realizados = sum(1 for t in plan_mes if _hito_cumplido(t))
        vencidos_sin_agendar = 0
        for t in plan_mes:
            if _hito_cumplido(t) or _campo_valido(t.get('agendado_semana')):
                continue
            try:
                fec_obj = datetime.strptime(t['fecha_compromiso'], "%Y-%m-%d").date()
            except Exception:
                continue
            if fec_obj < hoy_dt:
                vencidos_sin_agendar += 1

        # --- Honorarios Realizados Según Plan (UF), deduplicado por caso ---
        vistos = set()
        uf_plan_realizado = 0.0
        for t in plan_mes:
            if not _hito_cumplido(t):
                continue
            caso = str(t.get('numero_caso', ''))
            if caso in vistos:
                continue
            vistos.add(caso)
            try:
                uf_plan_realizado += float(t.get('honorarios_estimados', 0) or 0)
            except (TypeError, ValueError):
                pass

        uf_fuera, cant_fuera, uf_fuera_mcl, cant_fuera_mcl = _fuera_de_plan_ajustador(ajustador)
        pct_cumplimiento = (realizados / comprometidos * 100) if comprometidos > 0 else 0.0

        filas.append({
            'Ajustador': ajustador,
            'Comprometidos': comprometidos,
            'Realizados': realizados,
            '% Cumplimiento': round(pct_cumplimiento, 1),
            'Vencidos sin Agendar': vencidos_sin_agendar,
            'Plan Realizado (UF)': round(uf_plan_realizado, 2),
            'Fuera del Plan (UF)': round(uf_fuera, 2),
            'Fuera del Plan — MCL (UF)': round(uf_fuera_mcl, 2),
            'Flujo Total del Mes (UF)': round(uf_plan_realizado + uf_fuera, 2),
        })
    return filas

def es_si(valor):
    """Compara un valor de la Base Maestra contra "Sí" tolerando mayúsculas, tildes
    y espacios (ej. 'Sí', 'SI', ' sí '). Un chequeo literal como "!= 'si'" trata "Sí"
    -con tilde, como viene en los datos reales- como si fuera "No", marcando casos
    con Preliminar como si no lo tuvieran."""
    import unicodedata
    s = str(valor).strip().lower()
    s = ''.join(c for c in unicodedata.normalize('NFD', s) if unicodedata.category(c) != 'Mn')
    return s in ('si', 's', 'yes', 'true', '1')

def _dict_sin_nan(d):
    """Quita las claves cuyo valor es NaN/NaT. Al convertir una fila de un DataFrame
    a dict con .to_dict(), pandas rellena con NaN cualquier columna que exista en
    OTRAS filas del mismo plan pero no en esta (ej. 'agendado_semana' solo lo tienen
    los hitos ya incorporados). Si eso se guarda tal cual, un .get('agendado_semana')
    posterior ve NaN -que en Python es verdadero- en vez de "no tiene esa clave"."""
    limpio = {}
    for k, v in d.items():
        try:
            if pd.isna(v):
                continue
        except (TypeError, ValueError):
            pass
        limpio[k] = v
    return limpio

def _campo_valido(valor):
    """Como bool(valor), pero NaN (float('nan')) cuenta como falso en vez de verdadero.
    Usar para cualquier campo opcional (ej. agendado_semana, id_mcl_origen) que pueda
    venir contaminado con NaN por el motivo explicado en _dict_sin_nan."""
    try:
        if pd.isna(valor):
            return False
    except (TypeError, ValueError):
        pass
    return bool(valor)

def cargar_dict_estado_caso():
    """Carga el Estado de cada caso desde la Base Maestra (BASE_MAESTRA.json), para
    saber si un caso ya está Cerrado aunque alguno de sus hitos del Plan Mensual nunca
    se haya marcado explícitamente como Realizado (ej. el caso cerró directo con el
    Informe Final sin pasar por un Informe Intermedio que sí estaba planificado).
    Devuelve {} si no hay Base Maestra local."""
    dict_estado_caso = {}
    filepath_bm = os.path.join(PERSISTENCE_DIR, "BASE_MAESTRA.json")
    if os.path.exists(filepath_bm):
        try:
            with open(filepath_bm, 'r', encoding='utf-8') as f:
                datos_bm = json.load(f)
                for row in datos_bm.get('data', []):
                    num = str(row.get('Número de caso', '')).strip()
                    if num:
                        dict_estado_caso[num] = str(row.get('Estado', '')).strip().lower()
        except Exception:
            pass
    return dict_estado_caso

def caso_esta_cerrado(dict_estado_caso, numero_caso):
    """True solo si la Base Maestra confirma que el caso está Cerrado. Un caso no
    encontrado se trata como NO cerrado: ante la duda, no se da por cerrado."""
    return dict_estado_caso.get(str(numero_caso).strip(), '') == 'cerrado'

# ÁREAS: agrupación de más alto nivel sobre la División, usada para ordenar y
# subdividir tablas (Ingeniería primero, luego Equipo Móvil, el resto al final). Se
# clasifica por palabra clave para no depender de que el texto de División calce exacto.
# (Antes estaba duplicado como función local idéntica en dos reportes distintos.)
ORDEN_AREAS = ['Ingeniería', 'Equipo Móvil', 'Otras / Sin Clasificar']

def clasificar_area(division_str):
    d = str(division_str or '').lower()
    if 'ingenier' in d:
        return 'Ingeniería'
    elif 'equipo móvil' in d or 'equipo movil' in d:
        return 'Equipo Móvil'
    return 'Otras / Sin Clasificar'

def indice_area(division_str):
    return ORDEN_AREAS.index(clasificar_area(division_str))

def generar_velocimetro_estatico(valor, titulo):
    """Dibuja un velocímetro (gauge) estático en PNG con matplotlib, para incrustar en
    reportes Word (a diferencia de los velocímetros de Plotly usados en pantalla, que
    no se pueden incrustar en un .docx). Pura y sin estado -antes estaba duplicada,
    idéntica, dentro de dos generadores de reportes distintos."""
    import io
    import numpy as np
    import matplotlib.pyplot as plt
    import matplotlib.patches as patches
    valor_seguro = min(max(float(valor), 0.0), 100.0)
    fig, ax = plt.subplots(figsize=(5, 3.2))
    center, radius, width = (0, 0), 1.0, 0.3

    def draw_wedge(start, end, color):
        wedge = patches.Wedge(center, radius, start, end, width=width, facecolor=color, edgecolor='gray', linewidth=1)
        ax.add_patch(wedge)

    draw_wedge(90, 180, '#d9534f')
    draw_wedge(36, 90, '#f0ad4e')
    draw_wedge(0, 36, '#28a745')

    angle_progress = 180 - (valor_seguro * 1.8)
    theta = np.linspace(np.radians(180), np.radians(angle_progress), 100)
    r_line = radius - (width / 2)
    ax.plot(r_line * np.cos(theta), r_line * np.sin(theta), color='black', linewidth=8, solid_capstyle='round')

    for t in [0, 20, 40, 60, 80, 100]:
        ang = np.radians(180 - t * 1.8)
        ax.plot([radius * np.cos(ang), (radius + 0.05) * np.cos(ang)], [radius * np.sin(ang), (radius + 0.05) * np.sin(ang)], color='gray', lw=1.5)
        ax.text((radius + 0.15) * np.cos(ang), (radius + 0.15) * np.sin(ang), str(t), ha='center', va='center', fontsize=10, color='#333333')

    ax.text(0, 0.15, f"{valor_seguro:.1f}%", ha='center', va='center', fontsize=28, fontweight='bold')
    ax.text(0, 1.25, titulo, ha='center', va='center', fontsize=16, color='#003366', fontweight='bold')
    ax.set_xlim(-1.3, 1.3)
    ax.set_ylim(-0.1, 1.4)
    ax.axis('off')

    buf = io.BytesIO()
    plt.savefig(buf, format='png', dpi=150, bbox_inches='tight', transparent=True)
    plt.close(fig)
    return buf.getvalue()

def get_week_identifier(offset_weeks=0):
    """Devuelve el ID de la semana (lunes a domingo) que contiene "hoy + offset_weeks".
    Se ancla siempre al lunes de esa semana: calcularlo sobre la fecha del día exacto
    partiría el ID a la mitad de semana en el cambio de año (ej. la semana del
    28-dic-2026 al 03-ene-2027 daría 2026_W52 de lunes a jueves y 2027_W00 de viernes
    a domingo)."""
    import pytz
    ahora_chile = datetime.now(pytz.timezone('America/Santiago'))
    target_date = ahora_chile + timedelta(weeks=offset_weeks)
    lunes_target = target_date - timedelta(days=target_date.weekday())
    return lunes_target.strftime("%Y_W%W")

def apply_custom_styles():
    st.markdown("""
        <style>
        .main { background-color: #f5f7f9; }
        .stButton>button { width: 100%; border-radius: 5px; height: 3em; background-color: #004a99; color: white; font-weight: bold;}
        .btn-guardar>button { background-color: #217346; color: white; width: 100%; height: 3em; margin-top: 20px;}
        .stDataFrame { border: 1px solid #c4ced4; }
        .marco-caso { background-color: white; padding: 15px; border-radius: 5px; border-left: 5px solid #217346; margin-bottom: 10px; box-shadow: 0 1px 3px rgba(0,0,0,0.1); }
        .marco-gestion { background-color: white; padding: 15px; border-radius: 5px; border-left: 5px solid #004a99; margin-bottom: 10px; box-shadow: 0 1px 3px rgba(0,0,0,0.1); }
        .tarea-marco { background-color: white; padding: 15px; border-radius: 5px; border-left: 5px solid #004a99; margin-bottom: 10px; box-shadow: 0 1px 3px rgba(0,0,0,0.1); }
        .tarea-realizada { border-left: 5px solid #217346; opacity: 0.8; }
        h1, h2, h3, h4 { color: #003366 !important; font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; }
        </style>
    """, unsafe_allow_html=True)

init_system()
apply_custom_styles()

# ---------------------------------------------------------
# HELPERS DEL "CENTRO DE DESCARGAS": tarjetas de reporte agrupadas por tema,
# reutilizados por todas las vistas que ofrecen reportes para descargar.
# ---------------------------------------------------------
C_BADGE_WORD = ('#2B579A', '#EAF1FB')
C_BADGE_EXCEL = ('#1D6F42', '#E9F6EE')
C_BADGE_PPTX = ('#C0401B', '#FDEEE8')
C_BADGE_ZIP = ('#5B2C6F', '#F1E9F5')
C_BADGE_CSV = ('#475569', '#EEF1F4')

def grupo_descargas(titulo, color_borde):
    st.markdown(f'<div class="marco-gestion" style="border-left-color:{color_borde}; margin-top:18px;"><h4 style="margin:0;">{titulo}</h4></div>', unsafe_allow_html=True)

def fila_descarga(badge_texto, badge_colores, titulo, descripcion):
    color_fg, color_bg = badge_colores
    col_b, col_i = st.columns([1, 7])
    with col_b:
        st.markdown(
            f'<div style="margin-top:6px; text-align:center; background:{color_bg}; color:{color_fg}; '
            f'font-size:10px; font-weight:700; letter-spacing:.03em; padding:4px 6px; border-radius:12px;">{badge_texto}</div>',
            unsafe_allow_html=True
        )
    with col_i:
        st.markdown(f"**{titulo}**")
        st.caption(descripcion)

# ---------------------------------------------------------
# BLOQUE 1: FUNCIONES DE MEMORIA Y BASE DE DATOS LOCAL/NUBE
# VERSIÓN: 2.1.5 (Advertencia de Filtros en Reporte de Acciones)
# ---------------------------------------------------------
@st.cache_resource(show_spinner=False)
def _crear_cliente_google():
    """Crea y autoriza el cliente de gspread. cache_resource (no cache_data: esto es
    una conexión, no datos) evita re-autenticar en cada rerun. Si falla, lanza la
    excepción -no devuelve None- para que Streamlit NUNCA cachee un fallo transitorio;
    la próxima llamada reintenta la autenticación desde cero en vez de quedar "pegada"
    en None hasta que se reinicie el proceso."""
    scope = ['https://www.googleapis.com/auth/spreadsheets', 'https://www.googleapis.com/auth/drive']
    creds = Credentials.from_service_account_info(st.secrets["gcp_service_account"], scopes=scope)
    return gspread.authorize(creds)

def get_google_client():
    try:
        if "gcp_service_account" in st.secrets and "google_sheet_url" in st.secrets:
            return _crear_cliente_google()
    except Exception as e:
        st.error(f"⚠️ Error crítico de conexión a Google Cloud: {e}")
    return None

def con_reintento(func, intentos=3, espera_inicial=1.5):
    """Ejecuta func() reintentando con backoff exponencial si Google responde 429 (cuota
    excedida). Un hipo transitorio de cuota no debe dejar vacías pantallas que se recuperan
    solas desde la nube (Base Maestra, planes semanales/mensuales) cuando el contenedor
    despierta sin caché local."""
    import time
    espera = espera_inicial
    for intento in range(intentos):
        try:
            return func()
        except Exception as e:
            if "429" in str(e) and intento < intentos - 1:
                time.sleep(espera)
                espera *= 2
                continue
            raise

def get_google_sheet():
    client = get_google_client()
    if client:
        try:
            doc = client.open_by_url(st.secrets["google_sheet_url"])
            try:
                return doc.worksheet("Hoja 1")
            except gspread.exceptions.WorksheetNotFound:
                return doc.sheet1
        except Exception as e:
            st.error(f"⚠️ Error al abrir la hoja de cálculo: {e}")
    return None

@st.cache_data(ttl=60, show_spinner=False)
def cargar_etapas_pipeline():
    """Lee la 'Etapa del Caso' que gestiona JPV Pipeline (hoja Pipeline_Backup del mismo
    Google Sheet compartido) y devuelve un diccionario numero_caso -> etapa.

    Este flag lo edita y confirma exclusivamente el Pipeline; aquí es solo lectura (sin
    sincronización de vuelta). Se cachea 60 segundos, igual que las lecturas propias de
    Pipeline, para no competir por la misma cuota de la API de Google Sheets."""
    import re
    client = get_google_client()
    if not client:
        return {}
    try:
        doc = client.open_by_url(st.secrets["google_sheet_url"])
        ws = doc.worksheet("Pipeline_Backup")
        metadata = ws.row_values(1)
        if len(metadata) < 2 or metadata[0] != "FECHA_ACTUALIZACION":
            return {}
        registros = ws.get_all_records(head=2)
        etapas = {}
        for fila in registros:
            numero_caso = re.sub(r'\.0$', '', str(fila.get('Número de caso', '')).strip())
            etapa = str(fila.get('Etapa del Caso', '')).strip()
            if numero_caso and etapa:
                etapas[numero_caso] = etapa
        return etapas
    except Exception:
        return {}

def load_master_base():
    """Carga y devuelve el DataFrame de la Base Maestra sin renderizar UI."""
    filepath = os.path.join(PERSISTENCE_DIR, "BASE_MAESTRA.json")
    df_local = None

    # 1. Recuperación en silencio desde Google Sheets si no hay base local
    if not os.path.exists(filepath):
        client = get_google_client()
        if client:
            try:
                def _leer():
                    doc = client.open_by_url(st.secrets["google_sheet_url"])
                    ws = doc.worksheet("Base_Maestra")
                    metadata = ws.row_values(1)
                    registros = ws.get_all_records(head=2) if len(metadata) >= 2 and metadata[0] == "FECHA_ACTUALIZACION" else None
                    return metadata, registros
                metadata, registros = con_reintento(_leer)
                if registros is not None:
                    fecha_str = metadata[1]
                    df_local = pd.DataFrame(registros)
                    datos_guardar = {"fecha": fecha_str, "data": df_local.to_dict(orient="records")}
                    with open(filepath, 'w', encoding='utf-8') as f:
                        json.dump(datos_guardar, f, ensure_ascii=False)
            except Exception:
                pass

    # 2. Lectura de caché local
    if os.path.exists(filepath):
        try:
            with open(filepath, 'r', encoding='utf-8') as f:
                datos = json.load(f)
                df_local = pd.DataFrame(datos['data'])
        except Exception:
            pass

    return df_local


def render_sidebar_base_maestra():
    """Renderiza el widget de Base Maestra en el sidebar. Llamar UNA SOLA VEZ desde main()."""
    filepath = os.path.join(PERSISTENCE_DIR, "BASE_MAESTRA.json")
    fecha_actualizacion = None

    if os.path.exists(filepath):
        try:
            with open(filepath, 'r', encoding='utf-8') as f:
                datos = json.load(f)
                fecha_actualizacion = datetime.strptime(datos['fecha'], "%Y-%m-%d %H:%M:%S")
        except Exception:
            pass

    st.sidebar.header("📁 Base Maestra")
    necesita_actualizacion = True
    if fecha_actualizacion:
        dias = (ahora_chile().replace(tzinfo=None) - fecha_actualizacion).days
        if dias <= 7:
            st.sidebar.success(f"✅ Base actualizada hace {dias} días ({fecha_actualizacion.strftime('%d/%m/%Y')})")
            necesita_actualizacion = False
        else:
            st.sidebar.error(f"🚨 Base caducada (hace {dias} días). Requiere actualización urgente.")
    else:
        st.sidebar.warning("⚠️ No hay base de datos en el sistema.")

    with st.sidebar.expander("📥 Subir / Actualizar Base Maestra", expanded=necesita_actualizacion):
        st.warning("💡 **Requisito del Excel:** El reporte de acciones extraído del sistema debe contemplar a **todas las divisiones de la gerencia**. Antes de subirlo, verifique que no existan filtros que oculten a los ajustadores y asegúrese de **excluir** los casos en estado *Anulado* o *Cerrado*.")
        uploaded_file = st.file_uploader("Cargar 'Reporte de Acciones'", type=["xlsx", "csv"], key="uploader_base_maestra")
        if uploaded_file is not None:
            file_signature = f"{uploaded_file.name}_{uploaded_file.size}"
            if st.session_state.get("ultima_base_procesada") != file_signature:
                try:
                    if uploaded_file.name.endswith('.xlsx'):
                        df_nuevo = pd.read_excel(uploaded_file, skiprows=5)
                    else:
                        df_nuevo = pd.read_csv(uploaded_file, skiprows=5)

                    df_nuevo = df_nuevo.fillna("")
                    for col in df_nuevo.columns:
                        df_nuevo[col] = df_nuevo[col].astype(str)
                        df_nuevo[col] = df_nuevo[col].apply(
                            lambda x: "" if str(x).strip().lower() in ["nan", "nat", "none", "<na>", "inf", "-inf"] else x
                        )

                    fecha_hoy = ahora_chile().strftime("%Y-%m-%d %H:%M:%S")
                    datos_guardar = {"fecha": fecha_hoy, "data": df_nuevo.to_dict(orient="records")}
                    with open(filepath, 'w', encoding='utf-8') as f:
                        json.dump(datos_guardar, f, ensure_ascii=False)

                    try:
                        client = get_google_client()
                        if client:
                            doc = client.open_by_url(st.secrets["google_sheet_url"])
                            try:
                                ws = doc.worksheet("Base_Maestra")
                            except Exception:
                                ws = doc.add_worksheet(title="Base_Maestra", rows="100", cols="100")
                            matriz = [["FECHA_ACTUALIZACION", fecha_hoy]]
                            matriz.append(df_nuevo.columns.astype(str).tolist())
                            matriz.extend(df_nuevo.values.tolist())
                            # Escribe primero la data nueva (nunca deja la pestaña vacía si esto
                            # falla) y solo después recorta filas sobrantes de una carga anterior
                            # más larga; si el resize falla, a lo más quedan filas viejas de más.
                            ws.update("A1", matriz)
                            try:
                                ws.resize(rows=len(matriz))
                            except Exception:
                                pass
                        st.success("¡Base Maestra procesada y asegurada en la nube corporativa!")
                    except Exception as cloud_error:
                        if "429" in str(cloud_error):
                            st.warning("⚠️ Base guardada localmente con éxito. Google Cloud está en pausa (Límite 429 de peticiones). Puedes operar tu planificador normalmente.")
                        else:
                            st.warning(f"⚠️ Base guardada localmente. Hubo un detalle con el respaldo en nube: {cloud_error}")

                    st.session_state["ultima_base_procesada"] = file_signature
                    st.rerun()
                except Exception as e:
                    st.error(f"Error crítico al procesar el Excel: {e}")

def limpiar_monto_mcl(valor):
    if pd.isna(valor) or str(valor).strip() in ["", "nan", "NaN", "NaT"]: return 0.0
    if isinstance(valor, (int, float)): return float(valor)
    
    v_str = str(valor).strip().replace('$', '').replace(' ', '')
    if '.' in v_str and ',' in v_str:
        if v_str.rfind(',') > v_str.rfind('.'):
            v_str = v_str.replace('.', '').replace(',', '.')
        else:
            v_str = v_str.replace(',', '')
    elif ',' in v_str:
        v_str = v_str.replace(',', '.')
        
    try:
        return float(v_str)
    except:
        return 0.0

def calcular_tramo_mcl(fila):
    valor = 0.0
    divisa = str(fila.get('Divisa', '')).upper()
    col_perdida = 'Perdida bruta (en moneda del caso)'
    
    if col_perdida in fila and pd.notna(fila[col_perdida]):
        valor = limpiar_monto_mcl(fila[col_perdida])

    is_mcl = False
    tramo_str = "<= 1000 UF"
    
    if 'USD' in divisa or 'US$' in divisa or 'DÓLAR' in divisa or 'DOLAR' in divisa:
        if valor > 200000:
            is_mcl = True
            tramo_str = "> 200.000 USD (MCL)"
        else:
            tramo_str = "<= 200.000 USD"
    else: 
        if valor <= 1000: tramo_str = "<= 1000 UF"
        elif valor <= 5000: tramo_str = "> 1000 Y <= 5000 UF"
        else:
            is_mcl = True
            tramo_str = "> 5000 UF (MCL)"
            
    return tramo_str, is_mcl

def get_month_identifier(offset_months=0):
    import pytz
    now = datetime.now(pytz.timezone('America/Santiago'))
    year, month = divmod(now.year * 12 + (now.month - 1) + offset_months, 12)
    return f"{year}_{month + 1:02d}"

def sync_from_cloud(filename, filepath):
    """Intenta restaurar filename desde Google Sheets. Devuelve la lista/datos si lo
    encuentra, [] si la hoja no tiene ese archivo (no existe) o no hay nube configurada,
    o None si hubo un error leyendo la nube -- en ese caso NO hay que asumir que el plan
    está vacío."""
    sheet = get_google_sheet()
    if not sheet:
        return []
    try:
        registros = con_reintento(lambda: sheet.get_all_records())
    except Exception:
        return None
    for fila in registros:
        if str(fila.get('Archivo', '')) == filename:
            datos_json = json.loads(fila.get('JSON_Data', '[]'))
            with open(filepath, 'w', encoding='utf-8') as f:
                json.dump(datos_json, f, ensure_ascii=False, indent=4)
            return datos_json
    return []

def _marcar_carga_incierta(filepath, incierta):
    """Registra si la última carga de filepath pudo o no verificarse contra la nube.
    save_plan_actualizado usa esto para bloquear un guardado que sobrescribiría datos
    que nunca llegamos a confirmar que no existían."""
    clave = f"_carga_incierta::{filepath}"
    if incierta:
        st.session_state[clave] = True
    else:
        st.session_state.pop(clave, None)

def load_plan_semanal(ajustador, offset_weeks=0):
    week_id = get_week_identifier(offset_weeks)
    ajustador_normalizado = " ".join(str(ajustador).split())
    filename = f"plan_{ajustador_normalizado.replace(' ', '_')}_{week_id}.json"
    filepath = os.path.join(PERSISTENCE_DIR, filename)
    if os.path.exists(filepath):
        with open(filepath, 'r', encoding='utf-8') as f:
            _marcar_carga_incierta(filepath, False)
            return json.load(f), filepath
    else:
        data = sync_from_cloud(filename, filepath)
        if data is None:
            _marcar_carga_incierta(filepath, True)
            st.warning("⚠️ No se pudo verificar en la nube si ya existía un plan guardado para esta semana. Por seguridad no se podrá guardar hasta recargar la página con conexión estable.")
            return [], filepath
        _marcar_carga_incierta(filepath, False)
        return data, filepath

def load_plan_mensual(ajustador, offset_months=0, explicit_month_id=None):
    month_id = explicit_month_id if explicit_month_id else get_month_identifier(offset_months)
    ajustador_normalizado = " ".join(str(ajustador).split())
    filename = f"plan_mensual_mcl_{ajustador_normalizado.replace(' ', '_')}_{month_id}.json"
    filepath = os.path.join(PERSISTENCE_DIR, filename)
    if os.path.exists(filepath):
        with open(filepath, 'r', encoding='utf-8') as f:
            _marcar_carga_incierta(filepath, False)
            return json.load(f), filepath
    else:
        data = sync_from_cloud(filename, filepath)
        if data is None:
            _marcar_carga_incierta(filepath, True)
            st.warning("⚠️ No se pudo verificar en la nube si ya existía un plan mensual guardado. Por seguridad no se podrá guardar hasta recargar la página con conexión estable.")
            return [], filepath
        _marcar_carga_incierta(filepath, False)
        return data, filepath

def load_plan_mensual_local(ajustador, offset_months=0, explicit_month_id=None):
    """Igual que load_plan_mensual, pero solo lee el archivo local: nunca llama a
    Google Sheets. Para usos informativos (ej. alertas) que no deben sumar carga
    a la cuota de la API."""
    month_id = explicit_month_id if explicit_month_id else get_month_identifier(offset_months)
    ajustador_normalizado = " ".join(str(ajustador).split())
    filename = f"plan_mensual_mcl_{ajustador_normalizado.replace(' ', '_')}_{month_id}.json"
    filepath = os.path.join(PERSISTENCE_DIR, filename)
    if os.path.exists(filepath):
        with open(filepath, 'r', encoding='utf-8') as f:
            return json.load(f)
    return []

def save_plan_actualizado(filepath, data):
    """Guarda localmente (siempre) e intenta sincronizar con Google Sheets.
    Devuelve True si el guardado en la nube fue exitoso o no aplica (sin conexión
    configurada), False si falló. Quien llama debe usar este valor para NO mostrar
    éxito ni hacer st.rerun() cuando es False, así el error queda visible en pantalla."""
    if st.session_state.get(f"_carga_incierta::{filepath}"):
        st.error("❌ No se puede guardar: la última carga de este archivo no se pudo verificar contra la nube (posible falla de conexión), así que guardar ahora podría borrar datos que no llegamos a ver. Recarga la página con conexión estable e intenta de nuevo.")
        return False

    with open(filepath, 'w', encoding='utf-8') as f:
        json.dump(data, f, ensure_ascii=False, indent=4)

    sheet = get_google_sheet()
    if not sheet:
        return True

    try:
        filename = os.path.basename(filepath)
        json_str = json.dumps(data, ensure_ascii=False)
        fecha_upd = ahora_chile().strftime("%Y-%m-%d %H:%M:%S")

        headers = con_reintento(lambda: sheet.row_values(1))

        if not headers:
            sheet.append_row(['Archivo', 'JSON_Data', 'Ultima_Actualizacion'])
            sheet.append_row([filename, json_str, fecha_upd])
            return True

        if 'Archivo' not in headers:
            st.error("❌ No se pudo guardar en la nube: la hoja tiene datos pero no tiene la columna 'Archivo' esperada. Revísala manualmente (no se borró nada).")
            return False

        col_archivo_idx = headers.index('Archivo') + 1
        archivos_en_nube = sheet.col_values(col_archivo_idx)

        if filename in archivos_en_nube:
            fila_idx = archivos_en_nube.index(filename) + 1
            rango = f'A{fila_idx}:C{fila_idx}'
            sheet.update(rango, [[filename, json_str, fecha_upd]])
        else:
            sheet.append_row([filename, json_str, fecha_upd])
        return True
    except Exception as e:
        st.error(f"❌ Error al escribir en Google Sheets: {e}")
        return False

def respaldar_plan_antes_de_anular(path_boveda, plan_actual):
    """Guarda una copia del plan justo antes del botón de pánico "Anular Plan
    Completo", para que un clic accidental no sea irrecuperable. Reutiliza
    save_plan_actualizado con un nombre de archivo nuevo (no 'plan_...', para que el
    resto de la app no la confunda con un plan vigente) -así la copia también queda
    sincronizada en Google Sheets, no solo en el disco efímero del contenedor. No
    bloquea la anulación si el respaldo falla (igual queda el historial de versiones
    de Google Sheets como red de seguridad); solo avisa."""
    if not plan_actual:
        return True
    nombre_original = os.path.basename(path_boveda)
    timestamp = ahora_chile().strftime("%Y%m%d_%H%M%S")
    filepath_respaldo = os.path.join(PERSISTENCE_DIR, f"_respaldo_anulado_{timestamp}_{nombre_original}")
    try:
        return save_plan_actualizado(filepath_respaldo, plan_actual)
    except Exception as e:
        st.warning(f"⚠️ No se pudo guardar la copia de respaldo automática antes de anular: {e}")
        return False

def propagar_estado_a_hito_mensual(ajustador, id_mcl_origen, mes_hint, nuevo_estado_cumplimiento, nueva_fecha_ejecucion, nuevo_agendado_semana=None):
    """Si una tarea del Plan Semanal proviene de un hito del Plan Mensual (id_mcl_origen),
    refleja su estado de cumplimiento (y fecha real de ejecución) en el hito de origen,
    para que completar la tarea semanal también complete el hito mensual automáticamente.
    Solo busca en archivos locales ya sincronizados (no dispara llamadas a Google Sheets
    para archivos inexistentes).

    nuevo_agendado_semana es opcional: al reprogramar la tarea semanal a otra semana, se
    usa para actualizar también en qué semana quedó "agendado" el hito de origen (si no
    se pasa, el agendado_semana del hito no se toca)."""
    if not id_mcl_origen:
        return
    ajustador_normalizado = " ".join(str(ajustador).split())
    candidatos = []
    if mes_hint:
        candidatos.append(mes_hint)
    for _off in (0, -1, -2, 1):
        _mid = get_month_identifier(_off)
        if _mid not in candidatos:
            candidatos.append(_mid)

    for mid in candidatos:
        filename = f"plan_mensual_mcl_{ajustador_normalizado.replace(' ', '_')}_{mid}.json"
        filepath = os.path.join(PERSISTENCE_DIR, filename)
        if not os.path.exists(filepath):
            continue
        try:
            with open(filepath, 'r', encoding='utf-8') as f:
                datos_mes = json.load(f)
        except Exception:
            continue

        encontrado = False
        modificado = False
        for t in datos_mes:
            if t.get('id_transaccion') == id_mcl_origen:
                encontrado = True
                if t.get('estado_cumplimiento') != nuevo_estado_cumplimiento:
                    t['estado_cumplimiento'] = nuevo_estado_cumplimiento
                    modificado = True
                # Si se desmarca (vuelve a Pendiente), la fecha de ejecución también se
                # limpia: un hito Pendiente no debería conservar una fecha real de cuando
                # estuvo marcado Realizado.
                fecha_deseada = nueva_fecha_ejecucion if nuevo_estado_cumplimiento == 'Realizado' else ''
                if t.get('fecha_ejecucion', '') != fecha_deseada:
                    t['fecha_ejecucion'] = fecha_deseada
                    modificado = True
                if nuevo_agendado_semana is not None and t.get('agendado_semana', '') != nuevo_agendado_semana:
                    t['agendado_semana'] = nuevo_agendado_semana
                    modificado = True
                break
        if encontrado:
            if modificado:
                save_plan_actualizado(filepath, datos_mes)
            return

def opciones_semanas_futuras(n=8):
    """Lista las próximas n semanas (lunes a viernes) a partir de la semana siguiente a
    la actual, para elegir como destino al reprogramar una actividad no ejecutada.
    Devuelve una lista de tuplas (offset_semanas, etiqueta)."""
    ahora = ahora_chile()
    opciones = []
    for off in range(1, n + 1):
        target_date = ahora + timedelta(weeks=off)
        lunes = target_date.date() - timedelta(days=target_date.weekday())
        viernes = lunes + timedelta(days=4)
        etiqueta = f"Semana del {lunes.strftime('%d/%m')} al {viernes.strftime('%d/%m')}"
        opciones.append((off, etiqueta))
    return opciones

def reprogramar_actividad_semana_futura(ajustador, tarea, offset_semanas_destino):
    """Mueve una actividad que no se ejecutó a una semana futura: la agrega al plan de
    la semana destino con una fecha de compromiso nueva (el lunes de esa semana), estado
    reiniciado a 'Pendiente' y sin fecha de ejecución, conservando el caso/acción/
    honorarios. No modifica el plan de origen -eso lo hace el llamador, solo después de
    confirmar que este guardado tuvo éxito-, para no perder la actividad si falla el
    guardado en la semana destino.

    Si la actividad venía de un hito del Plan Mensual (id_mcl_origen), también actualiza
    el agendado_semana de ese hito para que quede apuntando a la nueva semana -si no,
    seguiría figurando "agendado" en la semana vieja donde ya no está-.

    Devuelve (exito, week_id_destino)."""
    plan_destino, filepath_destino = load_plan_semanal(ajustador, offset_weeks=offset_semanas_destino)
    ahora = ahora_chile()
    target_date = ahora + timedelta(weeks=offset_semanas_destino)
    lunes_destino = target_date.date() - timedelta(days=target_date.weekday())
    week_id_destino = get_week_identifier(offset_semanas_destino)

    tarea_nueva = dict(tarea)
    tarea_nueva.pop('_posicion_original', None)
    tarea_nueva['id_transaccion'] = str(uuid.uuid4())
    tarea_nueva['fecha_compromiso'] = lunes_destino.strftime('%Y-%m-%d')
    tarea_nueva['estado_cumplimiento'] = 'Pendiente'
    tarea_nueva['fecha_ejecucion'] = ''
    tarea_nueva['tipo_actividad'] = 'Programada'
    plan_destino.append(tarea_nueva)

    if not save_plan_actualizado(filepath_destino, plan_destino):
        return False, week_id_destino

    if tarea.get('id_mcl_origen'):
        propagar_estado_a_hito_mensual(
            ajustador,
            tarea.get('id_mcl_origen'),
            tarea.get('id_mcl_origen_mes', ''),
            tarea.get('estado_cumplimiento', 'Pendiente'),
            tarea.get('fecha_ejecucion', ''),
            nuevo_agendado_semana=week_id_destino,
        )
    return True, week_id_destino

def load_observaciones_sin_preliminar():
    """Carga las Observaciones (razón de no envío del Preliminar) guardadas por caso.

    Persisten por N° de caso, no por semana/reporte: una vez escritas se recuerdan la
    próxima vez que ese caso aparezca en el listado de 'Casos sin Informe Preliminar',
    en cualquier semana, hasta que alguien las actualice o el caso consiga su Preliminar.
    Devuelve un dict numero_caso -> {"observacion": str, "fecha_actualizacion": str}."""
    filename = "observaciones_sin_preliminar.json"
    filepath = os.path.join(PERSISTENCE_DIR, filename)
    if os.path.exists(filepath):
        try:
            with open(filepath, 'r', encoding='utf-8') as f:
                datos = json.load(f)
                return datos if isinstance(datos, dict) else {}
        except Exception:
            return {}
    datos = sync_from_cloud(filename, filepath)
    return datos if isinstance(datos, dict) else {}

def save_observaciones_sin_preliminar(datos):
    filename = "observaciones_sin_preliminar.json"
    filepath = os.path.join(PERSISTENCE_DIR, filename)
    return save_plan_actualizado(filepath, datos)

# ---------------------------------------------------------
# BLOQUE 2: VISTA - PLANIFICADOR (SEMANAL Y MENSUAL MCL)
# VERSIÓN: 2.4.4 (Candado Inteligente con Extensión por Feriados)
# ---------------------------------------------------------
def vista_planificador(modo="Semanal"):
    import pandas as pd
    import json
    import os
    import uuid
    import pytz
    from datetime import datetime, timedelta
    
    # Motor de feriados (Requiere añadir 'holidays' a requirements.txt)
    try:
        import holidays
        feriados_cl = holidays.Chile()
    except ImportError:
        feriados_cl = []

    # --- RELOJ Y ZONA HORARIA (CHILE) ---
    tz_chile = pytz.timezone('America/Santiago')
    ahora_chile = datetime.now(tz_chile)
    hoy_dt = ahora_chile.date()

    col_t1, col_t2 = st.columns([2, 1])
    with col_t1:
        if modo == "Semanal":
            st.title("🗓️ Planificador Semanal")
            st.markdown("Seleccione los casos de la Base Maestra que proyecta gestionar.")
        else:
            st.title("🏆 Planificador Mensual")
            st.markdown("Planificación estratégica de compromisos mensuales por caso.")
            
    with col_t2:
        st.markdown("<br>", unsafe_allow_html=True)
        if modo == "Semanal":
            semana_opcion = st.radio("¿Qué semana estás planificando?", ["Semana Actual", "Próxima Semana"], horizontal=True)
            offset_weeks = 0 if semana_opcion == "Semana Actual" else 1
            offset_months = 0
        else:
            mes_opcion = st.radio("¿Qué mes estás planificando?", ["Mes Actual", "Próximo Mes"], horizontal=True)
            offset_months = 0 if mes_opcion == "Mes Actual" else 1
            offset_weeks = 0
            
        # Reloj visible para el ajustador
        st.markdown(f"<div style='text-align: right; color: #6c757d; font-size: 14px; margin-top: 5px;'>🕒 Hora Oficial del Sistema (Chile): <b>{ahora_chile.strftime('%H:%M')} hrs</b></div>", unsafe_allow_html=True)
            
    CATALOGO_ACCIONES = {
        "En Ajuste": ["Revisión de cobertura", "Revisión de antecedentes", "Otro / Manual"],
        "Inspección": ["Presencial", "Remota", "Otro / Manual"],
        "Correos": ["Solicitud de Antecedentes", "Reiteracion 1", "Reiteracion 2", "Reiteracion 3", "Ultimatum", "Cierre por falta de interés", "Otro / Manual"],
        "Reunión": ["Presencial", "Presentación pptx", "On line", "Presentacion on line", "Otro / Manual"],
        "Preparar Informe": ["Acta de Inspección", "Preliminar Extendido", "Preliminar Corto", "Carta de Análisis de Pérdidas", "Carta de Cobertura (Rechazo)", "Informe Intermedio 1", "Informe Intermedio 2", "Informe Intermedio 3", "Informe Intermedio 4", "Informe Intermedio 5", "Informe Intermedio", "Informe Final de Liquidación", "Respuesta a Impugnación", "Ademdum", "Otro / Manual"],
        "Otra Acción (Manual)": ["Describir manualmente"]
    }

    # Catálogo simplificado para el Plan Mensual: solo hitos/objetivos (sin el detalle
    # granular de ajustes, correos e inspecciones que sí aplica semana a semana).
    HITOS_MENSUALES = [
        ("Ajuste", "En Ajuste - Revisión de cobertura"),
        ("Análisis de Antecedentes", "En Ajuste - Revisión de antecedentes"),
        ("Acta de Inspección", "Preparar Informe - Acta de Inspección"),
        ("Preliminar", "Preparar Informe - Preliminar"),
        ("Informe Intermedio", "Preparar Informe - Informe Intermedio"),
        ("Informe Final de Liquidación", "Preparar Informe - Informe Final de Liquidación"),
        ("Carta de Cobertura (Rechazo)", "Preparar Informe - Carta de Cobertura (Rechazo)"),
        ("Carta de Análisis de Pérdidas", "Preparar Informe - Carta de Análisis de Pérdidas"),
        ("Respuesta a Impugnación", "Preparar Informe - Respuesta a Impugnación"),
        ("Ademdum", "Preparar Informe - Ademdum"),
    ]

    # --- CANDADO TEMPORAL INTELIGENTE (VENTANA DE COMPROMISO) ---
    es_adicional = False
    fecha_default_planificacion = ahora_chile.date()
    if modo == "Semanal":
        target_date = ahora_chile + timedelta(weeks=offset_weeks)
        lunes_target = target_date.date() - timedelta(days=target_date.weekday())
        viernes_prev = lunes_target - timedelta(days=3)
        fecha_default_planificacion = lunes_target

        # Lógica de Feriados: Si el lunes es feriado, el cierre se corre al martes
        dia_cierre_oficial = lunes_target
        while dia_cierre_oficial in feriados_cl:
            dia_cierre_oficial += timedelta(days=1)

        nombre_dia_cierre = "Lunes" if dia_cierre_oficial == lunes_target else "Martes (extendido por feriado)"

        # El candado evalúa la hora local y respeta la extensión si hubo festivo
        if not (viernes_prev <= hoy_dt <= dia_cierre_oficial):
            es_adicional = True
            if hoy_dt < viernes_prev:
                st.warning(f"🔒 **Ventana de Planificación Aún No Abierta:** El plazo oficial para esta semana comienza el Viernes previo y se cierra el {nombre_dia_cierre}. Toda tarea ingresada ahora quedará etiquetada como **'Actividad Adicional'** hasta que se abra la ventana.")
            else:
                st.warning(f"🔒 **Ventana de Planificación Cerrada:** El plazo oficial (Viernes a {nombre_dia_cierre}) ha expirado (Hora local: {ahora_chile.strftime('%H:%M:%S')}). Toda tarea ingresada ahora quedará etiquetada como **'Actividad Adicional'**.")

    tipo_actividad_actual = "Actividad Adicional" if es_adicional else "Programada"

    if modo == "Semanal":
        viernes_target = lunes_target + timedelta(days=4)
        st.info(f"📅 **Estás planificando la semana: Lunes {lunes_target.strftime('%d/%m')} — Viernes {viernes_target.strftime('%d/%m')}**")

    df_maestro = load_master_base()
    
    if df_maestro is not None:
        col_ajustador = 'Ajustador senior' if 'Ajustador senior' in df_maestro.columns else df_maestro.columns[9]
        ajustadores_validos = sorted(df_maestro[col_ajustador].dropna().unique())
        
        ajustador_seleccionado = st.selectbox("Identificación de Ajustador:", [""] + ajustadores_validos)
        
        if ajustador_seleccionado:
            casos_vigentes = df_maestro[(df_maestro[col_ajustador] == ajustador_seleccionado) & (df_maestro['Estado'] != 'Cerrado')].copy()

            # Etapa del Caso: flag de solo lectura que gestiona JPV Pipeline (Pipeline_Backup
            # en el mismo Google Sheet). Aquí nunca se edita, solo se muestra como referencia.
            etapas_pipeline = cargar_etapas_pipeline()

            # --- ALERTA: HITOS DEL PLAN MENSUAL CON FECHA OBJETIVO VENCIDA ---
            # Un hito solo aparece para comprometerse en la semana exacta de su fecha
            # objetivo; si esa semana pasa sin incorporarlo, queda "dormido" sin aviso.
            # Revisamos el mes actual y el anterior para detectar estos casos.
            # Solo lectura local (load_plan_mensual_local): es un aviso informativo,
            # no debe sumar llamadas a la cuota de la API de Google Sheets.
            # Si el caso ya está Cerrado en la Base Maestra, el hito no sigue "vencido"
            # aunque nunca se haya marcado Realizado explícitamente (ej. el caso cerró
            # directo con el Informe Final sin pasar por un Informe Intermedio que sí
            # estaba planificado): ya no requiere ninguna acción, mismo criterio que
            # calcular_conciliacion_mensual.
            dict_estado_caso_hitos = cargar_dict_estado_caso()
            hitos_vencidos = []
            for _off in (0, -1):
                _plan_mes = load_plan_mensual_local(ajustador_seleccionado, offset_months=_off)
                for t in _plan_mes:
                    if _campo_valido(t.get('agendado_semana')) or t.get('estado_cumplimiento') == 'Realizado':
                        continue
                    if caso_esta_cerrado(dict_estado_caso_hitos, t.get('numero_caso')):
                        continue
                    try:
                        fec_obj = datetime.strptime(t['fecha_compromiso'], "%Y-%m-%d").date()
                    except Exception:
                        continue
                    if fec_obj < hoy_dt:
                        hitos_vencidos.append((t, fec_obj))

            if hitos_vencidos:
                hitos_vencidos.sort(key=lambda x: x[1])
                with st.container():
                    st.error(f"🚨 **{len(hitos_vencidos)} hito(s) del Plan Mensual con fecha objetivo vencida** — nunca se incorporaron a ninguna semana:")
                    for t, fec_obj in hitos_vencidos:
                        dias_atraso = (hoy_dt - fec_obj).days
                        st.markdown(f"- **[{t.get('numero_caso','')}]** {t.get('asegurado','')} — *{t.get('accion','')}* — objetivo {fec_obj.strftime('%d/%m/%Y')} ({dias_atraso} día(s) de atraso)")
                    st.caption("Edítalos desde el Plan Mensual con una nueva fecha para que vuelvan a aparecer en la semana que corresponda.")

            if modo == "Mensual":
                st.info(f"📅 Planificación mensual ({mes_opcion}): Todos los casos vigentes disponibles.")
            else:
                pass  # Semanal: todos los casos disponibles sin filtro de monto
                
            estados_maestros = sorted([str(x) for x in df_maestro['Estado'].dropna().unique() if str(x).strip()]) if 'Estado' in df_maestro.columns else ["Ajuste", "IFL", "Liquidación"]
            subestados_maestros = sorted([str(x) for x in df_maestro['Sub estado'].dropna().unique() if str(x).strip()]) if 'Sub estado' in df_maestro.columns else ["En Proceso", "Informe Preliminar", "Revisión Jefatura"]

            if modo == "Mensual":
                plan_historico, path_boveda = load_plan_mensual(ajustador_seleccionado, offset_months=offset_months)
            else:
                plan_historico, path_boveda = load_plan_semanal(ajustador_seleccionado, offset_weeks=offset_weeks)

            # Mostrar mensaje de éxito persistido desde un guardado anterior (sobrevive al st.rerun())
            _msg_key = f"_plan_ok_{modo}"
            if st.session_state.get(_msg_key):
                st.success(st.session_state.pop(_msg_key))

            # --- VISIBILIDAD Y EDICIÓN DEL PLAN VIGENTE ---
            if plan_historico:
                puede_editar = (modo == "Mensual") or (modo == "Semanal" and not es_adicional)

                if puede_editar:
                    with st.expander(f"✏️ Ver y Editar Plan Vigente ({len(plan_historico)} acciones)", expanded=True):
                        df_ph_full = pd.DataFrame(plan_historico).reset_index(drop=True)
                        if not df_ph_full.empty:
                            st.caption("Edita la Acción, Fecha o Tipo directamente en la tabla. Usa el ícono 🗑️ al final de cada fila para eliminarla. Haz clic en 'Guardar Cambios' para confirmar.")
                            _dcols = [c for c in ['numero_caso', 'asegurado', 'accion', 'fecha_compromiso', 'tipo_actividad', 'estado_cumplimiento'] if c in df_ph_full.columns]
                            df_display = df_ph_full[_dcols].copy()
                            if 'fecha_compromiso' in df_display.columns:
                                df_display['fecha_compromiso'] = pd.to_datetime(df_display['fecha_compromiso'], errors='coerce').dt.date
                            _col_cfg = {
                                'numero_caso':        st.column_config.TextColumn('N° Caso',         disabled=True,  width='small'),
                                'asegurado':          st.column_config.TextColumn('Asegurado',        disabled=True,  width='medium'),
                                'accion':             st.column_config.TextColumn('Acción',                           width='large'),
                                'fecha_compromiso':   st.column_config.DateColumn('Fecha Compromiso', format='DD/MM/YYYY', width='small'),
                                'tipo_actividad':     st.column_config.SelectboxColumn('Tipo',        options=['Programada', 'Actividad Adicional'], width='small'),
                                'estado_cumplimiento':st.column_config.SelectboxColumn('Estado',      options=['Pendiente', 'Realizado'], width='small'),
                            }
                            _editor_key = f"editor_plan_{modo}_{offset_weeks if modo == 'Semanal' else offset_months}"
                            edited_df = st.data_editor(
                                df_display,
                                num_rows="dynamic",
                                use_container_width=True,
                                hide_index=True,
                                column_config=_col_cfg,
                                key=_editor_key
                            )
                            col_sv, col_res = st.columns([3, 1])
                            with col_sv:
                                if st.button("💾 Guardar Cambios del Plan", key="btn_guardar_edicion", type="primary", use_container_width=True):
                                    try:
                                        plan_modificado = []
                                        filas_nuevas_ignoradas = 0
                                        for orig_idx in edited_df.index:
                                            if orig_idx < len(df_ph_full):
                                                task = _dict_sin_nan(df_ph_full.loc[orig_idx].to_dict())
                                                row = edited_df.loc[orig_idx]
                                                if 'accion' in row and pd.notna(row['accion']):
                                                    task['accion'] = str(row['accion'])
                                                if 'fecha_compromiso' in row:
                                                    if pd.notna(row['fecha_compromiso']):
                                                        try:
                                                            task['fecha_compromiso'] = row['fecha_compromiso'].strftime('%Y-%m-%d')
                                                        except AttributeError:
                                                            task['fecha_compromiso'] = str(row['fecha_compromiso'])
                                                    else:
                                                        task['fecha_compromiso'] = ''
                                                if 'tipo_actividad' in row and pd.notna(row.get('tipo_actividad')):
                                                    task['tipo_actividad'] = str(row['tipo_actividad'])
                                                if 'estado_cumplimiento' in row and pd.notna(row.get('estado_cumplimiento')):
                                                    task['estado_cumplimiento'] = str(row['estado_cumplimiento'])
                                                plan_modificado.append(task)
                                            else:
                                                filas_nuevas_ignoradas += 1
                                        if filas_nuevas_ignoradas:
                                            st.warning(f"⚠️ {filas_nuevas_ignoradas} fila(s) nueva(s) agregada(s) directamente en la tabla NO se guardarán: esta tabla es solo para editar o eliminar tareas existentes. Usa el formulario de arriba para agregar tareas nuevas.")
                                        if save_plan_actualizado(path_boveda, plan_modificado):
                                            if modo == "Semanal":
                                                # Si alguna de estas tareas proviene de un hito del Plan Mensual,
                                                # refleja aquí su cumplimiento también en el hito de origen.
                                                for _t in plan_modificado:
                                                    if _t.get('id_mcl_origen'):
                                                        propagar_estado_a_hito_mensual(
                                                            ajustador_seleccionado,
                                                            _t.get('id_mcl_origen'),
                                                            _t.get('id_mcl_origen_mes', ''),
                                                            _t.get('estado_cumplimiento', 'Pendiente'),
                                                            _t.get('fecha_ejecucion', ''),
                                                        )
                                            st.session_state[f"_plan_ok_{modo}"] = f"✅ Plan actualizado: {len(plan_modificado)} acción(es) guardadas."
                                            _form_prefixes = (
                                                'multiselect_casos_plan', 'est_proj_', 'sub_proj_', 'num_act_',
                                                'cat_', 'sub_', 'man_', 'fecha_',
                                                'num_comercial', 'txt_com_', 'fec_com_',
                                                'num_admin', 'txt_adm_', 'fec_adm_',
                                                'mcl_chk_', 'mcl_fec_',
                                            )
                                            for _k in [k for k in list(st.session_state.keys()) if k.startswith(_form_prefixes)]:
                                                del st.session_state[_k]
                                            st.rerun()
                                        else:
                                            st.error("No se guardaron los cambios: falló el guardado en la nube (ver mensaje de error arriba). Tus ediciones siguen en la tabla, puedes intentar guardar de nuevo.")
                                    except Exception as edit_err:
                                        st.error(f"Error al guardar cambios: {edit_err}")
                            with col_res:
                                _confirm_key_anular = f"_confirmar_anular_{modo}"
                                if not st.session_state.get(_confirm_key_anular):
                                    if st.button("🗑️ Anular Plan Completo", key="btn_pánico_reset", use_container_width=True):
                                        st.session_state[_confirm_key_anular] = True
                                        st.rerun()
                                else:
                                    st.warning(f"⚠️ Esto borrará las {len(plan_historico)} acción(es) del plan actual. Se guardará una copia de respaldo automática antes de borrar.")
                                    col_confirma, col_cancela = st.columns(2)
                                    with col_confirma:
                                        if st.button("✅ Sí, anular definitivamente", key="btn_confirmar_anular", type="primary", use_container_width=True):
                                            try:
                                                if not respaldar_plan_antes_de_anular(path_boveda, plan_historico):
                                                    st.warning("⚠️ El respaldo automático no quedó confirmado en la nube (ver error arriba); de todas formas se guardó una copia local. Si prefieres, cancela y reintenta con mejor conexión.")
                                                if save_plan_actualizado(path_boveda, []):
                                                    st.session_state.pop(_confirm_key_anular, None)
                                                    st.success("¡Plan anulado! Se guardó una copia de respaldo por si necesitas recuperarlo.")
                                                    st.rerun()
                                                else:
                                                    st.error("No se pudo confirmar el reseteo en la nube (ver mensaje de error arriba). Intenta de nuevo.")
                                            except Exception as reset_err:
                                                st.error(f"Error al resetear: {reset_err}")
                                    with col_cancela:
                                        if st.button("Cancelar", key="btn_cancelar_anular", use_container_width=True):
                                            st.session_state.pop(_confirm_key_anular, None)
                                            st.rerun()
                else:
                    with st.expander(f"📋 Plan Vigente — Solo Lectura ({len(plan_historico)} acciones)", expanded=True):
                        df_ph = pd.DataFrame(plan_historico)
                        if not df_ph.empty:
                            _scols = [c for c in ['tipo_actividad', 'numero_caso', 'asegurado', 'accion', 'fecha_compromiso', 'estado_cumplimiento'] if c in df_ph.columns]
                            df_show = df_ph[_scols].copy().rename(columns={
                                'tipo_actividad': 'Tipo', 'numero_caso': 'Caso', 'asegurado': 'Asegurado',
                                'accion': 'Acción', 'fecha_compromiso': 'Fecha', 'estado_cumplimiento': 'Estado'
                            })
                            st.dataframe(df_show, use_container_width=True, hide_index=True)
                        st.info("🔒 La ventana de planificación está cerrada. Solo es posible agregar Actividades Adicionales.")

                    # --- REPROGRAMAR ACTIVIDADES NO EJECUTADAS (solo si esta semana ya
                    # cerró de verdad, no si todavía no se abre su ventana: ahí no hay
                    # nada que reprogramar aún). ---
                    if modo == "Semanal" and hoy_dt > dia_cierre_oficial:
                        pendientes_cerrados = [t for t in plan_historico if t.get('estado_cumplimiento') != 'Realizado']
                        if pendientes_cerrados:
                            with st.expander(f"↪️ Reprogramar actividades no ejecutadas ({len(pendientes_cerrados)})", expanded=False):
                                st.caption("Esta semana ya cerró. Mueve lo que no alcanzaste a hacer a una semana futura: se quita de aquí y queda Pendiente en la semana que elijas.")
                                opciones_semanas_sem = opciones_semanas_futuras()
                                etiquetas_semanas_sem = [lbl for _, lbl in opciones_semanas_sem]
                                for t in pendientes_cerrados:
                                    id_t = t.get('id_transaccion', '')
                                    etiqueta_tarea = (
                                        f"[{t.get('numero_caso','')}] {t.get('asegurado','')} — {t.get('accion','')}"
                                        if t.get('categoria') == 'Operativa'
                                        else f"{t.get('categoria','')} — {t.get('accion','')}"
                                    )
                                    col_sel, col_btn = st.columns([3, 1])
                                    with col_sel:
                                        opcion_elegida = st.selectbox(
                                            etiqueta_tarea,
                                            options=["No reprogramar"] + etiquetas_semanas_sem,
                                            key=f"reprog_sem_sel_{id_t}"
                                        )
                                    with col_btn:
                                        st.markdown("<br>", unsafe_allow_html=True)
                                        if st.button("↪️ Reprogramar", key=f"reprog_sem_btn_{id_t}", use_container_width=True):
                                            if opcion_elegida == "No reprogramar":
                                                st.warning("Selecciona primero una semana destino.")
                                            else:
                                                offset_elegido = next(off for off, lbl in opciones_semanas_sem if lbl == opcion_elegida)
                                                ok, week_id_destino = reprogramar_actividad_semana_futura(ajustador_seleccionado, t, offset_elegido)
                                                if ok:
                                                    plan_actualizado = [x for x in plan_historico if x.get('id_transaccion') != id_t]
                                                    if save_plan_actualizado(path_boveda, plan_actualizado):
                                                        st.session_state[f"_plan_ok_{modo}"] = f"↪️ Actividad reprogramada para la {week_id_destino}."
                                                        st.rerun()
                                                    else:
                                                        st.error("La actividad se agregó a la semana futura, pero no se pudo quitar de esta semana en la nube. Revisa e intenta de nuevo.")
                                                else:
                                                    st.error("No se pudo guardar la actividad en la semana futura (ver error arriba). Intenta de nuevo.")

                    with st.expander("🚨 Zona de Control: Resetear Período Activo", expanded=False):
                        st.markdown("Si cometiste un error crítico, puedes vaciar el plan actual completo para volver a formularlo.")
                        _confirm_key_anular = f"_confirmar_anular_{modo}"
                        if not st.session_state.get(_confirm_key_anular):
                            if st.button("🗑️ ANULAR PLAN ACTUAL Y EMPEZAR DE CERO", key="btn_pánico_reset"):
                                st.session_state[_confirm_key_anular] = True
                                st.rerun()
                        else:
                            st.warning(f"⚠️ Esto borrará las {len(plan_historico)} acción(es) del plan actual. Se guardará una copia de respaldo automática antes de borrar.")
                            col_confirma, col_cancela = st.columns(2)
                            with col_confirma:
                                if st.button("✅ Sí, anular definitivamente", key="btn_confirmar_anular", type="primary", use_container_width=True):
                                    try:
                                        if not respaldar_plan_antes_de_anular(path_boveda, plan_historico):
                                            st.warning("⚠️ El respaldo automático no quedó confirmado en la nube (ver error arriba); de todas formas se guardó una copia local. Si prefieres, cancela y reintenta con mejor conexión.")
                                        if save_plan_actualizado(path_boveda, []):
                                            st.session_state.pop(_confirm_key_anular, None)
                                            st.success("¡Planificación anulada exitosamente! Se guardó una copia de respaldo por si necesitas recuperarla.")
                                            st.rerun()
                                        else:
                                            st.error("No se pudo confirmar el reseteo en la nube (ver mensaje de error arriba). Intenta de nuevo.")
                                    except Exception as reset_err:
                                        st.error(f"Error al ejecutar el reseteo: {reset_err}")
                            with col_cancela:
                                if st.button("Cancelar", key="btn_cancelar_anular", use_container_width=True):
                                    st.session_state.pop(_confirm_key_anular, None)
                                    st.rerun()

            plan_transaccional = []
            
            # --- HERENCIA MCL ---
            if modo == "Semanal":
                target_week_id = get_week_identifier(offset_weeks)

                # La semana objetivo puede caer en el límite entre dos meses calendario
                # (ej. Lunes 30/Nov - Viernes 04/Dic). El hito del Plan Mensual pudo haberse
                # guardado bajo cualquiera de los dos meses, según cuál mes estaba viendo el
                # ajustador al crearlo, así que se revisan los archivos de ambos meses.
                meses_target_semana = sorted({lunes_target.strftime("%Y_%m"), viernes_target.strftime("%Y_%m")})
                mcl_fuentes = {}
                for _mid in meses_target_semana:
                    _data_mes, _path_mes = load_plan_mensual(ajustador_seleccionado, explicit_month_id=_mid)
                    mcl_fuentes[_mid] = [_data_mes, _path_mes]
                mcl_data = [t for _data_mes, _ in mcl_fuentes.values() for t in _data_mes]
                mcl_origen_mes_por_id = {t.get('id_transaccion'): _mid for _mid, (_data_mes, _) in mcl_fuentes.items() for t in _data_mes}

                mcl_pendientes = []
                domingo_target = viernes_target + timedelta(days=2)
                for t in mcl_data:
                    try:
                        fec_obj = datetime.strptime(t['fecha_compromiso'], "%Y-%m-%d").date()
                        # Se compara por rango de fechas (lunes..domingo de la semana objetivo)
                        # en vez de comparar strings de ID de semana, para no depender de que
                        # %Y_W%W no se parta en un cambio de año.
                        if lunes_target <= fec_obj <= domingo_target and not _campo_valido(t.get("agendado_semana")):
                            mcl_pendientes.append(t)
                    except: pass

                # Se reinicia en cada render (y no solo dentro del "if mcl_pendientes"
                # de abajo) para que una selección hecha en otra semana/offset no quede
                # pegada en session_state y termine marcando como "agendados" hitos que
                # nunca se agregaron a ESTA semana.
                st.session_state['mcl_ids_seleccionados'] = set()

                if mcl_pendientes:
                    st.markdown("---")
                    st.markdown('<div class="marco-gestion" style="border-left: 5px solid #d9534f;"><h4>📅 Compromisos del Plan Mensual disponibles esta semana</h4></div>', unsafe_allow_html=True)
                    st.info("Estas tareas provienen de tu Plan Mensual y tienen fecha de compromiso dentro de esta semana. Selecciona las que incorporarás al plan semanal.")

                    mcl_seleccionadas = []
                    for idx, mcl_task in enumerate(mcl_pendientes):
                        fec_obj = datetime.strptime(mcl_task['fecha_compromiso'], "%Y-%m-%d")
                        with st.container():
                            c_chk, c_info, c_fecha = st.columns([0.5, 3.5, 2])
                            with c_chk:
                                incorporar = st.checkbox("", key=f"mcl_chk_{idx}", value=True)
                            with c_info:
                                st.markdown(f"**[{mcl_task['numero_caso']}]** {mcl_task.get('asegurado','')}")
                                st.caption(f"Acción: {mcl_task['accion']}")
                            with c_fecha:
                                nueva_fecha_mcl = st.date_input(
                                    "Fecha de ejecución",
                                    value=fec_obj,
                                    key=f"mcl_fec_{idx}",
                                    disabled=not incorporar
                                )
                            if incorporar:
                                mcl_seleccionadas.append((mcl_task, nueva_fecha_mcl))

                    for mcl_task, dt in mcl_seleccionadas:
                        task_to_add = mcl_task.copy()
                        task_to_add['fecha_compromiso'] = dt.strftime("%Y-%m-%d")
                        task_to_add['id_mcl_origen'] = mcl_task.get('id_transaccion', '')
                        task_to_add['id_mcl_origen_mes'] = mcl_origen_mes_por_id.get(mcl_task.get('id_transaccion', ''), '')
                        task_to_add['tipo_actividad'] = tipo_actividad_actual
                        plan_transaccional.append(task_to_add)

                    # Guardar los IDs seleccionados en session_state para usarlos al presionar GUARDAR
                    st.session_state['mcl_ids_seleccionados'] = {mcl_task.get('id_transaccion') for mcl_task, _ in mcl_seleccionadas}

            st.markdown("---")
            st.header("1. Selección de Casos Operativos Regulares")
            st.info(f"Inventario Vigente: {len(casos_vigentes)} casos disponibles bajo este filtro.")
            
            def formato_caso_nickname(x):
                fila = casos_vigentes.loc[x]
                base_str = f"Caso {fila['Número de caso']} - {fila['Asegurado']}"
                if 'Nickname' in fila and pd.notna(fila['Nickname']) and str(fila['Nickname']).strip() != "":
                    return f"{base_str} - [{fila['Nickname']}]"
                return base_str

            selected_indices = st.multiselect(
                "Seleccione los casos que intervendrá:",
                options=casos_vigentes.index.tolist(),
                format_func=formato_caso_nickname,
                key="multiselect_casos_plan"
            )
            
            if selected_indices:
                st.markdown("---")
                st.header("2. Detalle de Acciones Operativas y Proyección de Estado")
                
                for idx in selected_indices:
                    fila = casos_vigentes.loc[idx]
                    caso_num = fila['Número de caso']
                    asegurado = fila['Asegurado']
                    estado_actual = str(fila['Estado']) if 'Estado' in fila and pd.notna(fila['Estado']) else "N/D"
                    subestado_actual = str(fila['Sub estado']) if 'Sub estado' in fila and pd.notna(fila['Sub estado']) else "N/D"
                    tramo, is_mcl = calcular_tramo_mcl(fila)
                    
                    honorarios_estimados = 0.0
                    try:
                        if len(casos_vigentes.columns) >= 67:
                            valor_bo = fila.iloc[66] 
                            honorarios_estimados = limpiar_monto_mcl(valor_bo)
                    except Exception: pass
                    
                    nickname = f" <span style='color:#004a99;'>[{fila['Nickname']}]</span>" if 'Nickname' in fila and pd.notna(fila['Nickname']) and str(fila['Nickname']).strip() != "" else ""
                    etapa_pipeline_caso = etapas_pipeline.get(str(caso_num).strip(), "")
                    etapa_html = f" | <b>Etapa (Pipeline):</b> {etapa_pipeline_caso}" if etapa_pipeline_caso else ""

                    with st.container():
                        st.markdown(f"""
                        <div class="marco-caso">
                            <h4>[{caso_num}] {asegurado}{nickname}</h4>
                            <p style="color:gray; font-size: 0.9em; margin-bottom: 5px;">
                                <b>Clasificación:</b> {tramo} | <b>Estado Actual:</b> {estado_actual} | <b>Sub-estado Actual:</b> {subestado_actual}{etapa_html}
                            </p>
                        </div>
                        """, unsafe_allow_html=True)
                        
                        col_est, col_sub = st.columns(2)
                        with col_est:
                            opts_est = sorted(list(set(estados_maestros + ([estado_actual] if estado_actual != "N/D" else []))))
                            default_est_idx = opts_est.index(estado_actual) if estado_actual in opts_est else 0
                            estado_proyectado = st.selectbox(f"Proyectar Estado Final:", opts_est, index=default_est_idx, key=f"est_proj_{idx}")
                            
                        with col_sub:
                            opts_sub = sorted(list(set(subestados_maestros + ([subestado_actual] if subestado_actual != "N/D" else []))))
                            default_sub_idx = opts_sub.index(subestado_actual) if subestado_actual in opts_sub else 0
                            subestado_proyectado = st.selectbox(f"Proyectar Sub-estado Final:", opts_sub, index=default_sub_idx, key=f"sub_proj_{idx}")

                        if modo == "Mensual":
                            num_hitos = st.number_input(f"Cantidad de hitos para el caso {caso_num}:", min_value=1, max_value=6, value=1, key=f"num_hito_{idx}")

                            for i in range(1, int(num_hitos) + 1):
                                colH, colF = st.columns([2, 1])
                                with colH:
                                    hito_label = st.selectbox(f"Hito comprometido {i}:", [""] + [h[0] for h in HITOS_MENSUALES], key=f"hito_{idx}_{i}")
                                with colF:
                                    fecha_hito = st.date_input(f"Fecha objetivo {i}:", value=fecha_default_planificacion, key=f"fecha_hito_{idx}_{i}")

                                if hito_label:
                                    accion_final = dict(HITOS_MENSUALES)[hito_label]
                                    plan_transaccional.append({
                                        "id_transaccion": str(uuid.uuid4()),
                                        "tipo_plan": modo,
                                        "tipo_actividad": tipo_actividad_actual,
                                        "categoria": "Operativa",
                                        "numero_caso": str(caso_num),
                                        "asegurado": str(asegurado),
                                        "tramo_uf": tramo,
                                        "honorarios_estimados": honorarios_estimados,
                                        "estado_proyectado": estado_proyectado,
                                        "subestado_proyectado": subestado_proyectado,
                                        "accion": accion_final,
                                        "fecha_compromiso": fecha_hito.strftime("%Y-%m-%d"),
                                        "estado_cumplimiento": "Pendiente",
                                        "fecha_planificacion": ahora_chile.strftime("%Y-%m-%d %H:%M:%S")
                                    })
                        else:
                            num_actividades = st.number_input(f"Cantidad de actividades para el caso {caso_num}:", min_value=1, max_value=15, value=1, key=f"num_act_{idx}")

                            for i in range(1, int(num_actividades) + 1):
                                colA, colB, colC1, colC2 = st.columns([2, 2, 1, 1])
                                with colA:
                                    cat_accion = st.selectbox(f"Categoría Acción {i}:", [""] + list(CATALOGO_ACCIONES.keys()), key=f"cat_{idx}_{i}")
                                with colB:
                                    accion_final = ""
                                    if cat_accion:
                                        if cat_accion == "Otra Acción (Manual)":
                                            accion_final = st.text_input(f"Describa la acción {i}:", key=f"man_{idx}_{i}")
                                        else:
                                            sub_accion = st.selectbox(f"Detalle Acción {i}:", [""] + CATALOGO_ACCIONES[cat_accion], key=f"sub_{idx}_{i}")
                                            if sub_accion == "Otro / Manual":
                                                texto_manual = st.text_input(f"Especifique el detalle {i}:", key=f"man_{idx}_{i}")
                                                if texto_manual: accion_final = f"{cat_accion} - {texto_manual}"
                                            elif sub_accion:
                                                accion_final = f"{cat_accion} - {sub_accion}"
                                with colC1:
                                    fecha_inicio_act = st.date_input(f"Fecha Inicio {i}:", value=fecha_default_planificacion, key=f"fecha_ini_{idx}_{i}")
                                with colC2:
                                    fecha_fin_act = st.date_input(f"Fecha Fin {i}:", value=fecha_default_planificacion, key=f"fecha_fin_{idx}_{i}")

                                if accion_final.strip() and fecha_fin_act < fecha_inicio_act:
                                    st.warning(
                                        f"⚠️ **Rango de fechas inválido en la actividad {i}:** "
                                        f"Fecha Fin ({fecha_fin_act.strftime('%d/%m/%Y')}) es anterior a Fecha Inicio "
                                        f"({fecha_inicio_act.strftime('%d/%m/%Y')}). Corrige el rango antes de guardar; "
                                        f"esta actividad no se incluirá en el plan hasta que lo hagas."
                                    )
                                elif accion_final.strip():
                                    act_dates = []
                                    s_d, e_d = fecha_inicio_act, fecha_fin_act
                                    delta = (e_d - s_d).days
                                    for d in range(delta + 1):
                                        dt = s_d + timedelta(days=d)
                                        # Colador de Fines de semana y Feriados
                                        if dt.weekday() < 5 and dt not in feriados_cl:
                                            act_dates.append(dt)

                                    if not act_dates: act_dates = [s_d]

                                    # --- ALERTA DE DUPLICIDAD CON EL PLAN MENSUAL ---
                                    # Misma acción (categoría + detalle), mismo caso y misma fecha ya presentes
                                    # en el Plan Mensual: probablemente la misma tarea cargada dos veces.
                                    if mcl_data:
                                        fechas_dup = set()
                                        for t in mcl_data:
                                            if (str(t.get('numero_caso', '')).strip() == str(caso_num).strip()
                                                    and str(t.get('accion', '')).strip() == accion_final.strip()):
                                                try:
                                                    fec_mensual = datetime.strptime(t['fecha_compromiso'], "%Y-%m-%d").date()
                                                    if fec_mensual in act_dates:
                                                        fechas_dup.add(fec_mensual)
                                                except Exception:
                                                    pass
                                        if fechas_dup:
                                            fechas_str = ", ".join(f.strftime("%d/%m") for f in sorted(fechas_dup))
                                            st.warning(f"⚠️ **Posible duplicación:** la actividad \"{accion_final}\" del caso {caso_num} ya está registrada en el Plan Mensual para el/los día(s) {fechas_str}.")

                                    for dt in act_dates:
                                        plan_transaccional.append({
                                            "id_transaccion": str(uuid.uuid4()),
                                            "tipo_plan": modo,
                                            "tipo_actividad": tipo_actividad_actual,
                                            "categoria": "Operativa",
                                            "numero_caso": str(caso_num),
                                            "asegurado": str(asegurado),
                                            "tramo_uf": tramo,
                                            "honorarios_estimados": honorarios_estimados,
                                            "estado_proyectado": estado_proyectado,
                                            "subestado_proyectado": subestado_proyectado,
                                            "accion": accion_final,
                                            "fecha_compromiso": dt.strftime("%Y-%m-%d"),
                                            "estado_cumplimiento": "Pendiente",
                                            "fecha_planificacion": ahora_chile.strftime("%Y-%m-%d %H:%M:%S")
                                        })

            st.markdown("---")
            st.header("3. Acciones de Gestión")
            col1, col2 = st.columns(2)
            
            with col1:
                st.markdown('<div class="marco-gestion"><h4>🤝 Gestión Comercial</h4></div>', unsafe_allow_html=True)
                num_comercial = st.number_input("Cantidad de gestiones comerciales:", min_value=0, max_value=15, value=1, key="num_comercial")
                for i in range(1, int(num_comercial) + 1):
                    c_acc, c_fec1, c_fec2 = st.columns([2, 1, 1])
                    with c_acc:
                        acc_com = st.text_input(f"Detalle gestión {i}:", placeholder="Reuniones, visitas a corredoras...", key=f"txt_com_{i}")
                    with c_fec1:
                        fec_com_ini = st.date_input(f"Fecha Inicio {i}:", value=ahora_chile.date(), key=f"fec_com_ini_{i}")
                    with c_fec2:
                        fec_com_fin = st.date_input(f"Fecha Fin {i}:", value=ahora_chile.date(), key=f"fec_com_fin_{i}")

                    if acc_com.strip():
                        com_dates = []
                        s_d, e_d = fec_com_ini, fec_com_fin
                        if e_d < s_d:
                            s_d, e_d = e_d, s_d
                        delta = (e_d - s_d).days
                        for d in range(delta + 1):
                            dt = s_d + timedelta(days=d)
                            if dt.weekday() < 5 and dt not in feriados_cl:
                                com_dates.append(dt)

                        if not com_dates: com_dates = [s_d]

                        for dt in com_dates:
                            plan_transaccional.append({
                                "id_transaccion": str(uuid.uuid4()), "tipo_plan": modo, "tipo_actividad": tipo_actividad_actual, 
                                "categoria": "Gestión Comercial", "numero_caso": "N/A", "asegurado": "N/A", "tramo_uf": "N/A", 
                                "honorarios_estimados": 0.0, "estado_proyectado": "N/A", "subestado_proyectado": "N/A", 
                                "accion": acc_com.strip(), "fecha_compromiso": dt.strftime("%Y-%m-%d"), 
                                "estado_cumplimiento": "Pendiente", "fecha_planificacion": ahora_chile.strftime("%Y-%m-%d %H:%M:%S")
                            })
            
            with col2:
                st.markdown('<div class="marco-gestion"><h4>⚙️ Gestión Administrativa</h4></div>', unsafe_allow_html=True)
                num_admin = st.number_input("Cantidad de gestiones administrativas:", min_value=0, max_value=15, value=1, key="num_admin")
                for i in range(1, int(num_admin) + 1):
                    c_acc, c_fec1, c_fec2 = st.columns([2, 1, 1])
                    with c_acc:
                        acc_adm = st.text_input(f"Detalle gestión {i}:", placeholder="Capacitaciones, comités...", key=f"txt_adm_{i}")
                    with c_fec1:
                        fec_adm_ini = st.date_input(f"Fecha Inicio {i}:", value=ahora_chile.date(), key=f"fec_adm_ini_{i}")
                    with c_fec2:
                        fec_adm_fin = st.date_input(f"Fecha Fin {i}:", value=ahora_chile.date(), key=f"fec_adm_fin_{i}")

                    if acc_adm.strip():
                        adm_dates = []
                        s_d, e_d = fec_adm_ini, fec_adm_fin
                        if e_d < s_d:
                            s_d, e_d = e_d, s_d
                        delta = (e_d - s_d).days
                        for d in range(delta + 1):
                            dt = s_d + timedelta(days=d)
                            if dt.weekday() < 5 and dt not in feriados_cl:
                                adm_dates.append(dt)

                        if not adm_dates: adm_dates = [s_d]

                        for dt in adm_dates:
                            plan_transaccional.append({
                                "id_transaccion": str(uuid.uuid4()), "tipo_plan": modo, "tipo_actividad": tipo_actividad_actual, 
                                "categoria": "Gestión Administrativa", "numero_caso": "N/A", "asegurado": "N/A", "tramo_uf": "N/A", 
                                "honorarios_estimados": 0.0, "estado_proyectado": "N/A", "subestado_proyectado": "N/A", 
                                "accion": acc_adm.strip(), "fecha_compromiso": dt.strftime("%Y-%m-%d"), 
                                "estado_cumplimiento": "Pendiente", "fecha_planificacion": ahora_chile.strftime("%Y-%m-%d %H:%M:%S")
                            })

            st.markdown("---")
            if len(plan_transaccional) > 0:
                st.info(f"Se consolidaron **{len(plan_transaccional)} transacciones** para guardar.")
                if st.button(f"💾 GUARDAR REGISTROS ({tipo_actividad_actual.upper()})"):
                    try:
                        n = len(plan_transaccional)
                        if modo == "Mensual":
                            plan_existente, filepath = load_plan_mensual(ajustador_seleccionado, offset_months=offset_months)
                            guardado_ok = save_plan_actualizado(filepath, plan_existente + plan_transaccional)
                            if guardado_ok:
                                st.session_state['_plan_ok_Mensual'] = f"✅ Plan Mensual ({mes_opcion}): {n} registro(s) agregados exitosamente."
                        else:
                            plan_existente, filepath = load_plan_semanal(ajustador_seleccionado, offset_weeks=offset_weeks)

                            if 'mcl_fuentes' in locals() and mcl_fuentes:
                                ids_a_marcar = st.session_state.get('mcl_ids_seleccionados', set())
                                for _mid, (_data_mes, _path_mes) in mcl_fuentes.items():
                                    mcl_modificado = False
                                    for t in _data_mes:
                                        if t.get('id_transaccion') in ids_a_marcar and not _campo_valido(t.get('agendado_semana')):
                                            t['agendado_semana'] = target_week_id
                                            mcl_modificado = True
                                    if mcl_modificado:
                                        save_plan_actualizado(_path_mes, _data_mes)

                            guardado_ok = save_plan_actualizado(filepath, plan_existente + plan_transaccional)
                            if guardado_ok:
                                st.session_state['_plan_ok_Semanal'] = f"✅ Plan Semanal ({semana_opcion}): {n} registro(s) guardados correctamente."

                        if not guardado_ok:
                            st.error("No se guardaron los registros: falló el guardado en la nube (ver mensaje de error arriba). Tus datos siguen en el formulario, intenta guardar de nuevo.")
                        else:
                            # Limpiar estado del formulario para evitar re-envío accidental tras el rerun.
                            # Streamlit preserva los valores de los widgets en session_state; si no se borran,
                            # plan_transaccional se reconstruye con las mismas tareas y el botón reaparece.
                            _form_prefixes = (
                                'multiselect_casos_plan', 'est_proj_', 'sub_proj_', 'num_act_',
                                'cat_', 'sub_', 'man_', 'fecha_',
                                'num_comercial', 'txt_com_', 'fec_com_',
                                'num_admin', 'txt_adm_', 'fec_adm_',
                                'mcl_chk_', 'mcl_fec_',
                            )
                            for _k in [k for k in list(st.session_state.keys()) if k.startswith(_form_prefixes)]:
                                del st.session_state[_k]
                            st.rerun()
                    except Exception as e:
                        st.error(f"Error al guardar: {e}")
            elif selected_indices or int(num_comercial) > 0 or int(num_admin) > 0:
                st.warning("Complete el detalle de las acciones o seleccione casos válidos para guardar.")
    else:
        st.info("Módulo en espera: Suba el archivo 'Reporte de acciones' en el panel izquierdo.")

# ---------------------------------------------------------
# BLOQUE 3: VISTA - PROGRAMA DIARIO (EJECUCIÓN Y NO PROGRAMADOS)
# VERSIÓN: 2.4.3 (Autocompletado con Herencia Financiera UF)
# ---------------------------------------------------------
def vista_diario():
    import json
    import os
    import uuid
    import pandas as pd
    import streamlit as st
    from datetime import datetime
    import pytz

    tz_chile = pytz.timezone('America/Santiago')
    ahora_chile_diario = datetime.now(tz_chile)

    DIAS_ES = ['Lunes', 'Martes', 'Miércoles', 'Jueves', 'Viernes', 'Sábado', 'Domingo']
    MESES_ES = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre']
    nombre_dia = DIAS_ES[ahora_chile_diario.weekday()]
    nombre_mes = MESES_ES[ahora_chile_diario.month - 1]
    fecha_es = f"{nombre_dia}, {ahora_chile_diario.day:02d} de {nombre_mes} de {ahora_chile_diario.year}"

    st.title("☀️ Ejecución y Cumplimiento")
    hoy_str = ahora_chile_diario.strftime("%Y-%m-%d")
    st.markdown(f"**Fecha actual:** {fecha_es}")
    
    week_id = get_week_identifier()
    
    # --- MOTOR DE SINCRONIZACIÓN AUTOMÁTICA (Rescate de Nube) ---
    archivos_locales = [f for f in os.listdir(PERSISTENCE_DIR) if f.startswith('plan_') and f.endswith('.json')]
    if not archivos_locales:
        with st.spinner("Sincronizando planes desde la nube corporativa..."):
            sheet = get_google_sheet()
            if sheet:
                try:
                    registros = sheet.get_all_records()
                    for fila in registros:
                        fname = str(fila.get('Archivo', ''))
                        if fname.endswith('.json') and fname != "BASE_MAESTRA.json":
                            fpath = os.path.join(PERSISTENCE_DIR, fname)
                            try:
                                datos_json = json.loads(fila.get('JSON_Data', '[]'))
                                with open(fpath, 'w', encoding='utf-8') as f:
                                    json.dump(datos_json, f, ensure_ascii=False, indent=4)
                            except Exception:
                                pass
                except Exception:
                    pass

    # --- MOTOR DE BÚSQUEDA GLOBAL DE AJUSTADORES (Base Maestra) ---
    df_maestro = load_master_base()
    ajustadores_validos = []
    
    if df_maestro is not None:
        col_ajustador = 'Ajustador senior' if 'Ajustador senior' in df_maestro.columns else df_maestro.columns[9]
        ajustadores_validos = sorted(df_maestro[col_ajustador].dropna().unique())
        
    if not ajustadores_validos:
        st.info("⚠️ No se pudo cargar la lista de ajustadores desde la Base Maestra.")
        return

    ajustador_input = st.selectbox("Seleccione su nombre de Ajustador:", [""] + ajustadores_validos)
    
    if ajustador_input:
        plan_data, filepath = load_plan_semanal(ajustador_input)

        # Mostrar mensaje de éxito persistido desde un guardado anterior (sobrevive al st.rerun())
        if st.session_state.get('_diario_ok'):
            st.success(st.session_state.pop('_diario_ok'))

        # --- CARGA DE CASOS PARA AUTOCOMPLETADO (INCLUYE UF) ---
        opciones_casos = ["Gestión Manual (Caso fuera de sistema)"]
        dict_casos = {}
        if df_maestro is not None and not df_maestro.empty:
            casos_ajustador = df_maestro[(df_maestro[col_ajustador] == ajustador_input) & (df_maestro['Estado'] != 'Cerrado')]
            for _, row in casos_ajustador.iterrows():
                num = str(row.get('Número de caso', '')).strip()
                if num:
                    aseg = str(row.get('Asegurado', '')).strip()
                    nick = str(row.get('Nickname', '')).strip()
                    
                    # Rescate de honorarios para herencia automática
                    tramo, is_mcl = calcular_tramo_mcl(row)
                    honorarios = 0.0
                    try:
                        if len(df_maestro.columns) >= 67:
                            valor_bo = row.iloc[66]
                            honorarios = limpiar_monto_mcl(valor_bo)
                    except: pass
                    
                    lbl = f"[{num}] {aseg}"
                    if nick:
                        lbl += f" - [{nick}]"
                    opciones_casos.append(lbl)
                    dict_casos[lbl] = {
                        "caso": num, 
                        "asegurado": aseg,
                        "tramo": tramo,
                        "honorarios": honorarios
                    }

        # --- MÓDULO DE ACTIVIDADES NO PROGRAMADAS ---
        st.markdown("---")
        with st.expander("➕ REGISTRAR ACTIVIDADES NO PROGRAMADAS (Urgencias / Fuera de Plan)", expanded=False):
            st.info("Utilice este módulo para reportar gestiones inmediatas que no estaban en su planificación original. Estas impactan positivamente en su métrica de cumplimiento global.")
            
            num_np = st.number_input("Cantidad de urgencias a registrar ahora:", min_value=1, max_value=15, value=1, key="num_np_diario")
            
            nuevas_actividades = []
            
            for i in range(1, int(num_np) + 1):
                st.markdown(f"**Urgencia {i}**")
                
                seleccion_caso = st.selectbox(f"Asociar a un caso vigente {i}:", options=opciones_casos, key=f"sel_caso_{i}")
                
                colNP1, colNP2 = st.columns(2)
                with colNP1:
                    if seleccion_caso == "Gestión Manual (Caso fuera de sistema)":
                        np_caso = st.text_input(f"Número de Caso (o Ref) {i}:", key=f"np_caso_{i}")
                        np_asegurado = st.text_input(f"Asegurado {i}:", key=f"np_aseg_{i}")
                        np_tramo = "N/D"
                        np_honorarios = 0.0
                    else:
                        np_caso = dict_casos[seleccion_caso]["caso"]
                        np_asegurado = dict_casos[seleccion_caso]["asegurado"]
                        np_tramo = dict_casos[seleccion_caso]["tramo"]
                        np_honorarios = dict_casos[seleccion_caso]["honorarios"]
                        
                        st.text_input(f"Número de Caso {i}:", value=np_caso, disabled=True, key=f"np_caso_dis_{i}")
                        st.text_input(f"Asegurado {i}:", value=np_asegurado, disabled=True, key=f"np_aseg_dis_{i}")
                        
                with colNP2:
                    np_accion = st.text_input(f"Acción Ejecutada {i}:", key=f"np_acc_{i}")
                    np_fecha = st.date_input(f"Fecha de Ejecución {i}:", value=ahora_chile(), key=f"np_fec_{i}")
                
                if np_caso.strip() and np_accion.strip():
                    nuevas_actividades.append({
                        "id_transaccion": str(uuid.uuid4()),
                        "tipo_plan": "Diario",
                        "tipo_actividad": "Actividad Adicional",
                        "categoria": "Operativa",
                        "numero_caso": str(np_caso),
                        "asegurado": str(np_asegurado),
                        "tramo_uf": np_tramo,
                        "honorarios_estimados": float(np_honorarios), 
                        "estado_proyectado": "N/D",
                        "subestado_proyectado": "N/D",
                        "accion": np_accion,
                        "fecha_compromiso": np_fecha.strftime("%Y-%m-%d"),
                        "estado_cumplimiento": "Realizado", 
                        "fecha_ejecucion": ahora_chile().strftime("%Y-%m-%d %H:%M:%S"),
                        "fecha_planificacion": ahora_chile().strftime("%Y-%m-%d %H:%M:%S")
                    })
                st.markdown("<hr style='margin-top: 5px; margin-bottom: 15px;'>", unsafe_allow_html=True)
            
            if st.button("💾 Guardar Actividades No Programadas"):
                if len(nuevas_actividades) > 0:
                    plan_data.extend(nuevas_actividades)
                    if save_plan_actualizado(filepath, plan_data):
                        st.session_state['_diario_ok'] = f"✅ {len(nuevas_actividades)} actividad(es) no programada(s) incorporadas al plan correctamente."
                        st.rerun()
                    else:
                        st.error("No se guardó: falló el guardado en la nube (ver mensaje de error arriba). Intenta de nuevo.")
                else:
                    st.warning("⚠️ Debe ingresar al menos el Número de Caso y la Acción Ejecutada en alguna de las filas para poder guardar.")

        if not plan_data:
            st.warning(f"⚠️ No se encontraron compromisos agendados para **{ajustador_input}** en la semana en curso. Sin embargo, puede registrar sus urgencias en el módulo superior.")
        else:
            st.success("Plan Operativo sincronizado correctamente.")
            st.markdown("---")
            
            # --- MOTOR DE CÁLCULO DE HONORARIOS Y TAREAS ---
            tareas_hoy = []
            tareas_pendientes = []  # atrasadas: fecha de compromiso ya pasó
            tareas_futuras = []     # no vencidas: fecha de compromiso todavía no llega
            total_hoy_count = 0     # incluye realizadas, para distinguir "sin tareas hoy" de "ya las completó"
            uf_proyectadas_hoy = 0.0
            uf_ejecutadas_hoy = 0.0
            uf_proyectadas_semana = 0.0
            uf_ejecutadas_semana = 0.0

            for idx, tarea in enumerate(plan_data):
                tarea_con_indice = tarea.copy()
                tarea_con_indice['_posicion_original'] = idx

                try:
                    uf_tarea = float(tarea.get("honorarios_estimados", 0.0))
                except:
                    uf_tarea = 0.0

                es_realizado = (tarea.get("estado_cumplimiento") == "Realizado")

                uf_proyectadas_semana += uf_tarea
                if es_realizado:
                    uf_ejecutadas_semana += uf_tarea

                fecha_comp_tarea = tarea.get("fecha_compromiso", "")
                if fecha_comp_tarea == hoy_str:
                    total_hoy_count += 1
                    uf_proyectadas_hoy += uf_tarea
                    if es_realizado:
                        uf_ejecutadas_hoy += uf_tarea
                    else:
                        tareas_hoy.append(tarea_con_indice)
                elif fecha_comp_tarea and fecha_comp_tarea < hoy_str:
                    if not es_realizado:
                        tareas_pendientes.append(tarea_con_indice)
                else:
                    if not es_realizado:
                        tareas_futuras.append(tarea_con_indice)
            
            total_tareas = len(plan_data)
            tareas_completadas = sum(1 for t in plan_data if t.get("estado_cumplimiento") == "Realizado")
            cambios_realizados = False
            
            # --- TABLERO VISUAL DE HONORARIOS ---
            st.subheader("📊 Rendimiento Financiero del Plan")
            col_met1, col_met2, col_met3, col_met4 = st.columns(4)
            col_met1.metric("UF Proyectadas Hoy", f"{uf_proyectadas_hoy:,.2f}")
            col_met2.metric("UF Ejecutadas Hoy", f"{uf_ejecutadas_hoy:,.2f}")
            col_met3.metric("UF Proyectadas Semana", f"{uf_proyectadas_semana:,.2f}")
            col_met4.metric("UF Ejecutadas Semana", f"{uf_ejecutadas_semana:,.2f}")
            st.markdown("---")
            
            def _renderizar_bloque_tareas(lista_tareas, prefijo_key, icono_pendiente):
                """Dibuja un bloque de tareas con checkbox + fecha real de ejecución.
                Devuelve True si alguna tarea cambió de estado o de fecha real."""
                cambios = False
                for t in lista_tareas:
                    pos = t['_posicion_original']
                    estado_actual = t.get("estado_cumplimiento", "Pendiente")
                    es_realizado = (estado_actual == "Realizado")
                    clase_css = "tarea-marco tarea-realizada" if es_realizado else "tarea-marco"
                    icono = "✅" if es_realizado else icono_pendiente
                    tipo_act = f" [{t.get('tipo_actividad', 'Programada').upper()}]"
                    uf_txt = f" | 💰 {float(t.get('honorarios_estimados', 0.0)):,.2f} UF"

                    st.markdown(f'<div class="{clase_css}">', unsafe_allow_html=True)
                    if t["categoria"] == "Operativa":
                        est_p = t.get('estado_proyectado', 'N/D')
                        sub_p = t.get('subestado_proyectado', 'N/D')
                        st.markdown(f"**{icono} CASO [{t['numero_caso']}]** - {t['asegurado']} | *Compromiso: {t['fecha_compromiso']}* | *Tramo: {t['tramo_uf']}* | *Proyectado: {est_p} ({sub_p})*{tipo_act}{uf_txt}")
                    else:
                        st.markdown(f"**{icono} {t['categoria'].upper()}** | *Compromiso: {t['fecha_compromiso']}*{tipo_act}{uf_txt}")
                    st.markdown(f"**Entregable:** {t['accion']}")

                    col_chk, col_fec = st.columns([1, 1])
                    with col_chk:
                        nuevo_estado = st.checkbox("Marcar como ejecutado", value=es_realizado, key=f"chk_{prefijo_key}_{t['id_transaccion']}")
                    with col_fec:
                        fecha_ejec_actual = str(t.get("fecha_ejecucion", "")).strip()
                        try:
                            fecha_ejec_default = datetime.strptime(fecha_ejec_actual[:10], "%Y-%m-%d").date()
                        except Exception:
                            fecha_ejec_default = ahora_chile_diario.date()
                        fecha_ejec_input = st.date_input("Fecha real de ejecución", value=fecha_ejec_default, key=f"fecex_{prefijo_key}_{t['id_transaccion']}")

                    nuevo_texto_estado = "Realizado" if nuevo_estado else "Pendiente"
                    nueva_fecha_ejec = fecha_ejec_input.strftime("%Y-%m-%d 00:00:00") if nuevo_estado else ""
                    if nuevo_texto_estado != estado_actual or (nuevo_estado and nueva_fecha_ejec[:10] != fecha_ejec_actual[:10]):
                        plan_data[pos]["estado_cumplimiento"] = nuevo_texto_estado
                        plan_data[pos]["fecha_ejecucion"] = nueva_fecha_ejec
                        cambios = True
                    st.markdown('</div>', unsafe_allow_html=True)
                return cambios

            with st.form(key="form_cumplimiento_estructurado"):
                if tareas_hoy:
                    st.subheader("🔥 1. Prioridad para Hoy (Compromisos del Día)")
                    cambios_realizados = _renderizar_bloque_tareas(tareas_hoy, "hoy", "⚡") or cambios_realizados
                elif total_hoy_count > 0:
                    st.success("🎉 Ya completaste todas tus tareas de hoy.")
                else:
                    st.info("💡 No tienes actividades agendadas específicamente para la fecha de hoy.")

                if tareas_pendientes:
                    st.subheader("🔴 2. Pendientes (Tareas Atrasadas)")
                    cambios_realizados = _renderizar_bloque_tareas(tareas_pendientes, "pend", "🔴") or cambios_realizados

                if tareas_futuras:
                    st.subheader("🗓️ 3. Futuras (Tareas No Vencidas)")
                    cambios_realizados = _renderizar_bloque_tareas(tareas_futuras, "fut", "⏳") or cambios_realizados

                st.markdown('<div class="btn-guardar">', unsafe_allow_html=True)
                submit_button = st.form_submit_button(label="💾 ACTUALIZAR CUMPLIMIENTO DIARIO")
                st.markdown('</div>', unsafe_allow_html=True)
            
            if submit_button:
                if cambios_realizados:
                    try:
                        if save_plan_actualizado(filepath, plan_data):
                            # Si alguna tarea proviene de un hito del Plan Mensual, refleja aquí
                            # su cumplimiento también en el hito de origen.
                            for _t in plan_data:
                                if _t.get('id_mcl_origen'):
                                    propagar_estado_a_hito_mensual(
                                        ajustador_input,
                                        _t.get('id_mcl_origen'),
                                        _t.get('id_mcl_origen_mes', ''),
                                        _t.get('estado_cumplimiento', 'Pendiente'),
                                        _t.get('fecha_ejecucion', ''),
                                    )
                            n_real = sum(1 for t in plan_data if t.get("estado_cumplimiento") == "Realizado")
                            n_tot  = len(plan_data)
                            st.session_state['_diario_ok'] = f"✅ Cumplimiento actualizado: {n_real} de {n_tot} tarea(s) marcadas como realizadas."
                            st.rerun()
                        else:
                            st.error("No se guardó: falló el guardado en la nube (ver mensaje de error arriba). Intenta de nuevo.")
                    except Exception as e:
                        st.error(f"Error al escribir en el disco/nube: {e}")
                else:
                    st.info("No se detectaron cambios en el estado de las tareas.")

            # --- REPROGRAMAR ACTIVIDADES ATRASADAS A UNA SEMANA FUTURA ---
            # Independiente del formulario de arriba: una tarea atrasada que no se pudo
            # ejecutar se puede mover a una semana futura en vez de quedar indefinidamente
            # como "vencida" en la semana actual.
            if tareas_pendientes:
                st.markdown("---")
                st.subheader("↪️ ¿Alguna de estas no se pudo hacer? Reprográmala")
                st.caption("Mueve la actividad a una semana futura: se quita de esta semana y queda Pendiente en la semana que elijas.")
                opciones_semanas_diario = opciones_semanas_futuras()
                etiquetas_semanas_diario = [lbl for _, lbl in opciones_semanas_diario]
                for t in tareas_pendientes:
                    pos = t['_posicion_original']
                    etiqueta_tarea = (
                        f"[{t.get('numero_caso','')}] {t.get('asegurado','')} — {t.get('accion','')}"
                        if t.get('categoria') == 'Operativa'
                        else f"{t.get('categoria','')} — {t.get('accion','')}"
                    )
                    col_sel, col_btn = st.columns([3, 1])
                    with col_sel:
                        opcion_elegida = st.selectbox(
                            etiqueta_tarea,
                            options=["No reprogramar"] + etiquetas_semanas_diario,
                            key=f"reprog_sel_{t['id_transaccion']}"
                        )
                    with col_btn:
                        st.markdown("<br>", unsafe_allow_html=True)
                        if st.button("↪️ Reprogramar", key=f"reprog_btn_{t['id_transaccion']}", use_container_width=True):
                            if opcion_elegida == "No reprogramar":
                                st.warning("Selecciona primero una semana destino.")
                            else:
                                offset_elegido = next(off for off, lbl in opciones_semanas_diario if lbl == opcion_elegida)
                                ok, week_id_destino = reprogramar_actividad_semana_futura(ajustador_input, t, offset_elegido)
                                if ok:
                                    plan_data_actualizado = [x for i, x in enumerate(plan_data) if i != pos]
                                    if save_plan_actualizado(filepath, plan_data_actualizado):
                                        st.session_state['_diario_ok'] = f"↪️ Actividad reprogramada para la {week_id_destino}."
                                        st.rerun()
                                    else:
                                        st.error("La actividad se agregó a la semana futura, pero no se pudo quitar de esta semana en la nube. Revisa e intenta de nuevo.")
                                else:
                                    st.error("No se pudo guardar la actividad en la semana futura (ver error arriba). Intenta de nuevo.")

            st.markdown("---")
            progreso = int((tareas_completadas / total_tareas) * 100) if total_tareas > 0 else 0
            st.progress(progreso)
            st.caption(f"Avance de cumplimiento global: {tareas_completadas} de {total_tareas} tareas realizadas ({progreso}%).")

            # ── Botón PPTX individual (solo semana pasada) ──
            prev_week_id = get_week_identifier(offset_weeks=-1)
            lunes_prev = (ahora_chile_diario - timedelta(weeks=1) - timedelta(days=ahora_chile_diario.weekday())).date()
            dias_prev = [lunes_prev + timedelta(days=i) for i in range(5)]
            st.markdown("---")
            st.markdown("#### 📊 Mi Presentación de Resultados")
            st.info(f"Genera tu presentación PPTX con tus KPIs de la semana pasada ({prev_week_id}) para la reunión de equipo.")
            if st.button("🎯 Generar Mi PPTX", type="primary", use_container_width=True, key=f"btn_mi_pptx_{prev_week_id}"):
                with st.spinner("Generando tu presentación..."):
                    try:
                        df_week_prev, df_raw_prev, _ = sincronizar_y_cargar_datos(False, dias_prev)
                        pptx_bytes = generar_pptx_individual(ajustador_input, df_week_prev, df_raw_prev, prev_week_id, "Semana Pasada")
                        safe_name = ajustador_input.replace(' ', '_').replace('/', '-').replace(',', '')
                        st.download_button(
                            label="⬇️ Descargar mi PPTX",
                            data=pptx_bytes,
                            file_name=f"{safe_name}_{prev_week_id}.pptx",
                            mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                            key=f"dl_mi_pptx_{prev_week_id}"
                        )
                        st.success("¡Presentación lista! Haz clic en el botón de descarga.")
                    except Exception as e:
                        st.error(f"Error al generar PPTX: {e}")


# =========================================================
# MÓDULO 3.5: PANEL DE ADMINISTRADOR (acceso restringido por contraseña)
# VERSIÓN: 1.0.0
# =========================================================
def vista_admin():
    st.title("🔐 Panel de Administrador")
    st.warning("⚠️ Modo Administrador: los cambios que hagas aquí se guardan directamente al plan de cualquier ajustador, sin pasar por su flujo normal de planificación. Úsalo con cuidado.")

    df_maestro = load_master_base()
    if df_maestro is None or df_maestro.empty:
        st.info("No se pudo cargar la Base Maestra.")
        return

    col_ajustador = 'Ajustador senior' if 'Ajustador senior' in df_maestro.columns else df_maestro.columns[9]
    ajustadores_validos = sorted(df_maestro[col_ajustador].dropna().unique())

    col1, col2, col3 = st.columns(3)
    with col1:
        ajustador_admin = st.selectbox("Ajustador:", [""] + ajustadores_validos, key="admin_aj_sel")
    with col2:
        tipo_plan_admin = st.radio("Tipo de plan:", ["Semanal", "Mensual"], key="admin_tipo_plan", horizontal=True)
    with col3:
        if tipo_plan_admin == "Semanal":
            periodo_admin = st.radio("Período:", ["Semana Pasada", "Hace 2 Semanas"], key="admin_periodo_sem", horizontal=True)
            offset = -1 if periodo_admin == "Semana Pasada" else -2
        else:
            periodo_admin = st.radio("Período:", ["Mes Actual", "Mes Pasado"], key="admin_periodo_mes", horizontal=True)
            offset = 0 if periodo_admin == "Mes Actual" else -1

    if not ajustador_admin:
        st.info("Selecciona un ajustador para ver y editar su plan.")
        return

    if tipo_plan_admin == "Semanal":
        plan_data, filepath = load_plan_semanal(ajustador_admin, offset_weeks=offset)
    else:
        plan_data, filepath = load_plan_mensual(ajustador_admin, offset_months=offset)

    st.caption(f"Archivo: `{os.path.basename(filepath)}`")

    if not plan_data:
        st.info(f"{ajustador_admin} no tiene un plan {tipo_plan_admin.lower()} guardado para «{periodo_admin}».")
        return

    df_full = pd.DataFrame(plan_data).reset_index(drop=True)
    dcols = [c for c in ['numero_caso', 'asegurado', 'accion', 'fecha_compromiso', 'tipo_actividad', 'estado_cumplimiento', 'fecha_ejecucion'] if c in df_full.columns]
    df_display = df_full[dcols].copy()
    if 'fecha_compromiso' in df_display.columns:
        df_display['fecha_compromiso'] = pd.to_datetime(df_display['fecha_compromiso'], errors='coerce').dt.date
    if 'fecha_ejecucion' in df_display.columns:
        df_display['fecha_ejecucion'] = pd.to_datetime(df_display['fecha_ejecucion'], errors='coerce').dt.date

    col_cfg = {
        'numero_caso':         st.column_config.TextColumn('N° Caso', disabled=True, width='small'),
        'asegurado':           st.column_config.TextColumn('Asegurado', disabled=True, width='medium'),
        'accion':              st.column_config.TextColumn('Acción', width='large'),
        'fecha_compromiso':    st.column_config.DateColumn('Fecha Compromiso', format='DD/MM/YYYY', width='small'),
        'tipo_actividad':      st.column_config.SelectboxColumn('Tipo', options=['Programada', 'Actividad Adicional'], width='small'),
        'estado_cumplimiento': st.column_config.SelectboxColumn('Estado', options=['Pendiente', 'Realizado'], width='small'),
        'fecha_ejecucion':     st.column_config.DateColumn('Fecha Real Ejecución', format='DD/MM/YYYY', width='small'),
    }
    col_cfg = {k: v for k, v in col_cfg.items() if k in dcols}

    st.caption("Edita directamente en la tabla. Usa 🗑️ al final de cada fila para eliminarla. Presiona 'Guardar Cambios' para confirmar.")
    editor_key = f"admin_editor_{ajustador_admin}_{tipo_plan_admin}_{offset}"
    edited_df = st.data_editor(
        df_display,
        num_rows="dynamic",
        use_container_width=True,
        hide_index=True,
        column_config=col_cfg,
        key=editor_key
    )

    if st.button("💾 Guardar Cambios (Administrador)", type="primary", key="btn_admin_guardar"):
        try:
            plan_modificado = []
            filas_nuevas_ignoradas = 0
            for orig_idx in edited_df.index:
                if orig_idx < len(df_full):
                    task = _dict_sin_nan(df_full.loc[orig_idx].to_dict())
                    row = edited_df.loc[orig_idx]
                    if 'accion' in row and pd.notna(row['accion']):
                        task['accion'] = str(row['accion'])
                    if 'fecha_compromiso' in row:
                        if pd.notna(row['fecha_compromiso']):
                            try:
                                task['fecha_compromiso'] = row['fecha_compromiso'].strftime('%Y-%m-%d')
                            except AttributeError:
                                task['fecha_compromiso'] = str(row['fecha_compromiso'])
                        else:
                            task['fecha_compromiso'] = ''
                    if 'tipo_actividad' in row and pd.notna(row.get('tipo_actividad')):
                        task['tipo_actividad'] = str(row['tipo_actividad'])
                    if 'estado_cumplimiento' in row and pd.notna(row.get('estado_cumplimiento')):
                        task['estado_cumplimiento'] = str(row['estado_cumplimiento'])
                    if 'fecha_ejecucion' in row:
                        if pd.notna(row['fecha_ejecucion']):
                            try:
                                task['fecha_ejecucion'] = row['fecha_ejecucion'].strftime('%Y-%m-%d 00:00:00')
                            except AttributeError:
                                task['fecha_ejecucion'] = str(row['fecha_ejecucion'])
                        else:
                            task['fecha_ejecucion'] = ''
                    plan_modificado.append(task)
                else:
                    filas_nuevas_ignoradas += 1
            if filas_nuevas_ignoradas:
                st.warning(f"⚠️ {filas_nuevas_ignoradas} fila(s) nueva(s) agregada(s) directamente en la tabla NO se guardarán: esta tabla es solo para editar o eliminar tareas existentes.")
            if save_plan_actualizado(filepath, plan_modificado):
                st.success(f"✅ Plan actualizado: {len(plan_modificado)} tarea(s) guardadas.")
                st.rerun()
            else:
                st.error("No se guardó: falló el guardado en la nube (ver mensaje de error arriba). Intenta de nuevo.")
        except Exception as e:
            st.error(f"Error al guardar: {e}")


# =========================================================
# MÓDULO 4: REPORTE DE JEFATURA (GANTT, DASHBOARD Y OPERACIONAL)
# VERSIÓN: 4.9.2 (Arquitectura Modular Segura y Blindaje de Variables)
# =========================================================

# ---------------------------------------------------------
# BLOQUE 4.1: UTILIDADES GRÁFICAS Y FORMATOS DE TABLA
# ---------------------------------------------------------
def obtener_color_kpi(valor):
    if valor <= 50: 
        return "#d9534f" # Rojo
    elif valor < 80: 
        return "#f0ad4e" # Amarillo
    else: 
        return "#28a745" # Verde

def crear_velocimetro(valor, titulo, inverso=False):
    import plotly.graph_objects as go
    if inverso:
        pasos = [
            {'range': [0, 20], 'color': "#28a745"},
            {'range': [20, 50], 'color': "#f0ad4e"},
            {'range': [50, 100], 'color': "#d9534f"}
        ]
    else:
        pasos = [
            {'range': [0, 50], 'color': "#d9534f"},
            {'range': [50, 79.99], 'color': "#f0ad4e"},
            {'range': [80, 100], 'color': "#28a745"}
        ]
        
    fig = go.Figure(go.Indicator(
        mode = "gauge+number",
        value = valor,
        title = {'text': titulo, 'font': {'size': 18}},
        number = {'suffix': "%", 'font': {'size': 26, 'color': "black", 'weight': 'bold'}},
        gauge = {
            'axis': {'range': [None, 100], 'tickwidth': 1, 'tickcolor': "black"},
            'bar': {'color': "black", 'thickness': 0.15},
            'bgcolor': "white",
            'borderwidth': 2,
            'bordercolor': "gray",
            'steps': pasos,
        }
    ))
    fig.update_layout(height=250, margin=dict(l=20, r=20, t=50, b=20))
    return fig

def crear_gauge_imagen(valor, titulo):
    """Mismo estilo/colores que crear_velocimetro (rojo 0-50 · amarillo 50-80 · verde
    80-100), pero como imagen PNG en memoria: para insertarlo en reportes Word, donde
    no hay un motor de gráficos interactivo (Plotly) disponible para renderizar en vivo."""
    import io
    import matplotlib
    matplotlib.use('Agg')
    import matplotlib.pyplot as plt
    from matplotlib.patches import Wedge

    fig, ax = plt.subplots(figsize=(3.0, 2.1), subplot_kw={'aspect': 'equal'})
    pasos = [(0, 50, '#d9534f'), (50, 80, '#f0ad4e'), (80, 100, '#28a745')]
    for ini, fin, color in pasos:
        ax.add_patch(Wedge((0, 0), 1.0, 180 - fin * 1.8, 180 - ini * 1.8, width=0.28, facecolor=color, edgecolor='none'))
    valor_clamp = max(0, min(100, valor))
    ang = 180 - valor_clamp * 1.8
    ax.add_patch(Wedge((0, 0), 1.0, ang - 1.5, ang + 1.5, width=0.28, facecolor='black', edgecolor='none'))
    ax.text(0, -0.12, f"{valor:.0f}%", ha='center', va='center', fontsize=24, fontweight='bold', color='#1a1a1a')
    ax.text(0, -0.50, titulo, ha='center', va='center', fontsize=10, color='#333333')
    ax.set_xlim(-1.15, 1.15)
    ax.set_ylim(-0.62, 1.15)
    ax.axis('off')
    buf = io.BytesIO()
    fig.savefig(buf, format='png', dpi=150, bbox_inches='tight', transparent=True)
    plt.close(fig)
    buf.seek(0)
    return buf

def agregar_logo_word(doc, ancho_cm=3.5):
    """Inserta el logo JPV en el encabezado de todas las secciones del documento Word."""
    import os
    from docx.shared import Cm
    logo_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'Logo JPV2.png')
    if not os.path.exists(logo_path):
        return
    for section in doc.sections:
        header = section.header
        p = header.paragraphs[0] if header.paragraphs else header.add_paragraph()
        p.clear()
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        run = p.add_run()
        run.add_picture(logo_path, width=Cm(ancho_cm))

def formatear_cabecera_tabla(table, bg_color="003366"):
    from docx.shared import RGBColor
    from docx.oxml.ns import nsdecls
    from docx.oxml import parse_xml
    hdr_cells = table.rows[0].cells
    for cell in hdr_cells:
        if cell.paragraphs[0].runs:
            run = cell.paragraphs[0].runs[0]
        else:
            run = cell.paragraphs[0].add_run(cell.text)
        
        run.font.bold = True
        run.font.color.rgb = RGBColor(255, 255, 255)
        shading_elm = parse_xml(r'<w:shd {} w:fill="{}"/>'.format(nsdecls('w'), bg_color))
        cell._tc.get_or_add_tcPr().append(shading_elm)

# ---------------------------------------------------------
# BLOQUE 4.2: MOTOR DE SINCRONIZACIÓN Y EXTRACCIÓN DE DATOS
# ---------------------------------------------------------
def sincronizar_y_cargar_datos(forzar_sync, dias_semana_target):
    import os
    import json
    import pandas as pd
    import streamlit as st

    archivos_existentes = [f for f in os.listdir(PERSISTENCE_DIR) if f.startswith('plan_') and f.endswith('.json')]
    
    if forzar_sync or len(archivos_existentes) == 0:
        with st.spinner("Descargando planes de todos los ajustadores desde Google Sheets..."):
            sheet = get_google_sheet()
            if sheet:
                try:
                    registros = sheet.get_all_records()
                    for fila in registros:
                        fname = str(fila.get('Archivo', ''))
                        if fname.endswith('.json') and fname != "BASE_MAESTRA.json":
                            fpath = os.path.join(PERSISTENCE_DIR, fname)
                            try:
                                datos_json = json.loads(fila.get('JSON_Data', '[]'))
                                with open(fpath, 'w', encoding='utf-8') as f:
                                    json.dump(datos_json, f, ensure_ascii=False, indent=4)
                            except Exception:
                                pass
                    if forzar_sync:
                        st.success("¡Sincronización completada! Todos los planes están actualizados.")
                except Exception as e:
                    st.warning(f"Error al sincronizar con la nube: {e}")
                    
    archivos_json = [
        f for f in os.listdir(PERSISTENCE_DIR)
        if f.endswith('.json') and f not in ("BASE_MAESTRA.json", "observaciones_sin_preliminar.json")
    ]

    df_maestro = load_master_base()
    diccionario_nicknames = {}
    ajustadores_validos = []
    
    if df_maestro is not None:
        if 'Número de caso' in df_maestro.columns and 'Nickname' in df_maestro.columns:
            for _, row in df_maestro.iterrows():
                if pd.notna(row['Número de caso']) and str(row['Número de caso']).strip() != "":
                    if pd.notna(row['Nickname']):
                        diccionario_nicknames[str(row['Número de caso'])] = str(row['Nickname'])
                    else:
                        diccionario_nicknames[str(row['Número de caso'])] = ""
        
        if 'Ajustador senior' in df_maestro.columns:
            col_ajustador = 'Ajustador senior'
        else:
            col_ajustador = df_maestro.columns[9]
            
        ajustadores_validos = sorted(df_maestro[col_ajustador].dropna().unique())

    datos_consolidados = []
    for archivo in archivos_json:
        es_mensual_mcl = archivo.startswith('plan_mensual_mcl_')
        partes_nombre = archivo.replace('plan_mensual_mcl_', '').replace('plan_', '').replace('.json', '').split('_20')
        nombre_ajustador = partes_nombre[0].replace('_', ' ')

        filepath = os.path.join(PERSISTENCE_DIR, archivo)
        try:
            with open(filepath, 'r', encoding='utf-8') as f:
                plan = json.load(f)
                for tarea in plan:
                    tarea['Ajustador'] = nombre_ajustador
                    numero_caso_str = str(tarea.get('numero_caso', ''))
                    tarea['Nick Name'] = diccionario_nicknames.get(numero_caso_str, '')
                    tarea['_es_mensual_mcl'] = es_mensual_mcl
                    datos_consolidados.append(tarea)
        except Exception:
            pass

    # Un hito del Plan Mensual incorporado a una semana queda DUPLICADO: existe como
    # copia semanal (con id_mcl_origen apuntando al hito) y como original en el
    # archivo mensual (solo marcado agendado_semana, pero sin borrarse de ahí). Sin
    # este filtro, el original mensual se sigue contando en dashboard/operacional/
    # PPTX/tendencia además de su copia semanal.
    ids_incorporados = {
        t.get('id_mcl_origen') for t in datos_consolidados
        if not t.get('_es_mensual_mcl') and _campo_valido(t.get('id_mcl_origen'))
    }
    datos_consolidados = [
        t for t in datos_consolidados
        if not (t.pop('_es_mensual_mcl') and t.get('id_transaccion') in ids_incorporados)
    ]

    df_week = pd.DataFrame()
    df_raw = pd.DataFrame()
    
    if datos_consolidados:
        df_raw = pd.DataFrame(datos_consolidados)
        # Si una tarea no trae 'asegurado'/'Nick Name'/'numero_caso' (dict incompleto
        # de origen, o columna que pandas rellenó con NaN al construir el DataFrame a
        # partir de dicts con distintas claves), un groupby/pivot_table más adelante
        # usa estas columnas como clave y con su comportamiento por defecto (dropna=
        # True) descarta la fila entera en vez de agruparla. Se normaliza aquí, una
        # sola vez, para que ningún reporte aguas abajo (Gantt, dashboard, operacional,
        # PPTX) pierda casos reales por esto.
        for _col in ('asegurado', 'Nick Name', 'numero_caso', 'accion'):
            if _col in df_raw.columns:
                df_raw[_col] = df_raw[_col].fillna('')
        df_raw['fecha_filtro'] = pd.to_datetime(df_raw['fecha_compromiso'], errors='coerce').dt.date
        df_week = df_raw[df_raw['fecha_filtro'].isin(dias_semana_target)].copy()
        
        if not df_week.empty:
            if 'honorarios_estimados' not in df_week.columns:
                df_week['honorarios_estimados'] = 0.0
            df_week['honorarios_estimados'] = pd.to_numeric(df_week['honorarios_estimados'], errors='coerce').fillna(0.0)
            
            if 'tramo_uf' not in df_week.columns:
                df_week['tramo_uf'] = 'N/D'
                
    return df_week, df_raw, ajustadores_validos

def _firma_persistencia():
    """Hash barato (nombre + fecha de modificación de cada .json en persistence/) que
    cambia apenas se guarda un plan, se sube una Base Maestra o se sincroniza desde la
    nube. Se usa como parte de la clave de caché de sincronizar_y_cargar_datos_cacheado
    para que CUALQUIER cambio invalide el caché automáticamente -- nunca se muestra
    data vieja a propósito por ahorrar una lectura de disco."""
    try:
        archivos = [f for f in os.listdir(PERSISTENCE_DIR) if f.endswith('.json')]
        return tuple(sorted(
            (f, os.path.getmtime(os.path.join(PERSISTENCE_DIR, f)))
            for f in archivos
        ))
    except Exception:
        return None

@st.cache_data(show_spinner=False)
def _sincronizar_y_cargar_datos_cached(forzar_sync, dias_semana_target, firma_persistencia):
    # OJO: el parámetro NO puede llamarse "_firma" (con guion bajo al inicio) -- en
    # Streamlit, los parámetros de una función @st.cache_data que empiezan con "_" se
    # EXCLUYEN a propósito del cálculo de la clave de caché (sirve para pasar objetos
    # no-hasheables). Con ese nombre, cambios reales en el disco nunca invalidaban el
    # caché y se seguía mostrando data vieja indefinidamente.
    return sincronizar_y_cargar_datos(forzar_sync, dias_semana_target)

def sincronizar_y_cargar_datos_cacheado(forzar_sync, dias_semana_target):
    """Envoltorio con caché de sincronizar_y_cargar_datos: en una vista con varias
    pestañas (st.tabs ejecuta el contenido de TODAS, no solo la visible), cada clic
    releía y reconstruía todos los planes de todos los ajustadores para cada pestaña.
    Con la misma 'dias_semana_target' y sin cambios en persistence/ (ver
    _firma_persistencia), la segunda llamada es casi gratis."""
    return _sincronizar_y_cargar_datos_cached(forzar_sync, tuple(dias_semana_target), _firma_persistencia())

@st.cache_data(show_spinner=False)
def _generar_exportables_dashboard_cached(target_week_id, week_id_obj, adherencia, ratio_plan,
                                           uf_facturables_caja, uf_traccionadas_wip,
                                           df_mcl_mostrar, df_mostrar, df_pie_qty, df_pie_uf,
                                           df_com, df_adm):
    """Genera el Excel y el Word descargables del Dashboard Ejecutivo (incluye los
    velocímetros y gráficos de torta en matplotlib, lo más costoso de esta vista).
    Se cachea porque antes se reconstruía en CADA render de vista_reportes -incluso al
    hacer clic en algo de las pestañas Operacional o Gantt, ya que st.tabs ejecuta el
    contenido de las 3 pestañas siempre, no solo la visible- aunque nadie haya pedido
    descargar nada del Dashboard."""
    import io
    from openpyxl import Workbook
    from docx import Document
    from docx.shared import Pt, Cm, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH

    dash_wb = Workbook()
    ws_resumen = dash_wb.active
    ws_resumen.title = "Resumen Ejecutivo"

    ws_resumen.append(["Métrica Financiera", "UF"])
    ws_resumen.append(["Ingreso Efectivo Facturable (Cierres/Rechazos)", round(uf_facturables_caja, 2)])
    ws_resumen.append(["Valor Potencial Traccionado (WIP / Proceso)", round(uf_traccionadas_wip, 2)])
    ws_resumen.append([])

    ws_resumen.append(["KPI Operativo", "Valor (%)"])
    ws_resumen.append(["Adherencia al Plan", round(adherencia, 1)])
    ws_resumen.append(["Ratio de Esfuerzo Planificado", round(ratio_plan, 1)])

    excel_dash_buffer = io.BytesIO()
    dash_wb.save(excel_dash_buffer)

    # --- DOCUMENTO WORD - DISEÑO TIPO DASHBOARD ---
    dash_doc = Document()
    agregar_logo_word(dash_doc)
    dash_doc.add_heading(f'📊 Dashboard Ejecutivo y Cumplimiento - {week_id_obj}', 0)

    # 1. Tabla Financiera VIP (Se mantiene grande en la portada)
    dash_doc.add_heading('💰 1. Valorización de Cartera y Facturación Proyectada', level=1)
    t_fin = dash_doc.add_table(rows=2, cols=2)
    t_fin.style = 'Table Grid'

    t_fin.rows[0].cells[0].text = "Ingreso Efectivo Facturable (Caja)"
    t_fin.rows[0].cells[1].text = "Valor Potencial Traccionado (WIP)"
    formatear_cabecera_tabla(t_fin, "003366")

    celda_caja = t_fin.rows[1].cells[0]
    celda_caja.text = f"{uf_facturables_caja:,.2f} UF"
    celda_caja.paragraphs[0].runs[0].font.size = Pt(22)
    celda_caja.paragraphs[0].runs[0].font.bold = True
    celda_caja.paragraphs[0].runs[0].font.color.rgb = RGBColor(0, 51, 102)
    celda_caja.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER

    celda_wip = t_fin.rows[1].cells[1]
    celda_wip.text = f"{uf_traccionadas_wip:,.2f} UF"
    celda_wip.paragraphs[0].runs[0].font.size = Pt(22)
    celda_wip.paragraphs[0].runs[0].font.bold = True
    celda_wip.paragraphs[0].runs[0].font.color.rgb = RGBColor(0, 51, 102)
    celda_wip.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
    dash_doc.add_paragraph("")

    # 2. Tabla KPIs (MOTOR MATPLOTLIB OFFLINE)
    dash_doc.add_heading('⏱️ 2. Métricas de Cumplimiento y Carga Operativa', level=1)
    t_kpi = dash_doc.add_table(rows=1, cols=2)
    t_kpi.alignment = WD_ALIGN_PARAGRAPH.CENTER

    try:
        img_adh_bytes = generar_velocimetro_estatico(adherencia, "Adherencia al Plan")
        celda_img_adh = t_kpi.rows[0].cells[0]
        celda_img_adh.paragraphs[0].add_run().add_picture(io.BytesIO(img_adh_bytes), width=Cm(7.5))
        celda_img_adh.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER

        img_pro_bytes = generar_velocimetro_estatico(ratio_plan, "Ratio Planificado")
        celda_img_pro = t_kpi.rows[0].cells[1]
        celda_img_pro.paragraphs[0].add_run().add_picture(io.BytesIO(img_pro_bytes), width=Cm(7.5))
        celda_img_pro.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
    except Exception:
        t_kpi.rows[0].cells[0].text = f"Adherencia: {adherencia:.1f}%"
        t_kpi.rows[0].cells[1].text = f"Ratio Planificado: {ratio_plan:.1f}%"

    # 3. Tabla MCL (CON SALTO DE PÁGINA Y FUENTE REDUCIDA)
    if not df_mcl_mostrar.empty:
        dash_doc.add_page_break()
        dash_doc.add_heading('🏆 Radar de Casos MCL', level=1)
        t_mcl = dash_doc.add_table(rows=1, cols=len(df_mcl_mostrar.columns))
        t_mcl.style = 'Table Grid'
        columnas_mcl = list(df_mcl_mostrar.columns)
        for i, col_name in enumerate(columnas_mcl):
            t_mcl.rows[0].cells[i].text = str(col_name)
            t_mcl.rows[0].cells[i].paragraphs[0].runs[0].font.size = Pt(9)
        formatear_cabecera_tabla(t_mcl, "D9534F")

        for row_val in df_mcl_mostrar.values.tolist():
            row_cells = t_mcl.add_row().cells
            for i, val in enumerate(row_val):
                row_cells[i].text = str(val)
                row_cells[i].paragraphs[0].runs[0].font.size = Pt(8.5)

    # 4. Tabla Entregables con Gráficos de Torta (CON SALTO DE PÁGINA Y FUENTE REDUCIDA)
    if not df_mostrar.empty:
        dash_doc.add_page_break()
        dash_doc.add_heading('🏭 3. Inventario de Producción (Entregables)', level=1)

        def generar_torta_estatica(labels, sizes, titulo):
            import matplotlib.pyplot as plt
            import io
            fig, ax = plt.subplots(figsize=(6, 5))
            wedges, texts, autotexts = ax.pie(
                sizes,
                autopct='%1.1f%%',
                startangle=90,
                pctdistance=0.75,
                textprops=dict(color="w", weight="bold", fontsize=9),
                wedgeprops=dict(edgecolor='w', linewidth=1)
            )
            ax.legend(
                wedges, labels,
                title="Entregables",
                loc="upper center",
                bbox_to_anchor=(0.5, -0.05),
                fontsize=9
            )
            ax.set_title(titulo, fontsize=12, color='#003366', fontweight='bold', pad=15)
            buf = io.BytesIO()
            plt.savefig(buf, format='png', dpi=150, bbox_inches='tight', transparent=True)
            plt.close(fig)
            return buf.getvalue()

        try:
            t_pies = dash_doc.add_table(rows=1, cols=2)
            t_pies.alignment = WD_ALIGN_PARAGRAPH.CENTER

            if df_pie_qty['Cantidad'].sum() > 0:
                img_qty = generar_torta_estatica(df_pie_qty['Entregable'].tolist(), df_pie_qty['Cantidad'].tolist(), "Cantidad de Entregables")
                c_qty = t_pies.rows[0].cells[0]
                c_qty.paragraphs[0].add_run().add_picture(io.BytesIO(img_qty), width=Cm(7.5))
                c_qty.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER

            if df_pie_uf['UF'].sum() > 0:
                img_uf = generar_torta_estatica(df_pie_uf['Entregable'].tolist(), df_pie_uf['UF'].tolist(), "Valorización en UF")
                c_uf = t_pies.rows[0].cells[1]
                c_uf.paragraphs[0].add_run().add_picture(io.BytesIO(img_uf), width=Cm(7.5))
                c_uf.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            dash_doc.add_paragraph("")
        except Exception:
            pass

        t_ent = dash_doc.add_table(rows=1, cols=len(df_mostrar.columns))
        t_ent.style = 'Table Grid'
        for i, col_name in enumerate(df_mostrar.columns):
            t_ent.rows[0].cells[i].text = str(col_name)
            t_ent.rows[0].cells[i].paragraphs[0].runs[0].font.size = Pt(9)
        formatear_cabecera_tabla(t_ent, "28A745")

        for row_val in df_mostrar.values.tolist():
            row_cells = t_ent.add_row().cells
            for i, val in enumerate(row_val):
                row_cells[i].text = str(val)
                row_cells[i].paragraphs[0].runs[0].font.size = Pt(8.5)

    # 5. Tablas Comerciales y Admin (CON SALTO DE PÁGINA Y FUENTE REDUCIDA)
    if not df_com.empty or not df_adm.empty:
        dash_doc.add_page_break()
        dash_doc.add_heading('🤝 4. Gestión Estratégica Transversal', level=1)

        if not df_com.empty:
            dash_doc.add_heading('🔵 Gestiones Comerciales', level=2)
            t_com_w = dash_doc.add_table(rows=1, cols=3)
            t_com_w.style = 'Table Grid'
            encabezados_com = ["Fecha", "Ajustador", "Detalle de la Gestión"]
            for i, titulo in enumerate(encabezados_com):
                t_com_w.rows[0].cells[i].text = titulo
                t_com_w.rows[0].cells[i].paragraphs[0].runs[0].font.size = Pt(9)
            formatear_cabecera_tabla(t_com_w, "004A99")

            for _, row in df_com.iterrows():
                row_cells = t_com_w.add_row().cells
                row_cells[0].text = str(row['Fecha'])
                row_cells[1].text = str(row['Ajustador'])
                row_cells[2].text = str(row['Detalle de la Gestión'])
                for cell in row_cells:
                    cell.paragraphs[0].runs[0].font.size = Pt(8.5)
            dash_doc.add_paragraph("")

        if not df_adm.empty:
            dash_doc.add_heading('⚪ Gestiones Administrativas', level=2)
            t_adm_w = dash_doc.add_table(rows=1, cols=3)
            t_adm_w.style = 'Table Grid'
            encabezados_adm = ["Fecha", "Ajustador", "Detalle / Comités"]
            for i, titulo in enumerate(encabezados_adm):
                t_adm_w.rows[0].cells[i].text = titulo
                t_adm_w.rows[0].cells[i].paragraphs[0].runs[0].font.size = Pt(9)
            formatear_cabecera_tabla(t_adm_w, "6C757D")

            for _, row in df_adm.iterrows():
                row_cells = t_adm_w.add_row().cells
                row_cells[0].text = str(row['Fecha'])
                row_cells[1].text = str(row['Ajustador'])
                row_cells[2].text = str(row['Detalle / Comités'])
                for cell in row_cells:
                    cell.paragraphs[0].runs[0].font.size = Pt(8.5)

    word_dash_buffer = io.BytesIO()
    dash_doc.save(word_dash_buffer)

    return excel_dash_buffer.getvalue(), word_dash_buffer.getvalue()

# ---------------------------------------------------------
# BLOQUE 4.3: VISTA - DASHBOARD EJECUTIVO (BI)
# VERSIÓN: 4.3.10 (Paginación Inteligente y Optimización de Fuente)
# ---------------------------------------------------------
def renderizar_dashboard_ejecutivo(df_week, target_week_id, week_id_obj):
    import io
    import pandas as pd
    import streamlit as st
    import plotly.graph_objects as go
    import plotly.express as px
    from openpyxl import Workbook
    from docx import Document
    from docx.shared import Pt, Cm, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import nsdecls
    from docx.oxml import parse_xml
    
    if df_week.empty:
        st.info("No hay datos cargados para generar el Dashboard en esta semana.")
        return

    df_realizados = df_week[df_week['estado_cumplimiento'] == 'Realizado'].copy()
    
    # --- 1. RESUMEN EJECUTIVO FINANCIERO ---
    st.markdown('<div class="marco-gestion" style="border-left: 5px solid #003366;"><h4>💰 Cuadrante 1: Valorización de Cartera y Facturación Proyectada</h4></div>', unsafe_allow_html=True)
    df_facturable, df_wip = calcular_caja_wip(df_realizados)
    uf_facturables_caja = df_facturable['honorarios_estimados'].sum()
    uf_traccionadas_wip = df_wip['honorarios_estimados'].sum()

    c_fin1, c_fin2 = st.columns(2)
    with c_fin1:
        st.metric("Ingreso Efectivo Facturable (Cierres/Rechazos)", f"{uf_facturables_caja:,.2f} UF", delta="Directo a Caja", delta_color="normal")
    with c_fin2:
        st.metric("Valor Potencial Traccionado (WIP / Proceso)", f"{uf_traccionadas_wip:,.2f} UF", delta="Esfuerzo Operativo", delta_color="off")
    st.markdown("---")
    
    # --- 2. KPIS DE CUMPLIMIENTO CON VELOCÍMETROS PLOTLY (PARA WEB) ---
    st.markdown('<div class="marco-gestion" style="border-left: 5px solid #17a2b8;"><h4>⏱️ Cuadrante 2: Métricas de Cumplimiento y Carga Operativa</h4></div>', unsafe_allow_html=True)
    
    t_planificadas = len(df_week[df_week['tipo_actividad'] == 'Programada'])
    t_planificadas_hechas = len(df_realizados[df_realizados['tipo_actividad'] == 'Programada'])
    t_urgencias = len(df_realizados[df_realizados['tipo_actividad'] == 'Actividad Adicional'])
    
    if t_planificadas > 0:
        adherencia = (t_planificadas_hechas / t_planificadas) * 100
    else:
        adherencia = 0
        
    total_esfuerzo = t_planificadas_hechas + t_urgencias
    
    if total_esfuerzo > 0:
        ratio_plan = (t_planificadas_hechas / total_esfuerzo) * 100
        ratio_urg = (t_urgencias / total_esfuerzo) * 100
    else:
        ratio_plan = 0
        ratio_urg = 0
    
    fig_adh_dash = crear_velocimetro(adherencia, "Adherencia al Plan")
    fig_pro_dash = crear_velocimetro(ratio_plan, "Ratio Planificado")
    
    c_kpi1, c_kpi2 = st.columns(2)
    with c_kpi1: 
        st.plotly_chart(fig_adh_dash, use_container_width=True, key=f"dash_adh_{target_week_id}")
    with c_kpi2: 
        st.plotly_chart(fig_pro_dash, use_container_width=True, key=f"dash_pro_{target_week_id}")
    st.markdown("---")
    
    # --- 3. RADAR DE CASOS MCL ---
    st.markdown('<div class="marco-gestion" style="border-left: 5px solid #d9534f;"><h4>🏆 Radar de Casos MCL (Major and Complex Losses)</h4></div>', unsafe_allow_html=True)
    cond_mcl = df_realizados['tramo_uf'].str.contains('MCL|> 5', case=False, na=False)
    df_mcl = df_realizados[cond_mcl][['Ajustador', 'numero_caso', 'asegurado', 'accion', 'honorarios_estimados']].copy()
    
    df_mcl_mostrar = pd.DataFrame(columns=['Caso', 'Asegurado', 'Gestión MCL', 'Hon UF'])
    
    if not df_mcl.empty:
        df_mcl = df_mcl.groupby(['Ajustador', 'numero_caso', 'asegurado', 'accion'], as_index=False).agg({'honorarios_estimados': 'max'})
        
        df_mcl['accion'] = df_mcl['accion'].str.replace('Preparar Informe - ', '', regex=False)
        df_mcl['accion'] = df_mcl['accion'].str.replace('Reunión - ', '', regex=False)
        df_mcl['honorarios_estimados'] = df_mcl['honorarios_estimados'].apply(lambda x: f"{x:,.2f}")
        
        df_mcl_mostrar = df_mcl.rename(columns={
            'numero_caso': 'Caso', 
            'asegurado': 'Asegurado', 
            'accion': 'Gestión MCL', 
            'honorarios_estimados': 'Hon UF'
        })
        st.dataframe(df_mcl_mostrar, use_container_width=True, hide_index=True)
    else:
        st.info("Sin movimientos reportados en casos de tramo MCL esta semana.")
    st.markdown("---")

    # --- 4. INVENTARIO DE PRODUCCIÓN ---
    st.markdown('<div class="marco-gestion" style="border-left: 5px solid #28a745;"><h4>🏭 Cuadrante 3: Inventario de Producción (Entregables de Valor)</h4></div>', unsafe_allow_html=True)
    cond_entregables = df_realizados['accion'].str.contains('Preparar Informe|Presentación pptx|Presentacion on line', case=False, na=False)
    df_entregables = df_realizados[cond_entregables][['Ajustador', 'numero_caso', 'Nick Name', 'asegurado', 'accion', 'honorarios_estimados']].copy()
    
    df_mostrar = pd.DataFrame(columns=['Ajustador', 'Caso', 'Nick Name', 'Asegurado', 'Tipo de Entregable', 'Hon UF'])
    df_pie_qty = pd.DataFrame(columns=['Entregable', 'Cantidad'])
    df_pie_uf = pd.DataFrame(columns=['Entregable', 'UF'])

    if not df_entregables.empty:
        df_entregables = df_entregables.groupby(['Ajustador', 'numero_caso', 'Nick Name', 'asegurado', 'accion'], as_index=False).agg({'honorarios_estimados': 'max'})
        
        df_entregables['accion'] = df_entregables['accion'].str.replace('Preparar Informe - ', '', regex=False)
        df_entregables['accion'] = df_entregables['accion'].str.replace('Reunión - ', '', regex=False)
        
        # --- GRÁFICOS DE TORTA (UI Web y Orden de Magnitud) ---
        df_pie_qty = df_entregables['accion'].value_counts().reset_index()
        df_pie_qty.columns = ['Entregable', 'Cantidad']
        df_pie_qty = df_pie_qty.sort_values(by='Cantidad', ascending=False)
        
        df_pie_uf = df_entregables.groupby('accion')['honorarios_estimados'].sum().reset_index()
        df_pie_uf.columns = ['Entregable', 'UF']
        df_pie_uf = df_pie_uf.sort_values(by='UF', ascending=False)
        
        fig_qty = px.pie(df_pie_qty, values='Cantidad', names='Entregable', title='Distribución por Cantidad de Entregables', hole=0.3)
        fig_qty.update_traces(textposition='inside', textinfo='percent+label')
        fig_qty.update_layout(showlegend=False, margin=dict(t=40, b=10, l=10, r=10))

        fig_uf = px.pie(df_pie_uf, values='UF', names='Entregable', title='Distribución por Valorización (UF)', hole=0.3)
        fig_uf.update_traces(textposition='inside', textinfo='percent+label')
        fig_uf.update_layout(showlegend=False, margin=dict(t=40, b=10, l=10, r=10))
        
        c_pie1, c_pie2 = st.columns(2)
        with c_pie1: st.plotly_chart(fig_qty, use_container_width=True, key=f"pie_qty_{target_week_id}")
        with c_pie2: st.plotly_chart(fig_uf, use_container_width=True, key=f"pie_uf_{target_week_id}")
        
        df_entregables['honorarios_estimados'] = df_entregables['honorarios_estimados'].apply(lambda x: f"{x:,.2f}")
        
        df_mostrar = df_entregables.rename(columns={
            'numero_caso': 'Caso', 
            'asegurado': 'Asegurado', 
            'accion': 'Tipo de Entregable', 
            'honorarios_estimados': 'Hon UF'
        })
        st.dataframe(df_mostrar, use_container_width=True, hide_index=True)
    else:
        st.info("Aún no se han ejecutado entregables de valor (Informes o Presentaciones) esta semana.")
    st.markdown("---")
    
    # --- 5. GESTIÓN ESTRATÉGICA DESTACADA (CON FECHAS) ---
    st.markdown('<div class="marco-gestion" style="border-left: 5px solid #ffc107;"><h4>🤝 Cuadrante 4: Gestión Estratégica Transversal</h4></div>', unsafe_allow_html=True)
    
    df_com_raw = df_realizados[(df_realizados['categoria'] == 'Gestión Comercial') & (~df_realizados['accion'].isin(['0', ' ', '', 0]))].copy()
    df_com = pd.DataFrame()
    if not df_com_raw.empty:
        df_com_raw['Fecha'] = pd.to_datetime(df_com_raw['fecha_ejecucion'], errors='coerce').dt.strftime('%d-%m-%Y').fillna('N/D')
        df_com = df_com_raw[['Fecha', 'Ajustador', 'accion']].rename(columns={'accion': 'Detalle de la Gestión'})
        df_com = df_com.drop_duplicates() 
    
    df_adm_raw = df_realizados[(df_realizados['categoria'] == 'Gestión Administrativa') & (~df_realizados['accion'].isin(['0', ' ', '', 0]))].copy()
    df_adm = pd.DataFrame()
    if not df_adm_raw.empty:
        df_adm_raw['Fecha'] = pd.to_datetime(df_adm_raw['fecha_ejecucion'], errors='coerce').dt.strftime('%d-%m-%Y').fillna('N/D')
        df_adm = df_adm_raw[['Fecha', 'Ajustador', 'accion']].rename(columns={'accion': 'Detalle / Comités'})
        df_adm = df_adm.drop_duplicates() 
    
    col_com, col_adm = st.columns(2)
    with col_com:
        st.markdown(f"<div style='background-color:#e6f2ff; padding:15px; border-radius:8px; border-left: 4px solid #004a99;'><h5 style='color:#004a99; margin-top:0;'>Reuniones Comerciales ({len(df_com)})</h5></div>", unsafe_allow_html=True)
        if not df_com.empty:
            st.dataframe(df_com, use_container_width=True, hide_index=True)
        else:
            st.caption("Sin gestiones comerciales válidas reportadas.")
    with col_adm:
        st.markdown(f"<div style='background-color:#f8f9fa; padding:15px; border-radius:8px; border-left: 4px solid #6c757d;'><h5 style='color:#6c757d; margin-top:0;'>Gestiones Administrativas ({len(df_adm)})</h5></div>", unsafe_allow_html=True)
        if not df_adm.empty:
            st.dataframe(df_adm, use_container_width=True, hide_index=True)
        else:
            st.caption("Sin gestiones administrativas válidas reportadas.")
            
    # --- GENERADORES EXPORTACIÓN DASHBOARD (cacheados, ver _generar_exportables_dashboard_cached) ---
    excel_dash_bytes, word_dash_bytes = _generar_exportables_dashboard_cached(
        target_week_id, week_id_obj, adherencia, ratio_plan, uf_facturables_caja, uf_traccionadas_wip,
        df_mcl_mostrar, df_mostrar, df_pie_qty, df_pie_uf, df_com, df_adm
    )

    # --- CENTRO DE DESCARGAS ---
    st.markdown("---")
    st.subheader("📥 Centro de Descargas")
    grupo_descargas("📈 Dashboard Ejecutivo", "#10AA9E")
    fila_descarga("EXCEL", C_BADGE_EXCEL, "Dashboard Ejecutivo",
                  "Mismos indicadores del BI en formato editable para análisis propio.")
    st.download_button(
        label="⬇️ Descargar Dashboard (Excel)",
        data=excel_dash_bytes,
        file_name=f"Dashboard_Ejecutivo_{target_week_id}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary"
    )
    fila_descarga("WORD", C_BADGE_WORD, "Resumen Ejecutivo",
                  "Versión imprimible del dashboard de indicadores (BI) de la semana.")
    st.download_button(
        label="⬇️ Descargar Dashboard (Word)",
        data=word_dash_bytes,
        file_name=f"Resumen_Ejecutivo_{target_week_id}.docx",
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        type="primary"
    )

# ---------------------------------------------------------
# BLOQUE 4.4: VISTA - REPORTE OPERACIONAL DE EQUIPO
# VERSIÓN: 4.4.3 (Filtro Inteligente + ID Únicos para Gráficos)
# ---------------------------------------------------------
def renderizar_reporte_operacional(df_week, df_raw, ajustadores_validos, target_week_id, week_id_obj):
    import io
    import pandas as pd
    import streamlit as st
    from docx import Document
    from docx.shared import Pt, Cm, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH

    st.markdown("### 📋 Radiografía Operacional por Ajustador")
    st.markdown("Análisis individual para reuniones de seguimiento: Embudo, Cumplimiento, Tareas No Programadas y Gestión.")

    op_doc = Document()
    agregar_logo_word(op_doc)
    op_doc.add_heading(f'📋 Reporte Operacional Detallado por Ajustador - {week_id_obj}', 0)

    if not ajustadores_validos:
        st.warning("No se pudo cargar la lista de ajustadores desde la Base Maestra.")
        return

    for i, ajustador in enumerate(ajustadores_validos):

        # --- SALTO DE PÁGINA: FICHA INDIVIDUAL POR AJUSTADOR ---
        if i > 0:
            op_doc.add_page_break()

        op_doc.add_heading(f"👤 {ajustador}", level=1)

        # Filtro flexible: ignora mayúsculas y espacios extra para emparejar bien la semana pasada
        df_aj = df_week[df_week['Ajustador'].astype(str).str.strip().str.lower() == str(ajustador).strip().lower()].copy()

        st.markdown(f"#### 👤 {ajustador}")

        if df_aj.empty:
            st.markdown("<h4 style='color:#fff; background-color:#d9534f; padding:15px; border-radius:5px; text-align:center;'>🚨 AJUSTADOR SIN PLAN</h4>", unsafe_allow_html=True)

            t_alerta = op_doc.add_table(rows=1, cols=1)
            celda_alerta = t_alerta.rows[0].cells[0]
            celda_alerta.text = "🚨 AJUSTADOR SIN PLAN REPORTADO EN ESTE PERIODO"
            formatear_cabecera_tabla(t_alerta, "D9534F")
            celda_alerta.paragraphs[0].runs[0].font.size = Pt(14)
            celda_alerta.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            op_doc.add_paragraph("")
        else:
            df_aj_realizado = df_aj[df_aj['estado_cumplimiento'] == 'Realizado']

            df_fac_aj, df_wip_aj_d = calcular_caja_wip(df_aj_realizado)
            uf_caja_aj = df_fac_aj['honorarios_estimados'].sum()
            uf_wip_aj = df_wip_aj_d['honorarios_estimados'].sum()

            t_prog = len(df_aj[df_aj['tipo_actividad'] == 'Programada'])
            t_prog_hechas = len(df_aj_realizado[df_aj_realizado['tipo_actividad'] == 'Programada'])
            t_np = len(df_aj_realizado[df_aj_realizado['tipo_actividad'] == 'Actividad Adicional'])

            if t_prog > 0:
                adh_aj = (t_prog_hechas / t_prog) * 100
            else:
                adh_aj = 0

            total_aj = t_prog_hechas + t_np

            if total_aj > 0:
                rat_prog = (t_prog_hechas / total_aj) * 100
                rat_np = (t_np / total_aj) * 100
            else:
                rat_prog = 0
                rat_np = 0

            colA, colB = st.columns(2)
            with colA:
                st.metric("Facturación Lograda (UF)", f"{uf_caja_aj:,.2f}")
            with colB:
                st.metric("Esfuerzo en Proceso (UF)", f"{uf_wip_aj:,.2f}")

            fig_adh_op = crear_velocimetro(adh_aj, "Adherencia")
            fig_pro_op = crear_velocimetro(rat_prog, "Proactivo")

            c_op1, c_op2 = st.columns(2)
            # SOLUCIÓN AL ERROR: Creación de Keys Únicos concatenando nombre, semana e índice
            str_aj = str(ajustador).replace(' ', '_').replace('.', '')
            with c_op1:
                st.plotly_chart(fig_adh_op, use_container_width=True, key=f"op_adh_{str_aj}_{target_week_id}_{i}")
            with c_op2:
                st.plotly_chart(fig_pro_op, use_container_width=True, key=f"op_pro_{str_aj}_{target_week_id}_{i}")

            t_fin_op = op_doc.add_table(rows=2, cols=2)
            t_fin_op.style = 'Table Grid'
            t_fin_op.rows[0].cells[0].text = "💰 Facturación Lograda (Caja)"
            t_fin_op.rows[0].cells[1].text = "📈 Esfuerzo en Proceso (WIP)"
            formatear_cabecera_tabla(t_fin_op, "003366")

            celda_caja_op = t_fin_op.rows[1].cells[0]
            celda_caja_op.text = f"{uf_caja_aj:,.2f} UF"
            celda_caja_op.paragraphs[0].runs[0].font.size = Pt(20)
            celda_caja_op.paragraphs[0].runs[0].font.bold = True
            celda_caja_op.paragraphs[0].runs[0].font.color.rgb = RGBColor(0, 51, 102)
            celda_caja_op.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER

            celda_wip_op = t_fin_op.rows[1].cells[1]
            celda_wip_op.text = f"{uf_wip_aj:,.2f} UF"
            celda_wip_op.paragraphs[0].runs[0].font.size = Pt(20)
            celda_wip_op.paragraphs[0].runs[0].font.bold = True
            celda_wip_op.paragraphs[0].runs[0].font.color.rgb = RGBColor(0, 51, 102)
            celda_wip_op.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            op_doc.add_paragraph("")

            # MOTOR MATPLOTLIB OFFLINE PARA REPORTE OPERACIONAL (Exportación Word)
            t_kpi_op = op_doc.add_table(rows=1, cols=2)
            t_kpi_op.alignment = WD_ALIGN_PARAGRAPH.CENTER

            try:
                img_adh_op_bytes = generar_velocimetro_estatico(adh_aj, "Adherencia")
                celda_img_adh_op = t_kpi_op.rows[0].cells[0]
                celda_img_adh_op.paragraphs[0].add_run().add_picture(io.BytesIO(img_adh_op_bytes), width=Cm(7.5))
                celda_img_adh_op.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER

                img_pro_op_bytes = generar_velocimetro_estatico(rat_prog, "Proactivo")
                celda_img_pro_op = t_kpi_op.rows[0].cells[1]
                celda_img_pro_op.paragraphs[0].add_run().add_picture(io.BytesIO(img_pro_op_bytes), width=Cm(7.5))
                celda_img_pro_op.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            except Exception:
                celda_img_adh_op = t_kpi_op.rows[0].cells[0]
                celda_img_adh_op.text = f"Adherencia: {adh_aj:.1f}%"
                celda_img_pro_op = t_kpi_op.rows[0].cells[1]
                celda_img_pro_op.text = f"Proactivo: {rat_prog:.1f}%"

            op_doc.add_paragraph("")

            with st.expander(f"Ver desglose operativo detallado"):

                df_prog_view = df_aj_realizado[df_aj_realizado['tipo_actividad'] == 'Programada'][['numero_caso', 'asegurado', 'accion', 'honorarios_estimados']]
                if not df_prog_view.empty:
                    st.markdown("**✅ Trabajo Programado Realizado:**")
                    st.dataframe(df_prog_view, use_container_width=True, hide_index=True)

                    op_doc.add_heading('✅ Trabajo Programado Realizado:', level=2)
                    t_prog_w = op_doc.add_table(rows=1, cols=4)
                    t_prog_w.style = 'Table Grid'

                    t_prog_w.rows[0].cells[0].text = "Caso"
                    t_prog_w.rows[0].cells[1].text = "Asegurado"
                    t_prog_w.rows[0].cells[2].text = "Acción"
                    t_prog_w.rows[0].cells[3].text = "Hon UF"

                    formatear_cabecera_tabla(t_prog_w, "28A745") 

                    for r_v in df_prog_view.values.tolist():
                        r_c = t_prog_w.add_row().cells
                        r_c[0].text = str(r_v[0])
                        r_c[1].text = str(r_v[1])
                        r_c[2].text = str(r_v[2])
                        try:
                            r_c[3].text = f"{float(r_v[3]):,.2f}"
                        except:
                            r_c[3].text = "0.00"
                    op_doc.add_paragraph("")

                if t_np > 0:
                    st.markdown("**🔴 Detalle de Tareas No Programadas:**")
                    df_np_view = df_aj_realizado[df_aj_realizado['tipo_actividad'] == 'Actividad Adicional'][['numero_caso', 'asegurado', 'accion', 'fecha_ejecucion']]
                    st.dataframe(df_np_view, use_container_width=True, hide_index=True)

                    op_doc.add_heading('🔴 Tareas No Programadas:', level=2)
                    t_ur = op_doc.add_table(rows=1, cols=4)
                    t_ur.style = 'Table Grid'

                    for j_col, col in enumerate(df_np_view.columns): 
                        t_ur.rows[0].cells[j_col].text = str(col).capitalize()

                    formatear_cabecera_tabla(t_ur, "D9534F") 

                    for r_v in df_np_view.values.tolist():
                        r_c = t_ur.add_row().cells
                        for j_col, v in enumerate(r_v): 
                            r_c[j_col].text = str(v)
                    op_doc.add_paragraph("")

                cond_estr_aj = (df_aj_realizado['categoria'].isin(['Gestión Comercial', 'Gestión Administrativa'])) & (~df_aj_realizado['accion'].isin(['0', ' ', '', 0]))
                df_estr = df_aj_realizado[cond_estr_aj]

                if not df_estr.empty:
                    st.markdown("**🔵 Gestiones Comerciales y Administrativas:**")
                    st.dataframe(df_estr[['categoria', 'accion']], use_container_width=True, hide_index=True)

                    op_doc.add_heading('🔵 Gestión Estratégica Transversal:', level=2)
                    t_est_w = op_doc.add_table(rows=1, cols=2)
                    t_est_w.style = 'Table Grid'

                    t_est_w.rows[0].cells[0].text = "Categoría"
                    t_est_w.rows[0].cells[1].text = "Acción / Detalle"

                    formatear_cabecera_tabla(t_est_w, "17A2B8") 

                    for _, r in df_estr.iterrows():
                        r_c = t_est_w.add_row().cells
                        r_c[0].text = str(r['categoria'])
                        r_c[1].text = str(r['accion'])

            op_doc.add_paragraph("")
        st.markdown("---")

    # --- CENTRO DE DESCARGAS ---
    st.markdown("---")
    st.subheader("📥 Centro de Descargas")
    grupo_descargas("📋 Reporte Operacional", "#10AA9E")
    word_op_buffer = io.BytesIO()
    op_doc.save(word_op_buffer)
    fila_descarga("WORD", C_BADGE_WORD, "Reporte Operacional Detallado",
                  "Embudo, cumplimiento, tareas no programadas y gestión, consolidado para el equipo.")
    st.download_button(
        label="⬇️ Descargar Reporte Operacional (Word)",
        data=word_op_buffer.getvalue(),
        file_name=f"Reporte_Operacional_{target_week_id}.docx",
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        type="primary"
    )

    if week_id_obj == "Semana Pasada":
        fila_descarga("PPTX·ZIP", C_BADGE_ZIP, "Presentaciones Individuales para Reunión",
                      "Un PPTX por cada ajustador (7 diapositivas) con sus KPIs, casos, tareas no realizadas y casos sin movimiento, empaquetados en un ZIP.")
        if st.button("📥 Generar", type="primary", use_container_width=True, key=f"btn_pptx_{target_week_id}"):
            with st.spinner("Generando presentaciones... esto puede tomar unos segundos."):
                try:
                    zip_bytes = generar_zip_pptx_equipo(df_week, df_raw, ajustadores_validos, target_week_id, week_id_obj)
                    st.download_button(
                        label="⬇️ Descargar ZIP con PPTX por Ajustador",
                        data=zip_bytes,
                        file_name=f"Reportes_Ajustadores_{target_week_id}.zip",
                        mime="application/zip",
                        use_container_width=True,
                        key=f"dl_pptx_{target_week_id}"
                    )
                    st.success(f"✅ {len(ajustadores_validos)} presentaciones generadas correctamente.")
                except Exception as e:
                    st.error(f"Error al generar PPTX: {e}")


# ---------------------------------------------------------
# BLOQUE 4.5: VISTA - CARTA GANTT OPERATIVA
# VERSIÓN: 4.5.16 (Corrección Quirúrgica de NameError df_aj)
# ---------------------------------------------------------
def renderizar_carta_gantt(df_week, df_raw, dias_semana_target, target_week_id, week_id_obj):
    import io
    import os
    import json
    import pandas as pd
    import streamlit as st
    import plotly.express as px
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from docx import Document
    from docx.shared import RGBColor, Cm, Pt
    from docx.enum.section import WD_ORIENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import nsdecls
    from docx.oxml import parse_xml
    from datetime import datetime

    if df_week.empty:
        st.info("No hay tareas operativas planificadas aún para esta semana.")
        return
        
    if 'categoria' in df_week.columns:
        df_operativa = df_week[df_week['categoria'] == 'Operativa'].copy()
    else:
        df_operativa = df_week.copy()
    
    if not df_operativa.empty:
        df_operativa['fecha_compromiso'] = pd.to_datetime(df_operativa['fecha_compromiso'], errors='coerce').dt.date
        
        # Filtro estricto: Expulsar cualquier tarea que caiga en Sábado (5) o Domingo (6)
        df_operativa = df_operativa[pd.to_datetime(df_operativa['fecha_compromiso']).apply(lambda x: x.weekday() < 5)]
        
        if df_operativa.empty:
            st.info("No hay tareas operativas planificadas en días hábiles para esta semana.")
            return

        if 'estado_proyectado' not in df_operativa.columns:
            df_operativa['estado_proyectado'] = 'N/D'

        # Limpieza crucial para que la suma aritmética no falle al leer strings
        df_operativa['honorarios_estimados'] = pd.to_numeric(df_operativa['honorarios_estimados'], errors='coerce').fillna(0.0)

        # --- MAPEO DE DIVISIONES DESDE LA BASE MAESTRA ---
        dict_divisiones = {}
        filepath = os.path.join(PERSISTENCE_DIR, "BASE_MAESTRA.json")
        if os.path.exists(filepath):
            try:
                with open(filepath, 'r', encoding='utf-8') as f:
                    datos = json.load(f)
                    df_maestro = pd.DataFrame(datos['data'])
                    if not df_maestro.empty:
                        col_div = df_maestro.columns[3] # Columna D
                        col_aj = 'Ajustador senior' if 'Ajustador senior' in df_maestro.columns else df_maestro.columns[9]
                        for _, row in df_maestro.iterrows():
                            aj_name = str(row[col_aj]).strip()
                            div_name = str(row[col_div]).strip()
                            if aj_name and div_name:
                                dict_divisiones[aj_name] = div_name
            except Exception:
                pass
                
        df_operativa['Division'] = df_operativa['Ajustador'].apply(lambda x: dict_divisiones.get(str(x).strip(), 'Sin División Asignada'))

        # --- CÁLCULO DE TOTALES (Estricto por Caso y Determinación de Origen) ---
        uf_ifl_total = 0.0
        uf_wip_total = 0.0
        uf_mcl_total = 0.0
        
        # Sub-baldes para gráficos de torta
        ifl_prog, ifl_noprog = 0.0, 0.0
        wip_prog, wip_noprog = 0.0, 0.0
        
        resumen_ajustadores = {}
        casos_agrupados = df_operativa.groupby(['Division', 'Ajustador', 'numero_caso'])
        
        for (division, ajustador, caso), group in casos_agrupados:
            try:
                uf_val = float(group['honorarios_estimados'].max())
            except:
                uf_val = 0.0
                
            # Solo Informe Final de Liquidación cuenta como IFL aquí, igual que en
            # "5. Informes Finales de Liquidación" del Reporte de Entregables (que
            # reporta Carta de Cobertura/Rechazo aparte, en su propia sección 6):
            # antes este reporte sumaba Rechazo dentro de "IFL Comprometidos", lo que
            # hacía que la cifra no calzara con el Reporte de Entregables.
            acciones_del_caso = " ".join(group['accion'].astype(str)).lower()
            es_ifl = 'informe final de liquidación' in acciones_del_caso
            
            tramo_str = str(group['tramo_uf'].iloc[0]).lower()
            es_mcl = 'mcl' in tramo_str or '> 5' in tramo_str
            
            # Lógica de Origen: Si al menos 1 tarea del caso es Programada, se cuenta como Programado
            tipos_act = group['tipo_actividad'].astype(str).tolist()
            es_programado = any(t == 'Programada' for t in tipos_act)

            if es_ifl:
                uf_ifl_total += uf_val
                if es_programado: ifl_prog += uf_val
                else: ifl_noprog += uf_val
            else:
                uf_wip_total += uf_val
                if es_programado: wip_prog += uf_val
                else: wip_noprog += uf_val
                
            if es_mcl:
                uf_mcl_total += uf_val

            if ajustador not in resumen_ajustadores:
                resumen_ajustadores[ajustador] = {'Division': division, 'IFL': 0.0, 'WIP': 0.0, 'MCL': 0.0, 'Total': 0.0}

            if es_ifl: resumen_ajustadores[ajustador]['IFL'] += uf_val
            else: resumen_ajustadores[ajustador]['WIP'] += uf_val
            if es_mcl: resumen_ajustadores[ajustador]['MCL'] += uf_val
            resumen_ajustadores[ajustador]['Total'] += uf_val

        # --- VISUALIZACIÓN UI (STREAMLIT) ---
        st.subheader("🛠️ Gantt Operativo (Línea de tiempo de la gerencia)")
        
        c_ui1, c_ui2 = st.columns(2)
        with c_ui1:
            st.markdown(f"""
            <div style='background-color: #28a745; padding: 25px; border-radius: 8px; text-align: center; margin-bottom: 20px;'>
                <div style='color: white; font-size: 18px; font-weight: bold; margin-bottom: 5px;'>IFL Comprometidos Globales</div>
                <div style='color: white; font-size: 30px; font-weight: bold;'>{uf_ifl_total:,.2f} UF</div>
            </div>
            """, unsafe_allow_html=True)
        with c_ui2:
            st.markdown(f"""
            <div style='background-color: #004A99; padding: 25px; border-radius: 8px; text-align: center; margin-bottom: 20px;'>
                <div style='color: white; font-size: 18px; font-weight: bold; margin-bottom: 5px;'>WIP Comprometidos Globales</div>
                <div style='color: white; font-size: 30px; font-weight: bold;'>{uf_wip_total:,.2f} UF</div>
            </div>
            """, unsafe_allow_html=True)

        # Gráficos de Torta UI
        col_pie1, col_pie2 = st.columns(2)
        
        df_pie_ifl = pd.DataFrame([['Plan Oficial', ifl_prog], ['Urgencia / No Prog', ifl_noprog]], columns=['Origen', 'UF'])
        df_pie_wip = pd.DataFrame([['Plan Oficial', wip_prog], ['Urgencia / No Prog', wip_noprog]], columns=['Origen', 'UF'])
        
        colores_torta = {'Plan Oficial': '#217346', 'Urgencia / No Prog': '#5BC0DE'}
        
        with col_pie1:
            if uf_ifl_total > 0:
                fig_ifl = px.pie(df_pie_ifl, values='UF', names='Origen', title='Composición IFL (Programado vs Urgencias)', hole=0.3, color='Origen', color_discrete_map=colores_torta)
                fig_ifl.update_traces(textposition='inside', textinfo='percent+label')
                fig_ifl.update_layout(showlegend=False, margin=dict(t=40, b=10, l=10, r=10))
                st.plotly_chart(fig_ifl, use_container_width=True, key=f"gantt_pie_ifl_{target_week_id}")
            
        with col_pie2:
            if uf_wip_total > 0:
                fig_wip = px.pie(df_pie_wip, values='UF', names='Origen', title='Composición WIP (Programado vs Urgencias)', hole=0.3, color='Origen', color_discrete_map=colores_torta)
                fig_wip.update_traces(textposition='inside', textinfo='percent+label')
                fig_wip.update_layout(showlegend=False, margin=dict(t=40, b=10, l=10, r=10))
                st.plotly_chart(fig_wip, use_container_width=True, key=f"gantt_pie_wip_{target_week_id}")

        df_gantt_visual = df_operativa.sort_values(by=['Division', 'Ajustador', 'numero_caso', 'fecha_compromiso'])
        df_gantt_ui = df_gantt_visual.pivot_table(
            index=['Division', 'Ajustador', 'numero_caso', 'Nick Name', 'asegurado'], 
            columns='fecha_compromiso', 
            values='accion', 
            aggfunc=lambda x: ' | '.join(x)
        ).fillna('')
        st.dataframe(df_gantt_ui, use_container_width=True)

        dias_habiles_target = [d for d in dias_semana_target if d.weekday() < 5]

        # --- EXPORTACIÓN EXCEL GANTT ---
        wb = Workbook()
        ws = wb.active
        ws.title = "Plan Semanal Gantt"
        
        encabezados = ["División", "Ajustador", "Caso", "Nick Name", "Asegurado", "Acción y Entregable"]
        for f in dias_habiles_target:
            encabezados.append(f.strftime('%A %d-%m'))
        encabezados.append("Hon UF")
        ws.append(encabezados)
        
        grouped_gantt_xl = df_operativa.groupby(['Division', 'Ajustador', 'numero_caso', 'Nick Name', 'asegurado', 'accion'])
        for name, group in grouped_gantt_xl:
            row = list(name)
            for f in dias_habiles_target:
                if f in group['fecha_compromiso'].values:
                    row.append("X")
                else:
                    row.append("")
            try:
                total_honorarios = float(group['honorarios_estimados'].max())
            except:
                total_honorarios = 0.0
            row.append(round(total_honorarios, 2))
            ws.append(row)
            
        header_fill = PatternFill(start_color="003366", end_color="003366", fill_type="solid")
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = Font(color="FFFFFF", bold=True)
            cell.alignment = Alignment(horizontal="center", vertical="center")
        excel_buffer = io.BytesIO()
        wb.save(excel_buffer)
        
        # --- EXPORTACIÓN WORD GANTT (PORTADA CON GRÁFICOS MATPLOTLIB) ---
        doc = Document()
        agregar_logo_word(doc, ancho_cm=3.0)
        section = doc.sections[-1]
        
        new_width = section.page_height
        new_height = section.page_width
        section.orientation = WD_ORIENT.LANDSCAPE
        section.page_width = new_width
        section.page_height = new_height
        
        section.top_margin = Cm(1.27)
        section.bottom_margin = Cm(1.27)
        section.left_margin = Cm(1.27)
        section.right_margin = Cm(1.27)

        doc.add_heading(f'📊 Reporte Consolidado de Planificación Semanal - {week_id_obj}', 0)
        
        # Carátula Global
        t_caratula = doc.add_table(rows=1, cols=2)
        t_caratula.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        c_ifl = t_caratula.rows[0].cells[0]
        shd_ifl = parse_xml(r'<w:shd {} w:fill="28A745"/>'.format(nsdecls('w')))
        c_ifl._tc.get_or_add_tcPr().append(shd_ifl)
        p_ifl = c_ifl.paragraphs[0]
        p_ifl.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r_ifl_title = p_ifl.add_run("IFL Comprometidos de la Semana\n")
        r_ifl_title.font.color.rgb = RGBColor(255, 255, 255)
        r_ifl_title.font.bold = True
        r_ifl_val = p_ifl.add_run(f"{uf_ifl_total:,.2f} UF")
        r_ifl_val.font.color.rgb = RGBColor(255, 255, 255)
        r_ifl_val.font.size = Pt(24)
        r_ifl_val.font.bold = True
        
        c_wip = t_caratula.rows[0].cells[1]
        shd_wip = parse_xml(r'<w:shd {} w:fill="004A99"/>'.format(nsdecls('w')))
        c_wip._tc.get_or_add_tcPr().append(shd_wip)
        p_wip = c_wip.paragraphs[0]
        p_wip.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r_wip_title = p_wip.add_run("WIP Comprometidos de la Semana\n")
        r_wip_title.font.color.rgb = RGBColor(255, 255, 255)
        r_wip_title.font.bold = True
        r_wip_val = p_wip.add_run(f"{uf_wip_total:,.2f} UF")
        r_wip_val.font.color.rgb = RGBColor(255, 255, 255)
        r_wip_val.font.size = Pt(24)
        r_wip_val.font.bold = True

        doc.add_paragraph("")
        
        # --- INYECCIÓN DE GRÁFICOS DE TORTA ESTÁTICOS EN WORD ---
        def generar_torta_estatica(sizes, titulo):
            import matplotlib.pyplot as plt
            import io
            fig, ax = plt.subplots(figsize=(4.5, 3.2))
            # Tamaños: [Programado, No Programado]
            wedges, texts, autotexts = ax.pie(
                sizes, 
                autopct='%1.1f%%', 
                startangle=90, 
                pctdistance=0.75,
                colors=['#217346', '#5BC0DE'], # Verde, Celeste
                textprops=dict(color="w", weight="bold", fontsize=9),
                wedgeprops=dict(edgecolor='w', linewidth=1)
            )
            ax.legend(
                wedges, ['Plan Oficial', 'Urgencias'], 
                loc="upper center", 
                bbox_to_anchor=(0.5, -0.05), 
                fontsize=9
            )
            ax.set_title(titulo, fontsize=11, color='#003366', fontweight='bold', pad=15)
            buf = io.BytesIO()
            plt.savefig(buf, format='png', dpi=150, bbox_inches='tight', transparent=True)
            plt.close(fig)
            return buf.getvalue()
            
        try:
            t_pies = doc.add_table(rows=1, cols=2)
            t_pies.alignment = WD_ALIGN_PARAGRAPH.CENTER
            
            if uf_ifl_total > 0:
                img_ifl = generar_torta_estatica([ifl_prog, ifl_noprog], "Origen de IFL (UF)")
                c_pie_ifl = t_pies.rows[0].cells[0]
                c_pie_ifl.paragraphs[0].add_run().add_picture(io.BytesIO(img_ifl), width=Cm(8))
                c_pie_ifl.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
                
            if uf_wip_total > 0:
                img_wip = generar_torta_estatica([wip_prog, wip_noprog], "Origen de WIP (UF)")
                c_pie_wip = t_pies.rows[0].cells[1]
                c_pie_wip.paragraphs[0].add_run().add_picture(io.BytesIO(img_wip), width=Cm(8))
                c_pie_wip.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
                
            doc.add_paragraph("")
        except Exception:
            pass
        
        # --- TABLA DE RESUMEN POR AJUSTADOR ---
        doc.add_heading("📋 Resumen de Carga de Trabajo Operativo", level=2)
        t_resumen = doc.add_table(rows=1, cols=6)
        t_resumen.style = 'Table Grid'
        encabezados_resumen = ["División", "Ajustador", "IFL (UF)", "Ajustes/WIP (UF)", "Total Cartera (UF)", ">> De los cuales MCL"]
        
        for i, title in enumerate(encabezados_resumen):
            t_resumen.rows[0].cells[i].text = title
            t_resumen.rows[0].cells[i].paragraphs[0].runs[0].font.bold = True
            t_resumen.rows[0].cells[i].paragraphs[0].runs[0].font.color.rgb = RGBColor(255, 255, 255)
            t_resumen.rows[0].cells[i].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            shading_elm = parse_xml(r'<w:shd {} w:fill="004A99"/>'.format(nsdecls('w')))
            t_resumen.rows[0].cells[i]._tc.get_or_add_tcPr().append(shading_elm)

        resumen_ordenado = sorted(resumen_ajustadores.items(), key=lambda x: (x[1]['Division'], x[0]))

        for aj, data in resumen_ordenado:
            row_cells = t_resumen.add_row().cells
            row_cells[0].text = data['Division']
            row_cells[1].text = aj
            row_cells[2].text = f"{data['IFL']:,.2f}"
            row_cells[3].text = f"{data['WIP']:,.2f}"
            row_cells[4].text = f"{round((data['Total']), 2):,.2f}"
            row_cells[5].text = f"{data['MCL']:,.2f}"
            
            for i in range(2, 6):
                row_cells[i].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT

        row_tot = t_resumen.add_row().cells
        row_tot[0].text = "TOTAL GERENCIA"
        row_tot[1].text = ""
        row_tot[2].text = f"{uf_ifl_total:,.2f}"
        row_tot[3].text = f"{uf_wip_total:,.2f}"
        row_tot[4].text = f"{round((uf_ifl_total + uf_wip_total), 2):,.2f}"
        row_tot[5].text = f"{uf_mcl_total:,.2f}"
        
        for i in range(6):
            if row_tot[i].paragraphs[0].runs:
                row_tot[i].paragraphs[0].runs[0].font.bold = True
            else:
                row_tot[i].paragraphs[0].add_run("").bold = True
                
            if i >= 2:
                row_tot[i].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
            shading_elm = parse_xml(r'<w:shd {} w:fill="E6F2FF"/>'.format(nsdecls('w')))
            row_tot[i]._tc.get_or_add_tcPr().append(shading_elm)

        doc.add_paragraph("")
        
        # --- LEYENDA DE COLORES EN WORD ---
        leyenda = doc.add_paragraph()
        run_g = leyenda.add_run("🟢 Verde: ")
        run_g.bold = True
        leyenda.add_run("A tiempo  |  ")
        run_y = leyenda.add_run("🟡 Amarillo: ")
        run_y.bold = True
        leyenda.add_run("Con atraso  |  ")
        run_c = leyenda.add_run("🔵 Celeste: ")
        run_c.bold = True
        leyenda.add_run("Programado fuera del Plan Semanal  |  ")
        run_r = leyenda.add_run("🔴 Rojo con X: ")
        run_r.bold = True
        leyenda.add_run("No ejecutado  |  ")
        run_p = leyenda.add_run("🟩 Verde vacío: ")
        run_p.bold = True
        leyenda.add_run("Programado (Futuro)")
        leyenda.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        hoy = ahora_chile().date()
        headers_word = ["Caso", "Nick Name", "Asegurado", "Acción/Entregable", "L", "M", "X", "J", "V", "Hon UF"]

        # --- ITERACIÓN POR DIVISIÓN Y POR AJUSTADOR ---
        divisiones = sorted(df_operativa['Division'].unique())
        
        for div in divisiones:
            df_div = df_operativa[df_operativa['Division'] == div]
            ajustadores_div = sorted(df_div['Ajustador'].unique())
            
            for aj in ajustadores_div:
                doc.add_page_break()
                doc.add_heading(f"{div} | Ajustador: {aj}", level=2)
                
                # ---> CORRECCIÓN QUIRÚRGICA: DEFINIR df_aj AL INICIO DEL CICLO <---
                df_aj = df_div[df_div['Ajustador'] == aj]
                
                # Rescate de los datos ya calculados del diccionario central
                aj_data = resumen_ajustadores.get(aj, {'IFL': 0.0, 'WIP': 0.0})
                aj_ifl = aj_data['IFL']
                aj_wip = aj_data['WIP']

                t_bar = doc.add_table(rows=1, cols=1)
                c_bar = t_bar.rows[0].cells[0]
                shd_bar = parse_xml(r'<w:shd {} w:fill="004A99"/>'.format(nsdecls('w')))
                c_bar._tc.get_or_add_tcPr().append(shd_bar)
                p_bar = c_bar.paragraphs[0]
                p_bar.alignment = WD_ALIGN_PARAGRAPH.CENTER
                r_bar = p_bar.add_run(f"RESUMEN SEMANAL  ||  IFL: {aj_ifl:,.2f} UF  |  WIP: {aj_wip:,.2f} UF")
                r_bar.font.color.rgb = RGBColor(255, 255, 255)
                r_bar.font.bold = True
                r_bar.font.size = Pt(12)
                doc.add_paragraph("")

                table = doc.add_table(rows=1, cols=len(headers_word))
                table.style = 'Table Grid'
                tr = table.rows[0]._tr
                trPr = tr.get_or_add_trPr()
                tblHeader = parse_xml(r'<w:tblHeader {} w:val="true"/>'.format(nsdecls('w')))
                trPr.append(tblHeader)
                
                for i, title in enumerate(headers_word):
                    table.rows[0].cells[i].text = title
                    table.rows[0].cells[i].paragraphs[0].runs[0].font.bold = True
                    table.rows[0].cells[i].paragraphs[0].runs[0].font.color.rgb = RGBColor(255, 255, 255)
                    table.rows[0].cells[i].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
                    shading_elm = parse_xml(r'<w:shd {} w:fill="003366"/>'.format(nsdecls('w')))
                    table.rows[0].cells[i]._tc.get_or_add_tcPr().append(shading_elm)

                caso_previo = ""
                grouped_aj = df_aj.groupby(['numero_caso', 'Nick Name', 'asegurado', 'accion'])
                
                for name, group in grouped_aj:
                    caso_actual, nickname, asegurado, accion = name
                    row_cells = table.add_row().cells
                    
                    if caso_actual == caso_previo:
                        row_cells[0].text = ""
                        row_cells[1].text = ""
                        row_cells[2].text = ""
                    else:
                        row_cells[0].text = str(caso_actual)
                        row_cells[1].text = str(nickname)
                        row_cells[2].text = str(asegurado)
                        
                    caso_previo = caso_actual
                    row_cells[3].text = str(accion)
                    
                    for i_date, f_date in enumerate(dias_habiles_target):
                        col_idx = 4 + i_date
                        match = group[group['fecha_compromiso'] == f_date]
                        
                        if not match.empty:
                            row_data = match.iloc[0]
                            estado_cumplimiento = str(row_data.get('estado_cumplimiento', ''))
                            fecha_ejec_str = str(row_data.get('fecha_ejecucion', ''))
                            tipo_actividad_gantt = str(row_data.get('tipo_actividad', ''))
                            
                            es_pasado = f_date < hoy
                            es_adicional = (tipo_actividad_gantt == 'Actividad Adicional')
                            
                            if es_pasado:
                                if estado_cumplimiento == 'Realizado':
                                    row_cells[col_idx].text = "✔"
                                    es_atrasada = False
                                    if pd.notna(fecha_ejec_str) and str(fecha_ejec_str).strip() not in ['', 'nan']:
                                        try:
                                            fecha_ejec_dt = pd.to_datetime(fecha_ejec_str).date()
                                            if fecha_ejec_dt > f_date: es_atrasada = True
                                        except: pass
                                        
                                    if es_adicional:
                                        shading_elm = parse_xml(r'<w:shd {} w:fill="5BC0DE"/>'.format(nsdecls('w')))
                                    elif es_atrasada:
                                        shading_elm = parse_xml(r'<w:shd {} w:fill="F0AD4E"/>'.format(nsdecls('w')))
                                    else:
                                        shading_elm = parse_xml(r'<w:shd {} w:fill="217346"/>'.format(nsdecls('w')))
                                else:
                                    row_cells[col_idx].text = "X"
                                    shading_elm = parse_xml(r'<w:shd {} w:fill="D9534F"/>'.format(nsdecls('w')))
                            else:
                                if estado_cumplimiento == 'Realizado':
                                    row_cells[col_idx].text = "✔"
                                    if es_adicional:
                                        shading_elm = parse_xml(r'<w:shd {} w:fill="5BC0DE"/>'.format(nsdecls('w')))
                                    else:
                                        shading_elm = parse_xml(r'<w:shd {} w:fill="217346"/>'.format(nsdecls('w')))
                                else:
                                    row_cells[col_idx].text = ""
                                    if es_adicional:
                                        shading_elm = parse_xml(r'<w:shd {} w:fill="5BC0DE"/>'.format(nsdecls('w')))
                                    else:
                                        shading_elm = parse_xml(r'<w:shd {} w:fill="217346"/>'.format(nsdecls('w')))
                                    
                            row_cells[col_idx]._tc.get_or_add_tcPr().append(shading_elm)
                        else:
                            row_cells[col_idx].text = ""
                    
                    try:
                        val_uf = float(group['honorarios_estimados'].max())
                        if val_uf > 0: row_cells[9].text = f"{val_uf:,.2f}"
                        else: row_cells[9].text = "-"
                    except: 
                        row_cells[9].text = "-"

                    for i, cell in enumerate(row_cells):
                        for paragraph in cell.paragraphs:
                            for run in paragraph.runs: 
                                run.font.size = Pt(7.5)
                            if i >= 4: 
                                paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER

        word_buffer = io.BytesIO()
        doc.save(word_buffer)

        st.markdown("---")
        st.subheader("📥 Centro de Descargas")
        grupo_descargas("📊 Carta Gantt Operativa", "#10AA9E")
        fila_descarga("EXCEL", C_BADGE_EXCEL, "Gantt de Planificación",
                      "Planificación de la semana en formato Gantt por caso y ajustador.")
        st.download_button(
            label="⬇️ Descargar Gantt (Excel)",
            data=excel_buffer.getvalue(),
            file_name=f"Gantt_Planificacion_{target_week_id}.xlsx",
            type="primary"
        )
        fila_descarga("WORD", C_BADGE_WORD, "Reporte de Planificación",
                      "Versión imprimible de la planificación de la semana.")
        st.download_button(
            label="⬇️ Descargar Reporte (Word)",
            data=word_buffer.getvalue(),
            file_name=f"Reporte_Planificacion_{target_week_id}.docx",
            type="primary"
        )
        fila_descarga("CSV", C_BADGE_CSV, "Data Bruta",
                      "Exportación sin procesar de todas las acciones planificadas de la semana.")
        st.download_button(
            label="⬇️ Descargar Data Bruta (CSV)",
            data=df_week.to_csv(index=False).encode('utf-8-sig'),
            file_name=f"Data_Bruta_{target_week_id}.csv",
            type="primary"
        )
    else:
        st.info("No hay tareas operativas (casos) planificadas aún para esta semana.")

# ---------------------------------------------------------
# BLOQUE 4.0: ORQUESTADOR PRINCIPAL DE LA VISTA
# VERSIÓN: 4.0.1 (Inclusión de Histórico Retroactivo - Semana Pasada)
# ---------------------------------------------------------
# ---------------------------------------------------------
# BLOQUE 4.6: REPORTE DE ENTREGABLES SEMANA PASADA (WORD)
# VERSIÓN: 1.0.0
# ---------------------------------------------------------
def generar_reporte_entregables_word(df_week, week_id_obj, dias_semana_target=None, tipo_periodo="Semanal"):
    import io
    import os
    import json
    import pandas as pd
    import pytz
    from docx import Document
    from docx.shared import Pt, Cm, RGBColor, Inches
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
    from docx.enum.section import WD_ORIENT
    from docx.oxml.ns import nsdecls, qn
    from docx.oxml import parse_xml, OxmlElement

    # Carga silenciosa de Base Maestra para rescatar Corredora, Aseguradora, División y Fecha de Creación
    dict_maestro = {}
    dict_dias_asignacion = {}  # numero_caso -> días desde Fecha de asignación (hoy)
    df_bm = pd.DataFrame()
    fecha_actualizacion_bm = ''
    filepath_bm = os.path.join(PERSISTENCE_DIR, "BASE_MAESTRA.json")
    if os.path.exists(filepath_bm):
        try:
            with open(filepath_bm, 'r', encoding='utf-8') as f:
                datos_bm = json.load(f)
                df_bm = pd.DataFrame(datos_bm['data'])
                fecha_actualizacion_bm = str(datos_bm.get('fecha', '') or '')
                for _, row in df_bm.iterrows():
                    num = str(row.get('Número de caso', '')).strip()
                    if num:
                        dict_maestro[num] = {
                            'corredora': str(row.get('Corredora', '')).strip(),
                            'aseguradora': str(row.get('Compañía de seguros', '')).strip(),
                            'division': str(row.get('División', '')).strip(),
                            'estado': str(row.get('Estado', '')).strip().lower(),
                        }
        except Exception:
            pass

    def _caso_cerrado(numero_caso):
        """True solo si el Reporte de Acciones (Base Maestra) confirma que el caso
        está Cerrado. Un caso no encontrado en la Base Maestra (ej. reabierto) se
        trata como NO cerrado: ante la duda, no se da por cerrado."""
        return dict_maestro.get(str(numero_caso).strip(), {}).get('estado', '') == 'cerrado'

    # Área habitual de cada ajustador, según sus OTROS casos que sí están en la Base
    # Maestra: respaldo para cuando un caso no aparece ahí (ej. se reabrió por
    # impugnación después de haber sido cerrado y ya no figura entre los vigentes),
    # en vez de mandarlo directo a "Otras / Sin Clasificar" sin más.
    dict_ajustador_area = {}
    if not df_bm.empty and 'Ajustador senior' in df_bm.columns and 'División' in df_bm.columns:
        try:
            areas_bm = df_bm['División'].apply(clasificar_area)
            ajustadores_bm = df_bm['Ajustador senior'].astype(str).str.strip()
            for ajustador, areas_del_ajustador in areas_bm.groupby(ajustadores_bm):
                conteo = areas_del_ajustador.value_counts()
                conteo_validas = conteo.drop('Otras / Sin Clasificar', errors='ignore')
                if not conteo_validas.empty and ajustador:
                    dict_ajustador_area[ajustador] = conteo_validas.idxmax()
        except Exception:
            pass

    def truncar_texto(texto, max_len=28):
        s = str(texto or '').strip()
        return s if len(s) <= max_len else s[:max_len - 1].rstrip() + '…'

    es_semana_futura = week_id_obj not in ('Semana Pasada', 'Mes Pasado')
    subtitulo_reporte = 'Entregables Planificados' if es_semana_futura else 'Entregables Ejecutados'

    doc = Document()

    # Horizontal: con 10 columnas en la tabla de Resumen Entregables (Planificado/
    # Realizado/Dentro-Fuera Plan/En Aprobación), una página vertical deja los datos
    # demasiado apretados.
    section = doc.sections[0]
    section.orientation = WD_ORIENT.LANDSCAPE
    section.page_width, section.page_height = section.page_height, section.page_width
    section.left_margin   = Inches(0.5)
    section.right_margin  = Inches(0.5)
    section.top_margin    = Inches(0.6)
    section.bottom_margin = Inches(0.6)

    agregar_logo_word(doc)
    doc.add_heading(f'Reporte de Entregables - {week_id_obj}', 0)
    doc.add_paragraph(subtitulo_reporte).runs[0].font.italic = True

    # Filtrar solo tareas operativas con acción definida
    df_informes = df_week[df_week['categoria'] == 'Operativa'].copy()
    df_informes = df_informes[df_informes['accion'].str.strip() != '']

    # Clasificar por tipo de informe
    def clasificar_informe(accion):
        a = str(accion).lower()
        if 'en ajuste - revisión de cobertura' in a:
            return 'Ajuste'
        elif 'acta de inspección' in a:
            return 'ActaInspeccion'
        elif 'informe final de liquidación' in a:
            return 'IFL'
        elif 'carta de cobertura (rechazo)' in a:
            return 'Rechazo'
        elif 'carta de análisis de pérdidas' in a:
            return 'AnalisisPerdidas'
        elif 'informe intermedio' in a:
            return 'Intermedio'
        elif 'preliminar' in a:
            return 'Preliminar'
        elif 'respuesta a impugnación' in a or 'ademdum' in a:
            return 'ImpugnacionAdendum'
        return None

    df_informes['tipo_informe'] = df_informes['accion'].apply(clasificar_informe)
    df_informes = df_informes[df_informes['tipo_informe'].notna()].copy()
    def _area_de_fila(row):
        division = dict_maestro.get(str(row['numero_caso']).strip(), {}).get('division', '')
        d_lower = division.lower()
        # Una División "padre" que combina ambas áreas a la vez (ej. "(División
        # Padre) Ingeniería & Equipo Móvil") es ambigua para clasificar_area(), que
        # siempre resuelve a 'Ingeniería' por revisar ese término primero. En ese
        # caso -y cuando el caso no está en la Base Maestra o no tiene División- se
        # prioriza el área habitual del ajustador por sobre la división ambigua.
        es_ambigua = 'ingenier' in d_lower and ('equipo móvil' in d_lower or 'equipo movil' in d_lower)
        if not es_ambigua:
            area = clasificar_area(division)
            if area != 'Otras / Sin Clasificar':
                return area
        area_habitual = dict_ajustador_area.get(str(row.get('Ajustador', '')).strip())
        if area_habitual:
            return area_habitual
        return clasificar_area(division)

    df_informes['_area'] = df_informes.apply(_area_de_fila, axis=1)

    # 'Ajuste' y 'AnalisisPerdidas' se procesan como una sola sección (tipo como
    # tupla): van juntos en el reporte, pero conservan su tipo_informe por separado
    # en la columna de datos, porque la Cobertura de Planificación del Mes —Ajustes
    # más abajo sigue filtrando solo por 'Ajuste' y no debe incluir Análisis de
    # Pérdidas.
    secciones = [
        ('ActaInspeccion',             '3. Actas de Inspección',                                '5B2C6F'),
        (('Ajuste', 'AnalisisPerdidas'), '4. Ajustes y Cartas de Análisis de Pérdidas',           'A04000'),
        ('IFL',                        '5. Informes Finales de Liquidación',                     '003366'),
        ('Rechazo',                    '6. Cartas de Cobertura (Rechazo)',                        '8B0000'),
        ('Intermedio',                 '7. Informes Intermedios',                                 '004A99'),
        ('Preliminar',                 '8. Informes Preliminares',                                '4A5568'),
        ('ImpugnacionAdendum',         '9. Respuestas a Impugnación / Adendum',                    '996515'),
    ]

    # --- CUADRO RESUMEN (conteo + UF por clasificación): General y por Área ---
    def construir_tabla_resumen(titulo, df_informes_scope):
        heading_resumen = doc.add_heading(titulo, level=2)
        for run in heading_resumen.runs:
            run.font.color.rgb = RGBColor(0, 51, 102)
            run.font.bold = True
        table_resumen = doc.add_table(rows=2, cols=11)
        table_resumen.style = 'Table Grid'

        def _estilizar_header(cell, texto):
            cell.text = texto
            run = cell.paragraphs[0].runs[0]
            run.font.bold = True
            run.font.color.rgb = RGBColor(255, 255, 255)
            run.font.size = Pt(8)
            cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            shading_elm = parse_xml(r'<w:shd {} w:fill="003366"/>'.format(nsdecls('w')))
            cell._tc.get_or_add_tcPr().append(shading_elm)

        # Encabezado combinado: "Clasificación" ocupa ambas filas; Planificado,
        # Realizado, Dentro de Plan, Fuera de Plan y En Aprobación son título de
        # columna, cada uno con sus subcolumnas Cantidad/Hon (UF) debajo. Realizado es
        # el TOTAL ejecutado (Dentro de Plan + Fuera de Plan + En Aprobación); Dentro/
        # Fuera de Plan se calculan sobre lo Realizado FIRME (sin los "En Aprobación",
        # que ya tienen su propia columna), usando el mismo campo id_mcl_origen que ya
        # usa calcular_conciliacion_mensual, así las tres columnas siempre suman
        # exactamente el Realizado total sin duplicar casos entre ellas. "En
        # Aprobación" (solo aplica a IFL) son informes Realizado cuyo caso todavía no
        # figura Cerrado en el Reporte de Acciones (Base Maestra).
        _estilizar_header(table_resumen.cell(0, 0).merge(table_resumen.cell(1, 0)), 'Clasificación')
        _estilizar_header(table_resumen.cell(0, 1).merge(table_resumen.cell(0, 2)), 'Planificado')
        _estilizar_header(table_resumen.cell(0, 3).merge(table_resumen.cell(0, 4)), 'Realizado')
        _estilizar_header(table_resumen.cell(0, 5).merge(table_resumen.cell(0, 6)), 'Dentro de Plan')
        _estilizar_header(table_resumen.cell(0, 7).merge(table_resumen.cell(0, 8)), 'Fuera de Plan')
        _estilizar_header(table_resumen.cell(0, 9).merge(table_resumen.cell(0, 10)), 'En Aprobación')
        for col in (1, 3, 5, 7, 9):
            _estilizar_header(table_resumen.cell(1, col), 'Cantidad')
            _estilizar_header(table_resumen.cell(1, col + 1), 'Hon (UF)')

        for tipo, titulo_seccion, _color in secciones:
            tipos_match = tipo if isinstance(tipo, tuple) else (tipo,)
            # Si la sección fusiona varios tipo_informe (ej. Ajuste + AnalisisPerdidas),
            # un mismo caso puede tener una fila de cada tipo con distinta 'accion': se
            # deduplica solo por caso (no por accion) para sumarlo una sola vez.
            subset_dedup = ['Ajustador', 'numero_caso'] if len(tipos_match) > 1 else ['Ajustador', 'numero_caso', 'accion']
            df_tipo_resumen = df_informes_scope[df_informes_scope['tipo_informe'].isin(tipos_match)]
            df_tipo_resumen = (
                df_tipo_resumen.sort_values('estado_cumplimiento', ascending=False)
                               .drop_duplicates(subset=subset_dedup, keep='first')
            )
            df_realizado_resumen = df_tipo_resumen[df_tipo_resumen['estado_cumplimiento'] == 'Realizado']

            n_planificado = len(df_tipo_resumen)
            uf_planificado = df_tipo_resumen['honorarios_estimados'].sum()

            if 'IFL' in tipos_match and not df_realizado_resumen.empty:
                cerrado_mask_resumen = df_realizado_resumen['numero_caso'].apply(_caso_cerrado)
                df_realizado_firme = df_realizado_resumen[cerrado_mask_resumen]
                df_en_aprobacion_resumen = df_realizado_resumen[~cerrado_mask_resumen]
            else:
                df_realizado_firme = df_realizado_resumen
                df_en_aprobacion_resumen = df_realizado_resumen.iloc[0:0]

            # Realizado = TOTAL ejecutado (Dentro de Plan + Fuera de Plan + En
            # Aprobación); "En Aprobación" se desglosa aparte, pero ya no se resta de
            # este total.
            n_realizado = len(df_realizado_resumen)
            uf_realizado = df_realizado_resumen['honorarios_estimados'].sum()
            n_en_aprobacion = len(df_en_aprobacion_resumen)
            uf_en_aprobacion = df_en_aprobacion_resumen['honorarios_estimados'].sum()

            # Dentro de Plan / Fuera de Plan se calculan sobre lo Realizado FIRME (sin
            # los "En Aprobación", que ya tienen su propia columna): así las tres
            # columnas suman exactamente el Realizado total sin duplicar casos.
            # Si no hay filas, .apply() sobre una Serie vacía no puede inferir dtype
            # bool, y el ~ posterior produce una máscara "vacía" que al indexar
            # devuelve un DataFrame sin columnas (KeyError al pedir 'honorarios_estimados').
            # Se evita calculando directo 0 en ese caso, sin pasar por la máscara.
            if df_realizado_firme.empty:
                n_dentro_plan = n_fuera_plan = 0
                uf_dentro_plan = uf_fuera_plan = 0.0
            else:
                if 'id_mcl_origen' in df_realizado_firme.columns:
                    dentro_plan_mask = df_realizado_firme['id_mcl_origen'].apply(_campo_valido)
                else:
                    dentro_plan_mask = pd.Series(False, index=df_realizado_firme.index)
                df_dentro_plan_resumen = df_realizado_firme[dentro_plan_mask]
                df_fuera_plan_resumen = df_realizado_firme[~dentro_plan_mask]
                n_dentro_plan = len(df_dentro_plan_resumen)
                uf_dentro_plan = df_dentro_plan_resumen['honorarios_estimados'].sum()
                n_fuera_plan = len(df_fuera_plan_resumen)
                uf_fuera_plan = df_fuera_plan_resumen['honorarios_estimados'].sum()

            row_cells = table_resumen.add_row().cells
            row_cells[0].text = titulo_seccion.split('. ', 1)[-1]
            row_cells[1].text = str(n_planificado)
            row_cells[2].text = f"{uf_planificado:,.2f}"
            row_cells[3].text = str(n_realizado)
            row_cells[4].text = f"{uf_realizado:,.2f}"
            row_cells[5].text = str(n_dentro_plan)
            row_cells[6].text = f"{uf_dentro_plan:,.2f}"
            row_cells[7].text = str(n_fuera_plan)
            row_cells[8].text = f"{uf_fuera_plan:,.2f}"
            row_cells[9].text = str(n_en_aprobacion)
            row_cells[10].text = f"{uf_en_aprobacion:,.2f}"
            for j in range(11):
                if row_cells[j].paragraphs[0].runs:
                    row_cells[j].paragraphs[0].runs[0].font.size = Pt(8)
                if j > 0:
                    row_cells[j].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        doc.add_paragraph('')

    construir_tabla_resumen('Resumen Entregables General', df_informes)
    construir_tabla_resumen('Resumen Entregables Ingeniería', df_informes[df_informes['_area'] == 'Ingeniería'])
    construir_tabla_resumen('Resumen Entregables Equipo Móvil', df_informes[df_informes['_area'] == 'Equipo Móvil'])
    if (df_informes['_area'] == 'Otras / Sin Clasificar').any():
        construir_tabla_resumen('Resumen Entregables Otras / Sin Clasificar', df_informes[df_informes['_area'] == 'Otras / Sin Clasificar'])

    # --- DISTRIBUCIÓN DE ESTADO DEL STOCK — stock vigente completo (no depende del
    # período del reporte), según el Estado / Sub-estado interno de la Base Maestra. ---
    doc.add_heading('Distribución de Estado del Stock', level=1)
    if df_bm.empty:
        doc.add_paragraph('No hay Base Maestra cargada para calcular esta sección.')
        doc.add_paragraph('')
    else:
        col_estado_stock = 'Estado' if 'Estado' in df_bm.columns else (df_bm.columns[18] if len(df_bm.columns) > 18 else None)
        col_div_stock = 'División' if 'División' in df_bm.columns else (df_bm.columns[3] if len(df_bm.columns) > 3 else None)

        if col_estado_stock is None:
            doc.add_paragraph('La Base Maestra no tiene columna de Estado.')
            doc.add_paragraph('')
        else:
            fecha_fuente_txt = fecha_actualizacion_bm
            try:
                fecha_fuente_txt = datetime.strptime(fecha_actualizacion_bm, "%Y-%m-%d %H:%M:%S").strftime("%d/%m/%Y %H:%M")
            except Exception:
                pass
            p_fuente = doc.add_paragraph(
                f"Fuente: Reporte de acciones. Fecha en que se actualizó: {fecha_fuente_txt or 'N/D'}."
            )
            p_fuente.runs[0].font.italic = True
            p_fuente.runs[0].font.size = Pt(9)

            df_vigentes_estado = df_bm[df_bm[col_estado_stock].astype(str).str.strip().str.lower() != 'cerrado'].copy()
            df_vigentes_estado['_hon_uf'] = df_vigentes_estado.iloc[:, 66].apply(limpiar_monto_mcl) if df_vigentes_estado.shape[1] > 66 else 0.0
            df_vigentes_estado['_area_etapa'] = (
                df_vigentes_estado[col_div_stock].apply(clasificar_area) if col_div_stock is not None else 'Otras / Sin Clasificar'
            )

            col_subestado_etapa = 'Sub estado' if 'Sub estado' in df_bm.columns else (df_bm.columns[19] if len(df_bm.columns) > 19 else None)

            def _etiqueta_estado_sub(fila):
                est = str(fila.get(col_estado_stock, '') or '').strip() or 'Sin Estado'
                sub = str(fila.get(col_subestado_etapa, '') or '').strip() if col_subestado_etapa else ''
                return f"{est} — {sub}" if sub else est

            df_vigentes_estado['_estado_sub'] = df_vigentes_estado.apply(_etiqueta_estado_sub, axis=1)

            # Orden y agrupamiento lógico del proceso del caso (confirmado con el equipo),
            # no alfabético ni por cantidad: cada grupo es un encabezado de color con su
            # propio total, y debajo sus sub-estados (sin repetir el nombre del Estado en
            # cada fila). Cada ítem es (texto a mostrar, [combinaciones Estado—Sub-estado
            # que se suman en esa fila]) — una lista de más de una combinación fusiona
            # casos mal etiquetados en el origen bajo una sola fila. "En preparación de
            # despacho" se trata como un paso más dentro de Ajuste, entre "Informe final
            # en preparación" e "Informe Final Completado", aunque en la Base Maestra sea
            # un Estado aparte. "Inspección aprobada" bajo "Solicitud de Antecedentes" es
            # un caso mal etiquetado en el origen (debería estar en Inspección): se funde
            # con la fila "Inspección aprobada" de ese grupo en vez de mostrarse aparte.
            GRUPOS_ESTADO = [
                ('1. Inspección', '5B2C6F', [
                    ('Coordinando inspección', ['Inspección — Coordinando inspección']),
                    ('Inspector asignado', ['Inspección — Inspector asignado']),
                    ('Inspección completada', ['Inspección — Inspección completada']),
                    ('Inspección aprobada', [
                        'Inspección — Inspección aprobada',
                        'Solicitud de Antecedentes — Inspección aprobada',
                    ]),
                ]),
                ('2. Solicitud de Antecedentes', '004A99', [
                    ('Solicitando antecedentes', ['Solicitud de Antecedentes — Solicitando antecedentes']),
                    ('Antecedentes solicitados', ['Solicitud de Antecedentes — Antecedentes solicitados']),
                    ('Antecedentes parcialmente recibidos', ['Solicitud de Antecedentes — Antecedentes parcialmente recibidos']),
                ]),
                ('3. Ajuste', 'A04000', [
                    ('Análisis', ['En ajuste — Análisis']),
                    ('Ajuste completado', ['En ajuste — Ajuste completado']),
                    ('Rechazo completado', ['En ajuste — Rechazo completado']),
                    ('Informe final en progreso', ['En ajuste — Informe final en progreso']),
                    ('Informe final en preparación', ['En ajuste — Informe final en preparación']),
                    ('En preparación de despacho', ['En preparación de despacho — Informe final en preparación']),
                    ('Informe Final Completado', ['En ajuste — Informe final completado']),
                ]),
                ('4. Reabierto por Impugnación', 'D9534F', [
                    ('Addendum en progreso', ['Reabierto por impugnación — Addendum en progreso']),
                ]),
            ]
    
            def construir_tabla_estado(titulo_scope, df_scope):
                heading_estado = doc.add_heading(titulo_scope, level=2)
                for run in heading_estado.runs:
                    run.font.color.rgb = RGBColor(0, 51, 102)
                    run.font.bold = True
    
                if df_scope.empty:
                    doc.add_paragraph('Sin casos vigentes en este alcance.')
                    doc.add_paragraph('')
                    return
    
                total_casos = len(df_scope)
                df_agrupado_estado = (
                    df_scope.groupby('_estado_sub')
                    .agg(cantidad=('_estado_sub', 'size'), hon_uf=('_hon_uf', 'sum'))
                    .reset_index()
                )
                datos_estado = {
                    fila['_estado_sub']: (int(fila['cantidad']), float(fila['hon_uf']))
                    for _, fila in df_agrupado_estado.iterrows()
                }
                max_cantidad = max((c for c, _ in datos_estado.values()), default=0)
    
                def _set_cell_margins(cell, top=90, bottom=90, left=100, right=100):
                    # Márgenes generosos (en twips) para que las filas respiren — por
                    # defecto Word deja muy poco aire arriba/abajo del texto, lo que da
                    # la sensación de tabla apiñada.
                    tcPr = cell._tc.get_or_add_tcPr()
                    tcMar = OxmlElement('w:tcMar')
                    for lado, valor in (('top', top), ('bottom', bottom), ('left', left), ('right', right)):
                        el = OxmlElement(f'w:{lado}')
                        el.set(qn('w:w'), str(valor))
                        el.set(qn('w:type'), 'dxa')
                        tcMar.append(el)
                    tcPr.append(tcMar)
                    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

                def _set_cell_width(cell, ancho):
                    cell.width = ancho
                    tcPr = cell._tc.get_or_add_tcPr()
                    tcW = tcPr.find(qn('w:tcW'))
                    if tcW is None:
                        tcW = OxmlElement('w:tcW')
                        tcPr.append(tcW)
                    tcW.set(qn('w:w'), str(int(ancho.twips)))
                    tcW.set(qn('w:type'), 'dxa')

                # Anchos fijos de las 4 columnas: dejar que Word las auto-ajuste según
                # contenido hacía que el ancho de la columna "%" variara de una fila a
                # otra (según cuánto texto tuviera "Hon (UF)" en esa fila), lo que podía
                # recortar la barra o su etiqueta en algunas filas.
                # El área útil de página con los márgenes por defecto es ~15.24 cm
                # (Carta, márgenes de 3.175 cm); estos anchos suman 14.6 cm para dejar
                # margen y que Word/LibreOffice no tengan que comprimir la tabla (eso
                # fue lo que recortaba la barra y su etiqueta de %).
                ANCHO_COL_SUBESTADO = Cm(6.4)
                ANCHO_COL_CANTIDAD = Cm(1.5)
                ANCHO_COL_PCT = Cm(4.5)
                ANCHO_COL_UF = Cm(2.2)
                ANCHOS_COLUMNAS = [ANCHO_COL_SUBESTADO, ANCHO_COL_CANTIDAD, ANCHO_COL_PCT, ANCHO_COL_UF]

                table_estado = doc.add_table(rows=1, cols=4)
                table_estado.style = 'Table Grid'
                table_estado.autofit = False
                # Fijar el ancho por table.columns (no por celda) es lo que realmente
                # actualiza la grilla de la tabla (tblGrid); fijarlo solo en cada celda
                # dejaba la grilla original y producía anchos inconsistentes entre filas
                # que recortaban la barra y su etiqueta de %.
                for i, ancho in enumerate(ANCHOS_COLUMNAS):
                    table_estado.columns[i].width = ancho
                hdr_cells = table_estado.rows[0].cells
                for i, col_name in enumerate(['Sub-estado', 'Cant.', '%', 'Hon (UF)']):
                    hdr_cells[i].text = col_name
                    run = hdr_cells[i].paragraphs[0].runs[0]
                    run.font.bold = True
                    run.font.color.rgb = RGBColor(255, 255, 255)
                    run.font.size = Pt(9)
                    shading_elm = parse_xml(r'<w:shd {} w:fill="1f2d3d"/>'.format(nsdecls('w')))
                    hdr_cells[i]._tc.get_or_add_tcPr().append(shading_elm)
                    _set_cell_margins(hdr_cells[i])
                    _set_cell_width(hdr_cells[i], ANCHOS_COLUMNAS[i])

                etiquetas_usadas = set()

                def _quitar_bordes(tabla):
                    tblPr = tabla._tbl.tblPr
                    bordes = OxmlElement('w:tblBorders')
                    for lado in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
                        el = OxmlElement(f'w:{lado}')
                        el.set(qn('w:val'), 'nil')
                        bordes.append(el)
                    tblPr.append(bordes)

                def agregar_barra_pct(celda, cantidad, pct, color_hex):
                    # Barra real (riel gris + relleno de color), no caracteres de texto:
                    # una tabla anidada de 3 celdas sin bordes dentro de la celda del %.
                    _set_cell_margins(celda, left=100, right=60)
                    ancho_track = Cm(2.6)
                    ancho_label = Cm(1.4)
                    # Mínimo absoluto (no solo un % de la barra) para el relleno y para
                    # el riel: una celda anidada demasiado angosta (ej. < ~0.15cm) hace
                    # que algunos renderizadores (confirmado con LibreOffice) colapsen
                    # el layout de la fila y se pierda la etiqueta del %.
                    minimo_segmento = 0.35
                    fraccion = (cantidad / max_cantidad) if max_cantidad > 0 else 0.0
                    ancho_relleno_cm = ancho_track.cm * fraccion
                    ancho_relleno_cm = max(ancho_relleno_cm, minimo_segmento)
                    ancho_relleno_cm = min(ancho_relleno_cm, ancho_track.cm - minimo_segmento)
                    ancho_relleno = Cm(ancho_relleno_cm)
                    ancho_resto = Cm(ancho_track.cm - ancho_relleno_cm)

                    tabla_barra = celda.add_table(rows=1, cols=3)
                    tabla_barra.alignment = WD_TABLE_ALIGNMENT.LEFT
                    tabla_barra.autofit = False
                    _quitar_bordes(tabla_barra)
                    celdas_barra = tabla_barra.rows[0].cells

                    fila_barra = tabla_barra.rows[0]._tr.get_or_add_trPr()
                    alto_fila = OxmlElement('w:trHeight')
                    alto_fila.set(qn('w:val'), '220')
                    alto_fila.set(qn('w:hRule'), 'exact')
                    fila_barra.append(alto_fila)

                    _set_cell_width(celdas_barra[0], ancho_relleno)
                    shading_relleno = parse_xml(r'<w:shd {} w:fill="{}"/>'.format(nsdecls('w'), color_hex))
                    celdas_barra[0]._tc.get_or_add_tcPr().append(shading_relleno)

                    _set_cell_width(celdas_barra[1], ancho_resto)
                    shading_track = parse_xml(r'<w:shd {} w:fill="E9ECF1"/>'.format(nsdecls('w')))
                    celdas_barra[1]._tc.get_or_add_tcPr().append(shading_track)

                    _set_cell_width(celdas_barra[2], ancho_label)
                    celdas_barra[2].vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                    run_lbl = celdas_barra[2].paragraphs[0].add_run(f'  {pct:.1f}%')
                    run_lbl.font.size = Pt(9)
                    run_lbl.font.color.rgb = RGBColor(90, 90, 90)

                    # add_table() deja el párrafo vacío original de la celda antes de la
                    # tabla anidada; se quita para que la barra quede centrada (el margen
                    # generoso de la celda contenedora es lo que da el aire alrededor).
                    for p_vacio in celda.paragraphs:
                        if not p_vacio.text:
                            p_vacio._p.getparent().remove(p_vacio._p)
                            break

                def agregar_grupo_estado(nombre_grupo, color_hex, items):
                    # Cada item es (texto a mostrar, [combinaciones que se suman en esa
                    # fila]) — permite fundir en una sola fila más de una combinación
                    # Estado—Sub-estado (ej. un caso mal etiquetado en el origen).
                    sub_presentes = []
                    for texto, labels in items:
                        labels_presentes = [l for l in labels if l in datos_estado]
                        if not labels_presentes:
                            continue
                        cantidad = sum(datos_estado[l][0] for l in labels_presentes)
                        hon_uf = sum(datos_estado[l][1] for l in labels_presentes)
                        etiquetas_usadas.update(labels_presentes)
                        sub_presentes.append((texto, cantidad, hon_uf))
                    if not sub_presentes:
                        return
                    cant_grupo = sum(cantidad for _, cantidad, _ in sub_presentes)
                    uf_grupo = sum(hon_uf for _, _, hon_uf in sub_presentes)
                    pct_grupo = (cant_grupo / total_casos * 100) if total_casos > 0 else 0.0
    
                    fila_grupo = table_estado.add_row().cells
                    for i in range(4):
                        _set_cell_width(fila_grupo[i], ANCHOS_COLUMNAS[i])
                    celda_grupo = fila_grupo[0].merge(fila_grupo[3])
                    celda_grupo.text = f"{nombre_grupo} — {cant_grupo} · {pct_grupo:.1f}% · {uf_grupo:,.2f} UF"
                    run_grupo = celda_grupo.paragraphs[0].runs[0]
                    run_grupo.font.bold = True
                    run_grupo.font.color.rgb = RGBColor(255, 255, 255)
                    run_grupo.font.size = Pt(10)
                    shading_elm = parse_xml(r'<w:shd {} w:fill="{}"/>'.format(nsdecls('w'), color_hex))
                    celda_grupo._tc.get_or_add_tcPr().append(shading_elm)
                    _set_cell_margins(celda_grupo, top=100, bottom=100)

                    for texto, cantidad, hon_uf in sub_presentes:
                        pct = (cantidad / total_casos * 100) if total_casos > 0 else 0.0

                        rc = table_estado.add_row().cells
                        for i in range(4):
                            _set_cell_width(rc[i], ANCHOS_COLUMNAS[i])
                        rc[0].text = texto
                        rc[1].text = str(cantidad)
                        rc[1].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER

                        agregar_barra_pct(rc[2], cantidad, pct, color_hex)

                        rc[3].text = f"{hon_uf:,.2f}"
                        rc[3].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT

                        for j in (0, 1, 3):
                            _set_cell_margins(rc[j])
                            if rc[j].paragraphs[0].runs:
                                rc[j].paragraphs[0].runs[0].font.size = Pt(9)
    
                for nombre_grupo, color_hex, items in GRUPOS_ESTADO:
                    agregar_grupo_estado(nombre_grupo, color_hex, items)
    
                # Combinaciones Estado/Sub-estado que todavía no se agregan a GRUPOS_ESTADO
                # (ej. un sub-estado nuevo): no desaparecen del reporte, se listan al final.
                restantes = [(label, [label]) for label in datos_estado if label not in etiquetas_usadas]
                if restantes:
                    restantes.sort(key=lambda t: datos_estado[t[0]][0], reverse=True)
                    agregar_grupo_estado('5. Otros', '6B7280', restantes)
    
                doc.add_paragraph('')
    
            construir_tabla_estado('General', df_vigentes_estado)
            construir_tabla_estado('Ingeniería', df_vigentes_estado[df_vigentes_estado['_area_etapa'] == 'Ingeniería'])
            construir_tabla_estado('Equipo Móvil', df_vigentes_estado[df_vigentes_estado['_area_etapa'] == 'Equipo Móvil'])

    # --- COBERTURA DE PLANIFICACIÓN vs. STOCK TOTAL — primera hoja del reporte ---
    # Cuánto del stock total de casos vigentes (toda la gerencia) se está planificando
    # en el período para un tipo de informe dado, en cantidad de casos y en Hon (UF).
    def agregar_seccion_cobertura_stock(titulo_seccion_cob, descripcion_cob, tipo_filtro_cob):
        doc.add_heading(titulo_seccion_cob, level=1)
        doc.add_paragraph(descripcion_cob).runs[0].font.italic = True

        if df_bm.empty:
            doc.add_paragraph('No hay Base Maestra cargada para calcular esta sección.')
            doc.add_paragraph('')
            return

        col_estado_stock = 'Estado' if 'Estado' in df_bm.columns else (df_bm.columns[18] if len(df_bm.columns) > 18 else None)
        col_div_stock = 'División' if 'División' in df_bm.columns else (df_bm.columns[3] if len(df_bm.columns) > 3 else None)

        if col_estado_stock is None:
            doc.add_paragraph('La Base Maestra no tiene columna de Estado.')
            doc.add_paragraph('')
            return

        df_vigentes = df_bm[df_bm[col_estado_stock].astype(str).str.strip().str.lower() != 'cerrado'].copy()
        df_vigentes['_hon_uf'] = df_vigentes.iloc[:, 66].apply(limpiar_monto_mcl) if df_vigentes.shape[1] > 66 else 0.0
        df_vigentes['_area_stock'] = (
            df_vigentes[col_div_stock].apply(clasificar_area) if col_div_stock is not None else 'Otras / Sin Clasificar'
        )

        col_caso_stock = 'Número de caso' if 'Número de caso' in df_bm.columns else df_bm.columns[0]
        casos_vigentes_cob = set(df_vigentes[col_caso_stock].astype(str).str.strip())

        df_tipo_planificado = df_informes[df_informes['tipo_informe'] == tipo_filtro_cob]
        # El numerador debe ser un subconjunto del denominador (stock vigente): si un caso
        # se planificó pero ya no está vigente (se cerró, o salió de la Base Maestra), no
        # debe seguir contando aquí o la cobertura puede superar el 100%.
        df_tipo_planificado = df_tipo_planificado[
            df_tipo_planificado['numero_caso'].astype(str).str.strip().isin(casos_vigentes_cob)
        ]
        df_tipo_planificado = (
            df_tipo_planificado.sort_values('estado_cumplimiento', ascending=False)
                                .drop_duplicates(subset=['numero_caso'], keep='first')
        )

        def _metricas_cobertura(area_filtro):
            if area_filtro is None:
                df_stock_scope = df_vigentes
                df_planif_scope = df_tipo_planificado
            else:
                df_stock_scope = df_vigentes[df_vigentes['_area_stock'] == area_filtro]
                df_planif_scope = df_tipo_planificado[df_tipo_planificado['_area'] == area_filtro]
            n_stock = len(df_stock_scope)
            uf_stock = float(df_stock_scope['_hon_uf'].sum())
            n_planif = len(df_planif_scope)
            uf_planif = float(df_planif_scope['honorarios_estimados'].sum())
            pct_cant = (n_planif / n_stock * 100) if n_stock > 0 else 0.0
            pct_uf = (uf_planif / uf_stock * 100) if uf_stock > 0 else 0.0
            return n_stock, uf_stock, n_planif, uf_planif, pct_cant, pct_uf

        def agregar_fila_gauges(titulo_area, n_stock, uf_stock, n_planif, uf_planif, pct_cant, pct_uf):
            doc.add_heading(titulo_area, level=2)
            tabla_g = doc.add_table(rows=1, cols=2)
            for idx, (pct, etiqueta) in enumerate([(pct_cant, 'Cobertura Cantidad'), (pct_uf, 'Cobertura Hon (UF)')]):
                celda = tabla_g.rows[0].cells[idx]
                img_buf = crear_gauge_imagen(pct, etiqueta)
                celda.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
                celda.paragraphs[0].add_run().add_picture(img_buf, width=Cm(6))
            p_detalle = doc.add_paragraph()
            p_detalle.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run_detalle = p_detalle.add_run(
                f"Cantidad: {n_planif} de {n_stock} casos vigentes   ·   "
                f"Honorarios: {uf_planif:,.2f} / {uf_stock:,.2f} UF"
            )
            run_detalle.font.size = Pt(9)
            run_detalle.font.color.rgb = RGBColor(90, 90, 90)
            doc.add_paragraph('')

        for titulo_area, area_filtro in [('General', None), ('Ingeniería', 'Ingeniería'), ('Equipo Móvil', 'Equipo Móvil')]:
            n_stock, uf_stock, n_planif, uf_planif, pct_cant, pct_uf = _metricas_cobertura(area_filtro)
            if n_stock == 0:
                continue
            agregar_fila_gauges(titulo_area, n_stock, uf_stock, n_planif, uf_planif, pct_cant, pct_uf)

    etiqueta_periodo_cob = 'del Mes' if tipo_periodo == 'Mensual' else 'de la Semana'
    agregar_seccion_cobertura_stock(
        f'Cobertura de Planificación {etiqueta_periodo_cob} — Ajustes',
        f'Del stock total de casos vigentes (no Cerrados) de la Base Maestra, cuánto se está '
        f'planificando {"este mes" if tipo_periodo == "Mensual" else "esta semana"} para Ajuste (revisión de cobertura).',
        'Ajuste'
    )
    if tipo_periodo == "Mensual":
        agregar_seccion_cobertura_stock(
            'Cobertura de Planificación del Mes — Informes Finales de Liquidación (IFL)',
            'Del stock total de casos vigentes (no Cerrados) de la Base Maestra, cuánto se está '
            'planificando este mes para Informe Final de Liquidación.',
            'IFL'
        )

    columnas_tabla = ['Ajustador', 'N° Caso', 'Nickname', 'Asegurado', 'Corredora', 'Compañía de Seguros', 'Honorarios (UF)']

    def agregar_tabla_entregables(doc, df_sub, color_header, mostrar_dias_asignacion=False):
        cols_locales = columnas_tabla + (['Días desde Asignación', 'Estado'] if mostrar_dias_asignacion else [])
        table = doc.add_table(rows=1, cols=len(cols_locales))
        table.style = 'Table Grid'
        hdr_cells = table.rows[0].cells
        for i, col_name in enumerate(cols_locales):
            hdr_cells[i].text = col_name
            run = hdr_cells[i].paragraphs[0].runs[0]
            run.font.bold = True
            run.font.color.rgb = RGBColor(255, 255, 255)
            run.font.size = Pt(8)
            shading_elm = parse_xml(r'<w:shd {} w:fill="{}"/>'.format(nsdecls('w'), color_header))
            hdr_cells[i]._tc.get_or_add_tcPr().append(shading_elm)

        for _, row in df_sub.drop_duplicates(subset=['Ajustador', 'numero_caso', 'accion']).iterrows():
            num_caso = str(row.get('numero_caso', '')).strip()
            datos_m = dict_maestro.get(num_caso, {'corredora': 'N/D', 'aseguradora': 'N/D'})
            row_cells = table.add_row().cells

            # Ajustador destacado en azul oscuro y negrita
            row_cells[0].text = str(row.get('Ajustador', ''))
            run_aj = row_cells[0].paragraphs[0].runs[0]
            run_aj.font.bold = True
            run_aj.font.color.rgb = RGBColor(0, 51, 102)
            run_aj.font.size = Pt(8)

            row_cells[1].text = num_caso
            row_cells[2].text = truncar_texto(row.get('Nick Name', ''))
            row_cells[3].text = str(row.get('asegurado', ''))
            row_cells[4].text = truncar_texto(datos_m['corredora'])
            row_cells[5].text = datos_m['aseguradora']

            try:
                hon = float(row.get('honorarios_estimados', 0.0))
                row_cells[6].text = f"{hon:,.2f}"
            except Exception:
                row_cells[6].text = "0.00"

            for j in range(1, len(cols_locales)):
                if row_cells[j].paragraphs[0].runs:
                    row_cells[j].paragraphs[0].runs[0].font.size = Pt(8)

            if mostrar_dias_asignacion:
                dias = dict_dias_asignacion.get(num_caso)
                row_cells[7].text = str(dias) if dias is not None else 'N/D'
                # Vencido por defecto: más de 7 días sin Preliminar.
                row_cells[8].text = 'Vencido' if (dias is not None and dias > 7) else 'Pendiente'
                for j in (7, 8):
                    if row_cells[j].paragraphs[0].runs:
                        row_cells[j].paragraphs[0].runs[0].font.size = Pt(8)

                # Verde: 0-5 días | Amarillo: 6 días | Rojo: 7+ días
                if dias is None:
                    fill_fila = None
                elif dias <= 5:
                    fill_fila = 'C6EFCE'
                elif dias == 6:
                    fill_fila = 'FFEB9C'
                else:
                    fill_fila = 'FFC7CE'

                if fill_fila:
                    for celda in row_cells:
                        shading_fila = parse_xml(r'<w:shd {} w:fill="{}"/>'.format(nsdecls('w'), fill_fila))
                        celda._tc.get_or_add_tcPr().append(shading_fila)


    # --- SECCIÓN: CASOS NUEVOS DE LA SEMANA (por Fecha de Creación en Base Maestra) ---
    df_casos_nuevos = pd.DataFrame()
    df_sin_preliminar = pd.DataFrame()
    if not df_bm.empty:
        col_caso_n = 'Número de caso' if 'Número de caso' in df_bm.columns else df_bm.columns[0]
        col_div_n  = 'División' if 'División' in df_bm.columns else df_bm.columns[3]
        col_nick_n = 'Nickname' if 'Nickname' in df_bm.columns else df_bm.columns[2]
        col_corr_n = 'Corredora' if 'Corredora' in df_bm.columns else df_bm.columns[7]
        col_aj_n   = 'Ajustador senior' if 'Ajustador senior' in df_bm.columns else df_bm.columns[9]
        col_aseg_n = 'Asegurado' if 'Asegurado' in df_bm.columns else df_bm.columns[11]
        col_creado = 'Creado en' if 'Creado en' in df_bm.columns else (df_bm.columns[20] if len(df_bm.columns) > 20 else None)
        col_estado_n     = 'Estado' if 'Estado' in df_bm.columns else (df_bm.columns[18] if len(df_bm.columns) > 18 else None)
        col_subestado_n  = 'Sub estado' if 'Sub estado' in df_bm.columns else (df_bm.columns[19] if len(df_bm.columns) > 19 else None)
        col_aseguradora_n = 'Compañía de seguros' if 'Compañía de seguros' in df_bm.columns else (df_bm.columns[6] if len(df_bm.columns) > 6 else None)
        col_preliminar_n  = 'Informe inicial completado' if 'Informe inicial completado' in df_bm.columns else (df_bm.columns[44] if len(df_bm.columns) > 44 else None)
        col_asignacion_n  = 'Fecha de asignación' if 'Fecha de asignación' in df_bm.columns else (df_bm.columns[23] if len(df_bm.columns) > 23 else None)

        if col_creado is not None:
            df_bm_n = df_bm.copy()
            df_bm_n['_fecha_creacion'] = df_bm_n[col_creado].apply(parsear_fecha_flexible)
            df_bm_n['_division'] = df_bm_n[col_div_n].apply(lambda x: str(x).strip() or 'Sin División Asignada')

            # Días desde asignación por caso, calculados respecto a hoy (no se usa el
            # valor "Días desde asignación" de la Base Maestra porque queda desactualizado
            # entre la exportación del Excel y la generación de este reporte).
            if col_asignacion_n is not None:
                hoy_ref = datetime.now(pytz.timezone('America/Santiago')).date()
                df_bm_n['_fecha_asignacion'] = df_bm_n[col_asignacion_n].apply(parsear_fecha_flexible)
                # zip() en vez de .iterrows(): con .iterrows() pandas arma una Series por
                # fila mezclando todas las columnas, y si '_fecha_asignacion' viene None en
                # alguna fila junto con columnas numéricas, ese None se vuelve NaN (float) y
                # "(hoy_ref - _fa)" revienta con TypeError.
                for _num, _fa in zip(df_bm_n[col_caso_n].astype(str).str.strip(), df_bm_n['_fecha_asignacion']):
                    if _num and _fa is not None:
                        dict_dias_asignacion[_num] = (hoy_ref - _fa).days

            if dias_semana_target:
                fecha_ini, fecha_fin = min(dias_semana_target), max(dias_semana_target)
                df_casos_nuevos = df_bm_n[
                    df_bm_n['_fecha_creacion'].notna() &
                    (df_bm_n['_fecha_creacion'] >= fecha_ini) &
                    (df_bm_n['_fecha_creacion'] <= fecha_fin)
                ].copy()

            # Sin Informe Preliminar: TODOS los casos vigentes (no Cerrados), sin
            # importar cuándo se crearon, no solo los nuevos de la semana.
            if col_estado_n is not None and col_preliminar_n is not None:
                df_sin_preliminar = df_bm_n[
                    (df_bm_n[col_estado_n].astype(str).str.strip().str.lower() != 'cerrado') &
                    (~df_bm_n[col_preliminar_n].apply(es_si))
                ].copy()

    doc.add_page_break()
    doc.add_heading(f"1. Casos Nuevos {'del Mes' if tipo_periodo == 'Mensual' else 'de la Semana'}", level=1)
    if not df_casos_nuevos.empty:
        headers_cn = ['Ajustador', 'N° Caso', 'Nickname', 'Asegurado', 'Corredora', 'Fecha de Creación']

        orden_divisiones_cn = sorted(df_casos_nuevos['_division'].unique(), key=lambda d: (indice_area(d), d))
        for division in orden_divisiones_cn:
            df_div = df_casos_nuevos[df_casos_nuevos['_division'] == division]
            doc.add_heading(f'{division} ({len(df_div)})', level=2)

            table_cn = doc.add_table(rows=1, cols=len(headers_cn))
            table_cn.style = 'Table Grid'
            hdr_cells = table_cn.rows[0].cells
            for i, col_name in enumerate(headers_cn):
                hdr_cells[i].text = col_name
                run = hdr_cells[i].paragraphs[0].runs[0]
                run.font.bold = True
                run.font.color.rgb = RGBColor(255, 255, 255)
                run.font.size = Pt(8)
                shading_elm = parse_xml(r'<w:shd {} w:fill="6C3483"/>'.format(nsdecls('w')))
                hdr_cells[i]._tc.get_or_add_tcPr().append(shading_elm)

            for _, row in df_div.sort_values('_fecha_creacion').iterrows():
                row_cells = table_cn.add_row().cells
                row_cells[0].text = str(row.get(col_aj_n, ''))
                run_aj = row_cells[0].paragraphs[0].runs[0]
                run_aj.font.bold = True
                run_aj.font.color.rgb = RGBColor(0, 51, 102)
                run_aj.font.size = Pt(8)
                row_cells[1].text = str(row.get(col_caso_n, ''))
                row_cells[2].text = truncar_texto(row.get(col_nick_n, ''))
                row_cells[3].text = str(row.get(col_aseg_n, ''))
                row_cells[4].text = truncar_texto(row.get(col_corr_n, ''))
                fecha_c = row.get('_fecha_creacion')
                row_cells[5].text = fecha_c.strftime('%d/%m/%Y') if fecha_c else ''
                for j in range(1, len(headers_cn)):
                    if row_cells[j].paragraphs[0].runs:
                        row_cells[j].paragraphs[0].runs[0].font.size = Pt(8)
            doc.add_paragraph('')
    else:
        doc.add_paragraph('No se registraron casos nuevos en este período.')
        doc.add_paragraph('')

    if tipo_periodo != "Mensual":
        doc.add_page_break()
        doc.add_heading('2. Casos sin Informe Preliminar', level=1)
        if not df_sin_preliminar.empty:
            observaciones_sp = load_observaciones_sin_preliminar()
            headers_sp = ['Ajustador', 'N° Caso', 'Nickname', 'Asegurado', 'Aseguradora', 'Estado / Sub-estado', 'Fecha de Creación', 'Días desde Asignación', 'Estado Preliminar', 'Observaciones']
            doc.add_paragraph('Color según días desde la fecha de asignación: Verde = 0-5 días · Amarillo = 6 días · Rojo = 7 días o más. Vencido = más de 7 días sin Preliminar.').runs[0].font.italic = True

            # Las divisiones se agrupan por Área (Ingeniería, luego Equipo Móvil, luego el
            # resto) y, dentro de cada Área, por su caso más antiguo (no alfabéticamente),
            # para que la sección se lea de más antiguo a más nuevo de principio a fin.
            orden_divisiones = (
                df_sin_preliminar.groupby('_division')['_fecha_creacion']
                .apply(lambda s: min((d for d in s if d is not None), default=None))
                .sort_values(na_position='last').index.tolist()
            )
            orden_divisiones.sort(key=lambda d: indice_area(d))
            for division in orden_divisiones:
                df_div = df_sin_preliminar[df_sin_preliminar['_division'] == division]
                doc.add_heading(f'{division} ({len(df_div)})', level=2)

                table_sp = doc.add_table(rows=1, cols=len(headers_sp))
                table_sp.style = 'Table Grid'
                hdr_cells = table_sp.rows[0].cells
                for i, col_name in enumerate(headers_sp):
                    hdr_cells[i].text = col_name
                    run = hdr_cells[i].paragraphs[0].runs[0]
                    run.font.bold = True
                    run.font.color.rgb = RGBColor(255, 255, 255)
                    run.font.size = Pt(8)
                    shading_elm = parse_xml(r'<w:shd {} w:fill="C0392B"/>'.format(nsdecls('w')))
                    hdr_cells[i]._tc.get_or_add_tcPr().append(shading_elm)

                for idx, row in df_div.sort_values('_fecha_creacion').iterrows():
                    num_caso_sp = str(row.get(col_caso_n, '')).strip()
                    dias_sp = dict_dias_asignacion.get(num_caso_sp)

                    row_cells = table_sp.add_row().cells
                    row_cells[0].text = str(row.get(col_aj_n, ''))
                    run_aj = row_cells[0].paragraphs[0].runs[0]
                    run_aj.font.bold = True
                    run_aj.font.color.rgb = RGBColor(0, 51, 102)
                    run_aj.font.size = Pt(8)
                    row_cells[1].text = num_caso_sp
                    row_cells[2].text = truncar_texto(row.get(col_nick_n, ''))
                    row_cells[3].text = str(row.get(col_aseg_n, ''))
                    row_cells[4].text = str(row.get(col_aseguradora_n, '')) if col_aseguradora_n else ''
                    estado_txt = str(row.get(col_estado_n, '')) if col_estado_n else ''
                    subestado_txt = str(row.get(col_subestado_n, '')) if col_subestado_n else ''
                    row_cells[5].text = f"{estado_txt} / {subestado_txt}" if subestado_txt else estado_txt
                    # .loc directo (no row.get): .iterrows() arma una Series por fila mezclando
                    # todas las columnas y puede convertir un '_fecha_creacion' None en NaN
                    # (float) si otras columnas de esa fila son numéricas.
                    fecha_c = df_div.loc[idx, '_fecha_creacion']
                    row_cells[6].text = fecha_c.strftime('%d/%m/%Y') if fecha_c else ''
                    row_cells[7].text = str(dias_sp) if dias_sp is not None else 'N/D'
                    # Vencido por defecto: más de 7 días sin Preliminar.
                    row_cells[8].text = 'Vencido' if (dias_sp is not None and dias_sp > 7) else 'Pendiente'
                    row_cells[9].text = observaciones_sp.get(num_caso_sp, {}).get('observacion', '')
                    for j in range(1, len(headers_sp)):
                        if row_cells[j].paragraphs[0].runs:
                            row_cells[j].paragraphs[0].runs[0].font.size = Pt(8)

                    # Verde: 0-5 días | Amarillo: 6 días | Rojo: 7+ días
                    if dias_sp is None:
                        fill_fila_sp = None
                    elif dias_sp <= 5:
                        fill_fila_sp = 'C6EFCE'
                    elif dias_sp == 6:
                        fill_fila_sp = 'FFEB9C'
                    else:
                        fill_fila_sp = 'FFC7CE'

                    if fill_fila_sp:
                        for celda in row_cells:
                            shading_fila_sp = parse_xml(r'<w:shd {} w:fill="{}"/>'.format(nsdecls('w'), fill_fila_sp))
                            celda._tc.get_or_add_tcPr().append(shading_fila_sp)
                doc.add_paragraph('')
        else:
            doc.add_paragraph('Todos los casos vigentes cuentan con Informe Preliminar.')
            doc.add_paragraph('')

    hay_datos = False
    for tipo, titulo_seccion, color in secciones:
        tipos_match = tipo if isinstance(tipo, tuple) else (tipo,)
        df_tipo = df_informes[df_informes['tipo_informe'].isin(tipos_match)]
        if df_tipo.empty:
            continue

        hay_datos = True
        doc.add_page_break()
        doc.add_heading(titulo_seccion, level=1)

        # Un mismo caso+acción puede tener varias filas (ej. rango de fechas de
        # varios días); si alguna quedó "Realizado", el caso cuenta como entregado
        # y no debe aparecer también como No Entregado. Si la sección fusiona varios
        # tipo_informe, el caso tampoco debe contarse dos veces por tener una fila
        # de cada tipo: se deduplica por caso, no por accion.
        subset_dedup = ['Ajustador', 'numero_caso'] if len(tipos_match) > 1 else ['Ajustador', 'numero_caso', 'accion']
        df_tipo_dedup = (
            df_tipo.sort_values('estado_cumplimiento', ascending=False)
                   .drop_duplicates(subset=subset_dedup, keep='first')
        )

        # Área primero (Ingeniería, luego Equipo Móvil, luego el resto); dentro de
        # cada Área, Entregados y No Entregados — así quedan todas las tablas de
        # Ingeniería juntas y después todas las de Equipo Móvil.
        areas_presentes = [a for a in ORDEN_AREAS if (df_tipo_dedup['_area'] == a).any()]
        for area in areas_presentes:
            df_area = df_tipo_dedup[df_tipo_dedup['_area'] == area]
            doc.add_heading(area, level=2)

            df_entregados    = df_area[df_area['estado_cumplimiento'] == 'Realizado']
            df_no_entregados = df_area[df_area['estado_cumplimiento'] != 'Realizado']

            # Para IFL: un informe Realizado cuyo caso todavía no figura Cerrado en el
            # Reporte de Acciones no es un Entregado firme todavía — queda "En
            # Aprobación", a mitad de camino entre Entregado y No Entregado.
            if 'IFL' in tipos_match and not df_entregados.empty:
                cerrado_mask_det = df_entregados['numero_caso'].apply(_caso_cerrado)
                df_en_aprobacion = df_entregados[~cerrado_mask_det]
                df_entregados = df_entregados[cerrado_mask_det]
            else:
                df_en_aprobacion = df_entregados.iloc[0:0]

            doc.add_heading(f'Entregados ({len(df_entregados)})', level=3)
            if not df_entregados.empty:
                agregar_tabla_entregables(doc, df_entregados, color)
            else:
                doc.add_paragraph('Sin entregables realizados en este período.')
            doc.add_paragraph('')

            if 'IFL' in tipos_match:
                doc.add_heading(f'En Aprobación ({len(df_en_aprobacion)})', level=3)
                if not df_en_aprobacion.empty:
                    agregar_tabla_entregables(doc, df_en_aprobacion, 'F0AD4E')
                else:
                    doc.add_paragraph('Sin informes en aprobación en este período.')
                doc.add_paragraph('')

            doc.add_heading(f'No Entregados ({len(df_no_entregados)})', level=3)
            if not df_no_entregados.empty:
                agregar_tabla_entregables(doc, df_no_entregados, 'D9534F')
            else:
                doc.add_paragraph('Todos los entregables de esta categoría fueron realizados.')
            doc.add_paragraph('')

    if not hay_datos:
        doc.add_paragraph('No se registraron entregables de Informes en el período seleccionado.')

    # --- CARGA DE TRABAJO POR AJUSTADOR: mismo esquema del Resumen de Entregables
    # (Planificado/Realizado, Cantidad + Hon UF, por cada tipo de informe), pero
    # segmentado por Ajustador en vez de por Área. ---
    doc.add_page_break()
    doc.add_heading('10. Carga de Trabajo por Ajustador', level=1)
    ajustadores_presentes = sorted(
        a for a in df_informes['Ajustador'].astype(str).str.strip().unique() if a
    )
    if ajustadores_presentes:
        for ajustador in ajustadores_presentes:
            construir_tabla_resumen(ajustador, df_informes[df_informes['Ajustador'] == ajustador])
    else:
        doc.add_paragraph('No se registraron entregables de Informes en el período seleccionado.')

    # --- ANEXO: CUMPLIMIENTO DEL PLAN MENSUAL POR AJUSTADOR (solo Mensual) — mide el
    # compromiso personal de cada ajustador con su propio Plan Mensual (lo comprometido/
    # cumplido en ese plan, versus lo ejecutado fuera de él). Reutiliza
    # calcular_conciliacion_mensual(), la misma función que usa la vista en vivo del
    # Planificador Mensual, para que ambos muestren siempre los mismos números. No es
    # comparable en forma directa con los totales IFL/Ajustes/Otros WIP de las secciones
    # anteriores: solo incluye a los ajustadores que registraron un Plan Mensual para
    # este período, y el desglose Dentro/Fuera de Plan por categoría ya vive en la
    # tabla "Resumen Entregables" de más arriba. ---
    if tipo_periodo == "Mensual":
        doc.add_page_break()
        doc.add_heading('11. Anexo: Cumplimiento del Plan Mensual por Ajustador', level=1)
        doc.add_paragraph(
            'Honorarios (UF) de lo comprometido y cumplido en el Plan Mensual de cada ajustador, '
            'versus lo ejecutado en la semana sobre casos que nunca estuvieron en ese plan ("Fuera '
            'del Plan"). Solo incluye a los ajustadores con Plan Mensual registrado en este período, '
            'por lo que no se concilia en forma directa con los totales de la sección "Resumen '
            'Entregables" anterior. Se desagrega además por MCL para distinguir los casos de Mayor '
            'Complejidad y Monto de los demás.'
        ).runs[0].font.italic = True

        col_aj_flujo = 'Ajustador senior' if 'Ajustador senior' in df_bm.columns else (df_bm.columns[9] if df_bm.shape[1] > 9 else None)
        ajustadores_flujo = sorted(df_bm[col_aj_flujo].dropna().unique()) if (not df_bm.empty and col_aj_flujo is not None) else []
        primer_dia_mes = dias_semana_target[0] if dias_semana_target else None
        target_month_id_flujo = f"{primer_dia_mes.year}_{primer_dia_mes.month:02d}" if primer_dia_mes else None

        filas_conciliacion = (
            calcular_conciliacion_mensual(ajustadores_flujo, target_month_id_flujo, df_week)
            if (ajustadores_flujo and target_month_id_flujo) else []
        )

        if filas_conciliacion:
            headers_flujo = ['Ajustador', 'Plan Realizado (UF)', 'Fuera del Plan (UF)', 'Fuera del Plan — MCL (UF)', 'Flujo Total del Mes (UF)']
            table_flujo = doc.add_table(rows=1, cols=len(headers_flujo))
            table_flujo.style = 'Table Grid'
            hdr_cells = table_flujo.rows[0].cells
            for i, col_name in enumerate(headers_flujo):
                hdr_cells[i].text = col_name
                run = hdr_cells[i].paragraphs[0].runs[0]
                run.font.bold = True
                run.font.color.rgb = RGBColor(255, 255, 255)
                run.font.size = Pt(8)
                shading_elm = parse_xml(r'<w:shd {} w:fill="003366"/>'.format(nsdecls('w')))
                hdr_cells[i]._tc.get_or_add_tcPr().append(shading_elm)

            for fila in sorted(filas_conciliacion, key=lambda f: f['Ajustador']):
                row_cells = table_flujo.add_row().cells
                row_cells[0].text = str(fila['Ajustador'])
                row_cells[1].text = f"{fila['Plan Realizado (UF)']:,.2f}"
                row_cells[2].text = f"{fila['Fuera del Plan (UF)']:,.2f}"
                row_cells[3].text = f"{fila['Fuera del Plan — MCL (UF)']:,.2f}"
                row_cells[4].text = f"{fila['Flujo Total del Mes (UF)']:,.2f}"
                for j in range(len(headers_flujo)):
                    if row_cells[j].paragraphs[0].runs:
                        row_cells[j].paragraphs[0].runs[0].font.size = Pt(8)
                    if j > 0:
                        row_cells[j].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            doc.add_paragraph('')

            tot_plan = sum(f['Plan Realizado (UF)'] for f in filas_conciliacion)
            tot_fuera = sum(f['Fuera del Plan (UF)'] for f in filas_conciliacion)
            tot_fuera_mcl = sum(f['Fuera del Plan — MCL (UF)'] for f in filas_conciliacion)
            tot_flujo = sum(f['Flujo Total del Mes (UF)'] for f in filas_conciliacion)
            p_tot = doc.add_paragraph(
                f"Totales: Plan Realizado {tot_plan:,.2f} UF  ·  Fuera del Plan {tot_fuera:,.2f} UF "
                f"(de los cuales MCL {tot_fuera_mcl:,.2f} UF)  ·  Flujo Total del Mes {tot_flujo:,.2f} UF"
            )
            p_tot.runs[0].font.bold = True
            p_tot.runs[0].font.size = Pt(9)
        else:
            doc.add_paragraph('No hay Planes Mensuales registrados para este período.')

    buffer = io.BytesIO()
    doc.save(buffer)
    return buffer.getvalue()


# ---------------------------------------------------------
# BLOQUE 4.6.1: REPORTE DE PRELIMINARES PENDIENTES (WORD)
# VERSIÓN: 1.0.0
# ---------------------------------------------------------
def generar_reporte_preliminares_pendientes_word():
    import io
    import os
    import json
    import pandas as pd
    import pytz
    from docx import Document
    from docx.shared import Pt, Inches, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.enum.section import WD_ORIENT
    from docx.oxml.ns import nsdecls
    from docx.oxml import parse_xml


    def truncar_texto(texto, max_len=28):
        s = str(texto or '').strip()
        return s if len(s) <= max_len else s[:max_len - 1].rstrip() + '…'

    df_bm = pd.DataFrame()
    filepath_bm = os.path.join(PERSISTENCE_DIR, "BASE_MAESTRA.json")
    if os.path.exists(filepath_bm):
        try:
            with open(filepath_bm, 'r', encoding='utf-8') as f:
                datos_bm = json.load(f)
                df_bm = pd.DataFrame(datos_bm['data'])
        except Exception:
            pass

    hoy = datetime.now(pytz.timezone('America/Santiago')).date()

    doc = Document()
    agregar_logo_word(doc)

    # Horizontal: con 11 columnas en la tabla, el ancho de una página vertical
    # deja los datos demasiado apretados.
    section = doc.sections[0]
    section.orientation = WD_ORIENT.LANDSCAPE
    section.page_width, section.page_height = section.page_height, section.page_width
    section.left_margin   = Inches(0.5)
    section.right_margin  = Inches(0.5)
    section.top_margin    = Inches(0.6)
    section.bottom_margin = Inches(0.6)

    doc.add_heading('Reporte de Preliminares Pendientes', 0)
    doc.add_paragraph(f'Generado el: {hoy.strftime("%d/%m/%Y")} | Casos vigentes sin Informe Preliminar completado.').runs[0].font.italic = True

    if df_bm.empty:
        doc.add_paragraph('No hay Base Maestra cargada para generar este reporte.')
        buffer = io.BytesIO()
        doc.save(buffer)
        return buffer.getvalue()

    col_caso_n   = 'Número de caso' if 'Número de caso' in df_bm.columns else df_bm.columns[0]
    col_div_n    = 'División' if 'División' in df_bm.columns else df_bm.columns[3]
    col_nick_n   = 'Nickname' if 'Nickname' in df_bm.columns else df_bm.columns[2]
    col_aj_n     = 'Ajustador senior' if 'Ajustador senior' in df_bm.columns else df_bm.columns[9]
    col_aseg_n   = 'Asegurado' if 'Asegurado' in df_bm.columns else df_bm.columns[11]
    col_creado   = 'Creado en' if 'Creado en' in df_bm.columns else (df_bm.columns[20] if len(df_bm.columns) > 20 else None)
    col_estado_n = 'Estado' if 'Estado' in df_bm.columns else (df_bm.columns[18] if len(df_bm.columns) > 18 else None)
    col_subestado_n   = 'Sub estado' if 'Sub estado' in df_bm.columns else (df_bm.columns[19] if len(df_bm.columns) > 19 else None)
    col_aseguradora_n = 'Compañía de seguros' if 'Compañía de seguros' in df_bm.columns else (df_bm.columns[6] if len(df_bm.columns) > 6 else None)
    col_preliminar_n  = 'Informe inicial completado' if 'Informe inicial completado' in df_bm.columns else (df_bm.columns[44] if len(df_bm.columns) > 44 else None)
    col_asignacion_n  = 'Fecha de asignación' if 'Fecha de asignación' in df_bm.columns else (df_bm.columns[23] if len(df_bm.columns) > 23 else None)
    # Columnas de inspección (reporte de acciones): AI=Fecha agendada, AJ=Fecha de
    # inspección, AL=Inspección completada (letras de columna del Excel origen).
    col_fecha_agendada_n  = 'Fecha agendada' if 'Fecha agendada' in df_bm.columns else (df_bm.columns[34] if len(df_bm.columns) > 34 else None)
    col_fecha_inspeccion_n = 'Fecha de inspección' if 'Fecha de inspección' in df_bm.columns else (df_bm.columns[35] if len(df_bm.columns) > 35 else None)
    col_insp_completada_n  = 'Inspección completada' if 'Inspección completada' in df_bm.columns else (df_bm.columns[37] if len(df_bm.columns) > 37 else None)

    if col_creado is None or col_estado_n is None or col_preliminar_n is None:
        doc.add_paragraph('La Base Maestra no tiene las columnas necesarias (Creado en / Estado / Informe inicial completado).')
        buffer = io.BytesIO()
        doc.save(buffer)
        return buffer.getvalue()

    df_bm_n = df_bm.copy()
    df_bm_n['_fecha_creacion'] = df_bm_n[col_creado].apply(parsear_fecha_flexible)
    df_bm_n['_division'] = df_bm_n[col_div_n].apply(lambda x: str(x).strip() or 'Sin División Asignada')

    dict_dias_asignacion = {}
    if col_asignacion_n is not None:
        df_bm_n['_fecha_asignacion'] = df_bm_n[col_asignacion_n].apply(parsear_fecha_flexible)
        for _num, _fa in zip(df_bm_n[col_caso_n].astype(str).str.strip(), df_bm_n['_fecha_asignacion']):
            if _num and _fa is not None:
                dict_dias_asignacion[_num] = (hoy - _fa).days

    df_sin_preliminar = df_bm_n[
        (df_bm_n[col_estado_n].astype(str).str.strip().str.lower() != 'cerrado') &
        (~df_bm_n[col_preliminar_n].apply(es_si))
    ].copy()

    def resolver_inspeccion(row):
        completada = (
            col_insp_completada_n is not None and
            es_si(row.get(col_insp_completada_n, ''))
        )
        if completada:
            fecha = parsear_fecha_flexible(row.get(col_fecha_inspeccion_n)) if col_fecha_inspeccion_n else None
            texto = fecha.strftime('%d/%m/%Y') if fecha else 'Sin fecha'
            return texto, True
        fecha_agendada = parsear_fecha_flexible(row.get(col_fecha_agendada_n)) if col_fecha_agendada_n else None
        if fecha_agendada:
            return fecha_agendada.strftime('%d/%m/%Y'), False
        return 'Sin agendar', False

    if df_sin_preliminar.empty:
        doc.add_paragraph('Todos los casos vigentes cuentan con Informe Preliminar.')
        buffer = io.BytesIO()
        doc.save(buffer)
        return buffer.getvalue()

    observaciones_sp = load_observaciones_sin_preliminar()
    headers_sp = ['Ajustador', 'N° Caso', 'Nickname', 'Asegurado', 'Aseguradora', 'Estado / Sub-estado', 'Fecha de Creación', 'Días desde Asignación', 'Estado Preliminar', 'Fecha de Inspección', 'Observaciones']
    # Anchos en pulgadas (total ~9.0" usable en horizontal con márgenes 0.5")
    col_widths_sp = [0.9, 0.6, 0.8, 0.9, 0.8, 0.9, 0.7, 0.6, 0.7, 0.8, 1.3]
    doc.add_paragraph('Color según días desde la fecha de asignación: Verde = 0-5 días · Amarillo = 6 días · Rojo = 7 días o más. Vencido = más de 7 días sin Preliminar. Fecha de Inspección: verde y negrita si ya fue realizada, rojo si está agendada o si aún no se agenda.').runs[0].font.italic = True

    orden_divisiones = (
        df_sin_preliminar.groupby('_division')['_fecha_creacion']
        .apply(lambda s: min((d for d in s if d is not None), default=None))
        .sort_values(na_position='last').index.tolist()
    )
    orden_divisiones.sort(key=lambda d: indice_area(d))
    for division in orden_divisiones:
        df_div = df_sin_preliminar[df_sin_preliminar['_division'] == division]
        doc.add_heading(f'{division} ({len(df_div)})', level=2)

        table_sp = doc.add_table(rows=1, cols=len(headers_sp))
        table_sp.style = 'Table Grid'
        hdr_cells = table_sp.rows[0].cells
        for i, col_name in enumerate(headers_sp):
            hdr_cells[i].text = col_name
            hdr_cells[i].width = Inches(col_widths_sp[i])
            run = hdr_cells[i].paragraphs[0].runs[0]
            run.font.bold = True
            run.font.color.rgb = RGBColor(255, 255, 255)
            run.font.size = Pt(8)
            shading_elm = parse_xml(r'<w:shd {} w:fill="C0392B"/>'.format(nsdecls('w')))
            hdr_cells[i]._tc.get_or_add_tcPr().append(shading_elm)

        for idx, row in df_div.sort_values('_fecha_creacion').iterrows():
            num_caso_sp = str(row.get(col_caso_n, '')).strip()
            dias_sp = dict_dias_asignacion.get(num_caso_sp)

            row_cells = table_sp.add_row().cells
            for i in range(len(headers_sp)):
                row_cells[i].width = Inches(col_widths_sp[i])
            row_cells[0].text = str(row.get(col_aj_n, ''))
            run_aj = row_cells[0].paragraphs[0].runs[0]
            run_aj.font.bold = True
            run_aj.font.color.rgb = RGBColor(0, 51, 102)
            run_aj.font.size = Pt(8)
            row_cells[1].text = num_caso_sp
            row_cells[2].text = truncar_texto(row.get(col_nick_n, ''))
            row_cells[3].text = str(row.get(col_aseg_n, ''))
            row_cells[4].text = str(row.get(col_aseguradora_n, '')) if col_aseguradora_n else ''
            estado_txt = str(row.get(col_estado_n, '')) if col_estado_n else ''
            subestado_txt = str(row.get(col_subestado_n, '')) if col_subestado_n else ''
            row_cells[5].text = f"{estado_txt} / {subestado_txt}" if subestado_txt else estado_txt
            # .loc directo (no row.get): .iterrows() arma una Series por fila mezclando
            # todas las columnas y puede convertir un '_fecha_creacion' None en NaN
            # (float) si otras columnas de esa fila son numéricas.
            fecha_c = df_div.loc[idx, '_fecha_creacion']
            row_cells[6].text = fecha_c.strftime('%d/%m/%Y') if fecha_c else ''
            row_cells[7].text = str(dias_sp) if dias_sp is not None else 'N/D'
            # Vencido por defecto: más de 7 días sin Preliminar.
            row_cells[8].text = 'Vencido' if (dias_sp is not None and dias_sp > 7) else 'Pendiente'

            texto_insp, insp_realizada = resolver_inspeccion(row)
            row_cells[9].text = texto_insp
            run_insp = row_cells[9].paragraphs[0].runs[0]
            run_insp.font.color.rgb = RGBColor(0x21, 0x73, 0x46) if insp_realizada else RGBColor(0xD9, 0x53, 0x4F)
            run_insp.font.bold = insp_realizada

            row_cells[10].text = observaciones_sp.get(num_caso_sp, {}).get('observacion', '')
            for j in range(1, len(headers_sp)):
                if row_cells[j].paragraphs[0].runs:
                    row_cells[j].paragraphs[0].runs[0].font.size = Pt(8)

            # Verde: 0-5 días | Amarillo: 6 días | Rojo: 7+ días
            if dias_sp is None:
                fill_fila_sp = None
            elif dias_sp <= 5:
                fill_fila_sp = 'C6EFCE'
            elif dias_sp == 6:
                fill_fila_sp = 'FFEB9C'
            else:
                fill_fila_sp = 'FFC7CE'

            if fill_fila_sp:
                for celda in row_cells:
                    shading_fila_sp = parse_xml(r'<w:shd {} w:fill="{}"/>'.format(nsdecls('w'), fill_fila_sp))
                    celda._tc.get_or_add_tcPr().append(shading_fila_sp)
        doc.add_paragraph('')

    buffer = io.BytesIO()
    doc.save(buffer)
    return buffer.getvalue()


# ---------------------------------------------------------
# BLOQUE 4.7: REPORTE DE CASOS SIN MOVIMIENTO (WORD)
# VERSIÓN: 1.0.0
# ---------------------------------------------------------
def generar_reporte_sin_movimiento_word(df_raw):
    import io
    import os
    import json
    import pandas as pd
    import pytz
    from datetime import datetime, timedelta
    from docx import Document
    from docx.shared import Pt, RGBColor, Inches
    from docx.oxml.ns import nsdecls, qn
    from docx.oxml import parse_xml
    from docx.enum.section import WD_ORIENT

    tz_chile = pytz.timezone('America/Santiago')
    hoy = datetime.now(tz_chile).date()
    limite_21 = hoy - timedelta(days=21)

    # --- Carga silenciosa de Base Maestra ---
    df_bm = pd.DataFrame()
    filepath_bm = os.path.join(PERSISTENCE_DIR, "BASE_MAESTRA.json")
    if os.path.exists(filepath_bm):
        try:
            with open(filepath_bm, 'r', encoding='utf-8') as f:
                datos_bm = json.load(f)
                df_bm = pd.DataFrame(datos_bm['data'])
        except Exception:
            pass

    if df_bm.empty:
        return None, "No se encontró la Base Maestra. Suba el archivo antes de generar este reporte."

    # --- Casos con actividad reciente en el histórico de planificaciones ---
    casos_con_actividad = set()
    if not df_raw.empty:
        df_ejecutados = df_raw[df_raw['estado_cumplimiento'] == 'Realizado'].copy()
        df_ejecutados['fecha_ej'] = pd.to_datetime(df_ejecutados.get('fecha_ejecucion', pd.Series(dtype=str)), errors='coerce').dt.date
        df_recientes = df_ejecutados[df_ejecutados['fecha_ej'] >= limite_21]
        casos_con_actividad = set(df_recientes['numero_caso'].astype(str).str.strip().unique())

    # --- Filtrar casos vigentes de la Base Maestra ---
    col_estado = 'Estado' if 'Estado' in df_bm.columns else df_bm.columns[18]
    col_caso   = 'Número de caso' if 'Número de caso' in df_bm.columns else df_bm.columns[0]
    col_ultmov = 'Último movimiento' if 'Último movimiento' in df_bm.columns else df_bm.columns[70]
    col_cont   = 'Contenido último movimiento' if 'Contenido último movimiento' in df_bm.columns else df_bm.columns[71]
    col_aj     = 'Ajustador senior' if 'Ajustador senior' in df_bm.columns else df_bm.columns[9]
    col_nick   = 'Nickname' if 'Nickname' in df_bm.columns else df_bm.columns[2]
    col_aseg   = 'Asegurado' if 'Asegurado' in df_bm.columns else df_bm.columns[11]
    col_corr   = 'Corredora' if 'Corredora' in df_bm.columns else df_bm.columns[7]
    col_cia    = 'Compañía de seguros' if 'Compañía de seguros' in df_bm.columns else df_bm.columns[6]

    df_vigentes = df_bm[df_bm[col_estado].astype(str).str.strip().str.lower() != 'cerrado'].copy()

    # --- Calcular días sin movimiento desde Base Maestra ---
    df_vigentes['_fecha_mov'] = df_vigentes[col_ultmov].apply(parsear_fecha_flexible)
    df_vigentes['_dias_sin_mov'] = df_vigentes['_fecha_mov'].apply(
        lambda f: (hoy - f).days if (f is not None and not pd.isnull(f)) else 9999
    )

    # --- Filtro: más de 21 días en Base Maestra Y sin actividad en histórico ---
    df_sin_mov = df_vigentes[
        (df_vigentes['_dias_sin_mov'] > 21) &
        (~df_vigentes[col_caso].astype(str).str.strip().isin(casos_con_actividad))
    ].copy()

    df_sin_mov = df_sin_mov.sort_values(by='_dias_sin_mov', ascending=False)

    # --- Clasificar MCL vs < 5000 UF ---
    df_sin_mov['_es_mcl'] = df_sin_mov.apply(lambda x: calcular_tramo_mcl(x)[1], axis=1)
    df_mcl      = df_sin_mov[df_sin_mov['_es_mcl'] == True]
    df_menores  = df_sin_mov[df_sin_mov['_es_mcl'] == False]

    # --- Generar Word ---
    doc = Document()
    agregar_logo_word(doc, ancho_cm=3.0)

    # Orientación horizontal
    section = doc.sections[0]
    section.orientation = WD_ORIENT.LANDSCAPE
    section.page_width, section.page_height = section.page_height, section.page_width
    section.left_margin   = Inches(0.6)
    section.right_margin  = Inches(0.6)
    section.top_margin    = Inches(0.6)
    section.bottom_margin = Inches(0.6)

    doc.add_heading(f'Reporte de Casos Sin Movimiento (> 21 días)', 0)
    doc.add_paragraph(f'Generado el: {hoy.strftime("%d/%m/%Y")} | Casos vigentes sin actividad registrada en los últimos 21 días.')

    columnas_tabla = ['Ajustador', 'N° Caso', 'Nickname', 'Asegurado', 'Corredora', 'Compañía de Seguros', 'Último Movimiento', 'Días sin actividad', 'Contenido Último Movimiento']
    # Anchos en pulgadas (total ~9.7" usable en horizontal con márgenes 0.6")
    col_widths = [1.2, 0.8, 0.8, 1.2, 1.0, 1.2, 0.9, 0.7, 2.6]

    def agregar_tabla_sin_mov(doc, df_sec, color_header):
        table = doc.add_table(rows=1, cols=len(columnas_tabla))
        table.style = 'Table Grid'
        hdr_cells = table.rows[0].cells
        for i, col_name in enumerate(columnas_tabla):
            hdr_cells[i].text = col_name
            hdr_cells[i].width = Inches(col_widths[i])
            run = hdr_cells[i].paragraphs[0].runs[0]
            run.font.bold = True
            run.font.color.rgb = RGBColor(255, 255, 255)
            run.font.size = Pt(8)
            shading_elm = parse_xml(r'<w:shd {} w:fill="{}"/>'.format(nsdecls('w'), color_header))
            hdr_cells[i]._tc.get_or_add_tcPr().append(shading_elm)

        for _, row in df_sec.iterrows():
            row_cells = table.add_row().cells
            for i in range(len(columnas_tabla)):
                row_cells[i].width = Inches(col_widths[i])

            row_cells[0].text = str(row.get(col_aj, ''))
            run_aj = row_cells[0].paragraphs[0].runs[0]
            run_aj.font.bold = True
            run_aj.font.color.rgb = RGBColor(0, 51, 102)
            run_aj.font.size = Pt(8)

            row_cells[1].text = str(row.get(col_caso, ''))
            row_cells[2].text = str(row.get(col_nick, ''))
            row_cells[3].text = str(row.get(col_aseg, ''))
            row_cells[4].text = str(row.get(col_corr, ''))
            row_cells[5].text = str(row.get(col_cia, ''))

            fecha_mov = row.get('_fecha_mov')
            row_cells[6].text = fecha_mov.strftime('%d/%m/%Y') if (fecha_mov is not None and not pd.isnull(fecha_mov)) else 'Sin registro'
            dias = row.get('_dias_sin_mov', 9999)
            row_cells[7].text = 'Sin registro' if dias == 9999 else str(dias)
            row_cells[8].text = str(row.get(col_cont, ''))[:300]

            for j in range(1, len(columnas_tabla)):
                if row_cells[j].paragraphs[0].runs:
                    row_cells[j].paragraphs[0].runs[0].font.size = Pt(8)

    # Sección 1: MCL
    doc.add_heading(f'1. Casos MCL sin movimiento ({len(df_mcl)} casos)', level=1)
    if not df_mcl.empty:
        agregar_tabla_sin_mov(doc, df_mcl, 'D9534F')
    else:
        doc.add_paragraph('No hay casos MCL sin movimiento en este período.')
    doc.add_paragraph('')

    # Sección 2: < 5000 UF
    doc.add_page_break()
    doc.add_heading(f'2. Casos < 5.000 UF sin movimiento ({len(df_menores)} casos)', level=1)
    if not df_menores.empty:
        agregar_tabla_sin_mov(doc, df_menores, '004A99')
    else:
        doc.add_paragraph('No hay casos < 5.000 UF sin movimiento en este período.')

    buffer = io.BytesIO()
    doc.save(buffer)
    return buffer.getvalue(), None


# ---------------------------------------------------------
# BLOQUE 4.8: GENERADOR DE PPTX POR AJUSTADOR
# ---------------------------------------------------------
def generar_zip_pptx_equipo(df_week, df_raw, ajustadores_validos, target_week_id, week_id_obj):
    import io
    import os
    import json
    import zipfile
    import pytz
    import numpy as np
    import matplotlib
    matplotlib.use('Agg')
    import matplotlib.pyplot as plt
    import matplotlib.patches as patches
    import pandas as pd
    from datetime import datetime, timedelta
    from pptx import Presentation
    from pptx.util import Inches, Pt
    from pptx.dml.color import RGBColor
    from pptx.enum.text import PP_ALIGN

    tz_chile = pytz.timezone('America/Santiago')
    hoy = datetime.now(tz_chile).date()

    # ── Colores (alineados a la Plantilla Corporativa JPV · Logo Fondo Blanco) ──
    C_NAVY       = RGBColor(0x1B, 0x2A, 0x4B)  # navy de marca (header de contenido, títulos, tablas)
    C_NAVY_COVER = RGBColor(0x11, 0x1D, 0x37)  # navy oscuro de fondo en Portada/Cierre
    C_TEAL       = RGBColor(0x10, 0xAA, 0x9E)  # acento teal (divisor, regla, eyebrow)
    C_TEAL_DARK  = RGBColor(0x0D, 0x73, 0x77)  # teal del footer
    C_TEAL_LIGHT = RGBColor(0x9F, 0xD8, 0xD3)  # teal claro (subtítulo Portada/Cierre)
    C_SLATE_LT   = RGBColor(0xC7, 0xD0, 0xDA)  # gris-azulado claro (descripción Portada)
    C_MUTED_BLUE = RGBColor(0x8F, 0xA0, 0xB5)  # gris-azulado apagado (tagline Portada/Cierre)
    C_NAVY2   = RGBColor(0, 74, 153)
    C_GOLD    = RGBColor(184, 148, 60)
    C_CORAL   = RGBColor(201, 64, 64)
    C_AMBER   = RGBColor(122, 72, 0)
    C_DARKRED = RGBColor(74, 16, 16)
    C_GREEN   = RGBColor(30, 125, 58)
    C_WHITE   = RGBColor(255, 255, 255)
    C_STEEL   = RGBColor(238, 242, 247)
    C_TEXT    = RGBColor(26, 38, 53)
    C_MID     = RGBColor(74, 93, 110)
    C_SUB     = RGBColor(122, 143, 160)
    C_LTGREEN = RGBColor(227, 245, 233)
    C_ALTAMB  = RGBColor(253, 248, 240)
    C_ALTRED  = RGBColor(253, 242, 242)

    MAX_ROWS = 14  # máximo de filas por tabla para evitar desborde

    # ── Remapeo vertical de la zona de contenido ──
    # El header/footer de la Plantilla Corporativa son más altos que los antiguos (header
    # 0.58"→1.04", footer 0.3"→0.4"), así que la zona de contenido disponible se reduce.
    # En vez de reescribir cada coordenada Y de cada slide a mano, rect()/txt()/tabla()/pill()
    # remapean automáticamente (afín, preserva proporciones) cualquier Y/alto definido en la
    # zona antigua (0.58"-7.2") a la zona nueva (1.12"-7.05"). Portada y Cierre son a página
    # completa y no usan esta zona, por eso pasan remap=False.
    _OLD_TOP, _OLD_BOTTOM = 0.58, 7.2
    _NEW_TOP, _NEW_BOTTOM = 1.12, 7.05
    _ESCALA_Y = (_NEW_BOTTOM - _NEW_TOP) / (_OLD_BOTTOM - _OLD_TOP)

    def _ry(y):
        return _NEW_TOP + (y - _OLD_TOP) * _ESCALA_Y

    def _rh(h):
        return h * _ESCALA_Y

    # ── Cargar Base Maestra para casos sin movimiento ──
    df_bm = pd.DataFrame()
    col_aj_bm = col_caso_bm = col_nick_bm = col_aseg_bm = col_corr_bm = col_ultmov_bm = col_cont_bm = col_estado_bm = None
    filepath_bm = os.path.join(PERSISTENCE_DIR, "BASE_MAESTRA.json")
    if os.path.exists(filepath_bm):
        try:
            with open(filepath_bm, 'r', encoding='utf-8') as f:
                datos_bm = json.load(f)
                df_bm = pd.DataFrame(datos_bm['data'])
        except Exception:
            pass

    df_sin_mov_global = pd.DataFrame()
    if not df_bm.empty:
        col_estado_bm = 'Estado'            if 'Estado'                      in df_bm.columns else df_bm.columns[18]
        col_caso_bm   = 'Número de caso'    if 'Número de caso'              in df_bm.columns else df_bm.columns[0]
        col_ultmov_bm = 'Último movimiento' if 'Último movimiento'           in df_bm.columns else df_bm.columns[70]
        col_cont_bm   = 'Contenido último movimiento' if 'Contenido último movimiento' in df_bm.columns else df_bm.columns[71]
        col_aj_bm     = 'Ajustador senior'  if 'Ajustador senior'            in df_bm.columns else df_bm.columns[9]
        col_nick_bm   = 'Nickname'          if 'Nickname'                    in df_bm.columns else df_bm.columns[2]
        col_aseg_bm   = 'Asegurado'         if 'Asegurado'                   in df_bm.columns else df_bm.columns[11]
        col_corr_bm   = 'Corredora'         if 'Corredora'                   in df_bm.columns else df_bm.columns[7]

        limite_21 = hoy - timedelta(days=21)
        df_vigentes = df_bm[df_bm[col_estado_bm].astype(str).str.strip().str.lower() != 'cerrado'].copy()
        df_vigentes['_fecha_mov'] = df_vigentes[col_ultmov_bm].apply(parsear_fecha_flexible)
        df_vigentes['_dias_sin_mov'] = df_vigentes['_fecha_mov'].apply(
            lambda f: (hoy - f).days if (f is not None and not pd.isnull(f)) else 9999
        )
        # Igual que en generar_reporte_sin_movimiento_word: se usa df_raw (histórico de
        # TODAS las semanas), no solo df_week (la semana actual). Con df_week, un caso
        # con actividad real hace 10 días pero sin ninguna tarea comprometida en ESTA
        # semana aparecía igual como "sin movimiento" aquí, aunque en el Word -que sí
        # mira el histórico completo- correctamente no apareciera.
        casos_act = set()
        if not df_raw.empty:
            df_ej = df_raw[df_raw['estado_cumplimiento'] == 'Realizado'].copy()
            df_ej['_fej'] = pd.to_datetime(df_ej.get('fecha_ejecucion', pd.Series(dtype=str)), errors='coerce').dt.date
            casos_act = set(df_ej[df_ej['_fej'] >= limite_21]['numero_caso'].astype(str).str.strip().unique())
        df_sin_mov_global = df_vigentes[
            (df_vigentes['_dias_sin_mov'] > 21) &
            (~df_vigentes[col_caso_bm].astype(str).str.strip().isin(casos_act))
        ].copy()
        df_sin_mov_global['_es_mcl'] = df_sin_mov_global.apply(lambda x: calcular_tramo_mcl(x)[1], axis=1)

    # ── Helpers de diapositiva ──
    def new_prs():
        prs = Presentation()
        prs.slide_width  = Inches(13.33)
        prs.slide_height = Inches(7.5)
        return prs

    def blank(prs):
        return prs.slides.add_slide(prs.slide_layouts[6])

    def rect(sl, x, y, w, h, fill=None, line=None, line_w=0.5, remap=True):
        if remap:
            y, h = _ry(y), _rh(h)
        shp = sl.shapes.add_shape(1, Inches(x), Inches(y), Inches(w), Inches(h))
        if fill:
            shp.fill.solid(); shp.fill.fore_color.rgb = fill
        else:
            shp.fill.background()
        if line:
            shp.line.color.rgb = line; shp.line.width = Pt(line_w)
        else:
            shp.line.fill.background()
        return shp

    def txt(sl, text, x, y, w, h, size=11, bold=False, color=None, align=PP_ALIGN.LEFT, italic=False, remap=True):
        if remap:
            y, h = _ry(y), _rh(h)
        txb = sl.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tf = txb.text_frame; tf.word_wrap = True
        p = tf.paragraphs[0]; p.alignment = align
        run = p.add_run(); run.text = str(text)
        run.font.size = Pt(size); run.font.bold = bold; run.font.italic = italic
        if color: run.font.color.rgb = color
        return txb

    BASE_DIR = os.path.dirname(os.path.abspath(__file__))
    LOGO_PLANTILLA_PATH = os.path.join(BASE_DIR, 'Logo JPV Plantilla.png')  # JPV · Sedgwick Alliance (plantilla corporativa)

    # Geometría del header de contenido tomada de la Plantilla Corporativa JPV (layout "3 Contenido")
    _HDR_H = 1.0
    _LOGO_BOX_W = 3.2
    _LOGO_IMG_X, _LOGO_IMG_Y, _LOGO_IMG_W = 0.4, 0.26, 2.4

    def header(sl, title, bg):
        """Header de contenido con el patrón de la Plantilla Corporativa JPV: caja de logo
        con fondo blanco a la izquierda, divisor teal, título en blanco, regla teal al pie."""
        rect(sl, 0, 0, 13.33, _HDR_H, fill=bg, remap=False)
        rect(sl, 0, 0, _LOGO_BOX_W, _HDR_H, fill=C_WHITE, remap=False)
        if os.path.exists(LOGO_PLANTILLA_PATH):
            sl.shapes.add_picture(LOGO_PLANTILLA_PATH, Inches(_LOGO_IMG_X), Inches(_LOGO_IMG_Y), width=Inches(_LOGO_IMG_W))
        rect(sl, _LOGO_BOX_W, 0, 0.04, _HDR_H, fill=C_TEAL, remap=False)
        txt(sl, title, _LOGO_BOX_W + 0.3, 0.26, 9.4, 0.48, size=17, bold=True, color=C_WHITE, remap=False)
        rect(sl, 0, _HDR_H, 13.33, 0.04, fill=C_TEAL, remap=False)

    def footer(sl, page, total, meta=''):
        rect(sl, 0, 7.1, 13.33, 0.4, fill=C_TEAL_DARK, remap=False)
        txt(sl, 'JPV ASOCIADOS  ·  SEDGWICK ALLIANCE', 0.5, 7.21, 4.2, 0.28, size=9, color=C_WHITE, remap=False)
        if meta:
            txt(sl, meta, 4.8, 7.21, 6.9, 0.28, size=8, color=C_WHITE, align=PP_ALIGN.CENTER, remap=False)
        txt(sl, f'{page} / {total}', 12.0, 7.21, 1.1, 0.28, size=8, color=C_WHITE, align=PP_ALIGN.RIGHT, remap=False)

    def logo_slide(sl):
        pass  # ahora el logo va integrado en header()

    def pill(sl, label, val, sub_lbl, x, y, val_color=C_NAVY, w=3.0, h=1.1):
        rect(sl, x, y, w, h, fill=C_STEEL)
        txt(sl, label,    x+0.1, y+0.07, w-0.2, 0.22, size=7.5, bold=True, color=C_SUB,    align=PP_ALIGN.CENTER)
        txt(sl, str(val), x,     y+0.29, w,      0.5,  size=26,  bold=True, color=val_color, align=PP_ALIGN.CENTER)
        txt(sl, sub_lbl,  x+0.1, y+0.82, w-0.2, 0.2,  size=7.5,            color=C_SUB,    align=PP_ALIGN.CENTER)

    # FIX 1: solo ancho → altura proporcional automática (evita deformación)
    def gauge_img(value, title):
        valor = min(max(float(value), 0), 100)
        fig, ax = plt.subplots(figsize=(5.0, 3.1))
        fig.patch.set_facecolor('#EEF2F7'); ax.set_facecolor('#EEF2F7')
        ctr, r, wd = (0, 0), 1.0, 0.28
        for s, e, c in [(90, 180, '#D9534F'), (36, 90, '#F0AD4E'), (0, 36, '#28A745')]:
            ax.add_patch(patches.Wedge(ctr, r, s, e, width=wd, facecolor=c, edgecolor='none'))
        ang = 180 - (valor * 1.8)
        theta = np.linspace(np.radians(180), np.radians(ang), 100)
        rl = r - wd / 2
        ax.plot(rl * np.cos(theta), rl * np.sin(theta), color='#1A2635', linewidth=6, solid_capstyle='round')
        ax.text(0, 0.18, f"{valor:.1f}%", ha='center', va='center', fontsize=24, fontweight='bold', color='#1A2635')
        ax.text(0, 1.22, title, ha='center', va='center', fontsize=14, color='#003366', fontweight='bold')
        ax.set_xlim(-1.3, 1.3); ax.set_ylim(-0.1, 1.38); ax.axis('off')
        buf = io.BytesIO()
        plt.savefig(buf, format='png', dpi=150, bbox_inches='tight', facecolor='#EEF2F7')
        plt.close(fig); buf.seek(0)
        return buf

    def pie_planificado_img(pct_plan, pct_no_plan, title):
        fig, ax = plt.subplots(figsize=(5.0, 3.1))
        fig.patch.set_facecolor('#EEF2F7')
        if pct_plan + pct_no_plan > 0:
            sizes = [pct_plan, pct_no_plan]
            labels = [f'Planificado\n{pct_plan:.1f}%', f'No Planificado\n{pct_no_plan:.1f}%']
            colors = ['#28A745', '#D9534F']
        else:
            sizes, labels, colors = [1], ['Sin datos'], ['#CCCCCC']
        ax.pie(
            sizes, labels=labels, colors=colors, startangle=90,
            textprops={'fontsize': 10, 'fontweight': 'bold', 'color': '#1A2635'},
            wedgeprops={'edgecolor': '#EEF2F7', 'linewidth': 2}
        )
        ax.set_title(title, fontsize=14, color='#003366', fontweight='bold', pad=12)
        ax.axis('equal')
        buf = io.BytesIO()
        plt.savefig(buf, format='png', dpi=150, bbox_inches='tight', facecolor='#EEF2F7')
        plt.close(fig); buf.seek(0)
        return buf

    # FIX 3: cap MAX_ROWS para evitar desborde de tabla fuera de la slide
    def truncar_rows(rows, max_r=MAX_ROWS):
        if len(rows) <= max_r:
            return rows
        extra = len(rows) - (max_r - 1)
        return rows[:max_r - 1] + [('...',) + ('',) * (len(rows[0]) - 2) + (f'(+ {extra} más)',)]

    def tabla(sl, headers, rows, x, y, w, h, hdr_color, alt_color=C_STEEL, col_widths=None, remap=True):
        if not rows:
            return
        rows = truncar_rows(rows)
        if remap:
            y, h = _ry(y), _rh(h)
        tbl_sh = sl.shapes.add_table(len(rows) + 1, len(headers), Inches(x), Inches(y), Inches(w), Inches(h))
        tbl = tbl_sh.table
        if col_widths:
            for i, cw in enumerate(col_widths):
                tbl.columns[i].width = Inches(cw)
        for i, hdr in enumerate(headers):
            c = tbl.cell(0, i); c.text = hdr
            c.fill.solid(); c.fill.fore_color.rgb = hdr_color
            p = c.text_frame.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
            run = p.runs[0] if p.runs else p.add_run()
            run.font.bold = True; run.font.color.rgb = C_WHITE; run.font.size = Pt(8)
        for ri, row_data in enumerate(rows):
            bg = alt_color if ri % 2 == 1 else C_WHITE
            for ci, val in enumerate(row_data):
                c = tbl.cell(ri + 1, ci); c.text = str(val) if val is not None else ''
                c.fill.solid(); c.fill.fore_color.rgb = bg
                p = c.text_frame.paragraphs[0]
                run = p.runs[0] if p.runs else p.add_run()
                run.font.size = Pt(8); run.font.color.rgb = C_TEXT

    def empty_state(sl, mensaje, submensaje=''):
        rect(sl, 3.8, 2.4, 5.7, 2.4, fill=C_LTGREEN)
        txt(sl, '✅', 6.2, 2.6, 1.0, 0.7, size=30, align=PP_ALIGN.CENTER)
        txt(sl, mensaje, 3.9, 3.35, 5.5, 0.55, size=13, bold=True, color=C_GREEN, align=PP_ALIGN.CENTER)
        if submensaje:
            txt(sl, submensaje, 4.0, 3.95, 5.3, 0.45, size=10, color=C_MID, align=PP_ALIGN.CENTER, italic=True)

    def no_plan_state(sl):
        rect(sl, 3.8, 2.4, 5.7, 2.4, fill=C_STEEL)
        txt(sl, '📋', 6.2, 2.6, 1.0, 0.7, size=30, align=PP_ALIGN.CENTER)
        txt(sl, 'Sin plan registrado esta semana', 3.9, 3.35, 5.5, 0.55, size=13, bold=True, color=C_MID, align=PP_ALIGN.CENTER)
        txt(sl, 'El ajustador no registró tareas programadas en este período.', 4.0, 3.95, 5.3, 0.45, size=10, color=C_SUB, align=PP_ALIGN.CENTER, italic=True)

    def get_nick(row):
        return str(row.get('Nick Name', row.get('nick_name', row.get('Nickname', '')))).strip()[:20]

    def get_hon(row):
        try:
            return f"{float(row.get('honorarios_estimados', 0)):,.2f}"
        except Exception:
            return '—'

    # ── Construir ZIP ──
    zip_buf = io.BytesIO()
    TOTAL = 7

    with zipfile.ZipFile(zip_buf, 'w', zipfile.ZIP_DEFLATED) as zf:
        for ajustador in ajustadores_validos:
            df_aj = df_week[
                df_week['Ajustador'].astype(str).str.strip().str.lower() == str(ajustador).strip().lower()
            ].copy()
            df_aj_real = df_aj[df_aj['estado_cumplimiento'] == 'Realizado'] if not df_aj.empty else pd.DataFrame()

            # Casos sin movimiento de este ajustador
            df_sm = pd.DataFrame()
            if not df_sin_mov_global.empty and col_aj_bm:
                df_sm = df_sin_mov_global[
                    df_sin_mov_global[col_aj_bm].astype(str).str.strip().str.lower() == str(ajustador).strip().lower()
                ].copy().sort_values('_dias_sin_mov', ascending=False)

            prs = new_prs()
            meta = f'{ajustador} · {target_week_id}'

            # ── Slide 1: Portada (layout "1 Portada" de la Plantilla Corporativa JPV) ──
            sl = blank(prs)
            rect(sl, 0, 0, 13.33, 7.5, fill=C_NAVY_COVER, remap=False)
            rect(sl, 0, 0, 13.33, 0.06, fill=C_TEAL, remap=False)
            rect(sl, 0.52, 0.46, 3.759, 1.0, fill=C_WHITE, remap=False)
            if os.path.exists(LOGO_PLANTILLA_PATH):
                sl.shapes.add_picture(LOGO_PLANTILLA_PATH, Inches(0.7), Inches(0.62), width=Inches(3.4))
            txt(sl, 'GERENCIA DE LIQUIDACIÓN  ·  SEMANA PASADA', 0.7, 2.0, 11.0, 0.4, size=13, bold=True, color=C_TEAL, remap=False)
            txt(sl, str(ajustador), 0.65, 2.5, 11.6, 1.1, size=44, bold=True, color=C_WHITE, remap=False)
            txt(sl, 'Ajustador Senior de Seguros', 0.7, 3.6, 10.5, 0.6, size=21, color=C_TEAL_LIGHT, remap=False)
            rect(sl, 0.7, 5.7, 1.2, 0.02, fill=C_TEAL, remap=False)
            txt(sl, f'Semana  {target_week_id}', 0.7, 5.9, 10.0, 0.38, size=13, bold=True, color=C_WHITE, remap=False)
            txt(sl, f'Generado el  {hoy.strftime("%d/%m/%Y")}  ·  Planificador Semanal JPV', 0.7, 6.28, 10.0, 0.35, size=11, color=C_MUTED_BLUE, remap=False)

            # ── Slide 2: Financiero ──
            # FIX 2: tablas detalle en cada panel para eliminar espacio en blanco
            sl = blank(prs)
            header(sl, '💰 Resultado Financiero de la Semana', C_NAVY)
            footer(sl, 2, TOTAL, meta)
            df_ifl_dedup, df_wip_dedup = calcular_caja_wip(df_aj_real)
            uf_caja  = df_ifl_dedup['honorarios_estimados'].sum() if not df_aj_real.empty else 0.0
            uf_wip   = df_wip_dedup['honorarios_estimados'].sum() if not df_aj_real.empty else 0.0
            n_ifl    = len(df_ifl_dedup) if not df_aj_real.empty else 0

            # Panel CAJA (izquierda)
            rect(sl, 0.3, 0.75, 6.3, 6.2, fill=C_STEEL)
            rect(sl, 0.3, 0.75, 6.3, 0.07, fill=C_NAVY2)
            txt(sl, 'FACTURACIÓN LOGRADA · CAJA', 0.55, 0.95, 5.8, 0.28, size=8.5, bold=True, color=C_MID)
            txt(sl, f'{uf_caja:,.2f}', 0.45, 1.28, 6.0, 1.1, size=44, bold=False, color=C_NAVY)
            txt(sl, 'Unidades de Fomento', 0.55, 2.32, 5.8, 0.25, size=9, color=C_SUB)
            txt(sl, f'{n_ifl} informe(s) cerrado(s)', 0.55, 2.62, 5.8, 0.25, size=9, color=C_MID)
            # Tabla IFL ordenada mayor a menor
            df_ifl = df_ifl_dedup.copy() if not df_aj_real.empty else pd.DataFrame()
            if not df_ifl.empty:
                df_ifl = df_ifl.sort_values('honorarios_estimados', ascending=False)
                rows_ifl = [(str(r.get('numero_caso', '')), get_nick(r), str(r.get('asegurado', ''))[:28], f"{float(r.get('honorarios_estimados', 0)):,.2f}") for _, r in df_ifl.iterrows()]
                rows_ifl = truncar_rows(rows_ifl, 8)
                n_ifl_rows = len(rows_ifl)
                tbl_h_ifl = min(n_ifl_rows * 0.38 + 0.38, 3.2)
                tabla(sl, ['N° Caso', 'Nickname', 'Asegurado', 'Hon. (UF)'], rows_ifl,
                      0.35, 3.0, 6.2, tbl_h_ifl, hdr_color=C_NAVY2, alt_color=C_STEEL,
                      col_widths=[1.3, 1.4, 2.2, 1.1])

            # Panel WIP (derecha)
            rect(sl, 6.8, 0.75, 6.3, 6.2, fill=C_STEEL)
            rect(sl, 6.8, 0.75, 6.3, 0.07, fill=C_GOLD)
            txt(sl, 'ESFUERZO EN PROCESO · WIP', 7.05, 0.95, 5.8, 0.28, size=8.5, bold=True, color=C_MID)
            txt(sl, f'{uf_wip:,.2f}', 6.95, 1.28, 6.0, 1.1, size=44, bold=False, color=C_GOLD)
            txt(sl, 'Unidades de Fomento', 7.05, 2.32, 5.8, 0.25, size=9, color=C_SUB)
            # Tabla WIP: TOP 3 + Otros
            df_wip_d = df_wip_dedup.copy() if not df_aj_real.empty else pd.DataFrame()
            if not df_wip_d.empty:
                df_wip_d = df_wip_d.sort_values('honorarios_estimados', ascending=False)
                rows_wip = [(str(r.get('numero_caso', '')), get_nick(r), str(r.get('asegurado', ''))[:28], f"{float(r.get('honorarios_estimados', 0)):,.2f}") for _, r in df_wip_d.head(3).iterrows()]
                if len(df_wip_d) > 3:
                    otros_sum = df_wip_d.iloc[3:]['honorarios_estimados'].sum()
                    rows_wip.append(('—', '—', f'Otros ({len(df_wip_d) - 3} casos)', f'{otros_sum:,.2f}'))
                tbl_h_wip = min(len(rows_wip) * 0.38 + 0.38, 3.2)
                tabla(sl, ['N° Caso', 'Nickname', 'Asegurado', 'Hon. (UF)'], rows_wip,
                      6.85, 3.0, 6.2, tbl_h_wip, hdr_color=C_GOLD, alt_color=C_STEEL,
                      col_widths=[1.3, 1.4, 2.2, 1.1])

            # ── Slide 3: Cumplimiento ──
            sl = blank(prs)
            header(sl, '📊 Cumplimiento Operacional', C_NAVY)
            footer(sl, 3, TOTAL, meta)
            t_prog        = len(df_aj[df_aj['tipo_actividad'] == 'Programada']) if not df_aj.empty else 0
            t_prog_hechas = len(df_aj_real[df_aj_real['tipo_actividad'] == 'Programada']) if not df_aj_real.empty else 0
            t_no_real     = t_prog - t_prog_hechas
            t_np          = len(df_aj_real[df_aj_real['tipo_actividad'] == 'Actividad Adicional']) if not df_aj_real.empty else 0
            adh      = (t_prog_hechas / t_prog * 100) if t_prog > 0 else 0
            total_h  = t_prog_hechas + t_np
            pct_plan    = (t_prog_hechas / total_h * 100) if total_h > 0 else 0
            pct_no_plan = (t_np / total_h * 100) if total_h > 0 else 0
            pill(sl, 'TAREAS PROG.',  t_prog,        'planificadas',   0.4,  0.73, val_color=C_NAVY)
            pill(sl, 'REALIZADAS',    t_prog_hechas, 'ejecutadas',     3.55, 0.73, val_color=C_GREEN)
            pill(sl, 'NO REALIZADAS', t_no_real,     'pendientes',     6.7,  0.73, val_color=C_CORAL)
            pill(sl, 'ADICIONALES',   t_np,          'no programadas', 9.85, 0.73, val_color=C_NAVY)
            # FIX 1: pasar solo width para respetar proporción del velocímetro
            try:
                sl.shapes.add_picture(gauge_img(adh, 'Adherencia al Plan'), Inches(0.55), Inches(_ry(2.05)), width=Inches(5.9 * _ESCALA_Y))
                sl.shapes.add_picture(pie_planificado_img(pct_plan, pct_no_plan, 'Planificado vs No Planificado'), Inches(7.6), Inches(_ry(2.05)), width=Inches(4.5 * _ESCALA_Y))
            except Exception:
                txt(sl, f'Adherencia: {adh:.1f}%',        0.7, 3.8, 5.7, 0.5, size=22, bold=True, color=C_NAVY, align=PP_ALIGN.CENTER)
                txt(sl, f'Planificado: {pct_plan:.1f}%',   7.0, 3.8, 5.7, 0.5, size=22, bold=True, color=C_NAVY, align=PP_ALIGN.CENTER)
            # Leyendas bajo los gráficos
            txt(sl, 'Porcentaje de tareas del plan semanal marcadas como realizadas sobre el total de tareas comprometidas. Meta: ≥ 80%.',
                0.35, 5.55, 6.1, 0.7, size=8.5, bold=True, color=C_MID, align=PP_ALIGN.CENTER)
            txt(sl, 'De las gestiones realizadas esta semana, qué proporción estaba planificada (verde) y cuál fue trabajo adicional no programado (rojo).',
                6.7, 5.55, 6.1, 0.7, size=8.5, bold=True, color=C_MID, align=PP_ALIGN.CENTER)

            # ── Slide 4: Ejecución del plan programado (una fila por caso+acción con % cumplimiento) ──
            sl = blank(prs)
            header(sl, '✅ Ejecución del Plan Programado', C_NAVY)
            footer(sl, 4, TOTAL, meta)
            hdrs4 = ['N° Caso', 'Nickname', 'Asegurado', 'Acción', '✅ En Plazo', '⚠️ Atraso', '❌ Pendiente', 'Hon. (UF)']
            rows4 = []
            if not df_aj.empty:
                df_prog = df_aj[df_aj['tipo_actividad'] == 'Programada'].copy()
                for (caso, accion), grp in df_prog.groupby(['numero_caso', 'accion'], sort=False):
                    total = len(grp)
                    a_tiempo, con_atraso = 0, 0
                    for _, r in grp.iterrows():
                        if r.get('estado_cumplimiento') == 'Realizado':
                            try:
                                fej = pd.to_datetime(str(r.get('fecha_ejecucion', '')), errors='coerce')
                                fcom = pd.to_datetime(str(r.get('fecha_compromiso', '')), errors='coerce')
                                if pd.notna(fej) and pd.notna(fcom) and fej.date() > fcom.date():
                                    con_atraso += 1
                                else:
                                    a_tiempo += 1
                            except Exception:
                                a_tiempo += 1
                    pendiente = total - a_tiempo - con_atraso
                    row0 = grp.iloc[0]
                    rows4.append([
                        str(caso),
                        get_nick(row0),
                        str(row0.get('asegurado', ''))[:25],
                        str(accion)[:38],
                        f'{round(a_tiempo/total*100)}%',
                        f'{round(con_atraso/total*100)}%',
                        f'{round(pendiente/total*100)}%',
                        get_hon(row0)
                    ])
            # Propuesta D: show Hon. (UF) only on first action row of each case
            _prev_caso4 = None
            for _r4 in rows4:
                if _r4[0] == _prev_caso4:
                    _r4[7] = ''
                _prev_caso4 = _r4[0]

            if t_prog == 0:
                no_plan_state(sl)
            elif rows4:
                n4 = len(rows4)
                rh4 = min(5.85 / (n4 + 1), 0.38)
                tabla(sl, hdrs4, rows4, 0.3, 0.72, 12.7, rh4 * (min(n4, MAX_ROWS) + 1),
                      hdr_color=RGBColor(40, 167, 69), alt_color=C_STEEL,
                      col_widths=[1.2, 1.3, 2.2, 3.8, 1.0, 0.9, 1.1, 1.2])
            else:
                empty_state(sl, 'Sin tareas programadas realizadas', 'Todas las tareas programadas quedaron pendientes.')

            # ── Slide 5: No realizadas ──
            # FIX 4: agregar Nickname y Hon. (UF)
            # FIX 5: si t_prog==0 → sin plan registrado
            sl = blank(prs)
            header(sl, '⚠️ Tareas Programadas No Realizadas', C_AMBER)
            footer(sl, 5, TOTAL, meta)
            txt(sl, 'Tareas comprometidas en el plan semanal que no fueron ejecutadas. Quedan pendientes para la próxima semana.',
                0.35, 0.72, 12.6, 0.38, size=9.5, color=C_MID, italic=True)
            hdrs5 = ['N° Caso', 'Nickname', 'Asegurado', 'Acciones Pendientes', 'Rango de Fechas', 'Hon. (UF)']
            rows5 = []
            if not df_aj.empty:
                df_no_real_df = df_aj[(df_aj['tipo_actividad'] == 'Programada') & (df_aj['estado_cumplimiento'] != 'Realizado')]
                # Propuesta B: one row per case, listing all pending actions
                for caso, grp in df_no_real_df.groupby('numero_caso', sort=False):
                    row0 = grp.iloc[0]
                    acciones_unicas = list(dict.fromkeys(str(a)[:45] for a in grp['accion'].dropna() if str(a).strip()))
                    acciones_txt = ' | '.join(acciones_unicas)[:80]
                    fecha_str = ''
                    try:
                        fechas_dt = pd.to_datetime(grp['fecha_compromiso'], errors='coerce').dropna()
                        if len(fechas_dt) > 0:
                            fmin = fechas_dt.min().strftime('%d/%m/%Y')
                            fmax = fechas_dt.max().strftime('%d/%m/%Y')
                            fecha_str = fmin if fmin == fmax else f'{fmin} – {fmax}'
                    except Exception:
                        pass
                    rows5.append([str(caso), get_nick(row0), str(row0.get('asegurado', ''))[:28], acciones_txt, fecha_str, get_hon(row0)])
            if t_prog == 0:
                no_plan_state(sl)
            elif rows5:
                n5 = len(rows5)
                rh5 = min(5.3 / (n5 + 1), 0.38)
                tabla(sl, hdrs5, rows5, 0.3, 1.22, 12.7, rh5 * (min(n5, MAX_ROWS) + 1),
                      hdr_color=C_AMBER, alt_color=C_ALTAMB,
                      col_widths=[1.4, 1.5, 2.4, 4.3, 1.5, 1.2])
            else:
                empty_state(sl, 'Todas las tareas programadas fueron realizadas')

            # ── Slide 6: Adicionales ──
            # FIX 4: agregar Nickname y Hon. (UF)
            sl = blank(prs)
            header(sl, '🔴 Actividades Adicionales No Programadas', C_CORAL)
            footer(sl, 6, TOTAL, meta)
            txt(sl, 'Actividades que emergieron durante la semana y no estaban en el plan original.',
                0.35, 0.72, 12.6, 0.38, size=9.5, color=C_MID, italic=True)
            hdrs6 = ['N° Caso', 'Nickname', 'Asegurado', 'Acción Realizada', 'Fecha Ejecución', 'Hon. (UF)']
            rows6 = []
            if not df_aj_real.empty:
                for _, row in df_aj_real[df_aj_real['tipo_actividad'] == 'Actividad Adicional'].iterrows():
                    fecha_str = ''
                    try:
                        fv = row.get('fecha_ejecucion', '')
                        if fv and str(fv).strip() not in ('', 'nan', 'NaT', 'None'):
                            fecha_str = pd.to_datetime(str(fv), errors='coerce').strftime('%d/%m/%Y')
                    except Exception:
                        pass
                    rows6.append([str(row.get('numero_caso', '')), get_nick(row), str(row.get('asegurado', ''))[:28], str(row.get('accion', ''))[:45], fecha_str, get_hon(row)])
            if rows6:
                n6 = len(rows6)
                rh6 = min(5.3 / (n6 + 1), 0.38)
                tabla(sl, hdrs6, rows6, 0.3, 1.22, 12.7, rh6 * (min(n6, MAX_ROWS) + 1),
                      hdr_color=C_CORAL, alt_color=C_ALTRED,
                      col_widths=[1.4, 1.5, 2.4, 4.3, 1.5, 1.2])
            else:
                empty_state(sl, 'Sin actividades adicionales en este período')

            # ── Slide 7: Sin movimiento (sin cambios) ──
            sl = blank(prs)
            header(sl, '🔴 Casos Sin Movimiento · Más de 21 Días', C_DARKRED)
            footer(sl, 7, TOTAL, meta)
            if not df_sm.empty:
                hdrs7 = ['N° Caso', 'Nickname', 'Asegurado', 'Corredora', 'Tipo', 'Último Movimiento', 'Días', 'Contenido Último Movimiento']
                rows7 = []
                for _, row in df_sm.iterrows():
                    fm = row.get('_fecha_mov')
                    fecha_str = fm.strftime('%d/%m/%Y') if (fm is not None and not pd.isnull(fm)) else 'Sin registro'
                    dias = row.get('_dias_sin_mov', 9999)
                    dias_str = 'Sin registro' if dias == 9999 else str(dias)
                    rows7.append([
                        str(row.get(col_caso_bm, '')),
                        str(row.get(col_nick_bm, ''))[:18],
                        str(row.get(col_aseg_bm, ''))[:25],
                        str(row.get(col_corr_bm, ''))[:20],
                        'MCL' if row.get('_es_mcl') else '<5000 UF',
                        fecha_str, dias_str,
                        str(row.get(col_cont_bm, ''))[:50]
                    ])
                n7 = len(rows7)
                rh7 = min(5.85 / (n7 + 1), 0.38)
                tabla(sl, hdrs7, rows7, 0.3, 0.72, 12.7, rh7 * (min(n7, MAX_ROWS) + 1),
                      hdr_color=C_DARKRED, alt_color=C_ALTRED,
                      col_widths=[1.3, 1.2, 2.1, 1.7, 0.9, 1.2, 0.55, 3.35])
            else:
                empty_state(sl, 'Sin casos con más de 21 días sin movimiento',
                            'Todos los casos registran actividad reciente en el período.')

            # ── Slide 8: Cierre (layout "9 Cierre" de la Plantilla Corporativa JPV) ──
            sl = blank(prs)
            rect(sl, 0, 0, 13.33, 7.5, fill=C_NAVY_COVER, remap=False)
            rect(sl, 0, 0, 13.33, 0.06, fill=C_TEAL, remap=False)
            rect(sl, 0.52, 0.46, 3.759, 1.0, fill=C_WHITE, remap=False)
            if os.path.exists(LOGO_PLANTILLA_PATH):
                sl.shapes.add_picture(LOGO_PLANTILLA_PATH, Inches(0.7), Inches(0.62), width=Inches(3.4))
            txt(sl, 'Gracias', 0.7, 2.6, 10.0, 1.2, size=50, bold=True, color=C_WHITE, remap=False)
            txt(sl, 'Preguntas', 0.7, 3.8, 10.0, 0.6, size=19, color=C_TEAL_LIGHT, remap=False)
            rect(sl, 0.7, 4.6, 1.2, 0.02, fill=C_TEAL, remap=False)
            txt(sl, 'JPV Asociados · Sedgwick Alliance', 0.7, 4.85, 10.0, 0.4, size=14, bold=True, color=C_WHITE, remap=False)
            txt(sl, f'Reporte Semanal de {ajustador} · Semana {target_week_id}', 0.7, 5.25, 10.0, 0.6, size=11, color=C_MUTED_BLUE, remap=False)

            # ── Guardar en ZIP ──
            pptx_buf = io.BytesIO()
            prs.save(pptx_buf)
            safe = str(ajustador).replace(' ', '_').replace('/', '-').replace(',', '')
            zf.writestr(f'{safe}_{target_week_id}.pptx', pptx_buf.getvalue())

    zip_buf.seek(0)
    return zip_buf.getvalue()


def generar_pptx_individual(ajustador, df_week, df_raw, target_week_id, week_id_obj):
    """Genera el PPTX de un solo ajustador y devuelve los bytes del archivo."""
    import io
    import zipfile
    zip_bytes = generar_zip_pptx_equipo(df_week, df_raw, [ajustador], target_week_id, week_id_obj)
    with zipfile.ZipFile(io.BytesIO(zip_bytes)) as zf:
        return zf.read(zf.namelist()[0])


def generar_reporte_ejecutivo_pptx(df_mes, mes_opcion, dias_mes_target):
    """Genera un PPTX ejecutivo del Reporte de Entregables Mensual: unas pocas diapositivas
    de "grandes resúmenes" al inicio, y todo el detalle (tablas y gráficas) como respaldo al
    final. En vez de recalcular por su cuenta toda la lógica de negocio (clasificación de
    entregables, Distribución de Estado, Cobertura de Planificación, Casos Nuevos), genera
    primero el mismo Reporte de Entregables en Word y lo parsea: así el PPTX queda siempre
    consistente con el Word y hereda automáticamente cualquier cambio futuro en sus secciones."""
    import io
    import re
    import os
    from docx import Document
    from docx.oxml.ns import qn
    from pptx import Presentation
    from pptx.util import Inches, Pt
    from pptx.dml.color import RGBColor
    from pptx.enum.text import PP_ALIGN
    import pytz

    word_bytes = generar_reporte_entregables_word(df_mes, mes_opcion, dias_mes_target, tipo_periodo="Mensual")
    doc = Document(io.BytesIO(word_bytes))

    # --- Parseo del Word en bloques (heading1/2/3 + su tabla o su párrafo de texto) ---
    def leer_tabla(t):
        datos = [[c.text.strip() for c in row.cells] for row in t.rows]
        if not datos or all(all(v == '' for v in fila) for fila in datos):
            return None
        return {"headers": datos[0], "rows": datos[1:]}

    # El id interno de los estilos de encabezado (w:pStyle val, ej. "Heading1" o "Ttulo1"
    # según el entorno/locale que haya generado el .docx) no es estable entre entornos, pero
    # el NOMBRE del estilo ("Heading 1", "Heading 2", "Title") sí lo es, porque python-docx
    # siempre pide el estilo por ese nombre en inglés al crear los encabezados con
    # add_heading(). Por eso se resuelve id -> nombre antes de comparar.
    mapa_nombres_estilo = {s.style_id: s.name for s in doc.styles if s.style_id}

    h1 = h2 = h3 = None
    tbl_idx = 0
    blocks = []
    tablas_doc = doc.tables
    for child in doc.element.body.iterchildren():
        if child.tag == qn('w:p'):
            texto = ''.join(t.text or '' for t in child.findall('.//' + qn('w:t')))
            if texto.strip():
                pPr = child.find(qn('w:pPr'))
                estilo_id = None
                if pPr is not None:
                    pStyle = pPr.find(qn('w:pStyle'))
                    if pStyle is not None:
                        estilo_id = pStyle.get(qn('w:val'))
                estilo = mapa_nombres_estilo.get(estilo_id, estilo_id)
                if estilo == 'Heading 1':
                    h1, h2, h3 = texto, None, None
                elif estilo == 'Heading 2':
                    h2, h3 = texto, None
                elif estilo == 'Heading 3':
                    h3 = texto
                elif estilo != 'Title':
                    blocks.append({"h1": h1, "h2": h2, "h3": h3, "caption": texto, "table": None})
        elif child.tag == qn('w:tbl'):
            tabla_leida = leer_tabla(tablas_doc[tbl_idx]) if tbl_idx < len(tablas_doc) else None
            tbl_idx += 1
            if tabla_leida is not None:
                blocks.append({"h1": h1, "h2": h2, "h3": h3, "caption": None, "table": tabla_leida})

    def bloque(h1=None, h2=None, h3=None):
        for b in blocks:
            if b['h1'] == h1 and b['h2'] == h2 and b['h3'] == h3:
                return b
        return None

    def num(s):
        try:
            return float(str(s).replace(',', '').replace('UF', '').strip())
        except Exception:
            return 0.0

    def parse_grupo_header(texto):
        m = re.match(r'^(.+?) — ([\d.,]+) · ([\d.,]+)% · ([\d.,]+) UF$', texto)
        if not m:
            return None
        nombre, cant, pct, uf = m.groups()
        return nombre.strip(), num(cant), num(pct), num(uf)

    def tabla_resumen_entregables(h2):
        b = bloque(h2=h2)
        if b is None or b['table'] is None:
            return []
        filas = b['table']['rows']
        return filas[1:] if filas and filas[0][0] == 'Clasificación' else filas

    def totales_resumen(h2):
        filas = tabla_resumen_entregables(h2)
        return (sum(num(f[1]) for f in filas), sum(num(f[2]) for f in filas),
                sum(num(f[3]) for f in filas), sum(num(f[4]) for f in filas))

    def grupos_con_subestados(h2):
        b = bloque(h1='Distribución de Estado del Stock', h2=h2)
        if b is None or b['table'] is None:
            return []
        grupos = []
        grupo_actual = None
        for fila in b['table']['rows']:
            if fila[0] != '' and len(set(fila)) == 1:
                parsed = parse_grupo_header(fila[0])
                if parsed:
                    nombre, cant, pct, uf = parsed
                    grupo_actual = {'nombre': nombre, 'cantidad': cant, 'pct': pct, 'uf': uf, 'subestados': []}
                    grupos.append(grupo_actual)
            elif grupo_actual is not None:
                grupo_actual['subestados'].append((fila[0], num(fila[1]), num(fila[3])))
        return grupos

    def cobertura(h1, h2):
        b = bloque(h1=h1, h2=h2)
        if b is None or not b['caption']:
            return 0.0, 0.0, 0.0, 0.0
        m = re.search(r'Cantidad: ([\d.,]+) de ([\d.,]+) casos vigentes\s+·\s+Honorarios: ([\d.,]+) / ([\d.,]+) UF', b['caption'])
        if not m:
            return 0.0, 0.0, 0.0, 0.0
        return tuple(num(x) for x in m.groups())

    def particion_financiera(h2):
        """Separa las filas de tabla_resumen_entregables(h2) en IFL / Ajustes / Otros
        WIP y suma, para cada grupo, (plan_cant, plan_uf, real_cant, real_uf,
        dentro_plan_uf, fuera_plan_uf). Usa las columnas Dentro de Plan (6) y Fuera de
        Plan (8) agregadas a la tabla "Resumen Entregables", que ya vienen
        reconciliadas con el Real. UF de cada categoría porque salen del mismo campo
        id_mcl_origen sobre las mismas filas deduplicadas."""
        filas = tabla_resumen_entregables(h2)

        def _sumar(fs):
            return (sum(num(f[1]) for f in fs), sum(num(f[2]) for f in fs),
                    sum(num(f[3]) for f in fs), sum(num(f[4]) for f in fs),
                    sum(num(f[6]) for f in fs if len(f) > 6),
                    sum(num(f[8]) for f in fs if len(f) > 8))

        fila_ifl = [f for f in filas if f[0] == 'Informes Finales de Liquidación']
        fila_ajustes = [f for f in filas if f[0] == 'Ajustes y Cartas de Análisis de Pérdidas']
        filas_otros = [f for f in filas if f[0] not in ('Informes Finales de Liquidación', 'Ajustes y Cartas de Análisis de Pérdidas')]
        return {'IFL': _sumar(fila_ifl), 'Ajustes': _sumar(fila_ajustes), 'Otros WIP': _sumar(filas_otros)}

    MESES_ES = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto',
                'septiembre', 'octubre', 'noviembre', 'diciembre']
    mes_ref = dias_mes_target[0] if dias_mes_target else datetime.now(pytz.timezone('America/Santiago')).date()
    mes_nombre = f"{MESES_ES[mes_ref.month - 1].capitalize()} {mes_ref.year}"
    fuente_bloque = bloque(h1='Distribución de Estado del Stock')
    fecha_fuente = (fuente_bloque['caption'] or '').replace('Fuente: Reporte de acciones. Fecha en que se actualizó: ', '') if fuente_bloque else ''

    # --- Colores (Plantilla Corporativa JPV, mismos que generar_zip_pptx_equipo) ---
    C_NAVY       = RGBColor(0x1B, 0x2A, 0x4B)
    C_NAVY_COVER = RGBColor(0x11, 0x1D, 0x37)
    C_TEAL       = RGBColor(0x10, 0xAA, 0x9E)
    C_TEAL_DARK  = RGBColor(0x0D, 0x73, 0x77)
    C_TEAL_LIGHT = RGBColor(0x9F, 0xD8, 0xD3)
    C_MUTED_BLUE = RGBColor(0x8F, 0xA0, 0xB5)
    C_WHITE   = RGBColor(255, 255, 255)
    C_STEEL   = RGBColor(238, 242, 247)
    C_TEXT    = RGBColor(26, 38, 53)
    C_MID     = RGBColor(74, 93, 110)
    C_SUB     = RGBColor(122, 143, 160)
    C_GREEN   = RGBColor(30, 125, 58)
    C_LTGREEN = RGBColor(227, 245, 233)
    C_GOLD    = RGBColor(184, 148, 60)
    C_CORAL   = RGBColor(201, 64, 64)
    COLORES_GRUPOS_RGB = [RGBColor(0x5B, 0x2C, 0x6F), RGBColor(0x00, 0x4A, 0x99), RGBColor(0xA0, 0x40, 0x00),
                          RGBColor(0xD9, 0x53, 0x4F), RGBColor(0x6B, 0x72, 0x80)]

    BASE_DIR = os.path.dirname(os.path.abspath(__file__))
    LOGO_PLANTILLA_PATH = os.path.join(BASE_DIR, 'Logo JPV Plantilla.png')

    prs = Presentation()
    prs.slide_width = Inches(13.33)
    prs.slide_height = Inches(7.5)

    _OLD_TOP, _OLD_BOTTOM = 0.58, 7.2
    _NEW_TOP, _NEW_BOTTOM = 1.12, 7.05
    _ESCALA_Y = (_NEW_BOTTOM - _NEW_TOP) / (_OLD_BOTTOM - _OLD_TOP)

    def _ry(y):
        return _NEW_TOP + (y - _OLD_TOP) * _ESCALA_Y

    def _rh(h):
        return h * _ESCALA_Y

    def blank():
        return prs.slides.add_slide(prs.slide_layouts[6])

    def rect(sl, x, y, w, h, fill=None, remap=True):
        if remap:
            y, h = _ry(y), _rh(h)
        shp = sl.shapes.add_shape(1, Inches(x), Inches(y), Inches(w), Inches(h))
        if fill:
            shp.fill.solid(); shp.fill.fore_color.rgb = fill
        else:
            shp.fill.background()
        shp.line.fill.background()
        return shp

    def txt(sl, text, x, y, w, h, size=11, bold=False, color=None, align=PP_ALIGN.LEFT, italic=False, remap=True):
        if remap:
            y, h = _ry(y), _rh(h)
        txb = sl.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tf = txb.text_frame; tf.word_wrap = True
        p = tf.paragraphs[0]; p.alignment = align
        run = p.add_run(); run.text = str(text)
        run.font.size = Pt(size); run.font.bold = bold; run.font.italic = italic
        if color: run.font.color.rgb = color
        return txb

    HDR_H = 1.0
    LOGO_BOX_W = 3.2

    def header(sl, title, bg=C_NAVY, subtitulo=''):
        rect(sl, 0, 0, 13.33, HDR_H, fill=bg, remap=False)
        rect(sl, 0, 0, LOGO_BOX_W, HDR_H, fill=C_WHITE, remap=False)
        if os.path.exists(LOGO_PLANTILLA_PATH):
            sl.shapes.add_picture(LOGO_PLANTILLA_PATH, Inches(0.4), Inches(0.26), width=Inches(2.4))
        rect(sl, LOGO_BOX_W, 0, 0.04, HDR_H, fill=C_TEAL, remap=False)
        ty = 0.17 if subtitulo else 0.26
        txt(sl, title, LOGO_BOX_W + 0.3, ty, 9.4, 0.48, size=17, bold=True, color=C_WHITE, remap=False)
        if subtitulo:
            txt(sl, subtitulo, LOGO_BOX_W + 0.3, 0.62, 9.4, 0.34, size=10.5, color=C_TEAL_LIGHT, remap=False)
        rect(sl, 0, HDR_H, 13.33, 0.04, fill=C_TEAL, remap=False)

    def footer(sl, page, total, meta=''):
        rect(sl, 0, 7.1, 13.33, 0.4, fill=C_TEAL_DARK, remap=False)
        txt(sl, 'JPV ASOCIADOS  ·  SEDGWICK ALLIANCE', 0.5, 7.21, 4.2, 0.28, size=9, color=C_WHITE, remap=False)
        if meta:
            txt(sl, meta, 4.8, 7.21, 6.9, 0.28, size=8, color=C_WHITE, align=PP_ALIGN.CENTER, remap=False)
        txt(sl, f'{page} / {total}', 12.0, 7.21, 1.1, 0.28, size=8, color=C_WHITE, align=PP_ALIGN.RIGHT, remap=False)

    def pill(sl, label, val, sub_lbl, x, y, val_color=C_NAVY, w=3.0, h=1.3):
        rect(sl, x, y, w, h, fill=C_STEEL)
        txt(sl, label, x + 0.1, y + 0.08, w - 0.2, 0.26, size=8.5, bold=True, color=C_SUB, align=PP_ALIGN.CENTER)
        txt(sl, str(val), x, y + 0.36, w, 0.6, size=28, bold=True, color=val_color, align=PP_ALIGN.CENTER)
        txt(sl, sub_lbl, x + 0.1, y + 0.98, w - 0.2, 0.26, size=8.5, color=C_SUB, align=PP_ALIGN.CENTER)

    def tabla(sl, headers, rows, x, y, w, h, hdr_color=C_NAVY, alt_color=C_STEEL, col_widths=None,
              fuente=8, grupo_rows=None, remap=True):
        if remap:
            y, h = _ry(y), _rh(h)
        grupo_rows = grupo_rows or set()
        tbl_sh = sl.shapes.add_table(len(rows) + 1, len(headers), Inches(x), Inches(y), Inches(w), Inches(h))
        tbl = tbl_sh.table
        if col_widths:
            for i, cw in enumerate(col_widths):
                tbl.columns[i].width = Inches(cw)
        for i, hdr in enumerate(headers):
            c = tbl.cell(0, i); c.text = hdr
            c.fill.solid(); c.fill.fore_color.rgb = hdr_color
            p = c.text_frame.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
            run = p.runs[0] if p.runs else p.add_run()
            run.font.bold = True; run.font.color.rgb = C_WHITE; run.font.size = Pt(fuente)
        for ri, row_data in enumerate(rows):
            es_grupo = ri in grupo_rows
            bg = hdr_color if es_grupo else (alt_color if ri % 2 == 1 else C_WHITE)
            if es_grupo:
                tbl.cell(ri + 1, 0).merge(tbl.cell(ri + 1, len(headers) - 1))
            for ci, val in enumerate(row_data):
                if es_grupo and ci > 0:
                    continue
                c = tbl.cell(ri + 1, ci)
                c.text = str(val) if val is not None else ''
                c.fill.solid(); c.fill.fore_color.rgb = bg
                p = c.text_frame.paragraphs[0]
                if es_grupo:
                    p.alignment = PP_ALIGN.LEFT
                run = p.runs[0] if p.runs else p.add_run()
                run.font.size = Pt(fuente + 1 if es_grupo else fuente)
                run.font.bold = es_grupo
                run.font.color.rgb = C_WHITE if es_grupo else C_TEXT

    def empty_state(sl, mensaje):
        rect(sl, 3.8, 2.4, 5.7, 2.4, fill=C_LTGREEN)
        txt(sl, '✅', 6.2, 2.6, 1.0, 0.7, size=30, align=PP_ALIGN.CENTER)
        txt(sl, mensaje, 3.9, 3.35, 5.5, 0.55, size=13, bold=True, color=C_GREEN, align=PP_ALIGN.CENTER)

    def tarjeta_estado(sl, x, y, w, h, grupo, color):
        """Tarjeta de un grupo de Estado: encabezado con el número grande del grupo
        (cantidad · % del stock), y debajo su distribución por sub-estado (mini-barras
        relativas al sub-estado más grande de la propia tarjeta)."""
        header_h = 0.66
        rect(sl, x, y, w, header_h, fill=color)
        txt(sl, grupo['nombre'], x + 0.15, y + 0.06, w - 0.3, 0.3, size=12.5, bold=True, color=C_WHITE)
        etiqueta_casos = '1 caso' if grupo['cantidad'] == 1 else f"{grupo['cantidad']:.0f} casos"
        txt(sl, f"{etiqueta_casos}  ·  {grupo['pct']:.1f}% del stock  ·  {grupo['uf']:,.2f} UF",
            x + 0.15, y + 0.36, w - 0.3, 0.26, size=9.5, color=C_WHITE)

        subs = sorted(grupo['subestados'], key=lambda s: -s[1])
        if not subs:
            return
        max_sub = max(s[1] for s in subs) or 1
        cuerpo_h = h - header_h - 0.1
        fila_h = min(0.32, cuerpo_h / len(subs))
        label_w = w * 0.46
        barra_w = w * 0.30
        yy = y + header_h + 0.06
        for texto, cant_s, uf_s in subs:
            txt(sl, texto, x + 0.12, yy, label_w, fila_h, size=7.8, color=C_TEXT)
            frac = cant_s / max_sub
            rect(sl, x + 0.12 + label_w, yy + fila_h * 0.3, barra_w, fila_h * 0.4, fill=C_STEEL)
            rect(sl, x + 0.12 + label_w, yy + fila_h * 0.3, max(barra_w * frac, 0.04), fila_h * 0.4, fill=color)
            txt(sl, f"{cant_s:.0f}", x + 0.12 + label_w + barra_w + 0.08, yy, w - (0.12 + label_w + barra_w + 0.08) - 0.1, fila_h,
                size=7.8, bold=True, color=C_TEXT)
            yy += fila_h

    slides_info = []

    # ── Slide: Portada ──
    sl = blank()
    rect(sl, 0, 0, 13.33, 7.5, fill=C_NAVY_COVER, remap=False)
    rect(sl, 0, 0, 13.33, 0.06, fill=C_TEAL, remap=False)
    rect(sl, 0.52, 0.46, 3.759, 1.0, fill=C_WHITE, remap=False)
    if os.path.exists(LOGO_PLANTILLA_PATH):
        sl.shapes.add_picture(LOGO_PLANTILLA_PATH, Inches(0.7), Inches(0.62), width=Inches(3.4))
    txt(sl, 'GERENCIA DE LIQUIDACIÓN  ·  REPORTE EJECUTIVO', 0.7, 2.0, 11.0, 0.4, size=13, bold=True, color=C_TEAL, remap=False)
    txt(sl, 'Cumplimiento del Mes · Resumen Ejecutivo', 0.65, 2.5, 11.6, 1.1, size=36, bold=True, color=C_WHITE, remap=False)
    txt(sl, f'{mes_nombre}  ·  {mes_opcion}', 0.7, 3.6, 10.5, 0.6, size=21, color=C_TEAL_LIGHT, remap=False)
    rect(sl, 0.7, 5.7, 1.2, 0.02, fill=C_TEAL, remap=False)
    txt(sl, 'Grandes resúmenes + respaldo con el detalle completo', 0.7, 5.9, 10.0, 0.38, size=13, bold=True, color=C_WHITE, remap=False)
    txt(sl, f'Fuente: Reporte de Entregables Mensual · Datos actualizados al {fecha_fuente}', 0.7, 6.28, 10.0, 0.35, size=11, color=C_MUTED_BLUE, remap=False)

    # ── Slide: Resumen General de Entregables ──
    sl = blank()
    header(sl, 'Resumen General de Entregables', subtitulo=mes_nombre)
    slides_info.append((sl, 'Resumen Ejecutivo'))
    cant_plan, uf_plan, cant_real, uf_real = totales_resumen('Resumen Entregables General')
    pct_cant = (cant_real / cant_plan * 100) if cant_plan else 0
    pill(sl, 'PLANIFICADOS', int(cant_plan), 'entregables', 0.4, 0.75, val_color=C_NAVY, w=3.0)
    pill(sl, 'REALIZADOS', int(cant_real), f'{pct_cant:.0f}% cumplimiento', 3.6, 0.75, val_color=C_GREEN, w=3.0)

    # Las UF no se muestran como un solo total: mezclar IFL (ingreso real) con Ajustes
    # y el resto de WIP en una sola cifra no tiene lectura de negocio (ver slide
    # "Resultado Financiero del Mes"). Se desagregan aquí por la misma categoría.
    particion_gral = particion_financiera('Resumen Entregables General')
    x0_cat, w_cat, gap_cat = 6.95, 1.95, 0.15
    for i, (nombre, color) in enumerate([('IFL', C_NAVY), ('Ajustes', C_GOLD), ('Otros WIP', RGBColor(0x6B, 0x72, 0x80))]):
        _, p_uf, _, r_uf, _, _ = particion_gral[nombre]
        x = x0_cat + i * (w_cat + gap_cat)
        rect(sl, x, 0.75, w_cat, 1.3, fill=C_STEEL)
        rect(sl, x, 0.75, w_cat, 0.06, fill=color)
        txt(sl, nombre.upper(), x + 0.1, 0.85, w_cat - 0.2, 0.24, size=8.5, bold=True, color=color, align=PP_ALIGN.CENTER)
        txt(sl, f'{p_uf:,.0f}', x + 0.05, 1.12, w_cat / 2 - 0.05, 0.5, size=15, bold=True, color=C_NAVY, align=PP_ALIGN.CENTER)
        txt(sl, f'{r_uf:,.0f}', x + w_cat / 2, 1.12, w_cat / 2 - 0.05, 0.5, size=15, bold=True, color=C_GREEN, align=PP_ALIGN.CENTER)
        txt(sl, 'Plan UF', x + 0.05, 1.62, w_cat / 2 - 0.05, 0.2, size=7, color=C_SUB, align=PP_ALIGN.CENTER)
        txt(sl, 'Real UF', x + w_cat / 2, 1.62, w_cat / 2 - 0.05, 0.2, size=7, color=C_SUB, align=PP_ALIGN.CENTER)

    filas_resumen = tabla_resumen_entregables('Resumen Entregables General')
    rows_t = []
    for f in filas_resumen:
        cp, cr = num(f[1]), num(f[3])
        pct = (cr / cp * 100) if cp else 0
        rows_t.append([f[0], f'{cp:.0f}', f'{cr:.0f}', f'{pct:.0f}%'])
    if rows_t:
        tabla(sl, ['Categoría', 'Plan. Cant.', 'Real. Cant.', '% Cumpl.'], rows_t, 0.4, 2.35, 12.5, 4.3,
              hdr_color=C_NAVY, col_widths=[6.5, 2.0, 2.0, 2.0], fuente=11)

    # ── Slide: Resultado Financiero del Mes (Ingresos IFL vs WIP) ──
    sl = blank()
    header(sl, 'Resultado Financiero del Mes', subtitulo=mes_nombre)
    slides_info.append((sl, 'Resumen Ejecutivo'))
    txt(sl, 'Solo los Informes Finales de Liquidación (IFL) generan ingreso real; Ajustes y el resto de entregables '
        'son esfuerzo en proceso (WIP) hacia un futuro IFL. Dentro de lo Realizado se desglosa además cuánto '
        'estaba comprometido en el Plan Mensual del ajustador ("Dentro de Plan") y cuánto se ejecutó sin estarlo '
        '("Fuera de Plan").', 0.4, 0.68, 12.5, 0.5, size=9.5, italic=True, color=C_MID)

    particion_fin = particion_financiera('Resumen Entregables General')
    paneles_fin = [
        ('💰 INGRESOS · IFL', C_NAVY, particion_fin['IFL']),
        ('⚙️ WIP · AJUSTES', C_GOLD, particion_fin['Ajustes']),
        ('📦 WIP · OTROS ENTREGABLES', RGBColor(0x6B, 0x72, 0x80), particion_fin['Otros WIP']),
    ]
    ancho_panel, gap_panel, x0_fin = 3.9, 0.3, 0.4
    for i, (titulo, color, (cp, up, cr, ur, uf_dentro, uf_fuera)) in enumerate(paneles_fin):
        x = x0_fin + i * (ancho_panel + gap_panel)
        mitad = ancho_panel / 2 - 0.3
        pct_cant = (cr / cp * 100) if cp else 0
        pct_uf = (ur / up * 100) if up else 0
        rect(sl, x, 1.28, ancho_panel, 4.75, fill=C_STEEL)
        rect(sl, x, 1.28, ancho_panel, 0.08, fill=color)
        txt(sl, titulo, x + 0.25, 1.46, ancho_panel - 0.5, 0.35, size=12, bold=True, color=color)
        # Cantidad y UF con el mismo tamaño y peso: ninguna de las dos es "la cifra
        # secundaria" del panel.
        txt(sl, f'{cp:.0f}', x + 0.25, 1.92, mitad, 0.62, size=23, bold=True, color=C_NAVY)
        txt(sl, 'Planificados', x + 0.25, 2.54, mitad, 0.26, size=8, color=C_SUB)
        txt(sl, f'{cr:.0f}', x + ancho_panel / 2 + 0.05, 1.92, mitad, 0.62, size=23, bold=True, color=C_GREEN)
        txt(sl, 'Realizados', x + ancho_panel / 2 + 0.05, 2.54, mitad, 0.26, size=8, color=C_SUB)
        txt(sl, f'{up:,.2f}', x + 0.25, 2.92, mitad, 0.62, size=23, bold=True, color=C_NAVY)
        txt(sl, 'UF Planificadas', x + 0.25, 3.54, mitad, 0.26, size=8, color=C_SUB)
        txt(sl, f'{ur:,.2f}', x + ancho_panel / 2 + 0.05, 2.92, mitad, 0.62, size=23, bold=True, color=C_GREEN)
        txt(sl, 'UF Realizadas', x + ancho_panel / 2 + 0.05, 3.54, mitad, 0.26, size=8, color=C_SUB)
        txt(sl, f'{pct_cant:.0f}% cumpl. cantidad   ·   {pct_uf:.0f}% cumpl. UF',
            x + 0.25, 3.95, ancho_panel - 0.5, 0.3, size=10, bold=True, color=C_MID)
        rect(sl, x + 0.2, 4.35, ancho_panel - 0.4, 0.02, fill=color)
        txt(sl, f'{uf_dentro:,.2f}', x + 0.25, 4.5, mitad, 0.45, size=16, bold=True, color=C_NAVY)
        txt(sl, 'Dentro de Plan (UF)', x + 0.25, 4.95, mitad, 0.24, size=7.5, color=C_SUB)
        txt(sl, f'{uf_fuera:,.2f}', x + ancho_panel / 2 + 0.05, 4.5, mitad, 0.45, size=16, bold=True, color=C_GOLD)
        txt(sl, 'Fuera de Plan (UF)', x + ancho_panel / 2 + 0.05, 4.95, mitad, 0.24, size=7.5, color=C_SUB)

    tot_fuera_plan = sum(p[2][5] for p in paneles_fin)
    txt(sl, f'Fuera de Plan, total de las 3 categorías: {tot_fuera_plan:,.2f} UF',
        0.4, 6.18, 12.5, 0.3, size=9.5, italic=True, color=C_MID)

    # Nota: ya no hay una slide "Flujo del Mes" separada. El desglose Dentro/Fuera de
    # Plan ahora vive dentro de cada panel de "Resultado Financiero del Mes" (arriba),
    # calculado con el mismo id_mcl_origen sobre las mismas filas que ya se muestran
    # ahí, para que no haya dos totales de UF distintos que no se concilien entre sí.
    # La tabla de cumplimiento del Plan Mensual por ajustador (distinta: mide el
    # compromiso propio de cada ajustador, no la categoría IFL/Ajustes/WIP) sigue
    # existiendo en el Word -sección "11. Anexo..."- y se agrega sola como slide de
    # Respaldo más abajo, vía el mismo loop genérico que arma todas las slides de
    # respaldo a partir de los bloques del Word.

    # ── Slide: Resumen por Área ──
    sl = blank()
    header(sl, 'Resumen por Área', subtitulo=mes_nombre)
    slides_info.append((sl, 'Resumen Ejecutivo'))
    for i, (area, h2, color) in enumerate([
        ('Ingeniería', 'Resumen Entregables Ingeniería', C_NAVY),
        ('Equipo Móvil', 'Resumen Entregables Equipo Móvil', C_TEAL_DARK),
    ]):
        cp, up, cr, ur = totales_resumen(h2)
        pct = (cr / cp * 100) if cp else 0
        x0 = 0.5 + i * 6.4
        rect(sl, x0, 0.75, 6.0, 5.9, fill=C_STEEL)
        rect(sl, x0, 0.75, 6.0, 0.08, fill=color)
        txt(sl, area.upper(), x0 + 0.3, 1.0, 5.4, 0.35, size=14, bold=True, color=color)
        txt(sl, f'{cp:.0f}', x0 + 0.3, 1.5, 2.7, 0.9, size=36, bold=True, color=C_NAVY)
        txt(sl, 'Planificados', x0 + 0.3, 2.35, 2.7, 0.3, size=9, color=C_SUB)
        txt(sl, f'{cr:.0f}', x0 + 3.1, 1.5, 2.7, 0.9, size=36, bold=True, color=C_GREEN)
        txt(sl, 'Realizados', x0 + 3.1, 2.35, 2.7, 0.3, size=9, color=C_SUB)
        txt(sl, f'{pct:.0f}% de cumplimiento', x0 + 0.3, 2.85, 5.4, 0.3, size=10, bold=True, color=C_MID)

        # UF por categoría (no un total mezclado): mismo criterio que la slide
        # "Resumen General de Entregables".
        particion_area = particion_financiera(h2)
        for j, (nombre, ccolor) in enumerate([('IFL', C_NAVY), ('Ajustes', C_GOLD), ('Otros WIP', RGBColor(0x6B, 0x72, 0x80))]):
            _, p_uf, _, r_uf, _, _ = particion_area[nombre]
            xx = x0 + 0.3 + j * 1.85
            txt(sl, nombre.upper(), xx, 3.2, 1.8, 0.2, size=7.5, bold=True, color=ccolor)
            txt(sl, f'{p_uf:,.0f} / {r_uf:,.0f} UF', xx, 3.4, 1.8, 0.24, size=9, bold=True, color=C_TEXT)

        filas = tabla_resumen_entregables(h2)
        rows_t = []
        for f in filas:
            c_p, c_r = num(f[1]), num(f[3])
            pct_f = (c_r / c_p * 100) if c_p else 0
            rows_t.append([f[0], f'{c_p:.0f}', f'{c_r:.0f}', f'{pct_f:.0f}%'])
        if rows_t:
            tabla(sl, ['Categoría', 'Plan.', 'Real.', '%'], rows_t, x0, 3.85, 6.0, 2.7,
                  hdr_color=color, col_widths=[4.2, 0.6, 0.6, 0.6], fuente=9)

    # ── Slides: Distribución de Estado del Stock — Estado + Sub-estado desagregado ──
    # Una diapositiva por alcance (General/Ingeniería/Equipo Móvil): una tarjeta por grupo
    # de Estado con su número grande (cantidad · % del stock) y, debajo, su distribución
    # interna por sub-estado.
    for scope_nombre, scope_h2 in [('General', 'General'), ('Ingeniería', 'Ingeniería'), ('Equipo Móvil', 'Equipo Móvil')]:
        grupos_full = grupos_con_subestados(scope_h2)
        if not grupos_full:
            continue
        sl = blank()
        header(sl, 'Distribución de Estado del Stock', subtitulo=f'{scope_nombre} · {mes_nombre}')
        slides_info.append((sl, 'Resumen Ejecutivo'))

        ncols = 2 if len(grupos_full) <= 4 else 3
        nrows = -(-len(grupos_full) // ncols)
        gap_t, area_w, area_h, x0_t, y0_t = 0.25, 12.5, 5.55, 0.4, 1.05
        card_w = (area_w - gap_t * (ncols - 1)) / ncols
        card_h = (area_h - gap_t * (nrows - 1)) / nrows
        for idx, grupo in enumerate(grupos_full):
            fila, col = divmod(idx, ncols)
            cx = x0_t + col * (card_w + gap_t)
            cy = y0_t + fila * (card_h + gap_t)
            try:
                idx_color = int(grupo['nombre'].split('.')[0]) - 1
            except (ValueError, IndexError):
                idx_color = len(COLORES_GRUPOS_RGB) - 1
            color = COLORES_GRUPOS_RGB[idx_color] if 0 <= idx_color < len(COLORES_GRUPOS_RGB) else COLORES_GRUPOS_RGB[-1]
            tarjeta_estado(sl, cx, cy, card_w, card_h, grupo, color)

        total_casos_scope = sum(g['cantidad'] for g in grupos_full)
        txt(sl, f'Stock total vigente: {total_casos_scope:.0f} casos   ·   Fuente: Reporte de acciones, actualizado al {fecha_fuente}',
            0.4, 6.75, 12.5, 0.35, size=10, italic=True, color=C_MID)

    # ── Slide: Casos Nuevos y Cobertura del Mes ──
    sl = blank()
    header(sl, 'Casos Nuevos y Cobertura de Planificación', subtitulo=mes_nombre)
    slides_info.append((sl, 'Resumen Ejecutivo'))
    casos_nuevos_tablas = [b for b in blocks if b.get('h1') == '1. Casos Nuevos del Mes' and b.get('table')]
    n_ing = next((len(b['table']['rows']) for b in casos_nuevos_tablas if 'Ingenier' in b['h2']), 0)
    n_em = next((len(b['table']['rows']) for b in casos_nuevos_tablas if 'Equipo' in b['h2']), 0)
    # El TOTAL suma TODAS las tablas de "Casos Nuevos del Mes" (una por división real de
    # la Base Maestra), no solo Ingeniería y Equipo Móvil: si alguna vez aparece una
    # tercera división, antes quedaba fuera del total sin ningún aviso.
    n_total_casos_nuevos = sum(len(b['table']['rows']) for b in casos_nuevos_tablas)
    txt(sl, 'CASOS NUEVOS DEL MES', 0.4, 0.72, 6.0, 0.3, size=12, bold=True, color=C_NAVY)
    pill(sl, 'TOTAL', n_total_casos_nuevos, 'casos nuevos', 0.4, 1.1, val_color=C_NAVY, w=2.6)
    pill(sl, 'INGENIERÍA', n_ing, 'casos nuevos', 3.15, 1.1, val_color=C_NAVY, w=2.6)
    pill(sl, 'EQUIPO MÓVIL', n_em, 'casos nuevos', 5.9, 1.1, val_color=C_TEAL_DARK, w=2.6)
    txt(sl, 'COBERTURA DE PLANIFICACIÓN DEL MES (GENERAL)', 0.4, 2.85, 12.5, 0.3, size=12, bold=True, color=C_NAVY)
    for i, (titulo, h1n, color) in enumerate([
        ('Ajuste (Revisión de Cobertura)', 'Cobertura de Planificación del Mes — Ajustes', C_GOLD),
        ('Informe Final de Liquidación', 'Cobertura de Planificación del Mes — Informes Finales de Liquidación (IFL)', C_NAVY),
    ]):
        cant, de, hon, hon_tot = cobertura(h1n, 'General')
        pct = (cant / de * 100) if de else 0
        x0 = 0.4 + i * 6.3
        rect(sl, x0, 3.3, 6.0, 3.0, fill=C_STEEL)
        txt(sl, titulo, x0 + 0.25, 3.45, 5.5, 0.35, size=12, bold=True, color=color)
        txt(sl, f'{cant:.0f} de {de:.0f}', x0 + 0.25, 3.9, 5.5, 0.8, size=30, bold=True, color=C_NAVY)
        txt(sl, f'casos vigentes planificados este mes ({pct:.1f}%)', x0 + 0.25, 4.65, 5.5, 0.35, size=10, color=C_SUB)
        txt(sl, f'{hon:,.2f} UF de {hon_tot:,.2f} UF del stock vigente', x0 + 0.25, 5.15, 5.5, 0.35, size=11, bold=True, color=C_MID)

    # ── Divisor: Respaldo ──
    sl = blank()
    rect(sl, 0, 0, 13.33, 7.5, fill=C_NAVY_COVER, remap=False)
    rect(sl, 0, 0, 13.33, 0.06, fill=C_TEAL, remap=False)
    rect(sl, 0.52, 0.46, 3.759, 1.0, fill=C_WHITE, remap=False)
    if os.path.exists(LOGO_PLANTILLA_PATH):
        sl.shapes.add_picture(LOGO_PLANTILLA_PATH, Inches(0.7), Inches(0.62), width=Inches(3.4))
    txt(sl, 'RESPALDO', 0.7, 2.6, 10.0, 0.8, size=44, bold=True, color=C_WHITE, remap=False)
    txt(sl, 'Detalle completo', 0.7, 3.5, 10.0, 0.6, size=19, color=C_TEAL_LIGHT, remap=False)
    rect(sl, 0.7, 4.3, 1.2, 0.02, fill=C_TEAL, remap=False)
    txt(sl, 'Todas las tablas y gráficas del Reporte de Entregables Mensual, caso por caso.', 0.7, 4.5, 10.0, 0.4, size=12, color=C_MUTED_BLUE, remap=False)

    # ── Respaldo: una o más diapositivas por cada bloque del Word, en el mismo orden ──
    def titulo_bloque(b):
        return ' · '.join(x for x in [b['h1'], b['h2'], b['h3']] if x)

    def normalizar_tabla_resumen(t):
        headers, rows = t['headers'], t['rows']
        if rows and rows[0][0] == 'Clasificación':
            headers = ['Categoría', 'Plan. Cant.', 'Plan. UF', 'Real. Cant.', 'Real. UF',
                       'Dentro Plan Cant.', 'Dentro Plan UF', 'Fuera Plan Cant.', 'Fuera Plan UF',
                       'En Aprobación Cant.', 'En Aprobación UF']
            rows = rows[1:]
        return headers, rows

    def color_por_bloque(b):
        h3 = b.get('h3') or ''
        if h3.startswith('Entregados'):
            return C_GREEN
        if h3.startswith('En Aprobación'):
            return C_GOLD
        if h3.startswith('No Entregados'):
            return C_CORAL
        if b.get('h1') == '10. Carga de Trabajo por Ajustador':
            return C_TEAL_DARK
        return C_NAVY

    def render_tabla_block(b):
        titulo = titulo_bloque(b)
        headers, rows = b['table']['headers'], b['table']['rows']
        if headers[0] == 'Clasificación':
            headers, rows = normalizar_tabla_resumen(b['table'])
        grupo_rows_todas = {i for i, r in enumerate(rows) if r[0] != '' and len(set(r)) == 1}
        ncols = len(headers)
        max_filas = 14 if ncols >= 6 else 18
        color = color_por_bloque(b)
        total_paginas = max(1, -(-len(rows) // max_filas))
        for pag in range(total_paginas):
            chunk = rows[pag * max_filas:(pag + 1) * max_filas]
            grupo_rows = {i for i in range(len(chunk)) if (pag * max_filas + i) in grupo_rows_todas}
            sl = blank()
            t_tit = titulo if total_paginas == 1 else f'{titulo} (cont. {pag + 1}/{total_paginas})'
            header(sl, t_tit[:95])
            slides_info.append((sl, 'Respaldo'))
            n = len(chunk)
            alto = min(5.85, n * 0.4 + 0.4)
            fuente = 9 if ncols <= 5 else 7.5
            tabla(sl, headers, chunk, 0.3, 0.72, 12.7, alto, hdr_color=color, fuente=fuente, grupo_rows=grupo_rows)

    def render_texto_block(b):
        titulo = titulo_bloque(b)
        sl = blank()
        header(sl, titulo[:95])
        slides_info.append((sl, 'Respaldo'))
        es_ok = 'realizad' in b['caption'].lower() or 'Sin entregables' in b['caption'] or 'Sin informes en aprobación' in b['caption']
        if es_ok:
            empty_state(sl, b['caption'])
        else:
            txt(sl, b['caption'], 0.6, 2.8, 12.1, 1.5, size=16, bold=True, color=C_NAVY, align=PP_ALIGN.CENTER)

    def render_cobertura_consolidada(h1_cobertura):
        """Las secciones 'Cobertura de Planificación del Mes — Ajustes/IFL' traen en
        el Word dos gráficos de medidor (gauge) por alcance (General/Ingeniería/Equipo
        Móvil), además de la frase de detalle. El parser de bloques solo lee texto, así
        que esos gauges se pierden al pasar al PPTX y quedaban 4 diapositivas casi
        vacías por sección (una intro + una por alcance, solo con una frase). Se
        reemplazan por una única diapositiva de Respaldo con una tabla comparando los
        3 alcances, usando los mismos datos ya parseados por cobertura()."""
        intro = bloque(h1=h1_cobertura)
        sl = blank()
        header(sl, h1_cobertura[:95])
        slides_info.append((sl, 'Respaldo'))
        if intro and intro['caption']:
            txt(sl, intro['caption'], 0.4, 0.72, 12.5, 0.5, size=10.5, italic=True, color=C_MID)
        filas_cob = []
        for alcance in ['General', 'Ingeniería', 'Equipo Móvil']:
            cant_planif, cant_stock, uf_planif, uf_stock = cobertura(h1_cobertura, alcance)
            if cant_stock == 0 and uf_stock == 0:
                continue
            pct_cant = (cant_planif / cant_stock * 100) if cant_stock else 0
            pct_uf = (uf_planif / uf_stock * 100) if uf_stock else 0
            filas_cob.append([
                alcance, f'{cant_planif:.0f} / {cant_stock:.0f}', f'{pct_cant:.0f}%',
                f'{uf_planif:,.2f} / {uf_stock:,.2f}', f'{pct_uf:.0f}%',
            ])
        if filas_cob:
            tabla(sl, ['Alcance', 'Casos (Planif. / Vigentes)', '% Cant.', 'UF (Planif. / Vigentes)', '% UF'],
                  filas_cob, 0.4, 1.5, 12.5, 2.2, hdr_color=C_NAVY, fuente=11)
        else:
            empty_state(sl, 'Sin casos vigentes para esta planificación.')

    secciones_cobertura_vistas = set()
    for b in blocks:
        h1b = b.get('h1') or ''
        if h1b.startswith('Cobertura de Planificación'):
            if h1b not in secciones_cobertura_vistas:
                secciones_cobertura_vistas.add(h1b)
                render_cobertura_consolidada(h1b)
            continue
        if b['table'] is not None:
            render_tabla_block(b)
        else:
            render_texto_block(b)

    # ── Cierre ──
    sl = blank()
    rect(sl, 0, 0, 13.33, 7.5, fill=C_NAVY_COVER, remap=False)
    rect(sl, 0, 0, 13.33, 0.06, fill=C_TEAL, remap=False)
    rect(sl, 0.52, 0.46, 3.759, 1.0, fill=C_WHITE, remap=False)
    if os.path.exists(LOGO_PLANTILLA_PATH):
        sl.shapes.add_picture(LOGO_PLANTILLA_PATH, Inches(0.7), Inches(0.62), width=Inches(3.4))
    txt(sl, 'Gracias', 0.7, 2.6, 10.0, 1.2, size=50, bold=True, color=C_WHITE, remap=False)
    txt(sl, 'Preguntas', 0.7, 3.8, 10.0, 0.6, size=19, color=C_TEAL_LIGHT, remap=False)
    rect(sl, 0.7, 4.6, 1.2, 0.02, fill=C_TEAL, remap=False)
    txt(sl, 'JPV Asociados · Sedgwick Alliance', 0.7, 4.85, 10.0, 0.4, size=14, bold=True, color=C_WHITE, remap=False)
    txt(sl, f'Reporte Ejecutivo · {mes_nombre}', 0.7, 5.25, 10.0, 0.6, size=11, color=C_MUTED_BLUE, remap=False)

    for i, (slide, meta) in enumerate(slides_info, start=1):
        footer(slide, i, len(slides_info), meta)

    pptx_buf = io.BytesIO()
    prs.save(pptx_buf)
    return pptx_buf.getvalue()


# ---------------------------------------------------------
# BLOQUE 4.0: ORQUESTADOR PRINCIPAL DE LA VISTA
# VERSIÓN: 4.0.2 (Blindaje de identificación semanal)
# ---------------------------------------------------------
def renderizar_reporte_mensual_hitos(ajustadores_validos, target_month_id, mes_opcion, df_mes=None):
    import pandas as pd
    import streamlit as st

    st.markdown("### 🎯 Cumplimiento de Hitos del Plan Mensual")
    st.info("Hitos comprometidos en el Plan Mensual de cada ajustador para este período: cuántos fueron Realizados y cuántos quedaron con fecha objetivo vencida sin haber sido incorporados a ninguna semana. Además, cuánto se ejecutó en la semana (en UF) sin que ese caso hubiera estado nunca en el Plan Mensual.")

    filas = calcular_conciliacion_mensual(ajustadores_validos, target_month_id, df_mes)

    if not filas:
        st.warning(f"No hay Planes Mensuales registrados para «{mes_opcion}».")
        return

    df_hitos = pd.DataFrame(filas).sort_values('Ajustador').reset_index(drop=True)

    tot_comprometidos = int(df_hitos['Comprometidos'].sum())
    tot_realizados = int(df_hitos['Realizados'].sum())
    tot_vencidos = int(df_hitos['Vencidos sin Agendar'].sum())
    tot_pct = (tot_realizados / tot_comprometidos * 100) if tot_comprometidos > 0 else 0.0

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Hitos Comprometidos", tot_comprometidos)
    c2.metric("Realizados", tot_realizados)
    c3.metric("% Cumplimiento Global", f"{tot_pct:.1f}%")
    c4.metric("Vencidos sin Agendar", tot_vencidos, delta_color="inverse")

    st.dataframe(df_hitos, use_container_width=True, hide_index=True)

    # --- Flujo del Mes: Plan vs. Fuera de Plan (UF) ---
    tot_uf_plan = float(df_hitos['Plan Realizado (UF)'].sum())
    tot_uf_fuera = float(df_hitos['Fuera del Plan (UF)'].sum())
    tot_uf_fuera_mcl = float(df_hitos['Fuera del Plan — MCL (UF)'].sum())
    tot_uf_fuera_no_mcl = tot_uf_fuera - tot_uf_fuera_mcl
    tot_uf_flujo = float(df_hitos['Flujo Total del Mes (UF)'].sum())

    st.markdown("#### 💰 Flujo del Mes: Plan vs. Fuera de Plan")
    st.caption("«Fuera del Plan» son casos Operativos Realizados en la semana que nunca estuvieron en el Plan Mensual de este ajustador. Se desagrega por MCL para distinguir casos de Mayor Complejidad y Monto de los demás, pero el total (la métrica relevante del flujo del mes) considera todos los casos, no solo MCL.")
    d1, d2, d3, d4, d5 = st.columns(5)
    d1.metric("Plan Realizado (UF)", f"{tot_uf_plan:,.2f}")
    d2.metric("Fuera del Plan (UF)", f"{tot_uf_fuera:,.2f}")
    d3.metric("— de los cuales MCL (UF)", f"{tot_uf_fuera_mcl:,.2f}")
    d4.metric("— de los cuales No MCL (UF)", f"{tot_uf_fuera_no_mcl:,.2f}")
    d5.metric("Flujo Total del Mes (UF)", f"{tot_uf_flujo:,.2f}")


def renderizar_reporte_mensual_entregables(df_mes, mes_opcion):
    import pandas as pd
    import streamlit as st
    import json

    st.markdown("### 📦 Entregables Acumulados del Mes")
    st.info("Misma clasificación del Reporte de Entregables semanal, sumando todas las semanas comprendidas en este mes.")

    if df_mes.empty:
        st.warning(f"No hay datos de planificación registrados para «{mes_opcion}».")
        return

    # Estado de cierre de cada caso en el Reporte de Acciones (Base Maestra), para
    # distinguir los IFL "Realizado" cuyo caso ya está Cerrado de los que todavía
    # están "En Aprobación" — misma lógica que generar_reporte_entregables_word.
    dict_estado_caso = {}
    filepath_bm = os.path.join(PERSISTENCE_DIR, "BASE_MAESTRA.json")
    if os.path.exists(filepath_bm):
        try:
            with open(filepath_bm, 'r', encoding='utf-8') as f:
                datos_bm = json.load(f)
                for row in datos_bm.get('data', []):
                    num = str(row.get('Número de caso', '')).strip()
                    if num:
                        dict_estado_caso[num] = str(row.get('Estado', '')).strip().lower()
        except Exception:
            pass

    def _caso_cerrado(numero_caso):
        """True solo si el Reporte de Acciones confirma que el caso está Cerrado. Un
        caso no encontrado se trata como NO cerrado: ante la duda, no se da por cerrado."""
        return dict_estado_caso.get(str(numero_caso).strip(), '') == 'cerrado'

    df_informes = df_mes[df_mes['categoria'] == 'Operativa'].copy()
    df_informes = df_informes[df_informes['accion'].str.strip() != '']

    def clasificar_informe(accion):
        a = str(accion).lower()
        if 'en ajuste - revisión de cobertura' in a:
            return 'Ajustes'
        elif 'acta de inspección' in a:
            return 'Actas de Inspección'
        elif 'informe final de liquidación' in a:
            return 'Informes Finales de Liquidación'
        elif 'carta de cobertura (rechazo)' in a:
            return 'Cartas de Cobertura (Rechazo)'
        elif 'carta de análisis de pérdidas' in a:
            return 'Cartas de Análisis de Pérdidas'
        elif 'informe intermedio' in a:
            return 'Informes Intermedios'
        elif 'preliminar' in a:
            return 'Informes Preliminares'
        elif 'respuesta a impugnación' in a or 'ademdum' in a:
            return 'Respuestas a Impugnación / Adendum'
        return None

    df_informes['tipo_informe'] = df_informes['accion'].apply(clasificar_informe)
    df_informes = df_informes[df_informes['tipo_informe'].notna()].copy()

    # 'Ajustes' y 'Cartas de Análisis de Pérdidas' van juntos como una sola fila
    # (misma clasificación fusionada del Reporte de Entregables).
    orden_tipos = [
        'Actas de Inspección',
        ('Ajustes', 'Cartas de Análisis de Pérdidas'),
        'Informes Finales de Liquidación',
        'Cartas de Cobertura (Rechazo)',
        'Informes Intermedios',
        'Informes Preliminares',
        'Respuestas a Impugnación / Adendum',
    ]

    filas = []
    for tipo in orden_tipos:
        tipos_match = tipo if isinstance(tipo, tuple) else (tipo,)
        etiqueta = ' y '.join(tipos_match) if len(tipos_match) > 1 else tipo
        # Si se fusionan varios tipos, un mismo caso puede tener una fila de cada
        # uno con distinta 'accion': se deduplica solo por caso para sumarlo una vez.
        subset_dedup = ['Ajustador', 'numero_caso'] if len(tipos_match) > 1 else ['Ajustador', 'numero_caso', 'accion']
        df_tipo = df_informes[df_informes['tipo_informe'].isin(tipos_match)]
        df_tipo_dedup = (
            df_tipo.sort_values('estado_cumplimiento', ascending=False)
                   .drop_duplicates(subset=subset_dedup, keep='first')
        )
        df_realizado_tipo = df_tipo_dedup[df_tipo_dedup['estado_cumplimiento'] == 'Realizado']

        # Para IFL: de lo Realizado, lo que todavía no figura Cerrado en el Reporte de
        # Acciones se desglosa aparte como "En Aprobación".
        if tipo == 'Informes Finales de Liquidación' and not df_realizado_tipo.empty:
            cerrado_mask = df_realizado_tipo['numero_caso'].apply(_caso_cerrado)
            df_en_aprobacion = df_realizado_tipo[~cerrado_mask]
        else:
            df_en_aprobacion = df_realizado_tipo.iloc[0:0]

        # Realizado = TOTAL ejecutado (incluye lo "En Aprobación"); ese desglose se
        # muestra aparte, pero ya no se resta de este total.
        filas.append({
            'Clasificación': etiqueta,
            'Planificado — Cantidad': len(df_tipo_dedup),
            'Planificado — Hon (UF)': round(float(df_tipo_dedup['honorarios_estimados'].sum()), 2),
            'Realizado — Cantidad': len(df_realizado_tipo),
            'Realizado — Hon (UF)': round(float(df_realizado_tipo['honorarios_estimados'].sum()), 2),
            'En Aprobación — Cantidad': len(df_en_aprobacion),
            'En Aprobación — Hon (UF)': round(float(df_en_aprobacion['honorarios_estimados'].sum()), 2),
        })

    df_resumen = pd.DataFrame(filas)

    if df_resumen['Planificado — Cantidad'].sum() == 0:
        st.warning(f"No se registraron entregables clasificables para «{mes_opcion}».")
        return

    c1, c2, c3, c4, c5 = st.columns(5)
    c1.metric("Cantidad Planificada", int(df_resumen['Planificado — Cantidad'].sum()))
    c2.metric("UF Planificada", f"{df_resumen['Planificado — Hon (UF)'].sum():,.2f}")
    c3.metric("Cantidad Realizada", int(df_resumen['Realizado — Cantidad'].sum()))
    c4.metric("UF Realizada", f"{df_resumen['Realizado — Hon (UF)'].sum():,.2f}")
    c5.metric("UF En Aprobación (IFL)", f"{df_resumen['En Aprobación — Hon (UF)'].sum():,.2f}")

    # Encabezado combinado: Planificado/Realizado/En Aprobación como título,
    # Cantidad/Hon (UF) como subcolumna.
    df_resumen_mostrar = df_resumen.copy()
    df_resumen_mostrar.columns = pd.MultiIndex.from_tuples([
        ('', 'Clasificación'),
        ('Planificado', 'Cantidad'),
        ('Planificado', 'Hon (UF)'),
        ('Realizado', 'Cantidad'),
        ('Realizado', 'Hon (UF)'),
        ('En Aprobación', 'Cantidad'),
        ('En Aprobación', 'Hon (UF)'),
    ])
    st.dataframe(df_resumen_mostrar, use_container_width=True, hide_index=True)


def renderizar_reporte_mensual_entregables_por_ajustador(df_mes, mes_opcion):
    """Mismo cuadro de renderizar_reporte_mensual_entregables (Planificado/Realizado/
    Dentro de Plan/Fuera de Plan/En Aprobación), pero desglosado por cada ajustador en
    vez de agregado en un solo total general."""
    import pandas as pd
    import streamlit as st
    import json

    st.markdown("### 👤 Cumplimiento de Entregables por Ajustador")
    st.info("Mismo cuadro de «Entregables Acumulados del Mes», desglosado individualmente por cada ajustador.")

    if df_mes.empty or 'Ajustador' not in df_mes.columns:
        st.warning(f"No hay datos de planificación registrados para «{mes_opcion}».")
        return

    # Estado de cierre de cada caso (misma lógica que renderizar_reporte_mensual_entregables).
    dict_estado_caso = {}
    filepath_bm = os.path.join(PERSISTENCE_DIR, "BASE_MAESTRA.json")
    if os.path.exists(filepath_bm):
        try:
            with open(filepath_bm, 'r', encoding='utf-8') as f:
                datos_bm = json.load(f)
                for row in datos_bm.get('data', []):
                    num = str(row.get('Número de caso', '')).strip()
                    if num:
                        dict_estado_caso[num] = str(row.get('Estado', '')).strip().lower()
        except Exception:
            pass

    def _caso_cerrado(numero_caso):
        return dict_estado_caso.get(str(numero_caso).strip(), '') == 'cerrado'

    df_informes = df_mes[df_mes['categoria'] == 'Operativa'].copy()
    df_informes = df_informes[df_informes['accion'].str.strip() != '']

    def clasificar_informe(accion):
        a = str(accion).lower()
        if 'en ajuste - revisión de cobertura' in a:
            return 'Ajustes'
        elif 'acta de inspección' in a:
            return 'Actas de Inspección'
        elif 'informe final de liquidación' in a:
            return 'Informes Finales de Liquidación'
        elif 'carta de cobertura (rechazo)' in a:
            return 'Cartas de Cobertura (Rechazo)'
        elif 'carta de análisis de pérdidas' in a:
            return 'Cartas de Análisis de Pérdidas'
        elif 'informe intermedio' in a:
            return 'Informes Intermedios'
        elif 'preliminar' in a:
            return 'Informes Preliminares'
        elif 'respuesta a impugnación' in a or 'ademdum' in a:
            return 'Respuestas a Impugnación / Adendum'
        return None

    df_informes['tipo_informe'] = df_informes['accion'].apply(clasificar_informe)
    df_informes = df_informes[df_informes['tipo_informe'].notna()].copy()

    if df_informes.empty:
        st.warning(f"No se registraron entregables clasificables para «{mes_opcion}».")
        return

    # 'Ajustes' y 'Cartas de Análisis de Pérdidas' van juntos como una sola fila
    # (misma clasificación fusionada del Reporte de Entregables).
    orden_tipos = [
        'Actas de Inspección',
        ('Ajustes', 'Cartas de Análisis de Pérdidas'),
        'Informes Finales de Liquidación',
        'Cartas de Cobertura (Rechazo)',
        'Informes Intermedios',
        'Informes Preliminares',
        'Respuestas a Impugnación / Adendum',
    ]

    ajustadores_con_informes = sorted(df_informes['Ajustador'].dropna().astype(str).str.strip().unique())
    if not ajustadores_con_informes:
        st.warning(f"No se registraron entregables clasificables para «{mes_opcion}».")
        return

    for ajustador in ajustadores_con_informes:
        df_informes_aj = df_informes[df_informes['Ajustador'].astype(str).str.strip() == ajustador]

        filas = []
        for tipo in orden_tipos:
            tipos_match = tipo if isinstance(tipo, tuple) else (tipo,)
            etiqueta = ' y '.join(tipos_match) if len(tipos_match) > 1 else tipo
            # Si se fusionan varios tipos, un mismo caso puede tener una fila de cada
            # uno con distinta 'accion': se deduplica solo por caso para sumarlo una vez.
            subset_dedup = ['Ajustador', 'numero_caso'] if len(tipos_match) > 1 else ['Ajustador', 'numero_caso', 'accion']
            df_tipo = df_informes_aj[df_informes_aj['tipo_informe'].isin(tipos_match)]
            df_tipo_dedup = (
                df_tipo.sort_values('estado_cumplimiento', ascending=False)
                       .drop_duplicates(subset=subset_dedup, keep='first')
            )
            df_realizado_tipo = df_tipo_dedup[df_tipo_dedup['estado_cumplimiento'] == 'Realizado']

            # Para IFL: de lo Realizado, lo que todavía no figura Cerrado en el Reporte
            # de Acciones se desglosa aparte como "En Aprobación" (y queda fuera del
            # cálculo de Dentro/Fuera de Plan, igual que en el Word).
            if tipo == 'Informes Finales de Liquidación' and not df_realizado_tipo.empty:
                cerrado_mask = df_realizado_tipo['numero_caso'].apply(_caso_cerrado)
                df_firme = df_realizado_tipo[cerrado_mask]
                df_en_aprobacion = df_realizado_tipo[~cerrado_mask]
            else:
                df_firme = df_realizado_tipo
                df_en_aprobacion = df_realizado_tipo.iloc[0:0]

            # Dentro de Plan / Fuera de Plan se calculan sobre lo Realizado FIRME (sin
            # los "En Aprobación"), usando el mismo id_mcl_origen que calcular_conciliacion_mensual,
            # así las tres columnas suman exactamente el Realizado total sin duplicar casos.
            if df_firme.empty:
                n_dentro_plan = n_fuera_plan = 0
                uf_dentro_plan = uf_fuera_plan = 0.0
            else:
                if 'id_mcl_origen' in df_firme.columns:
                    dentro_plan_mask = df_firme['id_mcl_origen'].apply(_campo_valido)
                else:
                    dentro_plan_mask = pd.Series(False, index=df_firme.index)
                df_dentro_plan = df_firme[dentro_plan_mask]
                df_fuera_plan = df_firme[~dentro_plan_mask]
                n_dentro_plan = len(df_dentro_plan)
                uf_dentro_plan = df_dentro_plan['honorarios_estimados'].sum()
                n_fuera_plan = len(df_fuera_plan)
                uf_fuera_plan = df_fuera_plan['honorarios_estimados'].sum()

            filas.append({
                'Clasificación': etiqueta,
                'Planificado — Cantidad': len(df_tipo_dedup),
                'Planificado — Hon (UF)': round(float(df_tipo_dedup['honorarios_estimados'].sum()), 2),
                'Realizado — Cantidad': len(df_realizado_tipo),
                'Realizado — Hon (UF)': round(float(df_realizado_tipo['honorarios_estimados'].sum()), 2),
                'Dentro de Plan — Cantidad': n_dentro_plan,
                'Dentro de Plan — Hon (UF)': round(float(uf_dentro_plan), 2),
                'Fuera de Plan — Cantidad': n_fuera_plan,
                'Fuera de Plan — Hon (UF)': round(float(uf_fuera_plan), 2),
                'En Aprobación — Cantidad': len(df_en_aprobacion),
                'En Aprobación — Hon (UF)': round(float(df_en_aprobacion['honorarios_estimados'].sum()), 2),
            })

        df_resumen_aj = pd.DataFrame(filas)
        if df_resumen_aj['Planificado — Cantidad'].sum() == 0 and df_resumen_aj['Realizado — Cantidad'].sum() == 0:
            continue

        with st.expander(f"👤 {ajustador}", expanded=False):
            df_mostrar = df_resumen_aj.copy()
            df_mostrar.columns = pd.MultiIndex.from_tuples([
                ('', 'Clasificación'),
                ('Planificado', 'Cantidad'), ('Planificado', 'Hon (UF)'),
                ('Realizado', 'Cantidad'), ('Realizado', 'Hon (UF)'),
                ('Dentro de Plan', 'Cantidad'), ('Dentro de Plan', 'Hon (UF)'),
                ('Fuera de Plan', 'Cantidad'), ('Fuera de Plan', 'Hon (UF)'),
                ('En Aprobación', 'Cantidad'), ('En Aprobación', 'Hon (UF)'),
            ])
            st.dataframe(df_mostrar, use_container_width=True, hide_index=True)


def renderizar_reporte_mensual_facturacion(df_mes, mes_opcion):
    import pandas as pd
    import streamlit as st

    st.markdown("### 💰 Facturación y WIP del Mes")
    st.info("Honorarios (UF) de las tareas Realizadas en el mes: ingreso efectivo facturable (Informes Finales de Liquidación / Cartas de Cobertura-Rechazo) versus valor potencial traccionado (resto del trabajo operativo en proceso).")

    if df_mes.empty:
        st.warning(f"No hay datos de planificación registrados para «{mes_opcion}».")
        return

    df_realizados = df_mes[df_mes['estado_cumplimiento'] == 'Realizado'].copy()
    if df_realizados.empty:
        st.info("No se registran tareas Realizadas en este mes todavía.")
        return

    df_facturable, df_wip = calcular_caja_wip(df_realizados)
    uf_facturables_caja = df_facturable['honorarios_estimados'].sum()
    uf_traccionadas_wip = df_wip['honorarios_estimados'].sum()

    c1, c2 = st.columns(2)
    c1.metric("Ingreso Efectivo Facturable (Cierres/Rechazos)", f"{uf_facturables_caja:,.2f} UF", delta="Directo a Caja", delta_color="normal")
    c2.metric("Valor Potencial Traccionado (WIP / Proceso)", f"{uf_traccionadas_wip:,.2f} UF", delta="Esfuerzo Operativo", delta_color="off")

    ajustadores_con_movimiento = sorted(set(df_facturable['Ajustador']).union(set(df_wip['Ajustador'])))
    filas = []
    for ajustador in ajustadores_con_movimiento:
        uf_fact = df_facturable[df_facturable['Ajustador'] == ajustador]['honorarios_estimados'].sum()
        uf_wip = df_wip[df_wip['Ajustador'] == ajustador]['honorarios_estimados'].sum()
        filas.append({
            'Ajustador': ajustador,
            'UF Facturable': round(float(uf_fact), 2),
            'UF WIP': round(float(uf_wip), 2),
            'UF Total': round(float(uf_fact + uf_wip), 2),
        })

    if filas:
        df_resumen_aj = pd.DataFrame(filas).sort_values('UF Total', ascending=False).reset_index(drop=True)
        st.dataframe(df_resumen_aj, use_container_width=True, hide_index=True)


def renderizar_reporte_mensual_tendencia(df_mes, dias_mes_target, mes_opcion):
    import pandas as pd
    import streamlit as st
    import plotly.graph_objects as go
    from datetime import timedelta

    st.markdown("### 📈 Tendencia Semana a Semana del Mes")
    st.info("Evolución de la carga planificada, lo efectivamente realizado y la adherencia al plan, semana a semana dentro del mes seleccionado.")

    if df_mes.empty:
        st.warning(f"No hay datos de planificación registrados para «{mes_opcion}».")
        return

    grupos_semana = {}
    for d in dias_mes_target:
        lunes = d - timedelta(days=d.weekday())
        grupos_semana.setdefault(lunes, []).append(d)

    filas = []
    for lunes in sorted(grupos_semana.keys()):
        dias_grupo = grupos_semana[lunes]
        domingo = lunes + timedelta(days=6)
        df_sem = df_mes[df_mes['fecha_filtro'].isin(dias_grupo)]

        planificadas = len(df_sem[df_sem['tipo_actividad'] == 'Programada'])
        planificadas_hechas = len(df_sem[(df_sem['tipo_actividad'] == 'Programada') & (df_sem['estado_cumplimiento'] == 'Realizado')])
        adherencia = (planificadas_hechas / planificadas * 100) if planificadas > 0 else 0.0

        etiqueta = f"{lunes.strftime('%d/%m')}–{domingo.strftime('%d/%m')}"
        filas.append({
            'Semana': etiqueta,
            'Planificadas': planificadas,
            'Realizadas': planificadas_hechas,
            'Adherencia %': round(adherencia, 1),
        })

    df_tendencia = pd.DataFrame(filas)

    if df_tendencia['Planificadas'].sum() == 0 and df_tendencia['Realizadas'].sum() == 0:
        st.warning(f"No se registraron tareas programadas para «{mes_opcion}».")
        return

    fig = go.Figure()
    fig.add_trace(go.Bar(x=df_tendencia['Semana'], y=df_tendencia['Planificadas'], name='Planificadas', marker_color='#B0C4DE'))
    fig.add_trace(go.Bar(x=df_tendencia['Semana'], y=df_tendencia['Realizadas'], name='Realizadas', marker_color='#217346'))
    fig.add_trace(go.Scatter(
        x=df_tendencia['Semana'], y=df_tendencia['Adherencia %'], name='Adherencia %',
        mode='lines+markers', yaxis='y2', line=dict(color='#C0392B', width=3)
    ))
    fig.update_layout(
        barmode='group',
        yaxis=dict(title='N° de Tareas'),
        yaxis2=dict(title='Adherencia %', overlaying='y', side='right', range=[0, 100]),
        legend=dict(orientation='h', yanchor='bottom', y=1.02, xanchor='right', x=1),
        margin=dict(t=60),
    )
    st.plotly_chart(fig, use_container_width=True)
    st.dataframe(df_tendencia, use_container_width=True, hide_index=True)


def renderizar_reporte_mensual_casos(dias_mes_target, mes_opcion):
    import pandas as pd
    import pytz
    import streamlit as st
    from datetime import datetime

    st.markdown("### 🆕 Casos Nuevos del Mes y Preliminares Pendientes")

    df_bm = load_master_base()
    if df_bm is None or df_bm.empty:
        st.warning("No hay Base Maestra cargada para calcular esta sección.")
        return

    col_caso = 'Número de caso' if 'Número de caso' in df_bm.columns else df_bm.columns[0]
    col_div = 'División' if 'División' in df_bm.columns else df_bm.columns[3]
    col_nick = 'Nickname' if 'Nickname' in df_bm.columns else df_bm.columns[2]
    col_corr = 'Corredora' if 'Corredora' in df_bm.columns else df_bm.columns[7]
    col_aj = 'Ajustador senior' if 'Ajustador senior' in df_bm.columns else df_bm.columns[9]
    col_aseg = 'Asegurado' if 'Asegurado' in df_bm.columns else df_bm.columns[11]
    col_creado = 'Creado en' if 'Creado en' in df_bm.columns else (df_bm.columns[20] if len(df_bm.columns) > 20 else None)
    col_estado = 'Estado' if 'Estado' in df_bm.columns else (df_bm.columns[18] if len(df_bm.columns) > 18 else None)
    col_subestado = 'Sub estado' if 'Sub estado' in df_bm.columns else (df_bm.columns[19] if len(df_bm.columns) > 19 else None)
    col_aseguradora = 'Compañía de seguros' if 'Compañía de seguros' in df_bm.columns else (df_bm.columns[6] if len(df_bm.columns) > 6 else None)
    col_preliminar = 'Informe inicial completado' if 'Informe inicial completado' in df_bm.columns else (df_bm.columns[44] if len(df_bm.columns) > 44 else None)
    col_asignacion = 'Fecha de asignación' if 'Fecha de asignación' in df_bm.columns else (df_bm.columns[23] if len(df_bm.columns) > 23 else None)

    if col_creado is None:
        st.warning("La Base Maestra no tiene columna de Fecha de Creación.")
        return

    df_bm_n = df_bm.copy()
    df_bm_n['_fecha_creacion'] = df_bm_n[col_creado].apply(parsear_fecha_flexible)
    df_bm_n['_division'] = df_bm_n[col_div].apply(lambda x: str(x).strip() or 'Sin División Asignada')

    dict_dias_asignacion = {}
    if col_asignacion is not None:
        hoy_ref = datetime.now(pytz.timezone('America/Santiago')).date()
        df_bm_n['_fecha_asignacion'] = df_bm_n[col_asignacion].apply(parsear_fecha_flexible)
        # zip() en vez de .iterrows(): ver nota equivalente en generar_reporte_entregables_word.
        for num, fa in zip(df_bm_n[col_caso].astype(str).str.strip(), df_bm_n['_fecha_asignacion']):
            if num and fa is not None:
                dict_dias_asignacion[num] = (hoy_ref - fa).days

    fecha_ini, fecha_fin = min(dias_mes_target), max(dias_mes_target)
    df_casos_nuevos = df_bm_n[
        df_bm_n['_fecha_creacion'].notna() &
        (df_bm_n['_fecha_creacion'] >= fecha_ini) &
        (df_bm_n['_fecha_creacion'] <= fecha_fin)
    ].copy()

    df_sin_preliminar = pd.DataFrame()
    if col_estado is not None and col_preliminar is not None:
        df_sin_preliminar = df_bm_n[
            (df_bm_n[col_estado].astype(str).str.strip().str.lower() != 'cerrado') &
            (~df_bm_n[col_preliminar].apply(es_si))
        ].copy()

    st.markdown(f"**Casos Nuevos del Mes ({mes_opcion}): {len(df_casos_nuevos)}**")
    if not df_casos_nuevos.empty:
        tabla_cn = df_casos_nuevos[[col_aj, col_caso, col_nick, col_aseg, col_corr, '_fecha_creacion', '_division']].copy()
        tabla_cn.columns = ['Ajustador', 'N° Caso', 'Nickname', 'Asegurado', 'Corredora', 'Fecha de Creación', 'División']
        tabla_cn = tabla_cn.sort_values(['División', 'Fecha de Creación'])
        st.dataframe(tabla_cn, use_container_width=True, hide_index=True)
    else:
        st.info("No se registraron casos nuevos en este mes.")

    st.markdown(f"**Casos Vigentes sin Informe Preliminar: {len(df_sin_preliminar)}**")
    st.caption("Incluye todos los casos vigentes (no solo los del mes). Color según días desde la Fecha de Asignación: 🟢 0-5 días · 🟡 6 días · 🔴 7+ días.")
    if not df_sin_preliminar.empty:
        tabla_sp = df_sin_preliminar.copy()
        tabla_sp['Días desde Asignación'] = tabla_sp[col_caso].astype(str).str.strip().map(dict_dias_asignacion)

        cols_sp = [col_aj, col_caso, col_nick, col_aseg]
        nombres_sp = ['Ajustador', 'N° Caso', 'Nickname', 'Asegurado']
        if col_aseguradora:
            cols_sp.append(col_aseguradora)
            nombres_sp.append('Aseguradora')
        if col_estado:
            cols_sp.append(col_estado)
            nombres_sp.append('Estado')
        if col_subestado:
            cols_sp.append(col_subestado)
            nombres_sp.append('Sub estado')
        cols_sp += ['_fecha_creacion', '_division', 'Días desde Asignación']
        nombres_sp += ['Fecha de Creación', 'División', 'Días desde Asignación']

        tabla_sp = tabla_sp[cols_sp].copy()
        tabla_sp.columns = nombres_sp
        tabla_sp = tabla_sp.sort_values(['División', 'Fecha de Creación'])

        def colorear_fila(row):
            dias = row['Días desde Asignación']
            if pd.isna(dias):
                return [''] * len(row)
            if dias <= 5:
                color = 'background-color: #C6EFCE'
            elif dias == 6:
                color = 'background-color: #FFEB9C'
            else:
                color = 'background-color: #FFC7CE'
            return [color] * len(row)

        st.dataframe(tabla_sp.style.apply(colorear_fila, axis=1), use_container_width=True, hide_index=True)
    else:
        st.success("Todos los casos vigentes cuentan con Informe Preliminar.")


def renderizar_observaciones_sin_preliminar():
    """Tabla editable de 'Casos sin Informe Preliminar' con una columna de Observaciones
    (razón de no envío). Persiste por N° de caso (ver load/save_observaciones_sin_preliminar)
    y alimenta la columna 'Observaciones' de la sección 2 del Reporte de Entregables Word."""
    import pandas as pd
    import pytz
    import streamlit as st
    from datetime import datetime

    st.markdown("### 📝 Casos sin Informe Preliminar — Observaciones")
    st.info("Indica la razón de no envío del Preliminar para cada caso. Queda guardada por N° de caso y aparecerá en el Reporte de Entregables (Word); se recuerda la próxima vez que el caso siga en este listado, hasta que se actualice o consiga su Preliminar.")

    df_bm_obs = load_master_base()
    if df_bm_obs is None or df_bm_obs.empty:
        st.warning("No hay Base Maestra cargada para calcular esta sección.")
        return

    col_caso_obs = 'Número de caso' if 'Número de caso' in df_bm_obs.columns else df_bm_obs.columns[0]
    col_nick_obs = 'Nickname' if 'Nickname' in df_bm_obs.columns else df_bm_obs.columns[2]
    col_div_obs = 'División' if 'División' in df_bm_obs.columns else df_bm_obs.columns[3]
    col_aj_obs = 'Ajustador senior' if 'Ajustador senior' in df_bm_obs.columns else df_bm_obs.columns[9]
    col_aseg_obs = 'Asegurado' if 'Asegurado' in df_bm_obs.columns else df_bm_obs.columns[11]
    col_estado_obs = 'Estado' if 'Estado' in df_bm_obs.columns else (df_bm_obs.columns[18] if len(df_bm_obs.columns) > 18 else None)
    col_preliminar_obs = 'Informe inicial completado' if 'Informe inicial completado' in df_bm_obs.columns else (df_bm_obs.columns[44] if len(df_bm_obs.columns) > 44 else None)
    col_asignacion_obs = 'Fecha de asignación' if 'Fecha de asignación' in df_bm_obs.columns else (df_bm_obs.columns[23] if len(df_bm_obs.columns) > 23 else None)

    if col_estado_obs is None or col_preliminar_obs is None:
        st.warning("La Base Maestra no tiene las columnas necesarias (Estado / Informe inicial completado).")
        return

    df_sp_obs = df_bm_obs[
        (df_bm_obs[col_estado_obs].astype(str).str.strip().str.lower() != 'cerrado') &
        (~df_bm_obs[col_preliminar_obs].apply(es_si))
    ].copy()

    if df_sp_obs.empty:
        st.success("Todos los casos vigentes cuentan con Informe Preliminar.")
        return

    hoy_ref_obs = datetime.now(pytz.timezone('America/Santiago')).date()
    if col_asignacion_obs is not None:
        df_sp_obs['_dias_asignacion'] = df_sp_obs[col_asignacion_obs].apply(
            lambda v: (hoy_ref_obs - parsear_fecha_flexible(v)).days if parsear_fecha_flexible(v) is not None else None
        )
    else:
        df_sp_obs['_dias_asignacion'] = None

    observaciones_guardadas = load_observaciones_sin_preliminar()
    df_sp_obs['_caso_str'] = df_sp_obs[col_caso_obs].astype(str).str.strip()
    df_sp_obs['Observación'] = df_sp_obs['_caso_str'].apply(
        lambda c: observaciones_guardadas.get(c, {}).get('observacion', '')
    )

    tabla_obs = df_sp_obs[[col_aj_obs, '_caso_str', col_nick_obs, col_aseg_obs, col_div_obs, '_dias_asignacion', 'Observación']].copy()
    tabla_obs.columns = ['Ajustador', 'N° Caso', 'Nickname', 'Asegurado', 'División', 'Días desde Asignación', 'Observación']
    tabla_obs = tabla_obs.sort_values(['División', 'N° Caso']).reset_index(drop=True)

    tabla_obs_editada = st.data_editor(
        tabla_obs,
        column_config={
            'Ajustador': st.column_config.TextColumn(disabled=True),
            'N° Caso': st.column_config.TextColumn(disabled=True),
            'Nickname': st.column_config.TextColumn(disabled=True),
            'Asegurado': st.column_config.TextColumn(disabled=True),
            'División': st.column_config.TextColumn(disabled=True),
            'Días desde Asignación': st.column_config.NumberColumn(disabled=True),
            'Observación': st.column_config.TextColumn('Observación (razón de no envío)', width='large'),
        },
        hide_index=True,
        use_container_width=True,
        key="editor_obs_sin_preliminar"
    )

    if st.button("💾 Guardar Observaciones", key="btn_guardar_obs_sin_preliminar"):
        fecha_guardado_obs = datetime.now(pytz.timezone('America/Santiago')).strftime("%Y-%m-%d %H:%M:%S")
        for _, fila_obs in tabla_obs_editada.iterrows():
            caso_obs = str(fila_obs['N° Caso']).strip()
            texto_obs = str(fila_obs['Observación'] or '').strip()
            if texto_obs:
                observaciones_guardadas[caso_obs] = {"observacion": texto_obs, "fecha_actualizacion": fecha_guardado_obs}
            elif caso_obs in observaciones_guardadas:
                del observaciones_guardadas[caso_obs]
        if save_observaciones_sin_preliminar(observaciones_guardadas):
            st.success("Observaciones guardadas.")
            st.rerun()
        else:
            st.error("No se guardaron las observaciones: falló el guardado en la nube (ver mensaje de error arriba). Intenta de nuevo.")


def vista_reportes():
    import streamlit as st
    import calendar
    import pytz
    from datetime import datetime, timedelta

    st.title("📊 Tablero de Control y Planificación")

    tab_semanal, tab_mensual = st.tabs(["📅 Reportes Semanales", "🗓️ Reportes Mensuales"])

    with tab_semanal:
        col_radio, col_btn = st.columns([2, 1])
        with col_radio:
            week_id_obj = st.radio(
                "Seleccione la semana a reportar:",
                ["Semana Pasada", "Semana Actual", "Próxima Semana"],
                index=1,
                horizontal=True
            )
        with col_btn:
            st.markdown("<br>", unsafe_allow_html=True)
            forzar_sync = st.button("🔄 Sincronizar Nube ahora", type="primary", use_container_width=True)

        if week_id_obj == "Semana Pasada":
            offset = -1
        elif week_id_obj == "Semana Actual":
            offset = 0
        else:
            offset = 1

        hoy = ahora_chile()
        # Calculamos la fecha base del periodo seleccionado
        fecha_referencia = hoy + timedelta(weeks=offset)
        # Obtenemos el lunes de esa semana
        lunes = fecha_referencia - timedelta(days=fecha_referencia.weekday())
        dias_semana_target = [(lunes + timedelta(days=i)).date() for i in range(7)]

        target_week_id = get_week_identifier(offset)

        # 4.2 Llamada al motor de datos (cacheada: st.tabs ejecuta el contenido de las
        # 3 pestañas en cada clic, no solo la visible, y esta misma llamada se repite
        # para Mensual más abajo con otro rango de fechas)
        df_week, df_raw, ajustadores_validos = sincronizar_y_cargar_datos_cacheado(forzar_sync, dias_semana_target)

        tab_dashboard, tab_operacional, tab_gantt = st.tabs([
            "📈 Dashboard Ejecutivo (BI)",
            "📋 Reporte Operacional de Equipo",
            "📊 Carta Gantt Operativa",
        ])

        with tab_dashboard:
            renderizar_dashboard_ejecutivo(df_week, target_week_id, week_id_obj)
        with tab_operacional:
            renderizar_reporte_operacional(df_week, df_raw, ajustadores_validos, target_week_id, week_id_obj)
        with tab_gantt:
            renderizar_carta_gantt(df_week, df_raw, dias_semana_target, target_week_id, week_id_obj)

        if week_id_obj in ("Semana Actual", "Semana Pasada"):
            st.markdown("---")
            renderizar_observaciones_sin_preliminar()

        # --- CENTRO DE DESCARGAS: reportes agrupados por tema, en vez de una lista de botones ---
        st.markdown("---")
        st.subheader("📥 Centro de Descargas")

        if week_id_obj in ("Semana Actual", "Semana Pasada"):
            grupo_descargas("📦 Entregables", "#10AA9E")
            if week_id_obj == "Semana Pasada":
                fila_descarga("WORD", C_BADGE_WORD, "Reporte de Entregables Ejecutados",
                                "Informes Finales, Intermedios y Preliminares comprometidos esta semana, separados por estado de cumplimiento.")
            else:
                fila_descarga("WORD", C_BADGE_WORD, "Reporte de Entregables Planificados",
                                "Informes Finales, Intermedios y Preliminares planificados para esta semana, separados por estado de cumplimiento a la fecha.")
            if st.button("📥 Generar", type="primary", use_container_width=True, key="btn_gen_entregables_semanal"):
                try:
                    word_bytes = generar_reporte_entregables_word(df_week, week_id_obj, dias_semana_target, tipo_periodo="Semanal")
                    st.download_button(
                        label="⬇️ Descargar Reporte de Entregables",
                        data=word_bytes,
                        file_name=f"Reporte_Entregables_{target_week_id}.docx",
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                        type="primary",
                        key="dl_entregables_semanal"
                    )
                except Exception as e:
                    st.error(f"Error al generar el reporte: {e}")

            fila_descarga("WORD", C_BADGE_WORD, "Preliminares Pendientes",
                            "Casos vigentes sin Informe Preliminar completado, con fecha de inspección (agendada o realizada).")
            if st.button("📥 Generar", type="primary", use_container_width=True, key="btn_gen_preliminares_semanal"):
                try:
                    word_bytes_prelim = generar_reporte_preliminares_pendientes_word()
                    st.download_button(
                        label="⬇️ Descargar Reporte de Preliminares Pendientes",
                        data=word_bytes_prelim,
                        file_name=f"Reporte_Preliminares_Pendientes_{target_week_id}.docx",
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                        type="primary",
                        key="dl_preliminares_semanal"
                    )
                except Exception as e:
                    st.error(f"Error al generar el reporte: {e}")

        grupo_descargas("🔴 Seguimiento de Casos", "#D9534F")
        fila_descarga("WORD", C_BADGE_WORD, "Casos Sin Movimiento (> 21 días)",
                        "Casos vigentes que no registran actividad en la Base Maestra ni en el histórico de planificación en los últimos 21 días. Ordenados por Ajustador.")
        if st.button("📥 Generar", type="primary", use_container_width=True, key="btn_sin_mov"):
            with st.spinner("Analizando casos..."):
                try:
                    word_bytes, error_msg = generar_reporte_sin_movimiento_word(df_raw)
                    if error_msg:
                        st.error(error_msg)
                    else:
                        st.download_button(
                            label="⬇️ Descargar Reporte Casos Sin Movimiento",
                            data=word_bytes,
                            file_name=f"Casos_Sin_Movimiento_{target_week_id}.docx",
                            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                            type="primary",
                            key="dl_sin_mov"
                        )
                except Exception as e:
                    st.error(f"Error al generar el reporte: {e}")

    with tab_mensual:
        col_radio_m, col_btn_m = st.columns([2, 1])
        with col_radio_m:
            mes_opcion = st.radio(
                "Seleccione el mes a reportar:",
                ["Mes Actual", "Mes Pasado"],
                index=0,
                horizontal=True,
                key="reportes_mes_opcion"
            )
        with col_btn_m:
            st.markdown("<br>", unsafe_allow_html=True)
            forzar_sync_mes = st.button("🔄 Sincronizar Nube ahora", type="primary", use_container_width=True, key="btn_sync_mensual")

        offset_mes = 0 if mes_opcion == "Mes Actual" else -1
        target_month_id = get_month_identifier(offset_mes)

        ahora_chile_mes = datetime.now(pytz.timezone('America/Santiago'))
        anio_target = ahora_chile_mes.year
        mes_target = ahora_chile_mes.month + offset_mes
        while mes_target < 1:
            mes_target += 12
            anio_target -= 1
        ultimo_dia_mes = calendar.monthrange(anio_target, mes_target)[1]
        dias_mes_target = [datetime(anio_target, mes_target, d).date() for d in range(1, ultimo_dia_mes + 1)]

        df_mes, df_mes_raw, ajustadores_validos_mes = sincronizar_y_cargar_datos_cacheado(forzar_sync_mes, dias_mes_target)

        renderizar_reporte_mensual_hitos(ajustadores_validos_mes, target_month_id, mes_opcion, df_mes)
        st.markdown("---")
        renderizar_reporte_mensual_entregables(df_mes, mes_opcion)
        st.markdown("---")
        renderizar_reporte_mensual_entregables_por_ajustador(df_mes, mes_opcion)
        st.markdown("---")
        renderizar_reporte_mensual_facturacion(df_mes, mes_opcion)
        st.markdown("---")
        renderizar_reporte_mensual_tendencia(df_mes, dias_mes_target, mes_opcion)
        st.markdown("---")
        renderizar_reporte_mensual_casos(dias_mes_target, mes_opcion)

        # --- CENTRO DE DESCARGAS: reportes del mes agrupados por tema ---
        st.markdown("---")
        st.subheader("📥 Centro de Descargas")
        grupo_descargas("📦 Entregables", "#10AA9E")

        if mes_opcion == "Mes Pasado":
            fila_descarga("WORD", C_BADGE_WORD, "Reporte de Entregables Ejecutados",
                            "Informes Finales, Intermedios y Preliminares comprometidos durante el mes, separados por estado de cumplimiento.")
        else:
            fila_descarga("WORD", C_BADGE_WORD, "Reporte de Entregables Planificados",
                            "Informes Finales, Intermedios y Preliminares planificados para este mes, separados por estado de cumplimiento a la fecha.")
        if st.button("📥 Generar", type="primary", use_container_width=True, key="btn_gen_entregables_mensual"):
            try:
                word_bytes_mes = generar_reporte_entregables_word(df_mes, mes_opcion, dias_mes_target, tipo_periodo="Mensual")
                st.download_button(
                    label="⬇️ Descargar Reporte de Entregables del Mes",
                    data=word_bytes_mes,
                    file_name=f"Reporte_Entregables_Mensual_{target_month_id}.docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    type="primary",
                    key="dl_entregables_mensual"
                )
            except Exception as e:
                st.error(f"Error al generar el reporte: {e}")

        fila_descarga("PPTX", C_BADGE_PPTX, "Reporte Ejecutivo del Mes",
                        "Grandes resúmenes (Entregables, por Área, Distribución de Estado, Casos Nuevos y Cobertura) + todo el detalle como respaldo al final.")
        if st.button("📥 Generar", type="primary", use_container_width=True, key="btn_gen_ejecutivo_mensual"):
            try:
                pptx_bytes_mes = generar_reporte_ejecutivo_pptx(df_mes, mes_opcion, dias_mes_target)
                st.download_button(
                    label="⬇️ Descargar Reporte Ejecutivo del Mes",
                    data=pptx_bytes_mes,
                    file_name=f"Reporte_Ejecutivo_Mensual_{target_month_id}.pptx",
                    mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                    type="primary",
                    key="dl_ejecutivo_mensual"
                )
            except Exception as e:
                st.error(f"Error al generar el reporte: {e}")

        fila_descarga("WORD", C_BADGE_WORD, "Preliminares Pendientes",
                        "Casos vigentes sin Informe Preliminar completado, con fecha de inspección (agendada o realizada).")
        if st.button("📥 Generar", type="primary", use_container_width=True, key="btn_gen_preliminares_mensual"):
            try:
                word_bytes_prelim_mes = generar_reporte_preliminares_pendientes_word()
                st.download_button(
                    label="⬇️ Descargar Reporte de Preliminares Pendientes",
                    data=word_bytes_prelim_mes,
                    file_name=f"Reporte_Preliminares_Pendientes_{target_month_id}.docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    type="primary",
                    key="dl_preliminares_mensual"
                )
            except Exception as e:
                st.error(f"Error al generar el reporte: {e}")


# ---------------------------------------------------------
# BLOQUE PRINCIPAL: ENRUTADOR DE NAVEGACIÓN
# ---------------------------------------------------------
def main():
    # --- ACCESO GENERAL A LA APP (opcional: solo se activa si hay 'app_password'
    # configurada en Secrets). Sin esto, cualquiera con el link a la app en Streamlit
    # Cloud puede ver y sobrescribir datos de asegurados y montos sin autenticarse. ---
    import hmac
    try:
        app_password_secret = st.secrets.get("app_password")
    except Exception:
        app_password_secret = None

    if app_password_secret and not st.session_state.get('acceso_general_ok'):
        MAX_INTENTOS_ACCESO = 5
        BLOQUEO_ACCESO_MINUTOS = 5
        ahora_acceso = ahora_chile()
        bloqueado_hasta_acceso = st.session_state.get('acceso_bloqueado_hasta')

        st.title("🔒 Acceso restringido")
        st.caption("Planificador Semanal JPV — ingresa la contraseña de acceso para continuar.")

        if bloqueado_hasta_acceso and ahora_acceso < bloqueado_hasta_acceso:
            minutos_restantes = int((bloqueado_hasta_acceso - ahora_acceso).total_seconds() // 60) + 1
            st.error(f"🔒 Demasiados intentos fallidos. Intenta de nuevo en {minutos_restantes} minuto(s).")
            st.stop()

        if bloqueado_hasta_acceso:
            st.session_state['acceso_bloqueado_hasta'] = None
            st.session_state['acceso_intentos_fallidos'] = 0

        acceso_pwd_input = st.text_input("Contraseña de acceso", type="password", key="acceso_pwd_input")
        if st.button("Ingresar", key="btn_acceso_login"):
            if hmac.compare_digest(str(acceso_pwd_input), str(app_password_secret)):
                st.session_state['acceso_general_ok'] = True
                st.session_state['acceso_intentos_fallidos'] = 0
                st.rerun()
            else:
                intentos = st.session_state.get('acceso_intentos_fallidos', 0) + 1
                st.session_state['acceso_intentos_fallidos'] = intentos
                if intentos >= MAX_INTENTOS_ACCESO:
                    st.session_state['acceso_bloqueado_hasta'] = ahora_acceso + timedelta(minutes=BLOQUEO_ACCESO_MINUTOS)
                    st.error(f"🔒 Demasiados intentos fallidos. Acceso bloqueado por {BLOQUEO_ACCESO_MINUTOS} minutos.")
                else:
                    st.error(f"Contraseña incorrecta. Intento {intentos} de {MAX_INTENTOS_ACCESO}.")
        st.stop()

    st.sidebar.image("https://img.icons8.com/color/96/000000/engineering.png", width=60)
    st.sidebar.title("Navegación OpsControl")

    opciones_menu = ["Planificador Mensual", "Planificador Semanal", "Programa Diario", "Reportes de Gestión"]
    if st.session_state.get('es_admin'):
        opciones_menu.append("🔐 Administrador")

    opcion = st.sidebar.radio(
        "Ir a:",
        opciones_menu
    )

    st.sidebar.markdown("---")
    render_sidebar_base_maestra()
    st.sidebar.markdown("---")

    # --- ACCESO DE ADMINISTRADOR (discreto, restringido por contraseña) ---
    # No aparece en el menú "Ir a:" hasta que se ingresa la contraseña correcta.
    with st.sidebar.expander("⚙️", expanded=False):
        if not st.session_state.get('es_admin'):
            import hmac
            MAX_INTENTOS_ADMIN = 5
            BLOQUEO_ADMIN_MINUTOS = 5
            ahora_admin = ahora_chile()
            bloqueado_hasta = st.session_state.get('admin_bloqueado_hasta')
            if bloqueado_hasta and ahora_admin < bloqueado_hasta:
                minutos_restantes = int((bloqueado_hasta - ahora_admin).total_seconds() // 60) + 1
                st.error(f"🔒 Demasiados intentos fallidos. Intenta de nuevo en {minutos_restantes} minuto(s).")
            else:
                if bloqueado_hasta:
                    # El bloqueo ya expiró: se limpia para no quedar comparando fechas vencidas en cada render.
                    st.session_state['admin_bloqueado_hasta'] = None
                    st.session_state['admin_intentos_fallidos'] = 0
                admin_pwd_input = st.text_input("Acceso administrador", type="password", key="admin_pwd_input")
                if st.button("Ingresar", key="btn_admin_login"):
                    try:
                        admin_pwd_secret = st.secrets.get("admin_password")
                    except Exception:
                        admin_pwd_secret = None
                    if not admin_pwd_secret:
                        st.error("El acceso de administrador no está configurado (falta 'admin_password' en Secrets).")
                    elif hmac.compare_digest(str(admin_pwd_input), str(admin_pwd_secret)):
                        st.session_state['es_admin'] = True
                        st.session_state['admin_intentos_fallidos'] = 0
                        st.rerun()
                    else:
                        intentos = st.session_state.get('admin_intentos_fallidos', 0) + 1
                        st.session_state['admin_intentos_fallidos'] = intentos
                        if intentos >= MAX_INTENTOS_ADMIN:
                            st.session_state['admin_bloqueado_hasta'] = ahora_admin + timedelta(minutes=BLOQUEO_ADMIN_MINUTOS)
                            st.error(f"🔒 Demasiados intentos fallidos. Acceso bloqueado por {BLOQUEO_ADMIN_MINUTOS} minutos.")
                        else:
                            st.error(f"Contraseña incorrecta. Intento {intentos} de {MAX_INTENTOS_ADMIN}.")
        else:
            st.success("Modo Administrador activo")
            if st.button("Salir del modo Administrador", key="btn_admin_logout"):
                st.session_state['es_admin'] = False
                st.rerun()

    if opcion == "Planificador Mensual":
        vista_planificador("Mensual")
    elif opcion == "Planificador Semanal":
        vista_planificador("Semanal")
    elif opcion == "Programa Diario":
        vista_diario()
    elif opcion == "Reportes de Gestión":
        vista_reportes()
    elif opcion == "🔐 Administrador":
        vista_admin()

if __name__ == "__main__":
    main()
