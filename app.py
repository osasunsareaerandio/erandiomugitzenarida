from __future__ import annotations

import calendar
import hashlib
import json
import re
import urllib.parse
import urllib.request
import hmac
import os
import secrets
import smtplib
from datetime import date, datetime, timedelta
from email.message import EmailMessage
from html import escape
from pathlib import Path
from urllib.parse import quote

import pandas as pd
import streamlit as st
from sqlalchemy import create_engine, text

ROOT = Path(__file__).resolve().parent
LOGO = ROOT / 'logo_gazteria.png'
COLORS = {
    'Pine Blue': '#547B7D', 'Salmon': '#F58C6F', 'Mauve Shadow': '#703D57',
    'Ash Grey': '#ABC8B9', 'Floral White': '#FDF8F0'
}
STATE_COLORS = {
    'Iniciada': ('#FFF1BF', '#775800'),
    'No iniciada': ('#DCECF8', '#205D8B'),
    'Pendiente respuesta': ('#EBDDEE', '#703D57'),
    'Completada': ('#DAF1E1', '#216B3B'),
    'Postpuesta': ('#FFE3CD', '#9B4D12'),
    'Descartada': ('#FBE0DF', '#A33238'),
}

NAV = ['Inicio', 'Calendario', 'Tareas', 'Contactos', 'Programas', 'Dinamización', 'Proyectos']
PROGRAMAS = [
    ('Plan Local de Salud 2026-2028', 'Salud', 'Red Local de Salud, mesas y seguimiento de actuaciones'),
    ('Plan de Juventud 2027-2031', 'Juventud', 'Diagnóstico, participación y planificación'),
    ('Gazte Kontseilua', 'Juventud', 'Consejo de juventud, convocatorias y compromisos'),
    ('Umeen Kontseilua', 'Infancia', 'Participación infantil y propuestas municipales'),
    ('Lonjagune', 'Juventud', 'Lonjas juveniles, coordinación y seguimiento'),
    ('Eragin', 'Eragin', 'Proyectos, tareas y compromisos de Eragin'),
    ('Formación', 'Formación', 'Acciones formativas, preparación y seguimiento'),
    ('Dinamización', 'Dinamización', 'Procesos de dinamización, reuniones y compromisos'),
    ('Gizagune', 'Gizagune', 'Gestión y coordinación de actividades de Gizagune'),
]
ESTADOS = ['No iniciada', 'Iniciada', 'Pendiente respuesta', 'Descartada', 'Completada', 'Postpuesta']
TIPOS_ACCION = ['Llamada', 'Mail', 'Reunión', 'Trabajo', 'Interno']
ESTADOS_CERRADOS = ('Completada', 'Descartada')
TIPOS = ['Reunión', 'Actividad', 'Hito', 'Entrega', 'Otro']

st.set_page_config(page_title='Erandio · Mi intranet', page_icon='🗓️', layout='wide', initial_sidebar_state='collapsed')
st.markdown('''<style>
@import url('https://fonts.googleapis.com/css2?family=Nunito:wght@400;500;600;700;800&display=swap');
html,body,.stApp,input,textarea,button,[data-testid="stMarkdownContainer"] {font-family:Nunito,Arial,sans-serif!important}
.stApp{background:#FDF8F0;color:#27494B}
.main .block-container{max-width:1400px;padding-top:1.1rem}
h1,h2,h3{color:#27494B!important;letter-spacing:-.025em}
h1{font-size:1.85rem!important}h2{font-size:1.3rem!important}
[data-testid="stHeader"]{background:rgba(253,248,240,.96)}
[data-testid="stMetric"]{background:#fff;padding:1rem;border:1px solid #D5E3DD;border-left:5px solid #F58C6F;border-radius:16px;box-shadow:0 3px 15px #547B7D12}
[data-testid="stForm"],[data-testid="stExpander"]{background:white!important;border:1px solid #D5E3DD!important;border-radius:16px!important}
.stButton button[kind="primary"],[data-testid="stFormSubmitButton"] button[kind="primary"]{background:#547B7D!important;border-color:#547B7D!important;color:white!important;border-radius:11px!important}
.stButton button{border-radius:11px!important}
div[data-testid="stSegmentedControl"]{background:white;border:1px solid #D5E3DD;padding:8px;border-radius:16px}
.gaz-banner{background:linear-gradient(110deg,#547B7D,#703D57);color:white;border-radius:19px;padding:18px 24px;margin-bottom:16px}
.gaz-note{color:#547B7D;font-size:.88rem}
.gaz-chip{display:inline-block;padding:5px 11px;border-radius:30px;background:#ABC8B9;color:#27494B;font-weight:800}
.gaz-swatch{height:65px;border-radius:12px;border:1px solid #D5E3DD}
[data-testid="stDataFrame"]{border-radius:13px;overflow:hidden}
@media(max-width:760px){.main .block-container{padding-left:.7rem;padding-right:.7rem}}
</style>''', unsafe_allow_html=True)


def secret(name: str, default: str = '') -> str:
    try:
        value = st.secrets.get(name, os.environ.get(name, default))
        return str(value) if value is not None else default
    except Exception:
        return os.environ.get(name, default)


def authenticate() -> None:
    expected = secret('APP_PASSWORD')
    if not expected:
        st.error('Falta APP_PASSWORD en Streamlit Secrets. No se permite acceder sin contraseña.')
        st.stop()
    if st.session_state.get('er_authenticated'):
        return
    if LOGO.exists():
        st.image(str(LOGO), width=380)
    st.title('Erandio · Mi intranet')
    st.caption('Acceso a gestión de proyectos, tareas, reuniones y contactos.')
    with st.form('login'):
        password = st.text_input('Contraseña de acceso', type='password')
        submit = st.form_submit_button('Entrar', type='primary')
    if submit:
        if hmac.compare_digest(password.encode(), expected.encode()):
            st.session_state.er_authenticated = True
            st.rerun()
        else:
            st.error('Contraseña incorrecta.')
    st.stop()


authenticate()
url = secret('DATABASE_URL').strip()
if not url:
    st.error('Falta DATABASE_URL en Secrets. No se utilizará almacenamiento temporal para datos personales.')
    st.stop()
if url.startswith('postgres://'):
    url = 'postgresql+psycopg2://' + url[len('postgres://'):]
elif url.startswith('postgresql://'):
    url = 'postgresql+psycopg2://' + url[len('postgresql://'):]

@st.cache_resource
def db_engine():
    return create_engine(url, pool_pre_ping=True, pool_recycle=1800, pool_size=3, max_overflow=2, connect_args={'connect_timeout': 10})


@st.cache_data(ttl=45, show_spinner=False)
def read(sql: str, params: dict | None = None) -> pd.DataFrame:
    with db_engine().connect() as connection:
        return pd.read_sql_query(text(sql), connection, params=params or {})


def write(sql: str, params: dict | None = None) -> None:
    with db_engine().begin() as connection:
        connection.execute(text(sql), params or {})
    read.clear()


@st.cache_resource(show_spinner=False)
def init_db() -> None:
    # Migración aditiva: nunca se borran las tablas ni los registros de la versión 1.
    statements = [
        '''CREATE TABLE IF NOT EXISTS er_proyectos (
            id SERIAL PRIMARY KEY, nombre TEXT NOT NULL, entidad TEXT NOT NULL DEFAULT '',
            tecnico TEXT NOT NULL DEFAULT '', presupuesto NUMERIC(14,2), horas NUMERIC(12,2),
            facturacion TEXT NOT NULL DEFAULT 'Mensual', meses TEXT NOT NULL DEFAULT '',
            inicio DATE, fin DATE, renovacion DATE)''',
        '''CREATE TABLE IF NOT EXISTS er_programas (
            id SERIAL PRIMARY KEY, nombre TEXT NOT NULL UNIQUE, area TEXT, descripcion TEXT,
            estado TEXT NOT NULL DEFAULT 'Activo', notas TEXT NOT NULL DEFAULT '')''',
        '''CREATE TABLE IF NOT EXISTS er_contactos (
            id SERIAL PRIMARY KEY, nombre TEXT NOT NULL, entidad TEXT NOT NULL DEFAULT '',
            cargo TEXT NOT NULL DEFAULT '', email TEXT NOT NULL DEFAULT '', telefono TEXT NOT NULL DEFAULT '',
            programa_id INTEGER REFERENCES er_programas(id) ON DELETE SET NULL,
            notas TEXT NOT NULL DEFAULT '', actualizado TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP)''',
        '''CREATE TABLE IF NOT EXISTS er_tareas (
            id SERIAL PRIMARY KEY, titulo TEXT NOT NULL, descripcion TEXT NOT NULL DEFAULT '',
            programa_id INTEGER REFERENCES er_programas(id) ON DELETE SET NULL,
            contacto_id INTEGER REFERENCES er_contactos(id) ON DELETE SET NULL,
            estado TEXT NOT NULL DEFAULT 'Pendiente', prioridad TEXT NOT NULL DEFAULT 'Media',
            fecha_limite DATE, fecha_aviso DATE, proximo_paso TEXT NOT NULL DEFAULT '',
            actualizado TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP)''',
        '''CREATE TABLE IF NOT EXISTS er_eventos (
            id SERIAL PRIMARY KEY, titulo TEXT NOT NULL, tipo TEXT NOT NULL DEFAULT 'Reunión',
            fecha DATE NOT NULL, hora TIME, programa_id INTEGER REFERENCES er_programas(id) ON DELETE SET NULL,
            contacto_id INTEGER REFERENCES er_contactos(id) ON DELETE SET NULL,
            lugar TEXT NOT NULL DEFAULT '', notas TEXT NOT NULL DEFAULT '')''',
        'ALTER TABLE er_tareas ADD COLUMN IF NOT EXISTS fecha_peticion DATE',
        'ALTER TABLE er_tareas ADD COLUMN IF NOT EXISTS fecha_ejecucion DATE',
        "ALTER TABLE er_tareas ADD COLUMN IF NOT EXISTS tipo_accion TEXT NOT NULL DEFAULT 'Trabajo'",
        "ALTER TABLE er_tareas ALTER COLUMN estado SET DEFAULT 'No iniciada'",
        "UPDATE er_tareas SET estado = CASE WHEN estado='Pendiente' THEN 'No iniciada' WHEN estado='En curso' THEN 'Iniciada' WHEN estado='Esperando respuesta' THEN 'Pendiente respuesta' WHEN estado='Bloqueada' THEN 'Postpuesta' ELSE estado END WHERE estado IN ('Pendiente','En curso','Esperando respuesta','Bloqueada')",
        # Mantener sincronizada la fecha antigua con la nueva para preservar plazos existentes.
        'UPDATE er_tareas SET fecha_ejecucion = fecha_limite WHERE fecha_ejecucion IS NULL AND fecha_limite IS NOT NULL',
        '''CREATE TABLE IF NOT EXISTS er_din_eventos (
            id SERIAL PRIMARY KEY, nombre TEXT NOT NULL UNIQUE, descripcion TEXT NOT NULL DEFAULT '',
            objetivos TEXT NOT NULL DEFAULT '', publico TEXT NOT NULL DEFAULT 'Jóvenes de Erandio',
            edad_min INTEGER, edad_max INTEGER, aforo INTEGER, fecha DATE, hora_inicio TIME, hora_fin TIME,
            lugar TEXT NOT NULL DEFAULT '', responsable TEXT NOT NULL DEFAULT '', colaboradores TEXT NOT NULL DEFAULT '',
            estado TEXT NOT NULL DEFAULT 'Idea', canales TEXT NOT NULL DEFAULT '',
            fecha_inicio_convocatoria DATE, fecha_cierre_inscripcion DATE,
            jotform_id TEXT NOT NULL DEFAULT '', jotform_url TEXT NOT NULL DEFAULT '', jotform_last_sync TIMESTAMP,
            cartel_url TEXT NOT NULL DEFAULT '', cartel_euskera_url TEXT NOT NULL DEFAULT '', cartel_castellano_url TEXT NOT NULL DEFAULT '',
            bases TEXT NOT NULL DEFAULT '', evaluacion_asistencia INTEGER, evaluacion_valoracion NUMERIC(4,2),
            evaluacion_positivos TEXT NOT NULL DEFAULT '', evaluacion_mejoras TEXT NOT NULL DEFAULT '',
            evaluacion_incidencias TEXT NOT NULL DEFAULT '', evaluacion_objetivos TEXT NOT NULL DEFAULT '',
            observaciones TEXT NOT NULL DEFAULT '', creado TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP)''',
        '''CREATE TABLE IF NOT EXISTS er_din_tareas (
            id SERIAL PRIMARY KEY, titulo TEXT NOT NULL, descripcion TEXT NOT NULL DEFAULT '',
            evento_id INTEGER REFERENCES er_din_eventos(id) ON DELETE SET NULL,
            responsables_externos TEXT NOT NULL DEFAULT '', fecha_creacion DATE NOT NULL DEFAULT CURRENT_DATE,
            fecha_limite DATE, prioridad TEXT NOT NULL DEFAULT 'Media', estado TEXT NOT NULL DEFAULT 'No iniciada',
            observaciones TEXT NOT NULL DEFAULT '')''',
        '''CREATE TABLE IF NOT EXISTS er_din_tarea_contactos (
            tarea_id INTEGER NOT NULL REFERENCES er_din_tareas(id) ON DELETE CASCADE,
            contacto_id INTEGER NOT NULL REFERENCES er_contactos(id) ON DELETE CASCADE,
            PRIMARY KEY(tarea_id, contacto_id))''',
        '''CREATE TABLE IF NOT EXISTS er_din_presupuesto (
            id SERIAL PRIMARY KEY, evento_id INTEGER NOT NULL REFERENCES er_din_eventos(id) ON DELETE CASCADE,
            concepto TEXT NOT NULL, proveedor_contacto_id INTEGER REFERENCES er_contactos(id) ON DELETE SET NULL,
            proveedor_externo TEXT NOT NULL DEFAULT '', cantidad NUMERIC(12,2) NOT NULL DEFAULT 1,
            precio_unitario NUMERIC(12,2) NOT NULL DEFAULT 0, iva NUMERIC(5,2) NOT NULL DEFAULT 21,
            observaciones TEXT NOT NULL DEFAULT '')''',
        '''CREATE TABLE IF NOT EXISTS er_din_documentos (
            id SERIAL PRIMARY KEY, evento_id INTEGER NOT NULL REFERENCES er_din_eventos(id) ON DELETE CASCADE,
            tipo TEXT NOT NULL DEFAULT 'Otro', nombre TEXT NOT NULL, idioma TEXT NOT NULL DEFAULT '',
            url TEXT NOT NULL DEFAULT '', observaciones TEXT NOT NULL DEFAULT '', creado TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP)''',
        '''CREATE TABLE IF NOT EXISTS er_din_premios (
            id SERIAL PRIMARY KEY, evento_id INTEGER NOT NULL REFERENCES er_din_eventos(id) ON DELETE CASCADE,
            tipo TEXT NOT NULL DEFAULT 'Premio', nombre TEXT NOT NULL, cantidad INTEGER NOT NULL DEFAULT 1,
            proveedor TEXT NOT NULL DEFAULT '', coste_unitario NUMERIC(12,2) NOT NULL DEFAULT 0,
            estado TEXT NOT NULL DEFAULT 'Pendiente', observaciones TEXT NOT NULL DEFAULT '')''',
        '''CREATE TABLE IF NOT EXISTS er_din_proveedores (
            id SERIAL PRIMARY KEY, contacto_id INTEGER UNIQUE REFERENCES er_contactos(id) ON DELETE CASCADE,
            tipo_servicio TEXT NOT NULL DEFAULT '', notas TEXT NOT NULL DEFAULT '')''',
        '''CREATE TABLE IF NOT EXISTS er_din_inscripciones (
            id SERIAL PRIMARY KEY, evento_id INTEGER NOT NULL REFERENCES er_din_eventos(id) ON DELETE CASCADE,
            jotform_submission_id TEXT NOT NULL, fecha_envio TIMESTAMP, nombre TEXT NOT NULL DEFAULT '',
            email TEXT NOT NULL DEFAULT '', telefono TEXT NOT NULL DEFAULT '',
            UNIQUE(evento_id, jotform_submission_id))''',
    ]
    with db_engine().begin() as connection:
        for statement in statements:
            connection.execute(text(statement))
        for name, area, description in PROGRAMAS:
            connection.execute(text('''INSERT INTO er_programas(nombre,area,descripcion) VALUES(:n,:a,:d)
                ON CONFLICT(nombre) DO NOTHING'''), {'n': name, 'a': area, 'd': description})
        for event_name in ('Bingo Musical', 'Gambara', 'Campeonato de Mus', 'Free Tour Erandio km 0', 'Juego del Calamar', 'Beldur Gaua'):
            connection.execute(text('''INSERT INTO er_din_eventos(nombre, publico) VALUES(:n, 'Jóvenes de Erandio')
                ON CONFLICT(nombre) DO NOTHING'''), {'n': event_name})
        # Las tablas pertenecen a la conexión PostgreSQL de la app; nunca a la API pública.
        for table in ('er_programas', 'er_contactos', 'er_tareas', 'er_eventos', 'er_proyectos', 'er_din_eventos', 'er_din_tareas', 'er_din_tarea_contactos', 'er_din_presupuesto', 'er_din_documentos', 'er_din_premios', 'er_din_proveedores', 'er_din_inscripciones'):
            connection.execute(text(f'REVOKE ALL PRIVILEGES ON TABLE public.{table} FROM anon, authenticated'))
            connection.execute(text(f'ALTER TABLE public.{table} ENABLE ROW LEVEL SECURITY'))
        for seq in ('er_programas_id_seq', 'er_contactos_id_seq', 'er_tareas_id_seq', 'er_eventos_id_seq', 'er_proyectos_id_seq', 'er_din_eventos_id_seq', 'er_din_tareas_id_seq', 'er_din_presupuesto_id_seq', 'er_din_documentos_id_seq', 'er_din_premios_id_seq', 'er_din_proveedores_id_seq', 'er_din_inscripciones_id_seq'):
            connection.execute(text(f'REVOKE ALL PRIVILEGES ON SEQUENCE public.{seq} FROM anon, authenticated'))

try:
    init_db()
except Exception:
    st.error('No se puede conectar a Supabase o migrar las tablas. Revisa DATABASE_URL, permisos y logs de Streamlit; no se ha borrado ningún registro.')
    st.stop()


def programs() -> pd.DataFrame:
    return read('SELECT * FROM er_programas ORDER BY nombre')


def contacts() -> pd.DataFrame:
    return read('''SELECT c.*, p.nombre AS programa FROM er_contactos c
        LEFT JOIN er_programas p ON p.id=c.programa_id ORDER BY c.nombre''')


def tasks() -> pd.DataFrame:
    return read('''SELECT t.*, p.nombre AS programa FROM er_tareas t
        LEFT JOIN er_programas p ON p.id=t.programa_id
        ORDER BY t.fecha_ejecucion NULLS LAST, t.id DESC''')


def events() -> pd.DataFrame:
    return read('''SELECT e.*, p.nombre AS programa FROM er_eventos e
        LEFT JOIN er_programas p ON p.id=e.programa_id ORDER BY e.fecha,e.hora NULLS LAST''')


def opt_map(df: pd.DataFrame) -> dict[str, int | None]:
    return {'— Sin asignar —': None, **{str(r['nombre']): int(r['id']) for _, r in df.iterrows()}}


def selection(label: str, mapping: dict[str, int | None], *, key: str, current: int | None = None) -> int | None:
    labels = list(mapping)
    index = next((i for i, label_ in enumerate(labels) if mapping[label_] == current), 0)
    return mapping[st.selectbox(label, labels, index=index, key=key)]


def parse_date(value) -> date | None:
    if value is None or pd.isna(value):
        return None
    return pd.to_datetime(value).date()


def table(df: pd.DataFrame, fields: list[str], titles: list[str]) -> None:
    if df.empty:
        st.info('Todavía no hay registros.')
        return
    shown = df[fields].copy()
    shown.columns = titles
    st.dataframe(shown, use_container_width=True, hide_index=True)


today = date.today()
if st.session_state.get('top_nav') not in NAV:
    st.session_state.pop('top_nav', None)
nav = st.segmented_control('Navegación', NAV, default='Inicio', key='top_nav', label_visibility='collapsed') or 'Inicio'
pr = programs()
pr_opts = opt_map(pr)
ta = tasks() if nav in ('Inicio', 'Calendario', 'Tareas', 'Programas') else pd.DataFrame()
co = contacts() if nav == 'Contactos' else pd.DataFrame()
ev = events() if nav in ('Calendario', 'Programas') else pd.DataFrame()
active = ta[~ta['estado'].isin(ESTADOS_CERRADOS)].copy() if len(ta) else ta.copy()


def status_table(df: pd.DataFrame, fields: list[str], titles: list[str], *, selectable=False, key=None):
    if df.empty:
        st.info('Todavía no hay registros.')
        return None
    shown = df[fields].copy()
    shown.columns = titles
    if 'Estado' in shown.columns:
        def color_state(v):
            bg, fg = STATE_COLORS.get(str(v), ('#FFFFFF', '#27494B'))
            return f'background-color: {bg}; color: {fg}; font-weight: 700'
        styled = shown.style.map(color_state, subset=['Estado'])
    else:
        styled = shown
    if selectable:
        result = st.dataframe(styled, hide_index=True, use_container_width=True, height=min(550, 85 + len(shown)*36),
                              on_select='rerun', selection_mode='single-row', key=key)
        indices = result.selection.rows
        return int(df.iloc[indices[0]]['id']) if indices else None
    st.dataframe(styled, hide_index=True, use_container_width=True)
    return None


def save_task_field(task_id: int, column: str, widget_key: str):
    allowed = {'titulo', 'descripcion', 'programa_id', 'fecha_peticion', 'fecha_ejecucion', 'estado', 'tipo_accion'}
    if column not in allowed:
        return
    value = st.session_state[widget_key]
    if column == 'titulo' and not str(value).strip():
        st.session_state['task_save_error'] = 'El título no puede quedar vacío.'
        return
    if column == 'titulo':
        value = str(value).strip()
    if column == 'programa_id':
        value = pr_opts.get(value)
    if column == 'fecha_ejecucion':
        write('UPDATE er_tareas SET fecha_ejecucion=:v, fecha_limite=:v, actualizado=CURRENT_TIMESTAMP WHERE id=:id',
              {'v':value, 'id':task_id})
    else:
        write(f'UPDATE er_tareas SET {column}=:v, actualizado=CURRENT_TIMESTAMP WHERE id=:id', {'v':value,'id':task_id})
    st.session_state['task_save_error'] = ''


def task_editor(task_id: int):
    row = ta.loc[ta['id'] == task_id]
    if row.empty:
        st.warning('No se ha encontrado la tarea.')
        return
    r = row.iloc[0]
    prefix = f'auto_task_{task_id}_'
    defaults = {
        'titulo': str(r['titulo'] or ''), 'descripcion': str(r['descripcion'] or ''),
        'programa_id': next((name for name, pid in pr_opts.items() if pid == r['programa_id']), '— Sin asignar —'),
        'estado': str(r['estado']) if r['estado'] in ESTADOS else ESTADOS[0],
        'tipo_accion': str(r['tipo_accion']) if r['tipo_accion'] in TIPOS_ACCION else 'Trabajo',
        'fecha_peticion': parse_date(r['fecha_peticion']) or today,
        'fecha_ejecucion': parse_date(r['fecha_ejecucion']) or today,
    }
    for field, value in defaults.items():
        st.session_state.setdefault(prefix + field, value)
    st.markdown('#### Editar tarea')
    st.caption('Los cambios se guardan automáticamente al modificar un campo y salir de él. No es necesario pulsar Guardar.')
    st.text_input('Título', key=prefix+'titulo', on_change=save_task_field, args=(task_id,'titulo',prefix+'titulo'))
    st.text_area('Descripción', key=prefix+'descripcion', on_change=save_task_field, args=(task_id,'descripcion',prefix+'descripcion'))
    x, y = st.columns(2)
    with x:
        st.selectbox('Programa', list(pr_opts), key=prefix+'programa_id', on_change=save_task_field, args=(task_id,'programa_id',prefix+'programa_id'))
        st.selectbox('Estado', ESTADOS, key=prefix+'estado', on_change=save_task_field, args=(task_id,'estado',prefix+'estado'))
        st.date_input('Fecha petición', key=prefix+'fecha_peticion', on_change=save_task_field, args=(task_id,'fecha_peticion',prefix+'fecha_peticion'))
    with y:
        st.selectbox('Tipo de acción', TIPOS_ACCION, key=prefix+'tipo_accion', on_change=save_task_field, args=(task_id,'tipo_accion',prefix+'tipo_accion'))
        st.date_input('Fecha ejecución', key=prefix+'fecha_ejecucion', on_change=save_task_field, args=(task_id,'fecha_ejecucion',prefix+'fecha_ejecucion'))
    if st.session_state.get('task_save_error'):
        st.warning(st.session_state['task_save_error'])
    st.divider()
    confirm_key = prefix + 'confirm_delete'
    st.checkbox('Confirmo que quiero eliminar esta tarea definitivamente', key=confirm_key)
    if st.button('Eliminar tarea', key=prefix+'delete', disabled=not st.session_state[confirm_key]):
        write('DELETE FROM er_tareas WHERE id=:id', {'id':task_id})
        st.rerun()

with st.container():
    if LOGO.exists():
        c1, c2 = st.columns([2.6, 1], vertical_alignment='center')
        with c1:
            st.image(str(LOGO), width=345)
        with c2:
            st.markdown(f'<div style="text-align:right" class="gaz-note">MI INTRANET · {today:%d/%m/%Y}</div>', unsafe_allow_html=True)
    else:
        st.title('GAZTERIA · ERANDIO')
    st.markdown('<div class="gaz-banner"><b>MI INTRANET</b> · Organiza tus tareas, proyectos y contactos en un solo lugar.</div>', unsafe_allow_html=True)
    if st.button('Cerrar sesión', key='logout_global'):
        st.session_state.er_authenticated = False
        st.rerun()

if nav == 'Inicio':
    st.title('Inicio')
    st.caption('Todas las tareas abiertas, ordenadas por fecha de ejecución. Las completadas y descartadas no se muestran.')
    if len(active):
        task_dates = pd.to_datetime(active['fecha_ejecucion'], errors='coerce')
        due = active[task_dates.notna() & (task_dates < pd.Timestamp(today))]
        soon = active[task_dates.notna() & (task_dates <= pd.Timestamp(today + timedelta(days=7)))]
    else:
        due = active
        soon = active
    m1, m2, m3 = st.columns(3)
    m1.metric('Tareas pendientes', len(active))
    m2.metric('Fuera de plazo', len(due))
    m3.metric('Próximos 7 días', len(soon))
    st.subheader('Mis tareas')
    if len(active):
        display = active.assign(fecha=active['fecha_ejecucion'].apply(lambda x: parse_date(x).strftime('%d/%m/%Y') if parse_date(x) else 'Sin fecha'))
        st.caption('Selecciona una fila para abrir y editar la tarea sin salir de Inicio.')
        chosen_id = status_table(display, ['titulo', 'programa', 'fecha', 'tipo_accion', 'estado', 'descripcion'],
                                 ['Tarea', 'Programa', 'Fecha', 'Tipo de acción', 'Estado', 'Descripción'], selectable=True, key='home_task_select')
        if chosen_id is not None:
            with st.container(border=True):
                task_editor(chosen_id)
    else:
        st.success('No tienes tareas pendientes. Puedes incorporarlas en la pestaña Tareas.')

if nav == 'Calendario':
    st.title('Calendario')
    st.caption('Se muestran las fechas de ejecución de los eventos de Dinamización, además de las reuniones y tareas generales.')
    def shift_month(value, delta):
        index = value.year * 12 + value.month - 1 + delta
        year, month_number = divmod(index, 12)
        return date(year, month_number + 1, 1)

    st.session_state.setdefault('calendar_month_v2', today.replace(day=1))
    prev, current, nxt, reset = st.columns([1, 3, 1, 1])
    if prev.button('← Anterior', key='cal_prev'):
        st.session_state.calendar_month_v2 = shift_month(st.session_state.calendar_month_v2, -1)
    if nxt.button('Siguiente →', key='cal_next'):
        st.session_state.calendar_month_v2 = shift_month(st.session_state.calendar_month_v2, 1)
    if reset.button('Hoy', key='cal_today'):
        st.session_state.calendar_month_v2 = today.replace(day=1)
    month = st.session_state.calendar_month_v2
    month_names = ['Enero','Febrero','Marzo','Abril','Mayo','Junio','Julio','Agosto','Septiembre','Octubre','Noviembre','Diciembre']
    following = shift_month(month, 1)
    current.markdown(f'**{month_names[month.month-1]} {month.year} – {month_names[following.month-1]} {following.year}**')
    selected_day = st.date_input('Agenda del día', value=today, key='selected_day', format='DD/MM/YYYY')
    calmap: dict[date, list[tuple[str, str]]] = {}
    for _, row in ev.iterrows():
        d = parse_date(row['fecha'])
        if d:
            calmap.setdefault(d, []).append(('reunion', str(row['titulo'])))
    for _, row in ta.iterrows():
        d = parse_date(row['fecha_ejecucion'])
        if d and row['estado'] not in ESTADOS_CERRADOS:
            calmap.setdefault(d, []).append(('tarea', str(row['titulo'])))
    din_events_cal = read('SELECT id,nombre,fecha FROM er_din_eventos')
    for _, row in din_events_cal.iterrows():
        d = parse_date(row['fecha'])
        if d:
            calmap.setdefault(d, []).append(('din_evento', str(row['nombre'])))
    def render_month(month):
        out = '<div style="display:grid;grid-template-columns:repeat(7,minmax(0,1fr));gap:5px">'
        for day_name in ['L', 'M', 'X', 'J', 'V', 'S', 'D']:
            out += f'<div style="text-align:center;font-weight:800;padding:8px">{day_name}</div>'
        for week in calendar.monthcalendar(month.year, month.month):
            for number in week:
                if not number:
                    out += '<div style="min-height:76px;background:#F0F4F5;border-radius:10px"></div>'
                    continue
                day = date(month.year, month.month, number)
                items = calmap.get(day, [])
                background = '#E4EEE7' if day == today else 'white'
                lines = [f'<div style="font-weight:800;color:#15263D">{number}</div>']
                for typ, label in items[:3]:
                    dot = '#F58C6F' if typ == 'tarea' else ('#703D57' if typ == 'din_evento' else '#547B7D')
                    lines.append(f'<div style="font-size:11px;overflow:hidden;text-overflow:ellipsis;color:{dot}">● {escape(label[:28])}</div>')
                if len(items) > 3:
                    lines.append(f'<small>+{len(items)-3} más</small>')
                out += f'<div style="min-height:76px;padding:5px;background:{background};border:1px solid #DFE8EC;border-radius:10px;overflow:hidden">{"".join(lines)}</div>'
        return out + '</div>'
    st.markdown('<style>.two-months{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:18px}.two-months h3{font-size:1.1rem!important}@media(max-width:900px){.two-months{grid-template-columns:1fr}}</style>', unsafe_allow_html=True)
    panels = ''.join(f'<section><h3>{month_names[m.month-1]} {m.year}</h3>{render_month(m)}</section>' for m in (month, following))
    st.markdown(f'<div class="two-months">{panels}</div>', unsafe_allow_html=True)
    st.caption('El calendario muestra las fechas de ejecución de los eventos, además de las reuniones y tareas generales.')
    st.subheader(f'Agenda · {selected_day:%d/%m/%Y}')
    day_tasks = ta[ta.fecha_ejecucion.apply(parse_date) == selected_day] if len(ta) else ta
    day_events = ev[ev.fecha.apply(parse_date) == selected_day] if len(ev) else ev
    din_day_events = din_events_cal[din_events_cal.fecha.apply(parse_date) == selected_day] if len(din_events_cal) else din_events_cal
    st.markdown('**Tareas**')
    status_table(day_tasks, ['titulo', 'programa', 'tipo_accion', 'estado'], ['Tarea', 'Programa', 'Tipo de acción', 'Estado'])
    st.markdown('**Reuniones y eventos**')
    table(day_events, ['titulo', 'hora', 'programa', 'lugar'], ['Reunión / evento', 'Hora', 'Programa', 'Lugar'])
    if len(din_day_events):
        st.markdown('**Actividades de Dinamización**')
        table(din_day_events, ['nombre'], ['Evento'])
    with st.expander('＋ Añadir reunión al calendario', expanded=False):
        with st.form('add_event', clear_on_submit=True):
            title = st.text_input('Título *', key='evt_title')
            c1, c2 = st.columns(2)
            with c1:
                when = st.date_input('Fecha de reunión', value=today, key='evt_date')
                hour = st.time_input('Hora', value=datetime.now().time().replace(second=0, microsecond=0), key='evt_time')
            with c2:
                pid = selection('Programa', pr_opts, key='evt_prog')
                place = st.text_input('Lugar / enlace')
            notes = st.text_area('Descripción / acuerdos')
            if st.form_submit_button('Guardar reunión', type='primary'):
                if not title.strip():
                    st.error('El título es obligatorio.')
                else:
                    write('''INSERT INTO er_eventos (titulo,tipo,fecha,hora,programa_id,lugar,notas)
                        VALUES(:t,'Reunión',:f,:h,:p,:l,:n)''', {'t': title.strip(), 'f': when, 'h': hour, 'p': pid, 'l': place, 'n': notes})
                    st.rerun()
    with st.expander('Eliminar reunión', expanded=False):
        if len(ev):
            event_ids = {f"{r['titulo']} · {r['fecha']}": int(r['id']) for _, r in ev.iterrows()}
            chosen = st.selectbox('Reunión', list(event_ids), key='delete_evt')
            if st.button('Eliminar reunión seleccionada', key='delete_evt_btn'):
                write('DELETE FROM er_eventos WHERE id=:id', {'id': event_ids[chosen]})
                st.rerun()
        else:
            st.caption('No hay reuniones guardadas.')

if nav == 'Tareas':
    st.title('Tareas')
    st.caption('Registra aquí el trabajo. Todas las tareas pendientes aparecerán en Inicio y en su programa; su fecha de ejecución aparecerá en Calendario.')
    with st.container(border=True):
        st.subheader('Nueva tarea')
        with st.form('new_task', clear_on_submit=True):
            title = st.text_input('Título *', key='task_title')
            pid = selection('Programa', pr_opts, key='task_program')
            desc = st.text_area('Descripción', key='task_desc')
            left_type, right_state = st.columns(2)
            with left_type:
                task_type = st.selectbox('Tipo de acción', TIPOS_ACCION, key='task_type')
            with right_state:
                task_state = st.selectbox('Estado', ESTADOS, key='task_state')
            left, right = st.columns(2)
            with left:
                request_date = st.date_input('Fecha petición', value=today, key='task_request')
            with right:
                execution_date = st.date_input('Fecha ejecución', value=today + timedelta(days=7), key='task_execution')
            if st.form_submit_button('Guardar tarea', type='primary'):
                if not title.strip():
                    st.error('Escribe el título de la tarea.')
                elif pid is None:
                    st.error('Selecciona un programa.')
                else:
                    write('''INSERT INTO er_tareas(titulo,descripcion,programa_id,fecha_peticion,fecha_ejecucion,fecha_limite,estado,tipo_accion)
                        VALUES(:t,:d,:p,:fp,:fe,:fe,:s,:ta)''',
                        {'t': title.strip(), 'd': desc, 'p': pid, 'fp': request_date, 'fe': execution_date, 's': task_state, 'ta': task_type})
                    st.rerun()
    st.subheader('Listado y seguimiento')
    left, right = st.columns(2)
    with left:
        prog_filter = st.selectbox('Filtrar programa', ['Todos'] + pr.nombre.tolist(), key='tasks_filter_program')
    with right:
        state_filter = st.selectbox('Filtrar estado', ['Pendientes (todos)', 'Todos'] + ESTADOS, key='tasks_filter_state')
    filtered = ta.copy()
    if prog_filter != 'Todos':
        filtered = filtered[filtered['programa'] == prog_filter]
    if state_filter == 'Pendientes (todos)':
        filtered = filtered[~filtered['estado'].isin(ESTADOS_CERRADOS)]
    elif state_filter != 'Todos':
        filtered = filtered[filtered['estado'] == state_filter]
    selected_task = status_table(filtered, ['titulo', 'programa', 'tipo_accion', 'descripcion', 'fecha_peticion', 'fecha_ejecucion', 'estado'],
          ['Título', 'Programa', 'Tipo de acción', 'Descripción', 'Fecha petición', 'Fecha ejecución', 'Estado'], selectable=True, key='task_list_select')
    if selected_task is not None:
        with st.container(border=True):
            task_editor(selected_task)

if nav == 'Contactos':
    st.title('Contactos')
    st.caption('El listado se muestra primero. Utiliza el buscador y abre el formulario solo cuando necesites añadir una persona.')
    search = st.text_input('Buscar por persona, entidad, cargo o correo', key='search_contacts')
    filtered = co.copy()
    if search.strip() and len(filtered):
        columns = ['nombre', 'entidad', 'cargo', 'email']
        mask = filtered[columns].fillna('').astype(str).apply(lambda col: col.str.contains(search.strip(), case=False, regex=False)).any(axis=1)
        filtered = filtered[mask]
    table(filtered, ['nombre', 'entidad', 'cargo', 'telefono', 'email', 'programa'],
          ['Persona', 'Entidad', 'Cargo', 'Teléfono', 'Correo', 'Programa'])
    with st.expander('＋ Añadir contacto', expanded=False):
        with st.form('new_contact', clear_on_submit=True):
            name = st.text_input('Persona *')
            a, b = st.columns(2)
            with a:
                entity = st.text_input('Entidad')
                position = st.text_input('Cargo / función')
                email = st.text_input('Correo electrónico')
            with b:
                phone = st.text_input('Teléfono')
                pid = selection('Programa principal', pr_opts, key='new_contact_program')
            notes = st.text_area('Notas profesionales (sin datos sensibles innecesarios)')
            if st.form_submit_button('Guardar contacto', type='primary'):
                if not name.strip():
                    st.error('El nombre es obligatorio.')
                else:
                    write('''INSERT INTO er_contactos(nombre,entidad,cargo,email,telefono,programa_id,notas)
                        VALUES(:n,:e,:c,:m,:t,:p,:x)''',
                        {'n': name.strip(), 'e': entity, 'c': position, 'm': email, 't': phone, 'p': pid, 'x': notes})
                    st.rerun()
    with st.expander('Editar contacto', expanded=False):
        if len(co):
            choices = {str(r['nombre']): int(r['id']) for _, r in co.iterrows()}
            chosen = st.selectbox('Contacto', list(choices), key='edit_contact_pick')
            record = co[co.id == choices[chosen]].iloc[0]
            with st.form('edit_contact'):
                name = st.text_input('Persona', value=str(record['nombre'] or ''))
                entity = st.text_input('Entidad', value=str(record['entidad'] or ''))
                position = st.text_input('Cargo', value=str(record['cargo'] or ''))
                email = st.text_input('Correo', value=str(record['email'] or ''))
                phone = st.text_input('Teléfono', value=str(record['telefono'] or ''))
                notes = st.text_area('Notas', value=str(record['notas'] or ''))
                if st.form_submit_button('Guardar cambios', type='primary'):
                    if name.strip():
                        write('''UPDATE er_contactos SET nombre=:n,entidad=:e,cargo=:c,email=:m,telefono=:t,notas=:x,
                            actualizado=CURRENT_TIMESTAMP WHERE id=:id''',
                            {'n': name.strip(), 'e': entity, 'c': position, 'm': email, 't': phone, 'x': notes, 'id': int(record['id'])})
                        st.rerun()
                    else:
                        st.error('El nombre no puede estar vacío.')
        else:
            st.caption('Aún no hay contactos.')

if nav == 'Programas':
    st.title('Programas')
    st.caption('Selecciona un programa para consultar todas sus tareas pendientes.')
    program_names = pr['nombre'].tolist()
    if program_names:
        selected = st.selectbox('Selecciona un programa', program_names, key='program_panel_selector')
        record = pr[pr['nombre'] == selected].iloc[0]
        st.markdown(f'<span class="gaz-chip">{escape(str(record["area"] or "Proyecto"))}</span>', unsafe_allow_html=True)
        st.write(record['descripcion'])
        program_tasks = ta[(ta['programa_id'] == record['id']) & (~ta['estado'].isin(ESTADOS_CERRADOS))]
        st.subheader(f'Tareas pendientes · {len(program_tasks)}')
        selected_prog_task = status_table(program_tasks, ['titulo', 'tipo_accion', 'descripcion', 'fecha_peticion', 'fecha_ejecucion', 'estado'],
              ['Tarea', 'Tipo de acción', 'Descripción', 'Fecha petición', 'Fecha ejecución', 'Estado'], selectable=True, key='program_task_select')
        if selected_prog_task is not None:
            task_editor(selected_prog_task)
        program_events = ev[ev['programa_id'] == record['id']]
        with st.expander('Reuniones de este programa', expanded=False):
            table(program_events, ['fecha', 'hora', 'titulo', 'lugar'], ['Fecha', 'Hora', 'Reunión', 'Lugar'])
        with st.expander('Seguimiento del programa', expanded=False):
            with st.form('edit_program'):
                status_options = ['Activo', 'En preparación', 'En pausa', 'Finalizado']
                current = str(record['estado'])
                status = st.selectbox('Situación', status_options, index=status_options.index(current) if current in status_options else 0)
                notes = st.text_area('Notas / decisiones', value=str(record['notas'] or ''))
                if st.form_submit_button('Guardar seguimiento', type='primary'):
                    write('UPDATE er_programas SET estado=:s,notas=:n WHERE id=:id',
                          {'s': status, 'n': notes, 'id': int(record['id'])})
                    st.rerun()
    with st.expander('＋ Añadir otro programa', expanded=False):
        with st.form('new_program', clear_on_submit=True):
            name = st.text_input('Nombre *')
            area = st.text_input('Área')
            desc = st.text_area('Descripción')
            if st.form_submit_button('Crear programa', type='primary'):
                if name.strip():
                    write('''INSERT INTO er_programas(nombre,area,descripcion) VALUES(:n,:a,:d)
                        ON CONFLICT(nombre) DO NOTHING''', {'n': name.strip(), 'a': area, 'd': desc})
                    st.rerun()
                else:
                    st.error('Introduce un nombre.')

if nav == 'Proyectos':
    st.title('Proyectos')
    st.caption('Gestión económica, horas, facturación y vigencia de los proyectos.')
    projects = read('SELECT * FROM er_proyectos ORDER BY nombre, id')
    query = st.text_input('Buscar por proyecto, entidad o técnico', key='project_search')
    filtered = projects.copy()
    if query.strip() and not filtered.empty:
        mask = filtered[['nombre','entidad','tecnico']].fillna('').apply(lambda c: c.astype(str).str.contains(query.strip(), case=False, regex=False)).any(axis=1)
        filtered = filtered[mask]
    fields = ['nombre','entidad','tecnico','presupuesto','horas','facturacion','meses','inicio','fin','renovacion']
    labels = ['Nombre de proyecto','Entidad','Técnico de referencia','Presupuesto sin IVA (€)','Horas anuales','Formato de facturación','Meses de facturación','Inicio de proyecto','Fin de proyecto','Renovación']
    display = filtered.copy()
    for field in ['inicio','fin','renovacion']:
        display[field] = display[field].apply(lambda v: parse_date(v).strftime('%d/%m/%Y') if parse_date(v) else '')
    chosen = status_table(display, fields, labels, selectable=True, key='project_table')

    def project_form(record=None):
        creating = record is None
        prefix = 'new_project' if creating else f'edit_project_{int(record["id"])}'
        def val(field, default=None):
            return default if creating or pd.isna(record[field]) else record[field]
        with st.form(prefix, clear_on_submit=creating):
            name = st.text_input('Nombre de proyecto *', value=val('nombre',''))
            a,b = st.columns(2)
            with a:
                entity = st.text_input('Entidad', value=val('entidad',''))
                budget = st.number_input('Presupuesto sin IVA (€)', min_value=0.0, value=float(val('presupuesto')) if val('presupuesto') is not None else None, step=100.0, format='%.2f')
                billing = st.text_input('Formato de facturación', value=val('facturacion','Mensual'))
            with b:
                technician = st.text_input('Técnico de referencia', value=val('tecnico',''))
                hours = st.number_input('Horas anuales', min_value=0.0, value=float(val('horas')) if val('horas') is not None else None, step=1.0, format='%.2f')
                months = st.text_input('Meses de facturación', value=val('meses',''), placeholder='Enero, febrero, marzo…')
            a,b,c = st.columns(3)
            with a:
                start = st.date_input('Inicio de proyecto', value=parse_date(val('inicio')), format='DD/MM/YYYY')
            with b:
                end = st.date_input('Fin de proyecto', value=parse_date(val('fin')), format='DD/MM/YYYY')
            with c:
                renewal = st.date_input('Renovación', value=parse_date(val('renovacion')), format='DD/MM/YYYY')
            if st.form_submit_button('Guardar proyecto' if creating else 'Guardar cambios', type='primary'):
                if not name.strip():
                    st.error('El nombre del proyecto es obligatorio.')
                elif start and end and end < start:
                    st.error('La fecha de fin no puede ser anterior al inicio.')
                else:
                    params = dict(zip(fields, [name.strip(),entity.strip(),technician.strip(),budget,hours,billing.strip(),months.strip(),start,end,renewal]))
                    if creating:
                        write('INSERT INTO er_proyectos (' + ','.join(fields) + ') VALUES (' + ','.join(':'+f for f in fields) + ')', params)
                    else:
                        params['id'] = int(record['id'])
                        write('UPDATE er_proyectos SET ' + ','.join(f+'=:'+f for f in fields) + ' WHERE id=:id', params)
                    st.session_state['project_saved'] = True
                    st.rerun()

    if st.session_state.pop('project_saved', False):
        st.success('Proyecto guardado correctamente.')
    if chosen is not None and chosen in projects['id'].values:
        st.subheader('Editar proyecto')
        project_form(projects.loc[projects.id == chosen].iloc[0])
    with st.expander('＋ Añadir proyecto', expanded=projects.empty):
        project_form()



if nav == 'Dinamización':
    st.markdown('''<style>
    .stApp{background:#FFF9F2}
    .main .block-container{max-width:1450px}
    .youth-hero{background:linear-gradient(115deg,#183F46 0%,#4D6F72 48%,#74415C 100%);color:white;border-radius:22px;padding:24px 28px;margin:6px 0 18px}
    .youth-hero h1{color:white!important;margin:0;font-size:2rem!important}
    .youth-hero p{color:#F6EDEB;margin:.35rem 0 0}
    .youth-pill{display:inline-block;background:#D9F36A;color:#193B3D;border-radius:30px;padding:5px 12px;font-weight:900;font-size:.78rem;letter-spacing:.04em}
    </style>''', unsafe_allow_html=True)
    st.markdown('<div class="youth-hero"><span class="youth-pill">GAZTERIA · ERANDIO</span><h1>DINAMIZACIÓN</h1><p>Ideas, planes y actividades para jóvenes. Organiza, comparte y haz que pasen cosas.</p></div>', unsafe_allow_html=True)

    DIN_ESTADOS = ['Idea','En planificación','Pendiente de aprobación','Aprobado','En convocatoria','Inscripciones cerradas','Ejecutado','Evaluado','Cancelado']
    din_events = read('SELECT * FROM er_din_eventos ORDER BY fecha NULLS LAST, nombre')
    din_contacts = contacts()
    din_contact_labels = {int(r['id']): f"{r['nombre']} · {r['entidad']}".strip(' ·') for _, r in din_contacts.iterrows()}
    din_contact_options = list(din_contact_labels.keys())
    din_event_map = {str(r['nombre']): int(r['id']) for _, r in din_events.iterrows()}
    din_signup = read('SELECT evento_id, COUNT(*) AS n FROM er_din_inscripciones GROUP BY evento_id')
    din_budget = read('SELECT evento_id, SUM(cantidad*precio_unitario*(1+iva/100)) AS total FROM er_din_presupuesto GROUP BY evento_id')

    section = st.segmented_control('Tu espacio', ['Panel general','Eventos','Proveedores','Presupuesto'], default='Panel general', key='din_section', label_visibility='collapsed') or 'Panel general'

    if section == 'Panel general':
        st.subheader('Tu programación')
        n_events = len(din_events)
        # Normalizar las fechas a datetime64 y comparar con Timestamp (no con date).
        event_dates = pd.to_datetime(din_events['fecha'], errors='coerce')
        n_soon = int(event_dates.ge(pd.Timestamp(today)).fillna(False).sum()) if n_events else 0
        n_signup = int(din_signup['n'].sum()) if len(din_signup) else 0
        n_budget = float(din_budget['total'].fillna(0).sum()) if len(din_budget) else 0.0
        c1,c2,c3 = st.columns(3)
        c1.metric('Actividades', n_events)
        c2.metric('Próximas', n_soon)
        c3.metric('Inscripciones', n_signup)
        st.caption('Un espacio para preparar actividades atractivas, participativas y pensadas para la juventud de Erandio.')
        left,right = st.columns([1.2,1])
        with left:
            st.markdown('#### Próximas actividades')
            upcoming = din_events[din_events.fecha.notna()].copy().sort_values('fecha').head(6)
            if upcoming.empty:
                st.info('Todavía no hay fechas de actividad. Añádelas desde Eventos.')
            else:
                for _, r in upcoming.iterrows():
                    dt = parse_date(r['fecha'])
                    with st.container(border=True):
                        a,b = st.columns([3,1])
                        a.markdown(f"**{r['nombre']}**")
                        a.caption(f"{dt:%d/%m/%Y} · {r['lugar'] or 'Lugar por definir'}")
                        b.markdown(f"`{r['estado']}`")
        with right:
            st.markdown('#### Cosas por revisar')
            alerts=[]
            if len(din_events):
                if din_events.fecha.isna().any(): alerts.append(f"{int(din_events.fecha.isna().sum())} actividad/es sin fecha")
                if (din_events.cartel_url.fillna('').str.strip()=='').any(): alerts.append(f"{int((din_events.cartel_url.fillna('').str.strip()=='').sum())} actividad/es sin cartel")
                if (din_events.fecha_cierre_inscripcion.notna() & din_events.jotform_id.fillna('').str.strip().eq('')).any(): alerts.append('Hay cierres de inscripción sin formulario Jotform asociado')
                if (din_events.estado=='Ejecutado').any(): alerts.append(f"{int((din_events.estado=='Ejecutado').sum())} actividad/es pendientes de evaluación")
            if alerts:
                for a in alerts: st.warning(a)
            else:
                st.success('¡Todo tranquilo! No hay avisos pendientes.')
        st.markdown('#### Las actividades')
        cols=st.columns(3)
        for i,(_,r) in enumerate(din_events.iterrows()):
            with cols[i%3]:
                with st.container(border=True):
                    st.markdown(f"**{r['nombre']}**")
                    st.caption(f"{r['publico'] or 'Jóvenes de Erandio'}")
                    st.write(r['estado'])
                    d=parse_date(r['fecha'])
                    st.caption(f"Fecha: {d:%d/%m/%Y}" if d else 'Fecha por definir')

    elif section == 'Eventos':
        st.subheader('Actividades')
        st.caption('Cada actividad tiene su propia ficha con pestañas. Puedes preparar una nueva o continuar con una de las seis iniciales.')
        with st.expander('＋ Crear una actividad', expanded=False):
            with st.form('din_new_event', clear_on_submit=True):
                nm=st.text_input('Nombre de la actividad *')
                desc=st.text_area('¿De qué va?')
                p1,p2=st.columns(2)
                with p1:
                    publico=st.text_input('¿Para quién?', value='Jóvenes de Erandio')
                    edad_min=st.number_input('Edad mínima', min_value=0, max_value=99, value=12)
                with p2:
                    edad_max=st.number_input('Edad máxima', min_value=0, max_value=99, value=30)
                    aforo=st.number_input('Aforo (0 = sin definir)', min_value=0, value=0)
                if st.form_submit_button('Crear actividad', type='primary'):
                    if not nm.strip(): st.error('Pon un nombre a la actividad.')
                    elif edad_max and edad_max < edad_min: st.error('La edad máxima no puede ser menor que la mínima.')
                    else:
                        write('INSERT INTO er_din_eventos(nombre,descripcion,publico,edad_min,edad_max,aforo) VALUES(:n,:d,:p,:emin,:emax,:a)', {'n':nm.strip(),'d':desc,'p':publico.strip() or 'Jóvenes de Erandio','emin':int(edad_min),'emax':int(edad_max),'a':int(aforo) or None})
                        st.rerun()
        din_events=read('SELECT * FROM er_din_eventos ORDER BY fecha NULLS LAST,nombre')
        if din_events.empty:
            st.info('No hay actividades todavía.')
        else:
            chosen_name=st.selectbox('Selecciona una actividad',din_events.nombre.tolist(),key='din_event_pick')
            event=din_events[din_events.nombre==chosen_name].iloc[0]
            eid=int(event['id'])
            # Sincronización automática periódica al abrir la ficha (máximo una vez cada 10 minutos).
            api_key_auto=secret('JOTFORM_API_KEY')
            last_sync=event.get('jotform_last_sync')
            last_sync_dt=pd.to_datetime(last_sync,errors='coerce') if last_sync is not None else pd.NaT
            should_sync=bool(api_key_auto and str(event['jotform_id'] or '').strip() and (pd.isna(last_sync_dt) or (datetime.now()-last_sync_dt.to_pydatetime().replace(tzinfo=None)).total_seconds()>600))
            if should_sync:
                try:
                    api_url='https://api.jotform.com/form/'+urllib.parse.quote(str(event['jotform_id']))+'/submissions?apiKey='+urllib.parse.quote(api_key_auto)+'&limit=1000'
                    request=urllib.request.Request(api_url,headers={'User-Agent':'ErandioGazteria/1.0'})
                    with urllib.request.urlopen(request,timeout=20) as response:
                        api_payload=json.loads(response.read().decode('utf-8'))
                    if api_payload.get('responseCode')!=200:
                        raise ValueError(api_payload.get('message','Jotform no ha devuelto los datos.'))
                    with db_engine().begin() as connection:
                        for submission in api_payload.get('content',[]):
                            answer_values=[]
                            for answer in (submission.get('answers') or {}).values():
                                value=answer.get('answer') if isinstance(answer,dict) else answer
                                if isinstance(value,dict): value=' '.join(str(v) for v in value.values())
                                if isinstance(value,list): value=', '.join(map(str,value))
                                if value:
                                    answer_values.append((str(answer.get('name','')).lower() if isinstance(answer,dict) else '',str(value)))
                            participant=next((v for k,v in answer_values if any(term in k for term in ('name','nombre','full'))),'')
                            email_value=next((v for k,v in answer_values if 'email' in k or 'correo' in k),'')
                            phone_value=next((v for k,v in answer_values if any(term in k for term in ('phone','telefono','teléfono','mobile'))),'')
                            if not email_value:
                                email_value=next((v for _,v in answer_values if re.search(r'[^@\s]+@[^@\s]+\.[^@\s]+',v)),'')
                            if not participant and answer_values: participant=answer_values[0][1]
                            connection.execute(text('''INSERT INTO er_din_inscripciones(evento_id,jotform_submission_id,fecha_envio,nombre,email,telefono) VALUES(:e,:sid,:f,:n,:m,:t) ON CONFLICT(evento_id,jotform_submission_id) DO UPDATE SET fecha_envio=EXCLUDED.fecha_envio,nombre=EXCLUDED.nombre,email=EXCLUDED.email,telefono=EXCLUDED.telefono'''),{'e':eid,'sid':str(submission.get('id')),'f':submission.get('created_at') or submission.get('updated_at'),'n':participant,'m':email_value,'t':phone_value})
                        connection.execute(text('UPDATE er_din_eventos SET jotform_last_sync=CURRENT_TIMESTAMP WHERE id=:id'),{'id':eid})
                    read.clear()
                except Exception as sync_error:
                    st.warning(f'No se ha podido actualizar Jotform automáticamente: {sync_error}')
            st.markdown(f"### {event['nombre']}  ·  `{event['estado']}`")
            tab_general,tab_budget,tab_call,tab_sign,tab_bases,tab_prizes,tab_eval=st.tabs(['General','Presupuesto','Convocatoria','Inscripciones','Bases','Premios','Evaluación'])
            with tab_general:
                with st.form(f'din_general_{eid}'):
                    desc=st.text_area('Descripción',value=str(event['descripcion'] or ''))
                    goals=st.text_area('Objetivos',value=str(event['objetivos'] or ''))
                    a,b=st.columns(2)
                    with a:
                        publico=st.text_input('Público destinatario',value=str(event['publico'] or 'Jóvenes de Erandio'))
                        emin=st.number_input('Edad mínima',min_value=0,max_value=99,value=int(event['edad_min'] or 12))
                        emax=st.number_input('Edad máxima',min_value=0,max_value=99,value=int(event['edad_max'] or 30))
                        aforo=st.number_input('Aforo (0 = sin definir)',min_value=0,value=int(event['aforo'] or 0))
                        responsable=st.text_input('Persona responsable',value=str(event['responsable'] or ''))
                    with b:
                        dt=st.date_input('Fecha de celebración',value=parse_date(event['fecha']),format='DD/MM/YYYY')
                        h1=st.time_input('Hora de inicio',value=event['hora_inicio'] or datetime.strptime('18:00','%H:%M').time())
                        h2=st.time_input('Hora de fin',value=event['hora_fin'] or datetime.strptime('20:00','%H:%M').time())
                        lugar=st.text_input('Lugar',value=str(event['lugar'] or ''))
                        estado=st.selectbox('Estado',DIN_ESTADOS,index=DIN_ESTADOS.index(event['estado']) if event['estado'] in DIN_ESTADOS else 0)
                    colaboradores=st.text_area('Colaboradores y entidades',value=str(event['colaboradores'] or ''))
                    obs=st.text_area('Notas internas',value=str(event['observaciones'] or ''))
                    if st.form_submit_button('Guardar ficha general',type='primary'):
                        if emax and emax<emin: st.error('Revisa el rango de edad.')
                        elif h2<h1: st.error('La hora de fin debe ser posterior al inicio.')
                        else:
                            write('''UPDATE er_din_eventos SET descripcion=:d,objetivos=:o,publico=:p,edad_min=:emin,edad_max=:emax,aforo=:af,fecha=:f,hora_inicio=:h1,hora_fin=:h2,lugar=:l,responsable=:r,colaboradores=:c,estado=:s,observaciones=:obs WHERE id=:id''',{'d':desc,'o':goals,'p':publico,'emin':int(emin),'emax':int(emax),'af':int(aforo) or None,'f':dt,'h1':h1,'h2':h2,'l':lugar,'r':responsable,'c':colaboradores,'s':estado,'obs':obs,'id':eid})
                            st.success('Ficha actualizada. El calendario se sincroniza automáticamente.')
                            st.rerun()
            with tab_budget:
                st.caption('Solo registramos una previsión orientativa de gastos; no es un sistema de contabilidad.')
                with st.form(f'din_budget_add_{eid}',clear_on_submit=True):
                    concept=st.text_input('Concepto *')
                    a,b=st.columns(2)
                    with a:
                        provider_name=st.text_input('Proveedor (puedes escribirlo o elegirlo después en Proveedores)')
                        qty=st.number_input('Unidades',min_value=0.0,value=1.0,step=1.0)
                    with b:
                        unit=st.number_input('Precio unitario (€)',min_value=0.0,value=0.0,step=5.0)
                        iva=st.selectbox('IVA (%)',[0,4,10,21],index=3)
                    note=st.text_input('Observaciones')
                    if st.form_submit_button('Añadir gasto previsto',type='primary'):
                        if concept.strip():
                            write('INSERT INTO er_din_presupuesto(evento_id,concepto,proveedor_externo,cantidad,precio_unitario,iva,observaciones) VALUES(:e,:c,:p,:q,:u,:i,:o)',{'e':eid,'c':concept.strip(),'p':provider_name,'q':qty,'u':unit,'i':iva,'o':note})
                            st.rerun()
                        else: st.error('Indica el concepto.')
                budgets=read('SELECT * FROM er_din_presupuesto WHERE evento_id=:e ORDER BY id',{'e':eid})
                if len(budgets):
                    budgets['Total previsto (€)']=budgets.apply(lambda r: float(r.cantidad or 0)*float(r.precio_unitario or 0)*(1+float(r.iva or 0)/100),axis=1)
                    st.dataframe(budgets[['concepto','proveedor_externo','cantidad','precio_unitario','iva','Total previsto (€)']].rename(columns={'concepto':'Concepto','proveedor_externo':'Proveedor','cantidad':'Unidades','precio_unitario':'Precio unitario','iva':'IVA %'}),use_container_width=True,hide_index=True)
                    st.metric('Total previsto de la actividad',f"{budgets['Total previsto (€)'].sum():,.2f} €")
                    del_id=st.selectbox('Eliminar línea de previsión',budgets.id.tolist(),format_func=lambda x: f"{int(x)} · {budgets.loc[budgets.id==x,'concepto'].iloc[0]}",key=f'din_budget_del_{eid}')
                    if st.button('Eliminar línea',key=f'din_budget_del_btn_{eid}'):
                        write('DELETE FROM er_din_presupuesto WHERE id=:id',{'id':int(del_id)}); st.rerun()
                else: st.info('Aún no hay gastos previstos.')
            with tab_call:
                with st.form(f'din_call_{eid}'):
                    channels=st.text_area('Canales de difusión',value=str(event['canales'] or ''),placeholder='Instagram, TikTok, WhatsApp, centros educativos, cartelería…')
                    a,b=st.columns(2)
                    with a:
                        open_date=st.date_input('Inicio de convocatoria',value=parse_date(event['fecha_inicio_convocatoria']),format='DD/MM/YYYY')
                        poster=st.text_input('Cartel / enlace principal',value=str(event['cartel_url'] or ''))
                    with b:
                        close_date=st.date_input('Cierre de inscripciones',value=parse_date(event['fecha_cierre_inscripcion']),format='DD/MM/YYYY')
                        poster_eu=st.text_input('Cartel en euskera · enlace',value=str(event['cartel_euskera_url'] or ''))
                    poster_es=st.text_input('Cartel en castellano · enlace',value=str(event['cartel_castellano_url'] or ''))
                    if st.form_submit_button('Guardar convocatoria',type='primary'):
                        if open_date and close_date and close_date<open_date: st.error('El cierre no puede ser anterior al inicio.')
                        else:
                            write('UPDATE er_din_eventos SET canales=:c,fecha_inicio_convocatoria=:o,fecha_cierre_inscripcion=:x,cartel_url=:p,cartel_euskera_url=:pe,cartel_castellano_url=:ps WHERE id=:id',{'c':channels,'o':open_date,'x':close_date,'p':poster,'pe':poster_eu,'ps':poster_es,'id':eid})
                            st.success('Convocatoria guardada y calendario actualizado.'); st.rerun()
                st.markdown('**Checklist de difusión**')
                for item in ['Cartel preparado','Cartel revisado en euskera y castellano','Publicación en redes','Difusión por WhatsApp','Envío a centros y entidades','Recordatorio antes del cierre']:
                    st.checkbox(item,key=f'din_check_{eid}_{item}')
            with tab_sign:
                st.markdown('#### Conexión con Jotform')
                with st.form(f'din_jotform_{eid}'):
                    form_id=st.text_input('ID del formulario Jotform',value=str(event['jotform_id'] or ''),help='Se encuentra en la URL o en la configuración del formulario.')
                    form_url=st.text_input('Enlace público del formulario',value=str(event['jotform_url'] or ''))
                    if st.form_submit_button('Guardar formulario',type='primary'):
                        write('UPDATE er_din_eventos SET jotform_id=:f,jotform_url=:u WHERE id=:id',{'f':form_id.strip(),'u':form_url.strip(),'id':eid}); st.rerun()
                api_key=secret('JOTFORM_API_KEY')
                if api_key and str(event['jotform_id'] or '').strip():
                    if st.button('⟳ Sincronizar inscripciones ahora',key=f'din_sync_{eid}',type='primary'):
                        try:
                            jotform_api_url='https://api.jotform.com/form/'+urllib.parse.quote(str(event['jotform_id']))+'/submissions?apiKey='+urllib.parse.quote(api_key)+'&limit=1000'
                            req=urllib.request.Request(jotform_api_url,headers={'User-Agent':'ErandioGazteria/1.0'})
                            with urllib.request.urlopen(req,timeout=20) as response: payload=json.loads(response.read().decode('utf-8'))
                            if payload.get('responseCode')!=200: raise ValueError(payload.get('message','Jotform no ha devuelto los datos.'))
                            saved=0
                            for sub in payload.get('content',[]):
                                answers=sub.get('answers',{}) or {}; vals=[]
                                for ans in answers.values():
                                    v=ans.get('answer') if isinstance(ans,dict) else ans
                                    if isinstance(v,dict): v=' '.join(str(x) for x in v.values())
                                    if isinstance(v,list): v=', '.join(map(str,v))
                                    if v: vals.append((str(ans.get('name','')).lower() if isinstance(ans,dict) else '',str(v)))
                                name=next((v for k,v in vals if any(x in k for x in ('name','nombre','full'))),'')
                                email=next((v for k,v in vals if 'email' in k or 'correo' in k),'')
                                phone=next((v for k,v in vals if any(x in k for x in ('phone','telefono','teléfono','mobile'))),'')
                                if not email:
                                    email=next((v for _,v in vals if re.search(r'[^@\s]+@[^@\s]+\.[^@\s]+',v)),'')
                                if not name and vals: name=vals[0][1]
                                submitted=sub.get('created_at') or sub.get('updated_at')
                                write('''INSERT INTO er_din_inscripciones(evento_id,jotform_submission_id,fecha_envio,nombre,email,telefono) VALUES(:e,:sid,:f,:n,:m,:t) ON CONFLICT(evento_id,jotform_submission_id) DO UPDATE SET fecha_envio=EXCLUDED.fecha_envio,nombre=EXCLUDED.nombre,email=EXCLUDED.email,telefono=EXCLUDED.telefono''',{'e':eid,'sid':str(sub.get('id')),'f':submitted,'n':name,'m':email,'t':phone})
                                saved+=1
                            write('UPDATE er_din_eventos SET jotform_last_sync=CURRENT_TIMESTAMP WHERE id=:id', {'id':eid})
                            st.success(f'Sincronización completada: {saved} respuestas revisadas.')
                            st.rerun()
                        except Exception as exc: st.error(f'No se pudo sincronizar Jotform: {exc}')
                else:
                    st.info('Para activar la sincronización automática, configura JOTFORM_API_KEY en Streamlit Secrets y añade el ID del formulario.')
                signups=read('SELECT * FROM er_din_inscripciones WHERE evento_id=:e ORDER BY fecha_envio DESC NULLS LAST',{'e':eid})
                capacity=int(event['aforo']) if event['aforo'] and not pd.isna(event['aforo']) else 0
                s1,s2,s3=st.columns(3); s1.metric('Inscripciones',len(signups)); s2.metric('Aforo',capacity or 'Sin definir'); s3.metric('Plazas libres',max(capacity-len(signups),0) if capacity else '—')
                if len(signups):
                    st.dataframe(signups[['nombre','email','telefono','fecha_envio']].rename(columns={'nombre':'Participante','email':'Correo','telefono':'Teléfono','fecha_envio':'Inscripción'}),use_container_width=True,hide_index=True)
                    csv=signups[['nombre','email','telefono','fecha_envio']].to_csv(index=False).encode('utf-8-sig')
                    st.download_button('Descargar listado CSV',csv,file_name=f'inscripciones_{eid}.csv',mime='text/csv')
                else: st.caption('Todavía no hay respuestas sincronizadas.')
            with tab_bases:
                with st.form(f'din_bases_{eid}'):
                    bases=st.text_area('Bases de participación',value=str(event['bases'] or ''),height=300,placeholder='Objeto, organización, requisitos de edad, inscripción, plazas, normas, funcionamiento, premios, privacidad e imagen, cancelaciones…')
                    if st.form_submit_button('Guardar bases',type='primary'):
                        write('UPDATE er_din_eventos SET bases=:b WHERE id=:id',{'b':bases,'id':eid}); st.success('Bases guardadas.')
                with st.expander('Añadir documento o material'):
                    with st.form(f'din_doc_add_{eid}',clear_on_submit=True):
                        typ=st.selectbox('Tipo',['Cartel','Bases','Programa','Autorización','Seguro','Fotografía','Presupuesto','Otro'])
                        docname=st.text_input('Nombre del documento *')
                        lang=st.selectbox('Idioma',['','Euskera','Castellano','Bilingüe'])
                        docurl=st.text_input('Enlace al archivo (Drive u otro almacenamiento)')
                        docnote=st.text_input('Observaciones')
                        if st.form_submit_button('Añadir documento'):
                            if docname.strip(): write('INSERT INTO er_din_documentos(evento_id,tipo,nombre,idioma,url,observaciones) VALUES(:e,:t,:n,:l,:u,:o)',{'e':eid,'t':typ,'n':docname,'l':lang,'u':docurl,'o':docnote}); st.rerun()
                docs=read('SELECT * FROM er_din_documentos WHERE evento_id=:e ORDER BY creado DESC',{'e':eid})
                if len(docs):
                    for _,doc in docs.iterrows():
                        st.markdown(f"- **{doc['tipo']} · {doc['nombre']}** ({doc['idioma'] or 'Sin idioma'})"+(f" — [Abrir archivo]({doc['url']})" if doc['url'] else ''))
                else: st.caption('No hay documentos añadidos.')
            with tab_prizes:
                with st.form(f'din_prize_add_{eid}',clear_on_submit=True):
                    a,b=st.columns(2)
                    with a:
                        prize_type=st.selectbox('Tipo',['Premio','Regalo','Merchandising'])
                        prize_name=st.text_input('Descripción *')
                        prize_qty=st.number_input('Cantidad',min_value=1,value=1)
                    with b:
                        prize_provider=st.text_input('Proveedor')
                        prize_cost=st.number_input('Coste unitario previsto (€)',min_value=0.0,value=0.0)
                        prize_state=st.selectbox('Situación',['Pendiente','Encargado','Recibido','Entregado'])
                    prize_note=st.text_input('Tallas, colores u observaciones')
                    if st.form_submit_button('Añadir premio o material'):
                        if prize_name.strip(): write('INSERT INTO er_din_premios(evento_id,tipo,nombre,cantidad,proveedor,coste_unitario,estado,observaciones) VALUES(:e,:t,:n,:q,:p,:c,:s,:o)',{'e':eid,'t':prize_type,'n':prize_name,'q':prize_qty,'p':prize_provider,'c':prize_cost,'s':prize_state,'o':prize_note}); st.rerun()
                prizes=read('SELECT * FROM er_din_premios WHERE evento_id=:e ORDER BY id',{'e':eid})
                if len(prizes): table(prizes,['tipo','nombre','cantidad','proveedor','coste_unitario','estado','observaciones'],['Tipo','Descripción','Cantidad','Proveedor','Coste unitario previsto','Estado','Observaciones'])
                else: st.info('Todavía no hay premios ni merchandising registrados.')
            with tab_eval:
                with st.form(f'din_eval_{eid}'):
                    a,b=st.columns(2)
                    with a:
                        attendance=st.number_input('Asistencia real',min_value=0,value=int(event['evaluacion_asistencia'] or 0))
                        rating=st.slider('Valoración general',min_value=0.0,max_value=5.0,value=float(event['evaluacion_valoracion'] or 0),step=0.5)
                    with b:
                        objective=st.text_area('¿Se han cumplido los objetivos?',value=str(event['evaluacion_objetivos'] or ''))
                        incidents=st.text_area('Incidencias',value=str(event['evaluacion_incidencias'] or ''))
                    positives=st.text_area('¿Qué ha funcionado bien?',value=str(event['evaluacion_positivos'] or ''))
                    improvements=st.text_area('¿Qué mejoraríamos para la próxima?',value=str(event['evaluacion_mejoras'] or ''))
                    if st.form_submit_button('Guardar evaluación',type='primary'):
                        write('UPDATE er_din_eventos SET evaluacion_asistencia=:a,evaluacion_valoracion=:r,evaluacion_objetivos=:o,evaluacion_incidencias=:i,evaluacion_positivos=:p,evaluacion_mejoras=:m WHERE id=:id',{'a':int(attendance),'r':rating,'o':objective,'i':incidents,'p':positives,'m':improvements,'id':eid}); st.success('Evaluación guardada.')

    elif section == 'Proveedores':
        st.subheader('Proveedores y colaboradores')
        st.caption('El directorio comparte la información básica con Contactos. Aquí añadimos su relación con Dinamización.')
        with st.expander('＋ Vincular un contacto como proveedor',expanded=False):
            if din_contacts.empty: st.info('Primero añade el contacto en la sección Contactos de la intranet.')
            else:
                with st.form('din_provider_add'):
                    cid=st.selectbox('Contacto',din_contact_options,format_func=lambda x:din_contact_labels[x])
                    service=st.text_input('Tipo de servicio / material')
                    notes=st.text_area('Notas')
                    if st.form_submit_button('Añadir a proveedores',type='primary'):
                        write('INSERT INTO er_din_proveedores(contacto_id,tipo_servicio,notas) VALUES(:c,:s,:n) ON CONFLICT(contacto_id) DO UPDATE SET tipo_servicio=EXCLUDED.tipo_servicio,notas=EXCLUDED.notas',{'c':int(cid),'s':service,'n':notes}); st.rerun()
        provider_rows=read('''SELECT p.id,c.id AS contacto_id,c.nombre,c.entidad,c.cargo,c.email,c.telefono,p.tipo_servicio,p.notas
            FROM er_din_proveedores p JOIN er_contactos c ON c.id=p.contacto_id ORDER BY c.nombre''')
        if len(provider_rows): table(provider_rows,['nombre','entidad','tipo_servicio','email','telefono','notas'],['Contacto','Entidad','Servicio','Correo','Teléfono','Notas'])
        else: st.info('Todavía no has vinculado proveedores. Puedes crear primero sus datos en Contactos.')

    elif section == 'Presupuesto':
        st.subheader('Presupuesto previsto')
        st.caption('Una estimación de lo que puede costar cada actividad. Sin gestión de pagos ni contabilidad.')
        summary=read('''SELECT e.id,e.nombre,COALESCE(SUM(p.cantidad*p.precio_unitario*(1+p.iva/100)),0) AS total
            FROM er_din_eventos e LEFT JOIN er_din_presupuesto p ON p.evento_id=e.id GROUP BY e.id,e.nombre ORDER BY e.nombre''')
        if len(summary):
            st.dataframe(summary.rename(columns={'nombre':'Actividad','total':'Presupuesto previsto (€)'}),use_container_width=True,hide_index=True)
            st.metric('Total previsto para Dinamización',f"{summary.total.sum():,.2f} €")
        else: st.info('No hay previsiones registradas.')
        st.caption('Para añadir o modificar conceptos, entra en la pestaña Presupuesto de cada actividad.')


st.divider()
st.caption('Erandio · Gestión interna de proyectos · La publicación debe ser privada. Antes de incorporar datos personales, verifica el acceso y las políticas de Supabase.')
