import base64
import hashlib
import io
import os
import sqlite3
from datetime import datetime, timedelta
from zoneinfo import ZoneInfo
import psycopg2
import psycopg2.extras
import streamlit as st
import streamlit.components.v1 as components

ZONA_CLUB = ZoneInfo("Europe/Madrid")


def ahora_club() -> datetime:
    return datetime.now(ZONA_CLUB).replace(tzinfo=None)


ORDEN_CATEGORIAS = [
    "Prebenjamín",
    "Benjamín",
    "Alevín",
    "Infantil",
    "Cadete",
    "Juvenil",
]


def _normalizar_cat(cat_texto: str) -> str:
    txt = (cat_texto or "").strip()
    low = txt.lower().replace("í", "i").replace("é", "e")
    mapa = {
        "prebenjamin": "Prebenjamín",
        "benjamin": "Benjamín",
        "alevin": "Alevín",
        "infantil": "Infantil",
        "cadete": "Cadete",
        "juvenil": "Juvenil",
    }
    return mapa.get(low, txt)


def ordenar_categorias(lista_cats):
    limpias = []
    vistas = set()
    for c in lista_cats:
        norm = _normalizar_cat(c)
        if norm and norm not in vistas:
            vistas.add(norm)
            limpias.append(norm)
    ordenadas = [c for c in ORDEN_CATEGORIAS if c in limpias]
    resto = sorted([c for c in limpias if c not in ORDEN_CATEGORIAS])
    return ordenadas + resto


PAGE_ICON_PATH = next(
    (
        ruta
        for ruta in [
            "escudo.png",
            "escudo.jpg",
            "escudo.jpeg",
            "escudo.webp",
            "static/escudo.png",
            "static/escudo.jpg",
        ]
        if os.path.exists(ruta)
    ),
    "⚽",
)

st.set_page_config(
    page_title="U.D. Penya Arrabal",
    page_icon=PAGE_ICON_PATH,
    layout="wide",
    initial_sidebar_state="collapsed",
)

SQLITE_FALLBACK = "club_penya_arrabal.db"
DATABASE_URL = os.environ.get("DATABASE_URL", "").strip()
ADMIN_EMAIL = os.environ.get("ADMIN_EMAIL", "mendoz28@hotmail.com").strip()
ADMIN_PASS = os.environ.get("ADMIN_PASS", "Izan2012*").strip()
USE_PG = bool(DATABASE_URL)


def _adapt_sql(sql: str) -> str:
    return sql.replace("?", "%s") if USE_PG else sql


class DBConn:
    def __init__(self):
        if USE_PG:
            self._conn = psycopg2.connect(DATABASE_URL)
            self._cur = self._conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor)
        else:
            self._conn = sqlite3.connect(SQLITE_FALLBACK, check_same_thread=False)
            self._conn.row_factory = lambda cursor, row: {
                col[0]: row[idx] for idx, col in enumerate(cursor.description)
            }
            self._cur = self._conn.cursor()

    def execute(self, sql: str, params=()):
        self._cur.execute(_adapt_sql(sql), params)
        return self

    def fetchall(self):
        rows = self._cur.fetchall()
        return [dict(r) for r in rows] if USE_PG else rows

    def fetchone(self):
        row = self._cur.fetchone()
        return dict(row) if (USE_PG and row is not None) else row

    def commit(self):
        self._conn.commit()

    def close(self):
        try:
            self._cur.close()
        except Exception:
            pass
        self._conn.close()


def get_conn() -> DBConn:
    return DBConn()


def hash_pass(pwd: str) -> str:
    return hashlib.sha256(pwd.strip().encode("utf-8")).hexdigest()


def generar_excel_usuarios_bytes():
    try:
        import openpyxl
    except ImportError:
        return None

    c = get_conn()
    filas = c.execute(
        "SELECT id, nombre_apellidos, usuario, rol, detalle_vinculo, fecha_registro "
        "FROM usuarios_club ORDER BY id ASC"
    ).fetchall()
    c.close()

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Usuarios"
    ws.append(
        [
            "ID",
            "Nombre y Apellidos",
            "Usuario",
            "Rol",
            "Detalle Vinculo",
            "Fecha Registro",
        ]
    )
    for f in filas:
        ws.append(
            [
                f["id"],
                f["nombre_apellidos"],
                f["usuario"],
                f["rol"],
                f["detalle_vinculo"],
                f["fecha_registro"],
            ]
        )
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


def init_extra_tables():
    conn = get_conn()
    if USE_PG:
        conn.execute(
            "CREATE TABLE IF NOT EXISTS goles_partido ("
            "id SERIAL PRIMARY KEY, "
            "partido_id INTEGER NOT NULL, "
            "jugador_id INTEGER NOT NULL, "
            "cantidad INTEGER NOT NULL DEFAULT 1, "
            "UNIQUE(partido_id, jugador_id))"
        )
        conn.execute(
            "CREATE TABLE IF NOT EXISTS usuarios_club ("
            "id SERIAL PRIMARY KEY, "
            "nombre_apellidos TEXT NOT NULL, "
            "usuario TEXT NOT NULL UNIQUE, "
            "password_hash TEXT NOT NULL, "
            "rol TEXT NOT NULL, "
            "detalle_vinculo TEXT, "
            "fecha_registro TEXT)"
        )
        conn.execute(
            "CREATE TABLE IF NOT EXISTS propuestas_partido ("
            "id SERIAL PRIMARY KEY, "
            "partido_id INTEGER NOT NULL, "
            "usuario_id INTEGER, "
            "autor_nombre TEXT, "
            "autor_rol TEXT, "
            "goles_local_prop INTEGER, "
            "goles_visitante_prop INTEGER, "
            "goleador_id INTEGER, "
            "goleador_nombre TEXT, "
            "goles_nuestros_prop INTEGER DEFAULT 0, "
            "nota TEXT, "
            "estado TEXT NOT NULL DEFAULT 'Pendiente', "
            "fecha_envio TEXT, "
            "fecha_revision TEXT)"
        )
        conn.execute(
            "ALTER TABLE partidos ADD COLUMN IF NOT EXISTS goles_local INTEGER"
        )
        conn.execute(
            "ALTER TABLE partidos ADD COLUMN IF NOT EXISTS goles_visitante INTEGER"
        )
        conn.execute(
            "ALTER TABLE partidos ADD COLUMN IF NOT EXISTS estado TEXT DEFAULT 'Pendiente'"
        )
        conn.execute(
            "ALTER TABLE partidos ADD COLUMN IF NOT EXISTS cerrado INTEGER DEFAULT 0"
        )
    else:
        conn.execute(
            "CREATE TABLE IF NOT EXISTS goles_partido ("
            "id INTEGER PRIMARY KEY AUTOINCREMENT, "
            "partido_id INTEGER NOT NULL, "
            "jugador_id INTEGER NOT NULL, "
            "cantidad INTEGER NOT NULL DEFAULT 1, "
            "UNIQUE(partido_id, jugador_id))"
        )
        conn.execute(
            "CREATE TABLE IF NOT EXISTS usuarios_club ("
            "id INTEGER PRIMARY KEY AUTOINCREMENT, "
            "nombre_apellidos TEXT NOT NULL, "
            "usuario TEXT NOT NULL UNIQUE, "
            "password_hash TEXT NOT NULL, "
            "rol TEXT NOT NULL, "
            "detalle_vinculo TEXT, "
            "fecha_registro TEXT)"
        )
        conn.execute(
            "CREATE TABLE IF NOT EXISTS propuestas_partido ("
            "id INTEGER PRIMARY KEY AUTOINCREMENT, "
            "partido_id INTEGER NOT NULL, "
            "usuario_id INTEGER, "
            "autor_nombre TEXT, "
            "autor_rol TEXT, "
            "goles_local_prop INTEGER, "
            "goles_visitante_prop INTEGER, "
            "goleador_id INTEGER, "
            "goleador_nombre TEXT, "
            "goles_nuestros_prop INTEGER DEFAULT 0, "
            "nota TEXT, "
            "estado TEXT NOT NULL DEFAULT 'Pendiente', "
            "fecha_envio TEXT, "
            "fecha_revision TEXT)"
        )
        cols = [r["name"] for r in conn.execute("PRAGMA table_info(partidos)").fetchall()]
        if "goles_local" not in cols:
            conn.execute("ALTER TABLE partidos ADD COLUMN goles_local INTEGER")
        if "goles_visitante" not in cols:
            conn.execute("ALTER TABLE partidos ADD COLUMN goles_visitante INTEGER")
        if "estado" not in cols:
            conn.execute("ALTER TABLE partidos ADD COLUMN estado TEXT DEFAULT 'Pendiente'")
        if "cerrado" not in cols:
            conn.execute("ALTER TABLE partidos ADD COLUMN cerrado INTEGER DEFAULT 0")

    adm = conn.execute(
        "SELECT id FROM usuarios_club WHERE LOWER(usuario) = LOWER(?)", (ADMIN_EMAIL,)
    ).fetchone()
    if not adm:
        conn.execute(
            "INSERT INTO usuarios_club "
            "(nombre_apellidos, usuario, password_hash, rol, detalle_vinculo, fecha_registro) "
            "VALUES (?, ?, ?, ?, ?, ?)",
            (
                "Administrador Club",
                ADMIN_EMAIL,
                hash_pass(ADMIN_PASS),
                "Administrador",
                "Administrador General U.D. Penya Arrabal",
                ahora_club().strftime("%Y-%m-%d %H:%M"),
            ),
        )
    else:
        conn.execute(
            "UPDATE usuarios_club SET password_hash = ?, rol = 'Administrador' WHERE id = ?",
            (hash_pass(ADMIN_PASS), adm["id"]),
        )
    conn.commit()
    conn.close()


init_extra_tables()


def get_escudo_data():
    rutas = [
        "escudo.png",
        "escudo.jpg",
        "escudo.jpeg",
        "escudo.webp",
        "static/escudo.png",
        "static/escudo.jpg",
    ]
    for ruta in rutas:
        if os.path.exists(ruta):
            with open(ruta, "rb") as f:
                b64 = base64.b64encode(f.read()).decode()
            mime = "image/png" if ruta.lower().endswith("png") else "image/jpeg"
            return mime, b64
    return None, None


def get_escudo_html():
    mime, b64 = get_escudo_data()
    if b64:
        return (
            '<div class="crest-box"><img src="data:'
            + mime
            + ";base64,"
            + b64
            + '" class="crest-img"></div>'
        )
    return '<div class="crest-box crest-fallback">PA</div>'


def inject_mobile_app_icons():
    mime, b64 = get_escudo_data()
    if not b64:
        return
    data_uri = f"data:{mime};base64,{b64}"
    js = f"""
    <script>
    (function() {{
        try {{
            const doc = window.parent.document;
            const head = doc.head;
            const iconUrl = "{data_uri}";

            function setMeta(name, content) {{
                let tag = head.querySelector('meta[name="' + name + '"]');
                if (!tag) {{
                    tag = doc.createElement('meta');
                    tag.setAttribute('name', name);
                    head.appendChild(tag);
                }}
                tag.setAttribute('content', content);
            }}

            function setLink(rel, href) {{
                let link = head.querySelector('link[rel="' + rel + '"]');
                if (!link) {{
                    link = doc.createElement('link');
                    link.setAttribute('rel', rel);
                    head.appendChild(link);
                }}
                link.setAttribute('href', href);
            }}

            setMeta('apple-mobile-web-app-capable', 'yes');
            setMeta('apple-mobile-web-app-status-bar-style', 'black-translucent');
            setMeta('apple-mobile-web-app-title', 'Penya Arrabal');
            setMeta('mobile-web-app-capable', 'yes');
            setMeta('application-name', 'Penya Arrabal');
            setMeta('theme-color', '#09090D');

            setLink('apple-touch-icon', iconUrl);
            setLink('icon', iconUrl);
            setLink('shortcut icon', iconUrl);
        }} catch (e) {{}}
    }})();
    </script>
    """
    components.html(js, height=0, width=0)


inject_mobile_app_icons()

CSS_CODE = """
<style>
@import url('https://fonts.googleapis.com/css2?family=Orbitron:wght@700;900&family=Rajdhani:wght@600;700&display=swap');

html, body {
  overflow-x: hidden !important;
  max-width: 100vw !important;
}

.stApp, [data-testid='stAppViewContainer'], [data-testid='stHeader'], [data-testid='stMain'] {
  background: radial-gradient(circle at 50% 0%, #1C070D 0%, #09090D 42%, #050508 100%) !important;
  color: #FFFFFF !important;
  overflow-x: hidden !important;
}

.stApp p, .stApp span, .stApp label, .stApp div, .stApp h1, .stApp h2, .stApp h3, .stApp h4, .stApp li, .stApp small {
  color: #FFFFFF !important;
}

.block-container {
  padding-top: 1.1rem !important;
  padding-bottom: 3.5rem !important;
  padding-left: 1rem !important;
  padding-right: 1rem !important;
  max-width: 1140px !important;
}

div[data-baseweb='select'] > div,
div[data-baseweb='select'] span,
div[data-baseweb='select'] div,
div[data-baseweb='select'] svg {
  background-color: #13131C !important;
  color: #FFFFFF !important;
  fill: #FFFFFF !important;
}
div[data-baseweb='select'] > div {
  border: 2px solid #E1062C !important;
  border-radius: 12px !important;
}

ul[role='listbox'], ul[role='listbox'] li, ul[role='listbox'] li * {
  background-color: #13131C !important;
  color: #FFFFFF !important;
}
ul[role='listbox'] li:hover, ul[role='listbox'] li:hover * {
  background-color: #E1062C !important;
  color: #FFFFFF !important;
}

div[data-baseweb='input'],
div[data-baseweb='base-input'],
div[data-baseweb='input'] > div,
div[data-baseweb='base-input'] > div {
  background-color: #13131C !important;
  border-color: #E1062C !important;
  border-radius: 12px !important;
  color: #FFFFFF !important;
}

input, textarea, input::placeholder, textarea::placeholder {
  background-color: #13131C !important;
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
  caret-color: #FFFFFF !important;
  opacity: 1 !important;
}

input:-webkit-autofill,
input:-webkit-autofill:hover,
input:-webkit-autofill:focus,
input:-webkit-autofill:active {
  -webkit-box-shadow: 0 0 0 1000px #13131C inset !important;
  -webkit-text-fill-color: #FFFFFF !important;
  caret-color: #FFFFFF !important;
}

button[aria-label="Show password"],
button[aria-label="Hide password"],
div[data-baseweb='input'] button,
div[data-baseweb='base-input'] button {
  background-color: #FFFFFF !important;
  border-radius: 8px !important;
}

div[data-baseweb='input'] button *,
div[data-baseweb='base-input'] button *,
div[data-baseweb='input'] button svg,
div[data-baseweb='base-input'] button svg,
div[data-baseweb='input'] button path,
div[data-baseweb='base-input'] button path {
  color: #000000 !important;
  -webkit-text-fill-color: #000000 !important;
  fill: #000000 !important;
}

[data-testid='stAlert'],
[data-testid='stNotification'],
[data-testid='stAlert'] > div,
[data-testid='stAlert'] p,
[data-testid='stAlert'] span,
[data-testid='stAlert'] div {
  background-color: #1A1216 !important;
  border-color: #E1062C !important;
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
}

.hero-banner {
  background: linear-gradient(135deg, rgba(225,6,44,0.34) 0%, rgba(16,16,24,0.95) 48%, rgba(8,8,12,0.99) 100%);
  padding: 1.4rem 1.75rem;
  border-radius: 22px;
  border: 2.5px solid #E1062C;
  box-shadow: 0 0 40px rgba(225,6,44,0.38);
  display: flex;
  align-items: center;
  gap: 1.4rem;
  margin-bottom: 0.9rem;
  width: 100%;
  box-sizing: border-box;
}
.crest-box {
  background: linear-gradient(145deg, #1A1A24, #0D0D12);
  padding: 8px;
  border-radius: 18px;
  border: 2.5px solid #E1062C;
  box-shadow: 0 0 25px rgba(225,6,44,0.75);
  flex-shrink: 0;
}
.crest-img {
  width: 84px;
  height: 84px;
  object-fit: contain;
  display: block;
}
.crest-fallback {
  width: 84px;
  height: 84px;
  display: flex;
  align-items: center;
  justify-content: center;
  font-weight: 900;
  color: #FFFFFF;
  font-size: 26px;
}
.hero-text {
  min-width: 0;
  flex: 1;
}
.hero-kicker {
  font-family: 'Rajdhani', sans-serif;
  color: #FFFFFF !important;
  font-size: 0.88rem;
  font-weight: 700;
  letter-spacing: 2.5px;
  text-transform: uppercase;
  margin-bottom: 0.25rem;
}
.hero-title {
  font-family: 'Orbitron', sans-serif;
  font-size: 2.15rem;
  font-weight: 900;
  margin: 0;
  line-height: 1.12;
  letter-spacing: 1.2px;
  text-transform: uppercase;
  color: #FFFFFF !important;
  text-shadow: 0 0 22px rgba(225,6,44,0.75);
  word-break: keep-all;
}
.hero-sub {
  font-size: 0.94rem;
  color: #FFFFFF !important;
  margin: 0.4rem 0 0 0;
  line-height: 1.35;
}
.test-sign {
  font-family: 'Orbitron', sans-serif;
  background: linear-gradient(90deg, rgba(225,6,44,0.42) 0%, rgba(26,12,18,0.96) 50%, rgba(225,6,44,0.42) 100%);
  border: 2.5px solid #E1062C;
  box-shadow: 0 0 24px rgba(225,6,44,0.48);
  border-radius: 14px;
  padding: 0.65rem 1.1rem;
  margin-bottom: 0.9rem;
  text-align: center;
  font-size: 1rem;
  font-weight: 900;
  letter-spacing: 2.2px;
  text-transform: uppercase;
  color: #FFFFFF !important;
}
.install-box {
  background: rgba(225,6,44,0.18);
  border: 2.5px solid #E1062C;
  border-radius: 16px;
  padding: 0.9rem 1.1rem;
  margin-bottom: 1.15rem;
  font-size: 0.9rem;
  line-height: 1.45;
  box-shadow: 0 6px 20px rgba(225,6,44,0.22);
}
.user-bar {
  background: rgba(20,20,30,0.96);
  border: 2.5px solid #E1062C;
  border-radius: 14px;
  padding: 0.65rem 1rem;
  margin-bottom: 1rem;
  font-size: 0.88rem;
  color: #FFFFFF !important;
  word-wrap: break-word;
}

.stTabs [data-baseweb='tab-list'] {
  gap: 8px;
  background-color: #101018 !important;
  padding: 6px;
  border-radius: 16px;
  border: 2px solid #E1062C;
  flex-wrap: wrap !important;
}
.stTabs [data-baseweb='tab'] {
  border-radius: 12px;
  padding: 9px 14px;
  font-family: 'Rajdhani', sans-serif;
  font-size: 1.02rem;
  font-weight: 700;
  background: transparent !important;
}
.stTabs [data-baseweb='tab'] p, .stTabs [data-baseweb='tab'] span {
  color: #FFFFFF !important;
}
.stTabs [aria-selected='true'] {
  background: linear-gradient(90deg, #E1062C 0%, #99031D 100%) !important;
  color: #FFFFFF !important;
  box-shadow: 0 0 20px rgba(225,6,44,0.65);
}

.day-header {
  font-family: 'Orbitron', sans-serif;
  font-size: 1rem;
  font-weight: 700;
  color: #FFFFFF !important;
  text-transform: uppercase;
  letter-spacing: 1.2px;
  margin: 1.5rem 0 0.8rem 0;
  padding: 0.5rem 0.95rem;
  border-top: 2px solid #E1062C;
  border-right: 2px solid #E1062C;
  border-bottom: 2px solid #E1062C;
  border-left: 8px solid #FF1E42;
  background: linear-gradient(90deg, rgba(225,6,44,0.34) 0%, rgba(22,10,16,0.88) 70%, rgba(16,16,24,0.6) 100%);
  border-radius: 0 12px 12px 0;
  box-shadow: 0 4px 16px rgba(225,6,44,0.25);
}
.match-card {
  background: linear-gradient(145deg, rgba(26,14,20,0.97) 0%, rgba(12,12,18,0.99) 100%);
  border: 2.5px solid #E1062C;
  border-left: 8px solid #FF1E42;
  border-radius: 16px;
  padding: 0.95rem 1.15rem 0.75rem 1.15rem;
  margin-bottom: 1.05rem;
  box-shadow: 0 10px 28px rgba(0,0,0,0.72), 0 0 18px rgba(225,6,44,0.28);
}
.match-meta {
  font-size: 0.8rem;
  color: #FFFFFF !important;
  font-weight: 600;
  margin-bottom: 0.6rem;
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  gap: 0.45rem;
}
.scoreboard {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 0.75rem;
  font-size: 1.08rem;
  font-weight: 800;
}
.team-box-left {
  flex: 1;
  text-align: left;
  min-width: 0;
  word-break: break-word;
}
.team-box-right {
  flex: 1;
  text-align: right;
  min-width: 0;
  word-break: break-word;
}
.team-ours, .team-rival { color: #FFFFFF !important; }
.score-pill {
  font-family: 'Orbitron', sans-serif;
  background: #060609;
  color: #FFFFFF !important;
  border: 2px solid #FF1E42;
  box-shadow: 0 0 18px rgba(225,6,44,0.55);
  padding: 0.32rem 0.95rem;
  border-radius: 12px;
  font-size: 1.28rem;
  font-weight: 900;
  letter-spacing: 2px;
  white-space: nowrap;
  flex-shrink: 0;
}
.score-vs {
  font-family: 'Orbitron', sans-serif;
  background: #181822;
  color: #FFFFFF !important;
  border: 2px solid #E1062C;
  padding: 0.32rem 0.85rem;
  border-radius: 12px;
  font-size: 0.95rem;
  font-weight: 700;
  letter-spacing: 1.5px;
  white-space: nowrap;
  flex-shrink: 0;
}
.match-footer-bar {
  margin-top: 0.65rem;
  padding-top: 0.55rem;
  border-top: 2px solid rgba(225,6,44,0.55);
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  justify-content: space-between;
  gap: 0.5rem;
}
.match-scorers-inline {
  font-size: 0.82rem;
  color: #E5E7EB !important;
  line-height: 1.35;
}
.inline-panel-box {
  background: rgba(20, 12, 17, 0.98);
  border: 2.5px solid #E1062C;
  border-left: 8px solid #FF1E42;
  border-radius: 14px;
  padding: 0.9rem 1.05rem;
  margin-top: 0.45rem;
  margin-bottom: 1.1rem;
  box-shadow: 0 8px 24px rgba(225,6,44,0.3);
}
.badge-live {
  background: rgba(225,6,44,0.35);
  color: #FFFFFF !important;
  border: 1.5px solid #FF1E42;
  padding: 2px 9px;
  border-radius: 999px;
  font-size: 0.7rem;
  font-weight: 800;
}
.badge-prov {
  background: rgba(37,99,235,0.38);
  color: #FFFFFF !important;
  border: 1.5px solid #60A5FA;
  padding: 2px 9px;
  border-radius: 999px;
  font-size: 0.7rem;
  font-weight: 800;
}
.badge-closed {
  background: rgba(22,163,74,0.38);
  color: #FFFFFF !important;
  border: 1.5px solid #22C55E;
  padding: 2px 9px;
  border-radius: 999px;
  font-size: 0.7rem;
  font-weight: 800;
}
.badge-div {
  background: rgba(225,6,44,0.32);
  color: #FFFFFF !important;
  border: 1.5px solid #E1062C;
  padding: 2px 8px;
  border-radius: 6px;
  font-size: 0.72rem;
  font-weight: 700;
}

[data-testid='stExpander'] {
  background-color: #111119 !important;
  border: 2px solid #E1062C !important;
  border-radius: 12px !important;
  margin-bottom: 0.9rem !important;
}
[data-testid='stExpander'] summary,
[data-testid='stExpander'] summary p,
[data-testid='stExpander'] summary span {
  color: #FFFFFF !important;
  font-weight: 700 !important;
}

div.stButton > button,
div.stButton > button *,
div[data-testid='stDownloadButton'] > button,
div[data-testid='stDownloadButton'] > button * {
  background-color: #181824 !important;
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
  border-radius: 10px !important;
  font-weight: 700 !important;
  border: 2px solid #E1062C !important;
}

button[kind='primary'],
div[data-testid='stBaseButton-primary'] button,
div.stButton > button[kind='primary'] {
  background: linear-gradient(90deg, #E1062C 0%, #A3031F 100%) !important;
  background-color: #E1062C !important;
  border: 2px solid #FF2A4E !important;
  color: #FFFFFF !important;
  box-shadow: 0 4px 16px rgba(225,6,44,0.55) !important;
}

button[kind='primary'] *,
div[data-testid='stBaseButton-primary'] button *,
div.stButton > button[kind='primary'] * {
  background: transparent !important;
  background-color: transparent !important;
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
}

/* ADAPTACIÓN VERTICAL PARA MÓVILES */
@media (max-width: 768px) {
  .block-container {
    padding-top: 0.75rem !important;
    padding-left: 0.65rem !important;
    padding-right: 0.65rem !important;
  }
  .hero-banner {
    flex-direction: column !important;
    text-align: center !important;
    padding: 1.15rem 0.9rem !important;
    gap: 0.85rem !important;
    border-radius: 18px !important;
  }
  .crest-img {
    width: 72px !important;
    height: 72px !important;
  }
  .hero-kicker {
    font-size: 0.76rem !important;
    letter-spacing: 1.4px !important;
  }
  .hero-title {
    font-size: 1.42rem !important;
    letter-spacing: 0.5px !important;
    line-height: 1.18 !important;
  }
  .hero-sub {
    font-size: 0.86rem !important;
    margin-top: 0.35rem !important;
  }
  .test-sign {
    font-size: 0.84rem !important;
    letter-spacing: 1.4px !important;
    padding: 0.55rem 0.75rem !important;
  }
  .match-card {
    border-width: 2.5px !important;
    border-left-width: 7px !important;
    margin-bottom: 1.15rem !important;
  }
  .stTabs [data-baseweb='tab'] {
    padding: 8px 10px !important;
    font-size: 0.92rem !important;
    flex: 1 1 auto !important;
    justify-content: center !important;
  }
  .scoreboard {
    flex-direction: column !important;
    text-align: center !important;
    gap: 0.5rem !important;
    font-size: 1rem !important;
  }
  .team-box-left, .team-box-right {
    text-align: center !important;
    width: 100% !important;
  }
  .score-pill {
    font-size: 1.2rem !important;
    padding: 0.28rem 0.9rem !important;
  }
  .day-header {
    font-size: 0.88rem !important;
    letter-spacing: 0.8px !important;
  }
}
</style>
"""
st.markdown(CSS_CODE, unsafe_allow_html=True)

HERO_HTML = (
    '<div class="hero-banner">'
    + get_escudo_html()
    + '<div class="hero-text">'
    + '<div class="hero-kicker">● MATCH CENTER EN DIRECTO · 2026-2027</div>'
    + '<h1 class="hero-title">U.D. Penya Arrabal</h1>'
    + '<p class="hero-sub">Resultados en tiempo real, partidos de la semana y goleadores oficiales</p>'
    + "</div></div>"
)
st.markdown(HERO_HTML, unsafe_allow_html=True)

TEST_SIGN_HTML = '<div class="test-sign">⚠️ APLICACION EN PRUEBA ⚠️</div>'
st.markdown(TEST_SIGN_HTML, unsafe_allow_html=True)

INSTALL_GUIDE_HTML = (
    '<div class="install-box">'
    "<b>📲 ¿Quieres tener el acceso directo en tu móvil?</b><br>"
    "• <b>Android (Chrome):</b> pulsa los tres puntos <b>⋮</b> (arriba a la derecha) y elige <b>Añadir a pantalla de inicio</b> (o <i>Instalar aplicación</i>).<br>"
    "• <b>iPhone (Safari):</b> pulsa el botón <b>Compartir</b> y elige <b>Añadir a pantalla de inicio</b>."
    "</div>"
)
st.markdown(INSTALL_GUIDE_HTML, unsafe_allow_html=True)

conn = get_conn()
equipos = conn.execute("SELECT * FROM equipos ORDER BY entidad, id").fetchall()
if not equipos:
    st.error("No se encontraron equipos en la base de datos.")
    st.stop()

if "usuario_activo" not in st.session_state:
    st.session_state["usuario_activo"] = None

if "partido_abierto_key" not in st.session_state:
    st.session_state["partido_abierto_key"] = None

usr = st.session_state["usuario_activo"]
es_admin = bool(usr) and (
    (usr["rol"] == "Administrador")
    or (usr["usuario"].strip().lower() == ADMIN_EMAIL.lower())
)

if usr:
    c_u1, c_u2 = st.columns([4, 1])
    with c_u1:
        rol_tag = "👑 ADMINISTRADOR" if es_admin else f"👤 {usr['rol']}"
        st.markdown(
            f'<div class="user-bar">{rol_tag} · <b>{usr["nombre_apellidos"]}</b> · <span style="color:#FF6B85;">{usr["detalle_vinculo"]}</span></div>',
            unsafe_allow_html=True,
        )
    with c_u2:
        if st.button("🚪 Cerrar sesión", use_container_width=True):
            st.session_state["usuario_activo"] = None
            st.session_state["partido_abierto_key"] = None
            st.rerun()
else:
    with st.expander("📝 Registrarse o Iniciar Sesión"):
        tab_reg, tab_login = st.tabs(
            ["📝 Registrarse (Nuevo Usuario)", "🔑 Iniciar Sesión"]
        )

        with tab_reg:
            r_nombre = st.text_input(
                "Nombre y Apellidos *",
                placeholder="Ej: Roberto García López",
                key="reg_nom",
            )
            r_user = st.text_input(
                "Usuario: Correo electrónico o teléfono móvil *",
                placeholder="Ej: roberto@email.com o 600123456",
                key="reg_usr",
            )
            c_p1, c_p2 = st.columns(2)
            with c_p1:
                r_pass1 = st.text_input("Contraseña *", type="password", key="reg_p1")
            with c_p2:
                r_pass2 = st.text_input(
                    "Confirmar contraseña *", type="password", key="reg_p2"
                )

            r_rol = st.radio(
                "¿Cuál es tu vínculo con el club? *",
                [
                    "Padre / Madre / Familiar",
                    "Jugador / Jugadora",
                    "Entrenador / Cuerpo Técnico",
                ],
                horizontal=True,
                key="reg_rol",
            )

            detalle_final = ""
            r_jugador = ""
            clubs_unicos = sorted(
                list(dict.fromkeys([e["entidad"] for e in equipos if e.get("entidad")]))
            )

            if r_rol == "Padre / Madre / Familiar":
                r_jugador = st.text_input(
                    "Nombre y apellidos del jugador/a *",
                    placeholder="Ej: Marc García",
                    key="reg_jug",
                )
                detalle_final = f"Familiar de: {r_jugador.strip()}"
            else:
                etiqueta_rol_corto = (
                    "Jugador/a" if r_rol == "Jugador / Jugadora" else "Entrenador"
                )
                club_sel = st.selectbox(
                    "1. Selecciona el Club *",
                    clubs_unicos,
                    key="reg_club",
                )
                eqs_club = [e for e in equipos if e.get("entidad") == club_sel]
                cats_club = ordenar_categorias(
                    [e.get("categoria", "") for e in eqs_club if e.get("categoria")]
                )
                cat_sel = st.selectbox(
                    "2. Selecciona la Categoría *",
                    cats_club,
                    key="reg_cat",
                )
                eqs_filtrados = [
                    e
                    for e in eqs_club
                    if _normalizar_cat(e.get("categoria", "")) == cat_sel
                ]
                eq_sel = st.selectbox(
                    "3. Selecciona el Equipo *",
                    eqs_filtrados,
                    format_func=lambda e: f"{e['nombre']} ({e['division']})",
                    key="reg_eq",
                )
                detalle_final = (
                    f"{etiqueta_rol_corto} · {club_sel} · {cat_sel} · "
                    f"{eq_sel['nombre']} ({eq_sel['division']})"
                )

            if st.button("Crear Cuenta", type="primary", use_container_width=True):
                if not r_nombre.strip() or not r_user.strip() or not r_pass1.strip():
                    st.warning("Por favor, rellena todos los campos obligatorios (*).")
                elif r_pass1 != r_pass2:
                    st.error("Las contraseñas no coinciden. Revísalas.")
                elif len(r_pass1.strip()) < 4:
                    st.warning("La contraseña debe tener al menos 4 caracteres.")
                elif r_rol == "Padre / Madre / Familiar" and not r_jugador.strip():
                    st.warning("Indica el nombre del jugador/a del que eres familiar.")
                elif r_user.strip().lower() == ADMIN_EMAIL.lower():
                    st.error("Ese correo está reservado para el administrador.")
                else:
                    existe = conn.execute(
                        "SELECT id FROM usuarios_club WHERE LOWER(usuario) = LOWER(?)",
                        (r_user.strip(),),
                    ).fetchone()
                    if existe:
                        st.error(
                            "Ese correo electrónico o teléfono móvil ya está registrado. Ve a Iniciar Sesión."
                        )
                    else:
                        ahora_reg = ahora_club().strftime("%Y-%m-%d %H:%M")
                        conn.execute(
                            "INSERT INTO usuarios_club (nombre_apellidos, usuario, password_hash, rol, detalle_vinculo, fecha_registro) VALUES (?, ?, ?, ?, ?, ?)",
                            (
                                r_nombre.strip(),
                                r_user.strip(),
                                hash_pass(r_pass1),
                                r_rol,
                                detalle_final,
                                ahora_reg,
                            ),
                        )
                        conn.commit()
                        nuevo_u = conn.execute(
                            "SELECT * FROM usuarios_club WHERE LOWER(usuario) = LOWER(?)",
                            (r_user.strip(),),
                        ).fetchone()
                        st.session_state["usuario_activo"] = nuevo_u
                        st.rerun()

        with tab_login:
            u_log = st.text_input(
                "Usuario (Correo electrónico o teléfono móvil)", key="log_user"
            )
            p_log = st.text_input("Contraseña", type="password", key="log_pass")
            if st.button("Entrar", type="primary", use_container_width=True):
                if not u_log.strip() or not p_log.strip():
                    st.warning("Introduce tu usuario y contraseña.")
                else:
                    row_u = conn.execute(
                        "SELECT * FROM usuarios_club WHERE LOWER(usuario) = LOWER(?) AND password_hash = ?",
                        (u_log.strip(), hash_pass(p_log)),
                    ).fetchone()
                    if row_u:
                        st.session_state["usuario_activo"] = row_u
                        st.rerun()
                    else:
                        st.error("Usuario o contraseña incorrectos.")


def actualizar_dia_hora_partido(
    partido_id, nueva_fecha, nueva_hora, nuevo_campo=None, nueva_condicion=None
):
    c = get_conn()
    p = c.execute("SELECT * FROM partidos WHERE id = ?", (partido_id,)).fetchone()
    if p:
        fecha_limpia = (nueva_fecha or "").strip()
        hora_limpia = (nueva_hora or "").strip()
        campo_limpio = (
            nuevo_campo.strip()
            if nuevo_campo is not None
            else (p.get("campo") or "")
        )
        cond_limpia = (
            nueva_condicion.strip()
            if nueva_condicion is not None
            else (p.get("condicion") or "Local")
        )
        c.execute(
            "UPDATE partidos SET fecha = ?, hora = ?, campo = ?, condicion = ? WHERE id = ?",
            (fecha_limpia, hora_limpia, campo_limpio, cond_limpia, partido_id),
        )
        c.commit()
    c.close()


def invertir_orden_partido(partido_id):
    c = get_conn()
    p = c.execute("SELECT * FROM partidos WHERE id = ?", (partido_id,)).fetchone()
    if p and p.get("condicion") in ("Local", "Visitante"):
        nueva_cond = "Visitante" if p["condicion"] == "Local" else "Local"
        c.execute(
            "UPDATE partidos SET condicion = ? WHERE id = ?",
            (nueva_cond, partido_id),
        )
        c.commit()
    c.close()


def sincronizar_goles_partido(partido_id):
    c = get_conn()
    p = c.execute("SELECT * FROM partidos WHERE id = ?", (partido_id,)).fetchone()
    if p:
        total_nuestros = c.execute(
            "SELECT COALESCE(SUM(cantidad), 0) AS t FROM goles_partido WHERE partido_id = ?",
            (partido_id,),
        ).fetchone()["t"]
        nuevo_estado = "Cerrado" if p.get("cerrado") else "Jugado"
        if p["condicion"] == "Local":
            c.execute(
                "UPDATE partidos SET goles_local = ?, estado = ? WHERE id = ?",
                (total_nuestros, nuevo_estado, partido_id),
            )
        elif p["condicion"] == "Visitante":
            c.execute(
                "UPDATE partidos SET goles_visitante = ?, estado = ? WHERE id = ?",
                (total_nuestros, nuevo_estado, partido_id),
            )
        c.commit()
    c.close()


def cambiar_gol_jugador_partido(partido_id, jugador_id, delta):
    c = get_conn()
    row = c.execute(
        "SELECT id, cantidad FROM goles_partido WHERE partido_id = ? AND jugador_id = ?",
        (partido_id, jugador_id),
    ).fetchone()
    actual = row["cantidad"] if row else 0
    nuevo = max(0, actual + delta)
    diff = nuevo - actual
    if diff != 0:
        if row and nuevo == 0:
            c.execute("DELETE FROM goles_partido WHERE id = ?", (row["id"],))
        elif row:
            c.execute(
                "UPDATE goles_partido SET cantidad = ? WHERE id = ?", (nuevo, row["id"])
            )
        elif nuevo > 0:
            c.execute(
                "INSERT INTO goles_partido (partido_id, jugador_id, cantidad) VALUES (?, ?, ?)",
                (partido_id, jugador_id, nuevo),
            )
        c.execute(
            "UPDATE jugadores SET goles_temporada = GREATEST(0, COALESCE(goles_temporada, 0) + ?) WHERE id = ?"
            if USE_PG
            else "UPDATE jugadores SET goles_temporada = MAX(0, COALESCE(goles_temporada, 0) + ?) WHERE id = ?",
            (diff, jugador_id),
        )
        c.commit()
    c.close()
    sincronizar_goles_partido(partido_id)


def cambiar_gol_rival(partido_id, delta):
    c = get_conn()
    p = c.execute("SELECT * FROM partidos WHERE id = ?", (partido_id,)).fetchone()
    if p:
        if p["condicion"] == "Local":
            gl = p["goles_local"] if p["goles_local"] is not None else 0
            gv = max(
                0,
                (p["goles_visitante"] if p["goles_visitante"] is not None else 0)
                + delta,
            )
        else:
            gl = max(
                0, (p["goles_local"] if p["goles_local"] is not None else 0) + delta
            )
            gv = p["goles_visitante"] if p["goles_visitante"] is not None else 0
        nuevo_estado = "Cerrado" if p.get("cerrado") else "Jugado"
        c.execute(
            "UPDATE partidos SET goles_local = ?, goles_visitante = ?, estado = ? WHERE id = ?",
            (gl, gv, nuevo_estado, partido_id),
        )
        c.commit()
    c.close()


def toggle_cierre_partido(partido_id, nuevo_estado_cerrado):
    c = get_conn()
    p = c.execute("SELECT * FROM partidos WHERE id = ?", (partido_id,)).fetchone()
    if p:
        tiene_res = (p["goles_local"] is not None) or (p["goles_visitante"] is not None)
        nuevo_est = (
            "Cerrado"
            if nuevo_estado_cerrado
            else ("Jugado" if tiene_res else "Pendiente")
        )
        c.execute(
            "UPDATE partidos SET cerrado = ?, estado = ? WHERE id = ?",
            (nuevo_estado_cerrado, nuevo_est, partido_id),
        )
        c.commit()
    c.close()


def registrar_cambio_en_tiempo_real(
    partido_id,
    usuario_id,
    autor_nombre,
    autor_rol,
    gl_prop,
    gv_prop,
    goleador_id,
    goleador_nombre,
    goles_nuestros_prop,
    nota,
):
    c = get_conn()
    p = c.execute("SELECT * FROM partidos WHERE id = ?", (partido_id,)).fetchone()
    if not p or p.get("cerrado"):
        c.close()
        return

    c.execute(
        "INSERT INTO propuestas_partido ("
        "partido_id, usuario_id, autor_nombre, autor_rol, "
        "goles_local_prop, goles_visitante_prop, goleador_id, goleador_nombre, "
        "goles_nuestros_prop, nota, estado, fecha_envio"
        ") VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'Pendiente', ?)",
        (
            partido_id,
            usuario_id,
            autor_nombre,
            autor_rol,
            int(gl_prop),
            int(gv_prop),
            goleador_id,
            goleador_nombre,
            int(goles_nuestros_prop) if goleador_id else 0,
            nota.strip() if nota else "",
            ahora_club().strftime("%Y-%m-%d %H:%M"),
        ),
    )

    if goleador_id and goles_nuestros_prop and int(goles_nuestros_prop) > 0:
        cant_sumar = int(goles_nuestros_prop)
        row_gp = c.execute(
            "SELECT id, cantidad FROM goles_partido WHERE partido_id = ? AND jugador_id = ?",
            (partido_id, goleador_id),
        ).fetchone()
        if row_gp:
            c.execute(
                "UPDATE goles_partido SET cantidad = cantidad + ? WHERE id = ?",
                (cant_sumar, row_gp["id"]),
            )
        else:
            c.execute(
                "INSERT INTO goles_partido (partido_id, jugador_id, cantidad) VALUES (?, ?, ?)",
                (partido_id, goleador_id, cant_sumar),
            )
        c.execute(
            "UPDATE jugadores SET goles_temporada = COALESCE(goles_temporada, 0) + ? WHERE id = ?",
            (cant_sumar, goleador_id),
        )

    c.execute(
        "UPDATE partidos SET goles_local = ?, goles_visitante = ?, estado = 'Jugado' WHERE id = ?",
        (int(gl_prop), int(gv_prop), partido_id),
    )
    c.commit()
    c.close()


def confirmar_y_cerrar_partido(
    partido_id, gl_final=None, gv_final=None, goleador_id=None, goles_nuestros_final=0
):
    c = get_conn()
    p = c.execute("SELECT * FROM partidos WHERE id = ?", (partido_id,)).fetchone()
    if not p:
        c.close()
        return

    if goleador_id and goles_nuestros_final and int(goles_nuestros_final) > 0:
        cant_sumar = int(goles_nuestros_final)
        row_gp = c.execute(
            "SELECT id, cantidad FROM goles_partido WHERE partido_id = ? AND jugador_id = ?",
            (partido_id, goleador_id),
        ).fetchone()
        if row_gp:
            c.execute(
                "UPDATE goles_partido SET cantidad = cantidad + ? WHERE id = ?",
                (cant_sumar, row_gp["id"]),
            )
        else:
            c.execute(
                "INSERT INTO goles_partido (partido_id, jugador_id, cantidad) VALUES (?, ?, ?)",
                (partido_id, goleador_id, cant_sumar),
            )
        c.execute(
            "UPDATE jugadores SET goles_temporada = COALESCE(goles_temporada, 0) + ? WHERE id = ?",
            (cant_sumar, goleador_id),
        )

    gl_def = (
        int(gl_final)
        if gl_final is not None
        else (int(p["goles_local"]) if p["goles_local"] is not None else 0)
    )
    gv_def = (
        int(gv_final)
        if gv_final is not None
        else (int(p["goles_visitante"]) if p["goles_visitante"] is not None else 0)
    )

    c.execute(
        "UPDATE partidos SET goles_local = ?, goles_visitante = ?, estado = 'Cerrado', cerrado = 1 WHERE id = ?",
        (gl_def, gv_def, partido_id),
    )
    c.execute(
        "UPDATE propuestas_partido SET estado = 'Verificada', fecha_revision = ? WHERE partido_id = ? AND estado = 'Pendiente'",
        (ahora_club().strftime("%Y-%m-%d %H:%M"), partido_id),
    )
    c.commit()
    c.close()


def aprobar_propuesta(prop_id, gl_final, gv_final, goleador_id, goles_nuestros_final):
    c = get_conn()
    prop = c.execute(
        "SELECT * FROM propuestas_partido WHERE id = ?", (prop_id,)
    ).fetchone()
    if not prop:
        c.close()
        return

    partido_id = prop["partido_id"]
    p = c.execute("SELECT * FROM partidos WHERE id = ?", (partido_id,)).fetchone()
    if p:
        if goleador_id and goles_nuestros_final and goles_nuestros_final > 0:
            row_gp = c.execute(
                "SELECT id, cantidad FROM goles_partido WHERE partido_id = ? AND jugador_id = ?",
                (partido_id, goleador_id),
            ).fetchone()
            actual_gp = row_gp["cantidad"] if row_gp else 0
            nuevo_gp = actual_gp + int(goles_nuestros_final)
            if row_gp:
                c.execute(
                    "UPDATE goles_partido SET cantidad = ? WHERE id = ?",
                    (nuevo_gp, row_gp["id"]),
                )
            else:
                c.execute(
                    "INSERT INTO goles_partido (partido_id, jugador_id, cantidad) VALUES (?, ?, ?)",
                    (partido_id, goleador_id, int(goles_nuestros_final)),
                )
            c.execute(
                "UPDATE jugadores SET goles_temporada = COALESCE(goles_temporada, 0) + ? WHERE id = ?",
                (int(goles_nuestros_final), goleador_id),
            )

        if gl_final is not None and gv_final is not None:
            nuevo_est = "Cerrado" if p.get("cerrado") else "Jugado"
            c.execute(
                "UPDATE partidos SET goles_local = ?, goles_visitante = ?, estado = ? WHERE id = ?",
                (int(gl_final), int(gv_final), nuevo_est, partido_id),
            )

    c.execute(
        "UPDATE propuestas_partido SET estado = 'Verificada', fecha_revision = ? WHERE id = ?",
        (ahora_club().strftime("%Y-%m-%d %H:%M"), prop_id),
    )
    c.commit()
    c.close()


def rechazar_propuesta(prop_id):
    c = get_conn()
    c.execute(
        "UPDATE propuestas_partido SET estado = 'Rechazada', fecha_revision = ? WHERE id = ?",
        (ahora_club().strftime("%Y-%m-%d %H:%M"), prop_id),
    )
    c.commit()
    c.close()


def render_tarjeta_partido(conn, p, nombre_equipo_corto, jugadores, prefijo_key):
    if p["condicion"] == "Descansa":
        st.info(
            f"**{nombre_equipo_corto}** · {p['jornada']} ({p['fecha']}) — Jornada de descanso"
        )
        return
    gl = p["goles_local"] if p["goles_local"] is not None else 0
    gv = p["goles_visitante"] if p["goles_visitante"] is not None else 0
    tiene_resultado = (p["goles_local"] is not None) or (
        p["goles_visitante"] is not None
    )
    esta_cerrado = bool(p.get("cerrado", 0))

    pendientes_prop = conn.execute(
        "SELECT COUNT(*) AS n FROM propuestas_partido WHERE partido_id = ? AND estado = 'Pendiente'",
        (p["id"],),
    ).fetchone()["n"]

    if p["condicion"] == "Local":
        local_html = f'<span class="team-ours">🔴⚫ {nombre_equipo_corto}</span>'
        visit_html = f'<span class="team-rival">{p["rival"]}</span>'
    else:
        local_html = f'<span class="team-rival">{p["rival"]}</span>'
        visit_html = f'<span class="team-ours">🔴⚫ {nombre_equipo_corto}</span>'
    score_html = (
        f'<div class="score-pill">{gl} - {gv}</div>'
        if tiene_resultado
        else '<div class="score-vs">VS</div>'
    )
    hora_txt = f" · ⏰ {p['hora']}" if p["hora"] else ""
    if esta_cerrado:
        badge = '<span class="badge-closed">🔒 CERRADO · OFICIAL</span>'
    elif tiene_resultado:
        badge = '<span class="badge-prov">⚡ PROVISIONAL EN VIVO</span>'
    else:
        badge = ""
    if pendientes_prop > 0 and not esta_cerrado:
        badge += f' <span class="badge-div">📩 {pendientes_prop} actualización/es</span>'
    div_badge = (
        f'<span class="badge-div">{p["division"]}</span>'
        if "division" in p and p["division"]
        else ""
    )

    goles_este = conn.execute(
        "SELECT gp.jugador_id, gp.cantidad, j.nombre FROM goles_partido gp JOIN jugadores j ON j.id = gp.jugador_id WHERE gp.partido_id = ? AND gp.cantidad > 0 ORDER BY j.nombre",
        (p["id"],),
    ).fetchall()
    goles_html = ""
    if goles_este:
        lista_aut = [
            f"⚽ {g['nombre']} ({g['cantidad']})"
            if g["cantidad"] > 1
            else f"⚽ {g['nombre']}"
            for g in goles_este
        ]
        etiqueta_goles = (
            "Confirmados" if esta_cerrado else "En vivo"
        )
        goles_html = (
            f'<div class="match-scorers-inline"><b>{etiqueta_goles}:</b> '
            + ", ".join(lista_aut)
            + "</div>"
        )

    st.markdown(
        f'<div class="match-card"><div class="match-meta">{div_badge} <span>{p["jornada"]} · 📅 {p["fecha"]}{hora_txt} · 📍 {p["campo"]}</span> {badge}</div><div class="scoreboard"><div class="team-box-left">{local_html}</div>{score_html}<div class="team-box-right">{visit_html}</div></div>{goles_html}</div>',
        unsafe_allow_html=True,
    )

    clave_panel = f"{prefijo_key}_{p['id']}"
    esta_abierto = st.session_state.get("partido_abierto_key") == clave_panel

    puede_editar = es_admin or (not esta_cerrado)
    if puede_editar:
        b_col1, b_col2 = st.columns([1.4, 2.6])
        with b_col1:
            etiqueta_btn = (
                "✖️ Cerrar panel"
                if esta_abierto
                else "⚽ Actualizar goles"
            )
            if st.button(
                etiqueta_btn,
                key=f"btn_toggle_{clave_panel}",
                use_container_width=True,
            ):
                st.session_state["partido_abierto_key"] = (
                    None if esta_abierto else clave_panel
                )
                st.rerun()
        with b_col2:
            if esta_cerrado and not es_admin:
                st.caption(
                    "🔒 Partido cerrado y confirmado por el administrador."
                )
    else:
        st.caption(
            "🔒 Partido cerrado y confirmado por el administrador. Ya no admite cambios."
        )
        return

    if not esta_abierto:
        return

    st.markdown('<div class="inline-panel-box">', unsafe_allow_html=True)

    if not es_admin:
        autor_id = usr["id"] if usr else None
        autor_nom = usr["nombre_apellidos"] if usr else "Invitado / Público"
        autor_rol = usr["rol"] if usr else "Público"

        st.caption(
            "Los cambios se muestran al momento en tiempo real hasta que el administrador revise el acta y cierre el partido."
        )
        with st.form(f"form_prop_{clave_panel}"):
            c1, c2 = st.columns(2)
            with c1:
                gl_p = st.number_input(
                    "Goles Local",
                    min_value=0,
                    max_value=99,
                    value=int(gl),
                )
            with c2:
                gv_p = st.number_input(
                    "Goles Visitante",
                    min_value=0,
                    max_value=99,
                    value=int(gv),
                )
            c3, c4 = st.columns([1.6, 0.8])
            with c3:
                opciones_jug = [
                    {"id": None, "nombre": "(Sin goleador / solo marcador)"}
                ] + list(jugadores)
                jug_p = st.selectbox(
                    "Goleador Penya Arrabal",
                    opciones_jug,
                    format_func=lambda j: j["nombre"],
                )
            with c4:
                goles_n_p = st.number_input(
                    "Goles a sumar del jugador", min_value=0, max_value=20, value=1
                )
            nota_p = st.text_input(
                "Observación opcional (ej: minuto, incidencia o aclaración)",
                placeholder="Opcional",
            )
            if st.form_submit_button(
                "⚽ Guardar goles y marcador",
                type="primary",
                use_container_width=True,
            ):
                registrar_cambio_en_tiempo_real(
                    partido_id=p["id"],
                    usuario_id=autor_id,
                    autor_nombre=autor_nom,
                    autor_rol=autor_rol,
                    gl_prop=int(gl_p),
                    gv_prop=int(gv_p),
                    goleador_id=jug_p["id"],
                    goleador_nombre=jug_p["nombre"] if jug_p["id"] else None,
                    goles_nuestros_prop=int(goles_n_p) if jug_p["id"] else 0,
                    nota=nota_p,
                )
                st.session_state["partido_abierto_key"] = None
                st.rerun()
    else:
        c1, c2 = st.columns([1.4, 1])
        with c1:
            st.markdown("⚽ Gol Penya Arrabal (elige jugador):")
            if jugadores:
                jug_sel = st.selectbox(
                    "Jugador",
                    jugadores,
                    format_func=lambda j: j["nombre"],
                    key=f"{prefijo_key}sel{p['id']}",
                    label_visibility="collapsed",
                )
                b1, b2 = st.columns(2)
                with b1:
                    if st.button(
                        "➕ Añadir Gol",
                        key=f"{prefijo_key}addn{p['id']}",
                        use_container_width=True,
                        type="primary",
                    ):
                        cambiar_gol_jugador_partido(p["id"], jug_sel["id"], 1)
                        st.rerun()
                with b2:
                    if st.button(
                        "➖ Quitar Gol",
                        key=f"{prefijo_key}subn{p['id']}",
                        use_container_width=True,
                    ):
                        cambiar_gol_jugador_partido(p["id"], jug_sel["id"], -1)
                        st.rerun()
            else:
                st.warning("No hay jugadores cargados en este equipo.")
        with c2:
            st.markdown(f"🥅 Gol Rival ({p['rival']}):")
            r1, r2 = st.columns(2)
            with r1:
                if st.button(
                    "➕ Gol Rival",
                    key=f"{prefijo_key}addr{p['id']}",
                    use_container_width=True,
                ):
                    cambiar_gol_rival(p["id"], 1)
                    st.rerun()
            with r2:
                if st.button(
                    "➖ Quitar Rival",
                    key=f"{prefijo_key}subr{p['id']}",
                    use_container_width=True,
                ):
                    cambiar_gol_rival(p["id"], -1)
                    st.rerun()

        st.divider()
        st.markdown("🗓️ Cambio de día, hora, campo u orden del partido:")
        cond_actual = (
            p.get("condicion")
            if p.get("condicion") in ("Local", "Visitante", "Descansa")
            else "Local"
        )
        with st.form(f"form_dh_{clave_panel}"):
            dh1, dh2, dh3, dh4 = st.columns([1.2, 0.9, 1.3, 1.0])
            with dh1:
                f_rapida = st.text_input(
                    "Día (AAAA-MM-DD)",
                    value=p.get("fecha") or "",
                )
            with dh2:
                h_rapida = st.text_input(
                    "Hora (HH:MM)",
                    value=p.get("hora") or "",
                )
            with dh3:
                c_rapido = st.text_input(
                    "Campo",
                    value=p.get("campo") or "",
                )
            with dh4:
                cond_rapida = st.selectbox(
                    "Orden",
                    ["Local", "Visitante", "Descansa"],
                    index=["Local", "Visitante", "Descansa"].index(cond_actual),
                )
            if st.form_submit_button(
                "🕒 Guardar día, hora y orden",
                use_container_width=True,
            ):
                actualizar_dia_hora_partido(
                    p["id"], f_rapida, h_rapida, c_rapido, cond_rapida
                )
                st.rerun()

        if cond_actual in ("Local", "Visitante"):
            if st.button(
                "🔄 Invertir orden (Local ↔ Visitante)",
                key=f"{prefijo_key}inv_ord{p['id']}",
                use_container_width=True,
            ):
                invertir_orden_partido(p["id"])
                st.rerun()

        st.divider()
        ca1, ca2 = st.columns(2)
        with ca1:
            if not esta_cerrado:
                if st.button(
                    "✅ Confirmar resultado y CERRAR partido",
                    key=f"{prefijo_key}confirm_lock{p['id']}",
                    use_container_width=True,
                    type="primary",
                ):
                    confirmar_y_cerrar_partido(p["id"], gl, gv)
                    st.session_state["partido_abierto_key"] = None
                    st.rerun()
            else:
                if st.button(
                    "🔓 Reabrir partido (permitir cambios)",
                    key=f"{prefijo_key}unlock{p['id']}",
                    use_container_width=True,
                ):
                    toggle_cierre_partido(p["id"], 0)
                    st.rerun()
        with ca2:
            if st.button(
                "🧹 Resetear marcador a pendiente",
                key=f"{prefijo_key}rst{p['id']}",
                use_container_width=True,
            ):
                c = get_conn()
                c.execute(
                    "UPDATE partidos SET goles_local = NULL, goles_visitante = NULL, estado = 'Pendiente', cerrado = 0 WHERE id = ?",
                    (p["id"],),
                )
                c.commit()
                c.close()
                st.rerun()

    st.markdown("</div>", unsafe_allow_html=True)


entidades = sorted(list(dict.fromkeys([e["entidad"] for e in equipos])))
jugadores_por_eq = {}
for j in conn.execute("SELECT * FROM jugadores ORDER BY nombre").fetchall():
    jugadores_por_eq.setdefault(j["equipo_id"], []).append(j)

nombres_tabs = [
    "⚡ Partidos de esta Semana",
    "🏟️ Por Equipo (Temporada)",
    "🏆 Goleadores (Pichichi)",
]
if es_admin:
    nombres_tabs.append("👑 Panel Administrador")
tabs_obj = st.tabs(nombres_tabs)
tab_semana, tab_equipo, tab_goleadores = tabs_obj[0], tabs_obj[1], tabs_obj[2]

with tab_semana:
    ahora = ahora_club()
    lunes_actual = (ahora - timedelta(days=ahora.weekday())).replace(
        hour=0, minute=0, second=0, microsecond=0
    )
    c_sem1, c_sem2, c_sem3 = st.columns([1.2, 1.2, 1])
    with c_sem1:
        desplazamiento = st.selectbox(
            "Semana:",
            [0, -1, 1, 2],
            index=0,
            format_func=lambda d: "Esta semana (en curso)"
            if d == 0
            else (
                "Semana pasada"
                if d == -1
                else ("Próxima semana" if d == 1 else "Dentro de 2 semanas")
            ),
        )
        lunes_ini = lunes_actual + timedelta(weeks=desplazamiento)
        lunes_fin = lunes_ini + timedelta(days=7)
        ini_str = lunes_ini.strftime("%Y-%m-%d")
        fin_str = lunes_fin.strftime("%Y-%m-%d")
        domingo_str = (lunes_fin - timedelta(days=1)).strftime("%d/%m/%Y")
    with c_sem2:
        filtro_ent_sem = st.selectbox(
            "Filtrar por club:", ["Todos los clubes (28 equipos)"] + entidades
        )
    with c_sem3:
        solo_hoy = st.selectbox("Estado:", ["Todos", "Con marcador", "Pendientes"])
    st.caption(
        f"Semana activa automática (lunes a domingo): Lunes {lunes_ini.strftime('%d/%m/%Y')} ➔ Domingo {domingo_str} (cambia al llegar el lunes 00:00)."
    )
    query_sem = (
        "SELECT p.*, e.nombre AS equipo_nombre, e.entidad, e.division "
        "FROM partidos p JOIN equipos e ON e.id = p.equipo_id "
        "WHERE p.fecha >= ? AND p.fecha < ? AND p.condicion != 'Descansa' "
        "ORDER BY p.fecha ASC, CASE WHEN p.hora = '' OR p.hora IS NULL THEN '99:99' ELSE p.hora END ASC, e.id ASC"
    )
    partidos_sem = conn.execute(query_sem, (ini_str, fin_str)).fetchall()
    mostrados = 0
    dia_anterior = None
    dias_es = [
        "Lunes",
        "Martes",
        "Miércoles",
        "Jueves",
        "Viernes",
        "Sábado",
        "Domingo",
    ]
    for p in partidos_sem:
        if (
            filtro_ent_sem != "Todos los clubes (28 equipos)"
            and p["entidad"] != filtro_ent_sem
        ):
            continue
        tiene_res = (p["goles_local"] is not None) or (
            p["goles_visitante"] is not None
        )
        if solo_hoy == "Con marcador" and not tiene_res:
            continue
        if solo_hoy == "Pendientes" and tiene_res:
            continue
        if p["fecha"] != dia_anterior:
            dt_f = datetime.strptime(p["fecha"], "%Y-%m-%d")
            st.markdown(
                f'<div class="day-header">🗓️ {dias_es[dt_f.weekday()]} · {dt_f.strftime("%d/%m/%Y")}</div>',
                unsafe_allow_html=True,
            )
            dia_anterior = p["fecha"]
        render_tarjeta_partido(
            conn,
            p,
            p["equipo_nombre"],
            jugadores_por_eq.get(p["equipo_id"], []),
            "sem",
        )
        mostrados += 1
    if mostrados == 0:
        st.info(
            "No hay partidos programados en esta semana (lunes 00:00 a lunes 00:00) con los filtros actuales."
        )

with tab_equipo:
    col_f1, col_f2 = st.columns([1, 1.4])
    with col_f1:
        entidad_sel = st.selectbox("🏟️ Club / Entidad", entidades, key="eq_ent")
        equipos_entidad = [e for e in equipos if e["entidad"] == entidad_sel]
    with col_f2:
        nombres_eq = [
            e["division"]
            if e["nombre"] == entidad_sel
            else e["nombre"].replace(f"{entidad_sel} - ", "")
            for e in equipos_entidad
        ]
        idx_eq = st.selectbox(
            "👕 Equipo / Categoría",
            range(len(nombres_eq)),
            format_func=lambda i: nombres_eq[i],
            key="eq_idx",
        )
    equipo_actual = equipos_entidad[idx_eq]
    equipo_id = equipo_actual["id"]
    st.caption(f"Competición: {equipo_actual['division']}")
    partidos_eq = conn.execute(
        "SELECT p.*, e.division FROM partidos p JOIN equipos e ON e.id = p.equipo_id WHERE p.equipo_id = ? ORDER BY p.id",
        (equipo_id,),
    ).fetchall()
    for p in partidos_eq:
        render_tarjeta_partido(
            conn, p, nombres_eq[idx_eq], jugadores_por_eq.get(equipo_id, []), "eq"
        )

with tab_goleadores:
    col_g1, col_g2 = st.columns([1, 1.4])
    with col_g1:
        ent_g = st.selectbox("🏟️ Club / Entidad", entidades, key="gol_ent")
        eqs_g = [e for e in equipos if e["entidad"] == ent_g]
    with col_g2:
        nom_g = [
            e["division"]
            if e["nombre"] == ent_g
            else e["nombre"].replace(f"{ent_g} - ", "")
            for e in eqs_g
        ]
        idx_g = st.selectbox(
            "👕 Equipo / Categoría",
            range(len(nom_g)),
            format_func=lambda i: nom_g[i],
            key="gol_idx",
        )
    eq_g_actual = eqs_g[idx_g]
    eq_g_id = eq_g_actual["id"]
    st.subheader(f"🏆 Tabla de Goleadores · {nom_g[idx_g]}")
    if es_admin:
        with st.expander("➕ Añadir un jugador nuevo a esta plantilla (Solo Admin)"):
            nuevo_jug = st.text_input(
                "Nombre y apellidos del jugador", key="nuevo_jugador_input"
            )
            if (
                st.button("Guardar jugador en la plantilla", type="primary")
                and nuevo_jug.strip()
            ):
                c = get_conn()
                c.execute(
                    "INSERT INTO jugadores (equipo_id, nombre, goles_temporada) VALUES (?, ?, 0)",
                    (eq_g_id, nuevo_jug.strip()),
                )
                c.commit()
                c.close()
                st.rerun()
    jugadores_rank = conn.execute(
        "SELECT * FROM jugadores WHERE equipo_id = ? ORDER BY goles_temporada DESC, nombre ASC",
        (eq_g_id,),
    ).fetchall()
    for idx_j, j in enumerate(jugadores_rank):
        goles = j["goles_temporada"] or 0
        medalla = (
            "🥇"
            if (idx_j == 0 and goles > 0)
            else (
                "🥈"
                if (idx_j == 1 and goles > 0)
                else ("🥉" if (idx_j == 2 and goles > 0) else "⚽")
            )
        )
        if es_admin:
            col_n, col_g, col_plus, col_minus = st.columns([3, 1, 0.7, 0.7])
            with col_n:
                st.markdown(f"{medalla} {j['nombre']}")
            with col_g:
                st.markdown(f"{goles} goles")
            with col_plus:
                if st.button("➕", key=f"rank_plus_{j['id']}", help="Sumar 1 gol"):
                    c = get_conn()
                    c.execute(
                        "UPDATE jugadores SET goles_temporada = COALESCE(goles_temporada, 0) + 1 WHERE id = ?",
                        (j["id"],),
                    )
                    c.commit()
                    c.close()
                    st.rerun()
            with col_minus:
                if st.button("➖", key=f"rank_minus_{j['id']}", help="Restar 1 gol"):
                    c = get_conn()
                    c.execute(
                        "UPDATE jugadores SET goles_temporada = GREATEST(0, COALESCE(goles_temporada, 0) - 1) WHERE id = ?"
                        if USE_PG
                        else "UPDATE jugadores SET goles_temporada = MAX(0, COALESCE(goles_temporada, 0) - 1) WHERE id = ?",
                        (j["id"],),
                    )
                    c.commit()
                    c.close()
                    st.rerun()
        else:
            col_n, col_g = st.columns([3.5, 1])
            with col_n:
                st.markdown(f"{medalla} {j['nombre']}")
            with col_g:
                st.markdown(f"{goles} goles")

if es_admin:
    with tabs_obj[3]:
        st.subheader("👑 Panel de Administración Global")
        adm_sec0, adm_sec1, adm_sec2, adm_sec3 = st.tabs(
            [
                "✅ Confirmar y Cerrar Actas",
                "🔒 Editar / Cerrar / Abrir Partidos",
                "👕 Plantillas y Jugadores",
                "👥 Usuarios Registrados",
            ]
        )

        with adm_sec0:
            st.caption(
                "Revisa los movimientos en tiempo real enviados por familias, jugadores y técnicos frente al acta oficial y confirma para cerrar el partido."
            )
            props_pend = conn.execute(
                "SELECT pr.*, p.jornada, p.fecha, p.condicion, p.rival, p.goles_local, p.goles_visitante, p.cerrado, e.nombre AS equipo_nombre "
                "FROM propuestas_partido pr "
                "JOIN partidos p ON p.id = pr.partido_id "
                "JOIN equipos e ON e.id = p.equipo_id "
                "WHERE pr.estado = 'Pendiente' "
                "ORDER BY pr.id ASC"
            ).fetchall()

            if not props_pend:
                st.info("No hay actualizaciones pendientes de confirmación final en este momento.")
            else:
                st.caption(f"Actualizaciones pendientes de cierre: {len(props_pend)}")
                for pr in props_pend:
                    with st.expander(
                        f"📩 #{pr['id']} · {pr['equipo_nombre']} vs {pr['rival']} ({pr['fecha']}) — Por {pr['autor_nombre']} ({pr['autor_rol']})"
                    ):
                        st.markdown(
                            f"**Marcador actual en vivo:** {pr['goles_local'] if pr['goles_local'] is not None else '-'} - {pr['goles_visitante'] if pr['goles_visitante'] is not None else '-'} · "
                            f"**Marcador enviado:** **{pr['goles_local_prop']} - {pr['goles_visitante_prop']}**"
                        )
                        if pr["goleador_nombre"] and pr["goles_nuestros_prop"]:
                            st.markdown(
                                f"**Goleador enviado:** {pr['goleador_nombre']} (+{pr['goles_nuestros_prop']} gol/es)"
                            )
                        if pr["nota"]:
                            st.caption(f"Nota del remitente: {pr['nota']}")
                        st.caption(f"Enviado el: {pr['fecha_envio']}")

                        with st.form(f"form_verif_{pr['id']}"):
                            vc1, vc2, vc3 = st.columns(3)
                            with vc1:
                                gl_v = st.number_input(
                                    "Goles Local (acta)",
                                    min_value=0,
                                    max_value=99,
                                    value=int(pr["goles_local_prop"] or 0),
                                )
                            with vc2:
                                gv_v = st.number_input(
                                    "Goles Visitante (acta)",
                                    min_value=0,
                                    max_value=99,
                                    value=int(pr["goles_visitante_prop"] or 0),
                                )
                            with vc3:
                                gn_v = st.number_input(
                                    "Goles extra a sumar al goleador",
                                    min_value=0,
                                    max_value=20,
                                    value=0,
                                )
                            vb1, vb2 = st.columns(2)
                            with vb1:
                                aprobar_btn = st.form_submit_button(
                                    "✅ Confirmar acta y CERRAR partido",
                                    type="primary",
                                    use_container_width=True,
                                )
                            with vb2:
                                rechazar_btn = st.form_submit_button(
                                    "✔️ Marcar revisado (dejar abierto)",
                                    use_container_width=True,
                                )
                            if aprobar_btn:
                                confirmar_y_cerrar_partido(
                                    pr["partido_id"],
                                    gl_v,
                                    gv_v,
                                    pr["goleador_id"],
                                    gn_v,
                                )
                                st.success("Partido confirmado y cerrado.")
                                st.rerun()
                            if rechazar_btn:
                                rechazar_propuesta(pr["id"])
                                st.info("Aviso marcado como revisado; el partido sigue abierto.")
                                st.rerun()

        with adm_sec1:
            st.caption(
                "Modifica cualquier parámetro de un partido, ciérralo tras revisar acta o vuélvelo a abrir si hay cambios posteriores."
            )
            eq_adm = st.selectbox(
                "Selecciona Equipo:",
                equipos,
                format_func=lambda e: f"{e['nombre']} · {e['division']}",
                key="adm_eq_sel",
            )
            parts_adm = conn.execute(
                "SELECT * FROM partidos WHERE equipo_id = ? ORDER BY id", (eq_adm["id"],)
            ).fetchall()
            if parts_adm:
                p_adm = st.selectbox(
                    "Selecciona Partido:",
                    parts_adm,
                    format_func=lambda p: f"{p['jornada']} ({p['fecha']}) · {p['condicion']} vs {p['rival']} {'[🔒 CERRADO]' if p.get('cerrado') else '[🟢 ABIERTO]'}",
                    key="adm_p_sel",
                )
                with st.form("form_edit_partido_admin"):
                    ca_1, ca_2, ca_3 = st.columns(3)
                    with ca_1:
                        ed_jornada = st.text_input(
                            "Jornada", value=p_adm["jornada"] or ""
                        )
                        ed_fecha = st.text_input(
                            "Fecha (AAAA-MM-DD)", value=p_adm["fecha"] or ""
                        )
                    with ca_2:
                        ed_hora = st.text_input("Hora (HH:MM)", value=p_adm["hora"] or "")
                        cond_opts = ["Local", "Visitante", "Descansa"]
                        ed_cond = st.selectbox(
                            "Condición",
                            cond_opts,
                            index=cond_opts.index(p_adm["condicion"])
                            if p_adm["condicion"] in cond_opts
                            else 0,
                        )
                    with ca_3:
                        ed_rival = st.text_input("Rival", value=p_adm["rival"] or "")
                        ed_campo = st.text_input("Campo", value=p_adm["campo"] or "")
                    cb_1, cb_2, cb_3 = st.columns(3)
                    with cb_1:
                        ed_gl = st.number_input(
                            "Goles Local (-1 = Sin jugar)",
                            min_value=-1,
                            max_value=99,
                            value=int(p_adm["goles_local"])
                            if p_adm["goles_local"] is not None
                            else -1,
                        )
                    with cb_2:
                        ed_gv = st.number_input(
                            "Goles Visitante (-1 = Sin jugar)",
                            min_value=-1,
                            max_value=99,
                            value=int(p_adm["goles_visitante"])
                            if p_adm["goles_visitante"] is not None
                            else -1,
                        )
                    with cb_3:
                        ed_cerrado = st.selectbox(
                            "Estado de bloqueo",
                            [0, 1],
                            index=1 if p_adm.get("cerrado") else 0,
                            format_func=lambda x: "🔒 Cerrado (confirmado / bloqueado)"
                            if x == 1
                            else "🟢 Abierto (en vivo)",
                        )
                    if st.form_submit_button(
                        "💾 Guardar todos los cambios del partido",
                        type="primary",
                        use_container_width=True,
                    ):
                        val_gl = None if ed_gl < 0 else int(ed_gl)
                        val_gv = None if ed_gv < 0 else int(ed_gv)
                        val_est = (
                            "Cerrado"
                            if ed_cerrado
                            else (
                                "Jugado"
                                if (val_gl is not None and val_gv is not None)
                                else "Pendiente"
                            )
                        )
                        conn.execute(
                            "UPDATE partidos SET jornada=?, fecha=?, hora=?, condicion=?, rival=?, campo=?, goles_local=?, goles_visitante=?, estado=?, cerrado=? WHERE id=?",
                            (
                                ed_jornada.strip(),
                                ed_fecha.strip(),
                                ed_hora.strip(),
                                ed_cond,
                                ed_rival.strip(),
                                ed_campo.strip(),
                                val_gl,
                                val_gv,
                                val_est,
                                ed_cerrado,
                                p_adm["id"],
                            ),
                        )
                        conn.commit()
                        st.success("Partido actualizado correctamente.")
                        st.rerun()

                st.markdown("Cierre / Apertura masiva por fecha:")
                f_masiva = st.text_input(
                    "Fecha exacta (AAAA-MM-DD) para cerrar o abrir todos sus partidos:",
                    value=p_adm["fecha"] or "",
                    key="adm_f_mas",
                )
                cm1, cm2 = st.columns(2)
                with cm1:
                    if st.button(
                        "🔒 Cerrar TODOS los partidos de esta fecha",
                        use_container_width=True,
                    ):
                        conn.execute(
                            "UPDATE partidos SET cerrado = 1, estado = 'Cerrado' WHERE fecha = ?",
                            (f_masiva.strip(),),
                        )
                        conn.commit()
                        st.success(f"Cerrados todos los partidos del {f_masiva}.")
                        st.rerun()
                with cm2:
                    if st.button(
                        "🔓 Abrir TODOS los partidos de esta fecha",
                        use_container_width=True,
                    ):
                        conn.execute(
                            "UPDATE partidos SET cerrado = 0, estado = CASE WHEN goles_local IS NOT NULL OR goles_visitante IS NOT NULL THEN 'Jugado' ELSE 'Pendiente' END WHERE fecha = ?",
                            (f_masiva.strip(),),
                        )
                        conn.commit()
                        st.success(f"Abiertos todos los partidos del {f_masiva}.")
                        st.rerun()

        with adm_sec2:
            eq_pl = st.selectbox(
                "Equipo a gestionar:",
                equipos,
                format_func=lambda e: f"{e['nombre']} · {e['division']}",
                key="adm_pl_eq",
            )
            nuevo_j_adm = st.text_input(
                "Alta nuevo jugador en este equipo:", key="adm_new_j"
            )
            if (
                st.button("➕ Dar de alta jugador", type="primary")
                and nuevo_j_adm.strip()
            ):
                conn.execute(
                    "INSERT INTO jugadores (equipo_id, nombre, goles_temporada) VALUES (?, ?, 0)",
                    (eq_pl["id"], nuevo_j_adm.strip()),
                )
                conn.commit()
                st.rerun()
            jugs_adm = conn.execute(
                "SELECT * FROM jugadores WHERE equipo_id = ? ORDER BY nombre",
                (eq_pl["id"],),
            ).fetchall()
            for ja in jugs_adm:
                cj1, cj2, cj3 = st.columns([3, 1, 1])
                with cj1:
                    st.write(f"⚽ {ja['nombre']}")
                with cj2:
                    st.write(f"{ja['goles_temporada'] or 0} goles")
                with cj3:
                    if st.button("🗑️ Baja", key=f"del_j_{ja['id']}"):
                        conn.execute(
                            "DELETE FROM jugadores WHERE id = ?", (ja["id"],)
                        )
                        conn.commit()
                        st.rerun()

        with adm_sec3:
            lista_u = conn.execute(
                "SELECT id, nombre_apellidos, usuario, rol, detalle_vinculo, fecha_registro FROM usuarios_club ORDER BY id DESC"
            ).fetchall()
            st.caption(f"Total cuentas registradas: {len(lista_u)}")
            excel_bytes = generar_excel_usuarios_bytes()
            if excel_bytes is not None:
                st.download_button(
                    "⬇️ Descargar Excel de usuarios (usuarios_penya_arrabal.xlsx)",
                    data=excel_bytes,
                    file_name="usuarios_penya_arrabal.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                )
            else:
                st.caption("Instala openpyxl si deseas descargar el Excel desde aquí.")
            for u in lista_u:
                cu1, cu2 = st.columns([4.5, 1])
                with cu1:
                    st.markdown(
                        f"- {u['nombre_apellidos']} ({u['usuario']}) · {u['rol']} · {u['detalle_vinculo']} · Alta: {u['fecha_registro']}"
                    )
                with cu2:
                    if u["usuario"].lower() != ADMIN_EMAIL.lower():
                        if st.button("🗑️ Eliminar", key=f"del_u_{u['id']}"):
                            conn.execute(
                                "DELETE FROM usuarios_club WHERE id = ?", (u["id"],)
                            )
                            conn.commit()
                            st.rerun()

conn.close()
