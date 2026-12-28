import os, io, ssl, json, time, hashlib, urllib.request
from datetime import datetime, timezone, timedelta
import streamlit as st
import pandas as pd
import psycopg2
from psycopg2.extras import RealDictCursor
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.drawing.image import Image as XLImage
from PIL import Image as PILImg, ImageDraw, ImageFont

st.set_page_config(
    page_title="Sistema Contable - Hermanas Carmelitas",
    page_icon="📋",
    layout="wide",
    initial_sidebar_state="collapsed"
)

TZ_VE = timezone(timedelta(hours=-4))
def ahora_ve():
    return datetime.now(TZ_VE)

# ==========================================
# 1. SEGURIDAD Y CONEXIÓN A SUPABASE
# ==========================================
def encriptar_clave(clave: str) -> str:
    sal = st.secrets.get("SECRET_SALT", "Carmelitas_2026_Seguridad")
    combinada = f"{sal}:{clave.strip()}".encode("utf-8")
    return hashlib.sha256(combinada).hexdigest()

def verificar_clave(clave_ingresada: str, clave_guardada: str) -> bool:
    if len(clave_guardada) == 64:
        return encriptar_clave(clave_ingresada) == clave_guardada
    return clave_ingresada.strip() == clave_guardada.strip()

def get_conn():
    return psycopg2.connect(
        st.secrets["DATABASE_URL"],
        cursor_factory=RealDictCursor,
        connect_timeout=10
    )

# ==========================================
# 2. ESTILOS MÓVILES (RESPONSIVE UI)
# ==========================================
st.markdown("""
<style>
    .block-container {
        padding-top: 1.2rem !important;
        padding-bottom: 2rem !important;
        padding-left: 1rem !important;
        padding-right: 1rem !important;
    }
    .saldo-grid {
        display: grid;
        grid-template-columns: repeat(4, 1fr);
        gap: 10px;
        margin-bottom: 12px;
    }
    @media (max-width: 768px) {
        .saldo-grid {
            grid-template-columns: repeat(2, 1fr);
        }
    }
    .saldo-card {
        background-color: #f8f9fa;
        border-left: 4px solid #5D4037;
        border-radius: 8px;
        padding: 10px 12px;
        box-shadow: 0 1px 3px rgba(0,0,0,0.08);
    }
    .saldo-titulo {
        font-size: 0.78rem;
        color: #555;
        font-weight: 600;
        margin-bottom: 2px;
    }
    .saldo-valor {
        font-size: 1.15rem;
        font-weight: 700;
        color: #1f1f1f;
    }
    .mov-card {
        background-color: #ffffff;
        border: 1px solid #e0e0e0;
        border-radius: 8px;
        padding: 10px 12px;
        margin-bottom: 8px;
        box-shadow: 0 1px 2px rgba(0,0,0,0.04);
    }
    .stButton > button, .stDownloadButton > button {
        min-height: 44px;
        font-weight: 600;
        border-radius: 8px;
    }
</style>
""", unsafe_allow_html=True)

# ==========================================
# 3. LOGIN BLINDADO
# ==========================================
if "autenticado" not in st.session_state:
    st.session_state.autenticado = False
    st.session_state.uid = ""
if "intentos_fallidos" not in st.session_state:
    st.session_state.intentos_fallidos = 0
    st.session_state.bloqueado_hasta = 0.0

if not st.session_state.autenticado:
    st.markdown("<h3 style='text-align: center;'>📋 Sistema Contable<br>Congregación Hermanas Carmelitas</h3>", unsafe_allow_html=True)
    _, col_l, _ = st.columns([1, 1.5, 1])
    with col_l:
        ahora = time.time()
        if ahora < st.session_state.bloqueado_hasta:
            restante = int(st.session_state.bloqueado_hasta - ahora)
            st.error(f"⏳ Demasiados intentos fallidos. Espere {restante} segundos.")
            st.stop()

        with st.form("login_form"):
            uid_in = st.text_input("Usuario de Sede:", placeholder="Ej: carmelitas1")
            pin_in = st.text_input("Clave de Acceso:", type="password", placeholder="••••••••")
            if st.form_submit_button("🔐 Ingresar al Sistema", type="primary", use_container_width=True):
                if not uid_in.strip() or not pin_in.strip():
                    st.warning("Por favor ingrese su usuario y clave.")
                else:
                    try:
                        cn = get_conn()
                        cr = cn.cursor()
                        cr.execute("SELECT * FROM configuracion WHERE usuario_id = %s", (uid_in.strip().lower(),))
                        user = cr.fetchone()
                        if user and verificar_clave(pin_in, user["clave_acceso"]):
                            if len(user["clave_acceso"]) != 64:
                                cr.execute(
                                    "UPDATE configuracion SET clave_acceso = %s WHERE usuario_id = %s",
                                    (encriptar_clave(pin_in), uid_in.strip().lower())
                                )
                                cn.commit()
                            cn.close()
                            st.session_state.autenticado = True
                            st.session_state.uid = uid_in.strip().lower()
                            st.session_state.intentos_fallidos = 0
                            st.rerun()
                        else:
                            cn.close()
                            st.session_state.intentos_fallidos += 1
                            if st.session_state.intentos_fallidos >= 5:
                                st.session_state.bloqueado_hasta = time.time() + 120
                                st.error("🔒 Acceso bloqueado por 2 minutos por seguridad.")
                            else:
                                st.error(f"❌ Usuario o clave incorrecta (Intento {st.session_state.intentos_fallidos}/5).")
                    except Exception:
                        st.error("⚠️ Error de conexión con el servidor. Verifique su internet.")
    st.stop()

# ==========================================
# 4. CATÁLOGOS Y FUNCIONES AUXILIARES
# ==========================================
CATS_INGRESO = [
    "Ofrendas y Colectas", "Diezmos", "Donaciones", "Subsidios / Ayudas",
    "Actividades Pro-Fondos", "Transferencia / Cambio Recibido", "Otros Ingresos"
]
CATS_EGRESO = [
    "Alimentación y Víveres", "Salud y Medicinas", "Servicios Públicos",
    "Mantenimiento y Reparaciones", "Artículos de Limpieza", "Liturgia y Sacristía",
    "Ayuda Social / Caridad", "Aporte Casa General / Curia",
    "Transferencia / Cambio Enviado", "Otros Gastos"
]
CUENTAS = ["Caja Efectivo (Bs.)", "Banco (Bs.)", "Caja Divisas ($)"]

def formatear_moneda(valor, cuenta="Caja Efectivo (Bs.)"):
    simbolo = "$" if "$" in cuenta else "Bs."
    vf = f"{abs(float(valor)):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    signo = "-" if float(valor) < 0 else ""
    return f"{signo}{simbolo} {vf}"

def clave_orden_fecha(fecha_txt):
    try:
        p = fecha_txt.strip().split(" ")
        d, m, a = p[0].split("/")
        return f"{a}-{m.zfill(2)}-{d.zfill(2)} {p[1] if len(p)>1 else '00:00'}"
    except Exception:
        return fecha_txt

@st.cache_data(ttl=1800)
def obtener_tasa_bcv():
    ctx = ssl._create_unverified_context()
    p, b = chr(46), chr(47)
    u = "https:" + b*2 + "ve" + p + "dolarapi" + p + "com" + b + "v1" + b + "dolares" + b + "oficial"
    try:
        req = urllib.request.Request(u, headers={"User-Agent": "Mozilla/5.0"})
        with urllib.request.urlopen(req, timeout=6, context=ctx) as r:
            d = json.loads(r.read().decode())
            v = float(d.get("promedio") or d.get("venta") or 0)
            if v > 0:
                return v
    except Exception:
        pass
    return 0.0

def buscar_ruta_logo():
    for f in os.listdir("."):
        if "logo" in f.lower() and f.lower().endswith((".png", ".jpg", ".jpeg")):
            return f
    return None

def generar_recibo_imagen(mov, cfg):
    """Genera un comprobante limpio en PNG listo para compartir por WhatsApp desde el teléfono."""
    w, h = 600, 480
    img = PILImg.new("RGB", (w, h), color="#FFFFFF")
    draw = ImageDraw.Draw(img)
    
    # Encabezado marrón carmelita
    draw.rectangle([0, 0, w, 90], fill="#5D4037")
    com = cfg.get("comunidad", "Comunidad Carmelitas").upper()
    draw.text((25, 22), "CONGREGACIÓN HERMANAS CARMELITAS", fill="#FFFFFF")
    draw.text((25, 50), com[:45], fill="#F5E6D3")
    
    # Título y número de recibo
    tipo_txt = "COMPROBANTE DE INGRESO" if mov["tipo"] == "Ingreso" else "COMPROBANTE DE EGRESO"
    color_tipo = "#2E7D32" if mov["tipo"] == "Ingreso" else "#C62828"
    draw.text((25, 110), tipo_txt, fill=color_tipo)
    draw.text((430, 110), f"N° {int(mov['nro_recibo']):04d}", fill="#333333")
    draw.line([25, 140, 575, 140], fill="#CCCCCC", width=2)
    
    # Datos del movimiento
    y = 160
    campos = [
        ("Fecha:", mov["fecha"]),
        ("Cuenta:", mov["cuenta"]),
        ("Categoría:", mov["categoria"]),
        ("Referencia:", mov["referencia"] or "N/A"),
        ("Detalle:", mov["descripcion"][:52]),
        ("Monto:", formatear_moneda(mov["monto"], mov["cuenta"]))
    ]
    for etiqueta, val in campos:
        draw.text((25, y), etiqueta, fill="#666666")
        draw.text((150, y), str(val), fill="#111111")
        y += 36
        
    # Pie y firma
    draw.line([160, 405, 440, 405], fill="#333333", width=1)
    draw.text((200, 415), cfg.get("responsable", "Ecónoma de Comunidad"), fill="#333333")
    draw.text((215, 438), f"C.I.: {cfg.get('cedula', '')}", fill="#666666")
    
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue()

def generar_excel_bytes(rows, cfg):
    com = cfg.get("comunidad", "Comunidad Carmelitas")
    resp = cfg.get("responsable", "Responsable")
    ced = cfg.get("cedula", "")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Libro Diario"
    ws.merge_cells("A1:H4")
    ruta_logo = buscar_ruta_logo()
    if ruta_logo:
        p_im = PILImg.open(ruta_logo)
        w_o, h_o = p_im.size
        buf_img = io.BytesIO()
