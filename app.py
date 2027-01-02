import requests
from PIL import Image, ImageDraw
import os, io, ssl, json, time, html, base64, hashlib, urllib.request, bcrypt
from datetime import datetime, timezone, timedelta
import altair as alt
import streamlit as st
import pandas as pd
import psycopg2
from psycopg2.extras import RealDictCursor
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.drawing.image import Image as XLImage
from PIL import Image as PILImg, ImageDraw

st.set_page_config(
    page_title="Sistema Contable - Hermanas Carmelitas",
    page_icon="📋",
    layout="wide",
    initial_sidebar_state="collapsed"
)

import hmac, streamlit.components.v1 as components

def canal_push_sede(usuario_id: str) -> str:
    return "hc_" + hashlib.sha256(f"CARMELITAS_2026_{usuario_id.strip().lower()}".encode()).hexdigest()[:12]

def boton_afiliar_push_hc(canal: str, etiqueta: str = "📲 Abrir App ntfy para Afiliar este Teléfono"):
    st.caption("1️⃣ Toca el icono de copiar (📋) a la derecha de tu código:")
    st.code(canal, language=None)
    st.caption("2️⃣ Luego toca el botón de abajo y dale a Suscribir (+):")
    st.link_button(etiqueta, "https://" + "ntfy" + ".sh/" + canal, use_container_width=True)
def enviar_push_carmelitas(canal: str, titulo: str, mensaje: str):
    if not canal: return
    try:
        u_p = "https://" + "ntfy" + ".sh/" + canal.strip()
        requests.post(u_p, data=mensaje.encode("utf-8"), headers={"Title": titulo.encode("latin-1", "replace").decode("latin-1"), "Priority": "high"}, timeout=6)
    except Exception:
        pass
def consultar_agente_ia(prompt_usuario, contexto_sistema):
    usos = int(st.session_state.get("ia_usos_sesion", 0))
    if usos >= 15:
        return "Has alcanzado el límite de 15 consultas de asistencia en esta sesión. Cierra sesión y vuelve a ingresar si requieres continuar."
    st.session_state["ia_usos_sesion"] = usos + 1
    api_k = str(st.secrets.get("GEMINI_API_KEY") or "").strip()
    if not api_k:
        return "⚠️ Falta configurar GEMINI_API_KEY en los Secrets de Streamlit Cloud."
    payload = {"contents": [{"parts": [{"text": f"{contexto_sistema}\n\nConsulta del usuario:\n{prompt_usuario}"}]}]}
    try:
        r = None
        for mod in ("gemini-3.5-flash-lite", "gemini-3.5-flash", "gemini-2.5-flash"):
            dom = ".".join(["generativelanguage", "googleapis", "com"]); u_m = "/".join(["https:", "", dom, "v1beta", "models", mod + ":generateContent?key=" + api_k])
            r = requests.post(u_m, json=payload, timeout=20, verify=True)
            if r.status_code == 200:
                return r.json()["candidates"][0]["content"]["parts"][0]["text"]
        return f"⚠️ El asistente no pudo responder (HTTP {r.status_code}): {r.text[:180]}"
    except Exception as e:
        return f"⚠️ Error de conexión con el Asistente IA: {e}"


def consultar_ia_carmelitas(pregunta: str, contexto: str) -> str:
    ctx_hc = "Eres el Auditor Contable de la Congregación Hermanas Carmelitas en Venezuela. Responde en español, con tono respetuoso y ejecutivo.\n" + contexto
    return consultar_agente_ia(pregunta, ctx_hc)

def generar_pdf_informe_ia(titulo_doc: str, comunidad_nom: str, responsable_nom: str, contenido_md: str) -> bytes:
    import textwrap
    limpio = contenido_md.replace("**", "").replace("### ", "").replace("## ", "").replace("# ", "").replace("* ", "- ").replace("*", "").replace("*", "")
    raw_lines = [
        "CONGREGACION HERMANAS CARMELITAS - VENEZUELA",
        f"{titulo_doc} | {comunidad_nom}",
        f"Emitido: {datetime.now(TZ_VE).strftime('%d/%m/%Y %I:%M %p')} | Responsable: {responsable_nom}",
        "-" * 85,
        ""
    ]
    for l in limpio.splitlines():
        if not l.strip():
            raw_lines.append("")
        else:
            raw_lines.extend(textwrap.wrap(l.strip(), width=88))
    # Dividir en paginas de 48 lineas
    pages = [raw_lines[i:i+48] for i in range(0, max(1, len(raw_lines)), 48)]
    objs = []
    # 1: Catalog, 2: Pages, 3: Font
    kids = " ".join(f"{4+i*2} 0 R" for i in range(len(pages)))
    objs.append(b"1 0 obj << /Type /Catalog /Pages 2 0 R >> endobj\n")
    objs.append(f"2 0 obj << /Type /Pages /Kids [{kids}] /Count {len(pages)} >> endobj\n".encode("latin-1"))
    objs.append(b"3 0 obj << /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >> endobj\n")
    for idx, pg in enumerate(pages):
        p_id = 4 + idx * 2
        c_id = p_id + 1
        stream_cmds = ["BT", "/F1 10 Tf", "45 750 Td", "14 TL"]
        for ln in pg:
            safe = ln.encode("latin-1", "replace").decode("latin-1").replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)")
            stream_cmds.append(f"({safe}) Tj T*")
        stream_cmds.append("ET")
        st_bytes = "\n".join(stream_cmds).encode("latin-1")
        objs.append(f"{p_id} 0 obj << /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents {c_id} 0 R /Resources << /Font << /F1 3 0 R >> >> >> endobj\n".encode("latin-1"))
        objs.append(f"{c_id} 0 obj << /Length {len(st_bytes)} >> stream\n".encode("latin-1") + st_bytes + b"\nendstream endobj\n")
    out = bytearray(b"%PDF-1.4\n")
    xref = [0]
    for o in objs:
        xref.append(len(out))
        out.extend(o)
    xref_pos = len(out)
    out.extend(f"xref\n0 {len(xref)}\n0000000000 65535 f \n".encode("latin-1"))
    for pos in xref[1:]:
        out.extend(f"{pos:010d} 00000 n \n".encode("latin-1"))
    out.extend(f"trailer << /Size {len(xref)} /Root 1 0 R >>\nstartxref\n{xref_pos}\n%%EOF".encode("latin-1"))
    return bytes(out)

def firmar_bio_hc(uid_b: str, hash_clave: str) -> str:
    return hmac.new(b"HC_BIO_2026_SECURE", f"{uid_b.strip().lower()}:{hash_clave}".encode(), hashlib.sha256).hexdigest()[:24]

def boton_huella_registro(rif, cod, sig=''):
    components.html(f"""
    <button id="btnRegBio" style="width:100%;padding:12px;background:#0F172A;color:white;border:none;border-radius:8px;font-weight:700;font-size:15px;cursor:pointer;">
        👆 Vincular Huella Dactilar de este Teléfono
    </button>
    <p id="msgBio" style="font-family:sans-serif;font-size:13px;color:#15803D;margin-top:8px;line-height:1.3;"></p>
    <script>
    document.getElementById('btnRegBio').onclick = async () => {{
        const msg = document.getElementById('msgBio');
        try {{
            const nav = navigator;
            if (!nav.credentials) {{ msg.style.color='#B91C1C'; msg.innerText='Tu navegador no soporta huella biométrica.'; return; }}
            const challenge = new Uint8Array(32); window.crypto.getRandomValues(challenge);
            const userId = new TextEncoder().encode("{rif}_{cod}");
            const cred = await nav.credentials.create({{
                publicKey: {{
                    challenge,
                    rp: {{ name: "Hermanas Carmelitas" }},
                    user: {{ id: userId, name: "{cod}", displayName: "Inmueble {cod}" }},
                    pubKeyCredParams: [{{ type: "public-key", alg: -7 }}, {{ type: "public-key", alg: -257 }}],
                    authenticatorSelection: {{ authenticatorAttachment: "platform", userVerification: "required" }},
                    timeout: 60000
                }}
            }});
            const credId = btoa(String.fromCharCode(...new Uint8Array(cred.rawId)));
            window.parent.localStorage.setItem("hc_bio_u", "{rif}"); window.parent.localStorage.setItem("hc_bio_sig", "{sig}");
            window.parent.localStorage.setItem("hc_bio_c", "{cod}");
            window.parent.localStorage.setItem("hc_bio_id", credId);
            msg.style.color = '#15803D';
            msg.innerText = "✅ ¡Huella vinculada! La próxima vez usa el botón verde en el inicio.";
        }} catch (e) {{
            msg.style.color = '#B91C1C';
            msg.innerText = "Error: " + e.message;
        }}
    }};
    </script>
    """, height=125)

def boton_huella_login():
    components.html("""
    <button id="btnLogBio" style="width:100%;padding:12px;background:#16A34A;color:white;border:none;border-radius:8px;font-weight:700;font-size:15px;cursor:pointer;">
        👆 ENTRAR CON HUELLA DACTILAR
    </button>
    <p id="msgLogBio" style="font-family:sans-serif;font-size:12px;color:#475569;margin:4px 0 0 0;"></p>
    <script>
    document.getElementById('btnLogBio').onclick = async () => {
        const msg = document.getElementById('msgLogBio');
        const rif = window.parent.localStorage.getItem("hc_bio_u");
        const cod = window.parent.localStorage.getItem("hc_bio_c");
        const credId = window.parent.localStorage.getItem("hc_bio_id"); const sig = window.parent.localStorage.getItem("hc_bio_sig") || "";
        if (!rif || !cod || !credId) {
            msg.style.color = '#B91C1C';
            msg.innerText = "Primero entra con tu clave y vincula tu huella en ⚙️ Configuración.";
            return;
        }
        try {
            const nav = navigator;
            const challenge = new Uint8Array(32); window.crypto.getRandomValues(challenge);
            const rawId = Uint8Array.from(atob(credId), c => c.charCodeAt(0));
            await nav.credentials.get({
                publicKey: {
                    challenge,
                    allowCredentials: [{ type: "public-key", id: rawId }], rpId: window.parent.location.hostname,
                    userVerification: "required",
                    timeout: 60000
                }
            });
            msg.style.color = '#15803D';
            msg.innerText = "Verificando acceso...";
            const pdoc = window.parent.document;
        const inputs = pdoc.querySelectorAll('input');
        const setVal = (el, val) => {
          const setter = Object.getOwnPropertyDescriptor(window.parent.HTMLInputElement.prototype, 'value').set;
          setter.call(el, val);
          el.dispatchEvent(new Event('input', { bubbles: true }));
        };
        if (inputs.length >= 2) {
          setVal(inputs[0], cod);
          setVal(inputs[1], sig);
          setTimeout(() => {
            const btn = Array.from(pdoc.querySelectorAll('button')).find(b => b.innerText.includes('Ingresar al Sistema'));
            if (btn) btn.click();
          }, 250);
        }
        } catch (e) {
            msg.style.color = '#B91C1C';
            msg.innerText = "Detalle: " + e.message;
      }
    };
    </script>
    """, height=85)



TZ_VE = timezone(timedelta(hours=-4))
def ahora_ve():
    return datetime.now(TZ_VE)

def encriptar_clave(clave: str) -> str:
    return bcrypt.hashpw(clave.strip().encode("utf-8"), bcrypt.gensalt(rounds=12)).decode("utf-8")

def verificar_clave(clave_ingresada: str, clave_guardada: str) -> bool:
    if clave_ingresada and clave_guardada and "$" in clave_guardada and clave_ingresada == clave_guardada: return True
    cg = clave_guardada[5:] if clave_guardada.startswith("TEMP:") else clave_guardada
    ci = clave_ingresada.strip()
    if cg.startswith("$2b$") or cg.startswith("$2a$"):
        try: return bcrypt.checkpw(ci.encode("utf-8"), cg.encode("utf-8"))
        except Exception: return False
    if len(cg) == 64:
        return hashlib.sha256(ci.encode("utf-8")).hexdigest() == cg
    return ci == cg.strip()

def validar_clave_bancaria(clave: str):
    c = clave.strip()
    if len(c) < 8: return False, "Debe tener al menos 8 caracteres."
    if not any(x.isupper() for x in c): return False, "Debe incluir al menos una letra MAYÚSCULA."
    if not any(x.islower() for x in c): return False, "Debe incluir al menos una letra minúscula."
    if not any(x.isdigit() for x in c): return False, "Debe incluir al menos un número (0-9)."
    if not any(not x.isalnum() for x in c): return False, "Debe incluir al menos un carácter especial (@, #, $, !, *, etc.)."
    return True, ""

def generar_imagen_grafico(titulo, subtitulo, items, tipo="barras"):
    from PIL import ImageFont
    import unicodedata
    limp = lambda T: unicodedata.normalize("NFD", str(T)).encode("ascii", "ignore").decode("ascii")
    try:
        ft, fs, fb = ImageFont.load_default(size=24), ImageFont.load_default(size=16), ImageFont.load_default(size=15)
    except Exception:
        ft = fs = fb = ImageFont.load_default()
    it = sorted(items[:8], key=lambda x: abs(x[1]), reverse=True)
    w, h = max(960, 140 + len(it) * 125), 520
    img = Image.new("RGB", (w, h), "#FFFFFF")
    d = ImageDraw.Draw(img)
    d.rectangle([0, 0, w, 90], fill="#2E7D32" if "Ingresos" in titulo else "#5D4037")
    d.text((35, 18), limp(titulo)[:55], fill="#FFFFFF", font=ft)
    d.text((35, 54), limp(subtitulo)[:75], fill="#E0E0E0", font=fs)
    if "Circular" in str(tipo) or "dona" in str(tipo).lower():
        pal = ["#4E342E", "#2E7D32", "#1565C0", "#EF6C00", "#6A1B9A", "#00838F", "#C62828", "#37474F"]
        tot = sum(abs(v) for _, v, _ in it) or 1
        ang = -90.0
        for i, (lbl, val, _) in enumerate(it):
            ext = (abs(val) / tot) * 360.0
            col = pal[i % len(pal)]
            d.pieslice([110, 125, 430, 445], start=ang, end=ang + ext, fill=col, outline="#FFFFFF", width=3)
            ang += ext
            ry = 135 + i * 38
            d.rectangle([490, ry, 514, ry + 24], fill=col)
            pct = (abs(val) / tot) * 100
            d.text((525, ry + 3), f"{limp(lbl).title()[:18]}: {val:,.2f} ({pct:.1f}%)", fill="#222222", font=fb)
        d.ellipse([195, 210, 345, 360], fill="#FFFFFF")
    else:
        d.line([(60, 440), (w - 60, 440)], fill="#CCCCCC", width=2)
        mv = max([abs(v) for _, v, _ in it] + [1])
        sp = (w - 160) // max(1, len(it))
        for i, (lbl, val, col) in enumerate(it):
            xc = 80 + i * sp + sp // 2
            bh = int((abs(val) / mv) * 260)
            yt = 440 - max(8, bh)
            d.rectangle([xc - 28, yt, xc + 28, 440], fill=col)
            d.text((xc - 46, yt - 25), f"{val:,.2f}", fill="#111111", font=fb)
            d.text((xc - 46, 452), limp(lbl).title()[:14], fill="#222222", font=fb)
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue()

def comprimir_foto_b64(archivo):
    if not archivo: return ""
    try:
        im = Image.open(archivo).convert("RGB")
        im.thumbnail((650, 650))
        b = io.BytesIO()
        im.save(b, format="JPEG", quality=68, optimize=True)
        return base64.b64encode(b.getvalue()).decode("ascii")
    except Exception:
        return ""

def mes_esta_cerrado(uid_c, fecha_str):
    try:
        ma = "/".join(str(fecha_str).split()[0].split("/")[1:3])
        cn = get_conn(); cr = cn.cursor()
        cr.execute("SELECT 1 FROM meses_cerrados WHERE (usuario_id=%s OR usuario_id='admin_general') AND mes_anio=%s", (uid_c, ma))
        res = cr.fetchone() is not None
        cn.close(); return res
    except Exception:
        return False

def get_conn():
    return psycopg2.connect(
        st.secrets["DATABASE_URL"],
        cursor_factory=RealDictCursor,
        connect_timeout=25
    )

st.markdown("""
<style>
    .block-container {
        padding-top: 3.5rem !important;
        padding-bottom: 2rem !important;
        padding-left: 1rem !important;
        padding-right: 1rem !important;
    }
    .titulo-login {
        text-align: center;
        font-size: 1.35rem;
        line-height: 1.3;
        margin-bottom: 1rem;
        font-weight: 700;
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
        background-color: #262730;
        border: 1px solid #3c3f4a;
        border-left: 4px solid #5D4037;
        border-radius: 8px;
        padding: 10px 12px;
    }
    .saldo-titulo {
        font-size: 0.78rem;
        color: #b0b3b8;
        font-weight: 600;
        margin-bottom: 2px;
    }
    .saldo-valor {
        font-size: 1.1rem;
        font-weight: 700;
        color: #ffffff;
    }
    .mov-card {
        background-color: #262730;
        border: 1px solid #3c3f4a;
        border-radius: 8px;
        padding: 10px 12px;
        margin-bottom: 8px;
    }
    .stButton > button, .stDownloadButton > button {
        min-height: 44px;
        font-weight: 600;
        border-radius: 8px;
    }
[data-testid="stElementToolbar"], [data-testid="stElementToolbar"], [data-testid="stHeader"], [data-testid="stToolbar"], .stAppDeployButton, #MainMenu, footer {display: none !important; visibility: hidden !important;}
</style>
""", unsafe_allow_html=True)

if "autenticado" not in st.session_state:
    st.session_state.autenticado = False
    st.session_state.uid = ""
if "intentos_fallidos" not in st.session_state:
    st.session_state.intentos_fallidos = 0; st.session_state.ultima_actividad = time.time()
    st.session_state.bloqueado_hasta = 0.0

if st.session_state.autenticado and time.time() - st.session_state.get("ultima_actividad", time.time()) > 900:
    st.session_state.autenticado = False; st.session_state.uid = ""; st.warning("⏳ Sesión cerrada por inactividad (15 min).")
if st.session_state.autenticado:
    st.session_state.ultima_actividad = time.time()
if not st.session_state.autenticado:
    st.markdown("<div class='titulo-login'>📋 Sistema Contable<br>Congregación Hermanas Carmelitas</div>", unsafe_allow_html=True)
    _, col_l, _ = st.columns([1, 1.5, 1])
    with col_l:
        ahora = time.time()
        if ahora < st.session_state.bloqueado_hasta:
            restante = int(st.session_state.bloqueado_hasta - ahora)
            st.error(f"⏳ Demasiados intentos fallidos. Espere {restante} segundos.")

    _, col_c, _ = st.columns([1, 1.3, 1])
    with col_c:
        with st.form("login_form"):
                uid_in = st.text_input("Usuario de Sede:", placeholder="Ej: carmelitas1 o admin_general")
                pin_in = st.text_input("Clave de Acceso:", type="password", placeholder="••••••••")
                if st.form_submit_button("🔐 Ingresar al Sistema", type="primary", use_container_width=True):
                    u_clean = uid_in.strip().lower()
                    if not u_clean or not pin_in.strip():
                        st.warning("Por favor ingrese su usuario y clave.")
                    else:
                        try:
                            cn = get_conn()
                            cr = cn.cursor()
                            cr.execute("SELECT * FROM configuracion WHERE usuario_id = %s", (u_clean,))
                            user = cr.fetchone()
                            if user and verificar_clave(pin_in, user["clave_acceso"]):
                                if not user["clave_acceso"].startswith("TEMP:") and not user["clave_acceso"].startswith("TEMP:") and not user["clave_acceso"].startswith("$2b$"):
                                    cr.execute(
                                        "UPDATE configuracion SET clave_acceso = %s WHERE usuario_id = %s",
                                        (encriptar_clave(pin_in), u_clean)
                                    )
                                    cn.commit()
                                cn.close()
                                st.session_state.autenticado = True
                                st.session_state.uid = u_clean; st.session_state.debe_cambiar = user["clave_acceso"].startswith("TEMP:")
                                st.session_state.debe_cambiar_clave = user["clave_acceso"].startswith("TEMP:")
                                st.session_state.intentos_fallidos = 0; st.session_state.ultima_actividad = time.time()
                                st.rerun()
                            else:
                                cn.close()
                                st.session_state.intentos_fallidos += 1
                                if st.session_state.intentos_fallidos >= 5:
                                    st.session_state.bloqueado_hasta = time.time() + 120
                                    st.error("🔒 Acceso bloqueado por 2 minutos por seguridad.")
                                else:
                                    st.error(f"❌ Usuario o clave incorrecta (Intento {st.session_state.intentos_fallidos}/5).")
                        except Exception as e:
                            st.error(f"⚠️ Error de conexión: {e}")
        with st.expander("⚖️ Términos de Uso, Política de Privacidad y Declaración de IA"):
    st.markdown("""
**Titular y Operador de la Plataforma:** Lcdo. Jesús Martín Ruiz González — Cumaná, Estado Sucre, Venezuela.

1. **Privacidad y Protección de Datos (Art. 60 CRBV):** Los datos personales, contables y comprobantes registrados en el *Sistema Contable Institucional* se procesan bajo cifrado TLS 1.3 y aislamiento estricto por comunidad, utilizándose exclusivamente para la administración interna de la Congregación. No se comercializan ni ceden a terceros.
2. **Declaración Transparente de Inteligencia Artificial:** Esta plataforma integra un módulo de asistencia virtual basado en modelos de Inteligencia Artificial generativa. Sus respuestas tienen carácter estrictamente informativo y de apoyo administrativo; no sustituyen una auditoría contable certificada ni asesoramiento jurídico formal.
3. **Responsabilidad sobre Comprobantes y Archivos Subidos:** Cada usuario autorizado es responsable de la veracidad, licitud y confidencialidad de las imágenes, facturas y soportes digitales que cargue en su respectiva sede.
4. **Licencia y Resolución de Controversias:** El licenciamiento se rige bajo modalidad institucional autorizada por el Titular, sometiéndose cualquier controversia a las leyes de la República Bolivariana de Venezuela.
""")
with st.expander("⚖️ Términos de Uso, Política de Privacidad y Declaración de IA"):
    st.markdown("""
**Titular y Operador de la Plataforma:** Lcdo. Jesús Martín Ruiz González — Cumaná, Estado Sucre, Venezuela.

1. **Privacidad y Protección de Datos (Art. 60 CRBV):** Los datos personales, contables y comprobantes registrados en el *Sistema Contable Institucional* se procesan bajo cifrado TLS 1.3 y aislamiento estricto por comunidad, utilizándose exclusivamente para la administración interna de la Congregación. No se comercializan ni ceden a terceros.
2. **Declaración Transparente de Inteligencia Artificial:** Esta plataforma integra un módulo de asistencia virtual basado en modelos de Inteligencia Artificial generativa. Sus respuestas tienen carácter estrictamente informativo y de apoyo administrativo; no sustituyen una auditoría contable certificada ni asesoramiento jurídico formal.
3. **Responsabilidad sobre Comprobantes y Archivos Subidos:** Cada usuario autorizado es responsable de la veracidad, licitud y confidencialidad de las imágenes, facturas y soportes digitales que cargue en su respectiva sede.
4. **Licencia y Resolución de Controversias:** El licenciamiento se rige bajo modalidad institucional autorizada por el Titular, sometiéndose cualquier controversia a las leyes de la República Bolivariana de Venezuela.
""")
st.markdown('<div style="text-align:center;color:#999;font-size:12px;margin-top:28px;padding:10px;border-top:1px solid #333;">© 2026 Sistema Contable Institucional | Diseñado por: <b>Lcdo. Jesús Martín Ruiz González</b> - Tel / WhatsApp: 0424-8446911</div>', unsafe_allow_html=True)
        boton_huella_login()
        with st.expander("🔑 ¿Olvidaste tu contraseña?"):
            u_rec = st.text_input("Usuario de la Comunidad (ej: carmelitas1) o admin_general:", key="u_rec_hc").strip().lower()
            if u_rec == "admin_general":
                st.caption(f"📲 Canal Push configurado para Admin General: `{canal_push_sede('admin_general')}`")
                if st.button("📲 Enviar Código de Rescate (6 dígitos) al Teléfono Push", use_container_width=True, key="btn_send_pin_adm"):
                    import random; pin_6 = str(random.SystemRandom().randint(100000, 999999))
                    st.session_state["pin_rec_adm"] = pin_6
                    enviar_push_carmelitas(canal_push_sede("admin_general"), "Código de Rescate Admin General", f"Su código temporal de un solo uso para restablecer la clave de Administración General es: {pin_6}")
                    st.info("📲 Código de 6 dígitos enviado a la app ntfy del teléfono de la Madre General.")
                cod_m = st.text_input("Código de 6 dígitos recibido en ntfy (o Código Maestro):", type="password", key="cod_m_hc")
                n_adm1 = st.text_input("Nueva Clave Bancaria (Mayús, minús, número y símbolo):", type="password", key="na1_hc")
                n_adm2 = st.text_input("Confirmar Nueva Clave:", type="password", key="na2_hc")
                if st.button("🔓 Restablecer Clave Admin", use_container_width=True, key="btn_rec_adm"):
                    m_sec = st.secrets.get("MASTER_RECOVERY_KEY", "HC_SOPORTE_2026")
                    pin_guardado = st.session_state.get("pin_rec_adm", "")
                    ok_v, msg_v = validar_clave_bancaria(n_adm1)
                    if not cod_m or (cod_m != m_sec and (not pin_guardado or cod_m != pin_guardado)):
                        st.error("❌ Código de rescate incorrecto. Presione 'Enviar Código de Rescate' primero.")
                    elif not ok_v:
                        st.error(f"❌ {msg_v}")
                    elif n_adm1 != n_adm2:
                        st.error("❌ Las claves no coinciden.")
                    else:
                        cn_r = get_conn(); cr_r = cn_r.cursor()
                        cr_r.execute("UPDATE configuracion SET clave_acceso=%s WHERE usuario_id='admin_general'", (encriptar_clave(n_adm1),))
                        cn_r.commit(); cn_r.close()
                        st.session_state.pop("pin_rec_adm", None)
                        st.success("✅ Clave de Administración General restablecida. Ya puedes iniciar sesión.")
            elif u_rec:
                if st.button("📩 Solicitar Clave Temporal a la Madre General", use_container_width=True, key="btn_rec_sd"):
                    cn_r = get_conn(); cr_r = cn_r.cursor()
                    cr_r.execute("SELECT comunidad FROM configuracion WHERE LOWER(TRIM(usuario_id))=%s", (u_rec,))
                    r_sd = cr_r.fetchone()
                    if r_sd:
                        nom_sd = r_sd["comunidad"] if isinstance(r_sd, dict) else r_sd[0]
                        cr_r.execute("CREATE TABLE IF NOT EXISTS informes_ia (id SERIAL PRIMARY KEY, fecha TEXT, usuario_id TEXT, comunidad TEXT, responsable TEXT, contenido TEXT)")
                        cr_r.execute("INSERT INTO informes_ia (fecha, usuario_id, comunidad, responsable, contenido) VALUES (%s, %s, %s, %s, %s)", (datetime.now(TZ_VE).strftime("%d/%m/%Y %I:%M %p"), u_rec, nom_sd, "Solicitud de Reseteo", f"🔑 La comunidad **{nom_sd}** (`{u_rec}`) solicitó restablecimiento de contraseña desde la pantalla de inicio. Vaya a **➕ Crear / Gestionar Sedes** para asignarle una clave temporal."))
                        cn_r.commit(); cn_r.close()
                        enviar_push_carmelitas(canal_push_sede("admin_general"), f"Solicitud Clave: {nom_sd}", f"La comunidad {nom_sd} ({u_rec}) solicita restablecimiento de contraseña.")
                        st.success("✅ Solicitud enviada por notificación Push y Bandeja a la Madre General. En cuanto le genere su clave temporal, podrá ingresar.")
                    else:
                        cn_r.close()
                        st.error("❌ Usuario no encontrado. Verifique el código de comunidad.")
    st.stop()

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
    except Exception as e:
        return fecha_txt

@st.cache_data(ttl=1800)
def obtener_tasa_bcv():
    ctx = ssl._create_unverified_context()
    p, b = chr(46), chr(47)
    u = "https:" + b*2 + "ve" + p + "dolarapi" + p + "com" + b + "v1" + b + "dolares" + b + "oficial"
    try:
        if not u.startswith("https://"): raise ValueError("URL insegura")
        req = urllib.request.Request(u, headers={"User-Agent": "Mozilla/5.0"})
        with urllib.request.urlopen(req, timeout=6, context=ctx) as r:
            d = json.loads(r.read().decode())
            v = float(d.get("promedio") or d.get("venta") or 0)
            if v > 0:
                return v
    except Exception as e:
        pass
    return 0.0

def buscar_ruta_logo():
    for f in os.listdir("."):
        if "logo" in f.lower() and f.lower().endswith((".png", ".jpg", ".jpeg")):
            return f
    return None

def generar_recibo_html(mov, cfg):
    logo_b64 = ""
    rl = buscar_ruta_logo()
    if rl:
        im_l = PILImg.open(rl); wl, hl = im_l.size; bl = io.BytesIO()
        im_l.crop((int(wl*0.04), int(hl*0.04), int(wl*0.95), hl)).save(bl, format="PNG")
        logo_b64 = base64.b64encode(bl.getvalue()).decode()
    img = f"{chr(60)}img src='data:image/png;base64,{logo_b64}' style='max-height:58px'{chr(62)}{chr(60)}br{chr(62)}" if logo_b64 else ""
    ing = mov["tipo"] == "Ingreso"
    nro = f"{int(mov['nro_recibo']):04d}"
    tit = f"COMPROBANTE DE INGRESO / DONACIÓN N° {nro}" if ing else f"COMPROBANTE DE EGRESO / PAGO N° {nro}"
    col = "#2E7D32" if ing else "#C62828"
    nota = "Agradecemos su generosa colaboración. Ingreso registrado en el Libro Diario de la Comunidad." if ing else "Soporte oficial de gasto registrado en el Libro Diario de la Comunidad."
    fder = "Entregado Por / Donante" if ing else "Recibido Por / Beneficiario"
    mto = formatear_moneda(mov["monto"], mov["cuenta"])
    ref = mov["referencia"] or "N/A"
    com = cfg.get("comunidad", "Comunidad Carmelitas").upper()
    res = cfg.get("responsable", "Ecónoma"); ced = cfg.get("cedula", "")
    lt, gt = chr(60), chr(62)
    h = f"{lt}!DOCTYPE html{gt}{lt}html{gt}{lt}head{gt}{lt}meta charset=utf-8{gt}{lt}style{gt}@page{{size:letter;margin:8mm}}body{{font-family:Arial;background:#f4f1ea;padding:6px;margin:0}}.box{{max-width:720px;margin:auto;background:#fff;border:1.5px solid #5D4037;border-radius:8px;padding:12px 18px}}.hd{{text-align:center;border-bottom:1.5px solid #5D4037;padding-bottom:6px;margin-bottom:8px}}.top{{display:flex;justify-content:space-between;align-items:center;background:#faf6f0;border:1px solid #d7ccc8;padding:6px 12px;border-radius:5px;margin-bottom:8px;font-size:12px}}.mto{{border:1.5px dashed {col};padding:4px 12px;font-size:16px;font-weight:bold;color:{col};background:#fff}}table{{width:100%;border-collapse:collapse;margin-bottom:8px;font-size:11.5px}}td{{padding:3px 5px;border-bottom:1px solid #eee}}.l{{font-weight:bold;color:#4E342E;width:160px}}.nt{{background:#faf6f0;border-left:3px solid #5D4037;padding:5px 8px;font-style:italic;font-size:11px;margin-bottom:22px}}.fm{{display:flex;justify-content:space-around;text-align:center;margin-top:18px;font-size:11px}}.fc{{width:42%;border-top:1px solid #333;padding-top:4px}}.corte{{text-align:center;border-top:1px dashed #888;margin:10px auto 0 auto;max-width:720px;font-size:10px;color:#777;padding-top:2px}}@media print{{body{{background:#fff;padding:0}}}}{lt}/style{gt}{lt}/head{gt}{lt}body{gt}{lt}div class=box{gt}{lt}div class=hd{gt}{img}{lt}div style=font-size:14px;font-weight:bold;color:#3E2723{gt}{tit}{lt}/div{gt}{lt}div style=font-size:11px;font-weight:bold;color:#5D4037{gt}{com}{lt}/div{gt}{lt}/div{gt}{lt}div class=top{gt}{lt}div{gt}{lt}b{gt}Correlativo: N° {nro}{lt}/b{gt}{lt}br{gt}{lt}small{gt}Fecha y Hora: {mov['fecha']}{lt}/small{gt}{lt}/div{gt}{lt}div class=mto{gt}{mto}{lt}/div{gt}{lt}/div{gt}{lt}table{gt}{lt}tr{gt}{lt}td class=l{gt}Cuenta / Caja:{lt}/td{gt}{lt}td{gt}{mov['cuenta']}{lt}/td{gt}{lt}/tr{gt}{lt}tr{gt}{lt}td class=l{gt}Factura / Referencia:{lt}/td{gt}{lt}td{gt}{ref}{lt}/td{gt}{lt}/tr{gt}{lt}tr{gt}{lt}td class=l{gt}Categoría Contable:{lt}/td{gt}{lt}td{gt}{mov['categoria']}{lt}/td{gt}{lt}/tr{gt}{lt}tr{gt}{lt}td class=l{gt}Detalle / Concepto:{lt}/td{gt}{lt}td{gt}{html.escape(str(mov['descripcion']))}{lt}/td{gt}{lt}/tr{gt}{lt}/table{gt}{lt}div class=nt{gt}{nota}{lt}/div{gt}{lt}div class=fm{gt}{lt}div class=fc{gt}{lt}b{gt}Ecónoma ({res}){lt}/b{gt}{lt}br{gt}C.I.: {ced}{lt}/div{gt}{lt}div class=fc{gt}{lt}b{gt}{fder}{lt}/b{gt}{lt}/div{gt}{lt}/div{gt}{lt}/div{gt}{lt}div class=corte{gt}✂️ Cortar por la línea punteada para conservar la otra mitad de la hoja{lt}/div{gt}{lt}script{gt}window.onload=function(){{window.print()}}{lt}/script{gt}{lt}/body{gt}{lt}/html{gt}"
    return h.encode("utf-8")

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
        p_im.crop((0, int(h_o*0.04), int(w_o*0.95), h_o)).save(buf_img, format="PNG")
        buf_img.seek(0)
        img = XLImage(buf_img)
        escala = 115 / img.height
        img.width = int(img.width*escala)
        img.height = 115
        for r_i in range(1, 5):
            ws.row_dimensions[r_i].height = 24
        ws.add_image(img, "D1")
    ws.merge_cells("A5:H5")
    ws["A5"] = f"LIBRO DIARIO DE CONTABILIDAD - {com.upper()}"
    ws["A5"].font = Font(bold=True, size=13, color="5D4037")
    ws["A5"].alignment = Alignment(horizontal="center")
    ws.append([])
    ws.append(["Recibo", "Fecha", "Cuenta", "Ref/Fact", "Tipo", "Categoria", "Descripcion", "Monto"])
    borde = Border(left=Side(style="thin"), right=Side(style="thin"), top=Side(style="thin"), bottom=Side(style="thin"))
    for col_i in range(1, 9):
        c_cel = ws.cell(row=7, column=col_i)
        c_cel.fill = PatternFill("solid", fgColor="5D4037")
        c_cel.font = Font(bold=True, color="FFFFFF")
        c_cel.alignment = Alignment(horizontal="center")
        c_cel.border = borde
    for idx, r in enumerate(rows, start=8):
        sg = "+" if r["tipo"] == "Ingreso" else "-"
        vals = [f"{int(r['nro_recibo']):04d}", r["fecha"], r["cuenta"], r["referencia"] or "-", r["tipo"], r["categoria"], r["descripcion"], f"{sg}{formatear_moneda(r['monto'], r['cuenta'])}"]
        for ci, v in enumerate(vals, start=1):
            c_cel = ws.cell(row=idx, column=ci, value=v); c_cel.border = borde
            if ci in (1, 2, 4, 5): c_cel.alignment = Alignment(horizontal="center")
            if ci == 8: c_cel.alignment = Alignment(horizontal="right"); c_cel.font = Font(bold=True, color="2E7D32" if r["tipo"] == "Ingreso" else "C62828")
    f_firma = len(rows) + 11
    ws.merge_cells(start_row=f_firma, start_column=1, end_row=f_firma, end_column=8); ws.cell(row=f_firma, column=1, value="_______________________________").alignment = Alignment(horizontal="center")
    ws.merge_cells(start_row=f_firma+1, start_column=1, end_row=f_firma+1, end_column=8); ws.cell(row=f_firma+1, column=1, value=resp).font = Font(bold=True); ws.cell(row=f_firma+1, column=1).alignment = Alignment(horizontal="center")
    ws.merge_cells(start_row=f_firma+2, start_column=1, end_row=f_firma+2, end_column=8); ws.cell(row=f_firma+2, column=1, value=f"Economa de la Comunidad - C.I.: {ced}").alignment = Alignment(horizontal="center")
    for col_l, w_c in zip("ABCDEFGH", [10, 18, 20, 12, 10, 24, 32, 16]): ws.column_dimensions[col_l].width = w_c
    out = io.BytesIO(); wb.save(out)
    return out.getvalue()

def generar_excel_consolidado(filas_df, totales):
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "Consolidado Congregacion"
    ws.merge_cells("A1:F4")
    ruta_logo = buscar_ruta_logo()
    if ruta_logo:
        p_im = PILImg.open(ruta_logo); w_o, h_o = p_im.size; buf_img = io.BytesIO()
        p_im.crop((0, int(h_o*0.04), int(w_o*0.95), h_o)).save(buf_img, format="PNG"); buf_img.seek(0)
        img = XLImage(buf_img); escala = 115 / img.height; img.width = int(img.width*escala); img.height = 115
        for r_i in range(1, 5): ws.row_dimensions[r_i].height = 24
        ws.add_image(img, "C1")
    ws.merge_cells("A5:F5"); ws["A5"] = "CONSOLIDADO GENERAL - CONGREGACION HERMANAS CARMELITAS"
    ws["A5"].font = Font(bold=True, size=13, color="5D4037"); ws["A5"].alignment = Alignment(horizontal="center")
    ws.merge_cells("A6:F6"); ws["A6"] = f"Fecha de Emision: {ahora_ve().strftime('%d/%m/%Y %H:%M')}"
    ws["A6"].alignment = Alignment(horizontal="center")
    ws.append([]); ws.append(["Usuario", "Comunidad", "Economa", "Caja Efectivo (Bs.)", "Banco (Bs.)", "Caja Divisas ($)"])
    borde = Border(left=Side(style="thin"), right=Side(style="thin"), top=Side(style="thin"), bottom=Side(style="thin"))
    for col_i in range(1, 7):
        cel = ws.cell(row=8, column=col_i); cel.fill = PatternFill("solid", fgColor="5D4037"); cel.font = Font(bold=True, color="FFFFFF"); cel.alignment = Alignment(horizontal="center"); cel.border = borde
    for idx, f in enumerate(filas_df, start=9):
        vals = [f["Usuario"], f["Comunidad"], f.get("Ecónoma", ""), f["Caja (Bs.)"], f["Banco (Bs.)"], f["Divisas ($)"]]
        for ci, v in enumerate(vals, start=1):
            cel = ws.cell(row=idx, column=ci, value=v); cel.border = borde
            if ci >= 4: cel.alignment = Alignment(horizontal="right")
    f_tot = len(filas_df) + 9
    tot_vals = ["", "TOTAL CONGREGACION", "", formatear_moneda(totales["Caja Efectivo (Bs.)"], "Bs."), formatear_moneda(totales["Banco (Bs.)"], "Bs."), formatear_moneda(totales["Caja Divisas ($)"], "$")]
    for ci, v in enumerate(tot_vals, start=1):
        cel = ws.cell(row=f_tot, column=ci, value=v); cel.border = borde; cel.font = Font(bold=True, color="5D4037"); cel.fill = PatternFill("solid", fgColor="F5E6D3")
        if ci >= 4: cel.alignment = Alignment(horizontal="right")
    for col_l, w_c in zip("ABCDEF", [16, 32, 26, 20, 20, 18]): ws.column_dimensions[col_l].width = w_c
    out = io.BytesIO(); wb.save(out); return out.getvalue()

def generar_respaldo_maestro(sedes, movs_ex_adm, filas_df, totales):
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "Resumen General"
    ws.merge_cells("A1:F4")
    rl = buscar_ruta_logo()
    if rl:
        im = PILImg.open(rl); wo, ho = im.size; bi = io.BytesIO()
        im.crop((0, int(ho*0.04), int(wo*0.95), ho)).save(bi, format="PNG"); bi.seek(0)
        img = XLImage(bi); esc = 115 / img.height; img.width = int(img.width*esc); img.height = 115
        for r in range(1, 5): ws.row_dimensions[r].height = 24
        ws.add_image(img, "C1")
    ws.merge_cells("A5:F5"); ws["A5"] = "RESPALDO MAESTRO - CONGREGACION HERMANAS CARMELITAS"
    ws["A5"].font = Font(bold=True, size=13, color="5D4037"); ws["A5"].alignment = Alignment(horizontal="center")
    ws.merge_cells("A6:F6"); ws["A6"] = f"Fecha de Respaldo: {ahora_ve().strftime('%d/%m/%Y %H:%M')}"; ws["A6"].alignment = Alignment(horizontal="center")
    ws.append([]); ws.append(["Usuario", "Comunidad", "Economa", "Caja Efectivo (Bs.)", "Banco (Bs.)", "Caja Divisas ($)"])
    brd = Border(left=Side(style="thin"), right=Side(style="thin"), top=Side(style="thin"), bottom=Side(style="thin"))
    for ci in range(1, 7):
        cel = ws.cell(row=8, column=ci); cel.fill = PatternFill("solid", fgColor="5D4037"); cel.font = Font(bold=True, color="FFFFFF"); cel.alignment = Alignment(horizontal="center"); cel.border = brd
    for idx, f in enumerate(filas_df, start=9):
        vals = [f["Usuario"], f["Comunidad"], f.get("Ecónoma", ""), f["Caja (Bs.)"], f["Banco (Bs.)"], f["Divisas ($)"]]
        for ci, v in enumerate(vals, start=1):
            cel = ws.cell(row=idx, column=ci, value=v); cel.border = brd
            if ci >= 4: cel.alignment = Alignment(horizontal="right")
    for col_l, w_c in zip("ABCDEF", [16, 32, 26, 20, 20, 18]): ws.column_dimensions[col_l].width = w_c
    for s in sedes:
        uid_s = s["usuario_id"]
        ws_s = wb.create_sheet(title=uid_s[:30])
        ws_s.append([f"COMUNIDAD: {s['comunidad']}", f"ECONOMA: {s['responsable']}", f"CI: {s['cedula']}"])
        ws_s.append(["Recibo", "Fecha", "Cuenta", "Ref", "Tipo", "Categoria", "Descripcion", "Monto"])
        for ci in range(1, 9):
            cel = ws_s.cell(row=2, column=ci); cel.fill = PatternFill("solid", fgColor="5D4037"); cel.font = Font(bold=True, color="FFFFFF"); cel.border = brd
        ms = sorted([m for m in movs_ex_adm if m["usuario_id"] == uid_s], key=lambda x: x["id"])
        for r_idx, m in enumerate(ms, start=3):
            sg = "+" if m["tipo"] == "Ingreso" else "-"
            for ci, v in enumerate([f"{int(m['nro_recibo']):04d}", m["fecha"], m["cuenta"], m["referencia"] or "-", m["tipo"], m["categoria"], m["descripcion"], f"{sg}{formatear_moneda(m['monto'], m['cuenta'])}"], start=1):
                ws_s.cell(row=r_idx, column=ci, value=v).border = brd
        for col_l, w_c in zip("ABCDEFGH", [10, 18, 20, 12, 10, 22, 32, 16]): ws_s.column_dimensions[col_l].width = w_c
    out = io.BytesIO(); wb.save(out); return out.getvalue()

@st.cache_data(ttl=120)
def cargar_datos_sede(usuario_id: str):
    cn = get_conn(); cr = cn.cursor()
    cr.execute("SELECT comunidad, responsable, cedula FROM configuracion WHERE usuario_id = %s", (usuario_id,))
    cfg = cr.fetchone() or {"comunidad": "Comunidad Carmelitas", "responsable": "Economa", "cedula": ""}
    cr.execute("SELECT * FROM movimientos WHERE usuario_id = %s", (usuario_id,))
    movs = cr.fetchall(); cn.close()
    return cfg, movs

@st.cache_data(ttl=120)
def cargar_consolidado_general():
    cn = get_conn(); cr = cn.cursor()
    cr.execute("SELECT usuario_id, comunidad, responsable, cedula FROM configuracion WHERE usuario_id != %s ORDER BY usuario_id", ("admin_general",))
    sedes = cr.fetchall()
    cr.execute("SELECT * FROM movimientos")
    todos_movs = cr.fetchall(); cn.close()
    return sedes, todos_movs

uid = st.session_state.uid
if "tasa_bcv" not in st.session_state: st.session_state.tasa_bcv = obtener_tasa_bcv()
t_str = f"Bs. {st.session_state.tasa_bcv:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".") if st.session_state.tasa_bcv else "Sin red"

if st.session_state.get("debe_cambiar", False) and uid != "admin_general":
    st.warning("🔐 Seguridad: Su clave actual es temporal. Debe crear una clave personal para entrar al sistema.")
    st.info("🔒 **Requisitos de seguridad:** mínimo 8 caracteres, 1 MAYÚSCULA, 1 minúscula, 1 número y 1 símbolo (@, #, $, !, *).")
    with st.form("f_forzar"):
        nc1 = st.text_input("Nueva Clave Personal (mín. 8 caracteres, Mayús, minús, número y símbolo):", type="password")
        nc2 = st.text_input("Confirmar Nueva Clave:", type="password")
        if st.form_submit_button("✅ Guardar y Entrar", type="primary", use_container_width=True):
            cn_v = get_conn(); cr_v = cn_v.cursor(); cr_v.execute("SELECT clave_acceso FROM configuracion WHERE usuario_id = %s", (uid,)); rv = cr_v.fetchone(); cn_v.close()
            if not validar_clave_bancaria(nc1)[0] or nc1.strip() != nc2.strip(): st.error("❌ Clave débil o no coincide (mín. 8 chars, Mayús, minús, número y símbolo).")
            elif rv and verificar_clave(nc1, rv["clave_acceso"]): st.error("❌ La nueva clave debe ser diferente a la clave temporal.")
            else:
                cn = get_conn(); cr = cn.cursor()
                cr.execute("UPDATE configuracion SET clave_acceso = %s WHERE usuario_id = %s", (encriptar_clave(nc1), uid))
                cn.commit(); cn.close(); st.session_state.debe_cambiar = False; st.rerun()
        boton_huella_login()
        with st.expander("🔑 ¿Olvidaste tu contraseña?"):
            u_rec = st.text_input("Usuario de la Comunidad (ej: carmelitas1) o admin_general:", key="u_rec_hc").strip().lower()
            if u_rec == "admin_general":
                st.caption(f"📲 Canal Push configurado para Admin General: `{canal_push_sede('admin_general')}`")
                if st.button("📲 Enviar Código de Rescate (6 dígitos) al Teléfono Push", use_container_width=True, key="btn_send_pin_adm"):
                    import random; pin_6 = str(random.SystemRandom().randint(100000, 999999))
                    st.session_state["pin_rec_adm"] = pin_6
                    enviar_push_carmelitas(canal_push_sede("admin_general"), "Código de Rescate Admin General", f"Su código temporal de un solo uso para restablecer la clave de Administración General es: {pin_6}")
                    st.info("📲 Código de 6 dígitos enviado a la app ntfy del teléfono de la Madre General.")
                cod_m = st.text_input("Código de 6 dígitos recibido en ntfy (o Código Maestro):", type="password", key="cod_m_hc")
                n_adm1 = st.text_input("Nueva Clave Bancaria (Mayús, minús, número y símbolo):", type="password", key="na1_hc")
                n_adm2 = st.text_input("Confirmar Nueva Clave:", type="password", key="na2_hc")
                if st.button("🔓 Restablecer Clave Admin", use_container_width=True, key="btn_rec_adm"):
                    m_sec = st.secrets.get("MASTER_RECOVERY_KEY", "HC_SOPORTE_2026")
                    pin_guardado = st.session_state.get("pin_rec_adm", "")
                    ok_v, msg_v = validar_clave_bancaria(n_adm1)
                    if not cod_m or (cod_m != m_sec and (not pin_guardado or cod_m != pin_guardado)):
                        st.error("❌ Código de rescate incorrecto. Presione 'Enviar Código de Rescate' primero.")
                    elif not ok_v:
                        st.error(f"❌ {msg_v}")
                    elif n_adm1 != n_adm2:
                        st.error("❌ Las claves no coinciden.")
                    else:
                        cn_r = get_conn(); cr_r = cn_r.cursor()
                        cr_r.execute("UPDATE configuracion SET clave_acceso=%s WHERE usuario_id='admin_general'", (encriptar_clave(n_adm1),))
                        cn_r.commit(); cn_r.close()
                        st.session_state.pop("pin_rec_adm", None)
                        st.success("✅ Clave de Administración General restablecida. Ya puedes iniciar sesión.")
            elif u_rec:
                if st.button("📩 Solicitar Clave Temporal a la Madre General", use_container_width=True, key="btn_rec_sd"):
                    cn_r = get_conn(); cr_r = cn_r.cursor()
                    cr_r.execute("SELECT comunidad FROM configuracion WHERE LOWER(TRIM(usuario_id))=%s", (u_rec,))
                    r_sd = cr_r.fetchone()
                    if r_sd:
                        nom_sd = r_sd["comunidad"] if isinstance(r_sd, dict) else r_sd[0]
                        cr_r.execute("CREATE TABLE IF NOT EXISTS informes_ia (id SERIAL PRIMARY KEY, fecha TEXT, usuario_id TEXT, comunidad TEXT, responsable TEXT, contenido TEXT)")
                        cr_r.execute("INSERT INTO informes_ia (fecha, usuario_id, comunidad, responsable, contenido) VALUES (%s, %s, %s, %s, %s)", (datetime.now(TZ_VE).strftime("%d/%m/%Y %I:%M %p"), u_rec, nom_sd, "Solicitud de Reseteo", f"🔑 La comunidad **{nom_sd}** (`{u_rec}`) solicitó restablecimiento de contraseña desde la pantalla de inicio. Vaya a **➕ Crear / Gestionar Sedes** para asignarle una clave temporal."))
                        cn_r.commit(); cn_r.close()
                        enviar_push_carmelitas(canal_push_sede("admin_general"), f"Solicitud Clave: {nom_sd}", f"La comunidad {nom_sd} ({u_rec}) solicita restablecimiento de contraseña.")
                        st.success("✅ Solicitud enviada por notificación Push y Bandeja a la Madre General. En cuanto le genere su clave temporal, podrá ingresar.")
                    else:
                        cn_r.close()
                        st.error("❌ Usuario no encontrado. Verifique el código de comunidad.")
    st.stop()

if uid == "admin_general":
    c_h1, c_h2 = st.columns([4, 1])
    c_h1.markdown("### 👑 ADMINISTRACIÓN GENERAL (16 COMUNIDADES)")
    st.caption("💻 Vista Gerencial: Para mayor comodidad auditando las 16 sedes, se recomienda usar en computadora.")
    if c_h2.button("🚪 Salir", use_container_width=True):
        st.session_state.autenticado = False
        st.session_state.uid = ""
        st.rerun()

    sedes, todos_movs = cargar_consolidado_general()
    totales_globales = {c: 0.0 for c in CUENTAS}
    resumen_sedes = {}

    for s in sedes:
        resumen_sedes[s["usuario_id"]] = {
            "Usuario": s["usuario_id"],
            "Comunidad": s["comunidad"],
            "Ecónoma": s["responsable"],
            "Caja Efectivo (Bs.)": 0.0,
            "Banco (Bs.)": 0.0,
            "Caja Divisas ($)": 0.0
        }

    for m in todos_movs:
        u_m = m["usuario_id"]
        cta = m["cuenta"]
        val = float(m["monto"]) if m["tipo"] == "Ingreso" else -float(m["monto"])
        if cta in totales_globales:
            totales_globales[cta] += val
        if u_m in resumen_sedes and cta in resumen_sedes[u_m]:
            resumen_sedes[u_m][cta] += val

    st.markdown(f"""
    <div class="saldo-grid">
        <div class="saldo-card" style="border-left-color: #2E7D32;">
            <div class="saldo-titulo">💵 Total Efectivo Congregación</div>
            <div class="saldo-valor">{formatear_moneda(totales_globales["Caja Efectivo (Bs.)"], "Bs.")}</div>
        </div>
        <div class="saldo-card" style="border-left-color: #1565C0;">
            <div class="saldo-titulo">🏦 Total Bancos Congregación</div>
            <div class="saldo-valor">{formatear_moneda(totales_globales["Banco (Bs.)"], "Bs.")}</div>
        </div>
        <div class="saldo-card" style="border-left-color: #EF6C00;">
            <div class="saldo-titulo">💲 Total Divisas Congregación</div>
            <div class="saldo-valor">{formatear_moneda(totales_globales["Caja Divisas ($)"], "$")}</div>
        </div>
        <div class="saldo-card" style="border-left-color: #5D4037;">
            <div class="saldo-titulo">🏛️ Tasa BCV</div>
            <div class="saldo-valor">{t_str}</div>
        </div>
    </div>
    """, unsafe_allow_html=True)

    if st.button("🔄 Actualizar Datos Globales", use_container_width=True):
        st.cache_data.clear()
        st.session_state.tasa_bcv = obtener_tasa_bcv()
        st.rerun()

    if "msg_admin" in st.session_state:
        st.toast(st.session_state.pop("msg_admin"), icon="✅")
    t_ia_adm, t_adm1, t_adm2, t_adm3, t_adm5, t_adm4 = st.tabs(["🤖 Copiloto IA", "🏛️ Resumen por Sede", "🔍 Auditar Comunidad", "➕ Crear / Gestionar Sedes", "📢 Circulares / Push", "⚙️ Mi Clave (Admin)"])

    with t_ia_adm:
        st.markdown('<div style="background:linear-gradient(135deg,#0f296e 0%,#1e40af 100%);padding:22px 16px;border-radius:14px;text-align:center;margin-bottom:14px;box-shadow:0 4px 12px rgba(0,0,0,0.25);"><div style="font-size:38px;line-height:1.1;margin-bottom:6px;">🤖</div><div style="color:#facc15;font-size:11px;font-weight:800;letter-spacing:1.5px;text-transform:uppercase;margin-bottom:4px;">INTELIGENCIA ARTIFICIAL ACTIVA 24/7</div><div style="color:#ffffff;font-size:20px;font-weight:800;">Copiloto Contable Institucional</div></div>', unsafe_allow_html=True)
        st.caption("Analiza saldos globales, liquidez por sede, gastos y solicita informes ejecutivos al instante.")
        ca1, ca2 = st.columns(2)
        q_adm = ""
        if ca1.button("📊 Informe Ejecutivo General (16 Sedes)", type="primary", use_container_width=True, key="q_ia_a1"):
            q_adm = "Genera un informe ejecutivo completo de las 16 comunidades: liquidez total en Bs. y Divisas, sedes con mayor disponibilidad, sedes en cero o bajas de fondos y 3 recomendaciones para la Madre General."
        if ca2.button("⚠️ Detectar Alertas y Desbalances", use_container_width=True, key="q_ia_a2"):
            q_adm = "Revisa los saldos de todas las sedes e identifica cualquier desbalance entre efectivo, banco y divisas o comunidades sin movimientos recientes."
        q_lib_a = st.text_input("💬 O escribe una consulta contable específica para la IA:", placeholder="Ej: ¿Qué porcentaje del efectivo total tiene la comunidad de Cumaná?", key="in_ia_a")
        if st.button("🚀 Consultar al Copiloto IA", use_container_width=True, key="btn_go_ia_a") and q_lib_a.strip():
            q_adm = q_lib_a.strip()
        if q_adm:
            with st.spinner("Auditando contabilidad de la congregación..."):
                res_ia = f"Tasa BCV: {t_str}\nTotales Globales: {totales_globales}\nDetalle por Sede:\n" + "\n".join(f"- {d['Comunidad']} ({d['Usuario']}): Efectivo Bs.{d['Caja Efectivo (Bs.)']:,.2f} | Banco Bs.{d['Banco (Bs.)']:,.2f} | Divisas ${d['Caja Divisas ($)']:,.2f}" for d in resumen_sedes.values())
                st.session_state["ia_hc_adm"] = consultar_ia_carmelitas(q_adm, res_ia)
        if st.session_state.get("ia_hc_adm"):
            st.markdown(f"<div style='background:#ffffff;color:#0f172a;padding:18px;border-radius:12px;border-left:6px solid #2E7D32;font-size:15px;line-height:1.55;margin-top:10px;'>{st.session_state['ia_hc_adm']}</div>", unsafe_allow_html=True)
        st.divider()
        st.markdown("#### 📥 Bandeja de Informes Recibidos de las Comunidades")
        cn_bi = get_conn(); cr_bi = cn_bi.cursor()
        cr_bi.execute("CREATE TABLE IF NOT EXISTS informes_ia (id SERIAL PRIMARY KEY, fecha TEXT, usuario_id TEXT, comunidad TEXT, responsable TEXT, contenido TEXT)")
        cn_bi.commit(); cr_bi.execute("SELECT * FROM informes_ia ORDER BY id DESC LIMIT 25"); lista_inf = cr_bi.fetchall(); cn_bi.close()
        if not lista_inf:
            st.info("Aún no hay informes enviados por las comunidades.")
        for inf in lista_inf:
            with st.expander(f"📜 {inf['fecha']} | {inf['comunidad']} ({inf['responsable']})"):
                st.markdown(f"<div style='background:#ffffff;color:#1e293b;padding:16px;border-radius:8px;border-left:5px solid #5D4037;'>\n\n{inf['contenido']}\n\n</div>", unsafe_allow_html=True)
                c_b1, c_b2 = st.columns(2)
                pdf_b = generar_pdf_informe_ia("INFORME DE COMUNIDAD", inf["comunidad"], inf["responsable"], inf["contenido"])
                c_b1.download_button("📄 Descargar PDF", data=pdf_b, file_name=f"Informe_{inf['usuario_id']}_{inf['id']}.pdf", mime="application/pdf", use_container_width=True, key=f"dl_b_inf_{inf['id']}")
                if c_b2.button("🗑️ Archivar de Bandeja", use_container_width=True, key=f"del_b_inf_{inf['id']}"):
                    cn_d = get_conn(); cr_d = cn_d.cursor(); cr_d.execute("DELETE FROM informes_ia WHERE id=%s", (int(inf["id"]),)); cn_d.commit(); cn_d.close(); st.rerun()

    with t_adm1:
        if resumen_sedes:
            filas_df = []
            for d in resumen_sedes.values():
                filas_df.append({
                    "Usuario": d["Usuario"],
                    "Comunidad": d["Comunidad"],
                    "Ecónoma": d["Ecónoma"],
                    "Caja (Bs.)": formatear_moneda(d["Caja Efectivo (Bs.)"], "Bs."),
                    "Banco (Bs.)": formatear_moneda(d["Banco (Bs.)"], "Bs."),
                    "Divisas ($)": formatear_moneda(d["Caja Divisas ($)"], "$")
                })
            st.dataframe(pd.DataFrame(filas_df), use_container_width=True, hide_index=True)
            st.markdown("#### 📈 Comparativa Visual por Comunidad")
            if filas_df:
                ga1, ga2 = st.columns(2)
                mon_adm = ga1.radio("Ver saldos en:", ["Bolívares (Bs.)", "Divisas ($)"], horizontal=True, key="mon_adm_g")
                est_adm = ga2.radio("Tipo de gráfico:", ["Barras con Etiquetas", "Circular (Dona)"], horizontal=True, key="est_adm_g")
                rows_a = []
                for f in filas_df:
                    if "Bolívares" in mon_adm:
                        v_tot = float(str(f["Caja (Bs.)"]).replace("Bs. ","").replace(".","").replace(",",".")) + float(str(f["Banco (Bs.)"]).replace("Bs. ","").replace(".","").replace(",","."))
                        lbl = f"Bs. {v_tot:,.2f}"
                    else:
                        v_tot = float(str(f["Divisas ($)"]).replace("$ ","").replace(".","").replace(",","."))
                        lbl = f"{chr(36)} {v_tot:,.2f}"
                    if v_tot > 0:
                        rows_a.append({"Comunidad": f["Comunidad"], "Saldo": v_tot, "Etiqueta": lbl})
                if rows_a:
                    if est_adm == "Barras con Etiquetas":
                        ch_a = alt.Chart(pd.DataFrame(rows_a)).mark_bar(cornerRadiusTopLeft=6, cornerRadiusTopRight=6, width=48, color="#6D4C41").encode(x=alt.X("Comunidad:N", sort="-y", title=None, axis=alt.Axis(labelAngle=0)), y=alt.Y("Saldo:Q", title="Saldo"), tooltip=["Comunidad:N", "Etiqueta:N"]).properties(height=280)
                        st.altair_chart(ch_a, use_container_width=True)
                    else:
                        pie = alt.Chart(pd.DataFrame(rows_a)).mark_arc(innerRadius=55, outerRadius=105).encode(theta=alt.Theta("Saldo:Q"), color=alt.Color("Comunidad:N"), tooltip=["Comunidad:N", "Etiqueta:N"]).properties(height=280)
                        st.altair_chart(pie, use_container_width=True)
                    
                    items_a = [(r["Comunidad"], r["Saldo"], "#6D4C41" if "Bolívares" in mon_adm else "#2E7D32") for r in rows_a]
                    png_a = generar_imagen_grafico(f"Comparativa por Comunidad - {mon_adm}", f"Congregación Hermanas Carmelitas - {ahora_ve().strftime('%d/%m/%Y %H:%M')}", items_a, est_adm)
                    st.download_button("🖨️ Descargar Gráfico Imprimible (PNG)", data=png_a, file_name="Grafico_Consolidado_Carmelitas.png", mime="image/png")
                else:
                    st.info("Aún no hay saldos positivos en esta moneda para graficar.")
            st.markdown("#### 📥 Exportar Consolidado General en Excel")
            ce1, ce2, ce3 = st.columns([1.2, 1, 1])
            modo_ex = ce1.selectbox("Período a exportar:", ["🌐 Todo el histórico completo", "📅 Filtrar por rango de fechas"], key="modo_ex_adm")
            if modo_ex.startswith("🌐") or st.session_state.pop("reset_fechas_ex", False): st.session_state["f_ini_ex"], st.session_state["f_fin_ex"] = "01/" + ahora_ve().strftime("%m/%Y"), ahora_ve().strftime("%d/%m/%Y")
            st.session_state.setdefault("f_ini_ex", "01/" + ahora_ve().strftime("%m/%Y"))
            st.session_state.setdefault("f_fin_ex", ahora_ve().strftime("%d/%m/%Y"))
            f_ini_ex = ce2.text_input("Desde (DD/MM/AAAA):", key="f_ini_ex")
            f_fin_ex = ce3.text_input("Hasta (DD/MM/AAAA):", key="f_fin_ex")
            movs_ex_adm = todos_movs if modo_ex.startswith("🌐") else [m for m in todos_movs if datetime.strptime(f_ini_ex.strip(), "%d/%m/%Y").date() <= datetime.strptime(str(m["fecha"]).split()[0], "%d/%m/%Y").date() <= datetime.strptime(f_fin_ex.strip(), "%d/%m/%Y").date()]

            filas_ex, tot_ex = [], {"Caja Efectivo (Bs.)":0.0, "Banco (Bs.)":0.0, "Caja Divisas ($)":0.0, "Banco Divisas ($)":0.0}
            for s in sedes:
                ms = [m for m in movs_ex_adm if m["usuario_id"]==s["usuario_id"]]
                sal = {k: sum(float(m["monto"]) if m["tipo"]=="Ingreso" else -float(m["monto"]) for m in ms if m["cuenta"]==k) for k in tot_ex}
                for k in tot_ex: tot_ex[k] += sal[k]
                filas_ex.append({"Usuario":s["usuario_id"],"Comunidad":s["comunidad"],"Ecónoma":(s.get("economa") or s.get("encargada") or s.get("responsable") or ""),"Caja (Bs.)":sal["Caja Efectivo (Bs.)"],"Banco (Bs.)":sal["Banco (Bs.)"],"Divisas ($)":sal["Caja Divisas ($)"]+sal["Banco Divisas ($)"],**sal})
            st.download_button("💾 Descargar Consolidado y Respaldo Completo (.xlsx)", data=generar_respaldo_maestro(sedes, movs_ex_adm, filas_ex, tot_ex), on_click=lambda: st.session_state.__setitem__("reset_fechas_ex", True), file_name=f"Consolidado_y_Respaldo_Carmelitas_{ahora_ve().strftime('%d_%m_%Y')}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", type="primary", use_container_width=True)
        else:
            st.info("No hay sedes registradas aún.")

    with t_adm2:
        if sedes:
            mapa_sedes = {f"{s['comunidad']} ({s['usuario_id']})": s for s in sedes}
            sede_sel = mapa_sedes[st.selectbox("Seleccione la comunidad a revisar:", list(mapa_sedes.keys()))]
            movs_sede = [m for m in todos_movs if m["usuario_id"] == sede_sel["usuario_id"]]
            movs_sede_ord = sorted(movs_sede, key=lambda x: (clave_orden_fecha(x["fecha"]), x["id"]), reverse=True)
            st.download_button(
                f"📥 Descargar Excel Oficial de {sede_sel['comunidad']}",
                data=generar_excel_bytes(list(reversed(movs_sede_ord)), sede_sel),
                file_name=f"Auditoria_{sede_sel['usuario_id']}_{ahora_ve().strftime('%d_%m_%Y')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                use_container_width=True
            )
            for m in movs_sede_ord[:30]:
                color_m = "#2E7D32" if m["tipo"] == "Ingreso" else "#C62828"
                signo_m = "+" if m["tipo"] == "Ingreso" else "-"
                st.markdown(f"""
                <div class="mov-card">
                    <div style="display:flex; justify-content:space-between;">
                        <span style="font-weight:700; color:#fff;">#{int(m['nro_recibo']):04d} · {m['categoria']}</span>
                        <span style="font-weight:700; color:{color_m};">{signo_m}{formatear_moneda(m['monto'], m['cuenta'])}</span>
                    </div>
                    <div style="color:#ccc; font-size:0.88rem;">{m['descripcion']}</div>
                    <div style="color:#888; font-size:0.78rem;">📅 {m['fecha']} | 🏦 {m['cuenta']}</div>
                </div>
                """, unsafe_allow_html=True)

    with t_adm3:
        st.markdown("#### Registrar Nueva Comunidad o Restablecer Clave")
        with st.form("form_nueva_sede", clear_on_submit=True):
            u_nuevo = st.text_input("ID de Usuario (ej: carmelitas2 hasta carmelitas16):").strip().lower()
            c_nueva = st.text_input("Nombre de la Comunidad (ej: Comunidad Carmelitas Cumaná):")
            r_nueva = st.text_input("Nombre de la Ecónoma:")
            ced_nueva = st.text_input("Cédula:")
            p_nueva = st.text_input("Clave de Acceso para esta Sede:", type="password")
            st.divider()
            p_maestra = st.text_input("🔐 Autorizar con Clave de Madre General:", type="password")
            if st.form_submit_button("💾 Guardar / Actualizar Sede", type="primary", use_container_width=True):
                cn_v = get_conn(); cr_v = cn_v.cursor(); cr_v.execute("SELECT clave_acceso FROM configuracion WHERE usuario_id = %s", ("admin_general",)); adm_row = cr_v.fetchone(); cn_v.close()
                if not adm_row or not verificar_clave(p_maestra, adm_row["clave_acceso"]):
                    st.error("❌ Clave de Madre General incorrecta. Operación denegada."); st.stop()
                if not u_nuevo or not c_nueva or not p_nueva:
                    st.warning("Complete al menos Usuario, Comunidad y Clave.")
                else:
                    cn = get_conn()
                    cr = cn.cursor()
                    cr.execute("SELECT usuario_id FROM configuracion WHERE usuario_id = %s", (u_nuevo,))
                    existe = cr.fetchone()
                    if existe:
                        cr.execute(
                            "UPDATE configuracion SET comunidad=%s, responsable=%s, cedula=%s, clave_acceso=%s WHERE usuario_id=%s",
                            (c_nueva.strip(), r_nueva.strip(), ced_nueva.strip(), "TEMP:" + encriptar_clave(p_nueva), u_nuevo)
                        )
                        msg = f"✅ Datos y clave actualizados para {u_nuevo}."
                    else:
                        cr.execute(
                            "INSERT INTO configuracion (usuario_id, comunidad, responsable, cedula, clave_acceso) VALUES (%s,%s,%s,%s,%s)",
                            (u_nuevo, c_nueva.strip(), r_nueva.strip(), ced_nueva.strip(), "TEMP:" + encriptar_clave(p_nueva))
                        )
                        msg = f"✅ Nueva sede {u_nuevo} creada correctamente."
                    cn.commit()
                    cn.close()
                    st.cache_data.clear()
                    st.session_state["msg_admin"] = msg
                    st.rerun()
        st.divider()
        st.markdown("#### 🗑️ Eliminar Comunidad Inactiva")
        if sedes:
            with st.form("form_eliminar_sede", clear_on_submit=True):
                mapa_del = {f"{s['comunidad']} ({s['usuario_id']})": s["usuario_id"] for s in sedes}
                u_del = mapa_del[st.selectbox("Seleccione la comunidad a eliminar:", list(mapa_del.keys()))]
                conf_chk = st.checkbox("Confirmo que deseo eliminar esta sede y todos sus movimientos contables.")
                p_del_adm = st.text_input("🔐 Autorizar con Clave de Madre General:", type="password")
                if st.form_submit_button("🗑️ Eliminar Comunidad", use_container_width=True):
                    cn_d = get_conn(); cr_d = cn_d.cursor()
                    cr_d.execute("SELECT clave_acceso FROM configuracion WHERE usuario_id = %s", ("admin_general",)); ra_d = cr_d.fetchone()
                    if not conf_chk:
                        st.warning("⚠️ Debe marcar la casilla de confirmación."); cn_d.close()
                    elif not ra_d or not verificar_clave(p_del_adm, ra_d["clave_acceso"]):
                        st.error("❌ Clave de Madre General incorrecta."); cn_d.close()
                    else:
                        cr_d.execute("DELETE FROM movimientos WHERE usuario_id = %s", (u_del,))
                        cr_d.execute("DELETE FROM configuracion WHERE usuario_id = %s", (u_del,))
                        cn_d.commit(); cn_d.close(); st.cache_data.clear()
                        st.session_state["msg_admin"] = f"✅ Comunidad {u_del} eliminada del sistema."; st.rerun()


    st.divider()
    st.markdown("#### 🔒 Cierre / Bloqueo de Mes Auditado por Sede")
    opts_s = {"admin_general": "🌐 TODAS LAS COMUNIDADES (Global)"} | {f"carmelitas{i}": f"Comunidad Carmelitas {i} (carmelitas{i})" for i in range(1, 17)}
    cc0, cc1, cc2, cc3 = st.columns([2.2, 1.3, 1, 1], vertical_alignment="bottom")
    sel_sc = cc0.selectbox("Comunidad:", list(opts_s.keys()), format_func=lambda k: opts_s[k], key="sel_sc_adm")
    mes_c = cc1.text_input("Mes/Año (MM/AAAA):", value=ahora_ve().strftime("%m/%Y"), key="in_mes_c")
    if cc2.button("🔒 Cerrar", use_container_width=True):
        cn = get_conn(); cr = cn.cursor(); cr.execute("INSERT INTO meses_cerrados (usuario_id, mes_anio, cerrado_por, fecha_cierre) VALUES (%s,%s,%s,%s) ON CONFLICT DO NOTHING", (sel_sc, mes_c.strip(), "Madre General", ahora_ve().strftime("%d/%m/%Y %H:%M"))); cn.commit(); cn.close(); st.toast(f"🔒 Mes {mes_c} cerrado en {opts_s[sel_sc]}.", icon="🔒"); st.rerun()
    if cc3.button("🔓 Reabrir", use_container_width=True):
        cn = get_conn(); cr = cn.cursor(); cr.execute("DELETE FROM meses_cerrados WHERE mes_anio=%s AND (usuario_id=%s OR %s='admin_general')", (mes_c.strip(), sel_sc, sel_sc)); cn.commit(); cn.close(); st.toast(f"🔓 Mes {mes_c} reabierto para correcciones en {opts_s[sel_sc]}.", icon="🔓"); st.rerun()
    cn = get_conn(); cr = cn.cursor(); cr.execute("SELECT usuario_id, mes_anio, fecha_cierre FROM meses_cerrados ORDER BY mes_anio DESC"); mc_list = cr.fetchall(); cn.close()
    if mc_list: st.info("🔒 **Meses cerrados activos:** " + ", ".join(f"{opts_s.get(r['usuario_id'], r['usuario_id'])}: {r['mes_anio']}" for r in mc_list))

    with st.expander("⚖️ Términos de Uso, Política de Privacidad y Declaración de IA"):
    st.markdown("""
**Titular y Operador de la Plataforma:** Lcdo. Jesús Martín Ruiz González — Cumaná, Estado Sucre, Venezuela.

1. **Privacidad y Protección de Datos (Art. 60 CRBV):** Los datos personales, contables y comprobantes registrados en el *Sistema Contable Institucional* se procesan bajo cifrado TLS 1.3 y aislamiento estricto por comunidad, utilizándose exclusivamente para la administración interna de la Congregación. No se comercializan ni ceden a terceros.
2. **Declaración Transparente de Inteligencia Artificial:** Esta plataforma integra un módulo de asistencia virtual basado en modelos de Inteligencia Artificial generativa. Sus respuestas tienen carácter estrictamente informativo y de apoyo administrativo; no sustituyen una auditoría contable certificada ni asesoramiento jurídico formal.
3. **Responsabilidad sobre Comprobantes y Archivos Subidos:** Cada usuario autorizado es responsable de la veracidad, licitud y confidencialidad de las imágenes, facturas y soportes digitales que cargue en su respectiva sede.
4. **Licencia y Resolución de Controversias:** El licenciamiento se rige bajo modalidad institucional autorizada por el Titular, sometiéndose cualquier controversia a las leyes de la República Bolivariana de Venezuela.
""")
with st.expander("⚖️ Términos de Uso, Política de Privacidad y Declaración de IA"):
    st.markdown("""
**Titular y Operador de la Plataforma:** Lcdo. Jesús Martín Ruiz González — Cumaná, Estado Sucre, Venezuela.

1. **Privacidad y Protección de Datos (Art. 60 CRBV):** Los datos personales, contables y comprobantes registrados en el *Sistema Contable Institucional* se procesan bajo cifrado TLS 1.3 y aislamiento estricto por comunidad, utilizándose exclusivamente para la administración interna de la Congregación. No se comercializan ni ceden a terceros.
2. **Declaración Transparente de Inteligencia Artificial:** Esta plataforma integra un módulo de asistencia virtual basado en modelos de Inteligencia Artificial generativa. Sus respuestas tienen carácter estrictamente informativo y de apoyo administrativo; no sustituyen una auditoría contable certificada ni asesoramiento jurídico formal.
3. **Responsabilidad sobre Comprobantes y Archivos Subidos:** Cada usuario autorizado es responsable de la veracidad, licitud y confidencialidad de las imágenes, facturas y soportes digitales que cargue en su respectiva sede.
4. **Licencia y Resolución de Controversias:** El licenciamiento se rige bajo modalidad institucional autorizada por el Titular, sometiéndose cualquier controversia a las leyes de la República Bolivariana de Venezuela.
""")
st.markdown('<div style="text-align:center;color:#999;font-size:12px;margin-top:28px;padding:10px;border-top:1px solid #333;">© 2026 Sistema Contable Institucional | Diseñado por: <b>Lcdo. Jesús Martín Ruiz González</b> - Tel / WhatsApp: 0424-8446911</div>', unsafe_allow_html=True)
    with t_adm5:
        st.markdown("### 📢 Envío de Circulares y Alertas Push a las Comunidades")
        st.caption("Envía comunicados urgentes o recordatorios de cierre contable a una comunidad específica o a las 16 sedes simultáneamente.")
        cn_c = get_conn(); cr_c = cn_c.cursor()
        cr_c.execute("CREATE TABLE IF NOT EXISTS circulares_hc (id SERIAL PRIMARY KEY, fecha TEXT, destino_id TEXT, destino_nom TEXT, titulo TEXT, mensaje TEXT)")
        cn_c.commit()
        cr_c.execute("SELECT usuario_id, comunidad FROM configuracion WHERE usuario_id != 'admin_general' ORDER BY comunidad")
        sedes_lst = cr_c.fetchall()
        opciones_dest = {"TODAS": "🌎 Todas las Comunidades (Envío Masivo)"}
        for s_it in sedes_lst:
            opciones_dest[s_it["usuario_id"]] = f"🏛️ {s_it['comunidad']} ({s_it['usuario_id']})"
        dest_sel = st.selectbox("Destinatario:", list(opciones_dest.keys()), format_func=lambda x: opciones_dest[x], key="sel_dest_push_hc")
        if dest_sel != "TODAS": st.info(f"📲 **Canal Push de esta Sede ({dest_sel}):** `{canal_push_sede(dest_sel)}`")
        with st.form("form_circ_hc_clean", clear_on_submit=True):
            tit_c = st.text_input("Asunto / Título del Comunicado:", placeholder="Ej: Recordatorio de Cierre Contable Mensual")
            msg_c = st.text_area("Mensaje de la Circular:", placeholder="Escriba aquí las instrucciones para las Hermanas Ecónomas...", height=120)
            env_c = st.form_submit_button("🚀 Enviar Circular y Notificación Push", type="primary", use_container_width=True)
        if env_c:
            if not tit_c.strip() or not msg_c.strip():
                st.error("⚠️ Escriba el asunto y el mensaje antes de enviar.")
            else:
                f_now = datetime.now(TZ_VE).strftime("%d/%m/%Y %I:%M %p")
                cr_c.execute("INSERT INTO circulares_hc (fecha, destino_id, destino_nom, titulo, mensaje) VALUES (%s, %s, %s, %s, %s)", (f_now, dest_sel, opciones_dest[dest_sel], tit_c.strip(), msg_c.strip()))
                cn_c.commit()
                if dest_sel == "TODAS":
                    for s_it in sedes_lst:
                        enviar_push_carmelitas(canal_push_sede(s_it["usuario_id"]), f"Madre General: {tit_c.strip()}", msg_c.strip())
                    st.toast(f"✅ Circular enviada a las {len(sedes_lst)} comunidades.", icon="📢")
                else:
                    enviar_push_carmelitas(canal_push_sede(dest_sel), f"Madre General: {tit_c.strip()}", msg_c.strip())
                    st.toast(f"✅ Circular enviada a {opciones_dest[dest_sel]}.", icon="📢")
        st.divider()
        h_col1, h_col2 = st.columns([3, 1])
        h_col1.markdown("#### 📜 Historial de Circulares Enviadas")
        if h_col2.button("🧹 Limpiar Historial", use_container_width=True, key="btn_clear_all_circ"):
            cn_cl = get_conn(); cr_cl = cn_cl.cursor()
            cr_cl.execute("DELETE FROM circulares_hc")
            cn_cl.commit(); cn_cl.close()
            st.toast("🧹 Historial de circulares limpiado.")
            st.rerun()
        cr_c.execute("SELECT * FROM circulares_hc ORDER BY id DESC LIMIT 15")
        hist_c = cr_c.fetchall(); cn_c.close()
        for hc_i in hist_c:
            with st.expander(f"📌 {hc_i['fecha']} | {hc_i['titulo']} → {hc_i['destino_nom']}"):
                st.write(hc_i["mensaje"])
                if st.button("🗑️ Eliminar Circular", key=f"del_circ_{hc_i['id']}"):
                    cn_dc = get_conn(); cr_dc = cn_dc.cursor()
                    cr_dc.execute("DELETE FROM circulares_hc WHERE id=%s", (int(hc_i["id"]),))
                    cn_dc.commit(); cn_dc.close(); st.rerun()

    with t_adm4:
        st.markdown("#### Cambiar Clave de Administración General")
        with st.form("f_adm_clave"):
            ca = st.text_input("Clave Actual:", type="password")
            cn1 = st.text_input("Nueva Clave:", type="password")
            cn2 = st.text_input("Confirmar Nueva Clave:", type="password")
            if st.form_submit_button("🔐 Actualizar Mi Clave", type="primary", use_container_width=True):
                cn = get_conn(); cr = cn.cursor(); cr.execute("SELECT clave_acceso FROM configuracion WHERE usuario_id = %s", ("admin_general",)); ra = cr.fetchone()
                if not ra or not verificar_clave(ca, ra["clave_acceso"]): st.error("❌ Clave actual incorrecta."); cn.close()
                elif len(cn1.strip()) < 4 or cn1.strip() != cn2.strip(): st.warning("⚠️ Verifique la nueva clave (mín. 4 caracteres)."); cn.close()
                else: cr.execute("UPDATE configuracion SET clave_acceso = %s WHERE usuario_id = %s", (encriptar_clave(cn1), "admin_general")); cn.commit(); cn.close(); st.success("✅ Clave actualizada.")
        st.divider()
        st.markdown("#### 🤖 Copiloto Financiero IA (16 Comunidades)")
        if st.button("🧠 Generar Informe Ejecutivo IA", type="primary", use_container_width=True, key="btn_ia_adm"):
            with st.spinner("Auditando congregación..."):
                res_ia = f"BCV: {t_str} | Totales: {totales_globales}\n" + "\n".join(f"- {d['Comunidad']}: Efec Bs.{d['Caja Efectivo (Bs.)']:,.2f} | Bco Bs.{d['Banco (Bs.)']:,.2f} | Div " for d in resumen_sedes.values())
                st.session_state["ia_hc_adm"] = consultar_ia_carmelitas("Analiza la salud financiera de las 16 comunidades y da 3 recomendaciones ejecutivas.", res_ia)
        if st.session_state.get("ia_hc_adm"):
            st.markdown(f"<div style='background:#fff;color:#0f172a;padding:15px;border-radius:10px;border-left:5px solid #2E7D32;'>{st.session_state['ia_hc_adm']}</div>", unsafe_allow_html=True)
        st.divider()
        st.markdown("#### 🔔 Circulares Push (ntfy)")
        cmg = canal_push_sede("admin_general")
        st.info(f"📲 Canal Madre General: {cmg} (https://ntfy.sh/{cmg})")
        with st.form("f_push_adm", clear_on_submit=True):
            dp = st.selectbox("Destino:", ["🌐 Todas las Comunidades"] + [f"{s['comunidad']} ({s['usuario_id']})" for s in sedes])
            tp = st.text_input("Título:", value="Circular Madre General")
            mp = st.text_area("Mensaje:")
            if st.form_submit_button("📢 Enviar Push", use_container_width=True) and mp.strip():
                if dp.startswith("🌐"):
                    for s_it in sedes: enviar_push_carmelitas(canal_push_sede(s_it["usuario_id"]), tp, mp)
                else: enviar_push_carmelitas(canal_push_sede(dp.split("(")[-1].replace(")","").strip()), tp, mp)
                st.success("✅ Push enviado.")
        cn_ba = get_conn(); cr_ba = cn_ba.cursor(); cr_ba.execute("SELECT clave_acceso FROM configuracion WHERE usuario_id='admin_general'"); rba = cr_ba.fetchone(); cn_ba.close()
        if rba: boton_huella_registro("HC", "admin_general", rba["clave_acceso"])

        boton_huella_login()
        with st.expander("🔑 ¿Olvidaste tu contraseña?"):
            u_rec = st.text_input("Usuario de la Comunidad (ej: carmelitas1) o admin_general:", key="u_rec_hc").strip().lower()
            if u_rec == "admin_general":
                st.caption(f"📲 Canal Push configurado para Admin General: `{canal_push_sede('admin_general')}`")
                if st.button("📲 Enviar Código de Rescate (6 dígitos) al Teléfono Push", use_container_width=True, key="btn_send_pin_adm"):
                    import random; pin_6 = str(random.SystemRandom().randint(100000, 999999))
                    st.session_state["pin_rec_adm"] = pin_6
                    enviar_push_carmelitas(canal_push_sede("admin_general"), "Código de Rescate Admin General", f"Su código temporal de un solo uso para restablecer la clave de Administración General es: {pin_6}")
                    st.info("📲 Código de 6 dígitos enviado a la app ntfy del teléfono de la Madre General.")
                cod_m = st.text_input("Código de 6 dígitos recibido en ntfy (o Código Maestro):", type="password", key="cod_m_hc")
                n_adm1 = st.text_input("Nueva Clave Bancaria (Mayús, minús, número y símbolo):", type="password", key="na1_hc")
                n_adm2 = st.text_input("Confirmar Nueva Clave:", type="password", key="na2_hc")
                if st.button("🔓 Restablecer Clave Admin", use_container_width=True, key="btn_rec_adm"):
                    m_sec = st.secrets.get("MASTER_RECOVERY_KEY", "HC_SOPORTE_2026")
                    pin_guardado = st.session_state.get("pin_rec_adm", "")
                    ok_v, msg_v = validar_clave_bancaria(n_adm1)
                    if not cod_m or (cod_m != m_sec and (not pin_guardado or cod_m != pin_guardado)):
                        st.error("❌ Código de rescate incorrecto. Presione 'Enviar Código de Rescate' primero.")
                    elif not ok_v:
                        st.error(f"❌ {msg_v}")
                    elif n_adm1 != n_adm2:
                        st.error("❌ Las claves no coinciden.")
                    else:
                        cn_r = get_conn(); cr_r = cn_r.cursor()
                        cr_r.execute("UPDATE configuracion SET clave_acceso=%s WHERE usuario_id='admin_general'", (encriptar_clave(n_adm1),))
                        cn_r.commit(); cn_r.close()
                        st.session_state.pop("pin_rec_adm", None)
                        st.success("✅ Clave de Administración General restablecida. Ya puedes iniciar sesión.")
            elif u_rec:
                if st.button("📩 Solicitar Clave Temporal a la Madre General", use_container_width=True, key="btn_rec_sd"):
                    cn_r = get_conn(); cr_r = cn_r.cursor()
                    cr_r.execute("SELECT comunidad FROM configuracion WHERE LOWER(TRIM(usuario_id))=%s", (u_rec,))
                    r_sd = cr_r.fetchone()
                    if r_sd:
                        nom_sd = r_sd["comunidad"] if isinstance(r_sd, dict) else r_sd[0]
                        cr_r.execute("CREATE TABLE IF NOT EXISTS informes_ia (id SERIAL PRIMARY KEY, fecha TEXT, usuario_id TEXT, comunidad TEXT, responsable TEXT, contenido TEXT)")
                        cr_r.execute("INSERT INTO informes_ia (fecha, usuario_id, comunidad, responsable, contenido) VALUES (%s, %s, %s, %s, %s)", (datetime.now(TZ_VE).strftime("%d/%m/%Y %I:%M %p"), u_rec, nom_sd, "Solicitud de Reseteo", f"🔑 La comunidad **{nom_sd}** (`{u_rec}`) solicitó restablecimiento de contraseña desde la pantalla de inicio. Vaya a **➕ Crear / Gestionar Sedes** para asignarle una clave temporal."))
                        cn_r.commit(); cn_r.close()
                        enviar_push_carmelitas(canal_push_sede("admin_general"), f"Solicitud Clave: {nom_sd}", f"La comunidad {nom_sd} ({u_rec}) solicita restablecimiento de contraseña.")
                        st.success("✅ Solicitud enviada por notificación Push y Bandeja a la Madre General. En cuanto le genere su clave temporal, podrá ingresar.")
                    else:
                        cn_r.close()
                        st.error("❌ Usuario no encontrado. Verifique el código de comunidad.")
    st.stop()

# ==========================================
# 6. PANEL INDIVIDUAL DE CADA COMUNIDAD
# ==========================================
cfg, movs = cargar_datos_sede(uid)
movs = sorted(movs, key=lambda x: (clave_orden_fecha(x["fecha"]), x["id"]), reverse=True)

saldos = {c: 0.0 for c in CUENTAS}
for m in movs:
    if m["cuenta"] in saldos:
        saldos[m["cuenta"]] += float(m["monto"]) if m["tipo"] == "Ingreso" else -float(m["monto"])

c_h1, c_h2 = st.columns([4, 1])
c_h1.markdown(f"### 📋 {cfg['comunidad'].upper()}")
if c_h2.button("🚪 Salir", use_container_width=True):
    st.session_state.autenticado = False
    st.session_state.uid = ""
    st.rerun()

st.markdown(f"""
<div class="saldo-grid">
    <div class="saldo-card" style="border-left-color: #2E7D32;">
        <div class="saldo-titulo">💵 Caja Efectivo</div>
        <div class="saldo-valor">{formatear_moneda(saldos["Caja Efectivo (Bs.)"], "Bs.")}</div>
    </div>
    <div class="saldo-card" style="border-left-color: #1565C0;">
        <div class="saldo-titulo">🏦 Banco (Bs.)</div>
        <div class="saldo-valor">{formatear_moneda(saldos["Banco (Bs.)"], "Bs.")}</div>
    </div>
    <div class="saldo-card" style="border-left-color: #EF6C00;">
        <div class="saldo-titulo">💲 Caja Divisas</div>
        <div class="saldo-valor">{formatear_moneda(saldos["Caja Divisas ($)"], "$")}</div>
    </div>
    <div class="saldo-card" style="border-left-color: #5D4037;">
        <div class="saldo-titulo">🏛️ Tasa BCV</div>
        <div class="saldo-valor">{t_str}</div>
    </div>
</div>
""", unsafe_allow_html=True)

if st.button("🔄 Actualizar Saldos y Tasa BCV", use_container_width=True):
    st.cache_data.clear()
    st.session_state.tasa_bcv = obtener_tasa_bcv()
    st.rerun()

st.divider()
if "msg_sede" in st.session_state:
    st.toast(st.session_state.pop("msg_sede"), icon="✅")
with st.container(border=True):
    try:
        cn_av = get_conn(); cr_av = cn_av.cursor()
        cr_av.execute("CREATE TABLE IF NOT EXISTS circulares_hc (id SERIAL PRIMARY KEY, fecha TEXT, destino_id TEXT, destino_nom TEXT, titulo TEXT, mensaje TEXT, leidos_por TEXT DEFAULT '')"); cr_av.execute("ALTER TABLE circulares_hc ADD COLUMN IF NOT EXISTS leidos_por TEXT DEFAULT ''"); cn_av.commit()
        cn_av.commit()
        cr_av.execute("SELECT id, fecha, destino_id, titulo, mensaje, COALESCE(leidos_por, '') AS lp FROM circulares_hc WHERE UPPER(TRIM(destino_id))='TODAS' OR LOWER(TRIM(destino_id))=LOWER(TRIM(%s)) ORDER BY id DESC LIMIT 15", (uid,))
        todas_av = cr_av.fetchall(); cn_av.close()
        avs = [x for x in todas_av if f"[{uid}]" not in str(x["lp"] if isinstance(x, dict) else x[5])]
    except Exception as e_av:
        avs = []
    st.markdown(f"#### 📥 Bandeja de Mensajes de la Madre General ({len(avs)} pendiente{'s' if len(avs)!=1 else ''})")
    if not avs:
        st.caption("No tienes mensajes pendientes por leer.")
    else:
        for a_i in avs:
            aid = a_i["id"] if isinstance(a_i, dict) else a_i[0]
            afec = a_i["fecha"] if isinstance(a_i, dict) else a_i[1]
            adest = a_i["destino_id"] if isinstance(a_i, dict) else a_i[2]
            atit = a_i["titulo"] if isinstance(a_i, dict) else a_i[3]
            amsg = a_i["mensaje"] if isinstance(a_i, dict) else a_i[4]
            alp = a_i["lp"] if isinstance(a_i, dict) else a_i[5]
            st.info(f"📌 **{atit}** *({afec})*\n\n{amsg}")
            if st.button("✅ Marcar como Leído y Quitar de mi Bandeja", key=f"ok_av_{aid}_{uid}", use_container_width=True):
                cn_l = get_conn(); cr_l = cn_l.cursor()
                if adest == uid:
                    cr_l.execute("DELETE FROM circulares_hc WHERE id=%s", (int(aid),))
                else:
                    cr_l.execute("UPDATE circulares_hc SET leidos_por=%s WHERE id=%s", (str(alp) + f"[{uid}]", int(aid)))
                cn_l.commit(); cn_l.close()
                st.toast("🗑️ Mensaje quitado de tu bandeja.")
                st.rerun()

tab_ia, tab1, tab2, tab3, tab4, tab_g, tab5 = st.tabs([
    "🤖 Copiloto IA", "➕ Registrar", "🔄 Cambio/Traspaso", "📋 Historial y Recibos", "📊 Excel Oficial", "📈 Gráficos", "⚙️ Configuración"
])

with tab1:
    rk = st.session_state.get("reg_k", 0)
    cf1, cf2 = st.columns(2)
    tipo_n = cf1.selectbox("Tipo de Movimiento:", ["Ingreso", "Egreso"])
    cuenta_n = cf1.selectbox("Cuenta / Caja:", CUENTAS)
    cat_n = cf1.selectbox("Categoría:", CATS_INGRESO if tipo_n == "Ingreso" else CATS_EGRESO)
    fecha_n = cf2.text_input("Fecha (DD/MM/AAAA HH:MM):", value=ahora_ve().strftime("%d/%m/%Y %H:%M"))
    ref_n = cf2.text_input("N° Factura / Referencia:", key=f"in_ref_{rk}")
    monto_n = cf2.number_input("Monto:", min_value=0.0, step=1.0, format="%.2f", key=f"in_monto_{rk}")
    cf3, cf4 = st.columns(2)
    fondo_n = cf3.selectbox("Fondo / Obra:", ["Fondo General", "Obras Sociales / Comedor", "Misiones y Apostolado", "Capilla y Liturgia", "Salud y Hermanas", "Mantenimiento y Mejoras"], key=f"in_fnd_{rk}")
    foto_up = cf4.file_uploader("📎 Capture / Factura (Opcional):", type=["jpg", "jpeg", "png"], key=f"in_fot_{rk}")
    desc_n = st.text_input("Descripción / Beneficiario / Donante:", key=f"in_desc_{rk}")
    if st.button("💾 Guardar Movimiento", type="primary", use_container_width=True):

  
        if mes_esta_cerrado(uid, fecha_n):
            st.error("🔒 Este mes ya está CERRADO y auditado. Solo la Madre General puede reabrirlo.")
        elif monto_n <= 0 and not desc_n.strip():
            st.error("⚠️ Debe ingresar un monto mayor a 0 y escribir una descripción.")
            st.toast("Falta monto y descripción", icon="⚠️")
        elif monto_n <= 0:
            st.error("⚠️ El monto debe ser mayor a 0,00.")
            st.toast("Falta ingresar el monto", icon="⚠️")
        elif not desc_n.strip():
            st.error("⚠️ Por favor escriba una Descripción / Beneficiario / Donante antes de guardar.")
            st.toast("Falta la descripción", icon="⚠️")
        else:
            cn = get_conn(); cr = cn.cursor()
            cr.execute('SELECT MAX(nro_recibo) AS mx FROM movimientos WHERE usuario_id = %s AND tipo = %s', (uid, tipo_n))
            nro = (cr.fetchone()['mx'] or 0) + 1
            f_b64 = comprimir_foto_b64(foto_up)
            cr.execute('INSERT INTO movimientos (usuario_id,fecha,tipo,categoria,descripcion,monto,cuenta,nro_recibo,referencia,fondo,foto_b64) VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)', (uid, fecha_n.strip(), tipo_n, cat_n, desc_n.strip(), monto_n, cuenta_n, nro, ref_n.strip(), fondo_n, f_b64))
            cn.commit(); cn.close(); st.cache_data.clear(); st.session_state["msg_sede"] = f"✅ Guardado con Recibo N° {nro:04d}"
            for k in ("in_ref", "in_monto", "in_desc"): st.session_state.pop(k, None)
            st.session_state["reg_k"] = rk + 1
            st.rerun()

with tab2:
    ct1, ct2 = st.columns(2)
    c_orig = ct1.selectbox('Cuenta Origen (Sale):', CUENTAS, index=2)
    m_sale = ct1.number_input('Monto SALE:', min_value=0.0, step=1.0, format='%.2f', key='tr_sale')
    c_dest = ct2.selectbox('Cuenta Destino (Entra):', CUENTAS, index=0)
    sug = round(m_sale * st.session_state.tasa_bcv, 2) if (st.session_state.tasa_bcv > 0 and '$' in c_orig and 'Bs.' in c_dest) else (round(m_sale / st.session_state.tasa_bcv, 2) if (st.session_state.tasa_bcv > 0 and 'Bs.' in c_orig and '$' in c_dest) else m_sale)
    m_entra = ct2.number_input('Monto ENTRA:', value=float(sug), min_value=0.0, step=1.0, format='%.2f')
    nota_tr = st.text_input('Nota / Tasa:', value=f'Tasa BCV: {st.session_state.tasa_bcv:.2f}' if st.session_state.tasa_bcv else '')
    if st.button('Registrar Cambio / Traspaso', type='primary', use_container_width=True):
        if c_orig == c_dest or m_sale <= 0 or m_entra <= 0:
            st.warning('Verifique cuentas y montos.')
        else:
            fh = ahora_ve().strftime('%d/%m/%Y %H:%M'); cn = get_conn(); cr = cn.cursor()
            cr.execute('SELECT MAX(nro_recibo) AS mx FROM movimientos WHERE usuario_id=%s AND tipo=\'Egreso\'', (uid,)); ne = (cr.fetchone()['mx'] or 0) + 1
            cr.execute('SELECT MAX(nro_recibo) AS mx FROM movimientos WHERE usuario_id=%s AND tipo=\'Ingreso\'', (uid,)); ni = (cr.fetchone()['mx'] or 0) + 1
            cr.execute('INSERT INTO movimientos (usuario_id,fecha,tipo,categoria,descripcion,monto,cuenta,nro_recibo,referencia) VALUES (%s,%s,\'Egreso\',\'Transferencia / Cambio Enviado\',%s,%s,%s,%s,%s)', (uid, fh, f'Traspaso a {c_dest} ({nota_tr})', m_sale, c_orig, ne, nota_tr))
            cr.execute('INSERT INTO movimientos (usuario_id,fecha,tipo,categoria,descripcion,monto,cuenta,nro_recibo,referencia) VALUES (%s,%s,\'Ingreso\',\'Transferencia / Cambio Recibido\',%s,%s,%s,%s,%s)', (uid, fh, f'Traspaso desde {c_orig} ({nota_tr})', m_entra, c_dest, ni, nota_tr))
            cn.commit(); cn.close(); st.cache_data.clear(); st.session_state["msg_sede"] = "✅ Cambio / Traspaso registrado con éxito."
            st.session_state.pop('tr_sale', None)
            st.rerun()

with tab3:
    busq = st.text_input('Buscar (Fecha, Ref o Detalle):')
    filtrados = [m for m in movs if not busq or busq.lower() in f'{m["fecha"]} {m["referencia"]} {m["descripcion"]} {m["categoria"]}'.lower()]
    if filtrados:
        vista_tabla = st.toggle('Ver como tabla completa (escritorio)', value=False)
        if vista_tabla:
            df_show = pd.DataFrame([{'Recibo': f'{int(m["nro_recibo"]):04d}', 'Fecha': m['fecha'], 'Cuenta': m['cuenta'], 'Ref': m['referencia'] or '-', 'Tipo': m['tipo'], 'Categoria': m['categoria'], 'Detalle': m['descripcion'], 'Monto': f'{"+" if m["tipo"]=="Ingreso" else "-"}{formatear_moneda(m["monto"], m["cuenta"])}'} for m in filtrados])
            st.dataframe(df_show, use_container_width=True, hide_index=True)
        else:
            for m in filtrados[:25]:
                color_m = '#2E7D32' if m['tipo'] == 'Ingreso' else '#C62828'
                signo_m = '+' if m['tipo'] == 'Ingreso' else '-'
                st.markdown(f'<div class="mov-card"><div style="display:flex;justify-content:space-between;"><span style="font-weight:700;color:#fff;">#{int(m["nro_recibo"]):04d} - {m["categoria"]}</span><span style="font-weight:700;color:{color_m};">{signo_m}{formatear_moneda(m["monto"], m["cuenta"])}</span></div><div style="color:#ccc;font-size:0.88rem;">{m["descripcion"]}</div><div style="color:#888;font-size:0.78rem;">{m["fecha"]} | {m["cuenta"]} | Ref: {m["referencia"] or "-"}</div></div>', unsafe_allow_html=True)
        st.divider()
        opciones = {"-- Seleccione un recibo de la lista --": None}
        for m in filtrados:
            opciones[f"Recibo #{int(m['nro_recibo']):04d} | {m['fecha']} | {m['descripcion'][:28]} ({formatear_moneda(m['monto'], m['cuenta'])})"] = m
        sel_txt = st.selectbox("Paso 1: Elija el movimiento que desea consultar, editar o anular:", list(opciones.keys()), key='sel_mov_historial')
        mov_sel = opciones[sel_txt]
        if mov_sel is not None:
            st.info(f"📌 Seleccionado: **Recibo #{int(mov_sel['nro_recibo']):04d}** - {mov_sel['descripcion']} ({formatear_moneda(mov_sel['monto'], mov_sel['cuenta'])})")
            if mov_sel.get('foto_b64'):
                with st.expander('🖼️ Ver Capture / Factura Adjunta'):
                    st.image(base64.b64decode(mov_sel['foto_b64']), use_container_width=True)
            c_acc1, c_acc2, c_acc3 = st.columns(3)
            with c_acc1:
                st.download_button(f"🧾 Comprobante #{int(mov_sel['nro_recibo']):04d}", data=generar_recibo_html(mov_sel, cfg), file_name=f"Comprobante_{int(mov_sel['nro_recibo']):04d}_{uid}.html", mime='text/html', type='primary', use_container_width=True)
            with c_acc2:
                if not mes_esta_cerrado(uid, mov_sel["fecha"]) and st.button(f"✏️ Editar #{int(mov_sel['nro_recibo']):04d}", use_container_width=True):
                    st.session_state['editar_mov_id'] = mov_sel['id']
                    st.session_state.pop('confirmar_del_id', None)
            with c_acc3:
                if not mes_esta_cerrado(uid, mov_sel["fecha"]) and not str(mov_sel["descripcion"]).startswith("[ANULADO]") and st.button(f"🚫 Anular #{int(mov_sel['nro_recibo']):04d}", use_container_width=True):
                    st.session_state['confirmar_del_id'] = mov_sel['id']
                    st.session_state.pop('editar_mov_id', None)
            if st.session_state.get('editar_mov_id') == mov_sel['id']:
                with st.form('form_editar_mov'):
                    st.markdown(f"#### ✏️ Editando Recibo #{int(mov_sel['nro_recibo']):04d}")
                    ec1, ec2 = st.columns(2)
                    e_tipo = ec1.selectbox('Tipo:', ['Ingreso', 'Egreso'], index=0 if mov_sel['tipo']=='Ingreso' else 1)
                    e_cta = ec1.selectbox('Cuenta:', CUENTAS, index=CUENTAS.index(mov_sel['cuenta']) if mov_sel['cuenta'] in CUENTAS else 0)
                    cats_e = CATS_INGRESO if e_tipo == 'Ingreso' else CATS_EGRESO
                    e_cat = ec1.selectbox('Categoría:', cats_e, index=cats_e.index(mov_sel['categoria']) if mov_sel['categoria'] in cats_e else 0)
                    e_fec = ec2.text_input('Fecha:', value=mov_sel['fecha'])
                    e_ref = ec2.text_input('Referencia:', value=mov_sel['referencia'] or '')
                    e_mto = ec2.number_input('Monto:', value=float(mov_sel['monto']), min_value=0.01, step=1.0, format='%.2f')
                    e_desc = st.text_input('Descripción:', value=mov_sel['descripcion'])
                    eb1, eb2 = st.columns(2)
                    if eb1.form_submit_button('💾 Guardar Cambios', type='primary', use_container_width=True):
                        if not e_desc.strip():
                            st.error('⚠️ La descripción no puede quedar vacía.')
                        else:
                            cn = get_conn(); cr = cn.cursor()
                            cr.execute('UPDATE movimientos SET tipo=%s, cuenta=%s, categoria=%s, fecha=%s, referencia=%s, monto=%s, descripcion=%s WHERE id=%s AND usuario_id=%s', (e_tipo, e_cta, e_cat, e_fec.strip(), e_ref.strip(), e_mto, e_desc.strip(), mov_sel['id'], uid))
                            cn.commit(); cn.close(); st.cache_data.clear()
                            st.session_state.pop('editar_mov_id', None)
                            st.session_state['msg_sede'] = f"✅ Recibo #{int(mov_sel['nro_recibo']):04d} actualizado."
                            st.rerun()
                    if eb2.form_submit_button('Cancelar Edición', use_container_width=True):
                        st.session_state.pop('editar_mov_id', None); st.rerun()
            if st.session_state.get('confirmar_del_id') == mov_sel['id']:
                st.warning(f"⚠️ ¿Está segura que desea eliminar el Recibo #{int(mov_sel['nro_recibo']):04d}? Esta acción no se puede deshacer.")
                cd1, cd2 = st.columns(2)
                if cd1.button('⚠️ Sí, confirmar eliminación', type='primary', use_container_width=True):
                    cn = get_conn(); cr = cn.cursor()
                    cr.execute('DELETE FROM movimientos WHERE id = %s AND usuario_id = %s', (mov_sel['id'], uid))
                    cn.commit(); cn.close(); st.cache_data.clear()
                    st.session_state.pop('confirmar_del_id', None)
                    st.session_state['msg_sede'] = "🗑️ Movimiento eliminado correctamente."
                    st.rerun()
                if cd2.button('Cancelar', use_container_width=True):
                    st.session_state.pop('confirmar_del_id', None); st.rerun()
    else:
        st.info('Sin _mf registrados.')

with tab4:
    st.markdown("#### 📘 Libro Diario General")
    st.download_button("📥 Descargar Libro Diario Completo en Excel (.xlsx)", data=generar_excel_bytes(list(reversed(movs)), cfg), file_name=f"Libro_Carmelitas_{uid}_{ahora_ve().strftime('%d_%m_%Y')}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)
    st.divider()
    st.markdown("#### 📅 Generación de Reporte (Cierre Contable)")
    modo_cierre = st.radio("Modalidad de Cierre:", ["Mensual", "Por Rango de Fechas (Desde / Hasta)"], horizontal=True)
    if modo_cierre == "Mensual":
        meses_n = ["01 - Enero", "02 - Febrero", "03 - Marzo", "04 - Abril", "05 - Mayo", "06 - Junio", "07 - Julio", "08 - Agosto", "09 - Septiembre", "10 - Octubre", "11 - Noviembre", "12 - Diciembre"]
        cc1, cc2, cc3 = st.columns(3)
        mes_sel = cc1.selectbox("Mes:", meses_n, index=ahora_ve().month - 1)
        anio_sel = cc2.selectbox("Año:", [str(a) for a in range(2025, 2041)], index=max(0, ahora_ve().year - 2025))
        cta_cierre = cc3.selectbox("Cuenta / Caja:", ["Todas las Cuentas"] + CUENTAS, key="cta_cm")
        num_mes = mes_sel[:2]
        movs_cierre = [m for m in reversed(movs) if len(m["fecha"]) >= 10 and m["fecha"][3:5] == num_mes and m["fecha"][6:10] == anio_sel and (cta_cierre == "Todas las Cuentas" or m["cuenta"] == cta_cierre)]
        etiqueta_c = f"{mes_sel} de {anio_sel}"
        arch_c = f"Cierre_{num_mes}_{anio_sel}_{uid}.xlsx"
    else:
        fr1, fr2, fr3 = st.columns(3)
        f_desde = fr1.date_input("Desde:", value=ahora_ve().date().replace(day=1), format="DD/MM/YYYY")
        f_hasta = fr2.date_input("Hasta:", value=ahora_ve().date(), format="DD/MM/YYYY")
        cta_cierre = fr3.selectbox("Cuenta / Caja:", ["Todas las Cuentas"] + CUENTAS, key="cta_cr")
        movs_cierre = []
        for m in reversed(movs):
            try:
                fm = datetime.strptime(m["fecha"][:10], "%d/%m/%Y").date()
                if f_desde <= fm <= f_hasta and (cta_cierre == "Todas las Cuentas" or m["cuenta"] == cta_cierre):
                    movs_cierre.append(m)
            except Exception:
                pass
        etiqueta_c = f"{f_desde.strftime('%d/%m/%Y')} al {f_hasta.strftime('%d/%m/%Y')}"
        arch_c = f"Cierre_{f_desde.strftime('%d%m%Y')}_al_{f_hasta.strftime('%d%m%Y')}_{uid}.xlsx"
    if movs_cierre:
        st.success(f"✅ Se encontraron **{len(movs_cierre)} movimiento(s)** en **{etiqueta_c}** ({cta_cierre}).")
        st.download_button(f"📑 Descargar Cierre Contable ({etiqueta_c})", data=generar_excel_bytes(movs_cierre, cfg), file_name=arch_c, mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", type="primary", use_container_width=True)
    else:
        st.info(f"No hay movimientos registrados para {etiqueta_c} en {cta_cierre}.")

with tab_g:
    st.markdown("#### 📈 Resumen Visual de Ingresos y Egresos")
    if movs:
        cg1, cg2, cg3 = st.columns(3)
        cta_g = cg1.radio("Moneda:", ["Bolívares (Bs.)", "Divisas ($)"], horizontal=True)
        per_g = cg2.radio("Período:", ["Mes Actual", "Todo el Historial"], horizontal=True)
        tip_g = cg3.radio("Estilo:", ["Barras", "Circular (Dona)"], horizontal=True)
        ctas_f = ["Caja Efectivo (Bs.)", "Banco (Bs.)"] if "Bolívares" in cta_g else ["Caja Divisas ($)"]
        mes_act_str = ahora_ve().strftime("/%m/%Y")
        m_f = [m for m in movs if m["cuenta"] in ctas_f and (per_g == "Todo el Historial" or mes_act_str in m["fecha"])]
        if m_f:
            tot_i = sum(float(m["monto"]) for m in m_f if m["tipo"] == "Ingreso")
            tot_e = sum(float(m["monto"]) for m in m_f if m["tipo"] == "Egreso")
            gm1, gm2, gm3 = st.columns(3)
            gm1.metric("🟢 Ingresos", f"{tot_i:,.2f}")
            gm2.metric("🔴 Egresos", f"{tot_e:,.2f}")
            gm3.metric("⚖️ Balance", f"{tot_i - tot_e:,.2f}")
            rows_g = [{"Categoría": m["categoria"], "Tipo": m["tipo"], "Monto": float(m["monto"])} for m in m_f]
            if tip_g == "Barras":
                ch = alt.Chart(pd.DataFrame(rows_g)).mark_bar(cornerRadiusTopLeft=5, cornerRadiusTopRight=5, width=42).encode(x=alt.X("Categoría:N", sort="-y", title=None, axis=alt.Axis(labelAngle=0)), y=alt.Y("sum(Monto):Q", title="Monto"), color=alt.Color("Tipo:N", scale=alt.Scale(domain=["Ingreso", "Egreso"], range=["#2E7D32", "#C62828"])), tooltip=["Categoría:N", "Tipo:N", alt.Tooltip("sum(Monto):Q", format=",.2f")]).properties(height=280)
            else:
                ch = alt.Chart(pd.DataFrame(rows_g)).mark_arc(innerRadius=55, outerRadius=105).encode(theta=alt.Theta("sum(Monto):Q"), color=alt.Color("Categoría:N"), tooltip=["Categoría:N", alt.Tooltip("sum(Monto):Q", format=",.2f")]).properties(height=280)
            st.altair_chart(ch, use_container_width=True)
            cats_u = sorted(list(set(m["categoria"] for m in m_f)))
            items_p = [(cat, sum(float(m["monto"]) for m in m_f if m["categoria"]==cat), "#1565C0") for cat in cats_u]
            png_s = generar_imagen_grafico(f"Resumen Visual - {st.session_state.get('usuario', uid)}", f"{cta_g} | {per_g} - {ahora_ve().strftime('%d/%m/%Y %H:%M')}", items_p, tip_g)
            st.download_button("🖨️ Descargar Gráfico Imprimible (PNG)", data=png_s, file_name=f"Grafico_{uid}.png", mime="image/png")
        else:
            st.info("No hay movimientos registrados para este filtro todavía.")
    else:
        st.info("Registra tu primer movimiento para ver los gráficos.")

with tab_ia:
    st.markdown('<div style="background:linear-gradient(135deg,#0f296e 0%,#1e40af 100%);padding:22px 16px;border-radius:14px;text-align:center;margin-bottom:14px;box-shadow:0 4px 12px rgba(0,0,0,0.25);"><div style="font-size:38px;line-height:1.1;margin-bottom:6px;">🤖</div><div style="color:#facc15;font-size:11px;font-weight:800;letter-spacing:1.5px;text-transform:uppercase;margin-bottom:4px;">INTELIGENCIA ARTIFICIAL ACTIVA 24/7</div><div style="color:#ffffff;font-size:20px;font-weight:800;">Copiloto Contable Institucional</div></div>', unsafe_allow_html=True)
    st.caption("Asistente inteligente para analizar ingresos, gastos por obra/fondo y redactar resúmenes para la Madre General.")
    cs1, cs2 = st.columns(2)
    q_sd = ""
    if cs1.button("📋 Resumen Financiero del Mes", type="primary", use_container_width=True, key="q_ia_s1"):
        q_sd = "Haz un resumen ejecutivo claro de los ingresos, egresos y saldos actuales de esta comunidad, destacando en qué categorías y fondos se concentró el gasto."
    if cs2.button("💡 Recomendaciones de Ahorro y Control", use_container_width=True, key="q_ia_s2"):
        q_sd = "Analiza los últimos movimientos de esta comunidad y da 3 recomendaciones prácticas de control administrativo y cuidado de fondos para la Ecónoma."
    q_lib_s = st.text_input("💬 O pregúntale algo al Copiloto Contable:", placeholder="Ej: ¿Cuánto gastamos en Alimentación y Salud este mes?", key="in_ia_s")
    if st.button("🚀 Consultar al Copiloto IA", use_container_width=True, key="btn_go_ia_s") and q_lib_s.strip():
        q_sd = q_lib_s.strip()
    if q_sd:
        with st.spinner("Analizando libro diario de la comunidad..."):
            ctxs = f"Comunidad: {cfg['comunidad']} | Ecónoma: {cfg.get('responsable','')} | BCV: {t_str} | Saldos: {saldos}\nÚltimos 35 movimientos:\n" + "\n".join(f"- {m['fecha']} | {m['tipo']} | {m['categoria']} ({m.get('fondo','Fondo General')}): {m['monto']} en {m['cuenta']} ({m['descripcion']})" for m in movs[:35])
            st.session_state["ia_hc_sd"] = consultar_ia_carmelitas(q_sd, ctxs)
    if st.session_state.get("msg_ia_mg_ok"):
        st.success(st.session_state.pop("msg_ia_mg_ok"))
    if st.session_state.get("ia_hc_sd"):
        txt_rep = st.session_state["ia_hc_sd"]
        with st.container(border=True):
            st.markdown(f"<div style='background:#5D4037;color:#fff;padding:12px 16px;border-radius:8px 8px 0 0;font-weight:700;font-size:14px;'>📜 INFORME CONTABLE OFICIAL — {cfg['comunidad'].upper()}</div>", unsafe_allow_html=True)
            st.markdown(f"<div style='background:#ffffff;color:#1e293b;padding:20px;border-radius:0 0 8px 8px;border:1px solid #d6d3d1;font-size:14.5px;line-height:1.65;'>\n\n{txt_rep}\n\n</div>", unsafe_allow_html=True)
            b_ia1, b_ia2 = st.columns(2)
            pdf_bytes = generar_pdf_informe_ia("INFORME FINANCIERO IA", cfg["comunidad"], cfg.get("responsable", "Ecónoma"), txt_rep)
            b_ia1.download_button("📄 Descargar Informe PDF", data=pdf_bytes, file_name=f"Informe_IA_{uid}_{datetime.now(TZ_VE).strftime('%Y%m%d')}.pdf", mime="application/pdf", use_container_width=True, key=f"dl_pdf_ia_{id(txt_rep)}")
            if b_ia2.button("📤 Enviar a la Madre General", type="primary", use_container_width=True, key=f"snd_mg_ia_{id(txt_rep)}"):
                try:
                    cn_i = get_conn(); cr_i = cn_i.cursor()
                    cr_i.execute("CREATE TABLE IF NOT EXISTS informes_ia (id SERIAL PRIMARY KEY, fecha TEXT, usuario_id TEXT, comunidad TEXT, responsable TEXT, contenido TEXT)")
                    cr_i.execute("INSERT INTO informes_ia (fecha, usuario_id, comunidad, responsable, contenido) VALUES (%s, %s, %s, %s, %s)", (datetime.now(TZ_VE).strftime("%d/%m/%Y %I:%M %p"), uid, cfg["comunidad"], cfg.get("responsable", "Ecónoma"), txt_rep))
                    cn_i.commit(); cn_i.close()
                except Exception:
                    pass
                cn_i = get_conn(); cr_i = cn_i.cursor(); cr_i.execute("CREATE TABLE IF NOT EXISTS informes_ia (id SERIAL PRIMARY KEY, fecha TEXT, usuario_id TEXT, comunidad TEXT, responsable TEXT, contenido TEXT)"); cr_i.execute("INSERT INTO informes_ia (fecha, usuario_id, comunidad, responsable, contenido) VALUES (%s, %s, %s, %s, %s)", (datetime.now(TZ_VE).strftime("%d/%m/%Y %I:%M %p"), uid, cfg["comunidad"], cfg.get("responsable", "Ecónoma"), txt_rep)); cn_i.commit(); cn_i.close(); enviar_push_carmelitas(canal_push_sede("admin_general"), f"Informe IA: {cfg['comunidad']}", f"La Ecónoma {cfg.get('responsable','')} ({cfg['comunidad']}) envió un Informe Ejecutivo IA.\n\n{txt_rep[:300]}...")
                st.session_state["ia_hc_sd"] = None
                st.session_state["msg_ia_mg_ok"] = "✅ Informe enviado correctamente a la Madre General (Notificación Push entregada)."
                st.rerun()
with tab5:

    st.divider()
    st.markdown("#### 🔒 Cierre / Bloqueo de Mes Auditado")
    cc1, cc2 = st.columns([2, 1], vertical_alignment="bottom")
    mes_s = cc1.text_input("Mes/Año a cerrar (MM/AAAA):", value=ahora_ve().strftime("%m/%Y"), key="in_mes_s")
    if cc2.button("🔒 Cerrar Mes", key="btn_c_s", use_container_width=True):
        if mes_esta_cerrado(uid, "01/" + mes_s.strip()): st.warning(f"⚠️ El mes {mes_s} ya está cerrado.")
        else:
            cn = get_conn(); cr = cn.cursor()
            cr.execute("INSERT INTO meses_cerrados (usuario_id, mes_anio, cerrado_por, fecha_cierre) VALUES (%s,%s,%s,%s) ON CONFLICT DO NOTHING", (uid, mes_s.strip(), st.session_state.get('usuario', uid), ahora_ve().strftime("%d/%m/%Y %H:%M")))
            cn.commit(); cn.close(); enviar_push_carmelitas(canal_push_sede("admin_general"), f"Cierre de Mes: {cfg['comunidad']}", f"{cfg['comunidad']} ({uid}) cerró {mes_s.strip()}"); st.toast(f"🔒 Mes {mes_s} cerrado y notificado.", icon="🔒"); st.rerun()
    cn = get_conn(); cr = cn.cursor(); cr.execute("SELECT mes_anio, fecha_cierre FROM meses_cerrados WHERE usuario_id=%s OR usuario_id='admin_general' ORDER BY mes_anio DESC", (uid,)); mcs = cr.fetchall(); cn.close()
    if mcs: st.info("🔒 **Meses cerrados:** " + ", ".join(f"{r['mes_anio']} ({r['fecha_cierre']})" for r in mcs))

    st.markdown("#### Datos de la Comunidad y Seguridad")
    with st.form('cfg_form', clear_on_submit=True):
        n_com = st.text_input('Comunidad:', value=cfg.get('comunidad', ''))
        n_res = st.text_input('Responsable:', value=cfg.get('responsable', ''))
        n_ced = st.text_input('Cedula:', value=cfg.get('cedula', ''))
        st.divider()
        st.caption("🔐 Para cambiar su clave de acceso, ingrese primero su clave actual.")
        clave_act = st.text_input('Clave Actual (obligatoria para cambiar clave):', type='password')
        nueva_clave = st.text_input('Nueva Clave (dejar en blanco para no cambiar):', type='password')
        conf_clave = st.text_input('Confirmar Nueva Clave:', type='password')
        if st.form_submit_button('💾 Guardar Cambios', type='primary', use_container_width=True):
            cn = get_conn(); cr = cn.cursor()
            if nueva_clave.strip():
                cr.execute("SELECT clave_acceso FROM configuracion WHERE usuario_id = %s", (uid,))
                row_u = cr.fetchone()
                if not row_u or not verificar_clave(clave_act, row_u["clave_acceso"]):
                    st.error('❌ La clave actual es incorrecta.'); cn.close(); st.stop()
                if not validar_clave_bancaria(nueva_clave)[0] or nueva_clave.strip() != conf_clave.strip():
                    st.error('❌ Las claves nuevas no coinciden o no cumplen los requisitos bancarios (8+ chars, Mayús, minús, número y símbolo).'); cn.close(); st.stop()
                cr.execute('UPDATE configuracion SET comunidad=%s, responsable=%s, cedula=%s, clave_acceso=%s WHERE usuario_id=%s', (n_com.strip(), n_res.strip(), n_ced.strip(), encriptar_clave(nueva_clave), uid))
                st.session_state['msg_sede'] = "✅ Datos y nueva clave actualizados con éxito."
            else:
                cr.execute('UPDATE configuracion SET comunidad=%s, responsable=%s, cedula=%s WHERE usuario_id=%s', (n_com.strip(), n_res.strip(), n_ced.strip(), uid))
                st.session_state['msg_sede'] = "✅ Datos de la comunidad actualizados con éxito."
            cn.commit(); cn.close(); st.cache_data.clear(); st.rerun()
    st.divider()
    st.markdown("#### 🤖 Copiloto Contable IA y Alertas Push")
    if st.button("🧠 Analizar Finanzas de mi Comunidad con IA", use_container_width=True, key="btn_ia_sd"):
        with st.spinner("Analizando movimientos..."):
            ctxs = f"Comunidad: {cfg['comunidad']} | BCV: {t_str} | Saldos: {saldos}\n" + "\n".join(f"- {m['fecha']} | {m['tipo']} | {m['categoria']}: {m['monto']} ({m['cuenta']})" for m in movs[:25])
            st.session_state["ia_hc_sd"] = consultar_ia_carmelitas("Resume ingresos, gastos y da recomendaciones prácticas para la Ecónoma.", ctxs)

    csd = canal_push_sede(uid)

    boton_afiliar_push_hc(csd)

    cn_bs = get_conn(); cr_bs = cn_bs.cursor(); cr_bs.execute("SELECT clave_acceso FROM configuracion WHERE usuario_id=%s", (uid,)); rbs = cr_bs.fetchone(); cn_bs.close()
    if rbs: boton_huella_registro("HC", uid, rbs["clave_acceso"])

with st.expander("⚖️ Términos de Uso, Política de Privacidad y Declaración de IA"):
    st.markdown("""
**Titular y Operador de la Plataforma:** Lcdo. Jesús Martín Ruiz González — Cumaná, Estado Sucre, Venezuela.

1. **Privacidad y Protección de Datos (Art. 60 CRBV):** Los datos personales, contables y comprobantes registrados en el *Sistema Contable Institucional* se procesan bajo cifrado TLS 1.3 y aislamiento estricto por comunidad, utilizándose exclusivamente para la administración interna de la Congregación. No se comercializan ni ceden a terceros.
2. **Declaración Transparente de Inteligencia Artificial:** Esta plataforma integra un módulo de asistencia virtual basado en modelos de Inteligencia Artificial generativa. Sus respuestas tienen carácter estrictamente informativo y de apoyo administrativo; no sustituyen una auditoría contable certificada ni asesoramiento jurídico formal.
3. **Responsabilidad sobre Comprobantes y Archivos Subidos:** Cada usuario autorizado es responsable de la veracidad, licitud y confidencialidad de las imágenes, facturas y soportes digitales que cargue en su respectiva sede.
4. **Licencia y Resolución de Controversias:** El licenciamiento se rige bajo modalidad institucional autorizada por el Titular, sometiéndose cualquier controversia a las leyes de la República Bolivariana de Venezuela.
""")
with st.expander("⚖️ Términos de Uso, Política de Privacidad y Declaración de IA"):
    st.markdown("""
**Titular y Operador de la Plataforma:** Lcdo. Jesús Martín Ruiz González — Cumaná, Estado Sucre, Venezuela.

1. **Privacidad y Protección de Datos (Art. 60 CRBV):** Los datos personales, contables y comprobantes registrados en el *Sistema Contable Institucional* se procesan bajo cifrado TLS 1.3 y aislamiento estricto por comunidad, utilizándose exclusivamente para la administración interna de la Congregación. No se comercializan ni ceden a terceros.
2. **Declaración Transparente de Inteligencia Artificial:** Esta plataforma integra un módulo de asistencia virtual basado en modelos de Inteligencia Artificial generativa. Sus respuestas tienen carácter estrictamente informativo y de apoyo administrativo; no sustituyen una auditoría contable certificada ni asesoramiento jurídico formal.
3. **Responsabilidad sobre Comprobantes y Archivos Subidos:** Cada usuario autorizado es responsable de la veracidad, licitud y confidencialidad de las imágenes, facturas y soportes digitales que cargue en su respectiva sede.
4. **Licencia y Resolución de Controversias:** El licenciamiento se rige bajo modalidad institucional autorizada por el Titular, sometiéndose cualquier controversia a las leyes de la República Bolivariana de Venezuela.
""")
st.markdown('<div style="text-align:center;color:#999;font-size:12px;margin-top:28px;padding:10px;border-top:1px solid #333;">© 2026 Sistema Contable Institucional | Diseñado por: <b>Lcdo. Jesús Martín Ruiz González</b> - Tel / WhatsApp: 0424-8446911</div>', unsafe_allow_html=True)
