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
st.markdown('<div style="text-align:center;color:#999;font-size:12px;margin-top:28px;padding:10px;border-top:1px solid #333;">© 2026 Sistema Contable Institucional | Diseñado por: <b>Lcdo. Jesús Martín Ruiz González</b> - Tel / WhatsApp: 0424-8446911</div>', unsafe_allow_html=True)

with st.expander("⚖️ Términos de Uso, Política de Privacidad y Declaración de IA"):
    st.markdown("""
**Titular y Operador de la Plataforma:** Lcdo. Jesús Martín Ruiz González — Cumaná, Estado Sucre, Venezuela.

1. **Privacidad y Protección de Datos (Art. 60 CRBV):** Los datos personales, contables y comprobantes registrados en el *Sistema Contable Institucional* se procesan bajo cifrado TLS 1.3 y aislamiento estricto por comunidad, utilizándose exclusivamente para la administración interna de la Congregación. No se comercializan ni ceden a terceros.
2. **Declaración Transparente de Inteligencia Artificial:** Esta plataforma integra un módulo de asistencia virtual basado en modelos de Inteligencia Artificial generativa. Sus respuestas tienen carácter estrictamente informativo y de apoyo administrativo; no sustituyen una auditoría contable certificada ni asesoramiento jurídico formal.
3. **Responsabilidad sobre Comprobantes y Archivos Subidos:** Cada usuario autorizado es responsable de la veracidad, licitud y confidencialidad de las imágenes, facturas y soportes digitales que cargue en su respectiva sede.
4. **Licencia y Resolución de Controversias:** El licenciamiento se rige bajo modalidad institucional autorizada por el Titular, sometiéndose cualquier controversia a las leyes de la República Bolivariana de Venezuela.
""")
