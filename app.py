import os, io, ssl, json, urllib.request
from datetime import datetime, timezone, timedelta
import streamlit as st
import pandas as pd
import psycopg2
from psycopg2.extras import RealDictCursor
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.drawing.image import Image as XLImage
from PIL import Image as PILImg

st.set_page_config(page_title="Sistema Contable - Hermanas Carmelitas", page_icon="📋", layout="wide")
TZ_VE = timezone(timedelta(hours=-4))
def ahora_ve(): return datetime.now(TZ_VE)

CATS_INGRESO = ["Ofrendas y Colectas", "Diezmos", "Donaciones", "Subsidios / Ayudas", "Actividades Pro-Fondos", "Transferencia / Cambio Recibido", "Otros Ingresos"]
CATS_EGRESO = ["Alimentación y Víveres", "Salud y Medicinas", "Servicios Públicos", "Mantenimiento y Reparaciones", "Artículos de Limpieza", "Liturgia y Sacristía", "Ayuda Social / Caridad", "Aporte Casa General / Curia", "Transferencia / Cambio Enviado", "Otros Gastos"]
CUENTAS = ["Caja Efectivo (Bs.)", "Banco (Bs.)", "Caja Divisas ($)"]

def get_conn():
    return psycopg2.connect(st.secrets["DATABASE_URL"], cursor_factory=RealDictCursor)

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
    except Exception: return fecha_txt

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
            if v > 0: return v
    except Exception: pass
    return 0.0

def buscar_ruta_logo():
    for f in os.listdir("."):
        if "logo" in f.lower() and f.lower().endswith((".png", ".jpg", ".jpeg")): return f
    return None

def generar_excel_bytes(rows, cfg):
    com, resp, ced = cfg.get("comunidad", "Comunidad Carmelitas"), cfg.get("responsable", "Responsable"), cfg.get("cedula", "")
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "Libro Diario"; ws.merge_cells("A1:H4")
    ruta_logo = buscar_ruta_logo()
    if ruta_logo:
        p_im = PILImg.open(ruta_logo); w_o, h_o = p_im.size; buf_img = io.BytesIO()
        p_im.crop((0, int(h_o*0.04), int(w_o*0.95), h_o)).save(buf_img, format="PNG"); buf_img.seek(0)
        img = XLImage(buf_img); escala = 115 / img.height; img.width = int(img.width*escala); img.height = 115
        for r_i in range(1, 5): ws.row_dimensions[r_i].height = 24
        ws.add_image(img, "D1")
    ws.merge_cells("A5:H5"); ws["A5"] = f"LIBRO DIARIO DE CONTABILIDAD - {com.upper()}"; ws["A5"].font = Font(bold=True, size=13, color="5D4037"); ws["A5"].alignment = Alignment(horizontal="center")
    ws.append([]); ws.append(["Recibo", "Fecha", "Cuenta", "Ref/Fact", "Tipo", "Categoría", "Descripción", "Monto"])
    borde = Border(left=Side(style="thin"), right=Side(style="thin"), top=Side(style="thin"), bottom=Side(style="thin"))
    for col_i in range(1, 9):
        c = ws.cell(row=7, column=col_i); c.fill = PatternFill("solid", fgColor="5D4037"); c.font = Font(bold=True, color="FFFFFF"); c.alignment = Alignment(horizontal="center"); c.border = borde
    for idx, r in enumerate(rows, start=8):
        sg = "+" if r["tipo"] == "Ingreso" else "-"
        vals = [f"{int(r['nro_recibo']):04d}", r["fecha"], r["cuenta"], r["referencia"] or "-", r["tipo"], r["categoria"], r["descripcion"], f"{sg}{formatear_moneda(r['monto'], r['cuenta'])}"]
        for ci, v in enumerate(vals, start=1):
            c = ws.cell(row=idx, column=ci, value=v); c.border = borde
            if ci in (1, 2, 4, 5): c.alignment = Alignment(horizontal="center")
            if ci == 8: c.alignment = Alignment(horizontal="right"); c.font = Font(bold=True, color="2E7D32" if r["tipo"] == "Ingreso" else "C62828")
    f_firma = len(rows) + 11
    ws.merge_cells(start_row=f_firma, start_column=1, end_row=f_firma, end_column=8); ws.cell(row=f_firma, column=1, value="_______________________________").alignment = Alignment(horizontal="center")
    ws.merge_cells(start_row=f_firma+1, start_column=1, end_row=f_firma+1, end_column=8); ws.cell(row=f_firma+1, column=1, value=resp).font = Font(bold=True); ws.cell(row=f_firma+1, column=1).alignment = Alignment(horizontal="center")
    ws.merge_cells(start_row=f_firma+2, start_column=1, end_row=f_firma+2, end_column=8); ws.cell(row=f_firma+2, column=1, value=f"Ecónoma de la Comunidad - C.I.: {ced}").alignment = Alignment(horizontal="center")
    for col_l, w_c in zip("ABCDEFGH", [10, 18, 20, 12, 10, 24, 32, 16]): ws.column_dimensions[col_l].width = w_c
    out = io.BytesIO(); wb.save(out); return out.getvalue()
if "autenticado" not in st.session_state:
    st.session_state.autenticado = False; st.session_state.uid = "carmelitas1"

if not st.session_state.autenticado:
    st.subheader("📋 Sistema Contable - Congregación Hermanas Carmelitas")
    _, col_l, _ = st.columns([1, 1.5, 1])
    with col_l:
        with st.form("login_form"):
            uid_in = st.text_input("Usuario de Sede:", value="carmelitas1")
            pin_in = st.text_input("Clave de Acceso:", type="password")
            if st.form_submit_button("🔐 Ingresar al Sistema", use_container_width=True):
                try:
                    cn = get_conn(); cr = cn.cursor()
                    cr.execute("SELECT * FROM configuracion WHERE usuario_id = %s AND clave_acceso = %s", (uid_in.strip(), pin_in.strip()))
                    user = cr.fetchone(); cn.close()
                    if user: st.session_state.autenticado = True; st.session_state.uid = uid_in.strip(); st.rerun()
                    else: st.error("Usuario o clave incorrecta.")
                except Exception as e: st.error(f"Error de conexión: {e}")
    st.stop()

uid = st.session_state.uid
cn = get_conn(); cr = cn.cursor()
cr.execute("SELECT * FROM configuracion WHERE usuario_id = %s", (uid,))
cfg = cr.fetchone() or {"comunidad": "Comunidad Carmelitas", "responsable": "Ecónoma", "cedula": ""}
cr.execute("SELECT * FROM movimientos WHERE usuario_id = %s", (uid,))
movs = cr.fetchall(); cn.close()
movs_ord = sorted(movs, key=lambda x: (clave_orden_fecha(x["fecha"]), x["id"]), reverse=True)

saldos = {c: 0.0 for c in CUENTAS}
for m in movs:
    if m["cuenta"] in saldos: saldos[m["cuenta"]] += float(m["monto"]) if m["tipo"] == "Ingreso" else -float(m["monto"])

if "tasa_bcv" not in st.session_state: st.session_state.tasa_bcv = obtener_tasa_bcv()

c_h1, c_h2 = st.columns([4, 1])
c_h1.markdown(f"### 📋 {cfg['comunidad'].upper()}")
if c_h2.button("🚪 Salir", use_container_width=True): st.session_state.autenticado = False; st.rerun()

m1, m2, m3, m4 = st.columns(4)
m1.metric("💵 Caja Efectivo (Bs.)", formatear_moneda(saldos["Caja Efectivo (Bs.)"], "Bs."))
m2.metric("🏦 Banco (Bs.)", formatear_moneda(saldos["Banco (Bs.)"], "Bs."))
m3.metric("💲 Caja Divisas ($)", formatear_moneda(saldos["Caja Divisas ($)"], "$"))
with m4:
    t_str = f"Bs. {st.session_state.tasa_bcv:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".") if st.session_state.tasa_bcv else "Sin red"
    st.metric("🏛️ Tasa BCV", t_str)
    if st.button("🔄 Actualizar BCV", use_container_width=True):
        st.cache_data.clear(); st.session_state.tasa_bcv = obtener_tasa_bcv(); st.rerun()

st.divider()
tab1, tab2, tab3, tab4, tab5 = st.tabs(["➕ Nuevo Registro", "🔄 Cambio / Traspaso", "📋 Historial", "📊 Excel Oficial", "⚙️ Configuración"])

with tab1:
    cf1, cf2 = st.columns(2)
    tipo_n = cf1.selectbox("Tipo:", ["Ingreso", "Egreso"])
    cuenta_n = cf1.selectbox("Cuenta / Caja:", CUENTAS)
    cat_n = cf1.selectbox("Categoría:", CATS_INGRESO if tipo_n == "Ingreso" else CATS_EGRESO)
    fecha_n = cf2.text_input("Fecha (DD/MM/AAAA HH:MM):", value=ahora_ve().strftime("%d/%m/%Y %H:%M"))
    ref_n = cf2.text_input("N° Factura / Referencia:")
    monto_n = cf2.number_input("Monto:", min_value=0.0, step=1.0, format="%.2f")
    desc_n = st.text_input("Descripción / Beneficiario / Donante:")
    if st.button("💾 Guardar Movimiento", type="primary", use_container_width=True):
        if monto_n <= 0 or not desc_n.strip(): st.warning("Ingrese un monto válido y descripción.")
        else:
            cn = get_conn(); cr = cn.cursor()
            cr.execute("SELECT MAX(nro_recibo) AS mx FROM movimientos WHERE usuario_id = %s AND tipo = %s", (uid, tipo_n))
            nro = (cr.fetchone()["mx"] or 0) + 1
            cr.execute("INSERT INTO movimientos (usuario_id,fecha,tipo,categoria,descripcion,monto,cuenta,nro_recibo,referencia) VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s)", (uid, fecha_n.strip(), tipo_n, cat_n, desc_n.strip(), monto_n, cuenta_n, nro, ref_n.strip()))
            cn.commit(); cn.close(); st.success(f"Guardado con Recibo N° {nro:04d}!"); st.rerun()

with tab2:
    ct1, ct2 = st.columns(2)
    c_orig = ct1.selectbox("Cuenta Origen (Sale):", CUENTAS, index=2)
    m_sale = ct1.number_input("Monto SALE:", min_value=0.0, step=1.0, format="%.2f")
    c_dest = ct2.selectbox("Cuenta Destino (Entra):", CUENTAS, index=0)
    sug = round(m_sale*st.session_state.tasa_bcv, 2) if (st.session_state.tasa_bcv > 0 and "$" in c_orig and "Bs." in c_dest) else (round(m_sale/st.session_state.tasa_bcv, 2) if (st.session_state.tasa_bcv > 0 and "Bs." in c_orig and "$" in c_dest) else m_sale)
    m_entra = ct2.number_input("Monto ENTRA:", value=float(sug), min_value=0.0, step=1.0, format="%.2f")
    nota_tr = st.text_input("Nota / Tasa:", value=f"Tasa BCV: {st.session_state.tasa_bcv:.2f}" if st.session_state.tasa_bcv else "")
    if st.button("✅ Registrar Cambio / Traspaso", type="primary", use_container_width=True):
        if c_orig == c_dest or m_sale <= 0 or m_entra <= 0: st.warning("Revise cuentas y montos.")
        else:
            fh = ahora_ve().strftime("%d/%m/%Y %H:%M"); cn = get_conn(); cr = cn.cursor()
            cr.execute("SELECT MAX(nro_recibo) AS mx FROM movimientos WHERE usuario_id=%s AND tipo='Egreso'", (uid,)); ne = (cr.fetchone()["mx"] or 0) + 1
            cr.execute("SELECT MAX(nro_recibo) AS mx FROM movimientos WHERE usuario_id=%s AND tipo='Ingreso'", (uid,)); ni = (cr.fetchone()["mx"] or 0) + 1
            cr.execute("INSERT INTO movimientos (usuario_id,fecha,tipo,categoria,descripcion,monto,cuenta,nro_recibo,referencia) VALUES (%s,%s,'Egreso','Transferencia / Cambio Enviado',%s,%s,%s,%s,%s)", (uid, fh, f"Traspaso a {c_dest} ({nota_tr})", m_sale, c_orig, ne, nota_tr))
            cr.execute("INSERT INTO movimientos (usuario_id,fecha,tipo,categoria,descripcion,monto,cuenta,nro_recibo,referencia) VALUES (%s,%s,'Ingreso','Transferencia / Cambio Recibido',%s,%s,%s,%s,%s)", (uid, fh, f"Traspaso desde {c_orig} ({nota_tr})", m_entra, c_dest, ni, nota_tr))
            cn.commit(); cn.close(); st.success("Operación registrada!"); st.rerun()

with tab3:
    busq = st.text_input("🔍 Buscar (Fecha, Ref o Detalle):")
    filtrados = [m for m in movs_ord if not busq or busq.lower() in f"{m['fecha']} {m['referencia']} {m['descripcion']}".lower()]
    if filtrados:
        df_show = pd.DataFrame([{"ID": m["id"], "Recibo": f"{int(m['nro_recibo']):04d}", "Fecha": m["fecha"], "Cuenta": m["cuenta"], "Ref": m["referencia"] or "-", "Tipo": m["tipo"], "Categoría": m["categoria"], "Detalle": m["descripcion"], "Monto": f"{'+' if m['tipo']=='Ingreso' else '-'}{formatear_moneda(m['monto'], m['cuenta'])}"} for m in filtrados])
        st.dataframe(df_show, use_container_width=True, hide_index=True)
        opciones = {f"#{m['id']} | {m['fecha']} | {m['descripcion']} ({formatear_moneda(m['monto'], m['cuenta'])})": m["id"] for m in filtrados}
        sel_id = opciones[st.selectbox("Seleccionar registro para eliminar:", list(opciones.keys()))]
        if st.button("❌ Eliminar Seleccionado"):
            cn = get_conn(); cr = cn.cursor(); cr.execute("DELETE FROM movimientos WHERE id = %s", (sel_id,)); cn.commit(); cn.close(); st.rerun()
    else: st.info("Sin movimientos.")

with tab4:
    st.download_button("📥 Descargar Libro Diario en Excel con Logo (.xlsx)", data=generar_excel_bytes(list(reversed(movs_ord)), cfg), file_name=f"Libro_Carmelitas_{ahora_ve().strftime('%d_%m_%Y')}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", type="primary", use_container_width=True)

with tab5:
    with st.form("cfg_form"):
        n_com = st.text_input("Comunidad:", value=cfg.get("comunidad", ""))
        n_res = st.text_input("Responsable:", value=cfg.get("responsable", ""))
        n_ced = st.text_input("Cédula:", value=cfg.get("cedula", ""))
        n_pin = st.text_input("Clave de Acceso:", value=cfg.get("clave_acceso", "2026"))
        if st.form_submit_button("💾 Guardar"):
            cn = get_conn(); cr = cn.cursor()
            cr.execute("UPDATE configuracion SET comunidad=%s,responsable=%s,cedula=%s,clave_acceso=%s WHERE usuario_id=%s", (n_com.strip(), n_res.strip(), n_ced.strip(), n_pin.strip(), uid))
            cn.commit(); cn.close(); st.success("Actualizado!"); st.rerun()
