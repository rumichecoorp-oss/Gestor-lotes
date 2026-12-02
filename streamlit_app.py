import streamlit as st
import openpyxl
import io
import base64
import requests
import plotly.graph_objects as go
from PIL import Image, ImageDraw, ImageFont
import streamlit.components.v1 as components

st.set_page_config(
    page_title="GESTOR PAGOS VALLE HERMOSO",
    page_icon="🏡",
    layout="centered",
    initial_sidebar_state="collapsed"
)

# Estilos CSS optimizados para pantallas de teléfono móvil (táctil y legible)
st.markdown("""
<style>
    /* Aprovechar el ancho real del teléfono */
    .block-container {
        padding-top: 1rem !important;
        padding-bottom: 5rem !important;
        padding-left: 0.9rem !important;
        padding-right: 0.9rem !important;
        max-width: 100% !important;
    }
    
    /* Título principal más grande y visible */
    .app-title {
        font-size: 1.45rem !important;
        font-weight: 800;
        color: #1A365D;
        text-align: center;
        margin-bottom: 1rem;
        line-height: 1.2;
    }

    /* Botón de refrescar grande y fácil de tocar con el pulgar */
    .stButton > button {
        min-height: 50px !important;
        font-size: 1.05rem !important;
        font-weight: 700 !important;
        border-radius: 10px !important;
        margin-bottom: 0.5rem !important;
    }

    /* Buscador más grande para evitar zoom automático en iPhone/Android */
    .stSelectbox label p {
        font-size: 1.05rem !important;
        font-weight: 700 !important;
        color: #1E293B !important;
    }
    div[data-baseweb="select"] > div {
        min-height: 50px !important;
        font-size: 16px !important; /* Evita que iOS haga zoom al tocar */
        border-radius: 10px !important;
    }

    /* Tarjetas de métricas grandes y claras */
    [data-testid="stMetric"] {
        background-color: #F8FAFC;
        border: 1px solid #CBD5E1;
        border-radius: 10px;
        padding: 10px 12px !important;
        margin-bottom: 6px !important;
    }
    [data-testid="stMetricLabel"] {
        font-size: 0.85rem !important;
        color: #475569 !important;
        font-weight: 700 !important;
    }
    [data-testid="stMetricValue"] {
        font-size: 1.25rem !important;
        font-weight: 800 !important;
        color: #0F172A !important;
    }
    [data-testid="stMetricDelta"] {
        font-size: 0.85rem !important;
        font-weight: 600 !important;
    }

    /* Cuadrícula de 36 cuotas adaptada a móvil: 6 columnas x 6 filas (más grandes) */
    .cuotas-grid-mobile {
        display: grid;
        grid-template-columns: repeat(6, 1fr);
        gap: 6px;
        margin-top: 8px;
        margin-bottom: 12px;
    }
    .badge-mobile {
        font-size: 0.88rem !important;
        font-weight: 800;
        text-align: center;
        padding: 8px 0 !important;
        border-radius: 6px;
        color: #ffffff;
        box-shadow: 0 1px 2px rgba(0,0,0,0.1);
    }
    .c-verde { background-color: #00C853; }
    .c-naranja { background-color: #FF9100; }
    .c-rojo { background-color: #E53935; }
    .c-blanco { background-color: #E2E8F0; color: #334155 !important; }
</style>
""", unsafe_allow_html=True)

SHEET_ID = "1CdRBWSW9QDh63s7-8lnZvGu8rwz65z2duPnk2Nqfzqc"

@st.cache_data(ttl=15)
def descargar_workbook():
    url = f"https://docs.google.com/spreadsheets/d/{SHEET_ID}/export?format=xlsx"
    res = requests.get(url)
    if res.status_code != 200:
        return None
    wb = openpyxl.load_workbook(io.BytesIO(res.content), data_only=True)
    return wb

st.markdown('<div class="app-title">🏡 GESTOR PAGOS VALLE HERMOSO</div>', unsafe_allow_html=True)

if st.button("🔄 Refrescar Datos", use_container_width=True):
    st.cache_data.clear()
    st.rerun()

wb = descargar_workbook()
if not wb or "CT" not in wb.sheetnames:
    st.error("No se pudo conectar con la hoja de cálculo o no existe la pestaña 'CT'.")
    st.stop()

ws_ct = wb["CT"]
ws_ventas = wb["VENTAS"] if "VENTAS" in wb.sheetnames else None

def get_color_estado(cell):
    if not cell:
        return "BLANCO"

    val_str = str(cell.value or "").strip().upper()
    tiene_contenido = bool(val_str and val_str not in ["NONE", "NAN", ""])

    rgb_str = ""
    indexed_val = None

    if cell.fill and (cell.fill.fill_type or cell.fill.start_color or cell.fill.fgColor):
        color_obj = getattr(cell.fill, 'fgColor', None) or getattr(cell.fill, 'start_color', None)
        if color_obj:
            v_rgb = getattr(color_obj, 'rgb', None) or getattr(color_obj, 'value', None)
            if v_rgb and isinstance(v_rgb, str):
                rgb_str = v_rgb.upper().strip()
                if len(rgb_str) == 8:
                    rgb_str = rgb_str[2:]
            indexed_val = getattr(color_obj, 'indexed', None) or getattr(color_obj, 'index', None)

    verdes_rgb = [
        "00FF00", "57BB8A", "6AA84F", "00E676", "38761D", "85E89D", 
        "B7E1CD", "274E13", "81C784", "4CAF50", "2E7D32", "00C853", 
        "34A853", "137333", "0F9D58", "A8DAB5", "D9EAD3"
    ]
    if any(v in rgb_str for v in verdes_rgb) or indexed_val in [11, 17, 42, 43]:
        return "VERDE"

    naranjas_rgb = [
        "FF9900", "FF6D01", "FFA500", "F6B26B", "F9AB00", "E69138", 
        "FB8C00", "FF5722", "FF7043", "FFB74D", "FF9800", "E55100", 
        "B45F06", "783F04", "F9CB9C", "FCE5CD", "FF8A65", "FFAB40"
    ]
    if any(n in rgb_str for n in naranjas_rgb) or indexed_val in [51, 52, 53, 54]:
        return "NARANJA"

    rojos_rgb = ["FF0000", "CC0000", "E06666", "EA4335", "990000", "E57373", "F44336", "C62828"]
    if any(r in rgb_str for r in rojos_rgb) or indexed_val in [10, 16]:
        return "ROJO"

    if tiene_contenido:
        if any(w in val_str for w in ["BAJA", "PERDIDO", "CANCELADO"]):
            return "ROJO"
        return "NARANJA"

    return "BLANCO"

def clean_number(val):
    if val is None:
        return 0.0
    s = str(val).replace("S/.", "").replace("S/", "").replace(",", "").replace(" ", "").strip()
    try:
        return float(s)
    except:
        return 0.0

def normalizar(txt):
    if not txt:
        return ""
    return str(txt).replace(" ", "").replace("-", "").replace("_", "").upper().strip()

PALABRAS_IGNORAR = {
    "ENERO", "FEBRERO", "MARZO", "ABRIL", "MAYO", "JUNIO",
    "JULIO", "AGOSTO", "SETIEMBRE", "SEPTIEMBRE", "OCTUBRE", "NOVIEMBRE", "DICIEMBRE",
    "NOMBRE", "NOMBRES", "NOMBRRE", "CLIENTE", "ID", "TOTAL", "SUBTOTAL"
}

fila_encabezado_idx = 1
col_cuota_1 = 13

for r in range(1, 10):
    for c in range(8, 20):
        val = str(ws_ct.cell(row=r, column=c).value).strip()
        if val == "1":
            fila_encabezado_idx = r
            col_cuota_1 = c
            break
    if col_cuota_1 != 13:
        break

registros_lotes = []
for r in range(fila_encabezado_idx + 1, ws_ct.max_row + 1):
    val_nom = ws_ct.cell(row=r, column=1).value
    if val_nom is None:
        continue
    nom_str = str(val_nom).strip()
    if not nom_str or nom_str.upper() in PALABRAS_IGNORAR:
        continue
        
    etapa = str(ws_ct.cell(row=r, column=2).value or "").strip()
    lote = str(ws_ct.cell(row=r, column=3).value or "").strip()
    if not etapa and not lote:
        continue

    label = f"{nom_str} — {etapa} Lote {lote}"
    registros_lotes.append({
        "id_compuesto": label,
        "nombre": nom_str,
        "etapa": etapa,
        "lote": lote,
        "row_idx": r
    })

if not registros_lotes:
    st.warning("No se encontraron clientes.")
    st.stop()

opciones_busqueda = [item["id_compuesto"] for item in registros_lotes]

cliente_sel_label = st.selectbox(
    "🔍 Buscar por Cliente o Lote:",
    options=opciones_busqueda,
    index=None,
    placeholder="Escribe el nombre o lote..."
)

def cargar_fuentes():
    try:
        font_bold = ImageFont.truetype("/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf", 16)
        font_reg = ImageFont.truetype("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", 14)
        font_sm = ImageFont.truetype("/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf", 12)
        return font_bold, font_reg, font_sm
    except:
        default = ImageFont.load_default()
        return default, default, default

def generar_imagen_reporte(nombre, etapa, lote, m2, modalidad, valor_total, inicial, total_pagado, saldo, valor_cuota, pagadas, vencidas, cuotas_estados, es_contado):
    w, h = 600, 950
    img = Image.new("RGB", (w, h), "#FFFFFF")
    draw = ImageDraw.Draw(img)
    f_bold, f_reg, f_sm = cargar_fuentes()

    # Membrete
    draw.rectangle([(0, 0), (w, 90)], fill="#1A365D")
    draw.text((25, 20), "VALLE HERMOSO INMOBILIARIA", fill="#FFFFFF", font=f_bold)
    draw.text((25, 48), "ESTADO DE CUENTA DE LOTE", fill="#90CDF4", font=f_reg)

    # Datos Cliente
    draw.text((25, 105), f"CLIENTE: {nombre.upper()}", fill="#1E293B", font=f_bold)
    draw.text((25, 130), f"UBICACIÓN: {etapa} — Lote {lote} ({m2} m²)", fill="#64748B", font=f_reg)
    draw.text((415, 105), f"MODO: {modalidad}", fill="#2B6CB0", font=f_sm)
    draw.line([(25, 158), (w - 25, 158)], fill="#E2E8F0", width=2)

    # Cajas métricas
    datos_box = [
        ("VALOR TOTAL", f"S/. {valor_total:,.2f}"),
        ("INICIAL", f"S/. {inicial:,.2f}"),
        ("TOTAL PAGADO", f"S/. {total_pagado:,.2f}"),
        ("SALDO PENDIENTE", f"S/. {saldo:,.2f}"),
        ("VALOR CUOTA", f"S/. {valor_cuota:,.2f}"),
        ("CUOTAS PAGADAS", f"{pagadas} de 36 ({vencidas} venc)" if vencidas > 0 else f"{pagadas} de 36")
    ]

    for idx, (label, valor) in enumerate(datos_box):
        x = 25 if idx % 2 == 0 else 310
        y = 172 + (idx // 2) * 60
        draw.rectangle([(x, y), (x + 265, y + 52)], fill="#F8FAFC", outline="#E2E8F0", width=1)
        draw.text((x + 12, y + 7), label, fill="#64748B", font=f_sm)
        color_val = "#2E7D32" if "PAGADO" in label else ("#DD6B20" if "SALDO" in label else "#1E293B")
        draw.text((x + 12, y + 26), valor, fill=color_val, font=f_bold)

    # Gráfico pastel / dona
    draw.text((25, 365), "AMORTIZACIÓN DE DEUDA", fill="#1E293B", font=f_bold)
    draw.line([(25, 388), (w - 25, 388)], fill="#E2E8F0", width=1)

    total_ref = valor_total if valor_total > 0 else (total_pagado + saldo)
    if total_ref <= 0:
        total_ref = 1.0
    
    porc_pagado = min(1.0, max(0.0, total_pagado / total_ref))
    angulo_pagado = 360.0 * porc_pagado

    pie_bbox = [50, 405, 210, 565]
    draw.pieslice(pie_bbox, start=-90, end=-90 + angulo_pagado, fill="#00C853")
    draw.pieslice(pie_bbox, start=-90 + angulo_pagado, end=270, fill="#FF9100" if not es_contado else "#CCCCCC")
    draw.ellipse([85, 440, 175, 530], fill="#FFFFFF")

    draw.rectangle([(240, 435), (260, 455)], fill="#00C853")
    draw.text((270, 437), f"Pagado: S/. {total_pagado:,.2f} ({porc_pagado * 100:.1f}%)", fill="#1E293B", font=f_reg)

    draw.rectangle([(240, 485), (260, 505)], fill="#FF9100" if not es_contado else "#CCCCCC")
    draw.text((270, 487), f"Saldo: S/. {saldo:,.2f} ({(1 - porc_pagado) * 100:.1f}%)", fill="#1E293B", font=f_reg)

    # Matriz visual de 36 cuotas
    draw.text((25, 600), "MATRIZ DE 36 CUOTAS (Pagada | Vencida | Pendiente)", fill="#1E293B", font=f_bold)
    draw.line([(25, 624), (w - 25, 624)], fill="#E2E8F0", width=1)

    c_box_w, c_box_h = 54, 28
    start_x, start_y = 25, 638

    for i in range(1, 37):
        col = (i - 1) % 9
        fil = (i - 1) // 9
        x = start_x + col * (c_box_w + 8)
        y = start_y + fil * (c_box_h + 8)

        est = cuotas_estados[i - 1]
        fill_color = "#00C853" if (es_contado or est == "VERDE") else ("#FF9100" if est == "NARANJA" else ("#E53935" if est == "ROJO" else "#E2E8F0"))
        draw.rectangle([(x, y), (x + c_box_w, y + c_box_h)], fill=fill_color)
        txt_color = "#FFFFFF" if fill_color != "#E2E8F0" else "#475569"
        draw.text((x + 14, y + 7), f"C{i}", fill=txt_color, font=f_sm)

    # Pie
    draw.line([(25, 885), (w - 25, 885)], fill="#E2E8F0", width=1)
    draw.text((25, 900), "Reporte oficial emitido por Gestor Pagos Valle Hermoso", fill="#94A3B8", font=f_sm)

    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue()

if cliente_sel_label:
    data_sel = next(item for item in registros_lotes if item["id_compuesto"] == cliente_sel_label)
    row_idx = data_sel["row_idx"]
    nom_cliente = data_sel["nombre"]
    etapa = data_sel["etapa"]
    lote = data_sel["lote"]

    m2 = str(ws_ct.cell(row=row_idx, column=4).value or "-").strip()
    valor_cuota = clean_number(ws_ct.cell(row=row_idx, column=9).value)

    valor_total = clean_number(ws_ct.cell(row=row_idx, column=5).value)
    monto_inicial = clean_number(ws_ct.cell(row=row_idx, column=6).value)
    modalidad = "FINANCIADO"

    if ws_ventas:
        for r_v in range(2, ws_ventas.max_row + 1):
            nom_v = str(ws_ventas.cell(row=r_v, column=2).value or "").strip()
            lote_v = str(ws_ventas.cell(row=r_v, column=5).value or "").strip()
            
            coincide_nom = normalizar(nom_v) == normalizar(nom_cliente)
            coincide_lote = normalizar(lote_v) == normalizar(lote) if (lote and lote_v) else False
            
            if coincide_nom and coincide_lote:
                v_total = clean_number(ws_ventas.cell(row=r_v, column=7).value)
                v_inic = clean_number(ws_ventas.cell(row=r_v, column=12).value)
                mod_v = str(ws_ventas.cell(row=r_v, column=15).value or "").strip().upper()
                
                if v_total > 0: valor_total = v_total
                if v_inic > 0: monto_inicial = v_inic
                if mod_v: modalidad = mod_v
                break

    cuotas_estados = []
    total_verdes = 0
    total_naranjas = 0
    total_rojas = 0

    for i in range(36):
        c_idx = col_cuota_1 + i
        cell = ws_ct.cell(row=row_idx, column=c_idx)
        est = get_color_estado(cell)
        
        if est == "VERDE":
            total_verdes += 1
            cuotas_estados.append("VERDE")
        elif est == "NARANJA":
            total_naranjas += 1
            cuotas_estados.append("NARANJA")
        elif est == "ROJO":
            total_rojas += 1
            cuotas_estados.append("ROJO")
        else:
            cuotas_estados.append("BLANCO")

    es_contado = "CONTADO" in modalidad
    if es_contado:
        total_pagado = valor_total
        saldo_pendiente = 0.0
    else:
        total_pagado = monto_inicial + (total_verdes * valor_cuota)
        saldo_pendiente = max(0.0, valor_total - total_pagado)

    # Tarjeta de Datos optimizada para móvil
    with st.container(border=True):
        st.markdown(f"### {nom_cliente}")
        st.markdown(f"📍 **{etapa} — Lote {lote}** ({m2} m²) &nbsp;|&nbsp; **{modalidad}**")

        # En celular 2 columnas por fila se leen mucho mejor y más grandes
        m_c1, m_c2 = st.columns(2)
        m_c1.metric("Valor Total", f"S/. {valor_total:,.2f}")
        m_c2.metric("Monto Inicial", f"S/. {monto_inicial:,.2f}")

        m_c3, m_c4 = st.columns(2)
        m_c3.metric("Total Pagado", f"S/. {total_pagado:,.2f}")
        m_c4.metric("Saldo Pendiente", f"S/. {saldo_pendiente:,.2f}")

        m_c5, m_c6 = st.columns(2)
        m_c5.metric("Valor Cuota", f"S/. {valor_cuota:,.2f}")
        m_c6.metric("Cuotas Pagadas", f"{total_verdes} de 36", f"{total_naranjas} vencidas" if total_naranjas > 0 else None)

        # Matriz en cuadrícula de 6x6 (números mucho más grandes en pantalla vertical)
        st.markdown("#### Matriz de 36 Cuotas")
        st.markdown("🟢 Pagada &nbsp; 🟠 Vencida &nbsp; ⚪ Pendiente")
        badges = "".join([
            f'<div class="badge-mobile {"c-verde" if (es_contado or cuotas_estados[i-1]=="VERDE") else ("c-naranja" if cuotas_estados[i-1]=="NARANJA" else ("c-rojo" if cuotas_estados[i-1]=="ROJO" else "c-blanco"))}">C{i}</div>'
            for i in range(1, 37)
        ])
        st.markdown(f'<div class="cuotas-grid-mobile">{badges}</div>', unsafe_allow_html=True)

    # Gráfico de dona más visible en pantalla táctil
    fig = go.Figure(data=[go.Pie(
        labels=['Total Pagado', 'Saldo Pendiente'],
        values=[total_pagado, saldo_pendiente],
        hole=.52,
        marker_colors=['#00E676', '#FFA500'] if not es_contado else ['#00E676', '#CCCCCC'],
        textinfo='percent',
        textfont=dict(size=15, color='#1E293B')
    )])
    fig.update_layout(
        height=230,
        margin=dict(t=10, b=10, l=10, r=10),
        showlegend=True,
        legend=dict(orientation="h", yanchor="bottom", y=-0.25, xanchor="center", x=0.5, font=dict(size=13))
    )
    st.plotly_chart(fig, use_container_width=True, config={'displayModeBar': False})

    # Generación de la imagen en memoria
    img_bytes = generar_imagen_reporte(
        nombre=nom_cliente,
        etapa=etapa,
        lote=lote,
        m2=m2,
        modalidad=modalidad,
        valor_total=valor_total,
        inicial=monto_inicial,
        total_pagado=total_pagado,
        saldo=saldo_pendiente,
        valor_cuota=valor_cuota,
        pagadas=total_verdes,
        vencidas=total_naranjas,
        cuotas_estados=cuotas_estados,
        es_contado=es_contado
    )

    img_b64 = base64.b64encode(img_bytes).decode("utf-8")
    nombre_archivo = f"Estado_{nom_cliente.replace(' ', '_')}.png"

    # Botón grande de WhatsApp / Compartir (altura táctil 56px)
    components.html(f"""
    <div style="text-align:center; margin-top:4px;">
        <button id="btnShareDirect" style="
            width: 100%;
            height: 56px;
            background-color: #25D366;
            color: #ffffff;
            border: none;
            border-radius: 12px;
            padding: 14px 18px;
            font-size: 18px;
            font-weight: 800;
            cursor: pointer;
            box-shadow: 0 4px 14px rgba(37, 211, 102, 0.4);
            display: flex;
            align-items: center;
            justify-content: center;
            gap: 10px;
        ">
            📲 Compartir Ficha al Cliente
        </button>
    </div>

    <script>
    document.getElementById('btnShareDirect').addEventListener('click', async () => {{
        const b64Data = "{img_b64}";
        const byteCharacters = atob(b64Data);
        const byteNumbers = new Array(byteCharacters.length);
        for (let i = 0; i < byteCharacters.length; i++) {{
            byteNumbers[i] = byteCharacters.charCodeAt(i);
        }}
        const byteArray = new Uint8Array(byteNumbers);
        const blob = new Blob([byteArray], {{type: 'image/png'}});
        const file = new File([blob], "{nombre_archivo}", {{type: 'image/png'}});

        if (navigator.canShare && navigator.canShare({{ files: [file] }})) {{
            try {{
                await navigator.share({{
                    title: 'Estado de Cuenta - Valle Hermoso',
                    text: 'Hola {nom_cliente}, te compartimos el estado de cuenta actualizado de tu lote ({etapa} Lote {lote}).',
                    files: [file]
                }});
            }} catch (error) {{
                if (error.name !== 'AbortError') {{
                    console.log('Error al compartir:', error);
                }}
            }}
        }} else {{
            const a = document.createElement('a');
            a.href = 'data:image/png;base64,' + b64Data;
            a.download = "{nombre_archivo}";
            a.click();
        }}
    }});
    </script>
    """, height=75)
