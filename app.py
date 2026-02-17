import streamlit as st
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from io import BytesIO
import datetime
import os

# --- 1. BASES DE DATOS ---
ISO_DB = {
    "ISO VERDE 015": {1.5: 0.42, 2.0: 0.49, 2.5: 0.55, 3.0: 0.60, 4.0: 0.69, 5.0: 0.77, 6.0: 0.85, 7.0: 0.92},
    "ISO AMARILLA 02": {1.5: 0.57, 2.0: 0.65, 2.5: 0.73, 3.0: 0.80, 4.0: 0.92, 5.0: 1.03, 6.0: 1.13, 7.0: 1.22},
    "ISO LILA 025": {1.5: 0.71, 2.0: 0.82, 2.5: 0.91, 3.0: 1.00, 4.0: 1.15, 5.0: 1.29, 6.0: 1.41, 7.0: 1.53},
    "ISO AZUL 03": {1.5: 0.85, 2.0: 0.98, 2.5: 1.10, 3.0: 1.20, 4.0: 1.39, 5.0: 1.55, 6.0: 1.70, 7.0: 1.83},
    "ISO ROJA 04": {1.5: 1.13, 2.0: 1.31, 2.5: 1.46, 3.0: 1.60, 4.0: 1.85, 5.0: 2.07, 6.0: 2.26, 7.0: 2.44},
    "ISO MARRÓN 05": {1.5: 1.41, 2.0: 1.63, 2.5: 1.83, 3.0: 2.00, 4.0: 2.31, 5.0: 2.58, 6.0: 2.83, 7.0: 3.06}
}

ATR_DB = {
    "ATR BLANCA": {5: 0.27, 6: 0.29, 7: 0.32, 8: 0.34, 9: 0.36, 10: 0.38, 11: 0.39, 12: 0.41, 13: 0.43, 14: 0.44, 15: 0.46, 16: 0.47, 17: 0.48, 18: 0.50, 19: 0.51, 20: 0.52, 21: 0.54, 22: 0.55, 23: 0.56, 24: 0.57, 25: 0.58},
    "ATR LILA": {5: 0.36, 6: 0.39, 7: 0.42, 8: 0.45, 9: 0.48, 10: 0.50, 11: 0.52, 12: 0.55, 13: 0.57, 14: 0.59, 15: 0.61, 16: 0.63, 17: 0.64, 18: 0.66, 19: 0.68, 20: 0.70, 21: 0.71, 22: 0.73, 23: 0.74, 24: 0.76, 25: 0.77},
    "ATR MARRON": {5: 0.48, 6: 0.52, 7: 0.56, 8: 0.60, 9: 0.64, 10: 0.67, 11: 0.70, 12: 0.73, 13: 0.76, 14: 0.79, 15: 0.81, 16: 0.84, 17: 0.86, 18: 0.89, 19: 0.91, 20: 0.93, 21: 0.95, 22: 0.98, 23: 1.00, 24: 1.02, 25: 1.04},
    "ATR AMARILLA": {5: 0.73, 6: 0.80, 7: 0.86, 8: 0.92, 9: 0.97, 10: 1.03, 11: 1.07, 12: 1.12, 13: 1.17, 14: 1.21, 15: 1.25, 16: 1.29, 17: 1.33, 18: 1.37, 19: 1.40, 20: 1.44, 21: 1.48, 22: 1.51, 23: 1.54, 24: 1.58, 25: 1.61},
    "ATR NARANJA": {5: 0.99, 6: 1.08, 7: 1.17, 8: 1.24, 9: 1.32, 10: 1.39, 11: 1.45, 12: 1.51, 13: 1.57, 14: 1.63, 15: 1.69, 16: 1.74, 17: 1.79, 18: 1.84, 19: 1.89, 20: 1.94, 21: 1.99, 22: 2.03, 23: 2.07, 24: 2.12, 25: 2.16},
    "ATR ROJA": {5: 1.38, 6: 1.51, 7: 1.62, 8: 1.73, 9: 1.83, 10: 1.92, 11: 2.01, 12: 2.09, 13: 2.17, 14: 2.25, 15: 2.33, 16: 2.40, 17: 2.47, 18: 2.54, 19: 2.60, 20: 2.67, 21: 2.73, 22: 2.79, 23: 2.85, 24: 2.91, 25: 2.97},
    "ATR GRIS": {5: 1.50, 6: 1.63, 7: 1.76, 8: 1.87, 9: 1.98, 10: 2.08, 11: 2.17, 12: 2.26, 13: 2.35, 14: 2.43, 15: 2.51, 16: 2.59, 17: 2.67, 18: 2.74, 19: 2.81, 20: 2.88, 21: 2.95, 22: 3.01, 23: 3.07, 24: 3.14, 25: 3.20},
    "ATR VERDE": {5: 1.78, 6: 1.94, 7: 2.09, 8: 2.22, 9: 2.35, 10: 2.47, 11: 2.58, 12: 2.69, 13: 2.79, 14: 2.89, 15: 2.99, 16: 3.08, 17: 3.17, 18: 3.25, 19: 3.34, 20: 3.42, 21: 3.50, 22: 3.57, 23: 3.65, 24: 3.72, 25: 3.80},
    "ATR NEGRA": {5: 2.00, 6: 2.18, 7: 2.35, 8: 2.50, 9: 2.64, 10: 2.78, 11: 2.90, 12: 3.03, 13: 3.14, 14: 3.26, 15: 3.36, 16: 3.47, 17: 3.57, 18: 3.67, 19: 3.76, 20: 3.85, 21: 3.94, 22: 4.03, 23: 4.12, 24: 4.20, 25: 4.28},
    "ATR AZUL": {5: 2.45, 6: 2.67, 7: 2.87, 8: 3.06, 9: 3.24, 10: 3.40, 11: 3.56, 12: 3.71, 13: 3.85, 14: 3.99, 15: 4.12, 16: 4.25, 17: 4.37, 18: 4.49, 19: 4.61, 20: 4.72, 21: 4.84, 22: 4.94, 23: 5.05, 24: 5.15, 25: 5.25},
    "ATR MORADA": {5: 3.05, 6: 3.32, 7: 3.57, 8: 3.81, 9: 4.03, 10: 4.23, 11: 4.43, 12: 4.61, 13: 4.79, 14: 4.96, 15: 5.12, 16: 5.28, 17: 5.43, 18: 5.58, 19: 5.73, 20: 5.87, 21: 6.00, 22: 6.14, 23: 6.27, 24: 6.40, 25: 6.52}
}

# --- INICIALIZACIÓN DE SESIÓN ---
if 'lista_calibraciones' not in st.session_state:
    st.session_state.lista_calibraciones = []

st.set_page_config(page_title="Calibración Puga Agrosprayers", layout="centered")
st.title("Calibración Puga Agrosprayers")

# --- 1. DATOS DE CABECERA ---
with st.expander("📝 Datos Generales de la Visita", expanded=True):
    col_fecha, _ = st.columns(2)
    fecha_visita = col_fecha.date_input("Fecha de Visita", datetime.date.today())
    
    col1, col2 = st.columns(2)
    cliente = col1.text_input("Cliente", "Diego Puga")
    localidad = col2.text_input("Localidad", "Fundo Pichiquepe - Temuco")
    equipo = st.text_input("Equipo", "Pulverizador Hardi Commander 4000 L, 24 m")

    diag_situacion = st.text_area("Diagnóstico situación", "Equipo ingresa a revisión post-compra.")
    mantenimiento = st.text_area("Mantenimiento efectuado", "Se realiza revisión general.")

# --- 2. ÁREA DE CALIBRACIÓN (NUEVA) ---
st.divider()
st.subheader("⚙️ Nueva Calibración")

with st.container():
    c1, c2, c3 = st.columns(3)
    tipo_b = c1.selectbox("Tipo Boquilla", ["ISO (Barra)", "ATR (Atomizador)"])
    
    if tipo_b.startswith("ISO"):
        modelo_b = c2.selectbox("Modelo", list(ISO_DB.keys()))
        presion = c3.selectbox("Presión (bar)", list(ISO_DB[modelo_b].keys()), index=3)
        q_tabulado = ISO_DB[modelo_b][presion]
    else:
        modelo_b = c2.selectbox("Modelo", list(ATR_DB.keys()))
        presion = c3.selectbox("Presión (bar)", list(ATR_DB[modelo_b].keys()), index=5)
        q_tabulado = ATR_DB[modelo_b][presion]

    # --- FRANJA AZUL DE CAUDAL TABULADO ---
    st.info(f"📍 Caudal Tabulado para estas condiciones: **{q_tabulado} L/min**")

    m1, m2, m3 = st.columns(3)
    t100 = m1.number_input("Tiempo en 100m (seg)", value=30.0, step=0.5)
    ancho = m2.number_input("Ancho barra (m)", value=24.0)
    total_boq = m3.number_input("Total Boquillas", value=48)

    col_vol1, col_vol2 = st.columns(2)
    vol_recolectado = col_vol1.number_input(f"Vol. recolectado en {t100}s (L)", value=0.750, format="%.3f")
    q_medido_min = col_vol2.number_input("Caudal medido 1 Min (L/min)", value=q_tabulado, format="%.3f")

    # Cálculos en tiempo real
    velocidad = 360 / t100
    l_ha_real = (vol_recolectado * total_boq * 10000) / (100 * ancho)
    desgaste = ((q_medido_min - q_tabulado) / q_tabulado) * 100
    
    # --- DASHBOARD DE RESULTADOS ACTUALES ---
    st.markdown("#### 📊 Resultados de la configuración actual")
    r1, r2, r3, r4 = st.columns(4)
    r1.metric("Velocidad", f"{round(velocidad, 2)} km/h")
    r2.metric("L/ha Real", f"{round(l_ha_real, 1)} L/ha")
    r3.metric("Caudal 1 min", f"{q_medido_min} L/min")
    
    estado_texto = "✅ OK" if desgaste <= 8 else "⚠️ Rango Aceptable" if desgaste <= 10 else "❌ CAMBIAR"
    r4.metric("Desgaste", f"{round(desgaste, 2)}%", delta=estado_texto, delta_color="inverse")

    # Botón para añadir a la lista
    if st.button("➕ Añadir esta calibración al informe"):
        nueva_cal = {
            "modelo": modelo_b, "presion": presion, "v": round(velocidad, 2),
            "t100": t100, "vol": vol_recolectado, "l_ha": round(l_ha_real, 1),
            "q_min": q_medido_min, "desgaste": round(desgaste, 2)
        }
        st.session_state.lista_calibraciones.append(nueva_cal)
        st.success(f"Calibración de {nueva_cal['l_ha']} L/ha guardada.")

# --- 3. RESUMEN DE CALIBRACIONES ---
if st.session_state.lista_calibraciones:
    st.subheader("📋 Calibraciones listas para el informe")
    for i, c in enumerate(st.session_state.lista_calibraciones):
        st.write(f"**{i+1}.** {c['modelo']} a {c['presion']} bar → **{c['l_ha']} L/ha**")
    if st.button("🗑️ Limpiar Historial"):
        st.session_state.lista_calibraciones = []

# --- 4. CONCLUSIONES ---
st.divider()
st.subheader("✍️ Observaciones y Recomendaciones Finales")
obs_finales = st.text_area("Escriba aquí sus conclusiones", "Boquillas en buen estado. Se sugiere revisión de filtros.")

# --- 5. FUNCIÓN GENERAR WORD ---
def generar_word():
    doc = Document()
    
    # Estilo 2000s Limpio (Interlineado cero)
    style = doc.styles['Normal']
    style.font.name = 'Calibri'
    style.font.size = Pt(11)
    style.paragraph_format.space_after = Pt(0)
    style.paragraph_format.line_spacing = 1.0

    # ENCABEZADO CON LOGO
    section = doc.sections[0]
    header = section.header
    htable = header.add_table(rows=1, cols=2, width=Inches(6.5))
    
    # Cargar logo si existe
    if os.path.exists("logo.png"):
        h_cell1 = htable.cell(0, 0)
        h_cell1.paragraphs[0].add_run().add_picture("logo.png", width=Inches(1.2))
    
    h_cell2 = htable.cell(0, 1)
    p_header = h_cell2.paragraphs[0]
    p_header.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_header.add_run("Asesorías en Pulverización").font.size = Pt(12)

    # TITULO
    titulo = doc.add_paragraph("Informe Calibración Pulverizador")
    titulo.alignment = WD_ALIGN_PARAGRAPH.CENTER
    titulo.runs[0].font.size = Pt(14)
    titulo.runs[0].bold = True
    
    p_fecha = doc.add_paragraph(f"Fecha última visita: {fecha_visita.strftime('%d / %B / %Y')}")
    p_fecha.alignment = WD_ALIGN_PARAGRAPH.RIGHT

    # DATOS
    p_datos = doc.add_paragraph()
    p_datos.add_run("Cliente: ").bold = True
    p_datos.add_run(f"{cliente}\n")
    p_datos.add_run("Localidad: ").bold = True
    p_datos.add_run(f"{localidad}\n")
    p_datos.add_run("Equipo: ").bold = True
    p_datos.add_run(f"{equipo}")

    doc.add_paragraph()
    doc.add_heading("Diagnóstico situación:", level=1).runs[0].font.size = Pt(12)
    doc.add_paragraph(diag_situacion)
    
    doc.add_heading("Mantenimiento efectuado:", level=1).runs[0].font.size = Pt(12)
    doc.add_paragraph(mantenimiento)

    # TABLAS DE CALIBRACIÓN
    doc.add_heading("Resultados calibración:", level=1).runs[0].font.size = Pt(12)
    
    # ... (dentro del bucle de calibraciones)
    for idx, cal in enumerate(st.session_state.lista_calibraciones):
        p_cal = doc.add_paragraph(f"Calibración {idx+1} ({cal['l_ha']} L/ha):")
        run_cal = p_cal.runs[0]
        run_cal.bold = True
        run_cal.underline = True
        p_cal.paragraph_format.space_after = Pt(12) 
        
        table = doc.add_table(rows=0, cols=2)
        table.alignment = WD_TABLE_ALIGNMENT.LEFT
        
        res_data = [
            ("Boquilla a utilizar:", f"{cal['modelo']}"),
            ("Presión a utilizar:", f"{cal['presion']} bar"),
            ("Velocidad:", f"{cal['v']} km/h"),
            ("Tiempo en 100m:", f"{cal['t100']} seg"),
            ("Volumen registrado:", f"{cal['vol']} Litros"),
            ("Volumen aplicado:", f"{cal['l_ha']} L/ha"),
            ("Caudal Medido (1 min):", f"{cal['q_min']} L/min"),
            ("Desgaste detectado:", f"{cal['desgaste']}%")
        ]
        
        for label, val in res_data:
            row = table.add_row().cells
            row[0].paragraphs[0].add_run(label).bold = True
            row[1].text = val

    doc.add_paragraph()
    doc.add_heading("Observaciones y Recomendaciones:", level=1).runs[0].font.size = Pt(12)
    doc.add_paragraph(obs_finales)

    # FIRMA
    doc.add_paragraph("\n\n")
    firma = doc.add_paragraph("__________________________\nAtentamente,\nDiego Puga Fancelli\nIngeniero Agrónomo. Asesor en Pulverización.\n+56 9 9943 8167\npuga.agrosprayers@gmail.com")
    firma.alignment = WD_ALIGN_PARAGRAPH.RIGHT

    buf = BytesIO()
    doc.save(buf)
    return buf.getvalue()

# --- BOTÓN FINAL ---
if st.button("🚀 Generar Informe con todas las calibraciones"):
    if not st.session_state.lista_calibraciones:
        st.warning("Añade al menos una calibración antes de generar el informe.")
    else:
        doc_final = generar_word()
        st.download_button(
            label="Descargar Informe Word",
            data=doc_final,
            file_name=f"Informe_{cliente}.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        )