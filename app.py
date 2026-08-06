import streamlit as st
import pandas as pd
from fpdf import FPDF
import io

st.set_page_config(page_title="Generador de Informes de Reservas", layout="centered")

st.title("📋 Generador de Informes en PDF")
st.write("Suba el archivo de reservas en Excel para generar el reporte de la pestaña que elija.")

# Botón para subir el fichero Excel
uploaded_file = st.file_uploader("Subir archivo Excel (.xlsx)", type=["xlsx", "xls"])

def crear_pdf(df, nombre_hoja):
    """Función para construir el PDF a partir del DataFrame cargado."""
    pdf = FPDF(orientation='P', unit='mm', format='A4')
    pdf.add_page()
    
    # Configuración de fuente y título principal
    pdf.set_font("Helvetica", 'B', 16)
    pdf.cell(0, 10, f"Reporte de Reservas - {nombre_hoja}", ln=True, align='C')
    pdf.ln(5)
    
    # Encabezados de la tabla (Columnas A a D)
    pdf.set_font("Helvetica", 'B', 10)
    pdf.set_fill_color(230, 230, 230)
    
    ancho_columnas = [35, 35, 75, 45]  # Anchos proporcionales para A4 (Suma = 190mm)
    headers = list(df.columns[:4])
    
    for i, header in enumerate(headers):
        pdf.cell(ancho_columnas[i], 8, str(header).upper(), border=1, align='C', fill=True)
    pdf.ln()
    
    # Filas de datos
    pdf.set_font("Helvetica", '', 9)
    for _, row in df.iterrows():
        # Formateo de fechas si aplican
        col_a = row.iloc[0].strftime('%Y-%m-%d') if isinstance(row.iloc[0], pd.Timestamp) else str(row.iloc[0] if pd.notnull(row.iloc[0]) else "")
        col_b = row.iloc[1].strftime('%Y-%m-%d') if isinstance(row.iloc[1], pd.Timestamp) else str(row.iloc[1] if pd.notnull(row.iloc[1]) else "")
        col_c = str(row.iloc[2]) if pd.notnull(row.iloc[2]) else ""
        col_d = str(row.iloc[3]) if pd.notnull(row.iloc[3]) else ""
        
        pdf.cell(ancho_columnas[0], 7, col_a, border=1, align='C')
        pdf.cell(ancho_columnas[1], 7, col_b, border=1, align='C')
        pdf.cell(ancho_columnas[2], 7, col_c[:35], border=1, align='L') # Cortar texto largo si excede
        pdf.cell(ancho_columnas[3], 7, col_d[:20], border=1, align='C')
        pdf.ln()
        
    return pdf.output(dest='S').encode('latin-1', errors='replace')

if uploaded_file is not None:
    # Cargar las pestañas del libro de Excel
    excel_file = pd.ExcelFile(uploaded_file)
    hojas_disponibles = excel_file.sheet_names
    
    # Desplegable para seleccionar la hoja a reportar
    hoja_seleccionada = st.selectbox("Seleccione la hoja/mes a procesar:", hojas_disponibles)
    
    if hoja_seleccionada:
        # Leer la hoja seleccionada
        df = pd.read_excel(uploaded_file, sheet_name=hoja_seleccionada)
        
        if not df.empty and len(df.columns) >= 4:
            # Asegurar que la fecha de entrada es tipo datetime y ordenar por ella
            df.iloc[:, 0] = pd.to_datetime(df.iloc[:, 0], errors='coerce')
            df = df.sort_values(by=df.columns[0]).reset_index(drop=True)
            
            # Vista previa en la web (solo columnas A a D)
            st.subheader(f"Vista previa de {hoja_seleccionada} (Ordenado por Fecha de Entrada)")
            st.dataframe(df.iloc[:, :4])
            
            # Generar el PDF
            pdf_bytes = crear_pdf(df.iloc[:, :4], hoja_seleccionada)
            
            # Botón de descarga
            st.download_button(
                label="📥 Descargar Reporte en PDF",
                data=pdf_bytes,
                file_name=f"Reporte_Reservas_{hoja_seleccionada.strip()}.pdf",
                mime="application/pdf"
            )
        else:
            st.warning("La hoja seleccionada no contiene suficientes datos o columnas para generar el reporte.")