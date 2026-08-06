import streamlit as st
import pandas as pd
from fpdf import FPDF
import io

st.set_page_config(page_title="Generador de Informes de Reservas", layout="wide")

st.title("📋 Generador de Informes Diarios (Entradas y Salidas)")
st.write("Suba el archivo de reservas en Excel para generar el informe diario agrupado de la pestaña que elija.")

# Botón para subir el fichero Excel
uploaded_file = st.file_uploader("Subir archivo Excel (.xlsx)", type=["xlsx", "xls"])

def generar_resumen_diario(df):
    """Procesa el dataframe para agrupar entradas y salidas por fecha (DD/MM/YYYY)."""
    # Convertir a datetime
    df.iloc[:, 0] = pd.to_datetime(df.iloc[:, 0], errors='coerce') # ENTRADA
    df.iloc[:, 1] = pd.to_datetime(df.iloc[:, 1], errors='coerce') # SALIDA
    
    # Obtener todas las fechas únicas presentes en entradas o salidas
    fechas_entradas = df.iloc[:, 0].dropna()
    fechas_salidas = df.iloc[:, 1].dropna()
    
    if fechas_entradas.empty and fechas_salidas.empty:
        return pd.DataFrame()
        
    fecha_min = min(fechas_entradas.min() if not fechas_entradas.empty else fechas_salidas.min(),
                    fechas_salidas.min() if not fechas_salidas.empty else fechas_entradas.min())
    fecha_max = max(fechas_entradas.max() if not fechas_entradas.empty else fechas_salidas.max(),
                    fechas_salidas.max() if not fechas_salidas.empty else fechas_entradas.max())
    
    rango_fechas = pd.date_range(start=fecha_min, end=fecha_max, freq='D')
    
    filas_resumen = []
    
    for fecha in rango_fechas:
        # Entradas del día
        df_ent = df[df.iloc[:, 0] == fecha]
        # Salidas del día
        df_sal = df[df.iloc[:, 1] == fecha]
        
        # Si no hay movimiento ese día, se omite o se procesa según preferencia
        if df_ent.empty and df_sal.empty:
            continue
            
        # Construir lista de entradas con formato: VIVIENDA (Nº VIAJEROS)
        list_entradas = []
        for _, r in df_ent.iterrows():
            viv = str(r.iloc[2]).strip() if pd.notnull(r.iloc[2]) else ""
            viajeros = str(r.iloc[3]).strip() if pd.notnull(r.iloc[3]) else ""
            if viajeros:
                list_entradas.append(f"{viv} ({viajeros})")
            else:
                list_entradas.append(f"{viv}")
                
        # Construir lista de salidas con formato: VIVIENDA
        list_salidas = []
        for _, r in df_sal.iterrows():
            viv = str(r.iloc[2]).strip() if pd.notnull(r.iloc[2]) else ""
            if viv:
                list_salidas.append(viv)
                
        filas_resumen.append({
            'FECHA': fecha.strftime('%d/%m/%Y'),
            'ENTRADAS': " ".join(list_entradas) if list_entradas else "-",
            'SALIDAS': " ".join(list_salidas) if list_salidas else "-",
            'Nº ENTRADAS': len(list_entradas),
            'Nº SALIDAS': len(list_salidas)
        })
        
    return pd.DataFrame(filas_resumen)

def crear_pdf(df_resumen, nombre_hoja):
    """Genera un PDF en formato apaisado (Landscape) para mayor legibilidad."""
    pdf = FPDF(orientation='L', unit='mm', format='A4')
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.add_page()
    
    # Título principal
    pdf.set_font("Helvetica", 'B', 14)
    pdf.cell(0, 8, f"REPORTE DIARIO DE ENTRADAS Y SALIDAS - {nombre_hoja.strip().upper()}", ln=True, align='C')
    pdf.ln(4)
    
    # Anchos para formato Horizontal A4 (Ancho total disponible ~277mm)
    w_fecha = 25
    w_entradas = 115
    w_salidas = 85
    w_num_ent = 26
    w_num_sal = 26
    
    # Encabezados de la tabla
    pdf.set_font("Helvetica", 'B', 9)
    pdf.set_fill_color(220, 220, 220)
    
    pdf.cell(w_fecha, 7, "FECHA", border=1, align='C', fill=True)
    pdf.cell(w_entradas, 7, "ENTRADAS (VIVIENDA Y HUÉSPEDES)", border=1, align='C', fill=True)
    pdf.cell(w_salidas, 7, "SALIDAS (VIVIENDA)", border=1, align='C', fill=True)
    pdf.cell(w_num_ent, 7, "Nº ENTRADAS", border=1, align='C', fill=True)
    pdf.cell(w_num_sal, 7, "Nº SALIDAS", border=1, align='C', fill=True)
    pdf.ln()
    
    # Filas de datos
    pdf.set_font("Helvetica", '', 8)
    
    for _, row in df_resumen.iterrows():
        fecha_str = str(row['FECHA'])
        ent_str = str(row['ENTRADAS'])
        sal_str = str(row['SALIDAS'])
        num_ent = str(row['Nº ENTRADAS'])
        num_sal = str(row['Nº SALIDAS'])
        
        # Calcular altura según el texto más largo
        # 115mm caben aprox 75 caracteres por línea; 85mm caben aprox 55 caracteres por línea.
        lines_ent = (len(ent_str) // 75) + 1
        lines_sal = (len(sal_str) // 55) + 1
        max_lines = max(lines_ent, lines_sal, 1)
        h_row = max(6, max_lines * 5)
        
        # Coordenadas X, Y actuales
        x_start = pdf.get_x()
        y_start = pdf.get_y()
        
        # Verificar si la fila cabe en la página
        if y_start + h_row > 195:
            pdf.add_page()
            # Reimprimir encabezados en nueva página
            pdf.set_font("Helvetica", 'B', 9)
            pdf.set_fill_color(220, 220, 220)
            pdf.cell(w_fecha, 7, "FECHA", border=1, align='C', fill=True)
            pdf.cell(w_entradas, 7, "ENTRADAS (VIVIENDA Y HUÉSPEDES)", border=1, align='C', fill=True)
            pdf.cell(w_salidas, 7, "SALIDAS (VIVIENDA)", border=1, align='C', fill=True)
            pdf.cell(w_num_ent, 7, "Nº ENTRADAS", border=1, align='C', fill=True)
            pdf.cell(w_num_sal, 7, "Nº SALIDAS", border=1, align='C', fill=True)
            pdf.ln()
            pdf.set_font("Helvetica", '', 8)
            x_start = pdf.get_x()
            y_start = pdf.get_y()

        # Columna FECHA
        pdf.cell(w_fecha, h_row, fecha_str, border=1, align='C')
        
        # Columna ENTRADAS (MultiCell)
        x_curr = pdf.get_x()
        pdf.multi_cell(w_entradas, 5, ent_str, border=1, align='L')
        pdf.set_xy(x_curr + w_entradas, y_start)
        
        # Columna SALIDAS (MultiCell)
        x_curr = pdf.get_x()
        pdf.multi_cell(w_salidas, 5, sal_str, border=1, align='L')
        pdf.set_xy(x_curr + w_salidas, y_start)
        
        # Sumatorios
        pdf.cell(w_num_ent, h_row, num_ent, border=1, align='C')
        pdf.cell(w_num_sal, h_row, num_sal, border=1, align='C')
        pdf.ln(h_row)

    return bytes(pdf.output())

if uploaded_file is not None:
    excel_file = pd.ExcelFile(uploaded_file)
    hojas_disponibles = excel_file.sheet_names
    
    hoja_seleccionada = st.selectbox("Seleccione la hoja/mes a procesar:", hojas_disponibles)
    
    if hoja_seleccionada:
        df_raw = pd.read_excel(uploaded_file, sheet_name=hoja_seleccionada)
        
        if not df_raw.empty and len(df_raw.columns) >= 4:
            # Procesar el resumen diario agrupado
            df_resumen = generar_resumen_diario(df_raw)
            
            if not df_resumen.empty:
                st.subheader(f"Vista previa del Reporte Diario - {hoja_seleccionada}")
                st.dataframe(df_resumen, use_container_width=True)
                
                # Generar PDF
                pdf_bytes = crear_pdf(df_resumen, hoja_seleccionada)
                
                # Botón de descarga
                st.download_button(
                    label="📥 Descargar Reporte en PDF",
                    data=pdf_bytes,
                    file_name=f"Reporte_Diario_{hoja_seleccionada.strip()}.pdf",
                    mime="application/pdf"
                )
            else:
                st.info("No hay fechas válidas de entrada o salida en la hoja seleccionada.")
        else:
            st.warning("La hoja seleccionada no contiene suficientes datos.")
