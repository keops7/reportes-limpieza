import streamlit as st
import pandas as pd
from fpdf import FPDF

st.set_page_config(page_title="Generador de Informes de Reservas", layout="centered")

st.title("📋 Generador de Informes Diarios (Entradas y Salidas)")
st.write("Suba el archivo de reservas en Excel para generar el informe diario agrupado de la pestaña que elija.")

# Botón para subir el fichero Excel
uploaded_file = st.file_uploader("Subir archivo Excel (.xlsx)", type=["xlsx", "xls"])

def generar_resumen_diario(df):
    """Procesa el dataframe para agrupar entradas y salidas por fecha (DD/MM/YYYY) con saltos de línea."""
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
        df_ent = df[df.iloc[:, 0] == fecha]
        df_sal = df[df.iloc[:, 1] == fecha]
        
        if df_ent.empty and df_sal.empty:
            continue
            
        # Lista de entradas: Vivienda (Nº Viajeros)
        list_entradas = []
        for _, r in df_ent.iterrows():
            viv = str(r.iloc[2]).strip() if pd.notnull(r.iloc[2]) else ""
            viajeros = str(r.iloc[3]).strip() if pd.notnull(r.iloc[3]) else ""
            if viajeros:
                list_entradas.append(f"{viv} ({viajeros})")
            else:
                list_entradas.append(f"{viv}")
                
        # Lista de salidas: Vivienda
        list_salidas = []
        for _, r in df_sal.iterrows():
            viv = str(r.iloc[2]).strip() if pd.notnull(r.iloc[2]) else ""
            if viv:
                list_salidas.append(viv)
                
        # Unir por saltos de línea (\n)
        str_entradas = "\n".join(list_entradas) if list_entradas else "-"
        str_salidas = "\n".join(list_salidas) if list_salidas else "-"
        
        filas_resumen.append({
            'FECHA': fecha.strftime('%d/%m/%Y'),
            'ENTRADAS': str_entradas,
            'SALIDAS': str_salidas,
            'Nº ENTRADAS': len(list_entradas),
            'Nº SALIDAS': len(list_salidas)
        })
        
    return pd.DataFrame(filas_resumen)

def crear_pdf(df_resumen, nombre_hoja):
    """Genera un PDF en formato vertical (Portrait) con retorno de carro por vivienda."""
    pdf = FPDF(orientation='P', unit='mm', format='A4')
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.add_page()
    
    # Título principal
    pdf.set_font("Helvetica", 'B', 14)
    pdf.cell(0, 8, f"REPORTE DIARIO DE ENTRADAS Y SALIDAS - {nombre_hoja.strip().upper()}", ln=True, align='C')
    pdf.ln(4)
    
    # Anchos para formato Vertical A4 (Suma total = 190 mm)
    w_fecha = 22
    w_entradas = 75
    w_salidas = 65
    w_num_ent = 14
    w_num_sal = 14
    
    def imprimir_cabecera():
        pdf.set_font("Helvetica", 'B', 8)
        pdf.set_fill_color(220, 220, 220)
        pdf.cell(w_fecha, 7, "FECHA", border=1, align='C', fill=True)
        pdf.cell(w_entradas, 7, "ENTRADAS (VIVIENDA Y HUÉSPEDES)", border=1, align='C', fill=True)
        pdf.cell(w_salidas, 7, "SALIDAS (VIVIENDA)", border=1, align='C', fill=True)
        pdf.cell(w_num_ent, 7, "ENT.", border=1, align='C', fill=True)
        pdf.cell(w_num_sal, 7, "SAL.", border=1, align='C', fill=True)
        pdf.ln()

    imprimir_cabecera()
    
    # Filas de datos
    pdf.set_font("Helvetica", '', 8)
    
    for _, row in df_resumen.iterrows():
        fecha_str = str(row['FECHA'])
        ent_str = str(row['ENTRADAS'])
        sal_str = str(row['SALIDAS'])
        num_ent = str(row['Nº ENTRADAS'])
        num_sal = str(row['Nº SALIDAS'])
        
        # Calcular cuántas líneas tiene cada celda
        lineas_ent = len(ent_str.split('\n'))
        lineas_sal = len(sal_str.split('\n'))
        max_lineas = max(lineas_ent, lineas_sal, 1)
        
        altura_linea = 4.5
        h_row = max_lineas * altura_linea
        
        y_start = pdf.get_y()
        
        # Si la fila sobrepasa la página, añadir página e imprimir cabecera
        if y_start + h_row > 270:
            pdf.add_page()
            imprimir_cabecera()
            pdf.set_font("Helvetica", '', 8)
            y_start = pdf.get_y()

        # 1. Columna FECHA
        pdf.cell(w_fecha, h_row, fecha_str, border=1, align='C')
        
        # 2. Columna ENTRADAS (MultiCell)
        x_curr = pdf.get_x()
        pdf.multi_cell(w_entradas, altura_linea, ent_str, border=1, align='L')
        pdf.set_xy(x_curr + w_entradas, y_start)
        
        # 3. Columna SALIDAS (MultiCell)
        x_curr = pdf.get_x()
        pdf.multi_cell(w_salidas, altura_linea, sal_str, border=1, align='L')
        pdf.set_xy(x_curr + w_salidas, y_start)
        
        # 4. Sumatorios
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
            df_resumen = generar_resumen_diario(df_raw)
            
            if not df_resumen.empty:
                st.subheader(f"Vista previa del Reporte Diario - {hoja_seleccionada}")
                st.dataframe(df_resumen, use_container_width=True)
                
                pdf_bytes = crear_pdf(df_resumen, hoja_seleccionada)
                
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
