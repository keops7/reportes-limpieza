import streamlit as st
import pandas as pd
from fpdf import FPDF
import calendar

st.set_page_config(page_title="Generador de Informes de Reservas", layout="centered")

st.title("📋 Generador de Informes Diarios (Entradas y Salidas)")
st.write("Suba el archivo de reservas para generar el informe mensual consolidado en formato tabla.")

uploaded_file = st.file_uploader("Subir archivo Excel (.xlsx)", type=["xlsx", "xls"])

def consolidar_todas_las_hojas(excel_file):
    """Lee todas las hojas del Excel y las unifica en un solo dataframe."""
    hojas = excel_file.sheet_names
    lista_dfs = []
    
    for hoja in hojas:
        try:
            df = pd.read_excel(excel_file, sheet_name=hoja)
            if not df.empty and len(df.columns) >= 4:
                df_sub = df.iloc[:, :4].copy()
                df_sub.columns = ['ENTRADA', 'SALIDA', 'VIVIENDA', 'NUMERO VIAJEROS']
                
                df_sub['ENTRADA'] = pd.to_datetime(df_sub['ENTRADA'], errors='coerce')
                df_sub['SALIDA'] = pd.to_datetime(df_sub['SALIDA'], errors='coerce')
                
                df_sub = df_sub.dropna(subset=['ENTRADA', 'SALIDA'])
                lista_dfs.append(df_sub)
        except Exception:
            continue
            
    if lista_dfs:
        df_global = pd.concat(lista_dfs, ignore_index=True)
        return df_global.drop_duplicates()
    return pd.DataFrame()

def generar_resumen_diario_mes(df_global, fecha_inicio, fecha_fin):
    """Filtra por el rango de fechas del mes y consolida entradas/salidas diarias."""
    rango_fechas = pd.date_range(start=fecha_inicio, end=fecha_fin, freq='D')
    filas_resumen = []
    
    for fecha in rango_fechas:
        df_ent = df_global[df_global['ENTRADA'] == fecha]
        df_sal = df_global[df_global['SALIDA'] == fecha]
        
        if df_ent.empty and df_sal.empty:
            continue
            
        list_entradas = []
        for _, r in df_ent.iterrows():
            viv = str(r['VIVIENDA']).strip() if pd.notnull(r['VIVIENDA']) else ""
            viajeros = str(r['NUMERO VIAJEROS']).strip() if pd.notnull(r['NUMERO VIAJEROS']) else ""
            if viajeros and viajeros.lower() != 'nan':
                list_entradas.append(f"{viv} ({viajeros})")
            else:
                list_entradas.append(f"{viv}")
                
        list_salidas = []
        for _, r in df_sal.iterrows():
            viv = str(r['VIVIENDA']).strip() if pd.notnull(r['VIVIENDA']) else ""
            if viv and viv.lower() != 'nan':
                list_salidas.append(viv)
                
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
    """Genera un PDF en formato tabla vertical con colores de filas intercalados (Azul y Blanco)."""
    pdf = FPDF(orientation='P', unit='mm', format='A4')
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.add_page()
    
    # Título principal en Azul
    pdf.set_font("Helvetica", 'B', 14)
    pdf.set_text_color(30, 90, 150)
    pdf.cell(0, 8, f"REPORTE DIARIO DE ENTRADAS Y SALIDAS - {nombre_hoja.strip().upper()}", ln=True, align='C')
    pdf.ln(4)
    
    # Anchos de columna (Suma total = 190 mm para A4 vertical)
    w_fecha = 22
    w_entradas = 75
    w_salidas = 65
    w_num_ent = 14
    w_num_sal = 14
    total_w = w_fecha + w_entradas + w_salidas + w_num_ent + w_num_sal
    
    def imprimir_cabecera():
        pdf.set_font("Helvetica", 'B', 8)
        pdf.set_fill_color(30, 90, 150)   # Azul marino
        pdf.set_text_color(255, 255, 255) # Texto blanco
        pdf.cell(w_fecha, 8, "FECHA", border=1, align='C', fill=True)
        pdf.cell(w_entradas, 8, "ENTRADAS (VIVIENDA Y HUÉSPEDES)", border=1, align='C', fill=True)
        pdf.cell(w_salidas, 8, "SALIDAS (VIVIENDA)", border=1, align='C', fill=True)
        pdf.cell(w_num_ent, 8, "ENT.", border=1, align='C', fill=True)
        pdf.cell(w_num_sal, 8, "SAL.", border=1, align='C', fill=True)
        pdf.ln()
        pdf.set_text_color(0, 0, 0) # Restaurar texto a negro

    imprimir_cabecera()
    pdf.set_font("Helvetica", '', 8)
    
    for idx, row in df_resumen.iterrows():
        fecha_str = str(row['FECHA'])
        ent_str = str(row['ENTRADAS'])
        sal_str = str(row['SALIDAS'])
        num_ent = str(row['Nº ENTRADAS'])
        num_sal = str(row['Nº SALIDAS'])
        
        lineas_ent = len(ent_str.split('\n'))
        lineas_sal = len(sal_str.split('\n'))
        max_lineas = max(lineas_ent, lineas_sal, 1)
        
        altura_linea = 4.5
        h_row = max_lineas * altura_linea
        y_start = pdf.get_y()
        
        if y_start + h_row > 270:
            pdf.add_page()
            imprimir_cabecera()
            pdf.set_font("Helvetica", '', 8)
            y_start = pdf.get_y()

        # Fondo intercalado: Azul suave en pares, Blanco en impares
        if idx % 2 == 0:
            pdf.set_fill_color(230, 242, 250)
        else:
            pdf.set_fill_color(255, 255, 255)
            
        # Dibujar rectángulo de fondo para la fila
        pdf.rect(10, y_start, total_w, h_row, style='F')

        # Celdas con bordes visibles
        pdf.cell(w_fecha, h_row, fecha_str, border=1, align='C')
        
        x_curr = pdf.get_x()
        pdf.multi_cell(w_entradas, altura_linea, ent_str, border=1, align='L')
        pdf.set_xy(x_curr + w_entradas, y_start)
        
        x_curr = pdf.get_x()
        pdf.multi_cell(w_salidas, altura_linea, sal_str, border=1, align='L')
        pdf.set_xy(x_curr + w_salidas, y_start)
        
        pdf.cell(w_num_ent, h_row, num_ent, border=1, align='C')
        pdf.cell(w_num_sal, h_row, num_sal, border=1, align='C')
        
        pdf.ln(h_row)

    output = pdf.output()
    if isinstance(output, str):
        return output.encode('latin-1', errors='replace')
    return bytes(output)

if uploaded_file is not None:
    excel_file = pd.ExcelFile(uploaded_file)
    hojas_disponibles = excel_file.sheet_names
    
    df_global = consolidar_todas_las_hojas(excel_file)
    
    hoja_seleccionada = st.selectbox("Seleccione el mes/hoja a consultar:", hojas_disponibles)
    
    if hoja_seleccionada and not df_global.empty:
        df_hoja_sel = pd.read_excel(uploaded_file, sheet_name=hoja_seleccionada)
        if not df_hoja_sel.empty and len(df_hoja_sel.columns) >= 2:
            fechas_ent = pd.to_datetime(df_hoja_sel.iloc[:, 0], errors='coerce').dropna()
            fechas_sal = pd.to_datetime(df_hoja_sel.iloc[:, 1], errors='coerce').dropna()
            
            if not fechas_ent.empty or not fechas_sal.empty:
                fecha_ref = fechas_ent.iloc[0] if not fechas_ent.empty else fechas_sal.iloc[0]
                
                primer_dia = fecha_ref.replace(day=1)
                ultimo_dia_num = calendar.monthrange(fecha_ref.year, fecha_ref.month)[1]
                ultimo_dia = fecha_ref.replace(day=ultimo_dia_num)
                
                df_resumen = generar_resumen_diario_mes(df_global, primer_dia, ultimo_dia)
                
                if not df_resumen.empty:
                    st.subheader(f"Vista previa del Reporte Diario - {hoja_seleccionada}")
                    st.info("ℹ️ Este reporte incluye salidas de reservas iniciadas en meses anteriores.")
                    st.dataframe(df_resumen, use_container_width=True)
                    
                    pdf_bytes = crear_pdf(df_resumen, hoja_seleccionada)
                    
                    st.download_button(
                        label="📥 Descargar Reporte en PDF",
                        data=pdf_bytes,
                        file_name=f"Reporte_Diario_{hoja_seleccionada.strip()}.pdf",
                        mime="application/pdf"
                    )
                else:
                    st.info("No hay entradas ni salidas registradas para este mes.")
            else:
                st.warning("No se detectaron fechas válidas en la pestaña seleccionada.")
