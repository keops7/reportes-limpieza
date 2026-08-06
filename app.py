import streamlit as st
import pandas as pd
from fpdf import FPDF
import calendar

st.set_page_config(page_title="Generador de Informes de Reservas", layout="centered")

st.title("📋 Generador de Informes Diarios (Entradas y Salidas)")
st.write("Suba el archivo de reservas para generar el informe mensual en formato tabla con detección automática de cambios el mismo día.")

uploaded_file = st.file_uploader("Subir archivo Excel (.xlsx)", type=["xlsx", "xls"])

def consolidar_todas_las_hojas(excel_file):
    """Lee todas las hojas del Excel y las unifica en un solo dataframe."""
    hojas = excel_file.sheet_names
    lista_dfs = []
    
    for hoja in hojas:
        try:
            df = pd.read_excel(excel_file, sheet_name=hoja)
            if not df.empty and len(df.columns) >= 3:
                df_sub = df.iloc[:, :4].copy()
                df_sub.columns = ['ENTRADA', 'SALIDA', 'VIVIENDA', 'NUMERO VIAJEROS']
                
                df_sub['ENTRADA'] = pd.to_datetime(df_sub['ENTRADA'], errors='coerce')
                df_sub['SALIDA'] = pd.to_datetime(df_sub['SALIDA'], errors='coerce')
                
                df_sub = df_sub.dropna(subset=['ENTRADA', 'SALIDA'])
                # Limpieza de nombre de vivienda para comparaciones exactas
                df_sub['VIVIENDA_CLEAN'] = df_sub['VIVIENDA'].astype(str).str.strip()
                lista_dfs.append(df_sub)
        except Exception:
            continue
            
    if lista_dfs:
        df_global = pd.concat(lista_dfs, ignore_index=True)
        return df_global.drop_duplicates()
    return pd.DataFrame()

def generar_resumen_diario_mes(df_global, fecha_inicio, fecha_fin):
    """Filtra por el rango de fechas del mes y consolida entradas/salidas identificando coincidencias."""
    rango_fechas = pd.date_range(start=fecha_inicio, end=fecha_fin, freq='D')
    filas_resumen = []
    
    # Creamos un conjunto (fecha, vivienda_normalizada) para búsquedas ultrarrápidas
    entradas_set = set(zip(df_global['ENTRADA'], df_global['VIVIENDA_CLEAN'].str.upper()))
    salidas_set = set(zip(df_global['SALIDA'], df_global['VIVIENDA_CLEAN'].str.upper()))
    
    for fecha in rango_fechas:
        df_ent = df_global[df_global['ENTRADA'] == fecha]
        df_sal = df_global[df_global['SALIDA'] == fecha]
        
        if df_ent.empty and df_sal.empty:
            continue
            
        list_entradas_raw = []
        for _, r in df_ent.iterrows():
            viv = r['VIVIENDA_CLEAN']
            viajeros = str(r['NUMERO VIAJEROS']).strip() if pd.notnull(r['NUMERO VIAJEROS']) else ""
            
            # Verificar si esta misma vivienda tiene SALIDA este mismo día
            es_cambio = (fecha, viv.upper()) in salidas_set
            
            texto_viv = f"{viv} ({viajeros})" if (viajeros and viajeros.lower() != 'nan') else viv
            list_entradas_raw.append({'texto': texto_viv, 'es_cambio': es_cambio})
                
        list_salidas_raw = []
        for _, r in df_sal.iterrows():
            viv = r['VIVIENDA_CLEAN']
            if viv and viv.lower() != 'nan':
                # Verificar si esta misma vivienda tiene ENTRADA este mismo día
                es_cambio = (fecha, viv.upper()) in entradas_set
                list_salidas_raw.append({'texto': viv, 'es_cambio': es_cambio})
        
        # Formato texto para vista previa en pantalla
        str_entradas_preview = "\n".join([f"{item['texto']} ⚠️ [CAMBIO]" if item['es_cambio'] else item['texto'] for item in list_entradas_raw]) if list_entradas_raw else "-"
        str_salidas_preview = "\n".join([f"{item['texto']} ⚠️ [CAMBIO]" if item['es_cambio'] else item['texto'] for item in list_salidas_raw]) if list_salidas_raw else "-"
        
        filas_resumen.append({
            'FECHA': fecha.strftime('%d/%m/%Y'),
            'ENTRADAS_RAW': list_entradas_raw,
            'SALIDAS_RAW': list_salidas_raw,
            'ENTRADAS': str_entradas_preview,
            'SALIDAS': str_salidas_preview,
            'Nº ENTRADAS': len(list_entradas_raw),
            'Nº SALIDAS': len(list_salidas_raw)
        })
        
    return pd.DataFrame(filas_resumen)

def crear_pdf(df_resumen, nombre_hoja):
    """Genera un PDF con formato tabla y resalta en rojo/negrita/subrayado las entradas y salidas coincidentes."""
    pdf = FPDF(orientation='P', unit='mm', format='A4')
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.add_page()
    
    # Título principal
    pdf.set_font("Helvetica", 'B', 14)
    pdf.set_text_color(30, 90, 150)
    pdf.cell(0, 8, f"REPORTE DIARIO DE ENTRADAS Y SALIDAS - {nombre_hoja.strip().upper()}", ln=True, align='C')
    pdf.ln(4)
    
    # Anchos de columna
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
        pdf.set_text_color(0, 0, 0) # Restaurar a negro

    imprimir_cabecera()
    
    def render_celda_lista(pdf, x, y, width, line_height, items_raw):
        """Escribe elemento por elemento aplicando formato especial (Rojo, Negrita, Subrayado) si hay cambio el mismo día."""
        pdf.set_xy(x, y)
        if not items_raw:
            pdf.set_font("Helvetica", '', 8)
            pdf.set_text_color(0, 0, 0)
            pdf.cell(width, line_height, "-", border=0, align='L')
            return
            
        for item in items_raw:
            if item['es_cambio']:
                pdf.set_font("Helvetica", 'BU', 8) # BOLD + UNDERLINE
                pdf.set_text_color(190, 30, 30)   # ROJO DE ADVERTENCIA
                texto_mostrar = f"{item['texto']} *"
            else:
                pdf.set_font("Helvetica", '', 8)
                pdf.set_text_color(0, 0, 0)
                texto_mostrar = item['texto']
                
            pdf.cell(width, line_height, texto_mostrar, border=0, align='L')
            y += line_height
            pdf.set_xy(x, y)
            
        pdf.set_font("Helvetica", '', 8)
        pdf.set_text_color(0, 0, 0)

    for idx, row in df_resumen.iterrows():
        fecha_str = str(row['FECHA'])
        items_ent = row['ENTRADAS_RAW']
        items_sal = row['SALIDAS_RAW']
        num_ent = str(row['Nº ENTRADAS'])
        num_sal = str(row['Nº SALIDAS'])
        
        max_lineas = max(len(items_ent), len(items_sal), 1)
        altura_linea = 4.5
        h_row = max_lineas * altura_linea
        y_start = pdf.get_y()
        
        if y_start + h_row > 270:
            pdf.add_page()
            imprimir_cabecera()
            y_start = pdf.get_y()

        # Fondo intercalado (Azul claro / Blanco)
        if idx % 2 == 0:
            pdf.set_fill_color(230, 242, 250)
        else:
            pdf.set_fill_color(255, 255, 255)
            
        # Dibujar rectángulo de fondo para la fila
        pdf.rect(10, y_start, total_w, h_row, style='F')

        # 1. FECHA
        pdf.cell(w_fecha, h_row, fecha_str, border=1, align='C')
        
        # 2. ENTRADAS
        x_ent = pdf.get_x()
        render_celda_lista(pdf, x_ent, y_start, w_entradas, altura_linea, items_ent)
        pdf.set_xy(x_ent, y_start)
        pdf.cell(w_entradas, h_row, "", border=1) # Dibujar borde exterior
        
        # 3. SALIDAS
        x_sal = x_ent + w_entradas
        render_celda_lista(pdf, x_sal, y_start, w_salidas, altura_linea, items_sal)
        pdf.set_xy(x_sal, y_start)
        pdf.cell(w_salidas, h_row, "", border=1) # Dibujar borde exterior
        
        # 4. SUMATORIOS
        x_num = x_sal + w_salidas
        pdf.set_xy(x_num, y_start)
        pdf.set_font("Helvetica", '', 8)
        pdf.set_text_color(0, 0, 0)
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
                    st.info("ℹ️ Las viviendas marcadas con **( * )** o **⚠️ [CAMBIO]** tienen salida y entrada el mismo día.")
                    
                    # Mostrar tabla sin columnas técnicas internas
                    st.dataframe(df_resumen[['FECHA', 'ENTRADAS', 'SALIDAS', 'Nº ENTRADAS', 'Nº SALIDAS']], use_container_width=True)
                    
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
