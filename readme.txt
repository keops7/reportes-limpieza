========================================================================
       SISTEMA DE GENERACIÓN DE INFORMES DIARIOS DE RESERVAS
========================================================================

DESCRIPCIÓN GENERAL
-------------------
Aplicación web desarrollada en Python con Streamlit para la automatización 
y gestión de informes mensuales de entradas y salidas de viviendas turísticas. 
Permite procesar libros completos de Excel (.xlsx) de reservas y generar 
reportes en formato PDF listos para imprimir o compartir.

------------------------------------------------------------------------
PRINCIPALES FUNCIONALIDADES
------------------------------------------------------------------------

1. CONSOLIDACIÓN AUTOMÁTICA DE DATOS GLOBAL:
   - Lee y unifica automáticamente TODAS las pestañas del libro Excel 
     subido en una única base de datos interna.
   - Elimina registros duplicados y filtra filas sin fechas válidas.

2. TRAZABILIDAD INTERMENSUAL DE SALIDAS (RESERVAS QUE CRUZAN DE MES):
   - Al seleccionar un mes específico para generar el informe, la aplicación 
     incluye las SALIDAS que corresponden a reservas iniciadas en meses anteriores 
     (por ejemplo, una entrada documentada en Julio cuya reserva finaliza en Agosto).

3. PROCESAMIENTO Y LIMPIEZA DE DATOS:
   - Detección automática del rango de fechas (primer y último día) de cada mes.
   - Limpieza de nombres de viviendas y extracción del número de viajeros/huéspedes.
   - Formato visual de listado por vivienda con saltos de línea legibles por cada día.
   - Generación de sumatorios diarios de total de Entradas y total de Salidas.

4. DISEÑO DE REPORTE PDF EN FORMATO TABLA PROFESIONAL:
   - Orientación vertical (A4 Portrait) optimizada para fácil lectura.
   - Formato de tabla con encabezado destacado en Azul Marino y texto blanco.
   - Filas intercaladas en colores Azul Claro y Blanco para una rápida identificación visual.
   - Manejo automático de salto de página manteniendo la cabecera de la tabla.

5. VISTA PREVIA Y DESCARGA DIRECTA:
   - Muestra una tabla interactiva previa en la propia web antes de descargar.
   - Descarga inmediata del informe en formato PDF con un solo clic.

------------------------------------------------------------------------
REQUISITOS Y LIBRERÍAS (requirements.txt)
------------------------------------------------------------------------
- streamlit
- pandas
- openpyxl
- fpdf2

------------------------------------------------------------------------
ESTRUCTURA DEL ARCHIVO EXCEL REQUERIDO
------------------------------------------------------------------------
Las hojas del archivo Excel deben mantener en sus primeras 4 columnas 
la siguiente estructura básica:
[ Columna 1: ENTRADA | Columna 2: SALIDA | Columna 3: VIVIENDA | Columna 4: HUÉSPEDES ]
