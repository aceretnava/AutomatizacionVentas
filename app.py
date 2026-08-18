import streamlit as st
import pandas as pd
import numpy as np
from datetime import datetime
import io
import zipfile

def mi_logica_de_procesamiento(df_a, df_b):

    ###################### PASO 1 ############################

    # Carga de datos y limpieza inicial
    df_consolidados = df_a.copy()
    df_consolidados = df_consolidados.dropna(how='all', axis=1)
    df_consolidados.columns = df_consolidados.columns.astype(str).str.strip()

    df_promociones = df_b.copy()
    df_promociones.columns = df_promociones.columns.str.strip()

    # IMPORTANTE: Filtrar filas de "Total" ANTES para evitar que estorben en los cálculos o rellenos
    mascara_total = df_consolidados.astype(str).apply(lambda col: col.str.contains('Total', case=False, na=False))
    df_consolidados = df_consolidados[~mascara_total.any(axis=1)].copy()


    # Normalizar celdas
    def normalizar_codigos(serie):
        # Convierte a texto, quita espacios en los extremos, elimina el .0 final y vuelve los 'nan' o vacíos a nulos (NaN)
        return serie.astype(str).str.strip().str.replace(r'\.0$', '', regex=True).replace(['nan', ''], np.nan)

    # Normalizar el DataFrame de Promociones
    df_promociones['Ciclo.[Ciclo]'] = normalizar_codigos(df_promociones['Ciclo.[Ciclo]'])
    df_promociones['CV'] = normalizar_codigos(df_promociones['CV'])

    df_promociones['Cantidad Vendida Promo Real'] = pd.to_numeric(df_promociones['Cantidad Vendida Promo Real'], errors='coerce').fillna(0)
    df_promociones = df_promociones.groupby(['Ciclo.[Ciclo]', 'CV'], as_index=False)['Cantidad Vendida Promo Real'].sum()



    # Llenar celdas vacías hacia abajo (ffill)
    # Cualquier espacio en blanco sea un NaN y rellenar
    df_consolidados['Ciclo'] = df_consolidados['Ciclo'].replace(r'^\s*$', np.nan, regex=True).ffill()
    df_consolidados['CV Padre'] = df_consolidados['CV Padre'].replace(r'^\s*$', np.nan, regex=True).ffill()

    # Normalización para el formato correcto
    df_consolidados['Ciclo'] = normalizar_codigos(df_consolidados['Ciclo'])
    df_consolidados['CV Padre'] = normalizar_codigos(df_consolidados['CV Padre'])
    df_consolidados['CV Hijo'] = normalizar_codigos(df_consolidados['CV Hijo'])

    # Crear el diccionario de búsqueda (Ciclo + CV -> Cantidad Vendida)
    dict_promociones = df_promociones.set_index(['Ciclo.[Ciclo]', 'CV'])['Cantidad Vendida Promo Real'].to_dict()

    # Buscar CV Padre (usando Ciclo + CV Padre para asegurar que coincida el ciclo)
    df_consolidados['Unidades Estimadas Codigo padre'] = df_consolidados.set_index(['Ciclo', 'CV Padre']).index.map(dict_promociones.get)

    # Buscar CV Hijo (usando Ciclo + CV Hijo)
    df_consolidados['unidades individuales'] = df_consolidados.set_index(['Ciclo', 'CV Hijo']).index.map(dict_promociones.get)

    # Identificar si hay combinaciones repetidas de Ciclo + CV Hijo
    duplicados_hijo = df_consolidados.duplicated(subset=['Ciclo', 'CV Hijo'], keep='first')

    # A las filas que sean duplicadas, se quedan nulas
    df_consolidados.loc[duplicados_hijo, 'unidades individuales'] = np.nan


    # Calculos matemáticos
    # Convertir columnas a numérico (cualquier texto no válido se vuelve NaN)
    df_consolidados['Unidades Estimadas Codigo padre'] = pd.to_numeric(df_consolidados['Unidades Estimadas Codigo padre'], errors='coerce')
    df_consolidados['Cantidad Kits'] = pd.to_numeric(df_consolidados['Cantidad Kits'], errors='coerce')
    df_consolidados['unidades individuales'] = pd.to_numeric(df_consolidados['unidades individuales'], errors='coerce')

    # Unidades abiertas = Kits * Unidades Estimadas
    df_consolidados['unidades abiertas'] = df_consolidados['Cantidad Kits'] * df_consolidados['Unidades Estimadas Codigo padre']

    df_consolidados['unidades totales'] = np.nan
    df_consolidados['unidades totales'] = ( 
        #df_consolidados['Unidades Estimadas Codigo padre'] + 
        df_consolidados['unidades abiertas'].fillna(0) + 
        df_consolidados['unidades individuales'].fillna(0)
    )

    # Limpieza final y exportación
    # Reemplazar los NaN por un espacio en blanco para que Excel no muestre errores feos
    columnas_calculadas = ['Unidades Estimadas Codigo padre', 'unidades abiertas', 'unidades individuales', 'unidades totales']
    for col in columnas_calculadas:
        df_consolidados[col] = df_consolidados[col].fillna('')


    ################### PASO 2  ###########################

    # Borrar padres del archivo de promociones
    llaves_padres_consolidados = set(zip(df_consolidados['Ciclo'], df_consolidados['CV Padre']))
    mascara_mantener_promos = ~df_promociones.set_index(['Ciclo.[Ciclo]', 'CV']).index.isin(llaves_padres_consolidados)
    df_promociones_sin_padres = df_promociones[mascara_mantener_promos].copy()

    # Solo se quedan 3 columnas
    columnas_finales = ['Ciclo.[Ciclo]', 'CV', 'Cantidad Vendida Promo Real']
    df_promociones_sin_padres = df_promociones_sin_padres[columnas_finales]

    # Consolidad CV Hijos para evitar duplicados
    # Temporalmente convertimos las unidades a numérico para poder sumarlas bien
    df_consolidados_temp = df_consolidados.copy()
    df_consolidados_temp['unidades totales'] = pd.to_numeric(df_consolidados_temp['unidades totales'], errors='coerce').fillna(0)
    
    df_hijos_agrupados = df_consolidados_temp.groupby(['Ciclo', 'CV Hijo'], as_index=False)['unidades totales'].sum()

    # Filtrar hijos que quedaron con 0 para no ensuciar  archivo
    df_hijos_agrupados = df_hijos_agrupados[df_hijos_agrupados['unidades totales'] > 0]

    # Preparar las nuveas filas de hijos con formato correcto
    df_nuevas_filas_hijos = pd.DataFrame(columns=columnas_finales)
    df_nuevas_filas_hijos['Ciclo.[Ciclo]'] = df_hijos_agrupados['Ciclo']
    df_nuevas_filas_hijos['CV'] = df_hijos_agrupados['CV Hijo']
    df_nuevas_filas_hijos['Cantidad Vendida Promo Real'] = df_hijos_agrupados['unidades totales']

    # Eliminar hijos viejos
    llaves_nuevos_hijos = set(zip(df_nuevas_filas_hijos['Ciclo.[Ciclo]'], df_nuevas_filas_hijos['CV']))
    mascara_sin_hijos_viejos = ~df_promociones_sin_padres.set_index(['Ciclo.[Ciclo]', 'CV']).index.isin(llaves_nuevos_hijos)
    df_promociones_sin_padres = df_promociones_sin_padres[mascara_sin_hijos_viejos].copy()

    # Unir y ordenar
    df_promociones_final = pd.concat([df_promociones_sin_padres, df_nuevas_filas_hijos], ignore_index=True)
    df_promociones_final = df_promociones_final.sort_values(by='Ciclo.[Ciclo]', ascending=True).reset_index(drop=True)

    # Devolver las tablas directamente a Streamlit
    return df_consolidados, df_promociones_final

# ---------------------------------------------------------
# CÓDIGO DE STREAMLIT

def convertir_df_a_excel(df):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df.to_excel(writer, index=False, sheet_name='Resultado')
    output.seek(0)
    return output

def crear_zip(excel_1, excel_2, nombre_1, nombre_2):
    zip_buffer = io.BytesIO()
    with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zip_file:
        zip_file.writestr(nombre_1, excel_1.getvalue())
        zip_file.writestr(nombre_2, excel_2.getvalue())
    zip_buffer.seek(0)
    return zip_buffer

st.title("AUTOMATIZACIÓN DE ARCHIVOS CONSOLIDACIÓN Y PLANEACIÓN")
archivo_1 = st.file_uploader("Sube el archivo de consolidado", type=["xlsx", "xls"])
archivo_2 = st.file_uploader("Sube el archivo de planeación", type=["xlsx", "xls"])

if archivo_1 is not None and archivo_2 is not None:
    if st.button("Procesar Archivos"):
        with st.spinner('Procesando datos...'):
            # Leer archivos
            df1 = pd.read_excel(archivo_1, skiprows=1, sheet_name = 'Resumen ')
            df2 = pd.read_excel(archivo_2)


            # se llama a la función que contiene la lógica de procesamiento
            df_resultado_1, df_resultado_2 = mi_logica_de_procesamiento(df1, df2)

            # Convertir y descargar...
            excel_1 = convertir_df_a_excel(df_resultado_1)
            excel_2 = convertir_df_a_excel(df_resultado_2)

            # Nombres de los archivos
            timestamp_actual = datetime.now().strftime("%M%S")
            nombre_archivo_1 = f"ConsolidadoPlaneacion_{timestamp_actual}.xlsx"
            nombre_archivo_2 = f"Resumen_{timestamp_actual}.xlsx"
            
            st.success("¡Archivos procesados!")

            archivo_zip = crear_zip(excel_1, excel_2, nombre_archivo_1, nombre_archivo_2)

            # Crear botones para descargar los resultados
            col1, col2, col3 = st.columns(3) # Usar columnas para poner los botones lado a lado
            timestamp_actual = datetime.now().strftime("%M%S")  
            
            with col1:
                st.download_button(
                    label="Descargar archivo a detalle",
                    data=excel_1,
                    file_name=f"ConsolidadoPlaneacion_{timestamp_actual}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
            
            with col2:
                st.download_button(
                    label="Descargar resumen",
                    data=excel_2,
                    file_name=f"Resumen_{timestamp_actual}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )

            with col3:
                st.download_button(
                    label="Descargar Ambos (ZIP)",
                    data=archivo_zip,
                    file_name=f"Resultados_Procesamiento_{timestamp_actual}.zip",
                    mime="application/zip"
                )
