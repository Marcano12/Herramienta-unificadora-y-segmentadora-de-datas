import streamlit as st
import pandas as pd
import io
import os

# --- CONFIGURACIÓN DE LA PÁGINA ---
st.set_page_config(
    page_title="Suite de Datos - Marcano Industries",
    page_icon="📊",
    layout="centered"
)

st.title("📊 Suite de Datos")
st.caption("Marcano Industries v10.0 • Pro Edition")

# --- SISTEMA NATIVO DE PESTAÑAS ---
tab_extractor, tab_unificador = st.tabs(["✂️ Extractor / Segmentador", "🔗 Unificador de Datos"])

# ==========================================
# MÓDULO 1: EXTRACTOR / SEGMENTADOR
# ==========================================
with tab_extractor:
    st.header("Extractor de Datos")
    
    # PASO 1: Carga de archivo
    archivo_matriz = st.file_uploader("PASO 1: Selecciona la matriz Excel", type=["xlsx", "xls"], key="extractor_file")
    
    if archivo_matriz:
        try:
            # Leer el archivo una sola vez en memoria
            xls = pd.ExcelFile(archivo_matriz)
            lista_hojas = xls.sheet_names
            
            # PASO 2: Selección múltiple de hojas
            hojas_sel = st.multiselect("PASO 2: Selecciona las Hojas a picar", lista_hojas, default=lista_hojas)
            
            if hojas_sel:
                # Cargar las hojas seleccionadas en un diccionario de DataFrames
                dict_dfs = {hoja: pd.read_excel(archivo_matriz, sheet_name=hoja) for hoja in hojas_sel}
                
                # PASO 3: Selección de columna (usando la primera hoja seleccionada como referencia)
                columnas_disponibles = list(dict_dfs[hojas_sel[0]].columns)
                col_filtro = st.selectbox("PASO 3: Columna a filtrar (Ej. 'Estado')", [""] + columnas_disponibles)
                
                if col_filtro:
                    # Obtener valores únicos de esa columna en todas las hojas seleccionadas
                    valores_unicos = set()
                    for hoja in hojas_sel:
                        df_temp = dict_dfs[hoja]
                        if col_filtro in df_temp.columns:
                            valores_unicos.update(df_temp[col_filtro].dropna().unique().astype(str).tolist())
                    
                    # Selección múltiple de valores reales
                    valores_sel = st.multiselect("Selecciona los valores exactos a extraer:", sorted(list(valores_unicos)))
                    
                    # PASO 4: Auditoría de duplicados
                    auditar_duplicados = st.checkbox("Eliminar filas clonadas y crear pestaña de Reporte")
                    
                    # PASO 5: Prefijo de nombre
                    prefijo_nombre = st.text_input("PASO 5: Prefijo opcional para el nombre del archivo", placeholder="Ej. Reporte_Operativo")
                    
                    # PROCESAMIENTO Y DESCARGA
                    if valores_sel:
                        st.subheader("Resultados listos")
                        
                        # Definir nombre sugerido para la descarga
                        val_etiqueta = valores_sel[0] if len(valores_sel) == 1 else f"{valores_sel[0]}_y_mas"
                        nombre_final = f"{prefijo_nombre} {val_etiqueta}.xlsx" if prefijo_nombre else f"{os.path.splitext(archivo_matriz.name)[0]} {val_etiqueta}.xlsx"
                        
                        # Filtrar y preparar la data en un buffer de memoria RAM
                        buffer_excel = io.BytesIO()
                        hojas_limpias = {}
                        todos_duplicados = []
                        resumen_duplicados = []
                        
                        for hoja in hojas_sel:
                            df_temp = dict_dfs[hoja]
                            if col_filtro in df_temp.columns:
                                resultado = df_temp[df_temp[col_filtro].astype(str).isin(valores_sel)]
                                if not resultado.empty:
                                    if auditar_duplicados:
                                        dupes = resultado[resultado.duplicated(keep='first')].copy()
                                        if not dupes.empty:
                                            dupes.insert(0, 'Hoja_Origen', hoja)
                                            todos_duplicados.append(dupes)
                                            resumen_duplicados.append({'Hoja Analizada': hoja, 'Duplicados Borrados': len(dupes)})
                                        hojas_limpias[hoja] = resultado.drop_duplicates(keep='first')
                                    else:
                                        hojas_limpias[hoja] = resultado
                        
                        if hojas_limpias:
                            with pd.ExcelWriter(buffer_excel, engine='xlsxwriter') as writer:
                                for hoja, df_l in hojas_limpias.items():
                                    df_l.to_excel(writer, index=False, sheet_name=str(hoja)[:31])
                                    # Formato corporativo básico automatizado
                                    workbook = writer.book
                                    worksheet = writer.sheets[str(hoja)[:31]]
                                    fmt_head = workbook.add_format({'bold': True, 'font_color': 'white', 'bg_color': '#003b73', 'border': 1})
                                    for col_num, value in enumerate(df_l.columns.values):
                                        worksheet.write(0, col_num, value, fmt_head)
                                
                                if auditar_duplicados and todos_duplicados:
                                    sheet_audit = 'Resultados_Duplicados'
                                    df_todos_dupes = pd.concat(todos_duplicados, ignore_index=True)
                                    df_resumen = pd.DataFrame(resumen_duplicados)
                                    df_resumen.to_excel(writer, index=False, sheet_name=sheet_audit, startrow=1, startcol=0)
                                    df_todos_dupes.to_excel(writer, index=False, sheet_name=sheet_audit, startrow=len(df_resumen)+4, startcol=0)
                            
                            # Botón de descarga web nativo
                            st.download_button(
                                label="💾 DESCARGAR EXCEL SEGMENTADO",
                                data=buffer_excel.getvalue(),
                                file_name=nombre_final,
                                mime="application/vnd.ms-excel"
                            )
                        else:
                            st.info("No se encontraron registros coincidentes.")
        except Exception as e:
            st.error(f"Error al procesar el archivo: {e}")

# ==========================================
# MÓDULO 2: UNIFICADOR DE DATOS
# ==========================================
with tab_unificador:
    st.header("Unificador de Múltiples Archivos")
    st.write("Carga múltiples archivos de Excel para consolidarlos en uno solo manteniendo la separación por hojas.")
    
    archivos_multiples = st.file_uploader("PASO 1: Selecciona uno o varios archivos Excel", type=["xlsx", "xls"], accept_multiple_files=True, key="unifier_files")
    
    if archivos_multiples:
        st.success(f"{len(archivos_multiples)} archivos listos para procesamiento.")
        
        # Escaneo inteligente del primer archivo para ofrecer filtros visuales
        try:
            df_muestra = pd.read_excel(archivos_multiples[0], nrows=0)
            columnas_uni = list(df_muestra.columns)
            
            st.subheader("Configuración del Consolidado")
            col_filtro_uni = st.selectbox("Filtrar al unificar por columna (Opcional):", [""] + columnas_uni)
            
            valores_filtro_uni = []
            if col_filtro_uni:
                # Escaneo rápido de valores únicos en todos los archivos cargados
                unicos_uni = set()
                for f in archivos_multiples:
                    try:
                        dfs_temp = pd.read_excel(f, sheet_name=None, usecols=[col_filtro_uni])
                        for sheet, df in dfs_temp.items():
                            if col_filtro_uni in df.columns:
                                unicos_uni.update(df[col_filtro_uni].dropna().unique().astype(str).tolist())
                    except: pass
                valores_filtro_uni = st.multiselect("Conservar únicamente estos valores:", sorted(list(unicos_uni)))
            
            depurar_consolidado = st.checkbox("Eliminar todas las filas duplicadas exactas en el archivo final")
            nombre_maestro = st.text_input("Nombre para el archivo unificado:", value="Data_Consolidada_Nacional")
            
            if st.button("🔗 CONSOLIDAR Y PREPARAR DESCARGA"):
                progress_bar = st.progress(0)
                hojas_consolidadas = {}
                
                for idx, f in enumerate(archivos_multiples):
                    progress_bar.progress((idx + 1) / len(archivos_multiples))
                    try:
                        dfs_temp = pd.read_excel(f, sheet_name=None)
                        for nombre_hoja, df in dfs_temp.items():
                            if not df.empty:
                                if col_filtro_uni and valores_filtro_uni:
                                    if col_filtro_uni in df.columns:
                                        df = df[df[col_filtro_uni].astype(str).isin(valores_filtro_uni)]
                                    else: continue
                                if df.empty: continue
                                
                                df.insert(0, 'Archivo_Origen', f.name)
                                if nombre_hoja not in hojas_consolidadas:
                                    hojas_consolidadas[nombre_hoja] = []
                                hojas_consolidadas[nombre_hoja].append(df)
                    except: pass
                
                if hojas_consolidadas:
                    buffer_uni = io.BytesIO()
                    with pd.ExcelWriter(buffer_uni, engine='xlsxwriter') as writer:
                        for hoja, lista_dfs in hojas_consolidadas.items():
                            df_final = pd.concat(lista_dfs, ignore_index=True)
                            if depurar_consolidado:
                                cols_evaluar = df_final.columns.difference(['Archivo_Origen'])
                                df_final = df_final.drop_duplicates(subset=cols_evaluar, keep='first')
                            
                            df_final.to_excel(writer, index=False, sheet_name=str(hoja)[:31])
                    
                    st.success("¡Unificación Procesada con Éxito!")
                    st.download_button(
                        label="💾 DESCARGAR ARCHIVO MAESTRO UNIFICADO",
                        data=buffer_uni.getvalue(),
                        file_name=f"{nombre_uni}.xlsx" if 'nombre_uni' in locals() else f"{nombre_maestro}.xlsx",
                        mime="application/vnd.ms-excel"
                    )
                else:
                    st.error("No se generaron datos. Verifica los filtros seleccionados.")
        except Exception as e:
            st.error(f"Error en el módulo unificador: {e}")

# --- PIE DE PÁGINA CORPORATIVO ---
st.divider()
st.centered = st.markdown("<center style='color: gray; font-size: 0.8em;'>© Derechos reservados para Marcano Industries</center>", unsafe_allow_html=True)