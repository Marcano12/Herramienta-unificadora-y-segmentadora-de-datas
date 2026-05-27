import streamlit as st
import pandas as pd
import io
import os
import zipfile
import difflib
import gc  # Librería nativa para limpiar la memoria RAM

# --- CONFIGURACIÓN DE LA PÁGINA ---
st.set_page_config(
    page_title="Suite de Datos - Marcano Industries",
    page_icon="📊",
    layout="centered"
)

# ==========================================
# BOTÓN DE AYUDA / MANUAL DE USO INTERACTIVO
# ==========================================
st.title("📊 Suite de Datos")
st.caption("Marcano Industries v12.5 • Ultimate Enterprise Edition")

with st.expander("📖 ¿NUEVO AQUÍ? - MANUAL DE USO RÁPIDO (Haz clic para expandir)", expanded=False):
    st.markdown("""
    ### ✂️ 1. Módulo Extractor / Segmentador
    **¿Para qué sirve?** Sirve para agarrar un Excel gigantesco (ej. una matriz nacional) y "picarla" en archivos más pequeños basados en una columna (como el Estado o Municipio).
    * **Cómo usarlo:** Carga el Excel, selecciona qué hojas quieres analizar, elige la columna por la cual vas a filtrar (ej: *ESTADO*) y marca los valores exactos que quieres sacar (ej: *TÁCHIRA, TRUJILLO*).
    * **Descarga:** Si seleccionas un solo valor, te dará un Excel limpio. Si seleccionas varios, el sistema te ofrecerá descargarlos en una **Carpeta ZIP** con los archivos perfectamente separados por nombre.

    ### 🔗 2. Módulo Unificador de Datos (Smart ETL)
    **¿Para qué sirve?** Sirve para agarrar decenas de Excels diferentes que te enviaron de varias regiones y unirlos todos en una sola gran Base de Datos Maestra.
    * **Cómo usarlo:** 1. **Palabras Clave:** Escribe las palabras que identifican dónde empieza tu tabla real (el sistema ignorará logos o títulos institucionales arriba de ellas).
        2. **Diccionario:** Si una región llamó a una columna de forma distinta (ej: *VALIDADORES* en vez de *BRIGADISTAS*), escríbelo en la tabla de homologación para que el sistema pegue los datos en la misma columna y no te genere huecos.
        3. **Fuzzy Matching:** Actívalo si quieres que la IA perdone errores ortográficos (ej: une *MNCPIO* con *MUNICIPIO* de forma automática).
    * **Procesamiento:** Arrastra TODOS los archivos juntos al final y presiona el botón de consolidar.
    """)

st.divider()

# --- SISTEMA NATIVO DE PESTAÑAS ---
tab_extractor, tab_unificador = st.tabs(["✂️ Extractor / Segmentador", "🔗 Unificador de Datos"])

# ==========================================
# MÓDULO 1: EXTRACTOR / SEGMENTADOR
# ==========================================
with tab_extractor:
    st.header("Extractor de Datos")
    
    archivo_matriz = st.file_uploader("PASO 1: Selecciona la matriz Excel", type=["xlsx", "xls"], key="extractor_file")
    
    if archivo_matriz:
        try:
            xls = pd.ExcelFile(archivo_matriz)
            lista_hojas = xls.sheet_names
            hojas_sel = st.multiselect("PASO 2: Selecciona las Hojas a picar", lista_hojas, default=lista_hojas)
            
            if hojas_sel:
                dict_dfs = {hoja: pd.read_excel(archivo_matriz, sheet_name=hoja) for hoja in hojas_sel}
                columnas_disponibles = list(dict_dfs[hojas_sel[0]].columns)
                col_filtro = st.selectbox("PASO 3: Columna a filtrar (Ej. 'Estado')", [""] + columnas_disponibles)
                
                if col_filtro:
                    valores_unicos = set()
                    for hoja in hojas_sel:
                        df_temp = dict_dfs[hoja]
                        if col_filtro in df_temp.columns:
                            valores_unicos.update(df_temp[col_filtro].dropna().unique().astype(str).tolist())
                    
                    valores_sel = st.multiselect("Selecciona los valores exactos a extraer:", sorted(list(valores_unicos)))
                    auditar_duplicados = st.checkbox("Eliminar filas clonadas y crear pestaña de Reporte")
                    prefijo_nombre = st.text_input("PASO 5: Prefijo opcional para el nombre del archivo", placeholder="Ej. Reporte_Operativo")
                    
                    if valores_sel:
                        st.subheader("Opciones de Descarga")
                        
                        modo_descarga = "Un solo archivo consolidado"
                        if len(valores_sel) > 1:
                            modo_descarga = st.radio("Has seleccionado varios valores. ¿Cómo deseas descargarlos?", 
                                                     ["Un solo archivo consolidado", "Archivos separados (Carpeta ZIP)"])
                        
                        if modo_descarga == "Un solo archivo consolidado":
                            val_etiqueta = valores_sel[0] if len(valores_sel) == 1 else "Consolidado"
                            nombre_final = f"{prefijo_nombre} {val_etiqueta}.xlsx" if prefijo_nombre else f"{os.path.splitext(archivo_matriz.name)[0]} {val_etiqueta}.xlsx"
                            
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
                                
                                st.download_button(label="💾 DESCARGAR EXCEL CONSOLIDADO", data=buffer_excel.getvalue(), file_name=nombre_final, mime="application/vnd.ms-excel")
                            else:
                                st.info("No se encontraron registros.")

                        else:
                            zip_buffer = io.BytesIO()
                            archivos_generados = 0
                            
                            with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zip_file:
                                for val in valores_sel:
                                    val_buffer = io.BytesIO()
                                    hojas_limpias = {}
                                    todos_duplicados = []
                                    resumen_duplicados = []
                                    
                                    for hoja in hojas_sel:
                                        df_temp = dict_dfs[hoja]
                                        if col_filtro in df_temp.columns:
                                            resultado = df_temp[df_temp[col_filtro].astype(str) == val]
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
                                        with pd.ExcelWriter(val_buffer, engine='xlsxwriter') as writer:
                                            for hoja, df_l in hojas_limpias.items():
                                                df_l.to_excel(writer, index=False, sheet_name=str(hoja)[:31])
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
                                        
                                        nombre_limpio = str(val).replace("/", "-").replace("\\", "-").replace(":", "")
                                        nombre_archivo = f"{prefijo_nombre} {nombre_limpio}.xlsx" if prefijo_nombre else f"{os.path.splitext(archivo_matriz.name)[0]} {nombre_limpio}.xlsx"
                                        
                                        zip_file.writestr(nombre_archivo, val_buffer.getvalue())
                                        archivos_generados += 1
                                        
                            if archivos_generados > 0:
                                st.success(f"¡Listo! Se prepararon {archivos_generados} archivos individuales.")
                                st.download_button(
                                    label="📦 DESCARGAR CARPETA ZIP",
                                    data=zip_buffer.getvalue(),
                                    file_name=f"{prefijo_nombre or 'Segmentados'}_Archivos.zip",
                                    mime="application/zip"
                                )
                            else:
                                st.info("No se encontraron registros coincidentes.")
        except Exception as e:
            st.error(f"Error al procesar el archivo: {e}")

# ==========================================
# MÓDULO 2: UNIFICADOR DE DATOS (AUTO-ETL)
# ==========================================
with tab_unificador:
    st.header("Unificador de Múltiples Archivos")
    st.write("Consolida datos estandarizando columnas y detectando encabezados de forma inteligente.")
    
    # --- PANEL DE INTELIGENCIA DE LIMPIEZA ---
    with st.expander("⚙️ CONFIGURACIÓN DE ESCANEO Y HOMOLOGACIÓN", expanded=True):
        
        st.markdown("##### 1. Detección Inteligente de Fila por Palabras Clave")
        st.write("El sistema leerá cada archivo y buscará de forma independiente la primera fila que contenga alguna de estas palabras para considerarla el inicio de la tabla:")
        
        palabras_clave_raw = st.text_input(
            "Palabras de anclaje (separadas por comas):", 
            value="ESTADO, MUNICIPIO, PARROQUIA, COMUNA, BRIGADA, VALIDALORES, BRIGADISTAS"
        )
        # Procesar palabras clave del usuario
        lista_keywords = [kw.strip().upper() for kw in palabras_clave_raw.split(",") if kw.strip()]
        
        st.markdown("---")
        st.markdown("##### 2. Diccionario de Columnas Manual")
        st.write("Fuerza la traducción de columnas con nombres totalmente distintos:")
        
        df_diccionario_base = pd.DataFrame([
            {"Columna Mal Escrita": "VALIDADORES", "Columna Deseada": "BRIGADISTAS"},
            {"Columna Mal Escrita": "MCPIO", "Columna Deseada": "MUNICIPIO"},
            {"Columna Mal Escrita": "BRIGADA INTEGRAL", "Columna Deseada": "BRIGADISTAS"}
        ])
        df_dic = st.data_editor(df_diccionario_base, num_rows="dynamic", use_container_width=True)
        
        st.markdown("---")
        st.markdown("##### 3. Corrección Ortográfica Automática")
        usar_fuzzy = st.toggle("🤖 Activar Inteligencia de Similitud (Fuzzy Matching al 90%)")
        
        if usar_fuzzy:
            st.warning("⚠️ **ADVERTENCIA:** El sistema unirá columnas automáticamente si su nombre es idéntico en un 90% (Ej: `MUNICIPIO` y `MINICIPIO`). Úsalo con precaución.")

    st.markdown("---")
    
    archivos_multiples = st.file_uploader("PASO FINAL: Selecciona los archivos Excel a consolidar", type=["xlsx", "xls"], accept_multiple_files=True, key="unifier_files")
    
    if archivos_multiples:
        st.success(f"{len(archivos_multiples)} archivos listos para procesamiento.")
        
        depurar_consolidado = st.checkbox("Eliminar todas las filas duplicadas exactas en el archivo final")
        nombre_maestro = st.text_input("Nombre para el archivo unificado:", value="Data_Consolidada_Nacional")
        
        if st.button("🔗 AUTOMATIZAR, UNIFICAR Y PREPARAR DESCARGA"):
            progress_bar = st.progress(0)
            hojas_consolidadas = {}
            
            # Armar diccionario
            dict_maestro = {}
            for index, row in df_dic.iterrows():
                col_mala = str(row["Columna Mal Escrita"]).strip().upper()
                col_buena = str(row["Columna Deseada"]).strip().upper()
                if col_mala and col_mala != "NAN" and col_buena and col_buena != "NAN":
                    dict_maestro[col_mala] = col_buena
            
            todas_las_columnas_limpias = []

            for idx, f in enumerate(archivos_multiples):
                progress_bar.progress((idx + 1) / len(archivos_multiples))
                try:
                    # --- ALGORITMO DE DETECCIÓN DINÁMICA POR ARCHIVO ---
                    excel_completo = pd.read_excel(f, sheet_name=None, header=None)
                    
                    for nombre_hoja, df_raw in excel_completo.items():
                        if df_raw.empty:
                            continue
                        
                        # Buscar en qué fila se encuentra alguna de nuestras palabras clave
                        fila_encabezado_detectada = 0
                        for r_idx, row in df_raw.iterrows():
                            valores_fila_limpios = [str(cell).strip().upper() for cell in row.dropna()]
                            if any(kw in valores_fila_limpios for kw in lista_keywords):
                                fila_encabezado_detectada = r_idx
                                break
                        
                        df = df_raw.iloc[fila_encabezado_detectada:].copy()
                        df.columns = df.iloc[0].astype(str).str.strip().str.upper() 
                        df = df.iloc[1:] 
                        
                        # Aspiradora de celdas vacías
                        df.dropna(how='all', inplace=True)
                        df.dropna(axis=1, how='all', inplace=True)
                        
                        if not df.empty:
                            # Filtro a prueba de balas contra columnas fantasma (UNNAMED)
                            columnas_validas = [col for col in df.columns if not str(col).startswith('UNNAMED') and str(col) != 'NAN']
                            df = df[columnas_validas]
                            
                            # Aplicar Diccionario manual
                            df.rename(columns=dict_maestro, inplace=True)
                            
                            # Aplicar Fuzzy Matching si está encendido
                            if usar_fuzzy:
                                nuevas_cols = {}
                                for col in df.columns:
                                    if col not in todas_las_columnas_limpias:
                                        match = difflib.get_close_matches(col, todas_las_columnas_limpias, n=1, cutoff=0.90)
                                        if match:
                                            nuevas_cols[col] = match[0]
                                        else:
                                            todas_las_columnas_limpias.append(col)
                                if nuevas_cols:
                                    df.rename(columns=nuevas_cols, inplace=True)
                            else:
                                for col in df.columns:
                                    if col not in todas_las_columnas_limpias:
                                        todas_las_columnas_limpias.append(col)

                            df.insert(0, 'Archivo_Origen', f.name)
                            if nombre_hoja not in hojas_consolidadas:
                                hojas_consolidadas[nombre_hoja] = []
                            hojas_consolidadas[nombre_hoja].append(df)
                            
                    # === MAGIA DE LA MEMORIA ===
                    # Destruimos el archivo de la RAM inmediatamente después de procesarlo
                    del excel_completo 
                    gc.collect() 
                    
                except Exception as e:
                    st.error(f"Error procesando '{f.name}': {e}")
            
            if hojas_consolidadas:
                buffer_uni = io.BytesIO()
                with pd.ExcelWriter(buffer_uni, engine='xlsxwriter') as writer:
                    for hoja, lista_dfs in hojas_consolidadas.items():
                        df_final = pd.concat(lista_dfs, ignore_index=True)
                        if depurar_consolidado:
                            cols_evaluar = df_final.columns.difference(['Archivo_Origen'])
                            df_final = df_final.drop_duplicates(subset=cols_evaluar, keep='first')
                        
                        df_final.to_excel(writer, index=False, sheet_name=str(hoja)[:31])
                        
                        # Formato Corporativo
                        workbook = writer.book
                        worksheet = writer.sheets[str(hoja)[:31]]
                        fmt_head = workbook.add_format({'bold': True, 'font_color': 'white', 'bg_color': '#0056b3', 'border': 1})
                        for col_num, value in enumerate(df_final.columns.values):
                            worksheet.write(0, col_num, value, fmt_head)
                
                st.success("¡Suite de Inteligencia ETL Procesada con Éxito!")
                st.download_button(
                    label="💾 DESCARGAR ARCHIVO MAESTRO UNIFICADO",
                    data=buffer_uni.getvalue(),
                    file_name=f"{nombre_maestro}.xlsx",
                    mime="application/vnd.ms-excel"
                )
            else:
                st.error("No se generaron datos. Verifica tus archivos o tus palabras clave de anclaje.")

# --- PIE DE PÁGINA CORPORATIVO ---
st.divider()
st.markdown("<center style='color: gray; font-size: 0.8em;'>© Derechos reservados para Marcano Industries</center>", unsafe_allow_html=True)
