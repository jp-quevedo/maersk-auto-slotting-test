import pandas as pd
import re
import os



### 1. Definición de archivos y parámetros ###



# Rutas completas de los archivos origen
stock_previo = 'C:/Users/JQU077/OneDrive - Maersk Group/Desktop/scripts/w2w/cruce-conteos/archivos/stock-congelado/1219-0800.xlsx'
resultado = 'C:/Users/JQU077/OneDrive - Maersk Group/Desktop/scripts/w2w/cruce-conteos/archivos/12-19-2025/0000104474/x.xlsx'

stock_posterior = 'C:/Users/JQU077/OneDrive - Maersk Group/Desktop/scripts/w2w/cruce-conteos/archivos/12-19-2025/0000104474/xxx.xlsx'
conteo = 'C:/Users/JQU077/OneDrive - Maersk Group/Desktop/scripts/w2w/cruce-conteos/archivos/12-19-2025/0000104474/0000104474.xlsx'
posteo = 'C:/Users/JQU077/OneDrive - Maersk Group/Desktop/scripts/w2w/cruce-conteos/archivos/12-19-2025/0000104474/xx.xlsx'

# Mapeo de la ruta completa a un nombre de hoja corto y limpio
MAPEO_HOJAS = {
    stock_previo: 'stock_previo',
    stock_posterior: 'stock_posterior',
    conteo: 'conteo',
    posteo: 'posteo'
}

archivos_config = {
    stock_previo: {
        'sheet_name': 'Sheet1', 'header': 2, 'usecols': 'C,M,N,P',
        'column_map': {'Sku': 'sku', 'QtyAvailable': 'cantidad_disponible', 'Batch': 'calidad', 'Loc': 'ubicacion'}
    },
    stock_posterior: {
        'sheet_name': 'Sheet1', 'header': 2, 'usecols': 'C,M,N,P',
        'column_map': {'Sku': 'sku', 'QtyAvailable': 'cantidad_disponible', 'Batch': 'calidad', 'Loc': 'ubicacion'}
    },
    conteo: {
        'sheet_name': 'Sheet1', 'header': 0, 'usecols': 'C,L,M,O,R,U,W,AJ',
        'column_map': {
            'CycleCountKey': 'id_conteo', 'StatusTask': 'status', 'Location': 'ubicacion', 'Sku': 'sku', 
            'BatchSeason': 'calidad', 'ExpectedQuantity': 'cantidad_esperada', 'ReportedQuantity': 'cantidad_reportada', 'UCC': 'ucc'
        }
    },
    posteo: {
        'sheet_name': 'SearchResults', 'header': 0, 'usecols': 'D,F,N,Z,AO,BE',
        'column_map': {
            'Sku': 'sku', 'Loc': 'ubicacion', 'Finalizedflag': 'finalizacion', 'Lottable01': 'calidad', 'UccNo': 'ucc', 'Qty': 'cantidad_posteada'
        }
    }
}

# Diccionario para almacenar los DataFrames leídos
dataframes = {}



### 2. Lectura y preprocesamiento de cada archivo ###



print("\n⚙️   Iniciando la lectura de los archivos Excel...")

for nombre_archivo, config in archivos_config.items():
    
    try:
        # 2.1 Lectura de la tabla 
        df = pd.read_excel(
            nombre_archivo,
            sheet_name=config['sheet_name'],
            header=config['header'],
            usecols=config['usecols'],
            engine='openpyxl',
            dtype={'UCC': str}
        )
        
        # 2.2 Limpieza de encabezados y renombrado
        df.columns = [re.sub(r'[^a-zA-Z0-9]', '', str(col).strip()).lower() for col in df.columns]
        normalized_map = {re.sub(r'[^a-zA-Z0-9]', '', k).lower(): v for k, v in config['column_map'].items()}
        df = df.rename(columns=normalized_map, inplace=False)

        # 2.3 Obtener el nombre corto de la hoja usando el nuevo mapeo
        nombre_hoja = MAPEO_HOJAS.get(nombre_archivo)
        
        # 2.4 Convertir 'sku' y 'ucc' a string en todas las hojas
        if 'sku' in df.columns:
            df['sku'] = df['sku'].astype(str)
            
            # Limpieza específica para el archivo de conteo
            if nombre_archivo == conteo:
                
                # 1. Reemplazar 'nan' por cadena vacía
                df['sku'] = df['sku'].replace('nan', '')
                
                # 2. Eliminar '.0' al final
                df['sku'] = df['sku'].str.replace(r'\.0$', '', regex=True)

        # 2.5 Convertir 'id_conteo' a string y rellenar con ceros a la izquierda
        if nombre_archivo == conteo and 'id_conteo' in df.columns:
            df['id_conteo'] = df['id_conteo'].astype(str).str.zfill(10)

        # 2.6 Cálculo de resultado conteo
        if nombre_archivo == conteo:
            print("\n⚙️   Calculando 'resultado_conteo'...")
            
            # Asegurar que las columnas de cantidad sean numéricas. Se usa errors='coerce' para convertir cualquier error a NaN, y luego se llena NaN con 0
            df['cantidad_reportada'] = pd.to_numeric(df['cantidad_reportada'], errors='coerce').fillna(0)
            df['cantidad_esperada'] = pd.to_numeric(df['cantidad_esperada'], errors='coerce').fillna(0)
            
            # Fórmula: cantidad_reportada - cantidad_esperada
            df['resultado_conteo'] = df['cantidad_reportada'] - df['cantidad_esperada']
            
        print(f"\n✅  Archivo '{nombre_hoja}' leído, renombrado y pre-formateado. Filas: {len(df)}.")

        # 2.7 Guardar DataFrame con nombre de hoja corto
        dataframes[nombre_hoja] = df

    except FileNotFoundError:
        print(f"\n⚠️   El archivo '{nombre_archivo}' no fue encontrado. Verificar la ruta.")
    except Exception as e:
        print(f"\n⚠️   Error inesperado al leer '{nombre_archivo}': {e}")

    def consolidar_stock(df_stock, nombre='stock'):
        """
        Consolida un stock a nivel lógico:
        ubicacion, sku, calidad → SUM(cantidad_disponible)
        """
        df = df_stock.copy()

        df['cantidad_disponible'] = pd.to_numeric(
            df['cantidad_disponible'], errors='coerce'
        ).fillna(0)

        df_consolidado = (
            df
            .groupby(['ubicacion', 'sku', 'calidad'], as_index=False)
            .agg({'cantidad_disponible': 'sum'})
        )

        print(
            f"\nℹ️   {nombre} consolidado por (ubicacion, sku, calidad). "
            f"Filas: {len(df_consolidado)}"
        )

        return df_consolidado

    def detectar_columna_diferente(df_left, df_right, on_cols, compare_map):
        """
        Detecta qué columna genera la diferencia entre dos DataFrames ya consolidados.

        df_left, df_right : DataFrames a comparar
        on_cols           : columnas clave para el merge (ubicacion, sku, calidad)
        compare_map       : dict {nombre_logico: (col_left, col_right)}

        Retorna DataFrame con columna 'columna_diferente'
        """

        df = pd.merge(
            df_left,
            df_right,
            on=on_cols,
            how='left',
            suffixes=('_left', '_right')
        )

        def evaluar_fila(row):
            diferencias = []
            for nombre_logico, (col_l, col_r) in compare_map.items():
                v1 = row.get(col_l)
                v2 = row.get(col_r)
                if pd.isna(v2) or v1 != v2:
                    diferencias.append(nombre_logico)
            return ', '.join(diferencias) if diferencias else 'sin_diferencia'

        df['columna_diferente'] = df.apply(evaluar_fila, axis=1)

        return df



### 3. Consolidación de DataFrames en un nuevo archivo Excel ###



# Validación de Conteo (status '9 - Completed')
if 'conteo' in dataframes and 'status' in dataframes['conteo'].columns:
    df_conteo = dataframes['conteo']
    df_conteo['status'] = df_conteo['status'].astype(str).str.strip()
    lineas_no_finalizadas = df_conteo[df_conteo['status'] != '9 - Completed']
    
    if not lineas_no_finalizadas.empty:
        alerta = f"\n⚠️   Se encontraron {len(lineas_no_finalizadas)} líneas en el conteo con 'status' distintas a '9 - Completed'. "
        alerta += "\nEl proceso de comparación no puede continuar hasta que el conteo esté finalizado."
        print(alerta)
        exit()
    else:
        print("\n✅  Validación de finalización exitosa: Todas las líneas del conteo están marcadas como '9 - Completed'.")

# 3.1 Detección de diferencias: Esperado vs Stock Previo
if 'conteo' in dataframes and 'stock_previo' in dataframes:
    print("\n⚙️   Iniciando detección de diferencias: Conteo vs Stock Previo (Ubicación, SKU, Calidad, Cantidad ESPERADA)...")
    
    # --- 1. Consolidar Conteo Esperado ---
    df_conteo_esperado = dataframes['conteo'].copy()

    # Asegurar que las cantidades sean numéricas
    df_conteo_esperado['cantidad_esperada'] = pd.to_numeric(
        df_conteo_esperado['cantidad_esperada'], errors='coerce'
    ).fillna(0)

    df_conteo_esperado['cantidad_reportada'] = pd.to_numeric(
        df_conteo_esperado['cantidad_reportada'], errors='coerce'
    ).fillna(0)

    # Consolidar por nivel lógico de stock (ignorando UCC)
    df_conteo_esperado = (
        df_conteo_esperado
        .groupby(['ubicacion', 'sku', 'calidad'], as_index=False)
        .agg({
            'cantidad_esperada': 'sum',
            'cantidad_reportada': 'sum'
        })
    )

    print(
        f"\nℹ️   Conteo consolidado por (ubicacion, sku, calidad). "
        f"Filas después de consolidar: {len(df_conteo_esperado)}"
    )

    # --- 2. Preparar Stock Previo ---
    df_stock_previo_vs_esperado = consolidar_stock(
        dataframes['stock_previo'],
        nombre='Stock Previo'
    )

    # Asegurar cantidad numérica
    df_stock_previo_vs_esperado['cantidad_disponible'] = pd.to_numeric(
        df_stock_previo_vs_esperado['cantidad_disponible'], errors='coerce'
    ).fillna(0)

    # --- 2. Crear Claves Compuestas ---
    # Stock Previo → cantidad DISPONIBLE
    columnas_stock_vs_esperado = ['ubicacion', 'sku', 'calidad', 'cantidad_disponible']
    df_stock_previo_vs_esperado['clave_diferencia_esperado'] = (
        df_stock_previo_vs_esperado[columnas_stock_vs_esperado]
        .astype(str)
        .agg('-'.join, axis=1)
    )

    # Conteo Consolidado → cantidad ESPERADA TOTAL
    columnas_conteo_esperado = ['ubicacion', 'sku', 'calidad', 'cantidad_esperada']
    df_conteo_esperado['clave_diferencia_esperado'] = (
        df_conteo_esperado[columnas_conteo_esperado]
        .astype(str)
        .agg('-'.join, axis=1)
    )

    # --- 4. Detectar Diferencias ---
    claves_stock = set(df_stock_previo_vs_esperado['clave_diferencia_esperado'].unique())

    diferencias_esperado = df_conteo_esperado[
        ~df_conteo_esperado['clave_diferencia_esperado'].isin(claves_stock)
    ].copy()

    # Identificar columna con diferencia
    df_explicado = detectar_columna_diferente(
        df_left=diferencias_esperado,
        df_right=df_stock_previo_vs_esperado,
        on_cols=['ubicacion', 'sku', 'calidad'],
        compare_map={
            'cantidad': ('cantidad_esperada', 'cantidad_disponible'),
            'calidad': ('calidad', 'calidad'),
            'ubicacion': ('ubicacion', 'ubicacion'),
            'sku': ('sku', 'sku')
        }
    )

    diferencias_esperado = df_explicado

    # --- 5. Reportar Resultados ---
    if not diferencias_esperado.empty:
        print(
            f"\n⚠️   Diferencias detectadas: Se encontraron "
            f"{len(diferencias_esperado)} filas en el Conteo consolidado "
            f"que NO coinciden con el Stock Previo."
        )

        print("\n**Filas del conteo consolidado con diferencias:**")

        # Eliminar clave temporal
        if 'clave_diferencia_esperado' in diferencias_esperado.columns:
            diferencias_esperado.drop(columns=['clave_diferencia_esperado'], inplace=True)

        # Mostrar muestra
        print(diferencias_esperado.head(10).to_string())

        # Guardar en dataframes para salida
        dataframes['diferencias_esperado'] = diferencias_esperado

        # Guardar archivo externo con ID de conteo
        ids_conteo = dataframes['conteo']['id_conteo'].dropna().unique()

        if len(ids_conteo) > 0:
            primer_id_conteo = ids_conteo[0]
            nombre_archivo_con_id = f"diferencias_esperado_{primer_id_conteo}.xlsx"
            directorio_resultado = os.path.dirname(resultado)
            ruta_guardado = os.path.join(directorio_resultado, nombre_archivo_con_id)

            diferencias_esperado.to_excel(ruta_guardado, index=False)

            print(f"\n💾  Archivo de diferencias guardado externamente: '{nombre_archivo_con_id}'")
        else:
            print("\n⚠️   No se encontró ID de conteo para nombrar el archivo de diferencias.")
    else:
        print(
            "\n✅  No se detectaron diferencias. "
            "El Conteo consolidado (cantidad esperada total) "
            "coincide completamente con el Stock Previo."
        )

'''
# 3.2 Detección de diferencias: Reportado vs Stock Previo
if 'conteo' in dataframes and 'stock_previo' in dataframes:
    print("\n⚙️   Iniciando detección de diferencias: Conteo (REPORTADO consolidado) vs Stock Previo (Disponible)...")
    
    # --- 1. Consolidar Conteo Reportado ---
    df_conteo_reportado = dataframes['conteo'].copy()

    # Asegurar que la cantidad reportada sea numérica
    df_conteo_reportado['cantidad_reportada'] = pd.to_numeric(
        df_conteo_reportado['cantidad_reportada'], errors='coerce'
    ).fillna(0)

    # Consolidar por nivel lógico de stock
    df_conteo_reportado = (
        df_conteo_reportado
        .groupby(['ubicacion', 'sku', 'calidad'], as_index=False)
        .agg({
            'cantidad_reportada': 'sum'
        })
    )

    print(
        f"\nℹ️   Conteo REPORTADO consolidado por (ubicacion, sku, calidad). "
        f"Filas después de consolidar: {len(df_conteo_reportado)}"
    )

    # --- 2. Preparar Stock Previo ---
    df_stock_previo_vs_reportado = consolidar_stock(
        dataframes['stock_previo'],
        nombre='Stock Previo'
    )

    # Asegurar cantidad disponible numérica
    df_stock_previo_vs_reportado['cantidad_disponible'] = pd.to_numeric(
        df_stock_previo_vs_reportado['cantidad_disponible'], errors='coerce'
    ).fillna(0)

    # --- 3. Crear Claves Compuestas ---
    # Stock Previo → cantidad DISPONIBLE
    columnas_stock_vs_reportado = ['ubicacion', 'sku', 'calidad', 'cantidad_disponible']
    df_stock_previo_vs_reportado['clave_diferencia_reportado'] = (
        df_stock_previo_vs_reportado[columnas_stock_vs_reportado]
        .astype(str)
        .agg('-'.join, axis=1)
    )

    # Conteo Consolidado → cantidad REPORTADA TOTAL
    columnas_conteo_reportado = ['ubicacion', 'sku', 'calidad', 'cantidad_reportada']
    df_conteo_reportado['clave_diferencia_reportado'] = (
        df_conteo_reportado[columnas_conteo_reportado]
        .astype(str)
        .agg('-'.join, axis=1)
    )

    # --- 4. Detectar Diferencias ---
    claves_stock = set(df_stock_previo_vs_reportado['clave_diferencia_reportado'].unique())

    diferencias_reportado = df_conteo_reportado[
        ~df_conteo_reportado['clave_diferencia_reportado'].isin(claves_stock)
    ].copy()

    diferencias_reportado = detectar_columna_diferente(
        df_left=diferencias_reportado,
        df_right=df_stock_previo_vs_reportado,
        on_cols=['ubicacion', 'sku', 'calidad'],
        compare_map={
            'cantidad': ('cantidad_reportada', 'cantidad_disponible'),
            'calidad': ('calidad', 'calidad'),
            'ubicacion': ('ubicacion', 'ubicacion'),
            'sku': ('sku', 'sku')
        }
    )

    # --- 5. Reportar Resultados ---
    if not diferencias_reportado.empty:
        print(
            f"\n⚠️   Diferencias detectadas: Se encontraron "
            f"{len(diferencias_reportado)} filas en el Conteo REPORTADO consolidado "
            f"que NO coinciden con el Stock Previo."
        )

        print("\n**Filas del conteo reportado consolidado con diferencias:**")

        # Eliminar clave temporal
        diferencias_reportado.drop(columns=['clave_diferencia_reportado'], inplace=True)

        # Mostrar muestra
        print(diferencias_reportado.head(10).to_string())

        # Guardar en dataframes para salida
        dataframes['diferencias_reportado'] = diferencias_reportado

        # Guardar archivo externo con ID de conteo
        ids_conteo = dataframes['conteo']['id_conteo'].dropna().unique()

        if len(ids_conteo) > 0:
            primer_id_conteo = ids_conteo[0]
            nombre_archivo_con_id = f"diferencias_reportado_{primer_id_conteo}.xlsx"
            directorio_resultado = os.path.dirname(resultado)
            ruta_guardado = os.path.join(directorio_resultado, nombre_archivo_con_id)

            diferencias_reportado.to_excel(ruta_guardado, index=False)

            print(f"\n💾  Archivo de diferencias guardado externamente: '{nombre_archivo_con_id}'")
        else:
            print("\n⚠️   No se encontró ID de conteo para nombrar el archivo de diferencias.")
    else:
        print(
            "\n✅  No se detectaron diferencias. "
            "El Conteo REPORTADO consolidado "
            "coincide completamente con el Stock Previo."
        )
'''

# 3.3 Detección de diferencias: Conteo Reportado vs Esperado (solo Conteo)
if 'conteo' in dataframes:
    print("\n⚙️   Iniciando detección de diferencias internas del Conteo: REPORTADO vs ESPERADO (consolidado)...")

    # --- 1. Consolidar Conteo ---
    df_conteo_consolidado = dataframes['conteo'].copy()

    # Asegurar cantidades numéricas
    df_conteo_consolidado['cantidad_esperada'] = pd.to_numeric(
        df_conteo_consolidado['cantidad_esperada'], errors='coerce'
    ).fillna(0)

    df_conteo_consolidado['cantidad_reportada'] = pd.to_numeric(
        df_conteo_consolidado['cantidad_reportada'], errors='coerce'
    ).fillna(0)

    # Consolidar ignorando UCC
    df_conteo_consolidado = (
        df_conteo_consolidado
        .groupby(['ubicacion', 'sku', 'calidad'], as_index=False)
        .agg({
            'cantidad_esperada': 'sum',
            'cantidad_reportada': 'sum'
        })
    )

    print(
        f"\nℹ️   Conteo consolidado por (ubicacion, sku, calidad). "
        f"Filas después de consolidar: {len(df_conteo_consolidado)}"
    )

    # --- 2. Calcular Diferencia ---
    df_conteo_consolidado['diferencia_conteo'] = (
        df_conteo_consolidado['cantidad_reportada']
        - df_conteo_consolidado['cantidad_esperada']
    )

    # --- 3. Filtar Diferencias ≠ 0 ---
    diferencias_conteo = df_conteo_consolidado[
        df_conteo_consolidado['diferencia_conteo'] != 0
    ].copy()

    diferencias_conteo['columna_diferente'] = 'cantidad'

    # --- 4. Reportar Resultados ---
    if not diferencias_conteo.empty:
        print(
            f"\n⚠️   Diferencias detectadas dentro del Conteo: "
            f"{len(diferencias_conteo)} combinaciones con "
            f"(cantidad_reportada - cantidad_esperada) ≠ 0."
        )

        print("\n**Filas del conteo con diferencias internas:**")
        print(diferencias_conteo.head(10).to_string())

        # Guardar en dataframes para consolidado final
        dataframes['diferencias_conteo_interno'] = diferencias_conteo

        # Guardar archivo externo con ID de conteo
        if 'id_conteo' in dataframes['conteo'].columns:
            ids_conteo = dataframes['conteo']['id_conteo'].dropna().unique()

            if len(ids_conteo) > 0:
                primer_id_conteo = ids_conteo[0]
                nombre_archivo_con_id = f"diferencias_conteo_reportado_vs_esperado_{primer_id_conteo}.xlsx"
                directorio_resultado = os.path.dirname(resultado)
                ruta_guardado = os.path.join(directorio_resultado, nombre_archivo_con_id)

                diferencias_conteo.to_excel(ruta_guardado, index=False)

                print(f"\n💾  Archivo de diferencias guardado externamente: '{nombre_archivo_con_id}'")
            else:
                print("\n⚠️   No se encontró ID de conteo para nombrar el archivo de diferencias internas.")
    else:
        print(
            "\n✅  No se detectaron diferencias internas. "
            "El Conteo REPORTADO coincide completamente con el ESPERADO "
            "a nivel consolidado."
        )

# 3.4 Detección de diferencias: Posteo vs Conteo
if 'conteo' in dataframes and 'posteo' in dataframes:
    
    df_posteo_vs_conteo = dataframes['posteo'].copy()
    df_conteo_vs_posteo = dataframes['conteo'].copy()

    # Validación de Posteo (finalizacion = 'Y')
    if 'finalizacion' in df_posteo_vs_conteo.columns:
        df_posteo_vs_conteo['finalizacion'] = df_posteo_vs_conteo['finalizacion'].astype(str).str.strip().str.upper()
        lineas_no_finalizadas_posteo = df_posteo_vs_conteo[df_posteo_vs_conteo['finalizacion'] != 'Y']
        
        if not lineas_no_finalizadas_posteo.empty:
            alerta_posteo = f"\n⚠️   Se encontraron {len(lineas_no_finalizadas_posteo)} líneas en el Posteo con 'finalizacion' distintas a 'Y'. "
            alerta_posteo += "\nSe recomienda su finalización para un cruce más preciso, pero se procede con el análisis."
            print(alerta_posteo)
        else:
            print("\n✅  Validación de finalización exitosa: Todas las líneas del conteo están marcadas como 'Y'.")

    print("\n⚙️   Iniciando detección de diferencias: Posteo vs Conteo (Cantidad Posteada vs Resultado Conteo)...")
    
    # --- 1. Crear la Clave Compuesta de Diferencia ---
    # Aseguramos que ambas cantidades sean numéricas antes de la concatenación
    
    # Posteo (Cantidad POSTEADA)
    df_posteo_vs_conteo['cantidad_posteada'] = pd.to_numeric(df_posteo_vs_conteo['cantidad_posteada'], errors='coerce').fillna(0)
    columnas_posteo = ['ubicacion', 'sku', 'calidad', 'ucc', 'cantidad_posteada']
    df_posteo_vs_conteo['clave_diferencia_posteo'] = df_posteo_vs_conteo[columnas_posteo].astype(str).agg('-'.join, axis=1)
    
    # Conteo (Resultado CONTEO: diferencia reportada - esperada)
    # Resultado_conteo ya se calculó y es numérico
    columnas_conteo = ['ubicacion', 'sku', 'calidad', 'ucc', 'resultado_conteo']
    df_conteo_vs_posteo['clave_diferencia_posteo'] = df_conteo_vs_posteo[columnas_conteo].astype(str).agg('-'.join, axis=1)

    # --- 2. Identificar Diferencias (Posteo NO está en Conteo) ---
    
    # Crear un set de claves únicas del Conteo (el set más grande)
    claves_conteo = set(df_conteo_vs_posteo['clave_diferencia_posteo'].unique())
    
    # Identificar qué claves del Posteo NO están en el Conteo
    # Esto detecta si un registro POSTEADO (ubic, sku, cal, ucc, cantidad_posteada)
    # no coincide con ningún registro de CONTEO (ubic, sku, cal, ucc, resultado_conteo).
    diferencias_posteo = df_posteo_vs_conteo[
        ~df_posteo_vs_conteo['clave_diferencia_posteo'].isin(claves_conteo)
    ].copy()

    diferencias_posteo['columna_diferente'] = 'cantidad'

    # --- 3. Reportar Resultados ---

    if not diferencias_posteo.empty:
        print(f"\n⚠️   Diferencias detectadas (Posteo vs Resultado Conteo): Se encontraron {len(diferencias_posteo)} filas en el Posteo que NO coinciden en el Conteo.")
        print("\n**Filas del posteo con diferencias (vs Resultado Conteo):**")
        
        # Eliminar la columna temporal 'clave_diferencia_posteo' antes de mostrar el resultado
        diferencias_posteo.drop(columns=['clave_diferencia_posteo'], inplace=True)
        
        # Mostrar las primeras 10 filas con diferencias por print
        print(diferencias_posteo.head(10).to_string())
        
        # Agregar las diferencias al diccionario de DataFrames
        dataframes['diferencias_posteo'] = diferencias_posteo

        # Escribir un nuevo libro con las diferencias
        ids_conteo = dataframes['conteo']['id_conteo'].dropna().unique()

        if len(ids_conteo) > 0:
            primer_id_conteo = ids_conteo[0]
            
            # Crear el nuevo nombre del archivo: "diferencias_posteo_" + ID + ".xlsx"
            nombre_archivo_con_id = f"diferencias_posteo_{primer_id_conteo}.xlsx"
            
            # Obtener la ruta del directorio de resultado
            directorio_resultado = os.path.dirname(resultado)
            ruta_guardado = os.path.join(directorio_resultado, nombre_archivo_con_id)
            
            # 2. Guardar el DataFrame
            diferencias_posteo.to_excel(ruta_guardado, index=False)
            print(f"\n💾  Archivo de diferencias guardado externamente: '{nombre_archivo_con_id}'")
            
        else:
            print("\n⚠️   No se encontró ID de conteo para nombrar el archivo de diferencias del posteo.")
        
    else:
        print("\n✅  No se detectaron diferencias. Todas las combinaciones (ubicación, sku, calidad, ucc, cantidad posteada) del Posteo coinciden con el Conteo (resultado_conteo).")

# 3.5 Detección de Diferencias: Stock Posterior vs Stock Previo Ajustado (Posteo)
if 'stock_previo' in dataframes and 'stock_posterior' in dataframes and 'posteo' in dataframes:
    print("\n⚙️   Iniciando detección de diferencias: Stock Posterior vs (Stock Previo + Posteo)...")
    
    # El Stock Base que será ajustado por el Posteo
    df_stock_previo_ajustado = consolidar_stock(
        dataframes['stock_previo'],
        nombre='Stock Previo'
    )

    df_stock_posterior_vs_previo = consolidar_stock(
        dataframes['stock_posterior'],
        nombre='Stock Posterior'
    )

    df_posteo_ajustar = dataframes['posteo'].copy()

    # --- 1. Preparar Posteo: Agregación por ubicacion, sku, calidad ---
    
    # Asegurar que la columna de cantidad sea numérica para el posteo y rellenar NaN con 0
    if 'cantidad_posteada' in df_posteo_ajustar.columns:
        df_posteo_ajustar['cantidad_posteada'] = pd.to_numeric(df_posteo_ajustar['cantidad_posteada'], errors='coerce').fillna(0)
    else:
        df_posteo_ajustar['cantidad_posteada'] = 0
    
    # Agrupar y sumar la cantidad posteada (respetando signos)
    df_posteo_agregado = df_posteo_ajustar.groupby(['ubicacion', 'sku', 'calidad'])['cantidad_posteada'].sum().reset_index()
    df_posteo_agregado = df_posteo_agregado.rename(columns={'cantidad_posteada': 'cantidad_posteada_total'})

    # --- 2. Ajustar Stock PREVIO: Merge y Cálculo ---
    
    # Asegurar que la cantidad disponible del stock previo sea numérica
    df_stock_previo_ajustado['cantidad_disponible'] = pd.to_numeric(df_stock_previo_ajustado['cantidad_disponible'], errors='coerce').fillna(0)

    # Merge de Stock Previo con Posteo Agregado.
    df_stock_previo_final = pd.merge(
        df_stock_previo_ajustado,
        df_posteo_agregado,
        on=['ubicacion', 'sku', 'calidad'],
        how='left'
    )
    
    # Rellenar NaN en la columna de posteo agregado con 0
    df_stock_previo_final['cantidad_posteada_total'] = df_stock_previo_final['cantidad_posteada_total'].fillna(0)
    
    # Calcular la cantidad ajustada del Stock PREVIO: Stock Previo Disponible + Cantidad Posteada Total
    # Esta es la cantidad "esperada" después del posteo.
    df_stock_previo_final['cantidad_esperada_ajustada'] = (
        df_stock_previo_final['cantidad_disponible'] + 
        df_stock_previo_final['cantidad_posteada_total']
    )
    
    # --- 3. Crear Claves Compuestas para Comparación (Aplicando Formato Consistente) ---
    columnas_clave = ['ubicacion', 'sku', 'calidad']

    # Clave en Stock Posterior (Cant. Disponible) - Este es el valor REAL a validar
    df_stock_posterior_vs_previo['cantidad_disponible'] = pd.to_numeric(df_stock_posterior_vs_previo['cantidad_disponible'], errors='coerce').fillna(0)
    # Redondear y convertir a entero para crear una cadena consistente
    cantidad_posterior_str = df_stock_posterior_vs_previo['cantidad_disponible'].round(0).astype(int).astype(str)
    
    df_stock_posterior_vs_previo['clave_completa'] = df_stock_posterior_vs_previo[columnas_clave].astype(str).agg('-'.join, axis=1) + '-' + cantidad_posterior_str
    
    # Clave en Stock Previo Ajustado (Cant. Esperada Ajustada) - Este es el set de referencia
    # Redondear y convertir a entero para crear una cadena consistente (cantidad_esperada_ajustada ya es numérica)
    cantidad_esperada_str = df_stock_previo_final['cantidad_esperada_ajustada'].round(0).astype(int).astype(str)
    
    df_stock_previo_final['clave_completa'] = df_stock_previo_final[columnas_clave].astype(str).agg('-'.join, axis=1) + '-' + cantidad_esperada_str

    # --- 4. Identificar Diferencias (Stock Posterior NO está en Stock Previo Ajustado) ---
    
    # Crear un set de claves únicas del Stock Previo Ajustado (el set de referencia)
    claves_stock_previo_ajustado = set(df_stock_previo_final['clave_completa'].unique())
    
    # Identificar qué claves del Stock Posterior (REAL) NO están en el Stock Previo Ajustado (ESPERADO)
    diferencias_balance_ajustado = df_stock_posterior_vs_previo[
        ~df_stock_posterior_vs_previo['clave_completa'].isin(claves_stock_previo_ajustado)
    ].copy()

    diferencias_balance_ajustado['columna_diferente'] = 'cantidad'

    # --- 5. Reportar Resultados ---

    if not diferencias_balance_ajustado.empty:
        print(f"\n⚠️   Diferencias detectadas (Stock Posterior vs Stock Previo Ajustado): Se encontraron {len(diferencias_balance_ajustado)} filas en Stock Posterior que NO coinciden en el Stock Previo + Posteo.")
        print("\n**Filas de Stock Posterior con diferencias (vs Stock Previo Ajustado):**")
        
        # Eliminar la columna temporal 'clave_completa' antes de mostrar el resultado
        diferencias_balance_ajustado.drop(columns=['clave_completa'], inplace=True)
        
        # Mostrar las primeras 10 filas con diferencias por print
        print(diferencias_balance_ajustado.head(10).to_string())
        
        # Agregar las diferencias al diccionario de DataFrames
        dataframes['diferencias_balance_ajustado'] = diferencias_balance_ajustado

        # Escribir un nuevo libro con las diferencias (usando la lógica existente para nombrar)
        if 'conteo' in dataframes and 'id_conteo' in dataframes['conteo'].columns:
            ids_conteo = dataframes['conteo']['id_conteo'].dropna().unique()
            if len(ids_conteo) > 0:
                primer_id_conteo = ids_conteo[0]
                
                # Crear el nuevo nombre del archivo
                nombre_archivo_con_id = f"diferencias_balance_ajustado_POSTERIOR_vs_PREVIO_{primer_id_conteo}.xlsx"
                
                # Obtener la ruta del directorio de resultado
                directorio_resultado = os.path.dirname(resultado)
                ruta_guardado = os.path.join(directorio_resultado, nombre_archivo_con_id)
                
                # Guardar el DataFrame
                diferencias_balance_ajustado.to_excel(ruta_guardado, index=False)
                print(f"\n💾  Archivo de diferencias guardado externamente: '{nombre_archivo_con_id}'")
            else:
                print("\n⚠️   Advertencia: No se encontró ID de conteo para nombrar el archivo de diferencias del balance ajustado.")
        
    else:
        print("\n✅  No se detectaron diferencias. Todas las combinaciones (ubicación, sku, calidad, cantidad disponible) del Stock Posterior coinciden con el Stock Previo ajustado por Posteo.")



### 4. Escritura de archivo de salida ###



if 'conteo' in dataframes and 'id_conteo' in dataframes['conteo'].columns:
    
    # Obtener el primer ID único y no vacío de la columna 'id_conteo'
    ids_conteo = dataframes['conteo']['id_conteo'].dropna().unique()
    
    if len(ids_conteo) > 0:
        # Tomar el primer ID único como identificador
        primer_id_conteo = ids_conteo[0]
        
        # Obtener la ruta del directorio del archivo de resultado original
        directorio_resultado = os.path.dirname(resultado)
        
        # Crear el nuevo nombre del archivo: "resultado_" + ID + ".xlsx"
        nuevo_nombre_archivo = f"resultado_{primer_id_conteo}.xlsx"
        
        # Actualizar la variable 'resultado' con la nueva ruta completa
        resultado = os.path.join(directorio_resultado, nuevo_nombre_archivo)

        print(f"\n✅  Creación exitosa del libro: '{nuevo_nombre_archivo}'")
    else:
        print("\n⚠️   No se encontraron IDs de conteo únicos para renombrar el archivo. Usando nombre por defecto.")
else:
    print("\n⚠️   El DataFrame 'conteo' o la columna 'id_conteo' no existen. Usando nombre por defecto.")

if dataframes:
    print(f"\n⚙️   Iniciando la escritura en '{nuevo_nombre_archivo}'...")
    
    try:
        with pd.ExcelWriter(resultado, engine='openpyxl') as writer:
            for nombre_hoja, df in dataframes.items():
                
                df.to_excel(writer, sheet_name=nombre_hoja, index=False)
                
        print(f"\n💾  Los archivos se han consolidado en '{os.path.basename(nuevo_nombre_archivo)}'.")
        
    except Exception as e:
        print(f"\n⚠️   Error al escribir el archivo de salida: {e}")
else:
    print("\n⚠️   No se pudo leer ningún archivo; la escritura del archivo de salida fue omitida.")