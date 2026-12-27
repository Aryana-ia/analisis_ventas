"""
Etapas del pipeline de análisis de ventas — v4.
Código portado del notebook PROanalisispower_v4.

Cambios de plomería respecto al notebook (sin efecto en la lógica):
  - Cada celda envuelta en una función.
  - Nombre del listado principal parametrizado (etapa_1_a_4(archivo_principal)).
  - exit() -> raise SystemExit(1).

Historial funcional:
  v2:   CONSTRUYE ALIANZA (CONSTALIANZA) + fix de comas en Paso 5.
  v3:   Paso 7.1 IGTF; Paso 10-13 MONEDA; DEF conserva MONEDA.
  v3.1: Paso 6, condición de respaldo CO/CR/DU desde columnas de pago.
  v3.2: MONEDA con etiquetas BS / USD / ANTICIPO y combinaciones (cambio de Ariana).
  v4:   Paso 5.1 -> ALERTAS_PASO_5.xlsx (RIF con nombres distintos en el maestro, clientes nuevos).
        Paso 7.0 -> ALERTAS_PASO_7.xlsx (códigos repetidos en el maestro, código nuevo con
                    descripción conocida, descripción distinta para mismo código/tienda, productos nuevos).
        Las alertas no cambian resultados: los conflictos se resuelven en el maestro.
"""
import pandas as pd  # noqa: F401


def etapa_1_a_4(archivo_principal):
    import pandas as pd

    print("--- INICIO: Ejecutando Pasos 1 a 4 (Lógica de Fechas Definitiva) ---")

    # --- 1. Carga de Datos ---
    print("\n--- PASO 1: Cargando archivo principal ---")
    columnas_como_texto = {
        'DOCUMENTO': str,
        'CODPROD': str,
        'CODVEND': str,
        'RIF': str,
        'FACTAFECT': str
    }
    try:
        df_empresas = pd.read_excel(
            archivo_principal,
            sheet_name='Empresas',
            dtype=columnas_como_texto
        )
        print("✅ Archivo 'Empresas' cargado correctamente.")
    except FileNotFoundError:
        print(f"❌ Error: No se encontró el archivo '{archivo_principal}'. Abortando.")
        raise SystemExit(1)
    
    # --- 2. Limpieza de Espacios ---
    print("\n--- PASO 2: Limpiando espacios innecesarios ---")
    for col in df_empresas.select_dtypes(include=['object']).columns:
        df_empresas[col] = df_empresas[col].str.strip().str.replace(r'\s+', ' ', regex=True)
    print("✅ Espacios limpiados.")

    # --- 3. Formateo de Fecha (VERSIÓN CON FECHA + HORA + MILISEGUNDOS) ---
    print("\n--- PASO 3: Estandarizando la columna de fecha ---")
    if 'FECHA' in df_empresas.columns:
        print("   - Formato de fecha esperado: YYYY-MM-DD HH:MM:SS.mmm (ej: 2026-01-12 16:12:32.000).")
        print("   - Aplicando la conversión correcta...")

        # %Y = año, %m = mes, %d = día
        # %H = hora, %M = minuto, %S = segundo
        # %f = fracción de segundo (milisegundos/microsegundos)
        df_empresas['FECHA'] = pd.to_datetime(
            df_empresas['FECHA'],
            format='%Y-%m-%d %H:%M:%S.%f',
            errors='coerce'
        )

        # Verificación final
        if df_empresas['FECHA'].isnull().any():
            print("   ⚠️ ADVERTENCIA: Quedaron fechas nulas. Algunos valores no cumplen el formato esperado.")
        else:
            print("✅ ¡Excelente! La columna 'FECHA' se convirtió correctamente.")
    else:
        print("⚠️ Advertencia: No se encontró la columna 'FECHA'.")

    # --- 4. Sustitución de Nombres de Empresa ---
    print("\n--- PASO 4: Sustituyendo nombres en la columna 'EMP' ---")
    mapa_empresas = {
        'ACEROS DE VALENCIA, C.A.': 'ACEVAL',
        'EL PUNTO DEL HIERRO, C.A.': 'BARQUISIMETO',
        'FERREACEVAL, C.A.': 'FERREACEVAL',
        'HIERRO EL ROBLE CCS, C.A.': 'CARACAS',
        'HIERRO METALES EL ROBLE, C.A.': 'MARACAY',
        'HIERROS PORTUGUESA, C.A.': 'PORTUGUESA',
        'FERRETERIA PUNTO DEL HIERRO, C.A.': 'BARCELONA',
        'CONSTRUYE ALIANZA, C.A': 'CONSTALIANZA'
    }
    df_empresas['EMP'] = df_empresas['EMP'].replace(mapa_empresas)
    print("✅ Nombres de empresas sustituidos.")

    # --- BLOQUE DE GUARDADO ---
    print("\n--- GUARDADO DE PROGRESO: Creando archivo Excel para los Pasos 1-4 ---")
    nombre_archivo_salida = 'resultado_pasos_1_a_4.xlsx'
    try:
        df_para_guardar = df_empresas.copy()

        if 'FECHA' in df_para_guardar.columns and pd.api.types.is_datetime64_any_dtype(df_para_guardar['FECHA']):
            # Guardar con fecha y hora (sin milisegundos)
            df_para_guardar['FECHA'] = df_para_guardar['FECHA'].dt.strftime('%d/%m/%Y %H:%M:%S')

        print(f"🔄 Guardando en '{nombre_archivo_salida}'...")
        df_para_guardar.to_excel(nombre_archivo_salida, index=False, sheet_name='Pasos_1_a_4_Definitivo')

        print(f"✅ ¡Éxito! El archivo '{nombre_archivo_salida}' ha sido creado con la lógica de fechas correcta.")

    except Exception as e:
        print(f"❌ Ocurrió un error al guardar el archivo: {e}")

    print("\n--- FIN DEL SCRIPT PARA PASOS 1-4 (Definitivo) ---")

def etapa_5():
    import pandas as pd

    print("--- INICIO: Ejecutando Paso 5 (Unificación por archivo externo + alertas + ajuste de vendedores) ---")

    # --- CARGA DEL PROGRESO ANTERIOR ---
    print("\n--- CARGANDO PROGRESO: Leyendo 'resultado_pasos_1_a_4.xlsx' ---")
    archivo_anterior = 'resultado_pasos_1_a_4.xlsx'
    try:
        columnas_como_texto = {
            'DOCUMENTO': str,
            'CODPROD': str,
            'CODVEND': str,
            'RIF': str,
            'FACTAFECT': str
        }
        df_empresas = pd.read_excel(
            archivo_anterior,
            dtype=columnas_como_texto
        )
        print(f"✅ Archivo '{archivo_anterior}' cargado correctamente.")
    except FileNotFoundError:
        print(f"❌ Error: No se encontró el archivo '{archivo_anterior}'.")
        print("   Asegúrate de haber ejecutado el script anterior primero.")
        raise SystemExit(1)

    # --- Limpieza ligera de espacios en columnas de texto ---
    for col in df_empresas.select_dtypes(include=['object']).columns:
        df_empresas[col] = df_empresas[col].astype(str).str.strip().str.replace(r'\s+', ' ', regex=True)

    # --- MODIFICACIÓN 1: Unificar NOMCLIE usando CLIENTES_UNICOS.xlsx ---
    print("\n--- PASO 5: Unificando 'NOMCLIE' usando coincidencias de 'RIF' desde 'CLIENTES_UNICOS.xlsx' ---")
    archivo_clientes_unicos = 'CLIENTES_UNICOS.xlsx'

    try:
        df_clientes_unicos = pd.read_excel(archivo_clientes_unicos, dtype={'RIF': str})
        print(f"✅ Archivo '{archivo_clientes_unicos}' cargado correctamente.")
    except FileNotFoundError:
        print(f"❌ Error: No se encontró el archivo '{archivo_clientes_unicos}'.")
        raise SystemExit(1)

    # Validar columnas requeridas
    for col in ['RIF', 'NOMCLIE']:
        if col not in df_clientes_unicos.columns:
            print(f"❌ Error: La columna '{col}' no existe en '{archivo_clientes_unicos}'.")
            raise SystemExit(1)

    # Normalizar
    df_clientes_unicos['RIF'] = df_clientes_unicos['RIF'].astype(str).str.strip().str.replace(r'\s+', ' ', regex=True)
    df_clientes_unicos['NOMCLIE'] = df_clientes_unicos['NOMCLIE'].astype(str).str.strip().str.replace(r'\s+', ' ', regex=True)
    df_empresas['RIF'] = df_empresas['RIF'].astype(str).str.strip().str.replace(r'\s+', ' ', regex=True)

    # Mapa RIF -> NOMCLIE
    mapa_clientes = (
        df_clientes_unicos
        .dropna(subset=['RIF', 'NOMCLIE'])
        .drop_duplicates(subset=['RIF'], keep='first')
        .set_index('RIF')['NOMCLIE']
    )

    # Guardar NOMCLIE original por trazabilidad
    if 'NOMCLIE' not in df_empresas.columns:
        df_empresas['NOMCLIE'] = pd.NA
    df_empresas['NOMCLIE_ORIGINAL'] = df_empresas['NOMCLIE']

    # Detectar coincidencias por RIF
    coincide_rif = df_empresas['RIF'].isin(mapa_clientes.index)

    # Aplicar unificación solo donde coincide
    df_empresas.loc[coincide_rif, 'NOMCLIE'] = df_empresas.loc[coincide_rif, 'RIF'].map(mapa_clientes)

    # NUEVA COLUMNA: indicador de unificación
    df_empresas['UNIFICADO'] = coincide_rif.map({True: 'SI', False: 'NO'})

    coincidencias = coincide_rif.sum()
    print(f"✅ Unificación completada. Coincidencias por RIF encontradas: {coincidencias}")

    # --- AÑADIR PREFIJO '.' A CLIENTES ESPECÍFICOS ---
    print("\n--- Ajustando nombres seleccionados: añadiendo prefijo '.' a clientes específicos ---")
    clientes_a_prefijar = [
        'ACEROS DE VALENCIA, C.A',
        'ACEROS DE VALENCIA, C.A.',
        'ACEROS DE VALENCIA, CA',
        'EL PUNTO DEL HIERRO, C.A.',
        'EL PUNTO DEL HIERRO C.A',
        'FERREACEVAL, C.A.',
        'FERREACEVAL, C.A. ',
        'HIERRO EL ROBLE CCS, C.A.',
        'HIERRO METALES EL ROBLE, C.A.',
        'HIERROS PORTUGUESA, C.A.',
        'FERRETERIA PUNTO DEL HIERRO, C.A.',
        'FERRETERIA PUNTO DEL HIERRO, C.A',
        'CARLOS ANDRES ACEVEDO TOBO',
        'JUAN ALBERTO REINA OLAYA',
        'CONSTRUCIONES BARINAS',
        'EL PUNTO DEL HIERRO BARINAS., C.A',
        'EL PUNTO DEL HIERRO BARINAS, C.A',
        'CONSTRUYE ALIANZA, C.A',
        'CONSTRUYE ALIANZA, C.A.',
        'CONSTRUYE ALIANZA C.A.'
    ]

    def add_dot_if_matches(name):
        if pd.isna(name):
            return name
        name_str = str(name).strip()
        if name_str in clientes_a_prefijar:
            return name_str if name_str.startswith('.') else '.' + name_str
        return name_str

    df_empresas['NOMCLIE'] = df_empresas['NOMCLIE'].apply(add_dot_if_matches)
    print("✅ Prefijos aplicados (si correspondía).")

    # --- MODIFICACIÓN 2: Sustituir nombres de vendedores en NOMVEND ---
    print("\n--- Ajustando columna 'NOMVEND' ---")
    if 'NOMVEND' in df_empresas.columns:
        reemplazo_vendedores = {
            'CARLOS ACEVEDO': 'CARLOS ANDRES ACEVEDO TOBO',
            'JUAN REINA': 'JUAN ALBERTO REINA OLAYA'
        }

        df_empresas['NOMVEND'] = (
            df_empresas['NOMVEND']
            .astype(str)
            .str.strip()
            .str.replace(r'\s+', ' ', regex=True)
            .replace(reemplazo_vendedores)
        )
        print("✅ Nombres de vendedores sustituidos en 'NOMVEND'.")
    else:
        print("⚠️ Advertencia: No existe la columna 'NOMVEND' en el archivo.")

    print("\n--- Vista previa con columnas clave actualizadas ---")
    columnas_preview = [c for c in ['RIF', 'NOMCLIE_ORIGINAL', 'NOMCLIE', 'UNIFICADO', 'NOMVEND'] if c in df_empresas.columns]
    print(df_empresas[columnas_preview].head(10))

    # --- PASO 5.1: ALERTAS DE CLIENTES (NUEVO) ---
    # No cambia ningún resultado: la unificación sigue usando la PRIMERA aparición de cada RIF
    # en CLIENTES_UNICOS.xlsx (igual que antes). Este bloque solo LOCALIZA lo que hay que decidir
    # y lo deja en 'ALERTAS_PASO_5.xlsx' (o en la pestaña de decisiones de la app):
    #   1) RIF repetidos en el maestro con NOMBRES DISTINTOS  -> decidir qué nombre queda.
    #   2) RIF del listado que no están en el maestro         -> clientes nuevos a incorporar.
    print("\n--- PASO 5.1: Buscando conflictos en 'CLIENTES_UNICOS.xlsx' y clientes nuevos ---")
    import numpy as np
    ARCHIVO_ALERTAS_5 = 'ALERTAS_PASO_5.xlsx'
    VALORES_VACIOS = ['', 'nan', 'NaN', 'None', '<NA>']

    def _diferencia_palabras(base, otro):
        """Describe en palabras qué cambia de 'base' a 'otro' (para decidir rápido)."""
        pb, po = str(base).split(), str(otro).split()
        quitadas = [p for p in pb if p not in po]
        agregadas = [p for p in po if p not in pb]
        partes = []
        if agregadas:
            partes.append("agrega: " + " ".join(agregadas))
        if quitadas:
            partes.append("quita: " + " ".join(quitadas))
        return " | ".join(partes) if partes else "solo cambia el orden/puntuación"

    def _escribir_alertas(ruta, hojas):
        """Guarda las hojas con formato legible: encabezado, filtros, anchos y DECISION resaltada."""
        from openpyxl.styles import Font, PatternFill, Alignment
        from openpyxl.utils import get_column_letter
        with pd.ExcelWriter(ruta, engine='openpyxl') as writer:
            for nombre, df_hoja in hojas.items():
                df_hoja.to_excel(writer, index=False, sheet_name=nombre)
                ws = writer.sheets[nombre]
                relleno_enc = PatternFill('solid', fgColor='1F3864')
                relleno_dec = PatternFill('solid', fgColor='FFF2CC')
                for celda in ws[1]:
                    celda.font = Font(bold=True, color='FFFFFF')
                    celda.fill = relleno_enc
                    celda.alignment = Alignment(vertical='center', wrap_text=True)
                for i, col in enumerate(df_hoja.columns, start=1):
                    muestra = df_hoja[col].astype(str).head(300).str.len()
                    ancho = max([len(str(col))] + muestra.tolist()) if len(muestra) else len(str(col))
                    ws.column_dimensions[get_column_letter(i)].width = min(max(ancho + 2, 10), 60)
                    if col == 'DECISION':
                        for fila in range(2, ws.max_row + 1):
                            ws.cell(row=fila, column=i).fill = relleno_dec
                ws.freeze_panes = 'A2'
                if ws.max_row > 1:
                    ws.auto_filter.ref = ws.dimensions

    try:
        # 1) Conflictos dentro del maestro: mismo RIF, nombres distintos
        maestro_cli = df_clientes_unicos[['RIF', 'NOMCLIE']].copy()
        maestro_cli['FILA_EXCEL'] = maestro_cli.index + 2  # fila real en el Excel (encabezado = fila 1)
        maestro_cli = maestro_cli[~maestro_cli['RIF'].isin(VALORES_VACIOS)]
        repetidos = maestro_cli[maestro_cli.duplicated(subset=['RIF'], keep=False)].copy()
        n_nombres = repetidos.groupby('RIF')['NOMCLIE'].transform('nunique')
        rif_identicos = repetidos.loc[n_nombres == 1, 'RIF'].nunique()
        conflictos_cli = repetidos[n_nombres > 1].sort_values(['RIF', 'FILA_EXCEL']).copy()

        # Contexto desde el listado del mes (para priorizar y decidir con información)
        listado_rif = df_empresas[~df_empresas['RIF'].isin(VALORES_VACIOS)]
        filas_por_rif = listado_rif.groupby('RIF').size()
        nombres_por_rif = listado_rif.groupby('RIF')['NOMCLIE_ORIGINAL'].agg(
            lambda s: ' | '.join(sorted(set(s.dropna().astype(str))))
        )

        if not conflictos_cli.empty:
            primera_fila = conflictos_cli.groupby('RIF')['FILA_EXCEL'].transform('min')
            conflictos_cli['EN_USO_ACTUAL'] = np.where(conflictos_cli['FILA_EXCEL'] == primera_fila, 'SI', 'NO')
            nombre_en_uso = conflictos_cli.loc[conflictos_cli['EN_USO_ACTUAL'] == 'SI'].set_index('RIF')['NOMCLIE']
            conflictos_cli['DIFERENCIA_VS_EN_USO'] = [
                '' if uso == 'SI' else _diferencia_palabras(nombre_en_uso[rif], nom)
                for rif, nom, uso in zip(conflictos_cli['RIF'], conflictos_cli['NOMCLIE'], conflictos_cli['EN_USO_ACTUAL'])
            ]
            conflictos_cli['FILAS_EN_LISTADO'] = conflictos_cli['RIF'].map(filas_por_rif).fillna(0).astype(int)
            conflictos_cli['AFECTA_ESTE_MES'] = np.where(conflictos_cli['FILAS_EN_LISTADO'] > 0, 'SI', 'NO')
            conflictos_cli['NOMBRES_EN_LISTADO'] = conflictos_cli['RIF'].map(nombres_por_rif).fillna('')
            conflictos_cli['DECISION'] = ''
            conflictos_cli = conflictos_cli.sort_values(['AFECTA_ESTE_MES', 'RIF', 'FILA_EXCEL'],
                                                        ascending=[False, True, True])
            conflictos_cli = conflictos_cli[['RIF', 'NOMCLIE', 'FILA_EXCEL', 'EN_USO_ACTUAL', 'DIFERENCIA_VS_EN_USO',
                                             'AFECTA_ESTE_MES', 'FILAS_EN_LISTADO', 'NOMBRES_EN_LISTADO', 'DECISION']]
        else:
            conflictos_cli = pd.DataFrame(columns=['RIF', 'NOMCLIE', 'FILA_EXCEL', 'EN_USO_ACTUAL', 'DIFERENCIA_VS_EN_USO',
                                                   'AFECTA_ESTE_MES', 'FILAS_EN_LISTADO', 'NOMBRES_EN_LISTADO', 'DECISION'])

        # 2) Clientes nuevos: RIF del listado que no están en el maestro
        nuevos = df_empresas.loc[(df_empresas['UNIFICADO'] == 'NO') & ~df_empresas['RIF'].isin(VALORES_VACIOS)]
        if not nuevos.empty:
            agg = {
                'FILAS_EN_LISTADO': ('RIF', 'size'),
                'NOMBRE_SUGERIDO': ('NOMCLIE_ORIGINAL', lambda s: s.dropna().astype(str).value_counts().index[0]
                                    if s.notna().any() else ''),
                'VARIANTES_EN_LISTADO': ('NOMCLIE_ORIGINAL', lambda s: ' | '.join(sorted(set(s.dropna().astype(str))))),
            }
            if 'EMP' in nuevos.columns:
                agg['TIENDAS'] = ('EMP', lambda s: ', '.join(sorted(set(s.dropna().astype(str)))))
            clientes_nuevos = nuevos.groupby('RIF').agg(**agg).reset_index()
            clientes_nuevos['N_VARIANTES'] = clientes_nuevos['VARIANTES_EN_LISTADO'].str.count(r' \| ') + 1
            clientes_nuevos['DECISION'] = ''
            clientes_nuevos = clientes_nuevos.sort_values('FILAS_EN_LISTADO', ascending=False)
        else:
            clientes_nuevos = pd.DataFrame(columns=['RIF', 'FILAS_EN_LISTADO', 'NOMBRE_SUGERIDO',
                                                    'VARIANTES_EN_LISTADO', 'TIENDAS', 'N_VARIANTES', 'DECISION'])

        n_conf = conflictos_cli['RIF'].nunique()
        n_conf_mes = conflictos_cli.loc[conflictos_cli['AFECTA_ESTE_MES'] == 'SI', 'RIF'].nunique()
        resumen_5 = pd.DataFrame([
            ['RIF con nombres distintos en el maestro', n_conf,
             'Elegir en la hoja RIF_CONFLICTOS qué nombre queda. Mientras tanto se usa el marcado EN_USO_ACTUAL = SI.'],
            ['   ...de esos, presentes en el listado de este mes', n_conf_mes,
             'Prioridad: afectan los resultados de este mes.'],
            ['RIF repetidos con el mismo nombre (inofensivos)', rif_identicos,
             'Sin impacto. Se pueden borrar del maestro para dejarlo limpio.'],
            ['Clientes nuevos (RIF que no están en el maestro)', len(clientes_nuevos),
             'Revisar la hoja CLIENTES_NUEVOS e incorporarlos al maestro con el nombre correcto.'],
        ], columns=['INDICADOR', 'CANTIDAD', 'QUE_HACER'])

        _escribir_alertas(ARCHIVO_ALERTAS_5, {
            'RESUMEN': resumen_5,
            'RIF_CONFLICTOS': conflictos_cli,
            'CLIENTES_NUEVOS': clientes_nuevos,
        })

        if n_conf:
            print(f"⚠️ ALERTA: {n_conf} RIF tienen nombres distintos en el maestro ({n_conf_mes} aparecen este mes).")
            for rif, grupo in conflictos_cli.groupby('RIF', sort=False):
                opciones = ' / '.join(f"'{n}'" + (' [EN USO]' if u == 'SI' else '')
                                      for n, u in zip(grupo['NOMCLIE'], grupo['EN_USO_ACTUAL']))
                print(f"   - {rif}: {opciones}")
        else:
            print("✅ Sin conflictos de nombre por RIF en el maestro.")
        print(f"ℹ️ Clientes nuevos a incorporar: {len(clientes_nuevos)}")
        print(f"📋 Detalle para decidir en '{ARCHIVO_ALERTAS_5}'.")
    except Exception as e:
        # Las alertas nunca detienen el pipeline
        print(f"⚠️ No se pudieron generar las alertas del Paso 5 (la unificación NO se afectó): {e}")

    # --- BLOQUE DE GUARDADO ---
    print("\n--- GUARDADO DE PROGRESO: Creando archivo Excel para el Paso 5 ---")
    nombre_archivo_salida = 'resultado_paso_5.xlsx'
    try:
        print(f"🔄 Guardando en '{nombre_archivo_salida}'...")
        df_empresas.to_excel(nombre_archivo_salida, index=False, sheet_name='Paso_5_Unificado')
        print(f"✅ ¡Éxito! El archivo '{nombre_archivo_salida}' ha sido creado.")
    except Exception as e:
        print(f"❌ Ocurrió un error al guardar el archivo: {e}")

    print("\n--- FIN DEL SCRIPT PARA PASO 5 ---")

def etapa_6():
    import pandas as pd
    import numpy as np
    import re

    print("--- INICIO: Ejecutando Paso 6 (CU con EMP abreviado y garantía de unicidad '-A') ---")

    # --- CARGA DEL PROGRESO ANTERIOR ---
    INPUT_FILE = 'resultado_paso_5.xlsx'
    OUTPUT_FILE = 'resultado_paso_6.xlsx'

    print(f"\n--- CARGANDO PROGRESO: Leyendo '{INPUT_FILE}' ---")
    try:
        columnas_como_texto = {
            'DOCUMENTO': str,
            'CODPROD': str,
            'CODVEND': str,
            'RIF': str,
            'FACTAFECT': str,
        }
        df_empresas = pd.read_excel(INPUT_FILE, dtype=columnas_como_texto)

        # FECHA ahora puede venir con hora. Parseo robusto:
        if 'FECHA' in df_empresas.columns:
            df_empresas['FECHA'] = pd.to_datetime(
                df_empresas['FECHA'],
                errors='coerce',
                dayfirst=True
            )

        print(f"✅ Archivo '{INPUT_FILE}' cargado correctamente. Filas: {len(df_empresas)}")
    except FileNotFoundError:
        print(f"❌ Error: No se encontró el archivo '{INPUT_FILE}'. Asegúrate de ejecutar el paso anterior.")
        raise SystemExit(1)

    # --- NORMALIZACIONES BÁSICAS ---
    columnas_clave = ['TIPDOC', 'CAJA', 'DOCUMENTO']
    for col in columnas_clave:
        if col in df_empresas.columns:
            df_empresas[col] = df_empresas[col].fillna('').astype(str).str.strip()

    # Manejo de CAJA: intentar entero, sino dejar como string
    if 'CAJA' in df_empresas.columns:
        caja_num = pd.to_numeric(df_empresas['CAJA'], errors='coerce')
        df_empresas.loc[caja_num.notna(), 'CAJA'] = caja_num[caja_num.notna()].astype(int).astype(str)
        df_empresas.loc[caja_num.isna(), 'CAJA'] = df_empresas.loc[caja_num.isna(), 'CAJA'].fillna('').astype(str).str.strip()

    # Asegurar columnas monetarias numéricas
    for col in ['CONTADO', 'CREDITO', 'ANTICIPOCON', 'ANTICIPOCXC']:
        if col in df_empresas.columns:
            df_empresas[col] = pd.to_numeric(df_empresas[col], errors='coerce').fillna(0)
        else:
            df_empresas[col] = 0.0

    # ------------------ MAPEADO DE EMP A ABREVIATURA ------------------
    emp_map = {
        'ACEVAL': 'ACEV',
        'BARQUISIMETO': 'BQTO',
        'FERREACEVAL': 'FERRE',
        'CARACAS': 'CCS',
        'MARACAY': 'MCY',
        'PORTUGUESA': 'PORT',
        'BARCELONA': 'BLN',
        'CONSTALIANZA': 'CONSTALIANZA'
    }

    def get_emp_abbr(val) -> str:
        if pd.isna(val):
            return ''
        s = str(val).strip().upper()
        if s in emp_map:
            return emp_map[s]
        for k, v in emp_map.items():
            if k in s:
                return v
        return ''

    if 'EMP' in df_empresas.columns:
        df_empresas['EMP_ABBR'] = df_empresas['EMP'].apply(get_emp_abbr)
    else:
        df_empresas['EMP_ABBR'] = ''

    # ------------------ Obtener FISCAL/GUIA ------------------
    posibles_fiscal_cols = ['FISCAL/GUIA', 'FISCAL', 'GUIA']
    fiscal_col = next((c for c in posibles_fiscal_cols if c in df_empresas.columns), None)

    def extract_fiscal_letter(val) -> str:
        if pd.isna(val):
            return ''
        s = str(val).strip().upper()
        m = re.search(r'[A-Z]', s)
        return m.group(0) if m else ''

    if fiscal_col:
        df_empresas['FISCAL_LETRA'] = df_empresas[fiscal_col].apply(extract_fiscal_letter)
    else:
        df_empresas['FISCAL_LETRA'] = ''

    # ------------------ Formateo de FECHA para la CU (SIN HORA) ------------------
    if 'FECHA' in df_empresas.columns and pd.api.types.is_datetime64_any_dtype(df_empresas['FECHA']):
        df_empresas['FECHA_FOR_CU'] = df_empresas['FECHA'].dt.strftime('%d/%m/%Y').fillna('')
    else:
        df_empresas['FECHA_FOR_CU'] = ''

    # ------------------ Determinar código de condición CO/CR/DU/AN/ANCR/ANCO ------------------
    group_cols_cond = ['TIPDOC', 'EMP', 'FECHA_FOR_CU', 'CAJA', 'DOCUMENTO']
    if fiscal_col:
        group_cols_cond.insert(2, fiscal_col)  # TIPDOC, EMP, FISCAL/GUIA, FECHA, CAJA, DOCUMENTO

    # ------------------ Banderas de pago por forma (respaldo de CONTADO/CREDITO) ------------------
    # Hay ventas con CONTADO = 0 y CREDITO = 0 que sí se pagaron (BS, dólares, etc.).
    # Para esas, la condición se deduce de las columnas de pago:
    #   - alguna columna de CONTADO > 0  -> CO
    #   - alguna columna de CRÉDITO > 0  -> CR
    #   - ambas                          -> DU
    # Se usan banderas temporales (0/1) para NO alterar las columnas originales del archivo.
    COLS_PAGO_CONTADO = ['DOLAREFECTCONT', 'DOLAEXTCONT', 'BSEFECTCONT', 'OTROSBSCONT', 'ANTICIPOCON']
    COLS_PAGO_CREDITO = ['DOLAREFECTCRED', 'DOLAREXTCRED', 'BSEFECTCRED', 'OTROSBSCRED', 'ANTICIPOCXC']

    def bandera_pago(columnas, nombre_grupo):
        presentes = [c for c in columnas if c in df_empresas.columns]
        faltantes = [c for c in columnas if c not in df_empresas.columns]
        if faltantes:
            print(f"   ⚠️ Columnas de pago {nombre_grupo} no encontradas (se ignoran): {faltantes}")
        if not presentes:
            return pd.Series(0, index=df_empresas.index)
        valores = df_empresas[presentes].apply(pd.to_numeric, errors='coerce').fillna(0)
        return (valores > 0).any(axis=1).astype(int)

    df_empresas['_PAGO_CONT_FLAG'] = bandera_pago(COLS_PAGO_CONTADO, 'CONTADO')
    df_empresas['_PAGO_CRED_FLAG'] = bandera_pago(COLS_PAGO_CREDITO, 'CRÉDITO')

    cond_summary = (
        df_empresas
        .groupby(group_cols_cond)[['CONTADO', 'CREDITO', 'ANTICIPOCON', 'ANTICIPOCXC',
                                   '_PAGO_CONT_FLAG', '_PAGO_CRED_FLAG']]
        .sum(min_count=1)
        .reset_index()
    )

    def choose_cond(row):
        anticipo_con = row.get('ANTICIPOCON', 0) or 0
        anticipo_cxc = row.get('ANTICIPOCXC', 0) or 0
        contado_val = row.get('CONTADO', 0) or 0
        credito_val = row.get('CREDITO', 0) or 0

        anticipo = (anticipo_con + anticipo_cxc) > 0
        contado = contado_val > 0
        credito = credito_val > 0

        if anticipo and credito:
            return 'ANCR'
        if anticipo and contado:
            return 'ANCO'
        if anticipo:
            return 'AN'

        if contado and not credito:
            return 'CO'
        if credito and not contado:
            return 'CR'
        if credito and contado:
            return 'DU'

        # Respaldo: CONTADO y CREDITO en 0, pero hay pagos registrados
        pago_contado = (row.get('_PAGO_CONT_FLAG', 0) or 0) > 0
        pago_credito = (row.get('_PAGO_CRED_FLAG', 0) or 0) > 0

        if pago_contado and pago_credito:
            return 'DU'
        if pago_contado:
            return 'CO'
        if pago_credito:
            return 'CR'

        return ''

    def build_cond_key(row):
        if fiscal_col:
            return (
                row.get('TIPDOC', ''),
                row.get('EMP', ''),
                row.get(fiscal_col, ''),
                row.get('FECHA_FOR_CU', ''),
                row.get('CAJA', ''),
                row.get('DOCUMENTO', '')
            )
        return (
            row.get('TIPDOC', ''),
            row.get('EMP', ''),
            row.get('FECHA_FOR_CU', ''),
            row.get('CAJA', ''),
            row.get('DOCUMENTO', '')
        )

    cond_map = {build_cond_key(r): choose_cond(r) for _, r in cond_summary.iterrows()}

    df_empresas['COND_COD'] = df_empresas.apply(
        lambda r: cond_map.get(build_cond_key(r), ''),
        axis=1
    )

    # Auditoría: facturas resueltas por la regla de respaldo
    sin_cont_cred = (
        (cond_summary['CONTADO'].fillna(0) <= 0)
        & (cond_summary['CREDITO'].fillna(0) <= 0)
        & ((cond_summary['ANTICIPOCON'].fillna(0) + cond_summary['ANTICIPOCXC'].fillna(0)) <= 0)
    )
    por_respaldo = cond_summary[sin_cont_cred].apply(choose_cond, axis=1)
    por_respaldo = por_respaldo[por_respaldo != '']
    if len(por_respaldo):
        print(f"✅ Facturas con CONTADO/CREDITO en 0 resueltas por columnas de pago: {len(por_respaldo)} "
              f"-> {por_respaldo.value_counts().to_dict()}")
    sin_condicion = (cond_summary.apply(choose_cond, axis=1) == '').sum()
    if sin_condicion:
        print(f"⚠️ Facturas que siguen sin condición (sin ningún pago registrado): {sin_condicion}")

    df_empresas.drop(columns=['_PAGO_CONT_FLAG', '_PAGO_CRED_FLAG'], inplace=True)

    # ------------------ Bandera RET por RETENCION > 0 ------------------
    df_empresas['RET_FLAG'] = np.where(
        pd.to_numeric(df_empresas.get('RETENCION', 0), errors='coerce').fillna(0) > 0,
        'RET',
        ''
    )

    # ------------------ Construcción de la CU_BASE (sin sufijo) ------------------
    def build_fiscal_cond(ret_flag: str, fiscal: str, cond: str) -> list:
        fiscal_cond = (fiscal + cond).strip()
        parts = []
        if fiscal_cond:
            parts.append(fiscal_cond)
        if ret_flag:
            parts.append(ret_flag)
        return parts

    def build_cu_base(row):
        tipodoc = str(row.get('TIPDOC', '')).strip()
        emp_abbr = str(row.get('EMP_ABBR', '')).strip()
        fiscal = str(row.get('FISCAL_LETRA', '')).strip()
        cond = str(row.get('COND_COD', '')).strip()
        ret_flag = str(row.get('RET_FLAG', '')).strip()
        caja = str(row.get('CAJA', '')).strip()
        documento = str(row.get('DOCUMENTO', '')).strip()
        fecha = str(row.get('FECHA_FOR_CU', '')).strip()  # solo fecha, sin hora

        parts = [tipodoc]
        if emp_abbr:
            parts.append(emp_abbr)
        parts.extend(build_fiscal_cond(ret_flag, fiscal, cond))
        parts.extend([caja, documento, fecha])

        return '-'.join([p for p in parts if p != ''])

    df_empresas['CU_BASE'] = df_empresas.apply(build_cu_base, axis=1)

    # ------------------ Asignar sufijo '-A' a la PRIMERA fila por CU_BASE ------------------
    is_first_per_cu = ~df_empresas.duplicated(subset=['CU_BASE'], keep='first')
    df_empresas['CU'] = df_empresas['CU_BASE'].astype(str)
    df_empresas.loc[is_first_per_cu, 'CU'] = df_empresas.loc[is_first_per_cu, 'CU'] + '-A'
    df_empresas.loc[~is_first_per_cu, 'CU'] = (
        df_empresas.loc[~is_first_per_cu, 'CU']
        .astype(str)
        .str.replace(r'-A$', '', regex=True)
    )

    print("✅ CU_BASE construida y sufijos '-A' asignados (incluye EMP_ABBR, FECHA sin hora, condición y RET).")

    # ------------------ VALIDACIÓN ADICIONAL: garantizar unicidad '-A' por CU_BASE ------------------
    mask_A = df_empresas['CU'].str.endswith('-A', na=False)
    counts_A_per_base = df_empresas.loc[mask_A, 'CU_BASE'].value_counts()
    conflict_bases = counts_A_per_base[counts_A_per_base > 1]

    if not conflict_bases.empty:
        print("⚠️ Se detectaron CU_BASE con más de una fila marcada con '-A'. Se aplicará corrección conservadora.")
        for base, _ in conflict_bases.items():
            idxs = df_empresas[(df_empresas['CU_BASE'] == base) & df_empresas['CU'].str.endswith('-A')].index.tolist()
            for idx in idxs[1:]:
                df_empresas.at[idx, 'CU'] = re.sub(r'-A$', '', str(df_empresas.at[idx, 'CU']))
        print(f"✅ Corrección aplicada a {len(conflict_bases)} CU_BASE con conflicto.")
    else:
        print("✅ Validación: No se encontraron conflictos de '-A' por CU_BASE.")

    # ------------------ Reporte resumido ------------------
    total_cu_base = df_empresas['CU_BASE'].nunique()
    total_cu_with_A = df_empresas['CU'].str.endswith('-A', na=False).sum()
    print(f"\nResumen: CU_BASE únicas = {total_cu_base}, filas con '-A' = {total_cu_with_A}")

    # --- Corrección: FACTAFECT vacío debe permanecer vacío ---
    if 'FACTAFECT' in df_empresas.columns:
        df_empresas['FACTAFECT'] = df_empresas['FACTAFECT'].replace(
            ['nan', 'NaN', 'None', '<NA>', ''],
            pd.NA
        )

    # --- GUARDADO ---
    print(f"\n--- GUARDADO: escribiendo '{OUTPUT_FILE}' ---")
    try:
        df_save = df_empresas.copy()

        # Guardar FECHA con hora (si existe), pero CU ya usa FECHA_FOR_CU sin hora
        if 'FECHA' in df_save.columns and pd.api.types.is_datetime64_any_dtype(df_save['FECHA']):
            df_save['FECHA'] = df_save['FECHA'].dt.strftime('%d/%m/%Y %H:%M:%S')

        df_save.to_excel(OUTPUT_FILE, index=False, sheet_name='Paso_6_CU')
        print(f"✅ Archivo '{OUTPUT_FILE}' creado correctamente.")
    except Exception as e:
        print(f"❌ Error al guardar '{OUTPUT_FILE}': {e}")

    print("\n--- FIN DEL SCRIPT PARA PASO 6 ---")


def etapa_7():
    import pandas as pd
    import numpy as np

    print("--- INICIO: Ejecutando Paso 7 (Unificación DESCRIP/FAM desde DESCRIP_UNICAS + alertas) ---")

    # --- CARGA DEL PROGRESO ANTERIOR ---
    print("\n--- CARGANDO PROGRESO: Leyendo 'resultado_paso_6.xlsx' ---")
    archivo_anterior = 'resultado_paso_6.xlsx'
    try:
        columnas_como_texto = {
            'DOCUMENTO': str,
            'CODPROD': str,
            'CODVEND': str,
            'RIF': str,
            'FACTAFECT': str,
            'EMP': str,
            'TIPO': str
        }
        df_empresas = pd.read_excel(archivo_anterior, dtype=columnas_como_texto)

        print(f"✅ Archivo '{archivo_anterior}' cargado. Contiene {len(df_empresas)} filas.")

    except FileNotFoundError:
        print(f"❌ Error: No se encontró el archivo '{archivo_anterior}'.")
        raise SystemExit(1)

    # --- Limpieza básica de textos sin forzar nulos a 'nan' ---
    for col in df_empresas.select_dtypes(include=['object']).columns:
        df_empresas[col] = df_empresas[col].where(
            df_empresas[col].isna(),
            df_empresas[col].str.strip().str.replace(r'\s+', ' ', regex=True)
        )

    # --- PASO 7: Actualizar DESCRIP y FAM desde DESCRIP_UNICAS.xlsx ---
    print("\n--- PASO 7: Actualizando 'DESCRIP' y 'FAM' desde 'DESCRIP_UNICAS.xlsx' ---")
    try:
        df_descr_unicas = pd.read_excel(
            'DESCRIP_UNICAS.xlsx',
            dtype={'EMP': str, 'TIPO': str, 'CODPROD': str}
        )
        print(f"✅ Archivo 'DESCRIP_UNICAS.xlsx' cargado. Contiene {len(df_descr_unicas)} filas.")

        # Validar columnas obligatorias
        columnas_obligatorias = ['EMP', 'TIPO', 'CODPROD', 'DESCRIP', 'FAM']
        faltantes = [c for c in columnas_obligatorias if c not in df_descr_unicas.columns]
        if faltantes:
            print(f"❌ Error: Faltan columnas en DESCRIP_UNICAS.xlsx: {faltantes}")
            raise SystemExit(1)

        # Limpieza de espacios
        for col in df_descr_unicas.select_dtypes(include=['object']).columns:
            df_descr_unicas[col] = df_descr_unicas[col].where(
                df_descr_unicas[col].isna(),
                df_descr_unicas[col].str.strip().str.replace(r'\s+', ' ', regex=True)
            )

        # --- PASO 7.0: ALERTAS DE DESCRIPCIONES (NUEVO) ---
        # No cambia ningún resultado: la unión sigue usando la PRIMERA aparición de cada
        # EMP+TIPO+CODPROD (igual que antes). Este bloque solo LOCALIZA lo que hay que decidir
        # y lo deja en 'ALERTAS_PASO_7.xlsx' (o en la pestaña de decisiones de la app):
        #   1) MAESTRO_DUPLICADOS:   mismo EMP+TIPO+CODPROD repetido en el maestro con DESCRIP/FAM distintas.
        #   2) CODIGO_NUEVO:         código del listado que NO está en el maestro, pero su descripción SÍ
        #                            existe ahí con otro código (señal de que el código cambió en el sistema).
        #   3) DESCRIPCION_DISTINTA: misma tienda + mismo código, pero la descripción del listado es distinta
        #                            a la del maestro (con la diferencia y qué tan grande es).
        #   4) PRODUCTOS_NUEVOS:     código y descripción que no existen en el maestro.
        # Nota: "misma descripción con varios códigos" DENTRO del maestro NO es alerta: es justamente
        # como el maestro unifica códigos viejos en una sola descripción estándar.
        print("\n--- PASO 7.0: Buscando conflictos en 'DESCRIP_UNICAS.xlsx' y cambios contra el listado ---")
        ARCHIVO_ALERTAS_7 = 'ALERTAS_PASO_7.xlsx'
        try:
            import re
            import difflib
            import unicodedata

            def _clave_texto(texto):
                """Clave de comparación: sin acentos, mayúsculas, solo letras y números."""
                t = unicodedata.normalize('NFKD', str(texto)).encode('ascii', 'ignore').decode('ascii')
                return re.sub(r'[^A-Z0-9]', '', t.upper())

            def _diferencia_palabras(base, otro):
                pb, po = str(base).split(), str(otro).split()
                quitadas = [p for p in pb if p not in po]
                agregadas = [p for p in po if p not in pb]
                return ' '.join(quitadas), ' '.join(agregadas)

            def _numeros(texto):
                """Números de la descripción por su VALOR: '20,00' = '20' y '42,5' = '42.5'."""
                return sorted(float(n.replace(',', '.')) for n in re.findall(r'\d+(?:[.,]\d+)?', str(texto)))

            def _nivel_diferencia(a, b):
                """Clasifica qué tan distinta es la descripción del listado respecto a la del maestro.
                Si cambian los números (medidas, calibres, pesos) es MAYOR aunque el texto se parezca:
                'ROMANILLA W-2 X 0,90 MM' y 'ROMANILLA W-3 X 0,70 MM' son productos distintos."""
                similitud = difflib.SequenceMatcher(None, str(a).upper(), str(b).upper()).ratio()
                if _clave_texto(a) == _clave_texto(b):
                    return similitud, '1-MENOR (solo mayúsculas/espacios/puntuación)'
                if _numeros(a) != _numeros(b):
                    return similitud, '3-MAYOR (cambian medidas/números: ¿otro producto?)'
                if similitud >= 0.85:
                    return similitud, '2-MODERADO (abreviatura o detalle)'
                return similitud, '3-MAYOR (texto muy distinto: ¿código reutilizado?)'

            def _escribir_alertas(ruta, hojas):
                from openpyxl.styles import Font, PatternFill, Alignment
                from openpyxl.utils import get_column_letter
                with pd.ExcelWriter(ruta, engine='openpyxl') as writer:
                    for nombre, df_hoja in hojas.items():
                        df_hoja.to_excel(writer, index=False, sheet_name=nombre)
                        ws = writer.sheets[nombre]
                        relleno_enc = PatternFill('solid', fgColor='1F3864')
                        relleno_dec = PatternFill('solid', fgColor='FFF2CC')
                        for celda in ws[1]:
                            celda.font = Font(bold=True, color='FFFFFF')
                            celda.fill = relleno_enc
                            celda.alignment = Alignment(vertical='center', wrap_text=True)
                        for i, col in enumerate(df_hoja.columns, start=1):
                            muestra = df_hoja[col].astype(str).head(300).str.len()
                            ancho = max([len(str(col))] + muestra.tolist()) if len(muestra) else len(str(col))
                            ws.column_dimensions[get_column_letter(i)].width = min(max(ancho + 2, 10), 60)
                            if col == 'DECISION':
                                for fila in range(2, ws.max_row + 1):
                                    ws.cell(row=fila, column=i).fill = relleno_dec
                        ws.freeze_panes = 'A2'
                        if ws.max_row > 1:
                            ws.auto_filter.ref = ws.dimensions

            CLAVES = ['EMP', 'TIPO', 'CODPROD']

            # --- Maestro (antes de quitar duplicados) ---
            maestro = df_descr_unicas[CLAVES + ['DESCRIP', 'FAM']].copy()
            maestro['FILA_EXCEL'] = maestro.index + 2
            maestro = maestro.dropna(subset=CLAVES)
            maestro['_D'] = maestro['DESCRIP'].fillna('').astype(str)
            maestro['_F'] = maestro['FAM'].fillna('').astype(str)

            # --- Listado del mes (descripciones ORIGINALES, antes de la unificación) ---
            listado = df_empresas.dropna(subset=CLAVES)[CLAVES + ['DESCRIP', 'FAM']].copy()
            listado['DESCRIP'] = listado['DESCRIP'].fillna('').astype(str)
            filas_listado_por_clave = listado.groupby(CLAVES).size()

            # 1) MAESTRO_DUPLICADOS
            repetidos = maestro[maestro.duplicated(subset=CLAVES, keep=False)].copy()
            n_desc = repetidos.groupby(CLAVES)['_D'].transform('nunique')
            n_fam = repetidos.groupby(CLAVES)['_F'].transform('nunique')
            claves_identicas = repetidos.loc[(n_desc == 1) & (n_fam == 1)].groupby(CLAVES).ngroups
            dup_conf = repetidos[(n_desc > 1) | (n_fam > 1)].copy()
            columnas_dup = CLAVES + ['DESCRIP', 'FAM', 'FILA_EXCEL', 'EN_USO_ACTUAL', 'TIPO_CONFLICTO',
                                     'PALABRAS_QUITADAS', 'PALABRAS_AGREGADAS', 'AFECTA_ESTE_MES', 'FILAS_EN_LISTADO', 'DECISION']
            if not dup_conf.empty:
                dup_conf['TIPO_CONFLICTO'] = np.select(
                    [(n_desc > 1) & (n_fam > 1), n_desc > 1], ['DESCRIP y FAM distintas', 'DESCRIP distinta'],
                    default='FAM distinta')[((n_desc > 1) | (n_fam > 1)).values]
                dup_conf = dup_conf.sort_values(CLAVES + ['FILA_EXCEL'])
                primera = dup_conf.groupby(CLAVES)['FILA_EXCEL'].transform('min')
                dup_conf['EN_USO_ACTUAL'] = np.where(dup_conf['FILA_EXCEL'] == primera, 'SI', 'NO')
                en_uso = dup_conf.loc[dup_conf['EN_USO_ACTUAL'] == 'SI'].set_index(CLAVES)['_D']
                difs = [('', '') if uso == 'SI' else _diferencia_palabras(en_uso[(e, t, c)], d)
                        for e, t, c, d, uso in zip(dup_conf['EMP'], dup_conf['TIPO'], dup_conf['CODPROD'],
                                                   dup_conf['_D'], dup_conf['EN_USO_ACTUAL'])]
                dup_conf['PALABRAS_QUITADAS'] = [q for q, _ in difs]
                dup_conf['PALABRAS_AGREGADAS'] = [a for _, a in difs]
                dup_conf['FILAS_EN_LISTADO'] = [int(filas_listado_por_clave.get((e, t, c), 0))
                                                for e, t, c in zip(dup_conf['EMP'], dup_conf['TIPO'], dup_conf['CODPROD'])]
                dup_conf['AFECTA_ESTE_MES'] = np.where(dup_conf['FILAS_EN_LISTADO'] > 0, 'SI', 'NO')
                dup_conf['DECISION'] = ''
                dup_conf = dup_conf.sort_values(['AFECTA_ESTE_MES'] + CLAVES + ['FILA_EXCEL'],
                                                ascending=[False, True, True, True, True])[columnas_dup]
            else:
                dup_conf = pd.DataFrame(columns=columnas_dup)

            # --- Productos únicos del listado contra el maestro (primera aparición, igual que la unión) ---
            maestro_uso = maestro.drop_duplicates(subset=CLAVES, keep='first')
            productos = (listado.groupby(CLAVES + ['DESCRIP'])
                         .agg(FAM_LISTADO=('FAM', lambda s: s.dropna().astype(str).iloc[0] if s.notna().any() else ''),
                              FILAS_EN_LISTADO=('EMP', 'size'))
                         .reset_index()
                         .rename(columns={'DESCRIP': 'DESCRIP_LISTADO'}))
            productos = productos.merge(
                maestro_uso[CLAVES + ['_D', '_F']].rename(columns={'_D': 'DESCRIP_MAESTRO', '_F': 'FAM_MAESTRO'}),
                on=CLAVES, how='left', indicator=True)

            # 3) DESCRIPCION_DISTINTA (el código existe en esa tienda, la descripción cambió)
            en_maestro = productos[productos['_merge'] == 'both']
            cambiadas = en_maestro[en_maestro['DESCRIP_LISTADO'] != en_maestro['DESCRIP_MAESTRO']].copy()
            columnas_cambio = CLAVES + ['DESCRIP_MAESTRO', 'DESCRIP_LISTADO', 'NIVEL', 'SIMILITUD_%', 'PALABRAS_QUITADAS',
                                        'PALABRAS_AGREGADAS', 'FAM_MAESTRO', 'FAM_LISTADO', 'FILAS_EN_LISTADO', 'DECISION']
            if not cambiadas.empty:
                niveles = [_nivel_diferencia(l, m) for l, m in zip(cambiadas['DESCRIP_LISTADO'], cambiadas['DESCRIP_MAESTRO'])]
                cambiadas['SIMILITUD_%'] = [round(s * 100, 1) for s, _ in niveles]
                cambiadas['NIVEL'] = [n for _, n in niveles]
                difs = [_diferencia_palabras(m, l) for l, m in zip(cambiadas['DESCRIP_LISTADO'], cambiadas['DESCRIP_MAESTRO'])]
                cambiadas['PALABRAS_QUITADAS'] = [q for q, _ in difs]
                cambiadas['PALABRAS_AGREGADAS'] = [a for _, a in difs]
                cambiadas['DECISION'] = ''
                cambiadas = cambiadas.sort_values(['NIVEL', 'SIMILITUD_%'], ascending=[False, True])[columnas_cambio]
            else:
                cambiadas = pd.DataFrame(columns=columnas_cambio)

            # 2) CODIGO_NUEVO y 4) PRODUCTOS_NUEVOS (el código no existe en esa tienda)
            fuera = productos[productos['_merge'] == 'left_only'].copy()
            indice_desc = {}
            for e, t, c, d, f in zip(maestro_uso['EMP'], maestro_uso['TIPO'], maestro_uso['CODPROD'],
                                     maestro_uso['_D'], maestro_uso['_F']):
                indice_desc.setdefault(_clave_texto(d), []).append((e, t, c, d, f))

            filas_cod_nuevo, filas_prod_nuevo = [], []
            for _, r in fuera.iterrows():
                candidatos = indice_desc.get(_clave_texto(r['DESCRIP_LISTADO']), []) if r['DESCRIP_LISTADO'] else []
                misma = [x for x in candidatos if x[0] == r['EMP'] and x[1] == r['TIPO']]
                otras = [x for x in candidatos if not (x[0] == r['EMP'] and x[1] == r['TIPO'])]
                base = {'EMP': r['EMP'], 'TIPO': r['TIPO'], 'CODPROD_NUEVO': r['CODPROD'],
                        'DESCRIP_LISTADO': r['DESCRIP_LISTADO'], 'FAM_LISTADO': r['FAM_LISTADO'],
                        'FILAS_EN_LISTADO': r['FILAS_EN_LISTADO']}
                if candidatos:
                    ref = (misma or otras)[0]
                    base.update({
                        'DONDE_EXISTE': 'MISMA TIENDA' if misma else 'OTRA TIENDA',
                        'CODIGOS_MISMA_TIENDA': ', '.join(x[2] for x in misma[:10]),
                        'CODIGOS_OTRAS_TIENDAS': ', '.join(f"{x[0]}:{x[2]}" for x in otras[:10]),
                        'DESCRIP_SUGERIDA': ref[3], 'FAM_SUGERIDA': ref[4], 'DECISION': ''})
                    filas_cod_nuevo.append(base)
                else:
                    base['DECISION'] = ''
                    filas_prod_nuevo.append(base)

            columnas_cod = ['EMP', 'TIPO', 'CODPROD_NUEVO', 'DESCRIP_LISTADO', 'DONDE_EXISTE', 'CODIGOS_MISMA_TIENDA',
                            'CODIGOS_OTRAS_TIENDAS', 'DESCRIP_SUGERIDA', 'FAM_SUGERIDA', 'FAM_LISTADO',
                            'FILAS_EN_LISTADO', 'DECISION']
            codigo_nuevo = pd.DataFrame(filas_cod_nuevo, columns=columnas_cod)
            if not codigo_nuevo.empty:
                codigo_nuevo = codigo_nuevo.sort_values(['DONDE_EXISTE', 'FILAS_EN_LISTADO'], ascending=[True, False])
            columnas_prod = ['EMP', 'TIPO', 'CODPROD_NUEVO', 'DESCRIP_LISTADO', 'FAM_LISTADO', 'FILAS_EN_LISTADO', 'DECISION']
            productos_nuevos = pd.DataFrame(filas_prod_nuevo, columns=columnas_prod)
            if not productos_nuevos.empty:
                productos_nuevos = productos_nuevos.sort_values('FILAS_EN_LISTADO', ascending=False)

            n_dup = dup_conf.groupby(CLAVES).ngroups if not dup_conf.empty else 0
            n_mayor = int(cambiadas['NIVEL'].str.startswith('3').sum()) if not cambiadas.empty else 0
            resumen_7 = pd.DataFrame([
                ['Códigos repetidos en el maestro con DESCRIP/FAM distintas', n_dup,
                 'Elegir en MAESTRO_DUPLICADOS qué fila queda. Mientras tanto se usa EN_USO_ACTUAL = SI.'],
                ['Códigos repetidos idénticos (inofensivos)', claves_identicas,
                 'Sin impacto. Se pueden borrar del maestro para dejarlo limpio.'],
                ['Código nuevo con descripción ya conocida', len(codigo_nuevo),
                 'Probable cambio de código en el sistema. Ver CODIGO_NUEVO: incorporar el código nuevo al maestro.'],
                ['Mismo código y tienda, descripción distinta', len(cambiadas),
                 'Ver DESCRIPCION_DISTINTA. Empezar por NIVEL 3-MAYOR: posible código reutilizado.'],
                ['   ...de esos, nivel MAYOR', n_mayor, 'Revisión prioritaria.'],
                ['Productos nuevos (ni código ni descripción en el maestro)', len(productos_nuevos),
                 'Ver PRODUCTOS_NUEVOS e incorporarlos con su descripción estándar.'],
            ], columns=['INDICADOR', 'CANTIDAD', 'QUE_HACER'])

            _escribir_alertas(ARCHIVO_ALERTAS_7, {
                'RESUMEN': resumen_7,
                'MAESTRO_DUPLICADOS': dup_conf,
                'CODIGO_NUEVO': codigo_nuevo,
                'DESCRIPCION_DISTINTA': cambiadas,
                'PRODUCTOS_NUEVOS': productos_nuevos,
            })

            print(f"{'⚠️' if n_dup else '✅'} Códigos repetidos en el maestro con descripciones distintas: {n_dup}")
            print(f"{'⚠️' if len(codigo_nuevo) else '✅'} Códigos nuevos con descripción ya conocida: {len(codigo_nuevo)}")
            print(f"{'⚠️' if len(cambiadas) else '✅'} Mismo código/tienda con descripción distinta: {len(cambiadas)} "
                  f"(nivel MAYOR: {n_mayor})")
            print(f"ℹ️ Productos nuevos: {len(productos_nuevos)}")
            print(f"📋 Detalle para decidir en '{ARCHIVO_ALERTAS_7}'.")
        except Exception as e:
            print(f"⚠️ No se pudieron generar las alertas del Paso 7 (la unificación NO se afectó): {e}")

        # Claves de unión obligatorias (prelación)
        claves_union = ['EMP', 'TIPO', 'CODPROD']

        # Anti-explosión por duplicados en archivo maestro
        duplicados_mask = df_descr_unicas.duplicated(subset=claves_union, keep=False)
        if duplicados_mask.any():
            print("\n⚠️ ADVERTENCIA: Se encontraron duplicados por EMP+TIPO+CODPROD en DESCRIP_UNICAS.xlsx.")
            print("   Se conservará la PRIMERA aparición para evitar multiplicación de filas.")
            df_descr_unicas = df_descr_unicas.drop_duplicates(subset=claves_union, keep='first')
            print(f"✅ Corrección aplicada. Filas únicas para unión: {len(df_descr_unicas)}")

        # Renombrar columnas origen para merge
        df_descr_unicas = df_descr_unicas.rename(columns={
            'DESCRIP': 'DESCRIP_NUEVA',
            'FAM': 'FAM_NUEVA'
       
        })

        # Merge seguro
        print("\n🔄 Realizando unión segura por EMP+TIPO+CODPROD...")
        df_empresas = pd.merge(
            df_empresas,
            df_descr_unicas[['EMP', 'TIPO', 'CODPROD', 'DESCRIP_NUEVA', 'FAM_NUEVA']],
            on=claves_union,
            how='left'
        )
        print(f"✅ Unión completada. El DataFrame final mantiene {len(df_empresas)} filas.")

        # Columna de control
        hay_descr = df_empresas['DESCRIP_NUEVA'].notna() if 'DESCRIP_NUEVA' in df_empresas.columns else False
        hay_fam = df_empresas['FAM_NUEVA'].notna() if 'FAM_NUEVA' in df_empresas.columns else False
  
        df_empresas['CAMBIO_EJECUTADO'] = np.where(hay_descr | hay_fam, 'SI', 'NO')

        filas_a_actualizar = df_empresas['CAMBIO_EJECUTADO'] == 'SI'

        # Sustitución en columnas destino DESCRIP y FAM
        if 'DESCRIP' not in df_empresas.columns:
            df_empresas['DESCRIP'] = pd.NA
        if 'FAM' not in df_empresas.columns:
            df_empresas['FAM'] = pd.NA
    

        df_empresas.loc[filas_a_actualizar & df_empresas['DESCRIP_NUEVA'].notna(), 'DESCRIP'] = \
            df_empresas.loc[filas_a_actualizar & df_empresas['DESCRIP_NUEVA'].notna(), 'DESCRIP_NUEVA']

        df_empresas.loc[filas_a_actualizar & df_empresas['FAM_NUEVA'].notna(), 'FAM'] = \
            df_empresas.loc[filas_a_actualizar & df_empresas['FAM_NUEVA'].notna(), 'FAM_NUEVA']

    

        # Eliminar auxiliares
        df_empresas.drop(columns=['DESCRIP_NUEVA', 'FAM_NUEVA'], inplace=True)

        # Reordenar CAMBIO_EJECUTADO junto a FAM y TIPO         
        lista_columnas = df_empresas.columns.tolist()
        if 'CAMBIO_EJECUTADO' in lista_columnas and 'FAM' in lista_columnas and 'TIPO' in lista_columnas:
            lista_columnas.remove('CAMBIO_EJECUTADO')
            pos_fam = lista_columnas.index('FAM')
            lista_columnas.insert(pos_fam + 1, 'CAMBIO_EJECUTADO')
            df_empresas = df_empresas[lista_columnas]

        total_si = (df_empresas['CAMBIO_EJECUTADO'] == 'SI').sum()
        total_no = (df_empresas['CAMBIO_EJECUTADO'] == 'NO').sum()
        print(f"✅ Actualización completada. CAMBIO_EJECUTADO -> SI: {total_si}, NO: {total_no}")

    except FileNotFoundError:
        print("❌ Error: No se encontró el archivo 'DESCRIP_UNICAS.xlsx'.")
        raise SystemExit(1)
    except Exception as e:
        print(f"❌ Ocurrió un error inesperado durante el Paso 7: {e}")
        raise SystemExit(1)

    # --- Mantener FACTAFECT vacío (no 'nan' texto) ---
    if 'FACTAFECT' in df_empresas.columns:
        df_empresas['FACTAFECT'] = df_empresas['FACTAFECT'].replace(
            ['nan', 'NaN', 'None', '<NA>', ''],
            pd.NA
        )

    # --- PASO 7.1: Estandarización de la columna IGTF (NUEVO) ---
    # Los listados 2024/2025 no traen IGTF; los de 2026 la traen después de RETENCION.
    # Para que Power BI y todos los análisis reciban siempre la misma estructura,
    # si falta se crea con valor 0 en la misma posición que en 2026.
    print("\n--- PASO 7.1: Verificando columna 'IGTF' ---")
    if 'IGTF' in df_empresas.columns:
        print("✅ La columna 'IGTF' ya existe (formato 2026). No se modifica.")
    else:
        if 'RETENCION' in df_empresas.columns:
            pos_igtf = df_empresas.columns.get_loc('RETENCION') + 1
            df_empresas.insert(pos_igtf, 'IGTF', 0.0)
            print("✅ 'IGTF' no existía (formato 2024/2025): creada con valor 0 después de 'RETENCION'.")
        else:
            df_empresas['IGTF'] = 0.0
            print("⚠️ 'IGTF' creada con valor 0, pero no se encontró 'RETENCION': se agregó al final.")

    # --- GUARDADO ---
    print("\n--- GUARDADO DE PROGRESO: Creando archivo Excel para el Paso 7 ---")
    nombre_archivo_salida = 'resultado_paso_7.xlsx'
    try:
        print(f"🔄 Guardando en '{nombre_archivo_salida}'...")
        df_empresas.to_excel(nombre_archivo_salida, index=False, sheet_name='Paso_7_Descrip_Fam')
        print(f"✅ ¡Éxito! El archivo '{nombre_archivo_salida}' ha sido creado.")

    except Exception as e:
        print(f"❌ Ocurrió un error al guardar el archivo: {e}")

    print("\n--- FIN DEL SCRIPT PARA PASO 7 ---")

def etapa_8_y_9():
    import pandas as pd
    import numpy as np

    print("--- INICIO: Ejecutando Pasos 8 y 9 (cruce por FECHA-DÍA) ---")

    # --- CARGA DEL PROGRESO ANTERIOR ---
    print("\n--- CARGANDO PROGRESO: Leyendo 'resultado_paso_7.xlsx' ---")
    archivo_anterior = 'resultado_paso_7.xlsx'
    try:
        columnas_como_texto = {
            'DOCUMENTO': str,
            'CODPROD': str,
            'CODVEND': str,
            'RIF': str,
            'FACTAFECT': str
        }
        df_empresas = pd.read_excel(archivo_anterior, dtype=columnas_como_texto)

        if 'FECHA' not in df_empresas.columns:
            print("❌ Error: No existe la columna 'FECHA' en resultado_paso_7.xlsx.")
            raise SystemExit(1)

        # Parseo robusto de FECHA (admite varios formatos)
        fecha_tmp = pd.to_datetime(
            df_empresas['FECHA'],
            format='%Y-%m-%d %H:%M:%S.%f',
            errors='coerce'
        )
        mask_na = fecha_tmp.isna()
        if mask_na.any():
            fecha_tmp.loc[mask_na] = pd.to_datetime(
                df_empresas.loc[mask_na, 'FECHA'],
                errors='coerce',
                dayfirst=True
            )

        df_empresas['FECHA'] = fecha_tmp
        df_empresas['FECHA_DIA'] = df_empresas['FECHA'].dt.normalize()

        print(f"✅ Archivo '{archivo_anterior}' cargado. Contiene {len(df_empresas)} filas.")

    except FileNotFoundError:
        print(f"❌ Error: No se encontró el archivo '{archivo_anterior}'.")
        raise SystemExit(1)

    # --- PASOS 8 y 9: Incorporar Tasas desde TASAS.xlsx ---
    print("\n--- PASOS 8 & 9: Añadiendo Tasa Paralela y Tasa BCV desde TASAS.xlsx ---")

    try:
        archivo_tasas = 'TASAS.xlsx'
        print(f"🔄 Cargando archivo '{archivo_tasas}'...")
        xls = pd.ExcelFile(archivo_tasas)
        print(f"   - Hojas encontradas: {xls.sheet_names}")

        if 'PAR' not in xls.sheet_names or 'BCV' not in xls.sheet_names:
            raise Exception("El archivo TASAS.xlsx debe tener las hojas 'PAR' y 'BCV'.")

        # --- Hoja PAR ---
        df_par = pd.read_excel(xls, sheet_name='PAR')
        col_tasa_par = 'TASA PARALELA'
        col_fecha_par = 'FECHA PARALELA'

        for c in [col_tasa_par, col_fecha_par]:
            if c not in df_par.columns:
                raise KeyError(f"Falta la columna '{c}' en hoja PAR.")

        # Parseo de fecha PAR con formato esperado + fallback
        fecha_par = pd.to_datetime(df_par[col_fecha_par], format='%Y-%m-%d %H:%M:%S.%f', errors='coerce')
        mask_par_na = fecha_par.isna()
        if mask_par_na.any():
            fecha_par.loc[mask_par_na] = pd.to_datetime(df_par.loc[mask_par_na, col_fecha_par], errors='coerce', dayfirst=True)

        df_par[col_fecha_par] = fecha_par
        df_par[col_tasa_par] = pd.to_numeric(df_par[col_tasa_par], errors='coerce')
        df_par['FECHA_DIA'] = df_par[col_fecha_par].dt.normalize()

        mapa_par = (
            df_par
            .dropna(subset=['FECHA_DIA', col_tasa_par])
            .drop_duplicates(subset=['FECHA_DIA'], keep='last')
            [['FECHA_DIA', col_tasa_par]]
            .rename(columns={col_tasa_par: 'TasaEspAprox'})
        )

        # --- Hoja BCV ---
        df_bcv = pd.read_excel(xls, sheet_name='BCV')
        col_tasa_bcv = 'TASA BCV'
        col_fecha_bcv = 'FECHA BCV'

        for c in [col_tasa_bcv, col_fecha_bcv]:
            if c not in df_bcv.columns:
                raise KeyError(f"Falta la columna '{c}' en hoja BCV.")

        # Parseo de fecha BCV con formato esperado + fallback
        fecha_bcv = pd.to_datetime(df_bcv[col_fecha_bcv], format='%Y-%m-%d %H:%M:%S.%f', errors='coerce')
        mask_bcv_na = fecha_bcv.isna()
        if mask_bcv_na.any():
            fecha_bcv.loc[mask_bcv_na] = pd.to_datetime(df_bcv.loc[mask_bcv_na, col_fecha_bcv], errors='coerce', dayfirst=True)

        df_bcv[col_fecha_bcv] = fecha_bcv
        df_bcv[col_tasa_bcv] = pd.to_numeric(df_bcv[col_tasa_bcv], errors='coerce')
        df_bcv['FECHA_DIA'] = df_bcv[col_fecha_bcv].dt.normalize()

        mapa_bcv = (
            df_bcv
            .dropna(subset=['FECHA_DIA', col_tasa_bcv])
            .drop_duplicates(subset=['FECHA_DIA'], keep='last')
            [['FECHA_DIA', col_tasa_bcv]]
            .rename(columns={col_tasa_bcv: 'TasaBCV'})
        )

        # --- Merge por FECHA_DIA ---
        df_empresas = df_empresas.merge(mapa_par, on='FECHA_DIA', how='left')
        df_empresas = df_empresas.merge(mapa_bcv, on='FECHA_DIA', how='left')

        print("✅ Columnas 'TasaEspAprox' y 'TasaBCV' añadidas por coincidencia de fecha (día).")

    except Exception as e:
        print(f"\n⚠️ Advertencia: No se pudieron añadir las tasas de cambio. Error: {e}")
        print("   Se crearán las columnas 'TasaEspAprox' y 'TasaBCV' vacías para continuar.")
        if 'TasaEspAprox' not in df_empresas.columns:
            df_empresas['TasaEspAprox'] = np.nan
        if 'TasaBCV' not in df_empresas.columns:
            df_empresas['TasaBCV'] = np.nan

    # --- Verificación ---
    print("\n--- Verificación de las nuevas columnas de tasas: ---")
    col_tasa_original = 'TASAS' if 'TASAS' in df_empresas.columns else ('TASA' if 'TASA' in df_empresas.columns else None)
    columnas_a_ver = ['FECHA', 'TasaEspAprox', 'TasaBCV']
    if col_tasa_original:
        columnas_a_ver.insert(1, col_tasa_original)

    print(df_empresas[columnas_a_ver].head(10))

    print("\n--- Resumen de valores nulos en tasas ---")
    print(f"TasaEspAprox NaN: {df_empresas['TasaEspAprox'].isna().sum()}")
    print(f"TasaBCV NaN: {df_empresas['TasaBCV'].isna().sum()}")

    # Fechas sin match (auditoría rápida)
    falt_par = df_empresas[df_empresas['TasaEspAprox'].isna()]['FECHA_DIA'].dropna().drop_duplicates()
    falt_bcv = df_empresas[df_empresas['TasaBCV'].isna()]['FECHA_DIA'].dropna().drop_duplicates()

    if len(falt_par) > 0 or len(falt_bcv) > 0:
        print("\n⚠️ Fechas sin tasa encontrada (muestra hasta 10):")
        if len(falt_par) > 0:
            print("  - PAR faltantes:", list(falt_par.head(10).dt.strftime('%d/%m/%Y')))
        if len(falt_bcv) > 0:
            print("  - BCV faltantes:", list(falt_bcv.head(10).dt.strftime('%d/%m/%Y')))

    # --- BLOQUE DE GUARDADO ---
    print("\n--- GUARDADO DE PROGRESO: Creando archivo Excel para los Pasos 8 y 9 ---")
    nombre_archivo_salida = 'resultado_pasos_8_y_9.xlsx'
    try:
        df_para_guardar = df_empresas.copy()

        # Mantener FECHA con hora si existe
        if 'FECHA' in df_para_guardar.columns and pd.api.types.is_datetime64_any_dtype(df_para_guardar['FECHA']):
            df_para_guardar['FECHA'] = df_para_guardar['FECHA'].dt.strftime('%d/%m/%Y %H:%M:%S')

        # FECHA_DIA como apoyo visual (opcional). Si no la quieres en salida, la quitamos.
        if 'FECHA_DIA' in df_para_guardar.columns and pd.api.types.is_datetime64_any_dtype(df_para_guardar['FECHA_DIA']):
            df_para_guardar['FECHA_DIA'] = df_para_guardar['FECHA_DIA'].dt.strftime('%d/%m/%Y')

        print(f"🔄 Guardando en '{nombre_archivo_salida}'...")
        df_para_guardar.to_excel(nombre_archivo_salida, index=False, sheet_name='Pasos_8_y_9_Tasas')
        print(f"✅ ¡Éxito! El archivo '{nombre_archivo_salida}' ha sido creado.")

    except Exception as e:
        print(f"❌ Ocurrió un error al guardar el archivo: {e}")

    print("\n--- FIN DEL SCRIPT PARA PASOS 8 Y 9 ---")

def etapa_10_a_13():
    import pandas as pd
    import numpy as np

    print("--- INICIO: Ejecutando la Consolidación Final (Versión Robusta) ---")

    # --- CARGA DEL PROGRESO ANTERIOR ---
    print("\n--- CARGANDO PROGRESO: Leyendo 'resultado_pasos_8_y_9.xlsx' ---")
    archivo_anterior = 'resultado_pasos_8_y_9.xlsx'
    try:
        columnas_como_texto = {
            'DOCUMENTO': str,
            'CODPROD': str,
            'CODVEND': str,
            'RIF': str,
            'CU': str,
            'FACTAFECT': str
        }
        df_empresas = pd.read_excel(archivo_anterior, dtype=columnas_como_texto)

        print(f"✅ Archivo '{archivo_anterior}' cargado. Contiene {len(df_empresas)} filas.")
    except FileNotFoundError:
        print(f"❌ Error: No se encontró el archivo '{archivo_anterior}'.")
        raise SystemExit(1)

    # --- CONSOLIDACIÓN FINAL (LÓGICA MEJORADA) ---
    print("\n--- CONSOLIDACIÓN FINAL: Aplicando criterio a Pagos y Tasas ---")
    try:
        # 1) Columnas a consolidar por MAX (como ya lo venías haciendo)
        columnas_pago = [
            'FACTAFECT', 'CAJAFECTADA', 'SALDOPENDIENT', 'DOLAREFECTCONT', 'DOLAEXTCONT',
            'BSEFECTCONT', 'OTROSBSCONT', 'ANTICIPOCON', 'DOLAREFECTCRED',
            'DOLAREXTCRED', 'BSEFECTCRED', 'OTROSBSCRED', 'ANTICIPOCXC',
            'CONTADO', 'CREDITO', 'IVA', 'RETENCION', 'IGTF', 'DESCUENTO'
        ]

        columnas_a_consolidar = [col for col in columnas_pago if col in df_empresas.columns]
        print(f"   - Columnas que serán consolidadas (MAX): {columnas_a_consolidar}")

        # Convertir a numérico
        for col in columnas_a_consolidar:
            df_empresas[col] = pd.to_numeric(df_empresas[col], errors='coerce').fillna(0)

        # 2) TOTAL para sumar por CU_BASE
        if 'TOTAL' in df_empresas.columns:
            df_empresas['TOTAL'] = pd.to_numeric(df_empresas['TOTAL'], errors='coerce').fillna(0)
        else:
            print("⚠️ Advertencia: No existe la columna 'TOTAL'. Se creará en 0.")
            df_empresas['TOTAL'] = 0.0

        # 3) Crear CU_BASE
        print("\n🔄 Creando clave de agrupación 'CU_BASE'...")
        df_empresas['CU_BASE'] = df_empresas['CU'].astype(str).str.replace('-A$', '', regex=True)

        # 4) Resúmenes por CU_BASE
        print("🔄 Creando tabla resumen...")
        resumen_max = df_empresas.groupby('CU_BASE')[columnas_a_consolidar].agg('max')
        resumen_total_fact = (
            df_empresas.groupby('CU_BASE', as_index=True)['TOTAL']
            .sum(min_count=1)
            .to_frame(name='TOTAL FACT')
        )
        print("✅ Tabla resumen creada.")

        # 5) Limpiar columnas consolidadas en tabla principal
        print("🔄 Limpiando columnas en tabla principal...")
        df_empresas[columnas_a_consolidar] = 0.0

        # Crear/limpiar TOTAL FACT (solo se llenará en filas -A)
        df_empresas['TOTAL FACT'] = 0.0
        print("✅ Limpieza completada.")

        # 6) Escribir valores consolidados en filas -A
        print("🔄 Escribiendo valores consolidados en filas '-A'...")
        es_fila_principal = df_empresas['CU'].astype(str).str.endswith('-A', na=False)

        # MAX columns
        df_max_A = pd.merge(
            df_empresas.loc[es_fila_principal, ['CU_BASE']],
            resumen_max,
            on='CU_BASE',
            how='left'
        )
        df_max_A[columnas_a_consolidar] = df_max_A[columnas_a_consolidar].fillna(0)
        df_empresas.loc[es_fila_principal, columnas_a_consolidar] = df_max_A[columnas_a_consolidar].values

        # TOTAL FACT (SUM de TOTAL por CU_BASE)
        df_total_A = pd.merge(
            df_empresas.loc[es_fila_principal, ['CU_BASE']],
            resumen_total_fact,
            on='CU_BASE',
            how='left'
        )
        df_total_A['TOTAL FACT'] = pd.to_numeric(df_total_A['TOTAL FACT'], errors='coerce').fillna(0)
        df_empresas.loc[es_fila_principal, 'TOTAL FACT'] = df_total_A['TOTAL FACT'].values

        # 7) MONEDA de pago por factura (NUEVO)
        #    Criterio (valores > 0 en las columnas de pago consolidadas de la factura):
        #      - Solo columnas BS              -> 'BS'
        #      - Solo columnas DOLAR/ANTICIPO  -> 'USD'
        #      - Ambos grupos                  -> 'MIXTO'
        #      - Ninguna columna > 0           -> 'SIN PAGO' (ej.: crédito pendiente, DEV)
        #    Se calcula sobre resumen_max (los mismos valores que recibe la fila -A) y se
        #    propaga a TODAS las líneas de la factura: es un atributo, no un monto, así que
        #    no genera doble conteo y permite filtrar por moneda a nivel de producto.
        print("\n🔄 Calculando columna 'MONEDA' (BS / USD / MIXTO)...")
        COLS_MONEDA_BS = ['BSEFECTCONT', 'OTROSBSCONT', 'BSEFECTCRED', 'OTROSBSCRED']
        COLS_MONEDA_USD = ['DOLAREFECTCONT', 'DOLAEXTCONT', 'DOLAREFECTCRED', 'DOLAREXTCRED' ]
        ETIQUETA_SIN_PAGO = 'SIN PAGO'
        COLS_MONEDA_ANTICIPO = ['ANTICIPOCON', 'ANTICIPOCXC']

        cols_bs = [c for c in COLS_MONEDA_BS if c in resumen_max.columns]
        cols_usd = [c for c in COLS_MONEDA_USD if c in resumen_max.columns]
        cols_anticipo = [c for c in COLS_MONEDA_ANTICIPO if c in resumen_max.columns]
        faltan_moneda = [c for c in COLS_MONEDA_BS + COLS_MONEDA_USD + COLS_MONEDA_ANTICIPO if c not in cols_bs + cols_usd + cols_anticipo]
        if faltan_moneda:
            print(f"   ⚠️ Columnas de pago no encontradas (se ignoran para MONEDA): {faltan_moneda}")

        sin_cols = pd.Series(False, index=resumen_max.index)
        hay_bs = (resumen_max[cols_bs] > 0).any(axis=1) if cols_bs else sin_cols
        hay_usd = (resumen_max[cols_usd] > 0).any(axis=1) if cols_usd else sin_cols
        hay_anticipo = (resumen_max[cols_anticipo] > 0).any(axis=1) if cols_anticipo else sin_cols

        moneda_por_factura = pd.Series(
            np.select(
                [hay_bs & hay_usd, hay_bs & hay_anticipo, hay_bs, hay_usd & hay_anticipo, hay_usd, hay_anticipo],
                ['BS+USD', 'BS+ANTICIPO', 'BS', 'USD+ANTICIPO', 'USD', 'ANTICIPO'],
                default=ETIQUETA_SIN_PAGO
            ),
            index=resumen_max.index
        )
        df_empresas['MONEDA'] = df_empresas['CU_BASE'].map(moneda_por_factura).fillna(ETIQUETA_SIN_PAGO)

        # Ubicar MONEDA justo después de la última columna de pago
        if 'ANTICIPOCXC' in df_empresas.columns:
            cols_orden = df_empresas.columns.tolist()
            cols_orden.remove('MONEDA')
            cols_orden.insert(cols_orden.index('ANTICIPOCXC') + 1, 'MONEDA')
            df_empresas = df_empresas[cols_orden]

        print("   - Facturas por MONEDA:")
        for etiqueta, cantidad in moneda_por_factura.value_counts().items():
            print(f"       {etiqueta}: {cantidad}")
        print("✅ Columna 'MONEDA' creada.")

        # Eliminar temporal
        df_empresas.drop(columns=['CU_BASE'], inplace=True)

        print("✅ ¡Consolidación completada! 'TOTAL FACT' calculado y colocado en filas '-A'.")

    except Exception as e:
        print(f"❌ Ocurrió un error inesperado durante la consolidación: {e}")
        raise SystemExit(1)

    # --- BLOQUE DE GUARDADO FINAL ---
    print("\n--- GUARDADO FINAL: Creando el archivo consolidado definitivo ---")
    nombre_archivo_salida = 'Analisis_Consolidado_Final.xlsx'
    try:
        df_para_guardar = df_empresas.copy()

        if 'FECHA' in df_para_guardar.columns and pd.api.types.is_datetime64_any_dtype(df_para_guardar['FECHA']):
            df_para_guardar['FECHA'] = df_para_guardar['FECHA'].dt.strftime('%d/%m/%Y')

        print(f"🔄 Guardando en '{nombre_archivo_salida}'...")
        df_para_guardar.to_excel(nombre_archivo_salida, index=False, sheet_name='Analisis_Final_Robusto')

        print("\n\n" + "=" * 60)
        print("🎉🎉🎉 ¡¡TRABAJO COMPLETADO, Aryana-ia!! 🎉🎉🎉")
        print(f"El archivo '{nombre_archivo_salida}' ha sido creado con éxito.")
        print("Contiene todos los datos limpios, procesados y consolidados.")
        print("=" * 60 + "\n")

    except Exception as e:
        print(f"❌ Ocurrió un error al guardar el archivo final: {e}")

    print("--- FIN DEL SCRIPT ---")

def etapa_tipo_venta_cashea():
    import pandas as pd
    import numpy as np

    print("--- INICIO: Paso TIPO DE VENTA (SOCIOS / NETAS / CASHEA) ---")

    archivo_entrada = 'Analisis_Consolidado_Final.xlsx'
    archivo_salida = 'Analisis_Consolidado_Final_con_tipo_venta.xlsx'

    try:
        df = pd.read_excel(archivo_entrada, dtype={
            'NOMVEND': str, 'NOMCLIE': str, 'DOCUMENTO': str,
            'CODPROD': str, 'CODVEND': str, 'RIF': str,
            'CU': str, 'FACTAFECT': str
        })
        print(f"✅ Archivo '{archivo_entrada}' cargado. Filas: {len(df)}")
    except FileNotFoundError:
        print(f"❌ No se encontró el archivo '{archivo_entrada}'.")
        raise SystemExit(1)

    # Limpieza de espacios
    for col in ['NOMVEND', 'NOMCLIE']:
        if col not in df.columns:
            print(f"❌ Falta columna requerida: {col}")
            raise SystemExit(1)
        df[col] = df[col].where(
            df[col].isna(),
            df[col].astype(str).str.strip().str.replace(r'\s+', ' ', regex=True)
        )

    # ── Reglas SOCIOS ──
    vendedores_socios = {
        'CARLOS ANDRES ACEVEDO TOBO',
        'JUAN ALBERTO REINA OLAYA'
    }

    # ── Reglas NETAS (exclusiones) ──
    clientes_excluir_netas = {
        '.ACEROS DE VALENCIA, C.A.',
        '.CARLOS ANDRES ACEVEDO TOBO',
        '.EL PUNTO DEL HIERRO C.A',
        '.FERREACEVAL, C.A.',
        '.FERRETERIA PUNTO DEL HIERRO, C.A',
        '.HIERRO EL ROBLE CCS, C.A.',
        '.HIERRO METALES EL ROBLE, C.A.',
        '.HIERROS PORTUGUESA, C.A.',
        '.JUAN ALBERTO REINA OLAYA',
        '.CONSTRUYE ALIANZA, C.A'
    }

    vendedores_excluir_netas = {
        'ACEVAL',
        'CARLOS ANDRES ACEVEDO TOBO',
        'FACTURAS AL PERSONAL',
        'JUAN ALBERTO REINA OLAYA',
        'OD-DONACION'
    }

    # ── Columna nueva ──
    df['TIPO DE VENTA'] = 'FULL'

    # 1️⃣ SOCIOS
    mask_socios = df['NOMVEND'].isin(vendedores_socios)
    df.loc[mask_socios, 'TIPO DE VENTA'] = 'SOCIOS'

    # 2️⃣ NETAS (sin pisar SOCIOS)
    mask_netas = (
        ~df['NOMCLIE'].isin(clientes_excluir_netas)
        & ~df['NOMVEND'].isin(vendedores_excluir_netas)
    )
    df.loc[~mask_socios & mask_netas, 'TIPO DE VENTA'] = 'NETAS'

    # 3️⃣ CASHEA (prioridad máxima: pisa todo lo anterior)
    if 'CASHEA' not in df.columns:
        print("⚠️ Columna 'CASHEA' no encontrada. Se omite esta regla.")
    else:
        df['CASHEA'] = df['CASHEA'].astype(str).str.strip().str.upper()
        mask_cashea = df['CASHEA'] == 'SI'
        df.loc[mask_cashea, 'TIPO DE VENTA'] = 'CASHEA'
        print(f"📌 Filas marcadas como CASHEA: {mask_cashea.sum()}")

    print("\n--- Resumen ---")
    print(df['TIPO DE VENTA'].value_counts(dropna=False))

    # Guardar
    df.to_excel(archivo_salida, index=False, sheet_name='Analisis_Final')
    print(f"\n✅ Archivo guardado: '{archivo_salida}'")
    print("--- FIN ---")


    '''with pd.ExcelWriter(
        archivo_salida,
        engine='xlsxwriter',
        engine_kwargs={'options': {'use_zip64': True, 'constant_memory': True}}
    ) as writer:
        df.to_excel(writer, index=False, sheet_name='Analisis_Final')

    print(f"\n✅ Archivo guardado: '{archivo_salida}'")
    print("--- FIN ---")'''

def etapa_transformacion_final():
    import pandas as pd
    import sys
    from pathlib import Path

    # ── CONFIGURACIÓN ──
    ARCHIVO_ENTRADA = "Analisis_Consolidado_Final_con_tipo_venta.xlsx"
    ARCHIVO_SALIDA  = "Analisis_Final_DEF.xlsx"

    # Columnas que deben leerse como texto
    COLUMNAS_TEXTO = {
        "NOMVEND": str,
        "NOMCLIE": str,
        "DOCUMENTO": str,
        "CODPROD": str,
        "CODVEND": str,
        "RIF": str,
        "CU": str,
        "FACTAFECT": str,
    }

    # 1️⃣ Lectura del archivo


    ruta = Path(ARCHIVO_ENTRADA)

    if not ruta.exists():
        print(f"❌ No se encontró el archivo: {ARCHIVO_ENTRADA}")
        print("   Asegurate de que el archivo esté en la misma carpeta que este notebook.")
        sys.exit(1)

    print(f"📂 Leyendo: {ARCHIVO_ENTRADA} ...")
    df = pd.read_excel(ruta, engine="openpyxl", dtype=COLUMNAS_TEXTO)
    print(f"   ✔ {df.shape[0]:,} filas × {df.shape[1]} columnas cargadas.")
    print(f"\nColumnas forzadas como texto: {list(COLUMNAS_TEXTO.keys())}")
    print(f"\nColumnas originales:\n{df.columns.tolist()}")


    #2️⃣ Crear columna `COSTO X CANT`
    #Se calcula como **COSTO × CANT** y se inserta justo después de la columna `COSTO`.

    # Crear la columna
    df["COSTO X CANT"] = df["COSTO"] * df["CANT"]

    # Insertar justo después de COSTO
    idx_costo = df.columns.get_loc("COSTO")
    cols = df.columns.tolist()
    cols.remove("COSTO X CANT")
    cols.insert(idx_costo + 1, "COSTO X CANT")
    df = df[cols]

    print("✅ Columna 'COSTO X CANT' creada e insertada después de 'COSTO'.")
    print(f"\nMuestra:")
    print(df[["CANT", "COSTO", "COSTO X CANT"]].head(5).to_string(index=False))


    # 3️⃣ Negar columnas cuando `TIPDOC == "DEV"`
    #Cuando la columna `TIPDOC` sea **DEV**, las siguientes columnas deben ser **negativas**:
    #`CANT`, `PVPDOL`, `COSTO`, `COSTO X CANT`, `TOTAL`, `TOTAL FACT`, `PESO`, `TOTALPESO`, `PRECIOXKILO`, `TasaEspAprox`, `TasaBCV`

    # Columnas que deben ser negativas en filas DEV
    COLUMNAS_A_NEGAR = [
        "CANT",
        "PVPDOL",
        "COSTO",
        "COSTO X CANT",
        "TOTAL",
        "TOTAL FACT",
        "PESO",
        "TOTALPESO",
        "PRECIOXKILO",
        "TasaEspAprox",
        "TasaBCV",
    ]

    # Máscara para filas DEV (tolerante a espacios y mayúsculas/minúsculas)
    mask_dev = df["TIPDOC"].astype(str).str.strip().str.upper() == "DEV"
    n_dev = mask_dev.sum()

    for col in COLUMNAS_A_NEGAR:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce")     # asegurar numérico
            df.loc[mask_dev, col] = -df.loc[mask_dev, col].abs()   # forzar negativo
        else:
            print(f"   ⚠️  Columna '{col}' no encontrada, se omite.")

    print(f"✅ {n_dev:,} filas DEV → columnas convertidas a negativo.")


    # 4️⃣ Reordenar y seleccionar columnas
    # Se conservan únicamente las columnas indicadas, en el orden final especificado.

    ORDEN_FINAL = [
        "TIPDOC",
        "EMP",
        "FISCAL/GUIA",
        "CODCLIE",
        "NOMCLIE",
        "RIF",
        "DOCUMENTO",
        "FECHA",
        "TIPO",
        "UND",
        "CODPROD",
        "DESCRIP",
        "FAM",
        "TASA",
        "CANT",
        "PVPDOL",
        "COSTO",
        "COSTO X CANT",
        "TIPOPVP",
        "DESCUENTO",
        "TOTAL",
        "TOTAL FACT",
        "CONTADO",
        "CREDITO",
        "IVA",
        "RETENCION",
        "IGTF",
        "PESO",
        "TOTALPESO",
        "PRECIOXKILO",
        "CAJA",
        "CODVEND",
        "NOMVEND",
        "FACTAFECT",
        "CAJAFECTADA",
        "SALDOPENDIENT",
        "DOLAREFECTCONT",
        "DOLAEXTCONT",
        "BSEFECTCONT",
        "OTROSBSCONT",
        "ANTICIPOCON",
        "DOLAREFECTCRED",
        "DOLAREXTCRED",
        "BSEFECTCRED",
        "OTROSBSCRED",
        "ANTICIPOCXC",
        "MONEDA",
        "MARCA",
        "TONINICIAL",
        "TONFINAL",
        "CU",
        "TasaEspAprox",
        "TasaBCV",
        "TIPO DE VENTA",
    ]

    # Verificar columnas faltantes
    faltantes = [c for c in ORDEN_FINAL if c not in df.columns]
    if faltantes:
        print(f"⚠️  Columnas no encontradas en el archivo (se omitirán): {faltantes}")

    # Seleccionar y reordenar solo las que existen
    columnas_validas = [c for c in ORDEN_FINAL if c in df.columns]
    df = df[columnas_validas]

    # Columnas descartadas del original
    descartadas = sorted(set(cols) - set(ORDEN_FINAL))
    print(f"✅ Columnas reordenadas: {len(columnas_validas)} columnas seleccionadas.")
    if descartadas:
        print(f"   Columnas descartadas del original: {descartadas}")
    
    
    
    # Guardar resultado

    df.to_excel(ARCHIVO_SALIDA, index=False, sheet_name="Analisis_Final", engine="openpyxl")

    print(f"💾 Archivo guardado: {ARCHIVO_SALIDA}")
    print(f"   → {df.shape[0]:,} filas × {df.shape[1]} columnas")



    #Verificacion

    print(f"── COLUMNAS FINALES ({len(df.columns)}) ──")
    for i, col in enumerate(df.columns, 1):
        print(f"   {i:>2}. {col}")

    if n_dev > 0:
        muestra_cols = ["TIPDOC"] + [c for c in COLUMNAS_A_NEGAR if c in df.columns]
        print(f"\n── MUESTRA DE FILAS DEV (deben ser negativas) ──")
        print(df.loc[mask_dev, muestra_cols].head(5).to_string(index=False))

    print("\n🎉 ¡Proceso completado exitosamente!")

    

