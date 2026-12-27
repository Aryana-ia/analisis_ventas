# 🏗️ Pipeline de Análisis de Ventas — Streamlit

App que ejecuta el pipeline del notebook `PROanalisispower` por etapas,
con la lógica original **sin modificar** (incluido el guardado/relectura
de Excel entre pasos, del que depende el comportamiento validado).

## Estructura

| Archivo | Qué es |
|---|---|
| `app.py` | Interfaz Streamlit: uploads, ejecución por etapa, auditorías, descargas |
| `etapas.py` | Las 8 celdas del notebook, verbatim, cada una envuelta en una función |
| `maestros.py` | Aplica las decisiones de la pestaña ⚠️ sobre `CLIENTES_UNICOS` y `DESCRIP_UNICAS` |
| `requirements.txt` | Dependencias |
| `runtime.txt` | Fija Python 3.12 en Streamlit Community Cloud |

## Cambios de plomería (NO de lógica) respecto al notebook

1. Cada celda es ahora una función en `etapas.py` (cuerpo idéntico).
2. El nombre `'Listado Julio 2026 (12).xlsx'` pasó a ser parámetro
   (`etapa_1_a_4(archivo_principal)`) para poder subir cualquier listado mensual.
3. `exit()` → `raise SystemExit(1)` (mismo efecto; la app lo captura y muestra el log).
4. Los `print()` originales se capturan y se muestran como log de cada etapa.
5. El paso **TIPO DE VENTA** simple quedó fuera; solo se ejecuta
   **TIPO DE VENTA CON CASHEA**, según lo indicado.

## Uso local

```bash
pip install -r requirements.txt
streamlit run app.py
```

## Deploy en Streamlit Community Cloud

1. Subir esta carpeta a un repo de GitHub.
2. New app → seleccionar repo → `app.py`.
3. `runtime.txt` ya fija Python 3.12 (evita el problema de incompatibilidad
   con 3.14 que apareció en el deploy anterior).

## Flujo de trabajo

1. Subir los 4 archivos en la barra lateral: listado principal,
   `CLIENTES_UNICOS.xlsx`, `DESCRIP_UNICAS.xlsx`, `TASAS.xlsx`.
2. **🚀 Ejecutar pipeline completo**, o etapa por etapa.
3. Auditar en las pestañas 🔍 (Paso 5: clientes / Paso 7: descripciones):
   métricas de cobertura, filtro de no-unificados, búsqueda, y descarga
   de la vista filtrada como Excel para incorporar al maestro.
4. Revisar la pestaña **⚠️ Alertas y decisiones**: elegir qué nombre o descripción queda,
   qué códigos y clientes nuevos se incorporan, y **Aplicar**. La decisión se guarda en el
   maestro y el pipeline se re-ejecuta solo.
5. **Descargar el maestro actualizado** y usarlo como maestro de ahí en adelante.
   La sesión no guarda nada: si no lo descargás, la decisión se pierde.
6. Descargar cualquier intermedio o el `Analisis_Final_DEF.xlsx` en 📦 Resultados.

## Historial de versiones

### v4 — Alertas de los maestros y decisiones
Las alertas **no cambian resultados**. Mientras no decidas, se sigue usando la primera aparición
del maestro, igual que antes; los resultados de los Pasos 5, 6 y 7 son idénticos a la v3.1.

**Paso 5.1 → `ALERTAS_PASO_5.xlsx`**

| Hoja | Qué muestra |
|---|---|
| `RESUMEN` | Conteos y qué hacer con cada uno |
| `RIF_CONFLICTOS` | Mismo RIF con nombres distintos en el maestro: cuál está en uso, qué palabras cambian, si aparece este mes y cómo figura en el listado |
| `CLIENTES_NUEVOS` | RIF del listado que no están en el maestro, con nombre sugerido (el más frecuente) y variantes |

**Paso 7.0 → `ALERTAS_PASO_7.xlsx`**

| Hoja | Qué muestra |
|---|---|
| `MAESTRO_DUPLICADOS` | Mismo EMP+TIPO+CODPROD repetido en el maestro con DESCRIP/FAM distintas |
| `CODIGO_NUEVO` | Código que no está en el maestro, pero cuya descripción sí existe con otro código (probable cambio de código en el sistema). Muestra los códigos existentes y la descripción estándar sugerida |
| `DESCRIPCION_DISTINTA` | Mismo código y tienda, pero la descripción del listado no coincide con la del maestro. Incluye la diferencia, la similitud y un nivel |
| `PRODUCTOS_NUEVOS` | Ni el código ni la descripción existen en el maestro |

Niveles de `DESCRIPCION_DISTINTA`:
- **3-MAYOR:** cambian números o medidas (W-2 × 0,90 MM contra W-3 × 0,70 MM), o el texto es muy distinto. Posible código reutilizado; revisar primero.
- **2-MODERADO:** abreviatura o detalle, con los mismos números.
- **1-MENOR:** solo mayúsculas, espacios o puntuación. Es normal cuando el maestro tiene descripciones estandarizadas, así que va a aparecer todos los meses.

Los números se comparan por su valor: "20,00" = "20" y "42,5" = "42.5".

**No es alerta:** "misma descripción con varios códigos" *dentro* del maestro. Hay más de
18.000 casos y son intencionales: así el maestro unifica códigos viejos en una descripción estándar.

**Pestaña ⚠️ Alertas y decisiones (app):** decidir, aplicar al maestro y re-ejecutar.
- Valida que el maestro no haya cambiado desde que se generaron las alertas. Si cambió, no aplica nada y avisa.
- Guarda una copia `_ORIGINAL` del maestro antes del primer cambio.
- Deja un registro descargable de cada decisión aplicada.

**Otros cambios**
- MONEDA con las etiquetas definidas por Ariana: BS, USD, ANTICIPO y sus combinaciones.
- `use_container_width` reemplazado por `width="stretch"`, porque Streamlit lo está eliminando. `requirements.txt` ahora pide `streamlit>=1.50`.
- La barra lateral ya no vuelve a guardar el archivo subido en cada interacción, para no pisar un maestro corregido.


### v3.1 — Condición de respaldo en Paso 6
- Hay ventas con `CONTADO = 0` y `CREDITO = 0` que igual se pagaron. Antes quedaban
  sin condición en la CU (ej.: `FAC-ACEV-F-1-500-...`).
- Ahora, si `CONTADO` y `CREDITO` son 0 (y no hay anticipo), la condición se deduce
  de las columnas de pago:
  - `DOLAREFECTCONT`, `DOLAEXTCONT`, `BSEFECTCONT`, `OTROSBSCONT`, `ANTICIPOCON` > 0 → `CO`
  - `DOLAREFECTCRED`, `DOLAREXTCRED`, `BSEFECTCRED`, `OTROSBSCRED`, `ANTICIPOCXC` > 0 → `CR`
  - ambos grupos → `DU` · ninguno → sin condición (igual que antes)
- Las reglas existentes mantienen prioridad: anticipo (`AN`/`ANCO`/`ANCR`) y
  `CONTADO`/`CREDITO` > 0 no cambian.
- Se usan banderas temporales: las columnas originales no se modifican.
- El log del Paso 6 informa cuántas facturas se resolvieron por esta regla.

### v3 — IGTF y MONEDA
- **Paso 7.1 (IGTF):** los listados 2024/2025 no traen `IGTF`. Si falta, se crea
  con valor `0` inmediatamente después de `RETENCION`, igual que en el formato 2026.
  Si ya existe, no se toca. Así `resultado_paso_7.xlsx` en adelante tiene siempre
  la misma estructura para Power BI.
- **Pasos 10-13 (MONEDA):** nueva columna por factura, calculada sobre los pagos
  consolidados (los mismos valores MAX que recibe la fila `-A`):

  | Grupo | Columnas |
  |---|---|
  | BS  | `BSEFECTCONT`, `OTROSBSCONT`, `BSEFECTCRED`, `OTROSBSCRED` |
  | USD | `DOLAREFECTCONT`, `DOLAEXTCONT`, `DOLAREFECTCRED`, `DOLAREXTCRED`, `ANTICIPOCON`, `ANTICIPOCXC` |

  Solo BS > 0 → `BS` · solo USD > 0 → `USD` · ambos → `MIXTO` · ninguno → `SIN PAGO`.
  La etiqueta se propaga a **todas las líneas** de la factura (es un atributo, no un
  monto: no duplica importes y permite filtrar por moneda a nivel producto).
  Para contar facturas por moneda en Power BI, filtrar filas cuya `CU` termina en `-A`.
- **DEF:** `MONEDA` agregada a `ORDEN_FINAL` (después de `ANTICIPOCXC`); sin esto
  la transformación final la descartaba.
- **App:** gráfico de facturas por MONEDA en la pestaña Resultados.

### v2 — CONSTRUYE ALIANZA
- Nueva empresa `CONSTALIANZA` en mapa de empresas, Paso 5, Paso 6 y exclusiones de NETAS.
- Fix de comas faltantes en `clientes_a_prefijar` (Paso 5).
