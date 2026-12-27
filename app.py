# -*- coding: utf-8 -*-
"""
🏗️ Pipeline de Análisis de Ventas — App Streamlit
==================================================
Ejecuta el pipeline completo del notebook PROanalisispower por etapas,
manteniendo la lógica original INTACTA (incluido el guardado/relectura
de Excel entre pasos, del que depende el comportamiento validado).

Etapas:
  1-4  → Carga, limpieza, fechas, mapeo EMP        → resultado_pasos_1_a_4.xlsx
  5    → Unificación NOMCLIE (CLIENTES_UNICOS)  🔍 → resultado_paso_5.xlsx
  6    → Construcción de CU (clave única)          → resultado_paso_6.xlsx
  7    → Unificación DESCRIP/FAM (DESCRIP_UNICAS)🔍→ resultado_paso_7.xlsx
  8-9  → Tasas PAR y BCV (TASAS.xlsx)              → resultado_pasos_8_y_9.xlsx
  7.1  → Estandarización IGTF (2024/2025 → 0)     → (dentro de resultado_paso_7.xlsx)
  10-13→ Consolidación final (TOTAL FACT + MONEDA) → Analisis_Consolidado_Final.xlsx
  CASHEA → Tipo de venta SOCIOS/NETAS/CASHEA       → ..._con_tipo_venta.xlsx
  DEF  → COSTO X CANT, negativos DEV, reorden      → Analisis_Final_DEF.xlsx

Alertas (v4): el Paso 5 genera ALERTAS_PASO_5.xlsx y el Paso 7 ALERTAS_PASO_7.xlsx.
La pestaña ⚠️ permite decidir, guardar la decisión en el maestro y re-ejecutar.

🔍 = etapas con panel de auditoría dedicado.
"""
import io
import os
import contextlib
import tempfile
from pathlib import Path

import pandas as pd
import streamlit as st

import etapas
import maestros

# ─────────────────────────── Configuración ───────────────────────────
st.set_page_config(
    page_title="Pipeline Análisis de Ventas",
    page_icon="🏗️",
    layout="wide",
)

# Definición del pipeline: (id, etiqueta, función, archivos_requeridos, archivo_salida)
PIPELINE = [
    ("p1_4",   "Pasos 1 a 4 — Carga y limpieza",          "etapa_1_a_4",
     ["__PRINCIPAL__"],                                   "resultado_pasos_1_a_4.xlsx"),
    ("p5",     "Paso 5 — Unificación de clientes 🔍",      "etapa_5",
     ["resultado_pasos_1_a_4.xlsx", "CLIENTES_UNICOS.xlsx"], "resultado_paso_5.xlsx"),
    ("p6",     "Paso 6 — Clave única (CU)",                "etapa_6",
     ["resultado_paso_5.xlsx"],                           "resultado_paso_6.xlsx"),
    ("p7",     "Paso 7 — Unificación DESCRIP/FAM + IGTF 🔍",      "etapa_7",
     ["resultado_paso_6.xlsx", "DESCRIP_UNICAS.xlsx"],    "resultado_paso_7.xlsx"),
    ("p8_9",   "Pasos 8 y 9 — Tasas PAR / BCV",            "etapa_8_y_9",
     ["resultado_paso_7.xlsx", "TASAS.xlsx"],             "resultado_pasos_8_y_9.xlsx"),
    ("p10_13", "Pasos 10 a 13 — Consolidación + MONEDA",      "etapa_10_a_13",
     ["resultado_pasos_8_y_9.xlsx"],                      "Analisis_Consolidado_Final.xlsx"),
    ("cashea", "Tipo de venta (SOCIOS/NETAS/CASHEA)",      "etapa_tipo_venta_cashea",
     ["Analisis_Consolidado_Final.xlsx"],                 "Analisis_Consolidado_Final_con_tipo_venta.xlsx"),
    ("def",    "Transformación final (DEF)",               "etapa_transformacion_final",
     ["Analisis_Consolidado_Final_con_tipo_venta.xlsx"],  "Analisis_Final_DEF.xlsx"),
]

NOMBRE_PRINCIPAL = "archivo_principal.xlsx"  # nombre canónico interno del listado
ARCHIVOS_ALERTAS = [("ALERTAS_PASO_5.xlsx", "Alertas de clientes (Paso 5)"),
                    ("ALERTAS_PASO_7.xlsx", "Alertas de descripciones (Paso 7)")]

# ─────────────────────────── Estado de sesión ───────────────────────────
if "workdir" not in st.session_state:
    st.session_state.workdir = tempfile.mkdtemp(prefix="pipeline_ventas_")
if "logs" not in st.session_state:
    st.session_state.logs = {}      # id_etapa -> texto del log
if "estado" not in st.session_state:
    st.session_state.estado = {}    # id_etapa -> "ok" | "error"
if "subidas" not in st.session_state:
    st.session_state.subidas = {}   # nombre_destino -> id del archivo subido ya guardado
if "maestro_mod" not in st.session_state:
    st.session_state.maestro_mod = set()  # maestros modificados con decisiones en esta sesión
if "registro" not in st.session_state:
    st.session_state.registro = []  # historial legible de decisiones aplicadas

WORKDIR = Path(st.session_state.workdir)


# ─────────────────────────── Utilidades ───────────────────────────
def existe(nombre: str) -> bool:
    if nombre == "__PRINCIPAL__":
        return (WORKDIR / NOMBRE_PRINCIPAL).exists()
    return (WORKDIR / nombre).exists()


def guardar_subida(uploaded, nombre_destino: str):
    """Guarda un archivo subido en el directorio de trabajo con nombre canónico."""
    destino = WORKDIR / nombre_destino
    destino.write_bytes(uploaded.getbuffer())
    return destino


def guardar_si_nuevo(uploaded, nombre_destino: str) -> bool:
    """Guarda la subida solo si es un archivo distinto al último guardado.
    Evita que cada interacción vuelva a escribir el archivo subido y pise un maestro
    corregido con decisiones."""
    fid = getattr(uploaded, "file_id", None) or f"{uploaded.name}-{uploaded.size}"
    if st.session_state.subidas.get(nombre_destino) == fid:
        return False
    guardar_subida(uploaded, nombre_destino)
    st.session_state.subidas[nombre_destino] = fid
    st.session_state.maestro_mod.discard(nombre_destino)
    return True


def guardar_maestro(nombre: str, df: pd.DataFrame):
    """Guarda un maestro corregido (conserva una copia del original la primera vez)."""
    ruta = WORKDIR / nombre
    respaldo = WORKDIR / nombre.replace(".xlsx", "_ORIGINAL.xlsx")
    if ruta.exists() and not respaldo.exists():
        respaldo.write_bytes(ruta.read_bytes())
    df.to_excel(ruta, index=False)
    st.session_state.maestro_mod.add(nombre)


@contextlib.contextmanager
def en_workdir():
    """Ejecuta código con el workdir como directorio actual (los scripts usan rutas relativas)."""
    previo = os.getcwd()
    os.chdir(WORKDIR)
    try:
        yield
    finally:
        os.chdir(previo)


def ejecutar_etapa(etapa_id: str, nombre_funcion: str) -> bool:
    """Ejecuta una etapa capturando su salida (los print originales) en un log."""
    buffer = io.StringIO()
    ok = True
    try:
        with en_workdir(), contextlib.redirect_stdout(buffer):
            funcion = getattr(etapas, nombre_funcion)
            if nombre_funcion == "etapa_1_a_4":
                funcion(NOMBRE_PRINCIPAL)
            else:
                funcion()
    except SystemExit:
        ok = False
    except Exception as e:  # noqa: BLE001
        buffer.write(f"\n❌ Excepción no controlada: {e}")
        ok = False
    st.session_state.logs[etapa_id] = buffer.getvalue()
    st.session_state.estado[etapa_id] = "ok" if ok else "error"
    return ok


@st.cache_data(show_spinner=False)
def leer_excel_cacheado(ruta: str, mtime: float) -> pd.DataFrame:
    """Lee un Excel del workdir. mtime invalida el caché cuando el archivo cambia."""
    return pd.read_excel(ruta, dtype={
        "DOCUMENTO": str, "CODPROD": str, "CODVEND": str,
        "RIF": str, "FACTAFECT": str, "CU": str,
    })


def ejecutar_desde(etapa_id: str) -> str | None:
    """Re-ejecuta el pipeline desde una etapa hasta el final.
    Borra antes las salidas de ese tramo para no dejar resultados viejos si algo falla.
    Devuelve None si todo salió bien, o la etiqueta de la etapa que falló."""
    ids = [p[0] for p in PIPELINE]
    tramo = PIPELINE[ids.index(etapa_id):]
    for *_, salida in tramo:
        (WORKDIR / salida).unlink(missing_ok=True)
    for eid, etiqueta, fn, _reqs, _salida in tramo:
        if not ejecutar_etapa(eid, fn):
            return etiqueta
    return None


@st.cache_data(show_spinner=False)
def _leer_alertas_cache(ruta: str, mtime: float) -> dict:
    return pd.read_excel(ruta, sheet_name=None, dtype=str, keep_default_na=False)


def leer_alertas(nombre: str):
    """Devuelve (hojas, marca_de_tiempo) o (None, None) si todavía no existe."""
    ruta = WORKDIR / nombre
    if not ruta.exists():
        return None, None
    mtime = ruta.stat().st_mtime
    return _leer_alertas_cache(str(ruta), mtime), int(mtime * 1000)


def df_de(nombre_archivo: str) -> pd.DataFrame:
    ruta = WORKDIR / nombre_archivo
    return leer_excel_cacheado(str(ruta), ruta.stat().st_mtime)


def boton_descarga(nombre_archivo: str, etiqueta: str | None = None, key: str | None = None):
    ruta = WORKDIR / nombre_archivo
    if ruta.exists():
        st.download_button(
            label=etiqueta or f"⬇️ Descargar {nombre_archivo}",
            data=ruta.read_bytes(),
            file_name=nombre_archivo,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key=key or f"dl_{nombre_archivo}",
        )


def a_excel_bytes(df: pd.DataFrame, hoja: str = "Auditoria") -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name=hoja)
    return buf.getvalue()


# ─────────────────────────── Sidebar: archivos de entrada ───────────────────────────
with st.sidebar:
    st.header("📂 Archivos de entrada")
    st.caption("Subí los 4 archivos. Se guardan solo durante la sesión.")

    up_principal = st.file_uploader(
        "1️⃣ Listado principal (hoja 'Empresas')", type=["xlsx"], key="up_main")
    if up_principal:
        guardar_si_nuevo(up_principal, NOMBRE_PRINCIPAL)
        st.success(f"✅ {up_principal.name}")

    up_clientes = st.file_uploader(
        "2️⃣ CLIENTES_UNICOS.xlsx", type=["xlsx"], key="up_cli")
    if up_clientes:
        guardar_si_nuevo(up_clientes, "CLIENTES_UNICOS.xlsx")
        st.success(f"✅ {up_clientes.name}")

    up_descrip = st.file_uploader(
        "3️⃣ DESCRIP_UNICAS.xlsx", type=["xlsx"], key="up_desc")
    if up_descrip:
        guardar_si_nuevo(up_descrip, "DESCRIP_UNICAS.xlsx")
        st.success(f"✅ {up_descrip.name}")

    up_tasas = st.file_uploader(
        "4️⃣ TASAS.xlsx (hojas PAR y BCV)", type=["xlsx"], key="up_tasas")
    if up_tasas:
        guardar_si_nuevo(up_tasas, "TASAS.xlsx")
        st.success(f"✅ {up_tasas.name}")

    st.divider()
    if st.button("🗑️ Reiniciar sesión (borra todo)", width="stretch"):
        for f in WORKDIR.glob("*"):
            f.unlink(missing_ok=True)
        st.session_state.logs = {}
        st.session_state.estado = {}
        st.session_state.subidas = {}
        st.session_state.maestro_mod = set()
        st.session_state.registro = []
        st.cache_data.clear()
        st.rerun()

# ─────────────────────────── Cabecera ───────────────────────────
st.title("🏗️ Pipeline de Análisis de Ventas")
st.caption(
    "Lógica original del notebook, sin modificaciones. "
    "Cada etapa genera su Excel intermedio, descargable para auditoría."
)

# Barra de progreso del pipeline
completadas = sum(1 for *_, salida in PIPELINE if existe(salida))
st.progress(completadas / len(PIPELINE),
            text=f"Progreso: {completadas} de {len(PIPELINE)} etapas completadas")

# ─────────────────────────── Pestañas principales ───────────────────────────
tab_pipeline, tab_audit5, tab_audit7, tab_alertas, tab_resultados = st.tabs([
    "▶️ Pipeline", "🔍 Auditoría Paso 5 (Clientes)",
    "🔍 Auditoría Paso 7 (Descripciones)", "⚠️ Alertas y decisiones", "📦 Resultados y descargas",
])

# ═══════════════════════════ TAB: PIPELINE ═══════════════════════════
with tab_pipeline:
    col_run_all, _ = st.columns([1, 2])
    with col_run_all:
        entradas_listas = all(
            existe(a) for a in ["__PRINCIPAL__", "CLIENTES_UNICOS.xlsx",
                                "DESCRIP_UNICAS.xlsx", "TASAS.xlsx"]
        )
        if st.button("🚀 Ejecutar pipeline completo", type="primary",
                     disabled=not entradas_listas, width="stretch"):
            barra = st.progress(0.0, text="Iniciando…")
            for i, (eid, etiqueta, fn, _reqs, _salida) in enumerate(PIPELINE):
                barra.progress(i / len(PIPELINE), text=f"Ejecutando: {etiqueta}")
                if not ejecutar_etapa(eid, fn):
                    st.error(f"❌ El pipeline se detuvo en: {etiqueta}. Revisá el log abajo.")
                    break
            else:
                barra.progress(1.0, text="✅ Pipeline completado")
                st.balloons()
            st.cache_data.clear()
            st.rerun()
        if not entradas_listas:
            st.info("⬅️ Subí los 4 archivos de entrada en la barra lateral para habilitar la ejecución.")
        if st.session_state.maestro_mod:
            st.caption("📝 Usando maestro(s) corregido(s) en esta sesión: "
                       + ", ".join(sorted(st.session_state.maestro_mod)))

    _avisos = []
    for _archivo, _etq in ARCHIVOS_ALERTAS:
        _hojas, _ = leer_alertas(_archivo)
        if _hojas is not None:
            _res = _hojas["RESUMEN"]
            _cant = pd.to_numeric(_res["CANTIDAD"], errors="coerce").fillna(0)
            _pend = [f"{i.strip(' .')}: {int(c)}" for i, c in zip(_res["INDICADOR"], _cant)
                     if c > 0 and not i.startswith(" ") and "inofensivos" not in i]
            if _pend:
                _avisos.append(f"**{_etq}** — " + " · ".join(_pend))
    if _avisos:
        st.warning("⚠️ Hay alertas para revisar en la pestaña **Alertas y decisiones**:  \n" + "  \n".join(_avisos))

    st.divider()

    # Etapas individuales
    for eid, etiqueta, fn, reqs, salida in PIPELINE:
        requisitos_ok = all(existe(r) for r in reqs)
        estado = st.session_state.estado.get(eid)
        hecho = existe(salida)

        icono = "✅" if hecho else ("❌" if estado == "error" else "⬜")
        with st.expander(f"{icono} {etiqueta}", expanded=(estado == "error")):
            c1, c2, c3 = st.columns([1, 1, 2])
            with c1:
                if st.button("▶️ Ejecutar", key=f"run_{eid}", disabled=not requisitos_ok):
                    with st.spinner(f"Ejecutando {etiqueta}…"):
                        ejecutar_etapa(eid, fn)
                    st.cache_data.clear()
                    st.rerun()
            with c2:
                boton_descarga(salida, "⬇️ Excel de esta etapa", key=f"dl_{eid}")
            with c3:
                if not requisitos_ok:
                    faltan = [("Listado principal" if r == "__PRINCIPAL__" else r)
                              for r in reqs if not existe(r)]
                    st.warning(f"Falta: {', '.join(faltan)}")

            log = st.session_state.logs.get(eid)
            if log:
                st.code(log, language=None)

# ═══════════════════════════ TAB: AUDITORÍA PASO 5 ═══════════════════════════
with tab_audit5:
    st.subheader("🔍 Auditoría de la estandarización de clientes (Paso 5)")
    if not existe("resultado_paso_5.xlsx"):
        st.info("Ejecutá el Paso 5 para habilitar esta auditoría.")
    else:
        df5 = df_de("resultado_paso_5.xlsx")
        cols_aud = [c for c in ["EMP", "RIF", "NOMCLIE_ORIGINAL", "NOMCLIE",
                                "UNIFICADO", "NOMVEND"] if c in df5.columns]

        total = len(df5)
        unif_si = int((df5.get("UNIFICADO") == "SI").sum())
        unif_no = total - unif_si
        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Filas totales", f"{total:,}")
        m2.metric("Unificadas (SI)", f"{unif_si:,}")
        m3.metric("Sin unificar (NO)", f"{unif_no:,}")
        m4.metric("% cobertura", f"{(unif_si / total * 100):.1f}%" if total else "—")

        vista = st.radio(
            "Vista", ["❗ Solo NO unificados (a revisar)", "✏️ Nombre cambió",
                      "Todos"], horizontal=True, key="vista5")

        base = df5[cols_aud].copy()
        if vista.startswith("❗"):
            filtrado = base[base["UNIFICADO"] == "NO"]
        elif vista.startswith("✏️"):
            filtrado = base[
                (base["UNIFICADO"] == "SI")
                & (base["NOMCLIE_ORIGINAL"].astype(str) != base["NOMCLIE"].astype(str))
            ]
        else:
            filtrado = base

        # Vista única por cliente para auditar más rápido
        agrupar = st.toggle("Agrupar por RIF (una fila por cliente)", value=True, key="grp5")
        if agrupar and "RIF" in filtrado.columns:
            filtrado = (filtrado
                        .drop_duplicates(subset=["RIF", "NOMCLIE_ORIGINAL", "NOMCLIE"])
                        .sort_values(["UNIFICADO", "NOMCLIE"]))

        busqueda = st.text_input("Buscar cliente o RIF", key="q5")
        if busqueda:
            q = busqueda.strip().upper()
            filtrado = filtrado[
                filtrado["NOMCLIE"].astype(str).str.upper().str.contains(q, na=False)
                | filtrado["NOMCLIE_ORIGINAL"].astype(str).str.upper().str.contains(q, na=False)
                | filtrado["RIF"].astype(str).str.upper().str.contains(q, na=False)
            ]

        st.caption(f"{len(filtrado):,} filas en la vista actual")
        st.dataframe(filtrado, width="stretch", height=420)
        st.download_button(
            "⬇️ Descargar esta vista de auditoría (Excel)",
            data=a_excel_bytes(filtrado, "Auditoria_Paso5"),
            file_name="auditoria_paso_5.xlsx",
            key="dl_aud5",
        )

# ═══════════════════════════ TAB: AUDITORÍA PASO 7 ═══════════════════════════
with tab_audit7:
    st.subheader("🔍 Auditoría de la estandarización de descripciones (Paso 7)")
    if not existe("resultado_paso_7.xlsx"):
        st.info("Ejecutá el Paso 7 para habilitar esta auditoría.")
    else:
        df7 = df_de("resultado_paso_7.xlsx")
        cols_aud7 = [c for c in ["EMP", "TIPO", "CODPROD", "DESCRIP", "FAM",
                                 "CAMBIO_EJECUTADO"] if c in df7.columns]

        total7 = len(df7)
        cambio_si = int((df7.get("CAMBIO_EJECUTADO") == "SI").sum())
        cambio_no = total7 - cambio_si
        n1, n2, n3, n4 = st.columns(4)
        n1.metric("Filas totales", f"{total7:,}")
        n2.metric("Actualizadas (SI)", f"{cambio_si:,}")
        n3.metric("Sin match (NO)", f"{cambio_no:,}")
        n4.metric("% cobertura", f"{(cambio_si / total7 * 100):.1f}%" if total7 else "—")

        vista7 = st.radio(
            "Vista", ["❗ Solo sin match (a incorporar al maestro)", "Todos"],
            horizontal=True, key="vista7")

        base7 = df7[cols_aud7].copy()
        if vista7.startswith("❗"):
            filtrado7 = base7[base7["CAMBIO_EJECUTADO"] == "NO"]
        else:
            filtrado7 = base7

        agrupar7 = st.toggle("Agrupar por EMP+TIPO+CODPROD (una fila por producto)",
                             value=True, key="grp7")
        if agrupar7:
            claves = [c for c in ["EMP", "TIPO", "CODPROD"] if c in filtrado7.columns]
            if claves:
                filtrado7 = (filtrado7
                             .drop_duplicates(subset=claves)
                             .sort_values(claves))

        if "EMP" in filtrado7.columns:
            emps = sorted(filtrado7["EMP"].dropna().astype(str).unique().tolist())
            sel_emp = st.multiselect("Filtrar por empresa", emps, key="emp7")
            if sel_emp:
                filtrado7 = filtrado7[filtrado7["EMP"].astype(str).isin(sel_emp)]

        busqueda7 = st.text_input("Buscar por CODPROD o descripción", key="q7")
        if busqueda7:
            q7 = busqueda7.strip().upper()
            filtrado7 = filtrado7[
                filtrado7["CODPROD"].astype(str).str.upper().str.contains(q7, na=False)
                | filtrado7["DESCRIP"].astype(str).str.upper().str.contains(q7, na=False)
            ]

        st.caption(f"{len(filtrado7):,} filas en la vista actual")
        st.dataframe(filtrado7, width="stretch", height=420)
        st.download_button(
            "⬇️ Descargar esta vista de auditoría (Excel)",
            data=a_excel_bytes(filtrado7, "Auditoria_Paso7"),
            file_name="auditoria_paso_7.xlsx",
            key="dl_aud7",
        )

# ═══════════════════════════ TAB: ALERTAS Y DECISIONES ═══════════════════════════
SIN_DECIDIR = "⏸️ Sin decidir (queda como está)"
OTRO_NOMBRE = "✏️ Escribir otro nombre"
MANTENER = "Mantener maestro"
USAR_LISTADO = "Usar la del listado"


def _metricas(resumen: pd.DataFrame, filas: list[int], etiquetas: list[str]):
    """Métricas con etiquetas cortas (el texto completo queda como ayuda al pasar el mouse)."""
    cols = st.columns(len(filas))
    for col, i, etq in zip(cols, filas, etiquetas):
        if i < len(resumen):
            col.metric(etq, resumen.iloc[i]["CANTIDAD"], help=resumen.iloc[i]["INDICADOR"].strip(" ."))


def _a_int(serie: pd.Series) -> pd.Series:
    return pd.to_numeric(serie, errors="coerce").fillna(0).astype(int)


with tab_alertas:
    st.subheader("⚠️ Alertas de los maestros y decisiones")
    st.caption(
        "Las alertas no cambian resultados: mientras no decidas, se usa la primera aparición del maestro "
        "(como siempre). Lo que decidas acá se guarda en el maestro y el pipeline se re-ejecuta solo. "
        "Al terminar, **descargá el maestro actualizado** y usalo como tu nuevo maestro: la sesión no lo guarda."
    )

    aviso = st.session_state.pop("aviso", None)
    if aviso:
        (st.success if aviso[0] == "ok" else st.error)(aviso[1])

    hojas5, mt5 = leer_alertas("ALERTAS_PASO_5.xlsx")
    hojas7, mt7 = leer_alertas("ALERTAS_PASO_7.xlsx")

    sec_cli, sec_desc, sec_reg = st.tabs(["👥 Clientes (Paso 5)", "📦 Descripciones (Paso 7)",
                                          "🧾 Registro de cambios"])

    # ─────────────── CLIENTES ───────────────
    with sec_cli:
        if hojas5 is None:
            st.info("Ejecutá el Paso 5 para ver las alertas de clientes.")
        else:
            _metricas(hojas5["RESUMEN"], [0, 1, 3], ["RIF con nombres distintos", "…que aparecen este mes", "Clientes nuevos"])
            elecciones: dict[str, str] = {}
            faltan_nombres = []

            conf = hojas5["RIF_CONFLICTOS"]
            st.markdown("#### RIF con nombres distintos en el maestro")
            if conf.empty:
                st.success("✅ Ningún RIF tiene nombres distintos en el maestro.")
            else:
                solo_mes = st.toggle("Mostrar solo los que aparecen en el listado de este mes",
                                     value=False, key=f"solo_mes_cli_{mt5}")
                for rif, g in conf.groupby("RIF", sort=False):
                    afecta = g["AFECTA_ESTE_MES"].iloc[0] == "SI"
                    if solo_mes and not afecta:
                        continue
                    with st.container(border=True):
                        c1, c2 = st.columns([2, 3])
                        c1.markdown(f"**{rif}**  \n" + ("🔴 Aparece este mes" if afecta else "⚪ No aparece este mes"))
                        if g["NOMBRES_EN_LISTADO"].iloc[0]:
                            c1.caption(f"En el listado figura como: {g['NOMBRES_EN_LISTADO'].iloc[0]}")
                        etiquetas = {}
                        for nom, uso, dif in zip(g["NOMCLIE"], g["EN_USO_ACTUAL"], g["DIFERENCIA_VS_EN_USO"]):
                            etq = f"{nom}  ·  (en uso)" if uso == "SI" else f"{nom}  ·  ({dif})"
                            etiquetas[etq] = nom
                        opcion = c2.radio("Nombre que queda", [SIN_DECIDIR, *etiquetas, OTRO_NOMBRE],
                                          key=f"rif_{mt5}_{rif}", label_visibility="collapsed")
                        if opcion == OTRO_NOMBRE:
                            escrito = c2.text_input("Nombre a guardar", key=f"rif_txt_{mt5}_{rif}").strip()
                            if escrito:
                                elecciones[rif] = escrito
                            else:
                                faltan_nombres.append(rif)
                        elif opcion != SIN_DECIDIR:
                            elecciones[rif] = etiquetas[opcion]

            nuevos_cli = hojas5["CLIENTES_NUEVOS"]
            st.markdown("#### Clientes nuevos (RIF que no están en el maestro)")
            editado_cli = None
            if nuevos_cli.empty:
                st.success("✅ Todos los RIF del listado ya están en el maestro.")
            else:
                marcar = st.toggle("Marcar todos para incorporar", value=False, key=f"marcar_cli_{mt5}")
                base_cli = pd.DataFrame({
                    "INCORPORAR": marcar,
                    "RIF": nuevos_cli["RIF"],
                    "NOMBRE_A_GUARDAR": nuevos_cli["NOMBRE_SUGERIDO"],
                    "VARIANTES_EN_LISTADO": nuevos_cli["VARIANTES_EN_LISTADO"],
                    "FILAS": _a_int(nuevos_cli["FILAS_EN_LISTADO"]),
                    "TIENDAS": nuevos_cli.get("TIENDAS", ""),
                })
                editado_cli = st.data_editor(
                    base_cli, key=f"ed_cli_{mt5}_{marcar}", hide_index=True, width="stretch",
                    disabled=["RIF", "VARIANTES_EN_LISTADO", "FILAS", "TIENDAS"],
                    column_config={
                        "INCORPORAR": st.column_config.CheckboxColumn("Incorporar"),
                        "NOMBRE_A_GUARDAR": st.column_config.TextColumn("Nombre a guardar (editable)"),
                    },
                    height=min(420, 38 + 35 * len(base_cli)),
                )

            n_new = int(editado_cli["INCORPORAR"].sum()) if editado_cli is not None else 0
            st.divider()
            st.markdown(f"**Decisiones listas:** {len(elecciones)} RIF · {n_new} cliente(s) nuevo(s)")
            if faltan_nombres:
                st.warning(f"Falta escribir el nombre para: {', '.join(faltan_nombres)}")
            if st.button("✅ Aplicar al maestro y re-ejecutar desde el Paso 5", type="primary",
                         disabled=(len(elecciones) + n_new == 0) or bool(faltan_nombres), key="aplicar_cli"):
                try:
                    maestro = pd.read_excel(WORKDIR / "CLIENTES_UNICOS.xlsx", dtype=str)
                    sel = (editado_cli.loc[editado_cli["INCORPORAR"], ["RIF", "NOMBRE_A_GUARDAR"]]
                           .rename(columns={"NOMBRE_A_GUARDAR": "NOMCLIE"})) if n_new else None
                    nuevo_maestro, registro = maestros.aplicar_decisiones_clientes(maestro, elecciones, sel)
                except (maestros.MaestroDesactualizado, ValueError) as e:
                    st.error(f"❌ No se aplicó ningún cambio: {e}")
                else:
                    guardar_maestro("CLIENTES_UNICOS.xlsx", nuevo_maestro)
                    st.session_state.registro.extend(["[Clientes] " + r for r in registro])
                    with st.spinner("Re-ejecutando el pipeline desde el Paso 5…"):
                        fallo = ejecutar_desde("p5")
                    st.session_state.aviso = (
                        ("ok", f"✅ {len(registro)} cambio(s) guardados en CLIENTES_UNICOS y pipeline re-ejecutado. "
                               "Descargá el maestro actualizado abajo.")
                        if fallo is None else
                        ("error", f"Los cambios se guardaron en el maestro, pero el pipeline falló en: {fallo}. "
                                  "Revisá el log en la pestaña Pipeline."))
                    st.cache_data.clear()
                    st.rerun()

            if "CLIENTES_UNICOS.xlsx" in st.session_state.maestro_mod:
                boton_descarga("CLIENTES_UNICOS.xlsx", "⬇️ Descargar CLIENTES_UNICOS actualizado",
                               key="dl_maestro_cli")

    # ─────────────── DESCRIPCIONES ───────────────
    with sec_desc:
        if hojas7 is None:
            st.info("Ejecutá el Paso 7 para ver las alertas de descripciones.")
        else:
            _metricas(hojas7["RESUMEN"], [0, 2, 3, 5], ["Códigos repetidos", "Código nuevo (descr. conocida)", "Descripción distinta", "Productos nuevos"])
            fila_a_conservar: dict[tuple, int] = {}

            # 1) Códigos repetidos en el maestro
            dup = hojas7["MAESTRO_DUPLICADOS"]
            n_grupos = dup.groupby(["EMP", "TIPO", "CODPROD"]).ngroups if not dup.empty else 0
            with st.expander(f"🔁 Códigos repetidos en el maestro con descripción distinta ({n_grupos})",
                             expanded=False):
                if dup.empty:
                    st.success("✅ Sin códigos repetidos con descripciones distintas.")
                else:
                    solo_mes7 = st.toggle("Mostrar solo los que aparecen este mes", value=True,
                                          key=f"solo_mes_dup_{mt7}")
                    for (emp, tipo, cod), g in dup.groupby(["EMP", "TIPO", "CODPROD"], sort=False):
                        afecta = g["AFECTA_ESTE_MES"].iloc[0] == "SI"
                        if solo_mes7 and not afecta:
                            continue
                        opciones = {SIN_DECIDIR: None}
                        for fila, desc, fam, uso in zip(g["FILA_EXCEL"], g["DESCRIP"], g["FAM"], g["EN_USO_ACTUAL"]):
                            opciones[f"Fila {fila}: {desc}  ·  FAM: {fam or '—'}" + ("  (en uso)" if uso == "SI" else "")] = int(fila)
                        sel = st.selectbox(
                            f"{'🔴' if afecta else '⚪'} {emp} / {tipo} / {cod} — {g['TIPO_CONFLICTO'].iloc[0]}",
                            list(opciones), key=f"dup_{mt7}_{emp}_{tipo}_{cod}")
                        if opciones[sel] is not None:
                            fila_a_conservar[(emp, tipo, cod)] = opciones[sel]
                    if solo_mes7:
                        st.caption("Desactivá el filtro para ver también los que no aparecen este mes.")

            # 2) Código nuevo con descripción conocida
            cn = hojas7["CODIGO_NUEVO"]
            editado_cn = None
            with st.expander(f"🆕 Código nuevo con descripción ya conocida ({len(cn)})", expanded=not cn.empty):
                if cn.empty:
                    st.success("✅ No hay códigos nuevos con descripciones conocidas.")
                else:
                    st.caption("El código no está en el maestro para esa tienda, pero su descripción sí existe con otro "
                               "código: probablemente cambió el código en el sistema. Incorporalo con la descripción estándar.")
                    marcar_cn = st.toggle("Marcar todos", value=False, key=f"marcar_cn_{mt7}")
                    base_cn = pd.DataFrame({
                        "INCORPORAR": marcar_cn, "EMP": cn["EMP"], "TIPO": cn["TIPO"], "CODPROD": cn["CODPROD_NUEVO"],
                        "DESCRIP_LISTADO": cn["DESCRIP_LISTADO"], "DONDE_EXISTE": cn["DONDE_EXISTE"],
                        "CODIGOS_MISMA_TIENDA": cn["CODIGOS_MISMA_TIENDA"],
                        "DESCRIP_A_GUARDAR": cn["DESCRIP_SUGERIDA"], "FAM_A_GUARDAR": cn["FAM_SUGERIDA"],
                        "FILAS": _a_int(cn["FILAS_EN_LISTADO"]),
                    })
                    editado_cn = st.data_editor(
                        base_cn, key=f"ed_cn_{mt7}_{marcar_cn}", hide_index=True, width="stretch",
                        disabled=["EMP", "TIPO", "CODPROD", "DESCRIP_LISTADO", "DONDE_EXISTE",
                                  "CODIGOS_MISMA_TIENDA", "FILAS"],
                        column_config={"INCORPORAR": st.column_config.CheckboxColumn("Incorporar")},
                        height=min(420, 38 + 35 * len(base_cn)))

            # 3) Mismo código y tienda, descripción distinta
            dd = hojas7["DESCRIPCION_DISTINTA"]
            actualizaciones = pd.DataFrame(columns=["EMP", "TIPO", "CODPROD", "DESCRIP"])
            with st.expander(f"✏️ Mismo código y tienda, descripción distinta ({len(dd)})", expanded=not dd.empty):
                if dd.empty:
                    st.success("✅ Las descripciones del listado coinciden con el maestro.")
                else:
                    st.caption("Nivel 3-MAYOR primero: cambian medidas/números o el texto es muy distinto (posible código "
                               "reutilizado). 1-MENOR suele ser solo formato y es normal con descripciones estandarizadas.")
                    decisiones_dd = st.session_state.setdefault(f"dec_dd_{mt7}", {})
                    f1, f2 = st.columns(2)
                    niveles = sorted(dd["NIVEL"].unique(), reverse=True)
                    sel_niv = f1.multiselect("Nivel", niveles, default=[n for n in niveles if not n.startswith("1")] or niveles,
                                             key=f"niv_dd_{mt7}")
                    sel_emp = f2.multiselect("Empresa", sorted(dd["EMP"].unique()), key=f"emp_dd_{mt7}")
                    vista = dd[dd["NIVEL"].isin(sel_niv)]
                    if sel_emp:
                        vista = vista[vista["EMP"].isin(sel_emp)]
                    base_dd = pd.DataFrame({
                        "ACCION": [decisiones_dd.get(i, MANTENER) for i in vista.index],
                        "EMP": vista["EMP"], "TIPO": vista["TIPO"], "CODPROD": vista["CODPROD"],
                        "DESCRIP_MAESTRO": vista["DESCRIP_MAESTRO"], "DESCRIP_LISTADO": vista["DESCRIP_LISTADO"],
                        "NIVEL": vista["NIVEL"], "SIMILITUD_%": pd.to_numeric(vista["SIMILITUD_%"], errors="coerce"),
                        "QUITA": vista["PALABRAS_QUITADAS"], "AGREGA": vista["PALABRAS_AGREGADAS"],
                        "FILAS": _a_int(vista["FILAS_EN_LISTADO"]),
                    }, index=vista.index)
                    clave_vista = "|".join(sel_niv) + "#" + "|".join(sel_emp)
                    b1, b2, _ = st.columns([1, 1, 2])
                    clave_ver = f"ver_dd_{mt7}"
                    st.session_state.setdefault(clave_ver, 0)
                    if b1.button(f"Todos los visibles → {USAR_LISTADO}", key=f"todos_dd_{mt7}"):
                        decisiones_dd.update({i: USAR_LISTADO for i in vista.index})
                        st.session_state[clave_ver] += 1  # editor nuevo con las marcas masivas
                        st.rerun()
                    if b2.button(f"Todos los visibles → {MANTENER}", key=f"ninguno_dd_{mt7}"):
                        decisiones_dd.update({i: MANTENER for i in vista.index})
                        st.session_state[clave_ver] += 1
                        st.rerun()
                    editado_dd = st.data_editor(
                        base_dd, key=f"ed_dd_{mt7}_{clave_vista}_{st.session_state[clave_ver]}",
                        hide_index=True, width="stretch",
                        disabled=[c for c in base_dd.columns if c != "ACCION"],
                        column_config={
                            "ACCION": st.column_config.SelectboxColumn("Acción", options=[MANTENER, USAR_LISTADO],
                                                                        required=True),
                            "SIMILITUD_%": st.column_config.NumberColumn("Similitud %", format="%.1f"),
                        },
                        height=min(460, 38 + 35 * max(len(base_dd), 1)))
                    for i, accion in editado_dd["ACCION"].items():
                        decisiones_dd[i] = accion
                    elegidos = [i for i, a in decisiones_dd.items() if a == USAR_LISTADO and i in dd.index]
                    if elegidos:
                        actualizaciones = dd.loc[elegidos, ["EMP", "TIPO", "CODPROD"]].assign(
                            DESCRIP=dd.loc[elegidos, "DESCRIP_LISTADO"])
                    st.caption(f"{len(vista)} visibles · {len(elegidos)} marcadas para usar la descripción del listado "
                               "(en total, incluyendo filtros ocultos).")

            # 4) Productos nuevos
            pn = hojas7["PRODUCTOS_NUEVOS"]
            editado_pn = None
            with st.expander(f"📥 Productos nuevos ({len(pn)})", expanded=False):
                if pn.empty:
                    st.success("✅ No hay productos nuevos.")
                else:
                    marcar_pn = st.toggle("Marcar todos", value=False, key=f"marcar_pn_{mt7}")
                    base_pn = pd.DataFrame({
                        "INCORPORAR": marcar_pn, "EMP": pn["EMP"], "TIPO": pn["TIPO"], "CODPROD": pn["CODPROD_NUEVO"],
                        "DESCRIP_A_GUARDAR": pn["DESCRIP_LISTADO"], "FAM_A_GUARDAR": pn["FAM_LISTADO"],
                        "FILAS": _a_int(pn["FILAS_EN_LISTADO"]),
                    })
                    editado_pn = st.data_editor(
                        base_pn, key=f"ed_pn_{mt7}_{marcar_pn}", hide_index=True, width="stretch",
                        disabled=["EMP", "TIPO", "CODPROD", "FILAS"],
                        column_config={"INCORPORAR": st.column_config.CheckboxColumn("Incorporar")},
                        height=min(420, 38 + 35 * len(base_pn)))

            def _seleccion(editado):
                if editado is None or not editado["INCORPORAR"].any():
                    return pd.DataFrame(columns=["EMP", "TIPO", "CODPROD", "DESCRIP", "FAM"])
                return (editado.loc[editado["INCORPORAR"], ["EMP", "TIPO", "CODPROD", "DESCRIP_A_GUARDAR", "FAM_A_GUARDAR"]]
                        .rename(columns={"DESCRIP_A_GUARDAR": "DESCRIP", "FAM_A_GUARDAR": "FAM"}))

            nuevos_desc = pd.concat([_seleccion(editado_cn), _seleccion(editado_pn)], ignore_index=True)
            total7 = len(fila_a_conservar) + len(actualizaciones) + len(nuevos_desc)
            st.divider()
            st.markdown(f"**Decisiones listas:** {len(fila_a_conservar)} código(s) repetido(s) · "
                        f"{len(actualizaciones)} descripción(es) a actualizar · {len(nuevos_desc)} código(s) a incorporar")
            if st.button("✅ Aplicar al maestro y re-ejecutar desde el Paso 7", type="primary",
                         disabled=total7 == 0, key="aplicar_desc"):
                try:
                    maestro = pd.read_excel(WORKDIR / "DESCRIP_UNICAS.xlsx", dtype=str)
                    nuevo_maestro, registro = maestros.aplicar_decisiones_descrip(
                        maestro, fila_a_conservar, actualizaciones, nuevos_desc)
                except (maestros.MaestroDesactualizado, ValueError) as e:
                    st.error(f"❌ No se aplicó ningún cambio: {e}")
                else:
                    guardar_maestro("DESCRIP_UNICAS.xlsx", nuevo_maestro)
                    st.session_state.registro.extend(["[Descripciones] " + r for r in registro])
                    with st.spinner("Re-ejecutando el pipeline desde el Paso 7…"):
                        fallo = ejecutar_desde("p7")
                    st.session_state.aviso = (
                        ("ok", f"✅ {len(registro)} cambio(s) guardados en DESCRIP_UNICAS y pipeline re-ejecutado. "
                               "Descargá el maestro actualizado abajo.")
                        if fallo is None else
                        ("error", f"Los cambios se guardaron en el maestro, pero el pipeline falló en: {fallo}. "
                                  "Revisá el log en la pestaña Pipeline."))
                    st.cache_data.clear()
                    st.rerun()

            if "DESCRIP_UNICAS.xlsx" in st.session_state.maestro_mod:
                boton_descarga("DESCRIP_UNICAS.xlsx", "⬇️ Descargar DESCRIP_UNICAS actualizado",
                               key="dl_maestro_desc")

    # ─────────────── REGISTRO ───────────────
    with sec_reg:
        if not st.session_state.registro:
            st.info("Todavía no aplicaste decisiones en esta sesión.")
        else:
            st.markdown("\n".join(f"- {r}" for r in st.session_state.registro))
            st.download_button("⬇️ Descargar registro (.txt)", data="\n".join(st.session_state.registro),
                               file_name="registro_cambios_maestros.txt", key="dl_registro")


# ═══════════════════════════ TAB: RESULTADOS ═══════════════════════════
with tab_resultados:
    st.subheader("📦 Archivos generados en esta sesión")
    generados = [(etq, sal) for _, etq, _, _, sal in PIPELINE if existe(sal)]
    if not generados:
        st.info("Todavía no hay archivos generados. Ejecutá el pipeline.")
    else:
        for etq, sal in generados:
            c1, c2 = st.columns([3, 1])
            with c1:
                tam = (WORKDIR / sal).stat().st_size / 1024
                st.write(f"**{sal}** — {etq} · {tam:,.0f} KB")
            with c2:
                boton_descarga(sal, "⬇️ Descargar", key=f"res_{sal}")

        extras = [(etq, a) for a, etq in ARCHIVOS_ALERTAS if existe(a)]
        extras += [(f"Maestro actualizado con tus decisiones", m) for m in sorted(st.session_state.maestro_mod)
                   if existe(m)]
        if extras:
            st.markdown("**Alertas y maestros**")
            for etq, sal in extras:
                c1, c2 = st.columns([3, 1])
                with c1:
                    tam = (WORKDIR / sal).stat().st_size / 1024
                    st.write(f"**{sal}** — {etq} · {tam:,.0f} KB")
                with c2:
                    boton_descarga(sal, "⬇️ Descargar", key=f"res_extra_{sal}")

        if existe("Analisis_Final_DEF.xlsx"):
            st.divider()
            st.subheader("👀 Vista previa del archivo final (Analisis_Final_DEF.xlsx)")
            df_final = df_de("Analisis_Final_DEF.xlsx")
            st.caption(f"{len(df_final):,} filas × {len(df_final.columns)} columnas — mostrando primeras 200")
            st.dataframe(df_final.head(200), width="stretch", height=420)
            g1, g2 = st.columns(2)
            with g1:
                if "TIPO DE VENTA" in df_final.columns:
                    st.markdown("**Líneas por TIPO DE VENTA**")
                    st.bar_chart(df_final["TIPO DE VENTA"].value_counts())
            with g2:
                if "MONEDA" in df_final.columns and "CU" in df_final.columns:
                    # MONEDA se propaga a todas las líneas: contar por factura (filas -A)
                    facturas = df_final[df_final["CU"].astype(str).str.endswith("-A")]
                    st.markdown("**Facturas por MONEDA**")
                    st.bar_chart(facturas["MONEDA"].value_counts())
