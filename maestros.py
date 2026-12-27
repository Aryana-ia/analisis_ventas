# -*- coding: utf-8 -*-
"""
Aplicación de decisiones sobre los maestros CLIENTES_UNICOS.xlsx y DESCRIP_UNICAS.xlsx.

Las alertas de los Pasos 5 y 7 (ALERTAS_PASO_5.xlsx / ALERTAS_PASO_7.xlsx) solo informan.
Las decisiones se guardan en el MAESTRO, que es la fuente de verdad: así quedan resueltas
para todos los meses siguientes, no solo para la corrida actual.

Funciones puras (no leen ni escriben archivos): reciben DataFrames y devuelven el maestro
corregido + un registro legible de lo que se hizo. Lanzan MaestroDesactualizado si el maestro
cambió desde que se generaron las alertas (las filas referenciadas ya no coinciden).
"""
from __future__ import annotations

import re

import pandas as pd


class MaestroDesactualizado(Exception):
    """El maestro no coincide con el que generó las alertas: hay que volver a ejecutar el paso."""


def _norm(serie: pd.Series) -> pd.Series:
    """Misma normalización que usan los Pasos 5 y 7: strip + espacios colapsados."""
    return serie.astype(str).str.strip().str.replace(r"\s+", " ", regex=True)


def _norm_txt(valor) -> str:
    return re.sub(r"\s+", " ", str(valor).strip())


def _validar_columnas(df: pd.DataFrame, requeridas: list[str], nombre: str):
    faltan = [c for c in requeridas if c not in df.columns]
    if faltan:
        raise ValueError(f"A '{nombre}' le faltan las columnas: {faltan}")


# ═══════════════════════════ CLIENTES ═══════════════════════════
def aplicar_decisiones_clientes(
    maestro: pd.DataFrame,
    elecciones_rif: dict[str, str],
    nuevos: pd.DataFrame | None = None,
) -> tuple[pd.DataFrame, list[str]]:
    """
    elecciones_rif: {RIF: nombre elegido}. Deja UNA sola fila por RIF (la primera, en su
                    posición original) con el nombre elegido y elimina las demás.
    nuevos:         DataFrame con columnas RIF y NOMCLIE a incorporar (se ignoran los RIF
                    que ya existan en el maestro).
    """
    _validar_columnas(maestro, ["RIF", "NOMCLIE"], "CLIENTES_UNICOS.xlsx")
    df = maestro.copy()
    rif_n = _norm(df["RIF"])
    registro: list[str] = []

    a_borrar = []
    for rif, nombre in elecciones_rif.items():
        rif = _norm_txt(rif)
        nombre = _norm_txt(nombre)
        if not nombre:
            raise ValueError(f"El nombre elegido para el RIF {rif} está vacío.")
        idx = df.index[rif_n == rif].tolist()
        if not idx:
            raise MaestroDesactualizado(f"El RIF {rif} ya no está en el maestro.")
        anterior = df.at[idx[0], "NOMCLIE"]
        df.at[idx[0], "NOMCLIE"] = nombre
        a_borrar.extend(idx[1:])
        registro.append(f"RIF {rif}: queda '{nombre}' (antes en uso: '{anterior}'); "
                        f"{len(idx) - 1} fila(s) duplicada(s) eliminada(s).")
    df = df.drop(index=a_borrar)

    if nuevos is not None and len(nuevos):
        _validar_columnas(nuevos, ["RIF", "NOMCLIE"], "clientes nuevos")
        existentes = set(_norm(df["RIF"]))
        filas = []
        for rif, nombre in zip(_norm(nuevos["RIF"]), nuevos["NOMCLIE"]):
            nombre = _norm_txt(nombre)
            if not nombre or nombre.lower() == "nan":
                raise ValueError(f"El cliente nuevo con RIF {rif} no tiene nombre.")
            if rif in existentes:
                registro.append(f"RIF {rif}: ya existía en el maestro, no se agregó.")
                continue
            filas.append({"RIF": rif, "NOMCLIE": nombre})
            existentes.add(rif)
            registro.append(f"RIF {rif}: cliente nuevo incorporado como '{nombre}'.")
        if filas:
            df = pd.concat([df, pd.DataFrame(filas)[df.columns.intersection(["RIF", "NOMCLIE"])]],
                           ignore_index=True)

    return df.reset_index(drop=True), registro


# ═══════════════════════════ DESCRIPCIONES ═══════════════════════════
CLAVES = ["EMP", "TIPO", "CODPROD"]


def aplicar_decisiones_descrip(
    maestro: pd.DataFrame,
    fila_a_conservar: dict[tuple[str, str, str], int] | None = None,
    actualizaciones: pd.DataFrame | None = None,
    nuevos: pd.DataFrame | None = None,
) -> tuple[pd.DataFrame, list[str]]:
    """
    fila_a_conservar: {(EMP, TIPO, CODPROD): FILA_EXCEL} para códigos repetidos: se conserva
                      esa fila y se eliminan las demás con la misma clave.
    actualizaciones:  EMP, TIPO, CODPROD, DESCRIP (y opcional FAM): reemplaza la descripción
                      del maestro por la indicada (p.ej. "usar la del listado").
    nuevos:           EMP, TIPO, CODPROD, DESCRIP, FAM a incorporar (se ignoran claves existentes).
    """
    _validar_columnas(maestro, CLAVES + ["DESCRIP", "FAM"], "DESCRIP_UNICAS.xlsx")
    df = maestro.copy()
    clave_n = list(zip(_norm(df["EMP"]), _norm(df["TIPO"]), _norm(df["CODPROD"])))
    df["_CLAVE"] = clave_n
    registro: list[str] = []

    # 1) Códigos repetidos: conservar la fila elegida
    a_borrar = []
    for clave, fila_excel in (fila_a_conservar or {}).items():
        clave = tuple(_norm_txt(x) for x in clave)
        idx_elegido = int(fila_excel) - 2
        if idx_elegido not in df.index or df.at[idx_elegido, "_CLAVE"] != clave:
            raise MaestroDesactualizado(
                f"La fila {fila_excel} ya no corresponde a {'/'.join(clave)}. "
                "Volvé a ejecutar el Paso 7 para regenerar las alertas.")
        otros = [i for i in df.index[df["_CLAVE"] == clave] if i != idx_elegido]
        a_borrar.extend(otros)
        registro.append(f"{'/'.join(clave)}: queda la fila {fila_excel} "
                        f"('{df.at[idx_elegido, 'DESCRIP']}'); {len(otros)} eliminada(s).")
    df = df.drop(index=a_borrar)

    # 2) Actualizar descripción (y FAM si se indica) de códigos existentes
    if actualizaciones is not None and len(actualizaciones):
        _validar_columnas(actualizaciones, CLAVES + ["DESCRIP"], "actualizaciones")
        for _, r in actualizaciones.iterrows():
            clave = tuple(_norm_txt(r[c]) for c in CLAVES)
            mask = df["_CLAVE"] == clave
            if not mask.any():
                raise MaestroDesactualizado(f"{'/'.join(clave)} ya no está en el maestro.")
            nueva = _norm_txt(r["DESCRIP"])
            anterior = df.loc[mask, "DESCRIP"].iloc[0]
            df.loc[mask, "DESCRIP"] = nueva
            if "FAM" in r and pd.notna(r["FAM"]) and _norm_txt(r["FAM"]):
                df.loc[mask, "FAM"] = _norm_txt(r["FAM"])
            registro.append(f"{'/'.join(clave)}: descripción '{anterior}' → '{nueva}'.")

    # 3) Incorporar códigos nuevos
    if nuevos is not None and len(nuevos):
        _validar_columnas(nuevos, CLAVES + ["DESCRIP", "FAM"], "productos nuevos")
        existentes = set(df["_CLAVE"])
        filas = []
        for _, r in nuevos.iterrows():
            clave = tuple(_norm_txt(r[c]) for c in CLAVES)
            desc = _norm_txt(r["DESCRIP"])
            if not desc or desc.lower() == "nan":
                raise ValueError(f"El producto {'/'.join(clave)} no tiene descripción.")
            if clave in existentes:
                registro.append(f"{'/'.join(clave)}: ya existía en el maestro, no se agregó.")
                continue
            fam = _norm_txt(r["FAM"]) if pd.notna(r["FAM"]) else ""
            filas.append({"EMP": clave[0], "TIPO": clave[1], "CODPROD": clave[2],
                          "DESCRIP": desc, "FAM": fam if fam and fam.lower() != "nan" else pd.NA})
            existentes.add(clave)
            registro.append(f"{'/'.join(clave)}: incorporado como '{desc}'.")
        if filas:
            df = pd.concat([df, pd.DataFrame(filas)], ignore_index=True)

    return df.drop(columns=["_CLAVE"]).reset_index(drop=True), registro
