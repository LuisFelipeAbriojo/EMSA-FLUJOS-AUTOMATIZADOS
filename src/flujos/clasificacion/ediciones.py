"""Lee las correcciones del Excel clasificado, hechas en MOVIMIENTOS o en la hoja de cada cuenta.

Cada fila de una hoja por cuenta guarda, en columnas ocultas, la categoría y la exclusión con las que se generó.
Si la desplegable visible ya no coincide con esa copia, la fila se corrigió en la hoja y esa corrección manda.
Si no, vale lo que diga MOVIMIENTOS. Así se puede corregir en cualquiera de los dos lugares.
"""
from __future__ import annotations

from typing import Any

import openpyxl
import pandas as pd

from flujos.lectura.normalizar import norm

# columnas de cada fila de movimiento en las hojas por cuenta (1 = A)
COL_FECHA, COL_CONCEPTO, COL_DEBE, COL_HABER = 1, 2, 3, 4
COL_CATEGORIA, COL_EXCLUIR, COL_FILA, COL_CAT_ORIGINAL, COL_EXC_ORIGINAL = 8, 9, 10, 11, 12
FILA_CABECERA = 7
HOJAS_FIJAS = {'RESUMEN', 'MOVIMIENTOS', 'LISTAS', 'OVERNIGHTS'}
SI = 'SI'


def es_si(v: Any) -> bool:
    return norm(v) in ('SI', 'SÍ', 'X') if v is not None and not (isinstance(v, float) and pd.isna(v)) else False


def _texto(v: Any) -> str:
    return '' if v is None or (isinstance(v, float) and pd.isna(v)) else str(v).strip().upper()


def _es_hoja_de_cuenta(ws: Any) -> bool:
    cab = [_texto(ws.cell(FILA_CABECERA, c).value) for c in (COL_CATEGORIA, COL_EXCLUIR, COL_FILA)]
    return cab == ['CATEGORIA', 'EXCLUIR', 'FILA EN LIBRO']


def leer_movimientos(ruta: str) -> tuple[pd.DataFrame, list[str]]:
    """MOVIMIENTOS con las correcciones de las hojas por cuenta aplicadas, y lo que se cambió desde las hojas.

    Devuelve la hoja tal como la lee pandas, con CATEGORIA y REVISAR actualizadas y EXCLUIR como booleano.
    """
    mv = pd.read_excel(ruta, sheet_name='MOVIMIENTOS')
    mv['EXCLUIR'] = mv['EXCLUIR'].map(es_si) if 'EXCLUIR' in mv else False
    mv['REVISAR'] = mv['REVISAR'].fillna('')
    indice = {(str(h), int(f), str(t)): i for i, h, f, t in
              zip(mv.index, mv.CUENTA, mv['FILA EN LIBRO'], mv.TIPO, strict=True) if pd.notna(f)}
    por_titulo = {str(h)[:31]: str(h) for h in mv.CUENTA.dropna().unique()}
    cambios = []
    wb = openpyxl.load_workbook(ruta, data_only=True)
    for ws in wb.worksheets:
        if ws.title in HOJAS_FIJAS or ws.title not in por_titulo or not _es_hoja_de_cuenta(ws):
            continue
        hoja = por_titulo[ws.title]
        for f in range(FILA_CABECERA + 1, ws.max_row + 1):
            fila = ws.cell(f, COL_FILA).value
            if not isinstance(fila, (int, float)):
                continue
            debe = ws.cell(f, COL_DEBE).value
            tipo = 'INGRESO' if isinstance(debe, (int, float)) and debe else 'EGRESO'
            i = indice.get((hoja, int(fila), tipo))
            if i is None:
                continue
            concepto = ws.cell(f, COL_CONCEPTO).value
            cat, cat_orig = _texto(ws.cell(f, COL_CATEGORIA).value), _texto(ws.cell(f, COL_CAT_ORIGINAL).value)
            if cat and cat != cat_orig:
                if _texto(mv.at[i, 'CATEGORIA']) not in (cat_orig, cat):
                    cambios.append(f'{ws.title} fila {f} ({concepto}): se cambió en la hoja y en MOVIMIENTOS; '
                                   f'queda la de la hoja, {cat}.')
                mv.at[i, 'CATEGORIA'] = cat
                mv.at[i, 'REVISAR'] = ''
                cambios.append(f'{ws.title}: "{concepto}" pasa de {cat_orig} a {cat}.')
            exc, exc_orig = es_si(ws.cell(f, COL_EXCLUIR).value), es_si(ws.cell(f, COL_EXC_ORIGINAL).value)
            if exc != exc_orig:
                mv.at[i, 'EXCLUIR'] = exc
                mv.at[i, 'REVISAR'] = ''
                cambios.append(f'{ws.title}: "{concepto}" {"se excluye" if exc else "vuelve a entrar"}.')
    return mv, cambios
