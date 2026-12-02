"""Reglas del config: categorías que el modelo no puede aprender y orden dentro de las transferencias entre cuentas."""
from __future__ import annotations

import re

import pandas as pd

from flujos.config import cargar
from flujos.lectura.normalizar import categoria, norm


def aplicar_reglas(mov: pd.DataFrame, pred: pd.DataFrame) -> pd.DataFrame:
    """Pone la categoría de las reglas del config (ej. PAGO CTS) donde el modelo no puede saberla.

    Lo que el modelo había propuesto queda como alternativa.
    """
    pred = pred.copy()
    for regla in cargar().get('reglas', []):
        conceptos = mov.concepto.reset_index(drop=True).map(norm)
        calza = (conceptos.str.contains(regla['patron'], regex=True)
                 & ~conceptos.str.contains(regla.get('excluir', '(?!)'), regex=True)
                 & (mov.tipo.reset_index(drop=True) == regla['tipo']))
        if 'itf_misma_fila' in mov:
            calza &= mov.itf_misma_fila.reset_index(drop=True).fillna(0).astype(int) == 0
        cambia = calza & (pred.categoria != regla['categoria'])
        pred.loc[cambia, 'alternativa'] = pred.loc[cambia, 'categoria']
        pred.loc[calza, ['categoria', 'confianza', 'origen']] = [regla['categoria'], 0.95, 'regla']
    return pred


def aplicar_categoria_libro(mov: pd.DataFrame, pred: pd.DataFrame) -> pd.DataFrame:
    """El libro de ELSA ya trae la categoría de cada movimiento (COD_FCAJA): esa manda sobre el modelo y las reglas.

    El ITF que venía en la misma fila de otro movimiento no hereda la categoría de esa fila.
    """
    if 'categoria_libro' not in mov:
        return pred
    pred = pred.copy()
    libro = mov.categoria_libro.reset_index(drop=True)
    calza = libro.notna() & (libro.astype(str).str.strip() != '')
    if 'itf_misma_fila' in mov:
        calza &= mov.itf_misma_fila.reset_index(drop=True).fillna(0).astype(int) == 0
    nueva = libro[calza].map(categoria)
    cambia = calza & (pred.categoria != libro.map(lambda x: categoria(x) if isinstance(x, str) else x))
    pred.loc[cambia, 'alternativa'] = pred.loc[cambia, 'categoria']
    pred.loc[calza, 'categoria'] = nueva
    pred.loc[calza, ['confianza', 'origen']] = [1.0, 'libro']
    return pred


def secciones_por_operacion() -> set[str]:
    return set(cargar()['transferencias']['secciones'])


def tipo_operacion(concepto: str) -> int:
    """Posición del tipo de operación (0 = primero del config ... len = otros) para ordenar transferencias."""
    tipos = cargar()['transferencias']['tipos']
    c = norm(concepto)
    return next((i for i, t in enumerate(tipos) if re.search(t['patron'], c)), len(tipos))
