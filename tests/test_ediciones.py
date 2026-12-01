"""Correcciones hechas en las hojas por cuenta del Excel clasificado: categoría y exclusión."""
import openpyxl
import pandas as pd
import pytest

from flujos.armado.fuentes import leer_clasificado
from flujos.clasificacion.clasificar import clasificar
from flujos.clasificacion.ediciones import COL_CATEGORIA, COL_EXCLUIR, leer_movimientos
from flujos.clasificacion.rehacer import rehacer
from sinteticos import libro_basico

NOMBRE = 'ICP FLUJO SETIEMBRE 2026 CLASIFICADO.xlsx'


@pytest.fixture
def ruta(tmp_path, modelo):
    libro = libro_basico(str(tmp_path / 'ICP SET 2026.xlsx'))
    clasificar([libro], 2026, 9, modelo, str(tmp_path / 'salida'))
    return str(tmp_path / 'salida' / NOMBRE)


def _fila(ws, concepto):
    return next(f for f in range(8, ws.max_row + 1) if ws.cell(f, 2).value == concepto)


def _editar_hoja(ruta, hoja, concepto, categoria=None, excluir=None):
    wb = openpyxl.load_workbook(ruta)
    ws = wb[hoja]
    f = _fila(ws, concepto)
    if categoria is not None:
        ws.cell(f, COL_CATEGORIA).value = categoria
    if excluir is not None:
        ws.cell(f, COL_EXCLUIR).value = excluir
    wb.save(ruta)


def _movimiento(ruta, concepto):
    mv = pd.read_excel(ruta, sheet_name='MOVIMIENTOS')
    return mv[mv.CONCEPTO == concepto].iloc[0]


def test_hoja_por_cuenta_trae_desplegables(ruta):
    ws = openpyxl.load_workbook(ruta)['BBVA$']
    assert [ws.cell(7, c).value for c in (COL_CATEGORIA, COL_EXCLUIR)] == ['CATEGORIA', 'EXCLUIR']
    rangos = {str(dv.sqref).split(':')[0][0] for dv in ws.data_validations.dataValidation}
    assert {'H', 'I'} <= rangos
    f = _fila(ws, 'PAGO PROVEEDOR BETA')
    assert ws.cell(f, COL_CATEGORIA).value == _movimiento(ruta, 'PAGO PROVEEDOR BETA').CATEGORIA


def test_sin_cambios_no_cambia_nada(ruta):
    mv, cambios = leer_movimientos(ruta)
    assert cambios == []
    assert not mv.EXCLUIR.any()


def test_categoria_cambiada_en_la_hoja_llega_a_movimientos(ruta, modelo):
    _editar_hoja(ruta, 'BBVA$', 'PAGO PROVEEDOR BETA', categoria='PAGO HABERES')
    mv, cambios = leer_movimientos(ruta)
    assert mv[mv.CONCEPTO == 'PAGO PROVEEDOR BETA'].CATEGORIA.tolist() == ['PAGO HABERES']
    assert len(cambios) == 1
    rehacer([ruta], modelo)
    assert _movimiento(ruta, 'PAGO PROVEEDOR BETA').CATEGORIA == 'PAGO HABERES'
    filas = list(openpyxl.load_workbook(ruta)['BBVA$'].iter_rows(values_only=True))
    i = next(k for k, r in enumerate(filas) if r[0] == 'PAGO HABERES')
    assert 'PAGO PROVEEDOR BETA' in [r[1] for r in filas[i + 1:i + 3]]
    # regenerado, ya no hay nada pendiente de pasar desde la hoja
    assert leer_movimientos(ruta)[1] == []


def test_correccion_en_movimientos_sigue_valiendo(ruta):
    wb = openpyxl.load_workbook(ruta)
    ws = wb['MOVIMIENTOS']
    col = {c.value: c.column for c in ws[1]}
    f = next(f for f in range(2, ws.max_row + 1) if ws.cell(f, col['CONCEPTO']).value == 'PAGO PROVEEDOR BETA')
    ws.cell(f, col['CATEGORIA']).value = 'PAGO HABERES'
    wb.save(ruta)
    mv, cambios = leer_movimientos(ruta)
    assert mv[mv.CONCEPTO == 'PAGO PROVEEDOR BETA'].CATEGORIA.tolist() == ['PAGO HABERES']
    assert cambios == []


def test_si_se_cambia_en_los_dos_lados_manda_la_hoja(ruta):
    wb = openpyxl.load_workbook(ruta)
    ws = wb['MOVIMIENTOS']
    col = {c.value: c.column for c in ws[1]}
    f = next(f for f in range(2, ws.max_row + 1) if ws.cell(f, col['CONCEPTO']).value == 'PAGO PROVEEDOR BETA')
    ws.cell(f, col['CATEGORIA']).value = 'GASTOS BANCARIOS'
    wb.save(ruta)
    _editar_hoja(ruta, 'BBVA$', 'PAGO PROVEEDOR BETA', categoria='PAGO HABERES')
    mv, cambios = leer_movimientos(ruta)
    assert mv[mv.CONCEPTO == 'PAGO PROVEEDOR BETA'].CATEGORIA.tolist() == ['PAGO HABERES']
    assert any('en la hoja y en MOVIMIENTOS' in c for c in cambios)


def test_excluir_desde_la_hoja(ruta, modelo):
    _editar_hoja(ruta, 'BBVA$', 'PAGO PROVEEDOR BETA', excluir='SI')
    rehacer([ruta], modelo)
    assert _movimiento(ruta, 'PAGO PROVEEDOR BETA').EXCLUIR == 'SI'
    ws = openpyxl.load_workbook(ruta)['BBVA$']
    filas = list(ws.iter_rows(values_only=True))
    total = next(k for k, r in enumerate(filas) if r[1] == 'TOTALES')
    excluidos = next(k for k, r in enumerate(filas) if str(r[0]).startswith('EXCLUIDOS'))
    assert total < excluidos
    assert 'PAGO PROVEEDOR BETA' not in [r[1] for r in filas[:total]]
    assert 'PAGO PROVEEDOR BETA' in [r[1] for r in filas[excluidos:]]
    # quitar el SI lo devuelve a su sección
    _editar_hoja(ruta, 'BBVA$', 'PAGO PROVEEDOR BETA', excluir='')
    rehacer([ruta], modelo)
    assert pd.isna(_movimiento(ruta, 'PAGO PROVEEDOR BETA').EXCLUIR)


def test_armado_no_toma_los_excluidos(ruta):
    _editar_hoja(ruta, 'BBVA$', 'PAGO PROVEEDOR BETA', excluir='SI')
    _editar_hoja(ruta, 'BBVA$', 'COMISION MANTENIMIENTO', categoria='PAGO HABERES')
    c = leer_clasificado(ruta)
    assert 'PAGO PROVEEDOR BETA' not in set(c.movimientos.concepto)
    assert c.excluidos.concepto.tolist() == ['PAGO PROVEEDOR BETA']
    assert c.neto_excluido('BBVA$') == -500.0
    assert c.movimientos[c.movimientos.concepto == 'COMISION MANTENIMIENTO'].categoria.tolist() == ['PAGO HABERES']
    assert len(c.cambios_en_hojas) == 2
