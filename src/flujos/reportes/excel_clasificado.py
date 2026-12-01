"""Escribe el Excel clasificado de una empresa para un mes."""
from __future__ import annotations

import datetime as dt
from typing import Any

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from flujos.clasificacion.ediciones import (
    COL_CAT_ORIGINAL,
    COL_CATEGORIA,
    COL_EXC_ORIGINAL,
    COL_EXCLUIR,
    COL_FILA,
    FILA_CABECERA,
    SI,
)
from flujos.clasificacion.reglas import secciones_por_operacion, tipo_operacion

AMARILLO = PatternFill('solid', fgColor='FFF2CC')
GRIS = PatternFill('solid', fgColor='EDEDED')
AZUL = PatternFill('solid', fgColor='DDEBF7')
ROJO = PatternFill('solid', fgColor='F8CBAD')
B = Font(bold=True)
NUM = '#,##0.00;[Red]-#,##0.00'
LINEA = Border(top=Side(style='thin'))
TACHADO = Font(strike=True, color='808080')
MESES = ['', 'ENERO', 'FEBRERO', 'MARZO', 'ABRIL', 'MAYO', 'JUNIO', 'JULIO', 'AGOSTO', 'SETIEMBRE', 'OCTUBRE',
         'NOVIEMBRE', 'DICIEMBRE']


def _fila_de_cuenta(wc: Any, f: int, r: Any) -> None:
    """Un movimiento en la hoja de su cuenta, con su desplegable y la copia oculta de cómo se generó."""
    wc.cell(f, 1, r.fecha).number_format = 'DD/MM/YYYY'
    wc.cell(f, 2, r.concepto)
    wc.cell(f, 3 if r.tipo == 'INGRESO' else 4, r.monto).number_format = NUM
    wc.cell(f, 6, r.confianza).number_format = '0%'
    if pd.notna(r.operacion):
        wc.cell(f, 7, r.operacion)
    wc.cell(f, COL_CATEGORIA, r.categoria)
    wc.cell(f, COL_EXCLUIR, SI if r.excluir else None)
    wc.cell(f, COL_FILA, int(r.fila_origen)).font = Font(color='808080')
    wc.cell(f, COL_CAT_ORIGINAL, r.categoria)
    wc.cell(f, COL_EXC_ORIGINAL, SI if r.excluir else None)
    if r.excluir:
        for col in range(1, COL_FILA + 1):
            wc.cell(f, col).font = TACHADO
    elif r.revisar:
        for col in range(1, COL_FILA + 1):
            wc.cell(f, col).fill = AMARILLO


def secciones(mov: pd.DataFrame, modelo: Any, empresa: str) -> list[tuple[str, str]]:
    """Lista ordenada de (tipo, categoria): las que la empresa suele usar + las que aparecen este mes."""
    usadas = set()
    for tipo in ('INGRESO', 'EGRESO'):
        for c in modelo.permitidas.get((empresa, tipo), set()):
            usadas.add((tipo, c))
    usadas |= set(zip(mov.tipo_seccion, mov.categoria, strict=True))
    return sorted(usadas, key=lambda tc: (tc[0] != 'INGRESO', modelo.orden_de(empresa, tc[0], tc[1]), tc[1]))


def escribir(ruta: str, empresa: str, anio: int, mes: int, mov: pd.DataFrame, cuentas: pd.DataFrame, modelo: Any,
             umbral: float, overnights: pd.DataFrame | None = None) -> pd.DataFrame:
    """Escribe el Excel de la empresa y devuelve los movimientos con revisar y tipo_seccion."""
    mov = mov.copy()
    mov['excluir'] = mov['excluir'].fillna(False).astype(bool) if 'excluir' in mov else False
    # el ITF que la empresa deja dentro del movimiento va en la misma sección que la otra parte de la fila
    mov['tipo_seccion'] = mov.tipo
    if 'itf_misma_fila' in mov:
        for i in mov.index[(mov.itf_misma_fila == 1) & (mov.categoria != 'ITF')]:
            otra = mov[(mov.hoja == mov.hoja[i]) & (mov.fila_origen == mov.fila_origen[i]) & (mov.index != i)]
            if len(otra):
                mov.loc[i, 'tipo_seccion'] = otra.tipo.iloc[0]
    mov['revisar'] = (mov.confianza < umbral) | mov.get('aviso', pd.Series('', index=mov.index)).fillna('') \
        .astype(str).str.contains('Fecha en el libro')
    secs = secciones(mov, modelo, empresa)
    wb = Workbook()

    # ---------- RESUMEN ----------
    ws = wb.active
    ws.title = 'RESUMEN'
    ws['A1'] = f'{empresa} – FLUJO {MESES[mes]} {anio} (clasificación automática)'
    ws['A1'].font = Font(bold=True, size=13)
    ws['A2'] = (f'Generado {dt.datetime.now():%d/%m/%Y %H:%M}. Filas amarillas = revisar (confianza < {umbral:.0%}). '
                'Corrige la CATEGORIA en MOVIMIENTOS o en la hoja de cada cuenta, y pon SI en EXCLUIR para que un '
                'movimiento no entre al flujo. Armar flujo toma las correcciones tal cual; '
                '"Regenerar" en el paso 2 reordena las hojas con ellas.')
    ws['A2'].font = Font(italic=True, color='666666')
    hdr = ['CUENTA', 'Nº CUENTA', 'MONEDA', 'SALDO INICIAL', 'INGRESOS', 'EGRESOS', 'SALDO FINAL (calc.)',
           'SALDO SEGÚN LIBRO', 'DIFERENCIA', 'MOVIMIENTOS', 'A REVISAR']
    ws.append([])
    ws.append(hdr)
    for c in ws[4]:
        c.font, c.fill = B, AZUL
    cu = cuentas[cuentas.movimientos > 0].reset_index(drop=True)
    for k, r in cu.iterrows():
        f = 5 + k
        ws.append([r.hoja, r.cuenta, r.moneda, r.saldo_inicial, r.ingresos, r.egresos, f'=D{f}+E{f}-F{f}',
                   r.saldo_final, f'=ROUND(G{f}-H{f},2)', r.movimientos, int(mov[mov.hoja == r.hoja].revisar.sum())])
        for col in 'DEFGHI':
            ws[f'{col}{f}'].number_format = NUM
        if abs(r.saldo_inicial + r.ingresos - r.egresos - r.saldo_final) > 0.05:
            for col in 'GHI':
                ws[f'{col}{f}'].fill = ROJO
    fin = 5 + len(cu)
    ws.cell(fin, 1, 'Rojo = el saldo del libro no coincide con saldo inicial + movimientos del mes '
                    '(suele ser una fila con fecha de otro mes dentro del bloque, o saldo mal arrastrado).').font = \
        Font(italic=True, color='C00000')
    sin = cuentas[cuentas.movimientos == 0].hoja.tolist()
    if sin:
        ws.cell(fin + 1, 1, 'Cuentas sin movimientos en el mes: ' + ', '.join(sin)).font = \
            Font(italic=True, color='666666')
    alertas = [x for a in cuentas.get('alertas', pd.Series(dtype=str)).fillna('') for x in a.split(' | ') if x]
    if alertas:
        ws.cell(fin + 2, 1, 'AVISOS DEL LIBRO BANCOS (fechas sospechosas y provisionados que no se consideran):').font = \
            Font(bold=True, color='C00000')
        for i, x in enumerate(alertas):
            ws.cell(fin + 3 + i, 1, '• ' + x).font = Font(color='C00000')
        fin += 2 + len(alertas)

    # matriz categoría x cuenta con SUMIFS (se recalcula si corrigen MOVIMIENTOS)
    f0 = fin + 3
    ws.cell(f0, 1, 'TOTALES POR CATEGORÍA (en la moneda de cada cuenta)').font = B
    ws.cell(f0 + 1, 1, 'TIPO').font = B
    ws.cell(f0 + 1, 2, 'CATEGORÍA').font = B
    for j, h in enumerate(cu.hoja):
        c = ws.cell(f0 + 1, 3 + j, f'{h} ({cu.moneda[j]})')
        c.font, c.fill = B, AZUL
    n = len(mov) + 1
    for i, (tipo, cat) in enumerate(secs):
        f = f0 + 2 + i
        ws.cell(f, 1, tipo)
        ws.cell(f, 2, cat)
        for j, h in enumerate(cu.hoja):
            col = get_column_letter(3 + j)
            c = ws.cell(f, 3 + j, f'=SUMIFS(MOVIMIENTOS!$F$2:$F${n},MOVIMIENTOS!$A$2:$A${n},"{h}",'
                                  f'MOVIMIENTOS!$G$2:$G${n},$B{f},MOVIMIENTOS!$E$2:$E${n},$A{f},'
                                  f'MOVIMIENTOS!$P$2:$P${n},"<>{SI}")')
            c.number_format = NUM
    ws.column_dimensions['A'].width = 22
    ws.column_dimensions['B'].width = 34
    for j in range(3, 3 + max(len(cu), 9)):
        ws.column_dimensions[get_column_letter(j)].width = 16

    # ---------- MOVIMIENTOS (editable) ----------
    wm = wb.create_sheet('MOVIMIENTOS')
    cols = ['CUENTA', 'MONEDA', 'FECHA', 'CONCEPTO', 'TIPO', 'MONTO', 'CATEGORIA', 'CONFIANZA', 'ALTERNATIVA',
            'REVISAR', 'ORIGEN', 'NOTA', 'Nº OPERACION', 'CH/Nº', 'FILA EN LIBRO', 'EXCLUIR']
    wm.append(cols)
    for c in wm[1]:
        c.font, c.fill = B, AZUL
    orden_hojas = {h: i for i, h in enumerate(cuentas.hoja)}
    mv = mov.assign(_o=mov.hoja.map(orden_hojas)).sort_values(['_o', 'fecha', 'fila_origen'])
    for _, r in mv.iterrows():
        nota = r.get('aviso', '') or ''
        if r.get('itf_misma_fila', 0) == 1:
            nota = (nota + ' ITF que venía en la misma fila de: ' + str(r.get('concepto_padre', ''))).strip()
        wm.append([r.hoja, r.moneda, r.fecha, r.concepto, r.tipo, r.monto, r.categoria, r.confianza,
                   r.alternativa, 'SI' if r.revisar else '', r.origen, nota,
                   r.operacion if pd.notna(r.operacion) else None, r.cheque if pd.notna(r.cheque) else None,
                   int(r.fila_origen), SI if r.excluir else None])
        if r.excluir:
            for c in wm[wm.max_row]:
                c.font = TACHADO
        elif r.revisar:
            for c in wm[wm.max_row]:
                c.fill = AMARILLO
    for row in wm.iter_rows(min_row=2, min_col=3, max_col=3):
        row[0].number_format = 'DD/MM/YYYY'
    for row in wm.iter_rows(min_row=2, min_col=6, max_col=6):
        row[0].number_format = NUM
    for row in wm.iter_rows(min_row=2, min_col=8, max_col=8):
        row[0].number_format = '0%'
    for col, w in zip('ABCDEFGHIJKLMNOP', [16, 7, 11, 42, 9, 14, 30, 10, 28, 8, 10, 40, 14, 8, 8, 9], strict=True):
        wm.column_dimensions[col].width = w
    wm.freeze_panes = 'A2'
    wm.auto_filter.ref = f'A1:P{wm.max_row}'
    # lista desplegable de categorías
    wl = wb.create_sheet('LISTAS')
    cats = sorted({c for _, c in secs})
    for i, c in enumerate(cats, 1):
        wl.cell(i, 1, c)
    wl.sheet_state = 'hidden'
    dv = DataValidation(type='list', formula1=f'=LISTAS!$A$1:$A${len(cats)}', allow_blank=False,
                        showErrorMessage=False)
    wm.add_data_validation(dv)
    dv.add(f'G2:G{max(wm.max_row, 2)}')
    dv_si = DataValidation(type='list', formula1=f'"{SI}"', allow_blank=True)
    wm.add_data_validation(dv_si)
    dv_si.add(f'P2:P{max(wm.max_row, 2)}')

    # ---------- una hoja por cuenta, agrupada como sus RESUMEN FLUJO ----------
    por_operacion = secciones_por_operacion()
    for _, cta in cuentas.iterrows():
        m = mov[mov.hoja == cta.hoja]
        if m.empty:
            continue
        wc = wb.create_sheet(cta.hoja[:31])
        wc['A1'] = empresa
        wc['A2'] = cta.cuenta or cta.hoja
        wc['A3'] = f'{MESES[mes]} {anio} – {cta.moneda}'
        for a in ('A1', 'A2', 'A3'):
            wc[a].font = B
        wc['C5'], wc['C6'] = 'SALDO INICIAL', 'SALDO FINAL'
        wc['D5'] = cta.saldo_inicial
        cabecera = {1: 'FECHA', 2: 'CONCEPTO', 3: 'DEBE', 4: 'HABER', 6: 'CONF.', 7: 'Nº OPERACION',
                    COL_CATEGORIA: 'CATEGORIA', COL_EXCLUIR: 'EXCLUIR', COL_FILA: 'FILA EN LIBRO',
                    COL_CAT_ORIGINAL: 'CATEGORIA ORIGINAL', COL_EXC_ORIGINAL: 'EXCLUIR ORIGINAL'}
        for col, texto in cabecera.items():
            c = wc.cell(FILA_CABECERA, col, texto)
            c.font, c.fill = B, AZUL
        wc['H6'] = 'Cambia la CATEGORIA o pon SI en EXCLUIR, y regenera para ver la fila en su sección.'
        wc['H6'].font = Font(italic=True, color='666666')
        f = FILA_CABECERA + 2
        filas_debe, filas_haber = [], []
        vigentes, excluidos = m[~m.excluir], m[m.excluir]
        for tipo_sec, cat in secs:
            s = vigentes[(vigentes.categoria == cat) & (vigentes.tipo_seccion == tipo_sec)]
            if cat in por_operacion:  # overnight, BCR, cambio de moneda...: por tipo y luego por fecha
                s = s.assign(_op=s.concepto.map(tipo_operacion)).sort_values(['_op', 'fecha', 'fila_origen'])
            else:
                s = s.sort_values(['fecha', 'fila_origen'])
            wc.cell(f, 1, cat).font = B
            wc.cell(f, 1).fill = GRIS
            f += 1
            ini = f
            for _, r in s.iterrows():
                _fila_de_cuenta(wc, f, r)
                f += 1
            c = wc.cell(f, 5, f'=SUM(C{ini}:D{f - 1})' if f > ini else 0)
            c.number_format, c.font, c.border = NUM, B, LINEA
            if f > ini:
                filas_debe.append(f'C{ini}:C{f - 1}')
                filas_haber.append(f'D{ini}:D{f - 1}')
            f += 2
        wc.cell(f, 2, 'TOTALES').font = B
        wc.cell(f, 3, '=' + ('+'.join(f'SUM({x})' for x in filas_debe) or '0')).number_format = NUM
        wc.cell(f, 4, '=' + ('+'.join(f'SUM({x})' for x in filas_haber) or '0')).number_format = NUM
        wc.cell(f, 3).font = wc.cell(f, 4).font = B
        wc['D6'] = f'=D5+C{f}-D{f}'
        if not excluidos.empty:
            f += 3
            wc.cell(f, 1, 'EXCLUIDOS: no entran al flujo ni a los totales. Borra el SI para que vuelvan.').font = \
                Font(bold=True, color='C00000')
            f += 1
            for _, r in excluidos.sort_values(['fecha', 'fila_origen']).iterrows():
                _fila_de_cuenta(wc, f, r)
                f += 1
            wc['G6'] = 'La diferencia con el libro son los excluidos.'
            wc['G6'].font = Font(italic=True, color='C00000')
        wc['E6'] = cta.saldo_final
        wc['F6'] = '=ROUND(D6-E6,2)'
        wc['E5'] = 'según libro →'
        wc['E5'].font = Font(italic=True, color='666666')
        for a in ('D5', 'D6', 'E6', 'F6'):
            wc[a].number_format = NUM
        ultima = max(f, FILA_CABECERA + 2)
        dv_cat = DataValidation(type='list', formula1=f'=LISTAS!$A$1:$A${len(cats)}', allow_blank=True,
                                showErrorMessage=False)
        dv_exc = DataValidation(type='list', formula1=f'"{SI}"', allow_blank=True)
        wc.add_data_validation(dv_cat)
        wc.add_data_validation(dv_exc)
        letra = get_column_letter
        dv_cat.add(f'{letra(COL_CATEGORIA)}{FILA_CABECERA + 1}:{letra(COL_CATEGORIA)}{ultima}')
        dv_exc.add(f'{letra(COL_EXCLUIR)}{FILA_CABECERA + 1}:{letra(COL_EXCLUIR)}{ultima}')
        wc.column_dimensions['A'].width = 12
        wc.column_dimensions['B'].width = 44
        for col in 'CDE':
            wc.column_dimensions[col].width = 15
        wc.column_dimensions['G'].width = 14
        wc.column_dimensions[letra(COL_CATEGORIA)].width = 30
        wc.column_dimensions[letra(COL_EXCLUIR)].width = 9
        wc.column_dimensions[letra(COL_FILA)].width = 8
        for col in (COL_CAT_ORIGINAL, COL_EXC_ORIGINAL):  # copia de cómo se generó: delata lo que se corrigió aquí
            wc.column_dimensions[letra(col)].hidden = True
        wc.freeze_panes = 'A8'
    wb.move_sheet('MOVIMIENTOS', offset=-(len(wb.sheetnames) - 2))
    if overnights is not None and not overnights.empty:
        # el armado los necesita: el cargo de un overnight puede estar en otro mes
        wo = wb.create_sheet('OVERNIGHTS')
        wo.append(list(overnights.columns))
        for fila in overnights.itertuples(index=False):
            wo.append(list(fila))
        wo.sheet_state = 'hidden'
    wb.save(ruta)
    return mov
