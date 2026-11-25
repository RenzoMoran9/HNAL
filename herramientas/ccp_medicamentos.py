#!/usr/bin/env python3
"""Cuadro comparativo de MEDICAMENTOS (el "CCP" de Farmacia) sobre el modelo
plantilla/CCP_MEDICAMENTOS_MODELO.xlsx, con los ítems y postores que hagan falta.

    python herramientas/ccp_medicamentos.py datos.json salida.xlsx

Forma del JSON: herramientas/ccp_medicamentos_ejemplo.json.
- Las filas de "SI" (se dedica, participó, cumple, se tomó en cuenta) se dejan en
  SI para todos los postores, como en el modelo.
- Valor estimado de cada ítem = la cotización más baja de ese ítem (puede ser un
  postor distinto por ítem). "ganadores": [índices] en el JSON lo fuerza.
- Un precio vacío/null = ese postor no cotizó ese ítem: su casilla queda en blanco.
- Más de 8 postores: el cuadro se ensancha con bloques iguales al 8.º.
"""
import json
import sys
from copy import copy
from datetime import datetime
from pathlib import Path

import openpyxl
from openpyxl.utils import get_column_letter as L

RAIZ = Path(__file__).resolve().parent.parent
MODELO = RAIZ / 'plantilla' / 'CCP_MEDICAMENTOS_MODELO.xlsx'

FILA_ITEM = 14          # única fila de ítem del modelo
PIE_INI = 15            # desde aquí todo se corre si hay más ítems
COL0 = 5                # E: primer bloque de postor (PU, PT, MARCA)
BLOQUES_MODELO = 8      # el modelo trae 8 postores (E..AB)


def num(v):
    if v is None:
        return None
    t = str(v).strip().replace('S/', '').replace(',', '')
    if not t:
        return None
    try:
        return float(t)
    except ValueError:
        return None


def fecha(v):
    if not v:
        return None
    for f in ('%d/%m/%Y', '%Y-%m-%d', '%d/%m/%y'):
        try:
            return datetime.strptime(str(v).strip(), f)
        except ValueError:
            pass
    return str(v)


def copiar_estilo(src, dst):
    if src.has_style:
        dst.font = copy(src.font)
        dst.border = copy(src.border)
        dst.fill = copy(src.fill)
        dst.number_format = src.number_format
        dst.protection = copy(src.protection)
        dst.alignment = copy(src.alignment)


def ampliar_postores(ws, D):
    """Más de 8 postores: agrega D columnas (bloques PU/PT/MARCA) después del
    8.º, con el formato de ese bloque, y corre el valor estimado (AC..AE)."""
    ULT = COL0 + 3 * BLOQUES_MODELO - 1          # AB = 28
    # el modelo define AF hasta la última columna de Excel: se deja en una sola
    for dim in list(ws.column_dimensions.values()):
        if dim.max and dim.min and dim.max > dim.min:
            dim.max = dim.min
    merges = list(ws.merged_cells.ranges)
    for m in merges:
        ws.unmerge_cells(str(m))
    anchos = {c: (ws.column_dimensions[L(c)].width, ws.column_dimensions[L(c)].hidden)
              for c in range(ULT + 1, ULT + 10)}
    ws.insert_cols(ULT + 1, D)
    for c, (w, h) in anchos.items():
        ws.column_dimensions[L(c + D)].width = w
        ws.column_dimensions[L(c + D)].hidden = h
    for k in range(D):
        src = ULT - 2 + (k % 3)                  # Z, AA, AB del 8.º bloque
        dst = ULT + 1 + k
        ws.column_dimensions[L(dst)].width = ws.column_dimensions[L(src)].width
        for r in range(1, ws.max_row + 1):
            copiar_estilo(ws.cell(r, src), ws.cell(r, dst))
            v = ws.cell(r, src).value
            if isinstance(v, str) and not v.startswith('='):
                ws.cell(r, dst).value = v        # rótulos (RUC:, PRECIO…, SI…)
    for m in merges:
        r1, c1, r2, c2 = m.min_row, m.min_col, m.max_row, m.max_col
        if c1 > ULT:                              # a la derecha: se corre
            c1, c2 = c1 + D, c2 + D
        elif c2 > ULT or (c2 == ULT and c1 < ULT - 2):   # atraviesa: se estira
            c2 += D
        elif c1 >= ULT - 2:                       # bloque 8.º: se repite
            for k in range(3, D + 1, 3):
                ws.merge_cells(start_row=r1, start_column=c1 + k, end_row=r2, end_column=c2 + k)
        ws.merge_cells(start_row=r1, start_column=c1, end_row=r2, end_column=c2)


def generar(d, salida):
    wb = openpyxl.load_workbook(MODELO)
    ws = wb.active
    wb._external_links = []          # el modelo traía vínculos a otro libro

    postores = d['postores']
    items = d['items']
    N, nI = len(postores), len(items)
    if N < 1 or nI < 1:
        raise SystemExit('Faltan postores o ítems.')
    NB = max(BLOQUES_MODELO, N)          # bloques de postor en el cuadro
    D = 3 * (NB - BLOQUES_MODELO)        # columnas que se agregan antes de AC
    if D:
        ampliar_postores(ws, D)
    cMet, cVU, cVE = 29 + D, 30 + D, 31 + D
    extra = nI - 1

    # ---- más ítems: correr el pie (valores, estilos, alturas y combinaciones)
    if extra:
        pie_merges = [m for m in list(ws.merged_cells.ranges) if m.min_row >= PIE_INI]
        for m in pie_merges:
            ws.unmerge_cells(str(m))
        alturas = {r: ws.row_dimensions[r].height for r in range(PIE_INI, ws.max_row + 1)}
        ws.insert_rows(PIE_INI, extra)
        for r, h in alturas.items():
            ws.row_dimensions[r + extra].height = h
        for m in pie_merges:
            ws.merge_cells(start_row=m.min_row + extra, start_column=m.min_col,
                           end_row=m.max_row + extra, end_column=m.max_col)
        for k in range(1, nI):
            r = FILA_ITEM + k
            ws.row_dimensions[r].height = ws.row_dimensions[FILA_ITEM].height
            for c in range(1, cVE + 1):
                copiar_estilo(ws.cell(FILA_ITEM, c), ws.cell(r, c))
    F = lambda r: r + extra   # fila del pie ya corrida

    # ---- cabecera
    ws['A2'] = 'TIPO DE PROCESO DE SELECCIÓN: ' + d.get('tipo_proceso', 'CM')
    ws['A3'] = 'DENOMINACIÓN: ' + d['denominacion']
    ws['A4'] = 'AREA USUARIA: ' + d['area_usuaria']
    ws['A5'] = 'NOTA INFORMATIVA : ' + d['nota_informativa']

    # ---- postores (bloques de 3 columnas); los que sobran se ocultan
    for i in range(NB):
        b = COL0 + 3 * i
        if i < N:
            p = postores[i]
            ws.cell(8, b).value = p['nombre']
            ruc = str(p.get('ruc', '')).strip()
            ws.cell(9, b + 1).value = int(ruc) if ruc.isdigit() else ruc
            ws.cell(10, b + 1).value = p.get('contacto', '')
            tel = str(p.get('telefono', '')).strip()
            ws.cell(11, b + 1).value = int(tel) if tel.isdigit() and not tel.startswith('0') else tel
            ws.cell(12, b + 1).value = p.get('email', '')
            ws.cell(F(15), b).value = p.get('vigencia', 'SEGÚN COTIZACION')
            ws.cell(F(16), b).value = p.get('plazo', '5 DIAS CALENDARIOS')
            ws.cell(F(17), b).value = p.get('forma_pago', 'CREDITO COMERCIAL')
            ws.cell(F(18), b).value = 'SOLES'
            ws.cell(F(19), b).value = fecha(p.get('fecha_solicitud'))
            ws.cell(F(20), b).value = p.get('veces', 1)
            ws.cell(F(21), b).value = fecha(p.get('fecha_recepcion'))
            for r in (22, 23, 24, 25):          # los SI no se tocan
                ws.cell(F(r), b).value = 'SI'
        else:
            for r in list(range(8, 14)) + [F(x) for x in range(15, 26)]:
                for c in (b, b + 1, b + 2):
                    try:
                        ws.cell(r, c).value = None
                    except AttributeError:      # celda dentro de una combinación
                        pass
            for c in (b, b + 1, b + 2):
                ws.column_dimensions[L(c)].hidden = True

    # ---- ítems
    ganadores = d.get('ganadores')
    for k, it in enumerate(items):
        r = FILA_ITEM + k
        ws.cell(r, 1).value = k + 1
        ws.cell(r, 2).value = it['descripcion']
        ws.cell(r, 3).value = it.get('unidad', 'UNIDAD')
        cant = num(it['cantidad'])
        ws.cell(r, 4).value = int(cant) if cant and cant.is_integer() else cant
        mejor, gmin = None, None
        for i in range(NB):
            b = COL0 + 3 * i
            pu = num(it['precios'][i]) if i < N and i < len(it['precios']) else None
            if i < N and pu is not None:
                ws.cell(r, b).value = pu
                ws.cell(r, b + 1).value = '=%s%d*D%d' % (L(b), r, r)
                ws.cell(r, b + 2).value = (it.get('marcas') or [''] * N)[i]
                if gmin is None or pu < gmin:
                    gmin, mejor = pu, i
            elif i < N:                       # no cotizó este ítem: en blanco
                for c in (b, b + 1, b + 2):
                    ws.cell(r, c).value = None
            else:
                for c in (b, b + 1, b + 2):
                    ws.cell(r, c).value = None
        g = ganadores[k] if ganadores else mejor
        bg = COL0 + 3 * g
        ws.cell(r, cMet).value = ('SE TOMO COMO V.E. LA COTIZACION (%02d) DE LA FUENTE 1: '
                                  'COTIZACIONES ACTUALIZADAS' % (g + 1))
        ws.cell(r, cVU).value = '=%s%d' % (L(bg), r)
        ws.cell(r, cVE).value = '=D%d*%s%d' % (r, L(cVU), r)
        it['_ganador'] = g

    ultima = FILA_ITEM + nI - 1
    ws.cell(F(15), cVE).value = '=SUM(%s%d:%s%d)' % (L(cVE), FILA_ITEM, L(cVE), ultima)

    # ---- pie
    nombres = ', '.join(it['descripcion'] for it in items)
    ws.cell(F(26), 1).value = (
        'El cumplimiento de la ee.tt fueron evaluados por el area usuaria mediante FORMATO DE '
        'VALIDACION DE PROPUESTAS ECONOMICAS EN CUMPLIMIENTO DE LAS EE.TT , el cual se adjunta al '
        'presente expediente . Considerar de las EE.TT .\n'
        '-SEGUN NOTA INFORMATIVA : ' + d['nota_informativa'] + '\n'
        '-CUADRO DE VALIDACION DE ESPECIFICACIONES TECNICAS PARA LA ADQUISICION DE PRODUCTOS '
        + d.get('validacion', nombres))
    if nI > 1:
        ws.row_dimensions[F(26)].height = max(ws.row_dimensions[F(26)].height or 0, 69.75 + 13 * (nI - 1))

    # impresión: todo el cuadro en una hoja apaisada (A3 si pasa de 8 postores)
    ws.print_area = 'A1:%s%d' % (L(cVE), F(26))
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.paperSize = 8 if NB > BLOQUES_MODELO else 9
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.page_setup.scale = None
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_options.horizontalCentered = True

    wb.save(salida)
    for k, it in enumerate(items):
        g = it['_ganador']
        print('Ítem %d: %s → %s (S/ %s)' % (k + 1, it['descripcion'], postores[g]['nombre'],
                                           num(it['precios'][g])))


if __name__ == '__main__':
    if len(sys.argv) < 3:
        raise SystemExit(__doc__)
    generar(json.load(open(sys.argv[1], encoding='utf8')), sys.argv[2])
