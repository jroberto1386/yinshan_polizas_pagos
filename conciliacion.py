# ============================================================
# conciliacion.py — v4.0
# GBC Business Consulting SC — Yinshan SA de CV
#
# Hojas del Excel de salida:
#   1. Resumen            — cuadro ejecutivo con amarre vs encabezado banco
#   2. Conciliación Egresos — cargos (proveedores) conciliados
#   3. Conciliación Ingresos — devoluciones T22 y N06 referenciadas
#   4. Sin match banco    — cargos sin CFDI en el reporte
#   5. Sin mov. bancario  — CFDI sin cargo en el banco
#   6. Otros Egresos      — nómina, CIE, comisiones, IMSS, otros cargos
#   7. Otros Ingresos     — traspasos, depósitos, devoluciones sin folio
#   8. Pend Prox Mes      — base rodante: reporte acumulado sin conciliados
# ============================================================

import io
from datetime import datetime
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from parser_pdf import parsear_bbva_pdf


# ============================================================
# PARSER REPORTE YINSHAN
# ============================================================

def parsear_reporte_yinshan(archivo_xlsx):
    wb = load_workbook(archivo_xlsx, read_only=True)
    hoja = 'Worksheet' if 'Worksheet' in wb.sheetnames else wb.sheetnames[0]
    ws = wb[hoja]

    IDX = {
        'folio': 13, 'rfc': 25, 'proveedor': 23,
        'total': 40, 'iva': 41, 'pct_iva': 42, 'subtotal': 43,
        'tasa_isr': 44, 'isr': 45, 'uuid': 68,
        'fecha_pago': 2, 'concepto': 61, 'banco': 34, 'clabe': 35,
    }

    def _f(v):
        try: return round(float(v), 2)
        except: return 0.0

    def _s(v):
        s = str(v).strip() if v is not None else ''
        return '' if s in ('None','nan') else s

    registros = {}
    for row in ws.iter_rows(min_row=2, values_only=True):
        folio = _s(row[IDX['folio']])
        if not folio:
            continue
        tasa_iva = 8.0 if '8' in _s(row[IDX['pct_iva']]) else 16.0
        registros[folio] = {
            'rfc':        _s(row[IDX['rfc']]),
            'proveedor':  _s(row[IDX['proveedor']]),
            'total':      _f(row[IDX['total']]),
            'subtotal':   _f(row[IDX['subtotal']]),
            'iva':        _f(row[IDX['iva']]),
            'tasa_iva':   tasa_iva,
            'isr':        _f(row[IDX['isr']]),
            'uuid':       _s(row[IDX['uuid']]),
            'fecha_pago': _s(row[IDX['fecha_pago']]),
            'concepto':   _s(row[IDX['concepto']]),
            'banco':      _s(row[IDX['banco']]),
            'clabe':      _s(row[IDX['clabe']]),
        }
    wb.close()
    return registros


# ============================================================
# MATCHING — solo P1 (folio exacto + monto)
# ============================================================

def _matching(movs_prov, reporte, tol=2.0):
    usados = set()
    conciliados = []
    solo_banco  = []

    for mov in movs_prov:
        folio = mov['folio']
        monto = round(mov['monto'] or 0, 2)
        if folio in reporte and abs(monto - reporte[folio]['total']) <= tol:
            usados.add(folio)
            conciliados.append({
                **mov, **reporte[folio],
                'folio': folio, 'folio_ref': folio,
                'diferencia': round(monto - reporte[folio]['total'], 2),
                'metodo': 'P1-Folio+Monto',
            })
        else:
            nota = ('Sin match — revisar con reporte acumulado'
                    if monto < 500_000 else 'Traspaso entre cuentas')
            solo_banco.append({**mov, 'nota': nota})

    return conciliados, solo_banco, usados


# ============================================================
# ESTILOS
# ============================================================

def _e():
    return {
        'hdr':    Font(bold=True, color='FFFFFF', size=10),
        'titulo': Font(bold=True, size=12),
        'bold':   Font(bold=True, size=10),
        'normal': Font(size=10),
        'azul':    PatternFill('solid', fgColor='1A3A6B'),
        'verde':   PatternFill('solid', fgColor='1E7E34'),
        'rojo':    PatternFill('solid', fgColor='C0392B'),
        'naranja': PatternFill('solid', fgColor='D35400'),
        'morado':  PatternFill('solid', fgColor='6C3483'),
        'gris':    PatternFill('solid', fgColor='D6DCE4'),
        'teal':    PatternFill('solid', fgColor='117A65'),
        'v_claro': PatternFill('solid', fgColor='D5F5E3'),
        'r_claro': PatternFill('solid', fgColor='FADBD8'),
        'azul_cl': PatternFill('solid', fgColor='EBF5FB'),
        'lila_cl': PatternFill('solid', fgColor='F4ECF7'),
        'amarillo':PatternFill('solid', fgColor='FEF9E7'),
        'centro':  Alignment(horizontal='center', vertical='center'),
        'derecha': Alignment(horizontal='right',  vertical='center'),
        'izq':     Alignment(horizontal='left',   vertical='center'),
    }


def _borde():
    s = Side(style='thin', color='CCCCCC')
    return Border(left=s, right=s, top=s, bottom=s)


def _hdr(ws, fila, headers, fills, e):
    for j, (h, f) in enumerate(zip(headers, fills), 1):
        c = ws.cell(fila, j, h)
        c.font = e['hdr']; c.fill = f
        c.alignment = e['centro']; c.border = _borde()


def _celda(ws, i, j, v, fill, e, fmt=None):
    c = ws.cell(i, j, v)
    c.fill = fill; c.border = _borde(); c.font = e['normal']
    if isinstance(v, datetime):
        c.number_format = 'dd/mm/yyyy'; c.alignment = e['centro']
    elif fmt == 'pesos':
        c.number_format = '#,##0.00'; c.alignment = e['derecha']
    elif fmt == 'centro':
        c.alignment = e['centro']
    else:
        c.alignment = e['izq']


# ============================================================
# GENERADOR PRINCIPAL
# ============================================================

def generar_conciliacion(archivo_pdf, archivo_reporte, archivo_reporte_orig=None):

    movs_banco, resumen_banco = parsear_bbva_pdf(archivo_pdf)
    reporte = parsear_reporte_yinshan(archivo_reporte)

    # Separar por tipo
    movs_prov     = [m for m in movs_banco if m['tipo'] == 'PROVEEDOR']
    movs_dev_f    = [m for m in movs_banco if m['tipo'] == 'DEVOLUCION_FOLIO']
    movs_dev_sf   = [m for m in movs_banco if m['tipo'] == 'DEVOLUCION_SIN_FOLIO']
    movs_otros_eg = [m for m in movs_banco if m['tipo'] in
                     ('CIE','NOMINA','COMISION_BANCO','IMSS_AFORE','ARRENDAMIENTO','OTRO')
                     and not m['es_abono']]
    movs_otros_in = [m for m in movs_banco if m['tipo'] in ('INGRESO_OTRO','TRASPASO')]

    # Matching egresos
    conciliados, solo_banco, usados = _matching(movs_prov, reporte)

    # Conciliación ingresos: devoluciones con folio vs egreso original
    devol_concil = []
    devol_sin_match = []
    for mov in movs_dev_f:
        folio = mov['folio']
        egreso_orig = next((r for r in conciliados if r['folio'] == folio), None)
        if egreso_orig:
            devol_concil.append({**mov,
                'rfc':      egreso_orig['rfc'],
                'proveedor':egreso_orig['proveedor'],
                'uuid':     egreso_orig['uuid'],
                'nota':     f"Reversa de egreso conciliado — {egreso_orig['descripcion'][:40]}",
            })
        else:
            devol_concil.append({**mov,
                'rfc': '', 'proveedor': '', 'uuid': '',
                'nota': 'Devolución — egreso original no encontrado en conciliación',
            })

    # Reporte sin banco
    solo_reporte = [
        {'folio': f, **d}
        for f, d in sorted(reporte.items(), key=lambda x: x[0])
        if f not in usados
    ]

    # Estadísticas
    stats = {
        'movimientos_banco':    len(movs_banco),
        'proveedores_banco':    len(movs_prov),
        'registros_reporte':    len(reporte),
        'conciliados':          len(conciliados),
        'solo_banco':           len(solo_banco),
        'solo_reporte':         len(solo_reporte),
        'devol_folio':          len(movs_dev_f),
        'devol_sin_folio':      len(movs_dev_sf),
        'otros_egresos':        len(movs_otros_eg),
        'otros_ingresos':       len(movs_otros_in),
        'pct_match':            round(len(conciliados)/max(len(movs_prov),1)*100,1),
        'total_concil_banco':   round(sum(r['monto'] or 0 for r in conciliados),2),
        'total_concil_cfdi':    round(sum(r['total'] for r in conciliados),2),
        'total_solo_banco':     round(sum(m['monto'] or 0 for m in solo_banco),2),
        'total_solo_rep':       round(sum(r['total'] for r in solo_reporte),2),
        'total_devol':          round(sum(m['monto'] or 0 for m in movs_dev_f+movs_dev_sf),2),
        'resumen_banco':        resumen_banco,
        'por_metodo':           {'P1': len(conciliados)},
    }

    wb = Workbook()
    e  = _e()

    # =========================================================
    # HOJA 1: RESUMEN
    # =========================================================
    ws1 = wb.active
    ws1.title = 'Resumen'
    ws1.sheet_view.showGridLines = False
    ws1.column_dimensions['A'].width = 42
    ws1.column_dimensions['B'].width = 22

    def sec(ws, f, titulo, fill):
        c = ws.cell(f, 1, titulo)
        c.font = e['hdr']; c.fill = fill; c.alignment = e['izq']
        ws.merge_cells(f'A{f}:B{f}')
        ws.row_dimensions[f].height = 22
        return f + 1

    def dato(ws, f, lbl, val, fmt='texto', bold_val=False):
        c1 = ws.cell(f, 1, lbl); c1.font = e['normal']; c1.alignment = e['izq']
        c2 = ws.cell(f, 2, val)
        c2.font = Font(bold=bold_val, size=10); c2.alignment = e['derecha']
        if fmt == 'pesos': c2.number_format = '"$"#,##0.00'
        elif fmt == 'int':  c2.number_format = '#,##0'
        ws.row_dimensions[f].height = 18
        return f + 1

    rb = resumen_banco
    f = 2
    ws1.cell(f, 1, 'Conciliación BBVA vs Reporte Yinshan').font = e['titulo']
    ws1.cell(f+1, 1, f'Generado: {datetime.today().strftime("%d/%m/%Y %H:%M")}').font = Font(italic=True, size=9, color='888888')
    f += 3

    # Amarre con encabezado del banco
    f = sec(ws1, f, '  ESTADO DE CUENTA BBVA — AMARRE CON ENCABEZADO', e['azul'])
    f = dato(ws1, f, 'Saldo inicial', rb.get('saldo_inicial'), 'pesos')
    f = dato(ws1, f, f"Depósitos / Abonos (+)  n={rb.get('depositos_n',0)}", rb.get('depositos_monto'), 'pesos')
    f = dato(ws1, f, f"Retiros / Cargos (-)    n={rb.get('retiros_n',0)}", rb.get('retiros_monto'), 'pesos')
    f = dato(ws1, f, 'Saldo final', rb.get('saldo_final'), 'pesos')
    # Verificación
    saldo_calc = round((rb.get('saldo_inicial') or 0) + (rb.get('depositos_monto') or 0) - (rb.get('retiros_monto') or 0), 2)
    f = dato(ws1, f, 'Saldo calculado (inicial + depósitos - retiros)', saldo_calc, 'pesos')
    dif_saldo = round(saldo_calc - (rb.get('saldo_final') or 0), 2)
    f = dato(ws1, f, 'Diferencia (debe ser $0.00) ✅' if abs(dif_saldo)<0.01 else 'Diferencia ⚠️', dif_saldo, 'pesos')
    f += 1

    # Egresos
    f = sec(ws1, f, '  EGRESOS (RETIROS / CARGOS)', e['rojo'])
    f = dato(ws1, f, 'Total retiros banco (encabezado)', rb.get('retiros_monto'), 'pesos')
    f = dato(ws1, f, '  Proveedores conciliados', stats['total_concil_banco'], 'pesos')
    f = dato(ws1, f, '  Otros egresos (nómina, CIE, comisiones, etc.)',
             round(sum(m['monto'] or 0 for m in movs_otros_eg), 2), 'pesos')
    f = dato(ws1, f, '  Sin match banco',       stats['total_solo_banco'], 'pesos')
    eg_calc = round(stats['total_concil_banco'] +
                    sum(m['monto'] or 0 for m in movs_otros_eg) +
                    stats['total_solo_banco'], 2)
    f = dato(ws1, f, '  Subtotal calculado egresos', eg_calc, 'pesos')
    dif_eg = round(rb.get('retiros_monto',0) - eg_calc, 2)
    f = dato(ws1, f, '  Diferencia vs encabezado (no conciliado)', dif_eg, 'pesos',
             bold_val=(abs(dif_eg) < 1))
    f += 1

    # Ingresos
    f = sec(ws1, f, '  INGRESOS (DEPÓSITOS / ABONOS)', e['verde'])
    f = dato(ws1, f, 'Total depósitos banco (encabezado)', rb.get('depositos_monto'), 'pesos')
    f = dato(ws1, f, '  Devoluciones con folio (T22)',
             round(sum(m['monto'] or 0 for m in movs_dev_f), 2), 'pesos')
    f = dato(ws1, f, '  Devoluciones sin folio (N06/otros)',
             round(sum(m['monto'] or 0 for m in movs_dev_sf), 2), 'pesos')
    f = dato(ws1, f, '  Otros ingresos (SPEI recibido, traspasos, depósitos)',
             round(sum(m['monto'] or 0 for m in movs_otros_in), 2), 'pesos')
    in_calc = round(sum(m['monto'] or 0 for m in movs_dev_f+movs_dev_sf+movs_otros_in), 2)
    f = dato(ws1, f, '  Subtotal calculado ingresos', in_calc, 'pesos')
    dif_in = round(rb.get('depositos_monto',0) - in_calc, 2)
    f = dato(ws1, f, '  Diferencia vs encabezado', dif_in, 'pesos',
             bold_val=(abs(dif_in) < 1))
    f += 1

    # Conciliación proveedores
    f = sec(ws1, f, '  CONCILIACIÓN DE PROVEEDORES', e['teal'])
    f = dato(ws1, f, 'Registros en reporte acumulado', stats['registros_reporte'], 'int')
    f = dato(ws1, f, 'Conciliados (P1 Folio+Monto)',   stats['conciliados'], 'int')
    f = dato(ws1, f, '% match',                         stats['pct_match'])
    f = dato(ws1, f, 'Monto banco conciliado',           stats['total_concil_banco'], 'pesos')
    f = dato(ws1, f, 'Monto CFDI conciliado',            stats['total_concil_cfdi'], 'pesos')
    f = dato(ws1, f, 'Diferencia banco vs CFDI',
             round(stats['total_concil_banco']-stats['total_concil_cfdi'],2), 'pesos')
    f = dato(ws1, f, 'Solo banco (sin match)',           stats['solo_banco'], 'int')
    f = dato(ws1, f, 'Solo reporte (sin banco)',         stats['solo_reporte'], 'int')

    # =========================================================
    # HOJAS 2 y 3: CONCILIACIÓN EGRESOS e INGRESOS
    # =========================================================
    def _crear_hoja_concil(nombre, fill_hdr, fill_fila, datos, es_ingreso=False):
        ws = wb.create_sheet(nombre)
        hdrs = ['Folio CFDI', 'Ref. Banco', 'Fecha Banco', 'Cód.',
                'Descripción Banco', 'Monto Banco', 'RFC', 'Proveedor',
                'Total CFDI', 'SubTotal', 'IVA', '% IVA', 'ISR',
                'Diferencia', 'UUID']
        if es_ingreso:
            hdrs = ['Folio', 'Fecha', 'Cód.', 'Descripción', 'Monto Devuelto',
                    'RFC', 'Proveedor', 'UUID', 'Nota']
        anch = [14,14,13,6,32,14,16,35,14,14,12,8,10,12,38] if not es_ingreso else \
               [14,13,6,35,16,16,35,38,45]
        _hdr(ws, 1, hdrs, [fill_hdr]*len(hdrs), e)
        for j, w in enumerate(anch, 1):
            ws.column_dimensions[get_column_letter(j)].width = w
        ws.row_dimensions[1].height = 20
        ws.freeze_panes = 'A2'

        for i, row in enumerate(sorted(datos, key=lambda x: x['fecha'] or datetime.min), 2):
            if es_ingreso:
                vals = [row.get('folio',''), row['fecha'], row['cod'],
                        row['descripcion'], row['monto'],
                        row.get('rfc',''), row.get('proveedor',''),
                        row.get('uuid',''), row.get('nota','')]
            else:
                vals = [row['folio'], row.get('folio_ref', row['folio']),
                        row['fecha'], row['cod'], row['descripcion'],
                        row['monto'], row['rfc'], row['proveedor'],
                        row['total'], row['subtotal'], row['iva'],
                        f"{row['tasa_iva']:.0f}%", row['isr'],
                        row.get('diferencia',0), row['uuid']]
            for j, v in enumerate(vals, 1):
                pesos_cols = ([6,9,10,11,13,14] if not es_ingreso else [5])
                fmt = 'pesos' if j in pesos_cols else ('centro' if j in (1,2,4) else None)
                _celda(ws, i, j, v, fill_fila, e, fmt)
        return ws

    _crear_hoja_concil('Conciliación Egresos',  e['teal'],   e['v_claro'], conciliados)
    _crear_hoja_concil('Conciliación Ingresos', e['morado'], e['lila_cl'],
                       devol_concil + movs_dev_sf, es_ingreso=True)

    # =========================================================
    # HOJA 4: SIN MATCH BANCO
    # =========================================================
    ws4 = wb.create_sheet('Sin match banco')
    hdrs4 = ['Folio', 'Fecha', 'Cód.', 'Descripción', 'Monto', 'Nota']
    _hdr(ws4, 1, hdrs4, [e['naranja']]*6, e)
    for j, w in enumerate([14,13,6,35,14,35], 1):
        ws4.column_dimensions[get_column_letter(j)].width = w
    ws4.freeze_panes = 'A2'
    for i, row in enumerate(sorted(solo_banco, key=lambda x: x.get('fecha') or datetime.min), 2):
        vals = [row.get('folio',''), row.get('fecha'), row.get('cod',''),
                row.get('descripcion',''), row.get('monto'), row.get('nota','')]
        for j, v in enumerate(vals, 1):
            _celda(ws4, i, j, v, e['r_claro'], e, 'pesos' if j==5 else None)

    # =========================================================
    # HOJA 5: SIN MOV. BANCARIO
    # =========================================================
    ws5 = wb.create_sheet('Sin mov. bancario')
    hdrs5 = ['Folio','Fecha Pago Reporte','RFC','Proveedor',
             'Total CFDI','SubTotal','IVA','ISR','UUID','Nota']
    _hdr(ws5, 1, hdrs5, [e['rojo']]*10, e)
    for j, w in enumerate([14,18,16,35,14,14,12,10,38,35], 1):
        ws5.column_dimensions[get_column_letter(j)].width = w
    ws5.freeze_panes = 'A2'
    for i, row in enumerate(solo_reporte, 2):
        fp = row.get('fecha_pago','')
        fd = None
        for fmt in ('%Y-%m-%d','%d/%m/%Y'):
            try: fd = datetime.strptime(str(fp)[:10], fmt); break
            except: pass
        vals = [row['folio'], fd or fp, row['rfc'], row['proveedor'],
                row['total'], row['subtotal'], row['iva'], row['isr'],
                row['uuid'], 'En reporte sin cargo bancario en este período']
        for j, v in enumerate(vals, 1):
            _celda(ws5, i, j, v, e['r_claro'], e, 'pesos' if j in (5,6,7,8) else None)

    # =========================================================
    # HOJA 6: OTROS EGRESOS
    # =========================================================
    ws6 = wb.create_sheet('Otros Egresos')
    hdrs6 = ['Fecha','Cód.','Descripción','Monto','Tipo','CIE / Ref.','Beneficiario']
    _hdr(ws6, 1, hdrs6, [e['gris']]*7, e)
    for j, w in enumerate([13,6,35,14,20,20,35], 1):
        ws6.column_dimensions[get_column_letter(j)].width = w
    ws6.freeze_panes = 'A2'
    tipo_fill_eg = {
        'NOMINA':         e['v_claro'],
        'CIE':            e['amarillo'],
        'COMISION_BANCO': e['azul_cl'],
        'IMSS_AFORE':     PatternFill('solid', fgColor='FDEBD0'),
        'ARRENDAMIENTO':  PatternFill('solid', fgColor='F0E6FF'),
        'OTRO':           PatternFill('solid', fgColor='FDFEFE'),
    }
    for i, row in enumerate(sorted(movs_otros_eg, key=lambda x: x['fecha'] or datetime.min), 2):
        fl = tipo_fill_eg.get(row['tipo'], e['amarillo'])
        ref = row.get('cie_id') or ''
        vals = [row['fecha'], row['cod'], row['descripcion'],
                row['monto'], row['tipo'], ref, row.get('beneficiario','')]
        for j, v in enumerate(vals, 1):
            _celda(ws6, i, j, v, fl, e, 'pesos' if j==4 else None)

    # =========================================================
    # HOJA 7: OTROS INGRESOS
    # =========================================================
    ws7 = wb.create_sheet('Otros Ingresos')
    hdrs7 = ['Fecha','Cód.','Descripción','Monto','Tipo','Beneficiario / Referencia']
    _hdr(ws7, 1, hdrs7, [e['morado']]*6, e)
    for j, w in enumerate([13,6,35,14,16,40], 1):
        ws7.column_dimensions[get_column_letter(j)].width = w
    ws7.freeze_panes = 'A2'
    tipo_fill_in = {
        'TRASPASO':    PatternFill('solid', fgColor='F4ECF7'),
        'INGRESO_OTRO':e['azul_cl'],
    }
    for i, row in enumerate(sorted(movs_otros_in, key=lambda x: x['fecha'] or datetime.min), 2):
        fl = tipo_fill_in.get(row['tipo'], e['azul_cl'])
        ref = row.get('beneficiario','') or row.get('descripcion','')
        vals = [row['fecha'], row['cod'], row['descripcion'],
                row['monto'], row['tipo'], ref]
        for j, v in enumerate(vals, 1):
            _celda(ws7, i, j, v, fl, e, 'pesos' if j==4 else None)

    # =========================================================
    # HOJA 8: PEND PROX MES
    # =========================================================
    ws8 = wb.create_sheet('Pend Prox Mes')
    src = archivo_reporte_orig or archivo_reporte
    if hasattr(src, 'read'):
        src.seek(0)
    wb_src = load_workbook(src, read_only=True)
    hoja_src = 'Worksheet' if 'Worksheet' in wb_src.sheetnames else wb_src.sheetnames[0]
    ws_src = wb_src[hoja_src]

    src_hdrs = list(next(ws_src.iter_rows(min_row=1, max_row=1, values_only=True)))
    for j, h in enumerate(src_hdrs, 1):
        c = ws8.cell(1, j, h)
        c.font = e['hdr']; c.fill = e['teal']
        c.alignment = e['centro']; c.border = _borde()

    fila_ppm = 2
    for row in ws_src.iter_rows(min_row=2, values_only=True):
        folio = str(row[13]).strip() if row[13] else ''
        if folio not in usados:
            for j, v in enumerate(row, 1):
                c = ws8.cell(fila_ppm, j, v)
                c.font = e['normal']; c.border = _borde()
                c.alignment = e['izq']
            fila_ppm += 1

    wb_src.close()
    for col, w in [(14,14),(16,18),(24,30),(26,16),(41,12),(69,38)]:
        ws8.column_dimensions[get_column_letter(col)].width = w
    ws8.freeze_panes = 'A2'

    stats['pendientes_prox_mes'] = fila_ppm - 2

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output, stats
