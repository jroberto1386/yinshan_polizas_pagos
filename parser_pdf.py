# ============================================================
# parser_pdf.py — v3.1
# GBC Business Consulting SC — Yinshan SA de CV
#
# Lógica cargo/abono:
#   - Códigos SIEMPRE CARGO: AP5, T17, R01, AP1, AP2, W83-86, S39, S40, X01, P31, P14, N06*
#   - Códigos SIEMPRE ABONO: T22, T20, W02, C07, W42 (traspasos internos)
#   - N06: posición espacial del monto (< 73 = cargo, >= 73 = abono)
# ============================================================

import re
import io
from datetime import datetime

MESES = {
    'ENE':1,'FEB':2,'MAR':3,'ABR':4,'MAY':5,'JUN':6,
    'JUL':7,'AGO':8,'SEP':9,'OCT':10,'NOV':11,'DIC':12,
}

# Códigos con naturaleza fija
CODIGOS_CARGO = {
    'AP5','T17','R01','AP1','AP2',
    'W83','W84','W85','W86','S39','S40',
    'X01','P31','P14',
}
CODIGOS_ABONO = {'T22','T20','W02','C07','W42'}
# N06 se discrimina por posición espacial
UMBRAL_ABONO_N06 = 73

PATRON_FOLIO = re.compile(r'YINSHAN\s+((?:ELE|ALD|EDM|SCAR)\w+)')
PATRON_CIE   = re.compile(r'CIE:(\d+)')
PATRON_MOV   = re.compile(r'^\s*(\d{2})/([A-Z]{3})\s+(\d{2})/[A-Z]{3}\s+(\w+)\s+(.*)')
PATRON_MONTO = re.compile(r'([\d,]+\.\d{2})')


def _parsear_monto(texto):
    m = PATRON_MONTO.search(texto)
    return round(float(m.group(1).replace(',','')), 2) if m else None


def _pos_monto(linea):
    m = PATRON_MONTO.search(linea)
    return m.start() if m else -1


def _limpiar_lineas(texto):
    out = []
    for l in texto.split('\n'):
        l = l.replace('\f','')
        if re.search(r'MAESTRA PYME BBVA|PAGINA \d+|No\. Cuenta|No\. Cliente|'
                     r'FECHA.*SALDO|OPER LIQ.*COD', l):
            continue
        out.append(l)
    return out


def _extraer_totales_encabezado(texto):
    t = {'saldo_inicial':None,'saldo_final':None,
         'depositos_n':None,'depositos_monto':None,
         'retiros_n':None,'retiros_monto':None}

    m = re.search(r'Dep[oó]sitos\s*/\s*Abonos\s*\(\+\)\s+(\d+)\s+([\d,]+\.\d{2})', texto)
    if m:
        t['depositos_n']     = int(m.group(1))
        t['depositos_monto'] = float(m.group(2).replace(',',''))

    m = re.search(r'Retiros\s*/\s*Cargos\s*\(-\)\s+(\d+)\s+([\d,]+\.\d{2})', texto)
    if m:
        t['retiros_n']     = int(m.group(1))
        t['retiros_monto'] = float(m.group(2).replace(',',''))

    m = re.search(r'Saldo de Liquidaci[oó]n Inicial\s+([\d,]+\.\d{2})', texto)
    if m:
        t['saldo_inicial'] = float(m.group(1).replace(',',''))

    m = re.search(r'Saldo Final\s*\(\+\)\s+([\d,]+\.\d{2})', texto)
    if m:
        t['saldo_final'] = float(m.group(1).replace(',',''))

    return t


def parsear_bbva_pdf(archivo_pdf):
    import subprocess, tempfile, os

    if isinstance(archivo_pdf, (bytes, io.IOBase)):
        with tempfile.NamedTemporaryFile(suffix='.pdf', delete=False) as tmp:
            if isinstance(archivo_pdf, bytes):
                tmp.write(archivo_pdf)
            else:
                tmp.write(archivo_pdf.read())
            tmp_path = tmp.name
    else:
        tmp_path = archivo_pdf
        archivo_pdf = None

    try:
        result = subprocess.run(
            ['pdftotext','-layout', tmp_path, '-'],
            capture_output=True, text=True, timeout=120
        )
        texto = result.stdout
    finally:
        if archivo_pdf is not None:
            os.unlink(tmp_path)

    lineas = _limpiar_lineas(texto)
    totales_enc = _extraer_totales_encabezado(texto)

    año = datetime.today().year
    m_año = re.search(r'DEL\s+\d+/\d+/(\d{4})', texto)
    if m_año:
        año = int(m_año.group(1))

    def _sig(i, n=1):
        count, j = 0, i+1
        while j < len(lineas):
            l = lineas[j].strip()
            if l:
                count += 1
                if count == n:
                    return l
            j += 1
        return ''

    def _es_mov(l):
        return bool(PATRON_MOV.match(l))

    movimientos = []

    for i, linea in enumerate(lineas):
        m = PATRON_MOV.match(linea)
        if not m:
            continue

        dia_op = int(m.group(1))
        mes_op = MESES.get(m.group(2).upper(), 1)
        cod    = m.group(4).strip()
        resto  = m.group(5).strip()

        try:
            fecha = datetime(año, mes_op, dia_op)
        except ValueError:
            fecha = datetime(año, mes_op, 1)

        monto       = _parsear_monto(resto)
        descripcion = re.sub(r'\s*[\d,]+\.\d{2}.*$','', resto).strip()

        sig1 = _sig(i, 1)
        sig2 = _sig(i, 2)

        # ── Cargo o Abono ─────────────────────────────────────
        if cod in CODIGOS_CARGO:
            es_abono = False
        elif cod in CODIGOS_ABONO:
            es_abono = True
        elif cod == 'N06':
            # Abono solo si la línea siguiente contiene "devolucion"
            es_abono = 'devolucion' in sig1.lower()
        else:
            # Códigos desconocidos: usar posición como fallback
            es_abono = (_pos_monto(linea) >= UMBRAL_ABONO_N06)

        # ── Folio (regla estricta: solo línea +1) ─────────────
        folio = None
        cie_id = None
        beneficiario = None

        fm1 = PATRON_FOLIO.search(sig1)
        if fm1 and not _es_mov(sig1):
            folio = fm1.group(1)
        if not folio:
            fm_r = PATRON_FOLIO.search(resto)
            if fm_r:
                folio = fm_r.group(1)
        if not folio:
            cm = PATRON_CIE.search(sig1 + ' ' + sig2)
            if cm:
                cie_id = cm.group(1)

        for sig in [sig2, sig1]:
            if sig and not _es_mov(sig) \
               and not PATRON_FOLIO.search(sig) \
               and not PATRON_CIE.search(sig) \
               and re.match(r'[A-ZÁÉÍÓÚÑ\s]{5,}', sig) \
               and not re.search(r'APIC|REF:|YINSHAN|Ref\.|0260', sig):
                beneficiario = sig[:60]
                break

        # ── Clasificar tipo ───────────────────────────────────
        if es_abono:
            if cod == 'T22':
                tipo = 'DEVOLUCION_FOLIO' if folio else 'DEVOLUCION_SIN_FOLIO'
            elif cod == 'N06' and 'devolucion' in (descripcion+sig1+sig2).lower():
                tipo = 'DEVOLUCION_SIN_FOLIO'
            elif cod == 'W42':
                tipo = 'TRASPASO'
            else:
                tipo = 'INGRESO_OTRO'
        else:
            if folio:
                tipo = 'PROVEEDOR'
            elif cie_id:
                tipo = 'CIE'
            elif cod == 'R01' or 'NOMINA' in descripcion.upper():
                tipo = 'NOMINA'
            elif cod == 'W42' or 'TRASPASO' in descripcion.upper():
                tipo = 'TRASPASO'
            elif cod in ('AP1','AP2','W83','W84','W85','W86','S39','S40'):
                tipo = 'COMISION_BANCO'
            elif cod == 'X01':
                tipo = 'IMSS_AFORE'
            elif cod == 'P31':
                tipo = 'ARRENDAMIENTO'
            else:
                tipo = 'OTRO'

        movimientos.append({
            'fecha':        fecha,
            'fecha_str':    fecha.strftime('%d/%m/%Y'),
            'cod':          cod,
            'descripcion':  descripcion,
            'folio':        folio,
            'cie_id':       cie_id,
            'beneficiario': beneficiario or '',
            'monto':        monto,
            'es_abono':     es_abono,
            'tipo':         tipo,
        })

    # ── Resumen ───────────────────────────────────────────────
    from collections import Counter
    cnt = Counter(m['tipo'] for m in movimientos)

    total_cargos = sum(m['monto'] or 0 for m in movimientos if not m['es_abono'])
    total_abonos = sum(m['monto'] or 0 for m in movimientos if m['es_abono'])

    resumen = {
        'total':                len(movimientos),
        'proveedores':          cnt['PROVEEDOR'],
        'cie':                  cnt['CIE'],
        'nomina':               cnt['NOMINA'],
        'comision_banco':       cnt['COMISION_BANCO'],
        'traspaso':             cnt['TRASPASO'],
        'imss_afore':           cnt['IMSS_AFORE'],
        'arrendamiento':        cnt['ARRENDAMIENTO'],
        'otro':                 cnt['OTRO'],
        'devolucion_folio':     cnt['DEVOLUCION_FOLIO'],
        'devolucion_sin_folio': cnt['DEVOLUCION_SIN_FOLIO'],
        'ingreso_otro':         cnt['INGRESO_OTRO'],
        'total_cargos_calc':    round(total_cargos, 2),
        'total_abonos_calc':    round(total_abonos, 2),
        **totales_enc,
    }

    return movimientos, resumen
