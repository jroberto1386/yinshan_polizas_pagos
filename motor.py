# ============================================================
# motor.py — pagos_cfdi_app v2.0
# GBC Business Consulting SC — Yinshan SA de CV
#
# Input:
#   - Excel conciliación validado (hoja "Conciliación Egresos")
#   - Catálogo de proveedores CONTPAQi (.xls) — RFC → CodigoCuenta
#   - folio_inicial (int) — parámetro de entrada del usuario
#
# Output:
#   - Layout CONTPAQi .xlsx (hoja "Datos" + headers fijos filas 1–22)
#   - Hoja "Sin UUID" — conciliados sin UUID para revisión
#   - Hoja "Sin catálogo" — RFCs sin cuenta asignada
#   - Hoja "Resumen" — estadísticas de la corrida
#
# Reglas CONTPAQi aplicadas:
#   1. FECHAS: datetime con number_format = "yyyymmdd". Nunca strings.
#   2. ENTEROS: int() explícito en folio, TipoMovto, TipoPol.
#   3. Cuentas IVA bifurcadas: 16% → 118010001/119010001
#                               8% → 118010002/119010002
#   4. Referencia en M1 = "FACTURA " (literal, con espacio, como el modelo)
#   5. AD solo cuando UUID no está vacío.
# ============================================================

import io
from datetime import datetime
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font
import config


# ============================================================
# HEADERS DEL LAYOUT CONTPAQi (filas 1–22, fijas — no tocar)
# ============================================================
HEADERS_CONTPAQ = [
    ["Egreso(EG)", "IdDocumentoDe", "TipoDocumento", "Folio", "Fecha", "FechaAplicacion", "CodigoPersona", "BeneficiarioPagador", "IdCuentaCheques", "CodigoMoneda", "Total", "Referencia", "Origen", "BancoDestino", "CuentaDestino", "OtroMetodoDePago", "Guid"],
    ["deposito.1(DE)", "IdDocumentoDe", "TipoDocumento", "Folio", "Fecha", "Ejercicio", "Periodo", "FechaAplicacion", "EjercicioAp", "PeriodoAp", "IdCuentaCheques", "NatBancaria", "Naturaleza", "Total", "Referencia", "Concepto", "EsConciliado", "IdMovEdoCta", "EjercicioPol", "PeriodoPol", "TipoPol", "NumPol", "FormaDeposito", "IdPoliza", "Origen", "IdDocumento", "PolizaAgrupada", "UsuarioCrea", "UsuarioModifica", "tieneCFD", "Guid"],
    ["ingreso.1(IN)", "IdDocumentoDe", "TipoDocumento", "Folio", "Fecha", "FechaAplicacion", "CodigoPersona", "BeneficiarioPagador", "IdCuentaCheques", "CodigoMoneda", "Total", "Referencia", "Origen", "BancoOrigen", "CuentaOrigen", "OtroMetodoDePago", "Guid", None, None, "TipoCambio", "NumeroCheque", "UUIDRep", "NodoPago", "CodigoMonedaTipoCambio", "NumAsoc"],
    ["Datos para CONTPAQi Factura Electrónica®(FE)", "RutaAnexo", "ArchivoAnexo"],
    ["Movimiento de póliza(M1)", "IdCuenta", "Referencia", "TipoMovto", "Importe", "IdDiario", "ImporteME", "Concepto", "IdSegNeg", "Guid", "FechaAplicacion"],
    ["Devolución de IVA (IETU)(W)", "IETUDeducible", "IETUModificado"],
    ["Devolución de IVA(V)", "IdProveedor", "ImpTotal", "PorIVA", "ImpBase", "ImpIVA", "CausaIVA", "ExentoIVA", "Serie", "Folio", "Referencia", "OtrosImptos", "ImpSinRet", "IVARetenido", "ISRRetenido", "GranTotal", "EjercicioAsignado", "PeriodoAsignado", "IdCuenta", "IVAPagNoAcred", "UUID", None, "IEPS"],
    ["Asociación de nodo de pago(AP)", "UUIDRep", "NumNodoPago", "GuidReferencia", "AplicationType"],
    ["Periodo de causación de IVA(R)", "EjercicioAsignado", "PeriodoAsignado"],
    ["Póliza(P)", "Fecha", "TipoPol", "Folio", "Clase", "IdDiario", "Concepto", "SistOrig", "Impresa", "Ajuste", "Guid"],
    ["Asociación movimiento(AM)", "UUID"],
    ["Comprobantes(MC)", "IdCuentaFlujoEfectivo", "IdSegmentoNegCtaFlujo", "Fecha", "Serie", "Folio", "UUID", "ClaveRastreo", "Referencia", "IdProveedor", "CodigoConceptoIETU", "ImpNeto", "ImpNetoME", "IdCuentaNeto", "IdSegmentoNegNeto", "PorIVA", "ImporteIVA", "ImporteIVAME", "IVATasaExcenta", "IdCuentaIVA", "IdSegmentoNegIVA", "NombreImpuesto", "ImpImpuesto", "ImpImpuestoME", "IdCuentaImpuesto", "IdSegmentoNegImp", "ImpOtrosGastos", "ImpOtrosGastosME", "IdCuentaOtrosGastos", "IdSegmentoNegOtrosGastos", "IVARetenido", "IVARetenidoME", "IdCuentaRetIVA", "IdSegmentoNegRetIVA", "ISRRetenido", "ISRRetenidoME", "IdCuentaRetISR", "IdSegmentoNegRetISR", "NombreOtrasRetenciones", "ImpOtrasRetenciones", "ImpOtrasRetencionesME", "IdCuentaOtrasRetenciones", "IdSegmentoNegOtrasRet", "BaseIVADIOT", "BaseIETU", "IVANoAcreditable", "ImpTotalErogacion", "IVAAcreditable", "ImpExtra1", "ImpExtra2", "IdCategoria", "IdSubCategoria", "TipoCambio", "IdDocGastos", "EsCapturaCompleta", "FolioStr"],
    ["Movimiento de póliza(M)", "IdCuenta", "Referencia", "TipoMovto", "Importe", "IdDiario", "ImporteME", "Concepto", "IdSegNeg"],
    ["Dispersiones de pago(DP)", "UUID", "UUIDRep", "GuidRef", "NumNodoPago", "FechaPago", "TotalPago", "TipoCambio", "TotalPagoComprobante"],
    ["Devolución de IVA (IETU)(W2)", "IETUDeducible", "IETUAcreditable", "IETUModificado", "IdConceptoIETU"],
    ["Movimientos de impuestos(I)", "IdPersona", "EjercicioAsignado", "PeriodoAsignado", "IdCuenta", "AplicaImpuesto", "Serie", "Folio", "Referencia", "UUID", "Origen", "Computable", "TipoMovimiento", "TipoFactor", "Impuesto", "ObjetoImpuesto", "NombreImpLocal", "TasaOCuota", "ImpBase", "ImpImpuesto", "ImpTotal", "Desglosado", "IVANoAcred", "AcumulaIETU", "IdConceptoIETU", "IETUDeducible", "IETUModificado", "IETUAcreditable", "GuidMov", "GuidMovPadre", "Migrado", "ConceptoIVA", "SubconceptoIVA", "ClasificadorIVA", "ProporcionDIOT", "DeducibleDIOT"],
    ["Asociación documento(AD)", "UUID"],
    ["Cheque(CH)", "IdDocumentoDe", "TipoDocumento", "Folio", "Fecha", "FechaAplicacion", "CodigoPersona", "BeneficiarioPagador", "IdCuentaCheques", "CodigoMoneda", "Total", "Referencia", "Origen", "CuentaDestino", "BancoDestino", "Guid", None, "OtroMetodoDePago", "TipoCambio", "UUIDRep", "NodoPago", "CodigoMonedaTipoCambio", "NumAsoc"],
    ["IngresosNoDepositados.1(DI)", "IdDocumentoDe", "TipoDocumento", "Folio", "Fecha", "Ejercicio", "Periodo", "FechaAplicacion", "EjercicioAp", "PeriodoAp", "CodigoPersona", "BeneficiarioPagador", "NatBancaria", "Naturaleza", "CodigoMoneda", "CodigoMonedaTipoCambio", "TipoCambio", "Total", "Referencia", "Concepto", "EsAsociado", "UsuAutorizaPresupuesto", "PosibilidadPago", "EsProyectado", "Origen", "IdChequeOrigen", "TipoCambioDeposito", "IdDocumento", "EsAnticipo", "EsTraspasado", "UsuarioCrea", "UsuarioModifica", "tieneCFD", "Guid", "CuentaOrigen", "BancoOrigen", "OtroMetodoDePago", "NumeroCheque", "NumAsoc"],
    ["Causación de IVA (Concepto de IETU)(E)", "IdConceptoIETU"],
    ["Causación de IVA (IETU)(D)", "IVATasa15NoAcred", "IVATasa10NoAcred", "IETU", "Modificado", "Origen", "TotTasa16", "BaseTasa16", "IVATasa16", "IVATasa16NoAcred", "TotTasa11", "BaseTasa11", "IVATasa11", "IVATasa11NoAcred", "TotTasa8", "BaseTasa8", "IVATasa8", "IVATasa8NoAcred"],
    ["Causación de IVA(C)", "Tipo", "TotTasa15", "BaseTasa15", "IVATasa15", "TotTasa10", "BaseTasa10", "IVATasa10", "TotTasa0", "BaseTasa0", "TotTasaExento", "BaseTasaExento", "TotOtraTasa", "BaseOtraTasa", "IVAOtraTasa", "ISRRetenido", "TotOtros", "IVARetenido", "Captado", "NoCausar", "IEPS"],
]


# ============================================================
# ÍNDICES — hoja "Conciliación Egresos"
# ============================================================
IDX = {
    'folio':     0,   # Folio CFDI
    'ref_banco': 1,   # Ref. Banco
    'fecha':     2,   # Fecha Banco (datetime)
    'cod':       3,   # Cód. BBVA
    'desc':      4,   # Descripción Banco
    'monto':     5,   # Monto Banco
    'rfc':       6,   # RFC
    'proveedor': 7,   # Proveedor
    'total':     8,   # Total CFDI
    'subtotal':  9,   # SubTotal
    'iva':       10,  # IVA
    'pct_iva':   11,  # % IVA  ("16%" o "8%")
    'isr':       12,  # ISR
    'dif':       13,  # Diferencia
    'uuid':      14,  # UUID
}


# ============================================================
# CUENTAS IVA — bifurcadas por tasa (modelo real del contador)
# ============================================================
def _cuentas_iva(pct_iva_str):
    """
    Retorna (cta_iva_acreditable, cta_iva_trasladado) según la tasa.
    16% → 118010001 / 119010001
     8% → 118010002 / 119010002
    """
    if '8' in str(pct_iva_str):
        return config.CUENTA_IVA_ACREDITABLE_8, config.CUENTA_IVA_TRASLADADO_8
    return config.CUENTA_IVA_ACREDITABLE_16, config.CUENTA_IVA_TRASLADADO_16


# ============================================================
# PARSERS
# ============================================================

def parsear_catalogo(archivo_catalogo):
    """
    Lee el catálogo de proveedores CONTPAQi (.xls).
    Retorna dict: RFC → CodigoCuenta (CxP)
    Solo lee filas de tipo P1.
    """
    import pandas as pd
    df = pd.read_excel(archivo_catalogo, engine='xlrd', header=None)

    catalogo = {}
    for _, row in df.iterrows():
        tipo = str(row[0]).strip() if row[0] is not None else ''
        if tipo != 'P1':
            continue
        rfc    = str(row[3]).strip() if row[3] is not None else ''
        cuenta = str(row[6]).strip() if row[6] is not None else ''
        if rfc and cuenta and rfc not in ('nan', '') and cuenta not in ('nan', '0', ''):
            catalogo[rfc] = cuenta

    return catalogo


def parsear_conciliacion(archivo_concil):
    """
    Lee la hoja "Conciliación Egresos" del Excel validado.
    Retorna lista de dicts con todos los campos necesarios para las pólizas.
    Omite la fila de headers (min_row=2).
    """
    wb  = load_workbook(archivo_concil, read_only=True)
    ws  = wb['Conciliación Egresos']

    def _f(v):
        try:   return round(float(v), 2)
        except: return 0.0

    def _s(v):
        s = str(v).strip() if v is not None else ''
        return '' if s in ('None', 'nan') else s

    registros = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        folio = _s(row[IDX['folio']])
        if not folio:
            continue

        # Fecha: debe ser datetime; parsear si viene como string
        fecha = row[IDX['fecha']]
        if not isinstance(fecha, datetime):
            try:
                fecha = datetime.strptime(str(fecha)[:10], '%Y-%m-%d')
            except Exception:
                fecha = datetime.today()

        registros.append({
            'folio':    folio,
            'fecha':    fecha,
            'rfc':      _s(row[IDX['rfc']]),
            'proveedor': _s(row[IDX['proveedor']]),
            'total':    _f(row[IDX['total']]),
            'subtotal': _f(row[IDX['subtotal']]),
            'iva':      _f(row[IDX['iva']]),
            'pct_iva':  _s(row[IDX['pct_iva']]),
            'isr':      _f(row[IDX['isr']]),
            'uuid':     _s(row[IDX['uuid']]),
        })

    wb.close()
    return registros


# ============================================================
# HELPER — escribir fila M1
# ============================================================

def _m1(ws, row, cuenta, tipo_movto, importe, concepto):
    """
    Escribe una fila M1 en el worksheet.
    Referencia = "FACTURA " (literal con espacio, conforme al modelo del contador).
    """
    ws.cell(row, 1, 'M1')
    ws.cell(row, 2, str(cuenta))
    ws.cell(row, 3, 'FACTURA ')          # literal — modelo del contador
    ws.cell(row, 4, int(tipo_movto))
    ws.cell(row, 5, round(float(importe), 2))
    ws.cell(row, 6, int(config.ID_DIARIO))
    ws.cell(row, 7, 0)                   # ImporteME
    ws.cell(row, 8, str(concepto)[:200])
    ws.cell(row, 9, ' ')                 # IdSegNeg


# ============================================================
# GENERADOR PRINCIPAL
# ============================================================

def generar_layout(archivo_concil, archivo_catalogo, folio_inicial):
    """
    Genera el workbook Excel con el layout CONTPAQi y hojas de auditoría.

    Parámetros:
        archivo_concil   : BytesIO — Excel de conciliación validado
        archivo_catalogo : BytesIO — Catálogo de proveedores CONTPAQi (.xls)
        folio_inicial    : int     — Folio de la primera póliza

    Retorna:
        output  : BytesIO — workbook listo para download
        stats   : dict   — contadores para log/respuesta JSON
    """

    # ---- Parsear inputs ----
    registros = parsear_conciliacion(archivo_concil)
    catalogo  = parsear_catalogo(archivo_catalogo)

    cuenta_banco = config.CUENTA_BANCO_BBVA

    # ---- Clasificar registros ----
    sin_uuid     = []   # conciliados sin UUID — van a hoja auditoría
    sin_catalogo = []   # RFCs no encontrados en catálogo
    a_procesar   = []   # registros válidos para generar póliza

    rfcs_sin_catalogo = set()

    for reg in registros:
        rfc = reg['rfc']
        if rfc not in catalogo:
            rfcs_sin_catalogo.add(rfc)
            sin_catalogo.append(reg)
            # Igual se procesa — usará cuenta genérica
        if not reg['uuid']:
            sin_uuid.append(reg)
        a_procesar.append(reg)

    # ---- Workbook ----
    wb = Workbook()

    # =========================================================
    # HOJA 1: Datos — Layout CONTPAQi
    # =========================================================
    ws_datos = wb.active
    ws_datos.title = 'Datos'

    # Headers fijos filas 1–22
    for i, header_row in enumerate(HEADERS_CONTPAQ, start=1):
        for j, val in enumerate(header_row, start=1):
            if val is not None:
                ws_datos.cell(i, j, val)

    # Datos desde fila 23
    fila      = 23
    folio_pol = int(folio_inicial)
    pol_generadas = 0

    for reg in a_procesar:
        fecha    = reg['fecha']
        proveedor = (reg['proveedor'] or reg['folio'])[:50]
        concepto_pol = f"PAGO {proveedor.upper()}"

        total    = reg['total']
        subtotal = reg['subtotal']
        iva      = reg['iva']
        isr      = reg['isr']
        uuid     = reg['uuid']
        rfc      = reg['rfc']
        pct_iva  = reg['pct_iva']
        folio    = reg['folio']

        # Cuenta CxP del proveedor — catálogo o genérica
        cuenta_cxp = catalogo.get(rfc, config.CUENTA_CXP_GENERICA)

        # Cuentas IVA según tasa — acreditable (D) y por acreditar (H)
        cta_iva_acred, cta_iva_x_acred = _cuentas_iva(pct_iva)

        # ---- Fila P ----
        ws_datos.cell(fila, 1, 'P')
        c_fecha = ws_datos.cell(fila, 2, fecha)
        c_fecha.number_format = 'yyyymmdd'          # Regla crítica CONTPAQi
        ws_datos.cell(fila, 3, int(config.TIPO_POL))
        ws_datos.cell(fila, 4, int(folio_pol))
        ws_datos.cell(fila, 5, int(config.CLASE_POL))
        ws_datos.cell(fila, 6, int(config.ID_DIARIO))
        ws_datos.cell(fila, 7, concepto_pol)
        ws_datos.cell(fila, 8, int(config.SIST_ORIG))
        ws_datos.cell(fila, 9, int(config.AJUSTE))
        ws_datos.cell(fila, 10, int(config.AJUSTE))
        fila += 1

        # ---- M1: CxP proveedor (Cargo D=0) — total CFDI ----
        # El total del CFDI es lo que sale del banco y lo que se liquida al proveedor.
        # Las retenciones (ISR/IVA) no afectan este asiento — se controlan en la provisión.
        _m1(ws_datos, fila, cuenta_cxp, config.CARGO, total, concepto_pol)
        fila += 1

        # ---- M1: Banco BBVA (Abono H=1) — total CFDI (mismo monto que CxP) ----
        _m1(ws_datos, fila, cuenta_banco, config.ABONO, total, concepto_pol)
        fila += 1

        # ---- M1: IVA acreditable efectivamente pagado (Cargo D=0) ----
        # ---- M1: IVA por acreditar de la provisión (Abono H=1) ----
        # Par simétrico — mismo monto, cuadratura garantizada.
        # Tasa 16%: 118010001 / 119010001 | Tasa 8%: 118010002 / 119010002
        if iva > config.TOLERANCIA_MONTO:
            _m1(ws_datos, fila, cta_iva_acred,   config.CARGO, iva, concepto_pol)
            fila += 1
            _m1(ws_datos, fila, cta_iva_x_acred, config.ABONO, iva, concepto_pol)
            fila += 1

        # ---- AD: Asociación UUID — solo cuando existe ----
        if uuid:
            ws_datos.cell(fila, 1, 'AD')
            ws_datos.cell(fila, 2, uuid.upper())
            fila += 1

        folio_pol     += 1
        pol_generadas += 1

    # =========================================================
    # HOJA 2: Sin UUID — para revisión del contador
    # =========================================================
    ws_uuid = wb.create_sheet('Sin UUID')
    hdrs_uuid = ['Folio CFDI', 'Fecha', 'RFC', 'Proveedor', 'Total CFDI', 'IVA', 'ISR', 'Nota']
    for j, h in enumerate(hdrs_uuid, 1):
        ws_uuid.cell(1, j, h).font = Font(bold=True)

    for i, reg in enumerate(sin_uuid, 2):
        ws_uuid.cell(i, 1, reg['folio'])
        c = ws_uuid.cell(i, 2, reg['fecha'])
        c.number_format = 'dd/mm/yyyy'
        ws_uuid.cell(i, 3, reg['rfc'])
        ws_uuid.cell(i, 4, reg['proveedor'])
        ws_uuid.cell(i, 5, reg['total'])
        ws_uuid.cell(i, 6, reg['iva'])
        ws_uuid.cell(i, 7, reg['isr'])
        ws_uuid.cell(i, 8, 'Póliza generada sin fila AD — verificar UUID')

    # =========================================================
    # HOJA 3: Sin catálogo — RFCs no encontrados
    # =========================================================
    ws_cat = wb.create_sheet('Sin catálogo')
    hdrs_cat = ['Folio CFDI', 'RFC', 'Proveedor', 'Total CFDI', 'Cuenta usada', 'Nota']
    for j, h in enumerate(hdrs_cat, 1):
        ws_cat.cell(1, j, h).font = Font(bold=True)

    for i, reg in enumerate(sin_catalogo, 2):
        ws_cat.cell(i, 1, reg['folio'])
        ws_cat.cell(i, 2, reg['rfc'])
        ws_cat.cell(i, 3, reg['proveedor'])
        ws_cat.cell(i, 4, reg['total'])
        ws_cat.cell(i, 5, config.CUENTA_CXP_GENERICA)
        ws_cat.cell(i, 6, 'RFC no encontrado en catálogo — usar cuenta genérica')

    # =========================================================
    # HOJA 4: Resumen
    # =========================================================
    ws_res = wb.create_sheet('Resumen')

    total_importe = sum(r['total'] for r in a_procesar)
    total_iva     = sum(r['iva']   for r in a_procesar)
    total_isr     = sum(r['isr']   for r in a_procesar)
    total_banco   = sum(round(r['total'] - r['isr'], 2) for r in a_procesar)

    resumen_data = [
        ('LAYOUT CONTPAQi — PÓLIZAS DE EGRESO', ''),
        ('Generado',        datetime.today().strftime('%d/%m/%Y %H:%M')),
        ('', ''),
        ('PÓLIZAS GENERADAS', ''),
        ('Total pólizas',         pol_generadas),
        ('Folio inicial',         folio_inicial),
        ('Folio final',           folio_pol - 1),
        ('', ''),
        ('IMPORTES', ''),
        ('Total CFDI (suma)',      round(total_importe, 2)),
        ('Total IVA',             round(total_iva, 2)),
        ('Total ISR retenido',    round(total_isr, 2)),
        ('Total salida banco',    round(total_banco, 2)),
        ('', ''),
        ('AUDITORÍA', ''),
        ('Con UUID (fila AD)',     pol_generadas - len(sin_uuid)),
        ('Sin UUID (sin fila AD)', len(sin_uuid)),
        ('RFCs en catálogo',      pol_generadas - len(sin_catalogo)),
        ('RFCs con cuenta genérica', len(sin_catalogo)),
        ('', ''),
        ('CONFIG USADA', ''),
        ('Cuenta banco BBVA',     cuenta_banco),
        ('Cuenta CxP genérica',   config.CUENTA_CXP_GENERICA),
        ('Cuenta IVA acrec. 16%', config.CUENTA_IVA_ACREDITABLE_16),
        ('Cuenta IVA acrec. 8%',  config.CUENTA_IVA_ACREDITABLE_8),
        ('Cuenta ISR retenido',   config.CUENTA_ISR_RETENIDO),
    ]

    bold_labels = {
        'LAYOUT CONTPAQi — PÓLIZAS DE EGRESO',
        'PÓLIZAS GENERADAS', 'IMPORTES', 'AUDITORÍA', 'CONFIG USADA'
    }

    for i, (etiqueta, valor) in enumerate(resumen_data, 1):
        c = ws_res.cell(i, 1, etiqueta)
        c.font = Font(bold=(etiqueta in bold_labels))
        if valor != '':
            ws_res.cell(i, 2, valor)

    # ---- Serializar ----
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)

    stats = {
        'polizas':        pol_generadas,
        'folio_inicial':  folio_inicial,
        'folio_final':    folio_pol - 1,
        'con_uuid':       pol_generadas - len(sin_uuid),
        'sin_uuid':       len(sin_uuid),
        'sin_catalogo':   len(sin_catalogo),
        'total_importe':  round(total_importe, 2),
        'total_iva':      round(total_iva, 2),
        'total_isr':      round(total_isr, 2),
        'total_banco':    round(total_banco, 2),
    }

    return output, stats
