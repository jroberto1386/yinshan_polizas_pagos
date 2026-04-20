# ============================================================
# app.py — pagos_cfdi_app v3.0 (puerto 5053)
# GBC Business Consulting SC — Yinshan SA de CV
#
# Sección 1: Conciliación PDF BBVA vs Reporte Yinshan
# Sección 2: Generación de pólizas CONTPAQi
# ============================================================

import io, traceback
from datetime import datetime
from flask import Flask, request, jsonify, send_file, render_template
from conciliacion import generar_conciliacion

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 100 * 1024 * 1024  # 100 MB


@app.route('/')
def index():
    return render_template('index.html')


# ================================================================
# SECCIÓN 1 — Conciliación
# ================================================================

@app.route('/preview-conciliacion', methods=['POST'])
def preview_conciliacion():
    try:
        if 'pdf_bbva' not in request.files or 'reporte' not in request.files:
            return jsonify({'error': 'Faltan archivos'}), 400

        from parser_pdf import parsear_bbva_pdf
        from conciliacion import parsear_reporte_yinshan

        pdf_bytes = io.BytesIO(request.files['pdf_bbva'].read())
        rep_bytes = io.BytesIO(request.files['reporte'].read())

        movs, resumen = parsear_bbva_pdf(pdf_bytes)
        reporte = parsear_reporte_yinshan(rep_bytes)

        proveedores = {m['folio']: m for m in movs if m['tipo'] == 'PROVEEDOR' and m['folio']}
        matches = len(set(proveedores.keys()) & set(reporte.keys()))

        return jsonify({
            'movimientos_banco': resumen['total'],
            'proveedores_banco': resumen['proveedores'],
            'registros_reporte': len(reporte),
            'conciliados':       matches,
            'solo_banco':        len(proveedores) - matches,
            'solo_reporte':      len(reporte) - matches,
            'otros_banco':       resumen['total'] - resumen['proveedores'],
            'pct_match':         round(matches / max(len(proveedores), 1) * 100, 1),
            'resumen_banco':     resumen,
        })
    except Exception as ex:
        return jsonify({'error': str(ex), 'detalle': traceback.format_exc()}), 500


@app.route('/generar-conciliacion', methods=['POST'])
def generar_conciliacion_route():
    try:
        if 'pdf_bbva' not in request.files or 'reporte' not in request.files:
            return jsonify({'error': 'Faltan archivos'}), 400

        pdf_bytes = io.BytesIO(request.files['pdf_bbva'].read())
        rep_bytes = io.BytesIO(request.files['reporte'].read())

        # rep_bytes_orig para hoja Pend Prox Mes
        rep_bytes_orig = io.BytesIO(rep_bytes.read())
        rep_bytes.seek(0)

        output, stats = generar_conciliacion(pdf_bytes, rep_bytes, rep_bytes_orig)

        ts = datetime.today().strftime('%Y%m%d_%H%M')
        nombre = f'Conciliacion_Yinshan_{ts}.xlsx'

        return send_file(
            output,
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            as_attachment=True,
            download_name=nombre
        )
    except Exception as ex:
        return jsonify({'error': str(ex), 'detalle': traceback.format_exc()}), 500


# ================================================================
# SECCIÓN 2 — Pólizas CONTPAQi
# ================================================================

@app.route('/preview-polizas', methods=['POST'])
def preview_polizas():
    """
    Preview rápido: lee el Excel de conciliación y el catálogo,
    devuelve estadísticas sin generar el layout completo.
    """
    try:
        if 'conciliacion' not in request.files or 'catalogo' not in request.files:
            return jsonify({'error': 'Faltan archivos (conciliacion + catalogo)'}), 400

        folio_inicial_str = request.form.get('folio_inicial', '').strip()
        if not folio_inicial_str.isdigit():
            return jsonify({'error': 'El folio inicial debe ser un número entero'}), 400

        from motor import parsear_conciliacion, parsear_catalogo

        concil_bytes  = io.BytesIO(request.files['conciliacion'].read())
        catalogo_bytes = io.BytesIO(request.files['catalogo'].read())

        registros = parsear_conciliacion(concil_bytes)
        catalogo  = parsear_catalogo(catalogo_bytes)

        rfcs       = {r['rfc'] for r in registros}
        sin_uuid   = [r for r in registros if not r['uuid']]
        sin_cat    = [r for r in registros if r['rfc'] not in catalogo]

        return jsonify({
            'total_polizas':   len(registros),
            'con_uuid':        len(registros) - len(sin_uuid),
            'sin_uuid':        len(sin_uuid),
            'rfcs_unicos':     len(rfcs),
            'en_catalogo':     len(rfcs - {r['rfc'] for r in sin_cat}),
            'sin_catalogo':    len({r['rfc'] for r in sin_cat}),
            'folio_inicial':   int(folio_inicial_str),
            'folio_final':     int(folio_inicial_str) + len(registros) - 1,
            'total_importe':   round(sum(r['total'] for r in registros), 2),
            'total_iva':       round(sum(r['iva']   for r in registros), 2),
            'total_isr':       round(sum(r['isr']   for r in registros), 2),
            'total_banco':     round(sum(round(r['total'] - r['isr'], 2) for r in registros), 2),
        })
    except Exception as ex:
        return jsonify({'error': str(ex), 'detalle': traceback.format_exc()}), 500


@app.route('/generar-polizas', methods=['POST'])
def generar_polizas():
    """
    Genera el layout CONTPAQi completo.
    Inputs (multipart/form-data):
        conciliacion  : Excel validado (hoja "Conciliación Egresos")
        catalogo      : Catálogo de proveedores CONTPAQi (.xls)
        folio_inicial : int — folio de la primera póliza
    """
    try:
        if 'conciliacion' not in request.files or 'catalogo' not in request.files:
            return jsonify({'error': 'Faltan archivos (conciliacion + catalogo)'}), 400

        folio_inicial_str = request.form.get('folio_inicial', '').strip()
        if not folio_inicial_str.isdigit():
            return jsonify({'error': 'El folio inicial debe ser un número entero'}), 400

        from motor import generar_layout

        concil_bytes   = io.BytesIO(request.files['conciliacion'].read())
        catalogo_bytes = io.BytesIO(request.files['catalogo'].read())
        folio_inicial  = int(folio_inicial_str)

        output, stats = generar_layout(concil_bytes, catalogo_bytes, folio_inicial)

        ts = datetime.today().strftime('%Y%m%d_%H%M')
        nombre = f'Layout_CONTPAQi_Yinshan_{ts}.xlsx'

        return send_file(
            output,
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            as_attachment=True,
            download_name=nombre
        )
    except Exception as ex:
        return jsonify({'error': str(ex), 'detalle': traceback.format_exc()}), 500


if __name__ == '__main__':
    app.run(debug=True, port=5053)
