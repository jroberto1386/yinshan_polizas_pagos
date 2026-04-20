# pagos_cfdi_app — Puerto 5053
**GBC Business Consulting SC · Yinshan SA de CV (YIN080808FT6)**

## Descripción
Aplicación Flask para conciliación BBVA vs Reporte Yinshan y generación de layout de pólizas de egresos para CONTPAQi.

## Secciones
| Sección | Ruta | Descripción |
|---|---|---|
| 1 — Conciliación | `/generar-conciliacion` | PDF BBVA + Reporte Yinshan → Excel 8 hojas |
| 2 — Pólizas | `/generar-polizas` | Excel conciliación + Catálogo CONTPAQi → Layout .xlsx |

## Stack
Python 3 · Flask · openpyxl · pandas · gunicorn

## Archivos requeridos por sección
**Sección 1:**
- Estado de cuenta BBVA Maestra Pyme (.pdf)
- Reporte Yinshan base de pagos (.xlsx)

**Sección 2:**
- Excel de conciliación validado (output Sección 1)
- Catálogo de proveedores CONTPAQi (.xls)
- Folio inicial (número entero — captura en formulario)

## Reglas CONTPAQi aplicadas
1. Fechas: `datetime` con `number_format = "yyyymmdd"`
2. Enteros: `int()` explícito en folio, TipoMovto, TipoPol
3. Cuentas IVA bifurcadas por tasa: 16% → 118010001/119010001 | 8% → 118010002/119010002
4. Referencia M1: `"FACTURA "` (literal con espacio)
5. Fila AD solo cuando UUID existe

## Asiento de póliza de egreso
```
D | CxP proveedor       | total CFDI   ← cuenta por RFC del catálogo
H | Banco 102010001     | total CFDI   ← mismo monto exacto
D | IVA acreditable     | iva          ← 118010001 (16%) / 118010002 (8%)
H | IVA por acreditar   | iva          ← 119010001 (16%) / 119010002 (8%)
AD | UUID               |              ← solo cuando existe
```

## Deploy Render
- Build command: `pip install -r requirements.txt`
- Start command: `gunicorn app:app --timeout 300 --workers 1 --bind 0.0.0.0:$PORT`
- Puerto: 5053 (local) / variable `$PORT` en Render

## Apps relacionadas
| App | Puerto | Status |
|---|---|---|
| polizas_cfdi_app (ingresos) | 5050 | ✅ Producción |
| gastos_cfdi_app | 5051 | ✅ Producción |
| cobranza_cfdi_app | 5052 | ✅ Producción |
| **pagos_cfdi_app** | **5053** | ✅ Producción |
