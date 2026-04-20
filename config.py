# ============================================================
# config.py — pagos_cfdi_app v2.0 (puerto 5053)
# GBC Business Consulting SC — Yinshan SA de CV
# ============================================================

# --- Encabezado de póliza ---
TIPO_POL  = 2    # Egreso
CLASE_POL = 1
ID_DIARIO = 0
SIST_ORIG = 11
AJUSTE    = 0

# --- Cuenta banco BBVA (confirmada en modelo del contador) ---
CUENTA_BANCO_BBVA = "102010001"

# --- CxP genérica cuando RFC no está en catálogo ---
# Solo 1 RFC sin catálogo en marzo: MIR2304177F2
CUENTA_CXP_GENERICA = "201010000"

# --- Cuentas IVA bifurcadas por tasa (modelo real del contador) ---
# Tasa 16%
CUENTA_IVA_ACREDITABLE_16 = "118010001"   # Cargo D
CUENTA_IVA_TRASLADADO_16  = "119010001"   # Abono H
# Tasa 8%
CUENTA_IVA_ACREDITABLE_8  = "118010002"   # Cargo D
CUENTA_IVA_TRASLADADO_8   = "119010002"   # Abono H

# --- ISR retenido ---
CUENTA_ISR_RETENIDO = "216110000"         # Abono H al proveedor

# --- TipoMovto ---
CARGO = 0    # D = Débito
ABONO = 1    # H = Haber

# --- Tolerancia para comparar flotantes contra cero ---
TOLERANCIA_MONTO = 0.05
