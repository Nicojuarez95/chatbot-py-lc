from app import (
    cargar_datos, obtener_balance, listar_gastos_fijos, listar_pagos_pendientes,
    listar_pagos_empleados_semanal, controlar_cartera_cheques, generar_resumen_dashboard
)
import pandas as pd
from datetime import datetime
from freezegun import freeze_time

# Datos de prueba para simular el archivo de Excel
mock_data = {
    'Ingresos': pd.DataFrame({
        'Fecha': ['2025-08-01', '2025-08-15'],
        'Monto': [100000, 50000]
    }),
    'Egresos': pd.DataFrame({
        'Fecha': ['2025-08-10', '2025-08-20'],
        'Monto': [60000, 40000]
    }),
    'GastosFijos': pd.DataFrame({
        'Concepto': ['Motor', 'Alquiler'],
        'Monto': [50000, 30000],
        'FechaVencimiento': ['2026-08-15', '2025-09-01']
    }),
    'PagosProveedores': pd.DataFrame({
        'Proveedor': ['RVC', 'El Dorado'],
        'Monto': [50000, 20000],
        'FechaVencimiento': ['2025-09-15', '2025-08-28'],
        'Estado': ['Pendiente', 'Pagado']
    }),
    'Cheques': pd.DataFrame({
        'Numero': [1584215, 1584216],
        'Monto': [500000, 250000],
        'Estado': ['Pendiente', 'Cobrado']
    }),
    'PagosEmpleados': pd.DataFrame({
        'Empleado': ['Ana', 'María', 'Carlos'],
        'Monto': [18000, 20000, 15000],
        'Fecha': ['2025-09-05', '2025-09-12', '2025-09-01']
    })
}

def test_obtener_balance_total():
    """
    Verifica que el balance total se calcule correctamente.
    """
    resultado = obtener_balance(mock_data, tipo='total')
    assert "Balance Neto: $50000" in resultado

def test_obtener_balance_mensual():
    """
    Verifica que el balance mensual se calcule correctamente.
    """
    resultado = obtener_balance(mock_data, tipo='mensual', mes=8, anio=2025)
    assert "Balance del mes 8/2025" in resultado
    assert "Balance Neto: $50000" in resultado

def test_obtener_balance_semestral():
    """
    Verifica que el balance semestral se calcule correctamente.
    """
    resultado = obtener_balance(mock_data, tipo='semestral', semestre=2, anio=2025)
    assert "Balance del 2º semestre de 2025" in resultado
    assert "Balance Neto: $50000" in resultado

def test_obtener_balance_anual():
    """
    Verifica que el balance anual se calcule correctamente.
    """
    resultado = obtener_balance(mock_data, tipo='anual', anio=2025)
    assert "Balance del año 2025" in resultado
    assert "Balance Neto: $50000" in resultado

def test_listar_gastos_fijos():
    """
    Verifica que la función de listar gastos fijos funcione.
    """
    resultado = listar_gastos_fijos(mock_data)
    assert "Motor" in resultado
    assert "Alquiler" in resultado

def test_listar_pagos_pendientes():
    """
    Verifica que la función de pagos pendientes funcione.
    """
    resultado = listar_pagos_pendientes(mock_data)
    assert "RVC" in resultado
    assert "El Dorado" not in resultado # 'El Dorado' está "Pagado"

@freeze_time("2025-09-01")  # Congela la fecha de hoy para la prueba
def test_listar_pagos_empleados_semanal():
    """
    Verifica que la función de pagos de empleados liste los próximos pagos.
    """
    resultado = listar_pagos_empleados_semanal(mock_data)
    # El test asume que hoy es 01/09/2025.
    # El pago de Carlos es hoy, así que debería ser listado.
    assert "Próximos Pagos a Empleados" in resultado
    assert "Carlos" in resultado

def test_controlar_cartera_cheques():
    """
    Verifica que la función de cartera de cheques liste solo los pendientes.
    """
    resultado = controlar_cartera_cheques(mock_data)
    assert "1584215" in resultado
    assert "1584216" not in resultado # Este cheque está "Cobrado"
