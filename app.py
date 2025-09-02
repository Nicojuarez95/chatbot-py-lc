from flask import Flask, jsonify, request, render_template
from flask_cors import CORS
import pandas as pd
import numpy as np
from datetime import datetime
import os

app = Flask(__name__, static_folder='static', template_folder='templates')
CORS(app) # Habilitar CORS para permitir solicitudes desde el frontend

# La ruta completa del archivo de Excel
EXCEL_FILE_PATH = os.path.join('data', 'finanzas.xlsx')

# ==================== Funciones para el backend ====================
def cargar_datos():
    """
    Carga los datos de todas las hojas del archivo de Excel y se asegura de que existan las hojas necesarias.
    """
    hojas_de_datos = {}
    hojas_necesarias = ['Ingresos', 'Egresos', 'GastosFijos', 'PagosProveedores', 'Cheques', 'Empleados']
    
    try:
        if not os.path.exists(EXCEL_FILE_PATH):
            print(f"Advertencia: El archivo '{EXCEL_FILE_PATH}' no se encontró. Creando un archivo nuevo.")
            # Crear un archivo con hojas vacías
            for hoja in hojas_necesarias:
                hojas_de_datos[hoja] = pd.DataFrame(columns=['Fecha', 'Concepto', 'Monto'])
            guardar_datos(hojas_de_datos)
            return hojas_de_datos

        hojas_de_datos = pd.read_excel(EXCEL_FILE_PATH, sheet_name=None, engine='openpyxl')
        
        # Asegurarse de que todas las hojas necesarias existan
        for hoja in hojas_necesarias:
            if hoja not in hojas_de_datos:
                print(f"Advertencia: La hoja '{hoja}' no se encontró. Creándola ahora.")
                hojas_de_datos[hoja] = pd.DataFrame(columns=['Fecha', 'Concepto', 'Monto'])
        
        return hojas_de_datos
    except Exception as e:
        return {"error": f"Error al cargar el archivo de Excel: {e}"}

def guardar_datos(hojas_de_datos, archivo=EXCEL_FILE_PATH):
    """
    Guarda los datos modificados en el archivo de Excel.
    """
    try:
        with pd.ExcelWriter(archivo, engine='openpyxl') as writer:
            for hoja, df in hojas_de_datos.items():
                df.to_excel(writer, sheet_name=hoja, index=False)
        return {"success": "Datos guardados con éxito."}
    except Exception as e:
        return {"error": f"Error al guardar el archivo de Excel: {e}"}

def registrar_transaccion(tipo, fecha, concepto, monto, hoja='Ingresos'):
    """
    Registra una nueva transacción de ingreso, egreso o gasto en una hoja específica.
    """
    hojas_de_datos = cargar_datos()
    if "error" in hojas_de_datos:
        return hojas_de_datos

    if hoja in hojas_de_datos:
        try:
            nueva_fila = pd.DataFrame([{
                'Fecha': pd.to_datetime(fecha),
                'Concepto': concepto,
                'Monto': monto
            }])
            hojas_de_datos[hoja] = pd.concat([hojas_de_datos[hoja], nueva_fila], ignore_index=True)
            guardar_datos(hojas_de_datos)
            return {"message": f"Transacción de {tipo} registrada con éxito."}
        except Exception as e:
            return {"message": f"Error al registrar la transacción: {e}"}
    else:
        return {"message": f"Error: La hoja '{hoja}' no se encontró en el archivo."}

def analyze_query(query):
    """
    Analiza una pregunta en lenguaje natural y proporciona una respuesta.
    """
    hojas_de_datos = cargar_datos()
    if "error" in hojas_de_datos:
        return "Error al cargar los datos. Asegúrate de que el archivo exista."
    
    # Procesar la consulta para determinar la intención
    query_lower = query.lower()
    
    # Verificar intención de ingresos
    if "ingresos" in query_lower:
        df = hojas_de_datos.get('Ingresos')
        if df is not None and 'Monto' in df.columns:
            total_ingresos = df['Monto'].sum()
            return f"El total de ingresos registrados es: ${total_ingresos:,.2f}"
        else:
            return "No se encontraron datos de ingresos."

    # Verificar intención de egresos
    elif "egresos" in query_lower:
        df = hojas_de_datos.get('Egresos')
        if df is not None and 'Monto' in df.columns:
            total_egresos = df['Monto'].sum()
            return f"El total de egresos registrados es: ${total_egresos:,.2f}"
        else:
            return "No se encontraron datos de egresos."

    # Verificar balance
    elif "balance" in query_lower or "neto" in query_lower:
        ingresos_df = hojas_de_datos.get('Ingresos')
        egresos_df = hojas_de_datos.get('Egresos')
        if ingresos_df is not None and egresos_df is not None:
            total_ingresos = ingresos_df['Monto'].sum()
            total_egresos = egresos_df['Monto'].sum()
            balance = total_ingresos - total_egresos
            return f"El balance financiero actual es: ${balance:,.2f}"
        else:
            return "No se encontraron datos para calcular el balance."

    # Si no se reconoce la intención, devuelve un mensaje predeterminado
    return "Lo siento, no entendí tu pregunta. Por favor, sé más específico o usa los comandos del menú."

# ==================== Rutas de la API ====================
@app.route('/')
def index():
    return render_template('index.html')

@app.route('/api/gastos_fijos')
def get_gastos_fijos():
    hojas = cargar_datos()
    if "error" in hojas:
        return jsonify([])
    df = hojas.get('GastosFijos', pd.DataFrame()).replace({np.nan: None})
    return jsonify(df.to_dict('records'))

@app.route('/api/pagos_proveedores')
def get_pagos_proveedores():
    hojas = cargar_datos()
    if "error" in hojas:
        return jsonify([])
    df = hojas.get('PagosProveedores', pd.DataFrame()).replace({np.nan: None})
    return jsonify(df.to_dict('records'))

@app.route('/api/resumen')
def get_resumen():
    hojas = cargar_datos()
    if "error" in hojas:
        return jsonify({"total_ingresos": 0, "total_egresos": 0, "balance_neto": 0})
    
    ingresos_df = hojas.get('Ingresos', pd.DataFrame())
    egresos_df = hojas.get('Egresos', pd.DataFrame())

    total_ingresos = ingresos_df['Monto'].sum() if 'Monto' in ingresos_df.columns else 0
    total_egresos = egresos_df['Monto'].sum() if 'Monto' in egresos_df.columns else 0
    balance_neto = total_ingresos - total_egresos
    
    # Convertir los tipos de datos de NumPy a tipos de Python estándar
    return jsonify({
        "total_ingresos": float(total_ingresos),
        "total_egresos": float(total_egresos),
        "balance_neto": float(balance_neto)
    })

@app.route('/api/datos_grafico')
def get_datos_grafico():
    hojas = cargar_datos()
    if "error" in hojas:
        return jsonify([])
    
    ingresos_df = hojas.get('Ingresos', pd.DataFrame())
    egresos_df = hojas.get('Egresos', pd.DataFrame())

    if ingresos_df.empty or egresos_df.empty:
        return jsonify([])

    ingresos_df['Fecha'] = pd.to_datetime(ingresos_df['Fecha'])
    egresos_df['Fecha'] = pd.to_datetime(egresos_df['Fecha'])

    ingresos_mensuales = ingresos_df.groupby(ingresos_df['Fecha'].dt.to_period('M'))['Monto'].sum().reset_index()
    egresos_mensuales = egresos_df.groupby(egresos_df['Fecha'].dt.to_period('M'))['Monto'].sum().reset_index()

    ingresos_mensuales['Fecha'] = ingresos_mensuales['Fecha'].dt.strftime('%Y-%m')
    egresos_mensuales['Fecha'] = egresos_mensuales['Fecha'].dt.strftime('%Y-%m')
    
    df_ing_eg = pd.merge(ingresos_mensuales, egresos_mensuales, on='Fecha', how='outer').fillna(0)
    df_ing_eg.columns = ['mes', 'ingresos', 'egresos']
    
    return jsonify(df_ing_eg.to_dict('records'))

@app.route('/api/registrar_transaccion', methods=['POST'])
def handle_registrar_transaccion():
    data = request.json
    tipo = data.get('tipo')
    fecha = data.get('fecha')
    concepto = data.get('concepto')
    monto = data.get('monto')

    if not all([tipo, fecha, concepto, monto]):
        return jsonify({"message": "Faltan datos para registrar la transacción."}), 400

    response = registrar_transaccion(tipo, fecha, concepto, monto)
    return jsonify(response)

@app.route('/api/analyze', methods=['POST'])
def handle_analyze_query():
    data = request.json
    query = data.get('query')
    if not query:
        return jsonify({"message": "No se proporcionó ninguna pregunta."}), 400
    
    response_text = analyze_query(query)
    return jsonify({"message": response_text})

@app.route('/api/reporte_balances', methods=['POST'])
def get_balances_report():
    """
    Ruta para generar reportes de balances por mes, semestre o año.
    """
    data = request.json
    periodo = data.get('periodo', 'mensual').lower()
    
    hojas = cargar_datos()
    if "error" in hojas:
        return jsonify({"message": "Error al cargar los datos para el reporte."}), 500

    ingresos_df = hojas.get('Ingresos', pd.DataFrame())
    egresos_df = hojas.get('Egresos', pd.DataFrame())

    if ingresos_df.empty or egresos_df.empty:
        return jsonify({"message": "No hay datos suficientes para generar el reporte."})
    
    ingresos_df['Fecha'] = pd.to_datetime(ingresos_df['Fecha'])
    egresos_df['Fecha'] = pd.to_datetime(egresos_df['Fecha'])

    # Unir ingresos y egresos para un solo dataframe
    todos_los_datos = pd.concat([
        ingresos_df.assign(Tipo='Ingreso'),
        egresos_df.assign(Tipo='Egreso')
    ], ignore_index=True)
    
    if periodo == 'semestral':
        todos_los_datos['Periodo'] = todos_los_datos['Fecha'].apply(lambda x: f"{x.year}-S{1 if x.month <= 6 else 2}")
    elif periodo == 'anual':
        todos_los_datos['Periodo'] = todos_los_datos['Fecha'].dt.year
    else: # Por defecto, 'mensual'
        todos_los_datos['Periodo'] = todos_los_datos['Fecha'].dt.to_period('M').dt.strftime('%Y-%m')

    resumen = todos_los_datos.pivot_table(
        index='Periodo',
        columns='Tipo',
        values='Monto',
        aggfunc='sum',
        fill_value=0
    ).reset_index()
    
    resumen['Balance'] = resumen['Ingreso'] - resumen['Egreso']
    
    # Convertir a tipos estándar de Python
    reporte_json = resumen.to_dict('records')
    for registro in reporte_json:
        registro['Ingreso'] = float(registro['Ingreso'])
        registro['Egreso'] = float(registro['Egreso'])
        registro['Balance'] = float(registro['Balance'])
        
    return jsonify({"reporte": reporte_json})
    
@app.route('/api/registrar_pago_proveedor', methods=['POST'])
def handle_pagar_proveedor():
    data = request.json
    fecha = data.get('fecha')
    concepto = data.get('concepto')
    monto = data.get('monto')
    
    if not all([fecha, concepto, monto]):
        return jsonify({"message": "Faltan datos para registrar el pago a proveedor."}), 400
    
    response = registrar_transaccion(tipo='pago proveedor', fecha=fecha, concepto=concepto, monto=monto, hoja='PagosProveedores')
    return jsonify(response)

# TODO: Implementar rutas para 'Control de Cartera de Cheques' y 'Pagos a Empleados'
# El control de cheques requeriría una estructura de datos más compleja, quizás con columnas
# para 'Número de Cheque', 'Banco', 'Fecha de Vencimiento', 'Estado', etc.
# Los pagos a empleados se pueden registrar de manera similar a los pagos a proveedores,
# usando una hoja separada 'Empleados'.

if __name__ == '__main__':
    # Para que el servidor se ejecute en el puerto 5000 y sea accesible externamente
    app.run(host='0.0.0.0', port=5000, debug=True)
