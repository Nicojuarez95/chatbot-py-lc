import re
from chatterbot import ChatBot
from chatterbot.trainers import ListTrainer
from app import (
    cargar_datos, listar_gastos_fijos, listar_pagos_pendientes,
    obtener_balance, listar_pagos_empleados_semanal,
    controlar_cartera_cheques, generar_resumen_dashboard,
    generar_reporte_email, enviar_reporte_email_real, registrar_transaccion
)
from datetime import datetime

# Crear una instancia del chatbot
chatbot = ChatBot('FinanzasBot')
trainer = ListTrainer(chatbot)

# Definir la ruta de tu archivo de Excel
ruta_archivo = 'data/finanzas.xlsx'
hojas_de_datos = cargar_datos(ruta_archivo)

# Definir las conversaciones de entrenamiento
conversaciones = [
    "Hola",
    "Hola, ¿en qué puedo ayudarte?",
    "¿Qué puedes hacer?",
    "Puedo ayudarte a gestionar tus finanzas. Por ejemplo, puedo listar tus gastos fijos, tus pagos pendientes o darte un balance.",
    "listame los gastos fijos",
    "Claro, aquí están tus gastos fijos.",
    "listame los pagos pendientes",
    "Claro, aquí está la lista de pagos pendientes.",
    "dame el balance",
    "Aquí tienes el balance financiero actual.",
    "¿cómo están mis finanzas?",
    "Aquí tienes un resumen de tus finanzas.",
    "balance mensual",
    "Claro, dime el mes y el año (ejemplo: 8 2025).",
    "balance semestral",
    "Claro, dime el semestre (1 o 2) y el año (ejemplo: 1 2025).",
    "balance anual",
    "Claro, dime el año (ejemplo: 2025).",
    "pagos a empleados",
    "Aquí están los próximos pagos a empleados.",
    "cartera de cheques",
    "Aquí está tu cartera de cheques pendientes."
]

# Entrenar el bot con las conversaciones
trainer.train(conversaciones)

def mostrar_menu():
    """Muestra las opciones del menú principal."""
    menu_opciones = {
        1: "Listar gastos fijos",
        2: "Listar pagos a proveedores pendientes",
        3: "Ver resumen financiero (Dashboard)",
        4: "Ver balance total",
        5: "Ver próximos pagos a empleados",
        6: "Controlar cartera de cheques pendientes",
        7: "Ver balance mensual",
        8: "Ver balance semestral",
        9: "Ver balance anual",
        10: "Generar reporte por email (simulación)",
        11: "Enviar reporte por email (real)",
        12: "Registrar nuevo ingreso",
        13: "Registrar nuevo egreso",
        14: "Ver balance por rango de fechas",
        0: "Salir"
    }
    print("\n--- MENÚ DE OPCIONES ---")
    for numero, descripcion in menu_opciones.items():
        print(f"  [{numero}] {descripcion}")
    print("------------------------")
    print("También puedes escribir el comando directamente. Escribe 'ayuda' para ver todas las opciones.")

def iniciar_chat():
    """
    Función principal para interactuar con el bot.
    """
    print("FinanzasBot: ¡Hola! Soy el asistente de finanzas. ¿Qué necesitas?")
    # Cargamos los datos de Excel al iniciar el chat
    datos_financieros = cargar_datos(ruta_archivo)

    if not datos_financieros:
        print("FinanzasBot: No pude cargar tus datos. Asegúrate de que el archivo 'finanzas.xlsx' esté en la carpeta 'data'.")
        return

    mostrar_menu()

    while True:
        try:
            user_input = input("Tú: ")
            
            # Intenta convertir el primer elemento a un número para el menú
            try:
                opcion_menu = int(user_input.split()[0])
            except (ValueError, IndexError):
                opcion_menu = None

            if opcion_menu == 0:
                print("FinanzasBot: ¡Hasta pronto!")
                break
            
            elif opcion_menu == 1:
                respuesta = listar_gastos_fijos(datos_financieros)
                print(f"FinanzasBot: {respuesta}")

            elif opcion_menu == 2:
                respuesta = listar_pagos_pendientes(datos_financieros)
                print(f"FinanzasBot: {respuesta}")

            elif opcion_menu == 3:
                respuesta = generar_resumen_dashboard(datos_financieros)
                print(f"FinanzasBot: {respuesta}")
            
            elif opcion_menu == 4:
                respuesta = obtener_balance(datos_financieros, tipo='total')
                print(f"FinanzasBot: {respuesta}")

            elif opcion_menu == 5:
                respuesta = listar_pagos_empleados_semanal(datos_financieros)
                print(f"FinanzasBot: {respuesta}")

            elif opcion_menu == 6:
                respuesta = controlar_cartera_cheques(datos_financieros)
                print(f"FinanzasBot: {respuesta}")

            elif opcion_menu == 7:
                print("FinanzasBot: Ingresa el mes y el año (ej. 8 2025)")
                user_input_balance = input("Tú: ")
                try:
                    mes, anio = map(int, user_input_balance.split())
                    respuesta = obtener_balance(datos_financieros, tipo='mensual', mes=mes, anio=anio)
                    print(f"FinanzasBot: {respuesta}")
                except (ValueError, IndexError):
                    print("FinanzasBot: Formato de fecha inválido. Intenta de nuevo.")

            elif opcion_menu == 8:
                print("FinanzasBot: Ingresa el semestre (1 o 2) y el año (ej. 1 2025)")
                user_input_balance = input("Tú: ")
                try:
                    semestre, anio = map(int, user_input_balance.split())
                    if semestre not in [1, 2]:
                        raise ValueError
                    respuesta = obtener_balance(datos_financieros, tipo='semestral', semestre=semestre, anio=anio)
                    print(f"FinanzasBot: {respuesta}")
                except (ValueError, IndexError):
                    print("FinanzasBot: Formato de entrada inválido. Intenta de nuevo.")
            
            elif opcion_menu == 9:
                print("FinanzasBot: Ingresa el año (ej. 2025)")
                user_input_balance = input("Tú: ")
                try:
                    anio = int(user_input_balance)
                    respuesta = obtener_balance(datos_financieros, tipo='anual', anio=anio)
                    print(f"FinanzasBot: {respuesta}")
                except (ValueError, IndexError):
                    print("FinanzasBot: Formato de año inválido. Intenta de nuevo.")

            elif opcion_menu == 10:
                respuesta = generar_reporte_email(datos_financieros)
                print(f"FinanzasBot: {respuesta}")

            elif opcion_menu == 11:
                print("FinanzasBot: Ingresa el email del destinatario.")
                destinatario = input("Tú: ")
                respuesta = enviar_reporte_email_real(datos_financieros, destinatario)
                print(f"FinanzasBot: {respuesta}")
            
            elif opcion_menu == 12:
                print("FinanzasBot: Registrando nuevo ingreso.")
                fecha = input("Ingresa la fecha (YYYY-MM-DD): ")
                concepto = input("Ingresa el concepto: ")
                try:
                    monto = float(input("Ingresa el monto: "))
                    respuesta = registrar_transaccion(hojas_de_datos, 'ingreso', fecha, concepto, monto, ruta_archivo)
                    print(f"FinanzasBot: {respuesta}")
                except ValueError:
                    print("FinanzasBot: El monto debe ser un número válido.")
            
            elif opcion_menu == 13:
                print("FinanzasBot: Registrando nuevo egreso.")
                fecha = input("Ingresa la fecha (YYYY-MM-DD): ")
                concepto = input("Ingresa el concepto: ")
                try:
                    monto = float(input("Ingresa el monto: "))
                    respuesta = registrar_transaccion(hojas_de_datos, 'egreso', fecha, concepto, monto, ruta_archivo)
                    print(f"FinanzasBot: {respuesta}")
                except ValueError:
                    print("FinanzasBot: El monto debe ser un número válido.")
            
            elif opcion_menu == 14:
                print("FinanzasBot: Para ver el balance por rango, ingresa la fecha de inicio y la fecha de fin.")
                fecha_inicio_str = input("Ingresa la fecha de inicio (YYYY-MM-DD): ")
                fecha_fin_str = input("Ingresa la fecha de fin (YYYY-MM-DD): ")
                try:
                    # Las funciones ya manejan la conversión de string a datetime
                    respuesta = obtener_balance(hojas_de_datos, tipo='rango', fecha_inicio=fecha_inicio_str, fecha_fin=fecha_fin_str)
                    print(f"FinanzasBot: {respuesta}")
                except Exception as e:
                    print(f"FinanzasBot: Ha ocurrido un error con el formato de las fechas. Asegúrate de usar YYYY-MM-DD. Error: {e}")

            # Si el usuario no ingresó un número, intenta procesar el texto como un comando
            elif "ayuda" in user_input.lower():
                mostrar_menu()
            
            elif "balance mensual" in user_input.lower():
                try:
                    mes, anio = map(int, user_input.lower().replace('balance mensual', '').strip().split())
                    respuesta = obtener_balance(hojas_de_datos, tipo='mensual', mes=mes, anio=anio)
                    print(f"FinanzasBot: {respuesta}")
                except (ValueError, IndexError):
                    print("FinanzasBot: Formato de comando inválido. Intenta: 'balance mensual <mes> <año>' (ej. 'balance mensual 8 2025')")

            elif "balance semestral" in user_input.lower():
                try:
                    semestre, anio = map(int, user_input.lower().replace('balance semestral', '').strip().split())
                    if semestre not in [1, 2]:
                        raise ValueError
                    respuesta = obtener_balance(hojas_de_datos, tipo='semestral', semestre=semestre, anio=anio)
                    print(f"FinanzasBot: {respuesta}")
                except (ValueError, IndexError):
                    print("FinanzasBot: Formato de comando inválido. Intenta: 'balance semestral <semestre> <año>' (ej. 'balance semestral 1 2025')")

            elif "balance anual" in user_input.lower():
                try:
                    anio = int(user_input.lower().replace('balance anual', '').strip())
                    respuesta = obtener_balance(hojas_de_datos, tipo='anual', anio=anio)
                    print(f"FinanzasBot: {respuesta}")
                except (ValueError, IndexError):
                    print("FinanzasBot: Formato de comando inválido. Intenta: 'balance anual <año>' (ej. 'balance anual 2025')")

            # Comando para listar gastos fijos
            elif "gastos fijos" in user_input.lower():
                respuesta = listar_gastos_fijos(datos_financieros)
                print(f"FinanzasBot: {respuesta}")

            # Comando para pagos pendientes
            elif "pagos pendientes" in user_input.lower():
                respuesta = listar_pagos_pendientes(datos_financieros)
                print(f"FinanzasBot: {respuesta}")

            # Comando para balance total
            elif "dame el balance" == user_input.lower().strip():
                respuesta = obtener_balance(datos_financieros, tipo='total')
                print(f"FinanzasBot: {respuesta}")

            # Comando para dashboard/resumen
            elif "cómo están mis finanzas?" == user_input.lower().strip():
                respuesta = generar_resumen_dashboard(datos_financieros)
                print(f"FinanzasBot: {respuesta}")
            
            # Comando para pagos de empleados
            elif "pagos a empleados" in user_input.lower():
                respuesta = listar_pagos_empleados_semanal(datos_financieros)
                print(f"FinanzasBot: {respuesta}")

            # Comando para cartera de cheques
            elif "cartera de cheques" in user_input.lower():
                respuesta = controlar_cartera_cheques(datos_financieros)
                print(f"FinanzasBot: {respuesta}")
            
            elif "enviar email" in user_input.lower():
                respuesta = generar_reporte_email(datos_financieros)
                print(f"FinanzasBot: {respuesta}")

            # Si no es un comando específico, el bot responde de forma conversacional
            else:
                bot_response = chatbot.get_response(user_input)
                print(f"FinanzasBot: {bot_response}")

        except (KeyboardInterrupt, EOFError, SystemExit):
            break

if __name__ == "__main__":
    iniciar_chat()
