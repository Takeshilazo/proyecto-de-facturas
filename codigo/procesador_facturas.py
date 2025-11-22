# procesador_facturas.py
import pandas as pd
import os
from datetime import datetime

def generar_factura():
    """
    GENERADOR DE FACTURAS - Crea facturas desde cero con datos del usuario
    """
    print("=" * 60)
    print("🧾 GENERADOR DE FACTURAS")
    print("=" * 60)
    
    # Configurar rutas según tu estructura de carpetas
    carpeta_actual = os.path.dirname(__file__)  # Carpeta 'codigos'
    carpeta_facturas = os.path.join(carpeta_actual, "../facturas/")
    carpeta_resultados = os.path.join(carpeta_actual, "../resultados/")
    
    # Crear carpetas si no existen
    if not os.path.exists(carpeta_facturas):
        os.makedirs(carpeta_facturas)
        print("📁 Carpeta 'facturas' creada")
    
    if not os.path.exists(carpeta_resultados):
        os.makedirs(carpeta_resultados)
        print("📁 Carpeta 'resultados' creada")
    
    # 1. INGRESAR DATOS BÁSICOS
    print("\n1️⃣ INGRESA LOS DATOS DE LA FACTURA:")
    
    numero_factura = input("   Número de factura (ej: F-001): ")
    while not numero_factura:
        print("   ❌ El número de factura es obligatorio")
        numero_factura = input("   Número de factura (ej: F-001): ")
    
    cliente = input("   Nombre del cliente: ")
    while not cliente:
        print("   ❌ El nombre del cliente es obligatorio")
        cliente = input("   Nombre del cliente: ")
    
    fecha = input("   Fecha (YYYY-MM-DD) o Enter para hoy: ")
    
    # Si no ingresa fecha, usar hoy
    if not fecha:
        fecha = datetime.now().strftime("%Y-%m-%d")
    
    # Validar formato de fecha
    try:
        datetime.strptime(fecha, "%Y-%m-%d")
    except ValueError:
        print("   ⚠️  Formato de fecha inválido. Usando fecha de hoy.")
        fecha = datetime.now().strftime("%Y-%m-%d")
    
    # 2. INGRESAR PRODUCTOS
    print("\n2️⃣ INGRESA LOS PRODUCTOS VENDIDOS:")
    productos = []
    
    while True:
        print(f"\n   Producto #{len(productos) + 1}:")
        nombre = input("   Nombre del producto: ")
        if not nombre:  # Si no ingresa nombre, terminar
            if len(productos) == 0:
                print("   ❌ Debes agregar al menos un producto")
                continue
            else:
                break
        
        try:
            cantidad = int(input("   Cantidad: "))
            precio = float(input("   Precio unitario: $"))
            
            if cantidad <= 0 or precio <= 0:
                print("   ❌ La cantidad y precio deben ser mayores a 0")
                continue
                
        except ValueError:
            print("   ❌ Error: La cantidad y precio deben ser números válidos")
            continue
        
        productos.append({
            'nombre': nombre,
            'cantidad': cantidad,
            'precio': precio,
            'subtotal': cantidad * precio
        })
        
        continuar = input("   ¿Agregar otro producto? (s/n): ")
        if continuar.lower() != 's':
            break
    
    # 3. CALCULAR TOTALES
    subtotal = sum(producto['subtotal'] for producto in productos)
    iva = subtotal * 0.16  # 16% de IVA
    total = subtotal + iva
    
    # 4. CREAR ESTRUCTURA DE LA FACTURA
    datos_factura = [
        ['FACTURA', numero_factura, '', ''],
        ['CLIENTE', cliente, '', ''],
        ['FECHA', fecha, '', ''],
        ['', '', '', ''],
        ['PRODUCTO', 'CANTIDAD', 'PRECIO UNITARIO', 'SUBTOTAL']
    ]
    
    # Agregar productos
    for producto in productos:
        datos_factura.append([
            producto['nombre'],
            producto['cantidad'],
            f"${producto['precio']:,.2f}",
            f"${producto['subtotal']:,.2f}"
        ])
    
    # Líneas vacías y totales
    datos_factura.extend([
        ['', '', '', ''],
        ['', '', 'SUBTOTAL:', f"${subtotal:,.2f}"],
        ['', '', 'IVA (16%):', f"${iva:,.2f}"],
        ['', '', 'TOTAL:', f"${total:,.2f}"],
        ['', '', '', ''],
        ['¡GRACIAS POR SU COMPRA!', '', '', '']
    ])
    
    # 5. GUARDAR FACTURA EN EXCEL
    # Limpiar el número de factura para el nombre del archivo
    nombre_limpio = numero_factura.replace('-', '_').replace(' ', '_')
    nombre_archivo = f"factura_{nombre_limpio}.xlsx"
    ruta_completa = os.path.join(carpeta_facturas, nombre_archivo)
    
    # Verificar si el archivo ya existe
    if os.path.exists(ruta_completa):
        sobrescribir = input(f"   ⚠️  El archivo {nombre_archivo} ya existe. ¿Sobrescribir? (s/n): ")
        if sobrescribir.lower() != 's':
            print("   ❌ Operación cancelada")
            return
    
    # CREAR Y GUARDAR EL ARCHIVO EXCEL
    try:
        df = pd.DataFrame(datos_factura)
        df.to_excel(ruta_completa, index=False, header=False)
        
        # 6. MOSTRAR RESUMEN
        print("\n" + "=" * 60)
        print("🎉 FACTURA CREADA EXITOSAMENTE!")
        print("=" * 60)
        print(f"📄 Archivo: {nombre_archivo}")
        print(f"👤 Cliente: {cliente}")
        print(f"📅 Fecha: {fecha}")
        print(f"💰 Subtotal: ${subtotal:,.2f}")
        print(f"💰 IVA (16%): ${iva:,.2f}")
        print(f"💰 Total: ${total:,.2f}")
        print(f"📂 Guardado en: {carpeta_facturas}")
        
        print("\n📋 DETALLE DE PRODUCTOS:")
        for i, producto in enumerate(productos, 1):
            print(f"   {i}. {producto['nombre']} - {producto['cantidad']} x ${producto['precio']:,.2f} = ${producto['subtotal']:,.2f}")
            
    except Exception as e:
        print(f"❌ Error al guardar la factura: {e}")

def menu_principal():
    """
    Menú principal del generador de facturas
    """
    while True:
        print("\n" + "=" * 50)
        print("🏪 GENERADOR DE FACTURAS")
        print("=" * 50)
        print("1. 🧾 CREAR NUEVA FACTURA")
        print("2. 📂 VER FACTURAS EXISTENTES")
        print("3. 🚪 SALIR")
        print("=" * 50)
        
        opcion = input("Selecciona una opción (1-3): ")
        
        if opcion == "1":
            generar_factura()
        elif opcion == "2":
            # Mostrar facturas existentes
            carpeta_actual = os.path.dirname(__file__)
            carpeta_facturas = os.path.join(carpeta_actual, "../facturas/")
            
            if os.path.exists(carpeta_facturas):
                archivos = [f for f in os.listdir(carpeta_facturas) if f.endswith('.xlsx')]
                if archivos:
                    print(f"\n📂 Facturas encontradas ({len(archivos)}):")
                    for archivo in archivos:
                        print(f"   📄 {archivo}")
                else:
                    print("\n📂 No hay facturas guardadas")
            else:
                print("\n📂 La carpeta 'facturas' no existe")
                
        elif opcion == "3":
            print("¡Hasta pronto! 👋")
            break
        else:
            print("❌ Opción no válida. Intenta de nuevo.")

# Ejecutar el programa
if __name__ == "__main__":
    menu_principal()