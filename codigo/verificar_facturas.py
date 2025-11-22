# verificar_facturas.py
import pandas as pd
import os

def verificar_estructura():
    """
    VERIFICA que las facturas tengan la estructura correcta
    """
    print("=" * 60)
    print("VERIFICADOR DE FACTURAS")
    print("=" * 60)
    
    # Rutas
    carpeta_facturas = "../facturas/"
    carpeta_generadas = "../facturas_generadas/"
    
    print(" VERIFICANDO ESTRUCTURA...\n")
    
    # 1. Verificar carpeta facturas existentes
    print("1.  CARPETA 'facturas/' (Facturas existentes):")
    if os.path.exists(carpeta_facturas):
        archivos = [f for f in os.listdir(carpeta_facturas) if f.endswith('.xlsx')]
        print(f"   EXISTE - {len(archivos)} archivos Excel")
        
        for archivo in archivos:
            tamaño = os.path.getsize(os.path.join(carpeta_facturas, archivo))
            print(f"  {archivo} ({tamaño} bytes)")
    else:
        print("   NO EXISTE - Creala manualmente")
    
    print("\n2.  CARPETA 'facturas_generadas/' (Facturas nuevas):")
    if os.path.exists(carpeta_generadas):
        archivos = [f for f in os.listdir(carpeta_generadas) if f.endswith('.xlsx')]
        print(f"    EXISTE - {len(archivos)} archivos Excel")
        
        for archivo in archivos:
            tamaño = os.path.getsize(os.path.join(carpeta_generadas, archivo))
            print(f"      📄 {archivo} ({tamaño} bytes)")
    else:
        print("   NO EXISTE - Se creará automáticamente al generar facturas")
    
    print("\n3.  VERIFICANDO ESTRUCTURA DE ARCHIVOS...")
    
    # Verificar estructura de cada factura
    if os.path.exists(carpeta_facturas):
        archivos = [f for f in os.listdir(carpeta_facturas) if f.endswith('.xlsx')]
        
        for archivo in archivos:
            print(f"\n   ANALIZANDO: {archivo}")
            try:
                df = pd.read_excel(os.path.join(carpeta_facturas, archivo), header=None)
                
                # Verificar campos importantes
                checks = {
                    "Tiene número de factura": pd.notna(df.iloc[0, 1]),
                    "Tiene nombre de cliente": pd.notna(df.iloc[1, 1]), 
                    "Tiene fecha": pd.notna(df.iloc[2, 1]),
                    "Tiene productos": len(df) > 5,
                    "Tiene total": pd.notna(df.iloc[8, 2]) if len(df) > 8 else False
                }
                
                for check, resultado in checks.items():
                    if resultado:
                        print(f"       {check}")
                    else:
                        print(f"       {check}")
                        
            except Exception as e:
                print(f"      ERROR: {e}")
    
    print("\n" + "=" * 60)
    print(" RECOMENDACIONES:")
    
    if not os.path.exists(carpeta_facturas) or not any(f.endswith('.xlsx') for f in os.listdir(carpeta_facturas) if os.path.exists(carpeta_facturas)):
        print(" Ejecuta 'generador_facturas.py' para crear tus primeras facturas")
    
    print("Usa 'procesador_facturas.py' para analizar las facturas")
    print("=" * 60)

def verificar_problemas_comunes():
    """
    Detecta problemas comunes en las facturas
    """
    print("\n🔧 BUSCANDO PROBLEMAS COMUNES...")
    
    carpeta_facturas = "../facturas/"
    
    if not os.path.exists(carpeta_facturas):
        return
    
    problemas = []
    
    for archivo in os.listdir(carpeta_facturas):
        if archivo.endswith('.xlsx'):
            try:
                df = pd.read_excel(os.path.join(carpeta_facturas, archivo), header=None)
                
                # Verificar problemas
                if len(df) < 9:
                    problemas.append(f"{archivo}: Muy pocas filas")
                
                if pd.isna(df.iloc[0, 1]):
                    problemas.append(f"{archivo}: Sin número de factura")
                    
                if pd.isna(df.iloc[8, 2]) if len(df) > 8 else True:
                    problemas.append(f"{archivo}: Sin total")
                    
            except Exception as e:
                problemas.append(f"{archivo}: Error de lectura - {e}")
    
    if problemas:
        print(" PROBLEMAS ENCONTRADOS:")
        for problema in problemas:
            print(f"   - {problema}")
    else:
        print(" No se encontraron problemas")

def mostrar_estadisticas_rapidas():
    """
    Muestra estadísticas rápidas de las facturas
    """
    print("\nESTADÍSTICAS RÁPIDAS:")
    
    carpeta_facturas = "../facturas/"
    
    if not os.path.exists(carpeta_facturas):
        return
    
    archivos = [f for f in os.listdir(carpeta_facturas) if f.endswith('.xlsx')]
    
    if not archivos:
        return
    
    print(f"    Total de facturas: {len(archivos)}")
    
    # Calcular tamaño total
    tamaño_total = sum(os.path.getsize(os.path.join(carpeta_facturas, f)) for f in archivos)
    print(f"    Espacio usado: {tamaño_total / 1024:.1f} KB")
    
    # Ver fechas de modificación
    from datetime import datetime
    fechas = [datetime.fromtimestamp(os.path.getmtime(os.path.join(carpeta_facturas, f))) for f in archivos]
    if fechas:
        mas_reciente = max(fechas)
        print(f"    Más reciente: {mas_reciente.strftime('%Y-%m-%d %H:%M')}")

def menu_verificador():
    """
    Menú del verificador
    """
    while True:
        print("\n" + "=" * 50)
        print(" VERIFICADOR DE FACTURAS - MENÚ")
        print("=" * 50)
        print("1.  VERIFICAR ESTRUCTURA COMPLETA")
        print("2.  BUSCAR PROBLEMAS")
        print("3.  ESTADÍSTICAS RÁPIDAS")
        print("4.  SALIR")
        print("=" * 50)
        
        opcion = input("Selecciona una opción (1-4): ")
        
        if opcion == "1":
            verificar_estructura()
        elif opcion == "2":
            verificar_problemas_comunes()
        elif opcion == "3":
            mostrar_estadisticas_rapidas()
        elif opcion == "4":
            print("bay")
            break
        else:
            print("Opción no válida")

# Ejecutar el verificador
if __name__ == "__main__":
    menu_verificador()