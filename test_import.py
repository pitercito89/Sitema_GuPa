import sys

sys.path.append(r'd:\trabajo\Sistema_Paola')



import pandas as pd

from base_datos import crear_base_datos, importar_desde_excel, get_db_path

import os

import sqlite3



# Crear base de datos limpia

db_path = get_db_path()

if os.path.exists(db_path):

    os.remove(db_path)

    print("BD anterior eliminada")



crear_base_datos()

print("✓ BD creada")



# Crear archivo Excel de ejemplo

excel_path = r'd:\trabajo\Sistema_Paola\test_productos.xlsx'

df_test = pd.DataFrame({

    'codigo': ['P001', 'P002', 'P003'],

    'nombre': ['Producto A', 'Producto B', 'Producto C'],

    'descripcion': ['Desc A', 'Desc B', 'Desc C'],

    'precio_compra': [10.00, 20.00, 15.00],

    'precio_venta': [15.00, 30.00, 22.50],

    'stock': [100, 50, 75]

})

df_test.to_excel(excel_path, index=False)

print(f"✓ Archivo Excel creado: {excel_path}")



# Probar importación

try:

    resultado = importar_desde_excel(excel_path)

    print("\n=== RESULTADO DE IMPORTACIÓN ===")

    print(f"Insertados: {resultado['inserted']}")

    print(f"Actualizados: {resultado['updated']}")

    print(f"Omitidos: {resultado['skipped']}")

    print(f"Total filas: {resultado.get('total_filas')}")

    if resultado['errors']:

        print(f"Errores: {len(resultado['errors'])}")

        for e in resultado['errors']:

            print(f"  - {e}")

    

    # Verificar BD

    conn = sqlite3.connect(db_path)

    cursor = conn.cursor()

    cursor.execute("SELECT COUNT(*) FROM productos")

    count = cursor.fetchone()[0]

    cursor.execute("SELECT codigo, nombre, stock FROM productos")

    rows = cursor.fetchall()

    conn.close()

    

    print(f"\n✓ Total productos en BD: {count}")

    for r in rows:

        print(f"  {r[0]:5} | {r[1]:20} | Stock: {r[2]}")

        

except Exception as e:

    print(f"✗ Error: {e}")

    import traceback

    traceback.print_exc()

