import pandas as pd
import os

# Crear archivo Excel de ejemplo
excel_path = r'd:\trabajo\Sistema_Paola\ejemplo_productos.xlsx'

# Datos de ejemplo
datos = {
    'codigo': ['PRD001', 'PRD002', 'PRD003', 'PRD004'],
    'nombre': ['Laptop Dell', 'Mouse Logitech', 'Teclado Mecánico', 'Monitor Samsung'],
    'descripcion': ['Laptop 15 pulgadas', 'Mouse inalámbrico', 'Teclado gaming RGB', 'Monitor 24 pulgadas'],
    'precio_compra': [600.00, 25.00, 80.00, 180.00],
    'precio_venta': [799.99, 35.99, 120.00, 249.99],
    'stock': [10, 50, 25, 15]
}

df = pd.DataFrame(datos)
df.to_excel(excel_path, index=False, engine='openpyxl')

print(f"✓ Archivo Excel creado en: {excel_path}")
print(f"\nContenido:")
print(df)
