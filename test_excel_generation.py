import sys
import os
sys.path.insert(0, '.')
from entregable import procesar_archivo_txt, exportar_a_excel

# Procesar el archivo TXT
input_file = "90084094020.txt"
output_file = "90084094020_salida.xlsx"

print(f"Procesando archivo: {input_file}")
df = procesar_archivo_txt(input_file)
print(f"✓ Datos parseados: {len(df)} filas")

# Generar Excel
print(f"\nGenerando Excel: {output_file}")
try:
    exportar_a_excel(df, output_file, "90084094020", "90084094020")
    print(f"✓ Excel generado exitosamente")
except Exception as e:
    print(f"✗ Error: {e}")
    import traceback
    traceback.print_exc()

# Verificar existencia del archivo
if os.path.exists(output_file):
    file_size = os.path.getsize(output_file)
    print(f"\n✓ Archivo encontrado:")
    print(f"  - Ruta: {os.path.abspath(output_file)}")
    print(f"  - Tamaño: {file_size} bytes")
else:
    print(f"\n✗ Archivo no encontrado en: {os.path.abspath(output_file)}")

# Listar directorio actual
print(f"\n=== Archivos en directorio actual ({os.getcwd()}) ===")
for item in os.listdir('.'):
    if item.endswith('.xlsx'):
        print(f"  - {item}")
