import csv

# Configuración de archivos
input_file = '90084094020.txt'
output_file = '90084094020.csv'

def procesar_archivo():
    with open(input_file, 'r', encoding='utf-8') as f:
        lines = f.readlines()

    processed_rows = []
    
    # Encabezados para Excel
    header = ["Tarjeta", "Cuenta", "Importe", "Saldo", "Fecha", "Hora", "Descripcion", "Producto"]
    processed_rows.append(header)

    i = 0
    while i < len(lines):
        line = lines[i].strip()
        
        # Saltar líneas vacías o encabezados originales
        if not line or "ESTADO DE CUENTA" in line or "Tarjeta" in line:
            i += 1
            continue

        parts = line.split()
        
        # Validar que la línea tenga datos suficientes (mínimo tarjeta, cuenta, montos, fecha)
        if len(parts) < 8:
            i += 1
            continue

        # Extraer datos fijos de la primera línea
        # Estructura: Tarjeta(0) Cuenta(1) Importe(2) Saldo(3) Año(4) Mes(5) Dia(6) Hora(7) ...Resto
        tarjeta = parts[0]
        cuenta = parts[1]
        importe = parts[2]
        saldo = parts[3]
        fecha = f"{parts[6]}/{parts[5]}/{parts[4]}" # Formato DD/MMM/YYYY para Excel
        hora = parts[7]
        
        # El resto de la línea 1 es parte de la descripción
        desc_parte1 = " ".join(parts[8:])
        
        producto = ""
        descripcion_completa = desc_parte1

        # Verificar si la SIGUIENTE línea es una continuación (empieza con espacios/tabulación)
        if i + 1 < len(lines) and (lines[i+1].startswith(' ') or lines[i+1].startswith('\t')):
            linea_2 = lines[i+1].strip()
            partes_linea_2 = linea_2.split()
            
            # En la línea 2, el último número suele ser el producto (0 o 1)
            if partes_linea_2:
                producto = partes_linea_2[-1]
                desc_parte2 = " ".join(partes_linea_2[:-1])
                descripcion_completa = f"{desc_parte1} {desc_parte2}"
            
            i += 2 # Avanzamos 2 líneas porque ya usamos la siguiente
        else:
            # Es una transacción de una sola línea (ej. Abono o Saldo Inicial)
            # El último elemento es el producto
            producto = parts[-1]
            descripcion_completa = " ".join(parts[8:-1])
            i += 1

        # Limpiar comillas si existen para evitar errores en CSV
        descripcion_completa = descripcion_completa.replace('"', '')

        processed_rows.append([tarjeta, cuenta, importe, saldo, fecha, hora, descripcion_completa, producto])

    # Escribir el archivo CSV
    with open(output_file, 'w', newline='', encoding='utf-8-sig') as f:
        writer = csv.writer(f)
        writer.writerows(processed_rows)

    print(f"¡Listo! Archivo creado: {output_file}")

if __name__ == "__main__":
    procesar_archivo()