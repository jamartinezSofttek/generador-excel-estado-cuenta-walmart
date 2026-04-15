import tkinter as tk
from tkinter import filedialog, messagebox
import pandas as pd
import os
import re
import tempfile
import math
from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.drawing.image import Image as XLImage

def _crear_logo_walmart(path: str, width: int = 340, height: int = 110) -> None:
    """
    Genera un PNG con el 'spark' de Walmart (6 pétalos elípticos amarillos #FFC220)
    y el texto 'Walmart' en azul navy #041E42, sobre fondo blanco.
    Requiere Pillow (pip install pillow).
    """
    try:
        from PIL import Image, ImageDraw, ImageFont
    except ImportError:
        return  # Si Pillow no está disponible, no se dibuja

    # Fondo blanco
    img = Image.new("RGBA", (width, height), (255, 255, 255, 255))

    # ── Spark: 6 pétalos elípticos rotados a 0°, 60°, 120°, 180°, 240°, 300° ─
    spark_yellow = (255, 194, 32, 255)   # #FFC220 — amarillo Walmart oficial
    cx, cy = 55, height // 2             # centro del spark
    petal_long = 30                      # semilargo del pétalo (eje mayor)
    petal_short = 9                      # semianchura del pétalo (eje menor)

    for p in range(6):
        angle_deg = p * 60
        # Crear lienzo temporal para el pétalo
        pw = petal_long * 2 + 4
        ph = petal_short * 2 + 4
        petal_img = Image.new("RGBA", (pw, ph), (0, 0, 0, 0))
        petal_draw = ImageDraw.Draw(petal_img)
        petal_draw.ellipse([2, 2, pw - 2, ph - 2], fill=spark_yellow)

        # Rotar el pétalo
        rotated = petal_img.rotate(-angle_deg, expand=True)

        # Pegar centrado en (cx, cy)
        ox = cx - rotated.width // 2
        oy = cy - rotated.height // 2
        img.paste(rotated, (ox, oy), rotated)

    # ── Texto "Walmart" ───────────────────────────────────────────────────────
    draw = ImageDraw.Draw(img)
    navy_color = (4, 30, 66, 255)   # #041E42
    text = "Walmart"
    font_size = 44
    font = None
    for font_path in [
        "C:/Windows/Fonts/arialbd.ttf",
        "C:/Windows/Fonts/arial.ttf",
        "arial.ttf",
    ]:
        try:
            font = ImageFont.truetype(font_path, font_size)
            break
        except Exception:
            continue
    if font is None:
        font = ImageFont.load_default()

    bbox = draw.textbbox((0, 0), text, font=font)
    th = bbox[3] - bbox[1]
    tx = cx + 42                        # a la derecha del spark
    ty = (height - th) // 2 - bbox[1]
    draw.text((tx, ty), text, font=font, fill=navy_color)

    img.save(path, "PNG")


def procesar_archivo_txt(input_file: str) -> pd.DataFrame:
    """
    Procesa el archivo TXT y retorna los datos en un DataFrame,
    excluyendo el campo Producto.
    :param input_file: Ruta al archivo .txt de estado de cuenta
    :return: DataFrame procesado con columnas correctas
    """
    processed_rows = []
    header = ["Tarjeta", "Cuenta", "Monto Anterior", "Saldo Restante", "Fecha", "Hora", "Descripción"]

    with open(input_file, 'r', encoding='utf-8') as f:
        lines = f.readlines()

    i = 0
    while i < len(lines):
        line = lines[i].strip()
        if not line or "ESTADO DE CUENTA" in line or "Tarjeta" in line:
            i += 1
            continue
        parts = line.split()
        if len(parts) < 8:
            i += 1
            continue
        tarjeta = parts[0]
        cuenta = parts[1]
        importe = parts[2]
        saldo = parts[3]
        fecha = f"{parts[6]}/{parts[5]}/{parts[4]}"
        hora = parts[7]
        desc_parte1 = " ".join(parts[8:])
        descripcion_completa = desc_parte1
        if i + 1 < len(lines) and (lines[i+1].startswith(' ') or lines[i+1].startswith('\t')):
            linea_2 = lines[i+1].strip()
            partes_linea_2 = linea_2.split()
            if partes_linea_2:
                desc_parte2 = " ".join(partes_linea_2[:-1])
                descripcion_completa = f"{desc_parte1} {desc_parte2}"
            i += 2
        else:
            descripcion_completa = " ".join(parts[8:-1])
            i += 1
        descripcion_completa = descripcion_completa.replace('"', '')
        processed_rows.append([tarjeta, cuenta, importe, saldo, fecha, hora, descripcion_completa])

    df = pd.DataFrame(processed_rows, columns=header)
    return df

def exportar_a_excel(df: pd.DataFrame, output_file: str, asociado: str, base_name: str) -> None:
    """
    Exporta el DataFrame a un Excel con formato y colores de Walmart Tech,
    encabezado personalizado, y sin columna Producto.
    :param df: DataFrame con los datos procesados
    :param output_file: Ruta de destino para el archivo .xlsx
    :param asociado: Número de asociado (extraído del nombre del archivo)
    :param base_name: Nombre base del archivo
    """
    # Colores Walmart Tech
    azul_tech_oscuro = "041E42"   # Navy oscuro primario (Walmart Tech)
    azul_tech = "0071CE"          # Azul Walmart secundario
    acento_tech = "00A8E0"        # Teal/azul eléctrico de acento
    gris_titulo = "2B2B2B"
    blanco = "FFFFFF"

    with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
        df.to_excel(writer, index=False, sheet_name='Estado de Cuenta', startrow=2)

    wb = load_workbook(output_file)
    ws = wb["Estado de Cuenta"]

    # Encabezado principal (navy Walmart Tech, letras blancas)
    encabezado = f"Estado de Cuenta - {base_name} - Asociado: {asociado}"
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(df.columns))
    cell = ws.cell(row=1, column=1)
    cell.value = encabezado
    cell.font = Font(size=16, bold=True, color=blanco)
    cell.fill = PatternFill(start_color=azul_tech_oscuro, end_color=azul_tech_oscuro, fill_type="solid")
    cell.alignment = Alignment(horizontal="center", vertical="center")

    # Formato de header de la tabla (azul Walmart Tech + teal de acento)
    fill_header = PatternFill(start_color=azul_tech, end_color=azul_tech, fill_type="solid")
    font_header = Font(bold=True, color=blanco)
    border_header = Border(
        left=Side(style='thick', color=acento_tech),
        right=Side(style='thick', color=acento_tech),
        top=Side(style='thick', color=acento_tech),
        bottom=Side(style='thick', color=acento_tech)
    )
    header_row = 3

    for col in range(1, len(df.columns) + 1):
        cell = ws.cell(row=header_row, column=col)
        cell.font = font_header
        cell.fill = fill_header
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border_header

    # Bordes y formato para celdas de datos (bordes teal tech, texto oscuro centrado)
    border_data = Border(
        left=Side(style='thin', color=acento_tech),
        right=Side(style='thin', color=acento_tech),
        top=Side(style='thin', color=acento_tech),
        bottom=Side(style='thin', color=acento_tech)
    )
    font_data = Font(size=11, color=gris_titulo)

    for row in ws.iter_rows(min_row=header_row+1, max_row=ws.max_row,
                           min_col=1, max_col=len(df.columns)):
        for cell in row:
            cell.border = border_data
            cell.font = font_data
            cell.alignment = Alignment(horizontal="center", vertical="center")

    # Ajuste del ancho de columna
    for i, col in enumerate(df.columns, 1):
        ws.column_dimensions[ws.cell(row=header_row, column=i).column_letter].width = 19

    # ── Formato especial para la columna "Saldo Restante" (columna 4) ──────────
    # Colores destacados para el saldo real
    verde_saldo = "1B7A3E"       # Verde oscuro profesional para el encabezado
    verde_claro = "D6F0E0"       # Verde muy suave para el fondo de los datos
    verde_texto = "0D4C27"       # Verde oscuro para el texto de los datos
    dorado_borde = "F5A623"      # Dorado para el borde que llama la atención

    col_saldo = list(df.columns).index("Saldo Restante") + 1  # 1-based

    # Encabezado de la columna Saldo Restante — verde oscuro, fuente grande con símbolo
    cell_saldo_header = ws.cell(row=header_row, column=col_saldo)
    cell_saldo_header.value = "💰 Saldo Real"
    cell_saldo_header.font = Font(bold=True, size=13, color="FFFFFF")
    cell_saldo_header.fill = PatternFill(start_color=verde_saldo, end_color=verde_saldo, fill_type="solid")
    cell_saldo_header.alignment = Alignment(horizontal="center", vertical="center")
    cell_saldo_header.border = Border(
        left=Side(style='thick', color=dorado_borde),
        right=Side(style='thick', color=dorado_borde),
        top=Side(style='thick', color=dorado_borde),
        bottom=Side(style='thick', color=dorado_borde)
    )

    # Ancho extra para la columna de saldo real
    ws.column_dimensions[cell_saldo_header.column_letter].width = 22

    # Celdas de datos de la columna Saldo Restante — fondo verde suave, texto verde oscuro en negrita
    border_saldo = Border(
        left=Side(style='medium', color=dorado_borde),
        right=Side(style='medium', color=dorado_borde),
        top=Side(style='thin', color=dorado_borde),
        bottom=Side(style='thin', color=dorado_borde)
    )
    for row_idx in range(header_row + 1, ws.max_row + 1):
        cell_s = ws.cell(row=row_idx, column=col_saldo)
        cell_s.font = Font(bold=True, size=12, color=verde_texto)
        cell_s.fill = PatternFill(start_color=verde_claro, end_color=verde_claro, fill_type="solid")
        cell_s.alignment = Alignment(horizontal="center", vertical="center")
        cell_s.border = border_saldo

    # ── BLOQUE PROMINENTE: SALDO FINAL DEL USUARIO ───────────────────────────
    # Obtener el último valor de Saldo Restante como saldo final del usuario
    saldo_final = df["Saldo Restante"].iloc[-1] if len(df) > 0 else "N/D"

    # Posición: 3 filas debajo del último dato de la tabla
    ultima_fila_datos = ws.max_row
    fila_bloque = ultima_fila_datos + 3
    num_cols = len(df.columns)

    # Colores para el bloque de saldo final
    verde_brillante = "00A86B"   # Verde esmeralda intenso
    dorado_fuerte = "F5A623"     # Dorado llamativo para borde
    blanco_puro = "FFFFFF"

    # Fila 1 del bloque: etiqueta "TU SALDO ACTUAL ES:"
    ws.merge_cells(
        start_row=fila_bloque, start_column=1,
        end_row=fila_bloque, end_column=num_cols
    )
    cell_label = ws.cell(row=fila_bloque, column=1)
    cell_label.value = "💳  TU SALDO ACTUAL ES:"
    cell_label.font = Font(size=18, bold=True, color=blanco_puro)
    cell_label.fill = PatternFill(start_color="041E42", end_color="041E42", fill_type="solid")
    cell_label.alignment = Alignment(horizontal="center", vertical="center")
    cell_label.border = Border(
        left=Side(style='thick', color=dorado_fuerte),
        right=Side(style='thick', color=dorado_fuerte),
        top=Side(style='thick', color=dorado_fuerte),
        bottom=Side(style='thin', color=dorado_fuerte)
    )
    ws.row_dimensions[fila_bloque].height = 36

    # Fila 2 del bloque: valor del saldo en grande
    fila_valor = fila_bloque + 1
    ws.merge_cells(
        start_row=fila_valor, start_column=1,
        end_row=fila_valor, end_column=num_cols
    )
    cell_valor = ws.cell(row=fila_valor, column=1)
    cell_valor.value = f"  {saldo_final}  "
    cell_valor.font = Font(size=32, bold=True, color=blanco_puro)
    cell_valor.fill = PatternFill(start_color=verde_brillante, end_color=verde_brillante, fill_type="solid")
    cell_valor.alignment = Alignment(horizontal="center", vertical="center")
    cell_valor.border = Border(
        left=Side(style='thick', color=dorado_fuerte),
        right=Side(style='thick', color=dorado_fuerte),
        top=Side(style='thin', color=dorado_fuerte),
        bottom=Side(style='thin', color=dorado_fuerte)
    )
    ws.row_dimensions[fila_valor].height = 60

    # Fila 3 del bloque: mensaje "Este es tu saldo" con branding Walmart
    fila_mensaje = fila_valor + 1
    ws.merge_cells(
        start_row=fila_mensaje, start_column=1,
        end_row=fila_mensaje, end_column=num_cols
    )
    cell_msg = ws.cell(row=fila_mensaje, column=1)
    cell_msg.value = "Este es tu saldo"
    cell_msg.font = Font(size=20, bold=True, color="041E42")
    cell_msg.fill = PatternFill(start_color=dorado_fuerte, end_color=dorado_fuerte, fill_type="solid")
    cell_msg.alignment = Alignment(horizontal="center", vertical="center")
    cell_msg.border = Border(
        left=Side(style='thick', color=dorado_fuerte),
        right=Side(style='thick', color=dorado_fuerte),
        top=Side(style='thin', color=dorado_fuerte),
        bottom=Side(style='thick', color=dorado_fuerte)
    )
    ws.row_dimensions[fila_mensaje].height = 50

    # ── Logo de Walmart embebido debajo del bloque ────────────────────────────
    logo_path = os.path.join(tempfile.gettempdir(), "walmart_spark_logo.png")
    _crear_logo_walmart(logo_path, width=300, height=100)
    if os.path.exists(logo_path):
        try:
            logo_img = XLImage(logo_path)
            logo_img.width = 300
            logo_img.height = 100
            # Anclar la imagen 2 filas debajo del bloque de saldo
            fila_logo = fila_mensaje + 2
            # Columna central aproximada
            col_logo_letter = ws.cell(row=fila_logo, column=max(1, num_cols // 2 - 1)).column_letter
            ws.add_image(logo_img, f"{col_logo_letter}{fila_logo}")
        except Exception:
            pass  # Si falla la imagen, continuar sin ella

    wb.save(output_file)

def seleccionar_y_procesar():
    """
    Selecciona archivo TXT y pregunta al usuario dónde y con qué nombre guardar el Excel.
    Exporta el resultado a Excel con formato,
    extrayendo automáticamente el número de asociado del nombre del archivo.
    Si ocurre un error de permiso al guardar, muestra mensaje y no cierra el programa.
    """
    file_path = filedialog.askopenfilename(
        title="Selecciona archivo de estado de cuenta (TXT)",
        filetypes=[("Text files", "*.txt"), ("All files", "*.*")]
    )
    if not file_path:
        messagebox.showinfo("Información", "No se seleccionó ningún archivo.")
        return

    base, _ = os.path.splitext(os.path.basename(file_path))
    # Buscar el primer grupo de dígitos en el nombre del archivo
    match = re.search(r'\d+', base)
    if not match:
        messagebox.showerror(
            "Error",
            "No se encontró un número de asociado en el nombre del archivo.\n"
            "El nombre del archivo debe contener el número de asociado (ejemplo: 123456.txt)."
        )
        return
    asociado = match.group()

    try:
        df = procesar_archivo_txt(file_path)
    except Exception as e:
        messagebox.showerror("Error", f"Error al procesar el archivo: {e}")
        return

    # Preguntar al usuario dónde y con qué nombre guardar el archivo Excel
    save_path = filedialog.asksaveasfilename(
        title="¿Dónde deseas guardar el archivo Excel?",
        initialfile=base + ".xlsx",
        defaultextension=".xlsx",
        filetypes=[("Excel files", "*.xlsx")]
    )
    if not save_path:
        messagebox.showinfo("Cancelado", "No se seleccionó una ruta para guardar el Excel.")
        return

    try:
        exportar_a_excel(df, save_path, asociado, base)
        messagebox.showinfo("Éxito", f"Archivo Excel creado correctamente en\n{save_path}")
    except PermissionError:
        messagebox.showerror(
            "Archivo ocupado o permisos denegados",
            "No se pudo guardar el archivo Excel porque está abierto o bloqueado.\n"
            "Por favor, cierre cualquier aplicación que lo esté usando (por ejemplo Excel) y vuelva a intentar."
        )
        return
    except Exception as e:
        import traceback
        traceback.print_exc()
        messagebox.showerror("Error", f"Error al exportar Excel: {e}")
        return

def main():
    """Arranca la aplicación con ventana principal."""
    root = tk.Tk()
    root.title("Generador Excel Estado de Cuenta")
    root.geometry("400x220")
    root.resizable(False, False)

    label = tk.Label(root, text="Estados de Cuenta - Vale", font=("Arial", 14), pady=20)
    label.pack()
    btn = tk.Button(root, text="Seleccionar archivo TXT y Procesar",
                    command=seleccionar_y_procesar,
                    font=("Arial", 12), bg="#041E42", fg="white", padx=10, pady=10)
    btn.pack()

    root.mainloop()

if __name__ == "__main__":
    main()
