# Generador Excel — Estado de Cuenta Walmart (Vale)

Herramienta de escritorio en Python que convierte archivos de texto de **estados de cuenta de Vales Walmart** a hojas de cálculo Excel con formato corporativo Walmart Tech.

---

## Descripción

La aplicación lee un archivo `.txt` con el estado de cuenta de un asociado, extrae los datos de transacciones y genera un archivo `.xlsx` con:

- Encabezado con el nombre del asociado y branding Walmart Tech (navy `#041E42` y azul `#0071CE`).
- Tabla de transacciones con columnas: **Tarjeta, Cuenta, Monto Anterior, 💰 Saldo Real, Fecha, Hora, Descripción**.
- Columna de saldo resaltada en verde con bordes dorados.
- Bloque prominente de **saldo final** al pie de la tabla.
- Logo Walmart generado automáticamente (requiere Pillow).

---

## Requisitos del sistema

| Componente | Versión mínima |
|---|---|
| Python | 3.8 o superior |
| Sistema operativo | Windows 10/11, macOS, Linux |
| tkinter | Incluido en la instalación estándar de Python |

> **Nota para macOS/Linux:** `tkinter` puede requerir instalación separada:
> - macOS (Homebrew): `brew install python-tk`
> - Ubuntu/Debian: `sudo apt-get install python3-tk`

---

## Dependencias Python

| Paquete | Uso |
|---|---|
| `pandas` | Procesamiento y manipulación de datos |
| `openpyxl` | Generación y formateo de archivos Excel |
| `Pillow` | Generación del logo Walmart (opcional, pero recomendado) |

---

## Instalación

### 1. Clonar o descargar el repositorio

```bash
git clone https://github.com/TU_USUARIO/generador-excel-estado-cuenta-walmart.git
cd generador-excel-estado-cuenta-walmart
```

### 2. (Recomendado) Crear un entorno virtual

```bash
python -m venv venv

# Windows
venv\Scripts\activate

# macOS / Linux
source venv/bin/activate
```

### 3. Instalar dependencias

```bash
pip install -r requirements.txt
```

---

## Uso

### Ejecutar la aplicación

```bash
python entregable.py
```

Se abrirá una ventana con el título **"Generador Excel Estado de Cuenta"**.

### Pasos en la interfaz

1. Haz clic en **"Seleccionar archivo TXT y Procesar"**.
2. En el explorador de archivos, selecciona el archivo `.txt` de estado de cuenta.  
   > El nombre del archivo **debe contener el número de asociado** (ej. `123456.txt` o `estado_90084094.txt`).
3. Elige la ubicación y nombre para guardar el archivo Excel de salida.
4. Espera el mensaje de confirmación: **"Archivo Excel creado correctamente"**.

---

## Formato del archivo TXT de entrada

El archivo de texto debe contener líneas con el siguiente formato de columnas separadas por espacios:

```
<Tarjeta> <Cuenta> <MontoAnterior> <SaldoRestante> <AñoFecha> <MesFecha> <DíaFecha> <Hora> <Descripción...>
```

**Ejemplo de línea:**
```
1234567890123456 9876543210 1500.00 850.50 2024 03 15 14:32:00 COMPRA SUPERMERCADO WALMART
```

- Las líneas que comienzan con espacio o tabulación son continuación de la descripción de la línea anterior.
- Las líneas que contienen `ESTADO DE CUENTA` o `Tarjeta` son ignoradas (encabezados).
- La fecha se reordena automáticamente al formato `DD/MM/AAAA`.

---

## Archivo de salida

El Excel generado incluye:

| Elemento | Descripción |
|---|---|
| Hoja `Estado de Cuenta` | Tabla completa de transacciones |
| Fila 1 | Encabezado con nombre del archivo y número de asociado |
| Filas de datos | Transacciones con formato Walmart Tech |
| Columna verde | Saldo Real destacado con fondo verde y borde dorado |
| Bloque final | Saldo actual del asociado en fuente grande |
| Logo | Logo Walmart generado con Pillow (si está instalado) |

---

## Manejo de errores comunes

| Error | Causa | Solución |
|---|---|---|
| "No se encontró número de asociado" | El nombre del archivo no contiene dígitos | Renombrar el archivo incluyendo el número (ej. `12345.txt`) |
| "Archivo ocupado o permisos denegados" | El Excel de destino está abierto en Excel | Cerrar el archivo Excel y reintentar |
| Logo no aparece | Pillow no está instalado | `pip install pillow` |

---

## Estructura del proyecto

```
generador-excel-estado-cuenta-walmart/
├── entregable.py      # Script principal con toda la lógica
├── requirements.txt   # Dependencias Python
└── README.md          # Este archivo
```

---

## Licencia

Uso interno — Walmart Tech / Softtek.
