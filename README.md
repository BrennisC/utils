# Conversor PPT/PPTX a PDF

Un script en Python para convertir archivos de PowerPoint (PPT/PPTX) a PDF de forma automática y eficiente.

## 🚀 Características

- **Multiplataforma**: Funciona en Windows, macOS y Linux
- **Dos métodos de conversión**:
  - Windows: Utiliza PowerPoint directamente (requiere PowerPoint instalado)
  - LibreOffice: Funciona en cualquier sistema operativo
- **Conversión por lotes**: Convierte múltiples archivos de una vez
- **Detección automática**: Selecciona el mejor método según tu sistema operativo

## 📋 Requisitos

### Para Windows (método PowerPoint)

- Microsoft PowerPoint instalado
- `pywin32`: Instalar con `pip install pywin32`

### Para todos los sistemas (método LibreOffice)

- LibreOffice instalado: [Descargar LibreOffice](https://www.libreoffice.org/)

## 🛠️ Instalación

1. **Clona o descarga este repositorio**
2. **Instala las dependencias** (solo para Windows con PowerPoint):
   ```bash
   pip install pywin32
   ```

## 📖 Guía de Uso

### 1. Convertir un archivo individual

```bash
# Conversión básica (crea archivo.pdf en la misma carpeta)
python ppt_to_pdf.py presentacion.pptx

# Especificar archivo de salida
python ppt_to_pdf.py presentacion.pptx mi_documento.pdf

# Usar método específico
python ppt_to_pdf.py presentacion.pptx --method windows
python ppt_to_pdf.py presentacion.pptx --method libreoffice
```

### 2. Convertir todos los archivos de una carpeta

```bash
# Convertir todos los PPT/PPTX en la carpeta actual
python ppt_to_pdf.py .

# Convertir archivos de una carpeta específica
python ppt_to_pdf.py "C:\Mis Presentaciones"

# Guardar PDFs en una carpeta diferente
python ppt_to_pdf.py "C:\Presentaciones" "C:\PDFs"
```

### 3. Ejemplos prácticos

#### Ejemplo 1: Conversión simple

```bash
python ppt_to_pdf.py "Informe Anual 2024.pptx"
# Resultado: Informe Anual 2024.pdf
```

#### Ejemplo 2: Especificar nombre de salida

```bash
python ppt_to_pdf.py "presentacion.pptx" "documento_final.pdf"
# Resultado: documento_final.pdf
```

#### Ejemplo 3: Conversión por lotes

```bash
python ppt_to_pdf.py "C:\Users\USUARIO\Desktop\Presentaciones"
# Convierte todos los .ppt y .pptx en la carpeta
```

#### Ejemplo 4: Forzar método LibreOffice

```bash
python ppt_to_pdf.py "archivo.pptx" --method libreoffice
# Usa LibreOffice incluso en Windows
```

## ⚙️ Opciones de Método

### `--method auto` (por defecto)

- **Windows**: Usa PowerPoint automáticamente
- **Linux/macOS**: Usa LibreOffice automáticamente

### `--method windows`

- Usa Microsoft PowerPoint
- **Ventajas**: Mejor calidad, preserva formato original
- **Requisitos**: Solo Windows con PowerPoint instalado

### `--method libreoffice`

- Usa LibreOffice
- **Ventajas**: Multiplataforma, gratuito
- **Requisitos**: LibreOffice instalado

## 🔧 Solución de Problemas

### Error: "pywin32 no encontrado"

```bash
pip install pywin32
```

### Error: "El archivo no existe"

- Verifica que la ruta del archivo sea correcta
- Usa comillas si la ruta contiene espacios: `"Mi Archivo.pptx"`

## 💡 Consejos

1. **Para mejor calidad**: Usa el método Windows si tienes PowerPoint
2. **Para automatización**: LibreOffice es ideal para servidores o sistemas sin PowerPoint
3. **Rutas con espacios**: Siempre usa comillas: `"Mi Archivo.pptx"`
4. **Conversión masiva**: Organiza tus archivos en carpetas para convertir por lotes

## 🤝 Contribuciones

¡Las contribuciones son bienvenidas! Si encuentras algún error o tienes sugerencias de mejora, no dudes en crear un issue o pull request.
