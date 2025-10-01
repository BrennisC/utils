import os
import sys
from pathlib import Path

def convert_ppt_to_pdf_windows(ppt_path, pdf_path):
    try:
        import win32com.client
        
        powerpoint = win32com.client.Dispatch("Powerpoint.Application")
        powerpoint.Visible = 1
        
        # Abrir presentación
        presentation = powerpoint.Presentations.Open(str(ppt_path), WithWindow=False)
        
        # Guardar como PDF (formato 32 = PDF)
        presentation.SaveAs(str(pdf_path), 32)
        presentation.Close()
        powerpoint.Quit()
        
        print(f"✓ Convertido: {ppt_path.name} -> {pdf_path.name}")
        return True
        
    except ImportError:
        print("Error: Instala pywin32 con: pip install pywin32")
        return False
    except Exception as e:
        print(f"Error al convertir {ppt_path.name}: {e}")
        return False

def convert_ppt_to_pdf_libreoffice(ppt_path, pdf_path):
    try:
        import subprocess
        
        # Buscar LibreOffice en ubicaciones comunes
        libreoffice_paths = [
            "libreoffice",  # Linux/macOS con LibreOffice en PATH
            "/Applications/LibreOffice.app/Contents/MacOS/soffice",  # macOS
            "C:\\Program Files\\LibreOffice\\program\\soffice.exe",  # Windows
            "C:\\Program Files (x86)\\LibreOffice\\program\\soffice.exe"  # Windows 32-bit
        ]
        
        libreoffice_cmd = None
        for path in libreoffice_paths:
            try:
                subprocess.run([path, "--version"], capture_output=True, check=True)
                libreoffice_cmd = path
                break
            except (subprocess.CalledProcessError, FileNotFoundError):
                continue
        
        if not libreoffice_cmd:
            print("Error: LibreOffice no encontrado. Instálalo desde https://www.libreoffice.org/")
            return False
        
        # Convertir a PDF
        output_dir = pdf_path.parent
        cmd = [
            libreoffice_cmd,
            "--headless",
            "--convert-to", "pdf",
            "--outdir", str(output_dir),
            str(ppt_path)
        ]
        
        result = subprocess.run(cmd, capture_output=True, text=True)
        
        if result.returncode == 0:
            # LibreOffice crea el PDF con el mismo nombre que el PPT
            generated_pdf = output_dir / f"{ppt_path.stem}.pdf"
            if generated_pdf.exists() and generated_pdf != pdf_path:
                generated_pdf.rename(pdf_path)
            print(f"✓ Convertido: {ppt_path.name} -> {pdf_path.name}")
            return True
        else:
            print(f"Error al convertir {ppt_path.name}: {result.stderr}")
            return False
            
    except Exception as e:
        print(f"Error al convertir {ppt_path.name}: {e}")
        return False

def convert_file(input_path, output_path=None, method="auto"):
   
    input_path = Path(input_path).resolve()
    
    if not input_path.exists():
        print(f"Error: El archivo {input_path} no existe")
        return False
    
    if input_path.suffix.lower() not in ['.ppt', '.pptx']:
        print(f"Error: {input_path.name} no es un archivo PPT/PPTX")
        return False
    
    # Determinar ruta de salida
    if output_path is None:
        output_path = input_path.with_suffix('.pdf')
    else:
        output_path = Path(output_path).resolve()
    
    # Seleccionar método de conversión
    if method == "auto":
        if sys.platform == "win32":
            method = "windows"
        else:
            method = "libreoffice"
    
    # Ejecutar conversión
    if method == "windows":
        return convert_ppt_to_pdf_windows(input_path, output_path)
    elif method == "libreoffice":
        return convert_ppt_to_pdf_libreoffice(input_path, output_path)
    else:
        print(f"Error: Método '{method}' no válido. Usa 'windows', 'libreoffice' o 'auto'")
        return False

def convert_directory(input_dir, output_dir=None, method="auto"):
    input_dir = Path(input_dir)
    
    if not input_dir.is_dir():
        print(f"Error: {input_dir} no es un directorio")
        return
    
    if output_dir is None:
        output_dir = input_dir
    else:
        output_dir = Path(output_dir)
        output_dir.mkdir(parents=True, exist_ok=True)
    
    # Buscar todos los archivos PPT/PPTX
    ppt_files = list(input_dir.glob("*.ppt")) + list(input_dir.glob("*.pptx"))
    
    if not ppt_files:
        print(f"No se encontraron archivos PPT/PPTX en {input_dir}")
        return
    
    print(f"\nEncontrados {len(ppt_files)} archivos para convertir\n")
    
    success = 0
    for ppt_file in ppt_files:
        pdf_file = output_dir / f"{ppt_file.stem}.pdf"
        if convert_file(ppt_file, pdf_file, method):
            success += 1
    
    print(f"\n✓ Conversión completada: {success}/{len(ppt_files)} archivos")

def main():
    if len(sys.argv) < 2:
        print("Uso:")
        print("  python ppt_to_pdf.py <archivo.pptx>")
        print("  python ppt_to_pdf.py <archivo.pptx> <salida.pdf>")
        print("  python ppt_to_pdf.py <directorio>")
        print("\nOpciones:")
        print("  --method windows      Usar PowerPoint (solo Windows)")
        print("  --method libreoffice  Usar LibreOffice (multiplataforma)")
        sys.exit(1)
    
    # Parsear argumentos
    method = "auto"
    if "--method" in sys.argv:
        idx = sys.argv.index("--method")
        method = sys.argv[idx + 1]
        sys.argv.pop(idx)
        sys.argv.pop(idx)
    
    input_path = Path(sys.argv[1])
    
    if input_path.is_file():
        # Convertir un solo archivo
        output_path = sys.argv[2] if len(sys.argv) > 2 else None
        convert_file(input_path, output_path, method)
    elif input_path.is_dir():
        # Convertir todos los archivos en un directorio
        output_dir = sys.argv[2] if len(sys.argv) > 2 else None
        convert_directory(input_path, output_dir, method)
    else:
        print(f"Error: {input_path} no existe")
        sys.exit(1)

if __name__ == "__main__":
    main()