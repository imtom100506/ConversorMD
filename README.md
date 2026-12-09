# ConversorMD

Aplicación de escritorio en Python para convertir documentos a Markdown (`.md`) con un par de clics. Usa [MarkItDown](https://github.com/microsoft/markitdown) de Microsoft como motor de conversión.

## Características

- Arrastrar y soltar archivos o carpetas, o buscarlos con el explorador.
- Formatos admitidos: PDF, Word (`.docx`), PowerPoint (`.pptx`), Excel (`.xlsx`, `.xls`), HTML, EPUB, Jupyter (`.ipynb`), Outlook (`.msg`), ZIP, TXT, CSV, JSON y XML.
- Lista con el estado de cada archivo (en cola, convertido o error).
- Guarda junto al archivo original o en la carpeta que elijas.
- Nunca sobrescribe: si `informe.md` ya existe, crea `informe (pdf).md`.
- Doble clic en un archivo convertido para abrir el `.md` resultante.

## Requisitos

- Python 3.10 o superior.
- Windows (también debería funcionar en macOS y Linux con Tk instalado).

## Instalación

1. Clonar el repositorio:
   ```powershell
   git clone https://github.com/imtom100506/ConversorMD.git
   cd ConversorMD
   ```
2. Crear y activar un entorno virtual:
   ```powershell
   python -m venv .venv
   .venv\Scripts\Activate.ps1
   ```
3. Instalar las dependencias:
   ```powershell
   pip install -r requirements.txt
   ```

## Uso

```powershell
python conversormd.py
```

1. Arrastra tus archivos a la ventana (o haz clic en la zona para buscarlos).
2. Opcional: elige otra carpeta de destino.
3. Pulsa **Convertir a Markdown**.

Los archivos que fallen se quedan en la lista para poder reintentarlos.

## Crear un ejecutable (opcional)

```powershell
pip install pyinstaller
pyinstaller --onefile --windowed --collect-all tkinterdnd2 --collect-all magika conversormd.py
```

El ejecutable queda en la carpeta `dist/`.
