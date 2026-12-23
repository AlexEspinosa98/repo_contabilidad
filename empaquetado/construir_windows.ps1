# Arma el portable de Windows:  dist\ValidadorGF16-portable-windows.zip
# Este script lo corre la MÁQUINA QUE FABRICA el portable (GitHub Actions). El PC del usuario final
# no necesita nada: el resultado trae Python, librerías y Tesseract dentro.
# Uso (PowerShell, desde la raíz del repo):  powershell -ExecutionPolicy Bypass -File empaquetado\construir_windows.ps1
$ErrorActionPreference = "Stop"
$raiz = Split-Path -Parent $PSScriptRoot
Set-Location $raiz

python -m pip install --upgrade pip
python -m pip install -r requirements.txt pyinstaller
python -m PyInstaller --noconfirm --clean empaquetado\ValidadorGF16.spec

$app = Join-Path $raiz "dist\ValidadorGF16"

# --- Tesseract portable dentro de la carpeta del programa (no requiere instalación en el PC del usuario)
$tess = "C:\Program Files\Tesseract-OCR"
if (-not (Test-Path "$tess\tesseract.exe")) { throw "No se encontró Tesseract en $tess (choco install tesseract)" }
Copy-Item $tess "$app\tesseract" -Recurse -Force
Remove-Item "$app\tesseract\*.html", "$app\tesseract\unins*" -ErrorAction SilentlyContinue
$spa = "$app\tesseract\tessdata\spa.traineddata"
if (-not (Test-Path $spa)) {
    Invoke-WebRequest "https://github.com/tesseract-ocr/tessdata_fast/raw/main/spa.traineddata" -OutFile $spa
}

# --- instrucciones (el portable no lleva documentos con datos reales)
@"
VALIDADOR GF-16 - Universidad del Magdalena (version portable para Windows)

NO REQUIERE INSTALAR NADA: esta carpeta ya trae Python, todas las librerias y el lector OCR
(Tesseract en espanol). No necesita internet.

1. Copie esta carpeta completa al PC (USB, red, etc.) y, si viene en .zip, descomprimala.
2. Abra  ValidadorGF16.exe  con doble clic.

- No mueva el .exe fuera de la carpeta: necesita la subcarpeta _internal y la carpeta tesseract.
- Para comprobar que todo funciona en este PC: abra una ventana de comandos (cmd) en esta carpeta y escriba
      ValidadorGF16.exe --autoprueba
  Se crea el archivo  autoprueba.txt  aqui mismo: debe terminar en "TODO FUNCIONA".
  (La prueba usa un paquete inventado; no toca ningun documento real.)
- Uso sin ventana:  ValidadorGF16.exe "CARPETA DEL PAQUETE" --salida "CARPETA DE SALIDA"
- Si Windows muestra "Windows protegio su PC": clic en "Mas informacion" -> "Ejecutar de todas formas"
  (el programa no esta firmado digitalmente).
"@ | Set-Content -Encoding UTF8 "$app\LEAME.txt"

$zip = Join-Path $raiz "dist\ValidadorGF16-portable-windows.zip"
if (Test-Path $zip) { Remove-Item $zip }
Compress-Archive -Path $app -DestinationPath $zip
Write-Host "Portable listo: $zip"
