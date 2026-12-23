# Arma el portable de Windows:  dist\ValidadorGF16-portable-windows.zip
# Requisitos en la máquina que COMPILA (no en la que usa el portable): Python 3.12 y Tesseract-OCR
# instalado en "C:\Program Files\Tesseract-OCR" (choco install tesseract).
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

# --- documentación
Copy-Item "docs\Manual de usuario - Validador GF-16.pdf" $app -ErrorAction SilentlyContinue
@"
VALIDADOR GF-16 - Universidad del Magdalena (version portable para Windows)

No requiere instalacion. Descomprima esta carpeta completa (por ejemplo en el Escritorio)
y abra  ValidadorGF16.exe  con doble clic.

- No mueva el .exe fuera de la carpeta: necesita la subcarpeta _internal y la carpeta tesseract (OCR).
- Para comprobar que todo funciona en este PC:  abra una ventana de comandos (cmd) en esta carpeta y escriba
      ValidadorGF16.exe --autoprueba
  y luego abra el archivo  autoprueba.txt  que se crea aqui (debe decir "TODO FUNCIONA").
- Uso sin ventana:  ValidadorGF16.exe "CARPETA DEL PAQUETE" --salida "CARPETA DE SALIDA"
- Manual completo: "Manual de usuario - Validador GF-16.pdf" (en esta misma carpeta).
- Si Windows muestra "Windows protegio su PC": clic en "Mas informacion" -> "Ejecutar de todas formas"
  (el programa no esta firmado digitalmente).
"@ | Set-Content -Encoding UTF8 "$app\LEAME.txt"

$zip = Join-Path $raiz "dist\ValidadorGF16-portable-windows.zip"
if (Test-Path $zip) { Remove-Item $zip }
Compress-Archive -Path $app -DestinationPath $zip
Write-Host "Portable listo: $zip"
