@echo off
chcp 65001 > nul
echo.
echo  ══════════════════════════════════════════════════════
echo    HEICONTA — Construccion del ejecutable
echo  ══════════════════════════════════════════════════════
echo.

echo [1/3] Instalando PyInstaller si no esta instalado...
pip install pyinstaller --quiet
if errorlevel 1 (
    echo ERROR: No se pudo instalar PyInstaller.
    pause
    exit /b 1
)

echo [2/3] Construyendo HEICONTA...
echo       (esto puede tardar 2-5 minutos la primera vez)
echo.

pyinstaller ^
  --onedir ^
  --noconsole ^
  --name HEICONTA ^
  --icon=heiconta.ico ^
  --add-data "splash.html;." ^
  --add-data "LOGO HEICONTA.png;." ^
  --collect-all supabase ^
  --collect-all gotrue ^
  --collect-all postgrest ^
  --collect-all realtime ^
  --collect-all storage3 ^
  --collect-all httpx ^
  --collect-all httpcore ^
  --collect-all pandas ^
  --collect-all openpyxl ^
  --collect-all PIL ^
  --collect-all webview ^
  --collect-all pdfplumber ^
  --collect-all pdfminer ^
  --collect-all fitz ^
  --collect-all aiohttp ^
  --collect-all bs4 ^
  --collect-all lxml ^
  --hidden-import aiohttp ^
  --hidden-import aiofiles ^
  --collect-all tkinter ^
  --hidden-import tkinter ^
  --hidden-import tkinter.ttk ^
  --hidden-import tkinter.messagebox ^
  --hidden-import tkinter.filedialog ^
  --hidden-import tkinter.simpledialog ^
  --hidden-import tkinter.colorchooser ^
  --hidden-import tkinter.font ^
  --hidden-import tkinter.scrolledtext ^
  --hidden-import clr ^
  launcher.py

echo.
echo [3/3] Verificando resultado...
if exist dist\HEICONTA\HEICONTA.exe (
    echo.
    echo  ✓ Exito! La carpeta lista para distribuir esta en:
    echo         %CD%\dist\HEICONTA\
    echo.
    echo  Comprime esa carpeta en un .zip y enviala a los usuarios.
    echo  Deben descomprimir y ejecutar HEICONTA.exe desde adentro.
    echo  Cada vez que hagas cambios en los .py y hagas git push,
    echo  todos los usuarios reciben la actualizacion automaticamente.
    echo  (La apertura es 10x mas rapida que con --onefile)
) else (
    echo.
    echo  ✗ ERROR: No se genero la carpeta HEICONTA
    echo    Revisa los mensajes de error arriba.
)
echo.
pause
