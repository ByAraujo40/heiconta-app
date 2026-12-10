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

echo [2/3] Construyendo HEICONTA.exe...
echo       (esto puede tardar 2-5 minutos la primera vez)
echo.

pyinstaller ^
  --onefile ^
  --noconsole ^
  --name HEICONTA ^
  --icon=heiconta.ico ^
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
if exist dist\HEICONTA.exe (
    echo.
    echo  ✓ Exito! El ejecutable esta en:
    echo         %CD%\dist\HEICONTA.exe
    echo.
    echo  Distribuye ese archivo a los usuarios.
    echo  Cada vez que hagas cambios en los .py y hagas git push,
    echo  todos los usuarios reciben la actualizacion automaticamente
    echo  la proxima vez que abran HEICONTA.exe
) else (
    echo.
    echo  ✗ ERROR: No se genero HEICONTA.exe
    echo    Revisa los mensajes de error arriba.
)
echo.
pause
