@echo off
chcp 65001 > nul
echo.
echo  ══════════════════════════════════════════════════════
echo    HEICONTA — Publicar actualizaciones
echo  ══════════════════════════════════════════════════════
echo.
echo  Copiando archivos modificados a app/ ...

REM Copiar menu.py
copy /Y "menu.py" "app\menu.py" > nul

REM Copiar todos los modulos
for %%f in (modulos\*.py) do (
    copy /Y "%%f" "app\%%f" > nul
    echo    + %%f
)

REM Copiar splash si existe
if exist splash.html copy /Y "splash.html" "app\splash.html" > nul

echo.
echo  Actualizando manifest.json ...
python generar_manifest.py

echo.
set /p MSG=  Descripcion del cambio (ej: "corrección archivo digital"):

echo.
echo  Subiendo a GitHub...
git add .
git commit -m "%MSG%"
git push

echo.
echo  ✓ Listo. Los usuarios recibirán el cambio la proxima
echo    vez que abran HEICONTA.exe
echo.
pause
