@echo off
cd /d "%~dp0"
chcp 65001 >nul
set PYTHONIOENCODING=utf-8
set PYTHONUTF8=1
title ADL - Actualizar GitHub

echo ========================================
echo  Regenerar todo y subir a GitHub
echo ========================================
echo.
echo  Se actualiza la informacion y el codigo:
echo   - Dashboard unificado, Solo facturacion, Reglas y fotos de pendiente
echo   - Consulta facturacion: serie, casos, facturas y calendario veterinario
echo     ^(planilla: CO km, aumentos UF, otros CO y tabla del mes^)
echo   - Resumen cantidad: medida del Power BI ^(Cantidad de analisis ACT^)
echo     Lee Dashboard ADL Diagnostic.pbix y no lo modifica. Proyeccion Prophet.
echo.
echo  No sube: credenciales.env, correos ni temporales de Excel ^(~$^)
echo  Si el Excel de OC no trae montos, se detiene y no sube el dashboard vacio.
echo  El commit deja anotado cuantos docs y cuanto CLP quedaron en Falta OC/HES.
echo  Sin credenciales.env no se actualiza la consulta. El resumen no usa SQL.
echo.

where python >nul 2>&1
if errorlevel 1 (set "PY=py -3") else (set "PY=python")

echo 0^) Trayendo lo ultimo de GitHub...
git status --porcelain | findstr /r "." >nul
if errorlevel 1 (
  git pull --rebase origin main
  if errorlevel 1 (
    echo ERROR al traer cambios de GitHub.
    pause
    exit /b 1
  )
) else (
  echo    Hay cambios locales. Se regenera encima y se sube todo junto.
)

echo.
echo 1^) Dashboards desde Excel de red...
%PY% -u generar_dashboard.py
if errorlevel 1 (
  echo ERROR al generar dashboards Excel.
  pause
  exit /b 1
)

echo.
echo 2^) Consulta de facturacion desde SQL...
if not exist "credenciales.env" (
  echo ERROR: falta credenciales.env en esta carpeta.
  echo Sin ese archivo no se actualiza la consulta de facturacion.
  pause
  exit /b 1
)
echo    Consulta facturacion / calendario veterinario...
echo    Si alertas_correo.env tiene correos, avisa el operativo no ingresado del mes.
%PY% -u generar_consulta_facturacion.py
if errorlevel 1 (
  echo ERROR al generar consulta_facturacion.html ^(SQL^).
  echo Revisa red / credenciales.env / driver ODBC SQL Server.
  pause
  exit /b 1
)

echo.
echo 3^) Resumen cantidad desde el Power BI...
if not exist "c:\Users\jpaillaguala\Escritorio\ADL\PowerBI\Dashboard ADL Diagnostic.pbix" (
  echo ERROR: no esta el archivo Power BI.
  echo c:\Users\jpaillaguala\Escritorio\ADL\PowerBI\Dashboard ADL Diagnostic.pbix
  pause
  exit /b 1
)
echo    Lee el .pbix ^(no lo modifica^) y reproyecta con Prophet.
%PY% -u generar_resumen_cantidad.py
if errorlevel 1 (
  echo ERROR al generar resumen_cantidad.html.
  echo Revisa el .pbix, que pbixray este instalado y Prophet.
  pause
  exit /b 1
)

echo.
echo 4^) Preparando commit ^(sin secretos ni temporales^)...
if not exist "_resumen_git.txt" (
  echo ERROR: no quedo el resumen de OC. No se sube.
  pause
  exit /b 1
)
set "RESUMEN="
set /p RESUMEN=<_resumen_git.txt
if "%RESUMEN%"=="" (
  echo ERROR: el resumen de OC llego vacio. No se sube.
  pause
  exit /b 1
)
echo    %RESUMEN%

git add -A
git reset HEAD -- credenciales.env sql_config.local.json .env usuarios.txt alertas_correo.env alertas_correo_estado.json _resumen_git.txt 2>nul
for /f "delims=" %%F in ('git ls-files "*~$*"') do git rm --cached --ignore-unmatch -- "%%F"
git status --short

git diff --cached --quiet
if %errorlevel%==0 (
  echo No hay cambios para subir. La informacion regenerada ya estaba al dia.
  del /q _resumen_git.txt 2>nul
  pause
  exit /b 0
)

git commit -m "Actualiza dashboards, consulta de facturacion con calendario y planilla, y resumen cantidad" -m "%RESUMEN%"
if errorlevel 1 (
  echo ERROR en commit.
  pause
  exit /b 1
)
del /q _resumen_git.txt 2>nul

echo.
echo 5^) Subiendo a GitHub...
git push -u origin main
if errorlevel 1 (
  echo.
  echo ERROR al push.
  echo Si dice "Could not resolve host", fallo la red o el DNS, no el usuario.
  echo Si pide clave, revisa el login de GitHub ^(Git Credential Manager^).
  pause
  exit /b 1
)

echo.
echo OK. GitHub Pages ^(si esta activado^):
echo   https://andrenany.github.io/reportecomercial/
echo   https://andrenany.github.io/reportecomercial/login.html
echo   https://andrenany.github.io/reportecomercial/consulta_facturacion.html
echo   https://andrenany.github.io/reportecomercial/resumen_cantidad.html
echo.
echo Repo: https://github.com/andrenany/reportecomercial
echo.
echo Acceso PVE ^(solo calendario^): usuario pve / clave 1234
echo.
pause
