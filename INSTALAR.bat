@echo off
cd /d "%~dp0"
title Instalador - Cuaderno del Profesor
color 1F
echo ============================================================
echo   INSTALADOR AUTOMATICO: CUADERNO DEL PROFESOR (EXCEL)
echo ============================================================
echo.

python --version >nul 2>&1
if %errorlevel% neq 0 (
    color 4F
    echo [ERROR] No se ha detectado Python instalado en este ordenador.
    echo.
    echo 1. Descarga Python desde: https://www.python.org/downloads/
    echo 2. MUY IMPORTANTE: Marca la casilla "Add Python to PATH" al instalar.
    echo 3. Vuelve a hacer doble clic en este archivo.
    echo.
    pause
    exit /b
)

echo [1/3] Instalando librerias necesarias (CustomTkinter, OpenPyXL, PyInstaller)...
python -m pip install --upgrade customtkinter openpyxl pyinstaller
if %errorlevel% neq 0 (
    echo [ERROR] Hubo un problema instalando las librerias. Revisa tu conexion a Internet.
    pause
    exit /b
)

echo.
echo [2/3] Generando el programa ejecutable (Cuaderno_Profesor.exe)...
python -m PyInstaller --noconsole --onefile --icon="icono.ico" --add-data "icono.ico;." --collect-all customtkinter --name="Cuaderno_Profesor" gestor_notas.py
if not exist "dist\Cuaderno_Profesor.exe" (
    color 4F
    echo [ERROR] No se pudo generar el ejecutable. Revisa los mensajes anteriores.
    pause
    exit /b
)

echo.
echo [3/3] Organizando archivos y creando acceso directo en el Escritorio...
taskkill /F /IM Cuaderno_Profesor.exe >nul 2>&1
if not exist "Aplicacion_Lista" mkdir "Aplicacion_Lista"
move /Y "dist\Cuaderno_Profesor.exe" "Aplicacion_Lista\Cuaderno_Profesor.exe" >nul
if %errorlevel% neq 0 (
    color 4F
    echo [ERROR] No se pudo reemplazar Aplicacion_Lista\Cuaderno_Profesor.exe.
    echo Cierra el programa si esta abierto y vuelve a intentarlo.
    pause
    exit /b
)
xcopy /E /I /Y "Asignaturas_Excel" "Aplicacion_Lista\Asignaturas_Excel" >nul

rmdir /S /Q build >nul 2>&1
rmdir /S /Q dist >nul 2>&1
del /Q Cuaderno_Profesor.spec >nul 2>&1

powershell -NoProfile -ExecutionPolicy Bypass -Command "$ws = New-Object -ComObject WScript.Shell; $s = $ws.CreateShortcut([Environment]::GetFolderPath('Desktop') + '\Cuaderno del Profesor.lnk'); $s.TargetPath = '%CD%\Aplicacion_Lista\Cuaderno_Profesor.exe'; $s.WorkingDirectory = '%CD%\Aplicacion_Lista'; $s.IconLocation = '%CD%\Aplicacion_Lista\Cuaderno_Profesor.exe,0'; $s.Save()"

color 2F
echo.
echo ============================================================
echo   INSTALACION COMPLETADA CON EXITO!
echo ============================================================
echo.
echo Ya tienes un icono llamado "Cuaderno del Profesor" en tu Escritorio.
echo Haz doble clic en el para abrir el programa cuando quieras.
echo.
pause
