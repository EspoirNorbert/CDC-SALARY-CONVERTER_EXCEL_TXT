@echo off
chcp 65001 >nul
setlocal

set "APP_NAME=ConvertisseurSalaires_v1.1"
set "SCRIPT=convert_salary.py"

echo ============================================
echo   BUILD / REBUILD - %APP_NAME%
echo ============================================
echo.

if not exist "%SCRIPT%" (
    echo [ERREUR] Le fichier %SCRIPT% est introuvable dans ce dossier.
    pause
    exit /b 1
)

echo [0/4] Arret de l'ancienne instance si active...
taskkill /F /IM "%APP_NAME%.exe" >nul 2>nul
timeout /t 1 /nobreak >nul

echo [1/4] Nettoyage des anciens dossiers (build, dist, .spec)...
if exist build rmdir /s /q build
if exist dist rmdir /s /q dist
if exist "%APP_NAME%.spec" del /f /q "%APP_NAME%.spec"

echo [2/4] Verification de Python...
where python >nul 2>nul
if %errorlevel%==0 (
    set "PY=python"
) else (
    where py >nul 2>nul
    if %errorlevel%==0 (
        set "PY=py"
    ) else (
        echo [ERREUR] Python n'est pas trouve dans le PATH.
        pause
        exit /b 1
    )
)



echo [3/4] Verification des dependances...
%PY% -m pip install --upgrade --quiet pandas openpyxl pyinstaller
if %errorlevel% neq 0 (
    echo [ERREUR] Echec de l'installation des dependances.
    pause
    exit /b 1
)

echo [4/4] Compilation avec PyInstaller...
%PY% -m PyInstaller --onefile --windowed --clean --name "%APP_NAME%" "%SCRIPT%"
if %errorlevel% neq 0 (
    echo [ERREUR] Echec de la compilation.
    pause
    exit /b 1
)

echo.
echo [SUCCES] Executable genere : dist\%APP_NAME%.exe
echo.
pause