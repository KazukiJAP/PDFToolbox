@echo off
REM ══════════════════════════════════════════════
REM  PDF Toolkit - Build Windows
REM  Double-cliquez sur ce fichier pour lancer
REM ══════════════════════════════════════════════

echo.
echo  ========================================
echo   PDF Toolkit - Build Windows
echo  ========================================
echo.

REM Verifier Python
python --version >nul 2>&1
if %ERRORLEVEL% neq 0 (
    echo [ERREUR] Python n'est pas installe ou pas dans le PATH.
    echo.
    echo Installez Python 3.10+ depuis https://python.org
    echo IMPORTANT : cochez "Add Python to PATH" lors de l'installation
    echo.
    pause
    exit /b 1
)

REM Lancer le script de build Python
echo Lancement du build...
echo.
python build.py

if %ERRORLEVEL% neq 0 (
    echo.
    echo [ERREUR] Le build a echoue.
    echo.
    echo Essayez ces commandes manuellement :
    echo   pip install -r requirements.txt
    echo   pip install pyinstaller
    echo   python build.py --debug
    echo.
)

pause
