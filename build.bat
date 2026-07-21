@echo off
echo ============================================
echo   SPL Suivi Fournisseurs - build de l'exe
echo ============================================
echo.

echo [1/3] Installation des dependances Python...
python -m pip install -r requirements.txt
if errorlevel 1 (
    echo.
    echo ERREUR: l'installation des dependances a echoue.
    echo Verifie que Python est bien installe et accessible via "pip".
    pause
    exit /b 1
)

echo.
echo [2/3] Construction de l'executable (peut prendre 1-2 minutes)...
python -m PyInstaller --noconfirm --onefile --windowed ^
    --name "SPL Suivi Fournisseurs" ^
    --icon build\icon.ico ^
    --add-data "static;static" ^
    main.py
if errorlevel 1 (
    echo.
    echo ERREUR: la construction a echoue. Regarde le message ci-dessus.
    pause
    exit /b 1
)

echo.
echo [3/3] Termine !
echo L'application se trouve dans : dist\SPL Suivi Fournisseurs.exe
echo.
pause
