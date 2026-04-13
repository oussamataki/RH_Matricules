@echo off
chcp 65001 >nul
echo ================================================
echo    Application RH - Mise a jour Matricules
echo ================================================
echo.
echo Demarrage du serveur web...
echo.
echo Accédez à l'application via :
echo   👉 http://localhost:5000
echo.
echo Appuyez sur Ctrl+C pour arreter le serveur
echo ================================================
echo.
python app.py
pause
