@echo off
chcp 65001 >nul
echo ================================================
echo    Installation des dependances
echo ================================================
echo.
echo Installation de Flask, xlrd, xlutils, xlwt...
echo.
pip install flask xlrd xlutils xlwt
echo.
echo ================================================
echo    Installation terminee !
echo ================================================
echo.
echo Vous pouvez maintenant lancer l'application :
echo   - Double-cliquez sur start_app.bat
echo   - Ou executez : python app.py
echo.
pause
