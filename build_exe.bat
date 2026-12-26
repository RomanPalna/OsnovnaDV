@echo off
chcp 65001 >nul
setlocal

echo ========================================================
echo Збірка портативної програми «ОСНОВНА ДВ» для Windows 11
echo (без UPX, з іконкою та метаданими версії PE)
echo ========================================================

python -m PyInstaller --noconfirm --clean OsnovnaDV.spec
if %ERRORLEVEL% NEQ 0 (
    echo.
    echo Помилка збірки!
    pause
    exit /b 1
)

echo.
echo Готово! Файл створено: dist\OsnovnaDV.exe
echo.
echo SHA-256 контрольна сума (для перевірки / відправки в Avast):
certutil -hashfile "dist\OsnovnaDV.exe" SHA256
echo.
echo Порада для Avast:
echo Якщо Avast блокує один файл через саморозпакування, зберіть
echo портативну папку командою:
echo   set DV_ONEDIR=1 ^&^& python -m PyInstaller --noconfirm --clean OsnovnaDV.spec
echo.
pause
