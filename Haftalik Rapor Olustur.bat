@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo.
echo === Haftalik Satis Raporu Olusturuluyor ===
echo.
py -3 -V >nul 2>nul
if %errorlevel%==0 (
    py -3 "%~dp0_sistem\cli.py" weekly --open-explorer
    goto :done
)
python -V >nul 2>nul
if %errorlevel%==0 (
    python "%~dp0_sistem\cli.py" weekly --open-explorer
    goto :done
)
echo [HATA] Python 3 bulunamadi!
echo Lutfen https://www.python.org/downloads/ adresinden Python 3 kurun
echo (kurulumda "Add Python to PATH" kutusunu isaretleyin).
pause
exit /b 1

:done
if errorlevel 1 (
    echo.
    echo [HATA] Rapor olusturulurken bir sorun olustu. Yukaridaki mesaji kontrol edin.
    pause
    exit /b 1
)
echo.
echo Islem tamamlandi. Cikis icin bir tusa basin...
pause >nul
