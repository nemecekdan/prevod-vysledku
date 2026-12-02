@echo off
rem Spusteni aplikace "Prevod vysledku z Elevienu" ve Windows.
rem Pri prvnim spusteni se nainstaluje vse potrebne a vytvori se zastupce
rem v nabidce Start a na plose. Dalsi spusteni uz jen otevre okno.
chcp 65001 >nul
setlocal
cd /d "%~dp0"
set "LOG=%~dp0instalace.log"
set "VENV=%~dp0.venv-win"

rem --- uz nainstalovano? (a slozka se mezitim nepresunula) ---
if not exist "%VENV%\Scripts\pythonw.exe" goto instalace
"%VENV%\Scripts\python.exe" -c "import openpyxl" >nul 2>nul || goto instalace
fc /b "requirements.txt" "%VENV%\hotovo.txt" >nul 2>nul || goto instalace
goto spustit

:instalace
echo.
echo  Převod výsledků z Elevienu – první spuštění
echo  ===========================================
echo.
call :najdi_python
if not defined PY (
    echo  Python není nainstalovaný, zkouším ho nainstalovat ^(winget^)…
    winget install -e --id Python.Python.3.12 --scope user --accept-source-agreements --accept-package-agreements
    call :najdi_python
)
if not defined PY (
    echo.
    echo  Python se nepodařilo najít ani nainstalovat.
    echo  Nainstalujte ho prosím z https://www.python.org/downloads/
    echo  a při instalaci zaškrtněte „Add python.exe to PATH“. Pak spusťte tento soubor znovu.
    echo.
    pause
    exit /b 1
)
echo  Instaluji knihovny, chvíli to potrvá…
if exist "%VENV%" rmdir /s /q "%VENV%"
%PY% -m venv "%VENV%" >>"%LOG%" 2>&1 || goto chyba
"%VENV%\Scripts\python.exe" -m pip install --upgrade pip >>"%LOG%" 2>&1
"%VENV%\Scripts\python.exe" -m pip install -r requirements.txt >>"%LOG%" 2>&1 || goto chyba
copy /y "requirements.txt" "%VENV%\hotovo.txt" >nul
echo  Hotovo. Aplikaci najdete v nabídce Start a na ploše jako „Převod výsledků z Elevienu“.
echo.

:spustit
start "" "%VENV%\Scripts\pythonw.exe" "%~dp0web.py"
exit /b 0

:chyba
echo.
echo  Instalace selhala. Podrobnosti jsou v souboru instalace.log
echo.
pause
exit /b 1

:najdi_python
set "PY="
py -3 -c "import sys; sys.exit(0 if sys.version_info >= (3, 10) else 1)" >nul 2>nul && set "PY=py -3" && exit /b 0
python -c "import sys; sys.exit(0 if sys.version_info >= (3, 10) else 1)" >nul 2>nul && set "PY=python" && exit /b 0
for %%V in (313 312 311 310) do (
    if exist "%LOCALAPPDATA%\Programs\Python\Python%%V\python.exe" (
        set "PY="%LOCALAPPDATA%\Programs\Python\Python%%V\python.exe""
        exit /b 0
    )
)
exit /b 0
