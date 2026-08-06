@echo off
chcp 65001 >nul
cd /d "%~dp0"

echo ============================================
echo  Сборка OfficeSearch.exe (Win7+ / Python 3.8)
echo  Без окна консоли — иконка в трее
echo ============================================

python -c "import sys; print(sys.version); raise SystemExit(0 if sys.version_info[:2]==(3,8) else 1)"
if errorlevel 1 (
  echo ОШИБКА: нужен именно Python 3.8.x для Windows 7
  pause
  exit /b 1
)

python -m pip install -r requirements.txt
if errorlevel 1 exit /b 1

if exist build rd /s /q build
if exist dist\OfficeSearch.exe del /f /q dist\OfficeSearch.exe

python -m PyInstaller ^
  --noconfirm --clean --onefile --noconsole ^
  --name OfficeSearch ^
  --icon icon.ico ^
  --add-data "icon.ico;." ^
  --paths . ^
  --hidden-import=docx ^
  --hidden-import=docx.oxml ^
  --hidden-import=openpyxl ^
  --hidden-import=PyPDF2 ^
  --hidden-import=schedule ^
  --hidden-import=flask ^
  --hidden-import=jinja2 ^
  --hidden-import=werkzeug ^
  --hidden-import=lxml ^
  --hidden-import=xlrd ^
  --hidden-import=olefile ^
  --hidden-import=winreg ^
  --collect-submodules=docx ^
  --collect-submodules=openpyxl ^
  --collect-submodules=PyPDF2 ^
  --collect-submodules=xlrd ^
  office_search_server.py

if errorlevel 1 (
  echo Сборка не удалась
  pause
  exit /b 1
)

copy /Y dist\OfficeSearch.exe OfficeSearch.exe >nul
copy /Y README.txt dist\README.txt >nul

echo.
echo Готово:
echo   dist\OfficeSearch.exe
echo   OfficeSearch.exe  (копия в корне проекта)
echo Скопируйте EXE + README.txt на любой ПК с Windows 7 x64.
echo Запуск без чёрного окна — иконка в трее рядом с часами.
echo.
pause
