@echo off
setlocal
cd /d "%~dp0"
py -3 -m pip install --upgrade pip
py -3 -m pip install -r requirements.txt
if errorlevel 1 (
  echo Dependency installation failed.
  pause
  exit /b 1
)
py -3 -m PyInstaller --noconfirm --clean --onefile --windowed --name "CrayonNote" --icon "assets\crayonnote.ico" --add-data "assets\crayonnote_icon.png;assets" --add-data "assets\time_travel_icon.png;assets" --add-data "assets\keyboard_sounds;assets\keyboard_sounds" --add-data "assets\mouse_sounds;assets\mouse_sounds" --collect-all PyQt6 --hidden-import PyQt6.QtMultimedia --hidden-import PyQt6.QtPrintSupport --hidden-import PyQt6.QtNetwork main.py
if errorlevel 1 (
  echo Build failed.
  pause
  exit /b 1
)
echo.
echo Build complete: dist\CrayonNote.exe
set "CRAYONNOTE_EXE=%CD%\dist\CrayonNote.exe"
powershell -NoProfile -ExecutionPolicy Bypass -Command "$exe=$env:CRAYONNOTE_EXE; if (Test-Path -LiteralPath $exe) { $q=[char]34; $value=$q+$exe+$q+' --background'; New-ItemProperty -Path 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Run' -Name 'CrayonNote' -PropertyType String -Value $value -Force | Out-Null; Write-Host 'CrayonNote auto-start enabled for this Windows user.' } else { Write-Host 'Auto-start registration skipped: EXE not found.' }"
if errorlevel 1 echo WARNING: Could not register Windows auto-start. Enable it later in CrayonNote Settings.
echo.
pause
