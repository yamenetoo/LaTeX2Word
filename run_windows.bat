@echo off
chcp 65001 > nul
if "%~1"=="" (
  echo Drag main_fa.tex onto this file, or run: run_windows.bat "path\main_fa.tex"
  pause
  exit /b 1
)
py -m pip install -r "%~dp0requirements.txt"
if errorlevel 1 exit /b 1
py "%~dp0convert.py" "%~1" --pdf "%~dpn1.pdf" -o "%~dpn1_editable.docx" --work "%~dpn1_conversion"
if errorlevel 1 (
  echo Conversion failed; check the error above. Install Pandoc, Python and ensure the compiled PDF matches the source.
  pause
  exit /b 1
)
echo Done. Open the DOCX and update the TOC in Word using Ctrl+A and F9.
pause
