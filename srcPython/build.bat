@echo off
rem Build docx2html.exe (one-file) from docx2html.spec and output it to ..\bin\ (external executables live in bin/, not in src/).
rem Do not copy it to ..\src\docx2html.exe: that file serves old package versions and stays at the one of 1.0.99 (rule R-BIN-DOCX2HTML-01).
rem Requires: pip install pyinstaller pywin32
pushd "%~dp0"
python -m PyInstaller docx2html.spec --noconfirm --clean --distpath ..\bin
popd
pause
