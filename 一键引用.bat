@echo off
chcp 65001 >nul
title Word Cross-Reference Tool
set "TOOLS=%~dp0"

where py >nul 2>&1
if %errorlevel%==0 (set PY=py -3) else (set PY=python)

echo ============================================
echo   Word Cross-Reference Tool
echo   Choose a .docx to add REF fields
echo ============================================
echo.

%PY% "%TOOLS%word_xref_gui.py"
pause
