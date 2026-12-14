@echo off
setlocal
cd /d "%~dp0"
py -3.12 bgi_tool.py insert data01000/ -x suika.xlsx -o patch/ --RU_F --line-width 52 --ignore-at
if errorlevel 1 goto :failed
py -3.12 patch_suika_dates.py patch sysprg.arc
if errorlevel 1 goto :failed
py -3.12 patch_suika_fades.py patch
if errorlevel 1 goto :failed
if /I "%~1"=="--auto-fades" (
    py -3.12 patch_suika_auto_fades.py patch --apply
    if errorlevel 1 goto :failed
)
pause
exit /b 0

:failed
pause
exit /b 1
