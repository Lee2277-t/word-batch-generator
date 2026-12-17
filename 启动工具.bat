@echo off
setlocal EnableDelayedExpansion
cd /d "%~dp0"

set "PY_EXE="

for /f "delims=" %%P in ('where python 2^>nul') do (
    if not defined PY_EXE (
        "%%P" -c "import tkinter, openpyxl, lxml" >nul 2>&1
        if !errorlevel! equ 0 set "PY_EXE=%%P"
    )
)

if not defined PY_EXE (
    for /f "tokens=1,* delims= " %%A in ('py -0p 2^>nul') do (
        if not defined PY_EXE (
            set "CAND=%%B"
            if "!CAND:~0,1!"=="*" set "CAND=!CAND:~1!"
            for /f "tokens=*" %%C in ("!CAND!") do set "CAND=%%C"
            if exist "!CAND!" (
                "!CAND!" -c "import tkinter, openpyxl, lxml" >nul 2>&1
                if !errorlevel! equ 0 set "PY_EXE=!CAND!"
            )
        )
    )
)

if defined PY_EXE (
    if /i "%~1"=="--check" (
        echo PY_EXE=!PY_EXE!
        exit /b 0
    )
    for %%F in ("!PY_EXE!") do set "PYW_EXE=%%~dpFpythonw.exe"
    if exist "!PYW_EXE!" (
        start "" "!PYW_EXE!" "%~dp0gui.py"
        exit /b 0
    ) else (
        start "" "!PY_EXE!" "%~dp0gui.py"
        exit /b 0
    )
)

echo 未找到包含 tkinter、openpyxl、lxml 的 Python 环境。
echo 请在命令行执行：pip install openpyxl lxml
pause
exit /b 1
