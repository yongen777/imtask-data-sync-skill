@echo off
chcp 65001 >nul
setlocal
set "TOKEN_SETUP=%~dp0scripts\save_token.py"
set "PYTHON_CHECK=import sys; sys.exit(sys.version_info < (3, 10))"

py -3 -c "%PYTHON_CHECK%" >nul 2>&1
if not errorlevel 1 (
    py -3 "%TOKEN_SETUP%"
    goto record_result
)

python -c "%PYTHON_CHECK%" >nul 2>&1
if not errorlevel 1 (
    python "%TOKEN_SETUP%"
    goto record_result
)

set "ANACONDA_PYTHON=%USERPROFILE%\anaconda3\python.exe"
if exist "%ANACONDA_PYTHON%" (
    "%ANACONDA_PYTHON%" -c "%PYTHON_CHECK%" >nul 2>&1
    if not errorlevel 1 (
        "%ANACONDA_PYTHON%" "%TOKEN_SETUP%"
        goto record_result
    )
)

for /d %%D in ("%LOCALAPPDATA%\Programs\Python\Python3*") do (
    if exist "%%~fD\python.exe" (
        "%%~fD\python.exe" -c "%PYTHON_CHECK%" >nul 2>&1
        if not errorlevel 1 (
            "%%~fD\python.exe" "%TOKEN_SETUP%"
            goto record_result
        )
    )
)

echo 未找到可用的 Python。请安装 Python 3.10 或更新版本，再双击此文件。
set "SETUP_RESULT=1"
goto finish

:record_result
set "SETUP_RESULT=%errorlevel%"

:finish
pause
exit /b %SETUP_RESULT%
