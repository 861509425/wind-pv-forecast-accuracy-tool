@echo off
chcp 65001 >nul
setlocal

cd /d "%~dp0"
set "PROGRAM_DIR=%CD%\程序文件"
echo 正在准备本地运行环境...

where py >nul 2>nul
if %errorlevel%==0 (
  set "PYTHON_BIN=py -3"
) else (
  where python >nul 2>nul
  if %errorlevel%==0 (
    set "PYTHON_BIN=python"
  ) else (
    echo 未找到 Python。请先安装 Python 3。
    pause
    exit /b 1
  )
)

if not exist "%PROGRAM_DIR%\.运行环境\Scripts\activate.bat" (
  echo 首次运行：正在创建 程序文件\.运行环境 ...
  %PYTHON_BIN% -m venv "%PROGRAM_DIR%\.运行环境"
)

call "%PROGRAM_DIR%\.运行环境\Scripts\activate.bat"
set "PYTHONPATH=%PROGRAM_DIR%\离线依赖;%PYTHONPATH%"

echo 正在生成风电/光伏功率预测准确率统计...
"%PROGRAM_DIR%\.运行环境\Scripts\python.exe" "%PROGRAM_DIR%\生成风电光伏功率预测准确率统计.py"

echo.
echo 完成。结果已生成到：生成文件
pause
