@echo off
setlocal EnableExtensions
chcp 65001 >nul
cd /d "%~dp0"

set "PY_CMD="
python -c "import openpyxl" >nul 2>nul
if not errorlevel 1 set "PY_CMD=python"
if not defined PY_CMD (
    py -3.9 -c "import openpyxl" >nul 2>nul
    if not errorlevel 1 set "PY_CMD=py -3.9"
)
if not defined PY_CMD (
    py -3 -c "import openpyxl" >nul 2>nul
    if not errorlevel 1 set "PY_CMD=py -3"
)
if not defined PY_CMD (
    python3 -c "import openpyxl" >nul 2>nul
    if not errorlevel 1 set "PY_CMD=python3"
)
if not defined PY_CMD (
    echo [错误] 未找到安装了 openpyxl 的 Python 3。
    echo 请执行: python -m pip install openpyxl
    if "%~1"=="" pause
    exit /b 1
)

if "%~1"=="" goto menu

%PY_CMD% "%~dp0gen_conflict.py" %*
exit /b %ERRORLEVEL%

:menu
echo ============================================================
echo   Excel 合并冲突测试数据生成器
echo ============================================================
echo   1. 纯行冲突  (row)
echo   2. 列冲突    (col)
echo   3. 删除行    (delrow)
echo   4. 删除列    (delcol)
echo   5. Luban 配置表 x2  (luban)
echo   6. C# 文件冲突  (cs)
echo   7. 全部冲突  (all)
echo   8. 查看当前冲突状态
echo   9. 清理并恢复干净工作区
echo   0. 退出
echo ============================================================
set "CHOICE="
set /p "CHOICE=请输入编号: "
if not defined CHOICE exit /b 0
set "ARGS="
if "%CHOICE%"=="1" set "ARGS=row"
if "%CHOICE%"=="2" set "ARGS=col"
if "%CHOICE%"=="3" set "ARGS=delrow"
if "%CHOICE%"=="4" set "ARGS=delcol"
if "%CHOICE%"=="5" set "ARGS=luban"
if "%CHOICE%"=="6" set "ARGS=cs"
if "%CHOICE%"=="7" set "ARGS=all"
if "%CHOICE%"=="8" set "ARGS=--status"
if "%CHOICE%"=="9" set "ARGS=--clean"
if "%CHOICE%"=="0" exit /b 0
if not defined ARGS (
    echo 无效选项，请重新输入。
    echo.
    goto menu
)

echo.
%PY_CMD% "%~dp0gen_conflict.py" %ARGS%
echo.
pause
exit /b %ERRORLEVEL%
