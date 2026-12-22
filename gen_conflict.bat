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
echo   5. 新增行-不同行  (addrow-diff)
echo   6. 新增行-同一行  (addrow-same)
echo   7. 新增列-不同列  (addcol-diff)
echo   8. 新增列-同一列  (addcol-same)
echo   9. Luban 配置表 x2  (luban)
echo  10. 语言表-新增行-不同行  (lang-addrow-diff)
echo  11. 语言表-新增行-同一行  (lang-addrow-same)
echo  12. C# 文件冲突  (cs)
echo  13. 全部冲突  (all)
echo  14. Excel 大文件-性能测试  (large，含 8 种大文件冲突)
echo  15. 查看当前冲突状态
echo  16. 清理并恢复干净工作区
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
if "%CHOICE%"=="5" set "ARGS=addrow-diff"
if "%CHOICE%"=="6" set "ARGS=addrow-same"
if "%CHOICE%"=="7" set "ARGS=addcol-diff"
if "%CHOICE%"=="8" set "ARGS=addcol-same"
if "%CHOICE%"=="9" set "ARGS=luban"
if "%CHOICE%"=="10" set "ARGS=lang-addrow-diff"
if "%CHOICE%"=="11" set "ARGS=lang-addrow-same"
if "%CHOICE%"=="12" set "ARGS=cs"
if "%CHOICE%"=="13" set "ARGS=all"
if "%CHOICE%"=="14" goto large
if "%CHOICE%"=="15" set "ARGS=--status"
if "%CHOICE%"=="16" set "ARGS=--clean"
if "%CHOICE%"=="0" exit /b 0
if not defined ARGS (
    echo 无效选项，请重新输入。
    echo.
    goto menu
)
goto run

:large
set "ROWS="
set "CONFLICTS="
set /p "ROWS=请输入每张表的数据行数 (默认 100000，最多 200000): "
if not defined ROWS set "ROWS=100000"
set /p "CONFLICTS=请输入每张表的冲突行数 (默认 500): "
if not defined CONFLICTS set "CONFLICTS=500"
set "ARGS=large -n %ROWS% -r %CONFLICTS%"

:run
echo.
%PY_CMD% "%~dp0gen_conflict.py" %ARGS%
echo.
pause
exit /b %ERRORLEVEL%
