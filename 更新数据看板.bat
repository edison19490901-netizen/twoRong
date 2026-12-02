@echo off
setlocal
chcp 65001 >nul
title 两融数据更新与看板生成

set "BASE=%~dp0"
set "TPL=%BASE%template.xlsx"
set "DIR=%BASE%download"
set "DASH=%BASE%两融每日体检看板.html"
set "PY=python"

echo ================================================
echo   两融数据 自动更新 + 看板生成
echo ================================================
echo  模板 : %TPL%
echo  下载 : %DIR%
echo  看板 : %DASH%
echo ------------------------------------------------

if not exist "%TPL%" (
    echo [X] 找不到模板文件：%TPL%
    pause
    exit /b 1
)
if not exist "%DIR%" mkdir "%DIR%"
if exist "%BASE%~$template.xlsx" (
    echo [X] template.xlsx 正在被 Excel/WPS 打开，请先关闭后再运行。
    pause
    exit /b 1
)

where %PY% >nul 2>&1
if errorlevel 1 (
    echo [X] 没有检测到 Python，请先安装并勾选 Add Python to PATH。
    pause
    exit /b 1
)
%PY% -c "import openpyxl" >nul 2>&1
if errorlevel 1 (
    echo [!] 缺少 openpyxl，正在自动安装...
    %PY% -m pip install openpyxl -i https://pypi.tuna.tsinghua.edu.cn/simple
)

echo.
echo [1/3] 抓取中证数据新文件（已有日期自动跳过）...
%PY% "%BASE%fetch_csdata.py"
if errorlevel 1 (
    echo [!] 抓取有失败项，继续用已下载到的数据更新看板。
)

echo.
echo [2/3] 更新沪深300 / 上证50 指数缓存...
%PY% "%BASE%fetch_index.py"
if errorlevel 1 (
    echo [!] 指数更新失败，继续使用本地缓存。
)

echo.
echo [3/3] 合并数据并生成看板...
%PY% "%BASE%import_data.py" "%TPL%" "%DIR%" "%DASH%"
if errorlevel 1 (
    echo.
    echo [X] 导入或看板生成失败，请查看上面的提示。
    pause
    exit /b 1
)

echo.
echo 完成：%DASH%
REM 不想自动打开浏览器，把下面一行前面加 REM
if exist "%DASH%" start "" "%DASH%"

echo.
pause
