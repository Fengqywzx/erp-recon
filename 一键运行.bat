@echo off
chcp 65001 >nul
title ERP-Recon v3.0 — 全自动对账系统
color 0B
cls

echo ============================================================
echo   🏭 ERP-Recon v3.0 最终版
echo   多平台财务对账自动化系统
echo ============================================================
echo.
echo  [1] 全自动运行 (自动扫描桌面找文件)
echo  [2] 全自动运行 (指定文件)
echo  [3] 仅分析数据
echo  [4] 安装依赖
echo  [5] 退出
echo.

set /p choice="请选择 [1-5]: "

if "%choice%"=="1" (
    echo.
    echo 📡 正在自动扫描数据文件...
    python -m erp_recon.main auto --scan
    goto end
)
if "%choice%"=="2" (
    echo.
    set /p filepath="请输入Excel文件路径: "
    python -m erp_recon.main auto --file "%filepath%"
    goto end
)
if "%choice%"=="3" (
    echo.
    set /p filepath="请输入Excel文件路径: "
    python -m erp_recon.main analyze --file "%filepath%"
    goto end
)
if "%choice%"=="4" (
    echo.
    echo 📦 正在安装依赖...
    pip install -r requirements.txt
    echo ✅ 安装完成
    pause
    goto end
)
if "%choice%"=="5" exit /b

:end
echo.
echo ✅ 运行完成
pause
