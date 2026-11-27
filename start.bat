@echo off
setlocal

:: 确保 Node.js 在 PATH 中
set "PATH=C:\Program Files\nodejs;%PATH%"

cd /d %~dp0

:: 检查 node 是否存在
where node >nul 2>&1
if %errorlevel% neq 0 (
    echo ========================================
    echo   错误：找不到 Node.js！
    echo   请确认 Node.js 已安装在:
    echo   C:\Program Files\nodejs\
    echo ========================================
    pause
    exit /b 1
)

echo ========================================
echo   报关辅助系统 Customs App v2.0
echo   启动中...
echo ========================================
echo.
echo 正在启动服务器，浏览器将自动打开...
echo 如未自动打开，请手动访问: http://localhost:3000
echo.
echo 按 Ctrl+C 可停止服务器
echo ========================================
echo.

node server.js

:: 如果 node 异常退出，暂停显示错误
pause
