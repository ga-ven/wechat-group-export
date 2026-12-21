@echo off
chcp 65001 >nul
cd /d "%~dp0"
title 微信聊天记录导出
set "G="
set /p "G=请输入群名（直接回车退出）："
if "%G%"=="" exit /b 0
set "D="
set /p "D=请输入日期 YYYY-MM-DD（直接回车 = 今天）："
if "%D%"=="" (
    python wx_group_export.py --group "%G%"
) else (
    python wx_group_export.py --group "%G%" --date "%D%"
)
echo.
pause
