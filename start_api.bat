@echo off
chcp 65001 >nul
title 用户管理服务 - 接口测试被测系统
echo ============================================
echo   用户管理服务（接口测试练手用）
echo   接口文档: http://127.0.0.1:8000/docs
echo   关闭本窗口即停止服务
echo ============================================
echo.
cd /d "%~dp0demo_api"
"D:\Python313\python.exe" -m uvicorn main:app --host 127.0.0.1 --port 8000
pause
