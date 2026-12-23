@echo off
chcp 65001 >nul
title 사무실 작업 현황판
cd /d "%~dp0"
set PYTHONIOENCODING=utf-8
where py >nul 2>nul && (py -3 server.py %* & goto :end)
where python >nul 2>nul && (python server.py %* & goto :end)
echo.
echo [오류] 파이썬이 설치되어 있지 않습니다.
echo https://www.python.org/downloads/ 에서 설치해 주세요.
echo 설치할 때 "Add python.exe to PATH" 에 꼭 체크하세요.
:end
pause
