@echo off
chcp 65001 > nul
cd /d %~dp0
echo ============================================
echo   단독시험 대시보드 서버 시작 (포트 3003)
echo ============================================
start http://localhost:3003
python app.py
pause
