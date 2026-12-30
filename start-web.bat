@echo off
chcp 65001 >nul
title Bao Cao Tay Ban
cd /d "%~dp0"
where node >nul 2>nul || (echo Chua cai Node.js. Vao https://nodejs.org tai ban LTS roi chay lai. & pause & exit /b 1)
if not exist node_modules (
  echo Lan dau chay: dang cai thu vien, cho 1-2 phut...
  call npm install --omit=dev --no-audit --no-fund || (pause & exit /b 1)
)
start "" http://localhost:3000
node scripts\dev.js
pause
