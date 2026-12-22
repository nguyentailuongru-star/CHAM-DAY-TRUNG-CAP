@echo off
rem ==== He thong cham bai – bo giao an Tin hoc trung cap (tu sinh boi cong-cu/gen_cham_office.py) ====
chcp 65001 >nul
set "GOI=%~dp0"
set "CHAM_DATA_DIR=%GOI%data"
set "CHAM_CRITERIA_DIR=%GOI%criteria"
set "LESSON_DIR=%GOI%hoc-lieu"
set PORT=8081
set GRADER_PORT=5051
set STREAM_PORT=8891
set GRADER_WORKERS=2
set GRADER_TIMEOUT=30
title Cham bai Tin hoc trung cap - cong %PORT%
if not exist "%CHAM_DATA_DIR%\logs" mkdir "%CHAM_DATA_DIR%\logs"
cd /d "%GOI%server"
echo Trang hoc vien: http://localhost:%PORT%   ·   Giao vien: http://localhost:%PORT%/teacher.html
echo Nhat ky: %CHAM_DATA_DIR%\logs\server.log  ·  Dong cua so nay de tat.
node index.js >> "%CHAM_DATA_DIR%\logs\server.log" 2>&1
