@echo off
rem Tat may chu bo trung cap (cong 8081) – chi goi duoc tu chinh may cham
curl -s -X POST http://127.0.0.1:8081/internal/shutdown
