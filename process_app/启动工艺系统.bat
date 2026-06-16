@echo off
chcp 65001 >nul
cd /d "D:\Edg download\Openai\Claude Code\workspace\process_app"
"D:\Edg download\Openai\Claude Code\workspace\python312\python.exe" -m streamlit run app.py --server.headless true
pause
