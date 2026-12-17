@echo off
REM 打包成單一 exe 檔 (Windows, 無主控台視窗)
pip install -r requirements.txt
pyinstaller --onefile --windowed --name ExamSeatRandom main.py
echo.
echo 完成！exe 檔位於 dist\ExamSeatRandom.exe
pause
