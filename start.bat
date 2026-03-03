@echo off
title AI Bot Starter

echo Starting STT server...
start cmd /k "venv\Scripts\activate && python stt_server.py"

timeout /t 3 > nul

echo Starting Telegram Bot...
start cmd /k "node bot.js"

echo Done.
pause
