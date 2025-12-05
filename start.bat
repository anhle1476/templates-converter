@echo off
call .venv\Scripts\activate
python convert_templates.py --input "%~1" --output "%~2"
pause
