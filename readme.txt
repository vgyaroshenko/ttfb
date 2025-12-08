Створи та активуй віртуальне середовище:
python3 -m venv .venv
source .venv/bin/activate
python -m pip install openpyxl playwright
python -m playwright install chromium
Встанови залежності:
pip install requests openpyxl
Запусти:
python ttfb_checker.py urls.txt --timeout 30