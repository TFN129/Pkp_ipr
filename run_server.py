import os
import sys
import threading
import webbrowser
import time
import io
# --- Перенаправление вывода в лог-файл (вместо консоли) ---
if getattr(sys, 'frozen', False) and sys.stdout is None:
    log_path = os.path.join(os.path.dirname(sys.executable), 'server.log')
    _log_file = open(log_path, 'a', encoding='utf-8', buffering=1)
    sys.stdout = _log_file
    sys.stderr = _log_file
# ---------------------------------------------------------

# --- ИСПРАВЛЕНИЕ ОШИБКИ 'NoneType' object has no attribute 'write' ---
# В режиме --windowed PyInstaller делает sys.stdout и sys.stderr равными None.
# Django пытается писать в них и падает. Подменяем их на StringIO.
if sys.stdout is None:
    sys.stdout = io.StringIO()
if sys.stderr is None:
    sys.stderr = io.StringIO()
# ---------------------------------------------------------------------

os.environ.setdefault('DJANGO_SETTINGS_MODULE', 'pkp_ipr.settings')

def open_browser():
    time.sleep(2)  # Ждём, пока сервер запустится
    webbrowser.open('http://127.0.0.1:8000')

if __name__ == '__main__':
    threading.Thread(target=open_browser, daemon=True).start()
    
    from django.core.management import execute_from_command_line
    execute_from_command_line(['manage.py', 'runserver', '127.0.0.1:8000', '--noreload'])