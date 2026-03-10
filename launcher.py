import sys
import os
import subprocess
import threading
import webbrowser
import time

def open_browser():
    time.sleep(3)
    webbrowser.open("http://localhost:8501")

def main():
    # Get the directory where this exe / script lives
    if getattr(sys, 'frozen', False):
        base_dir = sys._MEIPASS
        app_path = os.path.join(base_dir, "app.py")
    else:
        base_dir = os.path.dirname(os.path.abspath(__file__))
        app_path = os.path.join(base_dir, "app.py")

    # Open browser after a short delay
    threading.Thread(target=open_browser, daemon=True).start()

    # Launch streamlit
    subprocess.run([
        sys.executable, "-m", "streamlit", "run", app_path,
        "--server.headless=true",
        "--server.port=8501",
        "--browser.gatherUsageStats=false"
    ])

if __name__ == "__main__":
    main()
