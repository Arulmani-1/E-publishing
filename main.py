import os
import sys
import threading
import time
import webbrowser
import subprocess
import socket
import uvicorn
from datetime import datetime

# 20-DAY EXPIRATION DATE (Extended 20 days from Oct 11, 2026)
EXPIRATION_DATE = datetime(2026, 10, 31, 23, 59, 59)

def check_expiration():
    if datetime.now() > EXPIRATION_DATE:
        print("\n" + "="*60)
        print(" ⚠️  LICENSE EXPIRED")
        print(" This software was valid for 20 days and has now expired.")
        print(" Please contact the developer to renew your license.")
        print("="*60 + "\n")
        time.sleep(15)  # Give user time to read before console closes
        sys.exit(1)

def get_free_port(default_port=8055):
    """Try to use the default port, if in use, find a free one."""
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        try:
            s.bind(('127.0.0.1', default_port))
            return default_port
        except OSError:
            # Default port is in use, get a random free port
            s.bind(('127.0.0.1', 0))
            return s.getsockname()[1]

def start_browser(port):
    # Wait a second for the server to start
    time.sleep(1.5)
    url = f"http://127.0.0.1:{port}"
    print(f"Opening browser to {url}...")
    webbrowser.open_new_tab(url)

def install_playwright_browsers():
    try:
        print("Checking/installing Playwright Chromium browser (this may take a minute on first run)...")
        # Since PyInstaller sets sys.executable to our .exe, running -m playwright might not work.
        # However, Playwright provides a command line entry point we can import and run.
        from playwright._impl._driver import compute_driver_executable, get_driver_env
        
        # Another approach is to use the python executable embedded if we're not frozen,
        # or use playwright.main if frozen.
        if getattr(sys, 'frozen', False):
            # Run playwright module directly
            import playwright.__main__
            # Mock sys.argv for the module to think it's running `playwright install chromium`
            original_argv = sys.argv
            sys.argv = ['playwright', 'install', 'chromium']
            try:
                playwright.__main__.main()
            except SystemExit as e:
                if e.code != 0:
                    print(f"Playwright install exited with code {e.code}")
            finally:
                sys.argv = original_argv
        else:
            subprocess.check_call([sys.executable, "-m", "playwright", "install", "chromium"])
            
        print("Playwright Chromium browser is ready.")
    except Exception as e:
        print(f"Failed to check/install Playwright browsers: {e}")

if __name__ == '__main__':
    # PyInstaller multiprocessing support
    import multiprocessing
    multiprocessing.freeze_support()

    # Verify 30-day timer
    check_expiration()

    # Install playwright browsers
    install_playwright_browsers()

    # Get an available port (falls back to a random port if 8055 is used)
    port = get_free_port(8055)

    # Open browser in a separate thread
    threading.Thread(target=start_browser, args=(port,), daemon=True).start()

    # Import the FastAPI app directly
    from app import app
    
    print(f"Starting Word Styling Automation server on port {port}...")
    uvicorn.run(app, host="127.0.0.1", port=port, log_level="info")
