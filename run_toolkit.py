"""
Antigravity Enterprise Toolkit - Native Windows Desktop Application Launcher.
Author & Developer: Om Patel
Email: ompatel4423@gmail.com | Phone: +91 9629813371
"""

import os
import sys
import io
import socket
import webbrowser
import threading
import time

# Guard against None stdout/stderr in windowed (non-console) PyInstaller execution
if sys.stdout is None:
    sys.stdout = io.StringIO()
if sys.stderr is None:
    sys.stderr = io.StringIO()

if sys.stdout and hasattr(sys.stdout, 'reconfigure'):
    try:
        sys.stdout.reconfigure(encoding='utf-8', errors='replace')
    except Exception:
        pass
if sys.stderr and hasattr(sys.stderr, 'reconfigure'):
    try:
        sys.stderr.reconfigure(encoding='utf-8', errors='replace')
    except Exception:
        pass

# Ensure tool directory is on sys.path
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)

from web.app import app


def find_free_port(start_port=5000, max_port=5050):
    for port in range(start_port, max_port):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            if s.connect_ex(('127.0.0.1', port)) != 0:
                return port
    return start_port


def run_flask(port):
    """Runs the Flask backend in a background worker thread."""
    app.run(host='127.0.0.1', port=port, debug=False, use_reloader=False)


def main():
    force_browser = '--browser' in sys.argv or '-b' in sys.argv
    port = find_free_port(5000)
    url = f"http://127.0.0.1:{port}"

    # Start Flask server thread
    server_thread = threading.Thread(target=run_flask, args=(port,), daemon=True)
    server_thread.start()

    # Wait briefly for server to bind
    for _ in range(30):
        time.sleep(0.1)
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            if s.connect_ex(('127.0.0.1', port)) == 0:
                break

    # Native Windows Desktop Application Window via pywebview (Edge WebView2)
    if not force_browser:
        try:
            import webview
            window = webview.create_window(
                title="Ultimate Toolkit — Om Patel",
                url=url,
                width=1380,
                height=880,
                min_size=(1080, 700),
                text_select=True,
                zoomable=True
            )
            webview.start()
            return
        except Exception:
            pass

    # Fallback to browser if webview is unavailable or --browser requested
    webbrowser.open(url)
    while True:
        time.sleep(1)


if __name__ == '__main__':
    main()
