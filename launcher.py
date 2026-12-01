import os
import sys
import threading
import time
import webbrowser
from streamlit.web import cli as stcli


def open_browser():
    url = 'http://localhost:8501'
    deadline = time.time() + 20
    while time.time() < deadline:
        try:
            import urllib.request
            with urllib.request.urlopen(url, timeout=1) as response:
                if response.status == 200:
                    webbrowser.open(url)
                    return
        except Exception:
            time.sleep(0.25)


if __name__ == '__main__':
    os.chdir(os.path.dirname(os.path.abspath(sys.argv[0])))
    threading.Thread(target=open_browser, daemon=True).start()
    sys.argv = [
        'streamlit', 'run', os.path.join(os.path.dirname(os.path.abspath(__file__)), 'app.py'),
        '--server.address', '127.0.0.1',
        '--server.port', '8501',
        '--server.headless', 'true',
        '--browser.gatherUsageStats', 'false',
    ]
    sys.exit(stcli.main())
