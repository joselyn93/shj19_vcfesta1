import os
import socket
import sys
import threading
import time
import webbrowser
from streamlit.web import cli as stcli


def open_browser(port):
    url = f'http://127.0.0.1:{port}'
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
    with socket.socket() as port_socket:
        port_socket.bind(('127.0.0.1', 0))
        port = port_socket.getsockname()[1]
    threading.Thread(target=open_browser, args=(port,), daemon=True).start()
    sys.argv = [
        'streamlit', 'run', os.path.join(os.path.dirname(os.path.abspath(__file__)), 'app.py'),
        '--global.developmentMode', 'false',
        '--server.address', '127.0.0.1',
        '--server.port', str(port),
        '--server.headless', 'true',
        '--browser.gatherUsageStats', 'false',
    ]
    sys.exit(stcli.main())
