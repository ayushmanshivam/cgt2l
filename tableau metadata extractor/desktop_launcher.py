import os
import sys
import time
import subprocess
import traceback
import multiprocessing as mp  # retained for freeze_support if needed
import argparse
import socket

try:
    import ctypes  # for Windows message box on fatal errors
    _HAS_CTYPE = True
except Exception:
    _HAS_CTYPE = False
# Initialize once, outside try/except
_FATAL_SHOWN = False

try:
    import requests
except ImportError:
    print("Missing dependency: requests. Please install via 'pip install requests'.")
    raise

try:
    import webview
except ImportError:
    print("Missing dependency: pywebview. Please install via 'pip install pywebview'.")
    raise

# Desired UI zoom inside the embedded WebView (WebView2). 0.935 = 93.5% (15% smaller than 110%)
ZOOM_FACTOR = 0.935

# Base window size at 100% DPI scaling
BASE_WINDOW_WIDTH = 1280
BASE_WINDOW_HEIGHT = 840

# Minimum window size to ensure usability
MIN_WINDOW_WIDTH = 1024
MIN_WINDOW_HEIGHT = 768

def _log_path() -> str:
    # Prefer next to the EXE when frozen; else next to this script.
    try:
        if getattr(sys, 'frozen', False):
            base = os.path.dirname(sys.executable)
        else:
            base = os.path.dirname(__file__)
    except Exception:
        base = os.getcwd()
    path = os.path.join(base, "launcher.log")
    # If not writable, fall back to LOCALAPPDATA or temp
    try:
        os.makedirs(base, exist_ok=True)
        with open(path, 'a', encoding='utf-8') as _:
            pass
        return path
    except Exception:
        alt_base = os.environ.get('LOCALAPPDATA') or os.environ.get('TEMP') or os.getcwd()
        try:
            os.makedirs(alt_base, exist_ok=True)
        except Exception:
            pass
        return os.path.join(alt_base, 'TableauMetadataExtractor_launcher.log')


def _write_log(msg: str) -> None:
    try:
        p = _log_path()
        with open(p, "a", encoding="utf-8") as f:
            f.write(f"[{time.strftime('%Y-%m-%d %H:%M:%S')}] {msg}\n")
    except Exception:
        pass


def _fatal_dialog(text: str) -> None:
    try:
        global _FATAL_SHOWN
        if _FATAL_SHOWN:
            return
        _FATAL_SHOWN = True
        lp = _log_path()
        _write_log(text)
        if os.name == "nt" and _HAS_CTYPE:
            ctypes.windll.user32.MessageBoxW(0, f"{text}\n\nSee log: {lp}", "Tableau Metadata Extractor", 0x10)
    except Exception:
        pass


def wait_for_server(url: str, timeout: int = 90, proc=None) -> bool:
    """Poll the given URL until it responds, or the child process exits, or timeout."""
    start = time.time()
    while time.time() - start < timeout:
        try:
            r = requests.get(url, timeout=1.0)
            if r.status_code < 500:
                _write_log(f"Server responsive at {url} after {time.time()-start:.2f}s")
                return True
        except Exception:
            pass
        try:
            if proc is not None and hasattr(proc, 'poll') and proc.poll() is not None:
                _write_log("Server process exited before becoming responsive")
                return False
        except Exception:
            pass
        time.sleep(0.3)
    _write_log(f"Timed out waiting for {url} after {timeout}s")
    return False


def _run_streamlit_child(app_path: str) -> None:
    """Top-level target for child process to run Streamlit as main thread."""
    try:
        # Ensure working directory and sys.path point to the bundled app directory
        app_dir = os.path.dirname(app_path)
        try:
            os.chdir(app_dir)
        except Exception:
            pass
        if app_dir not in sys.path:
            sys.path.insert(0, app_dir)

        import streamlit.web.cli as stcli
        sys.argv = [
            "streamlit", "run", app_path,
            "--server.headless=true",
            # no explicit --server.port; use config.toml (8501)
            "--server.address=127.0.0.1",
            "--browser.gatherUsageStats=false",
            "--global.developmentMode=false",
        ]
        stcli.main()
    except Exception:
        try:
            with open(_log_path(), "a", encoding="utf-8") as f:
                f.write("Streamlit child process failed:\n" + traceback.format_exc() + "\n")
        except Exception:
            pass


def start_streamlit(app_path: str):
    """Start Streamlit server.
    - When frozen (PyInstaller), re-exec this EXE in --server mode so Streamlit runs on the main thread of the child process.
    - When not frozen, spawn a subprocess with python -m streamlit.
    Returns the process handle (Popen).
    """
    try:
        if getattr(sys, 'frozen', False):
            # Re-exec the same EXE in "server" mode so Streamlit runs on the main thread
            creationflags = 0
            if os.name == "nt":
                creationflags = getattr(subprocess, "CREATE_NEW_PROCESS_GROUP", 0)
            # Pick an available port and pass to child via environment variable
            child_env = os.environ.copy()
            def _is_free(port: int) -> bool:
                with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
                    s.settimeout(0.2)
                    return s.connect_ex(("127.0.0.1", port)) != 0
            chosen_port = None
            for _p in [8501, 8510, 8520, 8530, 8601]:
                if _is_free(_p):
                    child_env["STREAMLIT_SERVER_PORT"] = str(_p)
                    chosen_port = _p
                    break
            else:
                child_env["STREAMLIT_SERVER_PORT"] = "0"  # let Streamlit choose
            # Reflect chosen port to parent env for URL/wait logic
            if chosen_port is not None:
                os.environ["STREAMLIT_SERVER_PORT"] = str(chosen_port)
            # Configure Streamlit via environment to avoid flag conflicts and reduce startup work
            child_env["STREAMLIT_GLOBAL_DEVELOPMENTMODE"] = "false"
            child_env["STREAMLIT_SERVER_HEADLESS"] = "true"
            child_env["STREAMLIT_SERVER_ADDRESS"] = "127.0.0.1"
            # Do not override CORS here to avoid conflicts with XSRF; defaults are safe in embedded WebView
            child_env["STREAMLIT_BROWSER_GATHERUSAGESTATS"] = "false"
            child_env["STREAMLIT_SERVER_FILEWATCHERTYPE"] = "none"  # faster startup, fewer watchers
            child_env["PYTHONOPTIMIZE"] = "1"  # minor import-time boost
            child_env["STREAMLIT_LOG_LEVEL"] = "error"  # reduce console noise
            # Remove any inherited CORS/XSRF env vars that cause warnings
            for k in [
                "STREAMLIT_SERVER_ENABLECORS",
                "STREAMLIT_BROWSER_ENABLECORS",
                "STREAMLIT_BROWSER_ENABLEXSRFPROTECTION",
            ]:
                child_env.pop(k, None)
            # Pin to our local config to avoid user profile configs introducing invalid options
            try:
                base_dir = sys._MEIPASS if getattr(sys, 'frozen', False) and hasattr(sys, '_MEIPASS') else os.path.dirname(__file__)
                cfg_path = os.path.join(base_dir, '.streamlit', 'config.toml')
                if os.path.exists(cfg_path):
                    child_env['STREAMLIT_CONFIG'] = cfg_path
            except Exception:
                pass
            _write_log(f"Launching server child with env: PORT={child_env.get('STREAMLIT_SERVER_PORT')} PID will follow...")
            try:
                logf = open(_log_path(), "a", encoding="utf-8", buffering=1)
            except Exception:
                logf = None
            proc = subprocess.Popen(
                [sys.executable, "--server"],
                stdout=logf if logf else None,
                stderr=subprocess.STDOUT if logf else None,
                creationflags=creationflags,
                cwd=os.path.dirname(app_path),
                env=child_env,
            )
            _write_log(f"Server child started, PID={getattr(proc, 'pid', '?')}")
            return proc
        else:
            cmd = [
                sys.executable,
                "-m",
                "streamlit",
                "run",
                app_path,
                "--server.headless",
                "true",
                "--server.port",
                "8501",
                "--server.address",
                "127.0.0.1",
                "--browser.gatherUsageStats",
                "false",
            ]
            creationflags = 0
            if os.name == "nt":
                creationflags = getattr(subprocess, "CREATE_NEW_PROCESS_GROUP", 0)
            # Prepare a clean environment and point Streamlit to our local config
            child_env = os.environ.copy()
            # Remove any inherited deprecated env vars that trigger warnings
            for k in [
                "STREAMLIT_SERVER_ENABLECORS",
                "STREAMLIT_BROWSER_ENABLECORS",
                "STREAMLIT_BROWSER_ENABLEXSRFPROTECTION",
            ]:
                child_env.pop(k, None)
            # Reduce log noise
            child_env["STREAMLIT_LOG_LEVEL"] = "error"
            # Use our bundled config.toml if present
            try:
                base_dir = os.path.dirname(__file__)
                cfg_path = os.path.join(base_dir, '.streamlit', 'config.toml')
                if os.path.exists(cfg_path):
                    child_env['STREAMLIT_CONFIG'] = cfg_path
            except Exception:
                pass
            return subprocess.Popen(
                cmd,
                stdout=None,
                stderr=None,
                creationflags=creationflags,
                cwd=os.path.dirname(app_path),
                env=child_env,
            )
    except Exception:
        _fatal_dialog("Failed to start Streamlit. See launcher.log for details.")
        raise


def wait_for_server(url: str, timeout: int = 60, proc: object | None = None) -> bool:
    start = time.time()
    while time.time() - start < timeout:
        try:
            r = requests.get(url, timeout=2)
            if r.status_code < 500:
                return True
        except Exception:
            pass
        # If we have a server process and it died, abort early
        try:
            if proc is not None and hasattr(proc, 'poll'):
                rc = proc.poll()
                if rc is not None:
                    _write_log(f"Server process exited early with code {rc}")
                    return False
        except Exception:
            pass
        time.sleep(0.5)
    return False


essential_message = (
    "Failed to start the embedded UI. Ensure dependencies are installed: "
    "pip install streamlit pywebview requests tableauserverclient pandas"
)


def _base_dir() -> str:
    """Return directory where bundled files live.
    - When frozen by PyInstaller onefile/onedir: use sys._MEIPASS
    - Else: use the directory of this script
    """
    try:
        if getattr(sys, 'frozen', False) and hasattr(sys, '_MEIPASS'):
            return sys._MEIPASS  # type: ignore[attr-defined]
    except Exception:
        pass
    return os.path.dirname(__file__)


def main():
    # Parse lightweight flags to support "--server" self-reexec mode
    parser = argparse.ArgumentParser(add_help=False)
    parser.add_argument("--server", action="store_true")
    try:
        args, _ = parser.parse_known_args()
    except SystemExit:
        args = argparse.Namespace(server=False)

    base = _base_dir()
    app_path = os.path.join(base, "tableau_app.py")

    # Server mode: run Streamlit directly in this process (must be main thread)
    if args.server:
        _write_log("Starting Streamlit in server mode (main thread)")
        _run_streamlit_child(app_path)
        return

    # Create a native desktop window with DPI-aware sizing
    try:
        import ctypes
        # Get system DPI scaling
        user32 = ctypes.windll.user32
        hwnd = user32.GetDesktopWindow()
        hdc = user32.GetDC(hwnd)
        dpi = ctypes.windll.gdi32.GetDeviceCaps(hdc, 88)  # LOGPIXELSX
        user32.ReleaseDC(hwnd, hdc)
        
        # Calculate scaling factor (96 DPI = 100% scaling)
        scale_factor = dpi / 96.0
        
        # Scale window dimensions
        window_width = int(BASE_WINDOW_WIDTH * scale_factor / ZOOM_FACTOR)
        window_height = int(BASE_WINDOW_HEIGHT * scale_factor / ZOOM_FACTOR)
    except Exception:
        # Fallback to base dimensions if DPI detection fails
        window_width = BASE_WINDOW_WIDTH
        window_height = BASE_WINDOW_HEIGHT
    
    # Loading screen with responsive design
    loading_html = """
    <!DOCTYPE html>
    <html><head>
    <meta charset='utf-8'>
    <meta name='viewport' content='width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no'>
    <title>Starting Tableau Metadata Extractor</title>
    <style>
        body {
            font-family: 'Segoe UI', Arial, sans-serif;
            background: #e0f2fe;
            margin: 0;
            display: flex;
            align-items: center;
            justify-content: center;
            height: 100vh;
            color: #0b1220;
            overflow: hidden;
        }
        .card {
            background: #fff;
            border-radius: 12px;
            box-shadow: 0 6px 20px rgba(0,0,0,0.1);
            padding: 28px 36px;
            text-align: center;
            max-width: 90%;
            width: 400px;
            box-sizing: border-box;
        }
        h3 {
            margin: 0 0 20px 0;
            font-size: 1.4em;
            font-weight: 600;
            color: #1e40af;
        }
        .dot {
            width: 12px;
            height: 12px;
            border-radius: 50%;
            background: #3b82f6;
            display: inline-block;
            margin: 0 6px;
            animation: b 1.2s infinite;
        }
        .dot:nth-child(2) { animation-delay: 0.2s; }
        .dot:nth-child(3) { animation-delay: 0.4s; }
        @keyframes b { 
            0%, 80%, 100% { opacity: 0.2; transform: scale(0.8); } 
            40% { opacity: 1; transform: scale(1); }
        }
        .loading-text {
            margin-top: 15px;
            font-size: 0.95em;
            color: #4b5563;
            opacity: 0.8;
        }
    </style>
    </head>
    <body>
        <div class='card'>
            <h3>Starting Tableau Metadata Extractor…</h3>
            <div><span class='dot'></span><span class='dot'></span><span class='dot'></span></div>
            <div class='loading-text'>This may take a moment on first launch</div>
        </div>
    </body>
    </html>
    """
    
    window = webview.create_window(
        title="Tableau Metadata Extractor",
        html=loading_html,
        width=window_width,
        height=window_height,
        resizable=True,
        confirm_close=False,
        text_select=True,
        fullscreen=False,
        min_size=(MIN_WINDOW_WIDTH, MIN_WINDOW_HEIGHT),  # Ensure minimum usable size
        js_api=None,
    )

    proc = start_streamlit(app_path)
    # Determine target URL based on selected/known port
    port = os.environ.get("STREAMLIT_SERVER_PORT") or "8501"
    try:
        # If parent didn't set, attempt to read from child_env choice written in log
        port = port if port and port != "0" else "8501"
    except Exception:
        port = "8501"
    url = f"http://127.0.0.1:{port}"
    _write_log(f"Waiting for server at {url}")
    if not wait_for_server(url, timeout=120, proc=proc):
        try:
            if proc is not None and hasattr(proc, 'terminate'):
                proc.terminate()
        except Exception:
            pass
        _fatal_dialog("Failed to start the embedded UI. Ensure dependencies are installed: pip install streamlit pywebview requests tableauserverclient pandas\n\nAlso ensure WebView2 Runtime is installed on Windows.")
        return
    # Switch to the Streamlit URL and maximize once GUI loop is running
    def _on_start():
        try:
            if hasattr(window, 'maximize'):
                window.maximize()
            elif hasattr(window, 'toggle_fullscreen'):
                # Fallback maximize simulation
                window.toggle_fullscreen(); window.toggle_fullscreen()
        except Exception:
            pass
        try:
            window.load_url(url)
        except Exception:
            pass
        # Apply and maintain 125% zoom with robust error handling and retries
        try:
            js_zoom = f"""
            (function() {{
                const ZOOM_LEVEL = {ZOOM_FACTOR};
                const MAX_RETRIES = 5;
                let retryCount = 0;
                let lastApplied = 0;
                const MIN_APPLY_INTERVAL = 1000; // ms between applies

                function applyZoom() {{
                    try {{
                        const now = Date.now();
                        if (now - lastApplied < MIN_APPLY_INTERVAL) return;
                        
                        // Apply zoom to both document and body for maximum compatibility
                        if (document.documentElement) {{
                            document.documentElement.style.zoom = ZOOM_LEVEL;
                        }}
                        if (document.body) {{
                            document.body.style.zoom = ZOOM_LEVEL;
                            document.body.style.transformOrigin = 'top left';
                            document.body.style.width = (100 / ZOOM_LEVEL * 100) + '%';
                            document.body.style.height = (100 / ZOOM_LEVEL * 100) + '%';
                        }}
                        
                        lastApplied = now;
                        retryCount = 0;
                    }} catch (e) {{
                        console.error('Zoom application error:', e);
                        if (retryCount < MAX_RETRIES) {{
                            retryCount++;
                            setTimeout(applyZoom, 300 * retryCount);
                        }}
                    }}
                }}

                // Initial application
                applyZoom();

                // Re-apply on DOM changes
                try {{
                    const observer = new MutationObserver(function(mutations) {{
                        applyZoom();
                    }});
                    observer.observe(document.documentElement || document.body, {{
                        childList: true,
                        subtree: true,
                        attributes: true,
                        characterData: true
                    }});
                }} catch (e) {{
                    console.error('MutationObserver setup failed:', e);
                }}

                // Periodic re-application for robustness
                const intervals = [300, 800, 1500, 3000, 5000];
                intervals.forEach((delay, index) => {{
                    setTimeout(applyZoom, delay);
                }});

                // Also re-apply on window resize
                window.addEventListener('resize', () => {{
                    setTimeout(applyZoom, 100);
                }});
            }})();
            """
            
            # Function to apply zoom with retries
            def apply_zoom_with_retry(attempt=0, max_attempts=3):
                try:
                    window.evaluate_js(js_zoom)
                except Exception as e:
                    if attempt < max_attempts:
                        import threading
                        threading.Timer(0.5 * (attempt + 1), 
                                     lambda: apply_zoom_with_retry(attempt + 1, max_attempts)).start()
            
            # Initial zoom application
            apply_zoom_with_retry()
            
        except Exception as e:
            _write_log(f"Zoom initialization error: {str(e)}")
        # Retry load shortly; some WebView2 builds ignore first navigation immediately at startup
        try:
            import threading
            def _retry():
                try:
                    window.load_url(url)
                except Exception:
                    pass
            threading.Timer(0.5, _retry).start()
            threading.Timer(1.5, _retry).start()
        except Exception:
            pass

    def on_closed() -> None:
        # When window closes, stop the Streamlit server if running in a subprocess
        try:
            if proc is not None and getattr(proc, "poll", lambda: None)() is None:
                proc.terminate()
        except Exception:
            pass

    # Attach close handler compatibly across pywebview versions
    try:
        if hasattr(window, "events") and hasattr(window.events, "closed"):
            window.events.closed += on_closed  # pywebview >= 4
        elif hasattr(window, "on_closed"):
            window.on_closed = on_closed  # legacy fallback
    except Exception:
        pass

    # Start pywebview. Maximize window on start so it appears full screen but remains windowed.
    # Note: _on_start above already defined and loads URL + maximizes. Remove duplicate.
    # Start GUI; first arg runs after loop starts (window already created above)
    webview.start(func=_on_start, debug=False)


if __name__ == "__main__":
    main()
