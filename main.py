"""MN Production Database - Windows tray program (starts hidden, scans Excel files in the background)."""
import os, sys, threading, subprocess, webbrowser
import core
from PIL import Image, ImageDraw
try: import pystray
except ImportError: pystray = None

TITLE = 'MN Production Database'
COLORS = {'idle': '#1fa855', 'scanning': '#2d7ff9', 'paused': '#f5a623', 'error': '#d93025'}   # green / blue / amber / red
RUN_KEY, RUN_NAME = r'Software\Microsoft\Windows\CurrentVersion\Run', 'MNProductionDatabase'
_icons = {}

def make_icon(state):
    if state not in _icons:
        im = Image.open(os.path.join(core.base_dir(), 'assets', 'logo.png')).convert('RGBA').resize((64, 64))
        d = ImageDraw.Draw(im); d.ellipse((36, 36, 62, 62), fill=COLORS.get(state, COLORS['idle']), outline='white', width=3)
        _icons[state] = im
    return _icons[state]

# ---- start with Windows (current user, no administrator rights needed) ----
def exe_command():
    if getattr(sys, 'frozen', False): return '"%s" --background' % sys.executable
    pyw = sys.executable[:-len('python.exe')] + 'pythonw.exe' if sys.executable.lower().endswith('python.exe') else sys.executable
    return '"%s" "%s" --background' % (pyw, os.path.abspath(__file__))
def autostart_enabled():
    if os.name != 'nt': return False
    import winreg
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, RUN_KEY) as k: winreg.QueryValueEx(k, RUN_NAME); return True
    except OSError: return False
def set_autostart(on):
    if os.name != 'nt': return
    import winreg
    with winreg.OpenKey(winreg.HKEY_CURRENT_USER, RUN_KEY, 0, winreg.KEY_SET_VALUE) as k:
        if on: winreg.SetValueEx(k, RUN_NAME, 0, winreg.REG_SZ, exe_command())
        else:
            try: winreg.DeleteValue(k, RUN_NAME)
            except OSError: pass

# ---- only one copy at a time ----
_mutex = None
def single_instance():
    global _mutex
    if os.name != 'nt': return True
    import ctypes
    _mutex = ctypes.windll.kernel32.CreateMutexW(None, False, 'Local\\MNProductionDatabase')
    return ctypes.windll.kernel32.GetLastError() != 183          # 183 = already exists

def open_ui(port):
    url = 'http://127.0.0.1:%d/' % port
    for p in (r'%ProgramFiles(x86)%\Microsoft\Edge\Application\msedge.exe', r'%ProgramFiles%\Microsoft\Edge\Application\msedge.exe',
              r'%ProgramFiles%\Google\Chrome\Application\chrome.exe', r'%ProgramFiles(x86)%\Google\Chrome\Application\chrome.exe'):
        p = os.path.expandvars(p)
        if os.path.exists(p):
            subprocess.Popen([p, '--app=' + url, '--window-size=480,860']); return
    webbrowser.open(url)

def main():
    args = set(sys.argv[1:]); core.setup_log(); core.log.info('starting %s', ' '.join(sys.argv[1:]))
    cfg = core.load_cfg(); core.save_cfg(cfg)
    if not single_instance(): open_ui(int(cfg['port'])); return           # already running: just open the window
    db = core.DB(os.path.join(core.data_dir(), 'production.db')); core.seed_if_empty(db)
    if cfg['autostart']:
        try: set_autostart(True)
        except Exception as e: core.log.info('autostart: %s', e)
    holder = {}
    def tip(s): return ('%s | %s rows | %s' % (TITLE, format(s['rows'], ','), s['message']))[:127]
    def on_change(s):
        ic = holder.get('icon')
        if ic: ic.icon = make_icon(s['state']); ic.title = tip(s); ic.update_menu()
    def on_new(msg):
        ic = holder.get('icon')
        if ic and cfg['notifications']:
            try: ic.notify(msg, TITLE)
            except Exception: pass
    scanner = core.Scanner(db, cfg, on_change, on_new)
    server = None
    for port in range(int(cfg['port']), int(cfg['port']) + 10):          # if the port is taken use the next one
        try: cfg['port'] = port; server = core.make_server(db, cfg, scanner); break
        except OSError: continue
    if server: threading.Thread(target=server.serve_forever, daemon=True).start()
    ui = lambda *a: open_ui(int(cfg['port']))

    def toggle_pause(icon, item): scanner.pause(not scanner.paused)
    def toggle_auto(icon, item):
        cfg['autostart'] = not autostart_enabled(); core.save_cfg(cfg)
        try: set_autostart(cfg['autostart'])
        except Exception as e: core.log.info('autostart: %s', e)
    def open_folder(icon, item):
        try: os.startfile(cfg['watch_folders'][0])
        except Exception as e: core.log.info('open folder: %s', e)
    def choose_folder(icon, item):
        def run():
            import tkinter as tk
            from tkinter import filedialog
            r = tk.Tk(); r.withdraw(); r.attributes('-topmost', True)
            d = filedialog.askdirectory(title='Choose the folder that holds the production Excel files'); r.destroy()
            if d: cfg['watch_folders'] = [os.path.normpath(d)]; core.save_cfg(cfg); scanner.trigger(True)
        threading.Thread(target=run, daemon=True).start()
    def open_log(icon, item):
        try: os.startfile(os.path.join(core.data_dir(), 'log.txt'))
        except Exception as e: core.log.info('open log: %s', e)
    def quit_app(icon, item):
        scanner.stop_flag = True; scanner.wake.set()
        if server: server.shutdown()
        icon.stop()

    M, I = pystray.MenuItem, pystray.Menu
    menu = I(M(lambda item: tip(scanner.status), None, enabled=False), I.SEPARATOR,
             M('Open Production Database', ui, default=True),
             M('Scan now', lambda icon, item: scanner.trigger(True)),
             M(lambda item: 'Resume scanning' if scanner.paused else 'Pause scanning', toggle_pause),
             M('Open watch folder', open_folder), M('Change watch folder...', choose_folder), I.SEPARATOR,
             M('Start with Windows', toggle_auto, checked=lambda item: autostart_enabled()),
             M('Open log file', open_log), M('Exit', quit_app))
    icon = pystray.Icon('mnproduction', make_icon('scanning'), TITLE, menu); holder['icon'] = icon
    scanner.start()
    if '--show' in args: threading.Timer(1.5, ui).start()                # only opens a window when asked
    icon.run()                                                            # blocks: the program lives in the tray

if __name__ == '__main__':
    try: main()
    except Exception:
        core.setup_log(); core.log.exception('fatal'); raise
