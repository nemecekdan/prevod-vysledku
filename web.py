"""
Webové rozhraní pro převod výsledků z Elevienu do výsledkové listiny.
Spustí malý lokální server (jen na tomto počítači) a otevře ho v prohlížeči.
Server se sám ukončí, když okno aplikace zavřete.
Spouští se přes spustit.sh.
"""
import base64
import importlib
import io
import json
import os
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import traceback
import urllib.request
import uuid
from contextlib import redirect_stdout
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import urlparse, parse_qs

import openpyxl

import convert_results as cr

APP_NAME = "Převod výsledků z Elevienu"
HOST, PORT = "127.0.0.1", 8765
HERE = Path(__file__).resolve().parent
INDEX = HERE / "web" / "index.html"
CONFIG_PATH = Path.home() / ".config" / "prevod-vysledku" / "nastaveni.json"
IDLE_TIMEOUT = 150         # s bez známek života z okna -> konec (skrytá okna prohlížeč brzdí)

convert_lock = threading.Lock()
results = {}               # token -> cesta k výsledku
last_ping = time.time()


# ------------------------------------------------------------------------------
# Pomocné funkce
# ------------------------------------------------------------------------------

def load_config():
    try:
        return json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
    except Exception:
        return {}


def save_config(cfg):
    try:
        CONFIG_PATH.parent.mkdir(parents=True, exist_ok=True)
        CONFIG_PATH.write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")
    except Exception:
        pass


IS_WIN = sys.platform.startswith("win")


def download_dir():
    try:
        if IS_WIN:
            import winreg
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER,
                                r"Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders") as k:
                d = os.path.expandvars(winreg.QueryValueEx(k, "{374DE290-123F-4565-9164-39C4925E467B}")[0])
        else:
            d = subprocess.run(["xdg-user-dir", "DOWNLOAD"], capture_output=True, text=True).stdout.strip()
        if d and Path(d).is_dir():
            return Path(d)
    except Exception:
        pass
    for name in ("Stažené", "Downloads"):
        p = Path.home() / name
        if p.is_dir():
            return p
    return Path.home()


def unique_path(path: Path) -> Path:
    if not path.exists():
        return path
    i = 2
    while True:
        p = path.with_name(f"{path.stem} ({i}){path.suffix}")
        if not p.exists():
            return p
        i += 1


def looks_like_elevien(path):
    """True, pokud soubor vypadá jako export z Elevienu (má listy nářadí / víceboje)."""
    try:
        wb = openpyxl.load_workbook(path, read_only=True)
        names = wb.sheetnames
        wb.close()
    except Exception:
        return None
    return sum(1 for n in names if cr.classify_sheet(n)) >= 3


def open_path(path):
    if IS_WIN:
        os.startfile(path)  # noqa
    elif sys.platform == "darwin":
        subprocess.Popen(["open", path])
    else:
        subprocess.Popen(["xdg-open", path], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)


def open_folder(file_path):
    """Otevře složku s výsledkem (ve Windows rovnou označí soubor)."""
    if IS_WIN:
        subprocess.Popen(["explorer", "/select,", str(file_path)])
    else:
        open_path(str(Path(file_path).parent))


_cr_mtime = Path(cr.__file__).stat().st_mtime


def fresh_converter():
    """Když se convert_results.py změnil (aktualizace), načte se znovu – bez restartu aplikace."""
    global cr, _cr_mtime
    try:
        m = Path(cr.__file__).stat().st_mtime
        if m != _cr_mtime:
            cr = importlib.reload(cr)
            _cr_mtime = m
    except Exception:
        pass
    return cr


def safe_name(name, fallback):
    name = Path(name or "").name.strip()
    return name or fallback


# ------------------------------------------------------------------------------
# Převod
# ------------------------------------------------------------------------------

def convert(payload):
    inp_name = safe_name(payload["input"]["name"], "elevien.xlsx")
    tpl_name = safe_name(payload["template"]["name"], "sablona.xlsx")
    opts = payload.get("options", {})

    vault = opts.get("vault", "auto")
    if vault not in ("auto", "best", "avg", "first"):
        vault = "auto"
    team_auto = bool(opts.get("team_auto", True))
    try:
        team_count_val = max(1, min(10, int(opts.get("team_count", 3))))
    except (TypeError, ValueError):
        team_count_val = 3
    regex = (opts.get("category_regex") or "").strip() or r"U\d+"
    team_kw = (opts.get("team_keyword") or "").strip() or "druzstv"

    cfg = load_config()
    cfg.update({"vault": vault, "team_auto": team_auto, "team_count": team_count_val,
                "category_regex": regex, "team_keyword": team_kw})
    save_config(cfg)

    fresh_converter()
    tmp = Path(tempfile.mkdtemp(prefix="prevod-"))
    try:
        inp = tmp / "in.xlsx"    # pevná přípona: mobil exporty přejmenuje (….xlsx_2.xls), openpyxl by je odmítl
        tpl = tmp / "tpl.xlsx"
        inp.write_bytes(base64.b64decode(payload["input"]["data"]))
        tpl.write_bytes(base64.b64decode(payload["template"]["data"]))

        notes = []
        swapped = False
        if looks_like_elevien(inp) is False and looks_like_elevien(tpl):
            inp, tpl = tpl, inp
            inp_name, tpl_name = tpl_name, inp_name
            swapped = True
            notes.append("Soubory byly zaměněné – automaticky jsem je prohodil.")

        out_dir = download_dir()
        out = unique_path(out_dir / f"{Path(tpl_name).stem}_vyplneno.xlsx")

        buf = io.StringIO()
        with convert_lock, redirect_stdout(buf):
            report = cr.process_excel(str(inp), str(tpl), str(out), vault_mode=vault,
                             team_count=None if team_auto else team_count_val,
                             category_regex=regex, team_keyword=team_kw)
        log = buf.getvalue()
        missing = [ln.split(":")[0].strip() for ln in log.splitlines()
                   if "jednotlivci -> — (nenalezeno), družstva -> — (nenalezeno)" in ln]
        if missing:
            notes.append("V šabloně jsem nenašel listy pro kategorie: " + ", ".join(missing)
                         + ". Zkontrolujte šablonu nebo „Označení kategorií“ v pokročilém nastavení.")
        token = uuid.uuid4().hex
        results[token] = out
        return {"ok": True, "token": token, "filename": out.name, "folder": str(out_dir),
                "path": str(out), "swapped": swapped, "notes": notes, "log": log, "report": report}
    except SystemExit as e:
        return {"ok": False, "error": str(e), "log": ""}
    except PermissionError:
        return {"ok": False, "error": "Výsledek nelze zapsat. Není soubor otevřený v jiném programu?", "log": ""}
    except Exception as e:
        return {"ok": False, "error": f"{type(e).__name__}: {e}", "log": traceback.format_exc()}
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


# ------------------------------------------------------------------------------
# HTTP server
# ------------------------------------------------------------------------------

class Handler(BaseHTTPRequestHandler):
    def log_message(self, *a):
        pass

    def _send(self, code, body, ctype="application/json; charset=utf-8", extra=None):
        if isinstance(body, (dict, list)):
            body = json.dumps(body, ensure_ascii=False).encode("utf-8")
        elif isinstance(body, str):
            body = body.encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        for k, v in (extra or {}).items():
            self.send_header(k, v)
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self):
        global last_ping
        url = urlparse(self.path)
        if url.path in ("/", "/index.html"):
            self._send(200, INDEX.read_bytes(), "text/html; charset=utf-8")
        elif url.path == "/api/ping":
            last_ping = time.time()
            self._send(200, {"ok": True, "app": "prevod-vysledku"})
        elif url.path == "/api/config":
            self._send(200, load_config())
        elif url.path == "/api/download":
            token = parse_qs(url.query).get("t", [""])[0]
            p = results.get(token)
            if not p or not p.is_file():
                self._send(404, {"ok": False})
                return
            from urllib.parse import quote
            self._send(200, p.read_bytes(),
                       "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                       {"Content-Disposition": f"attachment; filename*=UTF-8''{quote(p.name)}"})
        else:
            self._send(404, {"ok": False})

    def do_POST(self):
        url = urlparse(self.path)
        try:
            length = int(self.headers.get("Content-Length", 0))
            data = json.loads(self.rfile.read(length) or b"{}")
        except Exception:
            self._send(400, {"ok": False, "error": "Neplatný požadavek."})
            return
        if url.path == "/api/convert":
            self._send(200, convert(data))
        elif url.path == "/api/choose":       # ev. č. vybrané z více osob se stejným jménem
            p = results.get(data.get("token", ""))
            if not p:
                self._send(404, {"ok": False, "error": "Výsledek už není k dispozici."})
                return
            try:
                with convert_lock:
                    fresh_converter().apply_gis_choice(str(p), str(data["list"]), int(data["row"]), int(data["id"]),
                                                             str(data["jmeno"]), data.get("oddil"),
                                                             data.get("rocnik"), data.get("trener"))
                self._send(200, {"ok": True})
            except PermissionError:
                self._send(200, {"ok": False, "error": "Soubor je otevřený v jiném programu – zavřete ho a zkuste to znovu."})
            except (KeyError, ValueError, TypeError) as e:
                self._send(200, {"ok": False, "error": str(e) or "Neplatný požadavek."})
        elif url.path in ("/api/open", "/api/folder"):
            p = results.get(data.get("token", ""))
            if not p:
                self._send(404, {"ok": False})
                return
            try:
                if url.path == "/api/open":
                    open_path(str(p))
                else:
                    open_folder(p)
                self._send(200, {"ok": True})
            except Exception as e:
                self._send(200, {"ok": False, "error": str(e)})
        else:
            self._send(404, {"ok": False})


def already_running():
    try:
        with urllib.request.urlopen(f"http://{HOST}:{PORT}/api/ping", timeout=1) as r:
            return json.loads(r.read()).get("app") == "prevod-vysledku"
    except Exception:
        return False


def open_window(url):
    """Otevře aplikaci ideálně jako samostatné okno (Chromium/Chrome v režimu aplikace)."""
    candidates = [shutil.which(b) for b in ("google-chrome", "google-chrome-stable", "chromium",
                                            "chromium-browser", "microsoft-edge", "chrome", "msedge")]
    if IS_WIN:
        for base in (os.environ.get("PROGRAMFILES(X86)"), os.environ.get("PROGRAMFILES"),
                     os.environ.get("LOCALAPPDATA")):
            if base:
                candidates += [os.path.join(base, r"Google\Chrome\Application\chrome.exe"),
                               os.path.join(base, r"Microsoft\Edge\Application\msedge.exe")]
    for exe in candidates:
        if exe and os.path.isfile(exe):
            try:
                kw = {"creationflags": 0x00000008 | 0x00000200} if IS_WIN else {"start_new_session": True}
                subprocess.Popen([exe, f"--app={url}", "--window-size=820,900"],
                                 stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, **kw)
                return
            except Exception:
                pass
    import webbrowser
    webbrowser.open(url)


def watchdog(server):
    while True:
        time.sleep(5)
        if time.time() - last_ping > IDLE_TIMEOUT:
            server.shutdown()
            return


def windows_shortcuts():
    """Ve Windows vytvoří zástupce v nabídce Start a na ploše (jen když chybí / složka se přesunula)."""
    marker = HERE / ".venv-win" / "zastupce.txt"
    try:
        if marker.read_text(encoding="utf-8") == str(HERE):
            return
    except Exception:
        pass
    pythonw = Path(sys.executable).with_name("pythonw.exe")
    q = lambda x: str(x).replace("'", "''")          # apostrof v cestě pro PowerShell
    ps = f"""
$ws = New-Object -ComObject WScript.Shell
$dirs = @([Environment]::GetFolderPath('Programs'), [Environment]::GetFolderPath('Desktop'))
foreach ($d in $dirs) {{
  $s = $ws.CreateShortcut((Join-Path $d '{APP_NAME}.lnk'))
  $s.TargetPath = '{q(pythonw)}'
  $s.Arguments = '"{q(HERE / 'web.py')}"'
  $s.WorkingDirectory = '{q(HERE)}'
  $s.IconLocation = '{q(HERE / 'web' / 'ikona.ico')}'
  $s.Description = 'Vyplní výsledkovou listinu podle exportu z Elevienu'
  $s.Save()
}}
"""
    enc = base64.b64encode(ps.encode("utf-16-le")).decode()
    r = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-EncodedCommand", enc],
                       capture_output=True, creationflags=0x08000000)
    if r.returncode == 0:
        marker.write_text(str(HERE), encoding="utf-8")


def main():
    if IS_WIN:
        threading.Thread(target=windows_shortcuts, daemon=True).start()
    url = f"http://{HOST}:{PORT}/"
    if already_running():
        open_window(url)
        return
    try:
        server = ThreadingHTTPServer((HOST, PORT), Handler)
    except OSError:                       # port obsazený jiným programem -> libovolný volný
        server = ThreadingHTTPServer((HOST, 0), Handler)
        url = f"http://{HOST}:{server.server_address[1]}/"
    print(f"Aplikace běží na {url} (ukončí se po zavření okna)")
    threading.Thread(target=watchdog, args=(server,), daemon=True).start()
    if not os.environ.get("PREVOD_BEZ_OKNA"):
        open_window(url)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass


if __name__ == "__main__":
    main()
