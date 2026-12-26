"""GitHub stable release checker and in-place Windows updater."""
import json, os, re, subprocess, sys, tempfile, threading
from hashlib import sha256
from pathlib import Path
from queue import Queue
from urllib.request import Request, urlopen

REPO = "JaylonChun10/ExcelStyleStatistics"
RELEASES = f"https://github.com/{REPO}/releases"
APP_VERSION = json.loads(Path(__file__).with_name("version.json").read_text("utf8"))["version"]
ASSET = "ExcelStyleStatistics.exe"

def version_key(version):
    if not re.fullmatch(r"v?\d+\.\d+\.\d+", version): raise ValueError("版本号格式无效")
    return tuple(map(int, version.lstrip("v").split(".")))

MANIFEST = f"{RELEASES}/latest/download/update.json"
VERSION_HINT = f"https://raw.githubusercontent.com/{REPO}/main/version.json"


def _read_json(url):
    req = Request(url, headers={"User-Agent": f"ExcelStyleStatistics/{APP_VERSION}",
                                "Cache-Control": "no-cache"})
    with urlopen(req, timeout=10) as response:
        data = json.loads(response.read(65537))
    if not isinstance(data, dict):
        raise ValueError("版本信息无效")
    return data


def _version(data):
    value = data.get("version")
    if not isinstance(value, str) or not re.fullmatch(r"[0-9]+[.][0-9]+[.][0-9]+", value):
        raise ValueError("版本号无效")
    return value


def _release(data, expected=None):
    version = _version(data)
    if expected is not None and version != expected:
        raise ValueError("版本清单不匹配")
    digest = data.get("sha256")
    if not isinstance(digest, str) or not re.fullmatch("[0-9a-f]{64}", digest):
        raise ValueError("缺少有效的 SHA-256 校验值")
    if version_key(version) <= version_key(APP_VERSION):
        return None
    tag = f"v{version}"
    return tag, str(data.get("note", ""))[:500], f"{RELEASES}/download/{tag}/{ASSET}", "sha256:" + digest


def check_release():
    try:
        return _release(_read_json(MANIFEST))
    except (OSError, ValueError):
        # The branch may be ahead of the build. Only trust a published attachment.
        try:
            version = _version(_read_json(VERSION_HINT))
            url = f"{RELEASES}/download/v{version}/update.json"
            return _release(_read_json(url), version)
        except (OSError, ValueError) as error:
            raise RuntimeError("暂时无法获取正式版信息，请检查网络或代理，稍后重试。") from error


def _download(url, expected_digest):
    if not getattr(sys, "frozen", False): raise RuntimeError("当前为源码运行，请使用 Windows EXE 运行自动升级。")
    target = Path(sys.executable).resolve()
    with tempfile.NamedTemporaryFile(dir=target.parent, suffix=".download", delete=False) as temp:
        part = Path(temp.name)
    try:
        digest = sha256()
        with urlopen(Request(url, headers={"User-Agent": f"ExcelStyleStatistics/{APP_VERSION}"}), timeout=60) as response, part.open("wb") as output:
            while True:
                chunk = response.read(1024 * 1024)
                if not chunk: break
                output.write(chunk); digest.update(chunk)
        if f"sha256:{digest.hexdigest()}" != expected_digest:
            raise RuntimeError("新版文件校验失败，已取消升级。")
        if part.stat().st_size < 1024 * 1024: raise RuntimeError("下载文件异常，已取消升级。")
        return part, target
    except Exception: part.unlink(missing_ok=True); raise

def _replace_and_restart(part, target):
    script = Path(tempfile.gettempdir()) / f"excel_style_update_{os.getpid()}.cmd"
    script.write_text(f'''@echo off
:wait
tasklist /FI "PID eq {os.getpid()}" 2>NUL | find "{os.getpid()}" >NUL
if not errorlevel 1 (timeout /t 1 /nobreak >NUL & goto wait)
for /L %%i in (1,1,30) do (
    move /Y "%UPDATE_PART%" "%UPDATE_TARGET%" >NUL 2>&1 && goto done
    ping -n 2 127.0.0.1 >NUL
)
:done
start "" "%UPDATE_TARGET%"
del "%~f0"
''', encoding="mbcs")
    subprocess.Popen(["cmd.exe", "/d", "/c", str(script)], creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0), close_fds=True,
                     env=dict(os.environ, UPDATE_PART=str(part), UPDATE_TARGET=str(target), PYINSTALLER_RESET_ENVIRONMENT="1"))
    os._exit(0)

def install_update(root, url, digest): _replace_and_restart(*_download(url, digest))

def install_update_button(root, footer):
    from tkinter import messagebox, ttk
    results = Queue()
    def worker():
        try: results.put(check_release())
        except Exception as error: results.put(error)
    def poll(manual):
        if results.empty(): root.after(150, poll, manual); return
        result = results.get(); button.configure(text="检查更新", state="normal")
        if isinstance(result, Exception):
            if manual: messagebox.showerror("检查更新失败", str(result), parent=root)
        elif result is None:
            if manual: messagebox.showinfo("检查更新", f"当前版本 v{APP_VERSION}，暂无更新。", parent=root)
        else:
            tag, notes, url, digest = result
            msg = f"当前版本 v{APP_VERSION}，发现新版 {tag}。\n\n{notes}\n\n确认后将自动下载、校验、替换并重启程序。"
            if messagebox.askyesno("发现新版本", msg, parent=root):
                button.configure(text="正在下载…", state="disabled")
                def download_worker():
                    try: install_update(root, url, digest)
                    except Exception as error: results.put(error); root.after(0, lambda: poll(True))
                threading.Thread(target=download_worker, daemon=True).start()
    def start(manual=True):
        if manual:
            try: root.after_cancel(timer)
            except Exception: pass
        if button.instate(["disabled"]): return
        button.configure(text="正在检查…", state="disabled"); threading.Thread(target=worker, daemon=True).start(); root.after(150, poll, manual)
    button = ttk.Button(footer, text="检查更新", command=start); button.pack(side="left")
    timer = root.after(1000, start, False)
