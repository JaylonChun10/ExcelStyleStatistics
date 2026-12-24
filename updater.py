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

def check_release():
    req = Request(f"https://api.github.com/repos/{REPO}/releases/latest", headers={"User-Agent": f"ExcelStyleStatistics/{APP_VERSION}"})
    with urlopen(req, timeout=8) as response: data = json.load(response)
    if data["draft"] or data["prerelease"]: return None
    tag = data["tag_name"]
    if version_key(tag) <= version_key(APP_VERSION): return None
    asset = next((a for a in data["assets"] if a.get("name") == ASSET and a.get("state") == "uploaded" and a.get("size", 0) > 0), None)
    if not asset: raise ValueError("新版程序尚未上传完成，请稍后重试。")
    return tag, (data.get("body") or "").strip()[:500], asset["browser_download_url"], asset.get("digest")

def _download(url, expected_digest):
    if not getattr(sys, "frozen", False): raise RuntimeError("当前为源码运行，请使用 Windows EXE 运行自动升级。")
    target = Path(sys.executable).resolve()
    if target.name.lower() != ASSET.lower(): raise RuntimeError("当前程序文件名不是标准升级文件。")
    part = Path(tempfile.gettempdir()) / f"{ASSET}.{os.getpid()}.download"
    try:
        digest = sha256()
        with urlopen(Request(url, headers={"User-Agent": f"ExcelStyleStatistics/{APP_VERSION}"}), timeout=60) as response, part.open("wb") as output:
            while True:
                chunk = response.read(1024 * 1024)
                if not chunk: break
                output.write(chunk); digest.update(chunk)
        if expected_digest and expected_digest.startswith("sha256:") and f"sha256:{digest.hexdigest()}" != expected_digest: raise RuntimeError("新版文件校验失败，已取消升级。")
        if part.stat().st_size < 1024 * 1024: raise RuntimeError("下载文件异常，已取消升级。")
        return part, target
    except Exception: part.unlink(missing_ok=True); raise

def _replace_and_restart(part, target):
    script = Path(tempfile.gettempdir()) / f"excel_style_update_{os.getpid()}.cmd"
    script.write_text(f'''@echo off
:wait
tasklist /FI "PID eq {os.getpid()}" 2>NUL | find "{os.getpid()}" >NUL
if not errorlevel 1 (timeout /t 1 /nobreak >NUL & goto wait)
move /Y "{part}" "{target}" >NUL
start "" "{target}"
del "%~f0"
''', encoding="mbcs")
    subprocess.Popen(["cmd.exe", "/d", "/c", str(script)], creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0), close_fds=True)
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
