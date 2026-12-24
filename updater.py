"""GitHub stable releases for the Windows desktop app."""
import json
import re
import threading
import webbrowser
from pathlib import Path
from queue import Queue
from urllib.request import Request, urlopen

REPO = "JaylonChun10/ExcelStyleStatistics"
RELEASES = f"https://github.com/{REPO}/releases"
ASSET = "ExcelStyleStatistics.exe"
APP_VERSION = json.loads(Path(__file__).with_name("version.json").read_text("utf8"))["version"]


def version_key(version):
    if not re.fullmatch(r"v?[0-9]+\.[0-9]+\.[0-9]+", version):
        raise ValueError("版本号格式无效")
    return tuple(map(int, version.lstrip("v").split(".")))


def check_release():
    request = Request(f"https://api.github.com/repos/{REPO}/releases/latest",
                      headers={"User-Agent": f"ExcelStyleStatistics/{APP_VERSION}"})
    with urlopen(request, timeout=8) as response:
        data = json.load(response)
    if data["draft"] or data["prerelease"]:
        return None
    tag = data["tag_name"]
    if version_key(tag) <= version_key(APP_VERSION):
        return None
    url = f"{RELEASES}/download/{tag}/{ASSET}"
    ready = any(a.get("browser_download_url") == url and a.get("state") == "uploaded"
                and a.get("size", 0) > 0 for a in data["assets"])
    if not ready:
        raise ValueError("新版程序尚未上传完成，请稍后重试。")
    return tag, (data.get("body") or "").strip()[:500], url


def install_update_button(root, footer):
    from tkinter import messagebox, ttk

    results = Queue()

    def worker():
        try:
            results.put(check_release())
        except Exception as error:
            results.put(error)

    def poll(manual):
        if results.empty():
            root.after(150, poll, manual)
            return
        result = results.get()
        button.configure(text="检查更新", state="normal")
        if isinstance(result, Exception):
            if manual and messagebox.askyesno(
                "检查更新失败", f"{result}\n\n是否打开 GitHub 发布页？", parent=root
            ):
                webbrowser.open(RELEASES)
        elif result is None:
            if manual:
                messagebox.showinfo("检查更新", f"当前版本 v{APP_VERSION}，暂无更新。", parent=root)
        else:
            tag, notes, url = result
            msg = (f"当前版本 v{APP_VERSION}，发现新版 {tag}。\n\n{notes}\n\n"
                   "是否用浏览器下载新版？下载完成后，请退出旧版并运行新文件。")
            if messagebox.askyesno("发现新版本", msg, parent=root):
                if not webbrowser.open(url):
                    messagebox.showerror("请手动下载", url, parent=root)

    def start(manual=True):
        if manual:
            root.after_cancel(timer)
        if button.instate(["disabled"]):
            return
        button.configure(text="正在检查…", state="disabled")
        threading.Thread(target=worker, daemon=True).start()
        root.after(150, poll, manual)

    button = ttk.Button(footer, text="检查更新", command=start)
    button.pack(side="left")
    timer = root.after(1000, start, False)
