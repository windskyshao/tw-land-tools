try:                                   # 11-27 同事筆電 HTTPS「DSO: LOAD_FAILED」：Windows 憑證讀不了就改用內建憑證清單
    import ssl_fix as _ssl_fix
    _ssl_fix.install()
except Exception:
    pass
import psutil
import subprocess
import threading

# 🔥 Windows 高 DPI 支援：必須在 import tkinter 之前設定
import ctypes
try:
    # 告訴 Windows 此程式支援高 DPI
    ctypes.windll.shcore.SetProcessDpiAwareness(2)  # PROCESS_PER_MONITOR_DPI_AWARE
except Exception:
    try:
        # 舊版 Windows 的 fallback
        ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass

import tkinter as tk
from tkinter import font, scrolledtext, filedialog, messagebox, ttk
import tkinter.simpledialog as simpledialog
import re
from ctypes import wintypes
import unicodedata
import os
import time
import json
from datetime import datetime

# 🔥 提前建立 root 並顯示 splash，讓使用者啟動瞬間就看到視窗（避免「黑屏 3 秒沒反應」感）
# 後續所有 widget / 函式定義照常建在這個 root 上
# 工作列圖示：視窗圖示設成安裝程式那個「地」字圖示(exe 本身也內嵌同一個)。
# 不設 AppUserModelID：設了之後「釘選在工作列」會跟 exe 對不起來，釘選留不住、顯示舊圖
root = tk.Tk()
root.title("地籍資料查詢系統 - 載入中...")
try:            # 12-09 使用者：白白小小的系統彈窗 → 全部換成有色帶標題的大字視窗(物件編輯器、帳密管理…都吃得到)
    import deal_ui as _dui_mb
    _dui_mb.install_messagebox(root)
except Exception as _e_mb:
    print(f"[彈窗樣式] 沒換成：{_e_mb}")
for _ico_dir in (getattr(__import__("sys"), "_MEIPASS", ""), os.path.dirname(os.path.abspath(__import__("sys").argv[0])),
                 os.path.dirname(os.path.abspath(__file__)), os.path.join(os.path.dirname(os.path.abspath(__file__)), "installer", "art")):
    if _ico_dir and os.path.exists(os.path.join(_ico_dir, "app.ico")):
        try:
            root.iconbitmap(default=os.path.join(_ico_dir, "app.ico"))   # default＝之後開的子視窗也用同一個圖示
        except Exception:
            pass
        break


def _refresh_outer_icon(app_dir=None, src=None, notify=True):
    """12-26 使用者：同事更新後桌面/工作列圖示還是舊的，刪掉重建也一樣。
    原因：安裝程式的捷徑圖示指向安裝資料夾最外層的 app.ico，但自動更新只換 exe 和 _internal，
    最外層那份永遠是當初安裝時的舊圖 → 捷徑、重建的捷徑、工作列釘選都讀到舊圖。
    做法：開程式時比對 _internal\\app.ico；不一樣就換成新的，再請 Windows 刷新圖示。
    最外層沒有 app.ico(不是用安裝程式裝的，例如 dist-0)就不動。回傳做了什麼(給測試/紀錄看)"""
    import os, sys
    try:
        if app_dir is None:
            if not getattr(sys, "frozen", False):
                return "skip-dev"
            app_dir = os.path.dirname(os.path.abspath(sys.executable))
        if src is None:
            src = os.path.join(getattr(sys, "_MEIPASS", "") or os.path.join(app_dir, "_internal"), "app.ico")
        dst = os.path.join(app_dir, "app.ico")
        if not os.path.isfile(dst) or not os.path.isfile(src):
            return "skip-none"
        if os.path.normcase(os.path.abspath(src)) == os.path.normcase(os.path.abspath(dst)):
            return "skip-same-file"
        with open(src, "rb") as f:
            new = f.read()
        with open(dst, "rb") as f:
            old = f.read()
        if not new or new == old:
            return "same"
        tmp = dst + ".new"
        with open(tmp, "wb") as f:
            f.write(new)
        os.replace(tmp, dst)
        if notify:
            _shell_icon_refresh()
        return "updated"
    except Exception as e:
        try:
            if os.path.exists(dst + ".new"):
                os.remove(dst + ".new")
        except Exception:
            pass
        return f"fail:{e}"


def _shell_icon_refresh():
    """請 Windows 重讀圖示(桌面/開始選單/工作列)"""
    import os
    try:
        import ctypes
        ctypes.windll.shell32.SHChangeNotify(0x08000000, 0, None, None)   # SHCNE_ASSOCCHANGED
    except Exception:
        pass
    try:
        import subprocess
        ie4 = os.path.join(os.environ.get("SystemRoot", r"C:\Windows"), "System32", "ie4uinit.exe")
        if os.path.isfile(ie4):
            subprocess.Popen([ie4, "-show"], creationflags=0x08000000)   # CREATE_NO_WINDOW
    except Exception:
        pass


_ICON_TOOL_PREFIXES = ("地籍圖處理工具", "電子謄本結構化", "電傳謄本結構化")


def _icon_fingerprint_file(app_dir, src=None):
    """12-28 使用者：圖示要從根本解決。Windows 是「照路徑」記圖示：同一路徑的檔案換了內容，
    它常常照樣顯示記住的舊圖(刪快取、重開機都不一定好)。
    根本做法：主程式圖示另存一份「檔名帶內容指紋」的 app_<8碼>.ico 放在安裝資料夾最外層
    (更新只覆蓋 _internal，不會被刪)；圖示一改檔名就變，捷徑改指新檔名 → Windows 一定重讀。
    回傳指紋圖示的完整路徑；做不到回 None"""
    import os, sys, hashlib
    try:
        if src is None:
            src = os.path.join(getattr(sys, "_MEIPASS", "") or os.path.join(app_dir, "_internal"), "app.ico")
        with open(src, "rb") as f:
            data = f.read()
        if not data:
            return None
        dst = os.path.join(app_dir, f"app_{hashlib.md5(data).hexdigest()[:8]}.ico")
        if not os.path.isfile(dst) or os.path.getsize(dst) != len(data):
            tmp = dst + ".new"
            with open(tmp, "wb") as f:
                f.write(data)
            os.replace(tmp, dst)
        return dst
    except Exception:
        return None


def _old_fingerprint_icons(app_dir, keep):
    """安裝資料夾裡舊的 app_<8碼>.ico(不含 keep)"""
    import os, re
    try:
        names = os.listdir(app_dir)
    except Exception:
        return []
    k = os.path.basename(keep or "").lower()
    return [os.path.join(app_dir, n) for n in names
            if re.fullmatch(r"app_[0-9a-f]{8}\.ico", n.lower()) and n.lower() != k]


def _shortcut_fix_plan(app_dir, links, files=None, main_ico=None):
    """12-26 使用者：有圖示的子工具也要修。捷徑(桌面/開始選單/工作列釘選)要怎麼改：
    ‧ 子工具每次更新檔名帶新版號、舊版 exe 會刪掉 → 指著舊版的捷徑改指最新版(新路徑，圖示一定重讀)
    ‧ 主程式捷徑 → 改指目前的指紋圖示 main_ico(見 _icon_fingerprint_file)
    links：[{path, target, icon}]；回傳要改的 [{path, target, icon}]"""
    import os, re
    if files is None:
        try:
            files = os.listdir(app_dir)
        except Exception:
            files = []
    app = os.path.normcase(os.path.abspath(app_dir))
    low = {f.lower() for f in files}

    def ver_key(name, prefix):
        return tuple(int(n) for n in re.findall(r"\d+", name[len(prefix):]))

    def newest(prefix):
        c = [f for f in files if f.startswith(prefix) and f.lower().endswith(".exe")]
        return max(c, key=lambda f: ver_key(f, prefix)) if c else None

    if not main_ico:
        main_ico = os.path.join(app_dir, "app.ico") if "app.ico" in low else os.path.join(app_dir, "_internal", "app.ico")
    ours = {app, os.path.normcase(os.path.join(app, "_internal"))}
    plan = []
    for L in links or []:
        t = str(L.get("target") or "")
        if not t or not L.get("path"):
            continue
        if os.path.normcase(os.path.dirname(os.path.abspath(t))) != app:
            continue
        name = os.path.basename(t)
        icon = str(L.get("icon") or "").rsplit(",", 1)[0].strip()
        if name.lower() == "地籍資料查詢系統.exe":
            # 圖示是空的或用本程式自己的檔(exe、app.ico、舊指紋圖示)→ 一律改指目前的指紋圖示；
            # 使用者自己挑的別處圖示不動
            mine = not icon or os.path.normcase(os.path.dirname(os.path.abspath(icon))) in ours
            if mine and os.path.normcase(os.path.abspath(icon or "x")) != os.path.normcase(os.path.abspath(main_ico)):
                plan.append({"path": L["path"], "target": t, "icon": main_ico + ",0"})
            continue
        for p in _ICON_TOOL_PREFIXES:
            if name.startswith(p) and name.lower().endswith(".exe"):
                cur = newest(p)
                if cur and cur.lower() != name.lower():
                    nt = os.path.join(app_dir, cur)
                    plan.append({"path": L["path"], "target": nt, "icon": nt + ",0"})
                break
    return plan


def _icon_candidate_lnks(app_dir, folders=None):
    """桌面、開始選單、工作列釘選裡，內容提到本安裝資料夾名稱的 .lnk(捷徑檔裡路徑存成 UTF-16 或系統編碼)"""
    import os
    if folders is None:
        folders = []
        try:
            import ctypes
            buf = ctypes.create_unicode_buffer(520)
            for csidl, rec in ((0x10, False), (0x19, False), (0x0b, True), (0x16, True)):   # 桌面/公用桌面/開始選單/公用開始選單
                buf.value = ""
                if ctypes.windll.shell32.SHGetFolderPathW(None, csidl, None, 0, buf) == 0 and buf.value:
                    folders.append((buf.value, rec))
        except Exception:
            pass
        ad = os.environ.get("APPDATA", "")
        if ad:
            folders.append((os.path.join(ad, "Microsoft", "Internet Explorer", "Quick Launch", "User Pinned"), True))
    base = os.path.basename(os.path.normpath(app_dir))
    needles = [base.encode("utf-16-le")]
    try:
        needles.append(base.encode("mbcs"))
    except Exception:
        pass
    out, seen = [], set()
    for d, rec in folders:
        if not d or not os.path.isdir(d):
            continue
        walker = os.walk(d) if rec else [(d, [], os.listdir(d))]
        for root_, _dirs, fs in walker:
            for f in fs:
                if not f.lower().endswith(".lnk"):
                    continue
                p = os.path.join(root_, f)
                k = os.path.normcase(p)
                if k in seen:
                    continue
                seen.add(k)
                try:
                    if os.path.getsize(p) > 1_000_000:
                        continue
                    with open(p, "rb") as fh:
                        data = fh.read()
                except Exception:
                    continue
                if any(n and n in data for n in needles):
                    out.append(p)
    return out


def _run_ps_hidden(script, timeout=60):
    """不開黑窗跑一段 PowerShell，回傳輸出文字(UTF-8)"""
    import base64, subprocess
    enc = base64.b64encode(("[Console]::OutputEncoding=[Text.Encoding]::UTF8\n" + script).encode("utf-16-le")).decode()
    r = subprocess.run(["powershell.exe", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass",
                        "-EncodedCommand", enc], capture_output=True, timeout=timeout, creationflags=0x08000000)
    return (r.stdout or b"").decode("utf-8", "replace").strip()


def _icon_maintenance():
    """開程式時：換最外層舊圖示；程式/子工具有更新過(檔案清單變了)才掃一次捷徑、修好再刷新圖示"""
    import os, sys, json, base64
    if not getattr(sys, "frozen", False):
        return "skip-dev"
    app_dir = os.path.dirname(os.path.abspath(sys.executable))
    r1 = _refresh_outer_icon(app_dir, notify=False)
    fp = _icon_fingerprint_file(app_dir)
    try:
        sig_parts = [os.path.basename(fp or "")]
        for f in sorted(os.listdir(app_dir)):
            if f.lower().endswith((".exe", ".ico")):
                st = os.stat(os.path.join(app_dir, f))
                sig_parts.append(f"{f}:{st.st_size}:{int(st.st_mtime)}")
        sig = "|".join(sig_parts)
        sig_f = os.path.join(app_dir, "_icon_check.txt")
        try:
            with open(sig_f, encoding="utf-8") as f:
                old = f.read()
        except Exception:
            old = ""
        if sig == old and r1 != "updated":
            return f"{r1}/沒變"
        cand = _icon_candidate_lnks(app_dir)      # 先用 Python 挑出內容有本資料夾名稱的捷徑(全部丟 PowerShell 讀 200 個要 30 秒)
        links = []
        if cand:
            b = base64.b64encode(json.dumps(cand, ensure_ascii=False).encode("utf-8")).decode()
            raw = _run_ps_hidden(
                f"$c=[Text.Encoding]::UTF8.GetString([Convert]::FromBase64String('{b}'))|ConvertFrom-Json\n"
                "$sh=New-Object -ComObject WScript.Shell;$o=@()\n"
                "foreach($f in @($c)){ try{$l=$sh.CreateShortcut($f);"
                "$o+=[pscustomobject]@{path=$f;target=$l.TargetPath;icon=$l.IconLocation}}catch{} }\n"
                "ConvertTo-Json -InputObject @($o) -Compress")
            links = json.loads(raw) if raw.startswith("[") else []
        plan = _shortcut_fix_plan(app_dir, links, main_ico=fp)
        n = "0"
        if plan:
            b = base64.b64encode(json.dumps(plan, ensure_ascii=False).encode("utf-8")).decode()
            n = _run_ps_hidden(
                f"$p=[Text.Encoding]::UTF8.GetString([Convert]::FromBase64String('{b}'))|ConvertFrom-Json\n"
                "$sh=New-Object -ComObject WScript.Shell;$n=0\n"
                "foreach($x in @($p)){ try{$l=$sh.CreateShortcut($x.path);$l.TargetPath=$x.target;"
                "$l.WorkingDirectory=(Split-Path -LiteralPath $x.target);$l.IconLocation=$x.icon;$l.Save();$n++}catch{} }\n"
                "\"$n\"")
            try:                                  # 逐一通知「這個捷徑改了」(工作列釘選也會重讀)
                import ctypes
                for x in plan:
                    ctypes.windll.shell32.SHChangeNotify(0x00002000, 0x0005, x["path"], None)   # SHCNE_UPDATEITEM, SHCNF_PATHW
            except Exception:
                pass
        all_ok = str(n).strip() == str(len(plan))
        if fp and all_ok:                         # 捷徑都改好了，舊的指紋圖示才刪(改失敗的還指著它，留著)
            for old_fp in _old_fingerprint_icons(app_dir, fp):
                try:
                    os.remove(old_fp)
                except Exception:
                    pass
        _shell_icon_refresh()
        if all_ok:                                # 有沒改成的，下次開程式再試
            try:
                with open(sig_f, "w", encoding="utf-8") as f:
                    f.write(sig)
            except Exception:
                pass
        return f"{r1}/{os.path.basename(fp or '')}/捷徑看了{len(links)}個、改了{n}/{len(plan)}個"
    except Exception as e:
        if r1 == "updated":
            _shell_icon_refresh()
        return f"{r1}/捷徑沒檢查：{e}"


try:
    __import__("threading").Thread(target=lambda: print(f"[圖示] {_icon_maintenance()}"), daemon=True).start()
except Exception:
    pass
try:
    import tk_textmenu
    tk_textmenu.install(root)          # 所有輸入框/文字區(含物件編輯器等子視窗)：右鍵 剪下/複製/貼上/全選
except Exception:
    pass


def _front_dialogs():
    """選檔案／選資料夾／另存新檔視窗一律跳到最前面。
    沒指定 parent 時 Windows 常把它開在 VS Code、瀏覽器等視窗後面，使用者以為按鈕沒反應。
    做法：臨時開一個看不見、永遠在最上層的小視窗當 parent，選完就關掉"""
    def wrap(fn):
        def inner(*a, **kw):
            if kw.get("parent") is not None:
                return fn(*a, **kw)
            holder = tk.Toplevel(root)
            try:
                holder.withdraw()
                holder.attributes("-topmost", True)
                holder.lift()
                holder.focus_force()
            except tk.TclError:
                pass
            try:
                return fn(*a, parent=holder, **kw)
            finally:
                try:
                    holder.destroy()
                except tk.TclError:
                    pass
        inner._front = True
        return inner
    for name in ("askopenfilename", "askopenfilenames", "asksaveasfilename", "askdirectory"):
        f = getattr(filedialog, name)
        if not getattr(f, "_front", False):
            setattr(filedialog, name, wrap(f))


_front_dialogs()


def _install_modal_restore_fix():
    """12-14 同事：彈窗(會鎖住主畫面的 grab)開著時，程式縮小或被蓋到後面 → Alt+Tab、點工作列都叫不回來
    (Tk 在 grab 期間把 Windows 的「還原」指令也擋掉；12-07 地籍圖處理工具同一個問題)。
    改成：所有視窗的 grab_set 都順便綁上——彈窗跟著縮小/藏起來時先放開鎖，再出現時重新鎖住、拿回焦點"""
    orig = tk.Misc.grab_set
    if getattr(orig, "_restore_fix", False):
        return

    def grab_set(self):
        orig(self)
        if getattr(self, "_restore_fix_bound", False):
            return
        try:
            self._restore_fix_bound = True
            top = self.winfo_toplevel()

            def _unmap(e, w=self):
                if e.widget is top:
                    try:
                        if w.grab_status():
                            w.grab_release()
                            w._restore_fix_released = True
                    except Exception:
                        pass

            def _map(e, w=self):
                if e.widget is top and getattr(w, "_restore_fix_released", False):
                    try:
                        w._restore_fix_released = False
                        if w.winfo_exists() and not w.grab_status():
                            orig(w)
                        w.focus_set()
                    except Exception:
                        pass
            top.bind('<Unmap>', _unmap, add='+')
            top.bind('<Map>', _map, add='+')
        except Exception:
            pass
    grab_set._restore_fix = True
    tk.Misc.grab_set = grab_set


_install_modal_restore_fix()
# 簡單置中的 splash 視窗
try:
    _sw = root.winfo_screenwidth()
    _sh = root.winfo_screenheight()
    root.geometry(f"360x120+{(_sw - 360) // 2}+{(_sh - 120) // 2}")
except Exception:
    root.geometry("360x120+800+400")
_splash_frame = tk.Frame(root, bg='#1976D2')
_splash_frame.pack(fill=tk.BOTH, expand=True)
tk.Label(_splash_frame, text="📋 地籍資料查詢系統",
         font=("微軟正黑體", 14, "bold"), bg='#1976D2', fg='white').pack(pady=(20, 5))
tk.Label(_splash_frame, text="載入中，請稍候...",
         font=("微軟正黑體", 11), bg='#1976D2', fg='white').pack()
root.update()  # 強制立即顯示

# 版本資訊
VERSION = "1.2.16"
BUILD_DATE = "2026-12-31"

# ── 權杖改由設定檔提供（2026-09-28）──────────────────────────────────
#   這些是與 Render 環境變數共用的密鑰，寫死在程式裡等於一進版控就外流。
#   改成：先讀 config.json（.gitignore 已排除，不會進版控），讀不到才用內建預設值
#   （舊機器或還沒建設定檔時不會壞）。要換權杖時改 config.json 與 Render 兩邊即可。
def _secret(key, default=""):
    """取程式共用權杖。順序：app_tokens.py（不進版控、但會被打包進 exe）→ config.json → 空。

    ★不可把值寫死在這裡：main.py 會推上 GitHub（私有備份），寫死就永久留在版本歷史。
    ★也不放 config.json：那是使用者個人設定（含帳密與憑證 PIN），不能跟著打包發給同事。
    讀不到就回空字串 → 對應功能停用，不會拿錯誤的權杖去打 API。
    """
    try:
        import app_tokens                      # 直接 import，PyInstaller 才會把它收進 exe
        v = getattr(app_tokens, key, "")
        if v and not str(v).startswith("REPLACED"):
            return v
    except Exception:
        pass
    try:
        import json as _json
        import os as _os
        _p = _os.path.join(_os.path.dirname(_os.path.abspath(__file__)), "config.json")
        with open(_p, encoding="utf-8") as _f:
            return (_json.load(_f).get("secrets", {}) or {}).get(key) or default
    except Exception:
        return default

# 💬 意見回饋：送到 fyy（阿生生）bot → 由 bot 推播到開發者的 LINE
FEEDBACK_URL = "https://fyy-l8a3.onrender.com/feedback"
FEEDBACK_TOKEN = _secret("FEEDBACK_TOKEN")   # 值放 config.json 的 secrets 區,與 Render 環境變數一致  # ⚠️ 需與 Render 環境變數 FEEDBACK_TOKEN 設成完全一樣

# 📖 線上使用說明（fyy 提供）
HELP_URL = "https://fyy-l8a3.onrender.com/help"

# 📇 通訊錄雲端同步（走 fyy bot → MongoDB；個資不進公開 GitHub）
CONTACTS_BASE_URL = "https://fyy-l8a3.onrender.com"
CONTACTS_DL_TOKEN = _secret("CONTACTS_DL_TOKEN")   # 值放 config.json 的 secrets 區,與 Render 環境變數一致  # 需與 Render 環境變數 CONTACTS_DL_TOKEN 一致

def has_contacts_admin():
    """本機 config.json 是否有管理者上傳權杖（有才顯示『上傳通訊錄』鈕）。"""
    try:
        from config_manager import load_config
        return bool((load_config() or {}).get('contacts_admin_token'))
    except Exception:
        return False

def _contacts_headers():
    """🔒 通訊錄只給公司同事：帶阿生地圖發的「短效通行證」(fyy 拿去問阿生地圖是不是富住通同事)。
    ★12-23 資安：原本把完整的阿生地圖登入憑證交給 fyy → fyy 或那條連線外洩就能冒用整個帳號。
    通行證只能問「是不是同事」、1 小時作廢。換不到(阿生地圖連不上)→當連線失敗，不要當成沒登入(否則會誤清掉登入)。
    舊共用權杖只在過渡期(到 2026-11-15)還有效，先一起帶著"""
    h = {'X-Contacts-Token': CONTACTS_DL_TOKEN}
    try:
        import landmap_login
    except Exception:
        return h
    try:
        t = landmap_login.fyy_ticket()
    except landmap_login.TicketNetError as e:
        import requests
        raise requests.exceptions.ConnectionError(str(e))
    except Exception:
        t = ""
    if t:
        h['X-Landmap-Ticket'] = t
    return h


def contacts_login(parent, on_done=None):
    """編輯器按『Google 登入』用(登入阿生地圖，之後就記住)"""
    import landmap_login
    return landmap_login.login(parent, on_done)


def contacts_account():
    """目前登入阿生地圖的帳號 dict(name, email…) 或 None"""
    try:
        import landmap_login
        return landmap_login.account()
    except Exception:
        return None


def update_contacts_from_cloud():
    """從雲端下載最新通訊錄覆蓋本機。回傳 (ok:bool, msg:str)；
    msg 是 LOGIN_REQUIRED(要先登入) / NOT_STAFF(帳號還沒被認定是公司同事) 時，編輯器會給對應的說明與登入鈕"""
    try:
        import requests, os as _os, shutil as _sh
        from base_dir_helper import get_base_dir
        r = None
        for _try in range(2):            # 12-04 伺服器剛睡醒第一次常逾時 → 自動再試一次，不讓使用者看到錯誤
            try:
                r = requests.get(CONTACTS_BASE_URL + "/contacts/download", headers=_contacts_headers(), timeout=90)
                break
            except requests.exceptions.Timeout:
                continue
            except requests.exceptions.ConnectionError:
                return False, "連不上雲端，請確認網路正常後再試"
        if r is None:
            return False, "雲端伺服器沒回應（可能剛睡醒），請過一分鐘再按一次"
        if r.status_code == 401:
            # 本機記著的登入已失效(在網頁登出、帳號被停用…)→清掉，讓按鈕回到「Google 登入」
            try:
                import landmap_login
                if landmap_login.token():
                    landmap_login.logout(local_only=True)
            except Exception:
                pass
            return False, "LOGIN_REQUIRED"
        if r.status_code == 403:
            try:
                if r.json().get('status') == 'NOT_STAFF':
                    return False, "NOT_STAFF"
            except Exception:
                pass
        if r.status_code == 503:
            return False, "暫時無法確認你的身分（阿生地圖連不上），請稍後再試"
        if r.status_code == 404:
            return False, "雲端還沒有通訊錄（請管理者先上傳一次）"
        if r.status_code != 200:
            return False, "下載失敗（伺服器回應 %s）" % r.status_code
        content = r.content
        if not content or len(content) < 100:
            return False, "下載到的檔案是空的"
        dest = _os.path.join(get_base_dir(), '通訊錄.xlsx')
        try:
            if _os.path.exists(dest):
                _sh.copy2(dest, dest + '.bak_before_cloud_update')
        except Exception:
            pass
        try:
            with open(dest, 'wb') as f:
                f.write(content)
        except PermissionError:
            return False, "通訊錄.xlsx 正在被 Excel 開著，請先關掉 Excel 再按一次"
        updated = r.headers.get('X-Contacts-Updated', '')
        try:
            from config_manager import load_config, save_config
            _cfg = load_config() or {}
            _cfg['contacts_synced_version'] = updated or ''
            save_config(_cfg, show_message=False)
        except Exception:
            pass
        return True, "已更新通訊錄" + (("（雲端版本：%s）" % updated) if updated else "")
    except Exception as e:
        return False, "更新失敗：%s" % e

def upload_contacts_to_cloud():
    """管理者把本機通訊錄上傳雲端。需 config.json 的 contacts_admin_token。回傳 (ok, msg)。"""
    try:
        import requests, os as _os
        from base_dir_helper import get_base_dir
        try:
            from config_manager import load_config
            admin_token = (load_config() or {}).get('contacts_admin_token', '')
        except Exception:
            admin_token = ''
        if not admin_token:
            return False, "此電腦沒有管理者權杖，無法上傳（僅管理者可上傳）"
        src = _os.path.join(get_base_dir(), '通訊錄.xlsx')
        if not _os.path.exists(src):
            return False, "找不到本機 通訊錄.xlsx"
        with open(src, 'rb') as f:
            raw = f.read()
        files = {'file': ('通訊錄.xlsx', raw,
                          'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')}
        r = requests.post(CONTACTS_BASE_URL + "/contacts/upload",
                          headers={'X-Contacts-Admin-Token': admin_token},
                          files=files, timeout=60)
        if r.status_code == 403:
            return False, "權杖不正確，上傳被拒"
        if r.status_code != 200:
            return False, "上傳失敗（伺服器回應 %s）" % r.status_code
        return True, "已上傳雲端，其他人按『更新通訊錄』即可同步"
    except Exception as e:
        return False, "上傳失敗：%s" % e

def get_contacts_cloud_meta():
    """回傳雲端通訊錄 (updated_str, exists_bool)；失敗回 (None, False)。"""
    try:
        import requests
        r = requests.get(CONTACTS_BASE_URL + "/contacts/meta", headers=_contacts_headers(), timeout=30)
        if r.status_code != 200:
            return None, False
        d = r.json()
        return d.get('updated', ''), bool(d.get('exists'))
    except Exception:
        return None, False

def contacts_cloud_status():
    """開物件編輯器時在背景用(12-04)：回 (狀態, 雲端版本)。不跳任何視窗。
    狀態：NEW(雲端有新版) / SAME(已是最新) / NONE(雲端沒有檔) /
          LOGIN_REQUIRED(沒登入或登入失效) / NOT_STAFF(帳號不是公司同事) / OFFLINE(連不上)"""
    try:
        import requests
        r = None
        for _try in range(2):            # 伺服器剛睡醒會逾時 → 再試一次
            try:
                r = requests.get(CONTACTS_BASE_URL + "/contacts/meta", headers=_contacts_headers(), timeout=60)
                break
            except requests.exceptions.Timeout:
                continue
        if r is None:
            return "OFFLINE", ""
        if r.status_code == 401:
            try:                          # 本機記著的登入已失效 → 清掉，按鈕回到「Google 登入」
                import landmap_login
                if landmap_login.token():
                    landmap_login.logout(local_only=True)
            except Exception:
                pass
            return "LOGIN_REQUIRED", ""
        if r.status_code == 403:
            try:
                if r.json().get('status') == 'NOT_STAFF':
                    return "NOT_STAFF", ""
            except Exception:
                pass
            return "OFFLINE", ""
        if r.status_code != 200:
            return "OFFLINE", ""
        d = r.json()
        if not d.get('exists'):
            return "NONE", ""
        updated = d.get('updated', '') or ''
        try:
            from config_manager import load_config
            synced = (load_config() or {}).get('contacts_synced_version', '')
        except Exception:
            synced = ''
        return ("NEW" if updated != synced else "SAME"), updated
    except Exception:
        return "OFFLINE", ""


def contacts_has_update():
    """雲端是否有比本機更新的通訊錄。回傳 (has_update:bool, cloud_updated:str)。"""
    updated, exists = get_contacts_cloud_meta()
    if not exists or updated is None:
        return False, ''
    try:
        from config_manager import load_config
        synced = (load_config() or {}).get('contacts_synced_version', '')
    except Exception:
        synced = ''
    return (updated != synced), updated

# 🔥 處理 PyInstaller 打包後的路徑問題
import sys

# 🔥 設定工作目錄為主程式執行檔所在目錄（不是 _internal）
if getattr(sys, 'frozen', False):
    # 打包環境：使用 .exe 所在目錄
    PROGRAM_DIR = os.path.dirname(sys.executable)
else:
    # 開發環境：使用 main.py 所在目錄
    PROGRAM_DIR = os.path.dirname(os.path.abspath(__file__))

# 切換工作目錄到主程式目錄
os.chdir(PROGRAM_DIR)
print(f"[DEBUG] 工作目錄設定為: {PROGRAM_DIR}")
print(f"[DEBUG] 當前工作目錄: {os.getcwd()}")

# 🔥 定義路徑輔助函數（主程式版本）
def get_data_json_path():
    """取得 data.json 的完整路徑"""
    return os.path.join(PROGRAM_DIR, 'data.json')

def get_work_folder(folder_name):
    """取得工作資料夾的完整路徑"""
    return os.path.join(PROGRAM_DIR, folder_name)

def get_resource_path(relative_path):
    """
    獲取資源的絕對路徑，適用於開發環境和 PyInstaller 打包後的環境
    """
    try:
        # PyInstaller 會創建臨時資料夾，並將路徑存儲在 _MEIPASS 中
        base_path = sys._MEIPASS
    except Exception:
        # 如果不是打包環境，使用當前工作目錄
        base_path = os.path.abspath(".")
    return os.path.join(base_path, relative_path)

# 🔥 嘗試修復 tkinter 輸入問題
if sys.platform == 'win32':
    # 設置環境變數，可能修復 IME 問題
    os.environ['PYTHONIOENCODING'] = 'utf-8'
    # 嘗試禁用 IME
    try:
        import locale
        locale.setlocale(locale.LC_ALL, 'en_US.UTF-8')
    except:
        pass

# 🔥 docx 載入很慢（1-2 秒），main.py 不直接用，移到 data_editor.py 內 lazy 載入
# 保留可用性檢查供其他模組查詢
try:
    import importlib.util
    DOCX_AVAILABLE = importlib.util.find_spec("docx") is not None
except Exception:
    DOCX_AVAILABLE = False
if not DOCX_AVAILABLE:
    print("警告：未安裝 python-docx，無法生成 Word 報告")

# 導入配置管理模組
from config_manager import open_config_manager, load_config, save_config

# 導入資料編輯器模組
import data_editor

# 設定 data_editor 模組需要的全域變數和函數
def setup_data_editor_module():
    """設定 data_editor 模組需要的全域變數"""
    data_editor.load_final_data = load_final_data
    data_editor.save_final_data = save_final_data
    data_editor.load_contacts_from_excel = load_contacts_from_excel
    data_editor.update_contacts_from_cloud = update_contacts_from_cloud
    data_editor.contacts_login = contacts_login
    data_editor.contacts_account = contacts_account
    data_editor.upload_contacts_to_cloud = upload_contacts_to_cloud
    data_editor.has_contacts_admin = has_contacts_admin
    data_editor.get_contacts_cloud_meta = get_contacts_cloud_meta
    data_editor.contacts_has_update = contacts_has_update
    data_editor.contacts_cloud_status = contacts_cloud_status
    data_editor.load_urban_planning_data = load_urban_planning_data
    data_editor.get_city_from_district = get_city_from_district
    data_editor.extract_district_from_address = extract_district_from_address
    data_editor.calculate_total_land_area = calculate_total_land_area
    data_editor.convert_transcript_to_final_data = convert_transcript_to_final_data
    data_editor.update_message = update_message
    data_editor.show_large_message = show_large_message
    data_editor.show_large_yesno = show_large_yesno
    data_editor.show_large_yesnocancel = show_large_yesnocancel
    data_editor.show_large_choice = lambda t, m, o: show_large_choice(t, m, o)   # 12-10 物調表做好帶下一步
    data_editor.show_large_pick = lambda t, m, o: show_large_pick(t, m, o)       # 12-14 每顆按鈕都算數(照樣匯出)
    data_editor.root = root
    data_editor.on_tool_busy = lambda s, b: _cf_tool_busy(s, b)   # _cf_tool_busy 定義在後面(這裡先包起來)
    data_editor.choose_json_file = choose_json_file  # 🔥 加入 choose_json_file 函數
    # 傳遞函數而非路徑，讓 data_editor 可以動態取得最新路徑
    data_editor.get_data_final_path = get_data_final_path
    data_editor.get_selected_json_path = get_selected_json_path
    data_editor.get_screenshot_path = get_screenshot_path
    # report_type 會在執行時動態設定，所以初始化為 None
    data_editor.report_type = None


# === JSON 讀取設定（預設 output，可被使用者覆蓋） ===
# 🔥 修正：使用絕對路徑
if getattr(sys, 'frozen', False):
    # 打包環境
    BASE_DIR = os.path.dirname(sys.executable)
else:
    # 開發環境
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

JSON_DIR_DEFAULT = os.path.join(BASE_DIR, "output")
selected_json_path = None
json_dir = JSON_DIR_DEFAULT

# 🔥 從設定檔讀取上次選擇的 JSON 路徑
try:
    config = load_config()
    if config and 'selected_json' in config:
        saved_path = config['selected_json']
        # 🔥 修正：如果路徑不存在，嘗試在 output 目錄中尋找同名檔案
        if saved_path:
            if os.path.exists(saved_path):
                selected_json_path = saved_path
                print(f"[啟動] 已載入上次選擇的JSON檔案：{os.path.basename(saved_path)}")
            else:
                # 嘗試在當前 output 目錄中尋找同名檔案
                filename = os.path.basename(saved_path)
                potential_path = os.path.join(JSON_DIR_DEFAULT, filename)
                if os.path.exists(potential_path):
                    selected_json_path = potential_path
                    print(f"[啟動] 在output目錄找到JSON檔案：{filename}")
                else:
                    print(f"[警告] 上次選擇的JSON檔案不存在：{filename}")
except Exception as e:
    print(f"[警告] 讀取設定檔失敗：{e}")

# === 資料累積相關 ===
def get_data_final_path():
    """
    取得 data_final.json 的完整路徑
    位置：建立的資料夾/4.其他相關/data_final.json
    如果 data.json 不存在，則回傳程式目錄下的路徑
    """
    try:
        # 🔥 使用 get_data_json_path() 確保讀取正確位置的 data.json
        data_json_path = get_data_json_path()
        if os.path.exists(data_json_path):
            with open(data_json_path, 'r', encoding='utf-8') as f:
                data_list = json.load(f)
                if data_list:
                    first_data = data_list[0]
                    area = first_data.get('area', '')
                    section = first_data.get('section', '')
                    lot_number = first_data.get('lot_number', '')
                    folder_name = f"{area}{section}-{lot_number}"

                    # 🔥 使用 get_work_folder() 確保在主程式目錄下建立資料夾
                    other_dir = get_work_folder(os.path.join(folder_name, "4.其他相關"))
                    if not os.path.exists(other_dir):
                        os.makedirs(other_dir)

                    return os.path.join(other_dir, "data_final.json")
    except Exception as e:
        print(f"取得 data_final.json 路徑時發生錯誤：{e}")

    # 🔥 如果無法取得資料夾，回傳程式目錄下的路徑（向後相容）
    return os.path.join(PROGRAM_DIR, "data_final.json")

DATA_FINAL_PATH = get_data_final_path()

def get_selected_json_path():
    """取得當前已選擇的 JSON 檔案路徑"""
    return selected_json_path

def get_data_json_path():
    """
    取得 data.json 的完整路徑
    優先順序：
    1. 建立的資料夾/4.其他相關/data.json（如果資料夾存在）
    2. 程式目錄下的 data.json（向後相容或首次建立）
    """
    # 🔥 使用絕對路徑，確保在任何工作目錄下都能正確找到
    base_data_json = os.path.join(PROGRAM_DIR, 'data.json')

    try:
        # 先檢查程式目錄下是否有 data.json（用於取得資料夾名稱）
        if os.path.exists(base_data_json):
            with open(base_data_json, 'r', encoding='utf-8') as f:
                data_list = json.load(f)
                if data_list:
                    first_data = data_list[0]
                    area = first_data.get('area', '')
                    section = first_data.get('section', '')
                    lot_number = first_data.get('lot_number', '')

                    if area and section and lot_number:
                        folder_name = f"{area}{section}-{lot_number}"
                        # 🔥 使用 PROGRAM_DIR 為基礎的絕對路徑
                        other_dir = os.path.join(PROGRAM_DIR, folder_name, "4.其他相關")
                        target_path = os.path.join(other_dir, "data.json")

                        # 如果目標資料夾存在且有 data.json，使用該檔案
                        if os.path.exists(target_path):
                            return target_path
    except Exception as e:
        print(f"取得 data.json 路徑時發生錯誤：{e}")

    # 預設回傳程式目錄下的路徑（絕對路徑）
    return base_data_json

def save_data_json(data_list):
    """
    儲存 data.json 到正確位置
    會同時儲存到：
    1. 程式目錄下（向後相容）
    2. 建立的資料夾/4.其他相關/（如果資料夾存在）
    """
    # 🔥 使用絕對路徑
    base_data_json = os.path.join(PROGRAM_DIR, 'data.json')

    try:
        # 儲存到程式目錄（使用絕對路徑）
        with open(base_data_json, 'w', encoding='utf-8') as f:
            json.dump(data_list, f, ensure_ascii=False, indent=2)

        # 如果有資料，嘗試同時儲存到建立的資料夾
        if data_list:
            first_data = data_list[0]
            area = first_data.get('area', '')
            section = first_data.get('section', '')
            lot_number = first_data.get('lot_number', '')

            if area and section and lot_number:
                folder_name = f"{area}{section}-{lot_number}"
                # 🔥 使用 PROGRAM_DIR 為基礎的絕對路徑
                other_dir = os.path.join(PROGRAM_DIR, folder_name, "4.其他相關")

                # 確保資料夾存在
                if not os.path.exists(other_dir):
                    os.makedirs(other_dir)

                target_path = os.path.join(other_dir, "data.json")
                with open(target_path, 'w', encoding='utf-8') as f:
                    json.dump(data_list, f, ensure_ascii=False, indent=2)
                print(f"[OK] 已同步儲存到 {target_path}")

        return True
    except Exception as e:
        print(f"儲存 data.json 時發生錯誤：{e}")
        return False

def _sync_data_json():
    """程式資料夾的 data.json(主檔，子程式讀這份) 和 案件資料夾/4.其他相關/data.json(主程式標題、比對讀這份)
    內容不一樣時，用「較新」的那份蓋過另一份(被蓋的先備份成 data.json.bak)。
    曾發生只寫到其中一份 → 兩邊各說各話(子程式查的跟畫面顯示的不是同一份)。
    回傳說明文字(有同步時)，沒事回傳 None"""
    root_p = os.path.join(PROGRAM_DIR, 'data.json')
    case_p = get_data_json_path()
    if os.path.normcase(os.path.abspath(case_p)) == os.path.normcase(os.path.abspath(root_p)):
        return None
    if not (os.path.exists(root_p) and os.path.exists(case_p)):
        return None
    try:
        with open(root_p, 'r', encoding='utf-8') as f:
            a = json.load(f)
        with open(case_p, 'r', encoding='utf-8') as f:
            b = json.load(f)
    except Exception as e:
        print(f"[data.json 同步] 讀取失敗，不動：{e}")
        return None
    if a == b:
        return None
    if os.path.getmtime(case_p) > os.path.getmtime(root_p):
        src, dst, which = case_p, root_p, "案件資料夾 4.其他相關 的那份"
    else:
        src, dst, which = root_p, case_p, "程式資料夾的主檔"
    try:
        import shutil
        shutil.copy2(dst, dst + ".bak")
        shutil.copy2(src, dst)
    except Exception as e:
        print(f"[data.json 同步] 失敗：{e}")
        return None
    msg = f"兩份 data.json 內容不一致，已用較新的「{which}」同步（舊的另存 {os.path.basename(dst)}.bak）"
    print(f"[data.json 同步] {msg}：{src} → {dst}")
    return msg


def _sync_data_json_ui():
    """同步並在訊息區告知(主介面已建好時用)"""
    msg = _sync_data_json()
    if msg:
        try:
            update_message(f"\033[93m⚠ {msg}\033[0m")
        except Exception:
            pass
    return msg


def _proc_has_window(pid):
    """這個程序(含它衍生的子程序：單檔 exe 真正開視窗的是子程序)有沒有可見、有標題的視窗"""
    try:
        import ctypes
        from ctypes import wintypes
        pids = {pid}
        try:
            pids |= {c.pid for c in psutil.Process(pid).children(recursive=True)}
        except Exception:
            pass
        u = ctypes.windll.user32
        found = []

        def cb(h, _l):
            if u.IsWindowVisible(h):
                owner = wintypes.DWORD()
                u.GetWindowThreadProcessId(h, ctypes.byref(owner))
                if owner.value in pids and u.GetWindowTextLengthW(h) > 0:
                    # 黑色主控台視窗不算(地籍圖處理工具一開就有，會讓「正在啟動」提示馬上被關掉)
                    cls = ctypes.create_unicode_buffer(64)
                    u.GetClassNameW(h, cls, 64)
                    if cls.value == "ConsoleWindowClass":
                        return True
                    found.append(h)
                    return False
            return True
        u.EnumWindows(ctypes.WINFUNCTYPE(ctypes.c_bool, wintypes.HWND, wintypes.LPARAM)(cb), 0)
        return bool(found)
    except Exception:
        return False


def _show_launch_popup(name, proc, timeout=90):
    """外部工具(單檔 exe，每次啟動要先解壓，約 10 秒)：跳小視窗「正在啟動…」，
    工具視窗出現 / 程式結束 / 逾時 就自動關掉，免得使用者以為沒反應一直重按"""
    try:
        import time as _t
        win = tk.Toplevel(root)
        win.title("啟動中")
        win.transient(root)
        win.resizable(False, False)
        win.configure(bg="white")
        try:
            win.attributes("-topmost", True)
            win.after(600, lambda: win.winfo_exists() and win.attributes("-topmost", False))   # 12-11：不一直擋別的程式
        except Exception:
            pass
        box = tk.Frame(win, bg="white", padx=28, pady=20, highlightthickness=2, highlightbackground=M.BLUE)
        box.pack(fill=tk.BOTH, expand=True)
        tk.Label(box, text=f"⏳ 正在啟動「{name}」…", font=("Microsoft JhengHei", 16, "bold"),
                 fg="#0F172A", bg="white").pack(anchor="w")
        tk.Label(box, text="工具開啟需要一點時間（約 10 秒），請稍候，不用重按", font=("Microsoft JhengHei", 13),
                 fg="#1E293B", bg="white").pack(anchor="w", pady=(6, 10))
        bar = ttk.Progressbar(box, mode="indeterminate", length=360)
        bar.pack(fill=tk.X)
        bar.start(12)
        win.update_idletasks()
        w, h = win.winfo_reqwidth(), win.winfo_reqheight()
        x = root.winfo_rootx() + (root.winfo_width() - w) // 2
        y = root.winfo_rooty() + (root.winfo_height() - h) // 3
        win.geometry(f"+{max(0, x)}+{max(0, y)}")
        t0 = _t.time()

        def poll():
            try:
                if not win.winfo_exists():
                    return
                done = proc.poll() is not None or _proc_has_window(proc.pid) or _t.time() - t0 > timeout
                if done:
                    win.destroy()
                else:
                    win.after(300, poll)
            except Exception:
                try:
                    win.destroy()
                except Exception:
                    pass
        win.after(500, poll)
    except Exception as e:
        print(f"[啟動提示] 無法顯示：{e}")


# === 通訊錄載入函數 ===
def load_contacts_from_excel(file_path='通訊錄.xlsx'):
    """
    從通訊錄 Excel 檔案中載入聯絡人資料，依店別分組

    回傳:
        dict: {
            'stores': ['總部', '至聖店', ...],  # 店別列表
            'contacts_by_store': {
                '總部': [{'name': '姓名', 'phone': '電話'}, ...],
                '至聖店': [...]
            }
        }
    """
    result = {
        'stores': [],
        'contacts_by_store': {}
    }

    try:
        import pandas as pd
        from base_dir_helper import get_base_dir
        import os

        # 🔥 使用 base_dir 來定位通訊錄檔案
        if not os.path.isabs(file_path):
            base_dir = get_base_dir()
            file_path = os.path.join(base_dir, file_path)

        # 讀取 Excel
        df = pd.read_excel(file_path, sheet_name=0)

        current_store = None  # 當前店別

        # 遍歷所有行
        for idx, row in df.iterrows():
            # 取得各欄位值
            store_col = row.get('店別', '')  # 第1欄：店別
            title_col = row.get('Unnamed: 1', '')  # 第2欄：職稱
            name = row.get('Unnamed: 2', '')  # 第3欄：姓名
            phone = row.get('Unnamed: 3', '')  # 第4欄：電話
            remark = row.get('Unnamed: 4', '')  # 第5欄：備註

            # 檢查是否為店別標題行
            if pd.notna(store_col) and isinstance(store_col, str) and store_col.strip():
                store_name = store_col.strip()
                # 🔥 過濾掉「店別」標題行和「總公司管理部」
                if store_name != '店別' and store_name != '總公司管理部':
                    current_store = store_name
                    if current_store not in result['stores']:
                        result['stores'].append(current_store)
                        result['contacts_by_store'][current_store] = []
                elif store_name == '總公司管理部':
                    # 設為 None，後續聯絡人不會被加入
                    current_store = None

            # 檢查是否為有效聯絡人
            if name and phone and isinstance(name, str) and isinstance(phone, str):
                # 排除標題行和特殊標記
                if ('＜' not in name and '＞' not in name and
                    '姓名' not in name and '店別' not in name and
                    '：' not in name):  # 排除「經理：唐凱華」這類格式

                    # 🔥 檢查備註欄位是否有任何文字（離職、成仁、離退等）
                    has_remark = pd.notna(remark) and isinstance(remark, str) and remark.strip()

                    # 🔥 也檢查職稱欄是否包含備註
                    title_has_remark = False
                    if pd.notna(title_col) and isinstance(title_col, str):
                        if '離職' in title_col or '成仁' in title_col or '離退' in title_col:
                            title_has_remark = True

                    # 🔥 過濾特定職稱（行政、會計、業助）
                    title_str = str(title_col).strip() if pd.notna(title_col) else ''
                    is_filtered_title = title_str in ['行政', '會計', '業助']

                    # 🔥 總部只保留莊明昇
                    is_allowed = True
                    if current_store == '總部':
                        clean_name_temp = name.strip()
                        if clean_name_temp != '莊明昇':
                            is_allowed = False

                    if not has_remark and not title_has_remark and not is_filtered_title and is_allowed:
                        # 清理姓名和電話
                        clean_name = name.strip()
                        clean_phone = str(phone).strip()

                        # 確保電話號碼有效（以0開頭，長度合理）
                        if clean_phone.startswith('0') and len(clean_phone) >= 9:
                            if current_store:
                                result['contacts_by_store'][current_store].append({
                                    'name': clean_name,
                                    'phone': clean_phone
                                })

        # 統計總人數
        total = sum(len(contacts) for contacts in result['contacts_by_store'].values())
        print(f"[OK] 成功載入 {len(result['stores'])} 個店別，共 {total} 位聯絡人")
        return result

    except FileNotFoundError:
        print(f"[警告] 找不到通訊錄檔案：{file_path}")
        return result
    except Exception as e:
        print(f"[錯誤] 讀取通訊錄失敗：{e}")
        import traceback
        traceback.print_exc()
        return result

# === 取得截圖檔案路徑（根據 data.json 第一筆） ===
def get_screenshot_path():
    """
    根據 data.json 第一筆資料，取得截圖檔案應該儲存的路徑

    回傳:
        str: 截圖檔案完整路徑（例如：大寮區義堂段-358-21/4.其他相關/gui_map_screenshot.png）
        如果無法取得資料夾資訊，則回傳 None
    """
    try:
        # 從 data.json 取得第一筆資料，建立資料夾路徑
        if os.path.exists('data.json'):
            with open('data.json', 'r', encoding='utf-8') as f:
                data_list = json.load(f)
            if data_list and len(data_list) > 0:
                first_data = data_list[0]
                area = first_data.get('area', '')
                section = first_data.get('section', '')
                lot_number = first_data.get('lot_number', '')

                if area and section and lot_number:
                    base_folder = f"{area}{section}-{lot_number}"
                    screenshot_path = os.path.join(base_folder, "4.其他相關", "gui_map_screenshot.png")

                    # 確保 4.其他相關 資料夾存在
                    other_folder = os.path.join(base_folder, "4.其他相關")
                    os.makedirs(other_folder, exist_ok=True)

                    return screenshot_path

        return None
    except Exception as e:
        print(f"[錯誤] 取得截圖路徑失敗：{e}")
        return None

# === 全國土地使用分區(luz) 備用讀取：高雄都市計畫彙整檔不存在時改用它 ===
def _load_luz_zone_fallback(target_lots=None):
    """高雄都市計畫彙整檔不存在時，改用全國土地使用分區(luz)備用 json 取得使用分區。
       回傳與 load_urban_planning_data 相同格式的 dict，或 None。
       （luz 的全國 API 只有使用分區，沒有建蔽率/容積率，故那兩項留空。）"""
    import glob
    try:
        luz_files, bf, d0 = [], "", {}
        if os.path.exists('data.json'):
            with open('data.json', 'r', encoding='utf-8') as f:
                dl = json.load(f)
            if dl:
                d0 = dl[0]
                bf = f"{d0.get('area', '')}{d0.get('section', '')}-{d0.get('lot_number', '')}"
                luz_files.extend(glob.glob(os.path.join(bf, "4.其他相關", "全國土地使用分區資料-*.json")))
        if not luz_files and not target_lots:
            luz_files = glob.glob(os.path.join("*", "4.其他相關", "全國土地使用分區資料-*.json"))
        zones = set()
        details = []
        for lf in luz_files:
            try:
                arr = json.load(open(lf, encoding='utf-8'))
            except Exception:
                continue
            for rec in (arr or []):
                qr = rec.get('查詢結果', {}) or {}
                use = qr.get('使用分區') or ''
                if use:
                    zones.add(use)
                    details.append({
                        '使用分區': use, '建蔽率': '', '容積率': '',
                        '地段': rec.get('段名', ''), '地號': rec.get('地號', ''),
                        '計畫區名稱': qr.get('計畫區名稱', ''),
                        '來源': '全國土地使用分區(備用)',
                    })
        # V523 有建蔽率/容積率(高雄、屏東)：補上 luz 沒有的兩項；非都市土地(有使用地類別)不算
        bcr, far, nonurban = [], [], False
        for vf in sorted(glob.glob(os.path.join(bf, "4.其他相關", "V523資料-*.json"))) if bf else []:
            try:
                t = json.load(open(vf, encoding='utf-8')).get('表格資料') or {}
            except Exception:
                continue
            if str(t.get('使用地類別') or '').strip():
                nonurban = True
                continue
            b, f_ = str(t.get('建蔽率') or '').strip(), str(t.get('容積率') or '').strip()
            if b and b not in bcr:
                bcr.append(b)
            if f_ and f_ not in far:
                far.append(f_)
            use = next((str(v).strip() for k, v in t.items() if k.endswith('用分區') and str(v).strip()), '')
            if use and not zones:
                zones.add(use)
            if b or f_:
                details.append({'使用分區': use, '建蔽率': b, '容積率': f_, '地號': os.path.basename(vf), '來源': 'V523'})
        # 屏東縣：查縣府的建蔽容積對照表。表上同一格有多個值(住一/住二等)而 V523 已查到這筆的值時，用 V523
        if '屏東' in str(d0.get('city', '')) and not nonurban:
            import zone_table
            plan = next((x.get('計畫區名稱') for x in details if x.get('計畫區名稱')), '')
            if not plan:
                try:
                    import landmap_api
                    la, lo = str(d0.get('coordinates', '')).split(',')[:2]
                    j = landmap_api._get("/api/luzzone", timeout=10, lat=la.strip(), lng=lo.strip())
                    plan = j.get('plan') or ''
                    if j.get('zone') and not zones:
                        zones.add(j['zone'])
                except Exception as e:
                    print(f"[提示] 查都市計畫名稱失敗：{e}")
            hit = next((h for h in (zone_table.lookup(plan, z) for z in sorted(zones)) if h), None)
            if hit and (not bcr or not far or (len(hit['bcr']) == 1 and len(hit['far']) == 1)):
                bcr, far = hit['bcr'], hit['far']
                details.append({'使用分區': hit['zone'], '建蔽率': '、'.join(bcr), '容積率': '、'.join(far),
                                '計畫區名稱': hit['plan'], '來源': zone_table.SOURCE})
        if not zones and not bcr and not far:
            return None
        print(f"[OK] 高雄都市計畫無彙整檔 → 改用備用資料：使用分區={sorted(zones)} 建蔽率={bcr} 容積率={far}")
        return {
            'zones': sorted(zones),
            'building_coverage_ratios': bcr,
            'floor_area_ratios': far,
            'details': details,
        }
    except Exception as e:
        print(f"[提示] 讀取 luz 備用檔失敗：{e}")
        return None


# === 讀取都市計畫分區 JSON 資料 ===
def load_urban_planning_data(target_lots=None):
    """
    從 data.json 第一筆對應的資料夾下的「4.其他相關」讀取都市計畫分區 JSON 資料

    功能：
    - 根據 data.json 第一筆建立資料夾路徑（例如：大寮區義堂段-358-21）
    - 搜尋該資料夾下「4.其他相關」的所有「分區查詢資料-*.json」和「都市計畫圖街廓資訊-*.json」檔案
    - 🔥 只讀取符合 target_lots 指定地段地號的檔案
    - 讀取每個檔案的「使用分區」、「建蔽率」、「容積率」欄位
    - 去重後整理成清單（例如：使用分區：農業區、工業區；建蔽率：60、70；容積率：180、240）

    參數:
        target_lots: list of dict，例如 [{'地段': '大寮區義堂段', '地號': '358-21'}, ...]
                     如果為 None，則讀取所有檔案

    回傳:
        dict: {
            'zones': ['農業區', '工業區'],  # 去重後的使用分區列表
            'building_coverage_ratios': ['60', '70'],  # 去重後的建蔽率列表
            'floor_area_ratios': ['180', '240'],  # 去重後的容積率列表
            'details': [  # 每個 JSON 的詳細資料
                {
                    'file': '分區查詢資料-大寮區義堂段-358-21.json',
                    '地段': '大寮區義堂段',
                    '地號': '358-21',
                    '使用分區': '農業區',
                    '建蔽率': '60',
                    '容積率': '180',
                    '土地面積': '1234.56',
                    '公告現值': '12345',
                    '公告地價': '6789',
                    '附註': ''
                },
                ...
            ]
        }
        如果找不到檔案則回傳 None
    """
    try:
        import re
        import glob

        # 🔥 搜尋當前目錄下所有包含「4.其他相關\都市計畫資料彙整.json」的資料夾
        json_path = None

        # 方法1：從 data.json 取得第一筆資料，建立資料夾路徑
        if os.path.exists('data.json'):
            with open('data.json', 'r', encoding='utf-8') as f:
                data_list = json.load(f)
            if data_list and len(data_list) > 0:
                first_data = data_list[0]
                area = first_data.get('area', '')
                section = first_data.get('section', '')
                lot_number = first_data.get('lot_number', '')

                if area and section and lot_number:
                    base_folder = f"{area}{section}-{lot_number}"
                    candidate_path = os.path.join(base_folder, "4.其他相關", "都市計畫資料彙整.json")

                    if os.path.exists(candidate_path):
                        json_path = candidate_path
                        print(f"[OK] 找到都市計畫資料彙整檔案（方法1）：{json_path}")

        # 🔧 方法2：只在沒有指定 target_lots 時才搜尋其他資料夾
        # 避免讀取到其他案件的都市計畫資料
        if not json_path and not target_lots:
            print("[提示] 方法1失敗，搜尋當前目錄下所有符合的檔案...")
            pattern = os.path.join("*", "4.其他相關", "都市計畫資料彙整.json")
            matching_files = glob.glob(pattern)

            if matching_files:
                # 使用第一個找到的檔案
                json_path = matching_files[0]
                print(f"[OK] 找到都市計畫資料彙整檔案（方法2）：{json_path}")
                if len(matching_files) > 1:
                    print(f"[提示] 找到多個檔案，使用第一個：{json_path}")

        if not json_path:
            print(f"[提示] 找不到都市計畫資料彙整檔案，改找全國土地使用分區(luz)備用檔…")
            _luz = _load_luz_zone_fallback(target_lots)
            if _luz:
                return _luz
            print(f"[提示] 也找不到 luz 備用檔")
            return None

        # 🔥 讀取統一的 JSON 檔案
        with open(json_path, 'r', encoding='utf-8') as f:
            combined_data = json.load(f)

        # 取得兩類資料
        zone_data_list = combined_data.get('分區查詢資料', [])
        urban_plan_list = combined_data.get('都市計畫圖街廓資訊', [])

        print(f"[OK] 讀取到 {len(zone_data_list)} 筆分區查詢資料")
        print(f"[OK] 讀取到 {len(urban_plan_list)} 筆都市計畫圖街廓資訊")

        # 🔥 建立目標地段地號的集合，用於快速比對
        target_set = None
        if target_lots:
            target_set = set()
            for lot in target_lots:
                section = lot.get('地段', '')
                lot_num = lot.get('地號', '')
                if section and lot_num:
                    target_set.add(f"{section}{lot_num}")
            print(f"[檢查] 目標地段地號：{target_set}")

        # 處理所有資料
        all_details = []
        all_zones = set()  # 使用集合自動去重
        all_building_coverage = set()  # 建蔽率去重集合
        all_floor_area = set()  # 容積率去重集合

        def extract_numeric_value(value_str):
            """從字串中提取數字部分（例如：'60%' -> '60'，'60' -> '60'）"""
            if not value_str:
                return ''
            # 移除百分號、空白等，只保留數字和小數點
            cleaned = re.sub(r'[^\d.]', '', str(value_str))
            return cleaned if cleaned else ''

        def normalize_lot_number(lot_num):
            """
            標準化地號格式，移除前導零
            例如：'0193-0000' -> '193-0000'，'0193' -> '193'，'193' -> '193'
            """
            if not lot_num:
                return ''
            # 處理母號-子號格式
            if '-' in lot_num:
                parts = lot_num.split('-')
                # 移除母號的前導零
                mother = parts[0].lstrip('0') or '0'
                # 移除子號的前導零
                child = parts[1].lstrip('0') or '0'
                # 如果子號為0，只返回母號
                if child == '0':
                    return mother
                return f"{mother}-{child}"
            else:
                # 只有母號，移除前導零
                return lot_num.lstrip('0') or '0'

        # 處理所有資料（分區查詢資料 + 都市計畫圖街廓資訊）
        all_data = zone_data_list + urban_plan_list

        # 🔥 建立標準化的目標地段地號集合
        normalized_target_set = None
        if target_lots:
            normalized_target_set = set()
            for lot in target_lots:
                section = lot.get('地段', '')
                lot_num = lot.get('地號', '')
                if section and lot_num:
                    normalized_lot = normalize_lot_number(lot_num)
                    normalized_target_set.add(f"{section}{normalized_lot}")
            print(f"[檢查] 標準化後的目標地段地號：{normalized_target_set}")

        # 🔥 第一輪：嘗試比對地段地號（使用標準化後的地號）
        matched_data = []
        if normalized_target_set:
            for data_dict in all_data:
                json_section = data_dict.get('地段', '').strip()
                json_lot = data_dict.get('地號', '').strip()

                if not json_section and not json_lot:
                    continue

                # 🔥 標準化地號後比對
                normalized_json_lot = normalize_lot_number(json_lot)
                json_key = f"{json_section}{normalized_json_lot}"

                if json_key in normalized_target_set:
                    matched_data.append(data_dict)
                    print(f"     [✓ 匹配] 地段='{json_section}' 地號='{json_lot}' (標準化: {normalized_json_lot})")

        # 🔥 如果沒有匹配的資料
        if not matched_data:
            if target_set:
                # 🔧 有指定目標地段地號但沒有匹配，表示這筆土地沒有都市計畫資料
                # 不應該載入其他案件的資料
                print(f"[提示] 沒有找到匹配的地段地號，此土地可能非都市計畫土地")
                return None
            else:
                # 沒有提供目標地段地號，載入所有資料
                print(f"[提示] 未提供目標地段地號，載入所有資料")
                matched_data = all_data

        # 🔥 同一筆地號：街廓資訊有跟分區查詢「同名」的，就丟掉其他(點錯的鄰區彈窗被一起讀進來，
        #    例：住5 60/420 混進文教區 40/240)。沒有同名的就全留(交給人工核對)
        _lot_zone = {}
        for d in matched_data:
            if d.get('使用分區') and 'MAPKEY' not in d:
                _lot_zone.setdefault(f"{d.get('地段', '')}{normalize_lot_number(d.get('地號', ''))}", set()).add(d['使用分區'])
        _keep = []
        for d in matched_data:
            k = f"{d.get('地段', '')}{normalize_lot_number(d.get('地號', ''))}"
            full = d.get('使用分區完整名稱', '')
            if 'MAPKEY' in d and full and full not in _lot_zone.get(k, {full}) and any(
                    x.get('使用分區完整名稱') in _lot_zone.get(k, set()) for x in matched_data
                    if 'MAPKEY' in x and f"{x.get('地段', '')}{normalize_lot_number(x.get('地號', ''))}" == k):
                print(f"     [略過] {k} 街廓資訊「{full}」跟分區查詢「{'、'.join(_lot_zone[k])}」不同(點到鄰區)")
                continue
            _keep.append(d)
        matched_data = _keep

        # 處理匹配的資料
        for data_dict in matched_data:
            try:
                # 過濾空資料
                json_section = data_dict.get('地段', '').strip()
                json_lot = data_dict.get('地號', '').strip()

                if not json_section and not json_lot:
                    print(f"     [跳過] 空資料")
                    continue

                print(f"     [✓ 載入] 地段='{json_section}' 地號='{json_lot}'")

                # 🔥 收集使用分區（修正欄位名稱：使用分區整編名稱 → 使用分區完整名稱）
                zone = data_dict.get('使用分區', '') or data_dict.get('使用分區完整名稱', '') or data_dict.get('使用分區別名', '')
                if zone:
                    all_zones.add(zone)
                    print(f"        使用分區={zone}")

                # 收集建蔽率
                building_coverage = data_dict.get('建蔽率', '')
                if building_coverage:
                    cleaned_value = extract_numeric_value(building_coverage)
                    if cleaned_value:
                        all_building_coverage.add(cleaned_value)
                        print(f"        建蔽率={cleaned_value}")

                # 收集容積率
                floor_area = data_dict.get('容積率', '')
                if floor_area:
                    cleaned_value = extract_numeric_value(floor_area)
                    if cleaned_value:
                        all_floor_area.add(cleaned_value)
                        print(f"        容積率={cleaned_value}")

                all_details.append(data_dict)

            except Exception as e:
                print(f"[警告] 處理資料時失敗：{e}")
                continue

        if not all_details:
            print("[提示] 無法讀取任何符合條件的都市計畫資料")
            return None

        # 整理結果
        result = {
            'zones': sorted(list(all_zones)),  # 排序後的去重列表
            'building_coverage_ratios': sorted(list(all_building_coverage), key=lambda x: float(x) if x else 0),  # 按數值排序
            'floor_area_ratios': sorted(list(all_floor_area), key=lambda x: float(x) if x else 0),  # 按數值排序
            'details': all_details
        }

        print(f"[OK] 整理完成（共 {len(all_details)} 筆匹配資料）")
        print(f"     使用分區 ({len(result['zones'])} 種): {', '.join(result['zones'])}")
        print(f"     建蔽率 ({len(result['building_coverage_ratios'])} 種): {', '.join(result['building_coverage_ratios'])}")
        print(f"     容積率 ({len(result['floor_area_ratios'])} 種): {', '.join(result['floor_area_ratios'])}")

        return result

    except Exception as e:
        print(f"[錯誤] 讀取都市計畫分區資料失敗：{e}")
        import traceback
        traceback.print_exc()
        return None

# === 台灣行政區對照表（縣市 → 行政區列表） ===
CITY_DISTRICTS = {
    "台南市": [
        "中西區", "東區", "南區", "北區", "安平區", "安南區",
        "永康區", "歸仁區", "新化區", "左鎮區", "玉井區", "楠西區",
        "南化區", "仁德區", "關廟區", "龍崎區", "官田區", "麻豆區",
        "佳里區", "西港區", "七股區", "將軍區", "學甲區", "北門區",
        "新營區", "後壁區", "白河區", "東山區", "六甲區", "下營區",
        "柳營區", "鹽水區", "善化區", "大內區", "山上區", "新市區", "安定區"
    ],
    "屏東縣": [
        "屏東市", "潮州鎮", "東港鎮", "恆春鎮", "萬丹鄉", "長治鄉",
        "麟洛鄉", "九如鄉", "里港鄉", "鹽埔鄉", "高樹鄉", "萬巒鄉",
        "內埔鄉", "竹田鄉", "新埤鄉", "枋寮鄉", "新園鄉", "崁頂鄉",
        "林邊鄉", "南州鄉", "佳冬鄉", "琉球鄉", "車城鄉", "滿州鄉",
        "枋山鄉", "三地門鄉", "霧台鄉", "瑪家鄉", "泰武鄉", "來義鄉",
        "春日鄉", "獅子鄉", "牡丹鄉"
    ],
    "高雄市": [
        "楠梓區", "左營區", "鼓山區", "三民區", "鹽埕區", "前金區",
        "新興區", "苓雅區", "前鎮區", "旗津區", "小港區", "鳳山區",
        "林園區", "大寮區", "大樹區", "大社區", "仁武區", "鳥松區",
        "岡山區", "橋頭區", "燕巢區", "田寮區", "阿蓮區", "路竹區",
        "湖內區", "茄萣區", "永安區", "彌陀區", "梓官區", "旗山區",
        "美濃區", "六龜區", "甲仙區", "杉林區", "內門區", "茂林區",
        "桃源區", "那瑪夏區"
    ]
}

def get_city_from_district(district_name):
    """
    根據行政區名稱查詢所屬縣市

    參數:
        district_name: 行政區名稱（如「鳥松區」、「屏東市」）

    回傳:
        (縣市名稱, 是否為重複區名) 的 tuple
        如果找不到則回傳 (None, False)
    """
    if not district_name:
        return None, False

    found_cities = []
    for city, districts in CITY_DISTRICTS.items():
        if district_name in districts:
            found_cities.append(city)

    if not found_cities:
        return None, False
    elif len(found_cities) == 1:
        return found_cities[0], False  # 唯一配對
    else:
        # 有重複區名（如：中正區、東區等）
        return found_cities[0], True  # 回傳第一個配對，並標記為重複

def extract_district_from_address(address_string):
    """
    從地址字串中提取行政區

    參數:
        address_string: 包含地址的字串

    回傳:
        行政區名稱（含「區」、「市」、「鎮」、「鄉」）
    """
    if not address_string:
        return None

    # 正規化形似字，避免 Unicode 差異造成 regex 無法匹配
    # 例：謄本中的 巿(U+5DFF) 與 市(U+5E02) 外觀相同但 code point 不同
    normalized = (address_string
                  .replace(chr(0x5dff), chr(0x5e02))   # 巿 → 市
                  .replace(chr(0x81fa), chr(0x53f0))   # 臺 → 台
                  )

    # 正則：尋找「XXX區」、「XXX市」、「XXX鎮」、「XXX鄉」
    pattern = r'([^\s]{1,4}(?:區|市|鎮|鄉))'
    match = re.search(pattern, normalized)

    return match.group(1) if match else None

def calculate_total_land_area(json_data):
    """
    計算總地坪（坪）
    
    參數:
        json_data: 從 JSON 讀取的資料（包含標示部和所有權部）
    
    回傳:
        總地坪（坪，字串格式，保留2位小數）
    """
    try:
        import re
        
        # 取得標示部面積（平方公尺）
        標示部 = json_data.get("標示部", {})
        
        # 標示部可能是 dict 或 list
        if isinstance(標示部, list):
            if not 標示部:
                return ""
            標示部 = 標示部[0] if isinstance(標示部[0], dict) else {}
        elif not isinstance(標示部, dict):
            標示部 = {}
        
        面積_str = 標示部.get("面積", "")
        
        if not 面積_str:
            return ""
        
        # 移除單位，提取數字
        面積_str = str(面積_str).replace("平方公尺", "").replace(",", "").strip()
        
        try:
            標示部面積 = float(面積_str)
        except:
            return ""
        
        # 取得所有權部
        所有權部 = json_data.get("所有權部", [])
        
        if not isinstance(所有權部, list):
            所有權部 = [所有權部] if 所有權部 else []
        
        if not 所有權部:
            # 🔥 如果沒有所有權部，用標示部面積 × 0.3025
            總地坪_坪 = 標示部面積 * 0.3025
            return f"{總地坪_坪:.2f}"
        
        # 計算總面積（平方公尺）
        總面積_平方公尺 = 0
        
        for 所有權人 in 所有權部:
            if not isinstance(所有權人, dict):
                continue
            
            權利範圍 = 所有權人.get("權利範圍", "")
            
            if not 權利範圍:
                continue
            
            # 解析權利範圍
            # 可能的格式：
            # "全部 1分之1"
            # "4分之1"
            # "10000分之1234"
            
            分子 = 1
            分母 = 1
            
            # 先移除"全部"等文字
            權利範圍 = 權利範圍.replace("全部", "").strip()
            
            # 匹配 "X分之Y" 格式
            match = re.search(r'(\d+)\s*分之\s*(\d+)', 權利範圍)
            
            if match:
                分母 = int(match.group(1))
                分子 = int(match.group(2))
            else:
                # 如果沒有匹配到，假設是全部
                分子 = 1
                分母 = 1
            
            # 計算該所有權人的面積
            if 分母 > 0:
                該筆面積 = 標示部面積 * (分子 / 分母)
                總面積_平方公尺 += 該筆面積
                
                print(f"  所有權人：{所有權人.get('所有權人', '未知')}")
                print(f"    權利範圍：{權利範圍} ({分子}/{分母})")
                print(f"    該筆面積：{該筆面積:.2f} 平方公尺")
        
        # 🔥 換算為坪（平方公尺 × 0.3025）
        總地坪_坪 = 總面積_平方公尺 * 0.3025
        
        print(f"\n總面積：{總面積_平方公尺:.2f} 平方公尺")
        print(f"總地坪：{總地坪_坪:.2f} 坪")
        
        return f"{總地坪_坪:.2f}"
        
    except Exception as e:
        print(f"計算總地坪時發生錯誤：{e}")
        import traceback
        traceback.print_exc()
        return ""

def load_final_data():
    """載入最終資料"""
    data_final_path = get_data_final_path()
    if os.path.exists(data_final_path):
        try:
            with open(data_final_path, 'r', encoding='utf-8') as f:
                return json.load(f)
        except:
            return {}
    return {}

def save_final_data(data):
    """儲存最終資料"""
    try:
        data_final_path = get_data_final_path()
        with open(data_final_path, 'w', encoding='utf-8') as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
        update_message(f"[完成] 已更新 {data_final_path}")
    except Exception as e:
        update_message(f"[錯誤] 儲存資料失敗: {e}")

def _area_match(a, b):
    """行政區比對，容許縣市前綴差異。

    謄本地號常含縣市（如「高雄市左營區」），data.json 多半只有行政區
    （如「左營區」）。只要一方是另一方的結尾即視為相同行政區。
    """
    a = (a or '').strip()
    b = (b or '').strip()
    if not a or not b:
        return a == b
    return a == b or a.endswith(b) or b.endswith(a)

def check_data_consistency(transcript_file=None):
    """
    檢查 data.json 和 transcript_data 的資料一致性

    參數：
        transcript_file: 指定要檢查的 transcript JSON 文件路徑（可選）
                        如果不指定，則使用最新的檔案

    返回：
        (is_consistent, warning_message, data_json_info, transcript_info, is_order_issue)
        is_order_issue: True=順序問題, False=完全不同地段, None=無問題或無法判斷
    """
    try:
        data_json_info = None
        transcript_info = None

        # 1. 檢查 data.json
        data_json_path = get_data_json_path()
        if os.path.exists(data_json_path):
            with open(data_json_path, 'r', encoding='utf-8') as f:
                data_list = json.load(f)
            if data_list and len(data_list) > 0:
                first_data = data_list[0]
                data_json_info = {
                    'area': first_data.get('area', ''),
                    'section': first_data.get('section', ''),
                    'lot_number': first_data.get('lot_number', ''),
                    'count': len(data_list)
                }

        # 2. 檢查 transcript_data JSON
        import glob

        # 🔧 如果指定了文件，使用指定的文件；否則使用最新的
        if transcript_file and os.path.exists(transcript_file):
            latest_transcript = transcript_file
        else:
            # 🔥 修正：使用絕對路徑搜尋（支援打包環境）
            output_dir = os.path.join(BASE_DIR, "output")
            transcript_files = glob.glob(os.path.join(output_dir, "trans_*.json")) + glob.glob(os.path.join(output_dir, "transcript_data_*.json"))
            if transcript_files:
                # 取最新的檔案
                latest_transcript = max(transcript_files, key=os.path.getmtime)
            else:
                latest_transcript = None

        if latest_transcript:

            with open(latest_transcript, 'r', encoding='utf-8') as f:
                transcript_data = json.load(f)

            if transcript_data and len(transcript_data) > 0:
                # 找第一筆土地謄本
                first_land = None
                for item in transcript_data:
                    if "土地謄本" in item.get("謄本類型", ""):
                        first_land = item
                        break

                if first_land:
                    basic_info = first_land.get("基本資訊", {})
                    land_number = basic_info.get("地號建號", "")

                    # 解析地號（例如：湖內區大湖段 2589-0008地號 / 屏東市花田段 1196-0000地號）
                    # 🔥 不只「區」，也要支援「鄉」「鎮」「市」結尾的鄉鎮市區
                    import re
                    match = re.search(r'([^\s]+(?:區|鄉|鎮|市))([^\s]+段)\s*(\d+-\d+)', land_number)
                    if match:
                        transcript_info = {
                            'area': match.group(1),
                            'section': match.group(2),
                            'lot_number': match.group(3),
                            'count': len([t for t in transcript_data if "土地謄本" in t.get("謄本類型", "")]),
                            'file': os.path.basename(latest_transcript),
                            'file_path': latest_transcript
                        }

        # 3. 比對結果
        if data_json_info and transcript_info:
            # 正規化地號格式（去除前導零，並處理簡化格式）
            def normalize_lot(lot):
                """
                正規化地號格式
                - "193" → "193-0"
                - "0193-0000" → "193-0"
                - "358-21" → "358-21"
                🔥 遇到非標準格式（如 land.py 合併查詢產生的 "1173,1174,1194"）
                   不再 raise ValueError，改成回傳原字串，讓比對自然不相等而不影響其他筆。
                """
                if not lot:
                    return ''
                try:
                    if '-' in lot:
                        parts = lot.split('-')
                        return f"{int(parts[0])}-{int(parts[1])}"
                    else:
                        return f"{int(lot)}-0"
                except (ValueError, IndexError):
                    return str(lot)

            def area_match(a, b):
                """
                行政區比對，容許縣市前綴差異。
                謄本地號常含縣市（如「高雄市左營區」），data.json 多半只有行政區
                （如「左營區」）。只要一方是另一方的結尾即視為相同行政區。
                """
                a = (a or '').strip()
                b = (b or '').strip()
                if not a or not b:
                    return a == b
                return a == b or a.endswith(b) or b.endswith(a)

            data_lot = normalize_lot(data_json_info['lot_number'])
            transcript_lot = normalize_lot(transcript_info['lot_number'])

            if (area_match(data_json_info['area'], transcript_info['area']) and
                data_json_info['section'] == transcript_info['section'] and
                data_lot == transcript_lot):
                return (True, None, data_json_info, transcript_info, None)
            else:
                # 不一致！先判斷是「順序問題」還是「完全不同地段」
                is_order_issue = False

                # 檢查 transcript_info 的地號是否存在於 data.json 中
                # 🔥 要讀「目前案件」那份(同上面第 1 步的 data_json_path)；原本寫死讀程式資料夾的 'data.json'，
                #    那份可能是更早的案件 → 完全不同地段也被誤判成「順序問題」
                if os.path.exists(data_json_path):
                    with open(data_json_path, 'r', encoding='utf-8') as f:
                        data_list = json.load(f)

                    for item in data_list:
                        item_lot = normalize_lot(item.get('lot_number', ''))
                        if (area_match(item.get('area'), transcript_info['area']) and
                            item.get('section') == transcript_info['section'] and
                            item_lot == transcript_lot):
                            is_order_issue = True
                            break

                if is_order_issue:
                    # 這是順序問題
                    warning = f"""
【資料不一致警告】

發現 data.json 和謄本結構化資料的第一筆地號不同：

📄 data.json（第一筆）：
   {data_json_info['area']}{data_json_info['section']} {data_json_info['lot_number']}
   （共 {data_json_info['count']} 筆）

📄 {transcript_info['file']}（第一筆土地謄本）：
   {transcript_info['area']}{transcript_info['section']} {transcript_info['lot_number']}
   （共 {transcript_info['count']} 筆土地謄本）

⚠️ 可能的影響：
   • 物件編輯器會根據 data.json 第一筆尋找稅額檔案
   • 後續流程依賴順序對齊時可能找不到對應記錄

💡 建議：依 data.json 順序整批重排謄本（避免後續處理混亂）
"""
                else:
                    # 完全不同地段
                    warning = f"""
【資料不一致警告】

發現 data.json 和謄本結構化資料完全不同地段：

📄 data.json（第一筆）：
   {data_json_info['area']}{data_json_info['section']} {data_json_info['lot_number']}
   （共 {data_json_info['count']} 筆）

📄 {transcript_info['file']}（第一筆土地謄本）：
   {transcript_info['area']}{transcript_info['section']} {transcript_info['lot_number']}
   （共 {transcript_info['count']} 筆土地謄本）

⚠️ 這不是順序問題！兩者毫無關聯！

💡 建議：取消修改，重新使用【地籍便民系統】建立 data.json
   這樣才能為新地段建立正確的基礎資料結構
"""

                return (False, warning, data_json_info, transcript_info, is_order_issue)

        # 如果任一檔案不存在，返回提示
        if not data_json_info:
            return (True, "data.json 不存在或為空", None, None, None)
        if not transcript_info:
            # 🔥 即使沒有謄本資料，仍應返回 data_json_info 以便更新標題
            return (True, "找不到謄本結構化資料", data_json_info, None, None)

        return (True, None, data_json_info, transcript_info, None)

    except Exception as e:
        return (True, f"檢查時發生錯誤：{e}", None, None, None)

def fix_data_json_order(transcript_info):
    """
    根據 transcript_info，調整 data.json 的順序
    將符合的地號移到第一位
    """
    try:
        if not os.path.exists('data.json'):
            return False, "data.json 不存在"

        with open('data.json', 'r', encoding='utf-8') as f:
            data_list = json.load(f)

        if not data_list:
            return False, "data.json 為空"

        # 正規化地號格式
        def normalize_lot(lot):
            if '-' in lot:
                parts = lot.split('-')
                return f"{int(parts[0])}-{int(parts[1])}"
            return str(int(lot))

        target_lot = normalize_lot(transcript_info['lot_number'])

        # 找到符合的項目
        target_idx = None
        for i, item in enumerate(data_list):
            item_lot = normalize_lot(item.get('lot_number', ''))
            if (_area_match(item.get('area'), transcript_info['area']) and
                item.get('section') == transcript_info['section'] and
                item_lot == target_lot):
                target_idx = i
                break

        if target_idx is None:
            return False, f"在 data.json 中找不到 {transcript_info['area']}{transcript_info['section']} {transcript_info['lot_number']}"

        if target_idx == 0:
            return True, "data.json 的第一筆已經是正確的地號，無需調整"

        # 移到第一位
        data_list.insert(0, data_list.pop(target_idx))

        # 儲存
        save_data_json(data_list)

        return True, f"已將 {transcript_info['lot_number']} 移到 data.json 的第一位"

    except Exception as e:
        return False, f"調整失敗：{e}"

def fix_transcript_json_order(data_info, transcript_info):
    """
    依 data.json 的完整順序重排謄本結構化 JSON。

    - 對 data.json 每一筆，找出謄本中對應的記錄，依序排在前面
    - 謄本中無對應的記錄（例如建物謄本或多餘的土地謄本）按原相對順序附在後面
    """
    try:
        import glob
        import re as _re

        # 🔧 優先使用目前已載入的謄本 JSON；若無則退回「最新修改時間」的檔案
        latest_transcript = None
        if transcript_info and transcript_info.get('file_path') and os.path.exists(transcript_info['file_path']):
            latest_transcript = transcript_info['file_path']
        else:
            output_dir = os.path.join(BASE_DIR, "output")
            transcript_files = glob.glob(os.path.join(output_dir, "trans_*.json")) + glob.glob(os.path.join(output_dir, "transcript_data_*.json"))
            if not transcript_files:
                return False, "找不到謄本結構化 JSON 檔案"
            latest_transcript = max(transcript_files, key=os.path.getmtime)

        # 讀取謄本
        with open(latest_transcript, 'r', encoding='utf-8') as f:
            transcript_data = json.load(f)

        if not transcript_data:
            return False, "謄本結構化 JSON 為空"

        # 讀取 data.json 完整列表
        data_json_path = get_data_json_path()
        if not os.path.exists(data_json_path):
            return False, "data.json 不存在"
        with open(data_json_path, 'r', encoding='utf-8') as f:
            data_list = json.load(f)
        if not data_list:
            return False, "data.json 為空"

        # 正規化地號格式
        def normalize_lot(lot):
            lot = str(lot or '').strip().replace('地號', '').replace('建號', '')
            try:
                if '-' in lot:
                    parts = lot.split('-')
                    return f"{int(parts[0])}-{int(parts[1])}"
                if len(lot) >= 8:
                    return f"{int(lot[:4])}-{int(lot[4:])}"
                return f"{int(lot)}-0"
            except (ValueError, IndexError):
                return lot

        def area_match(a, b):
            """行政區比對，容許縣市前綴差異（謄本常含縣市，data.json 多半只有行政區）。"""
            a = (a or '').strip()
            b = (b or '').strip()
            if not a or not b:
                return a == b
            return a == b or a.endswith(b) or b.endswith(a)

        # 1. data.json 的 key 序列（依 data.json 順序）
        data_keys = []
        for d in data_list:
            a = (d.get('area', '') or '').strip()
            s = (d.get('section', '') or '').strip()
            l = normalize_lot(d.get('lot_number', ''))
            if a and s and l:
                data_keys.append((a, s, l))

        # 2. 為每筆謄本算出 key（無法解析則為 None）
        # 2-a. 為每筆謄本算出 key
        #   土地謄本: ('land', area, section, norm_lot)
        #   建物謄本: ('building', section, norm_lot)  — 用「建物坐落地號」配對到對應土地
        #     注意：建物坐落地號通常沒有「區/鄉/鎮/市」前綴（如「大港段二小段  1506-0000」）
        #     所以建物的 key 只用 section + lot，配對時忽略 area
        transcript_keys = []
        for t in transcript_data:
            type_ = t.get("謄本類型", "")
            basic = t.get("基本資訊", {}) or {}
            land_number = basic.get("地號建號", "")
            if "土地謄本" in type_:
                m = _re.search(r'([^\s]+(?:區|鄉|鎮|市))([^\s]+段)\s*(\d+-?\d*)', land_number)
                transcript_keys.append(
                    ('land', m.group(1), m.group(2), normalize_lot(m.group(3))) if m else None
                )
            elif "建物謄本" in type_:
                mark = t.get("標示部", {}) or {}
                location = mark.get("建物坐落地號", "") or ""
                # 配對第一個「段+地號」（多筆坐落時只取首筆作為主要對應）
                mb = _re.search(r'([^\s]+段)\s*(\d+-?\d*)', location)
                transcript_keys.append(
                    ('building', mb.group(1), normalize_lot(mb.group(2))) if mb else None
                )
            else:
                transcript_keys.append(None)

        # 3. 排序策略：「土地全部在前（依 data.json 順序），建物全部在後（依原順序）」
        #    這樣後續統計處理較單純，不需要考慮土地建物交錯
        used = [False] * len(transcript_data)
        land_order = []      # 依 data.json 順序的土地
        unmatched_lands = [] # 不在 data.json 的土地（依原順序附在土地區段尾端）
        building_order = []  # 所有建物（依原順序，附在最末段）

        # 先依 data.json 順序放對應的土地
        for dkey in data_keys:
            d_area, d_section, d_norm_lot = dkey
            for i, tk in enumerate(transcript_keys):
                if used[i] or tk is None or tk[0] != 'land':
                    continue
                if area_match(tk[1], d_area) and tk[2] == d_section and tk[3] == d_norm_lot:
                    land_order.append(i)
                    used[i] = True
                    break

        # 依原順序掃一遍：未配對的土地接在後面，建物全部丟到 building_order
        for i, tk in enumerate(transcript_keys):
            if used[i]:
                continue
            if tk is not None and tk[0] == 'land':
                unmatched_lands.append(i)
                used[i] = True
            elif tk is not None and tk[0] == 'building':
                building_order.append(i)
                used[i] = True

        # 完全無法解析類型的記錄（None）放最後保底
        leftovers = [i for i in range(len(transcript_data)) if not used[i]]

        new_order = land_order + unmatched_lands + building_order + leftovers

        matched_lands = len(land_order)
        unmatched_land_count = len(unmatched_lands)
        building_count = len(building_order)
        if matched_lands == 0:
            return False, f"在謄本資料中找不到任何 data.json 對應的地號（共 {len(data_keys)} 筆）"

        # 4. 已是正確順序就不寫檔
        if new_order == list(range(len(transcript_data))):
            _parts = [f"土地 {matched_lands} 筆對齊"]
            if building_count:
                _parts.append(f"建物 {building_count} 筆")
            return True, f"順序已與 data.json 一致，無需調整（{'、'.join(_parts)}）"

        # 5. 套用新順序
        transcript_data = [transcript_data[i] for i in new_order]

        # 儲存（加入檔案佔用處理和重試機制）
        import time
        max_retries = 3
        retry_delay = 0.5  # 秒

        for attempt in range(max_retries):
            try:
                # 先寫入暫存檔，確保資料完整性
                temp_file = latest_transcript + '.tmp'
                with open(temp_file, 'w', encoding='utf-8') as f:
                    json.dump(transcript_data, f, ensure_ascii=False, indent=2)

                # 驗證暫存檔內容是否有效
                with open(temp_file, 'r', encoding='utf-8') as f:
                    verify_data = json.load(f)
                    if len(verify_data) != len(transcript_data):
                        raise ValueError("暫存檔驗證失敗：資料筆數不符")

                # 替換原檔案
                if os.path.exists(latest_transcript):
                    backup_file = latest_transcript + '.bak'
                    # 移除舊備份
                    if os.path.exists(backup_file):
                        os.remove(backup_file)
                    # 原檔案改名為備份
                    os.rename(latest_transcript, backup_file)

                # 暫存檔改名為正式檔案
                os.rename(temp_file, latest_transcript)

                # 刪除備份（成功後）
                if os.path.exists(backup_file):
                    os.remove(backup_file)

                _parts = [f"土地 {matched_lands} 筆依 data.json 排序"]
                if unmatched_land_count:
                    _parts.append(f"另 {unmatched_land_count} 筆土地不在 data.json 中（接於後）")
                if building_count:
                    _parts.append(f"建物 {building_count} 筆統一置於最末")
                return True, f"已重排謄本：{'，'.join(_parts)}（{os.path.basename(latest_transcript)}）"

            except PermissionError as pe:
                if attempt < max_retries - 1:
                    time.sleep(retry_delay)
                    continue
                else:
                    # 清理暫存檔
                    if os.path.exists(temp_file):
                        try:
                            os.remove(temp_file)
                        except:
                            pass
                    return False, f"檔案被佔用，無法寫入：{pe}\n請確認沒有其他程式開啟此檔案，然後重試"

            except Exception as write_error:
                # 清理暫存檔
                if os.path.exists(temp_file):
                    try:
                        os.remove(temp_file)
                    except:
                        pass
                # 嘗試從備份恢復
                if os.path.exists(backup_file) and not os.path.exists(latest_transcript):
                    try:
                        os.rename(backup_file, latest_transcript)
                    except:
                        pass
                raise write_error

        return False, "儲存失敗：超過重試次數"

    except json.JSONDecodeError as je:
        return False, f"JSON 格式錯誤：{je}\n檔案可能已損壞，請檢查：{latest_transcript}"

    except Exception as e:
        import traceback
        return False, f"調整失敗：{e}\n{traceback.format_exc()}"

def update_final_data(new_data):
    """更新最終資料（合併新資料）"""
    final_data = load_final_data()
    final_data.update(new_data)
    save_final_data(final_data)

# 連續模式相關變數
continuous_mode_active = False
continuous_mode_queue = []
continuous_mode_index = 0
continuous_mode_timer = None
current_running_button = None  # 🔥 追蹤當前正在執行的按鈕

def get_process_children(parent_pid, include_parent=True):
    try:
        parent = psutil.Process(parent_pid)
        children = parent.children(recursive=True)
        if include_parent:
            children.insert(0, parent)
        return children
    except psutil.NoSuchProcess:
        return []

def kill_subprocess_and_children(process):
    if not process:
        return
    try:
        parent_pid = process.pid
        children = get_process_children(parent_pid, include_parent=False)
        chrome_count = 0
        for child in children:
            try:
                if 'chrome' in child.name().lower():
                    child.terminate()
                    chrome_count += 1
            except (psutil.NoSuchProcess, psutil.AccessDenied):
                pass
        if chrome_count > 0:
            print(f"已終止 {chrome_count} 個相關的 Chrome 進程", flush=True)
            time.sleep(0.5)
        if process.poll() is None:
            process.terminate()
            try:
                process.wait(timeout=2)
                print("程序已終止", flush=True)
            except subprocess.TimeoutExpired:
                process.kill()
                process.wait()
                print("程序已強制終止", flush=True)
        for child in children:
            try:
                if child.is_running():
                    child.kill()
            except:
                pass
    except Exception as e:
        print(f"終止進程時發生錯誤: {e}", flush=True)

# 🔒 子程式在問密碼／PIN／身分證時：輸入框打字遮成 ●，送出後訊息欄不顯示內容(以前會印「成功發送: 密碼」)
_SENSITIVE_RE = re.compile(r"密碼|\bPIN\b|pin碼|憑證碼", re.I)
# 12-09 使用者：輸入統一編號時看不到打了什麼 → 身分證/統一編號不遮(打錯一碼謄本就調錯人、白付錢)，
# 送出後訊息欄只顯示頭尾(A1*****789)；密碼、PIN、憑證碼照舊整個遮
_ID_RE = re.compile(r"身分證|身份證|統一編號")
_recent_out = []            # 子程式最近印的幾行(判斷現在在問什麼)
_mask_input = False


def _is_prompt(line):
    """這行是在問使用者(請輸入…、以冒號/問號結尾)，不是「填入【用戶密碼】」「統一編號: A12…」這種進度訊息。
    確認清單「6. 統一編號:」(值是空的)也不算——以前會因此一直遮 ●，下一題「請確認以上資料是否正確？」
    是問號結尾沒被當成新問題，遮罩不會解除(電子謄本，2026-11-16)"""
    s = re.sub(r"\033\[[0-9;]*m", "", line).strip()
    if re.match(r"^\d{1,2}\s*[.、)）]\s*\S", s) and "請輸入" not in s:      # 編號清單的一項(1. 縣市: 高雄市)
        return False
    if re.match(r"^(您輸入的|已更新|已輸入|已填|成功填入|填入)", s):          # 進度/回報訊息
        return False
    return ("請輸入" in s or "請重新輸入" in s or "請確認" in s or "請選擇" in s
            or s.endswith((":", "：", "?", "？")))


def _is_secret_prompt(line):
    s = re.sub(r"\033\[[0-9;]*m", "", line).strip()
    if (s.endswith(("?", "？")) and "請輸入" not in s and "請重新輸入" not in s) or re.search(r"[(（]\s*[YyＹ]\s*/\s*[NnＮ]", s):
        return False                                  # 「要記住密碼嗎？」「…密碼？(Y/N):」是問 Y/N，不用遮
    return _is_prompt(line) and bool(_SENSITIVE_RE.search(line))


def _is_id_prompt(line):
    """在問身分證／統一編號(要看得到，送出後訊息欄只顯示頭尾)"""
    s = re.sub(r"\033\[[0-9;]*m", "", line).strip()
    if re.search(r"[(（]\s*[YyＹ]\s*/\s*[NnＮ]", s):
        return False
    return _is_prompt(line) and bool(_ID_RE.search(line)) and not _SENSITIVE_RE.search(line)


def _mask_id(v):
    """A123456789 → A1*****789(太短就全遮)"""
    v = v.strip()
    return v[:2] + "*" * (len(v) - 5) + v[-3:] if len(v) >= 7 else "*" * len(v)


def _apply_input_mask(on):
    global _mask_input
    _mask_input = on
    try:
        if on:
            if input_field.get() in ("請在此輸入...",) or input_field.cget("fg") == "#6B7280":
                input_field.delete(0, tk.END)
                input_field.config(fg="black")
            input_field.config(show="●")
        else:
            input_field.config(show="")
    except Exception:
        pass


def read_output(process):
    global is_running, current_running_button
    while is_running:
        try:
            output = process.stdout.readline()
            if output:
                output_str = output.strip()
                # 🔥 再次檢查 is_running，避免顯示關閉後的輸出
                if not is_running:
                    break

                # 🔥 檢查是否為 GUI 預填指令
                if output_str.startswith("__GUI_PREFILL__:"):
                    prefill_value = output_str.split(":", 1)[1] if ":" in output_str else ""
                    # 在 GUI 輸入框中預填值
                    root.after(0, lambda: prefill_input_field(prefill_value))
                    continue  # 不顯示這個特殊標記

                # 🔥 檢查是否為進度回報
                # 格式：__PROGRESS__:current/total:elapsed_sec:eta_sec
                if output_str.startswith("__PROGRESS__:"):
                    try:
                        payload = output_str[len("__PROGRESS__:"):]
                        parts = payload.split(":")
                        c_str, t_str = parts[0].split("/")
                        c_val = int(c_str)
                        t_val = int(t_str)
                        e_val = int(parts[1]) if len(parts) > 1 else 0
                        eta_val = int(parts[2]) if len(parts) > 2 else 0
                        root.after(0, lambda c=c_val, t=t_val, e=e_val, a=eta_val: handle_progress_message(c, t, e, a))
                    except Exception:
                        pass
                    continue  # 不顯示這個特殊標記

                # 🔥 偵測子程序輸出的長分隔線，自動換成 auto-fit divider，避免不同螢幕寬度下換行
                _stripped = output_str.strip()
                if _stripped:
                    # 整行同一字元，長度 ≥ 10 → 視為分隔線
                    if len(_stripped) >= 10 and len(set(_stripped)) == 1 and _stripped[0] in "=*＊-─━─":
                        update_divider(_stripped[0])
                        continue
                    # 「===   標題文字   ===」型置中標題
                    _m_center = re.match(r'^([=*＊\-─━─]{3,})\s+(.+?)\s+([=*＊\-─━─]{3,})$', _stripped)
                    if _m_center and _m_center.group(1)[0] == _m_center.group(3)[0]:
                        update_centered_divider(_m_center.group(2), _m_center.group(1)[0])
                        continue

                _recent_out.append(output_str)
                del _recent_out[:-3]
                if _is_prompt(output_str):          # 問密碼才遮；改問別的(例：Y/N/A/Q)就不遮
                    _secret = _is_secret_prompt(output_str)
                    if _secret != _mask_input:
                        root.after(0, lambda v=_secret: _apply_input_mask(v))
                update_message(output_str)
                if "已完成執行" in output_str:
                    _steplog_end("ok")
                    update_message("[完成] 該程序正常結束")
                    # 🔥 加上視覺分隔線
                    update_message("")
                    update_divider("＊")
                    update_message("")

                    # 🔥 如果是 land.py 完成，立即更新視窗標題
                    if current_running_button in (start_land_button, land_manual_button):
                        root.after(100, update_title_from_data_json)  # 延遲 100ms 確保 data.json 寫入完成
                        root.after(700, lambda: _recheck_transcript_link(unlink=True))   # 換了新案件 → 舊謄本解除連結
                        # 🔥 若使用者是從謄本結構化選「先用地籍便民查詢」，查完自動回來開啟結構化
                        if _pending_structuring_after_land:
                            root.after(1500, _resume_structuring_after_land)
                    # 🔥 謄本調閱(電子/電傳)結束 → 沒結構化就問要不要接著做(做完才能算土增稅)
                    if current_running_button in (hinet_button, qpt_hinet_button):
                        _kind = "電子" if current_running_button is hinet_button else "電傳"
                        root.after(1200, lambda k=_kind: _after_transcript_download(k))

                    # 🔥 恢復按鈕狀態
                    if continuous_mode_active:
                        # 連續模式：恢復當前按鈕文字並禁用
                        if current_running_button:
                            original_text = current_running_button.cget("text").replace("關閉 ", "")
                            current_running_button.config(text=original_text, state=tk.DISABLED)
                            current_running_button = None
                    else:
                        # 非連續模式：正常啟用所有按鈕
                        enable_all_buttons()
                        for button in all_buttons:
                            if (button != real_estate_price_button and
                                button != transcript_button and
                                button != continuous_mode_button and
                                hasattr(button, 'cget') and
                                button.cget("text").startswith("關閉")):
                                original_text = button.cget("text").replace("關閉 ", "")
                                button.config(text=original_text)

                    is_running = False

                    # 🔥 子程式正常結束後，隱藏進度條
                    root.after(0, hide_task_progress)

                    # 檢查是否在連續模式中
                    if continuous_mode_active:
                        schedule_next_script()
                    break
            else:
                poll_result = process.poll()
                if poll_result is not None:
                    _steplog_end("ok" if poll_result == 0 else "fail")   # 按「關閉」的已先記成取消，這裡就不動
                    # 🔥 只在正常結束時顯示訊息（不是被手動關閉）
                    if is_running:
                        update_message(f"🔧 子程序已結束，返回碼: {poll_result}")
                        # 🔥 加上視覺分隔線
                        update_message("")
                        update_divider("＊")
                        update_message("")
                    is_running = False

                    # 🔥 如果是 land.py 完成，立即更新視窗標題
                    if current_running_button in (start_land_button, land_manual_button):
                        root.after(100, update_title_from_data_json)  # 延遲 100ms 確保 data.json 寫入完成
                        root.after(700, lambda: _recheck_transcript_link(unlink=True))   # 換了新案件 → 舊謄本解除連結
                        # 🔥 若使用者是從謄本結構化選「先用地籍便民查詢」，查完自動回來開啟結構化
                        if _pending_structuring_after_land:
                            root.after(1500, _resume_structuring_after_land)
                    # 🔥 謄本調閱(電子/電傳)結束 → 沒結構化就問要不要接著做(做完才能算土增稅)
                    if current_running_button in (hinet_button, qpt_hinet_button):
                        _kind = "電子" if current_running_button is hinet_button else "電傳"
                        root.after(1200, lambda k=_kind: _after_transcript_download(k))

                    # 🔥 恢復按鈕狀態
                    if continuous_mode_active:
                        # 連續模式：恢復當前按鈕文字並禁用
                        if current_running_button:
                            original_text = current_running_button.cget("text").replace("關閉 ", "")
                            current_running_button.config(text=original_text, state=tk.DISABLED)
                            current_running_button = None
                    else:
                        # 非連續模式：正常啟用所有按鈕
                        enable_all_buttons()
                        for button in all_buttons:
                            if (button != real_estate_price_button and
                                button != transcript_button and
                                button != continuous_mode_button and
                                hasattr(button, 'cget') and
                                button.cget("text").startswith("關閉")):
                                original_text = button.cget("text").replace("關閉 ", "")
                                button.config(text=original_text)

                    # 🔥 電子謄本結構化 / 電傳謄本結構化 結束且成功 → 自動觸發讀取 JSON（兩種模式皆然）
                    # 連續模式下 handle_read_json_function 會自行呼叫 schedule_next_script，
                    # 所以本處需用 auto_trigger_json 旗標避免下一支腳本被跑兩次
                    auto_trigger_json = (current_running_button in (structured_transcript_button, telereport_structured_button)
                                         and poll_result == 0)
                    if auto_trigger_json:
                        # 單項工具(沒有案件也能轉)：照謄本上的地號自己建資料夾，不走「對應 data.json」那套
                        root.after(500, _solo_struct_finished if _solo_struct else handle_read_json_function)
                    elif current_running_button in (structured_transcript_button, telereport_structured_button):
                        _solo_struct_clear()

                    # 🔥 子程式結束（無論正常或異常），隱藏進度條
                    root.after(0, hide_task_progress)

                    # 檢查是否在連續模式中（若已自動觸發讀取 JSON 則交由它接手 schedule_next_script）
                    if continuous_mode_active and not auto_trigger_json:
                        schedule_next_script()
                    break
                else:
                    time.sleep(0.1)
        except Exception as e:
            # 🔥 只在非手動關閉的情況下顯示錯誤
            if is_running:
                update_message(f"[錯誤] 讀取輸出時發生錯誤: {str(e)}")
                _steplog_end("fail")
            is_running = False
            # 🔥 發生錯誤，隱藏進度條
            root.after(0, hide_task_progress)
            # 🔥 錯誤時也要恢復按鈕
            if continuous_mode_active and current_running_button:
                original_text = current_running_button.cget("text").replace("關閉 ", "")
                current_running_button.config(text=original_text, state=tk.DISABLED)
                current_running_button = None
            else:
                enable_all_buttons()
            break

def get_available_work_area():
    """取得可用的工作區域（考慮 DPI 縮放）"""
    class RECT(ctypes.Structure):
        _fields_ = [
            ("left", wintypes.LONG),
            ("top", wintypes.LONG),
            ("right", wintypes.LONG),
            ("bottom", wintypes.LONG)
        ]

    # 使用 DPI 感知的方法取得工作區
    try:
        # 嘗試使用 GetMonitorInfo（支援 DPI 感知）
        from ctypes import POINTER, WINFUNCTYPE
        MONITORINFO_CLASS = type('MONITORINFO', (ctypes.Structure,), {
            '_fields_': [
                ("cbSize", wintypes.DWORD),
                ("rcMonitor", RECT),
                ("rcWork", RECT),
                ("dwFlags", wintypes.DWORD)
            ]
        })

        hMonitor = ctypes.windll.user32.MonitorFromWindow(0, 1)  # MONITOR_DEFAULTTOPRIMARY
        monitor_info = MONITORINFO_CLASS()
        monitor_info.cbSize = ctypes.sizeof(MONITORINFO_CLASS)

        if ctypes.windll.user32.GetMonitorInfoW(hMonitor, ctypes.byref(monitor_info)):
            return monitor_info.rcWork
    except Exception:
        pass

    # Fallback: 使用舊方法
    SPI_GETWORKAREA = 0x0030
    rect = RECT()
    ctypes.windll.user32.SystemParametersInfoW(SPI_GETWORKAREA, 0, ctypes.byref(rect), 0)
    return rect

ANSI_COLOR_MAP = {
    '30': 'black', '31': 'red', '32': 'green', '33': 'yellow',
    '34': 'blue', '35': 'magenta', '36': 'cyan', '37': 'white',
    '90': 'gray', '91': 'red', '92': '#00FF00', '93': 'yellow',  # 92 亮綠改 #00FF00（原 green 太暗）
    # 🔥 94（bright blue）改用 'skyblue'，原本 'blue' 在黑底上太深難讀
    '94': 'skyblue', '95': 'magenta', '96': 'cyan', '97': 'white',
    '40': 'black', '41': 'red', '42': 'green', '43': 'yellow',
    '44': 'blue', '45': 'magenta', '46': 'cyan', '47': 'white',
}

# 🔥 root 已在最頂端建立（splash 用），這裡不再重新建立
# 移除 splash 內容，準備建主介面
# 🔥 主介面組裝期間先把主視窗藏起來，另開一個同樣的「載入中」小窗；
#    全部排版好才一次顯示(否則啟動途中會看到畫到一半、殘影疊在一起的畫面)
_splash_win = None
try:
    _splash_win = tk.Toplevel(root)
    _splash_win.overrideredirect(True)
    _splash_win.attributes("-topmost", True)
    _splash_win.geometry(root.geometry())
    _sp = tk.Frame(_splash_win, bg='#1976D2')
    _sp.pack(fill=tk.BOTH, expand=True)
    tk.Label(_sp, text="📋 地籍資料查詢系統", font=("微軟正黑體", 14, "bold"), bg='#1976D2', fg='white').pack(pady=(20, 5))
    tk.Label(_sp, text="載入中，請稍候...", font=("微軟正黑體", 11), bg='#1976D2', fg='white').pack()
    root.withdraw()
    _splash_win.update()
except Exception:
    _splash_win = None
try:
    _splash_frame.destroy()
except Exception:
    pass

# 🔥 取得 DPI 縮放比例
try:
    # 取得主螢幕的 DPI
    hdc = ctypes.windll.user32.GetDC(0)
    dpi = ctypes.windll.gdi32.GetDeviceCaps(hdc, 88)  # LOGPIXELSX
    ctypes.windll.user32.ReleaseDC(0, hdc)
    dpi_scale = dpi / 96.0  # 96 DPI = 100%
except Exception as e:
    dpi_scale = 1.0

# Tkinter 回報的是邏輯像素（受 DPI 影響）
screen_width_logical = root.winfo_screenwidth()
screen_height_logical = root.winfo_screenheight()

# 啟動時嘗試載入設定
try:
    cfg = load_config()
    json_dir = cfg.get("json_dir", JSON_DIR_DEFAULT)
    selected_json_path = cfg.get("selected_json")
except Exception:
    json_dir = JSON_DIR_DEFAULT
    selected_json_path = None

work_area = get_available_work_area()

# 🧪 介面測試用(平常不會設)：LAND_UI_SIM=寬x高@倍率，例如 2560x1400@1.5，模擬別台電腦的解析度/縮放；
#    模擬時不寫 window_config.json，避免影響子程式的 Chrome 位置
_UI_SIM = os.environ.get("LAND_UI_SIM", "").strip()
if _UI_SIM:
    try:
        _wh, _sc = _UI_SIM.split("@")
        _sw, _shh = (int(x) for x in _wh.lower().split("x"))
        dpi_scale = float(_sc)
        root.tk.call("tk", "scaling", dpi_scale * 96 / 72)

        class _SimRect:
            left, top, right, bottom = 0, 0, _sw, _shh
        work_area = _SimRect()
        print(f"[介面測試] 模擬 {_sw}x{_shh} @ {dpi_scale:.2f}")
    except Exception as _e:
        print(f"[介面測試] LAND_UI_SIM 格式錯誤：{_e}")
        _UI_SIM = ""

# 🔥 智能視窗大小計算：統一使用物理像素（work_area 已經是物理像素）
available_width = work_area.right - work_area.left
available_height = work_area.bottom - work_area.top
screen_width = available_width  # 使用物理像素的螢幕寬度
screen_height = available_height  # 使用物理像素的螢幕高度

# 🔥 視窗配置：主程式固定佔 1/3，Chrome 佔 2/3（使用物理像素）
# 維持 1/3 比例，不因 DPI 而擴大（避免與網頁重疊）
window_width = screen_width // 3

# 高度使用工作區完整高度（扣除邊距，稍微留空避免切齊工作列）
window_height = available_height - 40

# 計算位置：靠右側（物理像素）
window_x = work_area.right - window_width
window_y = work_area.top
if _UI_SIM:
    window_x, window_y = 0, 0     # 介面測試：放左上角方便截圖

# 🔥 重要：SetProcessDpiAwareness(2) 使 tkinter 使用物理像素，不需要轉換！
# 直接使用物理像素
window_width_for_tk = window_width
window_height_for_tk = window_height
window_x_for_tk = window_x
window_y_for_tk = window_y

# 🔥 計算建議的 Chrome 視窗大小（供其他程式參考）
# 確保 Chrome + main 視窗不重疊，並留 20px 間距（使用物理像素）
chrome_max_width = available_width - window_width - 20

# 🔥 儲存視窗配置到設定檔（全部使用物理像素，供其他程式讀取）
try:
    if _UI_SIM:
        raise RuntimeError("介面測試模式不寫 window_config.json")
    config_data = {
        'dpi_scale': dpi_scale,
        'screen_width': screen_width,  # 物理像素
        'screen_height': screen_height,  # 物理像素
        'work_area': {  # 物理像素
            'left': work_area.left,
            'top': work_area.top,
            'right': work_area.right,
            'bottom': work_area.bottom
        },
        'main_window': {  # 物理像素
            'width': window_width,
            'height': window_height,
            'x': window_x,
            'y': window_y
        }
    }
    import json
    config_path = os.path.join(PROGRAM_DIR, 'window_config.json')
    with open(config_path, 'w', encoding='utf-8') as f:
        json.dump(config_data, f, indent=2)
except Exception as e:
    pass


# 🔥 使用物理像素設定 tkinter 視窗（因為已啟用 SetProcessDpiAwareness(2)）
root.geometry(f"{window_width_for_tk}x{window_height_for_tk}+{window_x_for_tk}+{window_y_for_tk}")

# 🔒 主視窗設計就是「右邊 1/3」(Chrome 開在左邊 2/3)：
#   1. 固定大小 → 放大鈕變灰、拉邊框/拖到螢幕頂端都不會變大
#   2. 被拖走 → 放開滑鼠就自動彈回原位，跳一個幾秒後自己消失的提示(不用按確定)
_HOME_XY = (window_x_for_tk, window_y_for_tk)
_home_bar = {"job": None, "tip": None}
if not _UI_SIM:
    root.resizable(False, False)


def _home_off():
    try:
        if root.state() != "normal":
            return False
        _, x, y = root.geometry().split("+")
        return abs(int(x) - _HOME_XY[0]) > 30 or abs(int(y) - _HOME_XY[1]) > 30
    except Exception:
        return False


def _home_tip():
    old = _home_bar["tip"]
    if old is not None:
        try:
            old.destroy()
        except Exception:
            pass
    t = _home_bar["tip"] = tk.Toplevel(root)
    t.overrideredirect(True)
    t.attributes("-topmost", True)
    f = tk.Frame(t, bg="#FEF3C7", highlightthickness=2, highlightbackground="#B45309", padx=16, pady=12)
    f.pack()
    tk.Label(f, text="主程式固定在螢幕右邊，已自動放回", bg="#FEF3C7", fg="#78350F",
             font=("Microsoft JhengHei", 13, "bold")).pack(anchor="w")
    tk.Label(f, text="左邊要留給查詢時開的網頁。\n要看後面的東西，請按右上角「－」先縮小。",
             bg="#FEF3C7", fg="#1F2937", font=("Microsoft JhengHei", 12), justify="left").pack(anchor="w", pady=(4, 0))
    t.update_idletasks()
    x = root.winfo_rootx() + (root.winfo_width() - t.winfo_width()) // 2
    t.geometry(f"+{max(0, x)}+{root.winfo_rooty() + 60}")
    close = lambda e=None: (t.destroy() if t.winfo_exists() else None)
    t.bind("<Button-1>", close)
    for w in f.winfo_children():
        w.bind("<Button-1>", close)
    t.after(5000, close)


def _home_check():
    _home_bar["job"] = None
    if not _home_off():
        return
    try:                                  # 滑鼠還按著(還在拖) → 等放開再彈回
        if ctypes.windll.user32.GetAsyncKeyState(0x01) & 0x8000:
            _home_bar["job"] = root.after(150, _home_check)
            return
    except Exception:
        pass
    try:
        root.geometry(f"+{_HOME_XY[0]}+{_HOME_XY[1]}")
    except Exception:
        return
    _home_tip()


def _home_on_move(e):
    if e.widget is not root or _UI_SIM:
        return
    if _home_bar["job"]:
        root.after_cancel(_home_bar["job"])
    _home_bar["job"] = root.after(300, _home_check)


root.bind("<Configure>", _home_on_move, add="+")


def _home_watch():
    """保險：每秒看一次位置(上面的 Configure 綁定曾被別的視窗關掉時一起清掉 → 拖走不會彈回)"""
    try:
        if not _UI_SIM and not _home_bar["job"] and _home_off():
            _home_check()
    except Exception:
        pass
    # 主程式不能「永遠在最上層」(會壓住左邊的行銷簡報、Chrome…)：實測開機過程某一步會讓它被設成最上層，
    # Tk 自己的 -topmost 卻是 0 → 發現就用 Windows API 取消
    try:
        h = ctypes.windll.user32.GetParent(root.winfo_id()) or root.winfo_id()
        if ctypes.windll.user32.GetWindowLongW(h, -20) & 0x8 and not int(root.attributes("-topmost")):
            ctypes.windll.user32.SetWindowPos(h, -2, 0, 0, 0, 0, 0x0001 | 0x0002 | 0x0010)   # HWND_NOTOPMOST，不移動/不改大小/不搶焦點
    except Exception:
        pass
    root.after(1000, _home_watch)


root.after(3000, _home_watch)

# 🔥 根據 DPI 和視窗寬度決定標題格式（避免高 DPI 下標題被截斷）
BASE_TITLE = "地籍資料查詢系統"  # 修改基礎名稱
if dpi_scale >= 1.75:
    # 175%: 極簡格式（Windows 控制按鈕佔用很多空間）
    TITLE_FORMAT = f"地籍系統 v{{version}}"  # 縮短系統名稱
    TITLE_WITH_LOCATION = f"地籍系統 - {{location}}"  # 只顯示地號，不顯示版本
elif dpi_scale >= 1.5:
    # 150%: 簡短格式
    TITLE_FORMAT = f"{BASE_TITLE} v{{version}}"
    TITLE_WITH_LOCATION = f"{BASE_TITLE} - {{location}}"  # 省略版本號
else:
    # 100-125%: 完整格式
    TITLE_FORMAT = f"{BASE_TITLE} v{{version}}"
    TITLE_WITH_LOCATION = f"{BASE_TITLE} v{{version}} - {{location}}"

root.title(TITLE_FORMAT.format(version=VERSION))

# 🔥 動態計算 UI 配置（自動適應任何解析度和 DPI）
def calculate_ui_config(window_width, dpi_scale):
    """根據視窗寬度和 DPI 動態計算最佳 UI 配置

    🔥 關鍵洞察：
    - window_width 是物理像素（因為 SetProcessDpiAwareness(2)）
    - tkinter font size 會被 DPI 放大！font_size=16 在 175% DPI 下實際是 16×1.75=28px
    - 實測：tkinter 按鈕寬度 ≈ width × font_size × 0.87（係數約 0.85-0.9）
    """

    # 🔥 實測係數：按鈕實際像素寬度 ≈ width × font_size × 0.87 × dpi_scale
    CHAR_COEF = 0.87  # 實測得到的係數

    SIDE_PADDING = 10  # 視窗左右邊距（縮小以容納更多）
    MIN_COLUMN_GAP = 2  # 最小欄間距（共 2 個間距）

    # 可用於三欄的總寬度（物理像素）
    available_width = window_width - SIDE_PADDING * 2 - MIN_COLUMN_GAP * 2
    column_width = available_width / 3

    # 🔥 按鈕需要顯示的最長文字是「謄本與土增稅」= 6 個中文字
    # width=12 可以容納 6 個中文字
    TARGET_WIDTH = 12  # 按鈕 width 參數

    # 🔥 公式推導（考慮 DPI 放大）：
    # 按鈕像素寬度 = TARGET_WIDTH × font_size × CHAR_COEF × dpi_scale
    # 要讓按鈕放進欄寬：TARGET_WIDTH × font_size × CHAR_COEF × dpi_scale ≤ column_width
    # 所以：font_size ≤ column_width / (TARGET_WIDTH × CHAR_COEF × dpi_scale)
    max_font = column_width / (TARGET_WIDTH * CHAR_COEF * dpi_scale)
    button_font_size = int(max_font)
    button_font_size = max(9, min(18, button_font_size))   # 新按鈕字太長會自動縮，上限放寬給高解析度大螢幕

    # 按鈕字元寬度
    button_width = TARGET_WIDTH

    # 🔥 計算實際三欄佔用寬度（物理像素），確保不超出
    pixel_per_button = button_width * button_font_size * CHAR_COEF * dpi_scale
    actual_three_buttons_width = pixel_per_button * 3

    # 🔥 如果三欄超出可用寬度，縮減按鈕寬度
    while actual_three_buttons_width > available_width and button_width > 8:
        button_width -= 1
        pixel_per_button = button_width * button_font_size * CHAR_COEF * dpi_scale
        actual_three_buttons_width = pixel_per_button * 3

    # 計算剩餘空間給欄距
    remaining_space = available_width - actual_three_buttons_width
    column_padx = int(remaining_space / 4)  # 分給兩個間隙
    column_padx = max(0, min(10, column_padx))

    # 🔥 子頁面計算：子頁面也是三欄佈局，按鈕文字更長（如「全國地政電子謄本」= 8 個中文字 = 16 字元單位）
    SUB_TARGET_WIDTH = 16  # 子頁面按鈕需要 16 字元單位
    SUB_MIN_WIDTH = 14     # 🔥 按鈕寬度下限（可縮到 14 以保持較大字體）

    # 🔥 子頁面：優先保持字體 >= 9，寧可縮減按鈕寬度
    sub_page_font_size = 16  # 從最大開始(新按鈕會自動縮字，不怕切字)
    sub_button_width = SUB_TARGET_WIDTH

    # 嘗試找到合適的字體和按鈕寬度組合
    while sub_page_font_size >= 9:
        sub_pixel_per_button = sub_button_width * sub_page_font_size * CHAR_COEF * dpi_scale
        actual_sub_three_buttons_width = sub_pixel_per_button * 3

        if actual_sub_three_buttons_width <= available_width:
            break  # 找到合適的組合

        # 先縮減按鈕寬度（但不低於下限）
        if sub_button_width > SUB_MIN_WIDTH:
            sub_button_width -= 1
        else:
            # 按鈕寬度已達下限，縮減字體並重設按鈕寬度
            sub_page_font_size -= 1
            sub_button_width = SUB_TARGET_WIDTH

    # 輸入框字體
    input_font_size = int(button_font_size * 1.25)
    input_font_size = max(14, min(20, input_font_size))

    # 訊息字體
    message_font_size = max(9, min(15, button_font_size - 1))

    return {
        'button_font_size': button_font_size,
        'sub_page_font_size': sub_page_font_size,
        'input_font_size': input_font_size,
        'message_font_size': message_font_size,
        'button_width': button_width,
        'sub_button_width': sub_button_width,
        'column_padx': column_padx
    }

# 計算 UI 配置
ui_config = calculate_ui_config(window_width_for_tk, dpi_scale)
button_font_size = ui_config['button_font_size']
sub_page_font_size = ui_config['sub_page_font_size']
input_font_size = ui_config['input_font_size']
message_font_size = ui_config['message_font_size']

# 調試輸出
print(f"[UI配置] 視窗={window_width_for_tk}px, DPI={dpi_scale:.2f}")
print(f"[UI配置] 按鈕字體={button_font_size}, 子頁字體={sub_page_font_size}, 輸入字體={input_font_size}")

custom_font = font.Font(family="Microsoft JhengHei", size=button_font_size)  # 主頁面按鈕字體
sub_page_font = font.Font(family="Microsoft JhengHei", size=sub_page_font_size)  # 子頁面按鈕字體
input_font = font.Font(family="Microsoft JhengHei", size=input_font_size)  # 輸入框字體

# === 現代化外觀(macOS 風)：色票、圓角按鈕、卡片 —— 尺寸全部依 DPI 倍率與字型行高推算 ===
import modern_ui as M
M.set_scale(dpi_scale)


def _close_quick_panel():
    """按主介面任一功能鈕時，自動關掉萬用查詢面板與箭頭(面板沒開就什麼都不做)"""
    qc = sys.modules.get("quick_case")
    if qc is not None:
        qc.close_panel()


M.ON_PRESS = _close_quick_panel
root.configure(bg=M.BG)

# === 目前案件卡(取代原本灰色狀態列)：案件名稱＋謄本結構化狀態＋說明/回饋/更新小圓鈕 ===
status_frame = tk.Frame(root, bg=M.BG)
status_frame.pack(side=tk.TOP, fill=tk.X, padx=M.px(10), pady=(M.px(8), 0))
_CASE_BG = "#3478D4"        # 中藍底白字：跟淺灰介面、彩色按鈕明顯不同，一眼看出「目前案件」
_case_card = M.Card(status_frame, fill=_CASE_BG, edge="#2A64B5", accent="#FF8A00")
_case_card.pack(fill=tk.X)
_cc = _case_card.inner
_cc_icons = tk.Frame(_cc, bg=_CASE_BG)
_cc_icons.pack(side=tk.RIGHT, anchor="n")
_icon_size = max(M.px(28), int(font.Font(family="Microsoft JhengHei", size=max(9, message_font_size - 1)).metrics("linespace") * 1.45))
# 📖 使用說明 / 💬 意見回饋 / 🔄 檢查更新(有新版時右上角紅點)；仍支援原本 .config(bg=...) 的寫法
help_button = M.IconButton(_cc_icons, "📖", lambda: _open_help_page(), "#248A3D", size=_icon_size)
feedback_button = M.IconButton(_cc_icons, "💬", lambda: open_feedback_dialog(), "#C27C00", size=_icon_size)
update_button = M.IconButton(_cc_icons, "🔄", lambda: check_for_update(silent=False), M.BLUE, size=_icon_size)
for _ib in (help_button, feedback_button, update_button):
    _ib.pack(side=tk.LEFT, padx=(M.px(4), 0))
_cc_text = tk.Frame(_cc, bg=_CASE_BG)
_cc_text.pack(side=tk.LEFT, fill=tk.X, expand=True)
case_caption_label = tk.Label(_cc_text, text="目前案件", font=("Microsoft JhengHei", max(9, message_font_size - 3)),
                              fg="#E6F0FF", bg=_CASE_BG, anchor="w")
case_caption_label.pack(anchor="w")
_cc_name_row = tk.Frame(_cc_text, bg=_CASE_BG)
_cc_name_row.pack(anchor="w", fill=tk.X)
case_name_label = tk.Label(_cc_name_row, text="尚未建立案件", font=("Microsoft JhengHei", message_font_size + 2, "bold"),
                           fg="#FFFFFF", bg=_CASE_BG, anchor="w")
case_name_label.pack(side=tk.LEFT)
# 名稱右邊 📂 小圓鈕＝開其他案件(從資料夾挑)；點名稱本身＝打開這個案件的資料夾
open_other_button = M.IconButton(_cc_name_row, "📂", lambda: load_data_json_from_folder(), "#B45309", size=_icon_size, badge="他")
open_other_button.pack(side=tk.RIGHT, padx=(M.px(8), 0))     # 靠右


# 點案件名稱(地段地號)＝打開這個案件的工作資料夾；滑鼠移過去出現底線＋提示
def _case_name_open(_e=None):
    try:
        if _cf_blank_active():
            update_message("🆕 新案件還沒建立資料夾：查好地號或門牌就會建立")
            return
        folder, name = _current_case_folder()
        if folder and os.path.isdir(folder):
            os.startfile(folder)
            update_message(f"📂 已開啟案件資料夾：{name}")
        else:
            update_message("還沒有案件資料夾：查好地號或門牌就會建立")
    except Exception as e:
        update_message(f"開啟資料夾失敗：{e}")


_CASE_NAME_FONT = ("Microsoft JhengHei", message_font_size + 2, "bold")


def _case_name_hover(on):
    case_name_label.configure(font=_CASE_NAME_FONT + (("underline",) if on else ()))


case_name_label.configure(cursor="hand2")
case_name_label.bind("<Button-1>", _case_name_open)
case_name_label.bind("<Enter>", lambda e: _case_name_hover(True), add="+")
case_name_label.bind("<Leave>", lambda e: _case_name_hover(False), add="+")
try:
    from case_flow import Tip as _CaseTip
    _CaseTip(case_name_label, "點一下打開這個案件的工作資料夾\n（謄本、照片、附件、行情都在裡面）")
    _CaseTip(open_other_button, "📂 開其他案件\n（從案件資料夾挑一個載入）")
except Exception:
    pass
# 謄本結構化狀態(原本的 json_status_label，綠/橘小標籤)
json_status_label = M.StatusChip(_cc, font=("Microsoft JhengHei", max(9, message_font_size - 3), "bold"))
json_status_label.pack(side=tk.BOTTOM, fill=tk.X, pady=(M.px(4), 0), before=_cc_icons)    # 排在小圓鈕下面，佔滿整張卡的寬
_cc.bind("<Configure>", lambda e: json_status_label.configure(wraplength=max(120, e.width - M.px(20))), add="+")
# 案件名稱跟著視窗標題走：各處更新標題(含地號)時，案件卡一起更新
_root_title_orig = root.title


def _root_title(*args):
    if args:
        t = str(args[0])
        try:
            if " - " in t:
                loc = t.split(" - ", 1)[1].replace("(資料夾)", "").strip()
                if loc and "載入中" not in loc:
                    case_name_label.config(text="尚未建立案件" if "尚未" in loc else loc,
                                           fg="#FFE0B2" if "尚未" in loc else "#FFFFFF")
        except Exception:
            pass
    return _root_title_orig(*args)


root.title = _root_title
# 滑鼠進去/出去：切換顏色 + 顯示文字提示
update_button._tooltip = None

def _update_btn_enter(_e):
    try:
        has_new = getattr(update_button, '_has_new_version', False)
        # 顏色加深
        update_button.config(bg='#D32F2F' if has_new else '#1976D2')
        # 顯示提示（多加目前版本資訊，給標題列被切掉的低解析度螢幕看）
        tip = tk.Toplevel(update_button)
        tip.wm_overrideredirect(True)
        tip.attributes('-topmost', True)
        if has_new:
            # 有新版：顯示 目前版本 + 偵測到的新版
            remote_ver = getattr(update_button, '_remote_version', None)
            if remote_ver:
                msg = f"目前 v{VERSION} → 有新版 v{remote_ver}\n(點擊查看)"
            else:
                msg = f"目前 v{VERSION} → 有新版可下載\n(點擊查看)"
        else:
            msg = f"目前版本：v{VERSION}\n(點擊重新檢查更新)"
        bg_color = '#D32F2F' if has_new else '#333333'
        tk.Label(
            tip, text=msg,
            background=bg_color, foreground='white',
            relief=tk.SOLID, borderwidth=1,
            font=("Microsoft JhengHei", 9),
            padx=8, pady=3,
            justify=tk.LEFT,
        ).pack()
        # 位置：按鈕正下方稍偏左
        tip.update_idletasks()
        tip_w = tip.winfo_width()
        x = update_button.winfo_rootx() + update_button.winfo_width() - tip_w
        y = update_button.winfo_rooty() + update_button.winfo_height() + 4
        tip.wm_geometry(f"+{x}+{y}")
        update_button._tooltip = tip
    except Exception:
        pass

def _update_btn_leave(_e):
    try:
        # 已偵測到新版時保持紅色，否則回藍色
        if getattr(update_button, '_has_new_version', False):
            update_button.config(bg='#F44336')
        else:
            update_button.config(bg='#2196F3')
        # 關掉提示
        tip = getattr(update_button, '_tooltip', None)
        if tip is not None:
            tip.destroy()
            update_button._tooltip = None
    except Exception:
        pass

update_button.bind('<Enter>', _update_btn_enter)
update_button.bind('<Leave>', _update_btn_leave)

# 💬 回饋鈕：滑鼠移上去顯示提示詞
feedback_button._tooltip = None

def _feedback_btn_enter(_e):
    try:
        feedback_button.config(bg='#F57C00')
        tip = tk.Toplevel(feedback_button)
        tip.wm_overrideredirect(True)
        tip.attributes('-topmost', True)
        tk.Label(
            tip, text="意見回饋\n（把建議或問題直接傳給開發者）",
            background='#333333', foreground='white',
            relief=tk.SOLID, borderwidth=1,
            font=("Microsoft JhengHei", 9),
            padx=8, pady=3, justify=tk.LEFT,
        ).pack()
        tip.update_idletasks()
        tip_w = tip.winfo_width()
        x = feedback_button.winfo_rootx() + feedback_button.winfo_width() - tip_w
        y = feedback_button.winfo_rooty() + feedback_button.winfo_height() + 4
        tip.wm_geometry(f"+{x}+{y}")
        feedback_button._tooltip = tip
    except Exception:
        pass

def _feedback_btn_leave(_e):
    try:
        feedback_button.config(bg='#FF9800')
        tip = getattr(feedback_button, '_tooltip', None)
        if tip is not None:
            tip.destroy()
            feedback_button._tooltip = None
    except Exception:
        pass

feedback_button.bind('<Enter>', _feedback_btn_enter)
feedback_button.bind('<Leave>', _feedback_btn_leave)

# 📖 說明鈕：開啟線上手冊 + 滑鼠移上去顯示提示
def _open_help_page():
    try:
        import webbrowser
        webbrowser.open(HELP_URL)
        update_message("📖 已在瀏覽器開啟使用說明")
    except Exception as e:
        update_message(f"開啟使用說明失敗：{e}")

help_button._tooltip = None

def _help_btn_enter(_e):
    try:
        help_button.config(bg='#388E3C')
        tip = tk.Toplevel(help_button)
        tip.wm_overrideredirect(True)
        tip.attributes('-topmost', True)
        tk.Label(
            tip, text="使用說明（線上手冊）\n（點擊用瀏覽器開啟）",
            background='#333333', foreground='white',
            relief=tk.SOLID, borderwidth=1,
            font=("Microsoft JhengHei", 9),
            padx=8, pady=3, justify=tk.LEFT,
        ).pack()
        tip.update_idletasks()
        tip_w = tip.winfo_width()
        x = help_button.winfo_rootx() + help_button.winfo_width() - tip_w
        y = help_button.winfo_rooty() + help_button.winfo_height() + 4
        tip.wm_geometry(f"+{x}+{y}")
        help_button._tooltip = tip
    except Exception:
        pass

def _help_btn_leave(_e):
    try:
        help_button.config(bg='#4CAF50')
        tip = getattr(help_button, '_tooltip', None)
        if tip is not None:
            tip.destroy()
            help_button._tooltip = None
    except Exception:
        pass

help_button.bind('<Enter>', _help_btn_enter)
help_button.bind('<Leave>', _help_btn_leave)

frame_top = tk.Frame(root, bg=M.BG)
frame_top.pack(side=tk.TOP, fill=tk.X, padx=M.px(5), pady=(M.px(6), 0))

# 🔥 先定義 frame_bottom（先 pack 在底部）
frame_bottom = tk.Frame(root, height=60, bg=M.BG)
# before=frame_top：排版時輸入欄先分到位置(11-27 同事筆電螢幕矮，上面步驟卡太高把輸入欄擠不見)
frame_bottom.pack(side=tk.BOTTOM, fill=tk.X, pady=(M.px(4), M.px(8)), before=frame_top)
frame_bottom.pack_propagate(False)

# 🔥 再定義 frame_middle（填滿中間剩餘空間）
# 使用物理像素計算（因為 tkinter 在 DPI 感知模式下使用物理像素）
calculated_message_height = window_height_for_tk - 200
message_height = max(250, min(600, calculated_message_height))

frame_middle = tk.Frame(root, height=message_height, bg=M.BG)
frame_middle.pack(side=tk.TOP, fill=tk.BOTH, expand=True, pady=(M.px(8), M.px(2)))  # 🔥 改回 BOTH + expand
# 深色訊息面板(macOS 風標題列)，原本的訊息框放在裡面
message_panel = M.ConsolePanel(frame_middle, "訊息")
message_panel.pack(fill=tk.BOTH, expand=True, padx=M.px(10))
# 不要 pack_propagate(False)，讓它可以自動調整

message_box = scrolledtext.ScrolledText(
    message_panel.body, wrap=tk.CHAR, state=tk.DISABLED,  # 🔥 逐字換行：中文夾雜空白時不會在空白處亂折
    font=("Microsoft JhengHei", message_font_size),  # 🔥 使用動態字體大小
    bg=M.CONSOLE_BG, fg='white', insertbackground='white', relief=tk.FLAT, bd=0, highlightthickness=0,
    padx=M.px(4),
    selectbackground='#2D6FB3', selectforeground='white',
    inactiveselectbackground='#2D6FB3'  # 🔥 沒焦點時選取也看得到藍底反白，方便複製
)
message_box.pack(fill=tk.BOTH, expand=True)
message_box.config(spacing3=1)

# 🔥 長任務進度條（預設隱藏，子程式送出 __PROGRESS__ 訊號才會出現）
# 放在主介面按鈕列與訊息區之間，給跑長的批次任務（例如 finance_tax 222 筆）使用
task_progress_frame = tk.Frame(root, bg='#E3F2FD')
task_progress_label = tk.Label(
    task_progress_frame,
    text="",
    font=("Microsoft JhengHei", 11),
    bg='#E3F2FD',
    fg='#0D47A1',
    anchor='w'
)
task_progress_label.pack(side=tk.TOP, fill=tk.X, padx=8, pady=(4, 2))
task_progress_bar = ttk.Progressbar(
    task_progress_frame,
    orient='horizontal',
    mode='determinate',
    length=100,
    maximum=100
)
task_progress_bar.pack(side=tk.TOP, fill=tk.X, padx=8, pady=(0, 6))
# 初始不 pack task_progress_frame 本身，等收到進度訊號時才顯示

input_field = tk.Entry(frame_bottom, font=input_font, fg="#6B7280")
input_field.insert(0, "請在此輸入...")
def on_entry_click(event):
    if input_field.get() == "請在此輸入...":
        input_field.delete(0, "end")
        input_field.config(fg="black")
def on_focus_out(event):
    if input_field.get() == "":
        input_field.insert(0, "請在此輸入...")
        input_field.config(fg="#6B7280")
input_field.bind("<FocusIn>", on_entry_click)
input_field.bind("<FocusOut>", on_focus_out)
input_pill = M.PillEntry(frame_bottom, on_menu=lambda: open_quick_panel())   # 右側「☰ 選單」
input_pill.pack(side=tk.TOP, fill=tk.X, padx=M.px(10))
input_pill.attach(input_field)
frame_bottom.configure(height=int(float(input_pill.cv.cget("height"))) + M.px(6))   # 高度跟著輸入框字型

# 🔥 使用動態計算的按鈕寬度和間距
BUTTON_WIDTH = ui_config['button_width']
SUB_PAGE_BUTTON_WIDTH = ui_config['sub_button_width']
COLUMN_PADX = ui_config['column_padx']

# 調試輸出
print(f"[UI配置] 按鈕寬度={BUTTON_WIDTH}, 子頁按鈕={SUB_PAGE_BUTTON_WIDTH}, 欄距={COLUMN_PADX}")

# 主頁面三欄
left_button_frame = tk.Frame(frame_top)
middle_button_frame = tk.Frame(frame_top)
right_button_frame = tk.Frame(frame_top)
left_button_frame.pack(side=tk.LEFT, padx=M.px(5), expand=True, fill=tk.X, anchor="n")
middle_button_frame.pack(side=tk.LEFT, padx=M.px(5), expand=True, fill=tk.X, anchor="n")
right_button_frame.pack(side=tk.LEFT, padx=M.px(5), expand=True, fill=tk.X, anchor="n")

# 實價登錄頁面
real_estate_price_page = tk.Frame(frame_top)
real_estate_left_frame = tk.Frame(real_estate_price_page)
real_estate_middle_frame = tk.Frame(real_estate_price_page)
real_estate_right_frame = tk.Frame(real_estate_price_page)
real_estate_left_frame.pack(side=tk.LEFT, padx=M.px(5), expand=True, fill=tk.X, anchor="n")
real_estate_middle_frame.pack(side=tk.LEFT, padx=M.px(5), expand=True, fill=tk.X, anchor="n")
real_estate_right_frame.pack(side=tk.LEFT, padx=M.px(5), expand=True, fill=tk.X, anchor="n")

# 謄本專區頁面
transcript_page = tk.Frame(frame_top)
# 兩欄式：左欄＝調閱來源＋對應結構化工具；右欄＝土增稅／地籍圖／返回
transcript_left_frame = tk.Frame(transcript_page)
transcript_right_frame = tk.Frame(transcript_page)
transcript_left_frame.pack(side=tk.LEFT, padx=M.px(5), expand=True, fill=tk.X, anchor="n")
transcript_right_frame.pack(side=tk.LEFT, padx=M.px(5), expand=True, fill=tk.X, anchor="n")

# 🔥 功能分頁（案件管理相關功能）
utility_page = tk.Frame(frame_top)
utility_left_frame = tk.Frame(utility_page)
utility_middle_frame = tk.Frame(utility_page)
utility_right_frame = tk.Frame(utility_page)
utility_left_frame.pack(side=tk.LEFT, padx=M.px(5), expand=True, fill=tk.X, anchor="n")
utility_middle_frame.pack(side=tk.LEFT, padx=M.px(5), expand=True, fill=tk.X, anchor="n")
utility_right_frame.pack(side=tk.LEFT, padx=M.px(5), expand=True, fill=tk.X, anchor="n")

# 🔥 土地使用分區分頁
land_use_page = tk.Frame(frame_top)
land_use_left_frame = tk.Frame(land_use_page)
land_use_middle_frame = tk.Frame(land_use_page)
land_use_right_frame = tk.Frame(land_use_page)
land_use_left_frame.pack(side=tk.LEFT, padx=M.px(5), expand=True, fill=tk.X, anchor="n")
land_use_middle_frame.pack(side=tk.LEFT, padx=M.px(5), expand=True, fill=tk.X, anchor="n")
land_use_right_frame.pack(side=tk.LEFT, padx=M.px(5), expand=True, fill=tk.X, anchor="n")

# 🔥 使用執照查詢分頁（取代原本「使用執照查詢」單一按鈕，現在進入次頁面選縣市）
building_license_page = tk.Frame(frame_top)
building_license_left_frame = tk.Frame(building_license_page)
building_license_middle_frame = tk.Frame(building_license_page)
building_license_right_frame = tk.Frame(building_license_page)
building_license_left_frame.pack(side=tk.LEFT, padx=M.px(5), expand=True, fill=tk.X, anchor="n")
building_license_middle_frame.pack(side=tk.LEFT, padx=M.px(5), expand=True, fill=tk.X, anchor="n")
building_license_right_frame.pack(side=tk.LEFT, padx=M.px(5), expand=True, fill=tk.X, anchor="n")

# 🔥 地籍便民系統分頁：手動建立(原本流程) / 自動截圖(讀 data.json，官方舊版、最新版)
land_page = tk.Frame(frame_top)
land_left_frame = tk.Frame(land_page)
land_middle_frame = tk.Frame(land_page)
land_right_frame = tk.Frame(land_page)
land_left_frame.pack(side=tk.LEFT, padx=M.px(5), expand=True, fill=tk.X, anchor="n")
land_middle_frame.pack(side=tk.LEFT, padx=M.px(5), expand=True, fill=tk.X, anchor="n")
land_right_frame.pack(side=tk.LEFT, padx=M.px(5), expand=True, fill=tk.X, anchor="n")

# 🔥 為所有子頁面設定固定高度，與主頁面對齊
for page in [transcript_page, real_estate_price_page, utility_page, land_use_page, building_license_page, land_page]:
    page.config(height=200)  # 固定所有頁面高度
M.paint_bg(frame_top)

# 🔥 修改按鈕樣式 - 統一所有按鈕使用相同寬度（包含有顏色的按鈕）
button_style = {
    'font': custom_font, 'width': BUTTON_WIDTH, 'height': 1, 'relief': tk.RAISED,
    'borderwidth': 2, 'bg': '#E0E0E0', 'fg': 'black'
}

# 🔥 子頁面按鈕樣式（使用較寬的寬度和較小的字體）
sub_page_button_style = {
    'font': sub_page_font, 'width': SUB_PAGE_BUTTON_WIDTH, 'height': 1, 'relief': tk.RAISED,
    'borderwidth': 2, 'bg': '#E0E0E0', 'fg': 'black'
}

# 🔥 地籍便民系統的特殊樣式（橙色背景）
# 統一使用 custom_font（不加粗），確保所有按鈕視覺寬度一致
priority_button_style = {
    'font': custom_font,  # 🔥 改用統一字體，不再加粗
    'width': BUTTON_WIDTH, 'height': 1, 'relief': tk.RAISED,
    'borderwidth': 3, 'bg': '#FF8C00', 'fg': 'white',  # 橙色背景，白色文字
    'activebackground': '#FF7F00', 'activeforeground': 'white'  # 滑鼠懸停效果
}

# 連續模式按鈕樣式（淺藍色）
continuous_button_style = {
    'font': custom_font,  # 🔥 改用統一字體，不再加粗
    'width': BUTTON_WIDTH, 'height': 1, 'relief': tk.RAISED,
    'borderwidth': 3, 'bg': '#87CEEB', 'fg': 'black',
    'activebackground': '#77BEDD', 'activeforeground': 'black'
}

is_running = False
process = None

# 連續模式相關函數
def select_continuous_mode_scripts():
    """選擇連續模式要執行的腳本"""
    global continuous_mode_queue
    
    # 定義所有可執行的腳本（按主頁面按鈕順序：左排→中排→右排，各排由上至下，遇分頁依序展開）
    all_scripts = [
        # ===== 左排 =====
        # 1. 地籍便民系統
        ("地籍便民系統 (依地段地號建立目錄)", "land.py"),
        ("【地籍便民】地籍便民-舊版（自動截圖）", "land_auto.py:old"),
        ("【地籍便民】地籍便民-新版（自動截圖）", "land_auto.py:new"),
        # 2. 謄本與土增稅（分頁內容）
        ("【謄本與土增稅】全國地政電子謄本", "hinet.py"),
        ("【謄本與土增稅】電傳資訊系統(光特)", "qpt_hinet.py"),
        ("【謄本與土增稅】電子謄本結構化", "GUI_transcript_pdf 1141021-01.py"),
        ("【謄本與土增稅】電傳謄本結構化", "GUI_telereport.py"),
        ("【功能】讀取結構化JSON", "read_json"),
        ("【謄本與土增稅】財政部土增稅", "finance_tax.py"),
        ("【謄本與土增稅】高雄市土增稅估算", "kaohsiung_tax.py"),
        # 3. 使用執照查詢（高雄市單獨 / 屏東縣 + 台南市共用 NBUPIC）
        ("【使用執照查詢】高雄市", "nlma.py"),
        ("【使用執照查詢】屏東縣", "nlma_nbupic.py:屏東縣"),
        ("【使用執照查詢】台南市", "nlma_nbupic.py:臺南市"),
        # 4. 重要設施查詢
        ("重要設施查詢", "fulllife_facility.py"),   # 11-27 台灣地圖網壞了 → 改富住通(圖霸)
        # ===== 中排 =====
        # 1. 土地使用分區（分頁內容）
        ("【土地使用分區】國土測繪圖資", "nlscmaps.py"),
        ("【土地使用分區】高雄都市計畫", "urbangis.py"),
        ("【土地使用分區】全國土地使用分區", "luz.py"),
        # 2. V523 系統
        ("V523 系統 (僅高雄市)", "V523.py"),
        # 3. 國土分區查詢
        ("國土分區查詢系統", "tcdmap.py"),
        # 4. 地質雲查詢
        ("地質雲查詢", "geologycloud.py"),
        # ===== 右排 =====
        # 1. 實價登錄（分頁內容）
        ("【實價登錄】內政部", "interior_price.py"),
        ("【實價登錄】104實價網", "price104.py"),
        # 2. 編輯物件資料
        ("【最終步驟】編輯物件資料", "edit_data")
    ]
    
    # 創建選擇對話框CC
    selection_window = tk.Toplevel(root)
    selection_window.title("連續模式 - 選擇執行腳本")

    # 🔥 根據 DPI 動態調整視窗大小和字體
    # 高 DPI 需要更寬的視窗來容納按鈕
    if dpi_scale >= 1.75:
        dialog_width = 600  # 175%：固定 600px
    elif dpi_scale >= 1.5:
        dialog_width = 550  # 150%：固定 550px
    else:
        dialog_width = 500  # 100%/125%：固定 500px
    dialog_height = window_height_for_tk  # 與主程式同高
    selection_window.geometry(f"{dialog_width}x{dialog_height}")
    selection_window.transient(root)
    selection_window.grab_set()

    # 置中顯示
    # 計算位置，讓對話框與主頁面併排
    dialog_x = root.winfo_x() - dialog_width - 20  # 主頁面左邊
    dialog_y = root.winfo_y()
    selection_window.geometry(f"+{dialog_x}+{dialog_y}")

    # 🔥 標題字體根據 DPI 調整
    title_font_size = max(12, int(14 / dpi_scale * 1.2))
    tk.Label(selection_window, text="請選擇要執行的程式：",
         font=("Microsoft JhengHei", title_font_size, "bold")).pack(pady=(10, 4))

    # 🔥 操作提醒（黃底，提示部分子程式需手動互動）
    warn_font_size = max(9, int(11 / dpi_scale * 1.2))
    warn_text = (
        "⚠ 請隨時注意程式運行狀況\n"
        "部分子程式需手動操作（輸入驗證碼、調整選項、按 Enter 等）"
    )
    tk.Label(selection_window, text=warn_text,
             font=("Microsoft JhengHei", warn_font_size),
             bg='#FFF3CD', fg='#856404',
             justify=tk.LEFT, padx=10, pady=6,
             relief=tk.SOLID, borderwidth=1).pack(fill=tk.X, padx=15, pady=(0, 8))

    # 建立勾選框架
    check_frame = tk.Frame(selection_window)
    check_frame.pack(fill=tk.BOTH, expand=True, padx=20, pady=10)
    
    # 新增滾動條
    canvas = tk.Canvas(check_frame)
    scrollbar = tk.Scrollbar(check_frame, orient="vertical", command=canvas.yview)
    scrollable_frame = tk.Frame(canvas)
    
    scrollable_frame.bind(
        "<Configure>",
        lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
    )
    
    canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
    canvas.configure(yscrollcommand=scrollbar.set)
    
    # 存儲勾選框變數
    check_vars = []

    # 🔥 使用執照查詢三縣市為互斥群組（每次只能選一個），可從 config 讀預設
    LICENSE_QUERY_SCRIPTS = {"nlma.py", "nlma_nbupic.py:屏東縣", "nlma_nbupic.py:臺南市"}
    try:
        _cfg_for_default = load_config() or {}
        license_default = _cfg_for_default.get("license_query_default", "nlma.py")
    except Exception:
        license_default = "nlma.py"
    license_vars = []  # 收集互斥群組的 var，建好後綁 trace
    license_header_inserted = False

    # 建立勾選框
    # 🔥 勾選框字體根據 DPI 調整
    checkbox_font_size = max(10, int(14 / dpi_scale * 1.2))
    for i, (name, script) in enumerate(all_scripts):
        is_license = script in LICENSE_QUERY_SCRIPTS

        # 🔥 第一個 license 項目前插入群組標題（非勾選元件）
        if is_license and not license_header_inserted:
            tk.Label(scrollable_frame, text="── 使用執照查詢（擇一） ──",
                     font=("Microsoft JhengHei", checkbox_font_size, "bold"),
                     fg='#555').pack(anchor='w', pady=(6, 2))
            license_header_inserted = True

        var = tk.BooleanVar()
        # 預設選取
        if is_license and script == license_default:
            var.set(True)
        check_vars.append((var, name, script))

        # 顯示文字：license 項目縮排 + 去掉【使用執照查詢】前綴
        if is_license:
            display_name = "    " + name.replace("【使用執照查詢】", "")
            license_vars.append(var)
        else:
            display_name = name

        cb = tk.Checkbutton(scrollable_frame, text=display_name, variable=var,
                   font=("Microsoft JhengHei", checkbox_font_size))
        cb.pack(anchor='w', pady=2)

    # 🔥 互斥邏輯：當 license 群組中某項變 True，其他自動變 False
    def _make_mutex(this_var, group):
        def _cb(*_):
            if this_var.get():
                for other in group:
                    if other is not this_var and other.get():
                        other.set(False)
        return _cb
    for v in license_vars:
        v.trace_add('write', _make_mutex(v, license_vars))
    
    canvas.pack(side="left", fill="both", expand=True)
    scrollbar.pack(side="right", fill="y")

    # 綁定滑鼠滾輪事件（修正：綁定到 canvas 和 scrollable_frame 及其子元件）
    def _on_mousewheel(event):
        canvas.yview_scroll(int(-1*(event.delta/120)), "units")

    # 綁定到 canvas 和 scrollable_frame
    canvas.bind("<MouseWheel>", _on_mousewheel)
    scrollable_frame.bind("<MouseWheel>", _on_mousewheel)

    # 綁定到所有勾選框（當滑鼠在勾選框上時也能滾動）
    def bind_mousewheel_to_children(widget):
        widget.bind("<MouseWheel>", _on_mousewheel)
        for child in widget.winfo_children():
            bind_mousewheel_to_children(child)

    bind_mousewheel_to_children(scrollable_frame)
    
    # 按鈕框架
    button_frame = tk.Frame(selection_window)
    button_frame.pack(pady=10)
    
    selected_scripts = []
    
    def on_confirm():
        nonlocal selected_scripts
        selected_scripts = [(name, script) for var, name, script in check_vars if var.get()]
        if not selected_scripts:
            messagebox.showwarning("警告", "請至少選擇一個腳本！")
            return
        # 🔥 儲存使用者選的「使用執照查詢」城市為下次預設
        chosen_license = next((s for v, n, s in check_vars
                               if s in LICENSE_QUERY_SCRIPTS and v.get()), None)
        if chosen_license:
            try:
                _cfg = load_config() or {}
                _cfg["license_query_default"] = chosen_license
                save_config(_cfg, show_message=False)
            except Exception:
                pass
        selection_window.destroy()
    
    def on_cancel():
        nonlocal selected_scripts
        selected_scripts = []
        selection_window.destroy()
    
    def select_all():
        # 🔥 license 群組是互斥的，跳過讓使用者原本選的城市保留
        for var, _, script in check_vars:
            if script in LICENSE_QUERY_SCRIPTS:
                continue
            var.set(True)

    def deselect_all():
        for var, _, _ in check_vars:
            var.set(False)

    def select_buy():
        # 買賣：全選除了"電傳資訊系統(光特)"、"高雄市土增稅估算"、"全國土地使用分區"
        # 🔥 license 群組是互斥的，跳過保留使用者選擇
        for var, name, script in check_vars:
            if script in LICENSE_QUERY_SCRIPTS:
                continue
            if ("電傳資訊系統(光特)" not in name and
                "高雄市土增稅估算" not in name and
                "全國土地使用分區" not in name):
                var.set(True)
            else:
                var.set(False)

    def select_rent():
        # 租賃：全選除了"電傳資訊系統(光特)"、"土地增值稅"、"電子謄本結構化"、"讀取結構化JSON"（包含編輯物件資料）
        # 🔥 license 群組是互斥的，跳過保留使用者選擇
        for var, name, script in check_vars:
            if script in LICENSE_QUERY_SCRIPTS:
                continue
            if ("電傳資訊系統(光特)" not in name and
                "土地增值稅" not in name and
                "電子謄本結構化" not in name and
                "讀取結構化JSON" not in name):
                var.set(True)
            else:
                var.set(False)
    
    # 快速選擇按鈕
    quick_frame = tk.Frame(button_frame)
    quick_frame.pack(pady=5)

    # 🔥 按鈕字體根據 DPI 調整
    btn_font_size = max(9, int(12 / dpi_scale * 1.2))
    btn_width = max(6, int(8 / dpi_scale * 1.2))

    tk.Button(quick_frame, text="買 賣", command=select_buy,
            font=("Microsoft JhengHei", btn_font_size), bg='#90EE90', width=btn_width).pack(side=tk.LEFT, padx=5)
    tk.Button(quick_frame, text="租 賃", command=select_rent,
            font=("Microsoft JhengHei", btn_font_size), bg='#FFB6C1', width=btn_width).pack(side=tk.LEFT, padx=5)
    tk.Button(quick_frame, text="全 選", command=select_all,
            font=("Microsoft JhengHei", btn_font_size), bg='#E0E0E0', width=btn_width).pack(side=tk.LEFT, padx=5)
    tk.Button(quick_frame, text="全不選", command=deselect_all,
            font=("Microsoft JhengHei", btn_font_size), bg='#E0E0E0', width=btn_width).pack(side=tk.LEFT, padx=5)

    # 分隔線
    separator = tk.Frame(button_frame, height=2, bg='gray')
    separator.pack(fill=tk.X, pady=10)

    # 確定取消按鈕
    action_frame = tk.Frame(button_frame)
    action_frame.pack()

    action_btn_width = max(8, int(10 / dpi_scale * 1.2))
    tk.Button(action_frame, text="確定", command=on_confirm,
            font=("Microsoft JhengHei", btn_font_size), bg='#4CAF50', fg='white', width=action_btn_width).pack(side=tk.LEFT, padx=10)
    tk.Button(action_frame, text="取消", command=on_cancel,
            font=("Microsoft JhengHei", btn_font_size), bg='#F44336', fg='white', width=action_btn_width).pack(side=tk.LEFT, padx=10)
    
    # 等待對話框關閉
    root.wait_window(selection_window)
    
    return selected_scripts

def start_continuous_mode():
    """開始連續模式"""
    global continuous_mode_active, continuous_mode_queue, continuous_mode_index
    
    if is_running:
        update_message("有程式正在運行中，無法啟動連續模式")
        return
    
    # ⭐ 立即顯示注意事項（移到最前面）
    update_divider()
    update_message("【連續模式】")
    update_divider()
    update_message("注意事項：")
    update_message("① 程式將依選擇按順序執行")
    update_message("② 部分程式過程中仍需與使用者配合操作")
    update_message("③ 請注意輸入相關資訊的提示")
    update_message("④ 每個程式完成後會自動等待5秒執行下一個")
    update_divider()
    update_message("請在彈出的視窗中選擇要執行的腳本...")
    update_message("")
    
    # 強制立即更新 UI
    root.update_idletasks()
    root.update()
    
    # 選擇要執行的腳本
    selected_scripts = select_continuous_mode_scripts()
    
    if not selected_scripts:
        update_message("連續模式已取消")
        return
    
    continuous_mode_active = True
    continuous_mode_queue = selected_scripts
    continuous_mode_index = 0
    
    # 更新按鈕狀態
    continuous_mode_button.config(text="停止連續模式", bg='#FF6B6B', fg='white')
    
    # 禁用其他按鈕
    disable_other_buttons(continuous_mode_button)
    
    # ⭐ 確認後才顯示執行清單
    update_message("連續模式開始！")
    update_message(f"將執行 {len(continuous_mode_queue)} 個腳本：")
    for i, (name, _) in enumerate(continuous_mode_queue, 1):
        update_message(f"   {i}. {name}")
    update_message("")
    
    # 開始執行第一個腳本
    execute_next_script()

def stop_continuous_mode():
    """停止連續模式"""
    global continuous_mode_active, continuous_mode_timer, current_running_button

    continuous_mode_active = False

    if continuous_mode_timer:
        root.after_cancel(continuous_mode_timer)
        continuous_mode_timer = None

    # 🔥 恢復所有按鈕狀態，包括正在執行的按鈕
    if current_running_button:
        original_text = current_running_button.cget("text").replace("關閉 ", "")
        current_running_button.config(text=original_text)
        current_running_button = None

    # 恢復按鈕狀態
    continuous_mode_button.config(text="連續模式", **continuous_button_style)
    enable_all_buttons()

    update_message("連續模式已停止")

    # 開啟建立的資料夾
    open_created_folder()

def execute_next_script():
    """執行下一個腳本"""
    global continuous_mode_index
    
    if not continuous_mode_active or continuous_mode_index >= len(continuous_mode_queue):
        # 連續模式結束
        update_message("連續模式執行完成！")
        stop_continuous_mode()
        return
    
    name, script = continuous_mode_queue[continuous_mode_index]
    update_message(f"正在執行第 {continuous_mode_index + 1}/{len(continuous_mode_queue)} 個：{name}")
    
    # 執行腳本
    start_subprocess_internal(script)
    continuous_mode_index += 1

def schedule_next_script():
    """安排下一個腳本執行"""
    global continuous_mode_timer
    
    if not continuous_mode_active:
        return
    
    if continuous_mode_index >= len(continuous_mode_queue):
        stop_continuous_mode()
        return
    
    # 5秒後執行下一個腳本
    update_message("5秒後執行下一個腳本...")
    continuous_mode_timer = root.after(5000, execute_next_script)

def load_data_json_from_folder():
    """從資料夾的 4.其他相關 載入 data.json 到程式目錄"""
    global json_status_label, selected_json_path  # 🔥 宣告為全域變數
    try:
        # 使用檔案對話框選擇 data.json 檔案
        from tkinter import filedialog
        import glob

        # 2026-11-06 使用者：一般人不知道要找「4.其他相關\data.json」→ 選案件資料夾就好，程式自己找；選錯給白話提示
        folder = filedialog.askdirectory(
            title="選案件資料夾（例如「前鎮區OO段-123」，選它裡面的資料夾也可以）",
            initialdir=os.getcwd(), mustexist=True)
        if not folder:
            update_message("[取消] 未選擇資料夾")
            return
        data_json_path = _find_case_data_json(folder)
        if data_json_path:
            data_json_path = _link_outside_case(data_json_path)
        if data_json_path:
            _load_case_data_json(data_json_path)
    except Exception as e:
        update_message(f"[錯誤] 載入 data.json 失敗：{e}")
        show_large_message("載入失敗", f"無法載入 data.json\n\n錯誤：{e}")


def _link_outside_case(data_json_path):
    """選到程式資料夾以外的案件(通常是匯出的那份，例：0成交區\\115年\\115.11.11鼓山區龍華段-2165,門牌)：
    子程式都用「程式資料夾\\區段-地號」，所以先把兩邊對齊(只補缺的、留比較新的，不刪檔)，再開工作資料夾那份；
    工作區沒有這件就整份複製回來。之後第 10 步「匯出」會一直比對這兩邊。回工作資料夾的 data.json，失敗回 None"""
    folder = os.path.dirname(os.path.dirname(data_json_path))
    if os.path.normcase(os.path.dirname(os.path.abspath(folder))) == os.path.normcase(os.path.abspath(PROGRAM_DIR)):
        return data_json_path
    try:
        with open(data_json_path, encoding="utf-8") as f:
            d0 = json.load(f)[0]
        name = f"{d0.get('area', '')}{d0.get('section', '')}-{d0.get('lot_number', '')}"
    except Exception:
        return data_json_path
    if not name.strip("-") or any(c in name for c in '\\/:*?"<>|'):
        return data_json_path
    import shutil
    import case_export
    work = get_work_folder(name)
    try:
        if not os.path.exists(work):
            update_message(f"📥 工作區還沒有「{name}」，從「{os.path.basename(folder)}」複製一份回來…")
            root.update_idletasks()
            shutil.copytree(folder, work, ignore=lambda d, fs: [x for x in fs if x.startswith("~$")])
            got, sent, errs = -1, 0, []
        else:
            got, sent, errs = case_export.align(work, folder)
        case_export.record(work, folder, "folder")
    except Exception as e:
        show_large_message("開啟案件", f"「{os.path.basename(folder)}」跟工作區對齊時出錯：\n{e}\n\n先開工作區裡的「{name}」。")
        p = os.path.join(work, "4.其他相關", "data.json")
        return p if os.path.exists(p) else None
    if got < 0:
        update_message(f"✓ 已複製到工作區：{name}（之後第 10 步「匯出」會比對兩邊）")
    elif got or sent:
        update_message(f"✓ 兩邊已補齊：從「{os.path.basename(folder)}」拿回 {got} 個、送過去 {sent} 個檔案"
                       + (f"（{len(errs)} 個失敗）" if errs else ""))
    else:
        update_message(f"✓ 「{os.path.basename(folder)}」跟工作區一樣，直接開啟")
    return os.path.join(work, "4.其他相關", "data.json")


def _case_dj(folder):
    """這個資料夾是案件 → 回它的 4.其他相關/data.json(內容要讀得到地段地號)，不是回 None"""
    dj = os.path.join(folder, "4.其他相關", "data.json")
    try:
        with open(dj, encoding="utf-8") as f:
            d = json.load(f)
        if isinstance(d, list) and d and isinstance(d[0], dict) and (d[0].get("section") or d[0].get("lot_number")):
            return dj
    except Exception:
        pass
    return None


def _find_case_data_json(folder):
    """使用者選的資料夾 → 案件的 data.json：
    ①選到案件資料夾 ②選到案件裡面的資料夾(0.謄本、4.其他相關…)往上找 ③選到放很多案件的資料夾→列出來挑；
    都不是→白話說明(不是案件資料夾／案件資料壞了)，回 None"""
    folder = os.path.abspath(folder)
    p = folder
    for _ in range(3):                                   # 自己、上一層、上兩層(選到 0.謄本\某子資料夾也找得到)
        dj = _case_dj(p)
        if dj:
            return dj
        parent = os.path.dirname(p)
        if parent == p:
            break
        p = parent
    name = os.path.basename(folder) or folder
    # 案件資料夾(或它的 4.其他相關)有 data.json 卻讀不到 → 壞了；程式資料夾本身也有 data.json(目前案件的副本)不算
    broken = [x for x in (os.path.join(folder, "4.其他相關", "data.json"),
                          os.path.join(folder, "data.json") if os.path.basename(folder) == "4.其他相關" else "")
              if x and os.path.isfile(x)]
    if broken:
        show_large_message("案件資料讀不到",
                           f"「{name}」裡面有案件資料（data.json），但內容讀不到地段地號，可能檔案壞了或是別的東西。\n\n"
                           "可以改用最下面輸入框打這件的地址或地段地號，重新建立案件（舊檔案不會被刪掉）。")
        return None
    cases = []                                           # 選到上層(例如 地籍資料查詢系統)：列出裡面的案件
    try:
        for e in sorted(os.scandir(folder), key=lambda e: -e.stat().st_mtime):
            if e.is_dir() and _case_dj(e.path):
                cases.append(e.path)
    except OSError:
        pass
    if len(cases) == 1:
        return _case_dj(cases[0])
    if cases:
        pick = _pick_case_dialog(name, cases)
        return _case_dj(pick) if pick else None
    show_large_message("這不是案件資料夾",
                       f"「{name}」裡面找不到案件資料。\n\n"
                       "案件資料夾是用地段地號命名的那個，例如「前鎮區OO段-123」，\n"
                       "裡面會有 0.謄本、1.基本資料……4.其他相關 這些資料夾。\n\n"
                       "請再選一次；如果是自己整理的檔案資料夾，先建立案件，再用第 1 步的「📥 整理資料夾」把檔案放進來。")
    return None


def _pick_case_dialog(parent_name, cases):
    """選到放很多案件的資料夾 → 大字清單挑一件(最近動過的在上面)；回資料夾路徑或 None"""
    import case_flow as _CF
    dlg = tk.Toplevel(root)
    dlg.title("選一個案件")
    dlg.transient(root)
    dlg.configure(bg="white")
    tk.Label(dlg, text=f"「{parent_name}」裡面有 {len(cases)} 個案件，要開哪一個？", font=(_CF.FAM, 15, "bold"),
             bg="white", fg=_CF.INK, anchor="w").pack(fill=tk.X, padx=18, pady=(16, 6))
    fr = tk.Frame(dlg, bg="white")
    fr.pack(fill=tk.BOTH, expand=True, padx=18)
    sb = tk.Scrollbar(fr)
    lb = tk.Listbox(fr, font=(_CF.FAM, 15), height=min(12, len(cases)), width=34, activestyle="none",
                    selectbackground="#55B092", selectforeground="white", yscrollcommand=sb.set)
    sb.config(command=lb.yview)
    for c in cases:
        lb.insert(tk.END, os.path.basename(c))
    lb.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
    if len(cases) > 12:
        sb.pack(side=tk.RIGHT, fill=tk.Y)
    lb.selection_set(0)
    res = {}

    def ok(e=None):
        s = lb.curselection()
        if s:
            res["p"] = cases[s[0]]
        dlg.destroy()
    bar = tk.Frame(dlg, bg="white")
    bar.pack(fill=tk.X, padx=18, pady=14)
    tk.Button(bar, text="開這件", font=(_CF.FAM, 14, "bold"), bg="#55B092", fg=_CF.INK, bd=0, padx=18, pady=6,
              cursor="hand2", command=ok).pack(side=tk.RIGHT)
    tk.Button(bar, text="取消", font=(_CF.FAM, 14), bg="#E9E2D8", fg=_CF.INK, bd=0, padx=18, pady=6,
              cursor="hand2", command=dlg.destroy).pack(side=tk.RIGHT, padx=(0, 10))
    lb.bind("<Double-Button-1>", ok)
    dlg.bind("<Return>", ok)
    dlg.bind("<Escape>", lambda e: dlg.destroy())
    dlg.update_idletasks()
    x = root.winfo_rootx() + (root.winfo_width() - dlg.winfo_reqwidth()) // 2
    y = root.winfo_rooty() + 80
    dlg.geometry(f"+{max(0, x)}+{max(0, y)}")
    dlg.grab_set()
    lb.focus_set()
    root.wait_window(dlg)
    return res.get("p")


def _trans_norm_lot(s):
    """地號正規化：'41' / '0041-0000' / '00410000' / '41-0' → '41-0'"""
    s = str(s or '').strip().replace('地號', '').replace('－', '-')
    try:
        if '-' in s:
            a, b = s.split('-', 1)
            return f"{int(a)}-{int(b)}"
        if len(s) >= 8:
            return f"{int(s[:4])}-{int(s[4:])}"
        return f"{int(s)}-0"
    except (ValueError, IndexError):
        return s


def _find_output_trans(data_list, newer_than=0):
    """在 output/ 找這個案件的謄本結構化檔：看檔案內容的「區＋地段＋地號」，
    涵蓋案件地號最多、最新的那份；都對不上回 None。newer_than：比這個時間舊的不要(同地號舊案件的謄本)"""
    import glob
    import re as _re
    want = set()
    for d in data_list or []:
        sec, lot = (d.get('section') or '').strip(), (d.get('lot_number') or '').strip()
        if sec and lot:
            want.add(((d.get('area') or '').strip(), sec, _trans_norm_lot(lot)))
    if not want:
        return None
    best, best_key = None, None
    for p in glob.glob(os.path.join(JSON_DIR_DEFAULT, "trans_*.json")):
        try:
            with open(p, 'r', encoding='utf-8') as f:
                j = json.load(f)
        except Exception:
            continue
        hit = 0
        for r in (j if isinstance(j, list) else [j]):
            s = ((r or {}).get('基本資訊') or {}).get('地號建號', '')
            m = _re.match(r'\s*(\S+?)\s*(\d+-?\d*)\s*地號', s)
            if not m:
                continue
            place, lot = m.group(1), _trans_norm_lot(m.group(2))
            hit += any(place.endswith(sec) and (not area or area in place) and lot == l
                       for area, sec, l in want)
        if hit and os.path.getmtime(p) >= newer_than:
            key = (hit, os.path.getmtime(p))
            if best_key is None or key > best_key:
                best, best_key = p, key
    return best


def _swap_back_aside(data_json_path):
    """選到改名留存的舊案件(xxx_舊20261109)：子程式都用「區段-地號」找資料夾，所以跟現在用正式名稱的那個對調名字。
    回(對調後的)data.json 路徑；對調失敗回 None"""
    folder = os.path.dirname(os.path.dirname(data_json_path))
    try:
        with open(data_json_path, encoding="utf-8") as f:
            d0 = json.load(f)[0]
        name = f"{d0.get('area', '')}{d0.get('section', '')}-{d0.get('lot_number', '')}"
    except Exception:
        return data_json_path
    base = os.path.basename(folder)
    if (os.path.normcase(os.path.dirname(folder)) != os.path.normcase(PROGRAM_DIR)
            or not base.startswith(name + "_舊")):
        return data_json_path
    std = get_work_folder(name)
    import quick_case
    moved = None
    try:
        if os.path.exists(std):
            moved = quick_case.set_aside(std)
        os.rename(folder, std)
        if moved:
            update_message(f"📦 「{name}」先改名留存：{os.path.basename(moved)}")
    except OSError as e:
        if moved and not os.path.exists(std):
            try:
                os.rename(moved, std)       # 改回去，不要兩個都不是正式名稱
            except OSError:
                pass
        show_large_message("切換案件", f"「{base}」改回正式名稱失敗，可能有檔案正在開著，或檔案總管停在那個資料夾。\n\n"
                                      f"把它們關掉再試一次。\n（{e}）")
        return None
    update_message(f"📂 「{base}」已改回「{name}」")
    return os.path.join(std, "4.其他相關", "data.json")


def _case_load_summary(data_list, trans_path=None, limit=8):
    """「載入成功」視窗要列的地號、建號(12-24 使用者：載入別的案件要看得到地段地號、建號)。
    地號照 data.json 每一筆；建號 data.json 沒有，從謄本結構化檔的建物謄本拿。同段的合成一行"""
    import re

    def _group(pairs):
        order, nums = [], {}
        for sec, n in pairs:
            if sec not in nums:
                order.append(sec)
                nums[sec] = []
            if n not in nums[sec]:
                nums[sec].append(n)
        total = sum(len(v) for v in nums.values())
        parts, shown = [], 0
        for sec in order:
            take = nums[sec][:max(0, limit - shown)]
            shown += len(take)
            if take:
                parts.append(f"{sec} {'、'.join(take)}")
        text = "；".join(parts)
        if total > shown:
            text += f"…等共 {total} 筆"
        elif total > 1:
            text += f"（共 {total} 筆）"
        return text

    _fw = str.maketrans("０１２３４５６７８９－—–", "0123456789---")

    def _num(t):
        """地號/建號正規化(Dot 12-24)：0001-0000、1、１ 都是「1」；0100-0001 → 100-1"""
        t = str(t or "").strip().translate(_fw).replace("地號", "").replace("建號", "")
        mm = re.fullmatch(r"(\d+)(?:-(\d+))?", t)
        if not mm:
            return t
        return str(int(mm.group(1))) + (f"-{int(mm.group(2))}" if mm.group(2) and int(mm.group(2)) else "")

    lands = []
    for d in data_list or []:
        if not isinstance(d, dict):
            continue
        sec = f"{d.get('area', '')}{d.get('section', '')}".strip()
        n = _num(d.get('lot_number', ''))
        if sec or n:
            lands.append((sec, n))
    blds = []
    bad = False                                      # 結構化檔讀不到/格式不對：不能說「沒有建物」(Dot 12-24)
    unread = 0                                       # 是建物謄本、但段/建號看不懂的筆數(12-26 Dot)
    odd = 0                                          # 格式看不懂、分不出是不是建物的筆數
    if trans_path:
        try:
            with open(trans_path, encoding="utf-8") as f:
                recs = json.load(f)
        except Exception:
            recs = None
        if not isinstance(recs, list):
            bad, recs = True, []
        for r in recs:
            # 12-26 Dot：逐筆看型別，一筆怪的不能讓整個載入失敗；看不懂的建物要另外講，不能說「沒有建物」
            if not isinstance(r, dict):
                odd += 1
                continue
            info = r.get("基本資訊")
            if isinstance(info, dict):
                s = info.get("地號建號", "")
            elif isinstance(info, str):
                s = info
            elif info in (None, ""):
                s = ""
            else:
                odd += 1
                continue
            s = str(s or "").translate(_fw)
            if "建號" not in s:
                continue
            m = re.search(r'(.+?段)\s*-?\s*(\d+)(?:-(\d+))?', s)
            if not m:
                unread += 1
                continue
            n = str(int(m.group(2)))
            if m.group(3) and int(m.group(3)):
                n += f"-{int(m.group(3))}"
            # 12-24 使用者：建號也要秀門牌(建物謄本標示部的「建物門牌」)
            mark = (r.get("標示部") or {}) if isinstance(r.get("標示部"), dict) else {}
            door = str(mark.get("建物門牌") or mark.get("門牌") or "").strip()
            door = door.translate(_fw)
            key = (m.group(1).strip(), n)
            old = next((i for i, b in enumerate(blds) if b[:2] == key), None)
            if old is None:
                blds.append(key + (door,))
            elif door and not blds[old][2]:          # 同建號重複：門牌取有寫的那筆(Dot 12-24)
                blds[old] = key + (door,)
    lines = []
    if lands:
        lines.append(f"地號：{_group(lands)}")
    if blds:
        def _one(b):
            return f"{b[0]} {b[1]}" + (f"　門牌：{b[2]}" if b[2] else "　（謄本沒寫門牌）")
        if len(blds) == 1:
            lines.append(f"建號：{_one(blds[0])}")
        else:
            lines.append(f"建號（共 {len(blds)} 筆）：")
            lines += [f"  ・{_one(b)}" for b in blds[:limit]]
            if len(blds) > limit:
                lines.append(f"  …還有 {len(blds) - limit} 筆沒列")
        if unread:
            lines.append(f"  ⚠ 另有 {unread} 筆建物謄本看不懂段/建號，請打開原謄本核對")
    elif bad:
        lines.append("建號：謄本結構化檔讀不到，請打開謄本確認")
    elif unread:
        lines.append(f"建號：謄本裡有 {unread} 筆建物，但看不懂段/建號，請打開原謄本核對")
    elif odd:
        lines.append("建號：謄本結構化檔有幾筆看不懂，可能漏了建物，請打開原謄本核對")
    elif trans_path:
        lines.append("建號：謄本裡沒有建物")
    if odd and (blds or unread):
        lines.append(f"  ⚠ 另有 {odd} 筆謄本資料格式看不懂，請打開原謄本核對")
    return "\n".join(lines)


def _load_case_data_json(data_json_path, show_dialog=True):
    """把某個案件的 4.其他相關/data.json 載入成目前案件(並連動找它的謄本結構化 JSON)。
    「載入案件 data.json」和開始面板「切到最近的案件」共用；回傳 True＝載入成功"""
    global json_status_label, selected_json_path
    import glob
    try:
        data_json_path = _swap_back_aside(data_json_path)
        if not data_json_path:
            return False
        # 讀取並複製到程式目錄
        import shutil
        shutil.copy2(data_json_path, os.path.join(PROGRAM_DIR, "data.json"))

        # 讀取第一筆資料顯示資訊
        with open(os.path.join(PROGRAM_DIR, "data.json"), 'r', encoding='utf-8') as f:
            data_list = json.load(f)
            if data_list:
                first = data_list[0]
                info = f"{first.get('area', '')}{first.get('section', '')} {first.get('lot_number', '')}"
                update_message(f"[成功] 已載入 data.json：{info}")
                update_message(f"  共 {len(data_list)} 筆資料")

                # 🔥 先更新狀態列顯示（在顯示對話框之前）
                # 還沒找到/檢查過結構化資料前不能先標綠色「已做」(下面找到才更新)
                json_status_label.config(text="檢查謄本結構化…", fg='#FF8C00')
                # 🔥 強制更新 UI，確保狀態列立即顯示
                root.update_idletasks()

                # 🔥 更新主視窗標題
                if "_cfw" in globals():
                    _cfw["blank"] = None            # 「新案件」空白畫面 → 換成剛開的案件
                update_title_from_data_json()

                # 🔥 NEW：同步更新 selected_json_path（指向該案件的結構化 trans_*.json）
                # 避免下次重啟時還用舊案件的 trans，引發「不同地段警告」
                # 從 data.json 路徑往回退兩層 = 案件資料夾
                case_folder = os.path.dirname(os.path.dirname(data_json_path))
                found_trans = None

                # 1. 先在「案件資料夾的 4.其他相關」找
                case_other_dir = os.path.join(case_folder, "4.其他相關")
                trans_in_case = sorted(
                    glob.glob(os.path.join(case_other_dir, "trans_*.json")) +
                    glob.glob(os.path.join(case_other_dir, "transcript_data_*.json")),
                    key=os.path.getmtime,
                    reverse=True
                )
                trans_status_text = ""  # 用來補進對話框
                # 資料夾裡可能混了別的案件的結構化檔(例：電傳查別的地號時存錯資料夾)→ 只挑內容是這個案件的
                _wrong = [p for p in trans_in_case if _trans_other_case(p)]
                for p in _wrong:
                    update_message(f"  [連動] 略過 {os.path.basename(p)}：內容是「{_trans_other_case(p)}」，不是這個案件")
                trans_in_case = [p for p in trans_in_case if p not in _wrong]
                if trans_in_case:
                    found_trans = trans_in_case[0]
                    update_message(f"  [連動] 案件資料夾內找到 trans：{os.path.basename(found_trans)}")
                    trans_status_text = f"\n結構化 JSON：✓ {os.path.basename(found_trans)}"
                else:
                    # 2. 退而到 output/ 找：看檔案內容的「地段＋地號」(不看檔名，免得 41 對到 4101)，
                    #    找到就複製一份進案件的 4.其他相關，之後這個案件自己就帶著
                    _case_dir = os.path.dirname(case_other_dir)
                    _asides = glob.glob(glob.escape(_case_dir) + "_舊*")
                    # 同地號有改名留存的舊案件 → output 裡比這個案件資料夾還舊的謄本是舊案件的，不要拿
                    cand_name = _find_output_trans(data_list, os.path.getctime(_case_dir) if _asides and os.path.isdir(_case_dir) else 0)
                    if cand_name:
                        found_trans = cand_name
                        try:
                            os.makedirs(case_other_dir, exist_ok=True)
                            dst = os.path.join(case_other_dir, os.path.basename(cand_name))
                            shutil.copy2(cand_name, dst)
                            found_trans = dst
                            update_message(f"  [連動] output/ 找到這個案件的 trans，已複製到 4.其他相關：{os.path.basename(dst)}")
                            trans_status_text = f"\n結構化 JSON：✓ {os.path.basename(dst)}\n（從 output 找到，已複製一份到這個案件的 4.其他相關）"
                        except Exception as _cp_e:
                            update_message(f"  [連動] output/ 內找到匹配 trans：{os.path.basename(cand_name)}（複製到案件失敗：{_cp_e}）")
                            trans_status_text = f"\n結構化 JSON：✓ {os.path.basename(cand_name)}（來自 output/）"
                    if not found_trans:
                        update_message("  [連動] 找不到對應案件的 trans")
                        update_message("        ① 重新執行【電子謄本結構化】產生並載入新的「結構化 JSON 檔」")
                        update_message("        ② 或按【讀取結構化JSON】手動選原本的「結構化 JSON 檔」（位於「output」或「4.其他相關」）")
                        trans_status_text = (
                            "\n結構化 JSON：⚠ 找不到\n"
                            "\n建議下一步："
                            "\n  ① 重新執行【電子謄本結構化】產生並載入新的「結構化 JSON 檔」"
                            "\n  ② 或按【讀取結構化JSON】手動選原本的「結構化 JSON 檔」"
                            "\n     （位於「output」或「4.其他相關」）"
                        )

                # 更新全域變數
                selected_json_path = found_trans

                # 寫入 config.json 持久化（下次重啟時就會對到正確 trans）
                try:
                    config = load_config() or {}
                    config['selected_json'] = found_trans or ""
                    config['selected_json_path'] = found_trans or ""
                    save_config(config, show_message=False)
                except Exception as _cfg_e:
                    update_message(f"  [警告] 寫入 config.json 失敗：{_cfg_e}")

                # 如果找到 trans，重新刷新 JSON 狀態列顯示其資訊
                if found_trans:
                    try:
                        update_json_status_display()
                    except Exception:
                        pass
                else:
                    json_status_label.config(text="尚未謄本結構化", fg='#FF8C00')

                # 🔥 最後才顯示對話框（這樣狀態列已經更新完成）
                if show_dialog:
                    try:
                        _summary = _case_load_summary(data_list, found_trans)
                    except Exception:
                        _summary = ""
                    _summary = _summary or f"筆數：{len(data_list)}"
                    show_large_message(
                        "載入成功",
                        f"已開啟案件\n\n案件：{info}\n{_summary}{trans_status_text}"
                    )
                return True
            else:
                update_message("[警告] data.json 中沒有資料")
                return False

    except Exception as e:
        update_message(f"[錯誤] 載入 data.json 失敗：{e}")
        show_large_message("載入失敗", f"無法載入 data.json\n\n錯誤：{e}")
        return False

def open_created_folder():
    """開啟建立的資料夾，並確保標準子目錄結構存在"""
    try:
        # 讀取 data.json 的第一筆資料來確定資料夾名稱
        if os.path.exists('data.json'):
            with open('data.json', 'r', encoding='utf-8') as f:
                data_list = json.load(f)
                if data_list:
                    first_data = data_list[0]
                    area = first_data.get('area', '')
                    section = first_data.get('section', '')
                    lot_number = first_data.get('lot_number', '')
                    folder_name = f"{area}{section}-{lot_number}"
                    
                    # 建立標準子目錄結構
                    subdirectories = [
                        "0.謄本",
                        "1.基本資料",
                        "2.照片", 
                        "3.行情",
                        "4.其他相關",
                        "5.委託",
                        "6.成交"
                    ]
                    
                    # 確保主資料夾存在
                    if not os.path.exists(folder_name):
                        os.makedirs(folder_name)
                        update_message(f"建立主資料夾：{folder_name}")
                    
                    # 建立子目錄
                    created_dirs = []
                    for subdir in subdirectories:
                        subdir_path = os.path.join(folder_name, subdir)
                        if not os.path.exists(subdir_path):
                            os.makedirs(subdir_path)
                            created_dirs.append(subdir)
                    
                    if created_dirs:
                        update_message(f"建立子目錄：{', '.join(created_dirs)}")
                    else:
                        update_message("所有子目錄已存在")
                    
                    # 在1.基本資料下建立png子目錄（如果不存在）
                    png_dir = os.path.join(folder_name, "1.基本資料", "png")
                    if not os.path.exists(png_dir):
                        os.makedirs(png_dir)
                        update_message("建立png子目錄")
                    
                    # 開啟資料夾
                    if os.path.exists(folder_name):
                        os.startfile(folder_name)
                        update_message(f"已開啟資料夾：{folder_name}")
                    else:
                        update_message(f"找不到資料夾：{folder_name}")
                        
    except Exception as e:
        update_message(f"開啟資料夾時發生錯誤：{e}")

def import_archive():
    """匯入封存資料夾或ZIP檔案"""
    try:
        update_divider()
        update_message("開始匯入封存...")

        # 選擇檔案或資料夾
        from tkinter import filedialog
        import zipfile
        import shutil
        import re

        # 建立選擇對話框
        choice_dialog = tk.Toplevel(root)
        choice_dialog.title("選擇匯入來源")
        choice_dialog.geometry("400x320")  # 🔥 增加高度避免按鈕被壓扁
        choice_dialog.transient(root)
        choice_dialog.grab_set()

        # 置中顯示
        screen_width = choice_dialog.winfo_screenwidth()
        screen_height = choice_dialog.winfo_screenheight()
        x = (screen_width - 400) // 2
        y = (screen_height - 320) // 2
        choice_dialog.geometry(f"400x320+{x}+{y}")

        tk.Label(choice_dialog, text="請選擇匯入來源類型：",
                font=("Microsoft JhengHei", 14, "bold")).pack(pady=20)

        import_type = tk.StringVar(value="folder")

        tk.Radiobutton(choice_dialog, text="封存資料夾",
                      variable=import_type, value="folder",
                      font=("Microsoft JhengHei", 12)).pack(pady=10, anchor="w", padx=50)

        tk.Radiobutton(choice_dialog, text="ZIP 壓縮檔",
                      variable=import_type, value="zip",
                      font=("Microsoft JhengHei", 12)).pack(pady=10, anchor="w", padx=50)

        btn_frame = tk.Frame(choice_dialog)
        btn_frame.pack(pady=20)

        choice_selected = [False]

        def on_confirm():
            choice_selected[0] = True
            choice_dialog.destroy()

        def on_cancel():
            choice_dialog.destroy()

        tk.Button(btn_frame, text="確定", command=on_confirm,
                 font=("Microsoft JhengHei", 12, "bold"),
                 bg='#4CAF50', fg='white', width=10, height=2).pack(side=tk.LEFT, padx=10)

        tk.Button(btn_frame, text="取消", command=on_cancel,
                 font=("Microsoft JhengHei", 12),
                 bg='#F44336', fg='white', width=10, height=2).pack(side=tk.LEFT, padx=10)

        choice_dialog.wait_window()

        if not choice_selected[0]:
            update_message("[取消] 使用者取消選擇")
            return

        selected_type = import_type.get()
        source_path = None
        temp_extract_path = None

        # 根據類型選擇檔案或資料夾
        if selected_type == "zip":
            source_path = filedialog.askopenfilename(
                title="選擇 ZIP 封存檔案",
                filetypes=[("ZIP 檔案", "*.zip"), ("所有檔案", "*.*")]
            )
            if not source_path:
                update_message("[取消] 未選擇檔案")
                return

            update_message(f"選擇的 ZIP：{os.path.basename(source_path)}")

            # 解壓縮到臨時目錄
            temp_extract_path = os.path.join(os.getcwd(), "_temp_extract")
            if os.path.exists(temp_extract_path):
                shutil.rmtree(temp_extract_path)
            os.makedirs(temp_extract_path)

            update_message("正在解壓縮...")

            # 建立進度條視窗
            progress_window = tk.Toplevel(root)
            progress_window.title("匯入進度")

            # 🔥 根據 DPI 調整視窗大小
            prog_width = int(500 / dpi_scale * 1.2)
            prog_height = int(150 / dpi_scale * 1.2)
            progress_window.geometry(f"{prog_width}x{prog_height}")
            progress_window.transient(root)
            progress_window.grab_set()

            # 置中顯示
            screen_width = progress_window.winfo_screenwidth()
            screen_height = progress_window.winfo_screenheight()
            x = (screen_width - prog_width) // 2
            y = (screen_height - prog_height) // 2
            progress_window.geometry(f"{prog_width}x{prog_height}+{x}+{y}")

            # 🔥 根據 DPI 調整字體
            prog_font_size = max(10, int(12 / dpi_scale * 1.2))
            progress_label = tk.Label(progress_window, text="正在解壓縮...",
                                     font=("Microsoft JhengHei", prog_font_size))
            progress_label.pack(pady=15)

            progress_bar = ttk.Progressbar(progress_window, length=int(400 / dpi_scale * 1.2), mode='determinate')
            progress_bar.pack(pady=10)

            detail_font_size = max(8, int(9 / dpi_scale * 1.2))
            progress_detail = tk.Label(progress_window, text="",
                                      font=("Microsoft JhengHei", detail_font_size), fg="gray")
            progress_detail.pack(pady=5)

            progress_window.update()

            # 解壓縮 ZIP 檔案並顯示進度
            with zipfile.ZipFile(source_path, 'r') as zip_ref:
                file_list = zip_ref.namelist()
                total_files = len(file_list)
                progress_bar['maximum'] = total_files

                for idx, file in enumerate(file_list, 1):
                    zip_ref.extract(file, temp_extract_path)
                    progress_bar['value'] = idx
                    progress_detail.config(text=f"{idx}/{total_files} 個檔案")
                    if idx % 10 == 0 or idx == total_files:
                        progress_window.update()

            progress_window.destroy()

            # 找到解壓縮後的資料夾
            extracted_items = os.listdir(temp_extract_path)
            if len(extracted_items) == 1 and os.path.isdir(os.path.join(temp_extract_path, extracted_items[0])):
                source_folder = os.path.join(temp_extract_path, extracted_items[0])
            else:
                source_folder = temp_extract_path

            archive_name = os.path.basename(source_folder)

        else:  # folder
            source_folder = filedialog.askdirectory(title="選擇封存資料夾")
            if not source_folder:
                update_message("[取消] 未選擇資料夾")
                return

            archive_name = os.path.basename(source_folder)
            update_message(f"選擇的資料夾：{archive_name}")

        # 從封存名稱提取原始資料夾名稱
        # 格式：114.10.27左營區福山段-539,左營區重惠街106號7樓 → 左營區福山段-539
        # 或：114.10.27左營區福山段-539 → 左營區福山段-539

        # 移除日期部分（民國年.月.日）
        pattern = r'^\d+\.\d+\.\d+(.+?)(?:,.*)?$'
        match = re.match(pattern, archive_name)

        if match:
            original_name = match.group(1)
        else:
            # 如果格式不符，直接使用原名稱
            original_name = archive_name

        update_message(f"原始資料夾名稱：{original_name}")

        # 🔒 封存裡的資料夾名稱不能蓋到程式本身的資料夾(_internal、python_embedded…)或跳到別的地方
        _bad = (not original_name or original_name in (".", "..") or any(c in original_name for c in '\\/:*?"<>|')
                or original_name.lower().startswith(("_internal", "python_embedded", "_backup", "chrome_profile"))
                or os.path.splitext(original_name)[1].lower() in (".exe", ".dll", ".bat", ".cmd", ".ps1", ".py"))
        if _bad:
            show_large_message("匯入封存", f"封存裡的資料夾名稱「{original_name}」不像案件資料夾，為了安全不匯入。")
            update_message(f"[取消] 封存資料夾名稱不合法：{original_name}")
            try:
                if temp_extract_path and os.path.exists(temp_extract_path):
                    shutil.rmtree(temp_extract_path)
            except Exception:
                pass
            return

        # 目標路徑
        dest_folder = os.path.join(os.getcwd(), original_name)

        # 檢查目標是否已存在
        if os.path.exists(dest_folder):
            # 2026-11-11 使用者：匯出不等於歸檔，兩邊都可能有新檔案 → 不再整個刪掉覆蓋，改成補齊(只補缺的、留比較新的)
            result = show_large_yesno(
                "工作區已經有這一件",
                f"工作區已經有「{original_name}」。\n\n要把兩邊的檔案補齊嗎？\n"
                "（只補缺的、兩邊都有的留比較新的，不會刪掉任何檔案）"
            )
            if not result:
                update_message("[取消] 使用者取消匯入")
                if temp_extract_path and os.path.exists(temp_extract_path):
                    shutil.rmtree(temp_extract_path)
                return
            import case_export
            if selected_type == "zip":          # 壓縮檔解開的是暫存，只拿回來，不用送過去
                _push, _pull = case_export.compare(dest_folder, source_folder)
                got, errs = case_export.copy_files(source_folder, dest_folder, _pull)
                sent = 0
            else:
                got, sent, errs = case_export.align(dest_folder, source_folder)
                case_export.record(dest_folder, source_folder, "folder")
            update_message(f"[完成] 已補齊：拿回 {got} 個檔案" + (f"、送到匯出的資料夾 {sent} 個" if sent else "")
                           + (f"（{len(errs)} 個失敗）" if errs else ""))
            if temp_extract_path and os.path.exists(temp_extract_path):
                shutil.rmtree(temp_extract_path, ignore_errors=True)
            data_json_path = os.path.join(dest_folder, "4.其他相關", "data.json")
            if os.path.exists(data_json_path):
                _load_case_data_json(data_json_path)
            return

        # 複製資料夾到工作區
        update_message("正在複製資料夾到工作區...")

        # 建立進度條視窗（如果是從 ZIP 解壓，進度視窗已經關閉，需要重新建立）
        progress_window = tk.Toplevel(root)
        progress_window.title("匯入進度")

        # 🔥 根據 DPI 調整視窗大小
        prog_width = int(500 / dpi_scale * 1.2)
        prog_height = int(150 / dpi_scale * 1.2)
        progress_window.geometry(f"{prog_width}x{prog_height}")
        progress_window.transient(root)
        progress_window.grab_set()

        # 置中顯示
        screen_width = progress_window.winfo_screenwidth()
        screen_height = progress_window.winfo_screenheight()
        x = (screen_width - prog_width) // 2
        y = (screen_height - prog_height) // 2
        progress_window.geometry(f"{prog_width}x{prog_height}+{x}+{y}")

        # 🔥 根據 DPI 調整字體
        prog_font_size = max(10, int(12 / dpi_scale * 1.2))
        progress_label = tk.Label(progress_window, text="正在複製資料夾...",
                                 font=("Microsoft JhengHei", prog_font_size))
        progress_label.pack(pady=15)

        progress_bar = ttk.Progressbar(progress_window, length=int(400 / dpi_scale * 1.2), mode='determinate')
        progress_bar.pack(pady=10)

        detail_font_size = max(8, int(9 / dpi_scale * 1.2))
        progress_detail = tk.Label(progress_window, text="",
                                  font=("Microsoft JhengHei", detail_font_size), fg="gray")
        progress_detail.pack(pady=5)

        progress_window.update()

        # 計算總檔案數
        total_files = sum([len(files) for _, _, files in os.walk(source_folder)])
        progress_bar['maximum'] = total_files

        # 使用自訂複製函數來顯示進度
        copied_files = [0]

        def copy_with_progress(src, dst, *, follow_symlinks=True):
            shutil.copy2(src, dst, follow_symlinks=follow_symlinks)
            copied_files[0] += 1
            progress_bar['value'] = copied_files[0]
            progress_detail.config(text=f"{copied_files[0]}/{total_files} 個檔案")
            if copied_files[0] % 10 == 0 or copied_files[0] == total_files:
                progress_window.update()

        shutil.copytree(source_folder, dest_folder, copy_function=copy_with_progress)

        progress_window.destroy()
        update_message(f"[完成] 已複製到：{dest_folder}")
        if selected_type != "zip":              # 從匯出的資料夾匯入 → 記住兩邊的關係，第 10 步才比對得到
            try:
                import case_export
                case_export.record(dest_folder, source_folder, "folder")
            except Exception:
                pass

        # 載入 data.json
        data_json_path = os.path.join(dest_folder, "4.其他相關", "data.json")
        if os.path.exists(data_json_path):
            shutil.copy2(data_json_path, "data.json")
            update_message("[完成] 已載入 data.json")

            # 讀取並顯示資訊
            with open('data.json', 'r', encoding='utf-8') as f:
                data_list = json.load(f)
                if data_list:
                    first_data = data_list[0]
                    area = first_data.get('area', '')
                    section = first_data.get('section', '')
                    lot_number = first_data.get('lot_number', '')
                    update_message(f"物件資訊：{area}{section}-{lot_number}")
        else:
            update_message("[警告] 未找到 data.json")

        # 驗證並顯示 data_final.json 的資訊
        data_final_path = os.path.join(dest_folder, "4.其他相關", "data_final.json")
        if os.path.exists(data_final_path):
            try:
                with open(data_final_path, 'r', encoding='utf-8') as f:
                    data_final = json.load(f)
                update_message("[完成] 已載入物件資料 (data_final.json)")

                # 顯示重要資訊
                transaction_type = data_final.get('交易類型', '未設定')
                building_address = data_final.get('建物門牌', '')
                land_mark = data_final.get('土地標示', '')

                update_message(f"  交易類型：{transaction_type}")
                if building_address:
                    update_message(f"  建物門牌：{building_address}")
                if land_mark:
                    update_message(f"  土地標示：{land_mark}")

                # 根據交易類型顯示價格資訊
                if transaction_type == "租件":
                    rent = data_final.get('租金', '')
                    if rent:
                        update_message(f"  租金：{rent} 萬元/月")
                else:  # 售件
                    total_price = data_final.get('總價', '')
                    if total_price:
                        update_message(f"  總價：{total_price} 萬元")

            except Exception as e:
                update_message(f"[警告] 讀取 data_final.json 時發生錯誤：{e}")
        else:
            update_message("[警告] 未找到 data_final.json")
            update_message("  物件資料可能需要重新建立")

        # 清理臨時目錄
        if temp_extract_path and os.path.exists(temp_extract_path):
            shutil.rmtree(temp_extract_path)
            update_message("[清理] 已刪除臨時檔案")

        update_divider()

        # 準備詳細的匯入完成訊息
        completion_msg = f"封存已成功匯入！\n\n資料夾：{original_name}\n\n"

        # 加入物件資訊（如果有）
        if os.path.exists(data_final_path):
            try:
                with open(data_final_path, 'r', encoding='utf-8') as f:
                    data_final = json.load(f)
                transaction_type = data_final.get('交易類型', '未設定')
                completion_msg += f"交易類型：{transaction_type}\n"

                building_address = data_final.get('建物門牌', '')
                if building_address:
                    completion_msg += f"建物門牌：{building_address}\n"

                completion_msg += "\n"
            except:
                pass

        completion_msg += "現在可以開始編輯物件資料。"

        show_large_message("匯入完成", completion_msg)

        # 🔥 重要：更新 selected_json_path，讓狀態列顯示正確
        global selected_json_path
        selected_json_path = data_json_path  # 更新為匯入的 JSON 路徑

        # 更新設定檔，儲存新的路徑
        config = load_config()
        config['selected_json_path'] = selected_json_path
        save_config(config)

        # 更新狀態列顯示
        update_json_status_display()

    except Exception as e:
        update_message(f"[錯誤] 匯入封存失敗：{e}")
        import traceback
        update_message(traceback.format_exc())
        show_large_message("錯誤", f"匯入封存失敗：\n\n{e}")

def process_mortgage_data(mortgages, data_final):
    """處理貸款資訊（他項權利）

    Args:
        mortgages: 他項權利列表
        data_final: 要更新的資料字典
    """
    if not mortgages:
        return

    # 🔥 銀行關鍵字對照表（模糊比對用）
    bank_keywords = {
        '臺灣銀行': '台銀',
        '台灣銀行': '台銀',
        '合作金庫': '合庫',
        '第一商業銀行': '一銀',
        '第一銀行': '一銀',
        '華南商業銀行': '華銀',
        '華南銀行': '華銀',
        '彰化商業銀行': '彰銀',
        '彰化銀行': '彰銀',
        '台北富邦': '富邦',
        '富邦商業銀行': '富邦',
        '富邦銀行': '富邦',
        '國泰世華商業銀行': '國泰',
        '國泰世華': '國泰',
        '中國信託商業銀行': '中信',
        '中國信託': '中信',
        '玉山商業銀行': '玉山',
        '玉山銀行': '玉山',
        '台新國際商業銀行': '台新',
        '台新銀行': '台新',
        '兆豐國際商業銀行': '兆豐',
        '兆豐銀行': '兆豐',
        '土地銀行': '土銀',
        '郵局': '郵局',
        '中華郵政': '郵局',
    }

    # 🔥 先去除共同擔保的重複項（使用證明書字號去重）
    seen_certificates = {}  # {證明書字號: mortgage}
    unique_mortgages = []

    for mortgage in mortgages:
        cert_no = mortgage.get("證明書字號", "")
        if cert_no and cert_no != "（空白）":
            # 有證明書字號，用它來判斷是否為共同擔保
            if cert_no not in seen_certificates:
                seen_certificates[cert_no] = mortgage
                unique_mortgages.append(mortgage)
            # 如果證明書字號已存在，跳過（共同擔保，不重複計算）
        else:
            # 沒有證明書字號，保留（可能是獨立的抵押權）
            unique_mortgages.append(mortgage)

    # 收集銀行和金額
    bank_dict = {}  # {簡稱: [金額1, 金額2, ...]}

    for mortgage in unique_mortgages:
        bank_name = mortgage.get("權利人", "")
        amount_str = mortgage.get("擔保債權總金額", "")

        # 🔥 模糊比對：只要包含關鍵字就匹配
        simplified_bank = None
        for keyword, short_name in bank_keywords.items():
            if keyword in bank_name:
                simplified_bank = short_name
                break

        # 🔥 如果找不到對照，執行簡化規則
        if not simplified_bank:
            # 判斷機構類型
            if '農會' in bank_name or '漁會' in bank_name or '信用合作社' in bank_name:
                # 農會、漁會、信合社：保留完整名稱
                cleaned_name = bank_name.replace('股份有限公司', '')
                simplified_bank = cleaned_name
            elif '銀行' in bank_name:
                # 一般銀行：移除後綴，保留主要名稱
                cleaned_name = bank_name.replace('股份有限公司', '').replace('商業銀行', '').replace('銀行', '')
                # 如果清理後還有內容，加上「銀行」；否則直接使用原名
                if cleaned_name and len(cleaned_name) >= 2:
                    simplified_bank = cleaned_name + '銀行'
                else:
                    simplified_bank = bank_name.replace('股份有限公司', '')
            else:
                # 其他情況（可能是自然人或其他機構）：移除公司後綴
                simplified_bank = bank_name.replace('股份有限公司', '')
        
        # 提取金額數字
        if amount_str:
            import re
            numbers = re.findall(r'[\d,]+', amount_str)
            if numbers:
                amount = int(numbers[0].replace(',', ''))
                
                if simplified_bank not in bank_dict:
                    bank_dict[simplified_bank] = []
                bank_dict[simplified_bank].append(amount)
    
    # 匯整結果
    if bank_dict:
        # 貸款銀行：去重後列出
        unique_banks = list(bank_dict.keys())
        data_final["貸款銀行"] = "、".join(unique_banks)
        
        # 設定金額：轉換為萬為單位
        bank_totals = {}
        for bank, amounts in bank_dict.items():
            total_yuan = sum(amounts)
            total_wan = total_yuan / 10000
            bank_totals[bank] = total_wan
        
        # 總計（萬）
        grand_total_wan = sum(bank_totals.values())

        # 🔥 格式：先顯示總計，有多筆才列明細
        if len(bank_totals) == 1:
            # 只有一筆，直接顯示總計（加上「萬元正」）
            data_final["設定金額"] = f"{grand_total_wan:,.0f}萬元正"
        else:
            # 多筆：總計 + 明細
            details = "、".join([f"{bank}{amount:,.0f}萬" for bank, amount in bank_totals.items()])
            data_final["設定金額"] = f"{grand_total_wan:,.0f}萬元正"
            data_final["設定金額明細"] = details

def _clean_luz_value(v):
    """謄本標示部的「使用分區」「使用地類別」：只收像分區/用地的短字串。
    11-27 同事：海城段196 被讀成「民國115年01月　公告土地現值：14,00…」(下一行跑進來)→ 當成空白，不要寫進物件資料"""
    v = str(v or "").strip()
    if not v or v == "（空白）":
        return v
    if re.search(r"民國|公告|現值|地價|元/|平方公尺|\d{3}年", v) or len(v) > 20:
        return "（空白）"
    return v


def convert_transcript_to_final_data(transcript_json_path):
    """
    將結構化 JSON 轉換成 data_final.json

    Args:
        transcript_json_path: 結構化 JSON 檔案路徑
    """
    global selected_json_path  # 🔥 加入全域變數宣告

    try:
        update_divider()
        update_message("開始轉換結構化 JSON...")
        
        # 讀取結構化 JSON
        with open(transcript_json_path, 'r', encoding='utf-8') as f:
            transcript_data = json.load(f)
        
        if not transcript_data:
            update_message("[錯誤] 結構化 JSON 為空")
            return

        # 12-16：已建好的案件重跑結構化 → 謄本上有、data.json 沒有的地號自動補進去(以前用謄本建的只寫了第一筆)
        try:
            _added = _sync_lots_from_transcript(transcript_data)
            if _added:
                update_message(f"📝 data.json 補上謄本裡的 {len(_added)} 筆地號：" +
                               "、".join(f"{e.get('section', '')} {e.get('lot_number', '')}" for e in _added))
                with open(os.path.join(PROGRAM_DIR, 'data.json'), 'r', encoding='utf-8') as _f:
                    _dl_now = json.load(_f)
                update_message("📋 data.json 現在" + _lots_summary(_dl_now, limit=50).replace("\n", "\n   "))
                update_message("   → 新補的地號還沒查過附件資料(都市計畫分區…)，要的話重跑一次那幾項")
        except Exception as _e:
            update_message(f"[提示] 檢查 data.json 地號時略過：{_e}")

        # 🔥 先分離土地謄本和建物謄本（支援第一類和第二類）
        land_transcripts = [t for t in transcript_data if "土地謄本" in t.get("謄本類型", "")]
        building_transcripts = [t for t in transcript_data if "建物謄本" in t.get("謄本類型", "")]

        update_message(f"找到 {len(land_transcripts)} 筆土地謄本")
        update_message(f"找到 {len(building_transcripts)} 筆建物謄本")

        # 🔥 從 data.json 讀取縣市資訊（需驗證是否同一物件）
        city_name = None
        city_source = ""
        is_ambiguous = False  # 標記是否為重複區名

        try:
            if os.path.exists('data.json'):
                with open('data.json', 'r', encoding='utf-8') as f:
                    data_list = json.load(f)

                if data_list and len(data_list) > 0:
                    first_data = data_list[0]

                    # 取得 data.json 的地段資訊（用於 fallback 訊息顯示）
                    data_json_section = first_data.get('section', '')
                    data_json_lot = first_data.get('lot_number', '')
                    data_json_city = first_data.get('city', '')

                    # 🔥 比對地段地號（任一筆 data.json × 任一筆謄本相符即驗證通過）
                    # 修正：之前只比對首筆對首筆，順序不同就誤判「不符」
                    import re as _re

                    def _norm_lot(s):
                        """正規化地號：'193' or '0193-0000' or '193-0' → '193-0'"""
                        s = str(s or '').strip().replace('地號', '')
                        try:
                            if '-' in s:
                                a, b = s.split('-', 1)
                                return f"{int(a)}-{int(b)}"
                            if len(s) >= 8:
                                return f"{int(s[:4])}-{int(s[4:])}"
                            return f"{int(s)}-0"
                        except (ValueError, IndexError):
                            return s

                    match_info = None  # (data_section, data_lot)
                    if land_transcripts:
                        for d in data_list:
                            d_section = (d.get('section', '') or '').strip()
                            d_lot_raw = (d.get('lot_number', '') or '').strip()
                            if not (d_section and d_lot_raw):
                                continue
                            d_lot_norm = _norm_lot(d_lot_raw)
                            for t in land_transcripts:
                                t_地號 = t.get("基本資訊", {}).get("地號建號", "")
                                m = _re.search(r'([^\s]+段)\s*(\d+-?\d*)', t_地號)
                                if not m:
                                    continue
                                if d_section == m.group(1) and d_lot_norm == _norm_lot(m.group(2)):
                                    match_info = (d_section, d_lot_raw)
                                    break
                            if match_info:
                                break

                    if match_info:
                        city_name = data_json_city
                        city_source = "data.json（已驗證相符）"
                        update_message(f"  [OK] 驗證通過：data.json 與謄本為同一物件")
                        update_message(f"    地段：{match_info[0]} | 地號：{match_info[1]} | 縣市：{city_name}")
                    elif land_transcripts:
                        update_message(f"  [警告] data.json 與謄本地號不符，不使用 data.json 的縣市")
                        update_message(f"    data.json[0]: {data_json_section} {data_json_lot}")
                        first_t = land_transcripts[0].get("基本資訊", {}).get("地號建號", "")
                        update_message(f"    謄本[0]: {first_t}")
        except Exception as e:
            update_message(f"  [警告] 讀取 data.json 失敗：{e}")

        # 🔥 如果 data.json 驗證失敗，從謄本的「區」推斷縣市
        if not city_name and land_transcripts:
            transcript_地號 = land_transcripts[0].get("基本資訊", {}).get("地號建號", "")

            # 提取行政區
            district = extract_district_from_address(transcript_地號)

            if district:
                city_name, is_ambiguous = get_city_from_district(district)

                if city_name:
                    city_source = f"從謄本推斷（{district}）"
                    if is_ambiguous:
                        city_source += " [警告]可能不準確（重複區名）"
                        update_message(f"  [警告] 從謄本推斷縣市：{city_name}（警告：{district} 存在於多個縣市）")
                    else:
                        update_message(f"  [OK] 從謄本推斷縣市：{city_name}（行政區：{district}）")

        # 🔥 fallback：從 data.json 的 city 欄位取得（即使 section/lot 驗證失敗）
        if not city_name:
            try:
                if os.path.exists('data.json'):
                    with open('data.json', 'r', encoding='utf-8') as f:
                        data_list_fb = json.load(f)
                    if data_list_fb:
                        fallback_city = data_list_fb[0].get('city', '')
                        if fallback_city:
                            city_name = fallback_city
                            city_source = "data.json（未驗證 section/lot，作為 fallback）"
                            update_message(f"  [OK] 使用 data.json city 欄位作為 fallback：{city_name}")
            except Exception:
                pass

        # 🔥 最終預設值（不再硬寫高雄市，改為空字串並警告）
        if not city_name:
            city_name = ""
            city_source = "無法推斷（請手動確認縣市）"
            update_message(f"  [警告] 無法推斷縣市，土地標示將不含縣市前綴")

        update_message(f"  📍 縣市來源：{city_source}")
        
        # 初始化 data_final
        data_final = {
            "物件編號": "",
            "契約編號": "",
            "案名": "",
            "土地標示": "",
            "建物門牌": "",
            "型式": "",
            "用途": "",
            "交易類型": "售件",
            "總價": "",
            "含車位價格": "",
            "租金": "",
            "押金": "二個月",
            "租期": "",
            "整地期": "",
            "調幅": "",
            "管理費": "",
            "格局選項": [],
            "稅賦": {
                "所得稅": "",
                "補充保費": "",
                "營業稅": "",
                "房屋稅": "",
                "地價稅": ""
            },
            "總地坪": "",
            "主建物坪數": "",
            "附屬建物坪數": "",
            "公共設施坪數": "",
            "總建坪": "",
            "建物權利範圍": "",
            "產權建坪": "",
            "建物所有權人清單": [],
            "謄本登記總面積": "",
            "增建面積": "",
            "竣工日期": "",
            "建築結構": "",
            "座向": "",
            "主建物": {},
            "附屬建物": {},
            "公共設施": {},
            "格局": {"房": "", "廳": "", "衛": ""},
            "土地單價": "",
            "建物單價": "",
            "公告現值": "",
            "自用增值稅": "",
            "一般增值稅": "",
            "所有權型態": "",
            "所有權人": "",
            "權利範圍": "",
            "貸款銀行": "",
            "設定金額": "",
            "現況": "",
            "鑰匙": "",
            "車位": {"有無": "", "型式": "", "編號": "", "持分": "", "坪數": ""},
            "電梯": "",
            "管理費": "",
            "面臨道路": "",
            "面寬": "",
            "深度": "",
            "都市土地使用分區": "",
            "建蔽率": "",
            "容積率": "",
            "訴求重點": "",
            "承辦人": "",
            "電話": ""
        }
        
        # === 處理土地謄本 ===
        if land_transcripts:
            # 可能有多筆土地，需要整合地號
            all_land_ids = []
            total_land_area_m2 = 0
            
            # 🔥 新增：收集所有貸款資訊
            all_mortgages = []
            
            for land_data in land_transcripts:
                # 收集地號
                land_id = land_data.get("基本資訊", {}).get("地號建號", "")
                if land_id:
                    all_land_ids.append(land_id)
                
                # 🔥 累加面積（需考慮權利範圍）
                area_str = land_data.get("標示部", {}).get("面積", "")
                if area_str:
                    area_m2 = float(area_str.replace(",", "").replace("平方公尺", ""))
                    
                    # 🔥 取得該筆土地的所有權人權利範圍
                    owners = land_data.get("所有權部", [])
                    for owner in owners:
                        權利範圍 = owner.get("權利範圍", "")
                        
                        if 權利範圍:
                            # 解析權利範圍（例如：10000分之195）
                            分子 = 1
                            分母 = 1
                            
                            import re
                            權利範圍 = 權利範圍.replace("全部", "").strip()
                            match = re.search(r'(\d+)\s*分之\s*(\d+)', 權利範圍)
                            
                            if match:
                                分母 = int(match.group(1))
                                分子 = int(match.group(2))
                            
                            # 🔥 計算實際擁有面積
                            if 分母 > 0:
                                實際面積 = area_m2 * (分子 / 分母)
                                total_land_area_m2 += 實際面積
                                
                                update_message(f"  土地面積: {area_m2:.2f} 平方公尺")
                                update_message(f"  權利範圍: {權利範圍} ({分子}/{分母})")
                                update_message(f"  實際擁有: {實際面積:.2f} 平方公尺")
                        else:
                            # 沒有權利範圍，假設全部
                            total_land_area_m2 += area_m2
                
                # 🔥 收集他項權利（貸款）
                mortgages = land_data.get("他項權利部", [])
                if mortgages:
                    all_mortgages.extend(mortgages)
            
            # 🔥 整合土地標示（依 data.json 順序、簡化地號格式）
            # 例：'高雄市旗津區旗津段 859,887,446地號'（0446-0000→446、0446-0002→446-2）
            if all_land_ids:
                import re as _re

                def _norm_lot(s):
                    """正規化（比對用）：'0446-0000'→'446-0'、'446'→'446-0'"""
                    s = str(s or '').strip().replace('地號', '').replace('建號', '')
                    try:
                        if '-' in s:
                            a, b = s.split('-', 1)
                            return f"{int(a)}-{int(b)}"
                        if len(s) >= 8:
                            return f"{int(s[:4])}-{int(s[4:])}"
                        return f"{int(s)}-0"
                    except (ValueError, IndexError):
                        return s

                def _simplify_lot(s):
                    """簡化（顯示用）：'0446-0000'→'446'、'0446-0002'→'446-2'"""
                    s = str(s or '').strip()
                    try:
                        if '-' in s:
                            a, b = s.split('-', 1)
                            a_int, b_int = int(a), int(b)
                            return f"{a_int}" if b_int == 0 else f"{a_int}-{b_int}"
                        if len(s) >= 8:
                            a_int, b_int = int(s[:4]), int(s[4:])
                            return f"{a_int}" if b_int == 0 else f"{a_int}-{b_int}"
                        return str(int(s))
                    except (ValueError, IndexError):
                        return s

                def _parse_land_id(land_id):
                    """'旗津區旗津段 0446-0000地號' → ('旗津區', '旗津段', '0446-0000')"""
                    m = _re.search(r'([^\s]+(?:區|鄉|鎮|市))([^\s]+段)\s*(\d+-?\d*)', land_id)
                    if not m:
                        return (None, None, None)
                    # 12-14：電傳謄本的地號前面已經有縣市(「高雄市OO區OO段…」)，再加 city_name 會變
                    # 「高雄市高雄市鳥松區…」→ 物件編輯器對不上都市計畫資料，分區/建蔽/容積帶不進去
                    return (data_editor.strip_county(m.group(1)), m.group(2), m.group(3))

                # 讀取 data.json 順序
                data_order_keys = []
                try:
                    if os.path.exists('data.json'):
                        with open('data.json', 'r', encoding='utf-8') as _f:
                            _dl = json.load(_f)
                        for _d in _dl:
                            _a = (_d.get('area', '') or '').strip()
                            _s = (_d.get('section', '') or '').strip()
                            _l = _norm_lot(_d.get('lot_number', ''))
                            if _a and _s and _l:
                                data_order_keys.append((_a, _s, _l))
                except Exception:
                    pass

                # 依 data.json 順序排序；data.json 沒有的附在後面、照地號由小到大
                # (12-16 使用者：「101-1,105,120,101-3,110-1,110」→ 原本照謄本處理順序，看起來亂)
                def _lot_num(l):
                    try:
                        a, b = _norm_lot(l).split('-', 1)
                        return (int(a), int(b))
                    except (ValueError, AttributeError):
                        return (10 ** 9, 0)

                def _sort_key(land_id):
                    a, s, l = _parse_land_id(land_id)
                    if a and s and l:
                        k = (a, s, _norm_lot(l))
                        if k in data_order_keys:
                            return (data_order_keys.index(k), 0, 0)
                        return (len(data_order_keys),) + _lot_num(l)
                    return (len(data_order_keys) + 1, 0, 0)

                ordered = sorted(all_land_ids, key=_sort_key)

                # 組合輸出
                first_a, first_s, _ = _parse_land_id(ordered[0])
                if first_a and first_s:
                    lots = []
                    for lid in ordered:
                        _, _, l = _parse_land_id(lid)
                        if l:
                            lots.append(_simplify_lot(l))
                    data_final["土地標示"] = f"{city_name}{first_a}{first_s} {','.join(lots)}地號"
                else:
                    # 無法解析，保留原始字串
                    data_final["土地標示"] = f"{city_name}{data_editor.strip_county(ordered[0])}"

            # 🔥 土地標示仍為空 → 改用 data.json(案件根源)組。
            #    常見於：段名含造字(例「厦莊段」的「厦」)被PDF字型丟掉→謄本地號建號抽不到→前面組不出來。
            #    data.json 的 area/section/lot 是查詢時就存好的，永遠正確，拿它當權威來源。
            if not data_final.get("土地標示"):
                try:
                    def _simp_lot_dj(s):
                        s = str(s or '').strip().replace('地號', '').replace('建號', '')
                        try:
                            if '-' in s:
                                _a, _b = s.split('-', 1)
                                _a, _b = int(_a), int(_b)
                                return f"{_a}" if _b == 0 else f"{_a}-{_b}"
                            if len(s) >= 8:
                                _a, _b = int(s[:4]), int(s[4:])
                                return f"{_a}" if _b == 0 else f"{_a}-{_b}"
                            return str(int(s))
                        except Exception:
                            return s
                    if os.path.exists('data.json'):
                        with open('data.json', 'r', encoding='utf-8') as _f:
                            _dl = json.load(_f)
                        from collections import OrderedDict as _OD
                        _groups = _OD()
                        for _d in (_dl if isinstance(_dl, list) else []):
                            _a = (_d.get('area', '') or '').strip()
                            _s = (_d.get('section', '') or '').strip()
                            _l = (_d.get('lot_number', '') or '').strip()
                            if _a and _s and _l:
                                _groups.setdefault((_a, _s), []).append(_simp_lot_dj(_l))
                        if _groups:
                            (_ga, _gs), _glots = next(iter(_groups.items()))
                            data_final["土地標示"] = f"{city_name}{_ga}{_gs} {','.join(_glots)}地號"
                            update_message(f"  [土地標示] 謄本段名造字抽不到，改用 data.json 組：{data_final['土地標示']}")
                except Exception as _e:
                    update_message(f"  [土地標示] 由 data.json 組失敗：{_e}")

            # 🔥 總地坪（已考慮權利範圍）
            if total_land_area_m2 > 0:
                total_land_ping = total_land_area_m2 * 0.3025
                data_final["總地坪"] = f"{total_land_ping:.2f}"
                update_message(f"  總實際面積: {total_land_area_m2:.2f} 平方公尺")
                update_message(f"  總地坪: {total_land_ping:.2f} 坪")
            
            # 取第一筆土地的其他資訊
            land_data = land_transcripts[0]
            
            # 公告現值
            land_value = land_data.get("標示部", {}).get("公告土地現值", "")
            if "元/平方公尺" in land_value:
                value = land_value.split("元/平方公尺")[0].split()[-1]
                data_final["公告現值"] = value.replace(",", "")
            
            # 🔥 非都市土地使用地類別
            使用分區 = _clean_luz_value(land_data.get("標示部", {}).get("使用分區", ""))
            使用地類別 = _clean_luz_value(land_data.get("標示部", {}).get("使用地類別", ""))
            
            # 檢查是否為都市土地（兩者都是「（空白）」）
            if 使用分區 == "（空白）" and 使用地類別 == "（空白）":
                # 都市土地，不填入
                data_final["非都市土地使用地類別"] = ""
                update_message("  土地類別: 都市土地")
            else:
                # 非都市土地，組合兩個欄位
                parts = []
                if 使用分區 and 使用分區 != "（空白）":
                    parts.append(使用分區)
                if 使用地類別 and 使用地類別 != "（空白）":
                    parts.append(使用地類別)
                
                if parts:
                    data_final["非都市土地使用地類別"] = " / ".join(parts)
                    update_message(f"  土地類別: 非都市土地 - {data_final['非都市土地使用地類別']}")
                else:
                    data_final["非都市土地使用地類別"] = ""

            # 所有權人資訊
            owners = land_data.get("所有權部", [])
            if owners:
                owner = owners[0]
                data_final["所有權人"] = owner.get("所有權人", "")
                data_final["權利範圍"] = owner.get("權利範圍", "")
            
            # 🔥 處理貸款資訊（優先使用土地他項）
            process_mortgage_data(all_mortgages, data_final)

        # === 處理建物謄本（多建號時：樓層加建號註記、門牌串接、總坪數加總）===
        if building_transcripts:
            import re as _re_b

            def _simplify_bld_id(full_id):
                """從 '新興區新興段四小段 03330-000建號' 提取 '3330' 或 '3330-1'"""
                m = _re_b.search(r'(\d+)-(\d+)\s*建號', full_id)
                if m:
                    a, b = int(m.group(1)), int(m.group(2))
                    return f"{a}" if b == 0 else f"{a}-{b}"
                m2 = _re_b.search(r'(\d+)', full_id)
                return str(int(m2.group(1))) if m2 else full_id

            def _split_address(addr):
                """把門牌切成 (路名前綴, 門牌號碼)。
                以最後一個「段/弄/巷/路/街/大道」標記為分界。
                例：'高雄市三民區建國路1號' → ('高雄市三民區建國路', '1號')
                    '高雄市三民區建國路1段100號5樓' → ('高雄市三民區建國路1段', '100號5樓')
                """
                best_end = -1
                for marker in ['段', '弄', '巷', '大道', '路', '街']:
                    idx = addr.rfind(marker)
                    if idx >= 0:
                        end = idx + len(marker)
                        if end > best_end:
                            best_end = end
                if best_end > 0:
                    return addr[:best_end], addr[best_end:]
                return addr, ""

            def _consolidate_addresses(addresses):
                """合併共同前綴的門牌：['建國路1號', '建國路3號'] → '建國路1號、3號'"""
                if not addresses:
                    return ""
                if len(addresses) == 1:
                    return addresses[0]
                groups = []  # [(prefix, [numparts])]，保留出現順序
                for addr in addresses:
                    prefix, numpart = _split_address(addr)
                    for grp in groups:
                        if grp[0] == prefix:
                            if numpart and numpart not in grp[1]:
                                grp[1].append(numpart)
                            break
                    else:
                        groups.append((prefix, [numpart] if numpart else []))
                parts = []
                for prefix, numparts in groups:
                    if not numparts:
                        parts.append(prefix)
                    elif len(numparts) == 1:
                        parts.append(prefix + numparts[0])
                    else:
                        parts.append(prefix + "、".join(numparts))
                return "｜".join(parts)

            multi_bld = len(building_transcripts) > 1
            # 同門牌好幾個建號(例：內埔鄉永田路7號 建號281住家＋282廠房)→門牌分不出來，改用「建號281」當標籤，
            # 否則「一層(7號)」兩棟同名互相蓋掉，少一層面積
            _door_cnt = {}
            for _bd in building_transcripts:
                _md = _re_b.search(r"[0-9]+(?:之[0-9]+)?號", unicodedata.normalize("NFKC", (_bd.get("標示部", {}) or {}).get("建物門牌", "") or ""))
                if _md:
                    _door_cnt[_md.group(0)] = _door_cnt.get(_md.group(0), 0) + 1

            all_addresses = []
            total_registered_area = 0.0
            floor_data = {}
            main_building_total = 0.0
            附屬建物明細 = {}
            附屬總坪數 = 0.0
            共有部分明細 = {}
            公設總坪數 = 0.0
            parking_numbers = []
            parking_items = []      # 車位明細(編號/持分/坪數)，parking_info 解析

            for building_data in building_transcripts:
                building_id_full = building_data.get("基本資訊", {}).get("地號建號", "")
                bld_num = _simplify_bld_id(building_id_full)
                標示部 = building_data.get("標示部", {}) or {}
                # 兩棟以上：樓層、附屬建物依門牌分(130號)，沒有門牌才用建號
                _m_door = _re_b.search(r"[0-9]+(?:之[0-9]+)?號", unicodedata.normalize("NFKC", 標示部.get("建物門牌", "") or ""))
                bld_tag = ((_m_door.group(0) if _door_cnt.get(_m_door.group(0), 0) < 2 else f"建號{bld_num}")
                           if _m_door else bld_num)

                # === 建物門牌 ===
                address = 標示部.get("建物門牌", "")
                if address:
                    district = ""
                    for suffix in ["區", "鄉", "鎮", "市"]:
                        if suffix in building_id_full:
                            district = building_id_full.split(suffix)[0] + suffix
                            break
                    # 🔥 district 可能已含縣市前綴（例如「高雄市鼓山區」），
                    #    組合前先去掉，避免變成「高雄市高雄市鼓山區…」重複縣市
                    if city_name and district.startswith(city_name):
                        district = district[len(city_name):]
                    full_addr = f"{city_name}{district}{address}" if (district and city_name) else address
                    if full_addr and full_addr not in all_addresses:
                        all_addresses.append(full_addr)

                # === 謄本登記總面積（加總所有建物）===
                registered_total = 標示部.get("總面積", "")
                if registered_total:
                    try:
                        area_m2 = float(registered_total.replace(",", "").replace("平方公尺", ""))
                        total_registered_area += area_m2 * 0.3025
                    except (ValueError, TypeError):
                        pass

                # === 主建物各層 ===
                for i in range(20):
                    floor_key = "層次" if i == 0 else f"層次{i}"
                    area_key = "層次面積" if i == 0 else f"層次面積{i}"
                    floor_name = 標示部.get(floor_key, "")
                    floor_area = 標示部.get(area_key, "")
                    if floor_name and floor_area:
                        try:
                            area_m2 = float(floor_area.replace(",", "").replace("平方公尺", ""))
                            area_ping = area_m2 * 0.3025
                            key = f"{floor_name}({bld_tag})" if multi_bld else floor_name
                            floor_data[key] = f"{area_ping:.2f}"
                            main_building_total += area_ping
                        except (ValueError, TypeError):
                            pass

                # === 附屬建物 ===
                for i in range(20):
                    type_key = "附屬建物用途" if i == 0 else f"附屬建物用途{i}"
                    area_key = "附屬建物面積" if i == 0 else f"附屬建物面積{i}"
                    附屬類型 = 標示部.get(type_key, "")
                    附屬面積 = 標示部.get(area_key, "")
                    if 附屬類型 and 附屬面積:
                        try:
                            area_m2 = float(附屬面積.replace(",", "").replace("平方公尺", ""))
                            area_ping = area_m2 * 0.3025
                            key = f"{附屬類型}({bld_tag})" if multi_bld else 附屬類型
                            附屬建物明細[key] = f"{area_ping:.2f}"
                            附屬總坪數 += area_ping
                        except (ValueError, TypeError):
                            pass

                # === 公共設施 ===
                for i in range(20):
                    building_key = "共有部分建號" if i == 0 else f"共有部分建號{i}"
                    area_key = "共有部分面積" if i == 0 else f"共有部分面積{i}"
                    range_key = "權利範圍" if i == 0 else f"權利範圍{i}"
                    共有建號 = 標示部.get(building_key, "")
                    共有面積 = 標示部.get(area_key, "")
                    權利範圍 = 標示部.get(range_key, "")
                    if 共有面積 and 權利範圍:
                        try:
                            area_m2 = float(共有面積.replace(",", "").replace("平方公尺", ""))
                            ratio = 1.0
                            if "分之" in 權利範圍:
                                parts = 權利範圍.replace("分之", "/").split("/")
                                if len(parts) == 2:
                                    try:
                                        ratio = int(parts[1]) / int(parts[0])
                                    except Exception:
                                        pass
                            公設坪數 = area_m2 * ratio * 0.3025
                            base_key = 共有建號 if 共有建號 else "公共設施"
                            key = f"{base_key}({bld_tag}持分)" if multi_bld else base_key
                            共有部分明細[key] = {
                                "面積": f"{公設坪數:.2f}",
                                "權利範圍": 權利範圍
                            }
                            公設總坪數 += 公設坪數
                        except (ValueError, TypeError):
                            pass

                # === 停車位編號 ===
                # 🔥 相容兩種鍵名格式：電傳「含停車位編號」「含停車位編號1」；
                #    電子謄本「含停車位編號」「含停車位編號_1_1」「含停車位編號_1_2」。
                #    另車位編號常為全形數字（００２），需先轉半形才抓得到。
                #    電子謄本常寫「地下三層3A ,權利範圍：100000分之280」(中文開頭，舊寫法抓不到)
                #    → 交給 parking_info：編號轉成 B3-3A、算車位坪數(共有部分面積×車位權利範圍)
                import parking_info as _PK
                for _p in _PK.parse_bld(標示部):
                    if _p["編號"] not in parking_numbers:
                        parking_numbers.append(_p["編號"])
                        parking_items.append(_p)
                        update_message(f"  找到停車位：{_p['編號']}"
                                       + (f"，持分 {_p['持分']}" if _p["持分"] else "")
                                       + (f"，約 {_p['坪數']:.2f} 坪" if _p["坪數"] else "") + f"（建號 {bld_num}）")

            # 元資料（取第一筆建物）：竣工日期、建築結構、地上層數
            primary_building = building_transcripts[0]
            primary_標示部 = primary_building.get("標示部", {}) or {}
            data_final["竣工日期"] = primary_標示部.get("建築完成日期", "")
            _done = [(_simplify_bld_id(b.get("基本資訊", {}).get("地號建號", "")), (b.get("標示部", {}) or {}).get("建築完成日期", ""))
                     for b in building_transcripts]
            if len({d for _n, d in _done if d}) > 1:
                update_message("  [注意] 這幾棟竣工日期不同（"
                               + "、".join(f"建號{n} {d}" for n, d in _done if d)
                               + "），物調表先帶第一棟，請在編輯器確認")
            data_final["建築結構"] = primary_標示部.get("主要建材", "")
            層數 = primary_標示部.get("層數", "")
            if 層數:
                m = _re_b.search(r'(\d+)', 層數)
                if m:
                    data_final["地上層數"] = str(int(m.group(1)))
            data_final["地下層數"] = ""

            # 寫入彙整後的資料（門牌合併共同前綴）
            data_final["建物門牌"] = _consolidate_addresses(all_addresses)
            if all_addresses:
                update_message(f"  建物門牌: {data_final['建物門牌']}")
            if total_registered_area:
                data_final["謄本登記總面積"] = f"{total_registered_area:.2f}"
            data_final["主建物"] = floor_data
            data_final["主建物坪數"] = f"{main_building_total:.2f}"
            data_final["附屬建物"] = 附屬建物明細
            data_final["附屬建物坪數"] = f"{附屬總坪數:.2f}"
            data_final["公共設施"] = 共有部分明細
            data_final["公共設施坪數"] = f"{公設總坪數:.2f}"
            data_final["總建坪"] = f"{main_building_total + 附屬總坪數 + 公設總坪數:.2f}"

            # === B1：建物持分 → 產權建坪 ===
            # 主建物/附屬坪數維持「登記全棟」；另計賣方持分後的產權建坪，
            # 並保留全部建物所有權人清單，供編輯器選賣方、換算產權坪。
            import re as _reB1
            _bld_owners = []
            for _o in (primary_building.get("所有權部", []) or []):
                if not isinstance(_o, dict):
                    continue
                _nm = _o.get("所有權人", "") or _o.get("姓名", "")
                _rng = (_o.get("權利範圍", "") or "").strip()
                _ratio = 1.0
                _mm = _reB1.search(r"(\d+)\s*分之\s*(\d+)", _rng.replace("全部", ""))
                if _mm and int(_mm.group(1)) > 0:
                    _ratio = int(_mm.group(2)) / int(_mm.group(1))
                if _nm or _rng:
                    _bld_owners.append({
                        "所有權人": _nm,
                        "權利範圍": _rng if _rng else "全部",
                        "ratio": round(_ratio, 6),
                        "百分比": f"{_ratio*100:.2f}%",
                    })
            _total_bld_ping = main_building_total + 附屬總坪數 + 公設總坪數
            data_final["建物所有權人清單"] = _bld_owners
            _is_shared = (len(_bld_owners) > 1) or (len(_bld_owners) == 1 and _bld_owners[0]["ratio"] < 0.9999)
            if _is_shared and _bld_owners:
                _seller = _bld_owners[0]
                data_final["建物權利範圍"] = f"{_seller['所有權人']} {_seller['權利範圍']}（{_seller['百分比']}）"
                data_final["產權建坪"] = f"{_total_bld_ping * _seller['ratio']:.2f}"
                update_message(f"  [注意] 建物為持分共有（{len(_bld_owners)} 人）；總建坪維持登記全棟 {_total_bld_ping:.2f} 坪")
                for _o in _bld_owners:
                    update_message(f"     - {_o['所有權人']}：{_o['權利範圍']}（{_o['百分比']}）")
                update_message(f"  預設賣方＝{_seller['所有權人']}，產權建坪 {data_final['產權建坪']} 坪（可在編輯器改選賣方）")
            else:
                data_final["建物權利範圍"] = (_bld_owners[0]["權利範圍"] if _bld_owners else "全部")
                data_final["產權建坪"] = f"{_total_bld_ping:.2f}"

            if parking_numbers:
                _nos, _shares, _ping = _PK.summary(parking_items)
                data_final["車位"]["編號"] = _nos
                data_final["車位"]["持分"] = _shares
                data_final["車位"]["坪數"] = _ping
                if not data_final["車位"]["有無"]:
                    data_final["車位"]["有無"] = "有，公設內"
                update_message(f"  車位（共 {len(parking_numbers)} 筆）: {_nos}" + (f"，車位坪數約 {_ping} 坪（含在公設內）" if _ping else ""))

            if multi_bld:
                update_message(f"  [建物彙整] 共 {len(building_transcripts)} 筆建號，樓層/附屬已加上建號註記")

        # 🔥 如果土地謄本沒有貸款資訊，才使用建物他項（用第一個有貸款的建物）
        if not data_final.get("貸款銀行") and building_transcripts:
            for _bld in building_transcripts:
                building_mortgages = _bld.get("他項權利部", [])
                if building_mortgages:
                    process_mortgage_data(building_mortgages, data_final)
                    break

        # 儲存 data_final.json
        data_final_path = get_data_final_path()

        # 🔥 保留使用者輸入欄位：在覆寫前，從既有 data_final.json 把「非系統計算欄位」抓回來
        # 系統計算欄位（每次轉換都會被新值覆蓋）：
        SYSTEM_COMPUTED_FIELDS = {
            "土地標示", "建物門牌",
            "主建物", "主建物坪數",
            "附屬建物", "附屬建物坪數",
            "公共設施", "公共設施坪數",
            "總地坪", "總建坪", "謄本登記總面積",
            "公告現值",
            "地上層數", "地下層數",
            "車位", "所有權人", "權利範圍",
            "建築結構", "竣工日期",
            "非都市土地使用地類別",
            "設定金額", "設定金額明細", "貸款銀行",
        }
        try:
            if os.path.exists(data_final_path):
                with open(data_final_path, 'r', encoding='utf-8') as f:
                    existing_data = json.load(f)
                preserved_count = 0
                for k, v in existing_data.items():
                    if k not in SYSTEM_COMPUTED_FIELDS:
                        # 使用者輸入欄位 → 保留既有值
                        data_final[k] = v
                        preserved_count += 1
                if preserved_count > 0:
                    update_message(f"[OK] 保留了 {preserved_count} 個使用者輸入欄位")
        except Exception as _merge_err:
            update_message(f"[警告] 讀取既有 data_final.json 失敗：{_merge_err}（將直接覆寫）")

        with open(data_final_path, 'w', encoding='utf-8') as f:
            json.dump(data_final, f, ensure_ascii=False, indent=2)

        update_message(f"[完成] 已成功轉換並儲存到 {data_final_path}")

        # 🔥 更新 selected_json_path 全域變數並儲存到設定檔
        selected_json_path = transcript_json_path

        # 🔥 儲存到設定檔，以便下次啟動時記住（不顯示單獨的彈窗）
        try:
            config = load_config() or {}
            config['selected_json_path'] = transcript_json_path
            save_config(config, show_message=False)  # 🔥 不顯示單獨的「配置已保存」彈窗
            update_message(f"[OK] 已更新並儲存當前選擇的JSON檔案：{os.path.basename(transcript_json_path)}")
        except Exception as e:
            update_message(f"[警告] 儲存設定檔失敗：{e}")

        update_divider()
        update_message("[資訊] 建物面積分析：")
        update_message(f"  • 主建物: {data_final['主建物坪數']} 坪")
        update_message(f"  • 附屬建物: {data_final['附屬建物坪數']} 坪")
        update_message(f"  • 公共設施: {data_final['公共設施坪數']} 坪")
        update_message(f"  • 實際總建坪: {data_final['總建坪']} 坪")
        update_message(f"  • 謄本登記總面積: {data_final['謄本登記總面積']} 坪（參考）")
        update_divider()
        update_message("📋 已提取的基本資訊：")
        update_message(f"  • 土地標示: {data_final['土地標示']}")
        update_message(f"  • 建物門牌: {data_final['建物門牌']}")
        update_message(f"  • 總地坪: {data_final['總地坪']} 坪")
        update_message(f"  • 所有權人: {data_final['所有權人']}")
        update_message(f"  • 貸款銀行: {data_final['貸款銀行']}")
        update_divider()
        
    except Exception as e:
        update_message(f"[錯誤] 轉換失敗: {e}")
        import traceback
        update_message(traceback.format_exc())

def toggle_continuous_mode():
    """切換連續模式"""
    if continuous_mode_active:
        stop_continuous_mode()
        return
    if is_running:
        update_message("有程式正在運行中，請結束後再開連續模式")
        return
    # 新版：案件附件(背景逐項跑、看資料夾判斷有沒有、全國土地使用分區最後單獨跑)；謄本/土增稅那段走舊版
    try:
        import case_attach
        return case_attach.open_window(root,                            # 舊版連續模式按鈕已拿掉(使用者 10-26)
                                on_line=update_message,          # 每項的過程提示也顯示在訊息欄
                                tax_check=_structured_problem,   # 土增稅前跟按鈕一樣檢查結構化是不是這個案件
                                json_path=lambda: selected_json_path,
                                on_item=_cf_attach_item,          # 12-16 都市計畫/土增稅好了 → 開著的物件編輯器馬上帶入
                                on_finish=_cf_attach_finished)    # 12-10 帶到下一步；12-16 縮小/在做別的 → 先通知
    except Exception as e:
        update_message(f"[錯誤] 無法開啟連續模式：{e}")
        start_continuous_mode()

def _copy_trans_to_case_folder(trans_path):
    """把結構化 JSON 複製到當前 data.json 對應案件的 4.其他相關/。

    回傳：成功時 → 案件資料夾內的新路徑；失敗或無 data.json → None
    """
    try:
        data_json_path = get_data_json_path()
        if not os.path.exists(data_json_path):
            return None
        with open(data_json_path, 'r', encoding='utf-8') as f:
            data_list = json.load(f)
        if not data_list:
            return None
        first = data_list[0]
        area = first.get('area', '')
        section = first.get('section', '')
        lot_number = first.get('lot_number', '')
        if not (area and section and lot_number):
            return None
        other = _trans_other_case(trans_path)
        if other:                       # 別的地號的謄本(例：電傳查別的案件)不放進這個案件資料夾
            update_message(f"  [提醒] 這份結構化資料是「{other}」的，不是目前案件，沒有複製到案件資料夾")
            return None
        folder_name = f"{area}{section}-{lot_number}"
        case_other_dir = get_work_folder(os.path.join(folder_name, "4.其他相關"))
        os.makedirs(case_other_dir, exist_ok=True)
        import shutil
        dst = os.path.join(case_other_dir, os.path.basename(trans_path))
        # 如果同名檔已存在且內容相同就跳過（避免重複複製）
        if os.path.exists(dst) and os.path.getsize(dst) == os.path.getsize(trans_path):
            return dst
        shutil.copy2(trans_path, dst)
        return dst
    except Exception:
        return None


def handle_read_json_function():
    """處理讀取結構化JSON功能"""
    global selected_json_path, json_dir, continuous_mode_active

    update_message("執行讀取結構化JSON功能...")

    try:
        # 🔥 修正：使用絕對路徑指向 output 目錄
        if getattr(sys, 'frozen', False):
            # 打包環境：使用執行檔所在目錄
            base_dir = os.path.dirname(sys.executable)
        else:
            # 開發環境：使用腳本所在目錄
            base_dir = os.path.dirname(os.path.abspath(__file__))

        output_dir = os.path.join(base_dir, "output")
        latest_json = None
        latest_time = 0
        
        if os.path.exists(output_dir):
            for file in os.listdir(output_dir):
                if file.endswith('.json'):
                    file_path = os.path.join(output_dir, file)
                    file_time = os.path.getmtime(file_path)
                    if file_time > latest_time:
                        latest_time = file_time
                        latest_json = file_path
        
        if latest_json:
            # 顯示檔案資訊
            file_name = os.path.basename(latest_json)
            file_time = time.strftime('%Y-%m-%d %H:%M:%S', time.localtime(latest_time))
            file_size = os.path.getsize(latest_json)
            
            update_message(f"找到最新結構化JSON檔案：")
            update_message(f"  檔案名稱：{file_name}")
            update_message(f"  修改時間：{file_time}")
            update_message(f"  檔案大小：{file_size} bytes")
            
            # 讀取並顯示基本資訊
            try:
                with open(latest_json, 'r', encoding='utf-8') as f:
                    data = json.load(f)
                
                if isinstance(data, list) and data:
                    first_record = data[0]
                    if "基本資訊" in first_record:
                        lot_info = first_record["基本資訊"].get("地號建號", "")
                        update_message(f"  地號資訊：{lot_info}")
                    update_message(f"  記錄筆數：{len(data)}")
            except Exception as e:
                update_message(f"讀取檔案內容時發生錯誤：{e}")
            
            # 自動確認使用這個檔案（連續模式中）
            if continuous_mode_active:
                update_message("連續模式中，自動使用此檔案")

                # 🔥 NEW：把 trans 複製一份到案件資料夾 4.其他相關/（之後載入案件時找得到）
                _copied = _copy_trans_to_case_folder(latest_json)
                if _copied:
                    update_message(f"  [備份] 已複製 trans 到案件資料夾：{os.path.basename(_copied)}")
                    selected_json_path = _copied  # 指向案件內的副本，重啟後 fallback 也找得到
                else:
                    selected_json_path = latest_json
                json_dir = os.path.dirname(latest_json)

                # 更新設定
                try:
                    cfg = load_config()
                except Exception:
                    cfg = {}
                cfg["json_dir"] = json_dir
                cfg["selected_json"] = selected_json_path
                try:
                    save_config(cfg, show_message=False)  # 🔥 不顯示訊息
                except Exception:
                    pass

                # 更新狀態列顯示
                update_json_status_display()
                update_message("結構化JSON檔案已成功載入")

                # 🔥 自動轉換為物件調查表資料（與手動載入流程一致）
                update_divider()
                update_message("正在自動轉換為物件調查表資料...")
                convert_transcript_to_final_data(latest_json)
                update_divider()

                # 🔥 連續模式中檢查並提示修復 data.json 與謄本資料順序（傳入選擇的文件）
                update_message("正在檢查 data.json 與謄本資料的順序一致性...")
                is_consistent, warning, data_info, transcript_info, is_order_issue = check_data_consistency(transcript_file=latest_json)

                if not is_consistent and data_info and transcript_info:
                    update_message("")
                    update_divider()
                    update_message("【發現順序不一致】")
                    update_message(f"  data.json 第一筆：{data_info['area']}{data_info['section']} {data_info['lot_number']}")
                    update_message(f"  謄本第一筆：{transcript_info['area']}{transcript_info['section']} {transcript_info['lot_number']}")
                    update_message("")
                    update_message("💡 建議：以 data.json 為準，調整謄本結構化 JSON 的順序")
                    update_message("")
                    update_message("將在 10 秒後自動調整謄本結構化 JSON 順序...")
                    update_message("如需調整 data.json，請立即按 Ctrl+C 中斷程式")
                    update_divider()
                    update_message("")

                    # 倒數計時 10 秒
                    for i in range(10, 0, -1):
                        update_message(f"倒數 {i} 秒...")
                        root.update()
                        time.sleep(1)

                    # 自動執行修復（調整謄本結構化 JSON）
                    update_message("")
                    update_message("開始調整謄本結構化 JSON 順序...")
                    success, message = fix_transcript_json_order(data_info, transcript_info)
                    if success:
                        update_message(f"[完成] {message}")
                    else:
                        update_message(f"[警告] 修復失敗：{message}")
                elif is_consistent:
                    update_message("✓ data.json 與謄本資料順序一致")
                elif warning:
                    update_message(f"[提示] {warning}")
            else:
                # 非連續模式時詢問使用者
                prompt_text = (
                    f"是否載入此結構化 JSON 檔案？\n\n"
                    f"{file_name}\n{file_time}"
                    f"<HR>"
                    f"• 是（Y）：此 JSON 對應目前 data.json 的地號\n"
                    f"           → 載入後可接著做後續查詢/估算\n\n"
                    f"• 否（N）：只是單獨處理 PDF（與 data.json 無關）\n"
                    f"           → 不需載入"
                )
                # 12-04 使用者：剛轉好、內容就是目前這件 → 不問直接載入(畫面被蓋住時問題看不到，流程會卡住)，
                #   但要有過場訊息；對不上、或不是剛轉的舊檔，才照舊問
                _mine = _trans_is_this_case(latest_json) and latest_time >= time.time() - 900
                if _mine:
                    update_message(f"✓ 謄本轉好了，是目前這件的 → 自動載入：{file_name}")
                    _flash_notice("✓ 謄本轉好了", "是目前這件的謄本，\n自動載入、接著往下做…")
                    result = True
                else:
                    result = show_large_yesno("確認", prompt_text)
                if result:
                    # 🔥 NEW：使用者點「是」→ 把 trans 複製一份到案件資料夾 4.其他相關/
                    _copied = _copy_trans_to_case_folder(latest_json)
                    if _copied:
                        update_message(f"  [備份] 已複製 trans 到案件資料夾：{os.path.basename(_copied)}")
                        selected_json_path = _copied  # 指向案件內的副本
                    else:
                        selected_json_path = latest_json
                    json_dir = os.path.dirname(latest_json)

                    # 同步儲存到 config（與手動載入一致）
                    try:
                        cfg = load_config() or {}
                    except Exception:
                        cfg = {}
                    cfg["json_dir"] = json_dir
                    cfg["selected_json"] = selected_json_path
                    try:
                        save_config(cfg, show_message=False)
                    except Exception:
                        pass

                    update_json_status_display()
                    update_message("結構化JSON檔案已成功載入")

                    # 🔥 帶入時自動依 data.json 順序重排（不彈窗）
                    # 注意：不能依「一致性檢查」決定是否重排，因為一致性只看第一筆土地，
                    #       無法偵測「建物排在土地之前」這種需要重排的情況。
                    #       直接呼叫 fix，fix 內部會判斷需不需要實際寫檔。
                    try:
                        _ic, _wm, _di, _ti, _io = check_data_consistency(transcript_file=latest_json)
                        if _di and _ti and (_ic or _io):
                            _ok, _msg = fix_transcript_json_order(_di, _ti)
                            if _ok and "無需調整" not in _msg:
                                # 真的重排了才顯示
                                update_message(f"[OK] {_msg}")
                                update_json_status_display()
                            elif not _ok:
                                update_message(f"[警告] 自動重排失敗：{_msg}")
                            # 「無需調整」→ 靜默，不顯示
                        elif _di and _ti and not _ic and not _io:
                            update_message("[警告] data.json 與謄本完全不同地段（可能是不同案件），不會自動重排")
                    except Exception as _e:
                        update_message(f"[警告] 一致性檢查失敗: {_e}")

                    # 🔥 跳出勾選對話框讓使用者選擇要載入的記錄與所有權人，再轉換物調資料
                    update_divider()
                    update_message("請於勾選視窗選擇要載入的記錄...")
                    _ok2, _msg2 = _apply_filter_and_convert(latest_json)
                    if _ok2:
                        update_divider()
                        update_message("[完成] JSON 已載入並轉換完成")
                        update_message("   • 可執行「土地增值稅」程式計算稅額")
                        update_message("   • 可點擊「編輯物件資料」補充其他資訊")
                        update_divider()
                        root.after(1000, _cf_next_after_struct)   # 12-10 接著帶到附件查詢
                        # 🔥 流程結尾統一刷新狀態列（保險：避免重排/全選/過濾各分支漏更新）
                        try:
                            update_json_status_display()
                        except Exception:
                            pass
                    else:
                        update_message(f"[取消] {_msg2}")
                else:
                    update_message("使用者取消載入結構化JSON檔案")
        else:
            update_message("在output目錄中未找到結構化JSON檔案")
            if not continuous_mode_active:
                # 非連續模式時提供手動選擇
                choose_json_file()
    
    except Exception as e:
        update_message(f"讀取結構化JSON功能執行時發生錯誤：{e}")
    
    # 連續模式中需要觸發下一個腳本
    if continuous_mode_active:
        # 模擬子程序結束，觸發下一個腳本
        root.after(2000, schedule_next_script)  # 2秒後執行下一個

def _trans_is_this_case(path):
    """結構化 JSON 確定是目前案件的(地段地號對得上，順序不同也算) → True；判斷不了或不是 → False"""
    try:
        ok, _w, d, t, order = check_data_consistency(transcript_file=path)
        return bool(d and t and (ok or order))
    except Exception:
        return False


def _flash_notice(title, text, ms=2500):
    """過場訊息：主程式拉到前面＋螢幕中間一張小卡，幾秒後自己消失(不用按)"""
    try:
        if root.state() == "iconic":
            root.deiconify()
        root.lift()
        w = tk.Toplevel(root)
        w.overrideredirect(True)
        w.attributes("-topmost", True)
        f = tk.Frame(w, bg="#55B092", padx=3, pady=3)
        f.pack(fill="both", expand=True)
        inner = tk.Frame(f, bg="white", padx=34, pady=22)
        inner.pack(fill="both", expand=True)
        tk.Label(inner, text=title, bg="white", fg="#2E7D5B", font=("Microsoft JhengHei UI", 20, "bold")).pack()
        tk.Label(inner, text=text, bg="white", fg="#333333", font=("Microsoft JhengHei UI", 15),
                 justify="center").pack(pady=(10, 0))
        w.update_idletasks()
        x = (w.winfo_screenwidth() - w.winfo_reqwidth()) // 2
        y = (w.winfo_screenheight() - w.winfo_reqheight()) // 3
        w.geometry(f"+{x}+{y}")
        w.update()
        w.after(ms, lambda: w.winfo_exists() and w.destroy())
    except Exception:
        pass


def _trans_other_case(path):
    """結構化 JSON 是別的案件的 → 回那個案件名(例：左營區果貿段17)；是這個案件或判斷不了 → 回 \"\""""
    try:
        ok, _w, d, t, order = check_data_consistency(path)
        if d and t and not ok and not order:
            return f"{t.get('area', '')}{t.get('section', '')}{_short_lot(t.get('lot_number', ''))}"
    except Exception:
        pass
    return ""


def update_json_status_display():
    """更新JSON狀態顯示"""
    if _cf_blank_active():
        return
    if selected_json_path:
        other = _trans_other_case(selected_json_path)
        if other:                           # 別的案件的結構化資料不能標綠色「已做」
            json_status_label.config(text=f"謄本是「{other}」的，與目前案件不符", fg='#FF8C00')
            return
        filename = os.path.basename(selected_json_path)
        try:
            with open(selected_json_path, 'r', encoding='utf-8') as f:
                data = json.load(f)
            lot_display = ""
            if isinstance(data, list) and len(data) > 0:
                first_record = data[0]
                if "基本資訊" in first_record:
                    lot_info = first_record["基本資訊"].get("地號建號", "")
                    lot_display = simplify_lot_number(lot_info)

            # 🔥 從檔名提取日期時間（格式：YYYYMMDD_HHMM）
            import re
            datetime_match = re.search(r'(\d{8}_\d{4})', filename)
            datetime_str = _short_dt(datetime_match.group(1)) if datetime_match else ""

            if lot_display and datetime_str:
                json_status_label.config(text=f"{lot_display}←已做謄本結構化", fg='#006400')
            elif lot_display:
                json_status_label.config(text=f"{lot_display}←已做謄本結構化", fg='#006400')
            else:
                json_status_label.config(text=f"{datetime_str if datetime_str else filename}←已做謄本結構化", fg='#006400')
        except:
            json_status_label.config(text=f"{filename}←已做謄本結構化", fg='#006400')

def start_subprocess_internal(script_name):
    """內部函數，用於連續模式執行腳本"""
    global is_running, process, selected_json_path, json_dir, current_running_button
    _sync_data_json_ui()      # 子程式讀主檔 → 先確認兩份 data.json 一致

    # 🔥 解析 nlma_nbupic.py:城市 格式（連續模式專用識別碼，因同一支腳本對應屏東/臺南兩個按鈕）
    nbupic_city = None
    land_ver = None
    if script_name.startswith("land_auto.py:"):
        land_ver = script_name.split(':', 1)[1]
        script_name = "land_auto.py"
    if script_name.startswith("nlma_nbupic.py:"):
        nbupic_city = script_name.split(':', 1)[1]
        script_name = "nlma_nbupic.py"

    # 特殊處理讀取JSON功能
    if script_name == "read_json":
        handle_read_json_function()
        return

    # 🔥 特殊處理編輯物件資料功能
    if script_name == "edit_data":
        update_message("正在開啟【編輯物件資料】視窗...")
        # 切換到謄本頁面
        if continuous_mode_active:
            show_transcript_page()
        # 打開編輯視窗
        try:
            data_editor.open_data_editor()
            update_message("【編輯物件資料】視窗已開啟，請完成編輯後繼續...")
        except Exception as e:
            update_message(f"開啟編輯視窗時發生錯誤：{e}")
        # 連續模式中觸發下一個腳本
        if continuous_mode_active:
            root.after(2000, schedule_next_script)
        return

    # 🔥 如果是子頁面程式，自動切換到對應頁面
    if continuous_mode_active and script_name in script_to_page_map:
        page = script_to_page_map[script_name]
        if page == "real_estate":
            show_real_estate_price_page()
            update_message(f"→ 自動切換到【實價登錄】頁面")
        elif page == "transcript":
            show_transcript_page()
            update_message(f"→ 自動切換到【謄本與土增稅】頁面")
        elif page == "land_use":
            show_land_use_page()
            update_message(f"→ 自動切換到【土地使用分區】頁面")
        elif page == "building_license":
            show_building_license_page()
            update_message(f"→ 自動切換到【使用執照查詢】頁面")
        elif page == "land":
            show_land_page()
            update_message(f"→ 自動切換到【地籍便民系統】頁面")

    # 🔥 找到對應的按鈕並更新狀態
    if nbupic_city:
        # NBUPIC 依城市決定按鈕（script_to_button_map 無法區分）
        button = building_license_pt_button if nbupic_city == "屏東縣" else building_license_tn_button
    elif land_ver:
        button = land_auto_new_button if land_ver == "new" else land_auto_old_button
    else:
        button = script_to_button_map.get(script_name)
    if button and continuous_mode_active:
        current_running_button = button
        original_text = button.cget("text")
        button.config(text=f"關閉 {original_text}", state=tk.NORMAL)

    # 🔥 尋找最新版本的結構化工具 exe（電子謄本結構化 / 電傳謄本結構化 共用）
    def find_latest_transcript_exe(base_dir, prefix="電子謄本結構化"):
        """在指定目錄尋找最新版本的 {prefix}.exe"""
        import glob
        import re

        # 搜尋所有版本（支援 {prefix}.exe 和 {prefix}v*.exe）
        pattern = os.path.join(base_dir, f"{prefix}*.exe")
        exe_files = glob.glob(pattern)

        # 也搜尋子資料夾中的 exe（onedir 模式）
        pattern_subdir = os.path.join(base_dir, f"{prefix}*", f"{prefix}*.exe")
        exe_files += glob.glob(pattern_subdir)

        if not exe_files:
            return None

        # 解析版本號並排序
        def extract_version(filepath):
            filename = os.path.basename(filepath)
            # 支援格式：電子謄本結構化.exe, 電子謄本結構化v1.0.exe, 電子謄本結構化_v1.0.2a.exe
            match = re.search(r'[v_](\d+)\.(\d+)(?:\.(\d+))?([a-zA-Z])?', filename)
            if match:
                major = int(match.group(1))
                minor = int(match.group(2))
                patch = int(match.group(3)) if match.group(3) else 0
                suffix = match.group(4).lower() if match.group(4) else ''
                suffix_val = ord(suffix) if suffix else 0
                return (major, minor, patch, suffix_val)
            # 沒有版本號的視為 0.0.0
            return (0, 0, 0, 0)

        exe_files.sort(key=extract_version, reverse=True)
        return exe_files[0]

    try:
        # 🔥 取得腳本的正確路徑（支援 PyInstaller 打包）
        script_path = get_resource_path(script_name)

        # 🔥 電傳謄本結構化在子資料夾，開發模式需修正路徑（打包模式走獨立 exe，不經此處）
        if script_name == "GUI_telereport.py" and not getattr(sys, 'frozen', False):
            _tele_dev = os.path.join(os.path.dirname(os.path.abspath(__file__)), '電傳謄本系統', '程式碼', 'GUI_telereport.py')
            if os.path.isfile(_tele_dev):
                script_path = _tele_dev

        # 🔥 修正：在打包環境中使用嵌入式 Python 執行子程式
        if getattr(sys, 'frozen', False):
            # 🔥 特殊處理：電子謄本結構化 / 電傳謄本結構化 都是獨立 exe（自動尋找最新版本）
            if script_name in ("GUI_transcript_pdf 1141021-01.py", "GUI_telereport.py"):
                base_dir = os.path.dirname(sys.executable)
                tool_name = "電傳謄本結構化" if script_name == "GUI_telereport.py" else "電子謄本結構化"
                latest_exe = find_latest_transcript_exe(base_dir, tool_name)

                if latest_exe:
                    cmd = [latest_exe, '--base-dir', base_dir]
                    update_message(f"啟動{tool_name}：{os.path.basename(latest_exe)}")
                else:
                    update_message(f"[錯誤] 找不到{tool_name}.exe")
                    is_running = False
                    if button and continuous_mode_active:
                        button.config(text=original_text, state=tk.DISABLED)
                        current_running_button = None
                    if continuous_mode_active:
                        schedule_next_script()
                    return
            else:
                # 打包環境：使用 python_embedded 資料夾中的 Python
                # 🔥 使用 pythonw.exe（不顯示 CMD 視窗）
                # 🔥 hinet.py 和 qpt_hinet.py 已改用 GUI 對話框，不需要 CMD
                python_embedded = os.path.join(os.path.dirname(sys.executable), 'python_embedded', 'pythonw.exe')
                if os.path.exists(python_embedded):
                    cmd = [python_embedded, script_path]
                else:
                    # 如果找不到嵌入式 Python，顯示錯誤訊息
                    update_message("[錯誤] 找不到 Python 執行環境，請確認打包是否完整")
                    is_running = False
                    if button and continuous_mode_active:
                        button.config(text=original_text, state=tk.DISABLED)
                        current_running_button = None
                    if continuous_mode_active:
                        schedule_next_script()
                    return
        else:
            # 開發環境：使用系統 Python
            cmd = [sys.executable, script_path]

        # 🔥 傳遞基準目錄給子程式（data.json 和工作資料夾的位置）
        if getattr(sys, 'frozen', False):
            base_dir = os.path.dirname(sys.executable)
        else:
            base_dir = os.path.dirname(os.path.abspath(__file__))
        cmd += ['--base-dir', base_dir]

        # 🔥 電傳謄本結構化：帶入本次要預設開啟的「0.謄本」資料夾（電子謄本結構化改用 settings.json，不走此參數）
        #    電子謄本結構化 v2.6 起也吃 --source-dir(一開就進 0.謄本並自動選好電子謄本)；舊版會忽略這個參數
        if script_name in ("GUI_telereport.py", "GUI_transcript_pdf 1141021-01.py") and _transcript_source_dir and _transcript_source_dir != '__SKIP__':
            cmd += ['--source-dir', _transcript_source_dir]

        # 稅務腳本帶入 JSON 參數
        if script_name in ('kaohsiung_tax.py', 'finance_tax.py'):
            if selected_json_path:
                cmd += ['--json', selected_json_path]
            else:
                cmd += ['--json-dir', json_dir or JSON_DIR_DEFAULT]

        # 🔥 nlma_nbupic.py：連續模式中依識別碼帶入 --city
        if script_name == "land_auto.py" and land_ver:
            cmd += ['--ver', land_ver]
        if script_name == "nlma_nbupic.py" and nbupic_city:
            cmd += ['--city', nbupic_city]
            update_message(f"[NBUPIC] 將查詢「{nbupic_city}」")

        # 🔥 設定環境變數以隔離 Python 路徑
        env = os.environ.copy()
        # 🔥 強制子程式 stdout/stderr 用 UTF-8（避免 Windows CP950 與 Popen encoding='utf-8' 不一致）
        env['PYTHONIOENCODING'] = 'utf-8'
        cwd = None
        if getattr(sys, 'frozen', False):
            # 打包環境：設定環境變數只使用 python_embedded
            python_embedded_dir = os.path.join(os.path.dirname(sys.executable), 'python_embedded')
            internal_dir = os.path.join(os.path.dirname(sys.executable), '_internal')
            env['PYTHONHOME'] = python_embedded_dir
            # 🔥 設定 PYTHONPATH 讓子程式能 import：
            # 1. _internal 中的模組（base_dir_helper等）
            # 2. python_embedded 中的套件（PyPDF2等）
            python_site_packages = os.path.join(python_embedded_dir, 'Lib', 'site-packages')
            env['PYTHONPATH'] = internal_dir + os.pathsep + python_site_packages
            # 禁用用戶 site-packages
            env['PYTHONNOUSERSITE'] = '1'
            # 🔥 設定工作目錄為 _internal，讓子程式能找到同目錄的模組
            # 雖然 cwd 在 _internal，但 --base-dir 參數會告訴子程式主程式目錄在哪
            cwd = internal_dir
            print(f"[DEBUG] 子程式工作目錄: {cwd}")
            print(f"[DEBUG] 子程式 BASE_DIR 參數: {base_dir}")

        # 🔥 隱藏子程式的 CMD 視窗（Windows）
        startupinfo = None
        if sys.platform == 'win32':
            startupinfo = subprocess.STARTUPINFO()
            startupinfo.dwFlags |= subprocess.STARTF_USESHOWWINDOW
            startupinfo.wShowWindow = subprocess.SW_HIDE

        process = subprocess.Popen(
            cmd, stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
            text=True, encoding='utf-8', errors='replace',  # errors='replace' 容錯：非 UTF-8 byte 變 ?
            bufsize=1, universal_newlines=True, env=env, cwd=cwd,
            startupinfo=startupinfo
        )
        is_running = True
        _steplog_start(button)   # 12-10 步驟紀錄：關掉程式/當掉沒跑完，回到案件時會提醒
        # 🔥 外部工具 exe(電子/電傳謄本結構化…)啟動要等好幾秒 → 跳「正在啟動…」小視窗
        if cmd and str(cmd[0]).lower().endswith(".exe") and "python" not in os.path.basename(str(cmd[0])).lower():
            _show_launch_popup(os.path.splitext(os.path.basename(str(cmd[0])))[0], process)
        threading.Thread(target=read_output, args=(process,), daemon=True).start()
    except Exception as e:
        update_message(f"啟動程序失敗: {str(e)}")
        is_running = False
        # 🔥 恢復按鈕狀態
        if button and continuous_mode_active:
            button.config(text=original_text, state=tk.DISABLED)
            current_running_button = None
        if continuous_mode_active:
            schedule_next_script()

def web_open(url):
    import webbrowser
    webbrowser.open(url)

# 頁面切換
def show_real_estate_price_page():
    left_button_frame.pack_forget()
    middle_button_frame.pack_forget()
    right_button_frame.pack_forget()
    transcript_page.pack_forget()
    utility_page.pack_forget()
    land_use_page.pack_forget()
    building_license_page.pack_forget()
    land_page.pack_forget()
    real_estate_price_page.pack(side=tk.TOP, fill=tk.X, pady=(10, 0))

    # 🔥 如果在連續模式中，禁用子頁面的所有按鈕（除了返回按鈕和正在執行的按鈕）
    if continuous_mode_active:
        for button in real_estate_page_buttons:
            if button == real_estate_back_button or button == current_running_button:
                button.config(state=tk.NORMAL)
            else:
                button.config(state=tk.DISABLED)

def show_transcript_page():
    left_button_frame.pack_forget()
    middle_button_frame.pack_forget()
    right_button_frame.pack_forget()
    real_estate_price_page.pack_forget()
    utility_page.pack_forget()
    land_use_page.pack_forget()
    building_license_page.pack_forget()
    land_page.pack_forget()
    transcript_page.pack(side=tk.TOP, fill=tk.X, pady=(10, 0))

    # 🔥 如果在連續模式中，禁用子頁面的所有按鈕（除了返回按鈕和正在執行的按鈕）
    if continuous_mode_active:
        for button in transcript_page_buttons:
            if button == transcript_back_button or button == current_running_button:
                button.config(state=tk.NORMAL)
            else:
                button.config(state=tk.DISABLED)

def show_utility_page():
    """顯示功能分頁（案件管理相關功能）"""
    left_button_frame.pack_forget()
    middle_button_frame.pack_forget()
    right_button_frame.pack_forget()
    real_estate_price_page.pack_forget()
    transcript_page.pack_forget()
    land_use_page.pack_forget()
    building_license_page.pack_forget()
    land_page.pack_forget()
    utility_page.pack(side=tk.TOP, fill=tk.X, pady=(10, 0))

    # 🔥 如果在連續模式中，禁用子頁面的所有按鈕（除了返回按鈕）
    if continuous_mode_active:
        for button in utility_page_buttons:
            if button == utility_back_button:
                button.config(state=tk.NORMAL)
            else:
                button.config(state=tk.DISABLED)

def show_land_use_page():
    """顯示土地使用分區分頁"""
    left_button_frame.pack_forget()
    middle_button_frame.pack_forget()
    right_button_frame.pack_forget()
    real_estate_price_page.pack_forget()
    transcript_page.pack_forget()
    utility_page.pack_forget()
    building_license_page.pack_forget()
    land_page.pack_forget()
    land_use_page.pack(side=tk.TOP, fill=tk.X, pady=(10, 0))

    # 🔥 如果在連續模式中，禁用子頁面的所有按鈕（除了返回按鈕和正在執行的按鈕）
    if continuous_mode_active:
        for button in land_use_page_buttons:
            if button == land_use_back_button or button == current_running_button:
                button.config(state=tk.NORMAL)
            else:
                button.config(state=tk.DISABLED)

def show_building_license_page():
    """顯示使用執照查詢分頁（讓使用者選縣市）"""
    left_button_frame.pack_forget()
    middle_button_frame.pack_forget()
    right_button_frame.pack_forget()
    real_estate_price_page.pack_forget()
    transcript_page.pack_forget()
    utility_page.pack_forget()
    land_use_page.pack_forget()
    land_page.pack_forget()
    building_license_page.pack(side=tk.TOP, fill=tk.X, pady=(10, 0))

    # 🔥 連續模式中禁用子頁面非返回按鈕
    if continuous_mode_active:
        for button in building_license_page_buttons:
            if button == building_license_back_button or button == current_running_button:
                button.config(state=tk.NORMAL)
            else:
                button.config(state=tk.DISABLED)

def show_land_page():
    """地籍便民系統分頁：手動建立 / 自動截圖(舊版、最新版)"""
    left_button_frame.pack_forget()
    middle_button_frame.pack_forget()
    right_button_frame.pack_forget()
    real_estate_price_page.pack_forget()
    transcript_page.pack_forget()
    utility_page.pack_forget()
    land_use_page.pack_forget()
    building_license_page.pack_forget()
    land_page.pack(side=tk.TOP, fill=tk.X, pady=(10, 0))
    if continuous_mode_active:
        for button in land_page_buttons:
            if button == land_back_button or button == current_running_button:
                button.config(state=tk.NORMAL)
            else:
                button.config(state=tk.DISABLED)

def show_main_page():
    real_estate_price_page.pack_forget()
    transcript_page.pack_forget()
    utility_page.pack_forget()
    land_use_page.pack_forget()
    building_license_page.pack_forget()
    land_page.pack_forget()
    left_button_frame.pack(side=tk.LEFT, padx=M.px(5), expand=True, fill=tk.X, anchor="n")
    middle_button_frame.pack(side=tk.LEFT, padx=M.px(5), expand=True, fill=tk.X, anchor="n")
    right_button_frame.pack(side=tk.LEFT, padx=M.px(5), expand=True, fill=tk.X, anchor="n")

    # 🔥 如果在連續模式中，恢復主頁面的按鈕狀態（停止連續模式、頁面切換按鈕和正在執行的按鈕可用）
    if continuous_mode_active:
        for button in main_page_buttons:
            # 允許：停止連續模式按鈕、頁面切換按鈕、正在執行的按鈕
            if button not in [continuous_mode_button, real_estate_price_button, transcript_button, utility_button, land_use_zone_button, start_land_button, current_running_button]:
                button.config(state=tk.DISABLED)
            else:
                button.config(state=tk.NORMAL)

# 互斥/啟動
def _has_internet(timeout=3):
    """快速檢查基本網路連線（連 8.8.8.8 / 1.1.1.1 的 53 埠）。回傳 True/False。
    參考 V523 的 check_network_connectivity，只測「有沒有網路」這一層。"""
    import socket
    for host in ("8.8.8.8", "1.1.1.1"):
        try:
            s = socket.create_connection((host, 53), timeout=timeout)
            s.close()
            return True
        except Exception:
            continue
    return False

def _lvr_case_deal():
    """目前案件(data.json 第一筆)的物件編輯器「交易類型」→ "租賃"/"買賣"；還沒填/讀不到回 None"""
    try:
        with open(get_data_json_path(), 'r', encoding='utf-8') as f:
            dl = json.load(f)
        d0 = dl[0]
        folder = get_work_folder(f"{d0.get('area', '')}{d0.get('section', '')}-{d0.get('lot_number', '')}")
        with open(os.path.join(folder, "4.其他相關", "data_final.json"), 'r', encoding='utf-8') as f:
            df = json.load(f)
        df = df[0] if isinstance(df, list) and df else df
        t = str(df.get("交易類型", "") or "")
        if "租" in t:
            return "租賃"
        if "售" in t or "賣" in t:
            return "買賣"
    except Exception:
        pass
    return None


def toggle_buttons(button, original_text, script_name):
    global is_running
    if is_running:
        exit_subprocess(button)
        # 🔥 恢復地籍便民系統的特殊樣式
        if button == start_land_button:
            button.config(text=original_text, **priority_button_style)
        else:
            button.config(text=original_text)
        enable_all_buttons()
    else:
        # 🔥 上網前先檢查網路：需連網的功能，偵測不到網路就先提醒（避免空等子程式 timeout）
        _OFFLINE = {"GUI_transcript_pdf 1141021-01.py", "GUI_telereport.py", "read_json", "edit_data"}
        if script_name not in _OFFLINE:
            update_message("🔍 檢查網路連線…")
            if _has_internet():
                update_message("\033[38;5;46m✓ 網路連線正常\033[0m")
            else:
                update_message("\033[91m✗ 偵測不到網路連線\033[0m")
                if not show_large_yesno(
                    "網路連線提醒",
                    "⚠️ 偵測不到網路連線\n\n這個功能需要連上網路使用。\n請先確認 Wi-Fi／網路線是否正常，再試一次。\n\n仍要繼續嗎？"
                ):
                    update_message("已取消（請檢查網路後再試）")
                    return  # 使用者取消 → 不啟動（按鈕尚未變更，無需還原）
        # 🔥 土增稅(財政部/高雄)前先確認謄本結構化：常忘了做結構化就直接算 → 問要不要先做
        if script_name in ("finance_tax.py", "kaohsiung_tax.py"):
            reason = _structured_problem()
            if reason:
                update_message(f"[提醒] {reason}")
                r = _offer_structuring(reason, allow_continue_text=f"直接開{original_text}")
                if r != "go":
                    if r == "cancel":
                        update_message(f"已取消（未開啟{original_text}）")
                    return
        button.config(text=f"關閉 {original_text}")
        # 🔥 立即禁用其他按鈕（讓使用者看到「正在執行」的狀態，包含對話框期間）
        disable_other_buttons(button)
        start_subprocess(button, script_name)
        # 🔥 若 start_subprocess 內部因「取消」而沒實際啟動，會自行 enable_all_buttons + 還原文字

def disable_other_buttons(active_button):
    # 🔥 如果在連續模式中，保持頁面切換按鈕可用
    if continuous_mode_active:
        for button in all_buttons:
            # 允許：停止連續模式按鈕、頁面切換按鈕
            if button not in [active_button, real_estate_price_button, transcript_button]:
                button.config(state=tk.DISABLED)
    else:
        # 非連續模式：禁用除了當前執行按鈕外的所有按鈕
        for button in all_buttons:
            if button != active_button:
                button.config(state=tk.DISABLED)

def enable_all_buttons():
    for button in all_buttons:
        button.config(state=tk.NORMAL)
    if _mask_input:                         # 程式結束了還在遮 ● → 解除(不然提示字「請在此輸入...」也變成 ●●●)
        _apply_input_mask(False)

# 🔥 主頁面按鈕（重新分配）
# 左邊 4 個 - 🔥 地籍便民系統使用特殊樣式，謄本與土增稅在其下方
start_land_button = M.ModernButton(left_button_frame, text="地籍便民系統",
                             command=lambda: show_land_page(),
                             **priority_button_style)  # 🔥 使用特殊樣式

# 🔥 謄本與土增稅按鈕（紫色）- 移至左側，在地籍便民系統下方
transcript_button_style = {
    'font': custom_font,
    'width': BUTTON_WIDTH, 'height': 1, 'relief': tk.RAISED,
    'bg': '#9C27B0', 'fg': 'white',  # 紫色
    'activebackground': '#7B1FA2', 'activeforeground': 'white'
}
transcript_button = M.ModernButton(left_button_frame, text="謄本與土增稅", command=show_transcript_page, **transcript_button_style)

start_land_use_button = M.ModernButton(left_button_frame, text="使用執照查詢", command=show_building_license_page, **button_style)
start_important_facility_button = M.ModernButton(left_button_frame, text="重要設施查詢", command=lambda: toggle_buttons(start_important_facility_button, "重要設施查詢", "fulllife_facility.py"), **button_style)

# 中間 4 個 - 🔥 國土測繪圖資改為土地使用分區分頁按鈕，V523 系統移至此處
# 🔥 土地使用分區：淡紅色
land_use_zone_button_style = {**button_style, 'bg': '#FFCDD2', 'fg': 'black',
                              'activebackground': '#EF9A9A', 'activeforeground': 'black'}
land_use_zone_button = M.ModernButton(middle_button_frame, text="土地使用分區", command=show_land_use_page, **land_use_zone_button_style)
start_V523_button = M.ModernButton(middle_button_frame, text="V523 系統", command=lambda: toggle_buttons(start_V523_button, "V523 系統", "V523.py"), **button_style)
start_land_partition_button = M.ModernButton(middle_button_frame, text="國土分區查詢", command=lambda: toggle_buttons(start_land_partition_button, "國土分區查詢", "tcdmap.py"), **button_style)
start_mapping_button = M.ModernButton(middle_button_frame, text="地質雲查詢", command=lambda: toggle_buttons(start_mapping_button, "地質雲查詢", "geologycloud.py"), **button_style)

# 右邊 4 個 - 🔥 編輯物件資料移至此處（實價登錄下方）
# 🔥 實價登錄：淡奶油色 #FFF3CD
real_estate_price_button_style = {**button_style, 'bg': '#FFF3CD', 'fg': 'black',
                                   'activebackground': '#FFE99B', 'activeforeground': 'black'}
real_estate_price_button = M.ModernButton(right_button_frame, text="實價登錄", command=show_real_estate_price_page, **real_estate_price_button_style)

# 🔥 編輯物件資料按鈕（淺紫色）
edit_data_button_style = {
    'font': custom_font,
    'width': BUTTON_WIDTH, 'height': 1, 'relief': tk.RAISED,
    'bg': '#CE93D8', 'fg': 'black',  # 淺紫色
    'activebackground': '#BA68C8', 'activeforeground': 'black'
}
edit_object_data_button = M.ModernButton(right_button_frame, text="編輯物件資料", command=data_editor.open_data_editor, **edit_data_button_style)

continuous_mode_button = M.ModernButton(right_button_frame, text="連續模式",
                                  command=toggle_continuous_mode,
                                  **continuous_button_style)

# 🔥 功能分頁按鈕（淺綠色，黑色字）
utility_button_style = {
    'font': custom_font,
    'width': BUTTON_WIDTH, 'height': 1, 'relief': tk.RAISED,
    'bg': '#81C784', 'fg': 'black',  # 淺綠色，黑色字
    'activebackground': '#66BB6A', 'activeforeground': 'black'
}

utility_button = M.ModernButton(right_button_frame, text="功能分頁",
                          command=show_utility_page,
                          **utility_button_style)

# 實價登錄頁面按鈕
interior_button = M.ModernButton(real_estate_left_frame, text="內政部", command=lambda: toggle_buttons(interior_button, "內政部", "interior_price.py"), **sub_page_button_style)
price104_button = M.ModernButton(real_estate_middle_frame, text="104實價網", command=lambda: toggle_buttons(price104_button, "104實價網", "price104.py"), **sub_page_button_style)
real_estate_back_button = M.ModernButton(real_estate_right_frame, text="回至主頁", command=show_main_page, **sub_page_button_style)

# 🔥 功能分頁按鈕（案件管理相關功能）
def open_work_folder():
    """開啟工作資料夾"""
    try:
        if os.path.exists(get_data_json_path()):
            with open(get_data_json_path(), 'r', encoding='utf-8') as f:
                data_list = json.load(f)
                if data_list:
                    first_data = data_list[0]
                    area = first_data.get('area', '')
                    section = first_data.get('section', '')
                    lot_number = first_data.get('lot_number', '')
                    folder_name = f"{area}{section}-{lot_number}"

                    if os.path.exists(folder_name):
                        os.startfile(folder_name)
                        update_message(f"已開啟資料夾：{folder_name}")
                    else:
                        update_message(f"[警告] 資料夾不存在：{folder_name}")
                        messagebox.showwarning("警告", f"資料夾不存在：\n{folder_name}\n\n請先執行相關程式建立資料夾。")
                else:
                    update_message("[錯誤] data.json 是空的")
                    messagebox.showerror("錯誤", "data.json 是空的，無法確定資料夾名稱")
        else:
            update_message("[錯誤] 找不到 data.json")
            messagebox.showerror("錯誤", "找不到 data.json，無法確定資料夾名稱")
    except Exception as e:
        update_message(f"[錯誤] 開啟資料夾失敗：{e}")
        messagebox.showerror("錯誤", f"開啟資料夾失敗：\n{e}")

# 🔥 功能分頁按鈕：左右兩欄各 4 個，加寬、輕色系
_uw = {**sub_page_button_style, 'width': SUB_PAGE_BUTTON_WIDTH + 4, 'fg': 'black', 'activeforeground': 'black'}
def _ustyle(bg, abg):
    return {**_uw, 'bg': bg, 'activebackground': abg}

# 功能分頁 - 左欄（資料相關）：載入案件、讀取結構化JSON、匯入封存、匯出封存
utility_load_data_button = M.ModernButton(utility_left_frame, text="開其他案件（選資料夾）",
                                     command=load_data_json_from_folder,
                                     **_ustyle('#BBDEFB', '#90CAF9'))
# 🔥 讀取結構化JSON：原本在謄本專區，移到功能分頁左欄
# 用 lambda 延後 choose_json_file 的查名（該函式定義在後面）
read_json_button = M.ModernButton(utility_left_frame, text="讀取結構化JSON",
                             command=lambda: choose_json_file(),
                             **_ustyle('#B2EBF2', '#80DEEA'))
utility_import_archive_button = M.ModernButton(utility_left_frame, text="匯入封存",
                                          command=import_archive,
                                          **_ustyle('#C8E6C9', '#A5D6A7'))
utility_export_archive_button = M.ModernButton(utility_left_frame, text="匯出封存",
                                          command=data_editor.export_archive,
                                          **_ustyle('#DCEDC8', '#C5E1A5'))

# ──────────────────────────────────────────────────────────────
# 🔥 Chrome 縮放設定：各子程式開 Chrome 後要縮放多少（寫入 zoom_config.json）
#    子程式開 Chrome 時會優先讀取此設定；沒設定才用 DPI 自動預設
# ──────────────────────────────────────────────────────────────
# key 對應子程式檔名去掉 .py（與子程式內讀取的 key 一致）
ZOOM_PROGRAMS = [
    ("land",         "地籍便民系統"),
    ("nlscmaps",     "國土測繪圖資"),
    ("urbangis",     "高雄都市計畫"),
    ("luz",          "全國土地使用分區"),
    ("V523",         "V523 系統(高雄)"),
    ("tcdmap",       "國土分區查詢"),
    ("geologycloud", "地質雲查詢"),
    ("gbmap",        "重要設施查詢"),
    ("nlma",         "使用執照-高雄市"),
    ("nlma_nbupic",  "使用執照-屏東/台南"),
]
# 縮放% ↔ Ctrl+- 次數（Chrome 縮小級距：100→90→80→75→67→50）
ZOOM_PCT_TO_STEPS = {"100%": 0, "90%": 1, "80%": 2, "75%": 3, "67%": 4, "50%": 5}
ZOOM_STEPS_TO_PCT = {v: k for k, v in ZOOM_PCT_TO_STEPS.items()}
ZOOM_PCT_OPTIONS = ["預設(自動)", "100%", "90%", "80%", "75%", "67%", "50%"]

def _zoom_config_path():
    return os.path.join(PROGRAM_DIR, 'zoom_config.json')

def _load_zoom_overrides():
    import json as _json
    try:
        p = _zoom_config_path()
        if os.path.exists(p):
            with open(p, 'r', encoding='utf-8') as f:
                return (_json.load(f) or {}).get('overrides', {}) or {}
    except Exception:
        pass
    return {}

def _save_zoom_overrides(overrides):
    import json as _json
    try:
        with open(_zoom_config_path(), 'w', encoding='utf-8') as f:
            _json.dump({'overrides': overrides}, f, ensure_ascii=False, indent=2)
        return True
    except Exception as e:
        messagebox.showerror("錯誤", f"儲存縮放設定失敗：\n{e}")
        return False

def open_zoom_settings():
    _fam = custom_font.actual('family')
    overrides = _load_zoom_overrides()
    win = tk.Toplevel(root)
    win.title("Chrome 縮放設定")
    win.transient(root)
    try:
        win.grab_set()
    except Exception:
        pass
    win.configure(bg='white')

    tk.Label(win, text="各功能開啟 Chrome 後要縮放多少",
             font=(_fam, 13, 'bold'), bg='white').pack(pady=(12, 2), padx=16)
    tk.Label(win,
             text="「預設(自動)」= 依電腦DPI自動縮放。\n"
                  "若某功能畫面太大／太小，改選一個 %（數字越小縮越多，100%=不縮放）。\n"
                  "設定會記住，下次開啟該功能的 Chrome 就會套用。",
             font=(_fam, 10), fg='#555', bg='white', justify='left').pack(pady=(0, 10), padx=16, anchor='w')

    rows_frame = tk.Frame(win, bg='white')
    rows_frame.pack(padx=16, pady=4, fill='x')

    vars_map = {}
    for key, name in ZOOM_PROGRAMS:
        row = tk.Frame(rows_frame, bg='white')
        row.pack(fill='x', pady=2)
        tk.Label(row, text=name, width=18, anchor='w', font=(_fam, 11), bg='white').pack(side=tk.LEFT)
        cur = overrides.get(key)
        try:
            cur_label = ZOOM_STEPS_TO_PCT.get(int(cur), "預設(自動)") if cur is not None else "預設(自動)"
        except Exception:
            cur_label = "預設(自動)"
        var = tk.StringVar(value=cur_label)
        vars_map[key] = var
        om = tk.OptionMenu(row, var, *ZOOM_PCT_OPTIONS)
        om.config(width=10, font=(_fam, 10))
        om.pack(side=tk.LEFT, padx=8)

    def _reset_all():
        for v in vars_map.values():
            v.set("預設(自動)")

    def _save_and_close():
        new_over = {}
        for k, var in vars_map.items():
            val = var.get()
            if val in ZOOM_PCT_TO_STEPS:
                new_over[k] = ZOOM_PCT_TO_STEPS[val]
            # 「預設(自動)」→ 不寫入（等於移除覆寫，回到 DPI 自動）
        if _save_zoom_overrides(new_over):
            messagebox.showinfo("完成", "已儲存。下次開啟各功能的 Chrome 會套用新的縮放。", parent=win)
            win.destroy()

    btn_frame = tk.Frame(win, bg='white')
    btn_frame.pack(pady=14)
    tk.Button(btn_frame, text="全部重置為預設", command=_reset_all,
              font=(_fam, 10), bg='#E0E0E0').pack(side=tk.LEFT, padx=6)
    tk.Button(btn_frame, text="儲存並關閉", command=_save_and_close,
              font=(_fam, 10, 'bold'), bg='#4FC3F7', fg='white').pack(side=tk.LEFT, padx=6)
    tk.Button(btn_frame, text="取消", command=win.destroy,
              font=(_fam, 10), bg='#E0E0E0').pack(side=tk.LEFT, padx=6)

    win.update_idletasks()
    w, h = win.winfo_width(), win.winfo_height()
    sw, sh = win.winfo_screenwidth(), win.winfo_screenheight()
    win.geometry(f"+{(sw - w) // 2}+{(sh - h) // 3}")

# 功能分頁 - 右側按鈕（修改帳密、開啟工作資料夾、回至主頁）
# 🔥 修改帳密：開啟 Windows 認證管理員的帳密管理介面
def _open_credential_manager():
    try:
        from credential_helper import open_credential_manager as _ocm
        _ocm(parent=root)
    except Exception as _e:
        messagebox.showerror("錯誤", f"開啟帳密管理失敗：\n{_e}")

# 功能分頁 - 右欄（工具/設定）：修改帳密、Chrome縮放設定、開啟工作資料夾、回至主頁
utility_credential_button = M.ModernButton(utility_right_frame, text="修改帳密",
                                      command=_open_credential_manager,
                                      **_ustyle('#FFE0B2', '#FFCC80'))
# 🔥 Chrome 縮放設定（各功能開 Chrome 後縮放多少，可個別調整/重置）
utility_zoom_button = M.ModernButton(utility_right_frame, text="Chrome縮放設定",
                                command=open_zoom_settings,
                                **_ustyle('#B3E5FC', '#81D4FA'))
# 🔥 開啟工作資料夾：原本在左欄，移到右欄回至主頁上方
utility_open_folder_button = M.ModernButton(utility_right_frame, text="開啟工作資料夾",
                                       command=open_work_folder,
                                       **_ustyle('#FFF9C4', '#FFF59D'))
utility_back_button = M.ModernButton(utility_right_frame, text="回至主頁",
                                command=show_main_page,
                                **_ustyle('#F8BBD0', '#F48FB1'))

# 功能分頁按鈕列表
utility_page_buttons = [
    utility_load_data_button, read_json_button,
    utility_import_archive_button, utility_export_archive_button,
    utility_credential_button, utility_zoom_button, utility_open_folder_button, utility_back_button
]

# 🔥 土地使用分區分頁按鈕
# 左側：國土測繪圖資（淡藍色）、高雄都市計畫（淡綠色）
land_use_nlscmaps_button_style = {**sub_page_button_style, 'bg': '#BBDEFB', 'fg': 'black',
                                   'activebackground': '#90CAF9', 'activeforeground': 'black'}
land_use_urbangis_button_style = {**sub_page_button_style, 'bg': '#C8E6C9', 'fg': 'black',
                                   'activebackground': '#A5D6A7', 'activeforeground': 'black'}
land_use_nlscmaps_button = M.ModernButton(land_use_left_frame, text="國土測繪圖資",
                                      command=lambda: toggle_buttons(land_use_nlscmaps_button, "國土測繪圖資", "nlscmaps.py"),
                                      **land_use_nlscmaps_button_style)
land_use_urbangis_button = M.ModernButton(land_use_left_frame, text="高雄都市計畫",
                                      command=lambda: toggle_buttons(land_use_urbangis_button, "高雄都市計畫", "urbangis.py"),
                                      **land_use_urbangis_button_style)

# 中間：全國土地使用分區
land_use_luz_button = M.ModernButton(land_use_middle_frame, text="全國土地使用分區",
                                 command=lambda: toggle_buttons(land_use_luz_button, "全國土地使用分區", "luz.py"),
                                 **sub_page_button_style)

# 右側：回至主頁
land_use_back_button = M.ModernButton(land_use_right_frame, text="回至主頁",
                                  command=show_main_page,
                                  **sub_page_button_style)

# 土地使用分區分頁按鈕列表
land_use_page_buttons = [
    land_use_nlscmaps_button, land_use_urbangis_button,
    land_use_luz_button, land_use_back_button
]

# 🔥 使用執照查詢分頁按鈕
#    高雄市 → nlma.py（既有，buildmis.kcg.gov.tw Vue 站）
#    屏東縣 / 台南市 → nlma_nbupic.py（NBUPIC 雲端共用站，9 縣市同一套）
#    啟動時透過 NLMA_NBUPIC_CITY_FOR_BUTTON 字典告訴 start_subprocess 要傳 --city
NLMA_NBUPIC_CITY_FOR_BUTTON = {}  # id(button) → 縣市名稱

building_license_kh_button = M.ModernButton(building_license_left_frame, text="高雄市",
                                       command=lambda: toggle_buttons(building_license_kh_button, "高雄市", "nlma.py"),
                                       **sub_page_button_style)
building_license_pt_button = M.ModernButton(building_license_middle_frame, text="屏東縣",
                                       command=lambda: toggle_buttons(building_license_pt_button, "屏東縣", "nlma_nbupic.py"),
                                       **sub_page_button_style)
building_license_tn_button = M.ModernButton(building_license_middle_frame, text="台南市",
                                       command=lambda: toggle_buttons(building_license_tn_button, "台南市", "nlma_nbupic.py"),
                                       **sub_page_button_style)
building_license_back_button = M.ModernButton(building_license_right_frame, text="回主選單",
                                          command=show_main_page,
                                          **sub_page_button_style)

# 為兩個 NBUPIC 城市按鈕登記要傳的 --city 參數
NLMA_NBUPIC_CITY_FOR_BUTTON[id(building_license_pt_button)] = "屏東縣"
NLMA_NBUPIC_CITY_FOR_BUTTON[id(building_license_tn_button)] = "臺南市"

# 使用執照查詢分頁按鈕列表
building_license_page_buttons = [
    building_license_kh_button, building_license_pt_button,
    building_license_tn_button, building_license_back_button
]

# 🔥 地籍便民系統分頁按鈕
#    手動建立 → land.py(原本：自己選縣市地段地號、建立 data.json)
#    自動截圖 → land_auto.py --ver old|new(讀 data.json 逐筆定位截圖，不改 data.json)
LAND_AUTO_VER_FOR_BUTTON = {}  # id(button) → old / new
land_manual_button = M.ModernButton(land_left_frame, text="地籍便民系統-手動",
                                    command=lambda: toggle_buttons(land_manual_button, "地籍便民系統-手動", "land.py"),
                                    **sub_page_button_style)
land_auto_old_button = M.ModernButton(land_middle_frame, text="地籍便民-舊版",
                                      command=lambda: toggle_buttons(land_auto_old_button, "地籍便民-舊版", "land_auto.py"),
                                      **sub_page_button_style)
land_auto_new_button = M.ModernButton(land_middle_frame, text="地籍便民-新版",
                                      command=lambda: toggle_buttons(land_auto_new_button, "地籍便民-新版", "land_auto.py"),
                                      **sub_page_button_style)
land_back_button = M.ModernButton(land_right_frame, text="回主選單", command=show_main_page, **sub_page_button_style)
LAND_AUTO_VER_FOR_BUTTON[id(land_auto_old_button)] = "old"
LAND_AUTO_VER_FOR_BUTTON[id(land_auto_new_button)] = "new"
land_page_buttons = [land_manual_button, land_auto_old_button, land_auto_new_button, land_back_button]

# ── 謄本專區相關函數 ──
def choose_json_file():
    """選擇結構化 JSON（同時記住路徑並轉換為物調資料）"""
    global selected_json_path, json_dir

    try:
        initial = os.path.abspath(json_dir if json_dir else JSON_DIR_DEFAULT)
    except Exception:
        initial = os.path.abspath(JSON_DIR_DEFAULT)

    path = filedialog.askopenfilename(
        initialdir=initial,
        title="選擇結構化 JSON",
        filetypes=[("JSON files","*.json")]
    )

    if path:
        selected_json_path = path
        json_dir = os.path.dirname(path)

        # 儲存設定
        try:
            cfg = load_config()
        except Exception:
            cfg = {}
        cfg["json_dir"] = json_dir
        cfg["selected_json"] = selected_json_path
        try:
            save_config(cfg, show_message=False)  # 🔥 讀取JSON時不顯示訊息
        except Exception:
            pass

        update_message(f"已選擇 JSON：{selected_json_path}")

        # 解析並顯示簡化的地號資訊
        try:
            with open(selected_json_path, 'r', encoding='utf-8') as f:
                data = json.load(f)

            lot_display = ""
            if isinstance(data, list) and len(data) > 0:
                first_record = data[0]
                if "基本資訊" in first_record:
                    lot_info = first_record["基本資訊"].get("地號建號", "")
                    lot_display = simplify_lot_number(lot_info)

            # 更新狀態列
            filename = os.path.basename(selected_json_path)

            # 🔥 從檔名提取日期時間（格式：YYYYMMDD_HHMM）
            import re
            datetime_match = re.search(r'(\d{8}_\d{4})', filename)
            datetime_str = _short_dt(datetime_match.group(1)) if datetime_match else ""

            if lot_display and datetime_str:
                json_status_label.config(
                    text=f"{lot_display}←已做謄本結構化",
                    fg='#006400'
                )
            elif lot_display:
                json_status_label.config(
                    text=f"{lot_display}←已做謄本結構化",
                    fg='#006400'
                )
            else:
                json_status_label.config(
                    text=f"{datetime_str if datetime_str else filename}←已做謄本結構化",
                    fg='#006400'
                )
        except Exception as e:
            filename = os.path.basename(selected_json_path)
            json_status_label.config(
                text=f"{filename}←已做謄本結構化",
                fg='#006400'
            )
            update_message(f"[警告] 解析地號資訊失敗: {e}")

        # 🔥 先自動依 data.json 順序重排謄本（不彈窗），再轉換物調資料
        # 即使一致性檢查 OK 也要 call fix，才能處理「建物排在土地前」這類 layout 問題
        try:
            is_consistent, warning_msg, data_info, transcript_info, is_order_issue = check_data_consistency(transcript_file=path)
            if data_info and transcript_info and (is_consistent or is_order_issue):
                success, message = fix_transcript_json_order(data_info, transcript_info)
                if success and "無需調整" not in message:
                    update_divider()
                    update_message(f"[OK] {message}")
                    update_json_status_display()
                    update_divider()
                elif not success:
                    update_divider()
                    update_message(f"[警告] 自動重排失敗：{message}")
                    update_divider()
                # 「無需調整」→ 靜默，不顯示分隔線與訊息
            elif data_info and transcript_info and not is_consistent and not is_order_issue:
                update_divider()
                update_message("[警告] data.json 與謄本完全不同地段（可能是不同案件）")
                update_message(f"  data.json[0]: {data_info['area']}{data_info['section']} {data_info['lot_number']}")
                update_message(f"  謄本[0]: {transcript_info['area']}{transcript_info['section']} {transcript_info['lot_number']}")
                update_message("  → 不會自動重排；如需切換案件請手動載入正確的 data.json")
                update_divider()
        except Exception as e:
            update_message(f"[警告] 一致性檢查失敗: {e}")

        # 🔥 跳出勾選對話框讓使用者選擇要載入的記錄與所有權人，再轉換物調資料
        update_divider()
        update_message("請於勾選視窗選擇要載入的記錄...")
        _ok2, _msg2 = _apply_filter_and_convert(path)
        if _ok2:
            update_divider()
            update_message("[完成] JSON 已載入並轉換完成")
            update_message("   • 可執行「土地增值稅」程式計算稅額")
            update_message("   • 可點擊「編輯物件資料」補充其他資訊")
            update_divider()
            root.after(1000, _cf_next_after_struct)   # 12-10 接著帶到附件查詢
        else:
            update_message(f"[取消] {_msg2}")

    else:
        update_message("未選擇檔案")

# ── 謄本專區頁面按鈕 ──
# 【左欄 - 資料來源】
# 🔥 全國地政電子謄本：土黃色按鈕；點擊後立即顯示「模組加載中」提示，避免使用者誤以為沒反應
hinet_button_style = {
    'font': sub_page_font, 'width': SUB_PAGE_BUTTON_WIDTH, 'height': 1, 'relief': tk.RAISED,
    'borderwidth': 2, 'bg': '#B8860B', 'fg': 'white',  # 土黃色（DarkGoldenrod）
    'activebackground': '#A07509', 'activeforeground': 'white'
}
hinet_button = M.ModernButton(
    transcript_left_frame, text="全國地政電子謄本",
    command=lambda: (
        update_message("歡迎使用【全國地政電子謄本】小程式，模組加載中...")
        or toggle_buttons(hinet_button, "全國地政電子謄本", "hinet.py")
    ),
    **hinet_button_style
)
qpt_hinet_button = M.ModernButton(transcript_left_frame, text="電傳資訊系統(光特)", command=lambda: toggle_buttons(qpt_hinet_button, "電傳資訊系統(光特)", "qpt_hinet.py"), **sub_page_button_style)

# 🔥 電子謄本結構化按鈕（深藍色）
# ──────────────────────────────────────────────────────────────
# 🔥 謄本結構化前的「批次確認」防呆：避免用到上一批 data.json 而張冠李戴
# ──────────────────────────────────────────────────────────────
def _confirm_batch_before_structuring(display_name):
    """結構化前確認 data.json 對應的資料夾批次。回傳 'proceed'/'goto_land'/'cancel'。"""
    import json as _json
    _fam = custom_font.actual('family')
    folders = []
    data_path = get_data_json_path()
    if os.path.exists(data_path):
        try:
            with open(data_path, 'r', encoding='utf-8') as f:
                dl = _json.load(f)
            for d in (dl or []):
                folders.append(f"{d.get('area','')}{d.get('section','')}-{d.get('lot_number','')}")
        except Exception:
            pass

    F, FB, FBTN, FS = 14, 17, 13, 12   # 內文 / 標題 / 按鈕 / 小字
    result = {'v': 'cancel'}
    win = tk.Toplevel(root)
    win.title(f"確認案件批次 — {display_name}")
    win.transient(root)
    win.configure(bg='white')
    win.minsize(680, 420)
    try:
        win.grab_set()
    except Exception:
        pass

    if folders:
        first = folders[0]
        first_exists = os.path.isdir(get_work_folder(first))
        tk.Label(win, text=f"【{display_name}】會依「目前的 data.json」決定存到哪個資料夾。",
                 font=(_fam, FB, 'bold'), bg='white', justify='left',
                 wraplength=int(640 * max(1.0, win.winfo_fpixels('1i') / 96))).pack(padx=24, pady=(22, 10), anchor='w')
        tk.Label(win, text=f"目前 data.json 的案件（共 {len(folders)} 筆）：",
                 font=(_fam, F), bg='white').pack(padx=24, anchor='w')
        box = tk.Frame(win, bg='#F7F7F7', relief=tk.GROOVE, bd=1)
        box.pack(padx=24, pady=8, fill='x')
        for fn in folders[:8]:
            tk.Label(box, text=f"  • {fn}", font=(_fam, F, 'bold'), bg='#F7F7F7', fg='#1565C0', anchor='w').pack(fill='x', pady=2)
        if len(folders) > 8:
            tk.Label(box, text=f"  …（其餘 {len(folders) - 8} 筆）", font=(_fam, FS), bg='#F7F7F7', anchor='w').pack(fill='x')
        exist_txt = "✅ 這個資料夾存在" if first_exists else "⚠️ 找不到這個資料夾（可能根本還沒建立）"
        tk.Label(win, text=f"主資料夾（第一筆）：{first}\n   {exist_txt}",
                 font=(_fam, F), bg='white', fg=('#2E7D32' if first_exists else '#C62828'),
                 justify='left').pack(padx=24, pady=(10, 6), anchor='w')
        tk.Label(win, text="⚠️ 請確認這就是你「現在要做的這一批」。\n"
                           "若沒有重新用地籍便民查詢，這可能是上一批的資料，\n"
                           "謄本會存到舊資料夾，造成張冠李戴！",
                 font=(_fam, F), bg='#FFF3E0', fg='#BF360C', justify='left').pack(padx=24, pady=12, fill='x')
        b1, b1bg, b1w = "✓ 是這批，繼續", '#66BB6A', 15
        b2, b2bg, b2w = "↩ 先用地籍便民查詢", '#FFB74D', 20
    else:
        tk.Label(win, text="目前找不到 data.json", font=(_fam, FB + 1, 'bold'),
                 bg='white', fg='#C62828').pack(padx=24, pady=(24, 10), anchor='w')
        tk.Label(win, text=f"代表還沒用「地籍便民系統」查詢、建立這一批的資料夾。\n\n"
                           f"直接做【{display_name}】會沒有對應的資料夾，\n"
                           f"或對應到「上一批」的舊資料，造成張冠李戴！\n\n"
                           f"建議先用「地籍便民系統」查詢，建立這一批的資料夾。",
                 font=(_fam, F), bg='white', justify='left').pack(padx=24, pady=8, anchor='w')
        b1, b1bg, b1w = "仍要繼續", '#BDBDBD', 13
        b2, b2bg, b2w = "開啟地籍便民系統", '#FFB74D', 20

    def _set(v):
        result['v'] = v
        win.destroy()

    bf = tk.Frame(win, bg='white')
    bf.pack(pady=20)
    tk.Button(bf, text=b1, command=lambda: _set('proceed'), font=(_fam, FBTN, 'bold'),
              bg=b1bg, fg='black', padx=18, pady=10).pack(side=tk.LEFT, padx=8)   # 不用字數定寬(中文字會被切)
    tk.Button(bf, text=b2, command=lambda: _set('goto_land'), font=(_fam, FBTN, 'bold'),
              bg=b2bg, fg='black', padx=18, pady=10).pack(side=tk.LEFT, padx=8)
    tk.Button(bf, text="取消", command=lambda: _set('cancel'), font=(_fam, FBTN),
              bg='#E0E0E0', padx=28, pady=10).pack(side=tk.LEFT, padx=8)

    win.update_idletasks()
    w, h = win.winfo_width(), win.winfo_height()
    sw, sh = win.winfo_screenwidth(), win.winfo_screenheight()
    win.geometry(f"+{(sw - w) // 2}+{(sh - h) // 3}")
    win.wait_window()
    return result['v']

_pending_structuring_after_land = None  # (display_name, script_name, button)：地籍便民跑完要自動回來做的結構化

def _resume_structuring_after_land():
    """地籍便民查詢完成後，自動接續開啟原本要做的謄本結構化。"""
    global _pending_structuring_after_land
    pend = _pending_structuring_after_land
    _pending_structuring_after_land = None
    if not pend:
        return
    display_name, script_name, button = pend
    # 若此刻仍有子程式在跑（例如使用者又手動開了別的），就不硬插隊
    if is_running:
        update_message(f"[提示] 目前有其他程式執行中，請結束後再手動點【{display_name}】")
        return
    update_message("")
    update_message(f"[自動接續] 地籍便民已完成 → 準備開啟【{display_name}】")
    # 🔥 前置：建 0.謄本、可選匯入既有謄本、設定工具預設開該資料夾
    if _prep_transcript_source(display_name, script_name) is None:
        update_message(f"[提示] 已取消開啟【{display_name}】")
        return
    toggle_buttons(button, display_name, script_name)

def _case_transcript_pdfs():
    """目前案件(data.json 第一筆)0.謄本 裡的登記謄本 PDF(不含地籍圖、成果圖、標註檔)"""
    try:
        with open(get_data_json_path(), 'r', encoding='utf-8') as f:
            d0 = json.load(f)[0]
        folder = os.path.join(get_work_folder(f"{d0.get('area', '')}{d0.get('section', '')}-{d0.get('lot_number', '')}"), "0.謄本")
        return [os.path.join(folder, n) for n in os.listdir(folder)
                if n.lower().endswith(".pdf") and "謄本" in n and not any(k in n for k in ("地籍圖", "成果圖", "_標註"))]
    except Exception:
        return []


def _structured_problem():
    """目前案件的謄本結構化狀態：沒問題回 ""；否則回原因(給提示用)"""
    if not selected_json_path or not os.path.exists(selected_json_path):
        return "這個案件還沒做「謄本結構化」"
    try:
        ok, _w, d, t, order = check_data_consistency(selected_json_path)
        if d and t and not ok and not order:
            return f"目前選用的謄本結構化資料是【{t.get('area', '')}{t.get('section', '')}{_short_lot(t.get('lot_number', ''))}】，不是這個案件"
    except Exception:
        pass
    try:
        jt = os.path.getmtime(selected_json_path)
        newer = [p for p in _case_transcript_pdfs() if os.path.getmtime(p) > jt + 60]
        if newer:
            return f"0.謄本 有 {len(newer)} 份比結構化資料還新的謄本（重新調閱過），還沒結構化"
    except Exception:
        pass
    return ""


def _offer_structuring(reason, kind_hint=None, allow_continue_text=None, auto=False):
    """問要不要先做謄本結構化。回傳 'go'(使用者選直接繼續) / 'struct'(已幫他開結構化) / 'cancel'
    auto=True：剛從主程式調完謄本(11-27)→ 電子/電傳已知、謄本就是剛調的、案件就是目前這件
    → 只問「要不要轉」，不再選電子/電傳、不問批次、不問要不要從別處匯入謄本"""
    global _struct_auto
    if auto and kind_hint in _STRUCT_TOOLS:
        display, script = _STRUCT_TOOLS[kind_hint]
        ans = show_large_choice(
            "要接著轉成資料嗎？",
            f"{reason}\n\n要把這件「0.謄本」的謄本轉成資料、算土增稅嗎？\n"
            f"（會直接開「{display}」，謄本已經在「0.謄本」，不用再選檔案）",
            [("💰 轉成資料＋算土增稅", "#55B092"), ("先不要", "#9E9E9E")])
        if ans != 0:
            return "cancel"
        _struct_auto = True
        _guard_structuring(display, script,
                           structured_transcript_button if kind_hint == "電子" else telereport_structured_button)
        _struct_auto = False
        return "struct"
    opts = [("電子謄本結構化", "#1565C0"), ("電傳謄本結構化", "#00838F")]
    if kind_hint == "電傳":
        opts.reverse()
    if allow_continue_text:
        opts.append((allow_continue_text, "#757575"))
    opts.append(("取消" if allow_continue_text else "先不要", "#9E9E9E"))
    msg = (f"⚠ {reason}\n\n"
           "土地增值稅(財政部、高雄)要用「謄本結構化」的資料才算得出來。\n"
           "全國地政電子謄本 → 選「電子謄本結構化」；電傳資訊(光特)→ 選「電傳謄本結構化」。")
    ans = show_large_choice("要先做謄本結構化嗎？", msg, opts)
    if ans is None:
        return "cancel"
    label = opts[ans][0]
    if label == allow_continue_text:
        return "go"
    if label == "電子謄本結構化":
        _guard_structuring("電子謄本結構化", "GUI_transcript_pdf 1141021-01.py", structured_transcript_button)
    else:
        _guard_structuring("電傳謄本結構化", "GUI_telereport.py", telereport_structured_button)
    return "struct"


def _after_transcript_download(kind):
    """謄本調閱(電子/電傳)結束 → 還沒結構化(或有新謄本)就問要不要接著做結構化。
    11-17：什麼都沒建就直接調謄本 → 謄本都存在「下載的謄本」沒人管 → 問要不要轉資料＋算土增稅並自動建資料夾"""
    global _dl_watch, _struct_with_tax
    w, _dl_watch = _dl_watch, None
    if is_running:
        return
    watch = bool(w) and not continuous_mode_active
    if watch:
        kind = w.get("kind") or kind
        new = _dl_new_pdfs(w["t0"])
        if new:
            in_case = [] if w.get("no_case") else _case_new_pdfs(w["t0"])
            _dl_offer(new, kind, n_in_case=len(in_case))
            return
        if w.get("no_case"):
            return                          # 不建案件的那次沒調到東西 → 不要拿目前案件來問結構化
    reason = _structured_problem()
    if not reason:
        # 11-17：以前轉過資料，但這次又調了新謄本進 0.謄本(例：只有建物謄本 → 補調土地)→ 舊資料不含它們，問要不要重新轉＋算稅
        new_case = _case_new_pdfs(w["t0"]) if watch else []
        if new_case:
            _, name = _current_case_folder()
            names = "\n".join("　• " + os.path.basename(p) for p in new_case[:6]) + \
                    (f"\n　…共 {len(new_case)} 份" if len(new_case) > 6 else "")
            if show_large_choice(
                    "有新的謄本還沒轉成資料",
                    f"這次調了 {len(new_case)} 份新謄本，存進「{name}」的 0.謄本：\n{names}\n\n"
                    "這件以前轉過資料，但不包含這幾份。要把 0.謄本 全部重新轉成資料、算土增稅嗎？\n"
                    "（結構化程式的「💰 轉好後順便算土增稅」會先幫你勾好）",
                    [("💰 重新轉＋算土增稅", "#55B092"), ("先不用", "#9E9E9E")]) == 0:
                _case_struct_with_tax(kind)
        return
    if not _case_transcript_pdfs() and not (watch and _case_new_pdfs(w["t0"])):
        return
    update_message(f"[提醒] {kind}謄本調閱完成，{reason}")
    if watch:
        _struct_with_tax = True             # 轉好順便算土增稅(勾選預設打勾)
    _offer_structuring(f"{kind}謄本調閱完成。{reason}", kind_hint=kind, auto=watch)
    if not is_running:
        _struct_with_tax = False            # 選「先不要」→ 不留到下次


def _case_new_pdfs(t0):
    """目前案件 0.謄本 裡 t0 之後才出現的登記謄本 PDF(電傳檔名沒有「謄本」兩字也算；地籍圖、成果圖、標註檔不算)"""
    folder, _ = _current_case_folder()
    if not folder:
        return []
    d = os.path.join(folder, "0.謄本")
    try:
        out = [os.path.join(d, n) for n in os.listdir(d)
               if n.lower().endswith(".pdf") and not any(k in n for k in ("地籍圖", "成果圖", "_標註"))
               and _mtime(os.path.join(d, n)) >= t0 - 2]
    except OSError:
        return []
    return sorted(out, key=_mtime)


_transcript_source_dir = None  # 本次結構化要讓工具預設開啟的「0.謄本」路徑（供 toggle_buttons 組指令用）

def _ask_yesno_cancel_big(title, message):
    """大字版 是/否/取消 對話框，取代內建 messagebox.askyesnocancel（內建字無法放大）。
    回傳 True(是) / False(否) / None(取消或關閉)。視窗依內容自動調整大小，字放大也不會被裁切。"""
    dlg = tk.Toplevel(root)
    dlg.title(title)
    dlg.transient(root)
    dlg.configure(bg="white")
    result = [None]

    tk.Label(dlg, text=message, font=("Microsoft JhengHei", 14),
             bg="white", fg="#222222", justify="left", wraplength=560).pack(
             padx=28, pady=(24, 18), anchor="w")

    btn_frame = tk.Frame(dlg, bg="white")
    btn_frame.pack(pady=(0, 22))

    def _choose(v):
        result[0] = v
        dlg.destroy()

    tk.Button(btn_frame, text="是(Y)", command=lambda: _choose(True),
              font=("Microsoft JhengHei", 13, "bold"),
              bg="#4CAF50", fg="white", width=9, height=1).pack(side=tk.LEFT, padx=8)
    tk.Button(btn_frame, text="否(N)", command=lambda: _choose(False),
              font=("Microsoft JhengHei", 13),
              bg="#1976D2", fg="white", width=9, height=1).pack(side=tk.LEFT, padx=8)
    tk.Button(btn_frame, text="取消", command=lambda: _choose(None),
              font=("Microsoft JhengHei", 13),
              bg="#9E9E9E", fg="white", width=9, height=1).pack(side=tk.LEFT, padx=8)

    dlg.protocol("WM_DELETE_WINDOW", lambda: _choose(None))
    dlg.resizable(False, False)

    # 依內容自動計算大小並置中，避免字放大後被裁切
    dlg.update_idletasks()
    w = max(dlg.winfo_reqwidth(), 460)
    h = dlg.winfo_reqheight()
    x = (dlg.winfo_screenwidth() - w) // 2
    y = (dlg.winfo_screenheight() - h) // 3
    dlg.geometry(f"{w}x{h}+{x}+{y}")

    dlg.grab_set()
    dlg.focus_set()
    root.wait_window(dlg)
    return result[0]


def _prep_transcript_source(display_name, script_name, ask_import=True):
    """結構化前置：確保案件資料夾的「0.謄本」存在、可選把既有謄本複製進去，
       並設定結構化工具預設開啟「0.謄本」。
       回傳：路徑字串=成功(要設此來源)、'__SKIP__'=無案件資料夾照原本開、None=使用者取消不開。"""
    global _transcript_source_dir
    import json as _json
    import shutil as _shutil
    _transcript_source_dir = None

    # 1) 目前案件資料夾（data.json 第一筆）
    case_dir = None
    try:
        jp = get_data_json_path()
        if os.path.exists(jp):
            with open(jp, 'r', encoding='utf-8') as f:
                dl = _json.load(f)
            if dl:
                d0 = dl[0]
                fn = f"{d0.get('area','')}{d0.get('section','')}-{d0.get('lot_number','')}"
                if fn.strip('-'):
                    case_dir = get_work_folder(fn)
    except Exception:
        case_dir = None

    if not case_dir:
        # 沒有案件資料夾 → 不設 0.謄本，照原本方式開工具（不擋流程）
        return '__SKIP__'

    # 2) 確保 0.謄本 子資料夾
    trans_dir = os.path.join(case_dir, "0.謄本")
    try:
        os.makedirs(trans_dir, exist_ok=True)
    except Exception as e:
        messagebox.showerror("錯誤", f"建立「0.謄本」資料夾失敗：\n{e}")
        return None

    # 3) 詢問是否把已自行調閱的謄本複製進來(剛從主程式調好的就不問：謄本已經在 0.謄本)
    # 按鈕直接寫要做什麼(原本要對照「是／否／取消」的說明)
    while ask_import:
        pick = show_large_choice(
            f"{display_name}｜匯入既有謄本",
            "你是否已經自行調閱過謄本，想先把檔案複製進「0.謄本」再開始？\n\n"
            f"存放位置：\n{trans_dir}",
            [("選檔案複製進來", "#4CAF50"), ("不用，直接開啟工具", "#1976D2"), ("取消", "#9E9E9E")])
        if pick is None:
            return None  # 取消
        if pick != 0:
            break                       # 不用匯入，直接開工具
        if True:  # 選檔案複製進來
            try:
                cfg = load_config() or {}
            except Exception:
                cfg = {}
            init_dir = cfg.get("transcript_import_last_dir") or os.path.join(os.path.expanduser("~"), "Downloads")
            if not os.path.isdir(init_dir):
                init_dir = os.path.expanduser("~")
            files = filedialog.askopenfilenames(
                title="選擇已調閱的謄本檔（可多選，通常是 PDF）",
                initialdir=init_dir,
                filetypes=[("謄本檔 PDF", "*.pdf"), ("所有檔案", "*.*")])
            if not files:
                continue                # 選檔視窗按取消 → 回上一步(重新問要不要匯入)，不要直接開工具
            if files:
                copied, skipped = 0, 0
                for src in files:
                    try:
                        base = os.path.basename(src)
                        dst = os.path.join(trans_dir, base)
                        # 同名檔已存在且內容相同 → 略過；不同 → 加序號避免覆蓋
                        if os.path.exists(dst):
                            if os.path.getsize(dst) == os.path.getsize(src):
                                skipped += 1
                                continue
                            stem, ext = os.path.splitext(base)
                            n = 2
                            while os.path.exists(os.path.join(trans_dir, f"{stem}_{n}{ext}")):
                                n += 1
                            dst = os.path.join(trans_dir, f"{stem}_{n}{ext}")
                        _shutil.copy2(src, dst)
                        copied += 1
                    except Exception as e:
                        update_message(f"[複製失敗] {os.path.basename(src)}：{e}")
                update_message(f"[匯入] 已複製 {copied} 個謄本到「0.謄本」" + (f"（{skipped} 個已存在略過）" if skipped else ""))
                # 記住這次的來源資料夾，下次直接停在這
                try:
                    cfg["transcript_import_last_dir"] = os.path.dirname(files[0])
                    save_config(cfg, show_message=False)
                except Exception:
                    pass
            break

    # 4) 讓工具預設開「0.謄本」
    _set_struct_source(script_name, trans_dir)
    return trans_dir


def _set_struct_source(script_name, folder):
    """讓結構化工具一開就進 folder：電子謄本寫它的 settings.json(source_directory)；兩支都另外帶 --source-dir"""
    global _transcript_source_dir
    if script_name == "GUI_transcript_pdf 1141021-01.py":
        try:
            base_dir = os.path.dirname(sys.executable) if getattr(sys, 'frozen', False) else os.path.dirname(os.path.abspath(__file__))
            sf = os.path.join(base_dir, "settings.json")
            st = {}
            if os.path.exists(sf):
                with open(sf, 'r', encoding='utf-8') as f:
                    st = json.load(f) or {}
            st["source_directory"] = folder
            with open(sf, 'w', encoding='utf-8') as f:
                json.dump(st, f, ensure_ascii=False, indent=2)
        except Exception as e:
            update_message(f"[提示] 設定電子謄本結構化來源資料夾失敗（不影響開啟）：{e}")
    _transcript_source_dir = folder

def _guard_structuring(display_name, script_name, button):
    """謄本結構化按鈕的守門：啟動前先確認批次；關閉時直接放行。"""
    global _pending_structuring_after_land
    # 正在執行（這次點擊是要關閉）→ 直接交給 toggle_buttons 停止，不需確認
    if is_running:
        toggle_buttons(button, display_name, script_name)
        return
    auto = _struct_auto                 # 剛從主程式調完謄本(案件、謄本都確定了)
    choice = 'proceed' if auto else _confirm_batch_before_structuring(display_name)
    if choice == 'proceed':
        # 🔥 前置：建 0.謄本、可選匯入既有謄本、設定工具預設開該資料夾
        if _prep_transcript_source(display_name, script_name, ask_import=not auto) is None:
            return  # 使用者在匯入步驟按了取消
        toggle_buttons(button, display_name, script_name)
    elif choice == 'goto_land':
        # 🔥 記住待辦：地籍便民查完後，自動回來開啟原本要做的結構化（不必再手動點一次）
        _pending_structuring_after_land = (display_name, script_name, button)
        show_land_page()  # 切到地籍便民分頁，讓使用者看到執行狀態
        toggle_buttons(land_manual_button, "地籍便民系統-手動", "land.py")
    # cancel → 什麼都不做

structured_transcript_button_style = {
    'font': sub_page_font, 'width': SUB_PAGE_BUTTON_WIDTH, 'height': 1, 'relief': tk.RAISED,
    'borderwidth': 2, 'bg': '#1565C0', 'fg': 'white',  # 深藍色
    'activebackground': '#0D47A1', 'activeforeground': 'white'
}
structured_transcript_button = M.ModernButton(
    transcript_left_frame, text="電子謄本結構化",
    command=lambda: _guard_structuring("電子謄本結構化", "GUI_transcript_pdf 1141021-01.py", structured_transcript_button),
    **structured_transcript_button_style
)

# 🔥 電傳謄本結構化按鈕（藍綠色，與電子謄本結構化同屬「PDF 結構化」群）
telereport_structured_button_style = {
    'font': sub_page_font, 'width': SUB_PAGE_BUTTON_WIDTH, 'height': 1, 'relief': tk.RAISED,
    'borderwidth': 2, 'bg': '#00838F', 'fg': 'white',  # 藍綠色（Teal）
    'activebackground': '#006064', 'activeforeground': 'white'
}
telereport_structured_button = M.ModernButton(
    transcript_left_frame, text="電傳謄本結構化",
    command=lambda: _guard_structuring("電傳謄本結構化", "GUI_telereport.py", telereport_structured_button),
    **telereport_structured_button_style
)

# 【中欄 - 資料處理與土增稅】
# 🔥 讀取結構化JSON 已移到「功能分頁」左欄
# 🔥 財政部土增稅：淡金色按鈕
finance_button_style = {
    'font': sub_page_font, 'width': SUB_PAGE_BUTTON_WIDTH, 'height': 1, 'relief': tk.RAISED,
    'borderwidth': 2, 'bg': '#E6C547', 'fg': 'black',  # 淡金色
    'activebackground': '#D4B237', 'activeforeground': 'black'
}
finance_button = M.ModernButton(transcript_right_frame, text="財政部土增稅",
    command=lambda: toggle_buttons(finance_button, "財政部土增稅", "finance_tax.py"), **finance_button_style)
kaohsiung_tax_button = M.ModernButton(transcript_right_frame, text="高雄土增稅估算",
    command=lambda: toggle_buttons(kaohsiung_tax_button, "高雄土增稅估算", "kaohsiung_tax.py"), **sub_page_button_style)

# 【右欄 - 設定/編輯/返回】
# 🔥 暫時註釋帳號設定按鈕（未來可能會用到）
# config_manage_button = M.ModernButton(transcript_right_frame, text="帳號設定", command=lambda: open_config_manager(root, message_box, update_message), **sub_page_button_style)

# 🔥 地籍圖處理工具 - 動態尋找最新版本
def launch_cadastral_map_tool():
    """啟動地籍圖處理工具（自動尋找最新版本）"""
    import glob
    import subprocess
    import re

    try:
        # 🔥 取得程式所在目錄（與電子謄本結構化相同的方式）
        if getattr(sys, 'frozen', False):
            # 打包後：使用 exe 所在目錄
            base_dir = os.path.dirname(sys.executable)
        else:
            # 開發環境：使用程式檔案所在目錄
            base_dir = os.path.dirname(os.path.abspath(__file__))

        # 在程式所在目錄搜尋所有版本
        pattern = os.path.join(base_dir, "地籍圖處理工具*.exe")
        exe_files = glob.glob(pattern)

        if not exe_files:
            update_message("[錯誤] 找不到地籍圖處理工具")
            messagebox.showerror("錯誤", "找不到地籍圖處理工具\n\n請確認程式與地籍圖處理工具在同一目錄")
            return

        # 解析版本號並排序，找出最新版本
        def extract_version(filepath):
            """從檔名提取版本號用於比較"""
            filename = os.path.basename(filepath)
            # 支援格式：v0.9.1, v0.8.5a, _v0.7A 等
            match = re.search(r'[v_](\d+)\.(\d+)(?:\.(\d+))?([a-zA-Z])?', filename)
            if match:
                major = int(match.group(1))
                minor = int(match.group(2))
                patch = int(match.group(3)) if match.group(3) else 0
                suffix = match.group(4).lower() if match.group(4) else ''
                # 轉換為可比較的數字（suffix 轉換為 ASCII 值，空字串為 0）
                suffix_val = ord(suffix) if suffix else 0
                return (major, minor, patch, suffix_val)
            return (0, 0, 0, 0)

        # 按版本號排序，取最新的
        exe_files.sort(key=extract_version, reverse=True)
        latest_exe = exe_files[0]

        # 有目前案件 → 直接開該案的「0.謄本」(沒有就開案件資料夾)
        args = [latest_exe]
        try:
            import json as _json
            jp = get_data_json_path()
            if os.path.exists(jp):
                with open(jp, 'r', encoding='utf-8') as f:
                    dl = _json.load(f)
                if dl:
                    d0 = dl[0]
                    fn = f"{d0.get('area','')}{d0.get('section','')}-{d0.get('lot_number','')}"
                    if fn.strip('-'):
                        case_dir = get_work_folder(fn)
                        for d in (os.path.join(case_dir, "0.謄本"), case_dir):
                            if os.path.isdir(d):
                                args.append(d)
                                break
        except Exception:
            pass
        update_message(f"啟動地籍圖處理工具：{os.path.basename(latest_exe)}" + (f"（開啟 {args[1]}）" if len(args) > 1 else ""))
        _p = subprocess.Popen(args)
        _cfw.setdefault("ext_procs", []).append(_p)   # 12-10 工具關了才帶下一步(_cf_quiet)
        _show_launch_popup(os.path.splitext(os.path.basename(latest_exe))[0], _p)

    except Exception as e:
        update_message(f"[錯誤] 啟動地籍圖處理工具失敗：{e}")
        messagebox.showerror("錯誤", f"啟動地籍圖處理工具失敗：\n{e}")

# 🔥 地籍圖處理工具按鈕（深紫色）— 與「電傳謄本結構化」的青色明顯區隔
cadastral_map_tool_button_style = {
    'font': sub_page_font, 'width': SUB_PAGE_BUTTON_WIDTH, 'height': 1, 'relief': tk.RAISED,
    'borderwidth': 2, 'bg': '#7B1FA2', 'fg': 'white',  # 深紫色
    'activebackground': '#6A1B9A', 'activeforeground': 'white'
}
cadastral_map_tool_button = M.ModernButton(
    transcript_right_frame,
    text="地籍圖處理工具",
    command=launch_cadastral_map_tool,
    **cadastral_map_tool_button_style
)

transcript_back_button = M.ModernButton(transcript_right_frame, text="回至主頁", command=show_main_page, **sub_page_button_style)

# 🔥 腳本名稱到按鈕的映射（用於連續模式）
script_to_button_map = {}  # 將在按鈕定義後初始化

def _short_dt(s):
    """縮短標題列時間戳：20260611_1845 -> 06/11 18:45
    （保留月日時分，足以分辨 output 內同地段地號的多份結構化檔，又不會太長）"""
    import re
    m = re.match(r'\d{4}(\d{2})(\d{2})_(\d{2})(\d{2})', str(s or ''))
    if m:
        return f"{m.group(1)}/{m.group(2)} {m.group(3)}:{m.group(4)}"
    return s


def simplify_lot_number(lot_string):
    """簡化地號顯示，與標題列第一行格式一致：
    鳳山區鳳青段 0169-0000地號 / 鳳山區鳳青段-0169-0000 -> 鳳山區鳳青段-169
    苓雅區林興段-0400-0010 -> 苓雅區林興段-400-10
    """
    import re

    # 匹配格式：XX區XX段（後面接 空白或「-」）0000-0000（地號/建號）
    match = re.search(r'(.+?段)\s*-?\s*(\d+)(?:-(\d+))?(?:地號|建號)?', lot_string)
    if match:
        district_section = match.group(1)  # 鳳山區鳳青段
        main_num = int(match.group(2))     # 169 (去除前導0)
        sub_num_str = match.group(3)      # 可能是 None 或 "0000"

        if sub_num_str:
            sub_num = int(sub_num_str)
            if sub_num == 0:
                return f"{district_section}-{main_num}"
            else:
                return f"{district_section}-{main_num}-{sub_num}"
        else:
            return f"{district_section}-{main_num}"

    return lot_string  # 如果格式不符，返回原字串

# 主頁面所有按鈕 - 🔥 更新：移除 start_nlscmaps_button, start_planning_button，加入 land_use_zone_button, edit_object_data_button
main_page_buttons = [
    start_land_use_button, start_important_facility_button, start_V523_button,
    start_land_button, land_use_zone_button,
    start_land_partition_button, start_mapping_button, real_estate_price_button, transcript_button,
    continuous_mode_button, utility_button, edit_object_data_button
]
real_estate_page_buttons = [interior_button, price104_button, real_estate_back_button]
transcript_page_buttons = [
    hinet_button, qpt_hinet_button, structured_transcript_button, telereport_structured_button,
    finance_button, kaohsiung_tax_button,
    # config_manage_button,  # 🔥 已註釋
    cadastral_map_tool_button, transcript_back_button
]
all_buttons = main_page_buttons + real_estate_page_buttons + transcript_page_buttons + land_use_page_buttons + building_license_page_buttons + land_page_buttons

# 🔥 初始化腳本名稱到按鈕的映射 - 更新：nlscmaps.py, urbangis.py 改用分頁按鈕，新增 luz.py
script_to_button_map = {
    "land.py": land_manual_button,
    "nlma.py": building_license_kh_button,  # 🔥 改：nlma.py 對應到次頁面的「高雄市」按鈕
    "gbmap.py": start_important_facility_button,
    "fulllife_facility.py": start_important_facility_button,
    "V523.py": start_V523_button,
    "nlscmaps.py": land_use_nlscmaps_button,  # 🔥 改用土地使用分區分頁中的按鈕
    "urbangis.py": land_use_urbangis_button,  # 🔥 改用土地使用分區分頁中的按鈕
    "luz.py": land_use_luz_button,  # 🔥 新增：全國土地使用分區
    "tcdmap.py": start_land_partition_button,
    "geologycloud.py": start_mapping_button,
    "interior_price.py": interior_button,
    "price104.py": price104_button,
    "hinet.py": hinet_button,
    "qpt_hinet.py": qpt_hinet_button,
    "GUI_transcript_pdf 1141021-01.py": structured_transcript_button,
    "GUI_telereport.py": telereport_structured_button,
    "read_json": read_json_button,
    "finance_tax.py": finance_button,
    "kaohsiung_tax.py": kaohsiung_tax_button,
}

# 🔥 腳本名稱到頁面的映射（用於連續模式自動切換頁面）
script_to_page_map = {
    # 實價登錄子頁面
    "interior_price.py": "real_estate",
    "price104.py": "real_estate",
    # 謄本與土增稅子頁面
    "hinet.py": "transcript",
    "qpt_hinet.py": "transcript",
    "GUI_transcript_pdf 1141021-01.py": "transcript",
    "GUI_telereport.py": "transcript",
    "read_json": "transcript",
    "finance_tax.py": "transcript",
    "kaohsiung_tax.py": "transcript",
    "edit_data": "transcript",
    # 🔥 土地使用分區子頁面
    "nlscmaps.py": "land_use",
    "urbangis.py": "land_use",
    "luz.py": "land_use",
    # 🔥 使用執照查詢子頁面
    "nlma.py": "building_license",
    "nlma_nbupic.py": "building_license",
    # 🔥 地籍便民系統子頁面
    "land.py": "land",
    "land_auto.py": "land",
}

# 🔥 主頁面排列（新順序）
# 左邊 4 個：地籍便民系統、謄本與土增稅、使用執照查詢、重要設施查詢
start_land_button.pack(fill=tk.X, pady=3)
transcript_button.pack(fill=tk.X, pady=3)  # 🔥 移至左側
start_land_use_button.pack(fill=tk.X, pady=3)
start_important_facility_button.pack(fill=tk.X, pady=3)

# 中間 4 個 - 🔥 土地使用分區取代國土測繪圖資，V523 系統移至此處
land_use_zone_button.pack(fill=tk.X, pady=3)
start_V523_button.pack(fill=tk.X, pady=3)
start_land_partition_button.pack(fill=tk.X, pady=3)
start_mapping_button.pack(fill=tk.X, pady=3)

# 右邊 4 個：實價登錄、編輯物件資料、連續模式、功能分頁
real_estate_price_button.pack(fill=tk.X, pady=3)
edit_object_data_button.pack(fill=tk.X, pady=3)  # 🔥 編輯物件資料移至主頁右側
continuous_mode_button.pack(fill=tk.X, pady=3)
utility_button.pack(fill=tk.X, pady=3)  # 🔥 功能分頁按鈕

# 實價登錄頁面排列
interior_button.pack(fill=tk.X, pady=3)
price104_button.pack(fill=tk.X, pady=3)
real_estate_back_button.pack(fill=tk.X, pady=3)

# 🔥 功能分頁排列
# 🔥 左右兩欄各 4 個按鈕（中間留空作為間距）
# 左欄：載入案件、讀取結構化JSON、匯入封存、匯出封存
utility_load_data_button.pack(fill=tk.X, pady=4)
read_json_button.pack(fill=tk.X, pady=4)
utility_import_archive_button.pack(fill=tk.X, pady=4)
utility_export_archive_button.pack(fill=tk.X, pady=4)
# 右欄：修改帳密、Chrome縮放設定、開啟工作資料夾、回至主頁
utility_credential_button.pack(fill=tk.X, pady=4)
utility_zoom_button.pack(fill=tk.X, pady=4)
utility_open_folder_button.pack(fill=tk.X, pady=4)
utility_back_button.pack(fill=tk.X, pady=4)

# 🔥 土地使用分區分頁排列
# 左欄：國土測繪圖資、高雄都市計畫
land_use_nlscmaps_button.pack(fill=tk.X, pady=3)
land_use_urbangis_button.pack(fill=tk.X, pady=3)
# 中欄：全國土地使用分區
land_use_luz_button.pack(fill=tk.X, pady=3)
# 右欄：回至主頁
land_use_back_button.pack(fill=tk.X, pady=3)

# 🔥 使用執照查詢分頁排列
# 左欄：高雄市
building_license_kh_button.pack(fill=tk.X, pady=3)
# 中欄：屏東縣、台南市
building_license_pt_button.pack(fill=tk.X, pady=3)
building_license_tn_button.pack(fill=tk.X, pady=3)
# 右欄：回主選單
building_license_back_button.pack(fill=tk.X, pady=3)

# 🔥 地籍便民系統分頁排列：左 地籍便民系統-手動／中 地籍便民-舊版、新版／右 回主選單
land_manual_button.pack(fill=tk.X, pady=3)
land_auto_old_button.pack(fill=tk.X, pady=3)
land_auto_new_button.pack(fill=tk.X, pady=3)
land_back_button.pack(fill=tk.X, pady=3)

# 謄本專區頁面排列（兩欄）
# 兩欄後左右空間較大 → 把按鈕加寬（只針對此分頁，不動共用 style），並填滿欄寬使其等長
_TRANSCRIPT_BTN_W = SUB_PAGE_BUTTON_WIDTH + 12
for _b in (hinet_button, structured_transcript_button, qpt_hinet_button, telereport_structured_button,
           finance_button, kaohsiung_tax_button, cadastral_map_tool_button, transcript_back_button):
    _b.config(width=_TRANSCRIPT_BTN_W)

# 【左欄】調閱來源 + 其對應的結構化工具，分上下兩組
# ── 左上：全國地政電子謄本（調閱）＋ 電子謄本結構化 ──
hinet_button.pack(fill=tk.X, pady=3)
structured_transcript_button.pack(fill=tk.X, pady=3)
# ── 分隔線：區隔上下兩組 ──
tk.Frame(transcript_left_frame, height=2, bg="#90A4AE").pack(fill="x", padx=10, pady=(8, 6))
# ── 左下：電傳資訊系統(光特)（調閱）＋ 電傳謄本結構化 ──
qpt_hinet_button.pack(fill=tk.X, pady=3)
telereport_structured_button.pack(fill=tk.X, pady=3)

# 【右欄】由上至下：財政部土增稅、高雄土增稅、地籍圖處理工具、回主頁
finance_button.pack(fill=tk.X, pady=3)
kaohsiung_tax_button.pack(fill=tk.X, pady=3)
cadastral_map_tool_button.pack(fill=tk.X, pady=3)  # 🔥 地籍圖處理工具
transcript_back_button.pack(fill=tk.X, pady=3)

# 🎨 新外觀：會打開分頁的按鈕右側標「›」；同一頁的按鈕字級統一(字太長時整頁一起縮)
for _b in (transcript_button, land_use_zone_button, real_estate_price_button, utility_button, start_land_use_button,
           start_land_button):
    _b.page = True
# 原本灰白的按鈕各給一個色系(整頁都有顏色才協調)；回主頁統一灰藍
for _b, _c in ((start_land_use_button, M.INDIGO), (start_important_facility_button, M.TEAL),
               (start_V523_button, M.SLATE), (start_land_partition_button, M.CYAN), (start_mapping_button, M.BROWN),
               (interior_button, M.CYAN), (price104_button, M.PINK),
               (kaohsiung_tax_button, M.AMBER), (finance_button, "#A88600"),
               (cadastral_map_tool_button, M.PURPLE),
               # 功能分頁：同一套色票
               (utility_load_data_button, M.BLUE), (read_json_button, M.CYAN),
               (utility_import_archive_button, M.GREEN), (utility_export_archive_button, M.TEAL),
               (utility_credential_button, M.AMBER), (utility_zoom_button, M.INDIGO),
               (utility_open_folder_button, M.BROWN),
               # 土地使用分區分頁
               (land_use_nlscmaps_button, M.BLUE), (land_use_urbangis_button, M.GREEN),
               (land_use_luz_button, M.INDIGO),
               (building_license_kh_button, M.CYAN), (building_license_pt_button, M.TEAL),
               (building_license_tn_button, M.AMBER),
               # 地籍便民分頁
               (land_manual_button, "#E07000"), (land_auto_old_button, M.BLUE), (land_auto_new_button, M.GREEN)):
    _b.color = _c
# 謄本頁：調閱(實心)＋對應的結構化(淡色)同一色系 —— 電子＝藍、電傳＝青綠
for _b, _c, _solid in ((hinet_button, M.BLUE, True), (structured_transcript_button, M.BLUE, False),
                       (qpt_hinet_button, M.TEAL, True), (telereport_structured_button, M.TEAL, False)):
    _b.color, _b.filled = _c, _solid
for _grp in (main_page_buttons, real_estate_page_buttons, transcript_page_buttons, utility_page_buttons,
             land_use_page_buttons, building_license_page_buttons, land_page_buttons):
    M.uniform_group(_grp)
# 謄本頁分隔線改成細淡線
for _w in transcript_left_frame.winfo_children():
    if _w.winfo_class() == "Frame":
        _w.configure(bg=M.LINE, height=max(1, M.px(1)))


def start_subprocess(button, script_name):
    global is_running, process, selected_json_path, json_dir, current_running_button, _struct_with_tax, _dl_watch, \
        _fetch_no_case, _fetch_land_only
    _sync_data_json_ui()      # 子程式讀主檔 → 先確認兩份 data.json 一致

    # 🔥 設定當前執行的按鈕（用於追蹤執行狀態和更新標題）
    current_running_button = button

    # 調謄本：記下開始時間，結束後看「下載的謄本」有沒有這次新調的(沒有案件時謄本都存在那裡)
    _dl_watch = ({"t0": time.time(), "kind": "電子" if script_name == "hinet.py" else "電傳", "no_case": _fetch_no_case}
                 if script_name in ("hinet.py", "qpt_hinet.py") else None)

    try:
        # 🔥 取得腳本的正確路徑（支援 PyInstaller 打包）
        script_path = get_resource_path(script_name)

        # 🔥 電傳謄本結構化在子資料夾，開發模式需修正路徑（打包模式走獨立 exe，不經此處）
        if script_name == "GUI_telereport.py" and not getattr(sys, 'frozen', False):
            _tele_dev = os.path.join(os.path.dirname(os.path.abspath(__file__)), '電傳謄本系統', '程式碼', 'GUI_telereport.py')
            if os.path.isfile(_tele_dev):
                script_path = _tele_dev

        # 🔥 尋找最新版本的結構化工具 exe（電子謄本 / 電傳 共用，與連續模式共用邏輯）
        def find_latest_transcript_exe_local(base_dir, prefix="電子謄本結構化"):
            """在指定目錄尋找最新版本的 {prefix}.exe"""
            import glob
            import re

            pattern = os.path.join(base_dir, f"{prefix}*.exe")
            exe_files = glob.glob(pattern)
            pattern_subdir = os.path.join(base_dir, f"{prefix}*", f"{prefix}*.exe")
            exe_files += glob.glob(pattern_subdir)

            if not exe_files:
                return None

            def extract_version(filepath):
                filename = os.path.basename(filepath)
                match = re.search(r'[v_](\d+)\.(\d+)(?:\.(\d+))?([a-zA-Z])?', filename)
                if match:
                    major = int(match.group(1))
                    minor = int(match.group(2))
                    patch = int(match.group(3)) if match.group(3) else 0
                    suffix = match.group(4).lower() if match.group(4) else ''
                    suffix_val = ord(suffix) if suffix else 0
                    return (major, minor, patch, suffix_val)
                return (0, 0, 0, 0)

            exe_files.sort(key=extract_version, reverse=True)
            return exe_files[0]

        # 🔥 修正：在打包環境中使用嵌入式 Python 執行子程式
        if getattr(sys, 'frozen', False):
            # 🔥 特殊處理：電子謄本結構化 / 電傳謄本結構化 都是獨立 exe（自動尋找最新版本）
            if script_name in ("GUI_transcript_pdf 1141021-01.py", "GUI_telereport.py"):
                base_dir = os.path.dirname(sys.executable)
                tool_name = "電傳謄本結構化" if script_name == "GUI_telereport.py" else "電子謄本結構化"
                latest_exe = find_latest_transcript_exe_local(base_dir, tool_name)

                if latest_exe:
                    cmd = [latest_exe]
                    update_message(f"啟動{tool_name}：{os.path.basename(latest_exe)}")
                else:
                    update_message(f"[錯誤] 找不到{tool_name}.exe")
                    is_running = False
                    enable_all_buttons()
                    return
            else:
                # 打包環境：使用 python_embedded 資料夾中的 Python
                # 🔥 使用 pythonw.exe（不顯示 CMD 視窗）
                # 🔥 hinet.py 和 qpt_hinet.py 已改用 GUI 對話框，不需要 CMD
                python_embedded = os.path.join(os.path.dirname(sys.executable), 'python_embedded', 'pythonw.exe')
                if os.path.exists(python_embedded):
                    cmd = [python_embedded, script_path]
                else:
                    # 如果找不到嵌入式 Python，顯示錯誤訊息
                    update_message("[錯誤] 找不到 Python 執行環境，請確認打包是否完整")
                    is_running = False
                    enable_all_buttons()
                    return
        else:
            # 開發環境：使用系統 Python
            cmd = [sys.executable, script_path]

        # 🔥 傳遞基準目錄給子程式（data.json 和工作資料夾的位置）
        if getattr(sys, 'frozen', False):
            base_dir = os.path.dirname(sys.executable)
        else:
            base_dir = os.path.dirname(os.path.abspath(__file__))
        cmd += ['--base-dir', base_dir]

        # 謄本結構化：一開就進案件的 0.謄本(單項工具＝暫存資料夾)。原本只有連續模式有帶，手動按的電傳不會自己進去
        if script_name in ("GUI_telereport.py", "GUI_transcript_pdf 1141021-01.py") and _transcript_source_dir \
                and _transcript_source_dir != '__SKIP__':
            cmd += ['--source-dir', _transcript_source_dir]
        if script_name in ("GUI_telereport.py", "GUI_transcript_pdf 1141021-01.py") and _struct_with_tax:
            cmd += ['--with-tax']           # 結構化程式的「💰 轉好後順便算土增稅」預設打勾
        _struct_with_tax = False
        if script_name in ("hinet.py", "qpt_hinet.py") and _fetch_no_case:
            cmd += ['--no-case']            # 「📥 調謄本(不建案件)」：不帶入目前案件、謄本全部存「下載的謄本」
        _fetch_no_case = False
        if script_name in ("hinet.py", "qpt_hinet.py") and _fetch_land_only:
            cmd += ['--land-only']          # 只有建物謄本 → 補調土地：只帶地號、不帶建號(不重複買建物謄本)
        _fetch_land_only = False

        # 🔥 nlma_nbupic.py：依被點擊的按鈕帶入對應的 --city（屏東縣 / 臺南市 / 未來其他 NBUPIC 縣市）
        if script_name == "nlma_nbupic.py":
            city_for_btn = NLMA_NBUPIC_CITY_FOR_BUTTON.get(id(button))
            if city_for_btn:
                cmd += ['--city', city_for_btn]
                update_message(f"[NBUPIC] 將查詢「{city_for_btn}」")

        # 🔥 地籍便民自動截圖：依按鈕帶 --ver(舊版 / 最新版)
        if script_name == "land_auto.py":
            ver = LAND_AUTO_VER_FOR_BUTTON.get(id(button), "old")
            cmd += ['--ver', ver]
            update_message(f"[地籍便民] 自動截圖（{'舊版' if ver == 'old' else '最新版'}）：讀 data.json 逐筆定位後截圖存檔")

        # 🔥 實價登錄(內政部/104)：查「買賣」還是「租賃」— 物件編輯器有填交易類型就照它；
        #    沒填(常見：實價先做、物調表後做)就問使用者，結果用 --deal 交給子程式(檔名也會標 -買賣/-租賃)
        if script_name in ("interior_price.py", "price104.py"):
            deal = _lvr_case_deal()
            if deal:
                update_message(f"[實價登錄] 物件編輯器的交易類型 → 查「{deal}」實價")
            else:
                ans = show_large_choice(
                    "實價登錄：查買賣還是租賃？",
                    "這個案件在物件編輯器還沒填「交易類型」。\n\n要查哪一種實價？\n"
                    "（填好交易類型後，下次就不會再問）",
                    [("買賣（售件）", "#4CAF50"), ("租賃（租件）", "#F44336"), ("兩種都查", "#1E63B5"), ("取消", "#9E9E9E")])
                if ans is None:
                    update_message("[已取消] 未啟動實價登錄")
                    is_running = False
                    original_text = button.cget("text").replace("關閉 ", "")
                    button.config(text=original_text)
                    enable_all_buttons()
                    return
                deal = ("買賣", "租賃", "兩者")[ans]
                update_message("[實價登錄] 買賣、租賃兩種都查（檔名各自標 -買賣／-租賃）" if deal == "兩者"
                               else f"[實價登錄] 查「{deal}」實價")
            cmd += ['--deal', deal]

        # 🔥 全國土地使用分區 / V523：開多選對話框讓使用者勾選要執行哪幾筆
        if script_name in ("luz.py", "V523.py"):
            _tool_label = "全國土地使用分區" if script_name == "luz.py" else "V523 系統"
            try:
                data_json_path = get_data_json_path()
                if os.path.exists(data_json_path):
                    with open(data_json_path, 'r', encoding='utf-8') as f:
                        luz_data = json.load(f)
                    if isinstance(luz_data, list) and len(luz_data) > 1:
                        intro = (
                            f"偵測到 data.json 共 {len(luz_data)} 筆地號。\n"
                            f"請勾選要執行的筆次（預設全選）。可用下方按鈕或快捷鍵：\n"
                            f"  全選(A)  全不選(N)  只第一筆(F)  Enter=執行  Esc=取消"
                        )
                        selected_indices = show_lot_selection_dialog(
                            f"【{_tool_label}】選擇要執行的地號",
                            intro,
                            luz_data
                        )
                        if selected_indices is None:
                            update_message(f"[已取消] 未啟動【{_tool_label}】")
                            is_running = False
                            original_text = button.cget("text").replace("關閉 ", "")
                            button.config(text=original_text)
                            enable_all_buttons()
                            return
                        if len(selected_indices) == 0:
                            update_message("[已取消] 未選任何筆，未啟動")
                            is_running = False
                            original_text = button.cget("text").replace("關閉 ", "")
                            button.config(text=original_text)
                            enable_all_buttons()
                            return

                        idx_str = ",".join(str(i) for i in selected_indices)
                        cmd += ['--indices', idx_str]
                        if len(selected_indices) == len(luz_data):
                            update_message(f"[全部] 將執行全部 {len(luz_data)} 筆")
                        elif len(selected_indices) == 1:
                            only_one = luz_data[selected_indices[0]]
                            update_message(
                                f"[單筆] 只執行第 {selected_indices[0]+1} 筆："
                                f"{only_one.get('area','')}{only_one.get('section','')} {only_one.get('lot_number','')}"
                            )
                        else:
                            update_message(f"[自選] 將執行 {len(selected_indices)} / {len(luz_data)} 筆")
            except Exception as e:
                update_message(f"[警告] 讀取 data.json 判斷查詢範圍失敗：{e}")

        # 🔥 地籍便民系統：若 data.json 已有資料，詢問是否接續之前的查詢
        if script_name == "land.py":
            try:
                data_json_path = get_data_json_path()
                if os.path.exists(data_json_path):
                    with open(data_json_path, 'r', encoding='utf-8') as f:
                        existing_data = json.load(f)
                    if isinstance(existing_data, list) and existing_data:
                        first = existing_data[0]
                        last = existing_data[-1]
                        first_desc = f"{first.get('city','')} {first.get('area','')}{first.get('section','')} {first.get('lot_number','')}"
                        last_desc = f"{last.get('city','')} {last.get('area','')}{last.get('section','')} {last.get('lot_number','')}"
                        count = len(existing_data)

                        # 只有一筆時，第一筆等於最後一筆，不重複顯示
                        if count == 1:
                            detail_text = f"目前僅有 1 筆：{first_desc}"
                        else:
                            detail_text = (
                                f"共 {count} 筆\n"
                                f"第一筆（決定資料夾名稱）：{first_desc}\n"
                                f"最後一筆（上次停在此）：{last_desc}"
                            )

                        choice = show_large_yesnocancel(
                            "接續之前的查詢？",
                            f"偵測到 data.json 已有紀錄：\n\n"
                            f"{detail_text}\n\n"
                            f"接續查詢 → 新資料會加在最後一筆之後\n"
                            f"重新開始 → data.json 將被新的第一筆取代\n"
                            f"取消操作 → 不啟動地籍便民系統",
                            yes_text="接續查詢",
                            no_text="重新開始",
                            cancel_text="取消操作"
                        )
                        if choice is None:
                            # 取消 → 不啟動 land.py，還原按鈕文字
                            update_message("[取消] 使用者取消啟動地籍便民系統")
                            is_running = False
                            # 還原按鈕文字（去掉 toggle_buttons 在啟動前加的「關閉 」前綴）
                            if button:
                                try:
                                    cur_text = button.cget("text")
                                    if cur_text.startswith("關閉 "):
                                        restored = cur_text.replace("關閉 ", "", 1)
                                        # 地籍便民系統有特殊橙色樣式
                                        if button == start_land_button:
                                            button.config(text=restored, **priority_button_style)
                                        else:
                                            button.config(text=restored)
                                except Exception:
                                    pass
                            if continuous_mode_active:
                                if current_running_button:
                                    current_running_button = None
                                schedule_next_script()
                            else:
                                enable_all_buttons()
                            return
                        elif choice is True:
                            cmd += ['--resume']
                            update_message(f"[接續模式] 保留原有 {count} 筆（上次停在 {last_desc}）")
                        else:
                            update_message("[重新開始] 新的第一筆查詢會取代既有 data.json")
            except Exception as e:
                update_message(f"[警告] 讀取 data.json 判斷接續狀態失敗：{e}")

        # 稅務腳本帶入 JSON 參數
        if script_name in ('kaohsiung_tax.py', 'finance_tax.py'):
            if selected_json_path:
                cmd += ['--json', selected_json_path]
            else:
                cmd += ['--json-dir', json_dir or JSON_DIR_DEFAULT]
        if script_name == 'finance_tax.py':
            cmd += ['--calc']           # 主程式按鈕：程式直接算(不開財政部網站)；連續模式的附件查詢仍走財政部網站

        # 🔥 設定環境變數以隔離 Python 路徑
        env = os.environ.copy()
        # 🔥 強制子程式 stdout/stderr 用 UTF-8（避免 Windows CP950 與 Popen encoding='utf-8' 不一致）
        env['PYTHONIOENCODING'] = 'utf-8'
        cwd = None
        if getattr(sys, 'frozen', False):
            # 打包環境：設定環境變數只使用 python_embedded
            python_embedded_dir = os.path.join(os.path.dirname(sys.executable), 'python_embedded')
            internal_dir = os.path.join(os.path.dirname(sys.executable), '_internal')
            env['PYTHONHOME'] = python_embedded_dir
            # 🔥 設定 PYTHONPATH 讓子程式能 import：
            # 1. _internal 中的模組（base_dir_helper等）
            # 2. python_embedded 中的套件（PyPDF2等）
            python_site_packages = os.path.join(python_embedded_dir, 'Lib', 'site-packages')
            env['PYTHONPATH'] = internal_dir + os.pathsep + python_site_packages
            # 禁用用戶 site-packages
            env['PYTHONNOUSERSITE'] = '1'
            # 🔥 設定工作目錄為 _internal，讓子程式能找到同目錄的模組
            # 雖然 cwd 在 _internal，但 --base-dir 參數會告訴子程式主程式目錄在哪
            cwd = internal_dir
            print(f"[DEBUG] 子程式工作目錄: {cwd}")
            print(f"[DEBUG] 子程式 BASE_DIR 參數: {base_dir}")

        # 🔥 隱藏子程式的 CMD 視窗（Windows）
        startupinfo = None
        if sys.platform == 'win32':
            startupinfo = subprocess.STARTUPINFO()
            startupinfo.dwFlags |= subprocess.STARTF_USESHOWWINDOW
            startupinfo.wShowWindow = subprocess.SW_HIDE

        process = subprocess.Popen(
            cmd, stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
            text=True, encoding='utf-8', errors='replace',  # errors='replace' 容錯：非 UTF-8 byte 變 ?
            bufsize=1, universal_newlines=True, env=env, cwd=cwd,
            startupinfo=startupinfo
        )
        is_running = True
        _steplog_start(button)   # 12-10 步驟紀錄：關掉程式/當掉沒跑完，回到案件時會提醒
        # 🔥 外部工具 exe(電子/電傳謄本結構化…)啟動要等好幾秒 → 跳「正在啟動…」小視窗
        if cmd and str(cmd[0]).lower().endswith(".exe") and "python" not in os.path.basename(str(cmd[0])).lower():
            _show_launch_popup(os.path.splitext(os.path.basename(str(cmd[0])))[0], process)
        threading.Thread(target=read_output, args=(process,), daemon=True).start()
    except Exception as e:
        update_message(f"[錯誤] 啟動程序失敗: {str(e)}")
        is_running = False
        enable_all_buttons()

def exit_subprocess(button):
    global is_running, process, current_running_button
    _steplog_end("cancel")
    # 🔥 先將 is_running 設為 False，讓 read_output 線程停止讀取新輸出
    is_running = False

    # 🔥 手動關閉時也要隱藏進度條
    hide_task_progress()

    if process:
        # update_message("正在終止該程序及其相關進程...")
        # 🔥 給 read_output 線程一點時間來停止
        time.sleep(0.1)
        kill_subprocess_and_children(process)

        # 🔥 顯示手動關閉的結束訊息（帶工具名稱，較友善；不顯示「返回碼」術語）
        try:
            _tool = (button.cget('text') if button else '').replace('關閉 ', '').strip()
        except Exception:
            _tool = ''
        update_message(f"🔧 已手動關閉：{_tool}" if _tool else "🔧 已手動關閉")
        update_message("")
        update_divider("＊")
        update_message("")

        # 🔥 如果是 land.py 手動關閉，也要更新視窗標題
        if current_running_button in (start_land_button, land_manual_button):
            root.after(100, update_title_from_data_json)
            root.after(700, lambda: _recheck_transcript_link(unlink=True))
        # 調謄本調完按「關閉」才結束 → 一樣看「下載的謄本」有沒有這次新調的(只做這件，其他照舊)
        if current_running_button in (hinet_button, qpt_hinet_button):
            root.after(1500, _dl_after_manual_close)

        try:
            downloads_dir = os.path.join(os.getcwd(), "downloads")
            if os.path.exists(downloads_dir):
                for file in os.listdir(downloads_dir):
                    if file.startswith("AnalysisReport") and file.endswith(".pdf"):
                        try:
                            os.remove(os.path.join(downloads_dir, file))
                        except Exception:
                            pass
        except Exception:
            pass
    original_text = button.cget("text").replace("關閉 ", "")

    # 🔥 根據是否在連續模式來決定按鈕狀態
    if continuous_mode_active:
        # 連續模式：恢復按鈕文字並禁用，然後跳到下一個腳本
        button.config(text=original_text, state=tk.DISABLED)
        current_running_button = None
        update_message("程序已終止，將跳過此腳本並執行下一個...")
        # 觸發下一個腳本
        schedule_next_script()
    else:
        # 非連續模式：正常啟用所有按鈕
        button.config(text=original_text)
        enable_all_buttons()
        # update_message("程序已完全終止，按鈕狀態已重置")

def _format_duration(seconds):
    """秒數轉可讀格式：1h 23m / 45m 12s / 30s"""
    seconds = max(0, int(seconds))
    h = seconds // 3600
    m = (seconds % 3600) // 60
    s = seconds % 60
    if h > 0:
        return f"{h}h {m:02d}m"
    if m > 0:
        return f"{m}m {s:02d}s"
    return f"{s}s"

def show_task_progress():
    """顯示進度條（插到訊息區上方）"""
    try:
        task_progress_frame.pack(side=tk.TOP, fill=tk.X, padx=10, pady=(2, 2), before=frame_middle)
    except Exception:
        pass

def hide_task_progress():
    """隱藏進度條"""
    try:
        task_progress_frame.pack_forget()
    except Exception:
        pass

def update_task_progress(current, total, elapsed_sec, eta_sec):
    """根據子程式送來的數字更新進度條"""
    try:
        if total <= 0:
            return
        pct = (current / total) * 100
        task_progress_bar['value'] = pct
        elapsed_str = _format_duration(elapsed_sec)
        eta_str = _format_duration(eta_sec) if eta_sec > 0 else "估算中"
        task_progress_label.config(
            text=f"進度：{current}/{total} ({pct:.1f}%)    已跑 {elapsed_str}    預估剩餘 {eta_str}"
        )
    except Exception as e:
        print(f"[進度更新錯誤] {e}")

def handle_progress_message(current, total, elapsed, eta):
    """處理子程式傳來的 __PROGRESS__ 訊號"""
    if current == 0:
        show_task_progress()
    update_task_progress(current, total, elapsed, eta)
    # 完成後 3 秒自動隱藏
    if total > 0 and current >= total:
        root.after(3000, hide_task_progress)

def update_divider(char="=", margin=2):
    """依 message_box 當前寬度自動填滿一行的分隔線。
    避免硬寫死「'=' * 39」在不同 DPI/視窗寬度下換行。
    """
    global message_box
    try:
        import tkinter.font as _tkfont
        # 🔥 先強制 tkinter 完成 idle 任務，盡量讓 widget 已 rendered，winfo_width 才會正確
        try:
            message_box.update_idletasks()
        except Exception:
            pass
        f = _tkfont.Font(font=message_box.cget('font'))
        char_w = f.measure(char) or 8
        pixel_w = message_box.winfo_width()
        if pixel_w <= 1:
            # 視窗還沒完成佈局 → 用合理預設值（避免用 cget('width') 拿到預設的 80）
            cnt = 30
        else:
            cnt = max(10, pixel_w // char_w - margin)
        update_message(char * cnt)
    except Exception:
        update_message(char * 30)


def update_centered_divider(text, char="=", margin=2):
    """置中標題：「===   財政部土地增值稅試算自動化   ===」依視窗寬度自動填滿一行。"""
    global message_box
    try:
        import tkinter.font as _tkfont
        f = _tkfont.Font(font=message_box.cget('font'))
        char_w = f.measure(char) or 8
        text_pixel_w = f.measure(text)
        pixel_w = message_box.winfo_width()
        if pixel_w <= 1:
            update_message(text)
            return
        margin_px = char_w * margin
        spacer_px = char_w * 6  # 文字兩側各空 3 個字寬
        side_pixels = max(0, (pixel_w - text_pixel_w - spacer_px - margin_px) // 2)
        side_chars = max(1, side_pixels // char_w)
        line = char * side_chars + "   " + text + "   " + char * side_chars
        update_message(line)
    except Exception:
        update_message(text)


def update_message(message):
    global message_box, input_field
    parts = re.split(r'(\033\[[0-9;]*m)', message)
    current_fg = 'white'; current_bg = M.CONSOLE_BG
    message_box.config(state=tk.NORMAL)
    # 常用 256-color 對照（橘色等）
    _XTERM256 = {
        208: 'orange', 202: '#FF5F00', 196: '#FF0000',
        46: '#00FF00', 21: '#0000FF', 51: '#00FFFF',
        201: '#FF00FF', 226: '#FFFF00',
    }
    for part in parts:
        if part.startswith('\033['):
            codes = part[2:-1].split(';')
            # 🔥 支援 38;5;N（256-color foreground）與 48;5;N（background）
            i = 0
            while i < len(codes):
                code = codes[i]
                if code.isdigit():
                    code_int = int(code)
                    # 256-color 序列：38;5;N 或 48;5;N
                    if code_int in (38, 48) and i + 2 < len(codes) and codes[i+1] == '5' and codes[i+2].isdigit():
                        color = _XTERM256.get(int(codes[i+2]), 'white')
                        if code_int == 38:
                            current_fg = color
                        else:
                            current_bg = color
                        i += 3
                        continue
                    if 30 <= code_int <= 37 or 90 <= code_int <= 97:
                        current_fg = ANSI_COLOR_MAP.get(str(code_int), 'white')
                    elif 40 <= code_int <= 47:
                        current_bg = ANSI_COLOR_MAP.get(str(code_int), M.CONSOLE_BG)
                    elif code_int == 0:
                        current_fg = 'white'; current_bg = M.CONSOLE_BG
                i += 1
        else:
            tag_name = f"{current_fg}_{current_bg}"
            if tag_name not in message_box.tag_names():
                message_box.tag_configure(tag_name, foreground=current_fg, background=current_bg)
            message_box.insert(tk.END, part, tag_name)
    if not message.endswith("\n"):
        message_box.insert(tk.END, "\n")
    message_box.yview(tk.END)
    try:
        # 🔥 把「選取(sel)」標籤提到所有色彩標籤之上，選取文字時藍底反白才看得到（否則被文字的黑底蓋住）
        message_box.tag_raise("sel")
    except Exception:
        pass
    message_box.config(state=tk.DISABLED)
    message_box.update_idletasks()

    # 🔥 自動將焦點移到輸入框（當檢測到需要輸入的關鍵字時）
    input_keywords = ['請輸入', '輸入', '請選擇', '請問', '選擇', '請提供',
                      '請確認', '確認', '(Y/N)', '(y/n)', '[Y/N]', '[y/n]',
                      '請按', 'Enter', '繼續', '是否']
    if any(keyword in message for keyword in input_keywords):
        try:
            # 🔥 先把視窗帶到前面、焦點「直接」給輸入框
            #   （不要先 focus 主視窗，否則輸入框會先失焦→提示文字被加回→再清掉，造成 placeholder 閃一下）
            root.lift()
            input_field.focus_force()
            # 取得焦點後再清掉提示文字，最終是「可直接輸入」的乾淨狀態
            if input_field.get() == "請在此輸入...":
                input_field.delete(0, "end")
            input_field.config(fg="black")
        except Exception:
            pass  # 如果發生錯誤（例如視窗已關閉），靜默忽略

# 🔥🔥🔥 在這裡加入新函數 🔥🔥🔥
def _big_dialog(title, message, buttons, enter=None, escape=None, keys=None, wait=True, heading=False, bind_enter=True):
    """共用大字對話框(所有 show_large_* 都走這裡)：
    寬度用「英吋」算(125%/150%/200% 縮放的電腦看起來一樣大)、高度照實際內容量，最多螢幕 85%；
    內容太長只有文字區捲動，按鈕永遠固定在最下面(不會被切掉)；按鈕一排放不下自動換行。
    buttons＝[(文字, 底色, 回傳值)]；enter/escape＝按 Enter/Esc(關視窗也算 Esc)的回傳值；keys＝{按鍵: 回傳值}"""
    import math
    from tkinter import font as tkfont
    result = [escape]
    owner = _dialog_owner()
    dlg = tk.Toplevel(owner)
    dlg.withdraw()
    dlg.title(title)
    try:
        dlg.transient(owner)
    except Exception:
        pass
    inch = dlg.winfo_fpixels('1i')
    sw, sh = dlg.winfo_screenwidth(), dlg.winfo_screenheight()
    f_msg = tkfont.Font(family="Microsoft JhengHei", size=16)
    f_btn = tkfont.Font(family="Microsoft JhengHei", size=14, weight="bold")
    pad = int(0.2 * inch)
    # 12-09 使用者：彈窗別白白一片 → 上面色帶標題、中間白色卡片(左邊藍條)、下面按鈕列
    BG_, CARD_, LINE_, BLUE_ = "#F1F4F8", "#FFFFFF", "#D5DCE6", "#1565C0"
    dlg.configure(bg=BG_)

    def done(v):
        result[0] = v
        dlg.destroy()

    # 按鈕先做好量寬度(中文字寬不等於字數，用實際量的)
    foot = tk.Frame(dlg, bg=CARD_, highlightthickness=1, highlightbackground=LINE_)
    btn_frame = tk.Frame(foot, bg=CARD_)
    btns = [tk.Button(btn_frame, text=t_, font=f_btn, bg=c_, fg='white', activebackground=c_, activeforeground='white',
                      relief=tk.FLAT, cursor="hand2", padx=int(0.18 * inch), pady=int(0.08 * inch),
                      command=lambda v=v_: done(v)) for t_, c_, v_ in buttons]
    dlg.update_idletasks()
    bw = max([b.winfo_reqwidth() for b in btns] or [0])
    bh = max([b.winfo_reqheight() for b in btns] or [0])
    gap = int(0.12 * inch)
    longest = max([f_msg.measure(ln) for ln in message.split('\n')] or [0])
    width = max(int(6.5 * inch), min(longest + pad * 2 + int(0.5 * inch), int(9 * inch)),
                len(btns) * (bw + gap) + pad * 2)
    width = min(width, int(sw * 0.92))
    per_row = max(1, min(len(btns), (width - pad * 2) // (bw + gap)))
    for i, b in enumerate(btns):
        b.grid(row=i // per_row, column=i % per_row, padx=gap // 2, pady=gap // 2, sticky='nsew')
        b.configure(width=0)
    for c in range(per_row):
        btn_frame.grid_columnconfigure(c, minsize=bw, uniform='b')
    foot.pack(side=tk.BOTTOM, fill=tk.X)
    btn_frame.pack(pady=(int(0.1 * inch), int(0.12 * inch)))
    btn_h = math.ceil(len(btns) / per_row) * (bh + gap) + int(0.24 * inch)

    head_h = 0
    try:                                     # 色帶標題(跟開始面板、選謄本那些視窗同一款)
        import deal_ui as _dui
        hl = _dui.header(dlg, title)
    except Exception:
        hl = tk.Label(dlg, text=title, font=("Microsoft JhengHei", 20, "bold"), fg=BLUE_, bg=BG_)
        hl.pack(side=tk.TOP, pady=(int(0.12 * inch), 0))
    dlg.update_idletasks()
    head_h = hl.winfo_reqheight()

    # 文字區：先算換行後有幾行(逐字換行，跟 Text 的 wrap=char 一樣)
    text_w = width - pad * 2 - int(0.5 * inch)   # 藍條＋文字左右留白
    msg = message.replace('<HR>', '\n' + '─' * 20 + '\n')
    lines = 0
    for ln in msg.split('\n'):
        lines += max(1, math.ceil(f_msg.measure(ln) / max(1, text_w)))
    line_px = f_msg.metrics('linespace') + 2
    need = lines * line_px + int(0.3 * inch)
    avail = int(sh * 0.85) - btn_h - head_h - int(0.6 * inch)
    text_h = max(line_px * 2, min(need, avail))
    box = tk.Frame(dlg, width=width - pad * 2, height=text_h, bg=CARD_, highlightthickness=1, highlightbackground=LINE_)
    box.pack_propagate(False)
    box.pack(side=tk.TOP, fill=tk.BOTH, expand=True, padx=pad, pady=pad)
    tk.Frame(box, bg=BLUE_, width=int(0.07 * inch)).pack(side=tk.LEFT, fill=tk.Y)
    txt = tk.Text(box, font=f_msg, wrap=tk.CHAR, relief=tk.FLAT, borderwidth=0, highlightthickness=0,
                  bg=CARD_, fg="#1F2937", padx=int(0.14 * inch), pady=int(0.1 * inch), cursor='arrow')
    if need > avail:                                    # 太長才出現捲軸
        sb = tk.Scrollbar(box, command=txt.yview)
        sb.pack(side=tk.RIGHT, fill=tk.Y)
        txt.configure(yscrollcommand=sb.set)
    txt.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
    txt.insert('1.0', msg)
    txt.configure(state=tk.DISABLED)

    height = min(text_h + btn_h + head_h + pad * 2 + int(0.1 * inch), int(sh * 0.9))
    x = max(0, (sw - width) // 2)
    y = max(0, (sh - height) // 2 - int(0.2 * inch))
    dlg.geometry(f"{width}x{height}+{x}+{y}")
    dlg.minsize(min(width, int(4 * inch)), min(height, int(2.5 * inch)))
    dlg.resizable(True, True)
    for k_, v_ in (keys or {}).items():
        dlg.bind(k_, lambda e, v=v_: done(v))
    if bind_enter:
        dlg.bind('<Return>', lambda e: done(enter))
    dlg.bind('<Escape>', lambda e: done(escape))
    dlg.protocol("WM_DELETE_WINDOW", lambda: done(escape))
    dlg.deiconify()
    dlg.lift()
    try:                                     # 一出現先頂到最上面(蓋過物件編輯器等子視窗)，再放回一般層級
        dlg.attributes('-topmost', True)
        dlg.after(400, lambda: dlg.winfo_exists() and dlg.attributes('-topmost', False))
    except Exception:
        pass
    dlg.focus_force()
    if wait:
        dlg.grab_set()
        dlg.wait_window()
    return result[0]


def _dialog_owner():
    """對話框要掛在誰底下：目前正在用的視窗(例：物件編輯器)；都沒有才掛主視窗。
    11-27：「資料已儲存」掛在主視窗 → 跑到物件編輯器後面，要點一下才看得到"""
    try:
        w = root.focus_get()
        if w is not None:
            top = w.winfo_toplevel()
            if top.winfo_exists() and top.winfo_viewable():
                return top
    except Exception:
        pass
    return root


def show_large_message(title, message):
    """顯示大型訊息對話框(不等使用者按，直接回去)"""
    _big_dialog(title, message, [("確定", '#4CAF50', None)], wait=False, heading=True)


def show_large_yesno(title, message):
    """大字是/否：回 True(是)/False(否)；Enter＝是、Esc＝否"""
    return bool(_big_dialog(title, message, [("是(Y)", '#4CAF50', True), ("否(N)", '#F44336', False)],
                            enter=True, escape=False, keys={'y': True, 'Y': True, 'n': False, 'N': False}))


def show_large_yesnocancel(title, message, yes_text="是(Y)", no_text="否(N)", cancel_text="取消(C)"):
    """大字是/否/取消：回 True/False/None(取消、Esc、關視窗)；Enter＝是"""
    return _big_dialog(title, message, [(yes_text, '#4CAF50', True), (no_text, '#F44336', False),
                                        (cancel_text, '#9E9E9E', None)],
                       enter=True, escape=None,
                       keys={'y': True, 'Y': True, 'n': False, 'N': False, 'c': None, 'C': None})


def show_large_choice(title, message, options):
    """大字多按鈕。options＝[(按鈕文字, 底色), …]，最後一個當「取消」。
    回傳按下的按鈕索引；按取消、Esc、關視窗回 None"""
    n = len(options)
    return _big_dialog(title, message, [(t_, c_, None if i == n - 1 else i) for i, (t_, c_) in enumerate(options)],
                       escape=None, bind_enter=False)


def show_large_pick(title, message, options):
    """大字多按鈕，每個按鈕都回自己的索引(最後一個不當取消)；只有 Esc／關視窗回 None。
    12-14：分享版提醒的「照樣匯出」是最後一顆，用 show_large_choice 會被當成取消 → 按了沒下文"""
    return _big_dialog(title, message, [(t_, c_, i) for i, (t_, c_) in enumerate(options)],
                       escape=None, bind_enter=False)


def show_record_filter_dialog(transcript_data):
    """彈出勾選對話框：讓使用者選擇要載入的記錄與所有權人。

    返回:
        - 已過濾的 transcript_data list（使用者確認載入的部分）
        - None：使用者取消（不應載入）
    """
    import tkinter as tk
    from tkinter import ttk

    if not transcript_data:
        return transcript_data

    dialog = tk.Toplevel(root)
    dialog.title("選擇要載入的資料")
    dialog.geometry("960x780")
    dialog.transient(root)
    dialog.grab_set()
    dialog.update_idletasks()
    sw = dialog.winfo_screenwidth()
    sh = dialog.winfo_screenheight()
    dialog.geometry(f"960x780+{(sw - 960) // 2}+{(sh - 780) // 2}")

    result = {"data": None}

    # 標題
    tk.Label(dialog, text="選擇要載入的記錄與所有權人",
             font=("微軟正黑體", 17, "bold"), fg="#1976D2").pack(pady=(18, 4))
    tk.Label(dialog, text="未勾選的項目不會載入；原 JSON 檔案不會被修改",
             font=("微軟正黑體", 12), fg="#888").pack(pady=(0, 10))

    # 控制列
    ctrl = tk.Frame(dialog)
    ctrl.pack(fill=tk.X, padx=18, pady=(0, 6))

    # 可捲動內容區
    body = tk.Frame(dialog, bd=1, relief=tk.SOLID)
    body.pack(fill=tk.BOTH, expand=True, padx=15, pady=5)

    canvas = tk.Canvas(body, highlightthickness=0)
    sb = ttk.Scrollbar(body, orient="vertical", command=canvas.yview)
    inner = tk.Frame(canvas)
    inner_window = canvas.create_window((0, 0), window=inner, anchor="nw")
    canvas.configure(yscrollcommand=sb.set)
    canvas.pack(side="left", fill="both", expand=True)
    sb.pack(side="right", fill="y")

    def _on_inner_resize(_e):
        canvas.configure(scrollregion=canvas.bbox("all"))
    inner.bind("<Configure>", _on_inner_resize)

    def _on_canvas_resize(e):
        canvas.itemconfigure(inner_window, width=e.width)
    canvas.bind("<Configure>", _on_canvas_resize)

    def _on_mousewheel(e):
        canvas.yview_scroll(int(-1 * (e.delta / 120)), "units")
    canvas.bind("<Enter>", lambda _: canvas.bind_all("<MouseWheel>", _on_mousewheel))
    canvas.bind("<Leave>", lambda _: canvas.unbind_all("<MouseWheel>"))

    record_vars = []
    owner_vars = []  # 與 record_vars 同長度，每個 element 是 list of BooleanVar
    # 🔥 父子雙向同步用的旗標，避免 trace 互相觸發造成無窮迴圈
    _syncing = {"flag": False}

    for ri, record in enumerate(transcript_data):
        type_ = record.get("謄本類型", "")
        basic = record.get("基本資訊", {}) or {}
        lot_or_building = basic.get("地號建號", "")

        rvar = tk.BooleanVar(value=True)
        record_vars.append(rvar)

        if "土地" in type_:
            icon = "🟫"
            bg = "#FFF9E7"
        elif "建物" in type_:
            icon = "🏢"
            bg = "#E3F2FD"
        else:
            icon = "📄"
            bg = "#F5F5F5"

        rframe = tk.Frame(inner, bg=bg)
        rframe.pack(fill=tk.X, padx=4, pady=(8, 0))
        tk.Checkbutton(rframe, text=f"{icon}  {type_}  ｜  {lot_or_building}",
                       variable=rvar, bg=bg,
                       font=("微軟正黑體", 14, "bold"),
                       anchor="w").pack(fill=tk.X, padx=4, pady=6)

        owners = record.get("所有權部", []) or []
        this_owner_vars = []
        for owner in owners:
            ovar = tk.BooleanVar(value=True)
            this_owner_vars.append(ovar)
            name = owner.get("所有權人", "")
            ratio = owner.get("權利範圍", "")
            seq = owner.get("登記次序", "")
            other = (owner.get("其他登記事項", "") or "").strip()
            # 只保留有意義的「其他登記事項」（過濾「（空白）」）
            if other in ("", "（空白）", "(空白)"):
                other = ""
            # 主行：姓名（權利範圍）｜登記次序 XXXX
            head = f"{name}（{ratio}）" if ratio else name
            if seq:
                head += f"  ｜登記次序 {seq}"
            # 子層加左邊內距讓勾選框視覺上比父層內縮
            tk.Checkbutton(inner, text=f"└─  {head}",
                           variable=ovar,
                           font=("微軟正黑體", 12), fg="#333",
                           anchor="w").pack(fill=tk.X, padx=(48, 4))
            # 副行：其他登記事項（再內縮一些，與所有權人主行對齊）
            if other:
                shown = other if len(other) <= 80 else (other[:77] + "...")
                tk.Label(inner, text=shown,
                         font=("微軟正黑體", 11), fg="#1976D2",
                         anchor="w", justify="left").pack(fill=tk.X, padx=(96, 4))
        owner_vars.append(this_owner_vars)

        # 🔥 父子雙向連動（共用 _syncing 旗標避免迴圈）
        def _make_parent_to_children(_rvar, _ovars):
            def _cb(*_args):
                if _syncing["flag"]:
                    return
                _syncing["flag"] = True
                try:
                    v = _rvar.get()
                    for _ov in _ovars:
                        _ov.set(v)
                finally:
                    _syncing["flag"] = False
            return _cb

        def _make_children_to_parent(_rvar, _ovars):
            def _cb(*_args):
                if _syncing["flag"]:
                    return
                if not _ovars:
                    return
                _syncing["flag"] = True
                try:
                    states = [_ov.get() for _ov in _ovars]
                    # 🔥 語意：父勾選框 = 「這筆記錄是否要被載入」
                    #   任何一個子勾選 → 父必須勾起（否則整筆 record 被過濾掉，連帶其他被勾的子也沒了）
                    #   全部子未勾選 → 父也取消
                    if any(states):
                        _rvar.set(True)
                    else:
                        _rvar.set(False)
                finally:
                    _syncing["flag"] = False
            return _cb

        rvar.trace_add('write', _make_parent_to_children(rvar, this_owner_vars))
        _child_cb = _make_children_to_parent(rvar, this_owner_vars)
        for _ov in this_owner_vars:
            _ov.trace_add('write', _child_cb)

    # 按鈕區
    def _select_all():
        _syncing["flag"] = True
        try:
            for rv in record_vars:
                rv.set(True)
            for ovs in owner_vars:
                for ov in ovs:
                    ov.set(True)
        finally:
            _syncing["flag"] = False

    def _deselect_all():
        _syncing["flag"] = True
        try:
            for rv in record_vars:
                rv.set(False)
            for ovs in owner_vars:
                for ov in ovs:
                    ov.set(False)
        finally:
            _syncing["flag"] = False

    tk.Button(ctrl, text="全選", command=_select_all,
              font=("微軟正黑體", 12), padx=14, pady=4).pack(side=tk.LEFT, padx=5)
    tk.Button(ctrl, text="全不選", command=_deselect_all,
              font=("微軟正黑體", 12), padx=14, pady=4).pack(side=tk.LEFT, padx=5)
    tk.Label(ctrl, text=f"共 {len(transcript_data)} 筆記錄",
             font=("微軟正黑體", 12), fg="#666").pack(side=tk.RIGHT, padx=5)

    def _on_confirm():
        filtered = []
        for ri, record in enumerate(transcript_data):
            if not record_vars[ri].get():
                continue
            new_record = dict(record)  # shallow copy；下層 list/dict 引用即可
            if "所有權部" in new_record and isinstance(new_record["所有權部"], list):
                kept = [new_record["所有權部"][oi]
                        for oi, ov in enumerate(owner_vars[ri]) if ov.get()]
                new_record["所有權部"] = kept
            filtered.append(new_record)
        result["data"] = filtered
        dialog.destroy()

    def _on_cancel():
        # result["data"] 保持 None
        dialog.destroy()

    btns = tk.Frame(dialog)
    btns.pack(pady=(10, 18))
    tk.Button(btns, text="✓ 確認載入", command=_on_confirm,
              font=("微軟正黑體", 15, "bold"), bg="#4CAF50", fg="white",
              padx=30, pady=10, cursor="hand2").pack(side=tk.LEFT, padx=12)
    tk.Button(btns, text="✗ 取消", command=_on_cancel,
              font=("微軟正黑體", 15), bg="#f44336", fg="white",
              padx=30, pady=10, cursor="hand2").pack(side=tk.LEFT, padx=12)

    dialog.protocol("WM_DELETE_WINDOW", _on_cancel)
    dialog.bind("<Escape>", lambda _: _on_cancel())
    dialog.wait_window()

    return result["data"]


def _apply_filter_and_convert(latest_json):
    """讀檔 → 跳勾選對話框 → 把過濾結果寫到 temp → 轉換 → 清掉 temp。

    返回 (success: bool, message: str)
    """
    try:
        with open(latest_json, 'r', encoding='utf-8') as f:
            all_records = json.load(f)
    except Exception as e:
        return False, f"無法讀取謄本 JSON：{e}"

    filtered = show_record_filter_dialog(all_records)
    if filtered is None:
        return False, "使用者取消載入"
    if not filtered:
        return False, "未勾選任何記錄，不載入"

    total = len(all_records)
    kept = len(filtered)
    # 全選 → 直接用原檔，避免不必要的 temp 檔
    if kept == total and all(
        len(r.get("所有權部", [])) == len(f.get("所有權部", []))
        for r, f in zip(all_records, filtered)
    ):
        update_message(f"[載入] 全部 {kept} 筆記錄、所有權人未過濾")
        convert_transcript_to_final_data(latest_json)
        for _m in _tax_follow_picked(all_records, _case_other_dir()):   # 12-16 之前只勾部分的 → 稅額還原成全部合計
            update_message(_m)
        # 🔥 全選分支也刷新狀態列（latest_json 可能在前面被重排過）
        try:
            update_json_status_display()
        except Exception:
            pass
        return True, "全部載入"

    # 🔥 有過濾 → 寫到該案件「4.其他相關」資料夾，作為新的選定 JSON
    # 後續 土增稅、編輯物件資料 等程序都用這個過濾後版本
    try:
        # 從 data.json 第一筆推得案件資料夾
        data_json_path = get_data_json_path()
        with open(data_json_path, 'r', encoding='utf-8') as f:
            data_list = json.load(f)
        first = data_list[0] if data_list else {}
        area = first.get('area', '')
        section = first.get('section', '')
        lot_number = first.get('lot_number', '')
        folder_name = f"{area}{section}-{lot_number}"
        other_dir = get_work_folder(os.path.join(folder_name, "4.其他相關"))
        os.makedirs(other_dir, exist_ok=True)

        # 檔名：原檔名 + _filtered 後綴
        base, ext = os.path.splitext(os.path.basename(latest_json))
        filtered_name = f"{base}_filtered{ext}"
        filtered_path = os.path.join(other_dir, filtered_name)

        with open(filtered_path, 'w', encoding='utf-8') as f:
            json.dump(filtered, f, ensure_ascii=False, indent=2)
        update_message(f"[載入] 過濾後 {kept}/{total} 筆 → 已存至 {filtered_path}")
    except Exception as e:
        return False, f"寫入過濾後 JSON 失敗：{e}"

    # convert 會把全域 selected_json_path 設成 filtered_path（這正是我們要的）
    convert_transcript_to_final_data(filtered_path)
    # 12-16 使用者：只勾部分所有權人 → 物件編輯器的土增稅只加總勾選的(結構化程式裡先算好的稅是全部所有權人)
    for _m in _tax_follow_picked(filtered, other_dir):
        update_message(_m)
    # 確保全域與 config 都指向 filtered_path（雙保險，避免後續流程拿到原始檔）
    global selected_json_path
    selected_json_path = filtered_path
    try:
        cfg = load_config() or {}
        cfg['selected_json'] = filtered_path
        cfg['selected_json_path'] = filtered_path
        save_config(cfg, show_message=False)
    except Exception:
        pass
    try:
        update_json_status_display()
    except Exception:
        pass
    return True, f"已載入過濾後 {kept}/{total} 筆（檔案：{filtered_name}）"


def _tax_int(v):
    try:
        return int(float(str(v).replace(",", "").replace("元", "").strip() or 0))
    except (TypeError, ValueError):
        return 0


def _picked_land_owners(records):
    """勾選後的謄本記錄 → 土地的 [(地號key, 所有權人, 統一編號)](土增稅只算土地)"""
    out = []
    for r in records or []:
        if not isinstance(r, dict) or "土地" not in str(r.get("謄本類型", "")):
            continue
        m = re.search(r"(\d+)(?:-(\d+))?\s*地號", _norm_digits((r.get("基本資訊") or {}).get("地號建號", "")))
        lk = (int(m.group(1)), int(m.group(2) or 0)) if m else None
        for o in r.get("所有權部") or []:
            if isinstance(o, dict):
                out.append((lk, str(o.get("所有權人", "")).strip(), str(o.get("統一編號", "")).strip()))
    return out


def _tax_row_picked(row, picked):
    """土增稅明細的一列是不是勾選的所有權人：名字一樣(公同共有會寫成「王大明等3人…」)；沒名字才比統一編號；
    明細有地號(財政部版)就要同一筆地號"""
    name = str(row.get("所有權人", "")).strip()
    oid = str(row.get("統一編號", "")).strip()
    lot = str(row.get("地號", "") or "").strip()
    lk = _lot_no_key(lot) if lot else None
    for pl, pn, pid in picked:
        if lk is not None and pl is not None and pl != lk:
            continue
        if name and pn:
            if name == pn or name.startswith(pn + "等"):
                return True
        elif oid and pid and oid == pid:
            return True
    return False


def _tax_follow_picked(records, other_dir):
    """12-16 使用者：只勾部分所有權人時，物件編輯器的土增稅(自用／一般)要只加總勾選的。
    結構化程式裡順便算的稅是勾選前算的(全部所有權人) → 照 *tax_result.json 的「詳細資料」只加勾選的人，
    原本的合計留在「全部所有權人合計」(之後改勾全部會還原)。回傳要說給使用者聽的訊息"""
    msgs = []
    picked = _picked_land_owners(records)
    if not picked or not other_dir or not os.path.isdir(other_dir):
        return msgs
    for fn in ("財政部_tax_result.json", "高雄市_tax_result.json"):
        p = os.path.join(other_dir, fn)
        if not os.path.exists(p):
            continue
        try:
            with open(p, encoding="utf-8") as f:
                d = json.load(f)
            rows = [r for r in (d.get("詳細資料") or []) if isinstance(r, dict)]
            if not rows:
                continue
            full = d.get("全部所有權人合計") or {"自用住宅稅額": d.get("自用住宅稅額", 0),
                                              "一般土地稅額": d.get("一般土地稅額", 0)}
            keep = [r for r in rows if _tax_row_picked(r, picked)]
            src = fn.split("_")[0]
            if len(keep) == len(rows):                      # 勾的是全部(或明細本來就只有勾選的) → 用原本合計
                if "全部所有權人合計" not in d:
                    continue
                d["自用住宅稅額"], d["一般土地稅額"] = _tax_int(full["自用住宅稅額"]), _tax_int(full["一般土地稅額"])
                d.pop("全部所有權人合計", None)
                d.pop("只加總勾選的所有權人", None)
                msgs.append(f"[土增稅] {src}：勾選全部所有權人 → 用全部合計")
            else:
                d["全部所有權人合計"] = full
                d["自用住宅稅額"] = sum(_tax_int(r.get("自用稅額")) for r in keep)
                d["一般土地稅額"] = sum(_tax_int(r.get("一般稅額")) for r in keep)
                d["只加總勾選的所有權人"] = [r.get("所有權人", "") for r in keep]
                msgs.append(f"[土增稅] {src}：只加總勾選的 {len(keep)}/{len(rows)} 筆所有權人 → "
                            f"自用 {d['自用住宅稅額']:,} 元、一般 {d['一般土地稅額']:,} 元"
                            f"（全部合計：自用 {_tax_int(full['自用住宅稅額']):,}、一般 {_tax_int(full['一般土地稅額']):,}）")
            with open(p, "w", encoding="utf-8") as f:
                json.dump(d, f, ensure_ascii=False, indent=2)
        except Exception as e:
            msgs.append(f"[土增稅] {fn} 依勾選加總失敗：{e}")
    if msgs and any("只加總" in m for m in msgs):
        msgs.append("   （「1.基本資料」裡的土增稅試算表 PDF 還是列全部所有權人；要只列勾選的，重算一次土增稅）")
    return msgs


def _case_other_dir():
    """目前案件的 4.其他相關(照 data.json 第一筆)"""
    try:
        with open(get_data_json_path(), "r", encoding="utf-8") as f:
            d0 = (json.load(f) or [{}])[0]
        return get_work_folder(os.path.join(f"{d0.get('area', '')}{d0.get('section', '')}-{d0.get('lot_number', '')}",
                                            "4.其他相關"))
    except Exception:
        return None


def show_lot_selection_dialog(title, intro, entries):
    """多選對話框：讓使用者勾選要執行的地號筆次。

    參數:
        title: 視窗標題
        intro: 上方說明文字
        entries: list of dicts，每筆含 city/area/section/lot_number

    回傳:
        list of 0-based indices：使用者選的筆次
        None：使用者按取消或關閉視窗
    """
    result = {"indices": None}

    dialog = tk.Toplevel(root)
    dialog.title(title)

    # 視窗大小與置中
    screen_w = dialog.winfo_screenwidth()
    screen_h = dialog.winfo_screenheight()
    w = 720
    h = min(680, screen_h - 100)
    x = (screen_w - w) // 2
    y = (screen_h - h) // 2
    dialog.geometry(f"{w}x{h}+{x}+{y}")
    dialog.transient(root)
    dialog.grab_set()

    # 說明區
    intro_label = tk.Label(dialog, text=intro,
                          font=("Microsoft JhengHei", 12),
                          justify=tk.LEFT, anchor='w',
                          padx=15, pady=10,
                          wraplength=w - 40)
    intro_label.pack(side=tk.TOP, fill=tk.X)

    # 清單區（Listbox + Scrollbar）
    list_frame = tk.Frame(dialog)
    list_frame.pack(side=tk.TOP, fill=tk.BOTH, expand=True, padx=15, pady=5)

    scrollbar = tk.Scrollbar(list_frame, orient=tk.VERTICAL)
    listbox = tk.Listbox(list_frame,
                         selectmode=tk.MULTIPLE,
                         font=("Microsoft JhengHei", 11),
                         yscrollcommand=scrollbar.set,
                         activestyle='none')
    scrollbar.config(command=listbox.yview)
    scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
    listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

    # 填入項目
    for i, e in enumerate(entries, start=1):
        line = f"  {i:>3}.  {e.get('city','')}  {e.get('area','')}{e.get('section','')}  {e.get('lot_number','')}"
        listbox.insert(tk.END, line)

    # 預設全選
    listbox.selection_set(0, tk.END)

    # 已選數狀態列
    status_var = tk.StringVar(value=f"已選 {len(entries)} / {len(entries)} 筆")
    status_label = tk.Label(dialog, textvariable=status_var,
                           font=("Microsoft JhengHei", 11, "bold"),
                           fg='#1976D2', anchor='w',
                           padx=15, pady=6)
    status_label.pack(side=tk.TOP, fill=tk.X)

    def _update_status(event=None):
        status_var.set(f"已選 {len(listbox.curselection())} / {len(entries)} 筆")

    listbox.bind('<<ListboxSelect>>', _update_status)

    # 按鈕區
    btn_frame = tk.Frame(dialog)
    btn_frame.pack(side=tk.BOTTOM, pady=12)

    def select_all():
        listbox.selection_set(0, tk.END)
        _update_status()

    def select_none():
        listbox.selection_clear(0, tk.END)
        _update_status()

    def select_first():
        listbox.selection_clear(0, tk.END)
        if entries:
            listbox.selection_set(0)
            listbox.see(0)
        _update_status()

    def on_ok():
        sel = list(listbox.curselection())
        if not sel:
            if not show_large_yesno(
                "未選任何筆",
                "目前沒有勾選任何筆，按「是」視為取消、不啟動；\n按「否」回去繼續勾選。"
            ):
                return
            # 視為取消
            result["indices"] = None
        else:
            result["indices"] = sel
        dialog.destroy()

    def on_cancel():
        result["indices"] = None
        dialog.destroy()

    btn_style = {"font": ("Microsoft JhengHei", 11), "width": 11, "height": 1}

    tk.Button(btn_frame, text="全選(A)", command=select_all,
              bg='#ECEFF1', fg='black', **btn_style).pack(side=tk.LEFT, padx=3)
    tk.Button(btn_frame, text="全不選(N)", command=select_none,
              bg='#ECEFF1', fg='black', **btn_style).pack(side=tk.LEFT, padx=3)
    tk.Button(btn_frame, text="只第一筆(F)", command=select_first,
              bg='#ECEFF1', fg='black', **btn_style).pack(side=tk.LEFT, padx=3)
    tk.Button(btn_frame, text="執行", command=on_ok,
              bg='#4CAF50', fg='white', **btn_style).pack(side=tk.LEFT, padx=15)
    tk.Button(btn_frame, text="取消", command=on_cancel,
              bg='#F44336', fg='white', **btn_style).pack(side=tk.LEFT, padx=3)

    # 快捷鍵：A/N/F 快速選擇，Enter=執行，Esc=取消
    dialog.bind('a', lambda e: select_all())
    dialog.bind('A', lambda e: select_all())
    dialog.bind('n', lambda e: select_none())
    dialog.bind('N', lambda e: select_none())
    dialog.bind('f', lambda e: select_first())
    dialog.bind('F', lambda e: select_first())
    dialog.bind('<Return>', lambda e: on_ok())
    dialog.bind('<Escape>', lambda e: on_cancel())
    dialog.protocol("WM_DELETE_WINDOW", on_cancel)

    dialog.focus_set()
    dialog.wait_window()

    return result["indices"]

def prefill_input_field(value):
    """
    將值預填到 GUI 輸入框中
    用於子程式自動辨識驗證碼後，預填到主程式的輸入框
    """
    global input_field
    try:
        # 清除當前內容
        input_field.delete(0, tk.END)
        # 填入預填值
        input_field.insert(0, value)
        # 設定為正常文字顏色（非灰色 placeholder）
        input_field.config(fg="black")
        # 讓輸入框獲得焦點，方便使用者確認或修改
        input_field.focus_set()
        # 選中所有文字，方便修改
        input_field.select_range(0, tk.END)
        input_field.icursor(tk.END)
        update_message(f"[自動填入] 已將驗證碼預填到輸入框: {value}")
    except Exception as e:
        update_message(f"[錯誤] 預填輸入框失敗: {e}")

def _short_lot(lot):
    """0013-0000 → 13、0013-0002 → 13-2(狀態標籤與提示用)"""
    try:
        m, _, c = str(lot).strip().partition("-")
        return str(int(m)) + (f"-{int(c)}" if c and int(c) else "")
    except Exception:
        return str(lot)


def _adopt_files_from_wrong_case():
    """目前選用的謄本結構化 JSON 跟目前案件一致，但檔案放在別的案件資料夾 → 判斷那個舊案件是不是「查錯地號」建的，
    是就把舊資料夾的檔案全部搬到目前案件(同名子資料夾)，舊資料夾搬空後刪掉。
    「查錯」的判斷：舊案件 data.json 的地號，一筆都不在謄本的土地裡(謄本是 474、舊案件是 476)。
    舊案件本身也對(例：舊案件是 474+476 兩筆，新案件只建 474)→ 不動，只改指向。"""
    global selected_json_path
    import shutil
    cur_dir = os.path.dirname(os.path.dirname(os.path.abspath(get_data_json_path())))   # …\前鎮區盛興段-474
    old_dir = os.path.dirname(os.path.dirname(os.path.abspath(selected_json_path)))     # …\前鎮區盛興段-476
    old_data = os.path.join(old_dir, "4.其他相關", "data.json")
    if (os.path.normcase(cur_dir) == os.path.normcase(old_dir)
            or os.path.normcase(cur_dir) == os.path.normcase(os.path.abspath(PROGRAM_DIR))
            or os.path.normcase(os.path.dirname(old_dir)) != os.path.normcase(os.path.abspath(PROGRAM_DIR))
            or not os.path.isfile(old_data)):
        return              # 同一個資料夾、目前沒有案件資料夾、或謄本不在某個案件資料夾裡 → 不處理

    def _norm(lot):
        try:
            m, _, c = str(lot).strip().partition("-")
            return f"{int(m)}-{int(c or 0)}"
        except Exception:
            return str(lot).strip()

    with open(selected_json_path, "r", encoding="utf-8") as f:
        trans = json.load(f)
    trans_lots = set()
    for it in trans if isinstance(trans, list) else []:
        if "土地謄本" not in it.get("謄本類型", ""):
            continue
        m = re.search(r"([^\s]+段)\s*(\d+-\d+)", (it.get("基本資訊") or {}).get("地號建號", ""))
        if m:
            trans_lots.add((m.group(1), _norm(m.group(2))))
    with open(old_data, "r", encoding="utf-8") as f:
        old_lots = {(x.get("section", ""), _norm(x.get("lot_number", ""))) for x in (json.load(f) or [])}
    if not trans_lots or not old_lots or (old_lots & trans_lots):
        return              # 舊案件也是對的(或判斷不了)→ 不搬

    old_name, cur_name = os.path.basename(old_dir), os.path.basename(cur_dir)
    moved, kept = [], []
    for dirpath, _dirs, files in os.walk(old_dir):
        rel = os.path.relpath(dirpath, old_dir)
        for fn in files:
            src = os.path.join(dirpath, fn)
            if os.path.normcase(src) == os.path.normcase(old_data):
                continue    # 舊案件(查錯地號)的 data.json 不要
            dst_dir = os.path.normpath(os.path.join(cur_dir, rel))
            dst = os.path.join(dst_dir, fn)
            if os.path.exists(dst):
                if os.path.getsize(dst) == os.path.getsize(src):
                    os.remove(src)          # 新案件已經有一模一樣大小的同名檔 → 舊的不用留
                    continue
                stem, ext = os.path.splitext(fn)
                dst = os.path.join(dst_dir, f"{stem}(從{old_name}搬來){ext}")
                if os.path.exists(dst):
                    kept.append(os.path.join(rel, fn))
                    continue
            os.makedirs(dst_dir, exist_ok=True)
            shutil.move(src, dst)
            moved.append(os.path.join(rel, fn))
            if os.path.normcase(src) == os.path.normcase(selected_json_path):
                selected_json_path = dst
    if not moved:
        return
    try:
        cfg = load_config() or {}
        cfg["selected_json"] = selected_json_path
        save_config(cfg, show_message=False)
    except Exception:
        pass
    removed = False
    if not kept and not any(fs for _p, _d, fs in os.walk(old_dir) if _p != os.path.dirname(old_data)) \
            and os.listdir(os.path.dirname(old_data)) == ["data.json"]:
        try:
            shutil.rmtree(old_dir)
            removed = True
        except Exception:
            pass
    update_divider()
    update_message(f"\033[92m📦 謄本原本放在【{old_name}】(地號查錯建的案件)，已自動搬到【{cur_name}】：\033[0m")
    for p in moved[:12]:
        update_message(f"   {p}")
    if len(moved) > 12:
        update_message(f"   …共 {len(moved)} 個檔案")
    if removed:
        update_message(f"   舊資料夾【{old_name}】已搬空，已刪除")
    elif kept:
        update_message(f"   有 {len(kept)} 個檔案兩邊都有、內容不同，留在【{old_name}】請自行比對")
    update_divider()


def _unlink_trans(why):
    """解除目前選用的謄本結構化 JSON(不刪檔)"""
    global selected_json_path
    selected_json_path = None
    try:
        cfg = load_config() or {}
        cfg["selected_json"] = ""
        save_config(cfg, show_message=False)
    except Exception:
        pass
    json_status_label.config(text="尚未謄本結構化", fg='#FF8C00')
    update_message(f"   {why}")


def _recheck_transcript_link(unlink=True):
    """data.json(目前案件)換了之後，檢查目前選用的謄本結構化 JSON 是不是同一個案件。
    完全不同地段 → unlink=True：解除連結(不刪檔)並提示重新結構化；unlink=False：只把狀態標籤標成「不符」"""
    global selected_json_path
    if not selected_json_path:
        return
    try:
        ok, _w, d, t, order = check_data_consistency(selected_json_path)
    except Exception as e:
        print(f"[謄本檢查] 失敗：{e}")
        return
    print(f"[謄本檢查] 一致={ok} 順序問題={order} 案件={d} 謄本={t}", flush=True)
    if d and t and ok:
        # 一致：謄本可能還放在「查錯地號」的舊案件資料夾(例：門牌先查錯成 476 做了結構化，改建 474 案件)→ 自動搬過來
        try:
            _adopt_files_from_wrong_case()
        except Exception as e:
            print(f"[謄本檢查] 搬舊案件檔案失敗：{e}", flush=True)
        # 狀態標籤可能還停在上一個案件的「不符」→ 重新整理
        try:
            update_json_status_display()
        except Exception:
            pass
        return
    if not (d and t) or order:
        return          # 只是順序不同(另有自動重排) → 不動
    old = f"{t['area']}{t['section']}{_short_lot(t['lot_number'])}"
    new = f"{d['area']}{d['section']}{_short_lot(d['lot_number'])}"
    update_divider()
    if unlink:
        old_file = os.path.basename(selected_json_path)
        selected_json_path = None
        try:
            cfg = load_config() or {}
            cfg["selected_json"] = ""
            save_config(cfg, show_message=False)
        except Exception:
            pass
        json_status_label.config(text="尚未謄本結構化", fg='#FF8C00')
        update_message(f"\033[93m⚠ 目前案件已換成【{new}】，原本選用的謄本結構化資料是【{old}】，不是同一個案件\033[0m")
        update_message(f"   已自動解除連結（檔案沒有刪除：output\\{old_file}）")
        update_message("   → 請到【謄本與土增稅】為新案件調閱謄本並重新做「謄本結構化」")
    else:
        json_status_label.config(text=f"謄本是「{old}」的，與目前案件不符", fg='#FF8C00')
        update_message(f"\033[93m⚠ 謄本結構化資料是【{old}】的，與目前案件【{new}】不符\033[0m")
        update_message("   → 請到【謄本與土增稅】重新做「謄本結構化」，或用【功能分頁 › 讀取結構化JSON】選對的檔案")
    update_divider()


# ===================== 📥 建好新案件後接謄本(12-04) =====================
# 問「這件的謄本調了嗎？」→ 還沒調：帶去調(電子/電傳)；已經調好：開使用者常放謄本的資料夾(記住)，
# 讀 PDF 上的地段地號挑出是這件的 → 複製進 0.謄本 → 接著結構化。比對邏輯在 transcript_intake.py
_intake = {"pending": False}


def _intake_case():
    """(data.json 主檔內容, 案件資料夾, 案件名)；沒有回 (None, None, "")"""
    try:
        with open(os.path.join(PROGRAM_DIR, 'data.json'), 'r', encoding='utf-8') as f:
            dl = json.load(f)
        d0 = dl[0]
        name = f"{d0.get('area', '')}{d0.get('section', '')}-{d0.get('lot_number', '')}"
        return dl, get_work_folder(name), name
    except Exception:
        return None, None, ""


def _intake_scan(paths, targets):
    import transcript_intake as TI
    w = None
    if len(paths) > 15:                      # 12-14：謄本多要讀一陣子 → 進度視窗(原地讀、邊讀邊讓畫面動)
        try:
            import deal_ui
            w = deal_ui.Progress(root, "📄 讀謄本中", f"「0.謄本」裡有 {len(paths)} 個 PDF，看哪些是這件的",
                                 foot="讀完這個視窗會自己關掉")
            w.set_total(len(paths), exact=True)
        except Exception:
            w = None
    infos = []
    try:
        for p in paths:
            if w is not None:
                w.step(os.path.basename(p))
                try:
                    w.top.update()
                except Exception:
                    pass
            infos.append(TI.read_pdf(p))
    finally:
        if w is not None:
            w.close()
    return infos, TI.expand_targets(targets, infos)


def _transcript_intake(force=False):
    """建好新案件後：這件的謄本調了嗎？(force＝手動叫出來，已經都有也照樣問)。
    沒問的時候在訊息欄說原因；出錯也寫出來(使用者 12-04：選「接著用舊的」後沒問，看不出為什麼)"""
    try:
        _transcript_intake_run(force)
    except Exception as e:
        update_message(f"[提醒] 問謄本調了沒的時候出錯：{e}")


def _transcript_intake_run(force=False):
    if is_running or continuous_mode_active:
        if is_running:
            root.after(3000, lambda: _transcript_intake(force))     # 有功能在跑 → 等它結束再問
        return
    import transcript_intake as TI
    dl, case_dir, name = _intake_case()
    if not dl or not case_dir:
        return
    targets = TI.case_targets(dl)
    if not targets:
        return
    tdir = os.path.join(case_dir, "0.謄本")
    have, tg = _intake_scan(TI.pdfs_in(tdir, limit=300), targets)
    cov = TI.coverage(tg, have)
    if not force:
        if cov and all(ok for _t, ok in cov):
            update_message(f"📄 【{name}】每一筆都已經有謄本（在「0.謄本」）")
            root.after(300, lambda: _cf_guide_next(f"【{name}】的謄本都有了！"))     # 12-24 也要說下一步做什麼
            return                              # 每一筆都有謄本了(例：同名舊案件接著用)
        if selected_json_path and not _structured_problem():
            update_message(f"📄 【{name}】已經接上這件的謄本結構化資料")
            root.after(300, lambda: _cf_guide_next(f"【{name}】的謄本結構化已經接上了！"))
            return                              # output 已經自動接上這件的結構化資料
    missing = [t for t, ok in cov if not ok]
    ans = show_large_choice(
        "這件的謄本調了嗎？",
        f"案件【{name}】\n\n{TI.checklist_text(cov)}\n\n"
        "還沒調 → 帶你去調（電子或電傳）。\n已經調好、放在電腦裡 → 從那個資料夾拿進來，程式會幫你看是不是這件的。",
        [("📥 還沒調，現在調", "#55B092"), ("📂 已經調好了，從資料夾拿進來", "#1976D2"), ("先不用", "#9E9E9E")])
    _intake_remember(case_dir, ("fetch", "import")[ans] if ans in (0, 1) else "skip")
    if ans == 0:
        _intake_fetch()
    elif ans == 1:
        _intake_import(dl, case_dir, name, targets)
    else:
        update_message(f"📄 謄本先不處理（{len(missing)} 筆還沒有謄本）。要調：【謄本與土增稅】全國地政電子謄本／電傳資訊系統")
        root.after(300, lambda: _cf_guide_next("謄本先不處理。"))


def _intake_remember(case_dir, answer):
    """記住這件「謄本調了嗎／手上有沒有」的回答(fetch 去調、import 從資料夾拿、skip 先不用)，
    存在 4.其他相關/case_stage.json 的 intake。第 2 步按鈕看它決定要不要再問(_trans_gate)"""
    try:
        p = os.path.join(case_dir, "4.其他相關", "case_stage.json")
        try:
            with open(p, encoding="utf-8") as f:
                d = json.load(f)
        except Exception:
            d = {}
        d["intake"] = answer
        os.makedirs(os.path.dirname(p), exist_ok=True)
        with open(p, "w", encoding="utf-8") as f:
            json.dump(d, f, ensure_ascii=False)
    except Exception as e:
        update_message(f"[提醒] 記住謄本回答失敗：{e}")


def _own_trans_skip(case_dir):
    """12-21 使用者：選自有謄本(手上的謄本 PDF)→ 第 2 步「調閱謄本」(電子／電傳)就略過，不要再帶去調。
    記在 case_stage.json：skip 加 trans、intake=import(第 2 步按鈕不再問「手上有了嗎」)。清單裡點那一步還是可以去調"""
    try:
        p = os.path.join(case_dir, "4.其他相關", "case_stage.json")
        try:
            with open(p, encoding="utf-8") as f:
                d = json.load(f)
        except Exception:
            d = {}
        sk = list(d.get("skip") or [])
        if "trans" not in sk:
            sk.append("trans")
        d["skip"], d["intake"] = sk, "import"
        os.makedirs(os.path.dirname(p), exist_ok=True)
        with open(p, "w", encoding="utf-8") as f:
            json.dump(d, f, ensure_ascii=False)
    except Exception as e:
        update_message(f"[提醒] 記住「用自己的謄本」失敗：{e}")


def _intake_answer(case_dir):
    try:
        with open(os.path.join(case_dir, "4.其他相關", "case_stage.json"), encoding="utf-8") as f:
            return json.load(f).get("intake")
    except Exception:
        return None


def _trans_gate(kind):
    """12-16 使用者：手上已經有謄本，還是常被「歡迎回來」/第 2 步的「電子謄本」大按鈕帶去調(要付錢)。
    按下去先問「這件的謄本手上已經有了嗎？」。這件之前已經回答過(去調／從資料夾拿)就不再問，直接開；
    之前選「先不用」(自己略過)或從來沒問過 → 再問。回傳 True＝照原本的開調謄本程式"""
    dl, case_dir, name = _intake_case()
    if not dl or not case_dir:
        return True
    if _intake_answer(case_dir) in ("fetch", "import"):
        return True
    check = ""
    targets = []
    try:
        import transcript_intake as TI
        targets = TI.case_targets(dl)
        have, tg = _intake_scan(TI.pdfs_in(os.path.join(case_dir, "0.謄本"), limit=300), targets)
        check = TI.checklist_text(TI.coverage(tg, have)) + "\n\n"
    except Exception:
        pass
    label = "電子謄本" if kind == "epaper" else "電傳"
    ans = show_large_choice(
        "這件的謄本手上已經有了嗎？",
        f"案件【{name}】\n\n{check}"
        f"還沒有 → 開「{label}」去調（要付費）。\n"
        "已經有、放在電腦裡 → 從那個資料夾拿進來，程式會幫你看是不是這件的。\n\n"
        "（這件回答過就不會再問）",
        [(f"📥 還沒有，去調（{label}）", "#55B092"), ("📂 已經有了，從資料夾拿進來", "#1976D2"), ("取消", "#9E9E9E")])
    if ans == 0:
        _intake_remember(case_dir, "fetch")
        return True
    if ans == 1:
        _intake_remember(case_dir, "import")
        if targets:
            root.after(100, lambda: _intake_import(dl, case_dir, name, targets))
        return False
    update_message("📄 沒有開調謄本")
    return False


def _intake_fetch(missing_note=""):
    """帶去調謄本：選電子或電傳 → 開調閱程式(調完會自動問要不要轉成資料＋算土增稅)"""
    ans = show_large_choice(
        "要用哪一種調謄本？",
        (missing_note + "\n\n" if missing_note else "") +
        "全國地政電子謄本：用帳密管理裡存的 HiNet 帳號（或自然人憑證）申請電子謄本。\n"
        "電傳資訊（光特）：用電傳帳號查標示部、所有權部、他項權利部。\n\n"
        "調完會自動問你要不要轉成資料、算土增稅。",
        [("全國地政電子謄本", "#B8860B"), ("電傳資訊（光特）", "#00838F"), ("取消", "#9E9E9E")])
    if ans == 0:
        update_message("歡迎使用【全國地政電子謄本】小程式，模組加載中...")
        toggle_buttons(hinet_button, "全國地政電子謄本", "hinet.py")
    elif ans == 1:
        toggle_buttons(qpt_hinet_button, "電傳資訊系統(光特)", "qpt_hinet.py")


def _intake_import(dl, case_dir, name, targets):
    # 12-04 使用者：不用自己做的清單面板，直接開檔案總管選謄本；選完再檢查是不是這件的
    import transcript_intake as TI
    global _struct_with_tax
    try:
        cfg = load_config() or {}
    except Exception:
        cfg = {}
    init = cfg.get("transcript_import_last_dir")
    if not init or not os.path.isdir(init):
        init = os.path.join(os.path.expanduser("~"), "Downloads")
        if not os.path.isdir(init):
            init = os.path.expanduser("~")
    picked = filedialog.askopenfilenames(
        title=f"選【{name}】的謄本（可以一次選好幾份，按住 Ctrl 點）",
        initialdir=init, parent=root,
        filetypes=[("PDF 謄本", "*.pdf"), ("所有檔案", "*.*")])
    picked = list(picked or [])
    if not picked:
        update_message("📂 沒有拿謄本進來")
        return
    try:                                        # 記住這次的資料夾(每個人放的地方不一樣)
        cfg["transcript_import_last_dir"] = os.path.dirname(picked[0])
        save_config(cfg, show_message=False)
    except Exception:
        pass
    update_message(f"📂 檢查選的 {len(picked)} 份謄本是不是這件的…")
    root.update_idletasks()
    infos, tg = _intake_scan(picked, targets)
    info_of = dict(zip(picked, infos))
    stat_of = {p: TI.file_status(i, tg) for p, i in zip(picked, infos)}
    keep = []
    for p in picked:
        st, inf = stat_of.get(p), info_of.get(p) or {}
        if st == TI.MISMATCH:
            a = show_large_pick(                    # 12-14：最後一顆「重新查詢」不是取消
                "這份不是這件的謄本",
                f"{os.path.basename(p)}\n\n謄本上寫的是：{TI.describe(inf)}\n這個案件是：{name}\n\n要怎麼處理？",
                [("我確定要放", "#F28C28"), ("放棄這份", "#9E9E9E"), ("重新查詢、建立新案件", "#1976D2")])
            if a == 0:
                keep.append(p)
            elif a == 2:
                _intake_copy(keep, case_dir)
                q = TI.lookup_text(inf)
                update_message(f"🔎 為「{TI.describe(inf)}」建新案件；建好後再從同一個資料夾拿這份謄本")
                root.after(300, lambda: open_quick_lookup(q) if q else show_quick_intro(force=True, intent="new"))
                return
        elif st == TI.UNKNOWN:
            if show_large_choice(
                    "看不出是不是這件的",
                    f"{os.path.basename(p)}\n\n這份讀不出地段地號（可能是掃描或拍照的），看不出是不是【{name}】的。\n要放進來嗎？",
                    [("放進來", "#55B092"), ("不要", "#9E9E9E")]) == 0:
                keep.append(p)
        else:
            keep.append(p)
    if not keep:
        update_message("📂 沒有拿謄本進來")
        return
    _intake_copy(keep, case_dir)
    # 拿完再對一次清單：還缺的帶去調
    tdir = os.path.join(case_dir, "0.謄本")
    have, tg = _intake_scan(TI.pdfs_in(tdir, limit=300), targets)
    cov = TI.coverage(tg, have)
    missing = [t for t, ok in cov if not ok]
    if missing:
        if show_large_choice(
                "還有幾筆沒有謄本",
                f"已放進「0.謄本」：{len(keep)} 份。\n\n{TI.checklist_text(cov)}\n\n缺的要現在去調嗎？",
                [("📥 去調缺的", "#55B092"), ("先不用，用現有的轉資料", "#1976D2")]) == 0:
            _intake_fetch("缺：" + "、".join(t["label"] for t in missing))
            return
    _own_trans_skip(case_dir)                   # 12-21 用手上的謄本，不去調 → 第 2 步略過
    tools = [info_of[p].get("tool") for p in keep if info_of.get(p, {}).get("tool")]
    kind = max(set(tools), key=tools.count) if tools else None
    _struct_with_tax = True
    if kind:
        _offer_structuring(f"已把 {len(keep)} 份謄本放進【{name}】的「0.謄本」。", kind_hint=kind, auto=True)
    else:
        _offer_structuring(f"已把 {len(keep)} 份謄本放進【{name}】的「0.謄本」，還沒轉成資料。")
    if not is_running:
        _struct_with_tax = False


def _intake_copy(paths, case_dir):
    if not paths:
        return
    tdir = os.path.join(case_dir, "0.謄本")
    os.makedirs(tdir, exist_ok=True)
    n = 0
    for p in paths:
        try:
            _copy_into(p, tdir)
            n += 1
        except Exception as e:
            update_message(f"[複製失敗] {os.path.basename(p)}：{e}")
    update_message(f"📥 已複製 {n} 份謄本到「{tdir}」")
    try:
        _cf_refresh(force=True)
    except Exception:
        pass


def open_quick_lookup(text):
    """萬用查詢欄：沒有子程式在跑時，下方輸入欄打地址/地號 → 查地號、建號、社區 → 建立案件"""
    try:
        import quick_case
    except Exception as e:
        update_message(f"[錯誤] 無法載入快速建立案件功能：{e}")
        return

    def on_saved(entries, mode, folder):
        if isinstance(entries, dict):
            entries = [entries]
        _cf_blank_off()                     # 「新案件」空白畫面收掉：標題、結構化標籤改成新案件的
        did = {"new": "建立新案件", "keep": "加入原本的案件"}.get(mode, "加入目前案件")
        update_message("")
        update_message(f"\033[92m✓ 已{did}（{len(entries)} 筆）：\033[0m" if len(entries) > 1 else
                       f"\033[92m✓ 已{did}：\033[0m")
        for entry in entries:
            update_message(f"\033[92m   {entry['area']}{entry['section']} {entry['lot_number']}地號\033[0m")
            if entry.get("build_no"):
                update_message(f"\033[92m      建號 {entry['build_no']}（{entry.get('door', '')}）\033[0m")
            if entry.get("community"):
                update_message(f"\033[92m      社區：{entry['community']}\033[0m")
        update_message(f"   資料夾：{folder}")
        update_message("   接下來可直接執行各查詢功能（data.json 已更新）")
        if mode == "keep":                  # 同名的舊案件接著用：跟「開其他案件」一樣載入(連它的謄本結構化)
            root.after(300, lambda: _load_case_data_json(os.path.join(folder, "4.其他相關", "data.json"), show_dialog=False))
        elif mode == "new" and quick_case.LAST_ASIDE[0]:
            quick_case.LAST_ASIDE[0] = None     # 同地號舊案件剛改名留存：它的謄本結構化是舊的，不接到新案件
            _unlink_trans("同一個地號的舊案件已改名留存，新案件要重新調謄本、做謄本結構化")
        elif mode == "new":
            root.after(300, lambda: _recheck_transcript_link(unlink=True))
        try:
            update_title_from_data_json()
        except Exception:
            pass
        # 12-04 建好／接著用舊的／加進目前案件(問完還有沒有要加的)→ 接著問謄本調了沒
        #       (使用者：選「接著用舊的」沒問；舊資料夾也可能還沒有謄本。每一筆都有謄本的話 _transcript_intake 自己會略過)
        _intake["pending"] = True
        root.after(400, _ask_more_lots)

    def _ask_more_lots():
        """建好／加好就問：這個案子還有別的地號、門牌嗎？有 → 面板再開，這次「加入○○」是主角"""
        import deal_ui
        name = quick_case.case_name(os.path.join(PROGRAM_DIR, 'data.json')) or "這個案件"
        lots_txt = ""
        try:                    # 12-16 使用者：建好 data.json 要秀出已經有哪幾筆，比較明瞭
            with open(os.path.join(PROGRAM_DIR, 'data.json'), 'r', encoding='utf-8') as _f:
                lots_txt = "\n\n📋 data.json 目前" + _lots_summary(json.load(_f), limit=8)
            update_message(lots_txt.strip().replace("\n", "\n   "))
        except Exception:
            pass
        if deal_ui.message(root, "還有要加的嗎？",
                           f"已存進【{name}】。{lots_txt}\n\n這個案子還有其他地號或門牌要加進來嗎？",
                           kind="ask", ok="還有，繼續查", cancel="沒有了",
                           cancel_color="#55B092", center_screen=True):   # 12-04 使用者：放正中間、「沒有了」也上色
            quick_case.set_intent("add", name)
            update_message(f"➕ 接著查下一筆，查好按「加入 {name}」；沒有要加了按面板上的「✓ 沒有要加了」")

            def _add_done():            # 12-24 面板按「沒有要加了」/關閉 → 跟這裡選「沒有了」一樣接著問謄本
                update_message(f"✓ {name} 不再加了")
                _after_adding(name)
            quick_case.ON_ADD_DONE[0] = _add_done
            open_quick_panel()
        else:
            quick_case.set_intent(None)
            quick_case.ON_ADD_DONE[0] = None
            _after_adding(name)

    def _after_adding(name=None):
        """加完了(選「沒有了」或面板按「沒有要加了」)：要問謄本就問(問完它會帶下一步)；不用問 → 直接說下一步做什麼。
        12-26 Dot：延遲後再確認一次還是同一件；已經切到別的案件 → 不把這件的提示套到別件"""
        pend = _intake.pop("pending", False)

        def _go():
            if not _same_case(name):
                update_message(f"（已經換到別的案件，【{name}】加完後的提示就不跳了）")
                return
            if pend:
                _transcript_intake()
            else:
                _cf_guide_next("案件資料建好了！")
        root.after(300, _go)

    update_message(f"🔎 查詢「{text}」…（結果會開新視窗）")
    # 12-23 使用者：在下方輸入欄打新地址，左邊「歡迎回來」彈窗還蓋在快速建立案件上 → 開始查就關掉它
    try:
        import next_step_popup
        next_step_popup.close()
    except Exception:
        pass
    # 🔥 寫「程式資料夾的 data.json 主檔」(跟地籍便民一樣)，再由 quick_case 備份到案件資料夾/4.其他相關。
    #    不能用 get_data_json_path()：它回傳的是「目前案件資料夾裡的備份」，建新案件會把新資料寫進舊案件的備份、主檔反而沒更新
    quick_case.open_quick_case(root, text, os.path.join(PROGRAM_DIR, 'data.json'), BASE_DIR, on_saved=on_saved, log=update_message,
                               input_widget=input_field)


def _same_case(name):
    """目前案件還是不是 name(沒給 name、或讀不到目前案件名 → 當作是，照舊做)"""
    if not name or name == "這個案件":
        return True
    try:
        import quick_case
        cur = quick_case.case_name(os.path.join(PROGRAM_DIR, 'data.json'))
    except Exception:
        return True
    return not cur or cur == name


def _panel_query(text):
    """萬用查詢面板選好按「查詢」→ 走萬用查詢流程(子程式執行中不接，輸入欄是給子程式的)"""
    if is_running:
        update_message("⚠️ 目前有功能正在執行，請等它結束再查詢")
        return
    open_quick_lookup(text)


def _case_info():
    """萬用查詢面板的比對卡用：(data.json 主檔, 目前選用的謄本結構化 JSON)"""
    _sync_data_json_ui()
    return os.path.join(PROGRAM_DIR, 'data.json'), selected_json_path


def show_quick_intro(force=False, intent=None):
    """萬用查詢面板(啟動時自動跳；勾「啟動時不要自動跳出」後只在打「說明」時跳)。
    intent="new"：開始面板／新案件鈕進來，這次要建新案件(目前案件淡掉、建立新案件最醒目)"""
    if is_running and not force:
        return
    try:
        import quick_case
        if intent:
            quick_case.set_intent(intent, quick_case.case_name(os.path.join(PROGRAM_DIR, 'data.json')))
        if intent == "new" and _cfw.get("on"):
            _cf_blank_on()
        quick_case.show_intro(root, input_field, PROGRAM_DIR, force=force, on_query=_panel_query, case_info=_case_info)
    except Exception as e:
        print(f"[萬用查詢面板] 無法顯示：{e}")


def open_quick_panel(tab=None):
    """輸入欄「☰ 選單」或空白按 Enter：打開萬用查詢面板(地籍選單/地址選單)"""
    if is_running:
        update_message("⚠️ 目前有功能正在執行，請等它結束再查詢")
        return
    try:
        import quick_case
        quick_case.open_panel(root, input_field, PROGRAM_DIR, _panel_query, tab, case_info=_case_info)
    except Exception as e:
        update_message(f"[錯誤] 無法開啟查詢面板：{e}")


def send_input(event=None):
    global process, is_running
    if not is_running:
        # 🔥 沒有子程式在跑：輸入欄當「萬用查詢欄」(地址/地號 → 建立案件)
        q = input_field.get().strip()
        _ca = sys.modules.get("case_attach")
        _r = _ca.ACTIVE[0] if _ca else None
        if _r and (not q or q == "請在此輸入..."):      # 連續模式跑著：空白 Enter 是回應它，不是開查詢面板
            if _r.waiting:
                _r.send("")
                update_message("[連續模式] 已收到，繼續")
            else:
                update_message("連續模式正在自動執行，不用按 Enter")
            return
        if q in ("說明", "?", "？", "help"):
            input_field.delete(0, tk.END)
            show_quick_intro(force=True)
        elif q and q != "請在此輸入...":
            input_field.delete(0, tk.END)
            _close_quick_panel()    # 直接在輸入欄打了要查的資料 → 左邊萬用查詢面板與指向輸入欄的箭頭都用不到了，關掉
            open_quick_lookup(q)
        else:
            open_quick_panel()      # 空白按 Enter → 打開地籍/地址選單
        return
    if not process:
        update_message("[警告] 沒有程序實例")
        return
    poll_result = process.poll()
    if poll_result is not None:
        update_message(f"[警告] 該程序已結束")
        is_running = False
        enable_all_buttons()
        return
    try:
        user_input = input_field.get()
        # 🔥 如果是 placeholder，當作空字串
        if user_input == "請在此輸入...":
            user_input = ""
        secret = _mask_input or any(_is_secret_prompt(x) for x in _recent_out[-2:])
        id_ask = not secret and any(_is_id_prompt(x) for x in _recent_out[-2:])
        _apply_input_mask(False)
        input_field.delete(0, tk.END)
        # 🔥 重新加上 placeholder
        input_field.insert(0, "請在此輸入...")
        input_field.config(fg="#6B7280")
        if process.stdin and not process.stdin.closed:
            process.stdin.write(user_input + '\n')
            process.stdin.flush()
            display_input = ("●" * min(len(user_input), 8) + "（內容不顯示）") if (secret and user_input) else (
                _mask_id(user_input) if (id_ask and user_input.strip()) else
                user_input if user_input.strip() else "(空白或預設)")
            _recent_out.clear()
            update_message(f"[完成] 成功發送: {display_input}")
        else:
            stdin_status = "不存在" if not process.stdin else ("已關閉" if process.stdin.closed else "可用")
            update_message(f"[警告] 輸入管道狀態: {stdin_status}")
    except (OSError, ValueError, BrokenPipeError) as e:
        update_message(f"[錯誤] 發送輸入失敗: {str(e)}")
        update_message("程序可能已經異常結束")
        is_running = False
        enable_all_buttons()
        for button in all_buttons:
            if (button != real_estate_price_button and 
                button != transcript_button and 
                hasattr(button, 'cget') and 
                button.cget("text").startswith("關閉")):
                original_text = button.cget("text").replace("關閉 ", "")
                button.config(text=original_text)
    except Exception as e:
        update_message(f"[錯誤] 發送輸入時發生未預期的錯誤: {str(e)}")

def on_closing():
    global is_running, process, _steplog_closing
    _steplog_closing = True   # 關掉主程式：正在跑的那步不記結束 → 下次回到案件會提醒「沒跑完」
    if is_running and process:
        for button in all_buttons:
            if hasattr(button, 'cget') and button.cget("text").startswith("關閉"):
                exit_subprocess(button)
                break
    root.destroy()

input_field.bind("<Return>", send_input)
root.protocol("WM_DELETE_WINDOW", on_closing)

# 🔥 初始化 JSON 狀態顯示（含地號資訊）
if selected_json_path:
    filename = os.path.basename(selected_json_path)
    try:
        with open(selected_json_path, 'r', encoding='utf-8') as f:
            data = json.load(f)
        lot_display = ""
        if isinstance(data, list) and len(data) > 0:
            first_record = data[0]
            if "基本資訊" in first_record:
                lot_info = first_record["基本資訊"].get("地號建號", "")
                lot_display = simplify_lot_number(lot_info)
        
        # 🔥 從檔名提取日期時間（格式：YYYYMMDD_HHMM）
        import re
        datetime_match = re.search(r'(\d{8}_\d{4})', filename)
        datetime_str = _short_dt(datetime_match.group(1)) if datetime_match else ""

        if lot_display and datetime_str:
            json_status_label.config(text=f"{lot_display}←已做謄本結構化", fg='#006400')
        elif lot_display:
            json_status_label.config(text=f"{lot_display}←已做謄本結構化", fg='#006400')
        else:
            json_status_label.config(text=f"{datetime_str if datetime_str else filename}←已做謄本結構化", fg='#006400')
    except:
        json_status_label.config(text=f"{filename}←已做謄本結構化", fg='#006400')
else:
    # 🔥 不顯示完整路徑，避免擠掉右邊更新按鈕
    json_status_label.config(text="尚未謄本結構化", fg='#FF8C00')

# 🔥 GitHub Release 版本檢查（多源：主程式 + 兩個附屬工具）
GITHUB_REPO = "windskyshao/tw-land-tools"  # 主程式 repo（相容用）


def _ver_tuple(v):
    """版本字串轉成可比較 tuple，支援尾端字母（如 v1.5b）。

    範例：
      "1.5"   → ((1, 0), (5, 0))
      "1.5b"  → ((1, 0), (5, 2))
      "0.9.1" → ((0, 0), (9, 0), (1, 0))
    """
    import re
    parts = []
    for p in str(v).split('.'):
        m = re.match(r'^(\d+)([a-zA-Z]*)$', p.strip())
        if m:
            num = int(m.group(1))
            letter = m.group(2).lower()
            letter_val = (ord(letter[0]) - ord('a') + 1) if letter else 0
            parts.append((num, letter_val))
        else:
            try:
                parts.append((int(p), 0))
            except ValueError:
                parts.append((0, 0))
    return tuple(parts)


def _find_local_version(filename_pattern):
    """在 exe 所在目錄找符合 pattern 的檔案，回傳最新版本字串。

    例如 pattern='地籍圖處理工具v*.exe' 會找 '地籍圖處理工具v0.3.exe'，回傳 '0.3'。
    找不到則回傳 None。
    """
    import glob
    import re

    if getattr(sys, 'frozen', False):
        base_dir = os.path.dirname(sys.executable)
    else:
        base_dir = os.path.dirname(os.path.abspath(__file__))

    files = glob.glob(os.path.join(base_dir, filename_pattern))
    if not files:
        return None

    versions = []
    for f in files:
        name = os.path.basename(f)
        m = re.search(r'v(\d+(?:\.\d+)*[a-zA-Z]?)\.exe$', name)
        if m:
            versions.append((m.group(1), f))

    if not versions:
        return None

    versions.sort(key=lambda x: _ver_tuple(x[0]))
    return versions[-1][0]  # 最新版本字串


def _runtime_local_version():
    """子程式執行環境(python_embedded)版本：讀 python_embedded\runtime_version.txt。
    沒有這個檔 → 視為第 1 版(導入版本機制前就裝好的環境)；連資料夾都沒有 → None(需要下載)"""
    base_dir = os.path.dirname(sys.executable) if getattr(sys, 'frozen', False) else os.path.dirname(os.path.abspath(__file__))
    rt = os.path.join(base_dir, 'python_embedded')
    if not os.path.isdir(rt):
        return None
    try:
        with open(os.path.join(rt, 'runtime_version.txt'), 'r', encoding='utf-8') as f:
            v = f.read().strip()
        return v or '1'
    except OSError:
        return '1'


# 自動更新來源：主程式 + 三個附屬工具 + 子程式執行環境
UPDATE_SOURCES = [
    {
        'name': '地籍資料查詢系統',
        'repo': 'windskyshao/tw-land-tools',
        'local_version_fn': lambda: VERSION,
        'asset_name_prefix': 'tw-land-tools_v',
        'asset_ext': '.zip',
        'install_type': 'zip_replace',
        'rename_to_format': None,
    },
    {
        'name': '地籍圖處理工具',
        'repo': 'windskyshao/tw-cadastral-map-tool',
        'local_version_fn': lambda: _find_local_version('地籍圖處理工具v*.exe'),
        'asset_name_prefix': 'cadastral-tool_v',
        'asset_ext': '.exe',
        'install_type': 'exe_replace',
        'rename_to_format': '地籍圖處理工具v{ver}.exe',
    },
    {
        'name': '電子謄本結構化',
        'repo': 'windskyshao/tw-transcript-structurer',
        'local_version_fn': lambda: _find_local_version('電子謄本結構化v*.exe'),
        'asset_name_prefix': 'transcript-tool_v',
        'asset_ext': '.exe',
        'install_type': 'exe_replace',
        'rename_to_format': '電子謄本結構化v{ver}.exe',
    },
    {
        'name': '電傳謄本結構化',
        'repo': 'windskyshao/tw-telereport-structurer',
        'local_version_fn': lambda: _find_local_version('電傳謄本結構化v*.exe'),
        'asset_name_prefix': 'telereport-tool_v',
        'asset_ext': '.exe',
        'install_type': 'exe_replace',
        'rename_to_format': '電傳謄本結構化v{ver}.exe',
    },
    {
        # python_embedded：放在 tw-land-tools 的固定「預先發行」release(tag=runtime)，
        # 平常不動；只有子程式需要新套件時才發 python_embedded_v{N}.zip
        'name': '子程式執行環境',
        'repo': 'windskyshao/tw-land-tools',
        'release_tag': os.environ.get('LAND_RUNTIME_TAG') or 'runtime',   # 環境變數只給測試用
        'local_version_fn': _runtime_local_version,
        'asset_name_prefix': 'python_embedded_v',
        'asset_ext': '.zip',
        'install_type': 'runtime_replace',
        'rename_to_format': None,
    },
]


def _open_url_with_ssl_fallback(url, timeout=8, headers=None):
    """開啟 URL，遇 SSL 憑證驗證失敗時自動 fallback。

    優先順序：
    1. 預設 SSL（用 Windows 系統根憑證）
    2. certifi 內建的 Mozilla 根憑證（不依賴系統，較穩）

    raise：兩種方式都失敗則拋出最後一個錯誤。
    """
    import urllib.request
    import urllib.error
    import ssl

    req = urllib.request.Request(url, headers=dict({'User-Agent': 'tw-land-tools-updater'}, **(headers or {})))

    # Try 1：預設（使用 Windows 系統根憑證）
    try:
        return urllib.request.urlopen(req, timeout=timeout)
    except urllib.error.URLError as e:
        last_error = e
        # 只對 SSL 錯誤做 fallback，其他錯誤（網路斷線等）直接拋出
        if not isinstance(getattr(e, 'reason', None), ssl.SSLError):
            raise

    # Try 2：用 certifi 內建的 CA bundle
    try:
        import certifi
        ctx = ssl.create_default_context(cafile=certifi.where())
        return urllib.request.urlopen(req, timeout=timeout, context=ctx)
    except urllib.error.URLError as e:
        last_error = e
    except ImportError:
        pass  # 沒裝 certifi，沿用 last_error

    raise last_error


def _check_one_source(source):
    """檢查單一 update source。回傳 dict 包含本地/遠端版號、asset 等資訊。"""
    import urllib.request
    import urllib.error

    result = {
        'source': source,
        'local_version': None,
        'remote_version': None,
        'has_update': False,
        'asset_url': None,
        'asset_name': None,
        'release_url': None,
        'release_notes': '',
        'error': None,
    }

    # 抓本地版號
    try:
        result['local_version'] = source['local_version_fn']()
    except Exception as e:
        result['error'] = f"無法取得本地版號：{e}"
        return result

    # 抓 GitHub release（含 SSL fallback）
    if source.get('release_tag'):
        api_url = f"https://api.github.com/repos/{source['repo']}/releases/tags/{source['release_tag']}"
    else:
        api_url = f"https://api.github.com/repos/{source['repo']}/releases/latest"
    try:
        with _open_url_with_ssl_fallback(api_url, timeout=8) as resp:
            data = json.loads(resp.read().decode('utf-8'))
    except urllib.error.HTTPError as e:
        if e.code == 404:
            result['error'] = '尚無 release'
        else:
            result['error'] = f"HTTP {e.code}"
        return result
    except Exception as e:
        # 把 SSL 錯誤訊息簡化
        err_msg = str(e)
        if 'CERTIFICATE_VERIFY_FAILED' in err_msg:
            result['error'] = '憑證驗證失敗（請檢查日期/Windows Update）'
        else:
            result['error'] = f"連線失敗：{e}"
        return result

    remote_tag = (data.get('tag_name') or '').lstrip('v').strip()
    if source.get('release_tag'):
        # 固定 tag：版本寫在 asset 檔名(python_embedded_v2.zip → 2)
        remote_tag = ''
        for a in data.get('assets') or []:
            m = re.match(re.escape(source['asset_name_prefix']) + r'(\d+(?:\.\d+)*)' + re.escape(source['asset_ext']) + '$',
                         a.get('name', ''), re.I)
            if m and (not remote_tag or _ver_tuple(m.group(1)) > _ver_tuple(remote_tag)):
                remote_tag = m.group(1)
    result['remote_version'] = remote_tag
    result['release_notes'] = (data.get('body') or '').strip()
    result['release_url'] = data.get('html_url', '')

    if not remote_tag:
        result['error'] = '無法解析 tag'
        return result
    if not re.fullmatch(r"\d+(?:\.\d+)*[a-z]?", remote_tag):          # 🔒 版本號只能是 1.1.9g 這種格式
        result['error'] = f'版本號格式不正確：{remote_tag[:20]}'
        return result

    # 找對應的 asset
    assets = data.get('assets') or []
    prefix = source['asset_name_prefix']
    ext = source['asset_ext']
    for a in assets:
        name = a.get('name', '')
        if source.get('release_tag') and name != f"{prefix}{remote_tag}{ext}":
            continue
        if name.startswith(prefix) and name.lower().endswith(ext.lower()):
            if not re.fullmatch(r"[\w.\-]+", name) or not str(a.get('browser_download_url', '')).startswith("https://github.com/"):
                continue                                                  # 🔒 檔名/下載來源不對就不用
            result['asset_url'] = a['browser_download_url']
            result['asset_name'] = name
            result['asset_digest'] = (a.get('digest') or '')              # GitHub 記錄的 sha256(下載後比對)
            _sig = next((x for x in assets if x.get('name') == name + '.sig'), None)
            result['sig_url'] = _sig.get('browser_download_url', '') if _sig else ''   # 開發者簽章(下載後驗證)
            break

    # 比較版本
    local_v = result['local_version']
    if local_v is None:
        # 🔥 本機沒有這個工具 exe（例如不隨主程式附帶、改由更新下載的電傳謄本結構化）
        #    → 只要遠端有發行版就視為「需要下載」，讓首次取得也能自動補上。
        #    （主程式自身 local_version_fn 回傳 VERSION，永遠不為 None，不受影響）
        result['has_update'] = True
    elif _ver_tuple(remote_tag) > _ver_tuple(local_v):
        result['has_update'] = True

    return result

def perform_multi_update(updates):
    """多項目自動更新：依序下載所有 asset，產生單一 updater.bat 處理全部替換、重啟。

    updates: list of _check_one_source 結果 dict
    支援的 install_type：
      - 'zip_replace'：主程式 zip → 解壓 → 覆寫 exe + _internal/
      - 'exe_replace'：工具 exe → 改名成中文 → 刪舊版 → 搬新版到位
    """
    import tempfile
    import urllib.request
    import os
    import sys
    import subprocess
    import zipfile
    import shutil

    if not getattr(sys, 'frozen', False):
        show_large_message("提示", "開發環境不支援自動更新。\n請手動 git pull 並重新打包。")
        return

    current_exe = sys.executable
    exe_dir = os.path.dirname(current_exe)

    temp_dir = tempfile.mkdtemp(prefix="land_update_")

    # === 階段 1：下載(＋解壓)所有 asset 到 temp ===
    # ★在背景執行緒跑、另開進度視窗：以前在主畫面同一個執行緒下載，下載中點一下視窗 Windows 就判定
    #   「沒有回應」、畫面凍住(其實還在下載)；而且只試一次，網路一抖就整個失敗、要再按一次更新
    global _UPDATE_WIN
    if _UPDATE_WIN is not None:                   # 已經在下載了(又按了一次更新) → 把進度視窗叫到前面就好
        try:
            _UPDATE_WIN.win.deiconify()
            _UPDATE_WIN.win.lift()
            shutil.rmtree(temp_dir, ignore_errors=True)
            return
        except Exception:
            _UPDATE_WIN = None
    prog = _UPDATE_WIN = _UpdateProgressWin(len(updates))
    state = {'done': False, 'results': None, 'error': None, 'cancelled': False}

    def _worker():
        try:
            state['results'] = _update_download_all(updates, temp_dir, exe_dir, prog)
        except _UpdateCancelled:
            state['cancelled'] = True
        except _UpdateError as e:
            state['error'] = (e.title, e.msg)
        except Exception as e:
            state['error'] = ("更新失敗", f"{e}\n\n所有更新已取消，原本的程式沒有被動到。")
        finally:
            state['done'] = True

    import threading
    threading.Thread(target=_worker, daemon=True).start()

    def _poll():
        prog.pump()
        if not state['done']:
            root.after(150, _poll)
            return
        global _UPDATE_WIN
        prog.close()
        _UPDATE_WIN = None
        if state['cancelled'] or state['error'] or not state['results']:
            shutil.rmtree(temp_dir, ignore_errors=True)
            if state['cancelled']:
                update_message("⏹ 已取消更新，原本的程式沒有被動到")
            elif state['error']:
                update_message(f"❌ 更新失敗：{state['error'][0]}")
                show_large_message(*state['error'])
            else:
                show_large_message("更新", "沒有可下載的項目")
            return
        _finish_multi_update(updates, state['results'], temp_dir, exe_dir, current_exe)
    _poll()


_UPDATE_WIN = None


class _UpdateCancelled(Exception):
    pass


class _UpdateError(Exception):
    def __init__(self, title, msg):
        super().__init__(msg)
        self.title, self.msg = title, msg


class _UpdateProgressWin:
    """更新下載進度視窗(主執行緒畫面；背景執行緒只透過 post() 丟訊息進來)"""

    def __init__(self, total):
        import queue as _q
        self.q = _q.Queue()
        self.cancel_flag = False
        self.win = w = tk.Toplevel(root)
        w.title("下載更新中")
        w.configure(bg="white")
        w.resizable(False, False)
        w.transient(root)
        w.protocol("WM_DELETE_WINDOW", self._ask_cancel)
        f = tk.Frame(w, bg="white", padx=26, pady=20)
        f.pack(fill=tk.BOTH, expand=True)
        tk.Label(f, text="正在下載更新", font=("Microsoft JhengHei", 16, "bold"), fg="#1E3A8A", bg="white").pack(anchor="w")
        self.item = tk.Label(f, text=f"準備中…（共 {total} 項）", font=("Microsoft JhengHei", 13), fg="#111827", bg="white")
        self.item.pack(anchor="w", pady=(10, 6))
        self.bar = ttk.Progressbar(f, length=480, mode="determinate", maximum=100)
        self.bar.pack(fill=tk.X)
        self.detail = tk.Label(f, text="", font=("Microsoft JhengHei", 12), fg="#374151", bg="white")
        self.detail.pack(anchor="w", pady=(6, 0))
        self.note = tk.Label(f, text="", font=("Microsoft JhengHei", 12, "bold"), fg="#B45309", bg="white",
                             wraplength=480, justify="left")
        self.note.pack(anchor="w", pady=(4, 0))
        tk.Label(f, text="更新中主畫面先暫停使用（避免做到一半被關掉）；\n下載完會自動關閉程式、更新、重新開啟。",
                 font=("Microsoft JhengHei", 12), fg="#374151", bg="white", wraplength=480,
                 justify="left").pack(anchor="w", pady=(12, 0))
        tk.Button(f, text="取消更新", font=("Microsoft JhengHei", 12), command=self._ask_cancel,
                  relief="groove", padx=14).pack(anchor="e", pady=(12, 0))
        w.update_idletasks()
        x = root.winfo_rootx() + (root.winfo_width() - w.winfo_width()) // 2
        y = root.winfo_rooty() + (root.winfo_height() - w.winfo_height()) // 3
        w.geometry(f"+{max(0, x)}+{max(0, y)}")
        # ★下載完程式會自動關閉重開：主畫面這段時間點不動，免得開了查詢做到一半被關掉
        try:
            root.attributes('-disabled', True)
        except Exception:
            pass

    def _ask_cancel(self):
        if show_large_yesno("取消更新", "確定要取消這次更新嗎？\n（原本的程式不會被動到，之後可以再按更新）"):
            self.cancel_flag = True
            self.note.configure(text="正在取消…")

    def post(self, **kw):                      # 背景執行緒呼叫
        if self.cancel_flag:
            raise _UpdateCancelled()
        self.q.put(kw)

    def pump(self):                            # 主執行緒呼叫
        try:
            while True:
                kw = self.q.get_nowait()
                if "item" in kw:
                    self.item.configure(text=kw["item"])
                if "pct" in kw:
                    if kw["pct"] is None:
                        self.bar.configure(mode="indeterminate")
                        self.bar.start(12)
                    else:
                        self.bar.stop()
                        self.bar.configure(mode="determinate", value=kw["pct"])
                if "detail" in kw:
                    self.detail.configure(text=kw["detail"])
                if "note" in kw:
                    self.note.configure(text=kw["note"])
                if "log" in kw:
                    update_message(kw["log"])
        except Exception:
            pass

    def close(self):
        try:
            root.attributes('-disabled', False)
        except Exception:
            pass
        try:
            self.bar.stop()
            self.win.destroy()
        except Exception:
            pass


def _mb(n):
    return f"{n / 1048576:.1f} MB"


def _download_resumable(url, path, prog, label, tries=8):
    """下載到 path：中斷會自動重試(最多 tries 次)，而且從已下載的地方續傳，不用整個重來。
    下載完檢查大小跟伺服器說的一樣才算成功。回傳下載的位元組數"""
    import time
    total = 0
    last_err = None
    for attempt in range(1, tries + 1):
        have = os.path.getsize(path) if os.path.exists(path) else 0
        if total and have >= total:
            return have
        hdr = {'Range': f'bytes={have}-'} if have else None
        try:
            with _open_url_with_ssl_fallback(url, timeout=30, headers=hdr) as r:
                code = getattr(r, 'status', None) or r.getcode()
                if have and code != 206:          # 伺服器不支援續傳 → 從頭來
                    have = 0
                length = int(r.headers.get('Content-Length', 0) or 0)
                total = have + length if length else total
                mode = 'ab' if have else 'wb'
                got, t0, t_last = have, time.time(), 0
                with open(path, mode) as f:
                    while True:
                        chunk = r.read(256 * 1024)
                        if not chunk:
                            break
                        f.write(chunk)
                        got += len(chunk)
                        now = time.time()
                        if now - t_last > 0.25:
                            t_last = now
                            spd = (got - have) / max(now - t0, 0.001)
                            if total:
                                left = (total - got) / spd if spd > 0 else 0
                                prog.post(pct=got * 100 / total,
                                          detail=f"{got * 100 // total}%　{_mb(got)} / {_mb(total)}　"
                                                 f"{_mb(spd)}/秒　約剩 {int(left // 60)} 分 {int(left % 60)} 秒")
                            else:
                                prog.post(detail=f"{_mb(got)}　{_mb(spd)}/秒")
            if total and got < total:
                raise IOError(f"連線提早結束（{_mb(got)} / {_mb(total)}）")
            prog.post(note="")
            return got
        except _UpdateCancelled:
            raise
        except Exception as e:
            last_err = e
            if 'CERTIFICATE_VERIFY_FAILED' in str(e):
                raise _UpdateError("下載失敗：SSL 憑證問題",
                                   f"{label} 無法下載。\n\n請檢查本機：\n  1. 日期時間是否正確\n"
                                   f"  2. Windows Update 是否最新\n  3. 防火牆/防毒是否擋住 GitHub\n\n"
                                   f"或到 GitHub release 頁面用瀏覽器手動下載。")
            if attempt >= tries:
                break
            wait = min(3 * attempt, 15)
            have = os.path.getsize(path) if os.path.exists(path) else 0
            for sec in range(wait, 0, -1):
                prog.post(note=f"網路中斷（{str(e)[:50]}），{sec} 秒後自動重試（第 {attempt + 1}/{tries} 次）"
                               + (f"，從 {_mb(have)} 接著下載" if have else ""))
                time.sleep(1)
    raise _UpdateError("下載失敗", f"{label}：試了 {tries} 次都沒有成功（{last_err}）。\n\n"
                                   f"可能是網路不穩，請稍後再按右上角 🔄 更新。\n所有更新已取消，原本的程式沒有被動到。")


def _update_download_all(updates, temp_dir, exe_dir, prog):
    """(背景執行緒) 依序下載、解壓；回傳 download_results。錯誤丟 _UpdateError、取消丟 _UpdateCancelled"""
    import zipfile
    import shutil
    download_results = []
    total_count = len(updates)
    for idx, u in enumerate(updates, 1):
        if not u.get('asset_url') or not u.get('asset_name'):
            prog.post(log=f"⚠️ [{idx}/{total_count}] {u['source']['name']} 沒有可下載的 asset，跳過")
            continue
        source = u['source']
        name = source['name']
        ver = u['remote_version']
        prog.post(item=f"[{idx}/{total_count}] {name} v{ver}", pct=0, detail="連線中…", note="",
                  log=f"⏬ [{idx}/{total_count}] 下載 {name} v{ver}…（進度在另一個小視窗）")
        dl_path = os.path.join(temp_dir, u['asset_name'])
        got = _download_resumable(u['asset_url'], dl_path, prog, name)
        _dg = u.get('asset_digest') or ''
        if _dg.lower().startswith('sha256:'):                             # 🔒 跟 GitHub 記錄的雜湊比對，不符就不裝
            import hashlib
            _h = hashlib.sha256()
            with open(dl_path, 'rb') as _f:
                for _b in iter(lambda: _f.read(1 << 20), b''):
                    _h.update(_b)
            if _h.hexdigest().lower() != _dg.split(':', 1)[1].strip().lower():
                try:
                    os.remove(dl_path)                                    # 壞檔刪掉，下次重新下載
                except OSError:
                    pass
                raise _UpdateError("檔案驗證不符", f"{name} 下載的檔案跟 GitHub 記錄的不一樣（可能下載不完整或被竄改）。\n\n"
                                                 "這次沒有安裝任何東西，請稍後再按一次更新。")
        # 🔒 開發者簽章：只有開發者電腦上的私鑰簽得出來，GitHub 帳號被盜也做不出假版本
        _sig_ok = False
        try:
            import release_verify
            _su = u.get('sig_url') or ''
            if _su.startswith('https://github.com/'):
                with _open_url_with_ssl_fallback(_su, timeout=30) as _r:
                    _sig_ok = release_verify.verify_file(dl_path, u['asset_name'], _r.read(4096).decode('ascii', 'ignore'))
        except Exception:
            _sig_ok = False
        if not _sig_ok:
            try:
                os.remove(dl_path)
            except OSError:
                pass
            raise _UpdateError("簽章驗證不通過", f"{name} v{ver} 沒有開發者的簽章，或簽章對不上。\n\n"
                                                "為了安全這次不安裝（原本的程式沒有被動到）。請跟開發者確認。")
        prog.post(pct=100, log=f"✅ [{idx}/{total_count}] {name} 下載完成（{_mb(got)}，簽章驗證通過）")

        install_type = source['install_type']
        if install_type == 'zip_replace':
            extract_dir = os.path.join(temp_dir, f"extracted_{idx}")
            prog.post(item=f"[{idx}/{total_count}] 解壓 {name}…", pct=None, detail="")
            try:
                with zipfile.ZipFile(dl_path, 'r') as z:
                    z.extractall(extract_dir)
            except Exception as e:
                raise _UpdateError("解壓失敗", f"{name}：{e}\n\n下載的檔案可能不完整，請再按一次更新。")
            entries = os.listdir(extract_dir)
            if len(entries) == 1 and os.path.isdir(os.path.join(extract_dir, entries[0])):
                src_root = os.path.join(extract_dir, entries[0])
            else:
                src_root = extract_dir
            new_main_exe = os.path.join(src_root, '地籍資料查詢系統.exe')
            if not os.path.exists(new_main_exe):
                raise _UpdateError("更新失敗", f"zip 內找不到 地籍資料查詢系統.exe\n預期：{new_main_exe}")
            download_results.append({'type': 'zip', 'name': name, 'src_root': src_root, 'new_exe_path': new_main_exe})

        elif install_type == 'runtime_replace':
            # 直接解壓到程式資料夾旁的 python_embedded_new(同一顆磁碟，之後才能整個資料夾瞬間對調)
            new_rt = os.path.join(exe_dir, 'python_embedded_new')
            try:
                shutil.rmtree(new_rt, ignore_errors=True)
                prog.post(item=f"[{idx}/{total_count}] 解壓 {name}（檔案很多，約需 1~3 分鐘）…", pct=None, detail="")
                with zipfile.ZipFile(dl_path, 'r') as z:
                    z.extractall(new_rt)
                os.remove(dl_path)
                if not os.path.exists(os.path.join(new_rt, 'python.exe')) or \
                        not os.path.exists(os.path.join(new_rt, 'pythonw.exe')):
                    raise RuntimeError("壓縮檔內找不到 python.exe / pythonw.exe")
                with open(os.path.join(new_rt, 'runtime_version.txt'), 'w', encoding='utf-8') as f:
                    f.write(str(ver))
            except _UpdateCancelled:
                shutil.rmtree(new_rt, ignore_errors=True)
                raise
            except Exception as e:
                shutil.rmtree(new_rt, ignore_errors=True)
                raise _UpdateError("解壓失敗", f"{name}：{e}\n\n所有更新已取消，原本的環境沒有被動到。")
            download_results.append({'type': 'runtime', 'name': name, 'new_dir': new_rt})

        elif install_type == 'exe_replace':
            target_filename = source['rename_to_format'].format(ver=ver)
            old_glob = source['rename_to_format'].replace('{ver}', '*')
            download_results.append({'type': 'exe', 'name': name, 'src_path': dl_path,
                                     'target_filename': target_filename, 'old_glob': old_glob})
    return download_results


def _bat_wait_main_closed(current_exe):
    """updater/復原 bat 用：複製前確認這個資料夾的主程式真的都關了，15 秒還關不掉就停下來請使用者自己關、按任意鍵再檢查。
    只強制關「完整路徑就是這個 exe」的；讀不到路徑的同名程式(系統管理員身分開的)不碰，但當成可能還佔著 → 停下來請使用者關
    (12-24 Dot：別的資料夾的同名安裝不能被關)。★12-24 同事更新時主程式沒關掉→
    robocopy 每個檔「被別的程式使用」一直重試、看起來無限重複，還會留下一半新一半舊的 _internal"""
    return [
        f'set "UPD_EXE={current_exe}"',
        ':wait_main_closed',
        'powershell -NoProfile -ExecutionPolicy Bypass -Command "$p=$env:UPD_EXE; for($i=0;$i -lt 15;$i++){ '
        '$r=@(Get-Process -Name ([IO.Path]::GetFileNameWithoutExtension($p)) -ErrorAction SilentlyContinue | '
        'Where-Object { -not $_.Path -or $_.Path -eq $p }); if($r.Count -eq 0){ exit 0 }; '
        # 12-26 Dot：前 5 秒先請它自己正常關(CloseMainWindow)，還關不掉才強制關
        '$r | Where-Object { $_.Path -eq $p } | ForEach-Object { if($i -lt 5){ [void]$_.CloseMainWindow() } '
        'else { Stop-Process -Id $_.Id -Force -ErrorAction SilentlyContinue } }; Start-Sleep -Seconds 1 }; exit 1"',
        'if errorlevel 1 (',
        '    echo.',
        '    echo [!] 地籍資料查詢系統 還開著，檔案被佔住沒辦法更新（目前什麼都還沒改）。',
        '    echo     請把「地籍資料查詢系統」的視窗都關掉（關不掉就用工作管理員結束它），',
        '    echo     關好之後，在這個黑色視窗按任意鍵繼續。',
        '    pause',
        '    goto wait_main_closed',
        ')',
    ]


def _finish_multi_update(updates, download_results, temp_dir, exe_dir, current_exe):
    """(主執行緒) 全部下載好之後：產生 updater.bat → 提示 → 啟動 updater、關閉主程式"""
    import subprocess
    # === 階段 2：產生 updater.bat ===
    updater_path = os.path.join(temp_dir, "_updater.bat")

    bat_lines = [
        '@echo off',
        'setlocal EnableDelayedExpansion',
        'chcp 65001 > nul',
        'title Updating - DO NOT CLOSE THIS WINDOW',
        'echo.',
        'echo ============================================================',
        f'echo  Auto Update ({len(download_results)} items)',
        'echo ============================================================',
        'echo.',
        'echo Waiting for main program to fully release files...',
        # 🔥 等久一點，給 Windows 充分時間釋放 pyd 等檔案
        'timeout /t 8 /nobreak > nul',
        # (12-24 Dot：以前這裡 taskkill /IM 按名稱關 → 會連別的資料夾的安裝一起關；改由 _bat_wait_main_closed 只關這個路徑的)
        # ★12-24 同事更新時主程式根本沒關掉(視窗還開著)→ robocopy 每個檔「被別的程式使用」一直重試、看起來無限重複，
        #   而且會留下一半新一半舊的 _internal。→ 複製前確認這個資料夾的主程式真的都關了；關不掉就請使用者自己關，
        #   關好才往下做(什麼都還沒動到)
    ] + _bat_wait_main_closed(current_exe) + [
        '',
        # 🔥 程式資料夾寫不進去(權限被收緊、裝在別的帳號建的資料夾…)→ 跳 UAC 用系統管理員身分重跑這個 bat
        #    路徑放環境變數傳給 PowerShell，中文路徑不用再跳脫引號
        'set "UPD_BAT=%~f0"',
        'if /i not "%~1"=="elev" (',
        f'    copy /Y nul "{exe_dir}\\_internal\\_wtest.tmp" >nul 2>&1',
        f'    if not exist "{exe_dir}\\_internal\\_wtest.tmp" (',
        '        echo No permission to write the program folder - asking for administrator rights...',
        '        powershell -NoProfile -ExecutionPolicy Bypass -Command "Start-Process -FilePath $env:ComSpec '
        '-ArgumentList (\'/c \\"\' + $env:UPD_BAT + \'\\" elev\') -Verb RunAs"',
        '        exit /b 0',
        '    )',
        f'    del /Q "{exe_dir}\\_internal\\_wtest.tmp" >nul 2>&1',
        ')',
        '',
    ]

    total_steps = len(download_results) + 1  # +1 for restart

    for i, dr in enumerate(download_results, 1):
        bat_lines.append(f'echo [{i}/{total_steps}] {dr["name"]}...')

        if dr['type'] == 'zip':
            # 🔥 主程式更新前，先把「目前版本」備份到 _backup_prev（供「復原上一版」用）
            #    ★12-26 Dot：備份失敗(半套)不能留著當「上一版」，也不要悶著頭就開始覆蓋 →
            #      刪掉半套備份、停下來問：Y 不備份照樣更新／N 取消(什麼都還沒改，重開舊版)
            bat_lines.extend([
                'echo   backing up current version...',
                f'rmdir /S /Q "{exe_dir}\\_backup_prev" 2>nul',
                f'mkdir "{exe_dir}\\_backup_prev" 2>nul',
                f'robocopy "{exe_dir}\\_internal" "{exe_dir}\\_backup_prev\\_internal" /E /R:3 /W:1 /NFL /NDL /NJH /NJS >nul',
                f'if errorlevel 8 goto backup_fail_{i}',
                f'copy /Y "{current_exe}" "{exe_dir}\\_backup_prev\\地籍資料查詢系統.exe" >nul',
                f'if errorlevel 1 goto backup_fail_{i}',
                f'>"{exe_dir}\\_backup_prev\\version.txt" echo {VERSION}',
                f'goto backup_ok_{i}',
                f':backup_fail_{i}',
                f'rmdir /S /Q "{exe_dir}\\_backup_prev" 2>nul',
                'echo.',
                'echo [X] 備份目前版本失敗（目前什麼都還沒改）。照樣更新的話，這次之後就沒辦法「復原上一版」。',
                'choice /C YN /M "要照樣更新嗎？Y＝照樣更新，N＝先不更新(重開目前版本)"',
                'if errorlevel 2 (',
                f'    start "" "{current_exe}"',
                '    exit /b 1',
                ')',
                f':backup_ok_{i}',
                '',
            ])
            # 主程式：更新 _internal/ + 替換 exe + 複製其他頂層檔案
            # 🔥 robocopy /R:10 /W:2 = 最多 10 次重試、每次間隔 2 秒（共可撐 ~20 秒檔案釋放）
            bat_lines.extend([
                f'if exist "{dr["src_root"]}\\_internal" (',
                f'    robocopy "{dr["src_root"]}\\_internal" "{exe_dir}\\_internal" /E /R:10 /W:2 /NFL /NDL /NJH /NJS',
                '    if errorlevel 8 (',
                f'        echo [X] {dr["name"]} _internal update failed',
                '        pause',
                '        exit /b 1',
                '    )',
                ')',
                f'move /Y "{dr["new_exe_path"]}" "{current_exe}"',
                'if errorlevel 1 (',
                f'    echo [X] {dr["name"]} exe replace failed - file may still be in use',
                '    pause',
                '    exit /b 1',
                ')',
                f'for %%F in ("{dr["src_root"]}\\*") do (',
                '    if not "%%~xF"=="" (',
                '        if /I not "%%~nxF"=="地籍資料查詢系統.exe" (',
                f'            copy /Y "%%F" "{exe_dir}\\%%~nxF" > nul',
                '        )',
                '    )',
                ')',
                '',
            ])
        elif dr['type'] == 'runtime':
            # 執行環境：先關掉還在跑的子程式(只限本程式 python_embedded 裡的 python/pythonw)，
            # 再「舊→_old、新→正式」對調；任何一步失敗就換回舊版，不會留下半套環境
            rt = os.path.join(exe_dir, 'python_embedded')
            rt_old = os.path.join(exe_dir, 'python_embedded_old')
            bat_lines.extend([
                'powershell -NoProfile -Command "Get-Process python,pythonw -ErrorAction SilentlyContinue | '
                f'Where-Object {{ $_.Path -like \'{rt}\\*\' }} | Stop-Process -Force" >nul 2>&1',
                'timeout /t 2 /nobreak > nul',
                f'if exist "{rt_old}" rmdir /S /Q "{rt_old}"',
                'set RT_OK=0',
                # ★2026-11-28 家裡電腦直接複製主程式(沒有舊 python_embedded)→「舊→_old」那步必失敗,
                #   被誤報「舊環境被占用」、新環境永遠裝不上 → 本來就沒有舊環境就直接放新的
                f'if not exist "{rt}" set RT_OK=1',
                'for /L %%i in (1,1,10) do (',
                '    if "!RT_OK!"=="0" (',
                f'        move "{rt}" "{rt_old}" >nul 2>&1 && set RT_OK=1',
                '        if "!RT_OK!"=="0" ping -n 3 127.0.0.1 > nul',
                '    )',
                ')',
                'if "!RT_OK!"=="0" (',
                f'    echo [X] {dr["name"]}：舊環境被占用，無法替換（原本的環境保持不變）',
                f'    rmdir /S /Q "{dr["new_dir"]}" 2>nul',
                '    pause',
                ') else (',
                # ★剛解壓的新環境(2 萬多個檔)常被防毒掃描鎖住，搬一次就失敗(同事 10-26 遇到)→
                #   重試 20 次(每次等 3 秒)；還不行改用 robocopy 複製；都失敗才換回舊環境
                '    set NEW_OK=0',
                '    for /L %%j in (1,1,20) do (',
                '        if "!NEW_OK!"=="0" (',
                f'            move "{dr["new_dir"]}" "{rt}" >nul 2>&1 && set NEW_OK=1',
                '            if "!NEW_OK!"=="0" (',
                '                echo   waiting for antivirus scan... %%j/20',
                '                ping -n 4 127.0.0.1 > nul',          # 等約 3 秒(timeout 在沒有主控台輸入時會直接跳過)
                '            )',
                '        )',
                '    )',
                '    if "!NEW_OK!"=="0" (',
                '        echo   copying new environment instead...',
                f'        robocopy "{dr["new_dir"]}" "{rt}" /E /R:5 /W:3 /NFL /NDL /NJH /NJS /NP >nul',
                '        if !errorlevel! LSS 8 (',
                '            set NEW_OK=1',
                f'            start "" /B cmd /c rmdir /S /Q "{dr["new_dir"]}"',
                '        )',
                '    )',
                '    if "!NEW_OK!"=="0" (',
                f'        echo [X] {dr["name"]}：新環境搬移失敗，已換回原本的環境（稍後再按更新即可，程式照常可用）',
                f'        rmdir /S /Q "{rt}" 2>nul',
                f'        move "{rt_old}" "{rt}" >nul 2>&1',
                '        pause',
                '    ) else (',
                f'        echo   [OK] {dr["name"]} 已更新',
                f'        start "" /B cmd /c rmdir /S /Q "{rt_old}"',
                '    )',
                ')',
                '',
            ])
        elif dr['type'] == 'exe':
            # 工具：刪舊版 glob 結果（排除目標檔名）+ 搬新版改名
            target_path = os.path.join(exe_dir, dr['target_filename'])
            old_glob_path = os.path.join(exe_dir, dr['old_glob'])
            bat_lines.extend([
                f'for %%F in ("{old_glob_path}") do (',
                f'    if /I not "%%~nxF"=="{dr["target_filename"]}" (',
                '        del /Q "%%F" 2>nul',
                '    )',
                ')',
                f'move /Y "{dr["src_path"]}" "{target_path}"',
                'if errorlevel 1 (',
                f'    echo [X] {dr["name"]} replace failed',
                '    pause',
                '    exit /b 1',
                ')',
                '',
            ])

    # 重啟主程式
    bat_lines.extend([
        f'echo [{total_steps}/{total_steps}] Starting new version...',
        # 系統管理員身分重跑的：用 explorer 開回一般身分(不然檔案總管拖不進來)
        'if /i "%~1"=="elev" (',
        f'    explorer.exe "{current_exe}"',
        ') else (',
        f'    start "" "{current_exe}"',
        ')',
        '',
        'timeout /t 1 /nobreak > nul',
        # 同一行執行：bat 本身就在 temp_dir 裡，分兩行的話刪掉自己後 cmd 讀不到下一行 →
        # 印「系統找不到指定的路徑」且視窗不會關
        f'(rd /s /q "{temp_dir}" 2>nul) & exit',
    ])

    bat_content = '\r\n'.join(bat_lines) + '\r\n'

    try:
        with open(updater_path, 'wb') as f:
            f.write(bat_content.encode('utf-8'))
    except Exception as e:
        show_large_message("建立 updater 失敗", str(e))
        return

    # === 階段 3：顯示總結、啟動 updater、退出 ===
    summary_lines = []
    for u in updates:
        if u.get('asset_url') and u.get('asset_name'):
            summary_lines.append(f"  • {u['source']['name']}：v{u['local_version'] or '?'} → v{u['remote_version']}")

    show_large_message(
        "即將重新啟動",
        f"全部下載完成！即將替換以下檔案：\n\n"
        + '\n'.join(summary_lines)
        + "\n\n程式即將關閉、自動更新、重啟。\n請勿關閉接下來出現的黑色視窗。"
    )

    try:
        subprocess.Popen(['cmd', '/c', updater_path], creationflags=getattr(subprocess, 'CREATE_NEW_CONSOLE', 0))
    except Exception as e:
        show_large_message("啟動 updater 失敗", str(e))
        return

    try:
        root.quit()
    except Exception:
        pass
    sys.exit(0)


def perform_self_update(download_url, new_version, asset_name):
    """[相容] 包成單一項目呼叫 perform_multi_update。"""
    fake_update = {
        'source': UPDATE_SOURCES[0],  # 主程式
        'asset_url': download_url,
        'asset_name': asset_name,
        'remote_version': new_version,
        'local_version': VERSION,
    }
    perform_multi_update([fake_update])


def _get_prev_backup_info():
    """若有可復原的上一版備份，回傳 (backup_dir, version)；否則 None。"""
    try:
        if not getattr(sys, 'frozen', False):
            return None
        exe_dir = os.path.dirname(sys.executable)
        bk = os.path.join(exe_dir, '_backup_prev')
        vf = os.path.join(bk, 'version.txt')
        if os.path.isdir(bk) and os.path.isdir(os.path.join(bk, '_internal')) and os.path.exists(vf):
            with open(vf, 'r', encoding='utf-8', errors='ignore') as f:
                ver = f.read().strip()
            return bk, (ver or '(未知)')
    except Exception:
        pass
    return None


def restore_previous_version():
    """復原到上一版（更新前自動備份的版本）。用於新版有問題時。"""
    import tempfile
    import subprocess

    info = _get_prev_backup_info()
    if not info:
        show_large_message("復原上一版", "目前沒有可復原的上一版。\n\n（每次『自動更新』成功後，才會留下可復原的備份）")
        return
    bk_dir, bk_ver = info

    if not show_large_yesno(
        "復原上一版",
        f"要從目前的 v{VERSION} 復原回上一版 v{bk_ver} 嗎？\n\n"
        f"（適用於：更新後的新版有問題，想先退回能正常運作的舊版）\n\n"
        f"確認後程式會關閉、自動還原、再重新啟動。\n請勿關閉接下來出現的黑色視窗。"
    ):
        return

    exe_dir = os.path.dirname(sys.executable)
    current_exe = sys.executable
    bk_exe = os.path.join(bk_dir, '地籍資料查詢系統.exe')
    temp_dir = tempfile.mkdtemp(prefix="land_restore_")
    restore_path = os.path.join(temp_dir, "_restore.bat")

    lines = [
        '@echo off',
        'chcp 65001 > nul',
        'title Restoring previous version - DO NOT CLOSE THIS WINDOW',
        'echo.',
        'echo Restoring previous version...',
        'echo Waiting for main program to fully release files...',
        'timeout /t 8 /nobreak > nul',
    ] + _bat_wait_main_closed(current_exe) + [
        f'robocopy "{bk_dir}\\_internal" "{exe_dir}\\_internal" /E /R:10 /W:2 /NFL /NDL /NJH /NJS',
        'if errorlevel 8 ( echo [X] restore _internal failed & pause & exit /b 1 )',
        f'copy /Y "{bk_exe}" "{current_exe}" >nul',
        'if errorlevel 1 ( echo [X] restore exe failed & pause & exit /b 1 )',
        'echo Restart...',
        f'start "" "{current_exe}"',
        'timeout /t 1 /nobreak > nul',
        f'rd /s /q "{temp_dir}" 2>nul',
        'exit',
    ]
    try:
        with open(restore_path, 'wb') as f:
            f.write(('\r\n'.join(lines) + '\r\n').encode('utf-8'))
    except Exception as e:
        show_large_message("建立還原程序失敗", str(e))
        return

    show_large_message(
        "即將復原並重啟",
        f"即將復原到 v{bk_ver}。\n程式會關閉、自動還原、再重啟。\n請勿關閉接下來出現的黑色視窗。"
    )
    try:
        subprocess.Popen(['cmd', '/c', restore_path], creationflags=getattr(subprocess, 'CREATE_NEW_CONSOLE', 0))
    except Exception as e:
        show_large_message("啟動還原程序失敗", str(e))
        return
    try:
        root.quit()
    except Exception:
        pass
    sys.exit(0)


def _capture_screen_png_bytes():
    """🔒 只擷取「本程式主視窗」(以前是整個螢幕，會拍到 LINE、Email、別的謄本)，回傳 PNG bytes；失敗回 None。"""
    try:
        from PIL import ImageGrab
        import io
        root.update_idletasks()
        x, y = root.winfo_rootx(), root.winfo_rooty()
        img = ImageGrab.grab(bbox=(x, y, x + root.winfo_width(), y + root.winfo_height()))
        buf = io.BytesIO()
        img.save(buf, format='PNG')
        return buf.getvalue()
    except Exception as e:
        try:
            print(f"[feedback] 截圖失敗: {e}")
        except Exception:
            pass
        return None


def _load_image_as_png_bytes(path):
    """讀取使用者選的圖片檔，統一轉成 PNG bytes（確保 LINE 能顯示）；失敗回 None。"""
    try:
        from PIL import Image
        import io
        img = Image.open(path)
        img = img.convert('RGB')
        buf = io.BytesIO()
        img.save(buf, format='PNG')
        return buf.getvalue()
    except Exception as e:
        try:
            print(f"[feedback] 讀取圖片失敗: {e}")
        except Exception:
            pass
        return None


def _get_lan_ip():
    """取本機區網IP(如 192.168.x.x)；連外用UDP socket探出對外介面IP，不會真的送資料。"""
    import socket as _s
    ip = ''
    try:
        _sk = _s.socket(_s.AF_INET, _s.SOCK_DGRAM)
        _sk.connect(('8.8.8.8', 80))
        ip = _sk.getsockname()[0]
        _sk.close()
    except Exception:
        try:
            ip = _s.gethostbyname(_s.gethostname())
        except Exception:
            ip = ''
    return ip


def _send_feedback_request(name, category, message, png_bytes):
    """把回饋 POST 到 bot（JSON + base64 截圖）。回傳 (ok, info)。"""
    import urllib.request
    import json as _json
    import base64 as _b64
    import socket as _sock  # noqa
    try:
        import getpass as _gp
        _user = _gp.getuser()
    except Exception:
        _user = ''
    try:
        _host = _sock.gethostname()
    except Exception:
        _host = ''
    payload = {
        'token': FEEDBACK_TOKEN,
        'version': VERSION,
        'name': name or '匿名',
        'category': category or '',
        'message': message or '',
        'hostname': _host,
        'username': _user,
        'lan_ip': _get_lan_ip(),
        'screenshot_b64': _b64.b64encode(png_bytes).decode('ascii') if png_bytes else ''
    }
    data = _json.dumps(payload).encode('utf-8')
    req = urllib.request.Request(
        FEEDBACK_URL, data=data,
        headers={'Content-Type': 'application/json', 'X-Feedback-Token': FEEDBACK_TOKEN}
    )
    try:
        with urllib.request.urlopen(req, timeout=60) as resp:
            return (resp.getcode() == 200, f"HTTP {resp.getcode()}")
    except Exception as e:
        return (False, str(e))


def open_feedback_dialog():
    """意見回饋對話框：自動截圖 + 填寫 → 送到開發者 LINE。"""
    # 先截圖（趁對話框尚未蓋住畫面）
    png = _capture_screen_png_bytes()

    dlg = tk.Toplevel(root)
    dlg.title("意見回饋")
    dlg.transient(root)
    dlg.resizable(False, False)
    try:
        dlg.grab_set()
    except Exception:
        pass

    pad = {'padx': 12}
    tk.Label(dlg, text="💬 意見回饋", font=("Microsoft JhengHei", 13, "bold")).pack(anchor="w", pady=(12, 2), **pad)
    tk.Label(dlg, text="您的建議或問題會直接傳給開發者，方便快速改善 🙏",
             font=("Microsoft JhengHei", 10), fg="#555").pack(anchor="w", **pad)

    # 稱呼
    row1 = tk.Frame(dlg)
    row1.pack(fill="x", pady=(10, 2), **pad)
    tk.Label(row1, text="稱呼：", font=("Microsoft JhengHei", 11), width=6, anchor="w").pack(side="left")
    name_var = tk.StringVar()
    tk.Entry(row1, textvariable=name_var, font=("Microsoft JhengHei", 11), width=24).pack(side="left", fill="x", expand=True)

    # 類型
    row2 = tk.Frame(dlg)
    row2.pack(fill="x", pady=2, **pad)
    tk.Label(row2, text="類型：", font=("Microsoft JhengHei", 11), width=6, anchor="w").pack(side="left")
    cat_var = tk.StringVar(value="錯誤回報")
    for _t in ("錯誤回報", "功能建議", "其他"):
        tk.Radiobutton(row2, text=_t, variable=cat_var, value=_t, font=("Microsoft JhengHei", 10)).pack(side="left")

    # 內容
    tk.Label(dlg, text="內容：", font=("Microsoft JhengHei", 11)).pack(anchor="w", pady=(8, 2), **pad)
    content_text = tk.Text(dlg, font=("Microsoft JhengHei", 11), width=40, height=5, wrap="char")
    content_text.pack(fill="both", **pad)

    # ===== 圖片：預設自動截取目前畫面，也可改用自己的圖片 =====
    chosen = {'bytes': None, 'name': ''}  # 使用者自選的圖片（優先於自動截圖）

    img_frame = tk.LabelFrame(dlg, text="📷 圖片（幫助開發者了解問題）",
                              font=("Microsoft JhengHei", 10), padx=8, pady=4)
    img_frame.pack(fill="x", pady=(10, 0), **pad)

    tk.Label(img_frame, text="可以附上本程式視窗的畫面（不含其他視窗）；也可改用自己的截圖或圖片。",
             font=("Microsoft JhengHei", 9), fg="#555", justify="left").pack(anchor="w")

    shot_var = tk.BooleanVar(value=False)          # 🔒 預設不附，要附自己勾(畫面上可能有客戶資料)
    auto_chk = tk.Checkbutton(
        img_frame,
        text=("附上『本程式視窗』畫面" if png else "自動截圖這次失敗，請改用下方自選圖片"),
        variable=shot_var, font=("Microsoft JhengHei", 10),
        state=("normal" if png else "disabled"))
    auto_chk.pack(anchor="w", pady=(2, 0))

    pick_row = tk.Frame(img_frame)
    pick_row.pack(fill="x", pady=(2, 0))
    img_status = tk.Label(pick_row, text="（未選，將用螢幕截圖）",
                          font=("Microsoft JhengHei", 9), fg="#999")

    def pick_image():
        from tkinter import filedialog
        path = filedialog.askopenfilename(
            parent=dlg, title="選擇要附上的圖片",
            filetypes=[("圖片檔", "*.png *.jpg *.jpeg *.bmp *.gif"), ("所有檔案", "*.*")])
        if not path:
            return
        data = _load_image_as_png_bytes(path)
        if not data:
            img_status.config(text="⚠ 無法讀取這張圖片，請換一張", fg="#D32F2F")
            return
        chosen['bytes'] = data
        chosen['name'] = os.path.basename(path)
        shot_var.set(False)  # 改用自選圖，就不重複附自動截圖
        img_status.config(text=f"已選擇：{chosen['name']}（將改用此圖）", fg="#2E7D32")

    tk.Button(pick_row, text="改用自己的圖片…", font=("Microsoft JhengHei", 9),
              cursor="hand2", command=pick_image).pack(side="left")
    img_status.pack(side="left", padx=(8, 0))

    status_lbl = tk.Label(dlg, text="", font=("Microsoft JhengHei", 10), fg="#1976D2", justify="left")
    status_lbl.pack(anchor="w", pady=(6, 0), **pad)

    btn_row = tk.Frame(dlg)
    btn_row.pack(fill="x", pady=12, **pad)

    def do_send():
        message = content_text.get("1.0", "end").strip()
        if not message:
            status_lbl.config(text="請先填寫內容再送出", fg="#D32F2F")
            return
        send_btn.config(state="disabled")
        cancel_btn.config(state="disabled")
        status_lbl.config(text="傳送中…（伺服器若休眠中，第一次可能稍久，請稍候）", fg="#1976D2")
        name = name_var.get().strip()
        category = cat_var.get()
        # 圖片：使用者自選優先，否則用自動截圖（若有勾選），都沒有就不附圖
        if chosen['bytes']:
            png_to_send = chosen['bytes']
        elif shot_var.get():
            png_to_send = png
        else:
            png_to_send = None

        import threading

        def worker():
            ok, info = _send_feedback_request(name, category, message, png_to_send)

            def done():
                if ok:
                    status_lbl.config(text="✅ 已送出，感謝您的回饋！", fg="#2E7D32")
                    dlg.after(1200, dlg.destroy)
                    try:
                        update_message("✅ 意見回饋已送出，感謝您！")
                    except Exception:
                        pass
                else:
                    status_lbl.config(text=f"❌ 送出失敗：{info}\n請確認網路後再試一次", fg="#D32F2F")
                    send_btn.config(state="normal")
                    cancel_btn.config(state="normal")
            try:
                root.after(0, done)
            except Exception:
                done()
        threading.Thread(target=worker, daemon=True).start()

    send_btn = tk.Button(btn_row, text="送出", font=("Microsoft JhengHei", 11, "bold"),
                         bg="#FF9800", fg="white", relief=tk.FLAT, padx=20, cursor="hand2", command=do_send)
    send_btn.pack(side="right", padx=(8, 0))
    cancel_btn = tk.Button(btn_row, text="取消", font=("Microsoft JhengHei", 11),
                           relief=tk.FLAT, padx=16, cursor="hand2", command=dlg.destroy)
    cancel_btn.pack(side="right")

    # 置中於主視窗
    dlg.update_idletasks()
    try:
        x = root.winfo_rootx() + (root.winfo_width() - dlg.winfo_width()) // 2
        y = root.winfo_rooty() + (root.winfo_height() - dlg.winfo_height()) // 3
        dlg.geometry(f"+{max(x, 0)}+{max(y, 0)}")
    except Exception:
        pass
    content_text.focus_set()


def _prompt_updates(updates):
    """顯示『有新版本』對話框；按確認即執行更新。必須在主執行緒呼叫。
    啟動時的背景檢查與手動點 🔄 都走這裡，行為一致。"""
    if not updates:
        return
    lines = []
    for u in updates:
        name = u['source']['name']
        local = u['local_version'] or '(未安裝)'
        remote = u['remote_version']
        lines.append(f"▸ {name}：v{local} → v{remote}")
        notes_short = u['release_notes'].strip()
        if notes_short:
            first_line = notes_short.split('\n')[0].strip()[:60]
            if first_line:
                lines.append(f"   {first_line}")

    msg = (
        f"偵測到 {len(updates)} 個更新：\n\n"
        + '\n'.join(lines)
        + "\n\n是否立即更新？"
    )

    if not show_large_yesno("有新版本", msg):
        return

    # 一次處理全部 update（主程式 zip + 工具 exe）：
    # perform_multi_update 會下載所有 asset、產生單一 updater.bat、
    # 等主程式關閉後一次替換全部檔案、重啟。
    perform_multi_update(updates)


def check_for_update(silent=True):
    """檢查所有 UPDATE_SOURCES（主程式 + 兩個附屬工具）。

    silent=True：背景自動檢查，偵測到任何更新時把按鈕變紅
    silent=False：使用者主動點，永遠彈窗回報所有來源結果
    """
    results = [_check_one_source(s) for s in UPDATE_SOURCES]
    updates = [r for r in results if r['has_update']]

    # 更新按鈕顏色（任何 source 有更新就紅）
    try:
        update_button._has_new_version = bool(updates)
        # 記下「主程式」的遠端版本給 tooltip 顯示
        main_remote = next(
            (r['remote_version'] for r in results
             if r['source'].get('install_type') == 'zip_replace' and r['remote_version']),
            None
        )
        update_button._remote_version = main_remote
        if updates:
            update_button.config(bg='#F44336', fg='white')
        else:
            update_button.config(bg='#2196F3', fg='white')
    except Exception:
        pass

    # silent 模式（啟動時背景檢查）：偵測到更新時於訊息區提示，並主動彈出下載對話框
    if silent:
        if updates:
            names = '、'.join(u['source']['name'] for u in updates)
            update_message(f"💡 偵測到 {len(updates)} 個更新：{names}（點右上角 🔄 可再次查看）")
            # 🔥 啟動時就主動跳出下載對話框，明顯告知使用者；沒新版則不打擾
            #    對話框是 tkinter 元件，需排回主執行緒執行（本函式在背景執行緒）
            try:
                root.after(0, lambda u=updates: _after_start_card(lambda: _prompt_updates(u)))   # 開始面板開著就等它關
            except Exception:
                pass
        return

    # 主動點 🔄：彈出對話框
    if not updates:
        # 全都最新，顯示三個來源的狀態
        lines = []
        for r in results:
            name = r['source']['name']
            if r['error']:
                lines.append(f"  • {name}：{r['error']}")
            else:
                local = r['local_version'] or '(未安裝)'
                remote = r['remote_version'] or '(無 release)'
                if r['local_version'] and _ver_tuple(local) > _ver_tuple(remote):
                    lines.append(f"  • {name}：本機 v{local} ＞ GitHub v{remote}（開發中？）")
                else:
                    lines.append(f"  • {name}：v{local} ✓")
        # 🔥 已是最新版：提供「重新下載最新版」（同版本但內容有更新/修正時用）＋「復原上一版」（若有備份）
        _main_r = next((r for r in results
                        if r['source'].get('install_type') == 'zip_replace' and r.get('asset_url')), None)
        _status = "目前都是最新版本 ✓\n\n" + '\n'.join(lines)
        _note = ("\n\n💡 若版本相同但內容有更新（例如剛修了小問題、重新上傳了安裝包），\n"
                 "可按「重新下載最新版」強制重新下載並安裝最新的內容。")

        def _force_redownload():
            if _main_r:
                perform_multi_update([_main_r])
            else:
                show_large_message("提示", "找不到可下載的主程式安裝包（asset）。")

        _bk = _get_prev_backup_info()
        if _bk:
            _, _bk_ver = _bk
            # 三選一：重新下載 / 復原上一版 / 關閉
            _ans = show_large_yesnocancel(
                "檢查更新",
                _status + _note + f"\n（新版若用起來有問題，也可「復原上一版 v{_bk_ver}」）",
                yes_text="🔄 重新下載最新版",
                no_text=f"🔙 復原上一版 v{_bk_ver}",
                cancel_text="關閉"
            )
            if _ans is True:
                _force_redownload()
            elif _ans is False:
                restore_previous_version()
            return
        else:
            # 沒有備份：是／否（重新下載 / 關閉）
            if show_large_yesno("檢查更新", _status + _note + "\n\n要「重新下載最新版」嗎？"):
                _force_redownload()
            return

    # 有更新：彈出對話框（與啟動時自動彈出的是同一個）
    _prompt_updates(updates)


def _bg_check_update():
    """啟動後 2 秒在背景檢查（不擋主介面）"""
    import threading
    threading.Thread(target=lambda: check_for_update(silent=True), daemon=True).start()

# 🔥 新增：程式啟動時的提醒訊息
def show_startup_reminder():
    update_divider()
    update_message("\033[38;5;208m🔥 【重要提醒】地籍資料查詢系統\033[0m")
    update_divider()
    update_message("\033[97;41m 📍 新案件請先「建立案件」，兩種方式擇一 \033[0m")
    update_message("   ①【地籍便民系統】（橙色按鈕）：在地籍圖網頁上查地號")
    update_message("   ②【萬用查詢】：下方輸入欄打地址或地號按 Enter，或按輸入欄右邊「☰ 選單」用地籍／地址選單挑")
    update_message("   兩種都會建立【地區地段-地號】資料夾、存成同一份 data.json，可以混用")
    update_message("📋 建議執行順序：")
    update_message("   1️建立案件（地籍便民系統 或 萬用查詢）")
    update_message("   2️【謄本與土增稅】：")
    update_message("          全國地政電子謄本 → 電子謄本結構化")
    update_message("   3️土增稅查詢")
    update_message("   4️使用分區查詢")
    update_message("   5️其他查詢功能 → 依需求使用")
    update_message("   6️編輯物件資料【物件調查表】")
    update_divider()
    update_message("\033[97;41m 💡 橙色按鈕為優先執行功能，請注意！ \033[0m")
    update_message("\033[96m 🔎 萬用查詢：輸入欄打「地址」或「地號」按 Enter，自動查地號、建號、社區並建立案件\033[0m")
    update_message("\033[96m    例：前鎮區和平二路236之2號12樓　或　前鎮區竹北段一小段2096\033[0m")
    update_message("\033[96m    多筆用「、」或「,」分開，後面可只寫號碼：前鎮區竹北段一小段2096、2097、2100-1\033[0m")
    update_message("\033[96m    建立「新案件」後，原本的謄本結構化若是別的案件會自動解除，請重新做謄本結構化\033[0m")
    update_message("")

# === 資料一致性檢查（啟動時自動執行）===
def check_and_warn_data_consistency():
    """在啟動時檢查資料一致性，如有問題則顯示警告視窗"""
    # 🔥 先把診斷訊息收進 buffer，正常時靜默通過，有問題時才一次秀出來
    diag_lines = []
    try:
        diag_lines.append(f"[啟動] 檢查 data.json 一致性中...")
        diag_lines.append(f"  PROGRAM_DIR = {PROGRAM_DIR}")
        _data_path = get_data_json_path()
        diag_lines.append(f"  data.json 路徑 = {_data_path}")
        diag_lines.append(f"  data.json 存在 = {os.path.exists(_data_path)}")
        diag_lines.append(f"  selected_json_path = {selected_json_path}")
    except Exception as _diag_e:
        print(f"[診斷訊息收集失敗] {_diag_e}")

    try:
        # 🔥 使用已儲存的 selected_json_path（如果有的話）
        is_consistent, warning_msg, data_info, transcript_info, is_order_issue = check_data_consistency(selected_json_path)
        if is_consistent and selected_json_path and data_info and transcript_info:
            try:
                _adopt_files_from_wrong_case()      # 謄本還放在查錯地號的舊案件資料夾 → 搬到目前案件
            except Exception as _e:
                print(f"[啟動] 搬舊案件檔案失敗：{_e}", flush=True)
        try:
            diag_lines.append(f"  data_info = {data_info}")
            diag_lines.append(f"  transcript_info = {bool(transcript_info)}（True=有解析到, False=無）")
            diag_lines.append(f"  is_consistent = {is_consistent}")
            diag_lines.append(f"  warning_msg = {warning_msg}")
        except Exception:
            pass

        # 🔥 如果 check_data_consistency 沒有找到 transcript_info，但 selected_json_path 存在
        # 嘗試手動解析 selected_json_path 來構建 transcript_info（用於警告對話框）
        if not transcript_info and selected_json_path and os.path.exists(selected_json_path):
            try:
                with open(selected_json_path, 'r', encoding='utf-8') as f:
                    transcript_data = json.load(f)

                if transcript_data and len(transcript_data) > 0:
                    # 找第一筆土地謄本
                    first_land = None
                    for item in transcript_data:
                        if "土地謄本" in item.get("謄本類型", ""):
                            first_land = item
                            break

                    if first_land:
                        basic_info = first_land.get("基本資訊", {})
                        land_number = basic_info.get("地號建號", "")

                        # 解析地號（例如：湖內區大湖段 2589-0008地號）
                        import re
                        match = re.search(r'([^\s]+區|[^\s]+鄉|[^\s]+鎮|[^\s]+市)([^\s]+段)\s*(\d+-\d+)', land_number)
                        if match:
                            transcript_info = {
                                'area': match.group(1),
                                'section': match.group(2),
                                'lot_number': match.group(3),
                                'count': len([t for t in transcript_data if "土地謄本" in t.get("謄本類型", "")]),
                                'file': os.path.basename(selected_json_path),
                                'file_path': selected_json_path
                            }

                            # 🔥 重新檢查一致性
                            if data_info:
                                def normalize_lot(lot):
                                    if '-' in lot:
                                        parts = lot.split('-')
                                        return f"{int(parts[0])}-{int(parts[1])}"
                                    else:
                                        return f"{int(lot)}-0"

                                data_lot = normalize_lot(data_info['lot_number'])
                                transcript_lot = normalize_lot(transcript_info['lot_number'])

                                if not (_area_match(data_info['area'], transcript_info['area']) and
                                        data_info['section'] == transcript_info['section'] and
                                        data_lot == transcript_lot):
                                    # 不一致！判斷是順序問題還是完全不同地段
                                    is_order_issue_new = False
                                    if os.path.exists('data.json'):
                                        with open('data.json', 'r', encoding='utf-8') as f:
                                            data_list = json.load(f)
                                        for item in data_list:
                                            item_lot = normalize_lot(item.get('lot_number', ''))
                                            if (_area_match(item.get('area'), transcript_info['area']) and
                                                item.get('section') == transcript_info['section'] and
                                                item_lot == transcript_lot):
                                                is_order_issue_new = True
                                                break

                                    is_consistent = False
                                    is_order_issue = is_order_issue_new
                                    if is_order_issue:
                                        warning_msg = f"""
【資料不一致警告】

發現 data.json 和謄本結構化資料的第一筆地號不同：

📄 data.json（第一筆）：
   {data_info['area']}{data_info['section']} {data_info['lot_number']}
   （共 {data_info['count']} 筆）

📄 {transcript_info['file']}（第一筆土地謄本）：
   {transcript_info['area']}{transcript_info['section']} {transcript_info['lot_number']}
   （共 {transcript_info['count']} 筆土地謄本）

⚠️ 可能的影響：
   • 土地增值稅程式會根據第一筆建立資料夾
   • 物件編輯器會根據 data.json 第一筆尋找稅額檔案
   • 這可能導致找不到正確的 tax_result.json

💡 建議：調整 data.json 的順序，使第一筆與謄本資料一致
"""
                                    else:
                                        warning_msg = f"""
【資料不一致警告】

發現 data.json 和謄本結構化資料完全不同地段：

📄 data.json（第一筆）：
   {data_info['area']}{data_info['section']} {data_info['lot_number']}
   （共 {data_info['count']} 筆）

📄 {transcript_info['file']}（第一筆土地謄本）：
   {transcript_info['area']}{transcript_info['section']} {transcript_info['lot_number']}
   （共 {transcript_info['count']} 筆土地謄本）

⚠️ 這不是順序問題！兩者毫無關聯！

💡 建議：取消修改，重新使用【地籍便民系統】建立 data.json
   這樣才能為新地段建立正確的基礎資料結構
"""
            except Exception as e:
                print(f"[警告] 解析 selected_json_path 失敗：{e}")

        # 🔥 全部檢查跑完後再決定要不要秀診斷訊息：正常時靜默通過，「真的資料對不上」時才一次秀出。
        #    「找不到謄本結構化資料」(is_consistent=True，只是謄本沒結構化或段名造字抽不到) 不算問題→靜默，
        #    以免一堆技術訊息(PROGRAM_DIR/路徑…)每次啟動嚇到使用者。
        #    「data.json 不存在或為空」＝新電腦/還沒建立案件，是正常的第一次狀態，也靜默。
        if (not is_consistent) or (warning_msg and "找不到謄本結構化資料" not in warning_msg
                                   and "不存在或為空" not in warning_msg):
            for _ln in diag_lines:
                update_message(_ln)

        # 更新視窗標題以顯示 data.json 的資訊
        if data_info:
            location = f"{data_info['area']}{data_info['section']}-{data_info['lot_number']}(資料夾)"
            root.title(TITLE_WITH_LOCATION.format(version=VERSION, location=location))
        else:
            root.title(TITLE_WITH_LOCATION.format(version=VERSION, location="尚未查詢建立資料夾"))

        # 🔥 更新綠色 JSON 標籤以顯示結構化 JSON 的資訊（用於與標題比對）
        # 優先順序：1. 本地謄本資料 2. selected_json_path 3. 提示訊息
        if transcript_info and data_info and not is_consistent and not is_order_issue:
            # 選用的結構化資料是別的案件的 → 不能標綠色「已做」
            json_status_label.config(text=f"謄本是「{transcript_info.get('area', '')}{transcript_info.get('section', '')}"
                                          f"{_short_lot(transcript_info.get('lot_number', ''))}」的，與目前案件不符", fg='#FF8C00')
        elif transcript_info:
            filename = transcript_info.get('file', 'transcript_data.json')
            # 🔥 從檔名提取日期時間（格式：YYYYMMDD_HHMM）
            import re
            datetime_match = re.search(r'(\d{8}_\d{4})', filename)
            datetime_str = _short_dt(datetime_match.group(1)) if datetime_match else filename

            lot_display = simplify_lot_number(f"{transcript_info['area']}{transcript_info['section']}-{transcript_info['lot_number']}")
            json_status_label.config(text=f"{lot_display}←已做謄本結構化", fg='#006400')
        elif selected_json_path and os.path.exists(selected_json_path):
            # 如果本地沒有謄本資料，但有已載入的 JSON，嘗試顯示它的資訊
            try:
                with open(selected_json_path, 'r', encoding='utf-8') as f:
                    data = json.load(f)
                if isinstance(data, list) and len(data) > 0 and "基本資訊" in data[0]:
                    lot_info = data[0]["基本資訊"].get("地號建號", "")
                    lot_display = simplify_lot_number(lot_info)

                    import re
                    filename = os.path.basename(selected_json_path)
                    datetime_match = re.search(r'(\d{8}_\d{4})', filename)
                    datetime_str = _short_dt(datetime_match.group(1)) if datetime_match else filename

                    json_status_label.config(text=f"{lot_display}←已做謄本結構化", fg='#006400')
                else:
                    json_status_label.config(text=f"{os.path.basename(selected_json_path)}←已做謄本結構化", fg='#006400')
            except:
                json_status_label.config(text=f"{os.path.basename(selected_json_path)}←已做謄本結構化", fg='#006400')
        elif data_info:
            # 如果沒有謄本資料，但有 data.json，顯示提示
            json_status_label.config(text="尚未謄本結構化", fg='#FF8C00')
        else:
            # 完全沒有資料
            json_status_label.config(text="尚未謄本結構化", fg='#FF8C00')

        # 🔥 自動依 data.json 順序重排謄本（不彈窗）
        # 即使一致性檢查 OK 也要 call fix，才能處理「建物排在土地前」這類 layout 問題
        if data_info and transcript_info and (is_consistent or is_order_issue):
            success, message = fix_transcript_json_order(data_info, transcript_info)
            if success and "無需調整" not in message:
                update_divider()
                update_message(f"[OK] {message}")
                update_divider()
                # 🔥 重排後 trans 第一筆變了，必須刷新狀態列
                try:
                    update_json_status_display()
                except Exception:
                    pass
            elif not success:
                update_divider()
                update_message(f"[警告] 自動重排失敗：{message}")
                update_divider()
            # 「無需調整」→ 靜默，不顯示
        elif data_info and transcript_info and not is_consistent and not is_order_issue:
            # 完全不同地段，僅警告不自動處理；狀態標籤標成「不符」，免得看到綠色「已做」誤以為可直接用
            update_divider()
            update_message("[警告] data.json 與謄本完全不同地段（可能是不同案件）")
            update_message(f"  data.json[0]: {data_info['area']}{data_info['section']} {data_info['lot_number']}")
            update_message(f"  謄本[0]: {transcript_info['area']}{transcript_info['section']} {transcript_info['lot_number']}")
            update_message("  → 不會自動重排；如需切換案件請手動載入正確的 data.json，或重新做謄本結構化")
            update_divider()
            try:
                json_status_label.config(
                    text=f"謄本是「{transcript_info['area']}{transcript_info['section']}{_short_lot(transcript_info['lot_number'])}」的，與目前案件不符",
                    fg='#FF8C00')
            except Exception:
                pass

    except Exception as e:
        # 檢查失敗不影響程式啟動，但把錯誤秀到訊息區方便除錯
        import traceback as _tb
        _detail = _tb.format_exc()
        print(f"資料一致性檢查失敗：{e}\n{_detail}")
        try:
            update_message(f"[警告] 啟動時讀取 data.json 失敗：{e}")
            update_message("（視窗標題不會顯示地號，但其他功能不受影響）")
        except Exception:
            pass

def update_title_from_data_json():
    """
    從 data.json 讀取資料並更新視窗標題
    當 land.py 執行完成後，即時更新標題而不需重啟程式
    """
    if _cf_blank_active():
        return
    try:
        # 讀取 data.json
        data_json_path = get_data_json_path()
        if os.path.exists(data_json_path):
            with open(data_json_path, 'r', encoding='utf-8') as f:
                data_list = json.load(f)

            if data_list and len(data_list) > 0:
                first_data = data_list[0]
                area = first_data.get('area', '')
                section = first_data.get('section', '')
                lot_number = first_data.get('lot_number', '')

                # 更新視窗標題
                location = f"{area}{section}-{lot_number}(資料夾)"
                root.title(TITLE_WITH_LOCATION.format(version=VERSION, location=location))
                print(f"[標題更新] {location}")
            else:
                # data.json 存在但沒有資料
                root.title(TITLE_WITH_LOCATION.format(version=VERSION, location="尚未查詢建立資料夾"))
        else:
            # data.json 不存在
            root.title(TITLE_WITH_LOCATION.format(version=VERSION, location="尚未查詢建立資料夾"))

    except Exception as e:
        print(f"[警告] 更新視窗標題失敗：{e}")

# 延遲顯示提醒訊息和資料一致性檢查
# 🔥 主介面組裝完成：先把排版算好，再一次顯示主視窗、關掉「載入中」小窗
try:
    root.update_idletasks()
    try:
        root.attributes("-alpha", 0.0)       # 先透明顯示、畫完再現身(避免先閃一下白畫面)
    except Exception:
        pass
    root.deiconify()
    root.update()
except Exception:
    pass


def _reveal_main():
    """真正現身＋關「載入中」小窗；放到檔尾(新版介面換好之後)才叫，免得先看到舊版再閃成新版"""
    try:
        root.update_idletasks()
        root.attributes("-alpha", 1.0)
    except Exception:
        pass
    try:
        if _splash_win is not None:
            _splash_win.destroy()
    except Exception:
        pass
    # 先把主畫面真的畫出來，再排提醒/萬用查詢面板(面板要 2~3 秒才建好；
    # 以前排在現身前就到期，主畫面還沒畫就被它卡住，整片灰色好幾秒)
    try:
        root.update()
    except Exception:
        pass
    if _cfw["on"]:
        # 新版：開始面板取代「重要提醒」長串說明＋萬用查詢面板自動跳出(建立新案件會打開面板)
        root.after(300, _startup_guide)
    elif not _ui_pref().get("new_ui_told"):
        root.after(300, _announce_new_ui)   # 更新後第一次開：告訴大家有新版介面可以試
    else:
        _classic_startup()

root.after(400, lambda: _sync_data_json_ui() and update_title_from_data_json())   # 兩份 data.json 不一致 → 用較新的同步
root.after(500, check_and_warn_data_consistency)  # 在提醒訊息之後執行
root.after(2000, _bg_check_update)  # 🔥 啟動 2 秒後背景檢查 GitHub 是否有新版（不擋主介面）


def _harden_install_dir():
    """🔒 安裝在 D:\\ 或 C:\\ 根目錄下時，Windows 預設讓同一台電腦「所有登入的帳號」都能修改這個資料夾
    (別的帳號可以換掉程式、偷看案件)。第一次執行就把資料夾權限收成：只有自己＋系統管理員＋SYSTEM。
    只改最上層、不加 /T：子資料夾/檔案會自動繼承新權限(加 /T 會讓檔案變成沒有任何權限)。
    12-30 Dot 複驗後改得更保守：
      ‧ 拿不到自己帳號的 SID 就完全不動(不退回用帳號名稱：名稱可能對應到別人，自己反而被鎖在外面)
      ‧ 動之前先 icacls /save 備份原本權限；icacls 回傳 0 而且自己還寫得進去，才記成「做好了」
      ‧ 任何一步失敗 → 照備份還原(還原不了才 /reset)，記失敗次數、最多試 3 次；還原後自己還是寫不進去就跳提醒"""
    if not getattr(sys, 'frozen', False):
        return
    try:
        import hashlib
        exe_dir = os.path.dirname(os.path.abspath(sys.executable))
        prof = os.path.normcase(os.path.abspath(os.path.expanduser("~")))
        if os.path.normcase(exe_dir).startswith(prof + os.sep):
            return                                   # 放在自己的使用者資料夾裡：本來就只有自己能改
        low = exe_dir.lower()
        if any(k in low for k in ("dropbox", "onedrive", "google drive", "googledrive", "我的雲端硬碟")):
            return                                   # 雲端同步資料夾：權限由同步程式管，動了反而更新失敗
        flag_dir = os.path.join(os.environ.get("APPDATA") or prof, "地籍資料查詢系統")
        key = hashlib.md5(os.path.normcase(exe_dir).encode("utf-8")).hexdigest()[:12]
        flag = os.path.join(flag_dir, "acl_" + key)              # 只有「確定做好」才有這個檔
        fail = os.path.join(flag_dir, "aclfail_" + key)          # 失敗次數
        backup = os.path.join(flag_dir, "aclbak_" + key + ".txt")
        if os.path.exists(flag):
            try:
                with open(flag, encoding="utf-8") as f:
                    old = f.read()
            except OSError:
                old = ""
            if "rc=0" in old and "writable=True" in old:
                return
            try:                                     # 舊版連失敗也寫這個檔 → 刪掉重新判斷
                os.remove(flag)
            except OSError:
                return
        tries = 0
        try:
            with open(fail, encoding="utf-8") as f:
                tries = int((f.read().strip() or "0").split()[0])
        except (OSError, ValueError):
            pass
        if tries >= 3:
            return
        sysdir = os.path.join(os.environ.get("SystemRoot", r"C:\Windows"), "System32")
        icacls = os.path.join(sysdir, "icacls.exe")

        def run(args, timeout=120):
            try:
                return subprocess.run(args, capture_output=True, timeout=timeout, creationflags=0x08000000)
            except Exception:
                return None

        def ok_rc(r):
            return r is not None and r.returncode == 0

        def writable():                              # 自己還寫得進去嗎？(之後更新、存案件都要寫)
            test = os.path.join(exe_dir, "_internal", "_acl_test.tmp")
            try:
                with open(test, "w") as f:
                    f.write("ok")
                os.remove(test)
                return True
            except OSError:
                return False

        def note_fail(why):
            try:
                os.makedirs(flag_dir, exist_ok=True)
                with open(fail, "w", encoding="utf-8") as f:
                    f.write(f"{tries + 1} {why}\n")
            except OSError:
                pass

        out = run([os.path.join(sysdir, "whoami.exe"), "/user", "/fo", "csv", "/nh"], timeout=20)
        sid = ""
        if ok_rc(out):
            sid = out.stdout.decode("mbcs", "replace").strip().split(",")[-1].strip().strip('"')
        if not sid.startswith("S-1-"):
            return note_fail("no-sid")               # 拿不到 SID：不動權限，下次開再試
        os.makedirs(flag_dir, exist_ok=True)
        if not ok_rc(run([icacls, exe_dir, "/save", backup, "/Q"])) or not os.path.exists(backup):
            return note_fail("save")                 # 備份不了原本權限：不動
        r = run([icacls, exe_dir, "/inheritance:r", "/grant:r", "*S-1-5-32-544:(OI)(CI)F",
                 "*S-1-5-18:(OI)(CI)F", f"*{sid}:(OI)(CI)F", "/Q"])
        if ok_rc(r) and writable():
            with open(flag, "w", encoding="utf-8") as f:
                f.write(f"{exe_dir}\nrc=0\nwritable=True\nsid={sid}\n")
            try:
                os.remove(fail)
            except OSError:
                pass
            root.after(0, lambda: update_message("🔒 已把程式資料夾設成只有你自己（和系統管理員）能修改"))
            return
        # 失敗：照備份還原(/restore 要給上一層資料夾)，還原不了才回到預設繼承
        if not ok_rc(run([icacls, os.path.dirname(exe_dir), "/restore", backup, "/Q"])):
            run([icacls, exe_dir, "/reset", "/Q"])
        note_fail(f"grant-rc={getattr(r, 'returncode', None)}")
        if not writable():
            msg = ("⚠️ 程式資料夾權限設定沒成功，你的帳號可能寫不進去(之後更新、存檔會失敗)。\n"
                   "請用「系統管理員身分」開命令提示字元，執行：\n"
                   f'icacls "{exe_dir}" /reset /T /C /Q')
            root.after(0, lambda: update_message(msg))
    except Exception:
        pass


threading.Thread(target=_harden_install_dir, daemon=True).start()

# 🔥 如果啟動時已載入 JSON，更新狀態列顯示
if selected_json_path:
    root.after(200, update_json_status_display)

setup_data_editor_module()


# ===================== 檔案拖曳：從檔案總管把檔案拖到主視窗 → 放進目前案件的資料夾 =====================
_CASE_SUBS = ["0.謄本", "1.基本資料", "2.照片", "3.行情", "4.其他相關"]


def _current_case_folder():
    try:
        with open(get_data_json_path(), 'r', encoding='utf-8') as f:
            d0 = json.load(f)[0]
        name = f"{d0.get('area', '')}{d0.get('section', '')}-{d0.get('lot_number', '')}"
        return get_work_folder(name), name
    except Exception:
        return None, ""


def _suggest_sub(paths):
    """依檔案類型建議放哪一類：照片→2.照片；謄本/地籍圖/成果圖 PDF→0.謄本；實價/行情→3.行情"""
    names = [os.path.basename(p).lower() for p in paths]
    if names and all(n.endswith(('.jpg', '.jpeg', '.png', '.heic', '.webp', '.bmp', '.gif')) for n in names):
        return 2
    if any(k in n for n in names for k in ('謄本', '地籍圖', '成果圖', '平面圖', '格局')):
        return 0
    if any(k in n for n in names for k in ('實價', '行情', '104', '成交')):
        return 3
    return 4


def _split_inside_case(paths, case_dir):
    """(已經在案件資料夾裡的, 不在裡面的)"""
    base = os.path.normcase(os.path.abspath(case_dir))
    inside, outside = [], []
    for p in paths:
        try:
            ok = os.path.commonpath([base, os.path.normcase(os.path.abspath(p))]) == base
        except ValueError:                  # 不同磁碟
            ok = False
        (inside if ok else outside).append(p)
    return inside, outside


def _on_main_drop(paths, event=None):
    import shutil
    paths = [p for p in paths if os.path.exists(p)]
    if not paths:
        return None
    case_dir, case_name = _current_case_folder()
    if not case_dir:
        show_large_message("拖曳檔案", "請先建立或選擇案件，再把檔案拖進來。\n（檔案會放進目前案件的資料夾）")
        return None
    # 12-24 使用者：在檔案總管看案件的 0.謄本，點檔案時不小心拖到程式上 → 跳「放到哪個資料夾」。
    #   本來就在這個案件資料夾裡的檔案不用再放 → 不問，訊息欄說一聲就好(混著外面的檔案只問外面的)
    inside, paths = _split_inside_case(paths, case_dir)
    if inside:
        update_message("📂 " + "、".join(os.path.basename(p) for p in inside[:3])
                       + (f" 等 {len(inside)} 個" if len(inside) > 3 else "")
                       + f" 本來就在案件「{case_name}」的資料夾裡，不用再放（可能是不小心拖到程式上了）")
    if not paths:
        return None
    sug = _suggest_sub(paths)
    names = "、".join(os.path.basename(p) for p in paths[:3]) + (f" 等 {len(paths)} 個" if len(paths) > 3 else "")
    opts = [(sub + ("（建議）" if i == sug else ""), "#2F7D63" if i == sug else "#3D72C9") for i, sub in enumerate(_CASE_SUBS)]
    idx = show_large_choice("放到哪個資料夾",
                            f"要把「{names}」複製到目前案件「{case_name}」的哪個資料夾？\n（原檔不會被移動或刪除）",
                            opts + [("取消", "#6B7280")])
    if idx is None:
        return None
    target = os.path.join(case_dir, _CASE_SUBS[idx])
    os.makedirs(target, exist_ok=True)
    done, errs = 0, []
    for src in paths:
        try:
            base, ext = os.path.splitext(os.path.basename(src.rstrip('\\/')))
            dest = os.path.join(target, base + ext)
            n = 1
            while os.path.exists(dest):
                dest = os.path.join(target, f"{base} ({n}){ext}")
                n += 1
            if os.path.isdir(src):
                shutil.copytree(src, dest)
            else:
                shutil.copy2(src, dest)
            done += 1
        except Exception as e:
            errs.append(f"{os.path.basename(src)}：{e}")
    update_message(f"📥 已把 {done} 個檔案複製到「{case_name}\\{_CASE_SUBS[idx]}」" + (f"（{len(errs)} 個失敗）" if errs else ""))
    if errs:
        show_large_message("拖曳檔案", "有些檔案沒有複製成功：\n" + "\n".join(errs[:8]))
    if done:
        root.after(200, lambda: _after_drop_followup(_CASE_SUBS[idx], [os.path.basename(p) for p in paths]))
    return 'copy'


def _after_drop_followup(sub, names):
    """拖進來之後順便問下一步：地籍圖→開地籍圖處理工具；謄本→謄本結構化；照片→行銷簡報"""
    low = [n.lower() for n in names]
    if sub == "0.謄本":
        if any(n.endswith(".pdf") and "地籍圖" in n for n in low):
            ans = show_large_choice("要開地籍圖處理工具嗎？",
                                    "剛放進地籍圖。要開啟「地籍圖處理工具」來標註邊長、路名路寬嗎？\n（會直接打開這個案件的 0.謄本）",
                                    [("開啟地籍圖處理工具", "#2F7D63"), ("先不要", "#9E9E9E")])
            if ans == 0:
                launch_cadastral_map_tool()
                return
        if any(n.endswith(".pdf") and "謄本" in n and not any(k in n for k in ("地籍圖", "成果圖")) for n in low):
            _offer_structuring("剛放進新的謄本，還沒做謄本結構化")
    elif sub == "2.照片":
        if any(n.endswith((".jpg", ".jpeg", ".png", ".heic", ".webp")) for n in low):
            # 12-10 使用者：要先做物調表(物件資料)，簡報才有資料可以做 → 物調表還沒做就先帶去物件編輯器
            nxt = _cf_doc_next()
            if nxt == "survey":
                ans = show_large_choice("下一步：物件資料、物調表",
                                        "剛放進照片。\n下一步先打開物件編輯器，補上售價（租件是租金）、格局、車位，"
                                        "做好物調表；簡報會用這些資料，所以物調表做好再做簡報。",
                                        [("打開物件編輯器", "#E58135"), ("先不要", "#9E9E9E")])
                if ans == 0:
                    _cf_open_editor()
                return
            if nxt != "deck":
                return
            ans = show_large_choice("要做行銷簡報嗎？", "剛放進照片。物調表已經做好了，要開「行銷簡報」挑照片做簡報嗎？",
                                    [("開啟行銷簡報", "#E58135"), ("先不要", "#9E9E9E")])
            if ans == 0:
                try:
                    data_editor.open_marketing_deck()
                except Exception as e:
                    show_large_message("行銷簡報", f"無法開啟行銷簡報：{e}")


try:
    import dnd_helper
    if dnd_helper.enable(root):
        dnd_helper.drop_files(root, _on_main_drop)

        # 物件編輯器、萬用查詢…所有子視窗也能拖檔案進來(一樣放進目前案件的資料夾)
        def _reg_toplevel(e):
            w = e.widget
            if isinstance(w, tk.Toplevel) and not getattr(w, "_drop_ok", False):
                w._drop_ok = True
                dnd_helper.drop_files(w, _on_main_drop)
        root.bind_class("Toplevel", "<Map>", _reg_toplevel, add="+")
except Exception as _e:
    print(f"[拖曳] 未啟用：{_e}")


# ===================== 單項工具：不用先建案件也能用(地籍圖處理工具、謄本結構化、土增稅) =====================
# 2026-11-17 同事只想用地籍圖處理工具卻找不到；謄本本身就有地段地號 → 結構化做完照它建案件資料夾，不問委託／開發
_solo_struct = None     # 單項結構化進行中：{t0, staging, files, then_tax, kind}
_struct_auto = False  # 這次結構化是程式自己接的(剛調完謄本/補調土地)：不問批次、不問匯入既有謄本
_struct_with_tax = False  # 下次開結構化程式帶 --with-tax(「💰 轉好後順便算土增稅」預設打勾，稅在結構化程式裡算)
_STRUCT_TOOLS = {"電子": ("電子謄本結構化", "GUI_transcript_pdf 1141021-01.py"),
                 "電傳": ("電傳謄本結構化", "GUI_telereport.py")}


def _lots_sorted(entries):
    """data.json 用的地號清單照地號由小到大排(12-16 使用者：資料夾要用最小的地號，data.json 也照順序)。
    同一段：101 < 101-1 < 101-3 < 105 < 110 < 110-1；不同段照段第一次出現的先後，不打散。重複的只留第一筆"""
    _num = _lot_no_key
    sec_order, seen, out = {}, set(), []
    for e in entries:
        k = (e.get("area", ""), e.get("section", ""), _num(e.get("lot_number")))
        if k in seen:
            continue
        seen.add(k)
        sec_order.setdefault(k[:2], len(sec_order))
        out.append(e)
    return sorted(out, key=lambda e: (sec_order[(e.get("area", ""), e.get("section", ""))], _num(e.get("lot_number"))))


def _lot_no_key(lot):
    """地號 → (母號, 子號)：101-1、0101-0001、01010001 都是 (101, 1)；看不懂 → (10**9, 0)"""
    s = str(lot or "").strip().replace("地號", "")
    m = re.match(r"^(\d+)-(\d+)$", s)
    if m:
        return int(m.group(1)), int(m.group(2))
    if re.fullmatch(r"\d{8}", s):
        return int(s[:4]), int(s[4:])
    m = re.match(r"^(\d+)", s)
    return (int(m.group(1)), 0) if m else (10 ** 9, 0)


def _lots_summary(dl, limit=12):
    """data.json 的地號清單 → 給人看的文字(12-16 使用者：建好 data.json 要秀出建了哪幾筆，比較明瞭)
    「共 3 筆：\\n　1. OO區XX段 101-1 地號（建號 123、OO路100號）…」"""
    rows = [e for e in (dl or []) if isinstance(e, dict)]
    out = [f"共 {len(rows)} 筆："]
    for i, e in enumerate(rows[:limit], 1):
        t = f"　{i}. {e.get('area', '')}{e.get('section', '')} {e.get('lot_number', '')} 地號"
        extra = "、".join(x for x in ((f"建號 {e['build_no']}" if e.get("build_no") else ""), e.get("door") or "") if x)
        out.append(t + (f"（{extra}）" if extra else ""))
    if len(rows) > limit:
        out.append(f"　…還有 {len(rows) - limit} 筆")
    return "\n".join(out)


def _merge_lots(existing, new_entries):
    """已經有的 data.json ＋ 謄本上的地號 → (合併後清單, 補上的那幾筆)。
    第一筆固定不動(案件資料夾名稱跟著它)，原本的資料(座標、建號、門牌…)都留著；
    補進來的跟原本第二筆以後的一起照地號由小到大排。沒有要補的 → 原清單原樣回傳、補上的是 []"""
    def key(e):
        return (str(e.get("section", "")).strip(), _lot_no_key(e.get("lot_number")))
    have = {key(e) for e in existing if isinstance(e, dict)}
    added = []
    for e in new_entries:
        k = key(e)
        if k not in have:
            have.add(k)
            added.append(dict(e))
    if not added or not existing:
        return list(existing), added
    return [existing[0]] + _lots_sorted(list(existing[1:]) + added), added


def _sync_lots_from_transcript(transcript_data):
    """重跑謄本結構化(已建好的案件)：謄本上有、data.json 沒有的地號自動補進 data.json(主檔＋案件資料夾兩份)。
    12-16 使用者：之前用謄本建的案件 data.json 只寫了第一筆，其他地號沒進去 → 都市計畫查詢等附件只查到那一筆。
    防呆：data.json 第一筆要在這份謄本裡(確定是同一件)才補。回傳補上的清單"""
    p = os.path.join(PROGRAM_DIR, "data.json")
    if not os.path.exists(p):
        return []
    with open(p, "r", encoding="utf-8") as f:
        dl = json.load(f)
    if not isinstance(dl, list) or not dl:
        return []
    new = _trans_lot_info(transcript_data, all_lots=True) or _building_case_entries(transcript_data)
    first = dl[0]
    fk = (str(first.get("section", "")).strip(), _lot_no_key(first.get("lot_number")))
    if fk not in {(str(e["section"]).strip(), _lot_no_key(e["lot_number"])) for e in new}:
        return []                                   # 不是這件的謄本 → 不動
    for e in new:                                   # 縣市跟原本第一筆一致
        if first.get("city") and not e.get("city"):
            e["city"] = first["city"]
    merged, added = _merge_lots(dl, new)
    if added:
        save_data_json(merged)
    return added


def _trans_lot_info(data, all_lots=False):
    """結構化資料 → 地號最小那筆土地謄本的 {city, area, section, lot_number}(lot_number 跟 data.json 一樣：2165、3645-31)；
    沒有土地謄本或看不懂回 None。all_lots=True → 回全部土地(照地號由小到大，給 data.json 用)，沒有回 []
    (12-16 前只取結構化資料的第一筆：轉出來的順序是處理檔案的順序，不一定最小，data.json 也只寫一筆)"""
    found = []
    for item in (data if isinstance(data, list) else [data]):
        if not isinstance(item, dict) or "土地" not in str(item.get("謄本類型", "")):
            continue
        s = str((item.get("基本資訊") or {}).get("地號建號", ""))
        m = re.search(r"(\d+)(?:-(\d+))?\s*地號", s)
        if not m:
            continue
        head = re.sub(r"\s+", "", s[:m.start()])
        city = ""
        for c in CITY_DISTRICTS:
            for alias in {c, c.replace("台", "臺"), c.replace("臺", "台")}:
                if head.startswith(alias) and len(head) > len(alias):
                    city, head = c, head[len(alias):]
                    break
            if city:
                break
        known = sorted({d for ds in CITY_DISTRICTS.values() for d in ds}, key=len, reverse=True)
        area = next((d for d in known if head.startswith(d) and len(head) > len(d)), "")
        if not area:
            am = re.match(r"^(.+?(?:區|鄉|鎮|市))(.+段)$", head)
            if not am:
                continue
            area = am.group(1)
        section = head[len(area):]
        if not section.endswith("段"):
            continue
        if not city:
            city = get_city_from_district(area)[0] or ""
        lot = str(int(m.group(1))) + (f"-{int(m.group(2))}" if m.group(2) and int(m.group(2)) else "")
        found.append({"city": city, "area": area, "section": section, "lot_number": lot})
    found = _lots_sorted(found)
    if all_lots:
        return found
    return found[0] if found else None


def _norm_digits(s):
    return str(s or "").translate(str.maketrans("０１２３４５６７８９－", "0123456789-"))


def _parse_sit_lots(s, default_section=""):
    """建物坐落地號 → [(段, 地號)]。電子「大豐段三小段  0237-0000  0238-0000」、電傳「果貿段0017-0000」；
    段名後面接好幾個地號＝同一段；「等2筆」的 2 不是地號"""
    out = []
    sec = default_section
    for m in re.finditer(r"([^\d\s、,，;；()（）-]+?段(?:[一二三四五六七八九十]+小段)?)|(\d+)-(\d+)|(\d+)(?![\d\s]*筆)",
                         _norm_digits(s)):
        if m.group(1):
            sec = m.group(1)
            continue
        if not sec:
            continue
        main_no, sub = (m.group(2), m.group(3)) if m.group(2) else (m.group(4), None)
        lot = str(int(main_no)) + (f"-{int(sub)}" if sub and int(sub) else "")
        if (sec, lot) not in out:
            out.append((sec, lot))
    return out


def _building_case_entries(data):
    """只有建物謄本(沒有土地謄本)：用標示部的「建物坐落地號」組 data.json(坐落好幾筆就好幾筆)，每筆帶建號、門牌
    (格式跟萬用查詢一樣：build_no「964」、door「大豐二路580號」、builds 清單)。看不懂回 []"""
    known = sorted({d for ds in CITY_DISTRICTS.values() for d in ds}, key=len, reverse=True)
    entries = []
    for item in (data if isinstance(data, list) else [data]):
        if not isinstance(item, dict) or "建物" not in str(item.get("謄本類型", "")):
            continue
        s = _norm_digits((item.get("基本資訊") or {}).get("地號建號", ""))
        m = re.search(r"(\d+)(?:-(\d+))?\s*建號", s)
        if not m:
            continue
        head = re.sub(r"\s+", "", s[:m.start()]).replace("巿", "市")
        city = ""
        for c in _TW_COUNTIES:
            for alias in (c, c.replace("台", "臺")):
                if head.startswith(alias) and len(head) > len(alias):
                    city, head = c, head[len(alias):]
                    break
            if city:
                break
        area = next((d for d in known if head.startswith(d) and len(head) > len(d)), "")
        if not area:
            am = re.match(r"^(.+?(?:區|鄉|鎮|市))", head)
            area = am.group(1) if am else ""
        if not area:
            continue
        if not city:
            city = get_city_from_district(area)[0] or ""
        bno = str(int(m.group(1))) + (f"-{int(m.group(2))}" if m.group(2) and int(m.group(2)) else "")
        mk = item.get("標示部") or {}
        door = _norm_digits(mk.get("建物門牌", "")).strip()
        if "空白" in door:
            door = ""
        for sec, lot in _parse_sit_lots(mk.get("建物坐落地號", ""), head[len(area):]):
            e = next((x for x in entries if x["section"] == sec and x["lot_number"] == lot), None)
            if e is None:
                e = {"city": city, "area": area, "section": sec, "lot_number": lot, "build_no": bno, "door": door,
                     "builds": []}
                entries.append(e)
            if all(b["build_no"] != bno for b in e["builds"]):
                e["builds"].append({"build_no": bno, "door": door})
    return _lots_sorted(entries)     # 12-16：照坐落地號由小到大(資料夾用最小的)


def _copy_into(src, dst_dir, name=None):
    """複製到 dst_dir：同名同內容就略過，同名不同內容加 _2、_3…(不覆蓋)。回目的地路徑
    12-31 Dot：原本只比大小，同名同大小但內容不同的謄本會被當成同一份、新的那份沒存到 → 改逐位元組比內容"""
    import shutil
    import filecmp
    base = name or os.path.basename(src)
    dst = os.path.join(dst_dir, base)
    if os.path.exists(dst):
        if os.path.getsize(dst) == os.path.getsize(src) and filecmp.cmp(dst, src, shallow=False):
            return dst
        stem, ext = os.path.splitext(base)
        n = 2
        while os.path.exists(os.path.join(dst_dir, f"{stem}_{n}{ext}")):
            cand = os.path.join(dst_dir, f"{stem}_{n}{ext}")
            if os.path.getsize(cand) == os.path.getsize(src) and filecmp.cmp(cand, src, shallow=False):
                return cand                 # 之前已經另存過一份一模一樣的
            n += 1
        dst = os.path.join(dst_dir, f"{stem}_{n}{ext}")
    shutil.copy2(src, dst)
    return dst


def _solo_struct_clear():
    """單項結構化結束或放棄：清掉暫存資料夾"""
    global _solo_struct
    st, _solo_struct = _solo_struct, None
    if st and st.get("staging"):
        import shutil
        shutil.rmtree(st["staging"], ignore_errors=True)


def _solo_struct_cancel(what):
    """「用手上的謄本建案件」按了取消(12-08 使用者：只有彈窗不見，主程式沒變化)：
    從開始面板來的 → 回開始面板重選；其他地方來的 → 訊息框說一聲、之後要再轉從哪裡按"""
    if _cfw.get("from_start"):
        update_message(f"[取消] {what}，回到開始面板")
        root.after(150, show_start_card)    # 等目前的對話框收完再開
        return
    update_message(f"[取消] {what}。之後要轉：按「📄 已經有謄本？」或「🧰 其他功能」→ 謄本結構化（已有謄本）")
    try:
        _cf_refresh(force=True)
    except Exception:
        pass


def solo_structuring(then_tax=None):
    """單項工具：選謄本 PDF → 結構化 → 照謄本上的地號自己建案件資料夾。then_tax＝轉好接著算土增稅(fin/kh)"""
    if is_running:
        show_large_message("請稍等", "目前有功能正在執行，等它結束再轉謄本。")
        return
    # 12-08 使用者：原本的大字三按鈕太單調 → 改用有色帶、說明卡、大選項卡的 pick_cards
    try:
        import deal_ui as _dui
        ans = _dui.pick_cards(
            root, "📄 用手上的謄本建案件", "不用先建案件，也不用先查地籍便民",
            [("會做什麼", "把謄本 PDF 轉成資料：面積、持分、所有權人、前次移轉現值…"),
             ("轉好之後", "照謄本上的地段地號，自動建好案件資料夾"),
             ("可以多選", "同一件的土地、建物謄本可以一次選")],
            [("電", "電子謄本", "全國地政電子謄本網站調的謄本", "blue"),
             ("傳", "電傳謄本", "電傳資訊系統（光特）調的謄本", "teal")],
            default=None, info_title="📋 這個功能", ask="你的謄本是哪一種？", beside=True)   # 兩種沒有哪個比較好 → 不標「建議」
    except Exception as e:                  # 新視窗出問題時退回原本的大字選單，功能不會斷
        update_message(f"[謄本結構化] 選單視窗失敗，改用簡單版：{e}")
        ans = show_large_choice(
            "謄本結構化（不用先建案件）",
            "選你手上的謄本 PDF，程式把它轉成資料，轉好後照地段地號自動建好案件資料夾。\n\n要轉哪一種謄本？",
            [("電子謄本", "#1565C0"), ("電傳謄本", "#00838F"), ("取消", "#9E9E9E")])
    if ans is None:
        _solo_struct_cancel("沒有轉謄本")
        return
    kind = ("電子", "電傳")[ans]
    display, script = _STRUCT_TOOLS[kind]
    try:
        cfg = load_config() or {}
    except Exception:
        cfg = {}
    init_dir = cfg.get("transcript_import_last_dir") or os.path.join(os.path.expanduser("~"), "Downloads")
    if not os.path.isdir(init_dir):
        init_dir = os.path.expanduser("~")
    files = filedialog.askopenfilenames(title=f"選{kind}謄本 PDF（可以多選）", initialdir=init_dir,
                                        filetypes=[("謄本 PDF", "*.pdf"), ("所有檔案", "*.*")])
    if not files:
        _solo_struct_cancel("沒有選謄本")
        return
    try:
        cfg["transcript_import_last_dir"] = os.path.dirname(files[0])
        save_config(cfg, show_message=False)
    except Exception:
        pass
    _solo_struct_start(kind, files, then_tax)


def _solo_struct_start(kind, files, then_tax=None, extras=(), origin=(), after=None):
    """謄本複製到暫存資料夾 → 開結構化程式(一開就進暫存資料夾)。視窗關掉後 _solo_struct_finished 照地號建資料夾。
    extras＝跟著放進 0.謄本、但不結構化的檔(地籍圖謄本)；origin＝建好資料夾後要移走的原檔(「下載的謄本」裡的)；
    after＝全部做完後接著做的事(例：同一次調的別件謄本再問一次)"""
    global _solo_struct, _struct_with_tax
    display, script = _STRUCT_TOOLS[kind]
    _solo_struct_clear()
    staging = get_work_folder(os.path.join("_單項工具暫存", time.strftime("謄本_%Y%m%d_%H%M%S")))
    try:
        os.makedirs(staging, exist_ok=True)
        for src in files:
            _copy_into(src, staging)
    except Exception as e:
        show_large_message("複製失敗", f"謄本複製失敗：\n{e}")
        return False
    # 財政部稅率(fin)：結構化程式自己會算(勾選預設打勾)，主程式轉好後不用再算一次；高雄網站(kh)照舊回主程式開
    with_tax = then_tax == "fin"
    seen = {}                                   # 12-31 Dot：開始前 output 已經有的檔，之後不當成這次轉出的
    try:
        _od = get_work_folder("output")
        for _n in os.listdir(_od):
            _p = os.path.join(_od, _n)
            if os.path.isfile(_p):
                seen[os.path.normcase(_p)] = os.path.getmtime(_p)
    except OSError:
        pass
    _solo_struct = dict(t0=time.time(), seen=seen, staging=staging, files=list(files), then_tax=None if with_tax else then_tax,
                        kind=kind, with_tax=with_tax, extras=list(extras), origin=list(origin), after=after)
    _struct_with_tax = with_tax
    _set_struct_source(script, staging)
    update_message(f"📄 謄本結構化（單項）：{len(files)} 份{kind}謄本。"
                   f"在「{display}」視窗按處理，做完把視窗關掉，就會自動建好案件資料夾。")
    button = structured_transcript_button if kind == "電子" else telereport_structured_button
    toggle_buttons(button, display, script)
    _st_now = _solo_struct
    root.after(3000, lambda: _solo_watch(_st_now))     # 12-30 轉好就先把謄本放進 0.謄本
    return True


def _solo_newest_output(t0, exts, prefixes=("",), seen=None):
    """output 資料夾裡 t0 之後產生的最新檔(結構化工具都放這裡)
    seen＝開始轉之前 output 裡已經有的檔 {路徑: 修改時間}。
    12-31 Dot：前一件 1 秒內剛轉好的 JSON 也落在「t0 前 2 秒」內，會被當成這次的 → 新謄本放進舊案件。
          有 seen 時，開始前就在、而且沒再被改過的檔一律不算"""
    out_dir = get_work_folder("output")
    best = None
    try:
        for n in os.listdir(out_dir):
            p = os.path.join(out_dir, n)
            if n.lower().endswith(exts) and n.startswith(prefixes) and os.path.isfile(p):
                t = os.path.getmtime(p)
                if seen and seen.get(os.path.normcase(p)) == t:
                    continue
                if t >= t0 - 2 and (best is None or t > best[0]):
                    best = (t, p)
    except Exception:
        pass
    return best[1] if best else None


def _solo_make_current(data_json, trans):
    """把這件設成目前案件，結構化資料就用剛轉好的那份"""
    global selected_json_path, json_dir
    if not _load_case_data_json(data_json, show_dialog=False):
        return False
    # 12-21 使用者：用謄本剛建好的案件，正在勾所有權人，卻跳「歡迎回來！上次做到第 2 步」。
    #   這件是現在正在做的(建案時結構化、土增稅已經打勾，「只有第 1 步打勾才算新案件」擋不到)，
    #   每 2.5 秒的 _cf_tick 看到換了案件就當成「回來」→ 先記成已經說過，不跳歡迎回來
    try:
        _cfw["remind_said"] = _current_case_folder()[0]
    except Exception:
        pass
    selected_json_path, json_dir = trans, os.path.dirname(trans)
    try:
        cfg = load_config() or {}
        cfg["json_dir"], cfg["selected_json"] = json_dir, trans
        save_config(cfg, show_message=False)
    except Exception:
        pass
    try:
        # 12-16 同事：用手上的謄本建案件(不管結構化完按「算土增稅」還是「退出程式」)都沒問要帶哪幾筆、哪些所有權人
        #       → 原本這條路寫死「全部帶入不跳勾選」。改成跟一般帶入結構化一樣跳勾選視窗；
        #       勾選視窗按取消/關掉 → 照舊全部帶入(資料夾就是照這批謄本建的，不帶會變空的)
        update_message("請於勾選視窗選擇要載入的記錄與所有權人...")
        ok, why = _apply_filter_and_convert(trans)
        if ok:
            update_message(f"[載入] {why}")
        elif "取消" in why:
            update_message("[載入] 勾選視窗沒選 → 全部帶入")
            convert_transcript_to_final_data(trans)
        else:
            update_message(f"[載入] {why}")
    except Exception as e:
        update_message(f"[提示] 轉物件資料失敗（不影響土增稅）：{e}")
    try:
        update_json_status_display()
        update_title_from_data_json()
    except Exception:
        pass
    try:
        _cf_blank_off()
        _cf_refresh(force=True)
    except Exception:
        pass
    return True


def _solo_struct_finished():
    """單項結構化的視窗關掉了：照謄本上的地號建案件資料夾，把謄本和結構化資料放進去"""
    global _solo_struct
    st = _solo_struct
    _solo_struct = None
    if not st:
        return
    try:
        _solo_struct_build(st)
    finally:
        if st.get("after"):                 # 同一次調的別件謄本：這件做完再問
            root.after(800, st["after"])


def _solo_origin_cleanup(st, tdir):
    """「下載的謄本」來的原檔：0.謄本 裡確定有一份一模一樣(同名、內容逐位元組相同)的才移走，其他的留著不動
    12-31 Dot：原本只比同名同大小，內容不同也會刪掉原檔 → 改比內容"""
    import filecmp
    moved = 0
    for src in st.get("origin") or []:
        try:
            dst = os.path.join(tdir, os.path.basename(src))
            if (os.path.isfile(src) and os.path.isfile(dst) and os.path.getsize(dst) == os.path.getsize(src)
                    and filecmp.cmp(dst, src, shallow=False)):
                os.remove(src)
                moved += 1
        except OSError:
            pass
    return moved


def _tax_pdf_ok(p):
    """12-22 Dot：土增稅 PDF 是空檔或沒寫完 → 不算「已經算好了」"""
    try:
        import case_attach as _CA
        return _CA.file_ok(p)
    except ImportError:
        return os.path.getsize(p) > 0


def _solo_tax_pdf(case_dir, t0):
    """這次(t0 之後)結構化程式裡算好的土增稅試算表 PDF；沒有回 None"""
    d = os.path.join(case_dir, "1.基本資料")
    best = None
    try:
        for n in os.listdir(d):
            p = os.path.join(d, n)
            if n.startswith("01_土地增值稅_程式試算") and n.lower().endswith(".pdf") and _tax_pdf_ok(p):
                t = os.path.getmtime(p)
                if t >= t0 - 2 and (best is None or t > best[0]):
                    best = (t, p)
    except OSError:
        pass
    return best[1] if best else None


def _solo_case_entries(js):
    """結構化 JSON → (案件地號清單, 有沒有土地謄本)；讀不到/看不懂回 ([], False)
    12-16：有土地謄本 → 全部土地地號照由小到大(原本只寫結構化資料的第一筆)；
           只有建物謄本 → 建物坐落地號(也照由小到大)。資料夾一律用第一筆＝地號最小的"""
    try:
        with open(js, encoding="utf-8") as f:
            data = json.load(f)
        land_entries = _trans_lot_info(data, all_lots=True)
        return (land_entries or _building_case_entries(data)), bool(land_entries)
    except Exception:
        return [], False


def _solo_place_pdfs(st, js=None):
    """謄本 PDF(和跟著來的地籍圖謄本)放進案件的 0.謄本。回 0.謄本 路徑；還沒轉出資料、看不懂地號回 None
    12-30 使用者：「我手上已經有謄本 PDF」結構化完，視窗還開著時資料夾就建好了(順便算的土增稅放 1.基本資料)，
          0.謄本 卻是空的，要等視窗關掉才放 → 一轉好就放"""
    js = js or _solo_newest_output(st["t0"], (".json",), ("trans_", "transcript_data_"), st.get("seen"))
    if not js:
        return None
    entries, _ = _solo_case_entries(js)
    if not entries:
        return None
    info = entries[0]
    tdir = os.path.join(get_work_folder(f"{info['area']}{info['section']}-{info['lot_number']}"), "0.謄本")
    os.makedirs(tdir, exist_ok=True)
    staging = st.get("staging") or ""
    if os.path.isdir(staging):
        for n in os.listdir(staging):
            if n.lower().endswith(".pdf"):
                _copy_into(os.path.join(staging, n), tdir)
    for p in st.get("extras") or []:          # 地籍圖謄本：不結構化，跟著放進 0.謄本
        if os.path.isfile(p):
            _copy_into(p, tdir)
    return tdir


def _solo_watch(st):
    """單項結構化進行中：每 2 秒看一次轉好了沒，轉好就先把謄本放進 0.謄本(不用等視窗關掉)"""
    if st is None or _solo_struct is not st or st.get("placed"):
        return
    try:
        tdir = _solo_place_pdfs(st)
    except Exception:
        tdir = None
    if tdir:
        st["placed"] = tdir
        update_message(f"📁 謄本已放進：{os.path.basename(os.path.dirname(tdir))}\\0.謄本"
                       "（結構化視窗關掉後，資料會放進 4.其他相關）")
        return
    root.after(2000, lambda: _solo_watch(st))


def _solo_struct_build(st):
    import shutil
    staging = st["staging"]
    js = _solo_newest_output(st["t0"], (".json",), ("trans_", "transcript_data_"), st.get("seen"))
    xl = _solo_newest_output(st["t0"], (".xlsx",), ("",), st.get("seen"))
    if not js:
        shutil.rmtree(staging, ignore_errors=True)
        update_message("[謄本結構化] 視窗關掉了，但沒有轉出資料（可能還沒按處理）")
        show_large_message("沒有轉出資料", "結構化視窗關掉了，但沒有轉出資料（可能還沒按處理就關掉了）。\n\n"
                                         "要再試一次：「🧰 其他功能」→「謄本結構化」。")
        return
    entries, has_land = _solo_case_entries(js)
    bld_only = bool(entries) and not has_land
    if not entries:
        # 看不懂地號：資料留在暫存資料夾，告訴他在哪
        for p in (js, xl):
            if p:
                _copy_into(p, staging)
        update_message(f"[謄本結構化] 轉好了，但找不到地段地號，資料放在：{staging}")
        if show_large_choice("謄本結構化完成",
                             f"轉好了，但謄本裡找不到地段地號（土地地號、建物坐落地號都沒有），沒辦法自動建案件資料夾。\n\n"
                             f"資料放在：\n{staging}", [("📂 打開資料夾", "#55B092"), ("完成", "#9E9E9E")]) == 0:
            os.startfile(staging)
        return
    info = entries[0]
    name = f"{info['area']}{info['section']}-{info['lot_number']}"
    case_dir = get_work_folder(name)
    tdir, odir = os.path.join(case_dir, "0.謄本"), os.path.join(case_dir, "4.其他相關")
    try:
        os.makedirs(odir, exist_ok=True)
        _solo_place_pdfs(st, js)                  # 視窗開著時多半已經放過了(同名同大小會略過，不會重複)
        bn = os.path.basename(js)
        trans = _copy_into(js, odir, bn if bn.startswith("trans_") else "trans_" + bn)   # 載入案件時找 trans_*.json
        if xl:
            _copy_into(xl, odir)
        dj = os.path.join(odir, "data.json")
        dj_added = None                         # None＝新寫的；[]＝原本就有、沒缺；[...]＝原本就有、補上這幾筆
        if os.path.exists(dj):
            # 12-16：已建好的案件(以前只寫了第一筆)→ 謄本上有、data.json 沒有的地號補進去，原本的資料不動
            try:
                with open(dj, encoding="utf-8") as f:
                    old_dl = json.load(f)
                merged, dj_added = _merge_lots(old_dl if isinstance(old_dl, list) else [], entries)
                if dj_added and old_dl:
                    with open(dj, "w", encoding="utf-8") as f:
                        json.dump(merged, f, ensure_ascii=False, indent=4)
            except Exception as e:
                dj_added = []
                update_message(f"[謄本結構化] 檢查原本的 data.json 略過：{e}")
        else:
            with open(dj, "w", encoding="utf-8") as f:
                json.dump(entries, f, ensure_ascii=False, indent=4)
            sp = os.path.join(odir, "case_stage.json")
            if not os.path.exists(sp):          # 單項工具建的：新版介面不先問「已委託／開發中」(上面的切換鈕還是可以選)
                with open(sp, "w", encoding="utf-8") as f:
                    json.dump({"solo": True}, f, ensure_ascii=False)
    except Exception as e:
        update_message(f"[謄本結構化] 建案件資料夾失敗：{e}")
        show_large_message("建資料夾失敗", f"轉好了，但建案件資料夾失敗：\n{e}\n\n轉好的資料在：\n{js}")
        return
    shutil.rmtree(staging, ignore_errors=True)
    if not st.get("origin"):                    # 自己手上的謄本(不是程式調到「下載的謄本」的)→ 第 2 步調謄本略過
        _own_trans_skip(case_dir)
    update_message(f"✅ 謄本結構化完成：{name}（謄本 → 0.謄本，資料 → 4.其他相關）")
    if st.get("origin"):
        n_moved = _solo_origin_cleanup(st, tdir)
        if n_moved:
            update_message(f"📁 「下載的謄本」裡的 {n_moved} 份已搬進 {name}\\0.謄本")

    cur_folder, cur_name = _current_case_folder()
    has_cur = bool(cur_folder) and os.path.isdir(cur_folder)
    same = has_cur and os.path.normcase(os.path.abspath(cur_folder)) == os.path.normcase(os.path.abspath(case_dir))
    tax = st.get("then_tax")
    tax_pdf = _solo_tax_pdf(case_dir, st["t0"])     # 結構化程式裡勾了「順便算土增稅」→ 已經算好了
    msg = f"轉好了：{name}\n\n已放進案件資料夾：\n　• 謄本 PDF → 0.謄本\n　• 結構化資料 → 4.其他相關"
    if tax_pdf:
        msg += "\n　• 土增稅試算表 → 1.基本資料（結構化程式裡已經算好）"
    # 12-16 使用者：建好 data.json 要秀出建了哪幾筆
    try:
        with open(dj, encoding="utf-8") as f:
            dl_now = json.load(f)
        if dj_added is None:
            head = "data.json 建好了（照地號由小到大，資料夾用最小的那筆）"
        elif dj_added:
            head = (f"這個案件原本就有 data.json，補上謄本裡的 {len(dj_added)} 筆："
                    + "、".join(f"{e['section']} {e['lot_number']}" for e in dj_added)
                    + "\n（新補的地號還沒查過附件資料，例如都市計畫分區，要的話重跑那幾項）\ndata.json 現在")
        else:
            head = "這個案件原本就有 data.json，謄本裡的地號都已經在裡面"
        summary = _lots_summary(dl_now)
        msg += f"\n\n📋 {head}{'' if head.endswith('現在') else '，'}{summary}"
        update_message(f"📋 {head}{'' if head.endswith('現在') else '，'}" + summary.replace("\n", "\n   "))
    except Exception:
        pass
    kind = st.get("kind") or "電子"
    land_in_case = False
    if bld_only:
        # 只有建物謄本：土增稅要土地謄本。0.謄本 裡本來就有土地謄本 → 一起重新轉；沒有 → 問要不要調
        try:
            land_in_case = any(n.lower().endswith(".pdf") and "土地" in n for n in os.listdir(tdir))
        except OSError:
            pass
        lots_txt = "、".join(f"{e['section']} {e['lot_number']}" for e in entries[:4]) + \
                   (f" 等 {len(entries)} 筆" if len(entries) > 4 else "")
        msg += f"\n\n資料夾照建物坐落地號建的（{lots_txt}），data.json 也寫好了建號和門牌。"
        if land_in_case:
            msg += "\n\n⚠ 這次只轉了建物謄本。0.謄本 裡已經有土地謄本，要連同它一起重新轉，才能算土增稅。"
        else:
            msg += "\n\n⚠ 這件只有建物謄本。土增稅要用土地謄本才算得出來。"
    bld_label = "💰 連同土地謄本重新轉＋算稅" if land_in_case else "📥 調土地謄本"

    def _bld_next():
        if land_in_case:
            root.after(300, lambda: _case_struct_with_tax(kind))
        else:
            root.after(300, lambda: _fetch_land_for_case(kind, len(entries)))

    if not has_cur or same:
        _solo_make_current(dj, trans)
        if tax:
            root.after(300, lambda: solo_tax(tax))
            return
        if not bld_only and _cfw.get("on"):
            # 12-21 使用者：結構化結束 → 自動判斷下一步，不再跳「謄本結構化完成」選單：
            #   土增稅結構化時已經順便算了 → 附件；還沒算 → 附件清單最上面「財政部土增稅」勾著，跟附件一起算
            _solo_go_next(tax_pdf)
            return
        while True:
            if bld_only:
                first = (bld_label, "#E6C547")
            else:
                first = ("📄 看土增稅試算表", "#E6C547") if tax_pdf else ("💰 算土增稅", "#E6C547")
            opts = [first, ("📂 打開資料夾", "#55B092")] + ([("📊 看 Excel", "#90CAF9")] if xl else []) + \
                   [("完成", "#9E9E9E")]
            tail = "" if (tax_pdf or bld_only) else "\n\n土增稅用財政部的稅率，程式直接算（不用開網站）。"
            ans = show_large_choice("謄本結構化完成", msg + tail, opts)
            if ans is None:
                return
            label = opts[ans][0]
            if label == bld_label and bld_only:
                _bld_next()
                return
            if "試算表" in label:
                os.startfile(tax_pdf)
                continue
            if "土增稅" in label:
                root.after(300, lambda: solo_tax("fin"))
                return
            os.startfile(case_dir if "資料夾" in label else os.path.join(odir, os.path.basename(xl)))
    second = ("切到這件並" + ("重新轉＋算稅" if land_in_case else "調土地謄本")) if bld_only else "切到這件並算土增稅"
    opts = [("切到這件", "#55B092"), (second, "#E6C547"), ("📂 打開資料夾", "#90CAF9"), ("留在目前案件", "#9E9E9E")]
    if tax_pdf and not bld_only:
        del opts[1]                             # 稅已經算好了，不用再「切到這件並算」
    elif tax:
        opts[0], opts[1] = opts[1], opts[0]
    while True:
        ans = show_large_choice("謄本結構化完成",
                                msg + f"\n\n你目前開著「{cur_name}」，要切到這件嗎？\n"
                                      "（不切也沒關係，資料已經存好，之後從開始面板就能切過去）", opts)
        if ans is None:
            update_message(f"📂 留在目前案件：{cur_name}（{name} 已存好，開始面板可以切過去）")
            return
        label = opts[ans][0]
        if "資料夾" in label:
            os.startfile(case_dir)
            continue
        if _solo_make_current(dj, trans):
            if label == second:
                if bld_only:
                    _bld_next()
                else:
                    root.after(300, lambda: solo_tax(tax or "fin"))
            elif not bld_only and _cfw.get("on"):    # 「切到這件」：一樣自動帶到下一步
                _solo_go_next(tax_pdf)
        return


def _solo_go_next(tax_pdf):
    """自有謄本結構化完、切成目前案件 → 下一步：附件(土增稅算過就說一聲；沒算附件清單會一起算)"""
    update_message("💰 土增稅：結構化時已經算好了（1.基本資料）" if tax_pdf else
                   "💰 土增稅還沒算：附件清單最上面「財政部土增稅」勾著，會跟附件一起算")
    root.after(1000, _cf_next_after_struct)


def solo_tax(kind="fin"):
    """單項工具：算土增稅。目前案件有謄本資料就直接算；沒有就先選謄本轉資料，轉好接著算"""
    if is_running:
        show_large_message("請稍等", "目前有功能正在執行，等它結束再算土增稅。")
        return
    btn = finance_button if kind == "fin" else kaohsiung_tax_button
    folder, name = _current_case_folder()
    has_case = bool(folder) and os.path.isdir(folder)
    why = "還沒有案件" if not has_case else _structured_problem()
    if not why and not (selected_json_path and os.path.exists(selected_json_path)):
        why = "這個案件還沒做謄本結構化"
    if not why:
        update_message(f"💰 用「{name}」的謄本資料算土增稅" + ("（財政部稅率，程式直接算）" if kind == "fin" else "（開高雄市網站）"))
        btn.invoke()
        return
    if show_large_choice("土增稅要先有謄本資料",
                         f"{why}。\n\n土增稅要用謄本裡的前次移轉現值、年月、公告現值、面積和持分才算得出來。\n"
                         "選謄本 PDF，程式先轉成資料，轉好就接著算。",
                         [("選謄本，轉好接著算", "#55B092"), ("取消", "#9E9E9E")]) == 0:
        solo_structuring(then_tax=kind)


# ===================== 什麼都沒建就直接調謄本(2026-11-17) =====================
# 沒有案件時，電子(hinet)／電傳(qpt_hinet)調的謄本都存在「下載的謄本」，之後沒人管。
# 調完 → 問要不要轉資料＋算土增稅 → 走單項結構化：照謄本上的地段地號建資料夾、寫 data.json、謄本搬進 0.謄本
DL_FOLDER = "下載的謄本"
_dl_watch = None        # 調謄本開始時記下 {t0, kind}；結束時用來找這次新調的
_TW_COUNTIES = ("台北市", "新北市", "桃園市", "台中市", "台南市", "高雄市", "基隆市", "新竹市", "嘉義市",
                "新竹縣", "苗栗縣", "彰化縣", "南投縣", "雲林縣", "嘉義縣", "屏東縣", "宜蘭縣", "花蓮縣",
                "台東縣", "澎湖縣", "金門縣", "連江縣")


def _mtime(p):
    try:
        return os.path.getmtime(p)
    except OSError:
        return 0


def _dl_new_pdfs(t0):
    """「下載的謄本」裡 t0 之後才出現的 PDF(舊到新)"""
    d = get_work_folder(DL_FOLDER)
    try:
        out = [os.path.join(d, n) for n in os.listdir(d)
               if n.lower().endswith(".pdf") and os.path.isfile(os.path.join(d, n)) and _mtime(os.path.join(d, n)) >= t0 - 2]
    except OSError:
        return []
    return sorted(out, key=_mtime)


def _dl_section_key(path):
    """謄本檔名 → 「區＋段」(用來看是不是同一件)；看不懂回 None
    電子：土地登記第二類謄本-苓雅區OO段 0123-0000地號.pdf；地籍圖：地籍圖謄本-屏東縣屏東巿OO段53地號.pdf
    電傳：高雄市前鎮區OO段一小段-123-4-….pdf"""
    n = os.path.splitext(os.path.basename(path))[0]
    if "謄本-" in n:
        n = n.split("謄本-", 1)[1]
    n = re.sub(r"\s+", "", n.replace("巿", "市").replace("臺", "台"))
    for c in _TW_COUNTIES:
        if n.startswith(c) and len(n) > len(c) + 2:
            n = n[len(c):]
            break
    m = re.match(r"^([^-\d]+?段(?:[一二三四五六七八九十]+小段)?)", n)
    return m.group(1) if m else None


def _dl_is_register(path):
    """登記謄本(要結構化)；地籍圖、成果圖、標註檔只跟著放進 0.謄本"""
    n = os.path.basename(path)
    return not any(k in n for k in ("地籍圖", "成果圖", "_標註"))


def _dl_only_building(paths):
    """全部都是建物謄本(檔名看得出來)→ 不提土增稅"""
    names = [os.path.basename(p) for p in paths]
    return bool(names) and all("建物" in n and "土地" not in n for n in names)


def _dl_pick_dialog(files, groups):
    """這次調的不只一個地段：勾同一件的(預設勾最後調的那個地段)。回勾的清單；取消回 None"""
    dlg = tk.Toplevel(root)
    dlg.title("這次調的謄本不只一個地段")
    dlg.configure(bg="white")
    try:
        dlg.transient(root)
    except Exception:
        pass
    k = max(1.0, dlg.winfo_fpixels("1i") / 96)
    fam = "Microsoft JhengHei"
    tk.Label(dlg, text="這次調的謄本有好幾個地段", font=(fam, 17, "bold"), fg="#7C2D12", bg="white",
             anchor="w").pack(fill="x", padx=24, pady=(18, 4))
    tk.Label(dlg, text="一個案件資料夾只放同一件的謄本。\n請勾「同一件」的謄本，這次先做這件；"
                       "沒勾的先留在「下載的謄本」，這件做完會再問你。\n（點地段名稱可以整組勾／取消）",
             font=(fam, 14), fg="#1C1917", bg="white", justify="left", anchor="w",
             wraplength=int(700 * k)).pack(fill="x", padx=24)
    box = tk.Frame(dlg, bg="white", highlightthickness=1, highlightbackground="#C9D1DC")
    box.pack(fill="both", expand=True, padx=24, pady=(10, 6))
    cv = tk.Canvas(box, bg="white", highlightthickness=0)
    sb = tk.Scrollbar(box, orient="vertical", command=cv.yview)
    inner = tk.Frame(cv, bg="white")
    inner.bind("<Configure>", lambda e: cv.configure(scrollregion=cv.bbox("all")))
    cv.create_window((0, 0), window=inner, anchor="nw")
    cv.configure(yscrollcommand=sb.set)
    cv.pack(side="left", fill="both", expand=True)
    sb.pack(side="right", fill="y")
    dlg.bind("<MouseWheel>", lambda e: cv.yview_scroll(int(-e.delta / 120), "units"))
    newest_key = _dl_section_key(files[-1])
    vars_ = []
    for key, ps in groups.items():
        gv = [tk.BooleanVar(value=(key == newest_key)) for _ in ps]
        hd = tk.Label(inner, text=f"■ {key or '看不出地段'}（{len(ps)} 份）", font=(fam, 15, "bold"), fg="#0A6CDB",
                      bg="white", anchor="w", cursor="hand2")
        hd.pack(fill="x", padx=10, pady=(10, 2))
        hd.bind("<Button-1>", lambda e, g=gv: [v.set(not all(x.get() for x in g)) for v in g])
        for p, v in zip(ps, gv):
            # 系統勾選框太小 → 自己畫大的 ☑／☐，整行都能點
            row = tk.Label(inner, font=(fam, 14), bg="white", fg="#111111", anchor="w", justify="left",
                           cursor="hand2", wraplength=int(640 * k))
            row.pack(fill="x", padx=(24, 10), pady=1)

            def _paint(*_a, r=row, var=v, name=os.path.basename(p)):
                r.config(text=("☑ " if var.get() else "☐ ") + name, fg="#111111" if var.get() else "#555555")
            v.trace_add("write", _paint)
            _paint()
            row.bind("<Button-1>", lambda e, var=v: var.set(not var.get()))
            vars_.append((p, v))
    res = {"v": None}

    def done(ok):
        res["v"] = [p for p, v in vars_ if v.get()] if ok else None
        dlg.destroy()
    bf = tk.Frame(dlg, bg="white")
    bf.pack(fill="x", padx=24, pady=(6, 18))
    tk.Button(bf, text="取消（全部先留著）", font=(fam, 14), bg="#E0E0E0", fg="#1C1917", relief="flat",
              padx=16, pady=8, cursor="hand2", command=lambda: done(False)).pack(side="right")
    tk.Button(bf, text="✅ 用勾的這些建一件", font=(fam, 14, "bold"), bg="#55B092", fg="#10261D", relief="flat",
              padx=20, pady=8, cursor="hand2", command=lambda: done(True)).pack(side="right", padx=(0, 12))
    dlg.protocol("WM_DELETE_WINDOW", lambda: done(False))
    dlg.bind("<Escape>", lambda e: done(False))
    sw, sh = dlg.winfo_screenwidth(), dlg.winfo_screenheight()
    W, H = min(int(780 * k), sw - 40), min(int(620 * k), sh - 80)
    X, Y = (sw - W) // 2, max(0, (sh - H) // 3)
    try:                                   # 12-04 整個放進工作列以上(按鈕不被蓋住)
        import deal_ui as _dui
        W, H, X, Y = _dui.fit_in_work_area(dlg, W, H, X, Y)
    except Exception:
        pass
    dlg.geometry(f"{W}x{H}+{X}+{Y}")
    try:
        dlg.grab_set()
        dlg.focus_force()
    except Exception:
        pass
    root.wait_window(dlg)
    return res["v"]


_fetch_no_case = False   # 下次開調謄本帶 --no-case(「只用工具 → 📥 調謄本」)


def solo_fetch():
    """單項工具：調謄本(不建案件)。不帶入目前案件的地號；調好的謄本先存「下載的謄本」，調完再問轉資料＋算土增稅"""
    global _fetch_no_case
    if is_running:
        show_large_message("請稍等", "目前有功能正在執行，等它結束再調謄本。")
        return
    ans = show_large_choice(
        "調謄本（不用先建案件）",
        "要用哪一個系統調？\n"
        "　• 全國地政電子謄本\n"
        "　• 電傳資訊（光特）\n\n"
        "這次不會帶入目前案件的地號：請在調謄本程式裡自己打要調的縣市、區、段、地號。\n"
        f"調好的謄本先存在「{DL_FOLDER}」，調完會問你要不要轉成資料、算土增稅，並自動建好案件資料夾。\n\n"
        "※ 調謄本會扣謄本費，送出前請自己確認。",
        [("全國地政電子謄本", "#1565C0"), ("電傳資訊（光特）", "#00838F"), ("取消", "#9E9E9E")])
    if ans is None:
        return
    _fetch_no_case = True
    (hinet_button if ans == 0 else qpt_hinet_button).invoke()   # 跟按原本的按鈕一樣(檢查網路等)，只多帶 --no-case
    if not is_running:
        _fetch_no_case = False              # 沒真的開起來(例如網路檢查按取消)→ 不要留到下次


_fetch_land_only = False  # 下次開調謄本帶 --land-only(只有建物謄本時補調土地：只帶地號、不帶建號，免得重複買建物謄本)


def _fetch_land_for_case(kind="電子", n_lots=1):
    """只有建物謄本的案件：補調坐落的土地謄本(帶入 data.json 的地號，不帶建號)。調好會存進這件的 0.謄本"""
    global _fetch_land_only
    if is_running:
        show_large_message("請稍等", "目前有功能正在執行，等它結束再調土地謄本。")
        return
    folder, name = _current_case_folder()
    if not folder or not os.path.isdir(folder):
        return
    opts = [("全國地政電子謄本", "#1565C0"), ("電傳資訊（光特）", "#00838F"), ("先不用", "#9E9E9E")]
    if kind == "電傳":                      # 預設用剛才調建物的同一個系統(同一種才能一起轉)
        opts[0], opts[1] = opts[1], opts[0]
    ans = show_large_choice(
        "調土地謄本",
        f"要幫「{name}」調坐落的 {n_lots} 筆土地謄本。\n\n"
        "調謄本程式問「要直接帶入 data.json 嗎？」時按 Enter，地號會自動帶入；"
        "這次只調土地，不會帶入建號（不會重複調建物謄本）。\n\n"
        "⚠ 大樓、公寓的土地通常很多人持分：第二類土地謄本會列出全部所有權人，可能很多頁、費用比較高。"
        "調謄本程式送出、領件前會列出費用，請自己確認。\n\n"
        "建議用跟建物謄本同一個系統調，之後才能一起轉成資料。\n"
        "調好的土地謄本會存進這件的「0.謄本」，接著問你要不要重新轉、算土增稅。",
        opts)
    if ans is None or opts[ans][0] == "先不用":
        return
    _fetch_land_only = True
    (hinet_button if opts[ans][0].startswith("全國") else qpt_hinet_button).invoke()
    if not is_running:
        _fetch_land_only = False            # 沒真的開起來 → 不留到下次


def _case_struct_with_tax(kind="電子"):
    """目前案件：0.謄本 全部重新轉成資料，結構化程式的「💰 轉好後順便算土增稅」預設打勾(走原本案件結構化那套)"""
    global _struct_with_tax
    if is_running:
        show_large_message("請稍等", "目前有功能正在執行，等它結束再轉謄本。")
        return
    global _struct_auto
    display, script = _STRUCT_TOOLS[kind]
    button = structured_transcript_button if kind == "電子" else telereport_structured_button
    _struct_with_tax = True
    _struct_auto = True                     # 程式接的：案件、謄本都確定，不問批次、不問匯入
    try:
        _guard_structuring(display, script, button)
    finally:
        _struct_auto = False
    if not is_running:
        _struct_with_tax = False            # 中途取消 → 不留到下次


def _dl_after_manual_close():
    """調謄本程式被按「關閉」結束：有這次新調的(在「下載的謄本」)才問；沒有就什麼都不做"""
    global _dl_watch
    w, _dl_watch = _dl_watch, None
    if not w or is_running or continuous_mode_active:
        return
    new = _dl_new_pdfs(w["t0"])
    if new:
        _dl_offer(new, w["kind"])


def _dl_offer(files, kind, n_in_case=0):
    """剛調好的謄本(在「下載的謄本」)：問要不要轉資料＋算土增稅並自動建資料夾"""
    if is_running:
        root.after(3000, lambda: _dl_offer(files, kind, n_in_case))
        return
    files = [p for p in files if os.path.isfile(p)]
    if not files:
        return
    groups = {}
    for p in files:
        groups.setdefault(_dl_section_key(p), []).append(p)
    rest = []
    if len(groups) > 1:
        pick = _dl_pick_dialog(files, groups)
        if not pick:
            update_message(f"📁 這次調的謄本先留在「{DL_FOLDER}」（要轉資料：🧰 其他功能 → 謄本結構化）")
            return
        rest = [p for p in files if p not in pick]
        files = pick
    after = (lambda: _dl_offer(rest, kind)) if rest else None
    reg = [p for p in files if _dl_is_register(p)]
    extras = [p for p in files if p not in reg]
    names = "\n".join("　• " + os.path.basename(p) for p in files[:6]) + (f"\n　…共 {len(files)} 份" if len(files) > 6 else "")
    if not reg:
        show_large_message("剛調的是地籍圖謄本",
                           f"剛剛調的是：\n{names}\n\n沒有土地／建物登記謄本可以轉成資料，檔案先留在「{DL_FOLDER}」。")
        if after:
            root.after(500, after)
        return
    only_bld = _dl_only_building(reg)
    msg = f"剛剛調了 {len(files)} 份{kind}謄本：\n{names}\n\n"
    if n_in_case:
        msg += f"（另外 {n_in_case} 份跟目前案件同地段的，已經存進目前案件的「0.謄本」）\n\n"
    msg += f"這幾份還沒有案件資料夾（現在放在「{DL_FOLDER}」）。\n\n"
    if only_bld:
        msg += ("要轉成資料嗎？轉好會照建物坐落地號自動建好資料夾、寫好 data.json（含建號、門牌），謄本搬進「0.謄本」。\n"
                "（都是建物謄本：土增稅要用土地謄本，轉好後會問你要不要接著調）")
    else:
        msg += ("要轉成資料、算土增稅嗎？\n轉好會照謄本上的地段地號自動建好資料夾、寫好 data.json，謄本搬進「0.謄本」，"
                "土增稅試算表存到「1.基本資料」。")
    opts = [("📄 轉成資料" if only_bld else "💰 轉成資料＋算土增稅", "#55B092"),
            (f"📂 打開「{DL_FOLDER}」", "#90CAF9"), ("先不用", "#9E9E9E")]
    while True:
        ans = show_large_choice("剛調的謄本要整理嗎？", msg, opts)
        if ans == 1:
            try:
                os.startfile(get_work_folder(DL_FOLDER))
            except OSError:
                pass
            continue
        if ans != 0:
            update_message(f"📁 先不用：謄本留在「{DL_FOLDER}」（要轉資料：🧰 其他功能 → 謄本結構化）")
            return
        break
    _solo_struct_start(kind, reg, None if only_bld else "fin", extras=extras, origin=files, after=after)


# ===================== 新版介面(試用)：案件進度表(case_flow)取代上方按鈕區，訊息框/輸入框照舊 =====================
# 大家都能用(右上 ✨ 切換，預設舊版)；按鈕都接回舊版同一顆按鈕/函式，行為跟舊版一樣
_UI_PREF = os.path.join(os.environ.get("APPDATA") or os.path.expanduser("~"), "地籍資料查詢系統", "ui_pref.json")
_cfw = {"flow": None, "on": False, "sig": None, "acct": None, "attach": None, "blank": None}


def _ui_pref(key=None, value=None):
    try:
        with open(_UI_PREF, encoding="utf-8") as f:
            d = json.load(f)
    except Exception:
        d = {}
    if key is None:
        return d
    d[key] = value
    try:
        os.makedirs(os.path.dirname(_UI_PREF), exist_ok=True)
        with open(_UI_PREF, "w", encoding="utf-8") as f:
            json.dump(d, f, ensure_ascii=False)
    except Exception:
        pass


def _cf_blank_on():
    """按了「新案件」：右邊、標題、訊息框都像全新的(舊案件資料不動，開始面板/最近的案件找得到)；
    建好新案件或切回別的案件就恢復"""
    folder = _current_case_folder()[0] or ""
    if _cfw.get("blank") == folder:
        return                              # 已經是新案件畫面
    _cfw["blank"] = folder
    _root_title_orig(TITLE_WITH_LOCATION.format(version=VERSION, location="新案件"))
    case_name_label.config(text="🆕 新案件", fg="#FFE0B2")
    try:
        json_status_label.config(text="還沒建立案件：查好地號或門牌就會建立", fg='#FF8C00')
    except Exception:
        pass
    try:
        message_box.config(state=tk.NORMAL)
        message_box.delete("1.0", tk.END)
    except Exception:
        pass
    update_message("🆕 新案件：在萬用查詢選單查，或在最下面輸入框打地址、門牌、地號。建好後會先問「已委託／開發中」。")
    _cf_refresh(force=True)


def _cf_blank_active():
    """「新案件」空白畫面中(案件還沒換)：標題、結構化標籤先別改回舊案件"""
    try:
        return _cfw.get("blank") is not None and _cfw["blank"] == (_current_case_folder()[0] or "")
    except NameError:                       # 主介面還沒建好
        return False


def _cf_blank_off(restore=True):
    if _cfw.get("blank") is None:
        return
    _cfw["blank"] = None
    if restore:
        try:
            update_title_from_data_json()
            update_json_status_display()
        except Exception:
            pass


def _cf_case():
    """目前案件 → case_flow 要的 dict；沒有案件(或按了「新案件」還沒建好)回 None"""
    if _cfw.get("blank") is not None:
        if _cfw["blank"] == (_current_case_folder()[0] or ""):
            return None
        _cf_blank_off()                     # 案件已經換了(別處建好/載入)
    try:
        with open(get_data_json_path(), 'r', encoding='utf-8') as f:
            d0 = json.load(f)[0]
    except Exception:
        return None
    folder, name = _current_case_folder()
    if not folder or not d0.get("lot_number"):
        return None
    why = _structured_problem()
    return dict(city=d0.get("city", ""), area=d0.get("area", ""), section=d0.get("section", ""),
                lot=str(d0.get("lot_number", "")), folder=folder, door=d0.get("door", "") or "",
                deal=_lvr_case_deal() or "", title=name, struct_ok=not why, struct_why=why)


def _cf_stage_path(case):
    return os.path.join(case["folder"], "4.其他相關", "case_stage.json")


def _cf_state(case):
    """這個案件的 {stage: 委託/開發, skip: [不用做的步驟]}"""
    try:
        with open(_cf_stage_path(case), encoding="utf-8") as f:
            d = json.load(f)
    except Exception:
        d = {}
    # 沒選過 → 新版介面先問「已委託／還在開發」；單項工具建的(solo)不問，上面的切換鈕照樣可以選
    d["stage_set"] = d.get("stage") in ("委託", "開發") or bool(d.get("solo"))
    if d.get("stage") not in ("委託", "開發"):
        d["stage"] = "委託"
    d["skip"] = list(d.get("skip") or [])
    return d


def _cf_save_state(**kw):
    case = _cf_case()
    if not case:
        return
    d = _cf_state(case)
    if not d.pop("stage_set") and "stage" not in kw:
        d.pop("stage")                  # 只是改「跳過」：委託／開發還沒選過就別替他存成委託
    d.update(kw)
    try:
        os.makedirs(os.path.dirname(_cf_stage_path(case)), exist_ok=True)
        with open(_cf_stage_path(case), "w", encoding="utf-8") as f:
            json.dump(d, f, ensure_ascii=False)
    except Exception as e:
        update_message(f"[新版介面] 存檔失敗：{e}")


def _cf_set_stage(s):
    _cf_save_state(stage=s)


def _cf_skip(key, on):
    case = _cf_case()
    if not case:
        return
    sk = set(_cf_state(case)["skip"])
    (sk.add if on else sk.discard)(key)
    _cf_save_state(skip=sorted(sk))


def _cf_open_photos():
    case = _cf_case()
    if not case:
        return
    d = os.path.join(case["folder"], "2.照片")
    os.makedirs(d, exist_ok=True)
    exts = (".jpg", ".jpeg", ".png", ".heic", ".webp")

    def _open_dir():
        os.startfile(d)
        update_message("📂 已打開「2.照片」：把現場照片複製進來（或直接拖進主程式視窗），我會自動打勾")
    if any(n.lower().endswith(exts) for n in os.listdir(d)):
        _open_dir()
        return
    # 12-10 使用者：先開資料夾再問 → 檔案總管晚一步跳到最前面，把問題蓋住了 → 先問，選了再開
    ans = show_large_pick("還沒有放照片", "這個案件目前還沒有現場照片。\n\n"   # 12-14：「我自己複製」要能按
                            "按「挑選照片」，到照片原本存放的資料夾選照片，我幫你複製進來。\n\n"
                            "按「我自己複製」，我幫你打開「2.照片」資料夾，把現場照片複製進去就好。",
                            [("挑選照片", "#E58135"), ("我自己複製", "#9E9E9E")])
    if ans == 1:
        _open_dir()
    if ans != 0:
        return
    src_dir = _ui_pref().get("photo_src") or ""
    paths = filedialog.askopenfilenames(parent=root, title="選擇要放進案件的現場照片（可多選）",
                                        initialdir=src_dir if os.path.isdir(src_dir) else None,
                                        filetypes=[("照片", "*.jpg *.jpeg *.png *.heic *.webp"), ("所有檔案", "*.*")])
    if not paths:
        return
    import shutil
    _ui_pref("photo_src", os.path.dirname(paths[0]))

    def work(say):                           # 12-14：照片多/從手機隨身碟複製會卡 → 背景複製＋進度視窗
        done, errs = 0, []
        for i, src in enumerate(paths):
            say(f"複製 {os.path.basename(src)}", len(paths))
            base, ext = os.path.splitext(os.path.basename(src))
            dest = os.path.join(d, base + ext)
            n = 1
            while os.path.exists(dest):
                dest = os.path.join(d, f"{base} ({n}){ext}")
                n += 1
            try:
                shutil.copy2(src, dest)
                done += 1
            except Exception as e:
                errs.append(f"{os.path.basename(src)}：{e}")
        return done, errs

    def finish(res, err):
        done, errs = res if res else (0, [str(err)])
        update_message(f"📥 已把 {done} 張照片複製到「2.照片」" + (f"（{len(errs)} 張失敗）" if errs else ""))
        if errs:
            show_large_message("挑選照片", "有些照片沒有複製成功：\n" + "\n".join(errs[:8]))
        try:
            _cf_refresh(force=True)
        except Exception:
            pass
        if done:
            root.after(200, lambda: _after_drop_followup("2.照片", [os.path.basename(p) for p in paths]))
    import deal_ui
    update_message(f"📥 正在複製 {len(paths)} 張照片到「2.照片」…")
    deal_ui.run_bg(root, "📥 正在複製照片", f"共 {len(paths)} 張，複製到「2.照片」", work, finish)


def _cf_export_sync(way):
    """第 10 步：push＝這裡的新檔案送到匯出的資料夾；pull＝匯出的資料夾的新檔案拿回來。只補缺的、留比較新的，不刪檔"""
    import case_export
    case = _cf_case()
    if not case:
        return
    ex = case_export.find(case["folder"])
    if not ex or not os.path.isdir(ex.get("path") or ""):
        show_large_message("匯出", "找不到匯出的資料夾，請按「📤 匯出」重新匯出一次。")
        return
    if way == "push":                        # 12-11：PPT 手動改過 → 送過去前先補轉 PDF/每頁圖
        try:
            import deck_refresh
            if not deck_refresh.gate([case["folder"]], "送過去", show_large_pick, update_message, root.update,
                                     __import__("base_dir_helper").get_base_dir()):
                update_message("📤 先去改分享版，改好再按送過去")
                return
        except Exception as _e:
            update_message(f"簡報 PDF 沒更新成功：{_e}")
    exname = os.path.basename(ex["path"])
    ico, verb = ("📤", "送到匯出的資料夾") if way == "push" else ("📥", "從匯出的資料夾拿回來")

    # 12-14 使用者：按了沒有進度畫面，以為沒按到 → 背景複製＋進度視窗，主畫面不卡
    # 12-18 使用者：複製之前先列出哪些檔案要更新，讓人判斷 → ① 背景比對 ② 列出來勾選(export_pick) ③ 只複製勾的
    src, dst = (case["folder"], ex["path"]) if way == "push" else (ex["path"], case["folder"])

    def compare_work(say):
        if way == "push":
            try:
                import deck_refresh
                if deck_refresh.stale(case["folder"]):
                    say("簡報改過了，先重新轉 PDF 和每頁圖（約半分鐘）")
                    deck_refresh.refresh(case["folder"], lambda t: (say(t), root.after(0, lambda: update_message(t))))
            except Exception as _e:
                root.after(0, lambda: update_message(f"簡報 PDF 沒更新成功：{_e}"))
        say("比對兩邊的檔案，看哪些是新的…")
        push, pull = case_export.compare(case["folder"], ex["path"])
        return case_export.detail(src, dst, push if way == "push" else pull)

    def compared(items, err):
        if err is not None:
            update_message(f"❌ {verb}失敗：{err}")
            show_large_message("匯出", f"{verb}失敗：\n{err}")
            return
        if not items:
            update_message(f"{ico} 兩邊已經一樣，沒有要{'送過去' if way == 'push' else '拿回來'}的新檔案")
            _cf_refresh(force=True)
            return
        import export_pick
        rels = export_pick.confirm(root, way, items, exname)
        if not rels:
            update_message(f"{ico} 沒有{'送過去' if way == 'push' else '拿回來'}（取消或一個都沒勾）")
            return
        if not deal_ui.run_bg(root, f"{ico} 正在{verb}", f"匯出的資料夾：{exname}", lambda say: work(say, rels), done,
                              key="export_sync"):
            update_message("📤 上一次的複製還在做，請等它做完")

    def work(say, rels):
        return case_export.copy_files(src, dst, rels, on_file=lambda i, tot, r: say(f"複製 {r}", tot))

    def done(res, err):
        if err is not None:
            update_message(f"❌ {verb}失敗：{err}")
            show_large_message("匯出", f"{verb}失敗：\n{err}")
            _cf_refresh(force=True)
            return
        n, errs = res
        if not n and not errs:
            update_message(f"{ico} 兩邊已經一樣，沒有要{'送過去' if way == 'push' else '拿回來'}的新檔案")
        elif way == "push":
            update_message(f"📤 已把 {n} 個新檔案送到匯出的資料夾「{exname}」"
                           + (f"（{len(errs)} 個失敗）" if errs else ""))
        else:
            update_message(f"📥 已從匯出的資料夾拿回 {n} 個新檔案" + (f"（{len(errs)} 個失敗）" if errs else ""))
        if ex.get("moved"):                  # 匯出的資料夾改了新日期 → 紀錄跟著改
            case_export.record(case["folder"], ex["path"], "folder")
        if errs:
            show_large_message("匯出", "有些檔案沒有複製成功（可能正開著）：\n" + "\n".join(errs[:8]))
        _cf_refresh(force=True)

    import deal_ui
    update_message(f"{ico} 比對兩邊的檔案…")
    if not deal_ui.run_bg(root, f"{ico} 比對兩邊的檔案", f"匯出的資料夾：{exname}", compare_work, compared,
                          key="export_sync"):
        update_message("📤 上一次的複製還在做，請等它做完")


def _cf_export_open():
    import case_export
    case = _cf_case()
    ex = case_export.find(case["folder"]) if case else None
    p = (ex or {}).get("path") or ""
    if not p or not os.path.exists(p):
        show_large_message("匯出", "找不到匯出的資料夾（可能搬走或刪掉了）。")
        return
    os.startfile(p if os.path.isdir(p) else os.path.dirname(p))


def _cf_attach_stop():
    w = _cfw.get("attach")
    try:
        if w is not None and w.winfo_exists():
            w._stop()
        else:
            import case_attach as _CA
            if _CA.ACTIVE[0]:
                _CA.ACTIVE[0].stop = True
        update_message("[連續模式] 正在停止…（等目前這一項結束）")
    except Exception as e:
        update_message(f"[連續模式] 停止失敗：{e}")


def _cf_open_attach(then=None):
    """連續模式視窗(附件查詢、合併列印)；已經開著就拿來用"""
    w = _cfw["attach"]
    try:
        if w is not None and w.winfo_exists():
            w.deiconify()
            w.lift()
        else:
            w = _cfw["attach"] = toggle_continuous_mode()
    except Exception:
        w = _cfw["attach"] = toggle_continuous_mode()
    if w is not None and then:
        root.after(300, lambda: then(w))
    return w


def _cf_next_after_struct():
    """12-10 使用者：謄本結構化、載入 JSON、選完所有權人 → 下一步附件查詢：
    自動打開附件清單，提醒先看哪些要查(沒有建物、門牌就不用查使用執照…)，再問要不要開始"""
    if not _cfw.get("on") or is_running or continuous_mode_active:
        return
    case = _cf_case()
    if not case:
        return
    try:
        import case_flow as CF
        import case_attach as CA
        miss = [n for n, ok, no in CF._attach_items(case) if not ok and not no]
        skip = []
        for it in CA.ITEMS + [CA.LUZ]:
            if CA.applicable(it, case.get("city", "")) and not CA.found_files(it, case):
                why = CA.not_needed(it, case, selected_json_path)
                if why:
                    skip.append(f"{it['name'].split(' ', 1)[-1]}（{why}）")
    except Exception as e:
        print(f"[附件提醒] {e}")
        return
    if not miss:
        return
    text = (f"謄本轉好了，接著把免費的附件查一查（不用付費）。還沒查的有 {len(miss)} 項，建議要查的已經幫你勾好。\n"
            "請先看一下清單：用不到的就把勾拿掉（例如沒有建物、門牌，就不用查使用執照）。")
    if skip:
        text += "\nⓘ 程式判斷可以不用：" + "；".join(skip)
    # 12-21 使用者：結構化完要判斷土增稅算了沒 → 提醒裡說清楚(算過＝不用再勾；沒算＝最上面財政部土增稅會一起算)
    # 12-22 Dot：只看檔名不夠，空檔、沒寫完的 PDF 不算算好了
    if CA.tax_files(case["folder"], "01_土地增值稅_*"):
        text += "\n✓ 土增稅已經算好了（1.基本資料），不用再算。"
    else:
        text += "\n💰 土增稅還沒算：清單最上面的「財政部土增稅」勾著，會跟附件一起算。"
    update_message(f"👉 下一步：附件查詢（還沒查 {len(miss)} 項）。已打開附件清單，看好要查哪些再按「開始」。")
    _cf_open_attach(lambda w: getattr(w, "_intro", None) and w._intro(text))


def _cf_step_go(step):
    """步驟的主要按鈕 → (按鈕字, 函式)；沒有回 None"""
    acts = [a for a in (step.get("actions") or []) if not str(a[1]).startswith(("run_ok:", "pending_ok:", "say:"))]
    a = next((a for a in acts if len(a) > 2 and a[2]), None) or (acts[0] if acts else None)
    if not a:
        return None
    return a[0].replace("▶", "").strip(), (lambda k=a[1]: _cf_action(k))


def _quick_case_open():
    """快速建立案件視窗還開著嗎(下方輸入欄打了地址/地號)"""
    try:
        import quick_case
        w = quick_case._QC.get("w")
        return bool(w is not None and w.top.winfo_exists())
    except Exception:
        return False


def _cf_popup(headline, step_line="", detail="", lines=(), go=None):
    """12-10 使用者：提醒要用彈窗(跟開始面板同一套配色)"""
    try:
        import start_card
        if start_card.is_open():             # 開始面板還開著(剛開程式)：不疊兩張
            return
        import next_step_popup
        title = (_cf_case() or {}).get("title", "")

        def _show():
            if _quick_case_open():           # 12-23 正在快速建立案件(打了新地址)→ 不跳上一件的提醒蓋在上面
                return
            next_step_popup.show(root, headline, title, step_line, detail, lines, go)
        if _quick_case_open():
            return
        try:
            import feature_tips
            feature_tips.when_closed(_show)  # 新功能提示還在跳 → 看完再彈(不疊在一起)
        except Exception:
            _show()
    except Exception as e:
        print(f"[下一步彈窗] {e}")


def _cf_guide_to(key, headline, step_line="", detail="", go=None):
    """12-10 做完一步 → 帶到下一步：彈窗問要不要開始(綠色按鈕)＋大卡片換到那一步、阿生說一句、訊息欄寫一行。
    go＝(按鈕字, 函式)；沒給就用那一步的主要按鈕；不會自己開始做"""
    f = _cfw.get("flow")
    update_message("👉 " + " ".join(x for x in (headline, step_line, detail) if x))
    step = None
    if _cfw.get("on") and f is not None:
        try:
            _cf_refresh(force=True)
            if f._last:
                step = next((s for s in f._last[0] if s["key"] == key), None)
                f.pick = key
                f.note = f"{headline}{step_line}"
                f.list_open = True
                f.show(*f._last)
        except Exception as e:
            print(f"[帶到下一步] {e}")
    if go is None and step is not None:
        go = _cf_step_go(step)
    _cf_popup(headline, step_line, detail, (), go)


def _cf_guide_next(headline):
    """12-24 使用者：加完地號(按「沒有要加了」)也要告訴使用者下一步做什麼 → 帶到步驟清單裡下一個還沒做的"""
    try:
        _cf_refresh(force=True)
    except Exception:
        pass
    steps = _cf_steps_now()
    nxt = next((s for s in steps if s.get("state") == "next"), None) or \
        next((s for s in steps if s.get("state") == "todo"), None)
    if nxt:
        _cf_guide_to(nxt["key"], headline, f"下一步：第 {steps.index(nxt) + 1} 步 {nxt['title']}",
                     nxt.get("detail") or "")
    elif steps:
        _cf_popup(headline, "這件的步驟都做完了！", "")
    else:
        update_message(f"👉 {headline}：接著用上面的按鈕查詢（地籍便民、謄本與土增稅…）")


def _cf_steps_now():
    f = _cfw.get("flow")
    return [s for s in ((f._last or ([],))[0] if f else []) if s.get("state") != "extra"]


def _cf_attach_took(last):
    try:
        import case_attach as CA
        return f"（花了 {CA.fmt_sec(last['sec'])}）" if last and last.get("sec") else ""
    except Exception:
        return ""


def _cf_after_attach(res, last=None, always=False):
    """12-10 附件查完 → 有地籍圖就帶到「地籍圖標註」；沒有就帶到下一個還沒做的
    12-16 標題加花了多久；always＝都做完了也跳一下說查好了(縮小時使用者在等通知)"""
    if not _cfw.get("on") or is_running:
        return
    try:
        _cf_refresh(force=True)
    except Exception:
        pass
    steps = _cf_steps_now()
    bad = [n for n, s, _m in (res or []) if s not in ("done", "nodata", "pending", "skipped")]
    head = (f"附件查完了（{len(bad)} 項沒成功）" if bad else "附件查好了！") + _cf_attach_took(last)
    tail = "\n（沒成功的可以在附件清單單獨重跑）" if bad else ""
    mp = next((s for s in steps if s["key"] == "map"), None)
    if mp and mp["state"] == "todo" and not _cf_tool_open():
        _cf_guide_to("map", head, "下一步：地籍圖標註",
                     "標出標的邊長、臨路路名路寬、附近地標。" + tail, ("開啟地籍圖工具", lambda: _cf_action("cadastral")))
        return
    nxt = next((s for s in steps if s["state"] == "todo" and s["key"] not in ("case", "query", "map")), None)
    if nxt:
        _cf_guide_to(nxt["key"], head, f"下一步：第 {steps.index(nxt) + 1} 步 {nxt['title']}",
                     (nxt.get("detail") or "") + tail)
    elif always:
        _cf_popup(head, "", tail.strip())


_ATTACH_EDITOR_KIND = {"urbangis": "zone", "ftax": "tax", "ktax": "tax"}


def _cf_attach_item(key, st):
    """12-16 附件一項做完：都市計畫、土增稅好了，物件編輯器開著 → 馬上帶進去(不用關掉重開)"""
    kind = _ATTACH_EDITOR_KIND.get(key)
    if st != "done" or not kind or not _cf_editor_open():
        return
    try:
        data_editor.reload_attach_data(auto=True, kinds=[kind])
    except Exception as e:
        print(f"[附件→物件編輯器] {e}")


def _cf_attach_finished(res):
    """12-16 使用者：附件清單縮小去做別的事(例如地籍圖)，查好要跳通知、說花了多久；下一步的提醒要合理：
    ・物件編輯器開著 → 都市計畫、土增稅自動帶進去，通知裡說一聲
    ・之前選「等查好再開」物件編輯器 → 通知的主要按鈕就是「打開物件編輯器」
    ・正在做別的(地籍圖工具開著、別的功能在跑、對話框開著) → 只跳小通知，下一步等手上的事做完再帶
    ・縮小但手上沒事 → 小通知(會叮一聲、跳到前面)，按「下一步」才帶
    ・視窗開著在看 → 跟以前一樣直接帶到下一步(標題加花了多久)"""
    update_message("[連續模式] 完成：" + "、".join(f"{n}{'✓' if s == 'done' else '✗'}" for n, s, _m in res))
    try:
        import case_attach as _CA
        last = _CA.LAST[0] or {}
    except Exception:
        last = {}
    want_ed, data_editor._OPEN_AFTER_ATTACH[0] = data_editor._OPEN_AFTER_ATTACH[0], False
    ed_got = None
    if _cf_editor_open():
        try:
            ed_got = data_editor.reload_attach_data(auto=True)
        except Exception as e:
            print(f"[附件→物件編輯器] {e}")
    busy = is_running or not _cf_quiet()
    if not last.get("mini") and not busy and not want_ed:
        root.after(800, lambda: _cf_after_attach(res, last))
        return
    try:
        import case_attach as CA
    except Exception:
        return
    ok = sum(1 for _n, s, _m in res if s == "done")
    bad = [n for n, s, _m in res if s not in ("done", "nodata", "pending", "skipped")]
    none = sum(1 for _n, s, _m in res if s == "nodata")
    lines = [f"{(_cf_case() or {}).get('title', '')}",
             f"共 {len(res)} 項：{ok} 項完成" + (f"、{none} 項官方查無" if none else "") +
             (f"、{len(bad)} 項沒成功（{'、'.join(bad[:3])}{'…' if len(bad) > 3 else ''}）" if bad else ""),
             f"總共花了 {CA.fmt_sec(last.get('sec', 0))}"]
    if ed_got:
        lines.append("✓ 已把都市計畫分區、土增稅帶進物件編輯器（記得按「💾 儲存」）")
    elif _cf_editor_open():
        lines.append("物件編輯器開著：附件資料已經重新看過一次")
    btns = []
    if want_ed and not _cf_editor_open():
        lines.append("你剛剛想打開物件編輯器，現在都市計畫、土增稅都好了")
        btns.append(("打開物件編輯器", _cf_open_editor))
    if busy:
        if _cf_tool_open():
            lines.append("你正在做地籍圖／別的工具，做完再帶你到下一步")
        else:
            lines.append("手上的事做完，再帶你到下一步")
        if _cfw.get("on") and not want_ed:
            _cfw["attach_guide"] = (res, last)
    elif _cfw.get("on") and not want_ed:
        btns.append(("👉 下一步", lambda: _cf_after_attach(res, last, always=True)))
    btns.append(("📋 看清單", lambda: _cf_open_attach()))
    CA.done_toast(root, "✅ 附件查好了" if not bad else f"附件查完了（{len(bad)} 項沒成功）", lines, btns, ok=not bad)


def _cf_attach_guide_later():
    """12-16 附件查好時手上在做別的 → 做完(工具關了、對話框都關了)再帶到下一步；
    剛好別的「做完一步」彈窗要跳，就不再疊一個"""
    pend = _cfw.get("attach_guide")
    if not pend or is_running or not _cf_quiet():
        return
    _cfw["attach_guide"] = None
    if time.time() - _cfw.get("adv_popped", 0) < 8:
        return
    try:
        import next_step_popup
        w = next_step_popup._STATE.get("win")
        if w is not None and w.winfo_exists():
            return
    except Exception:
        pass
    _cf_after_attach(*pend)


def _cf_deck_files(folder):
    import glob as _g
    out = []
    for pat in ("7.行銷簡報/*不動產行銷報告*.pptx", "7.行銷簡報/*/*不動產行銷報告*.pptx", "*不動產行銷報告*.pptx"):
        out += [p for p in _g.glob(os.path.join(folder, pat))
                if "-分享版" not in os.path.basename(p) and "-給" not in os.path.basename(p)]
    return out


def _cf_open_editor():
    try:
        data_editor.open_data_editor()
    except Exception as e:
        update_message(f"[物件編輯器] 打不開：{e}")


def _ext_tool_window():
    """外部工具(地籍圖處理工具…)的視窗還開著 → True(從桌面直接開的也算)"""
    try:
        import ctypes
        from ctypes import wintypes
        u = ctypes.windll.user32
        hit = []

        @ctypes.WINFUNCTYPE(ctypes.c_bool, wintypes.HWND, wintypes.LPARAM)
        def cb(h, _):
            if u.IsWindowVisible(h):
                n = u.GetWindowTextLengthW(h)
                if n:
                    b = ctypes.create_unicode_buffer(n + 1)
                    u.GetWindowTextW(h, b, n + 1)
                    if b.value.startswith(_EXT_TOOL_TITLES):
                        hit.append(b.value)
            return True
        u.EnumWindows(cb, 0)
        return bool(hit)
    except Exception:
        return False


_EXT_TOOL_TITLES = ("地籍圖處理工具",)
_QUIET_IGNORE = ("萬用查詢", "連續模式・案件附件")   # 常常一直開著的面板：不算「手上還在忙」


def _cf_quiet():
    """12-10 使用者：地籍圖工具的「成功／要接著做行銷圖嗎」還在，下一步的彈窗就跳出來了 →
    手上的事都做完才帶下一步：沒有子程式在跑、外部工具(地籍圖處理工具)關了、
    主程式沒有開著的視窗或對話框(物件編輯器、訊息框…；連續模式清單、開始面板以外)"""
    if is_running or _cfw.get("case_tools"):
        return False
    procs = _cfw.setdefault("ext_procs", [])
    for p in list(procs):
        try:
            if p.poll() is None:
                return False
        except Exception:
            pass
        procs.remove(p)
    if _ext_tool_window():
        return False
    try:
        import start_card
        if start_card.is_open():
            return False
    except Exception:
        pass
    skip = {_cfw.get("attach")}
    try:
        import next_step_popup
        skip.add(next_step_popup._STATE.get("win"))
    except Exception:
        pass
    for w in root.winfo_children():
        if isinstance(w, tk.Toplevel) and w not in skip:
            try:
                if w.winfo_viewable() and not w.overrideredirect() and w.title() not in _QUIET_IGNORE:
                    return False
            except tk.TclError:
                pass
    return True


_ADV_ORDER = ("perf", "deck", "fin", "map")     # 好幾件一起做完(工具開著時)→ 只說最後面那一件


def _cf_advance(case, steps, stage="委託"):
    """12-10 使用者：每一步做完都要帶到下一步(彈窗提醒、問要不要開始)。看案件的變化決定：
    地籍圖標好 → 物件資料(補售價/租金、格局、車位)；物件資料存好 → 物調表、簡報(委託要業績分配表)；
    簡報做好 → 分享給同事、刊 591、PO 社團。第一次看到這個案件只記下現況，不提醒(載入舊案件不要一直跳)。
    做完先記著，等 _cf_quiet()(工具關了、對話框都關了)才彈，彈之前再看一次現況還要不要說"""
    folder = case["folder"]
    by = {s["key"]: s for s in steps}
    fin = os.path.join(folder, "4.其他相關", "data_final.json")
    try:
        fin_t = os.path.getmtime(fin)
    except OSError:
        fin_t = 0
    now = {"map": (by.get("map") or {}).get("state") == "done", "fin": fin_t,
           "deck": bool(_cf_deck_files(folder)),
           "perf": _cf_has_perf(folder), "ed": _cf_editor_open()}
    prev = _cfw.get("adv")
    _cfw["adv"] = dict(now, folder=folder)
    q = _cfw.setdefault("adv_q", set())
    if not prev or prev.get("folder") != folder:
        q.clear()
        return
    if now["map"] and not prev["map"]:
        q.add("map")
    # 12-11 使用者：第 4 步(土增稅)做完也跳「物件資料存好了」→ 謄本結構化/土增稅也會寫 data_final.json；
    # 要物件編輯器開著(這次或上次看的時候)時改的，才算「你在編輯器存檔了」
    if (now["fin"] and now["fin"] != prev["fin"] and (now["ed"] or prev.get("ed"))
            and (folder, "fin") not in _cfw.setdefault("adv_said", set())):
        q.add("fin")
    if now["deck"] and not prev["deck"]:
        q.add("deck")
    if now["perf"] and not prev.get("perf"):
        q.add("perf")
    if not q:
        return
    kind = next(k for k in _ADV_ORDER if k in q)
    msg = _cf_adv_msg(kind, case, by, stage)
    if not _cf_quiet():
        # 12-10 使用者：編輯器、工具還開著 → 先不跳彈窗(免得點到)，改在主程式大卡片上用綠字說；都關了才彈
        f = _cfw.get("flow")
        if msg and f is not None and f.note != msg[1] + msg[2]:
            f.note = msg[1] + msg[2]
            _cfw["sig"] = None                 # 讓這次 _cf_refresh 重畫卡片
        return
    q.clear()
    if not msg:
        return
    if kind == "fin":
        _cfw.setdefault("adv_said", set()).add((folder, "fin"))
    key, headline, step_line, detail, go = msg
    _cfw["adv_popped"] = time.time()          # 12-16 附件查好的「下一步」就不要再疊一個
    if key:
        root.after(300, lambda: _cf_guide_to(key, headline, step_line, detail, go))
    else:
        root.after(300, lambda: _cf_popup(headline, step_line, detail))


def _cf_editor_open():
    """物件編輯器開著(含縮小)→ True"""
    try:
        w = data_editor._EDITOR_WIN[0]
        return bool(w is not None and w.winfo_exists())
    except Exception:
        return False


def _cf_has_perf(folder):
    import glob as _g
    return bool(_g.glob(os.path.join(folder, "**", "業績分配表_*.pdf"), recursive=True))


def _cf_adv_msg(kind, case, by, stage):
    """做完一步要說的話 → (步驟 key 或 None, 標題, 下一步, 說明, 綠色按鈕)；不用說回 None"""
    ed = by.get("editor") or {}
    rent = "租" in str(case.get("deal", ""))
    if kind == "map" and ed.get("state") != "done":
        photo = ("\n現場照片還沒放：拍好直接拖進主程式視窗，簡報會用到。"
                 if (by.get("photo") or {}).get("state") == "todo" else "")
        return ("editor", "地籍圖標好了！", "下一步：物件資料",
                f"謄本、分區、使照的資料已經自動帶進來，請補上{'租金' if rent else '售價'}、格局、車位，"
                f"存檔後就能做物調表和簡報。{photo}", ("打開物件編輯器", _cf_open_editor))
    if kind == "fin" and ed.get("state") != "done":
        miss = [it for it in (ed.get("items") or []) if len(it) < 4 and not it[1]]
        if not miss:
            return None
        # 12-10 使用者：照順序帶——物調表 → 簡報(要用物調表的資料) → 業績分配表(簡報做好或跳過都可以)
        it = miss[0]
        name = it[0].replace("⚠要重做", "")
        if name != "物調表":        # 物調表做好時，「物調表做好了！」視窗已經帶過下一步 → 關編輯器不再問一次
            return None
        why = {"物調表": "先做物調表，簡報會用物調表的資料。",
               "簡報": "物調表做好了，接著挑照片做行銷簡報。",
               "業績分配表": "呈報公司時要附（簡報做好或不做簡報都可以做）。"}.get(name, "")
        rest = [x[0].replace("⚠要重做", "") for x in miss[1:]]
        return ("editor", "物件資料存好了！", f"下一步：做{name}",
                why + (f"\n之後還有：{'、'.join(rest)}" if rest else ""),
                (f"做{name}", lambda k=it[2]: _cf_action(k)))
    if kind == "perf":
        # 12-10 業績分配表做好：委託的文件都齊了 → 帶到第 9 步呈報公司(還缺物調表/簡報就說還缺哪一份)
        if ed.get("state") == "done":
            dl = by.get("deliver") or {}
            keys = [k for k, v in by.items() if v.get("state") != "extra"]
            n = keys.index("deliver") + 1 if "deliver" in keys else None
            return ("deliver", "✓ 文件都做好了！",
                    f"下一步：第 {n} 步 {dl.get('title', '呈報公司')}" if n else "下一步：呈報公司",
                    dl.get("detail") or "", None)
        miss = [x[0].replace("⚠要重做", "") for x in (ed.get("items") or []) if len(x) < 4 and not x[1]]
        if miss:
            return ("editor", "業績分配表做好了！", f"還缺：{'、'.join(miss)}", "", None)
        return None
    if kind == "deck":
        more = "👥 分享給同事（換成同事的姓名電話）\n📤 刊 591\n📣 PO 公司社團\n要做再按主程式右邊的按鈕。"
        perf = next((x for x in (ed.get("items") or []) if x[2] == "doc_perf" and not x[1]), None)
        if perf and stage != "開發":
            return ("editor", "行銷簡報做好了！", "下一步：做業績分配表",
                    "呈報公司時要附。\n另外也可以：\n" + more, ("做業績分配表", lambda: _cf_action("doc_perf")))
        return (None, "行銷簡報做好了！", "接下來可以：", more, None)
    return None


def _cf_tool_open():
    """點清單打開的工具還開著：地籍圖處理工具(外部程式)、附件清單(連續模式)"""
    for p in _cfw.get("ext_procs") or []:
        try:
            if p.poll() is None:
                return True
        except Exception:
            pass
    if _ext_tool_window():
        return True
    w = _cfw.get("attach")
    try:
        return bool(w is not None and w.winfo_exists() and w.winfo_viewable())
    except tk.TclError:
        return False


def _cf_back_after_tool(steps, skipped=()):
    """12-10 使用者：在清單點「6. 地籍圖標註」開工具、做完關了，大卡片還停在第 6 步 →
    工具一關，停著的那一步本來就做好了，就回到真正的下一步(物件編輯器開著也照回)。有改回 True"""
    f = _cfw.get("flow")
    now = _cf_tool_open()
    was, _cfw["tool_open"] = _cfw.get("tool_open"), now
    if not (was and not now) or f is None or not getattr(f, "pick", None):
        return False
    main = [s for s in steps if s.get("state") != "extra"]
    ps = next((s for s in main if s["key"] == f.pick), None)
    if not ps or ps.get("state") != "done":
        return False
    todo = [s for s in main if s.get("state") in ("todo", "next", "run", "wait") and s["key"] not in skipped]
    f.pick = None
    if todo:
        f.note = f"回到第 {main.index(todo[0]) + 1} 步：{todo[0]['title']}"
    return True


def _cf_doc_next():
    """目前案件文件的下一份：survey(物調表還沒做)／deck(簡報還沒做)／perf(委託的業績分配表還沒做)／None"""
    case = _cf_case()
    if not case:
        return None
    import glob as _g
    f = case["folder"]
    if not _g.glob(os.path.join(f, "物件個案調查表*.docx")) and not _g.glob(os.path.join(f, "物件個案調查表*.pdf")):
        return "survey"
    if not _cf_deck_files(f):
        return "deck"
    try:
        stage = _cf_state(case)["stage"]
    except Exception:
        stage = "委託"
    if stage != "開發" and not _g.glob(os.path.join(f, "**", "業績分配表_*.pdf"), recursive=True):
        return "perf"
    return None


def _cf_map(kind):
    if not _cfw["acct"]:
        return _cf_login()
    case = _cf_case()
    if not case:
        return
    import urllib.parse
    q = f"{case['city']}{case['area']}{case['section']}{case['lot']}地號"
    web_open("https://map.windsky-sky.com/?" + urllib.parse.urlencode({"q": q, "mode": "sect"}))
    update_message({"lm_view": "🗺 已在阿生地圖打開這個地號",
                    "lm_near": "🗺 已在阿生地圖打開這個地號：點地號卡的「周邊實價／在售・出租」看行情",
                    "lm_avm": "🗺 已在阿生地圖打開這個地號：點地號卡的「💰行情推估」"}[kind])


def _cf_login():
    try:
        import landmap_login
        landmap_login.login(root, on_done=lambda *a: (_cf_refresh_acct(), _cf_refresh(force=True)))
    except Exception as e:
        show_large_message("Google 登入", f"無法開啟登入：{e}")


def _cf_refresh_acct(remote=False):
    try:
        import landmap_login
        _cfw["acct"] = landmap_login.account(refresh=remote)
    except Exception:
        _cfw["acct"] = None


def _cf_account():
    a = _cfw["acct"] or {}
    if show_large_yesno("阿生地圖帳號", f"目前登入：{a.get('name', '')}（{a.get('email', '')}）\n\n要登出嗎？"):
        try:
            import landmap_login
            landmap_login.logout()
        except Exception:
            pass
        _cfw["acct"] = None
        _cf_refresh(force=True)


def _cf_editor_then(msg):
    data_editor.open_data_editor()
    update_message(msg)


_post591_busy = [False]


def _cf_post591():
    """📤 刊登到 591(2026-12-01)：post591.py 用專用 Chrome 代填 591 刊登出售表單，停在「保存資料，下一步」前。
    不按保存、不選方案(錢的事使用者自己來)。"""
    import subprocess
    import threading
    case = _cf_case()
    if not case:
        show_large_message("刊登到 591", "請先建立或選擇案件。")
        return
    if not os.path.exists(os.path.join(case["folder"], "4.其他相關", "data_final.json")):
        show_large_message("刊登到 591", "這個案件還沒有物件資料。\n請先在物件編輯器填好售價、格局等並存檔，再按一次。")
        return
    if _post591_busy[0]:
        update_message("📤 591 還在填，請稍等")
        return
    try:                                    # 12-10 ⚠ 分區待確認(跨分區、界線未分割)→ 刊登前先確認
        import zone_check as _ZC
        if not _ZC.ask_before(root, case["folder"], _ZC.read_records(os.path.dirname(get_data_json_path())), "591 刊登"):
            return
    except Exception as e:
        update_message(f"[分區待確認] 檢查失敗：{e}")
    _post591_busy[0] = True
    import case_attach as CA
    exe_dir, internal, py, env = CA._paths()
    args = [py, "-u", os.path.join(internal, "post591.py"), case["folder"], "--city", case["city"], "--area", case["area"],
            "--section", case.get("section", ""), "--lot", case.get("lot", "")]
    update_message("📤 刊登到 591：開 Chrome 代填中，填完會停在「保存資料」前面讓你檢查（不會自動刊登）")

    def say(t):
        root.after(0, lambda: update_message(t))

    def work():
        try:
            p = subprocess.Popen(args, cwd=internal, env=env, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                                 creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
            for b in iter(p.stdout.readline, b""):
                t = b.decode("utf-8", "replace").strip()
                if not t:
                    continue
                if t.startswith("OK:"):
                    say("✅ 591 填好了：" + t[3:])
                elif t.startswith("WARN:"):
                    say("⚠ " + t[5:])
                elif t.startswith("FAIL:"):
                    say("❌ 591：" + t[5:])
                    root.after(0, lambda m=t[5:]: show_large_message("刊登到 591", m))
                else:
                    say("📤 " + t)
            p.wait(timeout=900)
        except Exception as e:
            say(f"❌ 591 代填失敗：{e}")
        finally:
            _post591_busy[0] = False
    threading.Thread(target=work, daemon=True).start()


def _place_left_of_main(d):
    """小對話框放主程式左邊、靠最上面，右邊貼著主程式(12-04 使用者：分享給同事的視窗以前置中蓋在案件畫面上)。
    左邊放不下就照舊置中在主程式上"""
    try:
        frame_l = max(0, root.winfo_rootx() - root.winfo_x())
        x = root.winfo_x() - (d.winfo_reqwidth() + 2 * frame_l) - 4
        import deal_ui as _dui
        y = _dui.work_area(root)[1]
    except Exception:
        x, y = -1, 0
    if x < 0:
        x = root.winfo_rootx() + (root.winfo_width() - d.winfo_width()) // 2
        y = root.winfo_rooty() + (root.winfo_height() - d.winfo_height()) // 3
    d.geometry(f"+{max(x, 0)}+{max(y, 0)}")


def _fb_group_url(ask=True):
    """公司 FB 社團網址(12-02 使用者：不要寫在程式裡) → 存在自己電腦的 config.json「fb_group_url」(不進版控、不公開)。
    第一次用才請使用者貼上一次；不存臉書帳密(用電腦預設瀏覽器，已登入就直接進社團，沒登入臉書自己會要求登入)。"""
    cfg = load_config() or {}
    url = (cfg.get("fb_group_url") or "").strip()
    if url or not ask:
        return url
    url = _ask_fb_group_url()
    if url:
        cfg = load_config() or {}
        cfg["fb_group_url"] = url
        save_config(cfg, show_message=False)
    return url


def _fb_url_ok(url):
    return bool(re.match(r"^https?://(www\.|m\.|web\.)?facebook\.com/groups/[^/\s]+", (url or "").strip()))


def _ask_fb_group_url():
    """大字輸入框：貼上社團網址。回網址；取消回空字串"""
    import tkinter as tk
    res = [""]
    d = tk.Toplevel(root)
    d.title("公司社團網址（只要設一次）")
    d.transient(root)
    d.configure(bg="white")
    tk.Label(d, text="第一次使用，請貼上公司 FB 社團的網址：\n"
                     "（在瀏覽器打開社團，複製上面網址列，按 Ctrl+V 貼到下面）\n"
                     "只存在你自己的電腦，以後不會再問。",
             font=("Microsoft JhengHei", 16), bg="white", justify="left").pack(padx=24, pady=(20, 10), anchor="w")
    e = tk.Entry(d, font=("Microsoft JhengHei", 16), width=46)
    e.pack(padx=24, pady=6)
    tip = tk.Label(d, text="", font=("Microsoft JhengHei", 14), fg="#C62828", bg="white")
    tip.pack(padx=24, anchor="w")

    def ok(_=None):
        u = e.get().strip()
        if not _fb_url_ok(u):
            tip.config(text="這看起來不是臉書社團網址（要有 facebook.com/groups/）")
            return
        res[0] = u
        d.destroy()
    bf = tk.Frame(d, bg="white")
    bf.pack(pady=(10, 20))
    tk.Button(bf, text="確定", font=("Microsoft JhengHei", 16), bg="#4CAF50", fg="white", width=8,
              command=ok).pack(side="left", padx=10)
    tk.Button(bf, text="取消", font=("Microsoft JhengHei", 16), bg="#9E9E9E", fg="white", width=8,
              command=d.destroy).pack(side="left", padx=10)
    d.bind("<Return>", ok)
    d.bind("<Escape>", lambda _=None: d.destroy())
    d.update_idletasks()
    _place_left_of_main(d)
    d.grab_set()
    e.focus_set()
    d.wait_window()
    return res[0]


def _cf_fbpost():
    """📣 PO 到公司 FB 社團(2026-12-01)：fb_post.py 整理貼文文字＋行銷簡報分享版的圖；
    這裡把文字放剪貼簿、打開圖片資料夾、打開社團。不操作臉書(使用者自己貼上、自己按發佈)。"""
    import subprocess
    import threading
    case = _cf_case()
    if not case:
        show_large_message("PO 到公司社團", "請先建立或選擇案件。")
        return
    import case_attach as CA
    from base_dir_helper import get_base_dir
    exe_dir, internal, py, env = CA._paths()
    args = [py, "-u", os.path.join(internal, "fb_post.py"), case["folder"], "--area", case["area"],
            "--base-dir", get_base_dir()]
    try:                                    # 12-11：個人版手改過、分享版沒跟著改 → 先問(PO 的是分享版)
        import case_export
        import deck_refresh
        ex = case_export.find(case["folder"]) or {}
        exp = ex.get("path") if os.path.isdir(ex.get("path") or "") else None
        if not deck_refresh.gate([case["folder"], exp], "PO", show_large_pick, update_message, root.update,
                                     __import__("base_dir_helper").get_base_dir()):
            update_message("📣 先去改分享版，改好再按 PO 到公司社團")
            return
    except Exception:
        pass
    group_url = _fb_group_url()             # 第一次會請使用者貼上(不寫在程式裡)
    update_message("📣 PO 到公司社團：整理貼文文字和行銷簡報圖…")

    def done(text_path, pic_dir, msgs):
        try:
            with open(text_path, encoding="utf-8") as f:
                txt = f.read()
            root.clipboard_clear()
            root.clipboard_append(txt)
            root.update()                   # 讓剪貼簿真的收到
        except Exception as e:
            show_large_message("PO 到公司社團", f"貼文文字複製失敗：{e}")
            return
        # 打開 7.行銷簡報\分享版，讓使用者自己選圖、複製或拖進臉書(使用者 12-01：不要搞複雜)
        try:
            os.startfile(pic_dir)
        except Exception:
            pass
        # ★12-01 雷：main.py 沒有在最上面 import webbrowser → NameError，社團沒開、說明也沒跳(只開了資料夾)
        import webbrowser
        opened = False
        if group_url:
            try:
                webbrowser.open(group_url)
                opened = True
            except Exception as e:
                update_message(f"⚠ 社團沒打開（{e}），請自己開：{group_url}")
        warn = "\n".join("⚠ " + m for m in msgs)
        show_large_message("PO 到公司社團",
                           ("貼文文字已經複製好了，社團和「分享版」資料夾也打開了：\n\n" if opened else
                            "貼文文字已經複製好了，「分享版」資料夾也打開了（社團請自己打開）：\n\n")
                           + "1. 在社團按「留個言吧」，按 Ctrl+V 貼上文字\n"
                           "2. 到「分享版」資料夾選簡報圖（PNG），拖進貼文框\n"
                           "3. 檢查沒問題，自己按「發佈」\n\n"
                           "（用電腦平常的瀏覽器開：臉書已經登入就直接進社團；沒登入時臉書會請你登入，"
                           "帳號密碼是你在臉書自己輸入，本程式不存）"
                           + (f"\n\n{warn}" if warn else ""))

    def ask_page(tags):
        """12-02 使用者：一次做了好幾種版面 → PO 社團要用哪一種，自己選"""
        names = {"A4直式": "A4 直式", "A4橫式": "A4 橫式", "16：9": "螢幕 16:9", "16比9": "螢幕 16:9"}
        colors = ["#1E3F8F", "#497DAD", "#55B092", "#B88E3E"]
        idx = show_large_choice("PO 到公司社團", "行銷簡報有好幾種版面，這次要 PO 哪一種的圖？",
                                [(names.get(t, t), colors[i % len(colors)]) for i, t in enumerate(tags)] +
                                [("取消", "#6B7280")])
        if idx is None:
            update_message("📣 PO 到公司社團：已取消")
            return
        threading.Thread(target=work, args=(tags[idx],), daemon=True).start()

    prog = {"w": None}                       # 12-14 使用者：做的時候要有進度畫面(以前只在訊息欄跳字)

    def p_open():
        try:
            import deal_ui as _dui
            prog["w"] = _dui.Progress(root, "📣 PO 到公司社團：準備中", "整理貼文文字和行銷簡報圖",
                                      foot="準備好會把文字放進剪貼簿、打開社團，這個視窗也會自己關掉")
            prog["w"].step("更新電子名片")
        except Exception:
            prog["w"] = None

    def p_step(t):
        if prog["w"]:
            prog["w"].step(t)

    def p_close():
        if prog["w"]:
            prog["w"].close()
            prog["w"] = None

    def work(page=None):
        root.after(0, p_open)
        try:
            _work(page)
        finally:
            root.after(0, p_close)

    def _work(page=None):
        text_path = pic_dir = None
        warns = []
        choose = []
        try:                                # 📇 12-03：先跟阿生地圖更新你的電子名片(貼文最後加名片網址)
            import my_card
            my_card.refresh()
        except Exception:
            pass
        root.after(0, lambda: p_step("整理貼文文字和簡報圖"))
        try:
            p = subprocess.Popen(args + (["--page", page] if page else []), cwd=internal, env=env,
                                 stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                                 creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
            for b in iter(p.stdout.readline, b""):
                t = b.decode("utf-8", "replace").strip().replace(" ⏎ ", "\n")   # fb_post/deck_share 多行訊息
                if t.startswith("CHOOSE:"):
                    choose = [x for x in t[7:].split("|") if x]
                elif t.startswith("TEXT:"):
                    text_path = t[5:]
                elif t.startswith("DIR:"):
                    pic_dir = t[4:]
                elif t.startswith("WARN:"):
                    warns.append(t[5:])
                    root.after(0, lambda m=t[5:]: update_message("⚠ " + m))
                elif t.startswith("FAIL:"):
                    root.after(0, lambda m=t[5:]: (update_message("❌ " + m.splitlines()[0]),
                                                   show_large_message("PO 到公司社團", m)))
                elif t.startswith("OK:"):
                    root.after(0, lambda m=t[3:]: update_message("✅ " + m))
                elif t:
                    root.after(0, lambda m=t: (update_message("📣 " + m), p_step(m.splitlines()[0])))
            p.wait(timeout=300)
        except Exception as e:
            root.after(0, lambda: update_message(f"❌ PO 到公司社團失敗：{e}"))
            return
        if choose and not page:
            root.after(0, lambda: ask_page(choose))
            return
        if text_path and pic_dir:
            root.after(0, lambda: done(text_path, pic_dir, warns))
    threading.Thread(target=work, daemon=True).start()


DECK_LAYOUTS = [("A4橫式", "A4 橫式"), ("16：9", "螢幕 16:9"), ("A4直式", "A4 直式")]   # (檔名字樣, 顯示名)


def _deck_layouts_made(folder):
    """這個案件做過哪幾種版面的個人版簡報(7.行銷簡報 裡檔名有 _A4橫式/_16：9/_A4直式)；回檔名字樣清單"""
    import glob
    deck = os.path.join(folder, "7.行銷簡報")
    files = []
    for d in [deck] + [os.path.join(deck, t) for t, _ in DECK_LAYOUTS]:
        files += [os.path.basename(f) for f in glob.glob(os.path.join(glob.escape(d), "*不動產行銷報告*.pptx"))]
    files = [b for b in files if not b.startswith("~$") and "-分享版" not in b and "-給" not in b]
    out = []
    for t, _ in DECK_LAYOUTS:
        alias = ("_16比9",) if t == "16：9" else ()
        if any(f"_{t}" in b or any(a in b for a in alias) for b in files):
            out.append(t)
    return out


def _ask_colleague(layouts=()):
    """👥 分享給同事：大字選同事(店別 → 勾同事，跟物件編輯器「承辦人」同一份通訊錄)。
    12-17 使用者：同一份要給好幾位 → 可以勾好幾位(換店別勾過的留著)，下面「已選」可改電話、可拿掉。
    12-17：勾兩位以上可選「做成一份，放這幾位」(mode＝"team")或每位各一份("each")。
    回 ([(姓名, 電話), …], [版面], mode)；取消回 None。
    layouts＝這個案件做過的版面(12-09 使用者：上面加一排選哪種版面)；空的就不顯示、全部都做"""
    import tkinter as tk
    from tkinter import ttk
    try:
        cd = data_editor._fallback_load_contacts_from_excel('通訊錄.xlsx') or {}
    except Exception as e:
        show_large_message("分享給同事", f"讀不到通訊錄：{e}")
        return None
    stores = [s for s in (cd.get("stores") or []) if (cd.get("contacts_by_store") or {}).get(s)]
    by = cd.get("contacts_by_store") or {}
    if not stores:
        show_large_message("分享給同事", "這台電腦還沒有通訊錄。\n請到物件編輯器「承辦人」下面按「🔄 更新通訊錄」下載一次。")
        return None
    cfg = load_config() or {}
    last = cfg.get("deck_share_last_store") or ""
    res = [None]
    dd = tk.Toplevel(root)
    dd.title("分享給同事")
    dd.transient(root)
    dd.configure(bg="#F1F4F8")
    try:                         # 12-09 使用者：彈窗別白白一片 → 色帶標題
        import deal_ui as _dui
        _dui.header(dd, "👥 分享給同事", "簡報裡你的姓名電話會換成同事的；可以勾好幾位，一次做好")
    except Exception:
        _dui = None
    d = tk.Frame(dd, bg="white", highlightthickness=1, highlightbackground="#9AA5B4")
    d.pack(fill="both", expand=True, padx=18, pady=16)
    F = ("Microsoft JhengHei", 16)
    FS = ("Microsoft JhengHei", 13)
    lay_vars = []
    if layouts:
        lc = tk.Frame(dd, bg="white", highlightthickness=1, highlightbackground="#9AA5B4")   # 放在選同事上面
        lc.pack(fill="x", padx=18, pady=(16, 0), before=d)
        d.pack_configure(pady=(10, 16))
        tk.Label(lc, text="要分享哪種版面？", font=F + ("bold",), bg="white", fg="#111827").pack(anchor="w", padx=24, pady=(14, 4))
        lf = tk.Frame(lc, bg="white")
        lf.pack(anchor="w", padx=24)
        last_lay = [t for t in (cfg.get("deck_share_layouts") or []) if t in layouts] or list(layouts)
        for t, nm in DECK_LAYOUTS:      # 三種都列(12-09 使用者：16:9 不要忘了)；這件還沒做的灰色不能勾
            have = t in layouts
            v = tk.BooleanVar(value=have and t in last_lay)
            if have:
                lay_vars.append((t, v))
            try:                 # 大勾選框(系統的太小，不好點)
                _dui.big_check(lf, v, enabled=have).pack(side="left", padx=(0, 6))
                lb = tk.Label(lf, text=nm if have else f"{nm}（還沒做）", font=F, bg="white",
                              fg="#111827" if have else "#6B7280", cursor="hand2" if have else "arrow")
                lb.pack(side="left", padx=(0, 22))
                if have:
                    lb.bind("<Button-1>", lambda e, v=v: v.set(not v.get()))
            except Exception:
                tk.Checkbutton(lf, text=nm, variable=v, font=F, bg="white", activebackground="white",
                               state="normal" if have else "disabled", cursor="hand2").pack(side="left", padx=(0, 14))
        tk.Label(lc, text="（灰色＝這件還沒做那種版面，要的話先到行銷簡報做）", font=("Microsoft JhengHei", 12),
                 fg="#374151", bg="white").pack(anchor="w", padx=24, pady=(2, 12))
    d.option_add("*TCombobox*Listbox.font", F)
    tk.Label(d, text="要分享給哪幾位同事？（可以勾好幾位，換店別勾過的會留著）", font=F + ("bold",), bg="white",
             fg="#111827", justify="left", wraplength=760).pack(anchor="w", padx=24, pady=(16, 8))
    top = tk.Frame(d, bg="white")
    top.pack(anchor="w", padx=24)
    tk.Label(top, text="店別", font=F, bg="white", fg="#111827").pack(side="left", padx=(0, 8))
    sv = tk.StringVar(value=last if last in stores else stores[0])
    sc = ttk.Combobox(top, textvariable=sv, values=stores, state="readonly", font=F, width=16)
    sc.pack(side="left")

    # 這家店的同事：三欄勾選，人多可以捲(一家店最多四十幾位)
    # 12-17 使用者：視窗拉寬，名單要跟著多排幾欄(以「方框＋人名」為一格重排)；拉高也多看幾列
    box = tk.Frame(d, bg="white", highlightthickness=1, highlightbackground="#9AA5B4")
    box.pack(fill="both", expand=True, padx=24, pady=(8, 4))
    cv = tk.Canvas(box, bg="white", highlightthickness=0, height=200, width=640)
    sb = tk.Scrollbar(box, orient="vertical", command=cv.yview)
    cv.configure(yscrollcommand=sb.set)
    sb.pack(side="right", fill="y")
    cv.pack(side="left", fill="both", expand=True)
    inner = tk.Frame(cv, bg="white")
    cv.create_window((0, 0), window=inner, anchor="nw")
    inner.bind("<Configure>", lambda e: cv.configure(scrollregion=cv.bbox("all")))
    name_cells = []

    def _reflow(cells, avail, padx):
        """cells 照可用寬度排成幾欄(一格＝方框＋人名，格寬取最寬那格)"""
        cells = [c for c in cells if c.winfo_exists()]
        if not cells:
            return
        cw = max(c.winfo_reqwidth() for c in cells) + padx
        cols = max(1, int(avail) // max(cw, 1))
        for k, c in enumerate(cells):
            r, col = divmod(k, cols)
            c.grid(row=r, column=col, sticky="w", padx=(10, padx - 10), pady=3)
    cv.bind("<Configure>", lambda e: _reflow(name_cells, e.width - 4, 24), add="+")

    def _wheel(e):
        try:
            cv.yview_scroll(int(-e.delta / 120), "units")
        except tk.TclError:
            pass
    cv.bind("<Enter>", lambda e: cv.bind_all("<MouseWheel>", _wheel))
    cv.bind("<Leave>", lambda e: cv.unbind_all("<MouseWheel>"))

    picked = {}                  # (店別, 姓名) → 電話 StringVar；照勾的順序
    row_vars = {}                # 目前畫面上這家店每位的勾選 BooleanVar

    sel_lbl = tk.Label(d, text="", font=FS + ("bold",), bg="white", fg="#111827", anchor="w", justify="left")
    sel_lbl.pack(fill="x", padx=24, pady=(6, 0))
    sel_box = tk.Frame(d, bg="white")
    sel_box.pack(fill="x", padx=24, pady=(2, 12))
    # 12-17 使用者：勾兩位以上時選「每位各一份」或「做成一份，放這幾位」(一個案子好幾位同事一起負責)
    mode = tk.StringVar(value="team" if cfg.get("deck_share_mode") == "team" else "each")
    MB = "#EAF2FC"               # 淡藍底、深字(12-17 使用者：別淡淡白白看不清)
    mode_box = tk.Frame(d, bg=MB, highlightthickness=2, highlightbackground="#6F96CC")
    tk.Label(mode_box, text="勾了好幾位，要怎麼做？", font=F + ("bold",), bg=MB, fg="#0D47A1").pack(
        anchor="w", padx=14, pady=(10, 4))
    mode_rows = []
    for val, txt in (("each", "每位各一份（每份只放他一個人的姓名電話）"),
                     ("team", "做成一份，放這幾位（照勾的順序，最多 3 位）")):
        # 12-17 使用者：選中的那個要明顯 → 一個選項一整條，選中的換深一點的底色＋粗框
        rw = tk.Frame(mode_box, bg="white", highlightthickness=2, highlightbackground="#C9D3E0", cursor="hand2")
        rw.pack(fill="x", padx=14, pady=(0, 12 if val == "team" else 6))
        try:                     # 大圓圈(系統的圓點太小看不到)
            rb = _dui.big_radio(rw, mode, val)
        except Exception:
            rb = tk.Radiobutton(rw, value=val, variable=mode, bg="white", activebackground="white")
        rb.pack(side="left", padx=(10, 8), pady=8)
        lb = tk.Label(rw, text=txt, font=FS + ("bold",), bg="white", fg="#111827", cursor="hand2")
        lb.pack(side="left", pady=8)
        for w_ in (rw, lb):
            w_.bind("<Button-1>", lambda e, v=val: mode.set(v))
        mode_rows.append((val, rw, rb, lb))

    def paint_mode(*_a):
        for val, rw, rb, lb in mode_rows:
            on = mode.get() == val
            bg = "#FFE9B3" if on else "white"          # 選中＝暖黃底＋橘粗框
            rw.configure(bg=bg, highlightbackground="#E08A00" if on else "#C9D3E0",
                         highlightthickness=3 if on else 2)
            lb.configure(bg=bg, fg="#7A3E00" if on else "#374151")
            try:
                rb.configure(bg=bg)
                rb._draw()
            except Exception:
                pass
    mode.trace_add("write", paint_mode)
    paint_mode()

    def draw_selected():
        for w in sel_box.winfo_children():
            w.destroy()
        if len(picked) >= 2:
            mode_box.pack(fill="x", padx=24, pady=(0, 12), after=sel_box)
        else:
            mode_box.pack_forget()
        if not picked:
            sel_lbl.config(text="還沒勾任何人")
            return
        sel_lbl.config(text=f"已選 {len(picked)} 位（電話可以改；按 ✕ 拿掉）：")
        cells = []
        for i, ((st, nm), pv) in enumerate(picked.items()):
            cell = tk.Frame(sel_box, bg="white")
            cells.append(cell)
            tk.Label(cell, text=nm, font=FS, bg="white", fg="#111827", width=6, anchor="w").pack(side="left")
            tk.Entry(cell, textvariable=pv, font=FS, width=12, relief="solid", bd=1, fg="#111827").pack(
                side="left", padx=(4, 4), ipady=2)
            if not pv.get().strip():
                tk.Label(cell, text="沒電話", font=("Microsoft JhengHei", 11), fg="#C62828", bg="white").pack(side="left")
            x = tk.Label(cell, text="✕", font=FS, fg="#C62828", bg="white", cursor="hand2")
            x.pack(side="left", padx=(2, 0))
            x.bind("<Button-1>", lambda e, k=(st, nm): unpick(k))
        sel_box.update_idletasks()
        _reflow(cells, max(sel_box.winfo_width(), 400), 28)
    sel_box.bind("<Configure>", lambda e: _reflow(list(sel_box.winfo_children()), e.width, 28), add="+")

    def unpick(k):
        picked.pop(k, None)
        if k[0] == sv.get() and k[1] in row_vars:
            row_vars[k[1]].set(False)
        draw_selected()

    def toggle(st, c, v):
        k = (st, c["name"])
        if v.get():
            picked.setdefault(k, tk.StringVar(value=c.get("phone", "") or ""))
        else:
            picked.pop(k, None)
        draw_selected()

    def fill_names(_=None):
        for w in inner.winfo_children():
            w.destroy()
        row_vars.clear()
        name_cells.clear()
        st = sv.get()
        for i, c in enumerate(by.get(st, [])):
            v = tk.BooleanVar(value=(st, c["name"]) in picked)
            row_vars[c["name"]] = v
            cell = tk.Frame(inner, bg="white")
            name_cells.append(cell)
            cmd = (lambda st=st, c=c, v=v: toggle(st, c, v))
            try:
                _dui.big_check(cell, v).pack(side="left", padx=(0, 6))
                v.trace_add("write", lambda *_a, cmd=cmd: cmd())
            except Exception:
                tk.Checkbutton(cell, variable=v, bg="white", activebackground="white", command=cmd).pack(side="left")
            lb = tk.Label(cell, text=c["name"], font=F, bg="white", fg="#111827", cursor="hand2", width=6, anchor="w")
            lb.pack(side="left")
            lb.bind("<Button-1>", lambda e, v=v: v.set(not v.get()))
        inner.update_idletasks()
        _reflow(name_cells, max(cv.winfo_width(), 640) - 4, 24)
        cv.yview_moveto(0)
    sc.bind("<<ComboboxSelected>>", fill_names)
    fill_names()
    draw_selected()

    def ok(_=None):
        if not picked:
            show_large_message("分享給同事", "請至少勾一位同事。")
            return
        lays = [t for t, v in lay_vars if v.get()]
        if lay_vars and not lays:
            show_large_message("分享給同事", "請至少勾一種版面。")
            return
        md = mode.get() if len(picked) >= 2 else "each"
        if md == "team" and len(picked) > 3:
            show_large_message("分享給同事", f"一份簡報最多放 3 位（版面只排得下 3 位），現在勾了 {len(picked)} 位。\n"
                                         "請拿掉幾位，或改選「每位各一份」。")
            return
        res[0] = ([(nm, pv.get().strip()) for (st, nm), pv in picked.items()], lays, md)
        try:
            c2 = load_config() or {}
            c2["deck_share_last_store"] = sv.get()
            if len(picked) >= 2:
                c2["deck_share_mode"] = md
            if lay_vars:
                c2["deck_share_layouts"] = lays
            save_config(c2, show_message=False)
        except Exception:
            pass
        cv.unbind_all("<MouseWheel>")
        dd.destroy()

    def cancel(_=None):
        cv.unbind_all("<MouseWheel>")
        dd.destroy()
    bf = tk.Frame(dd, bg="#F1F4F8")
    bf.pack(pady=(0, 16))
    tk.Button(bf, text="做給他們", font=F, bg="#4CAF50", fg="white", width=8, relief="flat", cursor="hand2",
              command=ok).pack(side="left", padx=10)
    tk.Button(bf, text="取消", font=F, bg="#9E9E9E", fg="white", width=8, relief="flat", cursor="hand2",
              command=cancel).pack(side="left", padx=10)
    dd.bind("<Return>", ok)
    dd.bind("<Escape>", cancel)
    dd.protocol("WM_DELETE_WINDOW", cancel)
    dd.update_idletasks()
    _place_left_of_main(dd)
    dd.grab_set()
    dd.wait_window()
    return res[0]


_deck_share_busy = [False]


def _share_summary(results):
    """做好好幾位的總結文字 → (訊息, 做成的 [(姓名, 資料夾)])；results＝[{name, dir, warns, fail}]"""
    ok = [(r["name"], r["dir"]) for r in results if r.get("dir")]
    bad = [r for r in results if not r.get("dir") and not r.get("skipped")]
    lines = []
    if ok:
        cnt = f"（{len(ok)} 位）" if len(ok) > 1 else ""      # 12-17 一份放好幾位＝只有一份，不寫「1 位」
        lines.append(f"給 {'、'.join(n for n, _ in ok)} 的行銷簡報做好了{cnt}，每位一個資料夾：")
        lines.append("PPT、PDF、每頁圖片都在裡面，用 LINE 傳 PDF（或圖片）給他們就可以了。")
    for r in results:
        for w in r.get("warns") or []:
            lines.append(f"⚠ {r['name']}：{w}")
    if bad:
        lines.append("")
        lines.append(f"沒做成 {len(bad)} 位：")
        for r in bad:
            lines.append(f"❌ {r['name']}：{(r.get('fail') or '沒做成').splitlines()[0]}")
    skipped = [r["name"] for r in results if r.get("skipped")]
    if skipped:
        lines.append(f"（第一位就沒做成，通常是簡報本身的問題，{'、'.join(skipped)} 先不做；處理好再按一次）")
    return "\n".join(lines), ok


def _cf_deck_share():
    """👥 行銷簡報分享給同事(2026-12-02)：選同事 → deck_share.py 複製個人版、把姓名電話換成同事的，
    存 7.行銷簡報\\分享給同事\\<姓名>\\(PPT、PDF、每頁圖)，做好打開那個資料夾。
    12-17：可以勾好幾位 → 一位一位接著做(PowerPoint 同時轉好幾份容易卡)，最後一個總結視窗"""
    import subprocess
    import threading
    case = _cf_case()
    if not case:
        show_large_message("分享給同事", "請先建立或選擇案件。")
        return
    if _deck_share_busy[0]:
        update_message("👥 上一份還在做，請稍等…")
        return
    ans = _ask_colleague(_deck_layouts_made(case["folder"]))
    if not ans:
        return
    people, lays, mode = ans
    if mode == "team" and len(people) > 1:      # 12-17：一份簡報放這幾位 → 只跑一次，把幾位一起給 deck_share
        people = [("、".join(p[0] for p in people), people)]
    import case_attach as CA
    from base_dir_helper import get_base_dir
    exe_dir, internal, py, env = CA._paths()
    n = len(people)
    names = "、".join(p[0] for p in people)
    update_message(f"👥 做給 {names} 的行銷簡報（換姓名電話、轉 PDF 和每頁圖，每位約半分鐘）…")
    _deck_share_busy[0] = True
    prog = {"w": None}               # 12-09 使用者：製作中要有好看一點的進度彈窗
    try:
        import deal_ui as _dui
        prog["w"] = _dui.Progress(root, "👥 分享給同事製作中",
                                  f"做給 {names} 的行銷簡報（{n} 位，約 {max(1, n // 2)} 分鐘）" if n > 1
                                  else f"做一份給 {names} 的行銷簡報（約半分鐘）",
                                  foot="做好會打開資料夾，這個視窗也會自己關掉")
    except Exception:
        prog["w"] = None

    def p_step(text):
        if prog["w"]:
            prog["w"].step(text)

    def p_close():
        if prog["w"]:
            prog["w"].close()
            prog["w"] = None

    def done(results):
        p_close()
        msg, ok = _share_summary(results)
        if not ok:
            # 只有一位(或第一位就失敗)：整段原因照原樣給(第二行常是「請先按…」)
            first = results[0] if results else {}
            sk = [r["name"] for r in results if r.get("skipped")]
            show_large_message("分享給同事", (first.get("fail") or msg)
                               + (f"\n\n（{'、'.join(sk)} 先不做，處理好再按一次）" if sk else ""))
            return
        if len(ok) == 1:
            nm, out_dir = ok[0]
            try:
                os.startfile(out_dir)
            except Exception:
                pass
            msg = msg.replace("每位一個資料夾：", "資料夾已經打開：")
            if "、" not in nm:                  # 一份放好幾位(12-17)名字有「、」，還是「給他們」
                msg = msg.replace("給他們", "給他")
            btns = [(f"📂 打開 {nm} 的資料夾", "#1565C0", "open")]
            dirs = {"open": out_dir}
        else:
            parent = os.path.dirname(ok[0][1])
            try:
                os.startfile(parent)
            except Exception:
                pass
            msg = msg.replace("每位一個資料夾：", "每位一個資料夾，上一層已經打開：")
            btns = [(f"📂 {nm}", "#1565C0", f"o{i}") for i, (nm, _) in enumerate(ok)]
            btns.append(("📂 全部（分享給同事）", "#0D47A1", "all"))
            dirs = {f"o{i}": dd for i, (_, dd) in enumerate(ok)}
            dirs["all"] = parent
        # 12-09 使用者：加一顆「打開資料夾」(資料夾視窗被蓋住、或關掉了還要再找)
        while True:
            pick = _big_dialog("分享給同事", msg, btns + [("確定", "#4CAF50", None)], enter=None, escape=None)
            if not pick:
                break
            try:
                os.startfile(dirs[pick])
            except Exception as e:
                update_message(f"❌ 打不開資料夾：{e}")

    def run_one(i, who):
        name, phone = who
        team = phone if isinstance(phone, list) else [(name, phone)]     # 一份放好幾位：phone 位置放的是名單
        args = [py, "-u", os.path.join(internal, "deck_share.py"), case["folder"]]
        for nm_, ph_ in team:
            args += ["--name", nm_, "--phone", ph_]
        args += ["--base-dir", get_base_dir()]
        if lays:
            args += ["--layouts", ",".join(lays)]      # 12-09：只做勾選的版面
        tag = f"第 {i + 1}/{n} 位：{name}" if n > 1 else name
        root.after(0, lambda: p_step(f"{tag}：把簡報裡的姓名電話換成 {name}"))
        r = {"name": name, "dir": None, "warns": [], "fail": ""}
        try:
            p = subprocess.Popen(args, cwd=internal, env=env, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                                 creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
            for b in iter(p.stdout.readline, b""):
                t = b.decode("utf-8", "replace").strip().replace(" ⏎ ", "\n")   # fb_post/deck_share 多行訊息
                if t.startswith("DIR:"):
                    r["dir"] = t[4:]
                elif t.startswith("WARN:"):
                    r["warns"].append(t[5:])
                    root.after(0, lambda m=t[5:]: update_message(f"⚠ {name}：" + m))
                elif t.startswith("FAIL:"):
                    r["fail"] = (r["fail"] + "\n" if r["fail"] else "") + t[5:]
                    root.after(0, lambda m=t[5:]: update_message(f"❌ {name}：" + m.splitlines()[0]))
                elif t.startswith("OK:"):
                    root.after(0, lambda m=t[3:]: update_message("✅ " + m))
                elif t:
                    root.after(0, lambda m=t: update_message("👥 " + m))
                    if t.startswith("已把 "):
                        root.after(0, lambda: p_step(f"{tag}：轉成 PDF 和每頁圖片（要等一下）"))
            p.wait(timeout=600)
        except Exception as e:
            r["fail"] = r["fail"] or f"分享給同事失敗：{e}"
            root.after(0, lambda: update_message(f"❌ {name}：分享給同事失敗：{e}"))
        return r

    def work():
        results = []
        try:
            for i, who in enumerate(people):
                r = run_one(i, who)
                results.append(r)
                if i == 0 and not r["dir"] and n > 1:     # 第一位就失敗＝簡報本身的問題(沒個人版、沒承辦人…)，後面不用試
                    results += [{"name": w[0], "dir": None, "warns": [], "fail": "先不做", "skipped": True}
                                for w in people[1:]]
                    break
        finally:
            _deck_share_busy[0] = False
            root.after(0, lambda: (done(results), _cf_refresh()))
    threading.Thread(target=work, daemon=True).start()


# 動作 → 舊版同一顆按鈕(會跑子程式的，跟按舊版按鈕完全一樣) 或函式
_CF_BTN = {
    "epaper": hinet_button, "telereport": qpt_hinet_button,
    "struct_e": structured_transcript_button, "struct_t": telereport_structured_button,
    "tax_fin": finance_button, "tax_kh": kaohsiung_tax_button,
    "land_manual": land_manual_button, "land_old": land_auto_old_button, "land_new": land_auto_new_button,
    "lic_kh": building_license_kh_button, "lic_pt": building_license_pt_button, "lic_tn": building_license_tn_button,
    "nlsc": land_use_nlscmaps_button, "urbangis": land_use_urbangis_button, "luz": land_use_luz_button,
    "tcdmap": start_land_partition_button, "gbmap": start_important_facility_button,
    "geology": start_mapping_button, "v523": start_V523_button,
    "price_moi": interior_button, "price_104": price104_button,
}
_CF_FN = {
    "import": lambda: _cf_import(),
    "lm_view": lambda: _cf_map("lm_view"), "lm_near": lambda: _cf_map("lm_near"), "lm_avm": lambda: _cf_map("lm_avm"),
    "query_run": lambda: _cf_open_attach(lambda w: w._start()),
    "query_list": lambda: _cf_open_attach(),
    "query_stop": lambda: _cf_attach_stop(),
    "struct": lambda: _offer_structuring("把謄本轉成資料（面積、持分、前次移轉現值…）"),
    "cadastral": launch_cadastral_map_tool,
    # 單項工具(不用先建案件)：工具箱、第 1 步卡片、開始面板都接這幾個
    "solo_cadastral": launch_cadastral_map_tool,
    "solo_struct": lambda: solo_structuring(),
    "solo_tax": lambda: solo_tax("fin"),
    "solo_tax_kh": lambda: solo_tax("kh"),
    "solo_fetch": lambda: solo_fetch(),
    "editor": lambda: data_editor.open_data_editor(),
    "doc_survey": lambda: _cf_editor_then("📝 物件編輯器已打開：填好後按下方「生成物件調查表」"),
    "doc_deck": lambda: data_editor.open_marketing_deck(),
    "doc_perf": lambda: data_editor.open_perf_report(),
    "doc_rent": lambda: data_editor.open_rent_report(),
    "post591": _cf_post591,
    "fbpost": _cf_fbpost,
    "deck_share": _cf_deck_share,
    "merge": lambda: _cf_open_attach(lambda w: w._merge()),
    "owner_pack": lambda: (update_message("📑 給屋主的行情資料：目前先用合併列印，勾 3.行情 和要給屋主看的基本資料"),
                           _cf_open_attach(lambda w: w._merge())),
    "folder": open_work_folder,
    "folder_photo": _cf_open_photos,
    "quick": lambda: show_quick_intro(force=True),
    "quick_new": lambda: show_quick_intro(force=True, intent="new"),
    "load_case": lambda: utility_load_data_button.invoke(), "read_json": lambda: read_json_button.invoke(),
    "import_arc": lambda: utility_import_archive_button.invoke(),
    "export_arc": lambda: utility_export_archive_button.invoke(),
    "export": lambda: (data_editor.export_archive(), _cf_refresh(force=True)),
    "export_new": lambda: (data_editor.export_archive(force_reset=True), _cf_refresh(force=True)),
    "export_push": lambda: _cf_export_sync("push"),
    "export_pull": lambda: _cf_export_sync("pull"),
    "export_open": lambda: _cf_export_open(),
    "cred": lambda: utility_credential_button.invoke(), "zoom": lambda: utility_zoom_button.invoke(),
    "list_toggle": lambda: _cf_list_toggle(),
    "login": _cf_login, "account": _cf_account,
    "toolbox": lambda: _cf_toolbox(),
    "start_card": lambda: show_start_card(),
    "tips": lambda: _show_all_tips(),
    "classic_ui": lambda: _cf_switch(False),
    "refresh": lambda: _cf_refresh(force=True),
}


def _cf_action(key):
    if key.startswith("say:"):              # 灰色(還不能用)的按鈕：只用大字說明為什麼，不執行
        show_large_message("還不能用", key[4:])
        return
    if key.startswith(("run_ok:", "pending_ok:")):   # 12-10「不用提醒了」「已經領了」
        try:
            import step_log
            if key.startswith("run_ok:"):
                step_log.dismiss_run((_cf_case() or {}).get("folder"), key.split(":", 1)[1])
            else:
                step_log.dismiss_pending(BASE_DIR, key.split(":", 1)[1])
            update_message("好，這個提醒不會再出現了。")
        except Exception as e:
            update_message(f"[提醒] 清除失敗：{e}")
        root.after(100, lambda: _cf_refresh(force=True))
        return
    if key not in ("quick", "quick_new"):   # 新版大按鈕沒經過 ON_PRESS：一樣要收掉萬用查詢面板與箭頭
        _close_quick_panel()
    if key in ("trans_epaper", "trans_telereport"):   # 第 2 步「調閱謄本」的按鈕(含歡迎回來彈窗的大按鈕)
        if not _trans_gate(key[len("trans_"):]):
            root.after(800, lambda: _cf_refresh(force=True))
            return
        key = key[len("trans_"):]
    btn = _CF_BTN.get(key)
    if btn is not None:
        if is_running and btn is not current_running_button:
            run = (current_running_button.cget("text").replace("關閉 ", "") if current_running_button else "另一個功能")
            show_large_message("請稍等", f"「{run}」還在執行中。\n請先把它做完或關掉（舊版按鈕上的「關閉」），再開下一個。")
            return
        btn.invoke()
    elif key in _CF_FN:
        try:
            _CF_FN[key]()
        except Exception as e:
            update_message(f"[新版介面] {key} 失敗：{e}")
    root.after(800, lambda: _cf_refresh(force=True))


_run_rec = None            # 正在跑、要記步驟紀錄的 (案件資料夾, key)
_steplog_closing = False   # 主程式正在關 → 不記結束(留著「沒跑完」)
# 舊版按鈕 → 步驟紀錄的 key；調謄本不記(常常領完件才按關閉，改用 step_log 的「待領件」判斷才準)
_STEPLOG_KEY = {"struct_e": "struct", "struct_t": "struct", "tax_fin": "tax", "tax_kh": "tax",
                "epaper": None, "telereport": None}


def _steplog_start(button, key=None, title=None):
    """12-10 步驟開始跑：記在案件的 4.其他相關/步驟紀錄.json"""
    global _run_rec
    _run_rec = None
    try:
        if key is None:
            k = next((k for k, b in _CF_BTN.items() if b is button), None)
            if not k:
                return
            key = _STEPLOG_KEY.get(k, "query")     # 其他都是附件查詢的項目
            if not key:
                return
            title = (button.cget("text") or "").replace("關閉 ", "").strip()
            if key == "query":
                title = f"附件查詢（{title}）"
        folder = _current_case_folder()[0]
        if not folder or not os.path.isdir(folder):
            return
        import step_log
        if step_log.start_run(folder, key, title):
            _run_rec = (folder, key)
    except Exception:
        pass


def _steplog_end(result):
    global _run_rec
    rec, _run_rec = _run_rec, None
    if not rec or _steplog_closing:
        return
    try:
        import step_log
        step_log.end_run(rec[0], rec[1], result)
    except Exception:
        pass


# 步驟紀錄的 key → 進度表哪一格(看那格做好了沒、提醒標在哪格)
_STEPLOG_STEP = {"struct": "struct", "tax": "tax", "query": "query", "deck": "editor"}


def _cf_reminders(case, steps):
    """12-10 回到案件：上次沒做完的步驟、付了錢還沒領的謄本 → 標在那一格＋訊息欄說一次"""
    try:
        import step_log
    except Exception:
        return []
    done = {s["key"] for s in steps if s.get("state") == "done"}
    done_keys = [k for k, st in _STEPLOG_STEP.items() if st in done]
    lines = []
    by_key = {s["key"]: s for s in steps}
    for u in step_log.unfinished(case["folder"], done_keys):
        s = by_key.get(_STEPLOG_STEP.get(u["key"], u["key"]))
        txt = step_log.run_text(u)
        lines.append(txt + "，要接著做或重做嗎？")
        if s is not None:
            s["detail"] = "⏸ 上次沒做完・" + (s.get("detail") or "")
            if s.get("state") in ("skip", "opt"):
                s["state"] = "todo"
            s["actions"] = list(s.get("actions") or []) + [
                ("不用提醒了", f"run_ok:{u['key']}", False, "這一步不用再做／已經處理好了，就不再提醒。")]
    for e in step_log.pending_for_case(BASE_DIR, case):
        lines.append(step_log.pending_text(e))
        s = by_key.get("trans")
        if s is not None:
            s["detail"] = ("💰 還沒領：" + "、".join(e.get("left", [])) + "・"
                           + (s.get("detail") or ""))
            if s.get("state") != "run":
                s["state"] = "todo"
            s["actions"] = [("去領件", "epaper", True, "打開電子謄本，選「領件」。"),
                            ("已經領了", f"pending_ok:{e['id']}", False, "已經用別的方式領了，或不用了，就不再提醒。")] + \
                [a for a in (s.get("actions") or []) if a[1] not in ("epaper", "trans_epaper")]
    return lines


def _cf_say_reminders(case, lines, steps=(), skipped=()):
    """每個案件載入時說一次(換案件回來會再說)。
    12-10 使用者：按「接著做這件」回來，要告訴我上次做到哪、下一步做什麼(不只「上次沒做完」的紀錄)"""
    if not _cfw.get("started"):            # 12-10 開程式時開始面板還沒選 → 先不說(選好「接著做」才說，不然彈窗躲在面板後面)
        return
    if _cfw.get("remind_said") == case["folder"]:
        return
    _cfw["remind_said"] = case["folder"]
    if lines:
        update_message("[上次沒做完] " + "\n".join(lines))
    main = [x for x in steps if x.get("state") != "extra"]
    # 跟大卡片同一套判斷(case_flow.Guide.show)：「next」也算還沒做 → 不然彈窗說第 7 步、卡片是第 6 步
    todo = [x for x in main if x.get("state") in ("todo", "next", "run", "wait") and x["key"] not in skipped]
    done_n = sum(1 for x in main if x.get("state") == "done")
    f = _cfw.get("flow")
    if not todo:
        if main:
            update_message(f"👉 {case.get('title', '')} 的步驟都做好了（{done_n}/{len(main)}）。")
        if lines:
            root.after(500, lambda: _cf_popup("歡迎回來！", "", "", lines))
        return
    nxt = todo[0]
    if done_n <= 1 and not lines:          # 剛建好的新案件(只有「建立案件」打勾)：不是「回來」，不跳彈窗(建好會另外問謄本調了沒)
        return
    det = (nxt.get("detail") or "").strip()
    text = (f"歡迎回來！上次做到第 {main.index(nxt) + 1} 步「{nxt['title']}」" + (f"（{det}）" if det else "")
            + "。要開始就按下面的大按鈕；想先做別的，點清單裡那一步。")
    update_message("👉 " + text)
    if f is not None:
        f.note = f"歡迎回來！上次做到第 {main.index(nxt) + 1} 步「{nxt['title']}」"   # 阿生在大卡片上說(綠字)
    # 12-10 使用者：要彈窗(配色跟開始面板一樣)
    root.after(500, lambda: _cf_popup(
        "歡迎回來！", f"上次做到：第 {main.index(nxt) + 1} 步 {nxt['title']}",
        (det + "\n" if det else "") + f"（已做好{done_n}/{len(main)}步）想先做別的，按「等一下再做」再點清單裡那一步。",
        lines, _cf_step_go(nxt)))


def _startup_pending_check():
    """12-10 主程式一開：掃所有案件有沒有付了錢還沒領的電子謄本(就算沒點進那個案件也不會漏掉)"""
    try:
        import step_log
        pend = step_log.pending_list(BASE_DIR)
    except Exception:
        return
    if not pend:
        return
    update_message(f"[💰 待領件] 有 {len(pend)} 筆電子謄本付了錢還沒領：")
    for e in pend:
        update_message("　" + step_log.pending_text(e))
    hot = [e for e in pend if step_log.urgent(e)]
    if hot:
        show_large_message("💰 謄本快過領件期限",
                           "\n\n".join(step_log.pending_text(e) for e in hot)
                           + "\n\n官網只保留一週（含申請當天），過了要重新申請、再付一次錢。\n"
                             "請打開「調謄本 → 電子謄本」選「領件」。")


def _cf_tool_busy(script_name, busy):
    """12-03 使用者：做行銷簡報時「全部步驟」收起來，訊息區才看得到比較多行(知道它在跑)；做完再展開回原狀(不改記住的設定)"""
    # 12-10 物件編輯器開的子程式(簡報、業績分配表、申報書)還開著 → 下一步的彈窗先不跳(_cf_quiet)
    tb = _cfw.setdefault("case_tools", set())
    (tb.add if busy else tb.discard)(script_name)
    if script_name != "marketing_deck.py":
        return
    # 12-10 步驟紀錄：做簡報做到一半關掉程式 → 回到案件提醒(簡報是編輯器自己開的，不跟舊版按鈕共用 _run_rec)
    try:
        import step_log
        folder = _current_case_folder()[0]
        if busy:
            if folder and os.path.isdir(folder) and step_log.start_run(folder, "deck", "製作行銷簡報"):
                _cfw["deck_rec"] = folder
        else:
            folder = _cfw.pop("deck_rec", None)
            if folder and not _steplog_closing:
                step_log.end_run(folder, "deck", "ok")
    except Exception:
        pass
    f = _cfw.get("flow")
    if not f:
        return
    try:
        if busy:
            _cfw["list_was_open"] = _cfw.get("list_was_open") or f.list_open
            if f.list_open:
                f.list_open = False
                f._redraw()
        elif _cfw.pop("list_was_open", False) and not f.list_open:
            f.list_open = True
            f._redraw()
    except Exception:
        pass


def _cf_list_toggle():
    f = _cfw["flow"]
    f.list_open = not f.list_open
    _ui_pref("list_open", f.list_open)
    f._redraw()


def _cf_toolbox():
    import case_flow as CF
    CF.open_toolbox(root, _cf_action, root.winfo_rootx() + M.px(40), root.winfo_rooty() + M.px(120), account=_cfw["acct"])


# ===================== 開始面板(今天要做哪一件？)＋功能提示 =====================
def _after_start_card(fn):
    """開始面板、功能提示開著 → 都看完再做(更新通知不要疊在它們上面)"""
    try:
        import start_card
        import feature_tips
        start_card.when_closed(lambda: feature_tips.when_closed(fn))
    except Exception:
        fn()


def _start_progress(folder, data_json):
    """開始面板用：這個案件做到第幾步(新版介面的進度算法)"""
    import case_flow as CF
    try:
        with open(data_json, encoding="utf-8") as f:
            d0 = json.load(f)[0]
    except Exception:
        return ""
    try:
        with open(os.path.join(folder, "4.其他相關", "case_stage.json"), encoding="utf-8") as f:
            st = json.load(f)
    except Exception:
        st = {}
    oth = os.path.join(folder, "4.其他相關")
    has_trans = any(n.startswith(("trans_", "transcript_data_")) and n.endswith(".json")
                    for n in (os.listdir(oth) if os.path.isdir(oth) else []))
    case = dict(city=d0.get("city", ""), area=d0.get("area", ""), section=d0.get("section", ""),
                lot=str(d0.get("lot_number", "")), folder=folder, door=d0.get("door", "") or "", deal="",
                title=os.path.basename(folder), struct_ok=has_trans, struct_why="" if has_trans else "還沒做謄本結構化")
    steps = CF.scan(case, st.get("stage", "委託"), account=_cfw["acct"])
    return CF.progress_text(steps, st.get("skip", []))


def _start_continue():
    _cf_blank_off()
    folder, name = _current_case_folder()
    if folder and os.path.isdir(folder):
        update_message(f"📂 接著做：{name}")
    _cfw["started"] = True             # 12-10 開始面板選好了 → 這時才說做到哪(彈窗)
    _cfw["remind_said"] = None
    _cf_refresh(force=True)


def _start_switch(data_json):
    if is_running:
        show_large_message("請稍等", "目前有功能正在執行，等它結束再切換案件。")
        return
    if _load_case_data_json(data_json, show_dialog=False):
        _cf_blank_off()
        _, name = _current_case_folder()
        update_message(f"📂 已切到案件：{name}")
        _cfw["started"] = True
        _cfw["remind_said"] = None
        _cf_refresh(force=True)


def show_start_card():
    try:
        import start_card
    except Exception as e:
        update_message(f"[開始面板] 無法顯示：{e}")
        return
    folder, name = _current_case_folder()
    cur = dict(name=name, folder=folder) if folder and os.path.isdir(folder) else None
    _close_quick_panel()
    start_card.show(root, PROGRAM_DIR, current=cur, progress_fn=_start_progress,
                    on_continue=_start_continue, on_switch=_start_switch,
                    on_new=lambda: show_quick_intro(force=True, intent="new"), on_browse=load_data_json_from_folder,
                    on_cancel=_start_cancel, on_tool=_start_tool, tools=_solo_tool_list())


def _solo_tool_list():
    import case_flow as CF
    return CF.SOLO_TOOLS


def _start_tool(key):
    """開始面板選「只用工具」：不切換案件，直接開那個工具。
    11-17：開始面板一關，功能提示(最上層)同時跳出來蓋住「要轉哪一種謄本？」→ 工具的對話框問完前先擋住提示"""
    _cfw["tips_hold"] = True
    _cfw["from_start"] = True           # 12-08 工具裡按取消 → 回開始面板(不然面板不見了、主程式沒反應)
    # 12-21 使用者：選「我手上已經有謄本」→ 結構化程式還在開，就跳上一件的「歡迎回來！第 2 步 ▶ 電子謄本」。
    #   面板關掉後 _cf_start_done 會把上一件當成要接著做的 → 選工具不是回到上一件：記成已經說過、開始面板這輪算選好了
    _cfw["started"] = True
    try:
        _cfw["remind_said"] = _current_case_folder()[0]
    except Exception:
        pass
    try:
        _cf_blank_off()
        _cf_refresh(force=True)
        _cf_action(key)
    finally:
        _cfw["tips_hold"] = False
        _cfw["from_start"] = False


def _start_cancel():
    """開始面板按 ✕／Esc：不切換，留在上次的案件(沒有就停在「第 1 步 建立案件」)，訊息框告訴他之後怎麼換"""
    folder, name = _current_case_folder()
    if folder and os.path.isdir(folder):
        update_message(f"📂 先停在上次的案件：{name}（要換案件：按「🔍 新案件」，或「🧰 其他功能」→ 開始面板）")
    else:
        update_message("還沒選案件：在最下面輸入框打地址或地號建立新案件，或按「🧰 其他功能」→ 開始面板")
    _cf_refresh(force=True)


def _tip_target(name):
    f = _cfw.get("flow")
    if not _cfw.get("on") or f is None:
        return None
    return {"doc_items": getattr(f, "items_row", None), "toolbox": getattr(f, "tools_btn", None),
            "stage_ask": getattr(f, "stage_box", None)}.get(name)


def _show_new_tips(startup=True):
    """用到才講：開始面板選完跳一次(startup)，之後畫面每次更新再看有沒有剛出現的新功能"""
    try:
        import start_card
        import feature_tips
        if start_card.is_open() or not _cfw.get("on"):
            return
        # 工具的對話框還開著(選謄本種類、選檔)或程式在跑 → 提示會蓋住它們；開始面板那一輪晚點再試，不要搶
        busy = is_running or _cfw.get("tips_hold") or root.grab_current() is not None
        if busy:
            if startup:
                root.after(3000, lambda: _show_new_tips(startup=True))
            return
        if not startup and not _cfw.get("tips_boot"):
            return                              # 開始面板那一輪還沒跑，先別搶
        _cfw["tips_boot"] = True
        feature_tips.show_ready(root, PROGRAM_DIR, VERSION, _tip_target, startup=startup)
    except Exception as e:
        print(f"[功能提示] {e}")


def _show_all_tips():
    import feature_tips
    feature_tips.show_all(root, PROGRAM_DIR, _tip_target)


def _classic_startup():
    root.after(100, show_startup_reminder)
    root.after(1000, show_quick_intro)  # 🆕 萬用查詢欄新功能介紹(勾「不再顯示」後就不跳)


def _announce_new_ui():
    """更新後第一次開(舊版畫面)：介紹新版介面，可以馬上試，也可以先用舊版；只講一次"""
    import deal_ui
    _ui_pref("new_ui_told", VERSION)
    try_it = deal_ui.message(
        root, "有新的介面可以試用",
        "✨ 有新的介面可以試用了！\n\n"
        "新版照辦案子的順序一步一步帶你做：最上面直接告訴你「下一步」要做什麼，按大按鈕就好。\n"
        "原本的功能全部都還在。\n\n"
        "新版、舊版隨時可以切換：\n"
        "　• 右上角的 ✨ 按鈕：按一下就換\n"
        "　• 新版裡「🧰 其他功能」最下面，也可以切回舊版",
        kind="ask", ok="✨ 試用新版", cancel="先用舊版")
    if try_it:
        _cf_switch(True, announce=False)
        update_message("✨ 已切到新版介面（右上 ✨，或「🧰 其他功能」最下面，可以切回舊版）")
        _startup_guide()
    else:
        update_message("先用舊版介面。想試新版：按右上角的 ✨")
        _classic_startup()


def _startup_guide():
    """啟動時(新版介面)：開始面板 → 新功能提示；開始面板設成不問就直接接著上次的案件"""
    import start_card
    if start_card.disabled(PROGRAM_DIR):
        _start_continue()
    else:
        show_start_card()
    start_card.when_closed(_show_new_tips)      # 排在更新通知前面；提示看完更新通知才跳
    start_card.when_closed(_cf_start_done)      # 12-10 開始面板關了(✕、建新案件…)才說做到哪


def _cf_start_done():
    """開始面板用 ✕ 或其他方式關掉(沒按「接著做」)→ 現在可以說做到哪了"""
    if _cfw.get("started"):
        return
    _cfw["started"] = True
    _cfw["remind_said"] = None
    root.after(300, lambda: _cf_refresh(force=True))


def _cf_import():
    case = _cf_case()
    if not case:
        show_large_message("整理資料夾", "請先建立案件，再把自己的資料夾整理進來。")
        return
    src = filedialog.askdirectory(title="選要整理的資料夾（裡面的檔案會複製到目前案件，原檔不動）")
    if not src:
        return
    import case_attach
    import case_import_ui
    update_message(f"📥 阿生在看「{os.path.basename(src)}」裡的檔案…（檔案多要等一下）")

    def work(say):
        # 讀 PDF 內容要 PyMuPDF(只裝在 python_embedded)，所以另開子程式判斷，結果寫成暫存 JSON
        import tempfile
        _exe, internal, py, env = case_attach._paths()
        out = os.path.join(tempfile.gettempdir(), f"case_import_{os.getpid()}.json")
        say("打開資料夾，數一數有幾個檔案")
        p = subprocess.Popen([py, "-u", os.path.join(internal, "case_import.py"), src, out, "--no-ocr"], cwd=internal,
                             env=env, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, creationflags=0x08000000)
        last = 0
        for b in iter(p.stdout.readline, b""):
            t = b.decode("utf-8", "replace").strip()
            m = re.match(r"__PROGRESS__ (\d+)/(\d+)", t)
            if m:
                say(f"看第 {m.group(1)} 個檔案", int(m.group(2)))   # 12-14：進度視窗逐個顯示
                if int(m.group(1)) - last >= 20 or m.group(1) == m.group(2):
                    last = int(m.group(1))
                    root.after(0, lambda t=f"📥 已看 {m.group(1)}/{m.group(2)} 個檔案": update_message(t))
        p.wait(timeout=1800)
        with open(out, encoding="utf-8") as f:
            res = json.load(f)
        os.remove(out)
        return res

    def opened(res, err):
        if err is not None:
            update_message(f"[整理資料夾] 讀取失敗：{err}")
            return

        def go(files, move):                 # 12-14：檔案多會卡 → 背景複製＋進度視窗
            def copy_work(say):
                return case_import_ui.copy_into(files, case["folder"], move=move,
                                                on_file=lambda i, tot, r: say(f"{'搬' if move else '複製'} {r}", tot))

            def finish(res, err):
                n, errs = res if res else (0, [str(err)])
                update_message(f"📥 已整理 {n} 個檔案到「{case['title']}」" + (f"（{len(errs)} 個失敗）" if errs else ""))
                if errs:
                    show_large_message("整理資料夾", "有些檔案沒有放進去：\n" + "\n".join(errs[:8]))
                _cf_refresh(force=True)
            import deal_ui
            update_message(f"📥 正在把檔案整理到「{case['title']}」…")
            deal_ui.run_bg(root, "📥 整理資料夾中", f"放進案件「{case['title']}」", copy_work, finish)
        case_import_ui.open_preview(root, src, res, case["title"], on_go=go)
    import deal_ui
    deal_ui.run_bg(root, "📥 整理資料夾：看檔案中", f"「{os.path.basename(src)}」（檔案多要等一下）", work, opened,
                   foot="看完會跳出預覽，讓你確認要放到哪裡")


def _cf_refresh(force=False):
    """看案件資料夾重算進度；有變才重畫(不然滑鼠說明一直被洗掉)"""
    f = _cfw["flow"]
    if not _cfw["on"] or f is None:
        return
    try:
        busy = None
        if is_running and current_running_button is not None:
            busy = current_running_button.cget("text").replace("關閉 ", "")
        case = _cf_case()
        if not case:
            blank = _cfw.get("blank") is not None
            sig = ("empty", bool(_cfw["acct"]), busy, blank)
            if force or sig != _cfw["sig"]:
                _cfw["sig"] = sig
                f.busy = busy
                f.show_empty("先建立案件：在最下面輸入框打地址、門牌或「地段 地號」按 Enter～",
                             "📋 打開查詢選單建立新案件" if blank else "📋 打開查詢選單建立案件",
                             lambda: show_quick_intro(force=True, intent="new") if blank else open_quick_panel(),
                             account=_cfw["acct"])
            return
        _cf_zone_check(case)
        import case_flow as CF
        st = _cf_state(case)
        stage = st["stage"]
        try:                                                     # 12-16 附件縮小在背景查 → 卡片顯示進度
            import case_attach as _CA
            _att_run = _CA.running_info()
        except Exception:
            _att_run = None
        steps = CF.scan(case, stage, running=_att_run, account=_cfw["acct"])
        _cf_say_reminders(case, _cf_reminders(case, steps), steps, st["skip"])   # 12-10 上次沒做完／付了錢還沒領／做到哪
        _cf_advance(case, steps, stage)                          # 12-10 做完一步 → 帶到下一步
        if _cf_back_after_tool(steps, st["skip"]):               # 12-10 工具關了 → 卡片回到真正的下一步
            force = True
        # 12-24 使用者：附件縮小在背景查時主程式每一、二秒閃一下 → 查詢中那行進度(幾項/還剩約幾秒)不算進 sig，
        #   只有它變了就原地改字(f.update_detail)，不整張重畫
        live = {s["key"]: s.get("detail", "") for s in steps if s.get("state") in ("run", "wait")}
        sig_steps = [dict(s, detail="") if s["key"] in live else s for s in steps]
        sig = (case["folder"], stage, st["stage_set"], busy, repr(_cfw["acct"]), repr(sig_steps), tuple(st["skip"]))
        if not force and sig == _cfw["sig"] and live:
            for k, d in live.items():
                f.update_detail(steps, k, d)
            return
        if force or sig != _cfw["sig"]:
            if _cfw["sig"] and _cfw["sig"][0] != case["folder"]:
                f._prev_done, f.pick = None, None            # 換了案件：不要說「剛做好」
            _cfw["sig"] = sig
            f.busy = busy
            f.stage_unset = not st["stage_set"]
            f.show(steps, stage, _cfw["acct"], st["skip"])
    except Exception as e:
        print(f"[新版介面] 更新失敗：{e}")


def _cf_zone_check(case):
    """12-10 ⚠ 分區待確認：案件一出現(建好/載入)就在背景問一次高雄核發系統預查(免費、7 天內記住)，
    跨分區、界線未分割 → 訊息欄紅字提醒(物件編輯器也不會自動帶入圖資分區)"""
    folder = case.get("folder") or ""
    if not folder or folder in _cfw.setdefault("zone_checked", set()):
        return
    _cfw["zone_checked"].add(folder)

    def run():
        try:
            import zone_check as ZC
            pend = ZC.check(folder, ZC.read_records(os.path.dirname(get_data_json_path())))
        except Exception:
            return
        if pend:
            root.after(0, lambda: update_message("[⚠ 分區待確認] " + ZC.warn_text(pend).replace("\n", "")))
    threading.Thread(target=run, daemon=True).start()


def _cf_open_list_on_close():
    """12-09 使用者：步驟清單收起來時，關掉子程式的視窗(例：左邊的物件編輯器)→ 自動展開，才知道下一步/改做別的"""
    f = _cfw.get("flow")
    if not _cfw["on"] or f is None:
        return
    try:
        n = sum(1 for w in root.winfo_children() if isinstance(w, tk.Toplevel) and w.winfo_viewable())
    except tk.TclError:
        return
    prev, _cfw["n_tops"] = _cfw.get("n_tops"), n
    if prev is not None and n < prev and not f.list_open and not f.busy:
        f.list_open = True
        f._redraw()


def _cf_tick():
    _cf_open_list_on_close()
    _cf_refresh()
    _cf_attach_guide_later()
    _show_new_tips(startup=False)        # 剛出現在畫面上的新功能(例如第一次走到第 8 步)才提示
    root.after(2500, _cf_tick)


def _cf_switch(on, announce=True):
    """切換新版/舊版介面(記住選擇)；announce＝在訊息框說一聲(啟動時自動切就不說)"""
    _ui_pref("ui", "new" if on else "classic")
    _cfw["on"] = on
    if not on:
        _cf_blank_off()                     # 舊版沒有「新案件」空白畫面
    if on:
        if _cfw["flow"] is None:
            try:
                import case_flow as CF
                _cfw["flow"] = CF.Guide(frame_top, get_resource_path("landmap_cat.png"), on_action=_cf_action,
                                        on_stage=_cf_set_stage, on_skip=_cf_skip)
                _cfw["flow"].list_open = _ui_pref().get("list_open", True)
            except Exception as e:
                _cfw["on"] = False
                _ui_pref("ui", "classic")
                show_large_message("新版介面", f"新版介面打不開，先用舊版：\n{e}")
                return
        _show_main_orig()
        for fr in (left_button_frame, middle_button_frame, right_button_frame):
            fr.pack_forget()
        _cfw["flow"].pack(fill=tk.X, padx=M.px(5))
        _cfw["sig"] = None
        _cf_refresh(force=True)
        if announce:
            _cfw["started"] = True          # 使用中自己切到新版：不用等開始面板
            update_message("✨ 已切到新版介面（右上 🧰 工具箱最下面，或再按一次 ✨，可以切回舊版）")
            root.after(300, show_quick_intro)      # 按 ✨ 會順手關掉萬用查詢面板 → 叫回來(它是開始的地方)
    else:
        if _cfw["flow"] is not None:
            _cfw["flow"].pack_forget()
        _show_main_orig()
        if announce:
            update_message("已切回舊版介面（右上 ✨ 可以再試用新版）")


# 新版開著時，舊版流程裡的「切到某分頁」不要把舊按鈕又擺出來
_show_main_orig = show_main_page


def _cf_guard(fn):
    def w(*a, **k):
        if _cfw["on"]:
            return None
        return fn(*a, **k)
    return w


for _n in ("show_main_page", "show_transcript_page", "show_land_page", "show_utility_page", "show_land_use_page",
           "show_building_license_page", "show_real_estate_price_page"):
    globals()[_n] = _cf_guard(globals()[_n])

if True:      # 新版介面開放給大家(原本只有管理者)；預設舊版，更新後第一次開會問要不要試
    _cf_btn = M.IconButton(_cc_icons, "✨", lambda: _cf_switch(not _cfw["on"]), "#E07A1F", size=_icon_size)
    _cf_btn.pack(side=tk.LEFT, padx=(M.px(4), 0), before=help_button)
    try:
        import case_flow as _CFm
        _CFm.Tip(_cf_btn, lambda: "切回舊版介面（原本的按鈕畫面）" if _cfw["on"] else
                 "✨ 試用新版介面：照辦案順序一步一步帶你做＋「下一步」\n（隨時可以切回來）")
    except Exception:
        pass
    _cf_refresh_acct()
    # 帳號跟雲端核對完：有變才重畫(不 force，免得啟動幾秒後整片又閃一次)
    threading.Thread(target=lambda: (_cf_refresh_acct(remote=True), root.after(0, _cf_refresh)),
                     daemon=True).start()
    if _ui_pref().get("ui") == "new":
        try:
            _cf_switch(True, announce=False)     # 還沒現身前就換好，一出來就是新版
        except Exception as e:
            print(f"[新版介面] 啟動切換失敗：{e}")
    root.after(3000, _cf_tick)
root.after(5000, lambda: _after_start_card(_startup_pending_check))   # 12-10 待領件謄本；開始面板/功能提示看完才說

_reveal_main()
root.mainloop()