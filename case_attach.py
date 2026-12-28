"""連續模式・案件附件：依阿生地圖「案件附件📁」的做法，在使用者自己的電腦背景逐項跑子程式。
- 項目依存檔編號排(02 使照→03 重要設施→…→09 地質雲，實價放後面)；狀態直接看案件資料夾有沒有那個檔
- 預設不顯示瀏覽器(LAND_HEADLESS=1)，可勾「顯示瀏覽器視窗」；不顯示時有明顯的進度(第幾項、秒數、子程式最新訊息)
- 子程式停下等輸入時，依序送預排答案(與阿生地圖 case_runner 同一套)；每項有逾時，跑完關掉它自己開的 Chrome
- 全國土地使用分區(Cloudflare 真人驗證)：勾選時提醒；其他項全部跑完後才單獨開視窗跑，過程中有「繼續」按鈕
被 main.py import(打包進 exe)；子程式照主程式的方式啟動(打包版用 python_embedded)。"""
import os
import re
import sys
import json
import glob
import time
import queue
import threading
import subprocess
import tkinter as tk
from tkinter import ttk

import deal_ui as ui

NO_WINDOW = 0x08000000
FAM = "Microsoft JhengHei"
INK, INK2, MUTED = "#0F172A", "#334155", "#64748B"
GREEN, ORANGE, RED, BLUE = "#15803D", "#B45309", "#B91C1C", "#0A6CDB"
TODO_BG = "#FFF1E0"                       # 還沒查(缺)的那一行底色
RUN_BG = ("#CFE3FF", "#F0F7FF")           # 執行中：兩色交替(一閃一閃)
FAIL_BG = "#FDECEC"

# key, 名稱, 子程式, 參數方式, 預排答案, 逾時秒, 縣市限制, 檔案(相對案件資料夾), 說明
ITEMS = [
    dict(key="nlma", name="02 使用執照（高雄市）", script="case_nlma.py", wrap="base", timeout=900, only="高雄市",
         files=["1.基本資料/02_使用執照*"], note="同地號有好幾張使照會全部存"),
    dict(key="nbupic", name="02 使用執照（屏東、台南…）", script="nlma_nbupic.py", extra=["--until-found"], answers=["1", "a", "1"], timeout=900,
         skip="高雄市", city_arg=True, files=["1.基本資料/02_使用執照*"]),
    dict(key="gbmap", name="03 重要設施", script="fulllife_facility.py", answers=["1"], timeout=180, show_flag="--show",
         files=["1.基本資料/03_重要設施*"]),   # 12-07：勾「顯示瀏覽器」要傳 --show，不然它一律在背景跑、看不到 Chrome
    dict(key="v523", name="04 V523 地籍資料", script="V523.py", answers=["", "n", ""], timeout=300, idle=20,
         only="高雄市|屏東縣", files=["1.基本資料/04_V523*"], note="自動登入（帳密在這台電腦）"),
    dict(key="easymap", name="05 地籍便民（新版自動截圖）", script="land_auto.py", extra=["--ver", "new"], answers=[""],
         timeout=900, files=["1.基本資料/05_地籍便民*"]),   # 12-14 新版失敗會自動改走舊版，時間放寬
    dict(key="nlsc", name="06 國土測繪圖", script="nlscmaps.py", extra=["--no-batch"], answers=[""], timeout=300, files=["1.基本資料/06_國土測繪*"]),
    dict(key="urbangis", name="07 高雄都市計畫", script="urbangis.py", answers=["", ""], timeout=360, only="高雄市",
         files=["1.基本資料/07_都市計畫*"]),
    dict(key="tcdmap", name="08 國土功能分區", script="case_tcdmap.py", wrap="info", timeout=180,
         files=["1.基本資料/08_國土分區*"]),
    dict(key="geology", name="09 地質雲", script="geologycloud.py", answers=["1"], timeout=300, files=["1.基本資料/09_地質雲*"]),
    dict(key="price", name="內政部實價登錄", script="interior_price.py", answers=["q"], timeout=420, idle=45, deal=True,
         files=["3.行情/內政部實價登錄*"]),
    dict(key="price104", name="104 實價網行情", script="price104.py", answers=["q"], timeout=420, idle=30, deal=True, home="高雄市",
         files=["3.行情/104實價登錄*"], note="自動登入（帳密在這台電腦）"),
]
# 土地增值稅：用目前選用的謄本結構化 JSON(--json)；跑之前先檢查結構化資料是不是這個案件(跟主程式按鈕一樣)
TAX = [
    dict(key="ftax", name="01 財政部土增稅", script="finance_tax.py", json=True, timeout=3600, idle=15, default="",
         max_send=80, hide_flag="--headless", files=["1.基本資料/01_土地增值稅_財政部版*", "1.基本資料/01.1_土地增值稅_財政部版*"],
         note="產生試算 PDF＋Excel 列表"),
    dict(key="ktax", name="01-1 高雄市土增稅估算", script="kaohsiung_tax.py", json=True, timeout=3600, idle=15, default="",
         max_send=80, show_flag="--show", only="高雄市",
         files=["1.基本資料/01-1_土地增值稅_高雄市版*", "1.基本資料/01-1.1_土地增值稅_高雄市版*"],
         note="高雄市稅捐處網站，驗證碼自動辨識"),
]
LUZ = dict(key="luz", name="07 全國土地使用分區", script="luz.py", extra=["--all"], timeout=1800, files=["1.基本資料/07_全國土地使用分區*"],
           note="網站有真人驗證，要你在瀏覽器點一下")
# 正式的使用分區證明(要繳費；土地案才需要)：存 0.謄本(有效力的證明文件)。送出、繳費一律使用者自己按
ZCERT = dict(key="zcert", name="10 使用分區證明（要繳費）", script="zone_cert.py", timeout=3600, only="高雄市|台南市",
             files=["0.謄本/使用分區證明*"],
             note="土地案才需要。高雄繳完費馬上下載；台南要等約 4 個工作天，之後再跑這一項會自動下載")
ZCERT_KEY = "分區證明申請人"
INTERACTIVE = ("luz", "zcert")                # 要人操作的：最後一項一項單獨跑


def _cfg_path():
    return os.path.join(_paths()[0], "config.json")


def load_applicant():
    try:
        with open(_cfg_path(), encoding="utf-8") as f:
            a = json.load(f).get(ZCERT_KEY) or {}
    except Exception:
        a = {}
    return {k: str(a.get(k, "")).strip() for k in ("name", "phone", "email")}


def save_applicant(a):
    """存本機 config.json(各人自己的申請人資料，不會打包)；讀進來改一個鍵再寫回，不動其他設定"""
    try:
        with open(_cfg_path(), encoding="utf-8") as f:
            cfg = json.load(f)
    except Exception:
        cfg = {}
    cfg[ZCERT_KEY] = a
    with open(_cfg_path(), "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)


def applicant_dialog(parent):
    """輸入申請人名稱(收據抬頭)、電話、Email；存了以後自動帶入。回傳 dict 或 None(取消)"""
    a = load_applicant()
    d = tk.Toplevel(parent)
    d.title("使用分區證明・申請人")
    ui.apply(d)
    d.transient(parent)
    d.grab_set()
    bg = ui.BG
    tk.Label(d, text="📜 使用分區證明的申請人", font=(FAM, 17, "bold"), fg=INK, bg=bg).pack(anchor="w", padx=20, pady=(16, 4))
    tk.Label(d, text="輸入一次就記住，之後自動帶入（只存在這台電腦）。\n台南靠「申請人＋電話」查進度、自動下載，請跟申請時填的一樣。",
             font=(FAM, 13), fg=INK2, bg=bg, justify="left").pack(anchor="w", padx=20, pady=(0, 10))
    vs = {}
    for k, lab, tip in (("name", "申請人名稱", "公司名稱或個人姓名，就是收據抬頭"), ("phone", "聯絡電話", "例：0912345678 或 073368333"),
                        ("email", "電子信箱", "高雄登入用")):
        row = tk.Frame(d, bg=bg)
        row.pack(fill=tk.X, padx=20, pady=4)
        tk.Label(row, text=lab, font=(FAM, 14, "bold"), fg=INK, bg=bg, width=9, anchor="w").pack(side=tk.LEFT)
        vs[k] = tk.StringVar(master=d, value=a.get(k, ""))
        tk.Entry(row, textvariable=vs[k], font=(FAM, 14), width=30).pack(side=tk.LEFT, padx=(4, 8))
        tk.Label(row, text=tip, font=(FAM, 11), fg=INK2, bg=bg).pack(side=tk.LEFT)
    err = tk.Label(d, text="", font=(FAM, 12, "bold"), fg=RED, bg=bg)
    err.pack(anchor="w", padx=20)
    res = [None]

    def ok():
        v = {k: x.get().strip() for k, x in vs.items()}
        if not all(v.values()):
            err.configure(text="三個都要填")
            return
        if "@" not in v["email"]:
            err.configure(text="電子信箱格式不對")
            return
        try:
            save_applicant(v)
        except Exception as e:
            err.configure(text=f"存檔失敗：{e}")
            return
        res[0] = v
        d.destroy()
    bt = tk.Frame(d, bg=bg)
    bt.pack(fill=tk.X, padx=20, pady=(8, 16))
    ui.button(bt, "儲存", ok, "primary").pack(side=tk.RIGHT)
    ui.button(bt, "取消", d.destroy, "ghost").pack(side=tk.RIGHT, padx=8)
    d.update_idletasks()
    d.geometry(f"+{parent.winfo_rootx() + 60}+{parent.winfo_rooty() + 80}")
    d.wait_window()
    return res[0]


def zcert_intro(parent, city=""):
    """勾「使用分區證明」時的說明卡：橘色標題列＋高雄(藍)/台南(綠)兩張步驟卡＋紅框繳費提醒。回傳 True＝要申請"""
    d = tk.Toplevel(parent)
    d.withdraw()
    d.title("使用分區證明")
    d.configure(bg="white")
    d.resizable(False, False)
    d.transient(parent)
    res = [False]
    head = tk.Frame(d, bg="#E58135", padx=24, pady=14)
    head.pack(fill=tk.X)
    tk.Label(head, text="📜 使用分區證明（要繳費）", font=(FAM, 20, "bold"), fg="white", bg="#E58135").pack(anchor="w")
    tk.Label(head, text="正式證明書，有效期約 8 個月　·　土地案才需要", font=(FAM, 14, "bold"), fg="#FFF4E5",
             bg="#E58135").pack(anchor="w", pady=(2, 0))
    body = tk.Frame(d, bg="white", padx=24, pady=16)
    body.pack(fill=tk.BOTH)
    tk.Label(body, text="其他項目都跑完後，最後才在左邊開瀏覽器，全程看得到畫面。", font=(FAM, 15, "bold"), fg=INK,
             bg="white").pack(anchor="w", pady=(0, 10))

    def card(title, fee, color, light, steps, hi):
        c = tk.Frame(body, bg=light, highlightthickness=3 if hi else 1, highlightbackground=color, padx=16, pady=12)
        c.pack(fill=tk.X, pady=6)
        top = tk.Frame(c, bg=light)
        top.pack(fill=tk.X)
        tk.Label(top, text=title, font=(FAM, 17, "bold"), fg=color, bg=light).pack(side=tk.LEFT)
        tk.Label(top, text=fee, font=(FAM, 13, "bold"), fg="white", bg=color, padx=10, pady=2).pack(side=tk.LEFT, padx=12)
        if hi:
            tk.Label(top, text="← 這個案件", font=(FAM, 13, "bold"), fg=color, bg=light).pack(side=tk.LEFT)
        for i, (who, s) in enumerate(steps, 1):
            r = tk.Frame(c, bg=light)
            r.pack(fill=tk.X, pady=2)
            tk.Label(r, text=f" {i} ", font=(FAM, 13, "bold"), fg="white", bg=color).pack(side=tk.LEFT, anchor="n", pady=2)
            tk.Label(r, text=who, font=(FAM, 14, "bold"), fg="#B45309" if who == "你" else INK2, bg=light, width=4,
                     anchor="w").pack(side=tk.LEFT, anchor="n", padx=(8, 0))
            tk.Label(r, text=s, font=(FAM, 15), fg=INK, bg=light, justify="left", wraplength=600, anchor="w").pack(
                side=tk.LEFT, anchor="w")
    kh, tn = "高雄" in city, ("台南" in city or "臺南" in city)
    card("高雄市", "100 元起　繳完馬上下載", "#1E64C8", "#EEF5FF",
         [("程式", "自動登入、填好地段地號、送出申請，帶你到「案件繳費」頁"),
          ("你", "用信用卡或行動支付繳費，繳完按「繳好了，下載」"),
          ("程式", "下載證明書，自動存進 0.謄本")], kh)
    card("台南市", "約 4 個工作天核發", "#2E8B57", "#EEF8F1",
         [("程式", "先查有沒有已核發的，有就直接下載"),
          ("你", "沒有的話，在開出來的申請網站申請、繳費"),
          ("程式", "4 個工作天後再跑一次這項，自動下載存進 0.謄本")], tn)
    warn = tk.Frame(body, bg="#FDECEC", highlightthickness=2, highlightbackground="#B91C1C", padx=14, pady=10)
    warn.pack(fill=tk.X, pady=(10, 0))
    tk.Label(warn, text="💳 繳費一定是你自己操作，程式不會動到錢", font=(FAM, 15, "bold"), fg="#B91C1C",
             bg="#FDECEC").pack(anchor="w")
    bar = tk.Frame(d, bg="#F1F5F9", padx=24, pady=14)
    bar.pack(fill=tk.X)

    def done(v):
        res[0] = v
        d.destroy()
    ui.button(bar, "要申請", lambda: done(True), "primary", font=(FAM, 16, "bold")).pack(side=tk.RIGHT)
    ui.button(bar, "取消", lambda: done(False), "ghost", font=(FAM, 16)).pack(side=tk.RIGHT, padx=10)
    d.bind("<Escape>", lambda e: done(False))
    d.protocol("WM_DELETE_WINDOW", lambda: done(False))
    d.update_idletasks()
    try:
        w, h = d.winfo_reqwidth(), d.winfo_reqheight()
        x = parent.winfo_rootx() + (parent.winfo_width() - w) // 2
        y = parent.winfo_rooty() + max(0, (parent.winfo_height() - h) // 3)
        d.geometry(f"+{max(0, min(x, d.winfo_screenwidth() - w))}+{max(0, y)}")
    except tk.TclError:
        pass
    d.deiconify()
    d.grab_set()
    d.wait_window()
    return res[0]


def zcert_record(case):
    try:
        with open(os.path.join(case["folder"], "4.其他相關", "分區證明申請.json"), encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}


def _n_lots(exe_dir):
    """這個案件有幾筆地號(data.json 幾筆)；讀不到當 1 筆"""
    try:
        with open(os.path.join(exe_dir, "data.json"), encoding="utf-8") as f:
            d = json.load(f)
        return max(1, len(d)) if isinstance(d, list) else 1
    except Exception:
        return 1


def item_timeout(item, n_lots):
    """時間上限：一筆地號跑一輪的項目(都市計畫、國土測繪…)依筆數加長。
    12-07 同事：鼎金段 5 筆地號，高雄都市計畫超過 360 秒被中止(筆電剛好跑得完)。
    整件只跑一次的(實價、土增稅、wrap 單筆、要人操作的)不加。每多一筆 +60%，最多 4 倍"""
    base = item["timeout"]
    if item.get("deal") or item.get("json") or item.get("wrap") or item["key"] in INTERACTIVE or n_lots <= 1:
        return base
    return int(base * min(4.0, 1 + 0.6 * (n_lots - 1)))


def _paths():
    frozen = getattr(sys, "frozen", False)
    exe_dir = os.path.dirname(sys.executable) if frozen else os.path.dirname(os.path.abspath(__file__))
    internal = getattr(sys, "_MEIPASS", os.path.join(exe_dir, "_internal")) if frozen else exe_dir
    if frozen:
        py_dir = os.path.join(exe_dir, "python_embedded")
        py = os.path.join(py_dir, "python.exe")
        env = dict(os.environ, PYTHONHOME=py_dir,
                   PYTHONPATH=internal + os.pathsep + os.path.join(py_dir, "Lib", "site-packages"), PYTHONNOUSERSITE="1")
    else:
        py, env = sys.executable, dict(os.environ)
    env.update(PYTHONIOENCODING="utf-8", PYTHONUTF8="1", PYTHONUNBUFFERED="1")
    return exe_dir, internal, py, env


# 每項預估秒數：先用這個預設，跑過之後改用這台電腦最近 5 次的平均(網路、電腦快慢不同)
_EST_DEFAULT = {"nlma": 90, "nbupic": 120, "gbmap": 45, "v523": 60, "easymap": 90, "nlsc": 60, "urbangis": 90,
                "tcdmap": 40, "geology": 60, "price": 120, "price104": 90, "ftax": 120, "ktax": 90, "luz": 180}


def _times_path():
    return os.path.join(_paths()[0], "連續模式耗時.json")


def _times():
    try:
        with open(_times_path(), encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}


def est_sec(key):
    h = _times().get(key) or []
    return int(sum(h) / len(h)) if h else _EST_DEFAULT.get(key, 60)


def record_sec(key, sec):
    try:
        d = _times()
        d[key] = ((d.get(key) or []) + [int(sec)])[-5:]
        with open(_times_path(), "w", encoding="utf-8") as f:
            json.dump(d, f, ensure_ascii=False)
    except Exception:
        pass


def fmt_sec(sec):
    sec = max(0, int(sec))
    if sec < 60:
        return f"{sec} 秒"
    m, s_ = divmod(sec, 60)
    return f"{m} 分 {s_} 秒" if m < 10 and s_ else f"{m} 分"


def _case():
    """目前案件(主程式資料夾 data.json 第一筆)→ dict(city, area, section, lot, folder)；沒有回 None"""
    exe_dir = _paths()[0]
    try:
        with open(os.path.join(exe_dir, "data.json"), encoding="utf-8") as f:
            d0 = json.load(f)[0]
    except Exception:
        return None
    lot = str(d0.get("lot_number", ""))
    folder = os.path.join(exe_dir, f"{d0.get('area', '')}{d0.get('section', '')}-{lot}")
    return dict(city=d0.get("city", ""), area=d0.get("area", ""), section=d0.get("section", ""), lot=lot,
                folder=folder, door=d0.get("door", "") or "", title=f"{d0.get('area', '')}{d0.get('section', '')}-{lot}")


def _deal_default(case):
    try:
        with open(os.path.join(case["folder"], "4.其他相關", "data_final.json"), encoding="utf-8") as f:
            df = json.load(f)
        df = df[0] if isinstance(df, list) else df
        return "租賃" if "租" in str(df.get("交易類型", "")) else "買賣"
    except Exception:
        return "買賣"


def applicable(item, city):
    c = (city or "").replace("臺", "台")
    if item.get("only") and c not in item["only"].replace("臺", "台").split("|"):
        return False
    if item.get("skip") and item["skip"].replace("臺", "台") == c:
        return False
    return True


def limited(item, city):
    """會員地區以外：網站有限制(如 104 只有當月免費區查得到)，可以跑但不算必做"""
    return bool(item.get("home")) and (city or "").replace("臺", "台") != item["home"]


PARENT_MARK = "母地號候選"     # nlma.py 用分割前的母地號查到的使照：只是「可能是這一戶」，要對門牌


def is_candidate(p):
    return PARENT_MARK in os.path.basename(p or "")


def _item_files(item, case):
    out = []
    for pat in item["files"]:
        out += [p for p in glob.glob(os.path.join(case["folder"], pat)) if p.lower().endswith((".pdf", ".png", ".xlsx"))]
    return out


def found_files(item, case):
    """做好的檔。★12-26 Dot：「母地號候選」不算已有(只有候選時不能顯示 ✓ 已有、不能當交件完成)"""
    return [p for p in _item_files(item, case) if not is_candidate(p)]


def candidate_files(item, case):
    """母地號查到、門牌還沒核對的使照"""
    return [p for p in _item_files(item, case) if is_candidate(p)]


def confirm_candidate(p):
    """門牌核對過、確定是這一戶 → 檔名拿掉「母地號候選-」變正式檔(改名本身就是核對紀錄)；回新路徑"""
    d, b = os.path.split(p)
    nb = b.replace(PARENT_MARK + "-", "", 1).replace(PARENT_MARK, "", 1)
    stem, ext = os.path.splitext(nb)
    q, i = os.path.join(d, nb), 2
    while os.path.exists(q):
        q = os.path.join(d, f"{stem}({i}){ext}")
        i += 1
    os.replace(p, q)
    return q


def file_ok(p):
    """產出的檔真的有內容（12-22 Dot 回報）：0 位元組不算；PDF 要 %PDF- 開頭、結尾有 %%EOF（寫到一半中斷的不算）"""
    try:
        n = os.path.getsize(p)
        if n == 0:
            return False
        if not p.lower().endswith(".pdf"):
            return True
        with open(p, "rb") as f:
            head = f.read(5)
            f.seek(max(0, n - 2048))
            return head == b"%PDF-" and b"%%EOF" in f.read()
    except OSError:
        return False


def tax_files(folder, *pats):
    """1.基本資料 裡真的有內容的土增稅檔；空檔、壞掉的 PDF 不算「已經算好了」"""
    out = []
    for pat in pats:
        out += [p for p in glob.glob(os.path.join(folder, "1.基本資料", pat))
                if not os.path.basename(p).startswith("~$") and file_ok(p)]
    return out


def nodata_at(item, case):
    """上次連續模式查過、官方查無資料的時間；沒查過/查到了回 None(看每項留下的紀錄檔，舊案件也適用)"""
    p = os.path.join(case["folder"], "4.其他相關", "連續模式紀錄", item["key"] + ".txt")
    if found_files(item, case) or not os.path.exists(p):
        return None
    try:
        with open(p, encoding="utf-8") as f:
            txt = f.read()
    except Exception:
        return None
    return os.path.getmtime(p) if "NODATA" in txt or "查無" in txt[-800:] else None


def _ids_all_masked(json_path):
    """謄本結構化裡每個所有權人的統一編號都有「*」(第二類謄本遮住) → True；讀不到回 None"""
    try:
        with open(json_path, encoding="utf-8") as f:
            data = json.load(f)
        ids = [str(o.get("統一編號", "")) for rec in (data if isinstance(data, list) else [data])
               for o in (rec.get("所有權部") or []) if isinstance(o, dict)]
    except Exception:
        return None
    ids = [x for x in ids if x.strip()]
    return all("*" in x or "＊" in x for x in ids) if ids else None


def _latest_case_json(case):
    fs = glob.glob(os.path.join(case.get("folder") or "", "4.其他相關", "trans_*.json"))
    return max(fs, key=os.path.getmtime) if fs else None


def _no_building(case, json_path=None):
    """12-10 使用者：已經知道沒有建物、門牌的，就不用查使用執照。
    謄本結構化只有土地(沒有建物謄本)、案件也沒有門牌 → True；讀不到謄本(還不知道)→ False"""
    if (case.get("door") or "").strip():
        return False
    p = json_path or _latest_case_json(case)
    if not p:
        return False
    try:
        with open(p, encoding="utf-8") as f:
            data = json.load(f)
    except Exception:
        return False
    recs = [r for r in (data if isinstance(data, list) else [data]) if isinstance(r, dict)]
    if not recs:
        return False
    return not any("建物" in str(r.get("謄本類型", "")) or "建號" in str((r.get("基本資訊") or {}).get("地號建號", ""))
                   for r in recs)


def not_needed(item, case, json_path=None):
    """這個案件可以不用查(或查不了)的原因；需要查回 ""(使用者 11-10：選用的項目別卡住進度)"""
    k = item["key"]
    if k in ("nlma", "nbupic") and _no_building(case, json_path):
        return "謄本只有土地、也沒有門牌，應該沒有建物，可以不用查（有蓋房子就勾起來）"
    if k == "luz":                      # 高雄有都市計畫(07)就夠了；其他縣市還是要
        c = (case.get("city") or "").replace("臺", "台")
        if c == "高雄市" and found_files(ITEMS[[i["key"] for i in ITEMS].index("urbangis")], case):
            return "已有高雄都市計畫，可以不用"
    elif k == "ftax":                   # 土增稅已用程式試算過；要跟官方網站核對再跑
        if tax_files(case["folder"], "01_土地增值稅_程式試算*"):
            return "已有程式試算，要跟財政部網站核對再勾"
    elif k == "ktax":                   # 高雄市稅捐處要完整統一編號(第一類謄本，或公司等不遮的)
        if json_path and _ids_all_masked(json_path):
            return "統一編號被遮住（第二類謄本），高雄市版要完整統一編號才能算"
    return ""


def _kill_child_chrome(pid):
    ps = ("Get-CimInstance Win32_Process -Filter \"Name='chromedriver.exe' AND ParentProcessId=%d\" | "
          "ForEach-Object { $_.ProcessId }" % int(pid))
    try:
        out = subprocess.run(["powershell", "-NoProfile", "-Command", ps], capture_output=True, timeout=30,
                             creationflags=NO_WINDOW).stdout.decode("ascii", "ignore")
        for x in out.split():
            if x.isdigit():
                subprocess.run(["taskkill", "/PID", x, "/T", "/F"], capture_output=True, creationflags=NO_WINDOW)
    except Exception:
        pass


_ANSI = re.compile(r"\x1b\[[0-9;]*m")


# 子程式單獨執行時給人看的鍵盤提示；連續模式是程式自動回答，秀出來會讓人以為要自己按(紀錄檔仍保留)
_KEY_PROMPT = re.compile(r"退出程式|按\s*ENTER|\[ENTER\]|\[q\]|選擇操作|手動調整網頁|請輸入選項", re.I)
# 子程式在等輸入(最後一行是問句)：安靜 ASK_QUIET 秒就回答，不用等滿 idle 秒(以前每個問題白等 12～45 秒)
_ASK_LINE = re.compile(r"請輸入|請選擇|按\s*[【\[]?\s*enter|退出程式|選擇操作|選擇.{0,6}編號|[QＱ]\s*結束|\(y/n\)|\[y/n\]", re.I)
ASK_QUIET = 1.5


PARALLEL = 3                                 # 同時跑幾項(每項一個背景 Chrome)


def _prep_chromedriver():
    """同時開好幾個 Chrome 前先確認 chromedriver 版本(Chrome 剛自動更新時，避免三個子程式同時去換 chromedriver.exe)"""
    try:
        import webdriver_helper as W
        W.check_and_update_chromedriver(W.get_resource_path("chromedriver.exe"))
    except Exception:
        pass


class Runner:
    """在背景執行緒跑(同時 PARALLEL 項)；訊息丟進 q 給畫面"""

    def __init__(self, case, items, show_browser, deal, q, json_path=None):
        self.case, self.items, self.show, self.deal, self.q = case, items, show_browser, deal, q
        self.json_path = json_path
        self.stop = False
        self.proc = None
        self.waiting = False                 # 這一項要等使用者操作(按繼續或主程式輸入欄 Enter)

    def send(self, text, proc=None):
        """proc＝要回答的那個子程式(同時跑好幾項時一定要指定；沒指定＝最後開的那個，給主程式輸入欄用)"""
        try:
            p = proc or self.proc
            p.stdin.write((text + "\n").encode("utf-8"))
            p.stdin.flush()
        except Exception:
            pass

    def run_one(self, item, interactive=False):
        exe_dir, internal, py, env = _paths()
        if not self.show and not interactive:
            env["LAND_HEADLESS"] = "1"
        c = self.case
        script = os.path.join(internal, item["script"])
        if item.get("wrap") == "base":                       # case_nlma：輸出到案件資料夾(它自己再加 1.基本資料)
            args = [py, "-u", script, c["city"], c["area"], c["section"], c["lot"], c["folder"],
                    "--data", os.path.join(exe_dir, "data.json")]
        elif item.get("wrap") == "info":                     # case_tcdmap：輸出到 1.基本資料
            os.makedirs(os.path.join(c["folder"], "1.基本資料"), exist_ok=True)
            args = [py, "-u", script, c["city"], c["area"], c["section"], c["lot"], os.path.join(c["folder"], "1.基本資料")]
        else:
            args = [py, "-u", script, "--base-dir", exe_dir] + list(item.get("extra") or [])
            if item.get("city_arg"):
                args += ["--city", c["city"]]
            if item.get("deal"):
                args += ["--deal", self.deal]
            if item.get("json") and self.json_path:
                args += ["--json", self.json_path]
            if item.get("show_flag") and (self.show or interactive):
                args.append(item["show_flag"])
            if item.get("hide_flag") and not (self.show or interactive):
                args.append(item["hide_flag"])
        t0 = time.time()
        before = {p: os.path.getmtime(p) for p in found_files(item, c)}
        lines, stamped, last, ask = [], [], [time.time()], [False]
        self.waiting = interactive
        self.proc = p = subprocess.Popen(args, cwd=internal, env=env, stdin=subprocess.PIPE, stdout=subprocess.PIPE,
                                         stderr=subprocess.STDOUT, creationflags=NO_WINDOW)

        def rd():
            for b in iter(p.stdout.readline, b""):
                t = _ANSI.sub("", b.decode("utf-8", "replace")).strip()
                if t and not t.startswith(("__PROGRESS__", "__GUI_PREFILL__")):
                    lines.append(t)
                    stamped.append(f"[{time.time() - t0:6.1f}] {t}")
                    last[0] = time.time()
                    ask[0] = bool(_ASK_LINE.search(t))
                    if not t.startswith("[DEBUG]") and (interactive or not _KEY_PROMPT.search(t)):
                        self.q.put(("line", item["key"], t))
        threading.Thread(target=rd, daemon=True).start()
        answers, sent, hushed = list(item.get("answers") or []), 0, False
        tick = 0
        limit = item_timeout(item, _n_lots(exe_dir))
        while p.poll() is None and time.time() - t0 < limit and not self.stop:
            time.sleep(0.25)
            if int(time.time() - t0) != tick:
                tick = int(time.time() - t0)
                self.q.put(("tick", item["key"], tick))
            if interactive:                                  # 全國土地使用分區：使用者在畫面按「繼續」才送 Enter
                continue
            if not interactive and not hushed and time.time() - last[0] > 90:
                hushed = True
                self.q.put(("line", item["key"], "這項已經 90 秒沒有新進度，可能在等網站回應；超過時間會自動中止，換下一項"))
            quiet = time.time() - last[0]
            if not item.get("wrap") and (quiet > item.get("idle", 12) or (ask[0] and quiet > ASK_QUIET)) \
                    and sent < item.get("max_send", 8):
                ans = answers.pop(0) if answers else item.get("default", "q")
                self.send(ans, p)
                stamped.append(f"[{time.time() - t0:6.1f}] >>> 自動回答「{ans}」")
                last[0] = time.time()
                ask[0] = False
                sent += 1
        self.waiting = False
        timed_out = p.poll() is None
        if timed_out:
            subprocess.run(["taskkill", "/PID", str(p.pid), "/T", "/F"], capture_output=True, creationflags=NO_WINDOW)
        time.sleep(1)
        _kill_child_chrome(p.pid)
        txt = "\n".join(lines)
        try:
            os.makedirs(os.path.join(c["folder"], "4.其他相關", "連續模式紀錄"), exist_ok=True)
            with open(os.path.join(c["folder"], "4.其他相關", "連續模式紀錄", item["key"] + ".txt"), "w",
                      encoding="utf-8") as f:
                f.write("\n".join(stamped))        # 每行前面是第幾秒(看哪一步慢)
        except Exception:
            pass
        new = [x for x in found_files(item, c) if x not in before or os.path.getmtime(x) > before[x] + 1]
        sec = int(time.time() - t0)
        if new:
            msg = ""
            if "WARN:" in txt:
                msg = "⚠ " + txt[txt.rfind("WARN:") + 5:].split("\n")[0].strip()
            return "done", msg, sec
        if self.stop:
            return "stopped", "已停止", sec
        if "SKIP:" in txt:
            return "skipped", "這次不申請", sec
        if "PENDING:" in txt:
            return "pending", txt[txt.rfind("PENDING:") + 8:].split("\n")[0].strip()[:60], sec
        if "NODATA" in txt or "查無" in txt[-800:]:
            return "nodata", "官方查無這筆資料", sec
        if re.search(r"網站.{0,6}故障|HTTP 500|伺服器錯誤", txt):
            return "failed", "對方網站故障，請稍後重跑", sec
        if "FAIL:" in txt:
            return "failed", txt[txt.rfind("FAIL:") + 5:].split("\n")[0].strip()[:60], sec
        if timed_out:
            return "failed", f"超過 {limit} 秒沒完成，已中止", sec
        return "failed", "沒有產生檔案（紀錄在 4.其他相關\\連續模式紀錄）", sec

    def _one(self, item, n, total, inter=False):
        self.q.put(("start", item["key"], n, total, inter))
        try:
            st, msg, sec = self.run_one(item, interactive=inter)
        except Exception as e:
            st, msg, sec = "failed", str(e)[:60], 0
        self.q.put(("end", item["key"], st, msg, sec))

    def run(self):
        """各項是不同網站、存不同檔案 → 同時跑 PARALLEL 項(久的先開跑)；要人操作的(全國土地使用分區)最後自己跑"""
        normal = sorted((i for i in self.items if i["key"] not in INTERACTIVE), key=lambda i: -est_sec(i["key"]))
        luz = [i for i in self.items if i["key"] in INTERACTIVE]
        total = len(self.items)
        _prep_chromedriver()
        todo = list(enumerate(normal, 1))
        lock = threading.Lock()

        def worker():
            while not self.stop:
                with lock:
                    if not todo:
                        return
                    n, item = todo.pop(0)
                self._one(item, n, total)
        ths = [threading.Thread(target=worker, daemon=True) for _ in range(min(PARALLEL, len(normal)))]
        for i, th in enumerate(ths):
            th.start()
            time.sleep(2 if i < len(ths) - 1 else 0)        # 錯開一點，不要同一秒開好幾個 Chrome
        for th in ths:
            th.join()
        for item in luz:
            if not self.stop:
                self._one(item, total, total, inter=True)
        self.q.put(("alldone",))


ACTIVE = [None]                              # 正在跑的 Runner(主程式輸入欄按 Enter 要轉給它)
# 12-16 使用者：附件清單可以縮小去做別的事 → 主程式看這裡顯示進度、判斷物件編輯器要不要等
LAST = [None]                                # 上一次跑完：{sec, mini, ok, total}(主程式通知用)
STATUS = {}                                  # 跑著時：done/total/left(還沒做完的 key)/sec(還剩約幾秒)/wait/mini
EDITOR_KEYS = ("urbangis", "ftax", "ktax")   # 物件編輯器打開時會自動帶入的(使用分區/建蔽率/容積率、土增稅)


def running_info():
    """主程式大卡片用：{key:"query", done, total, wait, left_sec, mini} 或 None(沒在跑)"""
    if not ACTIVE[0] or not STATUS:
        return None
    return {"key": "query", "done": STATUS.get("done", 0), "total": STATUS.get("total", 0),
            "wait": STATUS.get("wait", ""), "left_sec": STATUS.get("sec", 0), "mini": STATUS.get("mini", False)}


def editor_pending():
    """還沒查完、物件編輯器會用到的項目名稱(例：["07 高雄都市計畫", "01 財政部土增稅"])；沒在跑回 []"""
    if not ACTIVE[0]:
        return []
    names = STATUS.get("names") or {}
    return [names.get(k, k) for k in STATUS.get("left", []) if k in EDITOR_KEYS]


def _prefs_path():
    return os.path.join(_paths()[0], "連續模式設定.json")


def pref(key, default=None):
    try:
        with open(_prefs_path(), encoding="utf-8") as f:
            return json.load(f).get(key, default)
    except Exception:
        return default


def set_pref(key, val):
    try:
        try:
            with open(_prefs_path(), encoding="utf-8") as f:
                d = json.load(f)
        except Exception:
            d = {}
        d[key] = val
        with open(_prefs_path(), "w", encoding="utf-8") as f:
            json.dump(d, f, ensure_ascii=False)
    except Exception:
        pass


def open_folder(path):
    try:
        os.startfile(path)
    except Exception:
        subprocess.Popen(["explorer", path])


# ---- 合併列印：已合併過的檔案(開著沒、改過沒、附件有沒有變) ----
MERGE_PREFIX = "00_合併列印_"
MERGE_LOG = os.path.join("4.其他相關", "合併列印紀錄.json")
_cm_mod = [None]


def _case_merge():
    """載入 case_merge.py(只用它挑檔/排序；fitz 在它裡面是用到才 import)"""
    if _cm_mod[0] is None:
        import importlib.util
        spec = importlib.util.spec_from_file_location("case_merge", os.path.join(_paths()[1], "case_merge.py"))
        m = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(m)
        _cm_mod[0] = m
    return _cm_mod[0]


def file_locked(path):
    """被別的程式(Acrobat 等)開著鎖住 → True"""
    import ctypes
    k = ctypes.windll.kernel32
    k.CreateFileW.restype = ctypes.c_void_p
    h = k.CreateFileW(str(path), 0x80000000, 0, None, 3, 0x80, None)      # GENERIC_READ、不共用、OPEN_EXISTING
    if h is None or h == ctypes.c_void_p(-1).value:
        return k.GetLastError() in (32, 33)                                 # 共用違規／鎖定違規
    k.CloseHandle(ctypes.c_void_p(h))
    return False


def _find_window(name):
    """標題含檔名的視窗(Acrobat「xxx.pdf - Adobe Acrobat」、瀏覽器分頁等)"""
    import ctypes
    from ctypes import wintypes
    u = ctypes.windll.user32
    stem = os.path.splitext(name)[0]
    found = []

    def cb(hwnd, _):
        if u.IsWindowVisible(hwnd):
            n = u.GetWindowTextLengthW(hwnd)
            if n:
                buf = ctypes.create_unicode_buffer(n + 1)
                u.GetWindowTextW(hwnd, buf, n + 1)
                if stem in buf.value:
                    found.append(hwnd)
                    return False
        return True
    u.EnumWindows(ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)(cb), 0)
    return found[0] if found else None


def open_or_focus(path):
    """已經開著 → 切換過去；沒開 → 用預設 PDF 程式打開。回 focused / opened / failed"""
    try:
        h = _find_window(os.path.basename(path))
        if h:
            import ctypes
            u = ctypes.windll.user32
            if u.IsIconic(h):
                u.ShowWindow(h, 9)                   # 縮到工作列的先還原
            u.SetForegroundWindow(h)
            return "focused"
    except Exception:
        pass
    try:
        os.startfile(path)                           # Acrobat 開著但在別的分頁：它會自己切到這份
        return "opened"
    except Exception:
        return "failed"


def merge_record(folder):
    try:
        with open(os.path.join(folder, MERGE_LOG), encoding="utf-8") as f:
            rec = json.load(f)
    except Exception:
        return {}
    src = rec.get("sources")
    if src is not None and any("/" not in k for k in src):      # 舊紀錄只存檔名(都是 1.基本資料)
        rec["sources"] = {(k if "/" in k else "1.基本資料/" + k): v for k, v in src.items()}
    return rec


def merge_status(folder):
    """已合併過的檔案狀態；沒有回 None。
    changes：之後附件的變動(新增/更新/拿掉)；edited：合併後在 PDF 程式裡改過存檔；locked：目前開著"""
    info = os.path.join(folder, "1.基本資料")
    olds = sorted(glob.glob(os.path.join(info, MERGE_PREFIX + "*.pdf")), key=os.path.getmtime)
    if not olds:
        return None
    path = olds[-1]
    mt = os.path.getmtime(path)
    rec = merge_record(folder)
    if os.path.basename(rec.get("file", "")) != os.path.basename(path):
        rec = {}
    try:
        cm = _case_merge()
        cur = {cm.rel(folder, x): os.path.getmtime(x) for _sec, x in cm.candidates(folder)}
    except Exception:
        cur = {}
    changes = []
    src = rec.get("sources")
    if src is not None:
        skip = set(rec.get("unpicked") or [])
        old_fmt = "unpicked" not in rec              # 加入謄本挑選之前的合併：0.謄本 本來就沒合併，不算新增
        for n in sorted(cur):
            if old_fmt and n.startswith(("0.謄本/", "3.行情/")):
                continue
            if n not in src and n not in skip:
                changes.append("新增 " + n)
            elif n in src and cur[n] > src[n] + 2:
                changes.append("更新 " + n)
        changes += ["拿掉 " + n for n in sorted(src) if n not in cur]
    else:                                            # 舊版合併沒有紀錄：比檔案時間
        changes = ["更新 " + n for n, t in sorted(cur.items()) if t > mt + 2]
    if src is None:
        changes = [c for c in changes if c.split(" ", 1)[1].startswith("1.基本資料")]
    no_trans = 0                                     # 舊版合併(還沒有謄本挑選)：0.謄本 一份都沒放進去
    if "unpicked" not in rec:
        no_trans = sum(1 for n in cur if n.startswith(("0.謄本/", "3.行情/")))
    return dict(path=path, mtime=mt, changes=changes, locked=file_locked(path), no_trans=no_trans,
                edited=bool(rec.get("mtime")) and mt > rec["mtime"] + 2)


def pick_merge_files(parent, folder):
    """合併前挑檔案：列出 0.謄本＋1.基本資料，每份可勾、可「預覽」(用 PDF 程式打開)。
    預設：上次有勾的照勾、上次沒勾的不勾；新檔依規則(附件全勾；謄本同一張圖只勾標註版)。
    回傳 (要合併的路徑[已排序], 沒勾的相對路徑[]) 或 None(取消)"""
    cm = _case_merge()
    cands = cm.candidates(folder)
    if not cands:
        ui.message(parent, "合併列印", "0.謄本 和 1.基本資料 裡都沒有可以合併的檔案。")
        return None
    rec = merge_record(folder)
    picked_before, unpicked_before = set(rec.get("sources") or {}), set(rec.get("unpicked") or [])
    tdef = cm.default_picks([p for sec, p in cands if sec == "0.謄本"])

    top = tk.Toplevel(parent)
    top.withdraw()
    top.title("合併列印・選擇要合併的檔案")
    ui.apply(top)
    top.transient(parent)
    ui.header(top, "📑 合併列印", "勾選要合併的檔案，可以先按「預覽」看內容；由上到下就是合併後的順序")
    foot = ui.footer(top)
    body, _cv = ui.scroll_body(top)
    bg = ui.BG
    res = {"v": None}
    rows = []
    allv = tk.BooleanVar(master=top, value=False)
    sync = [False]

    def upd(*_):
        if sync[0]:
            return
        sync[0] = True
        n = sum(1 for r in rows if r[1].get())
        base = [r for r in rows if r[1].get() or not is_candidate(r[2])]     # 沒勾的母地號候選不影響「全選」打勾
        allv.set(bool(base) and all(r[1].get() for r in base))
        go.itemconfigure(go._text, text=f"▶ 合併 {n} 份")
        sync[0] = False

    def on_all(*_):
        if sync[0]:
            return
        sync[0] = True
        held = []
        for r in rows:
            if allv.get() and is_candidate(r[2]) and not r[1].get():   # 12-26 Dot：全選不帶母地號候選
                held.append(os.path.basename(r[2]))
                continue
            r[1].set(allv.get())
        sync[0] = False
        upd()
        if held:
            ui.message(top, "合併列印", "下面這幾張使用執照是用分割前的母地號查到的，不一定是這一戶，沒有跟著全選：\n\n"
                       + "\n".join("・" + h for h in held[:8]) + "\n\n對過門牌確定是這一戶，再自己勾。")
    ar = tk.Frame(body, bg=bg)
    ar.pack(fill=tk.X, pady=(0, 4))
    ui.big_check(ar, allv).pack(side=tk.LEFT)
    tk.Label(ar, text="全選／全不選", font=(FAM, 14, "bold"), fg=INK, bg=bg).pack(side=tk.LEFT, padx=(6, 0))
    allv.trace_add("write", on_all)
    # 使用者 11-12：順序要能拖曳調整 → 每列左邊「☰」(或按住檔名)上下拖；順序記在 4.其他相關\合併列印順序.json
    tk.Label(ar, text="　按住左邊 ☰ 或檔名上下拖曳，可調整合併順序", font=(FAM, 13), fg=INK2, bg=bg).pack(side=tk.LEFT, padx=(16, 0))
    order_path = os.path.join(folder, "4.其他相關", "合併列印順序.json")
    default_keys = [cm.rel(folder, p) for _s, p in cands]
    try:
        with open(order_path, encoding="utf-8") as f:
            saved = [k for k in json.load(f) if k in default_keys]
    except Exception:
        saved = []
    order = list(saved)
    for i, k in enumerate(default_keys):              # 新檔：放在預設順序裡前一份的後面
        if k in order:
            continue
        prev = next((default_keys[j] for j in range(i - 1, -1, -1) if default_keys[j] in order), None)
        order.insert(order.index(prev) + 1 if prev else 0, k)
    by_key = {cm.rel(folder, p): (s, p) for s, p in cands}
    TAG = {"0.謄本": ("謄本", "#1D4ED8", "#DBEAFE"), "3.行情": ("行情", "#7C3AED", "#EDE9FE")}
    lst = tk.Frame(body, bg=bg)
    lst.pack(fill=tk.X, pady=(6, 0))
    marker = tk.Frame(lst, bg="#2563EB", height=4)
    drag = {"row": None, "y0": 0, "moved": False, "to": None}

    def repack():
        for r in rows:
            r[3].pack_forget()
        for r in rows:
            r[3].pack(fill=tk.X, pady=2)

    def target_index(y_root):
        others = [r for r in rows if r is not drag["row"]]
        return sum(1 for r in others if r[3].winfo_rooty() + r[3].winfo_height() / 2 < y_root)

    def autoscroll(y_root):
        try:
            top_y, h = _cv.winfo_rooty(), _cv.winfo_height()
            if y_root < top_y + 30:
                _cv.yview_scroll(-1, "units")
            elif y_root > top_y + h - 30:
                _cv.yview_scroll(1, "units")
        except tk.TclError:
            pass

    def press(e, r):
        drag.update(row=r, y0=e.y_root, moved=False, to=None)

    def motion(e):
        r = drag["row"]
        if r is None:
            return
        if not drag["moved"] and abs(e.y_root - drag["y0"]) < 6:
            return
        if not drag["moved"]:
            drag["moved"] = True
            r[3].configure(highlightbackground="#2563EB", highlightthickness=2)
        autoscroll(e.y_root)
        t = target_index(e.y_root)
        drag["to"] = t
        others = [x for x in rows if x is not r]
        if t < len(others):
            y = others[t][3].winfo_y() - 3
        else:
            y = others[-1][3].winfo_y() + others[-1][3].winfo_height() + 1 if others else 0
        marker.place(x=0, y=y, relwidth=1)
        marker.lift()

    def release(e, toggle_var=None):
        r = drag["row"]
        drag["row"] = None
        marker.place_forget()
        if r is None:
            return
        if not drag["moved"]:
            if toggle_var is not None:               # 沒拖動＝點一下：照舊勾/取消
                toggle_var.set(not toggle_var.get())
            return
        r[3].configure(highlightbackground="#CBD5E1", highlightthickness=1)
        t = drag["to"]
        if t is None:
            return
        rows.remove(r)
        rows.insert(t, r)
        repack()

    for key in order:
        sec, path = by_key[key]
        if key in picked_before:
            on = True
        elif key in unpicked_before:
            on = False
        elif is_candidate(path):                     # 12-26 Dot：母地號候選預設不勾(對過門牌再自己勾，合併紀錄會記住)
            on = False
        else:
            on = path in tdef if sec == "0.謄本" else True
        fr = tk.Frame(lst, bg="white", highlightthickness=1, highlightbackground="#CBD5E1", padx=10, pady=5)
        v = tk.BooleanVar(master=top, value=on)
        r = (key, v, path, fr)
        grip = tk.Label(fr, text="☰", font=(FAM, 16, "bold"), fg="#475569", bg="white", cursor="fleur", padx=4)
        grip.pack(side=tk.LEFT, padx=(0, 6))
        ui.big_check(fr, v).pack(side=tk.LEFT)
        tg, fg_, bg_ = TAG.get(sec, ("附件", "#047857", "#D1FAE5"))
        tk.Label(fr, text=tg, font=(FAM, 11, "bold"), fg=fg_, bg=bg_, padx=6).pack(side=tk.LEFT, padx=(10, 0))
        name = os.path.basename(path)
        lb = tk.Label(fr, text=name, font=(FAM, 13, "bold"), fg=INK, bg="white", anchor="w", justify="left",
                      cursor="hand2")
        lb.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(8, 6))
        for w_, tv in ((grip, None), (lb, v)):
            w_.bind("<ButtonPress-1>", lambda e, r=r: press(e, r))
            w_.bind("<B1-Motion>", motion)
            w_.bind("<ButtonRelease-1>", lambda e, tv=tv: release(e, tv))
        ui.button(fr, "預覽", lambda p=path: open_or_focus(p), "ghost", padx=12, pady=2).pack(side=tk.RIGHT)
        tk.Label(fr, text=time.strftime("%m/%d %H:%M", time.localtime(os.path.getmtime(path))), font=(FAM, 12),
                 fg=INK2, bg="white").pack(side=tk.RIGHT, padx=(6, 10))
        if is_candidate(path):
            tk.Label(fr, text="⚠ 母地號候選・門牌待核", font=(FAM, 12, "bold"), fg=ORANGE, bg="white").pack(side=tk.RIGHT)
        v.trace_add("write", upd)
        rows.append(r)
    repack()

    def reset_order():
        rows.sort(key=lambda r: default_keys.index(r[0]))
        repack()
    rb = tk.Frame(body, bg=bg)
    rb.pack(fill=tk.X, pady=(8, 0))
    ui.button(rb, "↺ 回復預設順序（謄本→附件依編號→行情）", reset_order, "chip", BLUE).pack(side=tk.LEFT)

    def done(ok):
        if ok:
            files = [r[2] for r in rows if r[1].get()]
            if not files:
                ui.message(top, "合併列印", "沒有勾選任何檔案。")
                return
            res["v"] = (files, [r[0] for r in rows if not r[1].get()])
            keys = [r[0] for r in rows]
            try:
                if keys != default_keys or os.path.exists(order_path):
                    os.makedirs(os.path.dirname(order_path), exist_ok=True)
                    with open(order_path, "w", encoding="utf-8") as f:
                        json.dump(keys, f, ensure_ascii=False, indent=1)
            except Exception:
                pass
        top.destroy()
    btns = tk.Frame(foot, bg=foot.cget("bg"))
    btns.pack(side=tk.RIGHT)
    ui.button(btns, "取消", lambda: done(False), "ghost").pack(side=tk.LEFT, padx=(0, 8))
    go = ui.button(btns, "▶ 合併 999 份", lambda: done(True), "primary")
    go.pack(side=tk.LEFT)
    tk.Label(foot, text="「預覽」會用你的 PDF 程式打開該檔", font=(FAM, 12), fg=INK2, bg=foot.cget("bg")).pack(side=tk.LEFT)
    upd()
    top.protocol("WM_DELETE_WINDOW", lambda: done(False))
    top.bind("<Escape>", lambda e: done(False))
    top.update_idletasks()
    try:
        sc = max(1.0, top.winfo_fpixels("1i") / 96)
        W = min(int(900 * sc), top.winfo_screenwidth() - 40)
        H = min(int(860 * sc), top.winfo_screenheight() - 80)
        x = parent.winfo_rootx() + max(0, (parent.winfo_width() - W) // 2)
        W, H, x, y = ui.fit_in_work_area(top, W, H, max(0, x), max(0, parent.winfo_rooty()))   # 12-04 按鈕不被工作列蓋住
        top.geometry(f"{W}x{H}+{x}+{y}")
    except Exception:
        pass
    top.deiconify()
    top.grab_set()
    top.focus_set()
    parent.wait_window(top)
    return res["v"]


def open_window(root, on_finish=None, old_mode=None, on_line=None, tax_check=None, json_path=None, on_item=None):
    """on_line(text)：每一項的過程訊息也送一份到主程式的訊息欄(跟單獨執行時一樣看得到提示)
    tax_check()：謄本結構化有沒有問題(""=沒問題，否則是原因)；json_path()：目前選用的結構化 JSON
    on_item(key, 狀態)：每做完一項通知主程式(例：都市計畫、土增稅好了 → 開著的物件編輯器馬上帶入)"""
    def tax_problem():
        if not tax_check:
            return ""
        try:
            return tax_check() or ""
        except Exception:
            return ""

    def cur_json():
        try:
            p = json_path() if callable(json_path) else json_path
            return p if p and os.path.exists(p) else None
        except Exception:
            return None
    def say(t):
        if on_line:
            try:
                on_line(t)
            except Exception:
                pass

    case = _case()
    if not case:
        ui.message(root, "連續模式", "目前沒有案件（data.json 是空的），請先用地籍便民或快速建立案件建立案件。")
        return
    win = tk.Toplevel(root)
    win.title("連續模式・案件附件")
    ui.apply(win)
    sc = max(1.0, win.winfo_fpixels("1i") / 96)
    W, H = int(820 * sc), int(860 * sc)
    sw, sh = win.winfo_screenwidth(), win.winfo_screenheight()
    W, H = min(W, sw - 40), min(H, sh - 80)
    try:                                       # 跟其他子程式一樣：佔主程式左邊的空間(主程式固定在右側 1/3)，不蓋住主程式
        rx = root.winfo_x()
        if rx > 600:                           # 12-04 從螢幕最上面排到工作列上緣
            W, H, X, Y = ui.left_panel(win, rx - 10, rx, min_w=600, gap=10)
            win.geometry(f"{W}x{H}+{X}+{Y}")
        else:
            raise ValueError
    except (tk.TclError, ValueError):
        win.geometry(f"{W}x{H}+{(sw - W) // 2}+{max(0, (sh - H) // 2 - 20)}")
    win.transient(root)
    hdr = ui.header(win, "🧩 連續模式・案件附件", f"{case['title']}　勾選要抓的附件，按「開始」逐項自動完成")
    # 12-16 使用者：加一個縮小［－］→ 在背景繼續查，可以先去做地籍圖等別的事(這個視窗掛在主程式底下，沒有系統的縮小鈕)
    mini = [False]
    mini_btn = tk.Label(hdr, text="－ 縮小", font=(FAM, 13, "bold"), fg="white", bg="#0D47A1", cursor="hand2",
                        padx=12, pady=4)
    mini_btn.place(relx=1.0, x=-10, y=8, anchor="ne")
    mini_btn.bind("<Enter>", lambda e: mini_btn.configure(bg="#1565C0"))
    mini_btn.bind("<Leave>", lambda e: mini_btn.configure(bg="#0D47A1"))
    foot = ui.footer(win)
    # 12-09 使用者：下面按鈕列、進度區跟上面清單分不出來 → 各上淡淡的底色(按鈕列淡米色、進度區淡薄荷綠)
    FOOT_BG, PROG_BG, PROG_EDGE = "#EFE3CD", "#DCEFE5", "#A3CFBA"     # 12-09 第二次：太淡 → 再深一點點
    foot.configure(bg=FOOT_BG, highlightbackground="#D9C5A3")
    body, canvas = ui.scroll_body(win)
    bg = ui.BG

    # ---- 選項 ----
    opt = tk.Frame(body, bg=bg)
    opt.pack(fill=tk.X, pady=(0, 6))
    show_var = tk.BooleanVar(master=win, value=False)
    ui.big_check(opt, show_var).pack(side=tk.LEFT)
    tk.Label(opt, text="顯示瀏覽器視窗", font=(FAM, 14, "bold"), fg=INK, bg=bg).pack(side=tk.LEFT, padx=(6, 4))
    tk.Label(opt, text="（不勾＝背景執行，比較快、不干擾你做別的事）", font=(FAM, 12), fg=INK2, bg=bg).pack(side=tk.LEFT)
    opt2 = tk.Frame(body, bg=bg)
    opt2.pack(fill=tk.X, pady=(0, 8))
    tk.Label(opt2, text="實價登錄查：", font=(FAM, 14, "bold"), fg=INK, bg=bg).pack(side=tk.LEFT)
    deal_var = tk.StringVar(master=win, value=_deal_default(case))
    ttk.Combobox(opt2, textvariable=deal_var, values=["買賣", "租賃", "兩者"], state="readonly", width=6,
                 font=(FAM, 13)).pack(side=tk.LEFT, padx=6)
    tk.Label(opt2, text="（依物件編輯器的交易類型預選）", font=(FAM, 12), fg=INK2, bg=bg).pack(side=tk.LEFT)

    opt3 = tk.Frame(body, bg=bg)
    opt3.pack(fill=tk.X, pady=(0, 8))
    duplex_var = tk.BooleanVar(master=win, value=False)
    ui.big_check(opt3, duplex_var).pack(side=tk.LEFT)
    tk.Label(opt3, text="合併列印時每份文件從新的一張紙開始", font=(FAM, 14, "bold"), fg=INK, bg=bg).pack(side=tk.LEFT, padx=(6, 4))
    tk.Label(opt3, text="（單數頁的文件後面會補空白頁；不勾＝直接接著印，不浪費紙）", font=(FAM, 12), fg=INK2, bg=bg).pack(side=tk.LEFT)

    opt4 = tk.Frame(body, bg=bg)
    opt4.pack(fill=tk.X, pady=(0, 8))
    auto_var = tk.BooleanVar(master=win, value=bool(pref("auto_mini")))
    ui.big_check(opt4, auto_var).pack(side=tk.LEFT)
    tk.Label(opt4, text="按「開始」後自動縮小", font=(FAM, 14, "bold"), fg=INK, bg=bg).pack(side=tk.LEFT, padx=(6, 4))
    tk.Label(opt4, text="（背景查，可以先去做別的事，查好會通知你；不勾＝開始後再問你）", font=(FAM, 12), fg=INK2,
             bg=bg).pack(side=tk.LEFT)
    auto_var.trace_add("write", lambda *_: set_pref("auto_mini", bool(auto_var.get())))

    # 12-10 使用者：謄本轉好、選完所有權人 → 自動打開這裡，提醒先看哪些要查，再問要不要開始
    intro_box = tk.Frame(body, bg=bg)
    intro_box.pack(fill=tk.X, before=opt)

    rows = {}

    def status_text(item):
        if not applicable(item, case["city"]):
            return "— 這個縣市不適用", MUTED
        fs = found_files(item, case)
        if fs and item["key"] == "zcert" and zcert_record(case).get("missing"):     # 地號分好幾個地段，有的還沒下載
            return f"◐ 還缺 {len(zcert_record(case)['missing'])} 件（單跑接著下載）", ORANGE
        if fs:
            t = max(os.path.getmtime(x) for x in fs)
            return f"✓ 已有（{time.strftime('%m/%d %H:%M', time.localtime(t))}）", GREEN
        cf = candidate_files(item, case)
        if cf:                                        # 12-26 Dot：只有母地號候選 → 不算完成
            return f"◐ 母地號候選 {len(cf)} 張・門牌待核", ORANGE
        if item["key"] == "zcert":
            rc = zcert_record(case)
            ap = rc.get("tainan_applied") or rc.get("kaohsiung_applied")
            if ap:
                return f"⏳ {ap[5:].replace('-', '/')} 已申請，等核發", BLUE
            return "— 需要時再申請", INK2
        t = nodata_at(item, case)
        if t:
            return f"— 查無資料（{time.strftime('%m/%d %H:%M', time.localtime(t))}）", INK2
        if not_needed(item, case, cur_json()):
            return "— 可以不用查", INK2
        return "□ 還沒查", ORANGE

    def open_done(item, e):
        """點「✓ 已有」：一個檔就直接開；好幾個(例：使照有好幾張)就跳小選單挑，最下面可開所在資料夾"""
        fs = sorted(found_files(item, case), key=os.path.getmtime, reverse=True)
        cf = sorted(candidate_files(item, case), key=os.path.getmtime, reverse=True)
        if not fs and not cf:
            return

        def _open(p):
            try:
                os.startfile(p)
            except Exception as ex:
                ui.message(win, "打開檔案", f"打不開：{os.path.basename(p)}\n{ex}", kind="warn")

        def _confirm(p):                              # 12-26 Dot：使用者自己對過門牌才轉正式
            if not ui.message(win, "門牌核對", f"{os.path.basename(p)}\n\n這張是用分割前的母地號查到的。\n"
                              "你已經對過門牌、起造人、樓層，確定是這一戶嗎？\n\n按「確定」會改成正式檔名，算「已有使用執照」。",
                              kind="ask"):
                return
            try:
                confirm_candidate(p)
            except OSError as ex:
                ui.message(win, "門牌核對", f"改檔名失敗（檔案可能開著）：\n{ex}", kind="warn")
                return
            R = rows.get(item["key"])
            if R:
                st_, col_ = status_text(item)
                R["status"].configure(text=st_, fg=col_)
                R["view"]()
        if len(fs) == 1 and not cf:
            _open(fs[0])
            return
        m = tk.Menu(win, tearoff=0, font=(FAM, 13))
        for p in fs[:20]:
            m.add_command(label="📄 " + os.path.basename(p), command=lambda p=p: _open(p))
        for p in cf[:20]:
            m.add_command(label="⚠ " + os.path.basename(p) + "（門牌待核）", command=lambda p=p: _open(p))
        if cf:
            m.add_separator()
            for p in cf[:20]:
                m.add_command(label="✓ 門牌對過了，是這一戶：" + os.path.basename(p).replace(PARENT_MARK + "-", ""),
                              command=lambda p=p: _confirm(p))
        m.add_separator()
        if not fs:
            fs = cf
        m.add_command(label="📂 開啟所在資料夾", command=lambda: _open(os.path.dirname(fs[0])))
        m.tk_popup(e.x_root, e.y_root)

    def add_row(parent, item, warn=False, default=None):
        ok = applicable(item, case["city"])
        locked = bool(item.get("json") and ok and tax_reason)      # 土增稅沒有這案的結構化資料：不能選
        skip = "" if found_files(item, case) else not_needed(item, case, cur_json())
        cant = item["key"] == "ktax" and bool(skip)                  # 統一編號遮住：高雄市版跑了也算不出來
        ok = ok and not locked and not cant
        st, col = status_text(item)
        todo = ok and st.startswith("□")                             # 缺的：整行淡橘底＋橘框，一眼看到
        rb = TODO_BG if todo else "white"
        fr = tk.Frame(parent, bg=rb, highlightthickness=2 if todo else 1,
                      highlightbackground=ORANGE if todo else "#CBD5E1", padx=10, pady=6)
        fr.pack(fill=tk.X, pady=3)
        over = limited(item, case["city"])
        dv = ok and not found_files(item, case) and not nodata_at(item, case) and not warn and not over and not skip \
            and not candidate_files(item, case)       # 有母地號候選：先對門牌，不要預設重跑
        if default is not None:
            dv = dv and default
        v = tk.BooleanVar(master=win, value=dv)
        cb = ui.big_check(fr, v, enabled=ok)
        cb.pack(side=tk.LEFT)
        mid = tk.Frame(fr, bg=rb)
        mid.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(10, 0))
        nm = tk.Frame(mid, bg=rb)
        nm.pack(anchor="w")
        tk.Label(nm, text=item["name"], font=(FAM, 15, "bold"), fg=INK if ok else MUTED, bg=rb, anchor="w").pack(side=tk.LEFT)
        if ok and item["key"] != "zcert":            # 要繳費的那項時間看人，不估
            tk.Label(nm, text=f"　⏱ 約 {fmt_sec(est_sec(item['key']))}", font=(FAM, 11), fg=INK2, bg=rb).pack(side=tk.LEFT)
        if over:
            tk.Label(mid, text=f"{item['home']}以外有查詢限制，只有當月免費區查得到；要查請自己勾", font=(FAM, 11),
                     fg=ORANGE, bg=rb, anchor="w").pack(anchor="w")
        if item.get("note"):
            tk.Label(mid, text=item["note"], font=(FAM, 11), fg=ORANGE if warn else INK2, bg=rb, anchor="w").pack(anchor="w")
        if skip and not locked:
            tk.Label(mid, text="ⓘ " + skip, font=(FAM, 12, "bold"), fg=BLUE, bg=rb, anchor="w").pack(anchor="w")
        if locked:
            tk.Label(mid, text="⚠ " + tax_reason, font=(FAM, 12, "bold"), fg=RED, bg=rb, anchor="w", justify="left",
                     wraplength=max(300, W - 380)).pack(anchor="w")
        sl = tk.Label(fr, text=st, font=(FAM, 13, "bold"), fg=col, bg=rb, width=22, anchor="e")
        sl.pack(side=tk.LEFT, padx=(6, 6))
        # 「✓ 已有」可以點：直接打開做好的檔案看(好幾個檔就列出來挑)，才知道做得對不對
        sl.bind("<Enter>", lambda e, it=item, sl=sl: sl.configure(
            cursor="hand2", font=(FAM, 13, "bold", "underline")) if found_files(it, case) or candidate_files(it, case) else None)
        sl.bind("<Leave>", lambda e, sl=sl: sl.configure(cursor="", font=(FAM, 13, "bold")))
        sl.bind("<Button-1>", lambda e, it=item: open_done(it, e))
        vbox = tk.Frame(fr, bg=rb)                   # 有檔案才出現的「📄 看檔案」綠色按鈕(比點狀態字明顯)
        vbox.pack(side=tk.LEFT, padx=(0, 6))

        def show_view(it=item, vbox=vbox):
            for w in vbox.winfo_children():
                w.destroy()
            have = found_files(it, case)
            if have or candidate_files(it, case):
                vb = ui.button(vbox, "📄 看檔案" if have else "📄 對門牌", None, "chip", GREEN if have else ORANGE,
                               font=(FAM, 13, "bold"), padx=10, pady=2)
                vb.command = lambda vb=vb: open_done(it, type("E", (), dict(
                    x_root=vb.winfo_rootx(), y_root=vb.winfo_rooty() + vb.winfo_height()))())
                vb.pack()
        show_view()
        b = ui.button(fr, "單跑", lambda it=item: start([it]), "ghost", padx=10, pady=2)
        if ok:
            b.pack(side=tk.LEFT)
        rows[item["key"]] = dict(var=v, status=sl, frame=fr, item=item, ok=ok, view=show_view, btn=b)
        R = rows[item["key"]]

        def paint(bg, border, thick=2, R=R, fr=fr):
            for w in [fr, cb, mid, nm, sl, vbox] + [w for x in (mid, nm, vbox) for w in x.winfo_children()]:
                try:
                    w.configure(bg=bg)
                except tk.TclError:
                    pass
            fr.configure(highlightthickness=thick, highlightbackground=border)

        def plain(R=R):
            """跑完(有檔或查無)：這行恢復白底"""
            R["run"] = False
            paint("white", "#CBD5E1", 1)

        def failed(R=R):
            R["run"] = False
            paint(FAIL_BG, RED)

        def running(R=R, sl=sl):
            """執行中：整行淡藍底、外框藍色一閃一閃，右邊秒數一直跳"""
            R["run"] = True
            t0 = time.time()

            def pulse(n=0):
                if not R.get("run"):
                    return
                try:
                    paint(RUN_BG[n % 2], BLUE if n % 2 == 0 else "#7FB2F0", 3)
                    sl.configure(text=f"⏳ 執行中 {fmt_sec(time.time() - t0)}", fg=BLUE)
                    win.after(600, pulse, n + 1)
                except tk.TclError:
                    pass
            pulse()
        R.update(plain=plain, failed=failed, running=running)
        v.trace_add("write", lambda *_: upd_total())
        if ok and item["key"] not in INTERACTIVE:
            v.trace_add("write", lambda *_: sync_all())
        if item["key"] == "zcert" and ok:           # 申請人：顯示目前設定＋修改
            ap_row = tk.Frame(mid, bg=rb)
            ap_row.pack(anchor="w", pady=(2, 0))
            ap_lbl = tk.Label(ap_row, text="", font=(FAM, 12, "bold"), fg=INK, bg=rb)
            ap_lbl.pack(side=tk.LEFT)

            def ap_show(ap_lbl=ap_lbl):
                a = load_applicant()
                ap_lbl.configure(text=f"申請人：{a['name']}　{a['phone']}" if a["name"] else "申請人：還沒設定",
                                 fg=INK if a["name"] else RED)
            ap_show()
            ui.button(ap_row, "✎ 申請人", lambda: (applicant_dialog(win), ap_show()), "ghost", padx=8, pady=0).pack(
                side=tk.LEFT, padx=(8, 0))

            def z_check(*_):
                if v.get():
                    if not load_applicant()["name"] and not applicant_dialog(win):
                        v.set(False)
                        return
                    ap_show()
                    if not zcert_intro(win, case["city"]):
                        v.set(False)
            v.trace_add("write", z_check)
        if warn:
            def on_check(*_):
                if v.get():
                    ui.message(win, "全國土地使用分區",
                               "這個網站有「真人驗證」（Cloudflare），一定要你自己在瀏覽器上點驗證。\n\n"
                               "勾選後，它會等其他項目全部跑完，最後才單獨開瀏覽器視窗，"
                               "請在電腦前完成驗證，再按這裡的「繼續」。")
            v.trace_add("write", on_check)

    # ---- 全選／全不選(全國土地使用分區要真人驗證，不跟著全選) ----
    all_row = tk.Frame(body, bg=bg)
    all_row.pack(fill=tk.X, pady=(2, 0))
    all_var = tk.BooleanVar(master=win, value=False)
    _sync = [False]

    def _pickable():
        return [r for k, r in rows.items() if k not in INTERACTIVE and r["ok"]]

    def on_all(*_):
        if _sync[0]:
            return
        _sync[0] = True
        for r in _pickable():
            r["var"].set(all_var.get())
        _sync[0] = False

    def sync_all():
        if _sync[0]:
            return
        _sync[0] = True
        ps = _pickable()
        all_var.set(bool(ps) and all(r["var"].get() for r in ps))
        _sync[0] = False
    ui.big_check(all_row, all_var).pack(side=tk.LEFT)
    tk.Label(all_row, text="全選／全不選", font=(FAM, 14, "bold"), fg=INK, bg=bg).pack(side=tk.LEFT, padx=(6, 4))
    tk.Label(all_row, text="（不含最下面要你操作的項目）", font=(FAM, 12), fg=INK2, bg=bg).pack(side=tk.LEFT)
    total_lbl = tk.Label(all_row, text="", font=(FAM, 13, "bold"), fg=BLUE, bg=bg)
    total_lbl.pack(side=tk.RIGHT)

    run_box = [None]
    merge_box = [None]

    def refresh_run():
        """「開始」：執行中或沒勾任何項目時變灰"""
        if run_box[0] is not None:
            run_box[0].set_enabled(not runner_box[0] and any(r["var"].get() for r in rows.values()))
        # 12-21 使用者：附件開始查了，「合併列印」還在(按了只會說還在抓)→ 查的時候藏起來，查完(或停止)才出現
        mb = merge_box[0]
        if mb is not None:
            try:
                if runner_box[0]:
                    mb.pack_forget()
                elif not mb.winfo_manager():
                    mb.pack(side=tk.LEFT)
            except tk.TclError:
                pass

    def upd_total():
        ks = [k for k, r in rows.items() if r["var"].get() and applicable(r["item"], case["city"])]
        refresh_run()
        try:
            total_lbl.configure(text=f"勾了 {len(ks)} 項，預估約 {fmt_sec(sum(est_sec(k) for k in ks))}" if ks else "")
        except tk.TclError:
            pass
    all_var.trace_add("write", on_all)

    tax_reason = tax_problem() or ("" if cur_json() else "要先調謄本、做完謄本結構化才能試算")
    tk.Label(body, text="土地增值稅（用謄本結構化資料計算）", font=(FAM, 16, "bold"), fg=BLUE, bg=bg, anchor="w").pack(
        fill=tk.X, pady=(6, 2))
    lst0 = tk.Frame(body, bg=bg)
    lst0.pack(fill=tk.X)
    for it in TAX:                                   # 預設只勾財政部；結構化資料不是這個案件就都不勾
        add_row(lst0, it, default=(it["key"] == "ftax" and not tax_reason))
    tk.Label(body, text="自動完成（背景執行）", font=(FAM, 16, "bold"), fg=BLUE, bg=bg, anchor="w").pack(fill=tk.X, pady=(14, 2))
    lst = tk.Frame(body, bg=bg)
    lst.pack(fill=tk.X)
    for it in ITEMS:
        add_row(lst, it)
    tk.Label(body, text="需要你操作（最後單獨跑）", font=(FAM, 16, "bold"), fg=ORANGE, bg=bg, anchor="w").pack(fill=tk.X, pady=(14, 2))
    lst2 = tk.Frame(body, bg=bg)
    lst2.pack(fill=tk.X)
    add_row(lst2, LUZ, warn=True)
    add_row(lst2, ZCERT, default=False)
    sync_all()
    upd_total()
    tk.Label(body, text="按綠色「📄 看檔案」可以直接打開做好的檔案檢查。已經有檔案的預設不勾；要重抓就勾起來或按「單跑」。"
                                          "檔案存到案件資料夾的 1.基本資料、3.行情；使用分區證明存 0.謄本。",
             font=(FAM, 12), fg=INK2, bg=bg, wraplength=W - 80, justify="left").pack(anchor="w", pady=(10, 0))

    # ---- 進度區(固定在下方，背景執行時看得到在做什麼) ----
    prog = tk.Frame(win, bg=PROG_BG, highlightthickness=1, highlightbackground=PROG_EDGE, padx=14, pady=10)
    prog_lbl = tk.Label(prog, text="", font=(FAM, 15, "bold"), fg=INK, bg=PROG_BG, anchor="w", justify="left")
    prog_lbl.pack(fill=tk.X)
    bar_item = ttk.Progressbar(prog, mode="indeterminate")
    bar_item.pack(fill=tk.X, pady=(6, 2))
    bar_all = ttk.Progressbar(prog, mode="determinate")
    bar_all.pack(fill=tk.X, pady=(2, 4))
    line_lbl = tk.Label(prog, text="", font=(FAM, 11), fg=INK2, bg=PROG_BG, anchor="w", justify="left", wraplength=W - 80)
    line_lbl.pack(fill=tk.X)
    ask_box = tk.Frame(prog, bg=PROG_BG)                # 12-16 開始後問要不要縮小
    ask_box.pack(fill=tk.X)
    cont_btn = ui.button(prog, "畫面好了，截圖 ▶", lambda: runner_box[0] and runner_box[0].send(""), "primary")
    float_box = [None]

    def show_float(name, key="luz"):
        """要人操作的項目(全國土地使用分區)：右下角永遠在最上層的小提示框，不會被瀏覽器蓋住。
        連續模式視窗先藏起來：它掛在主程式底下，點主程式時會跟著跳出來擋住瀏覽器"""
        hide_float(restore=False)
        try:
            win.withdraw()
        except tk.TclError:
            pass
        f = tk.Toplevel(root)
        f.title("連續模式：需要你操作")
        f.attributes("-topmost", True)               # 一出現先頂到前面；12-11 使用者：不能一直在最上面擋別的程式
        f.after(600, lambda: f.winfo_exists() and f.attributes("-topmost", False))
        f.configure(bg="#FFF4E5", highlightthickness=2, highlightbackground="#E58135")
        tk.Label(f, text=f"🖐 {name}", font=(FAM, 16, "bold"), fg="#7C2D12", bg="#FFF4E5").pack(anchor="w", padx=16, pady=(12, 4))
        tip = ("1. 程式會在左邊瀏覽器自動登入、填好、送出申請，帶你到繳費頁\n"
               "2. 你在瀏覽器繳費（信用卡或行動支付），繳完按「繳好了」\n"
               "3. 程式卡住時照下面這行的提示做；不申請就按「這次不申請」") if key == "zcert" else \
              ("1. 在瀏覽器按左邊【定位】（有驗證就點一下勾選框）\n"
               "2. 按工具列【查詢】，在地圖紅色錨點上點一下\n"
               "3. 左邊出現分區資訊、畫面調好，再按下面的按鈕（多筆會一筆一筆來）")
        tk.Label(f, text=tip, font=(FAM, 13), fg="#1C1917", bg="#FFF4E5", justify="left").pack(anchor="w", padx=16)
        f._stage = None
        if key == "zcert":                              # 現在輪到誰：程式在做(灰)／換你做(綠、橘、藍)，大字一眼看懂
            f._stage = tk.Label(f, text="", font=(FAM, 15, "bold"), fg="white", bg="#6B7280", wraplength=560,
                                justify="left", anchor="w", padx=10, pady=6)
            f._stage.pack(fill=tk.X, padx=16, pady=(8, 0))
        f._line = tk.Label(f, text="", font=(FAM, 11), fg="#57534E", bg="#FFF4E5", wraplength=380, justify="left",
                           height=2, anchor="nw")      # 固定兩行高：訊息再長也不會把按鈕擠出框外
        f._line.pack(anchor="w", padx=16, pady=(6, 0))
        fb = tk.Frame(f, bg="#FFF4E5")
        fb.pack(fill=tk.X, padx=16, pady=12)
        f._go_box = tk.Frame(fb, bg="#FFF4E5")
        f._go_box.pack(side=tk.RIGHT)
        f._go = ui.button(f._go_box, "畫面好了，截圖 ▶", lambda: runner_box[0] and runner_box[0].send(""), "primary")
        f._go.pack()
        if key == "zcert":
            ui.button(fb, "這次不申請", lambda: press(f, "q"), "ghost").pack(side=tk.RIGHT, padx=8)
            set_step(f, "程式處理中，請稍候…", "", "busy")
        f.update_idletasks()
        w, h = max(f.winfo_reqwidth(), 420), f.winfo_reqheight()
        f.geometry(f"{w}x{h}+{f.winfo_screenwidth() - w - 24}+{f.winfo_screenheight() - h - 70}")
        f.protocol("WM_DELETE_WINDOW", lambda: None)            # 不讓它被誤關(做完會自己關)
        float_box[0] = f

    STEP_COLORS = {"green": "#2E8B57", "orange": "#E58135", "blue": "#1E64C8", "busy": "#6B7280"}

    def set_step(f, stage, btn, color):
        """子程式說「現在輪到誰」(STEP: 說明|按鈕字|顏色)：換大字說明的底色、按鈕文字和顏色；busy＝程式在做，按鈕變灰不能按"""
        c = STEP_COLORS.get(color, STEP_COLORS["blue"])
        if f._stage is not None:
            f._stage.configure(text=("⏳ " if color == "busy" else "👉 ") + stage, bg=c)
        try:
            f._go.destroy()
        except Exception:
            pass
        f._go = ui.button(f._go_box, btn or "請稍候", lambda: press(f, ""), "primary", color=c)
        f._go.pack()
        if color == "busy":
            f._go.set_enabled(False)
        try:
            f.update_idletasks()
            w, h = max(f.winfo_reqwidth(), 420), f.winfo_reqheight()
            f.geometry(f"{w}x{h}+{f.winfo_screenwidth() - w - 24}+{f.winfo_screenheight() - h - 70}")
        except tk.TclError:
            pass

    def press(f, ans):
        """提示框按鈕：送出答案後立刻切成灰色「處理中」，不用等子程式回話(不然看起來像沒按到、會按第二次)"""
        if runner_box[0]:
            runner_box[0].send(ans)
        if f._stage is not None:
            set_step(f, "好的，這次不申請，正在結束…" if ans == "q" else "程式處理中，請稍候…", "", "busy")

    def hide_float(restore=True):
        if float_box[0] is not None:
            try:
                float_box[0].destroy()
            except Exception:
                pass
            float_box[0] = None
        if restore and not mini[0]:                      # 這一項做完：連續模式視窗再叫回來(使用者縮小的就不叫)
            try:
                if win.state() == "withdrawn":
                    win.deiconify()
            except tk.TclError:
                pass

    q = queue.Queue()
    runner_box = [None]
    state = {"done": 0, "total": 0, "cur": None, "results": []}
    btns = tk.Frame(foot, bg=foot.cget("bg"))
    btns.pack(side=tk.RIGHT)

    def start(sel=None):
        if runner_box[0]:
            return
        items = sel or [r["item"] for r in rows.values() if r["var"].get() and applicable(r["item"], case["city"])]
        if not items:
            ui.message(win, "連續模式", "沒有勾選任何項目。")
            return
        order = [i["key"] for i in TAX + ITEMS] + list(INTERACTIVE)
        items.sort(key=lambda i: order.index(i["key"]))
        if any(i["key"] == "zcert" for i in items) and not load_applicant()["name"]:
            if not applicant_dialog(win):
                items = [i for i in items if i["key"] != "zcert"]
                if not items:
                    return
        jp = None
        if any(i.get("json") for i in items):        # 土增稅：再檢查一次謄本結構化(可能剛在主程式重做過)
            reason = tax_problem() or ("" if cur_json() else "找不到這個案件的謄本結構化資料")
            others = [i for i in items if not i.get("json")]
            if reason:
                if not others:
                    ui.message(win, "土增稅", f"⚠ {reason}\n\n土地增值稅要用這個案件的「謄本結構化」資料才算得出來，"
                                              "請先到【謄本與土增稅】做謄本結構化，再回來執行。", kind="warn")
                    return
                if not ui.message(win, "土增稅", f"⚠ {reason}\n\n土地增值稅要用這個案件的「謄本結構化」資料才算得出來。\n"
                                                 "要先略過土增稅，其他項目照跑嗎？", kind="ask",
                                  ok="略過土增稅，其他照跑", cancel="取消"):
                    return
                for i in items:
                    if i.get("json"):
                        rows[i["key"]]["var"].set(False)
                        rows[i["key"]]["status"].configure(text="✗ 結構化不是這個案件", fg=RED)
                items = others
            else:
                jp = cur_json()
                say(f"[連續模式] 土增稅使用結構化資料：{os.path.basename(jp)}")
        state.update(done=0, total=len(items), results=[], t_all=time.time(), left=[i["key"] for i in items], title="", running=[])
        prog.pack(fill=tk.X, side=tk.BOTTOM, before=foot)
        bar_all.configure(maximum=len(items), value=0)
        r = Runner(case, items, show_var.get(), deal_var.get(), q, json_path=jp)
        runner_box[0] = ACTIVE[0] = r
        STATUS.clear()
        STATUS.update(done=0, total=len(items), left=list(state["left"]), wait="", mini=mini[0],
                      sec=sum(est_sec(i["key"]) for i in items) // PARALLEL,
                      names={i["key"]: i["name"] for i in items})
        refresh_run()
        threading.Thread(target=r.run, daemon=True).start()
        ask_mini(STATUS["sec"], [i for i in items if i["key"] in INTERACTIVE])

    def ask_mini(sec, inter):
        """12-16 開始後問要不要縮小去做別的事(記住「以後直接縮小」就不問)"""
        for c in ask_box.winfo_children():
            c.destroy()
        if mini[0] or sec < 45 or show_var.get():      # 很快就好、已縮小、要看瀏覽器的 → 不問
            return
        if auto_var.get():
            win.after(600, lambda: (minimize(auto=True), auto_note()))
            return
        box = tk.Frame(ask_box, bg="#FFF4C2", highlightthickness=1, highlightbackground="#E0B300", padx=12, pady=8)
        box.pack(fill=tk.X, pady=(8, 0))
        t = (f"⏳ 這次大約要 {fmt_sec(sec)}，會在背景自己查，不用盯著。\n"
             "要不要先縮小，去做別的事（例如地籍圖標註、整理照片）？查好會跳通知告訴你花了多久。")
        if inter:
            t += "\n（最後「" + "、".join(i["name"] for i in inter) + "」要你操作，輪到時會跳提示框叫你）"
        tk.Label(box, text=t, font=(FAM, 13), fg=INK, bg="#FFF4C2", justify="left", anchor="w",
                 wraplength=max(300, W - 110)).pack(fill=tk.X)
        row = tk.Frame(box, bg="#FFF4C2")
        row.pack(fill=tk.X, pady=(6, 0))
        ui.button(row, "－ 縮小，去做別的事", lambda: minimize(), "primary", font=(FAM, 14, "bold")).pack(side=tk.LEFT)
        ui.button(row, "留在這裡看", lambda: [c.destroy() for c in ask_box.winfo_children()], "ghost").pack(
            side=tk.LEFT, padx=(10, 0))

        def always():
            auto_var.set(True)
            say("[連續模式] 好，以後按「開始」就直接縮小（要改回來：叫回附件清單，下面黃色那格按「不要自動縮小」）")
            minimize()
            auto_note()
        ui.button(row, "以後都直接縮小", always, "ghost").pack(side=tk.LEFT, padx=(10, 0))

    def auto_note():
        """12-21 使用者：按了「以後都直接縮小」，之後要去哪裡改回來？
        → 設成自動縮小時，清單下面黃色那格留一行說明＋「不要自動縮小」按鈕(叫回清單就看得到，不用捲到最上面找勾)"""
        if not auto_var.get():
            return
        try:
            for c in ask_box.winfo_children():
                c.destroy()
            box = tk.Frame(ask_box, bg="#FFF4C2", highlightthickness=1, highlightbackground="#E0B300", padx=12, pady=6)
            box.pack(fill=tk.X, pady=(8, 0))
            tk.Label(box, text="已設定：按「開始」後自動縮小（在背景查，查好會通知你）", font=(FAM, 13), fg=INK,
                     bg="#FFF4C2", anchor="w").pack(side=tk.LEFT)

            def undo():
                auto_var.set(False)
                for c in ask_box.winfo_children():
                    c.destroy()
                say("[連續模式] 好，以後按「開始」不自動縮小，會先問你")
            ui.button(box, "不要自動縮小", undo, "ghost").pack(side=tk.LEFT, padx=(10, 0))
        except tk.TclError:
            pass

    def minimize(auto=False):
        """縮小：視窗藏起來，背景照跑；主程式大卡片「附件查詢」那一步顯示進度，按「📋 清單」叫回來"""
        for c in ask_box.winfo_children():
            c.destroy()
        mini[0] = True
        if STATUS:
            STATUS["mini"] = True
        try:
            win.withdraw()
        except tk.TclError:
            return
        if runner_box[0]:
            say(("[連續模式] 已自動縮小（你設定了以後都直接縮小）" if auto else "[連續模式] 附件清單縮小了") +
                f"，在背景繼續查（大約還要 {fmt_sec(STATUS.get('sec', 0))}）。查好會通知你；"
                "要看進度：主畫面「附件查詢」那一步按「📋 清單」")
        else:
            say("[連續模式] 附件清單縮小了；要再打開：主畫面「附件查詢」那一步按「📋 清單」")

    def restore(e=None):
        """被叫回來(主程式 deiconify)：不算縮小了"""
        if e is not None and e.widget is not win:
            return
        mini[0] = False
        if STATUS:
            STATUS["mini"] = False
    win.bind("<Map>", restore, add="+")
    mini_btn.bind("<Button-1>", lambda e: minimize())

    def stop():
        if runner_box[0]:
            runner_box[0].stop = True
            prog_lbl.configure(text="正在停止…（等目前這一項結束）")

    def row_stop_btn(key, on):
        """12-07 使用者：單跑之後找不到地方停 → 正在跑的那一列，「單跑」直接變紅色「停止」"""
        b = rows.get(key, {}).get("btn")
        if b is None:
            return
        try:
            if on:
                if not hasattr(b, "_run_orig"):
                    b._run_orig = (b.command, b.itemcget(b._text, "text"), b.itemcget(b._text, "fill"))
                b.command = stop
                b.itemconfigure(b._text, text="停止", fill=RED)
            elif hasattr(b, "_run_orig"):
                b.command, txt, fg = b._run_orig
                del b._run_orig
                b.itemconfigure(b._text, text=txt, fill=fg)
        except tk.TclError:
            pass

    def run_title():
        names = [rows[k]["item"]["name"] for k in state.get("running", [])]
        return f"已完成 {state.get('done', 0)}/{state.get('total', 0)} 項｜同時在跑：" + "、".join(names)

    def time_line(key, sec):
        """全部已用，還剩約幾分(同時跑 PARALLEL 項，剩下的時間大約除以 PARALLEL)"""
        used = time.time() - state.get("t_all", time.time())
        rest = (sum(est_sec(k) for k in state.get("left", []) if k != key) + max(0, est_sec(key) - sec)) / PARALLEL
        return f"全部已 {fmt_sec(used)}，還剩約 {fmt_sec(rest)}"

    def pump():
        try:
            while True:
                m = q.get_nowait()
                kind = m[0]
                if kind == "start":
                    _, key, n, total, inter = m
                    state["cur"] = key
                    state.setdefault("running", []).append(key)
                    if inter:
                        STATUS["wait"] = "要你操作"
                    rows[key]["status"].configure(text="⏳ 執行中…", fg=BLUE)
                    row_stop_btn(key, True)
                    rows[key]["running"]()
                    rows[key]["frame"].configure(highlightbackground=BLUE, highlightthickness=2)
                    state["title"] = run_title()
                    prog_lbl.configure(text=state["title"] + "\n" + time_line(key, 0))
                    bar_item.start(12)
                    say(f"[連續模式] 第 {n}/{total} 項：{rows[key]['item']['name']} 開始")
                    if inter and key == "zcert":
                        say("  🖐 程式會自動填好送出申請，到繳費頁再換你操作（繳費一定是你自己按）")
                        show_float(rows[key]['item']['name'], key)
                    elif inter:
                        cont_btn.pack(anchor="w", pady=(6, 0))
                        line_lbl.configure(text="已開啟瀏覽器：請完成查詢，分區資訊出現、畫面調好後按「畫面好了，截圖」")
                        say("  🖐 需要你操作：在瀏覽器完成查詢，分區資訊出現、畫面調好後，按右下角提示框的「畫面好了，截圖」")
                        show_float(rows[key]['item']['name'])
                elif kind == "tick":
                    _, key, sec = m
                    if key == state["cur"]:
                        prog_lbl.configure(text=state["title"] + "\n" + time_line(key, sec))
                        STATUS["sec"] = int((sum(est_sec(k) for k in state.get("left", []) if k != key)
                                             + max(0, est_sec(key) - sec)) / PARALLEL)
                elif kind == "line" and m[2].startswith("STEP:"):     # 子程式說「現在輪到誰」→ 只改提示框，不進訊息欄
                    if float_box[0] is not None:
                        try:
                            set_step(float_box[0], *(m[2][5:].strip().split("|") + ["", ""])[:3])
                        except Exception:
                            pass
                elif kind == "line":
                    tag =f"【{rows[m[1]]['item']['name'][3:] if rows[m[1]]['item']['name'][:2].isdigit() else rows[m[1]]['item']['name']}】" \
                        if len(state.get("running", [])) > 1 and m[1] in rows else ""     # 同時跑好幾項：每行標是哪一項
                    line_lbl.configure(text="→ " + tag + m[2][:120])
                    say("  " + tag + m[2])
                    if float_box[0] is not None:
                        try:
                            _t = m[2].strip().strip("═=─-—").strip()      # 分隔線不顯示(會撐高提示框、擠掉按鈕)
                            if _t:
                                float_box[0]._line.configure(text="→ " + (_t[:44] + "…" if len(_t) > 45 else _t))
                        except Exception:
                            pass
                elif kind == "end":
                    _, key, st, msg, sec = m
                    row_stop_btn(key, False)
                    if key in state.get("running", []):
                        state["running"].remove(key)
                    if state.get("running"):                  # 還有別項在跑
                        state["cur"] = state["running"][-1]
                        state["title"] = run_title()
                    else:
                        bar_item.stop()
                    cont_btn.pack_forget()
                    hide_float()
                    _txt = {"done": "✓ 完成", "nodata": "— 官方查無資料", "stopped": "■ 已停止",
                            "pending": "⏳ 等核發", "skipped": "— 這次不申請"}.get(st, "✗ 失敗")
                    if st in ("done", "nodata") and key not in INTERACTIVE:        # 要人操作的不記(等人的時間不準)
                        record_sec(key, sec)
                    if key in state.get("left", []):
                        state["left"].remove(key)
                    say(f"[連續模式] {rows[key]['item']['name']}：{_txt}（{sec} 秒）" + (f"　{msg}" if msg else ""))
                    state["done"] += 1
                    bar_all.configure(value=state["done"])
                    rows[key]["frame"].configure(highlightbackground="#CBD5E1", highlightthickness=1)
                    rows[key]["view"]()
                    if st == "done":
                        rows[key]["status"].configure(text=f"✓ 完成（{sec} 秒）" + (" ⚠" if msg else ""), fg=GREEN)
                        rows[key]["plain"]()
                        rows[key]["var"].set(False)
                    elif st in ("pending", "skipped"):
                        rows[key]["status"].configure(text=_txt, fg=BLUE if st == "pending" else INK2)
                        rows[key]["plain"]()
                        rows[key]["var"].set(False)
                    elif st == "nodata":
                        rows[key]["status"].configure(text="— 官方查無資料", fg=INK2)
                        rows[key]["plain"]()
                        rows[key]["var"].set(False)
                    else:
                        rows[key]["status"].configure(text=f"✗ {msg[:18]}", fg=RED)
                        rows[key]["failed"]()
                    state["results"].append((rows[key]["item"]["name"], st, msg))
                    STATUS.update(done=state["done"], left=list(state.get("left", [])), wait="")
                    if on_item:
                        try:
                            on_item(key, st)
                        except Exception as e_:
                            print(f"[連續模式] on_item：{e_}")
                elif kind == "mline":
                    line_lbl.configure(text=m[1][:120])
                elif kind == "merged":
                    merged(*m[1:])
                elif kind == "alldone":
                    runner_box[0] = ACTIVE[0] = None
                    win._last = {"sec": int(time.time() - state.get("t_all", time.time())), "mini": mini[0],
                                 "ok": sum(1 for _, s, _m in state["results"] if s == "done"), "total": state["total"]}
                    LAST[0] = win._last
                    STATUS.clear()
                    for c in ask_box.winfo_children():
                        c.destroy()
                    for k_ in rows:
                        row_stop_btn(k_, False)
                    for r_ in rows.values():              # 保險：還在閃的(被停止的)恢復原狀
                        if r_.get("run"):
                            r_["plain"]()
                            r_["status"].configure(text="⏹ 已停止", fg=INK2)
                    refresh_run()
                    auto_note()                           # 自動縮小的說明＋「不要自動縮小」查完也留著
                    bar_item.stop()
                    ok = sum(1 for _, s, _m in state["results"] if s == "done")
                    bad = [(n_, m_) for n_, s, m_ in state["results"] if s not in ("done", "nodata", "pending", "skipped")]
                    prog_lbl.configure(text=f"完成：{ok}/{state['total']} 項成功" + (f"，{len(bad)} 項失敗" if bad else "") +
                                       f"\n總共花了 {fmt_sec(time.time() - state.get('t_all', time.time()))}")
                    say(f"[連續模式] 全部結束，總共花了 {fmt_sec(time.time() - state.get('t_all', time.time()))}")
                    line_lbl.configure(text="；".join(f"{n_}：{m_}" for n_, m_ in bad)[:300] if bad else
                                       "全部完成，檔案在案件資料夾；可按下方「合併列印」把附件接成一份")
                    if on_finish:
                        on_finish(state["results"])
        except queue.Empty:
            pass
        try:
            win.after(300, pump)
        except tk.TclError:
            pass

    def on_close():
        if runner_box[0]:
            if not ui.message(win, "連續模式", "還在執行中，要停止並關閉嗎？", kind="ask", ok="停止並關閉", cancel="繼續執行"):
                return
            stop()
        hide_float(restore=False)
        STATUS.clear()
        win.destroy()
    win.protocol("WM_DELETE_WINDOW", on_close)
    if old_mode:                                     # 謄本、結構化、土增稅、編輯物件資料這些要人操作的，照舊版連續模式跑
        ui.button(foot, "舊版連續模式（謄本、土增稅…）", lambda: (win.destroy(), old_mode()), "ghost").pack(side=tk.LEFT)
    def do_open_folder():
        if os.path.isdir(case["folder"]):
            open_folder(case["folder"])
        else:
            ui.message(win, "案件資料夾", f"還沒有案件資料夾：\n{case['folder']}")

    merging = [False]

    def do_merge():
        if merging[0]:
            return
        if runner_box[0]:
            ui.message(win, "合併列印", "附件還在抓，請等全部跑完再合併。")
            return
        if not os.path.isdir(case["folder"]):
            ui.message(win, "合併列印", "還沒有案件資料夾，沒有檔案可以合併。")
            return
        try:
            st = merge_status(case["folder"])
        except Exception:
            st = None
        if st:                                       # 合併過了：打開舊的還是重新合併
            name = os.path.basename(st["path"])
            lines = [f"這個案件已經合併過：\n{name}\n（{time.strftime('%m/%d %H:%M', time.localtime(st['mtime']))} 存檔"
                     + ("，目前開在 PDF 程式裡）" if st["locked"] else "）")]
            if st["changes"]:
                more = f"…等 {len(st['changes'])} 項" if len(st["changes"]) > 5 else ""
                lines.append("⚠ 合併之後附件有變動，建議重新合併：\n" +
                             "\n".join("• " + c for c in st["changes"][:5]) + more)
            elif not st["no_trans"]:
                lines.append("✓ 合併之後附件沒有變動")
            if st["no_trans"]:
                lines.append(f"⚠ 這份是舊版合併的，沒有包含 0.謄本／3.行情 的 {st['no_trans']} 份檔案。\n"
                             "要一起印，請按「重新合併」，再勾選要哪些。")
            redo = bool(st["changes"] or st["no_trans"])
            if st["edited"]:
                lines.append("✏ 這份合併檔之後在 PDF 程式裡改過、存過檔。\n"
                             "重新合併前會先把它備份成「合併列印_手動修改備份_…pdf」，你的修改不會不見。")
            ans = ui.choice(win, "合併列印", "\n\n".join(lines),
                            [("打開已合併的檔案", "ghost" if redo else "primary"),
                             ("重新合併", "primary" if redo else "ghost"), ("取消", "ghost")],
                            kind="warn" if redo else "ask", default=1 if redo else 0)
            if ans is None or ans == 2:
                return
            if ans == 0:
                r = open_or_focus(st["path"])
                say(f"[合併列印] {'切換到' if r == 'focused' else '打開'}已合併的檔案：{name}")
                if r == "failed":
                    ui.message(win, "合併列印", f"打不開：\n{st['path']}\n\n請確認電腦有裝 PDF 程式。", kind="warn")
                return
        try:
            picked = pick_merge_files(win, case["folder"])
        except Exception as e:
            ui.message(win, "合併列印", f"列出檔案失敗：{e}", kind="warn")
            return
        if not picked:
            return
        if st:
            name = os.path.basename(st["path"])
            while file_locked(st["path"]):           # 重新合併：舊檔開著會蓋不掉
                open_or_focus(st["path"])
                a2 = ui.choice(win, "合併列印",
                               f"舊的合併檔還開在 PDF 程式裡：\n{name}\n\n"
                               "請先在 PDF 程式把它關掉（已經幫你切換過去了），再按「重試」。\n"
                               "若要保留舊的那份開著，可以選「存成新檔名」。",
                               [("重試", "primary"), ("存成新檔名", "ghost"), ("取消", "ghost")], kind="warn")
                if a2 is None or a2 == 2:
                    return
                if a2 == 1:
                    break
            if st["edited"] and not file_locked(st["path"]):
                bak = os.path.join(os.path.dirname(st["path"]),
                                   f"合併列印_手動修改備份_{time.strftime('%Y%m%d_%H%M%S', time.localtime(st['mtime']))}.pdf")
                try:
                    os.replace(st["path"], bak)
                    say(f"[合併列印] 你改過的合併檔已備份：{os.path.basename(bak)}")
                except OSError as e:
                    ui.message(win, "合併列印", f"備份你改過的合併檔失敗，先不重新合併：\n{e}", kind="warn")
                    return
        merging[0] = True
        merge_btn.itemconfigure(merge_btn._text, text="合併中…")
        prog.pack(fill=tk.X, side=tk.BOTTOM, before=foot)
        prog_lbl.configure(text="📑 合併列印：依編號把附件接成一份 PDF…")
        say("[合併列印] 開始：" + case["title"])
        exe_dir, internal, py, env = _paths()
        lst = os.path.join(case["folder"], "4.其他相關", "合併列印清單.json")
        try:
            os.makedirs(os.path.dirname(lst), exist_ok=True)
            with open(lst, "w", encoding="utf-8") as f:
                json.dump({"files": picked[0], "unpicked": picked[1]}, f, ensure_ascii=False, indent=1)
        except Exception as e:
            merged(None, [], f"寫入合併清單失敗：{e}")
            return
        args = [py, "-u", os.path.join(internal, "case_merge.py"), case["folder"], "--title", case["title"],
                "--list", lst]
        if duplex_var.get():
            args.append("--pad-blank")

        def work():
            out, warns, err = None, [], ""
            try:
                p = subprocess.Popen(args, cwd=internal, env=env, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                                     creationflags=NO_WINDOW)
                for b in iter(p.stdout.readline, b""):
                    t = b.decode("utf-8", "replace").strip()
                    if t.startswith("OK:"):
                        out = t[3:]
                    elif t.startswith("FAIL:"):
                        err = t[5:]
                    elif t.startswith("WARN:"):
                        warns.append(t[5:])
                    elif t:
                        q.put(("mline", t))
                p.wait(timeout=600)
            except Exception as e:
                err = str(e)
            q.put(("merged", out, warns, err))
        threading.Thread(target=work, daemon=True).start()

    def merged(out, warns, err):
        merging[0] = False
        merge_btn.itemconfigure(merge_btn._text, text="📑 合併列印")
        if not out:
            prog_lbl.configure(text="✗ 合併失敗：" + (err or "原因不明"))
            say("[合併列印] 失敗：" + (err or "原因不明"))
            ui.message(win, "合併列印", "合併失敗：" + (err or "原因不明"), kind="warn")
            return
        name = os.path.basename(out)
        prog_lbl.configure(text=f"✓ 已合併：1.基本資料\\{name}")
        line_lbl.configure(text="已用你的 PDF 程式打開，看過沒問題就可以列印")
        say(f"[合併列印] 完成：{out}")
        for w_ in warns:
            say("  ⚠ " + w_)
        open_or_focus(out)                           # 用預設的 PDF 程式(Acrobat 等)開來預覽
        # 12-11 使用者：原本的彈窗太白 → 改成有色帶標題＋彩色卡片(ui.notice)
        cards = [("✅ 沒問題", ["直接在 PDF 程式按列印", "可選「雙面列印」，每頁已統一成 A4"], "#2E9E6B"),
                 ("✏️ 要調整", ["在 PDF 程式裡刪頁、調順序後存檔",
                              "或補好附件，再按一次「合併列印」"], "#497DAD")]
        if re.search(r"_\d{8}_\d{6}\.pdf$", name):
            cards.append(("📄 存成新檔名", ["上一份合併檔還開在 PDF 程式裡，所以這次存成新檔名",
                                       "請把舊的那個視窗關掉，下次合併時會自動清掉舊檔"], "#D98A2B"))
        if warns:
            cards.append(("⚠ 以下沒有合併進去", ["• " + w_ for w_ in warns], "#D9534F"))
        ui.notice(win, "📑 合併列印", "已經用你的 PDF 程式打開，請先看一下內容",
                  f"已合併並存成：\n1.基本資料\\{name}", cards, ok="確定")

    def tint_btn(b, main):                          # 跟主程式右邊彩色按鈕同一套(modern_ui tint)：主色淡底＋深字＋邊框
        b.fill, b.hover = ui._mix(main, "#FFFFFF", 0.62), ui._mix(main, "#FFFFFF", 0.50)   # 12-09：加深一點點
        b.itemconfigure(b._shape, fill=b.fill, outline=ui._mix(main, "#FFFFFF", 0.28), width=1)
        b.itemconfigure(b._text, fill=ui._mix(main, "#000000", 0.52))
        return b
    BF = (FAM, 14, "bold")
    tint_btn(ui.button(foot, "📂 開啟案件資料夾", do_open_folder, "ghost", font=BF), "#9A6B3F").pack(   # 棕(資料夾)
        side=tk.LEFT, padx=(0, 8))
    merge_btn = merge_box[0] = tint_btn(ui.button(foot, "📑 合併列印", do_merge, "ghost", font=BF), "#0F8F84")   # 藍綠
    merge_btn.pack(side=tk.LEFT)
    tint_btn(ui.button(btns, "－ 縮小", lambda: minimize(), "ghost"), "#0D47A1").pack(side=tk.LEFT, padx=(0, 8))
    tint_btn(ui.button(btns, "關閉", on_close, "ghost"), "#64748B").pack(side=tk.LEFT, padx=(0, 8))      # 灰藍(比原本淡灰深一點)
    tint_btn(ui.button(btns, "■ 停止", stop, "ghost"), "#64748B").pack(side=tk.LEFT, padx=(0, 8))
    run_btn = run_box[0] = ui.button(btns, "▶ 開始", lambda: start(), "primary")
    refresh_run()
    win._start = start                              # 給測試/其他程式直接開始指定項目

    def show_intro(text):
        for c in intro_box.winfo_children():
            c.destroy()
        box = tk.Frame(intro_box, bg="#FFF4C2", highlightthickness=2, highlightbackground="#E0B300")
        box.pack(fill=tk.X, pady=(0, 10))
        tk.Label(box, text="👉 下一步：附件查詢", font=(FAM, 16, "bold"), fg="#7A4B00", bg="#FFF4C2",
                 anchor="w").pack(fill=tk.X, padx=12, pady=(10, 2))
        lb = tk.Label(box, text=text, font=(FAM, 13), fg=INK, bg="#FFF4C2", justify="left", anchor="w")
        lb.pack(fill=tk.X, padx=12)
        box.bind("<Configure>", lambda e, lb=lb: lb.configure(wraplength=max(200, e.width - 30)))
        row = tk.Frame(box, bg="#FFF4C2")
        row.pack(fill=tk.X, padx=12, pady=(6, 10))

        def go():
            intro_box_clear()
            start()
        ui.button(row, "▶ 看好了，開始查", go, "primary", font=(FAM, 14, "bold")).pack(side=tk.LEFT)
        ui.button(row, "先不要", intro_box_clear, "ghost").pack(side=tk.LEFT, padx=(10, 0))
        try:
            canvas.yview_moveto(0)
        except Exception:
            pass

    def intro_box_clear():
        for c in intro_box.winfo_children():
            c.destroy()
    win._intro = show_intro                         # 主程式：謄本轉好後帶到這一步時顯示提醒
    win._merge = do_merge                           # 新版主頁「合併列印」直接接這個
    win._minimize = minimize
    win._stop = stop
    win._last = None
    run_btn.pack(side=tk.LEFT)
    win.after(300, pump)
    return win

_TOAST = [None]


def done_toast(root, headline, lines, buttons=(), ok=True):
    """12-16 使用者：附件縮小在背景查，查好要跳通知(花了多久)。右下角小卡片＋叮一聲；
    一出現先頂到前面，0.8 秒後就取消最上層(不會一直擋著別的程式)。buttons＝[(字, 函式)]，最後自動加「知道了」"""
    try:
        if _TOAST[0] is not None and _TOAST[0].winfo_exists():
            _TOAST[0].destroy()
    except Exception:
        pass
    head_bg = "#2E9E6B" if ok else "#D98A2B"
    t = tk.Toplevel(root)
    _TOAST[0] = t
    t.withdraw()
    t.title(headline)
    t.configure(bg=head_bg)
    t.resizable(False, False)
    fr = tk.Frame(t, bg="white")
    fr.pack(fill=tk.BOTH, expand=True, padx=2, pady=2)
    tk.Label(fr, text=headline, font=(FAM, 17, "bold"), fg="white", bg=head_bg, anchor="w", padx=14, pady=8).pack(fill=tk.X)
    tk.Label(fr, text="\n".join(x for x in lines if x), font=(FAM, 13), fg=INK, bg="white", justify="left", anchor="w",
             wraplength=440, padx=14, pady=10).pack(fill=tk.X)
    row = tk.Frame(fr, bg="white")
    row.pack(fill=tk.X, padx=14, pady=(0, 12))

    def close():
        try:
            t.destroy()
        except tk.TclError:
            pass
    for i, (txt, fn) in enumerate(buttons):
        ui.button(row, txt, lambda fn=fn: (close(), fn()), "primary" if i == 0 else "ghost",
                  font=(FAM, 14, "bold") if i == 0 else (FAM, 14)).pack(side=tk.LEFT, padx=(0, 8))
    ui.button(row, "知道了", close, "ghost").pack(side=tk.LEFT)
    t.protocol("WM_DELETE_WINDOW", close)
    t.update_idletasks()
    try:
        x0, y0, x1, y1 = ui.work_area(root)
        w, h = t.winfo_reqwidth(), t.winfo_reqheight()
        t.geometry(f"+{max(x0, x1 - w - 24)}+{max(y0, y1 - h - 24)}")
    except Exception:
        pass
    t.deiconify()
    try:
        t.attributes("-topmost", True)
        t.lift()
        t.after(800, lambda: t.winfo_exists() and t.attributes("-topmost", False))
    except tk.TclError:
        pass
    try:
        import winsound
        winsound.MessageBeep(0x40)
    except Exception:
        pass
    return t
