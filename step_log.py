"""12-10 使用者：做某一步不知道完成了沒就關掉程式、或去做別的案件，回來時程式要提醒，才想得起來接續或重做。

兩種紀錄：
1) 待領件謄本(全部案件共用一份，放工作資料夾 待領件謄本.json)
   電子謄本「送件成功」就扣費了，但謄本可能還在調閱中；官網只留一週(含當日)，過了要重新申請再付一次。
   hinet.py 送件成功 → add_pending()；領件下載 → mark_collected()；
   案件 0.謄本 出現送件後才有的那種謄本 → 也算領到了(手動下載、別的方式領的)。
2) 步驟紀錄(每個案件一份，<案件>/4.其他相關/步驟紀錄.json)
   主程式開始跑某一步 → start_run()；正常結束/失敗/取消 → end_run()。
   有「開始、沒結束」(程式被關掉、當掉)或失敗/取消、而且那一步還沒做好 → 回到案件時提醒。
"""
import datetime
import glob
import json
import os
import re

PENDING_FILE = "待領件謄本.json"
LOG_NAME = "步驟紀錄.json"
KEEP_DAYS = 7          # 官網：超過一週（含當日）就查不到 → 申請日 + 6 天是最後一天
SHOW_EXPIRED_DAYS = 3  # 過期後再提醒幾天(要重新申請)，之後就不提
RUN_DAYS = 30          # 步驟紀錄太舊就不提
FMT = "%Y-%m-%d %H:%M:%S"

STEP_TITLES = {"trans": "調閱謄本", "struct": "謄本結構化", "tax": "土地增值稅", "query": "附件查詢",
               "map": "地籍圖標註", "editor": "物件資料與文件"}


def _now(now=None):
    return now or datetime.datetime.now()


def _parse(t):
    try:
        return datetime.datetime.strptime(t, FMT)
    except Exception:
        return None


def _read(path, default):
    try:
        with open(path, encoding="utf-8") as f:
            d = json.load(f)
        return d if isinstance(d, type(default)) else default
    except Exception:
        return default


def _write(path, data):
    try:
        os.makedirs(os.path.dirname(path), exist_ok=True)
        tmp = path + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=1)
        os.replace(tmp, path)
        return True
    except Exception:
        return False


def _norm(s):
    return re.sub(r"\s+", "", str(s or "")).replace("臺", "台")


def _same_folder(a, b):
    try:
        return bool(a) and bool(b) and os.path.normcase(os.path.abspath(a)) == os.path.normcase(os.path.abspath(b))
    except Exception:
        return False


def kind_of(name):
    """謄本種類 → 登記 / 地籍圖 / 成果圖"""
    n = str(name or "")
    if "地籍圖" in n:
        return "地籍圖"
    if "成果" in n or "建測" in n:
        return "成果圖"
    return "登記"


def norm_lot(s):
    """2901-0 → 2901、2901-0001 → 2901-1"""
    m = re.match(r"^\s*(\d+)(?:-(\d+))?", str(s or ""))
    if not m:
        return str(s or "").strip()
    main, sub = int(m.group(1)), int(m.group(2) or 0)
    return f"{main}-{sub}" if sub else str(main)


# ───────────── 1) 待領件謄本 ─────────────
def _pending_path(base_dir):
    return os.path.join(base_dir, PENDING_FILE)


def deadline(entry):
    t = _parse(entry.get("t", ""))
    return (t + datetime.timedelta(days=KEEP_DAYS - 1)).date() if t else None


def add_pending(base_dir, case_folder, section, lots, kinds, now=None):
    """電子謄本送件成功(已扣費)時記一筆"""
    kinds = [k for k in dict.fromkeys(kind_of(k) for k in (kinds or []))] or ["登記"]
    t = _now(now)
    d = _read(_pending_path(base_dir), {})
    items = d.setdefault("items", [])
    items.append({"id": t.strftime("%Y%m%d%H%M%S%f"), "t": t.strftime(FMT), "folder": case_folder or "",
                  "section": section or "", "lots": [norm_lot(x) for x in (lots or []) if str(x).strip()],
                  "kinds": kinds, "left": list(kinds)})
    _prune(d, t)
    return _write(_pending_path(base_dir), d)


def _prune(d, now):
    keep = []
    for e in d.get("items", []):
        dl = deadline(e)
        if not e.get("left") or e.get("dismissed"):
            continue
        if dl and (now.date() - dl).days > SHOW_EXPIRED_DAYS:
            continue
        keep.append(e)
    d["items"] = keep


def mark_collected(base_dir, doc_type, plot_info="", now=None):
    """領件下載了一份(doc_type＝網頁上的謄本種類、plot_info＝「OO段123,123-1,124地號」) → 從最舊的對應送件劃掉"""
    path = _pending_path(base_dir)
    d = _read(path, {})
    k = kind_of(doc_type)
    info = _norm(plot_info)
    for e in sorted(d.get("items", []), key=lambda e: e.get("t", "")):
        if k in e.get("left", []) and (not e.get("section") or _norm(e["section"]) in info or not info):
            e["left"].remove(k)
            break
    _prune(d, _now(now))
    return _write(path, d)


def _file_kinds(name):
    n = name.replace("騰本", "謄本")
    if "成果圖" in n or "建測" in n:
        return "成果圖"
    if "地籍" in n or "畫線" in n:
        return "地籍圖"
    if "異動索引" in n:
        return None
    return "登記"


def _auto_collect(e):
    """案件 0.謄本 出現送件之後才有的同種謄本 → 當作領到了"""
    folder = e.get("folder")
    t = _parse(e.get("t", ""))
    if not folder or not t or not e.get("left"):
        return False
    changed = False
    for p in glob.glob(os.path.join(folder, "0.謄本", "*.pdf")):
        try:
            if os.path.getmtime(p) < t.timestamp() - 60:
                continue
        except OSError:
            continue
        k = _file_kinds(os.path.basename(p))
        if k in e["left"]:
            e["left"].remove(k)
            changed = True
    return changed


def pending_list(base_dir, now=None):
    """還沒領的送件(已自動扣掉領到的)；每筆多帶 deadline(日期)、days_left(還剩幾天，負的＝過期)"""
    path = _pending_path(base_dir)
    d = _read(path, {})
    if not d.get("items"):
        return []
    n = _now(now)
    changed = False
    for e in d["items"]:
        changed = _auto_collect(e) or changed
    before = len(d["items"])
    _prune(d, n)
    if changed or len(d["items"]) != before:
        _write(path, d)
    out = []
    for e in d["items"]:
        dl = deadline(e)
        out.append(dict(e, deadline=dl, days_left=(dl - n.date()).days if dl else None))
    return out


def pending_for_case(base_dir, case, now=None):
    sec, lot = _norm(case.get("section")), norm_lot(case.get("lot"))
    out = []
    for e in pending_list(base_dir, now):
        if _same_folder(e.get("folder"), case.get("folder")) or \
                (sec and _norm(e.get("section")) == sec and lot in e.get("lots", [])):
            out.append(e)
    return out


def dismiss_pending(base_dir, entry_id):
    path = _pending_path(base_dir)
    d = _read(path, {})
    for e in d.get("items", []):
        if e.get("id") == entry_id:
            e["dismissed"] = True
    _prune(d, _now())
    return _write(path, d)


def pending_text(e):
    """一行說明：💰 12-10 送了電子謄本（登記、地籍圖）還沒領，12-16 前要領"""
    t = _parse(e.get("t", ""))
    when = t.strftime("%m-%d %H:%M") if t else ""
    lots = e.get("lots") or []
    where = f"{e.get('section', '')} {lots[0]}" + (f" 等 {len(lots)} 筆" if len(lots) > 1 else "") if lots else e.get("section", "")
    left = "、".join(e.get("left", []))
    dl = e.get("deadline")
    dl_s = dl.strftime("%m-%d") if dl else ""
    dleft = e.get("days_left")
    if dleft is not None and dleft < 0:
        tail = f"已超過領件期限（{dl_s}），官網查不到了，要重新申請"
    elif dleft == 0:
        tail = "今天是最後一天，要趕快領！"
    else:
        tail = f"{dl_s} 前要領（還有 {dleft} 天）" if dleft is not None else ""
    return f"💰 {when} 送了電子謄本 {where}（{left}）還沒領，{tail}".strip("，")


def urgent(e):
    d = e.get("days_left")
    return d is not None and d <= 2


# ───────────── 2) 步驟紀錄 ─────────────
def _log_path(case_folder):
    return os.path.join(case_folder, "4.其他相關", LOG_NAME)


def start_run(case_folder, key, title="", now=None):
    if not case_folder or not os.path.isdir(case_folder):
        return False
    path = _log_path(case_folder)
    d = _read(path, {})
    d.setdefault("runs", {})[key] = {"title": title or STEP_TITLES.get(key, key),
                                     "start": _now(now).strftime(FMT), "end": None, "result": None}
    return _write(path, d)


def end_run(case_folder, key, result="ok", now=None):
    """result：ok / fail / cancel"""
    if not case_folder:
        return False
    path = _log_path(case_folder)
    d = _read(path, {})
    r = d.get("runs", {}).get(key)
    if not r:
        return False
    r["end"], r["result"] = _now(now).strftime(FMT), result
    return _write(path, d)


def unfinished(case_folder, done_keys=(), now=None):
    """要提醒的步驟 [{key, title, start, why}]：開始了沒結束、或失敗/取消，而且那一步現在還沒做好"""
    if not case_folder:
        return []
    d = _read(_log_path(case_folder), {})
    n = _now(now)
    out = []
    for key, r in d.get("runs", {}).items():
        if key in done_keys or r.get("dismissed") or r.get("result") == "ok":
            continue
        t = _parse(r.get("start", ""))
        if not t or (n - t).days > RUN_DAYS:
            continue
        if r.get("end") is None:
            why = "沒跑完（程式被關掉或當掉）"
        elif r.get("result") == "cancel":
            why = "中途按了關閉"
        else:
            why = "沒有成功結束"
        out.append({"key": key, "title": r.get("title") or STEP_TITLES.get(key, key),
                    "start": t, "why": why})
    out.sort(key=lambda x: x["start"])
    return out


def run_text(u):
    return f"⏸ {u['start'].strftime('%m-%d %H:%M')} 開始的「{u['title']}」{u['why']}"


def dismiss_run(case_folder, key):
    path = _log_path(case_folder)
    d = _read(path, {})
    r = d.get("runs", {}).get(key)
    if r:
        r["dismissed"] = True
        return _write(path, d)
    return False
