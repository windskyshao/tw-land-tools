# -*- coding: utf-8 -*-
"""⚠ 分區待確認(12-10 使用者：配合阿生地圖)

一筆地跨兩種以上分區、界線還沒分割(要等實地分割測量)時，都市計畫圖資只看「一個點」，
會把整筆寫成點到的那種分區(例：路竹區OO段 123-1 → 圖資寫零星工業區，其實「分區界線尚未分割」)。
物調表、行銷簡報、591 都會交給客戶/公司，寫錯很麻煩 → 用高雄市「使用分區證明核發系統」的免費預查
(經阿生地圖 /api/kcgluse，不用登入、不付錢、不送件)逐筆問一次，結果記在案件 4.其他相關\\zone_check.json。

只有高雄有這個免費預查；其他縣市一律回「沒有待確認」。查不到/連不上也不擋使用者(回空清單)。
"""
import json
import os
import re
import time

CACHE_NAME = "zone_check.json"
CACHE_DAYS = 7
WARN_ZONE = "⚠ 分區待確認（市府預查：分區界線尚未分割）"
OFFICIAL = "市府預查回「分區界線尚未分割」"   # 12-10 使用者：照市府原話寫，不自己推論「跨兩種分區」


def is_pending_zone(zone):
    """核發系統回的分區文字是「分區界線尚未分割」之類 → 待確認"""
    return "尚未分割" in str(zone or "")


def _kh(city):
    return (city or "").replace("台", "臺") == "高雄市"


def lots_from_records(recs):
    """data.json 的地號清單 → [(行政區, 地段, 地號)]，只取高雄、去重"""
    out = []
    for r in recs or []:
        if not isinstance(r, dict) or not _kh(r.get("city")):
            continue
        k = (str(r.get("area") or "").strip(), str(r.get("section") or "").strip(), str(r.get("lot_number") or "").strip())
        if all(k) and k not in out:
            out.append(k)
    return out


def _cache_path(case_folder):
    return os.path.join(case_folder, "4.其他相關", CACHE_NAME)


def _load(case_folder):
    try:
        with open(_cache_path(case_folder), encoding="utf-8") as f:
            d = json.load(f)
        return d if isinstance(d, dict) else {}
    except Exception:
        return {}


def _save(case_folder, d):
    p = _cache_path(case_folder)
    if not os.path.isdir(os.path.dirname(p)):
        return
    try:
        with open(p, "w", encoding="utf-8") as f:
            json.dump(d, f, ensure_ascii=False, indent=1)
    except Exception:
        pass


def _label(area, section, lot):
    return f"{area}{section}{lot}"


def _query(area, section, lot):
    """問阿生地圖 → 核發系統預查；回分區文字(查無回 "")。連不上拋例外"""
    import landmap_api as L
    tid = next((t.get("id") for t in L._towns("E") if t.get("name") == area), "")
    if not tid:
        return ""
    secs = L._get("/api/sections", city="E", area=tid).get("sections") or []
    sc = next((s.get("id") for s in secs if s.get("name") == section), "")
    if not sc:
        return ""
    j = L._get("/api/kcgluse", timeout=20, town=area, sect=sc, landno=lot)
    return str(j.get("zone") or "") if j.get("status") == "OK" else ""


def _znorm(z):
    """比對用：去掉「用地/專用區/區」字尾、空白(阿生地圖同規則)"""
    return re.sub(r"(用地|專用區|區)$", "", re.sub(r"\s+", "", str(z or "")))


def compare(map_zone, official):
    """快速建立案件「🗺️ 使用分區」卡的判斷(12-10 使用者：先查分區，二者有差異提醒調分區證明)。
    map_zone＝都市計畫圖資(只看一個點)；official＝{地號: 核發系統預查分區}(只有高雄有，查無是 "")。
    回 (等級, 主標題, [說明行])；等級 red=分區待確認、orange=二者不同、green=一致、gray=只有圖資/都查不到"""
    off = {k: v for k, v in (official or {}).items() if v}
    split = [k for k, v in off.items() if is_pending_zone(v)]
    mz = str(map_zone or "").strip()
    cert = "建議申請「使用分區證明」確認（高雄 100 元，程式可代填，繳費你自己來）。"
    if split:
        lines = [f"{'、'.join(split)}：{OFFICIAL}。"]
        if mz:
            lines.append(f"圖資：{mz}（只代表點的位置，不代表整筆）")
        return "red", "⚠ 分區待確認", lines + [cert]
    diff = sorted({v for v in off.values() if mz and _znorm(v) != _znorm(mz)})
    if diff:
        lines = [f"核發系統預查：" + "、".join(f"{k} {v}" for k, v in off.items()), f"圖資：{mz}（只代表點的位置）"]
        return "orange", "⚠ 圖資和核發系統不一樣", lines + [cert]
    if off:
        z = "、".join(dict.fromkeys(off.values()))
        return "green", z, ["高雄市核發系統預查和都市計畫圖資一致（預查，非正式證明）。"]
    if mz:
        return "gray", mz, ["都市計畫圖資（只代表點的位置）；正式以使用分區證明為準。"]
    return "gray", "查不到使用分區", ["可能是非都市土地、都市計畫外，或政府系統暫時沒回應。"]


def fetch_for_result(r, timeout=20):
    """快速建立案件的查詢結果 → (圖資分區, {地號: 核發系統分區})；查不到的部分是空的"""
    import landmap_api as L
    mz = ""
    if r.get("lat") is not None and r.get("lng") is not None:
        try:
            j = L._get("/api/urbanzone", timeout=timeout, city=(r.get("city") or "").replace("臺", "台"),
                       lat=f"{float(r['lat']):.6f}", lng=f"{float(r['lng']):.6f}")
            mz = str(j.get("zone") or "") if j.get("status") == "OK" else ""
        except Exception:
            mz = ""
    off = {}
    if _kh(r.get("city")) and r.get("sect_code"):
        for n in (r.get("lots") or [r.get("lot_number")])[:10]:
            if not n:
                continue
            try:
                j = L._get("/api/kcgluse", timeout=timeout, town=r.get("area", ""), sect=r["sect_code"], landno=n)
                off[n] = str(j.get("zone") or "") if j.get("status") == "OK" else ""
            except Exception:
                pass
    return mz, off


def check(case_folder, recs, query=None):
    """逐筆查(7 天內查過的用記住的)；回待確認清單 [{"label":…, "zone":…}]。連不上的那筆略過，不擋"""
    lots = lots_from_records(recs)
    if not lots or not case_folder:
        return []
    query = query or _query
    d = _load(case_folder)
    got = d.setdefault("lots", {})
    changed = False
    now = time.time()
    for a, s, n in lots:
        k = _label(a, s, n)
        hit = got.get(k)
        if hit and now - float(hit.get("t", 0)) < CACHE_DAYS * 86400:
            continue
        try:
            z = query(a, s, n)
        except Exception:
            continue
        got[k] = {"zone": z, "pending": is_pending_zone(z), "t": now}
        changed = True
    if changed:
        _save(case_folder, d)
    keys = {_label(*x) for x in lots}
    return [{"label": k, "zone": v.get("zone", "")} for k, v in got.items() if k in keys and v.get("pending")]


def pending(case_folder, recs):
    """只看記住的結果(不連網)"""
    keys = {_label(*x) for x in lots_from_records(recs)}
    got = _load(case_folder).get("lots", {}) if case_folder else {}
    return [{"label": k, "zone": v.get("zone", "")} for k, v in got.items() if k in keys and v.get("pending")]


def confirmed(case_folder):
    """使用者已經說過「我確認過分區了」"""
    return bool(_load(case_folder).get("confirmed"))


def set_confirmed(case_folder, on=True):
    d = _load(case_folder)
    d["confirmed"] = bool(on)
    _save(case_folder, d)


def warn_text(pend):
    labs = "、".join(p["label"] for p in pend)
    return (f"{labs}：{OFFICIAL}。\n"
            "都市計畫圖資只看一個點，寫的分區不代表整筆。\n"
            "物件編輯器的「都市土地使用分區」不會自動帶入，請查證後自己填（例：申請使用分區證明）。")


def gate_text(pend, what):
    return (f"這件有地號「分區待確認」，做{what}前請先確認：\n\n" + warn_text(pend) +
            "\n\n分區確認好、物件編輯器也填對了，按「已確認，繼續」（之後這件不再提醒）。")


def read_records(base_dir):
    try:
        with open(os.path.join(base_dir, "data.json"), encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return []


def ask_before(parent, case_folder, recs, what, choice=None):
    """做物調表/簡報/591 前問一下；回 True＝繼續。沒有待確認、或已確認過 → 直接 True"""
    if not case_folder or confirmed(case_folder):
        return True
    pend = check(case_folder, recs)
    if not pend:
        return True
    if choice is None:
        import deal_ui
        choice = deal_ui.choice
    i = choice(parent, "⚠ 分區待確認", gate_text(pend, what),
               [("回去確認", "ghost"), ("已確認，繼續", "primary")], kind="warn", default=0)
    if i == 1:
        set_confirmed(case_folder)
        return True
    return False

