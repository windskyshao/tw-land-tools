# -*- coding: utf-8 -*-
"""阿生地圖(map.windsky-sky.com)查詢：地址/地號 → 縣市、行政區、段、地號、座標、建號、社區名
主程式「萬用查詢欄」用。全部免登入、免費(資料源：國土測繪中心、內政部實價登錄)。
連不上時拋 LandmapError，由呼叫端提示使用者改用原本方式。"""
import json
import re
import ssl
import time
import urllib.parse
import urllib.request
import urllib.error

BASE = "https://map.windsky-sky.com"
_UA = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/127.0 Safari/537.36 LandRegDesktop"

# 地政縣市代碼
CITY_CODES = {
    "臺北市": "A", "臺中市": "B", "基隆市": "C", "臺南市": "D", "高雄市": "E", "新北市": "F",
    "宜蘭縣": "G", "桃園市": "H", "嘉義市": "I", "新竹縣": "J", "苗栗縣": "K", "南投縣": "M",
    "彰化縣": "N", "新竹市": "O", "雲林縣": "P", "嘉義縣": "Q", "屏東縣": "T", "花蓮縣": "U",
    "臺東縣": "V", "金門縣": "W", "澎湖縣": "X", "連江縣": "Z",
}
_FW = str.maketrans("０１２３４５６７８９－", "0123456789-")


class LandmapError(Exception):
    pass


class LandmapBusy(LandmapError):
    pass


def _get(path, timeout=25, **params):
    """查詢；主機或通道一時失敗(HTTP 502/503/504)等一下重試，不要因為一次失敗就放棄整件工作"""
    for wait in (2, 5, None):
        try:
            return _get_once(path, timeout, params)
        except LandmapBusy:
            if wait is None:
                raise
            time.sleep(wait)


def _get_once(path, timeout, params):
    url = BASE + path + ("?" + urllib.parse.urlencode(params) if params else "")
    req = urllib.request.Request(url, headers={"User-Agent": _UA, "Accept": "application/json"})
    ctxs = [None]
    try:
        import certifi
        ctxs.append(ssl.create_default_context(cafile=certifi.where()))
    except Exception:
        pass
    last = None
    for ctx in ctxs:
        try:
            with urllib.request.urlopen(req, timeout=timeout, context=ctx) as r:
                return json.loads(r.read().decode("utf-8"))
        except urllib.error.HTTPError as e:
            if e.code in (502, 503, 504):
                raise LandmapBusy(f"阿生地圖暫時忙線（HTTP {e.code}），等一下再試一次")
            raise LandmapError(f"阿生地圖回應錯誤（HTTP {e.code}）")
        except urllib.error.URLError as e:
            last = e
            if not isinstance(getattr(e, "reason", None), ssl.SSLError):
                break
        except Exception as e:
            last = e
            break
    raise LandmapError(f"連不上阿生地圖：{last}")


def norm_city(s):
    s = (s or "").replace("台", "臺")
    return s


_TOWNS_CACHE = {}


def _towns(code):
    if code not in _TOWNS_CACHE:                   # 批次查詢時同縣市只抓一次
        j = _get("/api/towns", city=code)
        _TOWNS_CACHE[code] = j.get("towns") or []
    return _TOWNS_CACHE[code]


def _nlsc_xml(path):
    """國土測繪中心免申請 API(回 XML)；阿生地圖連不上時的備援"""
    import xml.etree.ElementTree as ET
    req = urllib.request.Request("https://api.nlsc.gov.tw/other/" + path, headers={"User-Agent": _UA})
    with urllib.request.urlopen(req, timeout=20) as r:
        return ET.fromstring(r.read())


def list_towns(city):
    """縣市 → [(行政區名, 代碼)]。先問阿生地圖，失敗改問國土測繪中心"""
    code = CITY_CODES.get(norm_city(city), "")
    if not code:
        return []
    try:
        return [(t.get("name", ""), t.get("id", "")) for t in _towns(code) if t.get("name")]
    except LandmapError:
        pass
    try:
        root = _nlsc_xml(f"ListTown1/{code}")
        out = [(n.findtext("townname", ""), n.findtext("towncode01", "")) for n in root.iter("townItem")]
        _TOWNS_CACHE[code] = [{"name": a, "id": b} for a, b in out]
        return out
    except Exception as e:
        raise LandmapError(f"抓不到行政區清單：{e}")


_SECT_CACHE = {}


def list_sections(city, town_id):
    """縣市＋行政區代碼 → [段小段名]。先問阿生地圖，失敗改問國土測繪中心"""
    code = CITY_CODES.get(norm_city(city), "")
    key = (code, town_id)
    if key in _SECT_CACHE:
        return _SECT_CACHE[key]
    names = []
    try:
        names = [s.get("name", "") for s in (_get("/api/sections", city=code, area=town_id).get("sections") or [])]
    except LandmapError:
        try:
            root = _nlsc_xml(f"ListLandSection/{code}/{town_id}")
            names = [n.findtext("sectstr", "") for n in root if n.findtext("sectstr")]
        except Exception as e:
            raise LandmapError(f"抓不到地段清單：{e}")
    names = [n for n in dict.fromkeys(names) if n]
    _SECT_CACHE[key] = names
    return names


_BATCH_SEP = re.compile(r"[、，,；;\n]+")


def split_batch(text):
    """批次輸入拆成多筆完整查詢字串。只寫號碼的那筆沿用前一筆的前段：
    「竹北段一小段2096、2097、2100-1」→ 2097 補成「竹北段一小段2097」
    「和平二路240之1號12樓、240之2號12樓」→ 補成「和平二路240之2號12樓」"""
    out = []
    for piece in _BATCH_SEP.split(text or ""):
        p = piece.strip().translate(_FW).replace(" ", "")
        if not p:
            continue
        if out and re.match(r"^\d", p):
            m = re.match(r"^(.*[段路街道巷弄])(?=\d)", out[-1])     # 前一筆最後一個「段/路/巷…」之前
            if m:
                p = m.group(1) + p
        out.append(p)
    return out


def resolve_with_context(text, prev=None, progress=None):
    """批次用：這筆沒寫行政區(地號會查不到)時，沿用前一筆查到的縣市＋行政區再試一次"""
    try:
        return resolve(text, progress=progress)
    except LandmapError as e:
        t = norm_city(text)
        if prev and prev.get("area") and prev["area"] not in t and "行政區" in str(e):
            base = t[len(prev["city"]):] if t.startswith(prev["city"]) else t
            return resolve(prev["city"] + prev["area"] + base, progress=progress)
        raise


def _split_city_town(text):
    """從地址/地號字串切出 縣市、行政區(用阿生地圖的正式行政區清單比對，不用正則猜)。回傳 (city, code, town_name, town_id, rest)"""
    t = norm_city(text.strip())
    city = next((c for c in CITY_CODES if t.startswith(c)), "")
    if not city:
        return "", "", "", "", t
    code = CITY_CODES[city]
    rest = t[len(city):]
    best = None
    for tw in _towns(code):
        name = tw.get("name", "")
        if rest.startswith(name) and (best is None or len(name) > len(best["name"])):
            best = tw
    if best:
        return city, code, best["name"], best["id"], rest[len(best["name"]):]
    return city, code, "", "", rest


def same_place(name, city, town=""):
    """查回來的門牌(name)是不是在使用者打的縣市/行政區。
    阿生地圖查完整地址偶爾一時查無，會改用「去掉縣市」再查，國土測繪模糊比對就可能配到外縣市
    (2026-11-25：高雄市某區○○新村12-1號 → 苗栗縣頭份市福金新村43之1號)。
    name 沒寫縣市(看不出在哪)就不擋"""
    n = norm_city((name or "").translate(_FW).replace(" ", ""))
    if not city or not any(n.startswith(c) for c in CITY_CODES):
        return True
    if not n.startswith(city):
        return False
    return not town or n[len(city):].startswith(town)


def strip_village(d):
    """門牌前面的「考潭里15鄰」拿掉(地政門牌沒有里鄰)。
    但「○○新村12之1號」的「○○新村」就是路名，拿掉只剩「43之1號」→ 對不到建號(2026-11-26)
    → 拿掉後直接就是號碼的話，表示那是路名，保留"""
    s = re.sub(r"^[^\d路街段巷弄號]{1,4}[里村](\d+鄰)?", "", d)
    return d if re.match(r"^\d", s) else s


_SCHOOL_CITY = {"高雄市": "E", "臺南市": "D", "屏東縣": "T"}


def school_door(address, city="", area=""):
    """建物門牌 → 學區查詢用的短門牌(去縣市、區、里鄰；43-1號→43之1號；全形數字→半形)"""
    d = norm_city((address or "").translate(_FW).replace(" ", ""))
    for pre in (norm_city(city), area):
        if pre and d.startswith(pre):
            d = d[len(pre):]
    m = re.match(r"^(?:" + "|".join(CITY_CODES) + r")", d)
    if m:
        d = d[m.end():]
    d = re.sub(r"^[^\d路街段巷弄號]{1,3}[區鄉鎮市](?=\D)", "", d) if not area else d
    d = strip_village(d)
    d = re.sub(r"(\d+)-(\d+)號", r"\1之\2號", d)
    m = re.match(r"^(.*?\d+號(?:之\d+)?)", d)
    return m.group(1) if m else d


def school_at(city, lat, lng, door=""):
    """阿生地圖學區(2026-11-18 起，高雄/臺南/屏東 115 學年教育局一覽表，高雄用門牌坐標對到鄰)。
    回傳 {village, neighbor, how(door=門牌完全對上/near=最近門牌/village=只到里), elem, jun, lines, src, notes}；
    不支援的縣市回 None，連不上拋 LandmapError"""
    code = _SCHOOL_CITY.get(norm_city(city))
    if not code:
        return None
    j = _get("/api/school", city=code, lat=f"{float(lat):.6f}", lng=f"{float(lng):.6f}", door=door or "")
    if j.get("status") != "OK":
        raise LandmapError(j.get("msg") or "學區查不到")
    loc = j.get("loc") or {}

    def names(rows):
        return list(dict.fromkeys(r.get("school", "") for r in rows or [] if r.get("school")))

    def line(r):
        s = r.get("school", "")
        if r.get("kind") == "free" and r.get("with"):
            s += f"（與{'、'.join(r['with'])}自由學區）"
        if r.get("cond"):
            s += f"（{r['cond']}）"
        if r.get("capped"):
            s += "（總量管制）"
        return s
    return {"village": loc.get("li", ""), "neighbor": str(loc.get("nb") or ""), "district": loc.get("dist", ""),
            "how": loc.get("how", ""), "door": loc.get("door", ""),
            "elem": names(j.get("E")), "jun": names(j.get("J")),
            "lines": [("國小", line(r)) for r in j.get("E") or []] + [("國中", line(r)) for r in j.get("J") or []],
            "src": j.get("src", ""), "notes": list(j.get("notes") or []) + list(j.get("alt") or []),
            "year": j.get("year") or {}}


def looks_like_lot(text):
    """「…段…號」且沒有路/街/巷/弄 → 視為地號(例：前鎮區竹北段一小段2096、高雄市楠梓區芎蕉段13-1)"""
    t = text.translate(_FW).replace(" ", "")
    # 12-10：只看行政區後面那段 → 「路竹區OO段123-1」的「路」是區名，不是路名(原本被當成門牌查不到)
    m = re.search(r"[^區鄉鎮市]*段[^路街巷弄]*?\d+(-\d+)?(地號)?$", t)
    return bool(m) and not re.search(r"[路街巷弄]", m.group(0))


def map_url(lat, lng, door=""):
    q = {"lat": f"{lat:.6f}", "lng": f"{lng:.6f}"}
    if door:
        q["door"] = door
    return BASE + "/?" + urllib.parse.urlencode(q)


def _community(code, lat, lng, sect, no, door=""):
    try:
        j = _get("/api/lvr_communityat", city=code, lat=lat, lng=lng, sect=sect, no=no, door=door)
        return j.get("com") or ""
    except LandmapError:
        return ""


def community_for(entry):
    """data.json 的一筆 → 社區名(查不到或連不上回 "")。
    已有 community 欄位(快速建立案件存的)就直接用；否則用座標＋地段地號問阿生地圖(依歷年實價登錄比對)"""
    if entry.get("community"):
        return entry["community"]
    try:
        lat, lng = (float(x) for x in str(entry.get("coordinates", "")).split(",")[:2])
        code = CITY_CODES.get(norm_city(entry.get("city", "")), "")
        if not code:
            return ""
        return _community(code, lat, lng, entry.get("section", ""), entry.get("lot_number", ""), entry.get("door", ""))
    except Exception:
        return ""


def roads_for(entries, entry=None):
    """data.json 的門牌(door 與 builds[].door) → 路名清單(例 廟前路、建國路三段)，去重照順序。
    entry 有給就只看同縣市+行政區+地段的那幾筆。沒有社區名的透天/店面用路名查周邊成交"""
    out = []
    for e in entries or []:
        if not isinstance(e, dict):
            continue
        if entry and (e.get("city"), e.get("area"), e.get("section")) != (entry.get("city"), entry.get("area"), entry.get("section")):
            continue
        doors = [e.get("door", "")] + [b.get("door", "") for b in (e.get("builds") or []) if isinstance(b, dict)]
        for d in doors:
            d = str(d or "").replace(" ", "").translate(_FW)
            for pre in (e.get("city", ""), e.get("area", "")):
                if pre and d.startswith(pre):
                    d = d[len(pre):]
            d = strip_village(d)
            m = re.match(r"(.{1,8}?(?:路|街|大道)(?:[一二三四五六七八九十]段)?)", d)
            if m and m.group(1) not in out:
                out.append(m.group(1))
    return out


def _parcel_at(lat, lng):
    j = _get("/api/parcel", lat=lat, lng=lng)
    if j.get("status") != "OK":
        raise LandmapError("這個位置查不到地號")
    return j


_progress = None


def _search_neighbors(start, tried, match, rings=(4, 7, 10, 13, 17, 22, 28, 35), max_match=40):
    """門牌在定位點那筆地號對不到建號時，找真正登記這個門牌的地號：
    ① 先試地號數字相鄰的(透天常一排 474、475、476…，定位點常偏到隔壁)
    ② 再從定位點往外一圈圈找：每圈約每 3 公尺取一點查地號(窄的透天地只有 4 公尺寬，取太疏會整筆跳過)，
       新出現的地號逐筆比對門牌，近的先找、找到就停。
    回傳 (key, (候選, 地號資訊, lat, lng), 比對結果) 或 None；座標保留門牌定位點"""
    import math
    from concurrent.futures import ThreadPoolExecutor
    c0, p0, lat0, lng0 = start
    k_lat = 1 / 111320.0
    k_lng = 1 / (111320.0 * math.cos(math.radians(lat0)))
    budget = [max_match]

    def parcel(pt):
        try:
            return pt, _parcel_at(*pt)
        except LandmapError:
            return pt, None

    def try_batch(ex, new):
        keys = list(new)[:max(0, budget[0])]
        budget[0] -= len(keys)
        for key, m in zip(keys, ex.map(lambda k: match(new[k][1]), keys)):
            if (m or {}).get("matches"):
                x = new[key]
                return key, (x[0], x[1], lat0, lng0), m
        return None

    with ThreadPoolExecutor(8) as ex:
        # ① 地號數字相鄰(同段、母號 ±1~3)
        mother = re.match(r"(\d+)", str(p0.get("landNo") or ""))
        if mother:
            n0 = int(mother.group(1))
            new = {}
            for d in (1, -1, 2, -2, 3, -3):
                if n0 + d <= 0:
                    continue
                key = (p0.get("sectNo"), str(n0 + d))
                if key not in tried:
                    new[key] = (c0, dict(p0, landNo=str(n0 + d)), lat0, lng0)
            tried.update(new)
            hit = try_batch(ex, new)
            if hit:
                return hit
        # ② 定位點周圍一圈圈、每 3 公尺一點
        for r in rings:
            if budget[0] <= 0:
                break
            n = max(8, int(math.ceil(2 * math.pi * r / 3)))
            pts = [(lat0 + r * math.sin(2 * math.pi * i / n) * k_lat, lng0 + r * math.cos(2 * math.pi * i / n) * k_lng)
                   for i in range(n)]
            new = {}
            for pt, p in ex.map(parcel, pts):
                if not p:
                    continue
                key = (p.get("sectNo"), p.get("landNo"))
                if key not in tried and key not in new:
                    new[key] = (c0, p, pt[0], pt[1])
            tried.update(new)
            hit = try_batch(ex, new) if new else None
            if hit:
                return hit
    return None


def _step(n):
    if _progress:
        try:
            _progress(n)
        except Exception:
            pass


def resolve(text, default_city="高雄市", progress=None):
    """主入口：自動判斷地址或地號。回傳 dict(見下方 result)"""
    raw = (text or "").strip()
    if not raw:
        raise LandmapError("請輸入地址或地號")
    t = raw.translate(_FW).replace(" ", "")
    if not any(t.startswith(c) or t.startswith(c.replace("臺", "台")) for c in CITY_CODES):
        t = default_city + t
    global _progress
    _progress = progress
    try:
        return _resolve_lot(t, raw) if looks_like_lot(t) else _resolve_address(t, raw)
    finally:
        _progress = None


def _base_result(kind, raw):
    return {"kind": kind, "input": raw, "city": "", "city_code": "", "area": "", "section": "",
            "sect_code": "", "office": "", "lot_number": "", "lat": None, "lng": None,
            "door": "", "builds": [], "build_note": "", "door_groups": [], "community": "", "map_url": ""}


def _builds_from(m):
    out = []
    for b in m.get("matches") or []:
        out.append({"build_no": b.get("disp", ""), "door": (b.get("door") or "").translate(_FW),
                    "floor": b.get("floor", ""), "area_m2": b.get("area", ""),
                    "use": b.get("mainuse", ""), "attached": b.get("attached") or [],
                    "main_floors": b.get("main_floors_free") or []})     # 便民系統分層明細[{floor,m2}]
    return out


def _door_key(door):
    """門牌 → (路名, [巷弄], 號)，比對門牌搜尋結果用。路名＝到「路/街/大道」為止(段不比，一段/１段寫法不同)；
    沒有路街(例：綠園新村、義民巷)就用號碼前面那段去掉巷弄。寫不出「N號」回 None(不比)；路名空字串＝沒打路名"""
    d = (door or "").translate(_FW).replace(" ", "")
    d = re.sub(r"(\d+)-(\d+)號", r"\1之\2號", d)          # 43-1號＝43之1號
    m = re.match(r"^(.*?)(\d+)(?:之\d+)?號", d)
    if not m:
        return None
    head = m.group(1)
    r = re.match(r"^(.+?(?:路|街|大道))", head)
    road = r.group(1) if r else re.sub(r"\d+[巷弄衖].*$", "", head).strip()
    return road, re.findall(r"(\d+[巷弄衖])", head), m.group(2)


def door_matches(name, key):
    """門牌搜尋結果(例：高雄市OO區OO里２鄰OO路１２３號)是不是使用者打的那個門牌：路名、巷弄、號都要一樣"""
    road, lanes, no = key
    n = (name or "").translate(_FW).replace("台", "臺")
    road = road.replace("台", "臺")
    return bool(road) and road in n and all(x in n for x in lanes) and         re.search(r"(?<!\d)" + no + r"(?:之\d+)?號", n) is not None


def _door_variants(t):
    """定位用門牌：完整 → 去樓層 → 去「之N」(帶之N/樓層的門牌，定位常落到隔壁地號)"""
    v = [t]
    no_floor = re.sub(r"(\d+(?:之\d+)?號)(之\d+)?[\d一二三四五六七八九十]+樓.*$", r"\1\2", t)
    v.append(no_floor)
    v.append(re.sub(r"(\d+號)之\d+$", r"\1", no_floor))          # 236號之2 → 236號
    v.append(re.sub(r"(\d+)之\d+號$", r"\1號", no_floor))        # 236之2號 → 236號
    out = []
    for x in v:
        if x and x not in out:
            out.append(x)
    return out


def _official_door(door):
    """門牌轉成地政登記寫法：236號之2 → 236之2號(樓層保留)"""
    return re.sub(r"(\d+)號之(\d+)", r"\1之\2號", door)


_CN_DIGIT = "零一二三四五六七八九"


def _cn_num(n):
    """12 → 十二、20 → 二十、105 → 一百零五(地政登記樓層寫國字)"""
    n = int(n)
    if n < 10:
        return _CN_DIGIT[n]
    if n < 20:
        return "十" + (_CN_DIGIT[n % 10] if n % 10 else "")
    if n < 100:
        return _CN_DIGIT[n // 10] + "十" + (_CN_DIGIT[n % 10] if n % 10 else "")
    rest = n % 100
    return _CN_DIGIT[n // 100] + "百" + ("" if not rest else ("零" + _CN_DIGIT[rest] if rest < 10 else _cn_num(rest)))


def _easymap_door(full):
    """地籍便民(easymap)「門牌地址定位」：用地政登記資料查 門牌 → 建號 → 座落地號。
    比「國土測繪門牌點位 → 該點的地號」準：門牌點常偏到隔壁地號(例：三多二路357巷23號點位在盛興段476，
    登記在 474)。easymap 擋海外，桌面版在台灣電腦上跑才連得到；連不到/查無就回 None，照舊法。
    回傳 {sect_code, sect_name, landno8, lot_number, bno8, door}；查無此門牌回 {}；連不到回 None"""
    # 樓層改國字(地政寫「十二樓」，寫 12樓 查不到)；沒樓層也試(地號一樣，只是建號可能是同棟別戶)
    with_floor = re.sub(r"(\d+)樓", lambda m: _cn_num(m.group(1)) + "樓", full)
    no_floor = re.sub(r"(號(?:之\d+)?)[\d一二三四五六七八九十百]+樓.*$", r"\1", full)
    tries = [x for i, x in enumerate([with_floor, no_floor]) if x and x not in [with_floor, no_floor][:i]]
    for q in tries:
        try:
            data = urllib.parse.urlencode({"fullplate": q}).encode("utf-8")
            req = urllib.request.Request("https://easymap.moi.gov.tw/Z10Web/RoadPath_ajax_detail", data=data, headers={
                "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)", "X-Requested-With": "XMLHttpRequest",
                "Referer": "https://easymap.moi.gov.tw/Z10Web/Normal",
                "Content-Type": "application/x-www-form-urlencoded; charset=UTF-8"})
            try:
                h = urllib.request.urlopen(req, timeout=10).read().decode("utf-8", "replace")
            except urllib.error.URLError as e:
                if "CERTIFICATE" not in str(e).upper():
                    raise
                import certifi
                h = urllib.request.urlopen(req, timeout=10, context=ssl.create_default_context(cafile=certifi.where())
                                           ).read().decode("utf-8", "replace")
        except Exception:
            return None                                  # 連不到(海外/網路)：不再試，交給舊法
        txt = re.sub(r"\s+", " ", re.sub(r"<[^>]+>", " ", re.sub(r"<(script|style).*?</\1>", " ", h, flags=re.S)))
        got = parse_easymap_door(txt)
        if got:
            return got
    return {}                                            # 連得上、但地政登記查無此門牌


def _lot8(land):
    mother, child = int(land[:4]), int(land[4:])
    return f"{mother}" + (f"-{child}" if child else "")


def parse_easymap_door(txt):
    """地籍便民門牌查詢結果(已去標籤的文字) → {door, sect_code, sect_name, landno8, lot_number, lots, bno8}；看不懂回 None。
    兩種版面：
    ① 一筆地號：「地段 1234 ○○段 地號 01230000 … 建號 00456000」
    ② 建物坐落好幾筆(2026-11-26 ○○新村12之1號，以前讀不懂當成查無)：
       「此建物座落於多筆地號，請點選查詢： 01240000 地號 01250000 地號 … 地段 1234 ○○段 建號 00457000」"""
    m = re.search(r"查詢結果門牌:\s*(\S+).*?此建物座落於多筆地號[^0-9]*((?:\d{8}\s*地號\s*)+).*?"
                  r"地段\s+(\d{4})\s+(\S+)\s+建號\s+(\d{8})", txt)
    if m:
        lands = list(dict.fromkeys(re.findall(r"\d{8}", m.group(2))))
        return {"door": m.group(1).translate(_FW), "sect_code": m.group(3), "sect_name": m.group(4),
                "landno8": lands[0], "lot_number": _lot8(lands[0]), "lots": [_lot8(x) for x in lands],
                "bno8": m.group(5)}
    m = re.search(r"查詢結果門牌:\s*(\S+).*?地段\s+(\d{4})\s+(\S+)\s+地號\s+(\d{8})(?:.*?建號\s+(\d{8}))?", txt)
    if m:
        land = m.group(4)
        return {"door": m.group(1).translate(_FW), "sect_code": m.group(2), "sect_name": m.group(3),
                "landno8": land, "lot_number": _lot8(land), "lots": [_lot8(land)], "bno8": m.group(5) or ""}
    return None


def _resolve_address_easymap(t, raw, door, em):
    """地籍便民查到的地號 → 位置、建號(此地號上比對門牌)、社區"""
    city, code, town, tid, _rest = _split_city_town(t)
    secs = (_get("/api/sections", city=code, area=tid).get("sections") or []) if tid else []
    sec = next((s for s in secs if str(s.get("id")) == em["sect_code"]), None)
    _step(1)
    if not sec:
        return None
    res = _base_result("address", raw)
    res.update(city=city, city_code=code, area=town, section=sec.get("name") or em["sect_name"],
               sect_code=em["sect_code"], office=sec.get("office", ""), lot_number=em["lot_number"], door=door,
               lot_source="easymap")
    pb = _get("/api/parcelbatch", city=code, office=res["office"], sect=res["sect_code"], landno=em["landno8"])
    if pb.get("status") != "OK" or pb.get("lat") is None:
        return None
    res["lat"], res["lng"] = float(pb["lat"]), float(pb["lng"])
    _step(2)
    try:
        m = _get("/api/matchdoor", timeout=40, city=code, sect=res["sect_code"], landno=res["lot_number"],
                 door=door, office=res["office"])
    except LandmapError:
        m = {}
    builds = _builds_from(m)
    bno = str(int(em["bno8"][:5])) + (f"-{int(em['bno8'][5:])}" if em["bno8"] and int(em["bno8"][5:]) else "") \
        if em["bno8"] else ""
    # 有寫樓層：地籍便民直接告訴我們是哪一戶。沒寫樓層時它只回同門牌的第一個建號(例：內埔鄉永田路7號有 281、282
    # 兩個建號卻只回 281)，不能拿來篩，要全部列出來給使用者挑
    # 12-09 使用者：「OO路123號11樓」忘了打之2 → 地籍便民只回同層第一戶(之1)，以前就只剩之1(還顯示已勾 1/1)。
    # 只有門牌寫到「樓之幾」才拿地籍便民那一戶篩；沒寫之幾＝同層每一戶都列出來，讓使用者自己挑(見 floor_ambiguous)
    if bno and len(builds) > 1 and re.search(r"樓之\s*\d", door):
        same = [b for b in builds if str(b.get("build_no")) == bno]
        builds = same or builds
    res["builds"] = builds
    res["lots"] = em.get("lots") or [res["lot_number"]]       # 建物坐落的全部地號(第一筆＝lot_number)
    res["build_note"] = (m.get("note", "") if builds else
                         f"地籍便民登記資料：此門牌在 {res['section']} {res['lot_number']} 地號"
                         + (f"（建號 {bno}）" if bno else "") + "，但阿生地圖建物資料暫時對不到")
    _step(3)
    res["community"] = _community(code, res["lat"], res["lng"], res["section"], res["lot_number"], door)
    _step(4)
    res["map_url"] = map_url(res["lat"], res["lng"], door)
    return res


def _resolve_address(t, raw):
    from concurrent.futures import ThreadPoolExecutor
    res = _base_result("address", raw)
    t = _official_door(t)
    _c2, _code2, _t2, _id2, door = _split_city_town(t)
    door = strip_village(door)
    res["door"] = door
    # ① 先問地籍便民(地政登記：門牌→建號→地號)，最準
    em = _easymap_door(t)
    if em:
        try:
            r_em = _resolve_address_easymap(t, raw, door, em)
            if r_em:
                return r_em
        except LandmapError:
            pass
    # ② 地籍便民連不到/查無：國土測繪門牌點位 → 該點地號 → 比對門牌(對不到再找附近地號)
    variants = _door_variants(t)
    want_city, _wc, want_town, _wt, _wr = _split_city_town(t)

    key = _door_key(door)
    if key and not key[0]:
        raise LandmapError("地址少了路名（或街名），例：OO區OO路123號11樓")
    near = []                           # 被擋掉的相近門牌(找不到時列給使用者參考)

    def locate(q):                      # 門牌 → (候選, 地號資訊)
        try:
            for again in (True, False):
                j = _get("/api/address", q=q)
                cands = [c for c in (j.get("results") or []) if c.get("type") == "門牌"]
                if not cands:
                    return None
                # 外縣市/別區的同號門牌不要(見 same_place)；可能是一時查無被模糊配錯，等一下重查一次
                cands = [c for c in cands if same_place(c.get("name", ""), want_city, want_town)]
                if cands or not again:
                    break
                time.sleep(1.5)
            if not cands:
                return None
            # 12-09 使用者：打錯的地址(OO路223號＝不存在)，門牌搜尋是模糊比對，會回同區「別條路」的同號門牌
            # (XX路223號)→ 以前直接用第一筆，查出不相干的地段地號。→ 路名、巷弄、號都要跟打的一樣才採用
            if key:
                ok = [c for c in cands if door_matches(c.get("name", ""), key)]
                near.extend(c.get("name", "") for c in cands if c not in ok)
                cands = ok
                if not cands:
                    return None
            c = cands[0]
            lat, lng = float(c["lat"]), float(c["lng"])
            return c, _parcel_at(lat, lng), lat, lng
        except LandmapError:
            return None

    def match(p):
        try:
            return _get("/api/matchdoor", timeout=40, city=p.get("cityCode"), sect=p.get("sectNo"),
                        landno=p.get("landNo"), door=door, office=p.get("office"))
        except LandmapError:
            return {}

    with ThreadPoolExecutor(4) as ex:
        located = [x for x in ex.map(locate, variants) if x]          # 依寫法順序
        _step(1)
        _step(2)
        if not located:
            seen = []
            for n in near:
                n = strip_village(re.sub(r"^.*?[市縣](.{1,3}?[區鄉鎮市])", "", n.translate(_FW)))
                if n and n not in seen:
                    seen.append(n)
            raise LandmapError("找不到這個地址，請確認縣市、行政區、路名與門牌號"
                               + (f"\n（同區相近的門牌：{'、'.join(seen[:4])}）" if seen else ""))
        uniq, order = {}, []
        for x in located:
            key = (x[1].get("sectNo"), x[1].get("landNo"))
            if key not in uniq:
                uniq[key] = x
                order.append(key)
        matches = dict(zip(order, ex.map(lambda k: match(uniq[k][1]), order)))
        _step(3)
    chosen = next((k for k in order if (matches.get(k) or {}).get("matches")), None)
    if not chosen and em is None:                       # 地籍便民連不到才找附近(連得到又查無＝登記沒有這個門牌，找也白找)
        # 門牌定位點常落在隔壁地號(例：三多二路357巷23號 定位在盛興段476，建號 2697 其實登記在 474)
        # → 往外一圈一圈找相鄰地號，逐筆比對門牌；對到的才是真正的地號
        found = _search_neighbors(uniq[order[0]], set(order), match)
        if found:
            key, x, m = found
            uniq[key], matches[key] = x, m
            order.insert(0, key)
            chosen = key
    c, p, lat, lng = uniq[chosen or order[0]]
    city, code, town, _tid, _rest = _split_city_town(c.get("name", "") or t)
    if not town:
        city, code, town, _tid, _rest = _split_city_town(t)
    res.update(lat=lat, lng=lng, city=norm_city(p.get("cityName") or city), city_code=p.get("cityCode") or code,
               area=town, section=p.get("sectName", ""), sect_code=p.get("sectNo", ""), office=p.get("office", ""),
               lot_number=p.get("landNo", ""))
    if chosen:
        res["builds"] = _builds_from(matches[chosen])
        res["build_note"] = matches[chosen].get("note", "")
    else:
        # 附近地號都對不到：地號只是「門牌定位點落在的那筆」，不一定是這個門牌的土地 → 要明確警告
        res["lot_uncertain"] = True
        why = ("地籍便民的地政登記資料查無此門牌" if em == {} else
               "這個門牌在定位點附近的地號都找不到對應建號")
        res["build_note"] = (f"⚠ {why}，地號只是「門牌定位點落在的那一筆」，"
                             "可能不是這棟房子的土地（透天新建未登記、門牌整編、或門牌寫法不同）。請用謄本或地籍圖確認地號。")
    res["community"] = _community(res["city_code"], res["lat"], res["lng"], res["section"], res["lot_number"], door)
    _step(4)
    res["map_url"] = map_url(res["lat"], res["lng"], door)
    return res


def _resolve_lot(t, raw):
    res = _base_result("lot", raw)
    city, code, town, tid, rest = _split_city_town(t)
    if not (city and town):
        raise LandmapError("地號請包含行政區，例如：前鎮區竹北段一小段2096")
    m = re.match(r"(.+?段(?:.+?小段)?)(\d+)(?:-(\d+))?(?:地號)?$", rest)
    if not m:
        raise LandmapError("看不懂地號格式，例如：前鎮區竹北段一小段2096 或 芎蕉段13-1")
    sect_name, mother, child = m.group(1), m.group(2), m.group(3)
    secs = (_get("/api/sections", city=code, area=tid).get("sections") or [])
    _step(1)
    sec = next((s for s in secs if s.get("name") == sect_name), None)
    if not sec:
        raise LandmapError(f"{town}找不到「{sect_name}」，請確認段名（含小段）")
    lot = mother + (f"-{child}" if child and int(child) else "")
    res.update(city=city, city_code=code, area=town, section=sect_name, sect_code=sec["id"],
               office=sec.get("office", ""), lot_number=lot)
    landno = f"{int(mother):04d}{int(child or 0):04d}"
    pb = _get("/api/parcelbatch", city=code, office=res["office"], sect=res["sect_code"], landno=landno)
    _step(2)
    if pb.get("status") != "OK" or pb.get("lat") is None:
        raise LandmapError("查不到這個地號的位置（可能地號不存在或已合併/分割）")
    res["lat"], res["lng"] = float(pb["lat"]), float(pb["lng"])
    from concurrent.futures import ThreadPoolExecutor
    with ThreadPoolExecutor(2) as ex:
        f_com = ex.submit(_community, code, res["lat"], res["lng"], sect_name, lot)
        try:
            g = _get("/api/parcelbuildings", timeout=40, city=code, sect=res["sect_code"], landno=landno)
            res["door_groups"] = g.get("groups") or []
            res["build_note"] = f"此地號上共有 {g.get('total', 0)} 個建號" if g.get("total") else "此地號上沒有登記建物（純土地）"
        except LandmapError:
            res["build_note"] = "建物資料暫時查不到"
        _step(3)
        res["community"] = f_com.result()
        _step(4)
    res["map_url"] = map_url(res["lat"], res["lng"])
    return res


def door_group_text(g):
    """parcelbuildings 的門牌群組 → 「和平二路232~240號」「和平二路236號之1~之2」"""
    pre, lo, hi = g.get("pre", ""), g.get("lo"), g.get("hi")
    s = f"{pre}{lo}號" if lo == hi else f"{pre}{lo}~{hi}號"
    if g.get("sub"):
        zlo, zhi = g.get("zlo"), g.get("zhi")
        s = f"{pre}{lo}號之{zlo}" + (f"~之{zhi}" if zhi != zlo else "")
    return f"{s}（{g.get('n', 0)} 戶）"


def floor_ambiguous(door, builds):
    """門牌寫到樓層、沒寫「樓之幾」，這層卻有好幾戶(例：11樓之1、11樓之2)→ True：不要替使用者猜，要他自己勾"""
    door = door or ""
    return bool(re.search(r"樓", door)) and not re.search(r"樓之\s*\d", door) and len(builds or []) > 1


def lookup_door_in_lot(res, door):
    """地號查詢後，使用者補打門牌(含樓層)→ 在這個地號找建號"""
    m = _get("/api/matchdoor", timeout=40, city=res["city_code"], sect=res["sect_code"],
             landno=f"{int(res['lot_number'].split('-')[0]):04d}{int((res['lot_number'].split('-') + ['0'])[1]):04d}",
             door=door, office=res["office"])
    return _builds_from(m), m.get("note", "")
