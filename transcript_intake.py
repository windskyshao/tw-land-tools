"""📥 建好新案件後接謄本(2026-12-04)：問「這件的謄本調了嗎？」
- 還沒調 → 帶去調(電子／電傳)
- 已經調好 → 開使用者常放謄本的資料夾(記住上次選的)，讀每份 PDF 裡寫的地段地號，
  挑出是這件的(打勾)；不是這件的、看不出來的另外標出來 → 複製進「0.謄本」→ 接著結構化
- 列出「哪幾筆已經有謄本、哪幾筆還沒有」

比對：一邊是案件資料(data.json 每一筆的 區、地段、地號、建號)，
另一邊是謄本上寫的(先讀 PDF 文字：電子謄本「OO區OO段 0123-0000地號」、電傳「高雄市 OO區 0999OO段 04567-000建號」；
讀不到字才看檔名；都看不出來 → unknown，讓使用者自己決定)。
地號統一寫法(0399-0000 → 399、0399-0001 → 399-1)，區也要一樣(不同區有同名的段)。
"""
import os
import re
import unicodedata

MATCH, MISMATCH, UNKNOWN, MAP = "match", "mismatch", "unknown", "map"
_NOT_REGISTER = ("地籍圖", "成果圖", "_標註", "異動索引", "平面圖", "位置圖", "使用分區", "分區證明", "使照", "使用執照")
# 標題行以外也會出現「XX段 0000-000建號」的行(共有部分、共同擔保…)：有這些字的不是這一筆的標題
_NOT_HEAD = ("共有部分", "共同擔保", "坐落", "座落", "基地", "分割", "重測", "地上建物", "權狀", "登記事項", "合併",
             "轉載", "：", ":")
_COUNTY = re.compile(r"^[一-鿿]{2}[縣市]")
_SEC = r"[一-鿿]+?段(?:[一二三四五六七八九十]+小段)?"
_HEAD = re.compile(r"^(?P<place>.*?" + _SEC + r")\s*(?P<num>\d{1,5}-\d{1,4})\s*(?P<kind>地號|建號)$")
_SITE = re.compile(r"(" + _SEC + r")\s*((?:\d{1,4}-\d{4}\s*)+)")
_cache = {}


def _nfkc(s):
    return unicodedata.normalize("NFKC", str(s or "")).replace("巿", "市").replace("臺", "台")


def norm_num(s):
    """0399-0000 → 399；0399-0001 → 399-1；897-3 → 897-3；02159-000 → 2159"""
    s = _nfkc(s).strip()
    m = re.match(r"^0*(\d+)(?:-0*(\d+))?$", s)
    if not m:
        return s
    a, b = m.group(1) or "0", m.group(2)
    return a if not b or int(b) == 0 else f"{a}-{int(b)}"


def _clean_place(place):
    """「高雄市 OO區 0999OO段」→「OO區OO段」(去縣市、地段代碼、空白)"""
    p = re.sub(r"[\s\d]+", "", _nfkc(place))
    return _COUNTY.sub("", p) if len(p) > 5 else p


def _head_ref(line):
    line = _nfkc(line).strip()
    if not line or any(k in line for k in _NOT_HEAD):
        return None
    m = _HEAD.match(line)
    if not m:
        return None
    place = _clean_place(m.group("place"))
    if len(place) > 14:
        return None
    return (place, norm_num(m.group("num")), "地號" if m.group("kind") == "地號" else "建號")


def _text_of(path, max_pages=60):
    try:
        import pypdfium2 as pdfium
    except Exception:
        return ""
    try:
        pdf = pdfium.PdfDocument(path)
        out = []
        for i in range(min(len(pdf), max_pages)):
            out.append(pdf[i].get_textpage().get_text_bounded())
        pdf.close()
        return "\n".join(out)
    except Exception:
        return ""


def _refs_from_text(text):
    refs, lines = [], text.splitlines()
    for i, ln in enumerate(lines):
        r = _head_ref(ln)
        if r and r not in refs:
            refs.append(r)
        if "地上建物建號" in ln:                # 土地謄本：「地上建物建號：OO段 01234-000」
            for sec, num in re.findall("(" + _SEC + r")\s*(\d{1,5}-\d{3})", _nfkc(ln)):
                r2 = (_clean_place(sec), norm_num(num), "地上建")
                if r2 not in refs:
                    refs.append(r2)
        if "坐落地號" in ln:                    # 建物謄本的「建物坐落地號：OO段 0123-0000 0123-0001」(電傳在下一行)
            for seg in (ln, lines[i + 1] if i + 1 < len(lines) else ""):
                for sec, nums in _SITE.findall(_nfkc(seg)):
                    for n in nums.split():
                        r2 = (_clean_place(sec), norm_num(n), "坐落")
                        if r2 not in refs:
                            refs.append(r2)
    return refs


def _refs_from_name(path):
    """檔名：電子「土地登記第二類謄本-OO區OO段 0123-0000地號」、自己取的「OO區OO段12 13 13-1土謄」「OO段45建號」"""
    n = _nfkc(os.path.splitext(os.path.basename(path))[0])
    if "謄本-" in n:
        n = n.split("謄本-", 1)[1]
    kind = "建號" if ("建號" in n or "建物" in n) and "地號" not in n else "地號"
    refs = []
    for part in n.split("+"):
        m = re.search(r"(" + _SEC + r")[\s\-]*((?:\d{1,5}(?:-\d{1,4})?[\s、,，]*)+)", part)
        if not m:
            continue
        k = "建號" if "建號" in part else ("地號" if "地號" in part else kind)
        place = _clean_place(part[:m.start(1)] + m.group(1))
        for num in re.findall(r"\d{1,5}(?:-\d{1,4})?", m.group(2)):
            r = (place, norm_num(num), k)
            if r not in refs:
                refs.append(r)
    return refs


_map_cache = {}
_OTHER_KIND = ("成果圖", "謄本-", "標示部", "所有權", "他項", "異動索引", "使用分區", "分區證明", "使照", "使用執照",
               "平面圖", "格局", "合併列印", "_temp")


def looks_cadastral(path):
    """檔名沒寫「地籍圖」的 PDF 是不是地籍圖謄本(12-17 使用者：電子謄本下載的叫 114TC097145PIC1.pdf，
    行銷簡報、案件進度都認不出來)：只讀第一頁，開頭印著「地籍圖謄本」就是。地籍圖工具標註後的也還有這幾個字。
    檔名一看就是別種(成果圖、登記謄本、異動索引…)的不讀。同一個檔沒改過不重讀"""
    name = os.path.basename(path)
    if not name.lower().endswith(".pdf") or any(k in name for k in _OTHER_KIND):
        return False
    try:
        st = os.stat(path)
        key = (os.path.abspath(path), st.st_mtime, st.st_size)
    except OSError:
        return False
    if key not in _map_cache:
        _map_cache[key] = "地籍圖謄本" in _text_of(path, max_pages=1)[:300]
    return _map_cache[key]


def read_pdf(path):
    """一份謄本 PDF → dict(refs=[(地方, 號, 地號/建號/坐落)], src=text/name/"", tool=電子/電傳/None, is_map)"""
    try:
        st = os.stat(path)
        key = (os.path.abspath(path), st.st_mtime, st.st_size)
    except OSError:
        key = None
    if key in _cache:
        return _cache[key]
    name = os.path.basename(path)
    info = dict(refs=[], src="", tool=None, is_map=any(k in name for k in _NOT_REGISTER))
    if not info["is_map"]:
        text = _text_of(path)
        if "地籍圖謄本" in text[:200]:
            info["is_map"] = True
        else:
            refs = _refs_from_text(text)
            if refs:
                info.update(refs=refs, src="text")
            else:
                refs = _refs_from_name(path)
                if refs:
                    info.update(refs=refs, src="name")
            if "ep.land.nat.gov.tw" in text or "電子謄本" in text:
                info["tool"] = "電子"
            elif "如需登記謄本" in text or any(k in name for k in ("標示部", "所有權部", "他項權利部")):
                info["tool"] = "電傳"
            elif "謄本-" in name:
                info["tool"] = "電子"
    if key:
        _cache[key] = info
    return info


def case_targets(data_list):
    """案件資料 → 要有謄本的每一筆：dict(area, section, num, kind=地號/建號, label)"""
    out, seen = [], set()
    for e in data_list or []:
        area, sec = _nfkc(e.get("area", "")).strip(), _nfkc(e.get("section", "")).strip()
        if not sec:
            continue
        lot = norm_num(e.get("lot_number", ""))
        builds = [b.get("build_no") for b in (e.get("builds") or []) if b.get("build_no")] or \
                 ([e["build_no"]] if e.get("build_no") else [])
        for num, kind in [(lot, "地號")] + [(norm_num(b), "建號") for b in builds]:
            k = (area, sec, num, kind)
            if num and k not in seen:
                seen.add(k)
                out.append(dict(area=area, section=sec, num=num, kind=kind, label=f"{sec} {num} {kind}"))
    return out


def _sec_ok(place, sec):
    """段名一樣；容許少一個字(段名有造字，PDF 讀不出來那個字，例：厦莊段 → 莊段)"""
    if place.endswith(sec):
        return True
    return len(sec) >= 3 and any(place.endswith(sec[:i] + sec[i + 1:]) for i in range(len(sec) - 1))


def _hit(t, ref, kinds):
    place, num, kind = ref
    return (kind in kinds and num == t["num"] and _sec_ok(place, t["section"])
            and (not t["area"] or len(place) <= len(t["section"]) or t["area"] in place))


def expand_targets(targets, infos):
    """同一批謄本裡看得出「這件的建物」→ 那些建號也算這件的：
    建物標示部寫了坐落地號是這件的地號、土地謄本(這件的地號)寫了地上建物建號 → 電傳的所有權部、他項權利部只寫建號也對得上"""
    out = list(targets)
    keys = {(t["section"], t["num"], t["kind"]) for t in out}
    lands = [t for t in targets if t["kind"] == "地號"]
    for i in infos:
        refs = i.get("refs") or []
        mine = any(_hit(t, r, ("坐落",)) for t in lands for r in refs) or             any(_hit(t, r, ("地號",)) for t in lands for r in refs)
        if not mine:
            continue
        for place, num, kind in refs:
            if kind in ("建號", "地上建"):
                t0 = next((t for t in lands if _sec_ok(place, t["section"])), None)
                if t0 and (t0["section"], num, "建號") not in keys:
                    keys.add((t0["section"], num, "建號"))
                    out.append(dict(area=t0["area"], section=t0["section"], num=num, kind="建號",
                                    label=f"{t0['section']} {num} 建號", derived=True))
    return out


def file_status(info, targets):
    """這份 PDF 是不是這件的：match / mismatch / unknown / map(地籍圖等，不用比)"""
    if info.get("is_map"):
        return MAP
    if not info.get("refs"):
        return UNKNOWN
    for t in targets:
        kinds = ("地號", "坐落") if t["kind"] == "地號" else ("建號",)
        if any(_hit(t, r, kinds) for r in info["refs"]):
            return MATCH
    refs = info["refs"]
    if all(k == "建號" for _p, _n, k in refs) and any(           # 只有建號、同一段：可能是這件的建物(看不出在哪個地號上)
            _sec_ok(p, t["section"]) and (not t["area"] or t["area"] in p or len(p) <= len(t["section"]))
            for p, _n, _k in refs for t in targets):
        return UNKNOWN
    return MISMATCH


def describe(info):
    """謄本上寫的是哪一件(給使用者看)：「OO區OO段 123地號、124地號」"""
    heads = [r for r in info.get("refs") or [] if r[2] in ("地號", "建號")] or list(info.get("refs") or [])
    if not heads:
        return "看不出是哪一件"
    place = heads[0][0]
    nums = "、".join(f"{n}{'地號' if k == '坐落' else ('建號' if k == '地上建' else k)}" for p, n, k in heads[:4] if p == place)
    more = f"…等 {len(heads)} 筆" if len(heads) > 4 else ""
    return f"{place} {nums}{more}"


def coverage(targets, infos):
    """每一筆有沒有謄本：[(target, True/False)]。土地看土地謄本(地號標題)，建物看建物謄本(建號標題)"""
    return [(t, any(_hit(t, r, (t["kind"],)) for i in infos for r in i.get("refs") or [])) for t in targets
            if not t.get("derived")]


def checklist_text(cov):
    return "\n".join(f"{'✓' if ok else '✗'} {t['label']}　{'謄本 有' if ok else '謄本 還沒有'}" for t, ok in cov)


def pdfs_in(folder, limit=150):
    """資料夾裡的 PDF(最新的 limit 份；不往下層找)"""
    try:
        fs = [os.path.join(folder, n) for n in os.listdir(folder) if n.lower().endswith(".pdf")]
    except OSError:
        return []
    fs = [f for f in fs if os.path.isfile(f)]
    fs.sort(key=lambda f: os.path.getmtime(f), reverse=True)
    return fs[:limit]


def lookup_text(info):
    """不是這件的謄本 → 萬用查詢要填的字(例：OO區OO段123)"""
    for p, n, k in info.get("refs") or []:
        if k in ("地號", "坐落"):
            return f"{p}{n}"
    r = (info.get("refs") or [None])[0]
    return f"{r[0]}{r[1]}" if r else ""


