# -*- coding: utf-8 -*-
"""物件周邊「有出處的事實」：給 ✨ AI 行銷文(訴求重點)用，也給行銷簡報讀重要設施 PDF。

2026-11-27 使用者：AI 寫的訴求重點沒有新資料、還會自己編(「位於綠園新村商圈」「交通動線便捷」)。
→ 把下面這些查得到、有出處的資料交給 AI，並規定只能用這些寫環境/建設/交通：
  ① 重要設施：案件「1.基本資料/03_重要設施*.pdf」(富住通/圖霸 map8 或舊台灣地圖網)的清單＋距離(不含嫌惡設施)
  ② 重大建設新聞：阿生地圖新聞(/data/news.json，約近兩週)，同縣市、離物件幾公里內或寫到同一區的
     重大建設／產業設廠／都更
"""
import glob
import json
import math
import os
import re
import urllib.request


# ---------------------------------------------------------------- ① 重要設施 PDF
def facility_rows(doc):
    """重要設施 PDF(fitz 文件) → [(編號, 名稱, 距離)]。
    清單是一般文字(不是表格物件)：依第一頁表頭「名稱/重要設施」「地址」「距離」的位置切欄。
    表頭：台灣地圖網＝「名稱」；富住通(圖霸 map8，2026-11-27 起)＝「重要設施」「嫌惡設施」。
    嫌惡設施表(高壓電塔、宮廟…)行銷用不列：那張表以下(含之後的頁)都略過。
    以編號欄的數字當每一列的中心；名稱太長會折成上下兩行 → 中心上下 12pt 內的名稱字都算這一列"""
    pg = doc[0]
    hw = {w[4]: w for w in pg.get_text("words")
          if w[4] in ("名稱", "地址", "重要設施", "嫌惡設施") or w[4].startswith("距離")}
    nh = next((hw[k] for k in ("重要設施", "嫌惡設施") if k in hw), None)
    x_name = hw["名稱"][0] - 45 if "名稱" in hw else (nh[0] - 20 if nh else 100)
    x_addr = hw["地址"][0] - 100 if "地址" in hw else 215
    x_dist = next((w[0] for k, w in hw.items() if k.startswith("距離")), 440) - 5
    rows, stop_y = [], {}
    for pi, p in enumerate(doc):
        if stop_y:                                   # 前一頁已經進到嫌惡設施表 → 後面都是它
            break
        words = p.get_text("words")
        for w in words:
            if w[4] == "嫌惡設施" and pi not in stop_y:
                stop_y[pi] = w[1] - 2
        nos = sorted((w for w in words if w[0] < x_name and w[4].isdigit()), key=lambda w: w[1])
        for i, nw in enumerate(nos):
            y0 = nw[1]
            if pi in stop_y and y0 >= stop_y[pi]:
                continue
            lo = (nos[i - 1][1] + y0) / 2 if i else y0 - 12
            hi = (nos[i + 1][1] + y0) / 2 if i + 1 < len(nos) else y0 + 12
            lo, hi = max(lo, y0 - 12), min(hi, y0 + 12)
            near = sorted((w for w in words if lo <= w[1] < hi), key=lambda w: (round(w[1]), w[0]))
            name = "".join(w[4] for w in near if x_name <= w[0] < x_addr)
            dist = next((w[4] for w in near if w[0] >= x_dist and re.fullmatch(r"[\d.]+", w[4])), "")
            if name:
                rows.append((nw[4], name, dist))
    return rows


def facility_facts(case_dir, limit=10):
    """案件的重要設施 PDF → (句子清單, 出處)；沒有檔案回 ([], "")"""
    if not case_dir:
        return [], ""
    pdfs = sorted(glob.glob(os.path.join(case_dir, "1.基本資料", "*重要設施*.pdf")), key=os.path.getmtime)
    if not pdfs:
        return [], ""
    import fitz
    doc = fitz.open(pdfs[-1])
    try:
        rows = facility_rows(doc)
        m = re.search(r"週邊\s*(\d+)\s*公尺", doc[0].get_text())
    finally:
        doc.close()
    if not rows:
        return [], ""
    seen, out = set(), []
    for _no, name, dist in sorted(rows, key=lambda r: float(r[2]) if r[2] else 9e9):
        if name in seen:
            continue
        seen.add(name)
        out.append(f"{name}（約 {dist} 公尺）" if dist else name)
        if len(out) >= limit:
            break
    src = f"重要設施查詢（{os.path.basename(pdfs[-1])}" + (f"，查詢範圍週邊 {m.group(1)} 公尺" if m else "") + "）"
    return out, src


# ---------------------------------------------------------------- ② 阿生地圖重大建設新聞
NEWS_CATS = ("重大建設", "產業設廠", "都更")


def _km(a, b, c, d):
    r = 6371.0
    p1, p2 = math.radians(a), math.radians(c)
    dp, dl = p2 - p1, math.radians(d - b)
    h = math.sin(dp / 2) ** 2 + math.cos(p1) * math.cos(p2) * math.sin(dl / 2) ** 2
    return 2 * r * math.asin(math.sqrt(h))


_ROUGH_PREC = ("區約略",)        # 新聞位置只知道「在哪一區」→ 座標是那一區的中心點，算距離沒意義


def _topic_key(title):
    """同一件事的判斷用：拿掉縣市/區名、標點後的標題"""
    t = re.sub(r"[臺台]?[一-鿿]{1,2}[市縣]|[一-鿿]{1,3}區", "", title or "")
    return re.sub(r"[^一-鿿A-Za-z0-9]", "", t)


def _same_topic(a, b):
    """兩則標題有 5 個字以上一模一樣(例：「捷運小港林園線」)→ 同一件事"""
    import difflib
    a, b = _topic_key(a), _topic_key(b)
    m = difflib.SequenceMatcher(None, a, b).find_longest_match(0, len(a), 0, len(b))
    return m.size >= 5


def pick_news(items, lat=None, lng=None, city="", area="", max_km=3.0, limit=4):
    """新聞清單 → 跟這個物件有關的重大建設新聞(近的優先，再看新舊)。
    條件：分類是重大建設/產業設廠/都更；同縣市；而且
      ・位置精確(地號/路/約略地點)：離物件 max_km 公里內 → 附 _km(公里)
      ・位置只到「區」(座標是區中心)：跟物件同一區才算 → _same_area
      ・標題/地點/摘要寫到物件那一區 → _same_area
    12-11 使用者：大寮的案子帶進小港的新聞(小港區中心離物件剛好 6 公里)→ 區中心不能拿來算距離。
    同一件事好幾則(捷運小港林園線 ×3)只留最近/最新的一則"""
    norm = lambda s: (s or "").replace("台", "臺")
    city, area = norm(city), norm(area)
    short = area[:-1] if len(area) >= 3 else area            # 「仁武區」→ 標題常只寫「仁武」
    out = []
    for it in items or []:
        if it.get("cat") not in NEWS_CATS:
            continue
        if city and norm(it.get("county")) and norm(it.get("county")) != city:
            continue
        text = norm(it.get("place", "") + it.get("title", "") + it.get("sum", ""))
        km, same = None, bool(area and (area in text or (short and short in text)))
        if city and not norm(it.get("county")) and not same:
            continue        # 12-11：沒標縣市的(外國新聞「美國」被定位到高雄市區)不靠座標收，要寫到這一區才算
        for loc in it.get("locs") or []:
            try:
                if loc.get("prec") in _ROUGH_PREC:
                    if area and area in norm(loc.get("label")):
                        same = True
                    continue
                if lat is None or lng is None:
                    continue
                d = _km(float(lat), float(lng), float(loc["lat"]), float(loc["lng"]))
                if d <= max_km and (km is None or d < km):
                    km = d
            except Exception:
                pass
        if km is None and not same:
            continue
        out.append(dict(it, _km=km, _same_area=area if same else ""))
    out.sort(key=lambda x: x.get("dt", ""), reverse=True)
    out.sort(key=lambda x: x["_km"] if x["_km"] is not None else max_km + 1)   # 有距離的近到遠，同區的接後面(各自新到舊)
    kept = []
    for it in out:
        if not any(_same_topic(it.get("title"), k.get("title")) for k in kept):
            kept.append(it)
    return kept[:limit]


def where_text(it):
    """「約 1.8 公里」／「同在大寮區」"""
    if it.get("_km") is not None:
        return f"約 {it['_km']:.1f} 公里"
    return f"同在{it['_same_area']}" if it.get("_same_area") else ""


def news_facts(lat, lng, city, area, base="https://map.windsky-sky.com", timeout=20):
    """→ (句子清單, 出處)；連不上回 ([], "")"""
    try:
        req = urllib.request.Request(base + "/data/news.json", headers={"User-Agent": "Mozilla/5.0 LandRegDesktop"})
        items = json.loads(urllib.request.urlopen(req, timeout=timeout).read().decode("utf-8")).get("items") or []
    except Exception:
        return [], ""
    got = pick_news(items, lat, lng, city, area)
    lines = [f"{(it.get('dt') or '')[:10]}【{it.get('src', '')}】{it.get('title', '')}（距物件：{where_text(it)}）"
             + (f"：{it['sum']}" if it.get("sum") else "") for it in got]
    return lines, ("阿生地圖房產新聞（近期重大建設／產業設廠／都更：3 公里內，或跟物件同一區）" if lines else "")


def news_titles(lines):
    """news_facts 的句子 → 給完成視窗列的短標題(標題＋距離，不含日期、摘要)"""
    out = []
    for ln in lines:
        m = re.match(r"\S*?【[^】]*】(.*?（距物件：[^）]*）)", ln)
        out.append(m.group(1) if m else ln[:60])
    return out


def facts_block(sections):
    """[(標題, 句子清單, 出處)] → 給 AI 的「周邊資料」文字；全部沒有回 "" """
    parts = []
    for title, lines, src in sections:
        if lines:
            parts.append(f"【{title}】（出處：{src}）\n" + "\n".join(f"- {x}" for x in lines))
    return "\n\n".join(parts)
