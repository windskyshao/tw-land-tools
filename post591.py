"""📤 刊登到 591：把案件資料夾的資料代填進 591「刊登出售」表單，停在「保存資料，下一步」前面讓使用者自己看、自己按。

2026-12-01 使用者要求：
- 591 沒有仲介上架 API → 用一個專用 Chrome(遠端偵錯埠 9333、獨立設定檔，保持登入 7 天)代填。
- ★一律勾「隱藏門號」(將來刊土地也一律隱藏地號)。
- 專任/一般看契約編號字首(鳳山店：售專任 FSC、售一般 FPSC、租專任 FRC、租一般 FPRC)；認不出就不選、提醒使用者。
- 專任約時描述最後加「本案為專任約，歡迎同業先進聯賣，共創業績」。
- 描述用 HTML 貼上：小標 24px 粗體深藍、內文 20px 粗體、專任句 22px 粗體紅。
- 沒有格局圖 → 用 0.謄本 的建物測量成果圖，裁出中間平面圖(去左右文字、上下空白)。
- 不碰付款：不按保存、不選方案。

用法(主程式用 python_embedded 跑)：python post591.py <案件資料夾> --city 高雄市 --area 仁武區
輸出：一般訊息一行一行印；OK:/WARN:/FAIL: 開頭的給主程式判斷。
"""
import glob
import html as _html
import json
import os
import re
import subprocess
import sys
import time

# 打包版的 python_embedded 有 ._pth，不會自動把本資料夾加進 sys.path(12-02：No module named 'marketing_deck')
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

PORT = 9333
PROFILE = os.path.join(os.environ.get("LOCALAPPDATA") or os.path.expanduser("~"), "landreg_591_profile")
LOGIN_URL = "https://user.591.com.tw/login"
POST_URL = "https://user.591.com.tw/post/first?type=sale&kind=9&purpose=3"
CRED_KEY = "591"

# 契約編號字首 → (租/售, 專任?)。長的字首要先比(FPSC 也是 F 開頭)。目前只知道鳳山店的。
CONTRACT_PREFIX = [("FPSC", "售", False), ("FPRC", "租", False), ("FSC", "售", True), ("FRC", "租", True)]

# 物件編輯器「型式」→ 591 房屋型態
SHAPE_MAP = {"透天": "透天厝", "透天厝": "透天厝", "別墅": "別墅", "公寓": "公寓", "華廈": "華廈",
             "大樓": "電梯大樓", "電梯大樓": "電梯大樓"}
WHOLE_BUILDING = ("透天厝", "別墅")      # 出售樓層填 0(整棟)

# 照片排序(行銷簡報設定的分類)：封面第一
PHOTO_ORDER = ["封面", "標的外觀", "庭院", "陽台景觀", "客廳", "廳堂", "餐廳廚房", "臥室", "和室", "書房",
               "頂樓露台", "儲藏室", "車庫", "周邊街景"]
MAX_PHOTOS = 30

EXCLUSIVE_LINE = "★ 本案為專任約，歡迎同業先進聯賣，共創業績 ★"


def say(msg):
    print(msg, flush=True)


# ───────────────────────── 資料整理(純函式，有測試) ─────────────────────────

def contract_kind(no):
    """契約編號 → (租/售, 專任 True/False)；認不出回 None"""
    s = (no or "").strip().upper()
    for p, deal, excl in CONTRACT_PREFIX:
        if s.startswith(p):
            return deal, excl
    return None


def to_half(s):
    """全形數字/符號轉半形(門牌常是「４３之１號」)"""
    return "".join(chr(ord(c) - 0xFEE0) if "！" <= c <= "～" else c for c in str(s or ""))


def parse_door(door, city, area):
    """門牌 → dict(street, lane, alley, no, no2)。縣市、區由呼叫端給(不用正則切縣市區)。"""
    s = to_half(door).replace(" ", "")
    for p in (city or "", area or ""):
        if p and s.startswith(p):
            s = s[len(p):]
    out = dict(street="", lane="", alley="", no="", no2="")
    m = re.match(r"^(.*?)(?:(\d+)巷)?(?:(\d+)弄)?(\d+)(?:之(\d+))?號", s)
    if not m:
        out["street"] = s
        return out
    out.update(street=m.group(1), lane=m.group(2) or "", alley=m.group(3) or "",
               no=m.group(4) or "", no2=m.group(5) or "")
    # 「43號之1」寫法
    m2 = re.search(r"號之(\d+)", s)
    if m2 and not out["no2"]:
        out["no2"] = m2.group(1)
    return out


_CN = {"零": 0, "〇": 0, "一": 1, "二": 2, "兩": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9}


def cn_int(t):
    """國字/阿拉伯數字 → int：十一→11、二十三→23、一百零五→105、12→12；看不懂回 None"""
    t = to_half(str(t or "")).strip()
    if t.isdigit():
        return int(t)
    if not t or any(ch not in _CN and ch not in "十百" for ch in t):
        return None
    n, cur = 0, 0
    for ch in t:
        if ch == "百":
            n += (cur or 1) * 100
            cur = 0
        elif ch == "十":
            n += (cur or 1) * 10
            cur = 0
        else:
            cur = _CN[ch]
    return n + cur


def floor_of(door):
    """門牌的樓層 → (樓, 之)。例：OO路123號十一樓之２ → ("11", "2")；沒寫樓層回 ("", "")"""
    m = re.search(r"號(?:之\d+)?([0-9０-９零〇一二兩三四五六七八九十百]+)樓(?:之([0-9０-９零〇一二三四五六七八九十]+))?", str(door or ""))
    if not m:
        return "", ""
    fl, zhi = cn_int(m.group(1)), cn_int(m.group(2)) if m.group(2) else None
    return (str(fl) if fl is not None else ""), (str(zhi) if zhi is not None else "")


def roc_date(s):
    """「民國066年01月19日」→ ('66','1','19')；看不懂回 None"""
    m = re.search(r"(\d{2,3})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日", to_half(s))
    if not m:
        return None
    return tuple(str(int(x)) for x in m.groups())


def facing(s):
    """「座東北朝西南」→ 591 的「坐東北朝西南」"""
    s = (s or "").strip().replace("座", "坐")
    return s if s.startswith("坐") and "朝" in s else ""


def num(s):
    """'61.64' / '16,000' → '61.64' / '16000'；空的回 ''"""
    s = to_half(s).replace(",", "").strip()
    return s if re.fullmatch(r"\d+(\.\d+)?", s or "") else ""


def first_num(s):
    """「3.6米」「約 3.5」→ '3.6' / '3.5'；沒有數字回 ''"""
    m = re.search(r"\d+(?:\.\d+)?", to_half(str(s or "")))
    return m.group(0) if m else ""


def fit_len(val, maxlen):
    """數字太長塞不進欄位(maxlength)：四捨五入少一位小數，例 1743.69 放 6 字 → 1743.7"""
    if not maxlen or maxlen <= 0 or len(val) <= maxlen:
        return val
    if re.fullmatch(r"\d+\.\d+", val):
        whole, dec = val.split(".")
        keep = maxlen - len(whole) - 1
        if keep >= 1:
            return f"{float(val):.{keep}f}"
        return str(round(float(val)))
    return val[:maxlen]


PHOTO_MAX_SIDE = 4096          # 591 會不吭聲地丟掉太大的照片(空拍 5472×3648 傳不上去，iPhone 4032 可以)
PHOTO_RESIZE_TO = 2560


def prep_photos(paths, out_dir=None):
    """太大的照片縮到長邊 2560 存到暫存資料夾(原檔不動)；其他照原檔。回傳要上傳的路徑"""
    from PIL import Image, ImageOps
    out_dir = out_dir or os.path.join(os.environ.get("TEMP") or os.path.expanduser("~"), "landreg_591_photos")
    res = []
    for pth in paths:
        try:
            with Image.open(pth) as im:
                big = max(im.size) > PHOTO_MAX_SIDE or os.path.getsize(pth) > 20 * 1024 * 1024
                if not big:
                    res.append(pth)
                    continue
                os.makedirs(out_dir, exist_ok=True)
                im2 = ImageOps.exif_transpose(im).convert("RGB")
                im2.thumbnail((PHOTO_RESIZE_TO, PHOTO_RESIZE_TO), Image.LANCZOS)
                dst = os.path.join(out_dir, os.path.splitext(os.path.basename(pth))[0] + "_591.jpg")
                im2.save(dst, quality=90)
                res.append(dst)
        except Exception:
            res.append(pth)
    return res


def order_photos(names, cats):
    """names＝照片檔名；cats＝{小寫檔名: 分類}。照 PHOTO_ORDER 排，「不使用」的拿掉，最多 30 張"""
    def rank(f):
        c = cats.get(f.lower())
        return (PHOTO_ORDER.index(c) if c in PHOTO_ORDER else len(PHOTO_ORDER), f.lower())
    keep = [f for f in names if cats.get(f.lower()) != "不使用"]
    return sorted(keep, key=rank)[:MAX_PHOTOS]


def build_desc_html(d, exclusive):
    """特色描述 HTML：訴求重點＋物件資料(＋專任句)"""
    esc = _html.escape
    T = lambda s: '<p><span style="font-size:24px;color:#1E317E"><strong>%s</strong></span></p>' % esc(s)
    B = lambda s: '<p><span style="font-size:20px;color:#222222"><strong>%s</strong></span></p>' % esc(s)
    R = lambda s: '<p><span style="font-size:22px;color:#C8102E"><strong>%s</strong></span></p>' % esc(s)
    E = "<p></p>"
    pts = [p.strip() for p in str(d.get("訴求重點") or "").split("\n") if p.strip()]
    info = desc_info_lines(d)
    parts = []
    if pts:
        parts += [T("【物件特色】")] + [B(x) for x in pts]
    if info:
        parts += ([E] if parts else []) + [T("【物件資料】")] + [B(x) for x in info]
    if exclusive:
        parts += ([E] if parts else []) + [R(EXCLUSIVE_LINE)]
    return "".join(parts)


def desc_info_lines(d):
    g = lambda k: str(d.get(k) or "").strip()
    lay = d.get("格局") or {}
    car = d.get("車位") or {}
    out = []
    shape = g("型式")
    floors = g("地上層數")
    room = "".join(f"{lay.get(k)}{k}" for k in ("房", "廳", "衛") if str(lay.get(k) or "").strip())
    carx = ""
    if str(car.get("有無") or "").startswith("有"):
        carx = (car.get("型式") or "") + "車位" + (str(car.get("有無"))[2:].replace("X", "×") if "X" in str(car.get("有無")) else "")
    bits = [f"{floors}層{shape}" if floors and shape else shape, room, carx]
    if any(bits):
        out.append("型態：" + "，".join(b for b in bits if b))
    main = d.get("主建物") or {}
    if num(g("總建坪")):
        per = "、".join(f"{k}{v}坪" for k, v in main.items() if num(v)) if isinstance(main, dict) else ""
        out.append(f"建坪：{g('總建坪')}坪" + (f"（{per}）" if per else ""))
    if num(g("總地坪")):
        out.append(f"地坪：{g('總地坪')}坪")
    odd = d.get("_面寬存疑")                    # 12-22 面寬×深度比土地大 → 不寫進描述
    wid = [x for x in (f"面寬約{g('面寬')}米" if num(g("面寬")) and not odd else "",
                       f"深約{g('深度')}米" if num(g("深度")) and not odd else "",
                       f"臨路約{g('面臨道路')}米" if num(g("面臨道路")) else "") if x]
    if wid:
        out.append("，".join(wid))
    dt = roc_date(g("竣工日期"))
    misc = [x for x in (g("座向"), f"民國{dt[0]}年完工" if dt else "", g("建築結構")) if x]
    if misc:
        out.append("，".join(misc))
    zone = g("非都市土地使用地類別") or g("都市計畫使用分區") or g("使用分區")
    if zone:
        bc = [x for x in (f"建蔽率{g('建蔽率')}%" if num(g("建蔽率")) else "", f"容積率{g('容積率')}%" if num(g("容積率")) else "") if x]
        out.append("土地使用：" + zone + (f"（{'、'.join(bc)}）" if bc else ""))
    if g("鄰近學校"):
        out.append("學區：" + g("鄰近學校"))
    return out


def find_floorplan(folder):
    """案件裡已有的格局圖(檔名含「格局圖」)"""
    for pat in ("2.照片/*格局圖*", "4.其他相關/*格局圖*", "*格局圖*"):
        for p in glob.glob(os.path.join(folder, pat)):
            if p.lower().endswith((".jpg", ".jpeg", ".png")) and "591格局圖" not in os.path.basename(p):
                return p
    return None


def crop_floorplan(pdf_path, out_png):
    """建物測量成果圖 → 裁出中間的平面圖(含面積算式)，去掉左右文字、印章框、上下空白、紅色浮水印。
    成功回 out_png，失敗回 None。掃描檔用原解析度(不降清晰度)。"""
    import fitz
    import numpy as np
    from PIL import Image
    doc = fitz.open(pdf_path)
    page = doc[0]
    best = None
    for info in page.get_images(full=True):
        pix = fitz.Pixmap(doc, info[0])
        if best is None or pix.width * pix.height > best.width * best.height:
            best = pix
    if best is None or best.width < 800:                    # 不是掃描檔：整頁轉 300dpi
        best = page.get_pixmap(dpi=300)
    if best.n - best.alpha > 3:
        best = fitz.Pixmap(fitz.csRGB, best)
    img = Image.frombytes("RGB" if best.n - best.alpha == 3 else "L", (best.width, best.height), best.samples).convert("RGB")
    a = np.asarray(img).astype(np.int16)
    H, W = a.shape[:2]
    dark = (a[..., 0] < 140) & (a[..., 1] < 140) & (a[..., 2] < 140)    # 黑線(不含紅色浮水印)
    # 1) 長直線＝表格框線；平面圖在「最寬的兩條框線之間」(左邊是表格、右邊是印章欄)
    col = dark[int(H * .1):int(H * .92)].sum(0)
    # 框線要夠長：至少是最長那條的 35%(平面圖本身的牆線比框線短很多，不能被當成框線切開)
    lines = [x for x in range(W) if col[x] > max(H * .17, col.max() * .35)]
    groups = []
    for x in lines:
        if groups and x - groups[-1][-1] <= 12:
            groups[-1].append(x)
        else:
            groups.append([x])
    xs = [int(sum(g) / len(g)) for g in groups]
    gaps = [(xs[i + 1] - xs[i], xs[i], xs[i + 1]) for i in range(len(xs) - 1)]
    gaps = [g for g in gaps if g[0] > W * .15]
    if not gaps:
        return None

    def rules(g):           # 這格裡「橫跨大半格寬的橫線」有幾列：表格很多，平面圖那格幾乎沒有
        seg = dark[:, g[1] + 15:g[2] - 15]
        return int((seg.sum(1) > (g[2] - g[1]) * .6).sum())
    _, x0, x1 = min(gaps, key=lambda g: (rules(g), -g[0]))
    x0, x1 = x0 + 15, x1 - 2          # 右邊算式常常貼著印章框線，只退一點，框線最後再塗白
    # 也要排除中間格裡面右側的直式印章框(另一條長直線，已在 lines 裡則上面就被切開了)
    sub = dark[:, x0:x1]
    # 2) 一列一列看有沒有墨水(去雜點：一列至少 6 點)，分成一塊一塊
    rows = sub.sum(1) > 6
    blocks, start, gap = [], None, 0
    for y in range(H):
        if rows[y]:
            if start is None:
                start = y
            gap = 0
        elif start is not None:
            gap += 1
            if gap > 30:               # 面積算式和下面的小貼條只隔約 45px，門檻要比它小
                blocks.append((start, y - gap))
                start, gap = None, 0
    if start is not None:
        blocks.append((start, H - 1))
    if not blocks:
        return None
    # 平面圖＝最高的一塊；往下接寬度夠的(面積算式)，碰到窄的小貼條或大空白就停
    mi = max(range(len(blocks)), key=lambda i: blocks[i][1] - blocks[i][0])
    y0, y1 = blocks[mi]
    pw = x1 - x0

    def width(b):
        cs = np.where(sub[b[0]:b[1] + 1].sum(0) > 2)[0]
        return (cs.max() - cs.min()) if len(cs) else 0
    for b in blocks[mi + 1:]:
        if b[0] - y1 > (y1 - y0) * .5 or width(b) < pw * .5:
            break
        y1 = b[1]
    cs = np.where(sub[y0:y1 + 1].sum(0) > 2)[0]
    if not len(cs):
        return None
    m = 30
    box = (x0 + max(cs.min() - m, 0), max(y0 - m, 0), x0 + min(cs.max() + m, pw), min(y1 + m, H))
    out = np.asarray(img.crop(box)).copy()
    o = out.astype(np.int16)
    red = (o[..., 0] > 150) & (o[..., 0] - o[..., 1] > 40) & (o[..., 0] - o[..., 2] > 40)
    out[red] = 255
    o = out.astype(np.int16)
    for xx in range(out.shape[1] - 1, max(out.shape[1] - 25, 0), -1):      # 右邊殘留的直框線塗白
        if ((o[:, xx, 0] < 140) & (o[:, xx, 1] < 140)).mean() > .5:
            out[:, max(xx - 3, 0):] = 255
            break
    Image.fromarray(out).save(out_png)
    return out_png


def community_aliases(name):
    """591 名單比對用：「XX社區」和「XX」算同一個；原名排第一"""
    name = (name or "").strip()
    out = [name]
    if name.endswith("社區") and len(name) > 2:
        out.append(name[:-2])
    elif name and name != "無":
        out.append(name + "社區")
    return out


def landmap_community(folder, city):
    """社區名稱問阿生地圖(依歷年實價登錄比對)。回傳 (社區名或"", 查到/查無/連不上)。
    使用者 12-01：阿生地圖有就填那個名字，沒有就填「無」"""
    try:
        with open(os.path.join(folder, "4.其他相關", "data.json"), encoding="utf-8") as f:
            e = json.load(f)
        e = e[0] if isinstance(e, list) else e
    except Exception:
        return "", "連不上"
    if e.get("community"):
        return str(e["community"]).strip(), "查到"
    try:
        import landmap_api as L
        lat, lng = (x.strip() for x in str(e.get("coordinates", "")).split(",")[:2])
        code = L.CITY_CODES.get(L.norm_city(e.get("city") or city), "")
        if not code:
            return "", "連不上"
        j = L._get("/api/lvr_communityat", city=code, lat=lat, lng=lng, sect=e.get("section", ""),
                   no=e.get("lot_number", ""), door=e.get("door", "") or "")
    except Exception:
        return "", "連不上"
    com = str(j.get("com") or "").strip()
    return (com, "查到") if com else ("", "查無")


def transcript_value(folder, key):
    """物件編輯器空白時，從結構化謄本(4.其他相關/trans_*.json)拿第一個有值的欄位(建物門牌、層數…)；沒有回空字串"""
    for p in sorted(glob.glob(os.path.join(folder, "4.其他相關", "trans_*.json")), reverse=True):
        try:
            with open(p, encoding="utf-8") as f:
                m = re.search(r'"%s"\s*:\s*"([^"]+)"' % re.escape(key), f.read())
        except OSError:
            continue
        if m and m.group(1).strip():
            return m.group(1).strip()
    return ""


def door_from_transcript(folder):
    return transcript_value(folder, "建物門牌")


def floors_from_transcript(folder):
    """謄本「層數」"002層" → "2"；沒有回空字串"""
    m = re.match(r"0*(\d+)", to_half(transcript_value(folder, "層數")))
    return m.group(1) if m and int(m.group(1)) > 0 else ""


def load_case(folder):
    with open(os.path.join(folder, "4.其他相關", "data_final.json"), encoding="utf-8") as f:
        d = json.load(f)
    cats = {}
    try:
        with open(os.path.join(folder, "4.其他相關", "行銷簡報設定.json"), encoding="utf-8") as f:
            cats = {k.lower(): (v or {}).get("cat") for k, v in (json.load(f).get("photos") or {}).items()}
    except Exception:
        pass
    adv = os.path.join(folder, "2.照片", "廣告")
    pdir = adv if os.path.isdir(adv) else os.path.join(folder, "2.照片")
    names = [f for f in os.listdir(pdir) if f.lower().endswith((".jpg", ".jpeg", ".png"))] if os.path.isdir(pdir) else []
    photos = [os.path.join(pdir, f) for f in order_photos(names, cats)]
    return d, photos


# ───────────────────────── Chrome / CDP ─────────────────────────

def _chrome_exe():
    for p in (os.path.join(os.environ.get("ProgramFiles", r"C:\Program Files"), r"Google\Chrome\Application\chrome.exe"),
              os.path.join(os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)"), r"Google\Chrome\Application\chrome.exe"),
              os.path.join(os.environ.get("LOCALAPPDATA", ""), r"Google\Chrome\Application\chrome.exe")):
        if os.path.isfile(p):
            return p
    return None


def _tabs():
    import urllib.request
    with urllib.request.urlopen(f"http://127.0.0.1:{PORT}/json", timeout=3) as r:
        return [t for t in json.load(r) if t.get("type") == "page"]


def ensure_chrome():
    """開(或接上)專用 Chrome，回傳一個分頁的 websocket 網址"""
    try:
        tabs = _tabs()
    except Exception:
        exe = _chrome_exe()
        if not exe:
            raise RuntimeError("找不到 Chrome，請先安裝 Google Chrome")
        os.makedirs(PROFILE, exist_ok=True)
        # 視窗被別的視窗蓋住時 Chrome 會停止畫面更新，拖曳會卡住 → 關掉背景節流
        subprocess.Popen([exe, f"--remote-debugging-port={PORT}", f"--user-data-dir={PROFILE}", "--no-first-run",
                          "--disable-features=PasswordManagerOnboarding,CalculateNativeWinOcclusion",
                          "--disable-backgrounding-occluded-windows", "--disable-renderer-backgrounding",
                          "--disable-background-timer-throttling", POST_URL])
        for _ in range(40):
            time.sleep(.5)
            try:
                tabs = _tabs()
                if tabs:
                    break
            except Exception:
                pass
        else:
            raise RuntimeError("Chrome 開不起來")
    t = next((t for t in tabs if "591" in t.get("url", "")), tabs[0])
    if _alive(t["webSocketDebuggerUrl"]):
        return t["webSocketDebuggerUrl"]
    # 分頁卡住(上次中斷、開著 DevTools 停在中斷點…)：開新分頁、關掉卡住的
    import urllib.request
    req = urllib.request.Request(f"http://127.0.0.1:{PORT}/json/new?about:blank", method="PUT")
    with urllib.request.urlopen(req, timeout=5) as r:
        nt = json.load(r)
    try:
        urllib.request.urlopen(f"http://127.0.0.1:{PORT}/json/close/{t['id']}", timeout=5).read()
    except Exception:
        pass
    return nt["webSocketDebuggerUrl"]


def _alive(ws_url):
    try:
        import websocket
        ws = websocket.create_connection(ws_url, suppress_origin=True, timeout=5)
        ws.send(json.dumps({"id": 1, "method": "Runtime.evaluate", "params": {"expression": "1", "returnByValue": True}}))
        while True:
            if json.loads(ws.recv()).get("id") == 1:
                ws.close()
                return True
    except Exception:
        return False


class CDP:
    def __init__(self, ws_url):
        import websocket
        self.ws = websocket.create_connection(ws_url, suppress_origin=True, timeout=60)
        self.i = 0

    def call(self, method, **params):
        self.i += 1
        self.ws.send(json.dumps({"id": self.i, "method": method, "params": params}))
        while True:
            r = json.loads(self.ws.recv())
            if r.get("method") == "Page.javascriptDialogOpening":
                # 換頁時「確定要離開嗎？」(上一次填到一半的草稿)：按離開。只丟掉沒保存的草稿，不會刊登
                self.ws.send(json.dumps({"id": 0, "method": "Page.handleJavaScriptDialog", "params": {"accept": True}}))
                continue
            if r.get("id") == self.i:
                if "error" in r:
                    raise RuntimeError(r["error"])
                return r.get("result", {})

    def js(self, expr):
        r = self.call("Runtime.evaluate", expression=expr, returnByValue=True, awaitPromise=True)
        if "exceptionDetails" in r:
            raise RuntimeError(str(r["exceptionDetails"])[:300])
        return r["result"].get("value")

    def obj(self, expr):
        return self.call("Runtime.evaluate", expression=expr)["result"].get("objectId")

    def key(self, k, code, vk, mod=0):
        for t in ("keyDown", "keyUp"):
            self.call("Input.dispatchKeyEvent", type=t, key=k, code=code, windowsVirtualKeyCode=vk, modifiers=mod)

    def click(self, x, y):
        for t in ("mousePressed", "mouseReleased"):
            self.call("Input.dispatchMouseEvent", type=t, x=x, y=y, button="left", clickCount=1)

    def text(self, s):
        self.call("Input.insertText", text=str(s))

    def wait(self, expr, sec=20):
        end = time.time() + sec
        while time.time() < end:
            try:
                if self.js(expr):
                    return True
            except Exception:
                pass
            time.sleep(.4)
        return False


HELPERS = r"""
window.__it=(lab)=>[...document.querySelectorAll('.ant-form-item')].filter(e=>e.offsetParent).find(f=>{const l=f.querySelector('.ant-form-item-label');return l&&l.innerText.trim().split('\n')[0].replace(/^\*\s*/,'')==lab});
window.__inp=(lab,k)=>{const f=__it(lab);return f&&[...f.querySelectorAll('input[type=text],input:not([type]),input.ant-input-number-input')].filter(e=>e.offsetParent&&e.type!='search')[k||0]};
window.__sel=(lab,k)=>{const f=__it(lab);return f&&[...f.querySelectorAll('.ant-select')][k||0]};
window.__lab=(lab,txt)=>{const f=__it(lab);if(!f)return null;const ls=[...f.querySelectorAll('label')];return ls.find(l=>l.innerText.trim()==txt)||ls.find(l=>l.innerText.trim().startsWith(txt+' ')||l.innerText.trim().startsWith(txt+'(')||l.innerText.trim().startsWith(txt+'\n'))};
window.__xy=(e)=>{if(!e)return null;e.scrollIntoView({block:'center'});const r=e.getBoundingClientRect();return [r.x+r.width/2,r.y+r.height/2]};
window.__leaf=(root,txt)=>[...root.querySelectorAll('*')].filter(x=>x.offsetParent&&x.children.length==0&&x.textContent.trim()==txt&&x.tagName!='INPUT');
true"""


_CAT_URI = []


def cat_data_uri(size=52):
    """阿生的頭像(landmap_cat.png，跟 post591.py 放一起) → data: 網址，給 591 頁面的橫幅用；找不到回 "" """
    if _CAT_URI:
        return _CAT_URI[0]
    uri = ""
    try:
        import base64
        import io
        from PIL import Image
        p = os.path.join(os.path.dirname(os.path.abspath(__file__)), "landmap_cat.png")
        with Image.open(p) as im:
            im = im.convert("RGBA")
            im.thumbnail((size * 2, size * 2), Image.LANCZOS)     # 兩倍大，高解析螢幕也清楚
            buf = io.BytesIO()
            im.save(buf, "PNG")
        uri = "data:image/png;base64," + base64.b64encode(buf.getvalue()).decode()
    except Exception:
        pass
    _CAT_URI.append(uri)
    return uri


def banner(c, text, done=False):
    """591 頁面最上面蓋一條橫幅：填寫中(橘)／填好了(綠)，左邊放阿生頭像。
    使用者 12-01：上傳照片時看起來像在等人按送出，要講清楚；訊息是阿生在做事 → 放阿生的圖"""
    try:
        c.js("""(()=>{let b=document.getElementById('__lr591');if(!b){b=document.createElement('div');b.id='__lr591';document.body.appendChild(b)}
b.style.cssText='position:fixed;left:0;right:0;top:0;z-index:2147483647;padding:10px 20px;font:bold 22px/1.4 "Microsoft JhengHei",sans-serif;'
+'color:#fff;display:flex;align-items:center;justify-content:center;gap:14px;box-shadow:0 2px 10px rgba(0,0,0,.3);background:%s;pointer-events:%s;cursor:%s';
b.textContent='';const u=%s;if(u){const i=document.createElement('img');i.src=u;
i.style.cssText='width:52px;height:52px;border-radius:50%%;background:#fff;border:3px solid #fff;flex:none;object-fit:cover';b.appendChild(i)}
const s=document.createElement('span');s.textContent=%s;b.appendChild(s);%s})()""" % (
            "#2E8B57" if done else "#E07A1F", "auto" if done else "none", "pointer" if done else "default",
            json.dumps(cat_data_uri()), json.dumps(text), "b.onclick=()=>b.remove();" if done else ""))
    except Exception:
        pass


WORKING = "阿生正在幫你填 591，請先不要動這個視窗…"


class Form:
    def __init__(self, c):
        self.c = c
        self.miss = []          # 沒填成功的欄位(最後告訴使用者)
        self.notes = []         # 填了但要提醒的
        self.todo = []          # 物件編輯器「591 刊登專用」沒選、留給使用者在 591 勾的

    def helpers(self):
        self.c.js(HELPERS)

    def xy(self, expr):
        return self.c.js(f"__xy({expr})")

    def typ(self, lab, k, val):
        if val in (None, ""):
            return
        p = self.xy(f"__inp({json.dumps(lab)},{k})")
        if not p:
            self.miss.append(lab)
            return
        self.c.click(*p)
        time.sleep(.15)
        ml = self.c.js(f"(()=>{{const e=__inp({json.dumps(lab)},{k});e.select();return e.maxLength}})()") or -1
        val = fit_len(str(val), ml)
        self.c.text(val)
        time.sleep(.25)

    def radio(self, lab, txt):
        p = self.xy(f"__lab({json.dumps(lab)},{json.dumps(txt)})")
        if not p:
            self.miss.append(f"{lab}（{txt}）")
            return False
        chk = f"(()=>{{const l=__lab({json.dumps(lab)},{json.dumps(txt)});return !!(l&&(l.className.includes('checked')||(l.querySelector('input')||{{}}).checked))}})()"
        for _ in range(3):                      # 點完要真的勾起來(頁面還在動時第一下可能點空)
            if self.c.js(chk):
                return True
            p = self.xy(f"__lab({json.dumps(lab)},{json.dumps(txt)})") or p
            self.c.click(*p)
            time.sleep(.4)
        if self.c.js(chk):
            return True
        self.c.js(f"__lab({json.dumps(lab)},{json.dumps(txt)}).click()")
        time.sleep(.3)
        if self.c.js(chk):
            return True
        self.miss.append(f"{lab}（{txt}）")
        return False

    def has(self, lab):
        """591 表單有沒有這一欄(12-23：住家出租改版，欄名換了 → 新舊都要認得)"""
        return bool(self.c.js(f"!!__it({json.dumps(lab)})"))

    def radio_any(self, lab, txts):
        """選項文字有新舊兩種寫法(例：「2個月」改成「兩個月」)：畫面上有哪個就點哪個"""
        txts = [t for i, t in enumerate(txts) if t and t not in txts[:i]]
        for t in txts:
            if self.c.js(f"!!__lab({json.dumps(lab)},{json.dumps(t)})"):
                return self.radio(lab, t)
        self.miss.append(f"{lab}（{txts[0] if txts else ''}）")
        return False

    def check(self, lab, txt, on=True):
        """勾選框設成要的樣子：on 就勾、off 就取消(591 預設勾好的，例：身份要求全勾)"""
        if on:
            return self.radio(lab, txt)
        chk = f"(()=>{{const l=__lab({json.dumps(lab)},{json.dumps(txt)});return !!(l&&(l.className.includes('checked')||(l.querySelector('input')||{{}}).checked))}})()"
        for _ in range(2):
            if not self.c.js(chk):
                return True
            p = self.xy(f"__lab({json.dumps(lab)},{json.dumps(txt)})")
            if p:
                self.c.click(*p)
                time.sleep(.4)
        if self.c.js(chk):
            self.miss.append(f"{lab}（取消「{txt}」）")
            return False
        return True

    def checks(self, lab, want, opts):
        """複選：要的勾、不要的取消"""
        for o in opts:
            self.check(lab, o, o in want)

    def pick(self, lab, k, val):
        """antd 下拉：點開 → 在清單裡找文字一樣的選項點下去(清單會捲動)"""
        p = self.xy(f"__sel({json.dumps(lab)},{k}) && __sel({json.dumps(lab)},{k}).querySelector('.ant-select-selector')")
        if not p:
            self.miss.append(lab)
            return False
        self.c.click(*p)
        time.sleep(.7)
        for _ in range(80):
            r = self.c.js("(()=>{const v=%s;const dd=[...document.querySelectorAll('.ant-select-dropdown')].filter(d=>d.offsetParent&&!d.classList.contains('ant-select-dropdown-hidden')).pop();"
                          "if(!dd)return {err:1};const os=[...dd.querySelectorAll('.ant-select-item-option')];const hit=os.find(o=>o.innerText.trim()==v);"
                          "if(hit){hit.scrollIntoView({block:'center'});const b=hit.getBoundingClientRect();return {x:b.x+b.width/2,y:b.y+b.height/2}}"
                          "const h=dd.querySelector('.rc-virtual-list-holder')||dd;const s=h.scrollTop;h.scrollTop+=160;return {end:h.scrollTop==s}})()" % json.dumps(val))
            if r.get("x"):
                time.sleep(.2)
                self.c.click(r["x"], r["y"])
                time.sleep(.6)
                return True
            if r.get("err") or r.get("end"):
                break
            time.sleep(.12)
        self.c.key("Escape", "Escape", 27)
        self.miss.append(f"{lab}（{val}）")
        return False

    def street(self, name, lab="出售地址"):
        """街道：點開會跳出自訂面板(搜尋框＋放大鏡＋顯示所有街道)，搜尋後點結果"""
        return self.panel(lab, 2, "請輸入街道名稱", [name], "街道")

    def panel(self, lab, k, placeholder, names, what):
        """591 的「街道」「段名」不是一般下拉：點開跳出自訂面板(搜尋框＋放大鏡＋顯示所有…)，
        搜尋後在面板裡點結果。names＝候選名字(依序試，例：段名「華山」「華山段」)"""
        names = [n for n in names if n]
        if not names:
            return False
        for name in names:
            p = self.xy(f"__sel({json.dumps(lab)},{k}) && __sel({json.dumps(lab)},{k}).querySelector('.ant-select-selector')")
            if not p:
                self.miss.append(what)
                return False
            self.c.click(*p)
            time.sleep(1.2)
            # 面板有時一半在畫面外，按鈕改用 JS 點；搜尋結果在整個下拉面板裡，不在搜尋框旁邊
            ok = self.c.js("(()=>{const i=[...document.querySelectorAll('input')].find(e=>e.offsetParent&&e.placeholder==%s);"
                           "if(!i)return false;const p=i.closest('.ant-dropdown,.ant-select-dropdown,.ant-popover');if(!p)return false;"
                           "window.__sin=i;window.__sbox=p;i.focus();i.select();return true})()" % json.dumps(placeholder))
            if not ok:
                self.c.key("Escape", "Escape", 27)
                continue
            self.c.text(name)
            time.sleep(.4)
            self.c.js("(()=>{const b=__sbox.querySelector('.ant-input-search-button');if(b)b.click()})()")
            hit = None
            for _ in range(8):
                time.sleep(.5)
                hit = self.c.js("(()=>{const e=__leaf(__sbox,%s).pop();if(!e)return null;e.scrollIntoView({block:'center'});const r=e.getBoundingClientRect();"
                                "return [r.x+r.width/2,r.y+r.height/2,innerWidth,innerHeight]})()" % json.dumps(name))
                if hit:
                    break
            if not hit:
                self.c.key("Escape", "Escape", 27)
                time.sleep(.4)
                continue
            if 0 < hit[0] < hit[2] and 0 < hit[1] < hit[3]:
                self.c.click(hit[0], hit[1])
            else:
                self.c.js("__leaf(__sbox,%s).pop().click()" % json.dumps(name))
            time.sleep(1)
            got = self.c.js(f"[...__sel({json.dumps(lab)},{k}).querySelectorAll('.ant-select-selection-item')].map(s=>s.innerText).join('')")
            if got and (got == name or got.startswith(name)):
                return True
        self.miss.append(f"{what}（591 清單裡找不到「{names[0]}」，請自己選）")
        return False

    def community(self, name):
        """社區名稱(使用者 12-01)：名字來自阿生地圖，查不到填「無」。
        591 名單裡已經有這個社區 → 點選既有的；名單沒有 → 「找不到社區？手動填寫」新建。回傳 "選既有"/"新建"/"" """
        if not name:
            return ""
        # 591 的社區欄：打字 → 下面跳出社區清單(.select-drop-item：名字＋地址)，最上面是「找不到社區？手動填寫」。
        # ★12-01 雷：打「無」清單第一個是「無雙(三民區)」，以前補打字＋按 Tab 就把它選進去了 → 不按 Tab、不補打字
        self.typ("社區名稱", 0, name)
        time.sleep(2.5)
        r = self.c.js("(()=>{const vs=%s;const dd=[...document.querySelectorAll('.ant-dropdown')].filter(d=>d.offsetParent);"
                      "for(const d of dd){for(const it of d.querySelectorAll('.select-drop-item')){const s=it.querySelector('span');"
                      "if(s&&vs.includes(s.innerText.trim()))return __xy(it)}}return null})()" % json.dumps(community_aliases(name)))
        how = "選既有"
        if not (r and r[0] > 0):
            how = "新建"
            r = self.c.js("__xy([...document.querySelectorAll('.ant-dropdown a')].find(x=>x.offsetParent&&x.textContent.trim()=='找不到社區？手動填寫'))")
        if r and r[0] > 0:
            self.c.click(*r)                    # 要滑鼠點(JS click 不一定有用)
            time.sleep(1.2)
        got = self.c.js("(()=>{const v=__it('社區名稱').querySelector('.select-value');return v?v.firstChild.textContent.trim():''})()") or ""
        if got not in community_aliases(name):
            self.c.key("Escape", "Escape", 27)
            self.miss.append(f"社區名稱（應該是「{name}」，591 現在是「{got or '空白'}」）")
            return ""
        return how

    def paste_html(self, html, plain):
        p = self.xy("document.getElementById('are-wrapper')")
        if not p:
            self.miss.append("特色描述")
            return
        self.c.click(*p)
        time.sleep(.2)
        self.c.key("a", "KeyA", 65, mod=2)      # Ctrl+A 清掉舊的
        self.c.key("Delete", "Delete", 46)
        time.sleep(.3)
        self.c.js("(()=>{const ed=document.getElementById('are-wrapper');ed.focus();const dt=new DataTransfer();dt.setData('text/html',%s);dt.setData('text/plain',%s);"
                  "ed.dispatchEvent(new ClipboardEvent('paste',{clipboardData:dt,bubbles:true,cancelable:true}))})()" % (json.dumps(html), json.dumps(plain)))
        time.sleep(.8)

    def upload(self, lab, files):
        if not files:
            return
        files = prep_photos(files)
        n_in = self.c.js(f"(__it({json.dumps(lab)})||document.createElement('i')).querySelectorAll('input[type=file]').length") or 0
        cnt = f"(__it({json.dumps(lab)})||document.createElement('i')).querySelectorAll('img:not([src*=icon-])').length"
        base = self.c.js(cnt) or 0
        # ★12-01 雷：只等 8 秒，591 慢的時候以為沒傳上去，又把同一批丟給第二個上傳欄 → 照片重複(54 張)。
        # 每個欄位等久一點，而且換下一個欄位前再看一次有沒有開始出現縮圖
        for k in range(max(n_in, 1)):
            if (self.c.js(cnt) or 0) > base:
                return
            oid = self.c.obj(f"__it({json.dumps(lab)}) && __it({json.dumps(lab)}).querySelectorAll('input[type=file]')[{k}]")
            if not oid:
                break
            self.c.call("DOM.setFileInputFiles", files=files, objectId=oid)
            for _ in range(30):                 # 有開始出現縮圖就算成功
                time.sleep(1)
                if (self.c.js(cnt) or 0) > base:
                    return
        self.miss.append(f"{lab}（上傳沒成功）")


# ───────────────────────── 流程 ─────────────────────────

def login_if_needed(c):
    url = c.js("location.href") or ""
    if "/login" not in url:
        return True
    say("591 還沒登入，用帳密管理裡的 591 帳密自動登入…")
    import credential_helper as ch
    cr = ch.get_credentials(CRED_KEY)
    if not (cr and cr[0] and cr[1]):
        r = ch.prompt_credentials("591房屋交易（刊登用）")
        if not r or not r[0] or not r[1]:
            return False
        ch.save_credentials(CRED_KEY, r[0], r[1])
        cr = r
    u, pw = cr[0], cr[1]
    c.js("(()=>{const e=[...document.querySelectorAll('*')].find(x=>x.children.length==0&&x.textContent.trim()=='密碼登入');if(e)e.click()})()")
    c.wait("[...document.querySelectorAll('input[type=password]')].some(e=>e.offsetParent)", 10)
    c.js("""(()=>{const set=(el,v)=>{Object.getOwnPropertyDescriptor(HTMLInputElement.prototype,'value').set.call(el,v);el.dispatchEvent(new Event('input',{bubbles:true}));el.dispatchEvent(new Event('change',{bubbles:true}))};
const v=[...document.querySelectorAll('input')].filter(e=>e.offsetParent);set(v.find(e=>e.type=='text'),%s);set(v.find(e=>e.type=='password'),%s);
v.filter(e=>e.type=='checkbox'&&!e.checked).forEach(cb=>cb.click())})()""" % (json.dumps(u), json.dumps(pw)))
    time.sleep(1)
    c.js("(()=>{const b=[...document.querySelectorAll('button')].find(b=>b.offsetParent&&b.innerText.trim()=='登入');if(b)b.click()})()")
    return c.wait("!location.href.includes('/login')", 20)


def _click_option(c, text):
    """第 1 步「選擇廣告類型」的選項是 <li>：找畫面上文字一樣的、用滑鼠點"""
    p = c.js("(()=>{const e=[...document.querySelectorAll('li,label')].filter(x=>x.offsetParent&&x.innerText&&x.innerText.trim()==%s).pop();"
             "if(!e)return null;e.scrollIntoView({block:'center'});const r=e.getBoundingClientRect();return [r.x+r.width/2,r.y+r.height/2]})()" % json.dumps(text))
    if p:
        c.click(*p)
    return bool(p)


def _settle(c, sec=20):
    """等刊登頁定下來：回 "login"(被轉到登入頁) / "form"(看得到刊登選項，再等 2 秒確定沒被轉走) / ""(逾時)"""
    end = time.time() + sec
    while time.time() < end:
        try:
            u = c.js("location.href") or ""
            if "/login" in u:
                return "login"
            if "post/" in u and c.js("!!document.body&&document.body.innerText.includes('房屋法定用途')"):
                time.sleep(2)                       # 「登錄已過期」可能慢一點才轉走
                return "login" if "/login" in (c.js("location.href") or "") else "form"
        except Exception:
            pass                                # 換頁中 js 會失敗：等一下再看
        time.sleep(.5)
    return ""


def open_form(c, options):
    """options＝第 1 步依序要點的選項，例：("出售","住家用","住宅","透天厝") 或 ("出售","農業用","土地")"""
    try:
        c.call("Page.bringToFront")             # 分頁要在前面、畫面才會更新(拖曳圖釘要用)
        wid = c.call("Browser.getWindowForTarget").get("windowId")
        if wid:
            c.call("Browser.setWindowBounds", windowId=wid, bounds={"windowState": "normal"})
            c.call("Browser.setWindowBounds", windowId=wid, bounds={"windowState": "maximized"})
    except Exception:
        pass
    for attempt in range(2):
        c.call("Page.navigate", url=POST_URL)
        # 12-09 使用者：登入過期時 591 先在刊登頁跳「登錄已過期」，過一下才轉到登入頁。
        # 以前固定等 3 秒就判斷 → 那時還不是登入頁 → 沒自動登入，後來被轉走 → 「沒有進到填寫資料頁」
        # → 等頁面定下來(看到刊登選項、或轉到登入頁)才判斷
        st, tries = _settle(c), 0
        while st == "login":
            # 12-09 實測：第一次登入後回刊登頁又被轉回登入頁一次(591 還沒記住登入)，第二次才好 → 最多登入兩次
            tries += 1
            if tries > 2:
                raise RuntimeError("591 登入沒成功(還在登入頁)，請在 Chrome 視窗自己登入後再按一次")
            if tries > 1:
                say("591 又轉回登入頁，再登入一次…")
            if not login_if_needed(c):
                raise RuntimeError("591 登入失敗，請在 Chrome 視窗自己登入後再按一次")
            time.sleep(3)                           # 登入後 591 要一下才記住
            if "post/first" not in (c.js("location.href") or ""):
                c.call("Page.navigate", url=POST_URL)
            st = _settle(c)
        for t in options:
            u = c.js("location.href") or ""
            if "post/two" in u or "/login" in u:
                break
            for _ in range(10):                     # 等選項出現(點了上一個才會長出下一排)
                if _click_option(c, t):
                    break
                time.sleep(.5)
            time.sleep(1.2)
        if c.wait("location.href.includes('post/two')||location.href.includes('/login')", 15) and \
                "post/two" in (c.js("location.href") or ""):
            break
        if attempt == 0 and "/login" in (c.js("location.href") or ""):
            say("591 中途要求重新登入，登入後再試一次…")
            if not login_if_needed(c):
                raise RuntimeError("591 登入失敗，請在 Chrome 視窗自己登入後再按一次")
            continue
        raise RuntimeError("沒有進到 591 填寫資料頁")
    c.wait("document.getElementById('are-wrapper')&&document.querySelectorAll('.ant-form-item').length>20", 25)
    time.sleep(1.5)


def fill_address(c, f, d, city, area, shape, lab, floor_lab):
    """地址(縣市、區、街道、巷弄號、★隱藏門號)＋樓層：出售、出租表單一樣，只差欄名(出售地址/出租地址)"""
    g = lambda k: str(d.get(k) or "").strip()
    # 地址
    door = parse_door(g("建物門牌"), city, area)
    # 12-09 實測：第一次進刊登頁(網址 #first_enter)591 會先蓋一層新手導覽，第一下點縣市被它吃掉 →
    # 縣市、鄉鎮沒選到，街道跟著選不了。→ 選不到就按 Esc、等一下再試(最多 3 次)
    for k, val, wait in ((0, city.replace("臺", "台"), 1.2), (1, area, 1.5)):
        for t in range(3):
            if f.pick(lab, k, val):
                break
            if t < 2:
                f.miss.pop()
                c.key("Escape", "Escape", 27)
                time.sleep(1.5)
        time.sleep(wait)
    f.street(door["street"], lab)
    f.typ(lab, 0, door["lane"])
    f.typ(lab, 1, door["alley"])
    f.typ(lab, 2, door["no"])
    f.typ(lab, 3, door["no2"])
    f.radio_any(lab, HIDE_DOOR)           # ★一律隱藏門號(12-23 住家出租新版叫「隱藏門牌號」)
    # 樓層
    if shape in WHOLE_BUILDING:
        c.js("window.__it2=()=>{const a=[...document.querySelectorAll('.ant-form-item')].filter(e=>e.offsetParent);return a[a.indexOf(__it(%s))+1]};true" % json.dumps(lab))
        p = f.xy("[...__it2().querySelectorAll('input[type=text]')].filter(e=>e.offsetParent)[0]")
        if p:
            c.click(*p)
            time.sleep(.15)
            c.text("0")
    else:
        # 12-09 使用者：大樓的樓層沒填 → 從門牌拿(十一樓之２ → 11 樓 之 2)
        fl, fzhi = floor_of(g("建物門牌"))
        c.js("window.__it2=()=>{const a=[...document.querySelectorAll('.ant-form-item')].filter(e=>e.offsetParent);return a[a.indexOf(__it(%s))+1]};true" % json.dumps(lab))
        done = False
        for i, v in ((0, fl), (1, fzhi)):
            if not v:
                continue
            el = f"[...__it2().querySelectorAll('input[type=text]')].filter(e=>e.offsetParent)[{i}]"
            for _ in range(2):                      # 實測偶爾打了沒進去(頁面還在動)→ 檢查值，不對再打一次
                p = f.xy(el)
                if not p:
                    break
                c.click(*p)
                time.sleep(.3)
                c.js(f"(()=>{{const e={el};e&&e.select()}})()")
                c.text(v)
                time.sleep(.4)
                if str(c.js(f"({el}||{{}}).value") or "") == v:
                    done = done or i == 0
                    break
        if not done:
            f.miss.append(f"{floor_lab}（門牌看不出幾樓，請自己填）")


def fill(c, d, photos, city, area, floorplan, kind):
    f = Form(c)
    f.helpers()
    banner(c, WORKING + "（填寫地址、坪數、價格）")
    g = lambda k: str(d.get(k) or "").strip()
    shape = SHAPE_MAP.get(g("型式"), "")
    fill_address(c, f, d, city, area, shape, "出售地址", "出售樓層")
    f.typ("出售總樓層", 0, num(g("地上層數")))
    # ★社區名稱一律照阿生地圖(main 先查好放 d["_社區"])；查不到填「無」。不要拿街道名(例：○○新村)當社區名
    com = d.get("_社區") or "無"
    how = f.community(com)
    if com != "無":
        say(f"社區名稱：{com}（{'591 已有這個社區，選既有的' if how == '選既有' else '591 名單沒有，新建社區'}）")
    lay = d.get("格局") or {}
    for i, k in enumerate(("房", "廳", "衛")):
        f.typ("格局", i, num(lay.get(k)))
    if "開放式" in (d.get("格局選項") or []):   # 12-09 使用者：物件編輯器勾了開放式，591 的「開放式格局」要跟著勾
        f.radio("格局", "開放式格局")
    fill_built(f, roc_date(g("竣工日期")))
    fc = facing(g("座向"))
    if fc:
        f.pick("朝向", 0, fc)
    # 坪數
    f.typ("權狀坪數", 0, num(g("產權建坪")) or num(g("總建坪")))
    f.radio("權狀坪數", "含車位面積")
    f.typ("主建物", 0, num(g("主建物坪數")))
    f.typ("附屬建物", 0, num(g("附屬建物坪數")) or "0")
    f.typ("共有部分", 0, num(g("公共設施坪數")) or "0")
    f.typ("土地坪數", 0, num(g("總地坪")))
    if num(g("增建面積")) and float(num(g("增建面積"))) > 0:
        f.typ("增建坪數", 0, num(g("增建面積")))
    # 價格
    f.typ("售價", 0, num(g("總價")))
    has_car = str((d.get("車位") or {}).get("有無") or "").startswith("有")
    f.radio("售價", "含車位價格" if has_car else "不含車位價格")
    fee = num(g("管理費"))
    if fee and float(fee) > 0:
        f.radio("管理費", "有")
        f.typ("管理費", 0, fee)
    else:
        f.radio("管理費", "無")
    f.radio("帶租約", "是" if "出租" in g("現況") or "租約" in g("現況") else "否")
    apply_p591(f, d, "住宅出售")                 # 裝潢程度、生活機能、特色標籤
    f.typ("廣告標題", 0, g("案名"))
    # 描述
    exclusive = bool(kind and kind[1])
    html = build_desc_html(d, exclusive)
    f.paste_html(html, "\n".join(desc_info_lines(d)))
    # 委託書
    if kind:
        f.radio("委託書", "有簽訂專任約" if kind[1] else "有簽訂")
    else:
        f.miss.append(f"委託書（契約編號「{g('契約編號')}」認不出專任或一般）")
    f.radio("服務費", "收取服務費")
    # 照片、格局圖
    banner(c, WORKING + f"（上傳照片 {len(photos)} 張，要一點時間）")
    n0 = _photo_count(c, "房屋照片", f)
    f.upload("房屋照片", photos)
    if floorplan:
        f.upload("格局圖", [floorplan])
    last, same = -1, 0
    for _ in range(60):                         # 等照片縮圖數量穩定(上傳要一點時間)
        time.sleep(1)
        n = c.js("(__it('房屋照片')||document).querySelectorAll('img:not([src*=icon-])').length") - n0
        banner(c, WORKING + f"（上傳照片 {n}/{len(photos)}）")
        same = same + 1 if n == last else 0
        last = n
        if n >= len(photos) or same >= 5:
            break
    return f


def _photo_count(c, lab, f):
    """上傳前表單裡已經有幾張照片。12-01 實測有一次跑出 54 張(27 張重複)：591 可能留著上次沒送出的照片 → 有就提醒"""
    # 12-23 住家出租新版照片區放了一張「icon-picture」小圖示 → 算照片時排除 icon-，不然每次都誤報有舊照片
    n0 = c.js(f"(__it({json.dumps(lab)})||document).querySelectorAll('img:not([src*=icon-])').length") or 0
    if n0:
        f.notes.append(f"上傳前 591 表單裡已經有 {n0} 張照片（可能是上次沒送出留下的），請檢查照片有沒有重複")
    return n0


def verify(c):
    """填完再讀回來核對最重要的幾項"""
    return c.js(r"""(()=>{const V=(l)=>{const f=__it(l);return f?[...f.querySelectorAll('input[type=text],input:not([type])')].filter(e=>e.offsetParent).map(e=>e.value).filter(Boolean).join(' '):''};
const ck=(l,t)=>{const x=__lab(l,t);return !!(x&&(x.className.includes('checked')||(x.querySelector('input')||{}).checked))};   /* 委託書和服務費共用 name，底層勾選會互相取消，看畫面上的 checked 樣式 */
const S=(l)=>{const f=__it(l);return f?[...f.querySelectorAll('.ant-select-selection-item')].map(s=>s.innerText).join('/'):''};
return {地址:S('出售地址')+' '+V('出售地址'),隱藏門號:ck('出售地址','隱藏門號'),售價:V('售價'),單價:V('單價'),
專任:ck('委託書','有簽訂專任約'),一般:ck('委託書','有簽訂'),照片:(__it('房屋照片')||document).querySelectorAll('img:not([src*=icon-])').length,
格局圖:(__it('格局圖')||document).querySelectorAll('img:not([src*=icon-])').length,描述字數:(document.getElementById('are-wrapper')||{innerText:''}).innerText.length}})()""")



# ───────────────────────── 出租(12-15 使用者：租件也要能刊 591) ─────────────────────────
# 591 出租第 1 步：出租 → 整層住家 → 房屋型態(公寓/別墅/透天厝/電梯大樓)；表單欄名是「出租地址」「出租總樓層」…
RENT_SHAPE = {"透天": "透天厝", "透天厝": "透天厝", "別墅": "別墅", "公寓": "公寓", "華廈": "電梯大樓",
              "大樓": "電梯大樓", "電梯大樓": "電梯大樓"}
RENT_POST_TYPES = ("住家", "住宅", "")            # 用途：住家才走「整層住家」；店面、辦公等表單不一樣，先不做


def rent_yuan(d):
    """物件編輯器租金是「萬元/月」→ 591 要元：2.1 → 21000"""
    v = num(str(d.get("租金") or ""))
    try:
        return str(int(round(float(v) * 10000))) if v else ""
    except ValueError:
        return ""


def deposit_option(s):
    """押金「二個月」→ 591 選項「2個月」；免押金；其他回 ("其他", 幾個月)"""
    s = str(s or "").strip()
    if not s:
        return "", None
    if "免" in s:
        return "免押金", None
    if "面議" in s:
        return "面議", None
    m = re.search(r"([0-9０-９一二兩三四五六七八九十]+)\s*個?\s*月", s)
    n = cn_int(m.group(1).replace("兩", "二")) if m else None
    if n in (1, 2):
        return f"{n}個月", n
    return "其他", n


def lease_option(s):
    """租期(年)「1」→「1年」、「0.5」→「半年」、「2」→「2年」；其他回「其它」"""
    v = num(str(s or ""))
    try:
        y = float(v) if v else None
    except ValueError:
        y = None
    if y is None:
        return ""
    if abs(y - 0.25) < 1e-6:
        return "三個月"
    if abs(y - 0.5) < 1e-6:
        return "半年"
    if y in (1, 2):
        return f"{int(y)}年"
    return "其它"


def rent_info_lines(d):
    """出租描述的【租賃條件】：租金、押金、租期、管理費、公證、車位"""
    g = lambda k: str(d.get(k) or "").strip()
    out = []
    yuan = rent_yuan(d)
    if yuan:
        out.append(f"租金：每月 {int(yuan):,} 元" + ("（含稅）" if d.get("租金_含稅", True) else "（未稅）"))
    if g("押金"):
        out.append("押金：" + g("押金"))
    if g("租期"):
        out.append(f"租期：{g('租期')} 年")
    if num(g("管理費")):
        out.append(f"管理費：每月 {g('管理費')} 元")
    if g("租約公證"):
        out.append("租約公證：" + g("租約公證"))
    ind = industries(d)
    if ind:
        out.append("適合行業：" + "、".join(ind))
    return out


def industries(d):
    """物件編輯器勾的「適合行業別」(租件)：["餐飲業", …]＋其他自填"""
    x = d.get("適合行業別") or {}
    if not isinstance(x, dict):
        return [str(x)] if str(x).strip() else []
    out = [k for k, v in x.items() if v is True and k != "其他_checked"]
    if x.get("其他_checked") and str(x.get("其他_text") or "").strip():
        out.append(str(x["其他_text"]).strip())
    return out


def build_rent_desc_html(d, exclusive):
    """出租特色描述：訴求重點＋租賃條件＋物件資料(＋專任句)"""
    esc = _html.escape
    T = lambda s: '<p><span style="font-size:24px;color:#1E317E"><strong>%s</strong></span></p>' % esc(s)
    B = lambda s: '<p><span style="font-size:20px;color:#222222"><strong>%s</strong></span></p>' % esc(s)
    R = lambda s: '<p><span style="font-size:22px;color:#C8102E"><strong>%s</strong></span></p>' % esc(s)
    E = "<p></p>"
    pts = [p.strip() for p in str(d.get("訴求重點") or "").split("\n") if p.strip()]
    parts = []
    for head, rows in (("【物件特色】", pts), ("【租賃條件】", rent_info_lines(d)), ("【物件資料】", desc_info_lines(d))):
        if rows:
            parts += ([E] if parts else []) + [T(head)] + [B(x) for x in rows]
    if exclusive:
        parts += ([E] if parts else []) + [R(EXCLUSIVE_LINE)]
    return "".join(parts)


def _use_ping(d):
    """可使用坪數＝主建物＋陽台等附屬(不含公設)；沒資料回 0"""
    use = 0.0
    for k in ("主建物坪數", "附屬建物坪數"):
        try:
            use += float(num(str(d.get(k) or "")) or 0)
        except ValueError:
            pass
    return use


def _rent_community(f, d):
    com = d.get("_社區") or "無"
    how = f.community(com)
    if com != "無":
        say(f"社區名稱：{com}（{'591 已有這個社區，選既有的' if how == '選既有' else '591 名單沒有，新建社區'}）")


def fill_rent(c, d, photos, city, area, kind):
    f = Form(c)
    f.helpers()
    banner(c, WORKING + "（填寫地址、坪數、租金）")
    g = lambda k: str(d.get(k) or "").strip()
    shape = RENT_SHAPE.get(g("型式"), "")
    fill_address(c, f, d, city, area, shape, "出租地址", "出租樓層")
    f.typ("出租總樓層", 0, num(g("地上層數")))
    f.radio("電梯", "有" if g("電梯").startswith("有") or shape == "電梯大樓" else "無")
    _rent_community(f, d)
    lay = d.get("格局") or {}
    for i, k in enumerate(("房", "廳", "衛")):
        f.typ("格局", i, num(lay.get(k)))
    if "開放式" in (d.get("格局選項") or []):
        f.radio("格局", "開放式格局")
    use = _use_ping(d)
    if use:
        f.typ("可使用坪數", 0, f"{use:.2f}".rstrip("0").rstrip("."))
    f.typ("權狀坪數", 0, num(g("產權建坪")) or num(g("總建坪")))
    p = p591(d, "住家出租")
    car = d.get("車位") or {}
    has_car = str(car.get("有無") or "").startswith("有")
    f.radio("汽車位" if f.has("汽車位") else "車位", "有" if has_car else "無")     # 12-23 新版叫「汽車位」
    if has_car:
        if f.has("汽車位類型"):                 # 新版勾「有」後必填
            t = car_kind(car.get("型式"))
            if t:
                f.radio("汽車位類型", t)
            else:
                f.miss.append("汽車位類型（平面式、機械式…）")
        if p["車位租金"]:
            f.radio("車位租金", p["車位租金"])
        else:
            f.miss.append("車位租金（含租金內或費用另計；物件編輯器「591 刊登專用」可以先選好）")
    fill_built(f, roc_date(g("竣工日期")))
    fc = facing(g("座向"))
    if fc:
        f.pick("朝向", 0, fc)
    apply_p591(f, d, "住家出租", skip=("車位租金", "水費", "電費"))
    if f.has("費用不含"):                       # 12-23 新版：管理費、水費、電費搬到「費用不含」
        fee = num(g("管理費"))
        if "管理費" not in p["租金包含"]:
            if fee and float(fee) > 0:
                f.radio("費用不含", "需支付")
                f.typ("費用不含", 0, fee)
            else:
                f.radio("費用不含", "不另收")
        k = 0
        for key in ("水費", "電費"):           # 租金包含的那項 591 會拿掉，下拉順序跟著往前
            if key in p["租金包含"]:
                continue
            if p[key]:
                f.pick("費用不含", k, p[key])
            else:
                f.todo.append(P591_LABEL.get(key, key))
            k += 1
    return _rent_terms(c, f, d, photos, kind)


def car_kind(s):
    """物件編輯器車位型式「平面、機械」→ 591 汽車位類型"""
    s = str(s or "")
    if "平" in s and "機" in s:
        return "平面+機械"
    if "平" in s:
        return "平面式"
    if "機" in s:
        return "機械式"
    return ""


def fill_built(f, dt):
    """建築完工時間：成屋＋民國年/月/日。售屋表單月日是打字；住家出租新版(12-23)月日改成下拉"""
    if not dt:
        f.miss.append("建築完工時間")
        return
    f.radio_any("建築完工時間", ("成屋",))
    f.typ("建築完工時間", 0, dt[0])
    for i, v in ((1, dt[1]), (2, dt[2])):
        if f.c.js(f"!!__inp('建築完工時間',{i})"):
            f.typ("建築完工時間", i, v)
        else:
            f.pick("建築完工時間", i - 1, v)


def _rent_terms(c, f, d, photos, kind):
    """住家、店面出租共用：租期、遷入、租金、押金、管理費、標題、描述、委託書、照片"""
    g = lambda k: str(d.get(k) or "").strip()
    lo = lease_option(g("租期"))
    if lo:
        f.radio_any("最短租期", (lo, NEW_WORDING.get(lo)))     # 12-23 住家出租新版：1年→一年、其它→其他
        if lo == "其它":
            f.notes.append(f"最短租期選了「其它」（物件編輯器寫 {g('租期')} 年），請確認")
    else:                                       # 12-22：沒填租期時 591 預設勾「1年」，要提醒
        f.notes.append("物件編輯器沒填租期，最短租期是 591 預設的「1年」，請確認")
    move = "可入住日" if f.has("可入住日") else "可遷入日"    # 12-23 新版改叫「可入住日／隨時可入住」
    if "空" in g("現況"):
        f.radio(move, "隨時可入住" if move == "可入住日" else "隨時可遷入")
    else:
        f.miss.append(move)
    yuan = rent_yuan(d)
    f.typ("租金", 0, yuan)
    if yuan and not d.get("租金_含稅", True):
        f.notes.append("物件編輯器的租金是「未稅」，591 填的是未稅金額，請確認要不要改含稅")
    dep, n = deposit_option(g("押金"))
    if dep:
        f.radio_any("押金", (dep, NEW_WORDING.get(dep)))       # 12-23 新版：2個月→兩個月
        if dep == "其他":
            f.notes.append(f"押金選了「其他」（物件編輯器寫「{g('押金')}」），請在 591 補上幾個月")
    else:
        f.miss.append("押金")
    if f.has("管理費"):                         # 店面、舊版住家；新版住家在 fill_rent 的「費用不含」
        fee = num(g("管理費"))
        if fee and float(fee) > 0:
            f.typ("管理費", 0, fee)
        else:
            f.radio("管理費", "無")
    f.typ("廣告標題", 0, g("案名"))
    exclusive = bool(kind and kind[1])
    f.paste_html(build_rent_desc_html(d, exclusive), "\n".join(rent_info_lines(d) + desc_info_lines(d)))
    f.radio("產權登記", "已辦產")
    if kind:
        f.radio("委託書", "有簽訂專任約" if kind[1] else "有簽訂")
    else:
        f.miss.append(f"委託書（契約編號「{g('契約編號')}」認不出專任或一般）")
    f.radio("服務費", "收取服務費")
    banner(c, WORKING + f"（上傳照片 {len(photos)} 張，要一點時間）")
    n0 = _photo_count(c, "房屋照片", f)
    f.upload("房屋照片", photos)
    last, same = -1, 0
    for _ in range(60):
        time.sleep(1)
        n_ = c.js("(__it('房屋照片')||document).querySelectorAll('img:not([src*=icon-])').length") - n0
        banner(c, WORKING + f"（上傳照片 {n_}/{len(photos)}）")
        same = same + 1 if n_ == last else 0
        last = n_
        if n_ >= len(photos) or same >= 5:
            break
    return f


# ───────────────────────── 出租店面(12-22 使用者：透天店面也要能刊) ─────────────────────────
# 591 第 1 步：出租 → 店面 → 房屋型態(公寓/別墅/透天厝/店面（店鋪）/電梯大樓)。跟整層住家的表單不一樣：
# 沒有電梯/格局/完工時間；多了 可工商登記、可隔間(必填)、規格(面寬/層高/進深 米)、臨路路寬、類型(必填)、經營狀態、
# 適合行業、禁用行業、提供設備；租金旁要選含不含水電費；照片最多 15 張。
# 使用者 12-22：不要在物調表加欄位 → 物件編輯器沒有的(可工商登記、可隔間、水電費…)留給使用者在 591 勾。
RENT_SHOP_USES = ("店面",)
RENT_SHOP_SHAPE = {"透天": "透天厝", "透天厝": "透天厝", "別墅": "別墅", "公寓": "公寓", "華廈": "電梯大樓",
                   "大樓": "電梯大樓", "電梯大樓": "電梯大樓"}
SHOP_MAX_PHOTOS = 15
SHOP_STREET_SHAPES = ("透天厝", "別墅", "公寓")      # 類型先選「路邊/臨街門面」(使用者 12-22 同意，請他確認)
SHOP_STATE = (("空", "空置中"), ("出租", "出租中"), ("營業", "經營中"), ("自用", "經營中"))


def shop_state(s):
    """物件編輯器「現況」→ 591 經營狀態；對不上回空字串"""
    for k, v in SHOP_STATE:
        if k in str(s or ""):
            return v
    return ""


def shop_size_ok(d, shape):
    """面寬×進深 比土地還大(超過一成五) → 多半填錯，不帶進 591(12-22 實例：面寬 22 米其實是 11 米多)。
    只檢查整棟(透天/別墅)：大樓店面的地坪是持分，比不出來"""
    try:
        w, dp = float(num(str(d.get("面寬") or "")) or 0), float(num(str(d.get("深度") or "")) or 0)
        land = float(num(str(d.get("總地坪") or "")) or 0) * 3.30579
    except ValueError:
        return False
    if not (w and dp):
        return True
    return shape not in WHOLE_BUILDING or not land or w * dp <= land * 1.15


def fill_rent_shop(c, d, photos, city, area, kind, shape):
    f = Form(c)
    f.helpers()
    banner(c, WORKING + "（填寫地址、坪數、租金）")
    g = lambda k: str(d.get(k) or "").strip()
    fill_address(c, f, d, city, area, shape, "出租地址", "出租樓層")
    if num(g("地上層數")):
        f.typ("出租樓層", 2, num(g("地上層數")))     # 店面表單的「總樓層」在出租樓層那一列第 3 格
    else:
        f.miss.append("總樓層")
    _rent_community(f, d)
    fc = facing(g("座向"))
    if fc:
        f.pick("朝向", 0, fc)
    use = _use_ping(d)
    own = num(g("產權建坪")) or num(g("總建坪"))
    if use:
        f.typ("可使用坪數", 0, f"{use:.2f}".rstrip("0").rstrip("."))
    elif own:                                   # 必填：沒有主建物坪數時先填權狀坪數(整棟沒有公設，通常一樣)
        f.typ("可使用坪數", 0, own)
        f.notes.append(f"可使用坪數先填權狀坪數 {own} 坪，請確認")
    else:
        f.miss.append("可使用坪數")
    f.typ("權狀坪數", 0, own)
    car = d.get("車位") or {}
    if str(car.get("有無") or "").startswith("有"):
        f.pick("車位", 0, "有")
    f.radio("產權登記", "已辦產")
    if shop_size_ok(d, shape):
        f.typ("規格", 0, num(g("面寬")))
        f.typ("規格", 2, num(g("深度")))
    else:
        d["_面寬存疑"] = True                    # 描述的【物件資料】也不寫面寬、深度
        f.notes.append(f"面寬 {g('面寬')} 米 × 深度 {g('深度')} 米比土地 {g('總地坪')} 坪還大，可能填錯，"
                       "規格(面寬/進深)和描述都沒有寫，請量好再自己填")
    f.typ("臨路路寬", 0, num(g("面臨道路")))
    p = p591(d, "店面出租")                     # 12-22 物件編輯器「591 刊登專用」區(不印在物調表)
    if p["店面類型"]:
        f.radio("類型", p["店面類型"])
    elif shape in SHOP_STREET_SHAPES:
        if f.radio("類型", "路邊/臨街門面"):
            f.notes.append("類型先選「路邊/臨街門面」，請確認（物件編輯器「591 刊登專用」可以選）")
    else:
        f.miss.append("類型（商業街店面、社區底商…）")
    st = shop_state(g("現況"))
    if st:
        f.radio("經營狀態", st)
    for lab, key in (("可工商登記", "可工商登記"), ("可隔間", "可隔間")):
        if p[key]:
            f.radio(lab, p[key])
        else:
            f.miss.append(f"{lab}（物件編輯器「591 刊登專用」可以先選好）")
    if first_num(p["層高"]):                    # 打「3.6米」也認得
        f.typ("規格", 1, first_num(p["層高"]))
    for lab in ("提供設備", "客流人群", "禁用行業"):
        for v in p[lab]:
            f.radio(lab, v)
    if p["免租期"]:
        f.pick("免租期", 0, p["免租期"])
    if p["裝潢程度"]:
        f.radio("裝潢程度", p["裝潢程度"])
    apply_p591(f, d, "店面出租", only=("生活機能",))
    f.todo = []                                 # 店面沒選的另外用 shop_todo 講
    f = _rent_terms(c, f, d, photos, kind)
    if p["水電費"]:
        f.radio("租金", p["水電費"])
    else:
        f.miss.append("租金含不含水電費（物件編輯器「591 刊登專用」可以先選好）")
    return f


# ───────── 物件編輯器「📤 591 刊登專用」區 ─────────
# 12-22 先做店面出租；12-23 使用者：其他種類也要，依售/租、型式、用途自動換成那種 591 表單的欄位。
# 只存進物件資料 data["591"][表單名]，★不印在物調表。物件資料本來就有的(坪數、管理費、建蔽率…)不放這裡，直接帶。
# 每項：(存檔名, 591 欄名(#第幾格), 怎麼填, 選項)；怎麼填 one=單選、many=複選、pick=下拉、text=打字。
# ★選項文字要跟 591 一模一樣才點得到(12-22/12-23 在 591 表單上實際抄下來的)。
LIFE = ["近便利商店", "近傳統市場", "近百貨公司", "近公園綠地", "近學校", "近醫療機構", "近夜市"]
P591_FORMS = {
    "住宅出售": [
        ("裝潢程度", "裝潢程度", "one", ["尚未裝潢", "簡易裝潢", "中檔裝潢", "高檔裝潢"]),
        ("生活機能", "生活機能", "many", LIFE),
        ("特色標籤", "特色標籤", "many", ["制震宅", "重劃區", "明星學區"]),
    ],
    "住家出租": [
        ("裝潢程度", "裝潢程度", "one", ["尚未裝潢", "簡易裝潢", "中檔裝潢", "高檔裝潢"]),
        ("提供設備", "提供設備", "many", ["洗衣機", "冰箱", "電視", "冷氣", "熱水器", "網路", "第四台", "天然瓦斯"]),
        ("提供家具", "提供家具", "many", ["床", "衣櫃", "沙發", "桌子", "椅子"]),
        ("租金包含", "租金包含", "many", ["無", "管理費", "水費", "電費", "網路", "第四台", "清潔費", "瓦斯費"]),
        ("水費", "費用不含#0", "pick", ["按度計費", "臺水繳費", "平分帳單", "費用另計", "其他"]),
        ("電費", "費用不含#1", "pick", ["按度計費", "臺電繳費", "平分帳單", "費用另計", "其他"]),
        ("車位租金", "車位租金", "one", ["含租金內", "費用另計"]),
        ("機車位", "機車位", "one", ["有", "無"]),
        ("垃圾代收", "垃圾代收", "one", ["有", "無"]),
        ("身份要求", "身份要求", "many", ["學生", "上班族", "家庭"]),
        ("開伙", "開伙", "one", ["可", "不可"]),
        ("爐具類型", "爐具類型", "one", ["瓦斯爐", "IH爐", "電陶爐", "其他"]),
        ("養寵物", "養寵物", "one", ["可", "不可", "可議 (需詢問)"]),
        ("預約看房", "預約看房", "one", ["當天可看房", "提前預約"]),
        ("租金補貼", "租金補貼", "many", ["可申報租金補貼"]),
        ("特色標籤", "特色標籤", "many", ["社會住宅", "高齡友善", "可報稅", "可入籍"]),
        ("生活機能", "生活機能", "many", LIFE),
        ("收取方式", "收取方式", "one", ["半個月租金", "1 個月租金", "其他"]),
    ],
    "店面出租": [
        ("可工商登記", "可工商登記", "one", ["是", "否", "暫不確定"]),
        ("可隔間", "可隔間", "one", ["是", "否", "視情況而定"]),
        ("水電費", "租金", "one", ["含水電費", "不含水電費"]),
        ("店面類型", "類型", "one", ["商業街店面", "社區底商", "辦公樓配套", "購物/百貨中心店面",
                                 "路邊/臨街門面", "檔口攤位", "交通設施商鋪", "其他"]),
        ("裝潢程度", "裝潢程度", "one", ["尚未裝潢", "簡易裝潢", "高檔裝潢", "豪華裝潢"]),
        ("免租期", "免租期", "pick", ["無", "半個月", "一個月", "二個月"]),
        ("層高", "規格#1", "text", []),
        ("提供設備", "提供設備", "many", ["客梯", "貨梯", "上水(自來水)", "下水(排污水)", "380V三相電", "排煙管道",
                                     "排污管道", "天然瓦斯", "中央空調", "寬頻網路", "獨立衛浴", "停車位",
                                     "獨立出入口", "熱水器"]),
        ("客流人群", "客流人群", "many", ["上班族", "附近居民", "遊客"]),
        ("禁用行業", "禁用行業", "many", ["無", "油煙餐飲業（輕食可）", "八大行業", "夾娃娃機", "寵物店",
                                     "洗車業", "遊藝場", "宗教團體"]),
        ("生活機能", "生活機能", "many", LIFE),
    ],
    "土地出售": [
        ("適合用途", "適合用途", "many", ["住宅", "加工廠", "中小企業", "高科技業", "廠房", "倉庫", "廣告", "開店",
                                     "停車場", "個人投資", "其他"]),
        ("重劃", "重劃", "one", ["是", "否"]),
        ("基礎設施", "基礎設施", "many", ["有電", "有水", "通路", "地面平整", "暫無"]),
        ("嫌惡設施", "嫌惡設施", "many", ["無", "變電所", "高壓電塔", "寺廟", "殯儀館", "瓦斯行", "加油站"]),
        ("可分割出售", "可分割出售", "one", ["是", "否", "視情況而定"]),
        ("交通優勢", "交通優勢", "text", []),
    ],
}
# 物件編輯器上顯示的名字(沒列的就用存檔名)
P591_LABEL = {"水電費": "租金含不含水電費", "店面類型": "店面類型", "層高": "層高（米）", "水費": "水費怎麼收（租金不含時）",
              "電費": "電費怎麼收（租金不含時）", "車位租金": "車位租金（有車位時）", "收取方式": "服務費收取方式",
              "交通優勢": "交通優勢（6～30 字）", "爐具類型": "爐具類型（可開伙時）"}
# 591 自己預設好的(沒選就照 591 預設，最後提醒使用者)
P591_DEFAULT = {"住宅出售": {"裝潢程度": "簡易裝潢"}, "住家出租": {"開伙": "可", "養寵物": "可", "身份要求": "全勾"}}
HIDE_DOOR = ("隱藏門號", "隱藏門牌號")              # 12-23 住家出租新版叫「隱藏門牌號」
NEW_WORDING = {"1年": "一年", "2年": "兩年", "其它": "其他", "1個月": "一個月", "2個月": "兩個月"}


def p591_form(d):
    """這件要用哪一種 591 表單(對到 P591_FORMS)；591 還不能自動刊的回 ""。跟 main() 的分法一樣"""
    g = lambda k: str(d.get(k) or "").strip()
    if "租" in g("交易類型"):
        if g("用途") in RENT_SHOP_USES:
            return "店面出租" if not g("型式") or g("型式") in RENT_SHOP_SHAPE else ""
        if g("用途") in RENT_POST_TYPES and (not g("型式") or g("型式") in RENT_SHAPE):
            return "住家出租"
        return ""
    if g("型式") == "土地":
        return "土地出售"
    return "住宅出售" if not g("型式") or g("型式") in SHAPE_MAP else ""


def p591(d, form="店面出租"):
    """物件編輯器「591 刊登專用」(data["591"][表單名])；沒填的回空字串／空清單。
    12-22 第一版只有店面、沒分表單(直接放在 data["591"] 底下) → 當成店面出租"""
    x = d.get("591") if isinstance(d.get("591"), dict) else {}
    if any(isinstance(x.get(k), dict) for k in P591_FORMS):
        x = x.get(form) if isinstance(x.get(form), dict) else {}
    elif form != "店面出租":
        x = {}
    out = {}
    for key, _lab, how, _opts in P591_FORMS.get(form, []):
        v = x.get(key)
        if how == "many":
            out[key] = [str(i) for i in v if str(i).strip()] if isinstance(v, list) else []
        else:
            out[key] = str(v or "").strip()
    return out


def apply_p591(f, d, form, skip=(), only=None):
    """把物件編輯器「591 刊登專用」選好的填進 591；沒選的記到 f.todo(最後提醒使用者自己勾)。
    生活機能另外照物件資料「鄰近學校」自動勾「近學校」"""
    p = p591(d, form)
    for key, lab, how, opts in P591_FORMS[form]:
        if key in skip or (only is not None and key not in only):
            continue
        v = p[key]
        if key == "生活機能" and str(d.get("鄰近學校") or "").strip() and "近學校" not in v:
            v = v + ["近學校"]
        if not v:
            f.todo.append(P591_LABEL.get(key, key))
            continue
        lab, _, k = lab.partition("#")
        k = int(k or 0)
        if how == "one":
            f.radio(lab, v)
        elif how == "pick":
            f.pick(lab, k, v)
        elif how == "text":
            f.typ(lab, k, first_num(v) if key == "層高" else v)
        else:
            f.checks(lab, v, opts)
    return p


def todo_lines(f, form):
    """最後的提醒：物件編輯器沒選、要自己在 591 勾的；591 有預設值的講預設是什麼"""
    if not f.todo:
        return []
    out = ["請自己在 591 勾（下次可以先在物件編輯器「📤 591 刊登專用」選好）：" + "、".join(f.todo)]
    dft = [f"{k}：{v}" for k, v in P591_DEFAULT.get(form, {}).items() if k in f.todo]
    if dft:
        out.append("591 預設「" + "」「".join(dft) + "」，跟屋主談的不一樣請改")
    return out


def shop_todo(d):
    """填完還要使用者自己在 591 勾的(物件編輯器「591 刊登專用」沒選的)"""
    p = p591(d)
    out = [k for k, ok in (("層高", first_num(p["層高"])), ("提供設備", p["提供設備"]), ("客流人群", p["客流人群"]),
                          ("禁用行業", p["禁用行業"]), ("免租期", p["免租期"]), ("裝潢程度", p["裝潢程度"])) if not ok]
    ind = industries(d)
    out.append(f"適合行業（物件編輯器勾了：{'、'.join(ind)}）" if ind else "適合行業")
    return out


def verify_rent(c):
    return c.js(r"""(()=>{const V=(l)=>{const f=__it(l);return f?[...f.querySelectorAll('input[type=text],input:not([type])')].filter(e=>e.offsetParent).map(e=>e.value).filter(Boolean).join(' '):''};
const ck=(l,t)=>{const x=__lab(l,t);return !!(x&&(x.className.includes('checked')||(x.querySelector('input')||{}).checked))};
const S=(l)=>{const f=__it(l);return f?[...f.querySelectorAll('.ant-select-selection-item')].map(s=>s.innerText).join('/'):''};
return {地址:S('出租地址')+' '+V('出租地址'),隱藏門號:ck('出租地址','隱藏門號')||ck('出租地址','隱藏門牌號'),租金:V('租金'),
專任:ck('委託書','有簽訂專任約'),一般:ck('委託書','有簽訂'),照片:(__it('房屋照片')||document).querySelectorAll('img:not([src*=icon-])').length,
描述字數:(document.getElementById('are-wrapper')||{innerText:''}).innerText.length}})()""")


def main_rent(c, d, folder, photos, city, area, kind, shop=False):
    g = lambda k: str(d.get(k) or "").strip()
    shape = (RENT_SHOP_SHAPE if shop else RENT_SHAPE)[g("型式")]
    if shop and len(photos) > SHOP_MAX_PHOTOS:
        say(f"WARN:591 店面照片最多 {SHOP_MAX_PHOTOS} 張，先放前 {SHOP_MAX_PHOTOS} 張（共 {len(photos)} 張）")
        photos = photos[:SHOP_MAX_PHOTOS]
    com, how = landmap_community(folder, city)
    d["_社區"] = com or "無"
    if how == "查到":
        say(f"阿生地圖查到社區：{com}")
    elif how == "查無":
        say("阿生地圖查無社區 → 社區名稱填「無」")
    else:
        say("WARN:連不上阿生地圖，社區名稱先填「無」，有社區請自己改")
    say(f"開 591 出租{'店面' if shop else ''}（照片 {len(photos)} 張）…")
    open_form(c, ("出租", "店面" if shop else "整層住家", shape))
    say("填寫中，請不要動那個 Chrome 視窗…")
    if shop:
        f = fill_rent_shop(c, d, photos, city, area, kind, shape)
    else:
        f = fill_rent(c, d, photos, city, area, kind)
    v = verify_rent(c) or {}
    if not v.get("隱藏門號"):
        f.radio_any("出租地址", HIDE_DOOR)
        v = verify_rent(c) or {}
    say(f"OK:地址 {v.get('地址', '')}｜隱藏門號 {'✓' if v.get('隱藏門號') else '✗'}｜租金 {v.get('租金', '')} 元｜"
        f"{'專任' if v.get('專任') else ('一般' if v.get('一般') else '委託書未選')}｜照片 {v.get('照片', 0)} 張")
    if not v.get("隱藏門號"):
        say("WARN:隱藏門號沒勾到，請自己勾！")
    for m in f.miss:
        say(f"WARN:請自己補：{m}")
    for m in f.notes:
        say(f"WARN:{m}")
    banner(c, "✅ 填好了！請往下檢查，沒問題再自己按「保存資料，下一步」（阿生不會幫你送出）　點這條可關掉", done=True)
    if shop:
        say("WARN:請自己在 591 勾：" + "、".join(shop_todo(d)))
    else:
        for m in todo_lines(f, "住家出租"):
            say(f"WARN:{m}")
    say("填好了：請在 Chrome 檢查，沒問題再自己按「保存資料，下一步」選套餐刊登")
    return 0


# ───────────────────────── 地理位置(座標) ─────────────────────────
# 使用者 12-01：座標直接填進「地理位置」欄就好；591 會自己定位(可能偏一兩百公尺)，只提醒、不去拖圖釘，
# 要調整由使用者自己按「修改座標」。(打開地圖拖過圖釘，欄位會被換成附近別人的門牌地址 → 不要開地圖)

def set_location(c, lat, lng):
    """把座標打進「地理位置」欄。回傳 True＝591 有吃進去(按鈕變成「修改座標」)"""
    f = Form(c)
    f.typ("地理位置", 0, f"{lat:.6f},{lng:.6f}")
    time.sleep(1.5)
    c.key("Tab", "Tab", 9)
    for _ in range(10):
        time.sleep(.5)
        if c.js("(()=>{const f=__it('地理位置');return !!(f&&[...f.querySelectorAll('button')].some(b=>b.innerText.includes('修改座標')))})()"):
            return True
    return False


# ───────────────────────── 土地 ─────────────────────────

LAND_MAX_PHOTOS = 15


# 非都市使用地類別 → 591 土地類型(使用者 12-01：不只農地，其他類別也要選對)
CAT_TYPE = [("丁種建築", "工業用地"), ("丁種工業", "工業用地"), ("甲種建築", "建地"), ("乙種建築", "建地"),
            ("丙種建築", "建地"), ("鄉村建築", "建地"), ("農牧", "農地"), ("養殖", "農地"), ("林業", "林地"),
            ("交通", "道路用地")]
URBAN_TYPE = [("住", "住宅用地"), ("商", "商業用地"), ("工業", "工業用地"), ("農業", "農地"), ("道路", "道路用地")]


def land_types(d):
    """591「土地類型」(可以複選)：照使用地類別/都市分區對；山坡地保育區再加「山坡地」"""
    out = []
    kind_u, zone, cat = land_zone(d)
    if kind_u == "非都市土地":
        out += [v for k, v in CAT_TYPE if k in cat][:1]
        if "山坡地" in zone:
            out.append("山坡地")
    elif kind_u == "都市土地":
        u = str(d.get("都市計畫使用分區") or d.get("使用分區") or "")
        out += [v for k, v in URBAN_TYPE if k in u][:1]
    if not out or out == ["山坡地"]:        # 沒分區資料：看物件編輯器的「用途」
        use = str(d.get("用途") or "")
        hit = [v for k, v in (("農", "農地"), ("林", "林地"), ("工", "工業用地"), ("商", "商業用地"),
                              ("建", "建地"), ("住", "住宅用地"), ("道路", "道路用地")) if k in use][:1]
        out = hit + [x for x in out if x not in hit]
    return out or ["其他"]


def land_type(d):
    return land_types(d)[0]


def land_use_option(d):
    """第 1 步「法定用途」：照主要土地類型"""
    return {"農地": "農業用", "林地": "農業用", "工業用地": "工業用", "商業用地": "商業用",
            "住宅用地": "住家用", "建地": "住家用"}.get(land_type(d), "其他")


URBAN_ZONES = ["住宅區", "住一", "商業區", "商一", "工業區", "特種工業區", "行政區", "文教區", "體育運動區", "風景區",
               "保存區", "保護區", "農業區", "其他使用區", "特定專用區"]


def land_zone(d):
    """(都市/非都市, 使用分區, 使用地類別)。非都市「一般農業區 / 農牧用地」拆兩項；都市只有分區。
    使用者 12-01：非都市計畫的有使用分區和使用地類別，都市計畫的有使用分區。"""
    nu = str(d.get("非都市土地使用地類別") or "").strip()
    if nu:
        parts = [x.strip() for x in re.split(r"[/／、]", nu) if x.strip()]
        zone = next((x for x in parts if x.endswith("區")), "")
        cat = next((x for x in parts if x.endswith("用地")), "")
        return "非都市土地", zone, cat
    u = str(d.get("都市計畫使用分區") or d.get("使用分區") or "").strip()
    if u:
        hit = next((z for z in URBAN_ZONES if u.startswith(z)), "")
        if not hit:
            hit = next((z for z in ("住宅區", "商業區", "工業區", "農業區", "保護區", "風景區", "文教區") if z[:2] in u), "其他使用區")
        return "都市土地", hit, ""
    return "", "", ""


def lot_main(lot):
    """'0666-0000' / '666' → '666'；'12-3' → '12-3'"""
    s = to_half(lot).strip()
    m = re.match(r"^0*(\d+)(?:-0*(\d+))?", s)
    if not m:
        return s
    return m.group(1) + (f"-{m.group(2)}" if m.group(2) and int(m.group(2)) else "")


def spread(items, n):
    """平均挑 n 張(沒有挑選設定時，空拍照前後都有)"""
    if len(items) <= n:
        return list(items)
    return [items[round(i * (len(items) - 1) / (n - 1))] for i in range(n)]


def land_info_lines(d):
    g = lambda k: str(d.get(k) or "").strip()
    out = []
    if num(g("總地坪")):
        out.append(f"土地面積：約{g('總地坪')}坪" + (f"（權利範圍{g('權利範圍')}）" if g("權利範圍") and "1分之1" not in g("權利範圍") else ""))
    wid = [x for x in (f"面寬約{g('面寬')}米" if num(g("面寬")) else "", f"深約{g('深度')}米" if num(g("深度")) else "",
                       f"臨路約{g('面臨道路')}米" if num(g("面臨道路")) else "") if x]
    if wid:
        out.append("，".join(wid))
    zone = g("非都市土地使用地類別") or g("都市計畫使用分區") or g("使用分區")
    if zone:
        out.append("使用分區：" + zone)
    if g("座向"):
        out.append("座向：" + g("座向"))
    if g("現況"):
        out.append("現況：" + g("現況"))
    return out


def build_land_desc_html(d, exclusive):
    """土地描述：訴求重點＋土地資料(★不寫地號)"""
    esc = _html.escape
    T = lambda s: '<p><span style="font-size:24px;color:#1E317E"><strong>%s</strong></span></p>' % esc(s)
    B = lambda s: '<p><span style="font-size:20px;color:#222222"><strong>%s</strong></span></p>' % esc(s)
    R = lambda s: '<p><span style="font-size:22px;color:#C8102E"><strong>%s</strong></span></p>' % esc(s)
    E = "<p></p>"
    pts = [p.strip() for p in str(d.get("訴求重點") or "").split("\n") if p.strip()]
    info = land_info_lines(d)
    parts = []
    if pts:
        parts += [T("【物件特色】")] + [B(x) for x in pts]
    if info:
        parts += ([E] if parts else []) + [T("【土地資料】")] + [B(x) for x in info]
    if exclusive:
        parts += ([E] if parts else []) + [R(EXCLUSIVE_LINE)]
    return "".join(parts)


def load_land_photos(folder):
    d = os.path.join(folder, "2.照片", "廣告")
    if not os.path.isdir(d):
        d = os.path.join(folder, "2.照片")
    if not os.path.isdir(d):
        return []
    cats = {}
    try:
        with open(os.path.join(folder, "4.其他相關", "行銷簡報設定.json"), encoding="utf-8") as f:
            cats = {k.lower(): (v or {}).get("cat") for k, v in (json.load(f).get("photos") or {}).items()}
    except Exception:
        pass
    names = sorted(f for f in os.listdir(d) if f.lower().endswith((".jpg", ".jpeg", ".png")))
    if cats:
        names = order_photos(names, cats)
    else:                                       # 同一張的修圖版(DJI_0768-1.jpg)只留一張
        base = {}
        for n in names:
            base.setdefault(re.sub(r"-\d+(?=\.)", "", n.lower()), n)
        names = sorted(base.values())
    return [os.path.join(d, n) for n in spread(names, LAND_MAX_PHOTOS)]


def announced_value_wan_ping(s):
    """物件資料公告現值(元/㎡) → 591 要的「萬/坪」(1 坪 = 3.30579 ㎡)；看不懂回 "" """
    v = num(str(s or "").replace("元", "").replace("/㎡", "").replace("/M²", "").strip())
    if not v or float(v) <= 0:
        return ""
    return f"{float(v) * 3.30579 / 10000:.2f}".rstrip("0").rstrip(".")


def fill_land(c, d, photos, city, area, section, lot, kind):
    f = Form(c)
    f.helpers()
    banner(c, WORKING + "（填寫地段、面積、價格）")
    g = lambda k: str(d.get(k) or "").strip()
    f.pick("地段", 0, city)
    time.sleep(1.2)
    f.pick("地段", 1, area)
    time.sleep(1.5)
    sec = section[:-1] if section.endswith("段") else section
    f.panel("地段", 2, "請輸入段名稱", [sec, section], "地段")
    time.sleep(.8)
    f.typ("地號", 0, lot_main(lot))
    f.radio("地號", "隱藏地號")                  # ★土地一律隱藏地號
    f.radio("地址", "隱藏門號")                  # ★地址那列也有隱藏門號(591 會自己帶段名進來)，一樣勾
    lat, lng = num(g("緯度")), num(g("經度"))
    if lat and lng:
        if set_location(c, float(lat), float(lng)):
            f.notes.append("座標已填入；591 會自己定位，可能偏一兩百公尺，要調整請按「修改座標」自己拖")
        else:
            f.miss.append("地理位置（座標沒填進去，請按「標記座標」）")
    else:
        f.miss.append("地理位置（物件資料沒有經緯度）")
    f.typ("土地面積", 0, num(g("總地坪")))
    for t in land_types(d):
        f.radio("土地類型", t)
    kind_u, zone, cat = land_zone(d)
    if kind_u:
        f.radio("使用分區", kind_u)
        time.sleep(.6)
        if zone:
            f.radio("使用分區", zone)
        if cat:
            f.radio("使用地類別", cat)
    else:
        f.miss.append("使用分區（物件資料沒有分區）")
    # 12-23 591 的適合用途沒有「農作」(以前這裡勾農作一定失敗) → 改由物件編輯器「591 刊登專用」選
    apply_p591(f, d, "土地出售")              # 適合用途、重劃、基礎設施、嫌惡設施、可分割出售、交通優勢
    for lab, key in (("建蔽率", "建蔽率"), ("容積率", "容積率")):
        if num(g(key).rstrip("%")):
            f.typ(lab, 0, num(g(key).rstrip("%")))
    pv = announced_value_wan_ping(g("公告現值"))
    if pv:
        f.typ("公告現值", 0, pv)
        f.notes.append(f"公告現值：物件資料 {g('公告現值')} 元/㎡ 換成 {pv} 萬/坪填，請確認年份")
    f.radio("所有權", "民有土地")
    f.typ("臨路路寬", 0, num(g("面臨道路")))
    f.typ("面寬", 0, num(g("面寬")))
    f.typ("縱深", 0, num(g("深度")))
    fc = facing(g("座向"))
    if fc:
        f.pick("朝向", 0, fc)
    if g("現況") == "空地":
        f.radio("土地現況", "空地")
    f.typ("售價", 0, num(g("總價")))
    f.typ("廣告標題", 0, g("案名"))
    exclusive = bool(kind and kind[1])
    f.paste_html(build_land_desc_html(d, exclusive), "\n".join(land_info_lines(d)))
    if kind:
        f.radio("委託書", "有簽訂專任約" if kind[1] else "有簽訂")
    else:
        f.miss.append(f"委託書（契約編號「{g('契約編號')}」認不出專任或一般）")
    f.radio("服務費", "收取服務費")
    banner(c, WORKING + f"（上傳照片 {len(photos)} 張，要一點時間）")
    n0 = _photo_count(c, "土地照片", f)
    f.upload("土地照片", photos)
    last, same = -1, 0
    for _ in range(90):
        time.sleep(1)
        n = c.js("(__it('土地照片')||document).querySelectorAll('img:not([src*=icon-])').length") - n0
        banner(c, WORKING + f"（上傳照片 {n}/{len(photos)}）")
        same = same + 1 if n == last else 0
        last = n
        if n >= len(photos) or same >= 6:
            break
    return f


def verify_land(c):
    return c.js(r"""(()=>{const V=(l)=>{const f=__it(l);return f?[...f.querySelectorAll('input[type=text],input:not([type])')].filter(e=>e.offsetParent).map(e=>e.value).filter(Boolean).join(' '):''};
const ck=(l,t)=>{const x=__lab(l,t);return !!(x&&(x.className.includes('checked')||(x.querySelector('input')||{}).checked))};
const S=(l)=>{const f=__it(l);return f?[...f.querySelectorAll('.ant-select-selection-item')].map(s=>s.innerText).join('/'):''};
return {地段:S('地段'),地號:V('地號'),隱藏地號:ck('地號','隱藏地號'),隱藏門號:ck('地址','隱藏門號'),面積:V('土地面積'),售價:V('售價'),
專任:ck('委託書','有簽訂專任約'),一般:ck('委託書','有簽訂'),照片:(__it('土地照片')||document).querySelectorAll('img:not([src*=icon-])').length}})()""")


def main_land(c, d, folder, a, kind):
    photos = load_land_photos(folder)
    say(f"開 591 土地（照片 {len(photos)} 張，591 土地最多 15 張）…")
    open_form(c, ("出售", land_use_option(d), "土地"))
    say("填寫中，請不要動那個 Chrome 視窗…")
    f = fill_land(c, d, photos, a.city, a.area, a.section, a.lot, kind)
    v = verify_land(c) or {}
    if not v.get("隱藏地號"):
        f.radio("地號", "隱藏地號")
        v = verify_land(c) or {}
    if not v.get("隱藏門號"):
        f.radio("地址", "隱藏門號")
        v = verify_land(c) or {}
    say(f"OK:地段 {v.get('地段', '')} 地號 {v.get('地號', '')}｜隱藏地號 {'✓' if v.get('隱藏地號') else '✗'}｜"
        f"隱藏門號 {'✓' if v.get('隱藏門號') else '✗'}｜"
        f"面積 {v.get('面積', '')} 坪｜售價 {v.get('售價', '')} 萬｜"
        f"{'專任' if v.get('專任') else ('一般' if v.get('一般') else '委託書未選')}｜照片 {v.get('照片', 0)} 張")
    if not v.get("隱藏地號"):
        say("WARN:隱藏地號沒勾到，請自己勾！")
    if not v.get("隱藏門號"):
        say("WARN:地址的隱藏門號沒勾到，請自己勾！")
    perm = str(d.get("權利範圍") or "")
    if perm and "1分之1" not in perm:
        say(f"WARN:權利範圍 {perm}（持分）：土地面積填的是物件資料的 {d.get('總地坪')} 坪，請確認是持分面積")
    for m in f.miss:
        say(f"WARN:請自己補：{m}")
    for m in f.notes:
        say(f"WARN:{m}")
    banner(c, "✅ 填好了！請往下檢查，沒問題再自己按「保存資料，下一步」（阿生不會幫你送出）　點這條可關掉", done=True)
    for m in todo_lines(f, "土地出售"):
        say(f"WARN:{m}")
    say("WARN:地形圖沒自動放（地籍圖會露出地號），需要的話自己補")
    say("填好了：請在 Chrome 檢查，沒問題再自己按「保存資料，下一步」選套餐刊登")
    return 0


def main(argv):
    import argparse
    ap = argparse.ArgumentParser()
    ap.add_argument("folder")
    ap.add_argument("--city", default="")
    ap.add_argument("--area", default="")
    ap.add_argument("--section", default="")
    ap.add_argument("--lot", default="")
    ap.add_argument("--base-dir", default="")
    a = ap.parse_args(argv)
    folder = a.folder
    try:
        d, photos = load_case(folder)
    except FileNotFoundError:
        say("FAIL:這個案件還沒有物件資料（請先在物件編輯器填好、存檔）")
        return 1
    g = lambda k: str(d.get(k) or "").strip()
    if not g("建物門牌") and g("型式") != "土地":
        door = door_from_transcript(folder)
        if door:                                # 12-22 實例：物件編輯器門牌空白，謄本裡有
            d["建物門牌"] = door
            say(f"物件編輯器沒填門牌，用謄本的：{door}")
    if not g("地上層數") and g("型式") != "土地":
        fl = floors_from_transcript(folder)
        if fl:
            d["地上層數"] = fl
            say(f"物件編輯器沒填樓層數，用謄本的：{fl} 層")
    rent = "租" in g("交易類型")
    if rent:                                    # 12-15 使用者：租件也要刊(先做住家整層：公寓、華廈、大樓、透天、別墅)
        if not g("型式"):
            say("FAIL:物件編輯器的「型式」還沒選，請先在物件編輯器選好型式（透天、大樓、公寓、華廈…）、存檔，再按刊登到 591。")
            return 1
        shop = g("用途") in RENT_SHOP_USES     # 12-22 使用者：透天店面也要刊(591 店面表單)
        if (g("型式") not in (RENT_SHOP_SHAPE if shop else RENT_SHAPE)) or (not shop and g("用途") not in RENT_POST_TYPES):
            say(f"FAIL:出租的「{g('型式')}{('・' + g('用途')) if g('用途') else ''}」591 表單不一樣，目前做住家整層出租"
                "（公寓、華廈、大樓、透天、別墅）和店面出租；辦公、土地、套房請自己到 591 刊")
            return 1
        city, area = a.city, a.area
        if not (city and area):
            say("FAIL:不知道這件的縣市、區")
            return 1
        kind = contract_kind(g("契約編號"))
        if kind is None:
            say(f"WARN:契約編號「{g('契約編號')}」認不出專任或一般，委託書請自己選")
        c = CDP(ensure_chrome())
        c.call("Page.enable")
        return main_rent(c, d, folder, photos, city, area, kind, shop)
    is_land = g("型式") == "土地"
    shape = SHAPE_MAP.get(g("型式"))
    if not g("型式"):
        # 12-09 使用者：跳出「型式「 」目前還不支援」看不懂 → 型式沒填就直接說沒填
        say("FAIL:物件編輯器的「型式」還沒選，請先在物件編輯器選好型式（透天、大樓、公寓、華廈、土地…）、存檔，再按刊登到 591。")
        return 1
    if not shape and not is_land:
        say(f"FAIL:型式「{g('型式')}」目前還不支援（先做透天、別墅、公寓、華廈、大樓、土地）")
        return 1
    city, area = a.city, a.area
    if not (city and area):
        say("FAIL:不知道這件的縣市、區")
        return 1
    kind = contract_kind(g("契約編號"))
    if kind is None:
        say(f"WARN:契約編號「{g('契約編號')}」認不出專任或一般，委託書請自己選")
    if is_land:
        if not (a.section and a.lot):
            say("FAIL:不知道這件的地段、地號")
            return 1
        c = CDP(ensure_chrome())
        c.call("Page.enable")
        return main_land(c, d, folder, a, kind)
    fp = find_floorplan(folder)
    if not fp:
        sv = sorted(glob.glob(os.path.join(folder, "0.謄本", "建物測量成果圖*.pdf")))
        if sv:
            try:
                fp = crop_floorplan(sv[0], os.path.join(folder, "4.其他相關", "591格局圖.png"))
                if fp:
                    say("格局圖：用建物測量成果圖裁出平面圖 → 4.其他相關\\591格局圖.png")
            except Exception as e:
                say(f"WARN:建物測量成果圖裁不出格局圖（{e}），格局圖先不放")
    com, how = landmap_community(folder, city)
    d["_社區"] = com or "無"
    if how == "查到":
        say(f"阿生地圖查到社區：{com}")
    elif how == "查無":
        say("阿生地圖查無社區 → 社區名稱填「無」")
    else:
        say("WARN:連不上阿生地圖，社區名稱先填「無」，有社區請自己改")
    say(f"開 591（照片 {len(photos)} 張）…")
    c = CDP(ensure_chrome())
    c.call("Page.enable")
    open_form(c, ("出售", "住家用", "住宅", shape))
    say("填寫中，請不要動那個 Chrome 視窗…")
    f = fill(c, d, photos, city, area, fp, kind)
    v = verify(c) or {}
    if not v.get("隱藏門號"):
        f.radio("出售地址", "隱藏門號")
        v = verify(c) or {}
    say(f"OK:地址 {v.get('地址', '')}｜隱藏門號 {'✓' if v.get('隱藏門號') else '✗'}｜售價 {v.get('售價', '')} 萬｜"
        f"{'專任' if v.get('專任') else ('一般' if v.get('一般') else '委託書未選')}｜照片 {v.get('照片', 0)} 張｜格局圖 {'有' if v.get('格局圖') else '無'}")
    if not v.get("隱藏門號"):
        say("WARN:隱藏門號沒勾到，請自己勾！")
    for m in f.miss:
        say(f"WARN:請自己補：{m}")
    for m in f.notes:
        say(f"WARN:{m}")
    banner(c, "✅ 填好了！請往下檢查，沒問題再自己按「保存資料，下一步」（阿生不會幫你送出）　點這條可關掉", done=True)
    for m in todo_lines(f, "住宅出售"):
        say(f"WARN:{m}")
    say("填好了：請在 Chrome 檢查，沒問題再自己按「保存資料，下一步」選套餐刊登")
    return 0


if __name__ == "__main__":
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    try:
        sys.exit(main(sys.argv[1:]))
    except Exception as e:
        say(f"FAIL:{e}")
        sys.exit(1)
