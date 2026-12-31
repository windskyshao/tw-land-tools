"""行銷簡報封面細節(12-18 使用者：封面很重要 → 半透明貼片、售/租章可換、遮擋照片的區域)。

- 大樓・商辦橫式封面的資訊卡：5 種貼片樣式(COVER_STYLES)。半透明一律合成進圖片(iPad/手機/LINE 預覽看起來一樣)。
- 售/租章：樣式、字體、大小可選(STAMP)。章畫成圖片放進簡報 → 用什麼字體都不會在 iPad 上被換掉。
- 遮擋區(MASKS)：照片上框起來的地方模糊/馬賽克/蓋色塊(門牌、車牌、路人…)。記在照片上(檔名)，
  封面、照片頁，所有版型用到這張照片都會遮。
簡報(marketing_deck.slide_cover)和第①步的小樣(cover_preview)用同一套畫法，做出來跟看到的一樣。
"""
import os

from PIL import Image, ImageDraw, ImageFilter, ImageFont, ImageOps

COVER_STYLES = {"A": ("同色半透明", "原本的樣子：資訊卡用照片同色系、半透明"),
                "B": ("毛玻璃", "卡片底下的照片變模糊再蓋淡色，最有質感"),
                "C": ("白色半透明", "明亮款，深藍字，長輩看得清楚"),
                "D": ("底部漸層", "不放卡片，照片下方漸漸變暗放白字"),
                "E": ("實色深藍", "不透明，字最清楚"),
                "F": ("公司套版", "照公司橫套版：左上照片、深藍標題條、右邊資料、右下大紅章、下方藍色公司帶")}
COMPANY = "F"                             # 大樓・商辦橫式的公司套版代號(土地、透天版另外是 E)

STAMP_STYLES = {"square": "圓角方塊", "circle": "圓形", "seal": "方形印章", "ring": "圓形印章",
                "ribbon": "斜角緞帶", "tag": "長條標籤"}
FONT_DIR = os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts")
STAMP_FONTS = {"msjh": ("微軟正黑體", "msjhbd.ttc", 0), "noto": ("思源黑體特粗", "NotoSansTC-VF.ttf", "Black"),
               "kai": ("標楷體", "kaiu.ttf", 0), "ming": ("細明體", "mingliu.ttc", 0)}
# (名稱, 紅底大小倍數, 字的比例倍數)。12-18 使用者：愈大的章，字佔的比例要愈多、紅底維持原來的大小
# (不然紅色佔愈多，像一大塊紅) → 紅底只長一點點，字放大比較多
STAMP_SIZES = {"S": ("小", 0.85, 0.92), "M": ("中", 1.0, 1.0), "L": ("大", 1.08, 1.17), "XL": ("特大", 1.15, 1.32)}
STAMP_DEFAULT = {"style": "square", "font": "msjh", "size": "M", "pos": None}    # pos＝[x, y] 佔頁面比例(拖過才有)
STAMP = dict(STAMP_DEFAULT)              # 這次用的(主程式從 行銷簡報設定.json 載入/存回)

MASK_MODES = {"blur": "模糊", "mosaic": "馬賽克", "bar": "色塊"}
MASKS = {}                               # 照片檔名(小寫) → [[x, y, w, h, 方式], …]，x~h 是佔照片寬高的比例

RED = (196, 39, 34)                      # 公司套板章紅(STAMP_RED)
NAVY = (30, 49, 126)                     # 富住通深藍(白卡上的字)
BAR = (30, 49, 126)

# 資訊卡位置(佔頁面寬高的比例；原本 slide_cover 的 0.6/3.55/7.8/3.3 吋)
CARD = (0.6 / 13.333, 3.55 / 7.5, 7.8 / 13.333, 3.3 / 7.5)
CARD_SIZES = {"S": ("小", 0.85), "M": ("中", 1.0), "L": ("大", 1.15)}
CARD_DEFAULT = {"x": None, "y": None, "size": "M"}     # x,y＝卡片左上角(佔頁面比例)；None＝原本的位置(左下)
CARD_POS = dict(CARD_DEFAULT)            # 12-18 第二次：資訊卡可以拖、九宮格吸附、大小三種
LOGO_BOX = (1 - 4.95 / 13.333, 0.4 / 7.5, 4.2 / 13.333, 0.96 / 7.5)       # 右上 LOGO 底(避開用)
AGENT_BOX = (0.55, 6.55 / 7.5, 0.42, 0.6 / 7.5)                          # 右下專案人員(避開用，約略)


def card_cfg(c=None):
    c = dict(CARD_DEFAULT, **(c if c is not None else CARD_POS))
    if c["size"] not in CARD_SIZES:
        c["size"] = "M"
    for k in ("x", "y"):
        try:
            c[k] = None if c[k] is None else float(c[k])
        except (TypeError, ValueError):
            c[k] = None
    return c


def card_rect(c=None):
    """資訊卡 (x, y, 寬, 高)，佔頁面比例；拖過的位置夾在頁面裡"""
    c = card_cfg(c)
    k = CARD_SIZES[c["size"]][1]
    w, h = CARD[2] * k, CARD[3] * k
    x = CARD[0] if c["x"] is None else c["x"]
    y = (CARD[1] + CARD[3] - h) if c["y"] is None else c["y"]          # 原本位置：底邊對齊原本的卡片
    return min(max(0.0, x), 1 - w), min(max(0.0, y), 1 - h), w, h


MARGIN = (0.045, 0.06)                   # 九宮格離頁邊的距離(佔寬、高)
TOP_ROW = 0.255                          # 九宮格最上面一排的上緣


def grid_spots(w, h):
    """卡片(寬 w、高 h)放在九宮格九個位置時的左上角"""
    xs = (MARGIN[0], (1 - w) / 2, 1 - w - MARGIN[0])
    # 最上面一排從 LOGO(到 0.18)、章(中號到 0.23)下面開始，不然右上壓到 LOGO、左上被章蓋住標題；下面留給專案人員
    ys = (TOP_ROW, max(TOP_ROW, (1 - h) / 2), 1 - h - MARGIN[1] - 0.04)
    return [(x, y) for y in ys for x in xs]


def snap(x, y, w, h, tol=0.035):
    """靠近九宮格的位置就吸過去"""
    best = min(grid_spots(w, h), key=lambda p: (p[0] - x) ** 2 + (p[1] - y) ** 2)
    if abs(best[0] - x) <= tol and abs(best[1] - y) <= tol * 16 / 9:
        return best
    return x, y


def _overlap(a, b):
    ox = max(0.0, min(a[0] + a[2], b[0] + b[2]) - max(a[0], b[0]))
    oy = max(0.0, min(a[1] + a[3], b[1] + b[3]) - max(a[1], b[1]))
    return ox * oy


def auto_spot(photo, size="M"):
    """✨ 自動找空的地方：九宮格九個位置裡，照片最「空」(線條少、顏色平)的那塊；避開 LOGO、章、專案人員"""
    from PIL import ImageStat
    k = CARD_SIZES.get(size, CARD_SIZES["M"])[1]
    w, h = CARD[2] * k, CARD[3] * k
    im = ImageOps.fit(photo.convert("L"), (320, 180), Image.BILINEAR, centering=FIT_CENTER)
    edges = im.filter(ImageFilter.FIND_EDGES)
    st_ = stamp_cfg()
    sp = st_["pos"] or list(STAMP_POS)
    stamp_box = (sp[0], sp[1], STAMP_SIDE * 1.3, STAMP_SIDE * 16 / 9 * 1.3)
    best, best_score = None, None
    for x, y in grid_spots(w, h):
        box = (int(x * 320), int(y * 180), int((x + w) * 320), int((y + h) * 180))
        e = ImageStat.Stat(edges.crop(box)).mean[0]
        v = ImageStat.Stat(im.crop(box)).stddev[0]
        a = w * h
        pen = sum(_overlap((x, y, w, h), b) / a for b in (LOGO_BOX, AGENT_BOX, stamp_box)) * 120
        score = e * 2 + v * 0.5 + pen
        if best_score is None or score < best_score:
            best, best_score = (round(x, 4), round(y, 4)), score
    return best
STAMP_POS = (0.6 / 13.333, 0.45 / 7.5)   # 章的左上角
STAMP_SIDE = 1.25 / 13.333               # 中號章的邊長(佔頁寬)


def stamp_cfg(st=None):
    st = dict(STAMP_DEFAULT, **(st if st is not None else STAMP))
    p = st.get("pos")
    st["pos"] = [min(0.95, max(0.0, float(p[0]))), min(0.95, max(0.0, float(p[1])))] if (
        isinstance(p, (list, tuple)) and len(p) == 2) else None
    if st["style"] not in STAMP_STYLES:
        st["style"] = "square"
    if st["font"] not in STAMP_FONTS:
        st["font"] = "msjh"
    if st["size"] not in STAMP_SIZES:
        st["size"] = "M"
    return st


def _font(key, size):
    _n, fn, var = STAMP_FONTS.get(key, STAMP_FONTS["msjh"])
    for path, v in ((os.path.join(FONT_DIR, fn), var), (os.path.join(FONT_DIR, "msjhbd.ttc"), 0)):
        try:
            if isinstance(v, str):
                f = ImageFont.truetype(path, size)
                try:
                    f.set_variation_by_name(v)
                except Exception:
                    pass
                return f
            return ImageFont.truetype(path, size, index=v)
        except Exception:
            continue
    return ImageFont.load_default()


def _ctext(d, cx, cy, s, f, fill):
    """字置中：照「真的畫出來的筆畫」置中。12-18 使用者：標楷體會偏 → 字型回報的框跟筆畫對不上
    (標楷體偏右下)，先畫在一張遮罩上找筆畫的範圍再對中心"""
    b = d.textbbox((0, 0), s, font=f)
    w, h = max(1, int(b[2] - min(0, b[0])) + 4), max(1, int(b[3] - min(0, b[1])) + 4)
    m = Image.new("L", (w, h), 0)
    ImageDraw.Draw(m).text((2 - min(0, b[0]), 2 - min(0, b[1])), s, font=f, fill=255)
    ink = m.getbbox()
    if not ink:
        d.text((cx - (b[0] + b[2]) / 2, cy - (b[1] + b[3]) / 2), s, font=f, fill=fill)
        return
    ox = 2 - min(0, b[0])
    oy = 2 - min(0, b[1])
    d.text((cx - (ink[0] + ink[2]) / 2 + ox, cy - (ink[1] + ink[3]) / 2 + oy), s, font=f, fill=fill)


def stamp_image(deal, side_px, st=None):
    """售/租章(RGBA 圖)。side_px＝中號章的邊長像素(大小倍數另外乘)。
    回傳 (圖, 放的位置：'stamp'＝左上留邊、'corner'＝貼頁面左上角)"""
    st = stamp_cfg(st)
    _n, k, g = STAMP_SIZES[st["size"]]
    txt = "租" if deal == "租" else "售"

    def fr(base, cap):
        """字佔多少(紅底的幾成)：標準比例 × 字的倍數，不超過框得住的上限"""
        return min(cap, base * g)
    S = max(16, int(side_px * k)) * 3              # 畫大一點再縮，邊緣比較細
    fk = st["font"]
    style = st["style"]
    if style == "ribbon":                          # 斜角緞帶：「出售」斜貼在左上角
        L = int(S * 1.7)
        im = Image.new("RGBA", (L, L), (0, 0, 0, 0))
        d = ImageDraw.Draw(im)
        a, w = int(L * 0.42), int(L * 0.3)
        d.polygon([(0, a), (a, 0), (a + w, 0), (0, a + w)], fill=RED)
        t = Image.new("RGBA", (int(L * 0.9), int(w * 0.9)), (0, 0, 0, 0))
        _ctext(ImageDraw.Draw(t), t.width / 2, t.height / 2, "出" + txt, _font(fk, int(w * fr(0.55, 0.78))), "white")
        t = t.rotate(45, expand=True, resample=Image.BICUBIC)
        c = (a + w / 2) / 2
        im.alpha_composite(t, (int(c - t.width / 2), int(c - t.height / 2)))
        return im.resize((L // 3, L // 3), Image.LANCZOS), "corner"
    if style == "tag":                             # 長條標籤「出售中」
        h = int(S * 0.6)
        f = _font(fk, int(h * fr(0.55, 0.78)))
        tw = ImageDraw.Draw(Image.new("RGB", (8, 8))).textbbox((0, 0), "出" + txt + "中", font=f)[2]
        im = Image.new("RGBA", (tw + h, h), (0, 0, 0, 0))
        d = ImageDraw.Draw(im)
        d.rounded_rectangle((0, 0, im.width - 1, h - 1), radius=h // 2, fill=RED)
        _ctext(d, im.width / 2, h / 2, "出" + txt + "中", f, "white")
        return im.resize((im.width // 3, h // 3), Image.LANCZOS), "stamp"
    im = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    d = ImageDraw.Draw(im)
    if style == "circle":
        d.ellipse((0, 0, S - 1, S - 1), fill=RED)
        _ctext(d, S / 2, S / 2, txt, _font(fk, int(S * fr(0.6, 0.8))), "white")
    elif style == "seal":
        d.rounded_rectangle((0, 0, S - 1, S - 1), radius=int(S * 0.06), fill=(255, 255, 255, 235), outline=RED,
                            width=int(S * 0.07))
        d.rounded_rectangle((S * 0.12, S * 0.12, S * 0.88, S * 0.88), radius=int(S * 0.04), outline=RED, width=int(S * 0.025))
        _ctext(d, S / 2, S / 2, txt, _font(fk, int(S * fr(0.5, 0.66))), RED)        # 內框 0.76 寬
        im = im.rotate(-8, resample=Image.BICUBIC, expand=True)
    elif style == "ring":
        d.ellipse((0, 0, S - 1, S - 1), fill=(255, 255, 255, 235), outline=RED, width=int(S * 0.08))
        d.ellipse((S * 0.13, S * 0.13, S * 0.87, S * 0.87), outline=RED, width=int(S * 0.025))
        _ctext(d, S / 2, S / 2, txt, _font(fk, int(S * fr(0.48, 0.62))), RED)
    else:                                          # 圓角方塊(原本的)
        d.rounded_rectangle((0, 0, S - 1, S - 1), radius=int(S * 0.12), fill=RED)
        _ctext(d, S / 2, S / 2, txt, _font(fk, int(S * fr(0.62, 0.84))), "white")
    return im.resize((im.width // 3, im.height // 3), Image.LANCZOS), "stamp"


# ---------------------------------------------------------------- 遮擋區
def masks_for(path):
    return MASKS.get(os.path.basename(path or "").lower()) or []


def apply_masks(im, path=None, masks=None):
    """照片(已轉正)上的遮擋區：模糊/馬賽克/色塊。masks 不給 → 依檔名找"""
    ms = masks if masks is not None else masks_for(path)
    if not ms:
        return im
    im = im.copy()
    W, H = im.size
    for m in ms:
        try:
            x, y, w, h = (float(v) for v in m[:4])
            mode = m[4] if len(m) > 4 else "blur"
        except Exception:
            continue
        box = (max(0, int(x * W)), max(0, int(y * H)), min(W, int((x + w) * W)), min(H, int((y + h) * H)))
        if box[2] - box[0] < 2 or box[3] - box[1] < 2:
            continue
        reg = im.crop(box)
        bw, bh = reg.size
        if mode == "bar":
            reg = Image.new(im.mode, reg.size, BAR)
        elif mode == "mosaic":
            n = max(6, max(bw, bh) // max(4, int(max(W, H) / 90)))          # 格子大小跟著照片大小
            reg = reg.resize((max(1, bw * 6 // n), max(1, bh * 6 // n)), Image.BILINEAR).resize((bw, bh), Image.NEAREST)
        else:
            r = max(6, int(max(W, H) / 60))
            reg = reg.filter(ImageFilter.GaussianBlur(r)).filter(ImageFilter.GaussianBlur(r))
        im.paste(reg, box[:2])
    return im


# ---------------------------------------------------------------- 資訊卡底圖
def _avg(im, frac, dark=0.45):
    W, H = im.size
    c = im.crop((int(W * frac[0]), int(H * frac[1]), int(W * frac[2]), int(H * frac[3]))).convert("RGB").resize((32, 32))
    px = list(c.getdata())
    k = 1 - dark
    return tuple(int(sum(p[i] for p in px) / len(px) * k) for i in range(3))


def compose_cover(photo, style, accent=(43, 87, 121), card=None):
    """照片(已裁成頁面比例)＋資訊卡貼片 → 合成一張圖(RGB)。資訊卡位置見 card_rect(card)"""
    style = style if style in COVER_STYLES else "A"
    im = photo.convert("RGB").copy()
    W, H = im.size
    fx, fy, fw, fh = card_rect(card)
    x, y, w, h = (int(fx * W), int(fy * H), int(fw * W), int(fh * H))
    rad = max(4, int(H * 0.012))
    if style == "D":                                   # 漸層：卡片在下半頁＝下方漸暗；拖到上半頁＝上方漸暗
        g = Image.new("L", (1, H))
        up = fy + fh / 2 < 0.5
        top, ramp = (int(H * 0.28), H * 0.32) if not up else (int(H * 0.72), H * 0.32)
        for yy in range(H):
            t = (yy - top) / ramp if not up else (top - yy) / ramp
            g.putpixel((0, yy), 0 if t <= 0 else int(225 * min(1.0, t) ** 0.85))
        dark = Image.new("RGB", (W, H), (8, 14, 24))
        im.paste(dark, (0, 0), g.resize((W, H)))
        return im
    mask = Image.new("L", (W, H), 0)
    ImageDraw.Draw(mask).rounded_rectangle((x, y, x + w, y + h), radius=rad, fill=255)
    if style == "B":                                   # 毛玻璃
        blur = im.filter(ImageFilter.GaussianBlur(max(8, W // 70)))
        tint = Image.blend(blur, Image.new("RGB", (W, H), _avg(im, (fx, fy, fx + fw, fy + fh), 0.55)), 0.45)
        im.paste(tint, (0, 0), mask)
        ImageDraw.Draw(im).rounded_rectangle((x, y, x + w, y + h), radius=rad, outline=(255, 255, 255),
                                             width=max(1, W // 900))
        return im
    if style == "C":
        col, a = (255, 255, 255), 0.84
    elif style == "E":
        col, a = accent, 1.0
    else:
        col, a = _avg(im, (fx, fy, fx + fw, fy + fh)), 0.62
    over = Image.new("RGB", (W, H), col)
    im.paste(Image.blend(im, over, a), (0, 0), mask)
    return im


def text_colors(style):
    """(標題/門牌字色, 是否放左邊金條)：白卡用深藍字，其他白字"""
    if style == "C":
        return NAVY, True
    return (255, 255, 255), style != "D"


# ---------------------------------------------------------------- 第①步小樣
def load_photo(photo_path, max_side=2400):
    """封面照片(轉正、縮到夠用的大小)；讀不到回 None"""
    try:
        src = Image.open(photo_path)
        src.draft("RGB", (max_side, max_side))
        im = ImageOps.exif_transpose(src).convert("RGB")
        im.thumbnail((max_side, max_side), Image.LANCZOS)
        return im
    except Exception:
        return None


FIT_CENTER = (0.5, 0.45)                 # 跟 prep_image 的 cover 裁法一樣(直的照片稍微偏上)


def fit_window(iw, ih, W, H):
    """照片(iw×ih)裁成 W×H 比例時，露出的那塊在照片上的 (x0, y0, 寬, 高)，像素"""
    if iw / ih > W / H:
        cw, ch = ih * W / H, ih
    else:
        cw, ch = iw, iw * H / W
    return (iw - cw) * FIT_CENTER[0], (ih - ch) * FIT_CENTER[1], cw, ch


def cover_preview(photo_path, style, f, accent_hex, w=320, h=180, st=None, masks=None, src=None, scale=2, card=None):
    """步驟①封面樣式的縮圖(PIL)：照片(含遮擋區)＋貼片＋字＋章，位置跟正式簡報一樣。
    src＝已經讀好的照片(編輯視窗一直重畫用，不用每次讀檔)"""
    if style == COMPANY:
        return company_preview_land(photo_path, f, w, h, st=st, masks=masks, src=src, scale=scale)
    acc = tuple(int(accent_hex[i:i + 2], 16) for i in (0, 2, 4)) if accent_hex else (43, 87, 121)
    W2, H2 = w * scale, h * scale
    im = src if src is not None else (load_photo(photo_path, max(W2, H2) * 2) if photo_path else None)
    if im is not None:
        try:
            im = apply_masks(im, photo_path, masks)
            im = ImageOps.fit(im, (W2, H2), Image.LANCZOS, centering=FIT_CENTER)
        except Exception:
            im = None
    if im is None:
        im = Image.new("RGB", (W2, H2), (74, 85, 104))
    bg = compose_cover(im, style, acc, card)
    d = ImageDraw.Draw(bg)
    fg, bar = text_colors(style)
    fx, fy, fw, fh = card_rect(card)
    x, y, cw, ch = fx * W2, fy * H2, fw * W2, fh * H2
    kk = fw / CARD[2]
    if bar:
        d.rectangle((x, y, x + max(2, W2 * 0.01), y + ch), fill=(212, 175, 55))
    tf = _font("msjh", max(10, int(H2 * 0.068 * kk)))
    d.text((x + W2 * 0.03, y + ch * 0.08), str(f.get("title") or f.get("short") or "")[:14], font=tf, fill=fg)
    d.text((x + W2 * 0.03 * kk, y + ch * 0.47), str(f.get("door") or "")[:22],
           font=_font("msjh", max(8, int(H2 * 0.04 * kk))), fill=fg)
    gx, gy, gw, gh = x + W2 * 0.03 * kk, y + ch * 0.68, W2 * 0.285 * kk, ch * 0.24
    d.rounded_rectangle((gx, gy, gx + gw, gy + gh), radius=4, fill=(212, 175, 55))
    price = f"{'月租' if f.get('deal') == '租' else '開價'} {f.get('price') or ''} {f.get('price_unit') or ''}".strip()
    _ctext(d, gx + gw / 2, gy + gh / 2, price[:12], _font("msjh", max(8, int(gh * 0.5))), "white")
    sim, where = stamp_image(f.get("deal"), int(STAMP_SIDE * W2), st)
    bg = bg.convert("RGBA")
    sp = stamp_cfg(st)["pos"] or STAMP_POS
    bg.alpha_composite(sim, (0, 0) if where == "corner" else (int(sp[0] * W2), int(sp[1] * H2)))
    bg = bg.convert("RGB")
    return bg if scale == 1 else bg.resize((w, h), Image.LANCZOS)


def put_stamp(M, s, x, y, side, deal, tmp, red=None, white=None, use_pos=False):
    """各版型封面左上的售/租章 → 依 STAMP 畫成圖片放上去(12-18 第二次：全部版型都套)。
    x, y, side 是原本章的位置、邊長(EMU，跟 M.box 一樣的座標)。
    use_pos＝拖過的位置(pos)也照用：只有大樓・商辦橫式(編輯視窗就是畫它)；其他版型版面不同，位置照原本。
    畫不成就用原本的紅方塊＋字"""
    try:
        side_real = M._X(side)
        px = max(60, int(side_real / 914400 * 300))
        im, where = stamp_image(deal, px)
        p = os.path.join(tmp, f"stamp_{len(os.listdir(tmp))}.png")
        im.save(p)
        w, h = int(side_real * im.width / px), int(side_real * im.height / px)
        if where == "corner":
            pic = s.shapes.add_picture(p, 0, 0, w, h)
        else:
            pos = stamp_cfg()["pos"] if use_pos else None
            if pos:
                pic = s.shapes.add_picture(p, int(pos[0] * M.REAL_W), int(pos[1] * M.REAL_H), w, h)
            else:
                pic = s.shapes.add_picture(p, M._X(x), M._Y(y), w, h)
        pic.name = "stamp"                  # 放名片 QR 時認得它(QR 放它左邊，不蓋住章)
        return True
    except Exception as e:
        try:
            M.log(f"（售/租章圖沒做成，用原本的：{e}）")
        except Exception:
            pass
    st_ = M.box(s, x, y, side, side, red or M.STAMP_RED)
    st_.adjustments[0] = 0.12
    M.text(s, x, y, side, side, deal, int(54 * side / M.Inches(1.05)), True, white or M.WHITE, M.PP_ALIGN.CENTER,
           M.MSO_ANCHOR.MIDDLE)
    return False


def load(st):
    """主程式：從 行銷簡報設定.json 帶回章、資訊卡位置、遮擋區"""
    STAMP.clear()
    STAMP.update(stamp_cfg(st.get("stamp") or {}))
    CARD_POS.clear()
    CARD_POS.update(card_cfg(st.get("cover_card") or {}))
    MASKS.clear()
    for k, v in (st.get("photo_masks") or {}).items():
        if isinstance(v, list) and v:
            MASKS[str(k).lower()] = [list(m) for m in v if isinstance(m, (list, tuple)) and len(m) >= 4]


# ---------------------------------------------------------------- 12-18 公司套版(橫式)：照公司橫套版.pptx 的位置比例
# 左上照片、照片下深藍圓角標題條＋地址、右邊資料一行行(售價紅)、右下大紅章、最下面藍色公司帶(白 LOGO＋專案人員)
CO_NAVY, CO_BAND, CO_RED, CO_INK = (0x1E, 0x31, 0x7E), (0x48, 0x7C, 0xAC), (0xC4, 0x27, 0x22), (0x22, 0x2B, 0x33)
CO_PHOTO = (0.0, 0.0, 0.465, 0.475)      # 照片(左, 上, 寬, 高)
CO_BAR = (0.037, 0.5, 0.404, 0.108)      # 標題條
CO_ADDR = (0.037, 0.625, 0.404, 0.07)    # 地址
CO_ROWS = (0.5, 0.07, 0.33, 0.105)       # 資料：左、第一行上緣、寬、每行高
CO_STAMP = (0.851, 0.64, 0.12)           # 章：左、上、邊長(佔寬)
CO_BAND_Y = 0.867                        # 公司帶上緣
CO_CODES = (0.443, 0.5, 0.055, 0.108)    # 12-31 開發人員員工編號：標題條右邊那一小格(跟直式一樣在標題條右邊)

CODE_GRAY = (0x2E, 0x36, 0x3D)       # 12-31 使用者：顏色再加重


def put_codes(M, s, x, y, w, h, codes=None, align="r", color=CODE_GRAY, big=16, small=13, per_line=2):
    """12-31 使用者：封面放開發人員(承辦人)的員工編號(像 C145)，分享給同事、過很久也找得回開發的人。
    一位一行大一點；兩三位字小一點、一行 per_line 個。沒有編號就不放"""
    from pptx.dml.color import RGBColor
    codes = list(M.DEV_CODES if codes is None else codes)[:3]
    if not codes:
        return None
    one = len(codes) == 1
    tb = M.text(s, x, y, w, h, M.codes_text(codes, 1 if one else per_line), big if one else small, True, RGBColor(*color),
                {"r": M.PP_ALIGN.RIGHT, "c": M.PP_ALIGN.CENTER}.get(align, M.PP_ALIGN.LEFT), M.MSO_ANCHOR.MIDDLE,
                spacing=1.0)
    tb.name = "dev_codes"
    return tb


def put_codes_pill(M, s, right, top, codes=None, size=14):
    """照片鋪滿的封面：右上角一塊半透明深色底＋白字員工編號(照片什麼顏色都看得清楚)。
    right＝底塊右緣、top＝上緣(設計座標，跟 M.box 一樣)。沒有編號就不放"""
    from pptx.util import Inches
    codes = list(M.DEV_CODES if codes is None else codes)[:3]
    if not codes:
        return None
    t = "・".join(codes)
    w = int(M._text_w(t, size) / (getattr(M, "SX", 1.0) or 1.0)) + Inches(0.36)
    h = Inches(0.42)
    bg = M.box(s, right - w, top, w, h, M.RGBColor(0x1A, 0x20, 0x26), alpha=0.6)
    bg.name = "dev_codes_bg"
    tb = M.text(s, right - w, top, w, h, t, size, True, M.WHITE, M.PP_ALIGN.CENTER, M.MSO_ANCHOR.MIDDLE, spacing=1.0)
    tb.name = "dev_codes"
    return tb


def _co_texts(f, phones, show_agents):
    import marketing_deck_portrait as P          # 直式封面那套「要列哪幾行」(大樓/土地/工業各自的欄位)
    T = P.cover_texts(f, phones or {}, show_agents)
    addr = f.get("door") or ""
    if P.is_land(f) or f.get("tpl") == "factory":
        addr = P.short_lots(f.get("lots")) or addr
    rows = [r for r in T["rows"] if r[0] not in ("地址", "坐落")][:5]
    return T, rows, addr


def company_cover_land(M, s, f, cover, phones, show_agents, tmp):
    """公司套版橫式封面(大樓・商辦、土地、透天・店面都用這個)。座標用設計單位(M.SW×M.SH)"""
    from pptx.util import Inches
    from pptx.dml.color import RGBColor
    W, H = M.SW, M.SH
    rgb = lambda c: RGBColor(*c)
    T, rows, addr = _co_texts(f, phones, show_agents)
    M.box(s, 0, 0, W, H, M.WHITE, radius=False)
    px, py, pw, ph = CO_PHOTO
    if cover:
        M.picture(s, cover["path"], 0, 0, int(W * pw), int(H * ph), tmp)
    else:
        M.box(s, 0, 0, int(W * pw), int(H * ph), M.SKY_DK, radius=False)
    bx, by, bw, bh = (int(W * CO_BAR[0]), int(H * CO_BAR[1]), int(W * CO_BAR[2]), int(H * CO_BAR[3]))
    bar = M.box(s, bx, by, bw, bh, rgb(CO_NAVY))
    bar.adjustments[0] = 0.2
    title = str(f.get("title") or "")
    M.text(s, bx + Inches(0.15), by, bw - Inches(0.3), bh, title, 26 if len(title) <= 12 else 21, True, M.WHITE,
           M.PP_ALIGN.CENTER, M.MSO_ANCHOR.MIDDLE, spacing=1.0)
    M.text(s, int(W * CO_ADDR[0]), int(H * CO_ADDR[1]), int(W * CO_ADDR[2]), int(H * CO_ADDR[3]), addr, 16, True,
           rgb(CO_INK), anchor=M.MSO_ANCHOR.MIDDLE)
    rx, ry, rw, rh = int(W * CO_ROWS[0]), int(H * CO_ROWS[1]), int(W * CO_ROWS[2]), int(H * CO_ROWS[3])
    items = [(k, str(v), hot, 24) for k, v, hot in rows]          # 照公司套版：字大(右邊整欄給資料)
    if T["price"]:
        items.append((T["price_label"], T["price"], True, 30))
    for k, v, hot, size in items:
        while size > 14 and M._text_w(f"{k}：{v}", size) > M._X(rw) - Inches(0.15):    # 長的(分區名)縮小放一行
            size -= 1
        tb = M.text(s, rx, ry, rw, rh, f"{k}：", size, True, rgb(CO_RED) if hot else rgb(CO_INK), anchor=M.MSO_ANCHOR.MIDDLE)
        r = tb.text_frame.paragraphs[0].add_run()
        r.text = v
        M._font(r, size, size > 24, rgb(CO_RED) if hot else rgb(CO_INK))
        ry += rh
    side = int(W * CO_STAMP[2])
    put_stamp(M, s, int(W * CO_STAMP[0]), int(H * CO_STAMP[1]), side, f.get("deal") or "售", tmp)
    fy = int(H * CO_BAND_Y)
    M.box(s, 0, fy, W, H - fy, rgb(CO_BAND), radius=False)
    logo = M.asset(M.ASSET_LOGO)
    if logo:
        iw, ih = Image.open(logo).size
        lh = int((H - fy) * 0.5)
        s.shapes.add_picture(logo, M._X(Inches(0.35)), M._Y(fy + (H - fy - lh) // 2), int(M._Y(lh) * iw / ih), M._Y(lh))
    if T["agents"]:
        M.text(s, int(W * 0.45), fy, int(W * 0.52), H - fy, "　".join(T["agents"][:3]), 14, True, M.WHITE,
               M.PP_ALIGN.RIGHT, M.MSO_ANCHOR.MIDDLE)
    cx, cy, cw, ch = CO_CODES
    put_codes(M, s, int(W * cx), int(H * cy), int(W * cw), int(H * ch), align="c", small=12, per_line=1)
    return s


def company_preview_land(photo_path, f, w=320, h=180, st=None, masks=None, src=None, scale=2):
    """公司套版橫式的小樣(PIL)"""
    W2, H2 = w * scale, h * scale
    bg = Image.new("RGB", (W2, H2), "white")
    im = src if src is not None else (load_photo(photo_path, max(W2, H2) * 2) if photo_path else None)
    pw, ph = int(W2 * CO_PHOTO[2]), int(H2 * CO_PHOTO[3])
    if im is not None:
        try:
            bg.paste(ImageOps.fit(apply_masks(im, photo_path, masks), (pw, ph), Image.LANCZOS, centering=FIT_CENTER), (0, 0))
        except Exception:
            im = None
    if im is None:
        bg.paste(Image.new("RGB", (pw, ph), (74, 85, 104)), (0, 0))
    d = ImageDraw.Draw(bg)
    T, rows, addr = _co_texts(f, {}, True)
    x0, y0 = W2 * CO_BAR[0], H2 * CO_BAR[1]
    d.rounded_rectangle((x0, y0, x0 + W2 * CO_BAR[2], y0 + H2 * CO_BAR[3]), radius=int(H2 * 0.02), fill=CO_NAVY)
    _ctext(d, x0 + W2 * CO_BAR[2] / 2, y0 + H2 * CO_BAR[3] / 2, str(f.get("title") or "")[:13],
           _font("msjh", max(8, int(H2 * 0.045))), "white")
    d.text((W2 * CO_ADDR[0], H2 * CO_ADDR[1] + H2 * 0.015), addr[:20], font=_font("msjh", max(7, int(H2 * 0.03))), fill=CO_INK)
    y = H2 * CO_ROWS[1]
    for k, v, hot in rows:
        d.text((W2 * CO_ROWS[0], y + H2 * 0.03), f"{k}：{v}"[:16], font=_font("msjh", max(7, int(H2 * 0.036))),
               fill=CO_RED if hot else CO_INK)
        y += H2 * CO_ROWS[3]
    if T["price"]:
        d.text((W2 * CO_ROWS[0], y + H2 * 0.02), f"{T['price_label']}：{T['price']}"[:14],
               font=_font("msjh", max(8, int(H2 * 0.05))), fill=CO_RED)
    d.rectangle((0, H2 * CO_BAND_Y, W2, H2), fill=CO_BAND)
    sim, where = stamp_image(f.get("deal"), int(W2 * CO_STAMP[2]), st)
    bg = bg.convert("RGBA")
    bg.alpha_composite(sim, (0, 0) if where == "corner" else (int(W2 * CO_STAMP[0]), int(H2 * CO_STAMP[1])))
    bg = bg.convert("RGB")
    return bg if scale == 1 else bg.resize((w, h), Image.LANCZOS)
