"""行銷簡報「A4 直式」：直式照片多的物件(透天、店面)用，印成 A4 直式 DM。
12-02 依公司 FB 社團同事 PO 的直式 DM 重新排版(使用者：「去看同事們 PO 的案件，直式是如何排版的」)：
- 富住通原色＝「米黃卡片」：米黃外框＋白色圓角卡片，左下公司 LOGO、右下大大的藍色頁名(物件介紹、地籍圖、現狀相片…)
  其它色系維持原本的頁首色帶(公版外框)。
- 封面三款(步驟①選；選 A4 直式時「選擇封面樣式」換成這三款)：
  A 同事常用款：上照片、藍色大標題、資料一行一行(重點紅字)、右下大紅「售／租」
  B 上照片下資訊：原本的直式封面
  C 滿版照片：照片撐滿整頁，下方深色資訊卡(合成進圖片，iPad/手機預覽不漏圖)
- 照片頁：跟橫式一樣依照片直橫比例智慧排版；兩張橫式上下疊滿一頁(以前一張橫式一頁、上下一大片空白)，放不滿鋪模糊背景。
- 地籍圖、分區證明、成果圖、格局圖：圖依實際比例放到最大，資料欄接在圖下面(以前固定高度，下半頁空白)。
共用 marketing_deck 的畫圖工具(M＝marketing_deck 模組)；進來時把 M 的頁面座標改成直式實際尺寸(SX=SY=1)。"""
import os
import re
import glob

COVER_STYLES = {"A": ("同事常用款", "上照片、藍色大標題、資料一行行，右下大紅售/租"),
                "B": ("上照片下資訊", "原本的直式封面，開價金色牌"),
                "C": ("滿版照片", "照片撐滿整頁，下方深色資訊卡"),
                "D": ("公司套版", "照公司直套版：照片滿上半頁、深藍標題條、右下大紅售/租、下方藍色公司帶")}
BAND = "487CAC"           # 12-18 公司套版：下方公司帶的藍(直套版.pptx 取色)

CREAM = "F2EADB"          # 米黃外框(同事 DM 的底色)
NAVY = "1E3F8F"           # 頁名、大標題的藍
RED = "C42722"            # 重點紅字、售/租(公司套板章紅)
SHADOW = "DCD0BA"         # 卡片陰影


def _rgb(M, h):
    return M.RGBColor.from_string(h)


def cover_texts(f, phones, show_agents):
    """封面要列的資料(縮圖、正式簡報共用)：[(標籤, 值, 紅字)]"""
    rent = f.get("deal") == "租"
    area = f"{f['area']} 坪" if str(f.get("area", "")).strip() else ""
    land = f"{f['land']} 坪" if str(f.get("land", "")).strip() and not _zero(f.get("land")) else ""
    if f.get("tpl") == "factory":      # 12-16 工業版直式：坐落、地坪、建坪(廠房才有)、分區、建蔽容積、臨路
        rows = [("坐落", short_lots(f.get("lots")) or f.get("door") or "", False), ("地坪", land, True),
                ("建坪", area if not _zero(f.get("area")) else "", True),
                ("分區", f.get("zone") or "", False), ("建蔽／容積", f.get("bcr_far") or "", False),
                ("臨路", f.get("road_w") or "", False)]
    elif is_land(f):                   # 12-15 土地版直式：沒有建坪樓層格局，列坐落、地坪、分區、建蔽容積、臨路
        rows = [("坐落", short_lots(f.get("lots")) or f.get("door") or "", False), ("地坪", land, True),
                ("分區", f.get("zone") or "", False), ("建蔽／容積", f.get("bcr_far") or "", False),
                ("臨路", f.get("road_w") or "", False)]
    else:
        rows = [("地址", f.get("door") or "", False), ("建坪", area, True), ("地坪", land, False),
                ("樓層", f.get("floor") or "", False), ("分區", f.get("zone") or "", False),
                ("格局", f.get("layout") or "", False)]
    rows = [r for r in rows if str(r[1]).strip()][:5]
    price = ""
    if str(f.get("price", "")).strip():
        price = f"{f['price']} {f.get('price_unit') or ''}".strip()
    agents = [f"{nm} {phones.get(nm, '')}".strip() for nm in (f.get("agents") or [])[:3]] if show_agents else []
    return {"rows": rows, "price_label": "租金" if rent else "售價", "price": price, "agents": agents}


def short_lots(lots):
    """封面一行放不下好幾筆地號(會換行壓到下一行)：「OO段1-2.1-3.5地號」→「OO段1-2等3筆地號」"""
    s = str(lots or "").strip()
    m = re.match(r"^(.*?)(\d+(?:-\d+)?)((?:[.、,，]\d+(?:-\d+)?)+)(地號)?$", s)
    if not m or len(s) <= 20:
        return s
    n = 1 + len(re.findall(r"[.、,，]", m.group(3)))
    return f"{m.group(1)}{m.group(2)}等{n}筆地號"


def is_land(f):
    """土地版：版型是土地/農地；挑版面畫面的縮圖沒帶版型 → 沒有建坪就當土地"""
    tp = f.get("tpl")
    if tp:
        return tp in ("land", "farm")
    return not str(f.get("area", "")).strip() or _zero(f.get("area"))


def _zero(v):
    try:
        return float(str(v).replace(",", "")) == 0
    except Exception:
        return False


def _cover_company(M, s, f, T, cover, tmp, W, H):
    """公司套版封面(直套版.pptx 的位置比例)"""
    from pptx.util import Inches
    import marketing_deck_cover as MC
    navy, red, band = _rgb(M, NAVY_CO), _rgb(M, RED), _rgb(M, BAND)
    ph = int(H * 0.497)
    if cover:
        M.picture(s, cover["path"], 0, 0, W, ph, tmp)
    else:
        M.box(s, 0, 0, W, ph, M.SKY_DK, radius=False)
    bx, by, bw, bh = int(W * 0.17), int(H * 0.453), int(W * 0.66), int(H * 0.088)
    bar = M.box(s, bx, by, bw, bh, navy)
    bar.adjustments[0] = 0.18
    title = str(f.get("title") or "")
    M.text(s, bx + Inches(0.15), by, bw - Inches(0.3), bh, title, 30 if len(title) <= 10 else 24, True, M.WHITE,
           M.PP_ALIGN.CENTER, M.MSO_ANCHOR.MIDDLE, spacing=1.0)
    L = int(W * 0.06)
    y = int(H * 0.565)
    rh = int(H * 0.043)
    rw = int(W * 0.56) - L                          # 右邊留給名片 QR、大紅章
    for k, v, hot in T["rows"]:
        _kv(M, s, L, y, rw, rh, k, v, 18, M.INK if not hot else red, red if hot else M.INK)
        y += rh
    if T["price"]:
        _kv(M, s, L, y + int(rh * 0.15), rw, int(rh * 1.3), T["price_label"], T["price"], 26, red, red)
    MC.put_stamp(M, s, int(W * 0.77), int(H * 0.751), int(W * 0.188), f["deal"], tmp)
    # 12-31 使用者圈的位置：標題條右邊、照片下緣 → 開發人員員工編號
    MC.put_codes(M, s, int(W * 0.835), ph, int(W * 0.15), by + bh - ph, align="c")
    fy = int(H * 0.908)
    M.box(s, 0, fy, W, H - fy, band, radius=False)
    logo = M.asset(M.ASSET_LOGO)                       # 白字 LOGO
    if logo:
        from PIL import Image
        iw, ih = Image.open(logo).size
        lh = int((H - fy) * 0.5)
        s.shapes.add_picture(logo, L, fy + (H - fy - lh) // 2, int(lh * iw / ih), lh)
    if T["agents"]:
        M.text(s, int(W * 0.45), fy, int(W * 0.5), H - fy, chr(10).join(T["agents"][:2]), 13, True, M.WHITE,
               M.PP_ALIGN.RIGHT, M.MSO_ANCHOR.MIDDLE, spacing=1.0)


NAVY_CO = "1E317E"        # 公司套版標題條的深藍(富住通深藍)


def cover_preview(photo_path, style, f, accent_hex=None, w=180, h=254):
    """步驟①封面樣式的直式縮圖(PIL)：用這個案件的封面照片，位置跟正式簡報一樣"""
    from PIL import Image, ImageDraw, ImageFont, ImageOps
    W2, H2 = w * 2, h * 2
    im = None
    if photo_path:
        try:
            src = Image.open(photo_path)
            src.draft("RGB", (W2, H2))
            im = ImageOps.exif_transpose(src).convert("RGB")
            import marketing_deck_cover as MC                   # 12-18 遮擋區也畫進小樣
            im = MC.apply_masks(im, photo_path)
        except Exception:
            im = None
    try:
        font = lambda sz: ImageFont.truetype("C:/Windows/Fonts/msjhbd.ttc", max(8, int(sz)))
        font(10)
    except Exception:
        font = lambda sz: ImageFont.load_default()
    try:
        kai = lambda sz: ImageFont.truetype("C:/Windows/Fonts/kaiu.ttf", max(8, int(sz)))
        kai(10)
    except Exception:
        kai = font
    hx = lambda s: tuple(int(s[i:i + 2], 16) for i in (0, 2, 4))
    navy, red, ink = hx(NAVY), hx(RED), (56, 70, 79)
    T = cover_texts(dict(f, agents=f.get("agents") or ["經紀人"]), {}, True)
    deal = "租" if f.get("deal") == "租" else "售"
    title = str(f.get("title") or "")[:12]
    u = W2 / 8.27                                   # 每吋幾像素
    if style == "A":
        bg = Image.new("RGB", (W2, H2), hx(CREAM))
        dr = ImageDraw.Draw(bg)
        m = 0.28 * u
        dr.rounded_rectangle((m + 4, m + 4, W2 - m + 4, H2 - m + 4), radius=int(u * .15), fill=hx(SHADOW))
        dr.rounded_rectangle((m, m, W2 - m, H2 - m), radius=int(u * .15), fill="white")
        L, ph = 0.58 * u, 5.6 * u
        pw = W2 - 2 * L
        if im is not None:
            bg.paste(ImageOps.fit(im, (int(pw), int(ph)), Image.LANCZOS), (int(L), int(0.6 * u)))
        else:
            dr.rectangle((L, 0.6 * u, L + pw, 0.6 * u + ph), fill=(74, 85, 104))
        y = 0.6 * u + ph + 0.3 * u
        dr.text((L, y), title, font=font(0.42 * u), fill=navy)
        y += 0.85 * u
        for k, v, hot in T["rows"]:
            dr.text((L, y), f"{k}：", font=font(0.2 * u), fill=navy)
            dr.text((L + 0.75 * u, y), str(v)[:16], font=font(0.2 * u), fill=red if hot else ink)
            y += 0.42 * u
        if T["price"]:
            dr.text((L, y + 0.05 * u), f"{T['price_label']}：{T['price']}", font=font(0.32 * u), fill=red)
        dr.text((W2 - L, H2 - 1.2 * u), deal, font=kai(1.9 * u), fill=red, anchor="rs")
        dr.rectangle((L, H2 - 0.95 * u, L + 2.3 * u, H2 - 0.6 * u), fill=navy)
    elif style == "B":
        bg = Image.new("RGB", (W2, H2), "white")
        ph = int(7.3 * u)
        if im is not None:
            bg.paste(ImageOps.fit(im, (W2, ph), Image.LANCZOS), (0, 0))
        dr = ImageDraw.Draw(bg)
        dr.rectangle((0, ph, W2, ph + 0.09 * u), fill=navy)
        L = 0.45 * u
        dr.text((L, ph + 0.3 * u), title, font=font(0.36 * u), fill=ink)
        dr.text((L, ph + 0.95 * u), str(f.get("door") or "")[:18], font=font(0.2 * u), fill=navy)
        dr.rounded_rectangle((L, ph + 1.4 * u, L + 4.0 * u, ph + 2.3 * u), radius=int(u * .1), fill=(200, 160, 70))
        dr.text((L + 2.0 * u, ph + 1.85 * u), T["price"][:10], font=font(0.36 * u), fill="white", anchor="mm")
        dr.rounded_rectangle((0.4 * u, 0.4 * u, 1.45 * u, 1.45 * u), radius=int(u * .12), fill=red)
        dr.text((0.925 * u, 0.925 * u), deal, font=font(0.7 * u), fill="white", anchor="mm")
    elif style == "D":                               # 公司套版
        bg = Image.new("RGB", (W2, H2), "white")
        ph = int(H2 * 0.497)
        if im is not None:
            bg.paste(ImageOps.fit(im, (W2, ph), Image.LANCZOS), (0, 0))
        else:
            bg.paste(Image.new("RGB", (W2, ph), (74, 85, 104)), (0, 0))
        dr = ImageDraw.Draw(bg)
        dr.rounded_rectangle((W2 * .17, H2 * .453, W2 * .83, H2 * .541), radius=int(u * .15), fill=hx(NAVY_CO))
        dr.text((W2 / 2, H2 * .497), title, font=font(0.34 * u), fill="white", anchor="mm")
        y, L = H2 * .565, W2 * .06
        for k, v, hot in T["rows"]:
            dr.text((L, y), f"{k}：", font=font(0.2 * u), fill=ink if not hot else red)
            dr.text((L + 0.75 * u, y), str(v)[:16], font=font(0.2 * u), fill=red if hot else ink)
            y += H2 * .043
        if T["price"]:
            dr.text((L, y + 0.05 * u), f"{T['price_label']}：{T['price']}", font=font(0.3 * u), fill=red)
        dr.rectangle((0, H2 * .908, W2, H2), fill=hx(BAND))
        try:
            import marketing_deck_cover as MC
            sim, _w = MC.stamp_image(deal, int(W2 * .188))
            bg = bg.convert("RGBA")
            bg.alpha_composite(sim, (int(W2 * .77), int(H2 * .751)))
            bg = bg.convert("RGB")
        except Exception:
            pass
    else:
        bg = cover_full_photo(im, W2, H2)
        dr = ImageDraw.Draw(bg)
        L = 0.58 * u
        y = H2 - 3.75 * u
        dr.text((L + 0.25 * u, y), title, font=font(0.42 * u), fill="white")
        dr.text((L + 0.25 * u, y + 0.75 * u), str(f.get("door") or "")[:18], font=font(0.2 * u), fill=(230, 236, 245))
        dr.text((L + 0.25 * u, y + 1.2 * u), f"{T['price_label']} {T['price']}"[:14], font=font(0.38 * u), fill=(240, 200, 100))
        dr.rounded_rectangle((0.45 * u, 0.45 * u, 1.5 * u, 1.5 * u), radius=int(u * .12), fill=red)
        dr.text((0.975 * u, 0.975 * u), deal, font=font(0.7 * u), fill="white", anchor="mm")
    return bg.resize((w, h), Image.LANCZOS)


def cover_full_photo(im, w, h):
    """C 滿版照片的底圖：照片撐滿＋下方深色圓角資訊卡(半透明合成進圖片)"""
    from PIL import Image, ImageDraw, ImageOps
    if im is None:
        base = Image.new("RGB", (w, h), (43, 63, 100))
    else:
        base = ImageOps.fit(im, (w, h), Image.LANCZOS).convert("RGB")
    u = w / 8.27
    over = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    dr = ImageDraw.Draw(over)
    for i in range(int(2.2 * u)):                   # 上緣淡淡壓暗(售章、LOGO 看得清楚)
        a = int(110 * (1 - i / (2.2 * u)))
        dr.line((0, i, w, i), fill=(10, 20, 40, a))
    dr.rounded_rectangle((0.45 * u, h - 4.1 * u, w - 0.45 * u, h - 0.45 * u), radius=int(0.18 * u), fill=(16, 32, 64, 190))
    base = base.convert("RGBA")
    base.alpha_composite(over)
    return base.convert("RGB")


def _logo_h(M, tmp):
    """彩色橫式 LOGO(白卡片上用)：直式 LOGO 的「富」字圖 + 右邊公司名(公版橫式 LOGO 是白字，放白底看不到)"""
    from PIL import Image
    out = os.path.join(tmp, "logo_h_color.png")
    if os.path.exists(out):
        return out
    src = M.asset(M.ASSET_LOGO_V)
    if not src:
        return None
    try:
        im = Image.open(src).convert("RGBA")
        a = im.split()[3]
        w, h = im.size
        rows = [max(a.crop((0, y, w, y + 1)).getdata()) > 20 for y in range(h)]
        gaps, y = [], 0                              # 找最大的一段透明列＝圖案和公司名中間
        while y < h:
            if not rows[y]:
                y0 = y
                while y < h and not rows[y]:
                    y += 1
                if y0 > 0 and y < h:
                    gaps.append((y - y0, y0, y))
            y += 1
        if not gaps:
            return None
        _, g0, g1 = max(gaps)
        icon = im.crop((0, 0, w, g0))
        icon = icon.crop(icon.getbbox())
        name = im.crop((0, g1, w, h))
        name = name.crop(name.getbbox())
        ih = 400
        icon = icon.resize((int(icon.width * ih / icon.height), ih), Image.LANCZOS)
        nh = int(ih * 0.62)
        name = name.resize((int(name.width * nh / name.height), nh), Image.LANCZOS)
        gap = int(ih * 0.12)
        canvas = Image.new("RGBA", (icon.width + gap + name.width, ih), (0, 0, 0, 0))
        canvas.alpha_composite(icon, (0, 0))
        canvas.alpha_composite(name, (icon.width + gap, (ih - nh) // 2))
        canvas.save(out)
        return out
    except Exception:
        return None


def _face(tb, name):
    """文字框改字型(例：標楷體的大「售」字)"""
    from pptx.oxml.ns import qn
    for p in tb.text_frame.paragraphs:
        for r in p.runs:
            r.font.name = name
            rpr = r._r.get_or_add_rPr()
            for tag in ("a:latin", "a:ea", "a:cs"):
                el = rpr.find(qn(tag))
                if el is not None:
                    el.set("typeface", name)


def _kv(M, s, x, y, w, h, k, v, size, kc, vc):
    """「標籤：值」一行(標籤藍、值黑或紅)"""
    tb = M.text(s, x, y, w, h, f"{k}：", size, True, kc, anchor=M.MSO_ANCHOR.MIDDLE)
    r = tb.text_frame.paragraphs[0].add_run()
    r.text = str(v)
    M._font(r, size, True, vc)
    return tb


def build(M, case_dir, base_dir, d, exp, chosen, out_path, f, show_agents=True, back_cover=True, sel=None, template="building"):
    from pptx.util import Inches
    from PIL import Image
    # ---- 直式頁面座標：設計單位＝實際吋 ----
    M.SW, M.SH = M.REAL_W, M.REAL_H
    M.SX = M.SY = 1.0
    M.FOOTER_Y = M.SH - Inches(0.27)
    W, H = M.SW, M.SH
    card = M.THEME == "fzt"               # 富住通原色 → 同事 DM 的米黃卡片；其它色系 → 頁首色帶
    MG = Inches(0.28)                     # 卡片外的米黃邊
    FOOT = Inches(0.9)                    # 卡片底部：LOGO＋頁名
    if card:
        L, R = MG + Inches(0.3), W - MG - Inches(0.3)
        TOP = MG + Inches(0.32)
        BOT = H - MG - FOOT - Inches(0.05)
    else:
        L, R = Inches(0.45), W - Inches(0.45)
        TOP = Inches(1.15)                # 頁首(公版外框 1 吋)下面
        BOT = M.FOOTER_Y - Inches(0.12)
    CW = R - L
    tmp = M.tempfile.mkdtemp(prefix="deck_")
    deck = M.Deck(f, tmp)                 # 會依直式尺寸重組富住通外框
    navy, red, cream = _rgb(M, NAVY), _rgb(M, RED), _rgb(M, CREAM)
    logo_c = _logo_h(M, tmp) if card else None

    def card_bg(s):
        M.box(s, 0, 0, W, H, cream, radius=False)
        sh = M.box(s, MG + Inches(0.05), MG + Inches(0.06), W - 2 * MG, H - 2 * MG, _rgb(M, SHADOW))
        sh.adjustments[0] = 0.025
        c = M.box(s, MG, MG, W - 2 * MG, H - 2 * MG, M.WHITE)
        c.adjustments[0] = 0.025

    def foot_logo(s):
        if logo_c:
            iw, ih = Image.open(logo_c).size
            lh = Inches(0.46)
            s.shapes.add_picture(logo_c, L, H - MG - FOOT + (FOOT - lh) // 2, int(lh * iw / ih), lh)

    def new(title=None):
        s = deck.prs.slides.add_slide(deck.blank)
        deck.n += 1
        deck.titles.append(title or "")      # 12-17 整份預覽：每頁叫什麼(拿來配「換照片／換資料／拿掉這頁」)
        bg = s.background.fill
        bg.solid()
        bg.fore_color.rgb = M.BG
        if title and card:
            card_bg(s)
            foot_logo(s)
            M.text(s, L + Inches(3.2), H - MG - FOOT, R - L - Inches(3.2), FOOT, title, 30 if len(title) <= 7 else 24, True,
                   navy, M.PP_ALIGN.RIGHT, M.MSO_ANCHOR.MIDDLE)
            M.text(s, W - MG - Inches(0.75), H - MG - Inches(0.3), Inches(0.6), Inches(0.26), str(deck.n), 9, False,
                   M.INK, M.PP_ALIGN.RIGHT, M.MSO_ANCHOR.MIDDLE)
        elif title:
            if deck.frame:
                s.shapes.add_picture(deck.frame, 0, 0, M.REAL_W, M.REAL_H)
            else:
                M.box(s, 0, 0, W, Inches(1.0), M.SKY, radius=False)
            M.text(s, Inches(0.4), Inches(0.12), Inches(4.3), Inches(0.76), title, 26, True, M.WHITE, anchor=M.MSO_ANCHOR.MIDDLE)
            M.text(s, W - Inches(1.3), M.FOOTER_Y, Inches(1.0), H - M.FOOTER_Y, str(deck.n), 10, True, M.WHITE,
                   M.PP_ALIGN.RIGHT, M.MSO_ANCHOR.MIDDLE)
        return s
    deck.new = new

    def figure(s, png, top, bottom, pad=Inches(0.08)):
        """圖依實際比例放到最大(寬 CW、高到 bottom)，外框貼著圖(不留一圈空白)；回傳圖框底部 y"""
        try:
            iw, ih = Image.open(png).size
        except Exception:
            iw, ih = 1, 1
        k = min((CW - 2 * pad) / iw, (bottom - top - 2 * pad) / ih)
        dw, dh = int(iw * k), int(ih * k)
        bx = L + (CW - dw - 2 * pad) // 2
        M.box(s, bx, top, dw + 2 * pad, dh + 2 * pad, M.WHITE, M.LINE)
        M.picture(s, png, bx + pad, top + pad, dw, dh, tmp, mode="contain", lossless=True)
        return top + dh + 2 * pad

    def fig_rows(s, png, rows, source):
        """一頁一張圖＋下面資料欄＋最下面資料來源：圖盡量大，整組在版面上下置中"""
        half = (len(rows) + 1) // 2
        rh = Inches(0.56)
        rows_h = (half * rh + Inches(0.2)) if rows else 0
        src_y = BOT - Inches(0.3)
        avail = src_y - Inches(0.1) - TOP
        try:
            iw, ih = Image.open(png).size
        except Exception:
            iw, ih = 1, 1
        fh = min((CW - Inches(0.16)) * ih / iw, avail - rows_h - Inches(0.16)) + Inches(0.16)
        top = TOP + max(0, int((avail - fh - rows_h) // 2))
        if rows and M.data_swap(deck.titles[-1] if deck.titles else ""):
            # 12-17 使用者：資料頁版面可以選 → 「對調」＝資料欄在上、圖在下
            _grid_rows(M, s, rows, L, top, CW, top + half * rh)
            figure(s, png, top + half * rh + Inches(0.2), top + half * rh + Inches(0.2) + int(fh))
        else:
            yb = figure(s, png, top, top + int(fh))
            if rows:
                _grid_rows(M, s, rows, L, yb + Inches(0.2), CW, yb + Inches(0.2) + half * rh)
        M.text(s, L, src_y, CW, Inches(0.28), source, 10, False, M.INK)

    roots = [r for r in (case_dir, exp) if r]
    by = {c: M.ordered([p for p in chosen if p["cat"] == c]) for c in M.CATS}
    f["tpl"] = template
    land = template in ("land", "farm")       # 12-15 使用者：土地版也要 A4 直式
    farm = land and (template == "farm" or M.is_farm(d))
    ind = template == "factory"               # 12-16 使用者：工業版也要 A4 直式
    import marketing_deck_factory as mf
    if land or ind:
        cover = (by["封面"] or by["空拍"] or by["基地現況"] or by[M.EXT_CAT] or by[M.STREET_CAT] or [None])[0]
    else:
        cover = (by["封面"] or by[M.EXT_CAT] or by[M.STREET_CAT] or by["陽台景觀"] or by["客廳"] or [None])[0]
    rent = f["deal"] == "租"
    if land or ind:
        ll_all = mf._coords(M, case_dir, base_dir, d)          # 土地/工業版：案件座標找不到再用地號定位
    else:
        ll_all = M.case_coords(case_dir, base_dir, d)
    if (land or ind) and not cover and ll_all:  # 土地/工業沒放照片：封面用航照(跟橫式一樣)
        a_ = M.tile_map(ll_all[0], ll_all[1], 18, 1600, 1100, "PHOTO2")
        if a_ is not None:
            cp = os.path.join(tmp, "cover_aerial.jpg")
            a_.convert("RGB").save(cp, quality=90)
            cover = {"path": cp, "cat": "空拍"}

    # ---- 資料來源(同橫式：使用者在「頁面內容」選的優先) ----
    def first(pattern):
        for r in roots:
            hits = sorted(glob.glob(os.path.join(r, pattern)))
            if hits:
                return hits[0]
        return None
    plans = []
    for r in roots:
        hits = sorted(glob.glob(os.path.join(r, "0.謄本", "*建物測量成果圖*.pdf")))
        if hits:
            plans = hits
            break
    if not plans:
        for r in roots:
            hits = sorted(h for h in glob.glob(os.path.join(r, "0.謄本", "*建物測量成果圖*"))
                          if h.lower().endswith((".png", ".jpg", ".jpeg")))
            if hits:
                plans = hits[:3]
                break
    plans = M.plan_pages(M.sel_paths(sel, "plan", plans))
    cad = (M.cadastral_pdfs(roots) or [None])[0]
    cad_pages = M.sel_paths(sel, "cadastral", [cad] if cad else [])
    layouts = [p["path"] for p in by[M.LAYOUT_CAT]]
    names = {os.path.basename(x).lower() for x in layouts}
    layouts += [x for x in M.sel_paths(sel, "layout", M.find_layouts(roots)) if os.path.basename(x).lower() not in names]
    cad_aerial = False
    if land or ind:                           # 土地沒有成果圖、格局圖；地籍圖照土地版的選法(行銷圖、可多份、可加航照)
        layouts = []
        if land:
            plans = []
        cad_pages, cad_aerial = M.cad_choice(sel, roots)
        if not f.get("dims"):
            for p in [p for p in M.cadastral_pdfs(roots) if "_行銷" not in os.path.basename(p)][:1]:
                try:
                    dm = M.parcel_dims(p)
                    if dm:
                        f["dims"] = f"約 {dm['frontage']:g}／{dm['depth']:g} 米（地籍圖量測）"
                except Exception:
                    pass

    # 面寬/深度：物件編輯器 → 成果圖 → 地籍圖
    f["dims_show"] = f["dims"]
    if not f["dims"] and plans and plans[0].lower().endswith(".pdf"):
        try:
            big = max([v for _, v in f.get("floors") or []] or [M._num(f.get("main")) or 0])
            pd_ = M.plan_dims(plans[0], big * 3.30579 if big else None)
            if pd_:
                f["dims_show"] = f"約 {pd_[0]:g}／{pd_[1]:g} 米（成果圖量測）"
        except Exception:
            pass
    if not f["dims_show"] and cad_pages:
        try:
            dm = M.parcel_dims(next((p for p in cad_pages if "_行銷" not in os.path.basename(p)), cad_pages[0]))
            if dm:
                f["dims_show"] = f"約 {dm['frontage']:g}／{dm['depth']:g} 米（地籍圖量測）"
        except Exception:
            pass
    phones = M.lookup_phones(f["agents"], base_dir)

    # ================================================================ 封面
    style = getattr(M, "COVER_STYLE", "A")
    style = style if style in COVER_STYLES else "A"
    M.log(f"製作：封面（A4 直式，{COVER_STYLES[style][0]}）")
    T = cover_texts(f, phones, show_agents)
    s = new()
    if style == "A":
        # ---- 同事常用款：米黃框白卡片、上照片、藍色大標題、資料一行行、右下大紅售/租、左下 LOGO
        if card:
            card_bg(s)
        # 12-18 使用者：上面的空白好怪 → 不是米黃卡片(別的色系)時，TOP 是留給內頁頁首的，封面沒有頁首 → 照片從上面就開始
        top_c = TOP if card else Inches(0.45)
        ph = Inches(5.6) + (TOP - top_c)
        if cover:
            M.picture(s, cover["path"], L, top_c, CW, ph, tmp)
        else:
            M.box(s, L, top_c, CW, ph, M.SKY_DK, radius=False)
        tc = navy if card else M.SKY_DK
        y = top_c + ph + Inches(0.25)
        M.text(s, L, y, CW, Inches(0.8), f["title"], 32 if len(f["title"]) <= 12 else 25, True, tc, anchor=M.MSO_ANCHOR.MIDDLE)
        y += Inches(0.88)
        import marketing_deck_cover as MC
        MC.put_codes(M, s, R - Inches(2.1), y, Inches(2.1), Inches(0.5))        # 12-31 開發人員員工編號
        for k, v, hot in T["rows"]:
            _kv(M, s, L, y, CW - Inches(2.2), Inches(0.42), k, v, 17, tc, red if hot else M.INK)
            y += Inches(0.42)
        if T["price"]:
            _kv(M, s, L, y + Inches(0.04), CW - Inches(2.2), Inches(0.62), T["price_label"], T["price"], 26, red, red)
        stamp = M.text(s, R - Inches(2.2), BOT - Inches(2.55), Inches(2.3), Inches(2.5), f["deal"], 130, True, red,
                       M.PP_ALIGN.CENTER, M.MSO_ANCHOR.MIDDLE, spacing=1.0)
        _face(stamp, "DFKai-SB")
        stamp.name = "deco_stamp"           # 裝飾字：放電子名片 QR 時可以讓位(add_card_qr 會拿掉)
        if card:
            foot_logo(s)
            if T["agents"]:
                M.text(s, L + Inches(2.9), H - MG - FOOT, R - L - Inches(2.9), FOOT, "\n".join(T["agents"][:2]),
                       13, True, M.INK, M.PP_ALIGN.RIGHT, M.MSO_ANCHOR.MIDDLE, spacing=1.0)
        else:
            if T["agents"]:
                M.text(s, L, H - Inches(0.85), CW, Inches(0.4), "專案人員：" + "　".join(T["agents"]), 14, True, M.INK,
                       anchor=M.MSO_ANCHOR.MIDDLE)
            M.text(s, L, H - Inches(0.45), CW, Inches(0.3), f"{M.COMPANY}　{M.COMPANY_TEL}", 11, True, M.SKY_DK,
                   anchor=M.MSO_ANCHOR.MIDDLE)
    elif style == "D":
        # ---- 12-18 公司套版(直套版.pptx)：照片滿上半頁(貼齊三邊)、深藍圓角標題條壓在照片下緣、資料一行行、
        #      右下大紅售/租章、最下面藍色公司帶(LOGO＋專案人員)
        _cover_company(M, s, f, T, cover, tmp, W, H)
    elif style == "C":
        # ---- 滿版照片：照片撐滿整頁＋下方深色資訊卡(合成進圖片)
        from PIL import ImageOps
        px_w = 1800
        px_h = int(px_w * H / W)
        im = None
        if cover:
            try:
                src = Image.open(cover["path"])
                src.draft("RGB", (px_w, px_h))
                im = ImageOps.exif_transpose(src).convert("RGB")
                import marketing_deck_cover as MC                          # 12-18 遮擋區
                im = MC.apply_masks(im, cover["path"])
            except Exception:
                im = None
        bgp = os.path.join(tmp, "cover_full.jpg")
        cover_full_photo(im, px_w, px_h).save(bgp, quality=90)
        s.shapes.add_picture(bgp, 0, 0, W, H)
        import marketing_deck_cover as MC          # 12-18 售/租章樣式、字體、大小、位置(畫成圖片)
        MC.put_stamp(M, s, Inches(0.45), Inches(0.45), Inches(1.05), f["deal"], tmp)
        logo = M.asset(M.ASSET_LOGO)                 # 白字 LOGO(上緣已壓暗)
        if logo:
            lw = Inches(3.2)
            iw, ih = Image.open(logo).size
            s.shapes.add_picture(logo, W - lw - Inches(0.5), Inches(0.55), lw, int(lw * ih / iw))
        x0, y0 = Inches(0.45) + Inches(0.35), H - Inches(4.1) + Inches(0.25)
        cw = W - Inches(0.9) - Inches(0.7)
        M.text(s, x0, y0, cw, Inches(0.75), f["title"], 30 if len(f["title"]) <= 14 else 23, True, M.WHITE,
               anchor=M.MSO_ANCHOR.MIDDLE)
        M.text(s, x0, y0 + Inches(0.75), cw, Inches(0.4), (f.get("lots") if land or ind else "") or f.get("door") or "", 15, True,
               M.RGBColor(0xE6, 0xEC, 0xF5),
               anchor=M.MSO_ANCHOR.MIDDLE)
        if T["price"]:
            M.text(s, x0, y0 + Inches(1.2), cw, Inches(0.7), f"{T['price_label']}　{T['price']}", 28, True, M.GOLD_HI,
                   anchor=M.MSO_ANCHOR.MIDDLE)
        st_ = "｜".join(f"{k} {v}" for k, v, _ in T["rows"] if k != "地址")[:60]
        M.text(s, x0, y0 + Inches(1.95), cw, Inches(0.42), st_, 14, True, M.WHITE, anchor=M.MSO_ANCHOR.MIDDLE)
        if T["agents"]:
            M.text(s, x0, y0 + Inches(2.5), cw, Inches(0.42), "專案人員：" + "　".join(T["agents"]), 14, True, M.WHITE,
                   anchor=M.MSO_ANCHOR.MIDDLE)
        M.text(s, x0, y0 + Inches(2.95), cw, Inches(0.32), f"{M.COMPANY}　{M.COMPANY_TEL}", 11, True,
               M.RGBColor(0xC8, 0xD3, 0xE3), anchor=M.MSO_ANCHOR.MIDDLE)
        MC.put_codes(M, s, x0, y0 + Inches(2.95), cw, Inches(0.32), codes=["・".join(M.DEV_CODES[:3])] if M.DEV_CODES else [],
                     color=(0xC8, 0xD3, 0xE3), big=11)                       # 12-31 開發人員員工編號(同一行靠右)
    else:
        # ---- B 上照片下資訊(原本的直式封面)
        ph = Inches(7.3)
        img = None
        if cover:
            _, img = M.picture(s, cover["path"], 0, 0, W, ph, tmp)
        else:
            M.box(s, 0, 0, W, ph, M.SKY_DK, radius=False)
        import marketing_deck_cover as MC          # 12-18 售/租章樣式、字體、大小、位置(畫成圖片)
        MC.put_stamp(M, s, Inches(0.4), Inches(0.4), Inches(1.05), f["deal"], tmp)
        logo = M.asset(M.ASSET_LOGO)                                                                # 右上富住通 LOGO
        if logo:
            lw = Inches(3.3)
            iw, ih = Image.open(logo).size
            lh = int(lw * ih / iw)
            M.box(s, W - lw - Inches(0.6), Inches(0.38), lw + Inches(0.3), lh + Inches(0.24),
                  M.tone(img, (0.6, 0.0, 1.0, 0.25)) if img else M.SKY_DK, alpha=0.55)
            s.shapes.add_picture(logo, W - lw - Inches(0.45), Inches(0.5), lw, lh)
        # 下方資訊區
        L0, CW0 = Inches(0.45), W - Inches(0.9)
        M.box(s, 0, ph, W, H - ph, M.WHITE, radius=False)
        M.box(s, 0, ph, W, Inches(0.09), M.SKY, radius=False)
        y = ph + Inches(0.3)
        M.text(s, L0, y, CW0, Inches(0.95), f["title"], 26 if len(f["title"]) <= 16 else 21, True, M.INK)
        M.text(s, L0, y + Inches(0.9), CW0, Inches(0.4), (f.get("lots") or f["door"]) if land or ind else f["door"], 16, True,
               M.SKY_DK)
        M.gold(s, L0, y + Inches(1.4), Inches(4.0), Inches(0.9))
        M.text(s, L0, y + Inches(1.4), Inches(4.0), Inches(0.9),
               f"{'月租' if rent else '開價'} {f['price']} {f['price_unit']}", 28, True, M.WHITE, M.PP_ALIGN.CENTER,
               M.MSO_ANCHOR.MIDDLE)
        stats = [(k, v) for k, v in (("權狀坪數", f"{f['area']} 坪" if str(f.get("area", "")).strip() else ""),
                                     ("樓層", f.get("floor")), ("面寬／深度", _short_dims(f.get("dims_show"))),
                                     ("面臨道路", f.get("road_w")), ("格局", f.get("layout")), ("屋齡", f.get("age"))) if v][:4]
        if ind:
            stats = [(k, v) for k, v in (("土地坪數", f"{f['land']} 坪" if mf._val(f.get("land")) else ""),
                                         ("建物坪數", f"{f['area']} 坪" if mf._val(f.get("area")) else ""),
                                         ("使用分區", mf._zone(f, d)), ("面臨道路", f.get("road_w")),
                                         ("面寬／深度", _short_dims(f.get("dims_show")))) if v][:4]
        elif land:
            stats = [(k, v) for k, v in (("土地坪數", f"{f['land']} 坪" if str(f.get("land", "")).strip() else ""),
                                         ("使用分區", f.get("zone")), ("面臨道路", f.get("road_w")),
                                         ("面寬／深度", _short_dims(f.get("dims_show")))) if v][:4]
        sx = L0 + Inches(4.25)
        sw_ = W - L0 - sx
        for i, (k, v) in enumerate(stats):
            cx = sx + (sw_ // 2) * (i % 2)
            cy = y + Inches(1.3) + Inches(0.58) * (i // 2)
            M.text(s, cx, cy, sw_ // 2, Inches(0.25), k, 11, True, M.SKY_DK)
            M.text(s, cx, cy + Inches(0.24), sw_ // 2, Inches(0.32), v, 15, True, M.INK)
        if T["agents"]:
            M.box(s, L0, H - Inches(0.95), CW0, Inches(0.015), M.LINE, radius=False)
            M.text(s, L0, H - Inches(0.88), CW0, Inches(0.5), "專案人員：" + "　".join(T["agents"]), 15, True, M.INK,
                   anchor=M.MSO_ANCHOR.MIDDLE)
        M.text(s, L0, H - Inches(0.42), CW0, Inches(0.3), f"{M.COMPANY}　{M.COMPANY_TEL}", 11, True, M.SKY_DK,
               anchor=M.MSO_ANCHOR.MIDDLE)
        MC.put_codes(M, s, L0, H - Inches(0.42), CW0, Inches(0.3), codes=["・".join(M.DEV_CODES[:3])] if M.DEV_CODES else [],
                     big=11)                                                 # 12-31 開發人員員工編號(同一行靠右)

    M.cover_done()                        # 12-18 只做封面(整份預覽先做好各種封面，換樣式不用整份重做)
    # ================================================================ 土地介紹(土地版：開價、面積、分區、臨路…＋訴求重點)
    if land:
        import marketing_deck_land as lm
        M.log("製作：土地介紹")
        s = new("土地介紹" if card else "基本資訊")
        main_p, unit_p = lm._price_text(M, f, d)
        cards = [(f["price_label"], f["price"], f["price_unit"]),
                 ("土地面積", f"{f['land']}" if str(f.get("land", "")).strip() else "—", "坪" if str(f.get("land", "")).strip() else ""),
                 ("使用分區", f.get("zone") or "—", ""), ("建蔽／容積", f.get("bcr_far") or "—", ""),
                 ("臨路寬度", f.get("road_w") or "—", ""), ("面寬／深度", _short_dims(f.get("dims_show")) or "—", "")]
        cw, chh, g = (CW - Inches(0.2)) // 2, Inches(1.05), Inches(0.14)
        for i, (k, v, u) in enumerate(cards):
            x, yy = L + (cw + Inches(0.2)) * (i % 2), TOP + (chh + g) * (i // 2)
            M.box(s, x, yy, cw, chh, M.WHITE, M.LINE)
            if i == 0:
                M.gold(s, x, yy, Inches(0.1), chh, radius=False)
            else:
                M.box(s, x, yy, Inches(0.1), chh, M.SKY, radius=False)
            M.text(s, x + Inches(0.25), yy + Inches(0.07), cw - Inches(0.3), Inches(0.32), k, 14, True, M.INK)
            tb = M.text(s, x + Inches(0.25), yy + Inches(0.4), cw - Inches(0.3), Inches(0.58), str(v),
                        28 if len(str(v)) <= 7 else 19, True, M.GOLD_LO if i == 0 else M.NUM, anchor=M.MSO_ANCHOR.MIDDLE)
            if u:
                r_ = tb.text_frame.paragraphs[0].add_run()
                r_.text = f" {u}"
                M._font(r_, 13, True, M.INK)
        yy = TOP + (chh + g) * 3 + Inches(0.05)
        shown = {"土地面積", "使用分區", "建蔽／容積", "臨路寬度", "面寬／深度"}
        rows = [(k, v) for k, v in lm._stats(M, f, d, farm) if k not in shown]
        if unit_p:
            rows.insert(0, ("土地單價", unit_p))
        if f.get("landcat"):
            rows.append(("使用地類別", f["landcat"]))
        pts = (f.get("points") or [])[:5] or ["（請在物件編輯器填寫「訴求重點」）"]
        if rows:
            rh = Inches(0.55)
            M.box(s, L, yy, CW, rh * len(rows) + Inches(0.2), M.PANEL)
            for i, (k, v) in enumerate(rows):
                cy = yy + Inches(0.1) + rh * i
                M.text(s, L + Inches(0.2), cy, Inches(1.5), rh, k, 14, True, M.SKY_DK, anchor=M.MSO_ANCHOR.MIDDLE)
                M.text(s, L + Inches(1.75), cy, CW - Inches(1.95), rh, str(v), 15 if len(str(v)) <= 26 else 12, True,
                       M.INK, anchor=M.MSO_ANCHOR.MIDDLE)
            yy += rh * len(rows) + Inches(0.4)
        M.text(s, L, yy, CW, Inches(0.42), "訴求重點" if card else "物件特色", 18, True, navy if card else M.SKY_DK)
        yy += Inches(0.5)
        each = min(Inches(0.95), (BOT - yy) // max(1, len(pts)))
        for i, p_ in enumerate(pts):
            M.gold(s, L, yy + (each - Inches(0.44)) // 2, Inches(0.44), Inches(0.44), oval=True)
            M.text(s, L, yy + (each - Inches(0.44)) // 2, Inches(0.44), Inches(0.44), str(i + 1), 15, True, M.WHITE,
                   M.PP_ALIGN.CENTER, M.MSO_ANCHOR.MIDDLE)
            M.box(s, L + Inches(0.6), yy + Inches(0.05), CW - Inches(0.6), each - Inches(0.1), M.WHITE, M.LINE)
            M.text(s, L + Inches(0.75), yy, CW - Inches(0.9), each, p_, 16 if len(p_) <= 30 else 13, True, M.INK,
                   anchor=M.MSO_ANCHOR.MIDDLE)
            yy += each

    # ================================================================ 基本資訊(工業版：開價、土地/建物面積、分區…＋廠房規格＋訴求重點)
    if ind:
        M.log("製作：基本資訊")
        _ind_basics(M, new, mf, f, d, L, CW, TOP, BOT, card, navy)

    # ================================================================ 物件資料
    if not land and not ind and M.sel_on(sel, "overview"):
        M.log("製作：物件資料")
        s = new("物件介紹" if card else "物件資料")
        alt = [(k, v) for k, v in (("格局", f.get("layout")), ("面臨道路", f.get("road_w")), ("土地坪數",
               f"{f['land']} 坪" if str(f.get("land", "")).strip() else ""), ("使用分區", f.get("zone"))) if str(v or "").strip()]
        cards = [(f["price_label"], f["price"], f["price_unit"]), ("權狀坪數", f["area"], "坪"),
                 ("樓層", f.get("floor") or "—", ""), (alt[0][0], alt[0][1], "") if alt else ("格局", "—", ""),
                 ("面寬／深度", _short_dims(f.get("dims_show")) or "—", ""), ("屋齡", f.get("age") or "—", "")]
        cw, chh, g = (CW - Inches(0.2)) // 2, Inches(1.05), Inches(0.14)
        for i, (k, v, u) in enumerate(cards):
            x, yy = L + (cw + Inches(0.2)) * (i % 2), TOP + (chh + g) * (i // 2)
            M.box(s, x, yy, cw, chh, M.WHITE, M.LINE)
            if i == 0:
                M.gold(s, x, yy, Inches(0.1), chh, radius=False)
            else:
                M.box(s, x, yy, Inches(0.1), chh, M.SKY, radius=False)
            M.text(s, x + Inches(0.25), yy + Inches(0.07), cw - Inches(0.3), Inches(0.32), k, 14, True, M.INK)
            tb = M.text(s, x + Inches(0.25), yy + Inches(0.4), cw - Inches(0.3), Inches(0.58), str(v),
                        28 if len(str(v)) <= 7 else 19, True, M.GOLD_LO if i == 0 else M.NUM, anchor=M.MSO_ANCHOR.MIDDLE)
            if u:
                r_ = tb.text_frame.paragraphs[0].add_run()
                r_.text = f" {u}"
                M._font(r_, 13, True, M.INK)
        yy = TOP + (chh + g) * 3 + Inches(0.05)
        rows = [("主建物", f"{f['main']} 坪"), ("附屬建物", f"{f['attach']} 坪"), ("公共設施", f"{f['public']} 坪"),
                ("土地坪數", f"{f['land']} 坪"), ("面臨道路", f.get("road_w")), ("使用分區", f.get("zone")),
                ("建蔽／容積", f.get("bcr_far")), ("建築結構", f.get("struct")), ("座向", f.get("facing")),
                ("適合行業", "、".join(f.get("trades") or [])), ("鄰近學校", f.get("school")), ("所在商圈", f.get("district"))]
        rows = [(k, v) for k, v in rows if str(v or "").strip() and not str(v).strip().startswith(" 坪")
                and str(v).strip() != "坪" and not M._zero(v)][:10]
        rows = [(k, v) for k, v in rows if k != (alt[0][0] if alt else "")]
        half = (len(rows) + 1) // 2
        pts = f["points"][:5] or ["（請在物件編輯器填寫「訴求重點」）"]
        # 下面空間依內容分配：明細表每列最高 0.6 吋、特色每點最高 0.95 吋(不留一大片空白)
        room = BOT - yy - Inches(0.75)
        rh = min(Inches(0.6), max(Inches(0.42), int(room * 0.45) // max(1, half)))
        M.box(s, L, yy, CW, rh * half + Inches(0.2), M.PANEL)
        for i, (k, v) in enumerate(rows):
            cx = L + Inches(0.2) + (CW // 2) * (i // half)
            cy = yy + Inches(0.1) + rh * (i % half)
            M.text(s, cx, cy, Inches(1.25), rh, k, 14, True, M.SKY_DK, anchor=M.MSO_ANCHOR.MIDDLE)
            M.text(s, cx + Inches(1.25), cy, CW // 2 - Inches(1.5), rh, str(v), 15 if len(str(v)) <= 11 else 12, True,
                   M.INK, anchor=M.MSO_ANCHOR.MIDDLE)
        yy += rh * half + Inches(0.4)
        M.text(s, L, yy, CW, Inches(0.42), "訴求重點" if card else "物件特色", 18, True, navy if card else M.SKY_DK)
        yy += Inches(0.5)
        each = min(Inches(0.95), (BOT - yy) // max(1, len(pts)))
        for i, p_ in enumerate(pts):
            M.gold(s, L, yy + (each - Inches(0.44)) // 2, Inches(0.44), Inches(0.44), oval=True)
            M.text(s, L, yy + (each - Inches(0.44)) // 2, Inches(0.44), Inches(0.44), str(i + 1), 15, True, M.WHITE,
                   M.PP_ALIGN.CENTER, M.MSO_ANCHOR.MIDDLE)
            M.box(s, L + Inches(0.6), yy + Inches(0.05), CW - Inches(0.6), each - Inches(0.1), M.WHITE, M.LINE)
            M.text(s, L + Inches(0.75), yy, CW - Inches(0.9), each, p_, 16 if len(p_) <= 30 else 13, True, M.INK,
                   anchor=M.MSO_ANCHOR.MIDDLE)
            yy += each

    # ================================================================ 樓層配置(透天)
    if not ind and f.get("floors") and len(f["floors"]) > 1 and M.sel_on(sel, "floors"):
        M.log("製作：樓層配置")
        s = new("樓層配置")
        fl = sorted(f["floors"], key=lambda x: M._floor_order(x[0]), reverse=True)
        fl.sort(key=lambda x: M._floor_tag(x[0]))
        vmax = max(v for _, v in fl)
        info = [(k, v) for k, v in (("總樓層", f"地上 {f['above']} 層" + (f"・地下 {f['below']} 層" if f.get("below") else "")
                                     if f.get("above") else ""), ("建築結構", f.get("struct")),
                                    ("竣工", re.sub(r"(?<=[國年月])0+(?=\d)", "", str(f.get("built") or ""))),
                                    ("格局", f.get("layout")), ("面寬／深度", _short_dims(f.get("dims_show"))),
                                    ("面臨道路", f.get("road_w")),
                                    ("土地坪數", f"{f['land']} 坪" if str(f.get("land", "")).strip() else "")) if str(v or "").strip()]
        # 12-02 使用者：下半頁空白 → 樓層長條、權狀合計、明細依頁高放大，整組上下置中
        avail = BOT - TOP - Inches(0.1)
        rh = min(Inches(1.7), int(avail * 0.5) // len(fl))
        gh = Inches(0.85)
        ih = min(Inches(0.95), (avail - rh * len(fl) - gh - Inches(0.5)) // max(1, len(info)))
        total = rh * len(fl) + Inches(0.25) + gh + Inches(0.3) + ih * len(info)
        yy = TOP + max(0, (avail - total) // 2)
        big = rh >= Inches(1.2)
        for k, v in fl:
            M.box(s, L, yy + Inches(0.08), Inches(1.8), rh - Inches(0.16), M.PANEL, M.SKY)
            M.text(s, L, yy + Inches(0.08), Inches(1.8), rh - Inches(0.16), k, (17 if big else 15) if M._floor_tag(k) else
                   (26 if big else 20), True, M.SKY_DK, M.PP_ALIGN.CENTER, M.MSO_ANCHOR.MIDDLE)
            bw = int((CW - Inches(3.7)) * v / vmax)
            M.box(s, L + Inches(1.95), yy + Inches(0.22), max(bw, Inches(0.2)), rh - Inches(0.44), M.SKY)
            M.text(s, L + Inches(2.1) + bw, yy, Inches(1.6), rh, f"{v:g} 坪", 24 if big else 20, True, M.INK,
                   anchor=M.MSO_ANCHOR.MIDDLE)
            yy += rh
        yy += Inches(0.25)
        M.gold(s, L, yy, CW, gh)
        M.text(s, L + Inches(0.3), yy, CW, gh, f"權狀合計　{f['area']} 坪", 24, True, M.WHITE, anchor=M.MSO_ANCHOR.MIDDLE)
        yy += gh + Inches(0.3)
        big = ih >= Inches(0.8)
        for k, v in info:
            M.box(s, L, yy, CW, ih - Inches(0.1), M.WHITE, M.LINE)
            M.box(s, L, yy, Inches(0.1), ih - Inches(0.1), M.SKY, radius=False)
            M.text(s, L + Inches(0.3), yy, Inches(1.9), ih - Inches(0.1), k, 17 if big else 15, True, M.SKY_DK,
                   anchor=M.MSO_ANCHOR.MIDDLE)
            M.text(s, L + Inches(2.2), yy, CW - Inches(2.4), ih - Inches(0.1), str(v), 20 if big else 17, True, M.INK,
                   anchor=M.MSO_ANCHOR.MIDDLE)
            yy += ih

    # ================================================================ 地理位置
    ll = ll_all if M.sel_on(sel, "location") else None
    if ll:
        M.log("製作：交通位置" if ind else "製作：地理位置")
        mh = Inches(5.6)
        if ind:                               # 工業版看聯外交通：大範圍、1/3 公里圈(同橫式「交通位置」)
            big = M.tile_map(ll[0], ll[1], 14, int(CW / 914400 * 200), int(mh / 914400 * 200), "EMAP",
                             rings=((1000, "1 公里"), (3000, "3 公里")))
        else:
            big = M.tile_map(ll[0], ll[1], 16, int(CW / 914400 * 200), int(mh / 914400 * 200), "EMAP",
                             rings=((500, "500 公尺・步行約 6 分"), (1000, "1 公里")))
        if big is None and ind:
            M.log("（交通位置：國土測繪圖磚抓不到，略過這頁）")
        if big is not None:
            s = new("交通位置" if ind else "地理位置")
            pb = os.path.join(tmp, "loc_map.png")
            big.save(pb)  # 12-18 PNG 不開 optimize：慢 3 倍、檔案只小 2%(預覽一份省 30 秒)
            M.box(s, L - Inches(0.05), TOP - Inches(0.05), CW + Inches(0.1), mh + Inches(0.1), M.WHITE, M.LINE)
            M.picture(s, pb, L, TOP, CW, mh, tmp, lossless=True)
            yy = TOP + mh + Inches(0.2)
            aw, ah = Inches(3.6), BOT - yy - Inches(0.4)
            aerial = M.tile_map(ll[0], ll[1], 18, int(aw / 914400 * 200), int(ah / 914400 * 200), "PHOTO2")
            if aerial is not None:
                pa = os.path.join(tmp, "loc_aerial.jpg")
                aerial.save(pa, quality=90)
                M.picture(s, pa, L, yy, aw, ah, tmp)
                M.text(s, L + Inches(0.1), yy + ah - Inches(0.4), Inches(1.6), Inches(0.34), "航照近照", 12, True, M.WHITE,
                       anchor=M.MSO_ANCHOR.MIDDLE)
            rx = L + aw + Inches(0.2)
            rw = R - rx
            rows = [(k, v) for k, v in (("地段地號" if land else "地址", f.get("lots") if land else f.get("door")),
                                        ("所在商圈", f.get("district")), ("鄰近學校", f.get("school")),
                                        ("面臨道路", f.get("road_w")), ("使用分區", f.get("zone")),
                                        ("座向", f.get("facing"))) if v][:5]
            if ind:
                rows = [(k, v) for k, v in [("地段地號", f.get("lots") or f.get("door")), ("臨路", f.get("road_w"))]
                        + [("交通", x) for x in mf.transport(f)[:3]] if v][:5]
            each = ah // max(1, len(rows))
            for k, v in rows:
                M.box(s, rx, yy, rw, each - Inches(0.1), M.PANEL, M.LINE)
                M.text(s, rx + Inches(0.18), yy + Inches(0.06), rw - Inches(0.3), Inches(0.34), k, 13, True, M.SKY_DK)
                M.text(s, rx + Inches(0.18), yy + Inches(0.4), rw - Inches(0.3), each - Inches(0.55), v,
                       16 if len(v) <= 12 else 13, True, M.INK, anchor=M.MSO_ANCHOR.MIDDLE)
                yy += each
            M.text(s, L, BOT - Inches(0.32), CW, Inches(0.3), "圖資：內政部國土測繪中心（電子地圖、正射影像）", 10, False, M.INK)

    # ================================================================ 地籍圖
    for src in cad_pages:
        M.log("製作：地籍圖")
        s = new("地籍圖")
        pdf = src.lower().endswith(".pdf")
        if pdf and "_行銷" not in os.path.basename(src):
            png = M.pdf_region_png(src, tmp, M.cadastral_clip, "cadastral")
        else:                                   # 地籍圖工具的行銷圖(圖檔或 PDF)整張放
            png = M.pdf_png(src) or src
        rows = [(k, v) for k, v in (("地段地號", f.get("lots")), ("使用分區", f.get("zone")), ("建蔽／容積", f.get("bcr_far")),
                                    ("土地坪數", f"{f['land']} 坪" if str(f.get("land", "")).strip() else ""),
                                    ("面寬／深度", f.get("dims_show")), ("比例尺", M.cadastral_scale(src) if pdf else ""))
                if str(v or "").strip()]
        fig_rows(s, png, rows, "資料來源：地政事務所地籍圖謄本" + ("；地籍圖處理工具標註" if not pdf or "_行銷" in src else ""))
    if cad_pages and cad_aerial and ll_all:     # 「地籍圖旁加航照」：直式放不下並排 → 另一頁航照現況
        a = M.tile_map(ll_all[0], ll_all[1], 18, int(CW / 914400 * 200), int((BOT - TOP - Inches(0.5)) / 914400 * 200), "PHOTO2")
        if a is not None:
            M.log("製作：航照現況")
            s = new("航照現況")
            pa = os.path.join(tmp, "cad_aerial.jpg")
            a.save(pa, quality=90)
            fig_rows(s, pa, [], "圖資：內政部國土測繪中心（正射影像），紅框位置以地籍圖為準")

    # ================================================================ 使用分區、國土分區(土地、透天、店面)
    if land or template in ("villa", "shop"):
        import marketing_deck_street as ms
        for src in M.sel_paths(sel, "zoning", M.zoning_default(M.zoning_files(roots, with_zone_png=not land))):
            M.log("製作：使用分區")
            s = new("使用分區")
            png, src_ = ms.zoning_map(src, tmp)
            rows = [(k, v) for k, v in (("使用分區", f.get("zone")), ("使用地類別", f.get("landcat")),
                                        ("建蔽／容積", f.get("bcr_far")),
                                        ("土地坪數", f"{f['land']} 坪" if str(f.get("land", "")).strip() else ""),
                                        ("地段地號", f.get("lots"))) if str(v or "").strip()]
            fig_rows(s, png, rows, "資料來源：" + src_)
    if land:
        for src in M.sel_paths(sel, "nlzone", M.nlzone_files(roots)[:1]):
            M.log("製作：國土分區")
            s = new("國土功能分區")
            if src.lower().endswith(".pdf"):
                import fitz
                png = os.path.join(tmp, f"nlzone_{abs(hash(src)) % 100000}.png")
                with fitz.open(src) as d_:
                    d_[0].get_pixmap(dpi=200).save(png)
            else:
                png = src
            fig_rows(s, png, [], "資料來源：內政部國土管理署 國土功能分區圖查詢系統；以縣市政府認定為準，僅供參考")
        if M.sel_on(sel, "develop"):
            if farm:
                M.log("製作：農地資訊"); _farm_page(M, new, lm, f, d, L, CW, TOP, BOT, card, navy)
            elif M._num(f.get("land")) and M._num(d.get("容積率")):
                M.log("製作：開發試算"); _develop_page(M, new, lm, f, d, L, CW, TOP, BOT)
        extra = lm.load_extra(case_dir)
        if M.sel_on(sel, "split") and extra.get("split"):
            M.log("製作：分割銷售方案")
            _split_page(M, new, f, d, extra, ll_all, (M.sel_paths(sel, "split", []) or [None])[0], L, CW, TOP, BOT, tmp)
        notes = [ln.strip() for ln in str(extra.get("notes") or "").splitlines() if ln.strip()]
        if notes and M.sel_on(sel, "notes"):
            M.log("製作：" + ("現況說明" if farm else "利多消息"))
            _notes_page(M, new("現況說明" if farm else "利多消息"), notes, L, CW, TOP, BOT)

    # ================================================================ 工業版：分割銷售方案、法規與應注意事項、周邊廠商(同橫式順序)
    if ind:
        extra = mf.load_extra(case_dir)
        if M.sel_on(sel, "split") and extra.get("split"):
            M.log("製作：分割銷售方案")
            _split_page(M, new, f, d, extra, ll_all, (M.sel_paths(sel, "split", []) or [None])[0], L, CW, TOP, BOT, tmp)
        if M.sel_on(sel, "law") and (extra.get("notes") or mf._law_rows(f, d)):
            M.log("製作：法規與應注意事項")
            _law_page(M, new, mf, f, d, extra, L, CW, TOP, BOT, card, navy)
        if ll_all and M.sel_on(sel, "neighbors"):
            try:
                nb = mf.nearby(d, ll_all)
                if nb:
                    M.log("製作：周邊廠商")
                    _neighbors_page(M, new, nb, L, CW, TOP, BOT)
                else:
                    M.log("（周邊廠商：2 公里內查無登記工廠，略過）")
            except Exception as e:
                M.log(f"（周邊廠商頁略過：{str(e)[:80]}）")

    # ================================================================ 周邊機能(土地、透天、店面)
    if land or template in ("villa", "shop"):
        for src in M.sel_paths(sel, "facility", M._globs(roots, os.path.join("1.基本資料", "*重要設施*.pdf"))[:1]):
            try:
                _facility_page(M, new, src, L, CW, TOP, BOT, tmp)
            except Exception as e:
                M.log(f"（周邊機能頁略過：{e}）")

    # ================================================================ 土地使用分區證明(正式證明書整張放，下面大字列分區)
    for src in M.sel_paths(sel, "zcert", M.zcert_files(roots)):
        M.log("製作：土地使用分區證明")
        s = new("使用分區證明" if card else "土地使用分區證明")
        png = M.pdf_region_png(src, tmp, lambda pg: None, "zcert")
        try:
            zi = M.zcert_info(src)
        except Exception:
            zi = {"rows": []}
        rows = [(f"{sec}{lot}", zone) for sec, lot, zone in zi["rows"][:6]]
        if zi.get("until"):
            rows.append(("有效期限", f"至民國 {zi['until']}"))
        fig_rows(s, png, rows,
                 f"資料來源：{zi.get('org') or '主管機關'} 土地使用分區證明書（電子證明，可掃 QR-code 驗證）")

    # ================================================================ 建物測量成果圖
    for i, src in enumerate(plans):
        M.log("製作：建物測量成果圖")
        s = new(("成果圖" if card else "建物測量成果圖") + ("（續）" if i else ""))
        png = M.pdf_region_png(src, tmp, M.plan_clip, "plan") if src.lower().endswith(".pdf") else M.image_plan_png(src, tmp)
        rows = [(k, f"{v} 坪") for k, v in (("主建物", f["main"]), ("附屬建物", f["attach"]), ("公共設施", f["public"]))
                if str(v).strip() and not M._zero(v)]
        rows += [(k, f"{v:g} 坪") for k, v in (f.get("floors") or [])[:6]] if len(f.get("floors") or []) > 1 else []
        rows.append(("權狀合計", f"{f['area']} 坪"))
        fig_rows(s, png, rows, "資料來源：地政事務所建物測量成果圖")

    # ================================================================ 格局平面圖
    for i, src in enumerate(layouts[:4]):
        M.log(f"製作：格局平面圖（{os.path.basename(src)}）")
        s = new(("平面圖" if card else "格局平面圖") + ("（續）" if i else ""))
        if src.lower().endswith(".pdf"):
            import fitz
            doc = fitz.open(src)
            png = os.path.join(tmp, f"layout_{i}.png")
            doc[0].get_pixmap(matrix=fitz.Matrix(4, 4), alpha=False).save(png)
            doc.close()
        else:
            png = src
        fig_rows(s, png, [], "平面圖為示意，實際以現況及權狀為準")

    # ================================================================ 照片頁
    M.log("製作：照片頁")
    gap = Inches(0.16)
    ph_h = BOT - TOP

    def fill_of(items):
        return M.smart_layout([p["ar"] if "ar" in p else M.photo_ar(p["path"]) for p in items], L, TOP, CW, ph_h, gap, maxg=3)[1]
    groups = []
    for title, cats, cap in M.photo_pages_for(template):
        items = M.ordered([p for p in chosen if p["cat"] in cats])
        if cover in items and len(items) > 1:
            items = [p for p in items if p is not cover] + [cover]
        groups.append((title, items, None, cap))
    for title, items, _ in M.photo_chunks(groups, fill=fill_of, lonely=0.8):
        s = new(_photo_title(title) if card else title)
        _draw_photos(M, s, items, L, TOP, CW, ph_h, gap, tmp)

    # ================================================================ 市場行情
    for p in M.sel_paths(sel, "market", M.market_default(roots, rent)):
        if p.lower().endswith(".pdf"):
            try:
                r = M.crop_104(p, tmp, max_ratio=(Inches(7.2) / CW))
            except Exception:
                r = None
            if not r:
                continue
            img_m, units, src_ = r[0], (None if rent else r[1]), "104 行情通實價網"
        else:
            img_m, units, src_ = p, None, "內政部實價登錄"
        M.log(f"製作：市場行情（{os.path.basename(p)}）")
        s = new("市場行情")
        iw, ih = Image.open(img_m).size
        dh = min(int(CW * ih / iw), BOT - TOP - Inches(1.8))
        M.box(s, L, TOP, CW, dh + Inches(0.16), M.WHITE, M.LINE)
        M.picture(s, img_m, L + Inches(0.08), TOP + Inches(0.08), CW - Inches(0.16), dh, tmp, mode="contain")
        yy = TOP + dh + Inches(0.35)
        M.gold(s, L, yy, Inches(3.6), Inches(1.0))
        M.text(s, L + Inches(0.2), yy + Inches(0.05), Inches(3.3), Inches(0.35), "本案租金" if rent else "本案開價", 13, True, M.WHITE)
        M.text(s, L + Inches(0.2), yy + Inches(0.38), Inches(3.3), Inches(0.55), f"{f['price']} {f['price_unit']}", 24, True,
               M.WHITE, anchor=M.MSO_ANCHOR.MIDDLE)
        if units:
            rx = L + Inches(3.8)
            M.box(s, rx, yy, R - rx, Inches(1.0), M.WHITE, M.LINE)
            M.text(s, rx + Inches(0.2), yy + Inches(0.05), R - rx - Inches(0.3), Inches(0.35), f"表列 {len(units)} 筆成交單價",
                   12, True, M.SKY_DK)
            M.text(s, rx + Inches(0.2), yy + Inches(0.38), R - rx - Inches(0.3), Inches(0.55),
                   f"{min(units):.1f}～{max(units):.1f} 萬/坪（平均 {sum(units) / len(units):.1f}）", 15, True, M.NUM,
                   anchor=M.MSO_ANCHOR.MIDDLE)
        M.text(s, L, BOT - Inches(0.3), CW, Inches(0.28), f"資料來源：{src_}（提供客戶前請再查證）", 10, False, M.INK)

    # ================================================================ 工業版：免費諮詢服務＋本案承辦(橫式最後一頁「專案團隊」)
    if ind:
        M.log("製作：專案團隊")
        _team_page(M, new, mf, f, phones, show_agents, L, CW, TOP, BOT, card, navy)

    # ================================================================ 封底(富住通)
    if back_cover:
        M.log("製作：封底")
        s = new()
        if card:
            card_bg(s)
        else:
            M.box(s, 0, 0, W, H, M.WHITE, radius=False)
            M.gold(s, 0, H - Inches(0.35), W, Inches(0.35), radius=False)
        lv = M.asset(M.ASSET_LOGO_V)
        if lv:
            iw, ih = Image.open(lv).size
            hh = Inches(3.6)
            ww = int(hh * iw / ih)
            s.shapes.add_picture(lv, (W - ww) // 2, Inches(1.8), ww, hh)
        fl_ = M.asset(M.ASSET_FULLLIFE)
        if fl_:
            iw, ih = Image.open(fl_).size
            ww = Inches(3.8)
            s.shapes.add_picture(fl_, (W - ww) // 2, Inches(5.7), ww, int(ww * ih / iw))
        M.text(s, L, Inches(7.0), CW, Inches(0.6), f"{M.COMPANY}　{M.COMPANY_TEL}", 22, True, navy if card else M.SKY_DK,
               M.PP_ALIGN.CENTER, M.MSO_ANCHOR.MIDDLE)
        ag = [(nm, phones.get(nm, "")) for nm in f["agents"][:3]] if show_agents else []
        for i, (nm, ph_) in enumerate(ag):
            M.text(s, L, Inches(7.9) + Inches(0.55) * i, CW, Inches(0.5), f"{nm}　{ph_}", 18, True, M.INK,
                   M.PP_ALIGN.CENTER, M.MSO_ANCHOR.MIDDLE)
        place = (f.get("lots") if land or ind else "") or f.get("door") or ""
        M.text(s, L, Inches(9.8), CW, Inches(0.5), f"{f['title']}　｜　{place}" if place else f["title"], 13, True,
               navy if card else M.SKY_DK,
               M.PP_ALIGN.CENTER, M.MSO_ANCHOR.MIDDLE)

    M.unique_shape_ids(deck.prs)
    deck.prs.save(out_path)
    return deck.n


def _photo_title(t):
    """卡片版右下頁名要短：「室內精選｜客餐廳／臥室」→「客餐廳／臥室」(大類名稱放不下)"""
    parts = [x.split("｜", 1)[-1] for x in t.split("／")]
    return "／".join(parts)


def _short_dims(s):
    s = re.sub(r"[（(].*?[）)]", "", str(s or "")).replace(" ", "")
    n = re.findall(r"\d+(?:\.\d+)?", s)            # 只填面寬時只有一個數字，小數點不能當分隔
    return "／".join(n[:2]) + " 米" if n else s


def _grid_rows(M, s, rows, x, y, w, bottom):
    """資料兩欄排(標籤＋數值)，高度不超過 bottom"""
    from pptx.util import Inches
    if not rows:
        return
    half = (len(rows) + 1) // 2
    rh = min(Inches(0.62), (bottom - y) // half)
    cw = (w - Inches(0.15)) // 2
    for i, (k, v) in enumerate(rows):
        cx = x + (cw + Inches(0.15)) * (i // half)
        cy = y + rh * (i % half)
        last = k == "權狀合計"
        if last:
            M.gold(s, cx, cy, cw, rh - Inches(0.08))
        else:
            M.box(s, cx, cy, cw, rh - Inches(0.08), M.WHITE, M.LINE)
        M.text(s, cx + Inches(0.15), cy, Inches(1.4), rh - Inches(0.08), k, 12, True, M.WHITE if last else M.SKY_DK,
               anchor=M.MSO_ANCHOR.MIDDLE)
        M.text(s, cx + Inches(1.5), cy, cw - Inches(1.6), rh - Inches(0.08), str(v), 14 if len(str(v)) <= 14 else 11, True,
               M.WHITE if last else M.INK, anchor=M.MSO_ANCHOR.MIDDLE)


def _draw_photos(M, s, items, x, y, w, h, gap, tmp):
    """照片依直橫比例智慧排(跟橫式同一套；A4 直式可排三排)；放不滿鋪模糊背景；左下角小標籤"""
    from pptx.util import Inches
    items = items[:4]
    ars = [M.photo_ar(p["path"]) for p in items]
    pick = M.chosen_cells(items, x, y, w, h, gap)          # 12-17：視窗裡選過這頁的排法
    cells, fill = (pick, 1.0) if pick else M.smart_layout(ars, x, y, w, h, gap, maxg=3)
    full = M.fill_rows(cells, ars, x, y, w, h, gap) if fill < M.FILL_TRY else None
    if full:        # 12-17 使用者：上下霧化/留白太明顯 → 橫照多裁一點填滿(直照不裁)；兩張橫照上下留白的也一樣
        cells = full
    elif fill < M.BLUR_FILL:
        M.blur_backdrop(s, items[0]["path"], x, y, w, h, tmp)
    focs = M.chosen_focus(items) if pick else [None] * len(items)      # 12-17 自己排時拖過露出哪一塊
    for p, (cx, cy, cw, rh), foc in zip(items, cells, focs):
        _, img = M.picture(s, p["path"], cx, cy, cw, rh, tmp, focus=foc)
        cap = p["cap"] if "cap" in p else M.caption_of(p)
        if cap:
            bh = Inches(0.38)
            bw = min(Inches(0.3) + M._text_w(cap, 13), cw - Inches(0.3))
            bx, by = cx + Inches(0.12), cy + rh - bh - Inches(0.12)
            M.box(s, bx, by, bw, bh, M.tone(img, (0.0, 0.75, 0.5, 1.0)), alpha=0.68)
            M.text(s, bx + Inches(0.1), by, bw - Inches(0.15), bh, cap, 13, True, M.WHITE, anchor=M.MSO_ANCHOR.MIDDLE)


# ---------------------------------------------------------------- 12-15 土地版 A4 直式專用頁(橫式在 marketing_deck_land)
def _develop_page(M, new, lm, f, d, L, CW, TOP, BOT):
    """開發試算：上面三格大數字、下面明細、最下面說明"""
    from pptx.util import Inches
    s = new("開發試算")
    rows, big = lm.develop_calc(M, f, d)
    gap = Inches(0.16)
    bw = (CW - gap * (len(big) - 1)) // len(big)
    bh = Inches(2.3)
    for i, (k, v, u) in enumerate(big):
        x = L + (bw + gap) * i
        M.box(s, x, TOP, bw, bh, M.SKY_DK if not i else M.PANEL, M.LINE)
        M.text(s, x, TOP + Inches(0.2), bw, Inches(0.42), k, 14, True, M.WHITE if not i else M.INK, M.PP_ALIGN.CENTER)
        tb = M.text(s, x, TOP + Inches(0.7), bw, Inches(1.0), v, 36 if len(v) <= 6 else 26, True,
                    M.WHITE if not i else M.NUM, M.PP_ALIGN.CENTER, M.MSO_ANCHOR.MIDDLE)
        M.text(s, x, TOP + Inches(1.8), bw, Inches(0.36), u, 15, True, M.WHITE if not i else M.INK, M.PP_ALIGN.CENTER)
    y = TOP + bh + Inches(0.4)
    for k, v in rows:
        M.box(s, L, y, CW, Inches(1.0), M.WHITE, M.LINE)
        M.box(s, L, y, Inches(0.1), Inches(1.0), M.SKY, radius=False)
        M.text(s, L + Inches(0.3), y, Inches(2.4), Inches(1.0), k, 17, True, M.SKY_DK, anchor=M.MSO_ANCHOR.MIDDLE)
        M.text(s, L + Inches(2.7), y, CW - Inches(2.9), Inches(1.0), v, 19, True, M.INK, anchor=M.MSO_ANCHOR.MIDDLE)
        y += Inches(1.15)
    M.text(s, L, BOT - Inches(0.9), CW, Inches(0.8),
           "※ 以基準容積概算，未含容積獎勵、移轉及退縮、法定空地等規定；實際可建量以建築師規劃、主管機關核定為準。",
           12, True, M.INK)


def _farm_page(M, new, lm, f, d, L, CW, TOP, BOT, card, navy):
    """農地資訊：上面資料卡、下面能做什麼／農舍條件(放不下自動縮字)"""
    from pptx.util import Inches
    s = new("農地資訊")
    rows, *_ = lm.farm_rows(M, f, d)
    title, status, ok, blocks, src = lm.farm_blocks(M, f, d)
    y = TOP
    for k, v in rows:
        M.box(s, L, y, CW, Inches(0.78), M.WHITE, M.LINE)
        M.box(s, L, y, Inches(0.1), Inches(0.78), M.SKY, radius=False)
        M.text(s, L + Inches(0.3), y + Inches(0.04), CW - Inches(0.4), Inches(0.3), k, 12, True, M.SKY_DK)
        M.text(s, L + Inches(0.3), y + Inches(0.32), CW - Inches(0.4), Inches(0.42), v, 15 if len(v) <= 30 else 12, True,
               M.INK, anchor=M.MSO_ANCHOR.MIDDLE)
        y += Inches(0.88)
    y += Inches(0.1)
    top_p, bot_p = y, BOT - (Inches(0.6) if src else Inches(0.1))
    M.box(s, L, top_p, CW, bot_p - top_p, M.PANEL, M.LINE, radius=False)
    ix, iw = L + Inches(0.25), CW - Inches(0.5)

    def lay(size, draw):
        yy = top_p + Inches(0.12)
        if draw:
            M.text(s, ix, yy, iw, Inches(0.45), title, size + 5, True, navy if card else M.SKY_DK)
        yy += Inches(0.52)
        if status:
            if draw:
                M.text(s, ix, yy, iw, Inches(0.42), status, size + 2, True, M.SKY if ok else M.STAMP_RED)
            yy += Inches(0.46)
        for head, items in blocks:
            if head:
                yy += Inches(0.06)
                if draw:
                    M.text(s, ix, yy, iw, Inches(0.36), head, size + 2, True, navy if card else M.SKY_DK)
                yy += Inches(0.38)
            yy = lm._bullets(M, s, {"ink": M.INK}, ix, yy, iw, items, size, draw=draw)
        return yy
    size = 15
    while size > 10 and lay(size, False) > bot_p - Inches(0.1):
        size -= 1
    lay(size, True)
    if src:
        M.text(s, L, BOT - Inches(0.5), CW, Inches(0.48), src, 10, True, M.INK)


def _notes_page(M, s, notes, L, CW, TOP, BOT):
    """利多消息／現況說明：一行一點，編號圓圈"""
    from pptx.util import Inches
    notes = notes[:8]
    gap = Inches(0.16)
    ch = min(Inches(1.15), (BOT - TOP - gap * (len(notes) - 1)) // max(1, len(notes)))
    for i, n in enumerate(notes):
        y = TOP + (ch + gap) * i
        M.box(s, L, y, CW, ch, M.WHITE, M.LINE)
        M.box(s, L + Inches(0.2), y + (ch - Inches(0.55)) // 2, Inches(0.55), Inches(0.55), M.SKY)
        M.text(s, L + Inches(0.2), y + (ch - Inches(0.55)) // 2, Inches(0.55), Inches(0.55), str(i + 1), 18, True, M.WHITE,
               M.PP_ALIGN.CENTER, M.MSO_ANCHOR.MIDDLE)
        M.text(s, L + Inches(0.95), y, CW - Inches(1.15), ch, n, 17 if len(n) <= 20 else 14, True, M.INK,
               anchor=M.MSO_ANCHOR.MIDDLE)


def _split_page(M, new, f, d, extra, ll, img, L, CW, TOP, BOT, tmp):
    """分割銷售方案：上面圖(分割圖或航照)、下面各區坪數單價，最後整售 vs 分割合計"""
    from pptx.util import Inches
    import marketing_deck_factory as mf
    s = new("分割銷售方案")
    rows, wu, whole, tot = mf.split_calc(M, f, d, extra.get("split") or [])
    show_sum = bool(whole and tot)
    rh = Inches(0.72)
    need = rh * len(rows) + (Inches(1.25) if show_sum else 0) + Inches(0.3)
    ih = max(Inches(3.0), BOT - TOP - need)
    pic = None
    if img and os.path.exists(img):
        pic = img
    elif ll:
        a = M.tile_map(ll[0], ll[1], 18, int(CW / 914400 * 200), int(ih / 914400 * 200), "PHOTO2")
        if a is not None:
            pic = os.path.join(tmp, "split_aerial.jpg")
            a.save(pic, quality=90)
    y = TOP
    if pic:
        M.box(s, L, y, CW, ih, M.WHITE, M.LINE)
        M.picture(s, pic, L + Inches(0.08), y + Inches(0.08), CW - Inches(0.16), ih - Inches(0.16), tmp, mode="contain")
        y += ih + Inches(0.2)
    for i, (name, a, u, tt, note) in enumerate(rows):
        col = M.RGBColor.from_string(mf.SPLIT_COLORS[i % 4])
        M.box(s, L, y, CW, rh - Inches(0.08), M.WHITE, M.LINE)
        M.box(s, L, y, Inches(0.14), rh - Inches(0.08), col, radius=False)
        M.text(s, L + Inches(0.3), y, Inches(2.6), rh - Inches(0.08), f"{name}　{a:g} 坪" if a else name, 16, True, M.INK,
               anchor=M.MSO_ANCHOR.MIDDLE)
        line = (f"{u:g} 萬/坪" if u else "") + (f"　約 {mf._wan(tt)}" if tt else "") + (f"（{note}）" if note else "")
        M.text(s, L + Inches(2.9), y, CW - Inches(3.0), rh - Inches(0.08), line, 15, True, M.NUM, anchor=M.MSO_ANCHOR.MIDDLE)
        y += rh
    if show_sum:
        diff = tot - whole
        M.gold(s, L, y + Inches(0.08), CW, Inches(1.1))
        M.text(s, L + Inches(0.3), y + Inches(0.12), CW - Inches(0.6), Inches(0.5),
               f"整售 {round(wu, 2):g} 萬/坪 約 {mf._wan(whole)}　｜　分割合計 約 {mf._wan(tot)}", 15, True, M.WHITE,
               anchor=M.MSO_ANCHOR.MIDDLE)
        M.text(s, L + Inches(0.3), y + Inches(0.6), CW - Inches(0.6), Inches(0.5),
               f"差額　{'+' if diff >= 0 else '-'}{mf._wan(abs(diff))}（{abs(diff) / whole * 100:.1f}%）", 18, True, M.WHITE,
               anchor=M.MSO_ANCHOR.MIDDLE)


def _facility_page(M, new, pdf, L, CW, TOP, BOT, tmp):
    """周邊機能：上面重要設施地圖、下面名稱距離兩欄"""
    import fitz
    from pptx.util import Inches
    import marketing_deck_street as ms
    doc = fitz.open(pdf)
    pg = doc[0]
    imgs = pg.get_image_info()
    if not imgs:
        raise ValueError("找不到地圖")
    r = fitz.Rect(max(imgs, key=lambda i: fitz.Rect(i["bbox"]).width * fitz.Rect(i["bbox"]).height)["bbox"])
    png = os.path.join(tmp, f"facility_map_{abs(hash(pdf)) % 100000}.png")
    pg.get_pixmap(matrix=fitz.Matrix(4, 4), clip=r, alpha=False).save(png)
    rows = ms.facility_rows(doc)[:12]
    m = re.search(r"週邊\s*(\d+)\s*公尺", pg.get_text())
    M.log("製作：周邊機能（重要設施）")
    s = new("周邊機能")
    half = (len(rows) + 1) // 2
    rh = Inches(0.46)
    list_h = half * rh + Inches(0.5) if rows else Inches(0.6)
    mh = BOT - TOP - list_h - Inches(0.45)
    M.box(s, L, TOP, CW, mh, M.WHITE, M.LINE)
    M.picture(s, png, L + Inches(0.08), TOP + Inches(0.08), CW - Inches(0.16), mh - Inches(0.16), tmp, mode="contain")
    y = TOP + mh + Inches(0.2)
    if m:
        M.text(s, L, y, CW, Inches(0.34), f"{m.group(1)} 公尺內重要設施", 14, True, M.SKY_DK)
    y += Inches(0.4)
    if not rows:
        M.text(s, L, y, CW, Inches(0.5), "（重要設施清單讀取不到，請看上圖）", 14, True, M.INK)
    cw = (CW - Inches(0.2)) // 2
    for i, (no, name, dist) in enumerate(rows):
        x = L + (cw + Inches(0.2)) * (i // half)
        yy = y + rh * (i % half)
        M.box(s, x, yy + (rh - Inches(0.32)) // 2, Inches(0.32), Inches(0.32), M.SKY)
        M.text(s, x, yy + (rh - Inches(0.32)) // 2, Inches(0.32), Inches(0.32), no, 10, True, M.WHITE, M.PP_ALIGN.CENTER,
               M.MSO_ANCHOR.MIDDLE)
        M.text(s, x + Inches(0.42), yy, cw - Inches(1.3), rh, name, 13 if len(name) <= 12 else 11, True, M.INK,
               anchor=M.MSO_ANCHOR.MIDDLE)
        M.text(s, x + cw - Inches(0.9), yy, Inches(0.9), rh, f"{dist} m" if dist else "", 13, True, M.NUM, M.PP_ALIGN.RIGHT,
               M.MSO_ANCHOR.MIDDLE)
    M.text(s, L, BOT - Inches(0.3), CW, Inches(0.28), "資料來源：重要環境設施查詢（僅供參考）", 10, False, M.INK)


# ---------------------------------------------------------------- 12-16 工業版 A4 直式專用頁(橫式在 marketing_deck_factory)
def _ind_basics(M, new, mf, f, d, L, CW, TOP, BOT, card, navy):
    """基本資訊：上面六格大字(開價、土地、建物或分區…)、中間廠房規格兩欄、下面訴求重點"""
    from pptx.util import Inches
    s = new("基本資訊")
    main_p, unit_p = mf._price_text(M, f, d)
    stats = dict(mf._stats(f, d))
    cards = [(f["price_label"], f["price"] or "—", f["price_unit"] if f["price"] else "")]
    for k in ("土地面積", "建物面積", "使用分區", "建蔽／容積", "臨路寬度", "面寬／深度", "屋齡"):
        if len(cards) >= 6:
            break
        v = stats.get(k)
        if not v:
            continue
        if k in ("土地面積", "建物面積"):
            cards.append((k, v.replace(" 坪", ""), "坪"))
        else:
            cards.append((k, _short_dims(v) if k == "面寬／深度" else v, ""))
    shown = {k for k, *_ in cards}
    cw, chh, g = (CW - Inches(0.2)) // 2, Inches(1.05), Inches(0.14)
    for i, (k, v, u) in enumerate(cards):
        x, yy = L + (cw + Inches(0.2)) * (i % 2), TOP + (chh + g) * (i // 2)
        M.box(s, x, yy, cw, chh, M.WHITE, M.LINE)
        if i == 0:
            M.gold(s, x, yy, Inches(0.1), chh, radius=False)
        else:
            M.box(s, x, yy, Inches(0.1), chh, M.SKY, radius=False)
        M.text(s, x + Inches(0.25), yy + Inches(0.07), cw - Inches(0.3), Inches(0.32), k, 14, True, M.INK)
        tb = M.text(s, x + Inches(0.25), yy + Inches(0.4), cw - Inches(0.3), Inches(0.58), str(v),
                    28 if len(str(v)) <= 7 else 19, True, M.GOLD_LO if i == 0 else M.NUM, anchor=M.MSO_ANCHOR.MIDDLE)
        if u:
            r_ = tb.text_frame.paragraphs[0].add_run()
            r_.text = f" {u}"
            M._font(r_, 13, True, M.INK)
    yy = TOP + (chh + g) * ((len(cards) + 1) // 2) + Inches(0.05)
    rows = [(k, v) for k, v in mf._stats(f, d) if k not in shown]
    if unit_p:
        rows.insert(0, ("建物單價" if mf.is_plant(f) else "土地單價", unit_p))
    if rows:
        half = (len(rows) + 1) // 2
        rh = Inches(0.55)
        _grid_rows(M, s, rows, L, yy, CW, yy + rh * half)
        yy += rh * half + Inches(0.3)
    pts = (f.get("points") or [])[:5] or ["（請在物件編輯器填寫「訴求重點」）"]
    M.text(s, L, yy, CW, Inches(0.42), "訴求重點" if card else "物件特色", 18, True, navy if card else M.SKY_DK)
    yy += Inches(0.5)
    while len(pts) > 1 and (BOT - yy) // len(pts) < Inches(0.55):     # 放不下就少列幾點(不擠成一團)
        pts = pts[:-1]
    each = min(Inches(0.95), (BOT - yy) // max(1, len(pts)))
    for i, p_ in enumerate(pts):
        M.gold(s, L, yy + (each - Inches(0.44)) // 2, Inches(0.44), Inches(0.44), oval=True)
        M.text(s, L, yy + (each - Inches(0.44)) // 2, Inches(0.44), Inches(0.44), str(i + 1), 15, True, M.WHITE,
               M.PP_ALIGN.CENTER, M.MSO_ANCHOR.MIDDLE)
        M.box(s, L + Inches(0.6), yy + Inches(0.05), CW - Inches(0.6), each - Inches(0.1), M.WHITE, M.LINE)
        M.text(s, L + Inches(0.75), yy, CW - Inches(0.9), each, p_, 16 if len(p_) <= 30 else 13, True, M.INK,
               anchor=M.MSO_ANCHOR.MIDDLE)
        yy += each


def _law_page(M, new, mf, f, d, extra, L, CW, TOP, BOT, card, navy):
    """法規與應注意事項：上面分區、建蔽容積、工廠登記…一格一格，下面應注意事項"""
    from pptx.util import Inches
    s = new("法規與應注意事項" if not card else "法規注意事項")
    y = TOP
    for k, v in mf._law_rows(f, d):
        M.box(s, L, y, CW, Inches(0.88), M.WHITE, M.LINE, radius=False)
        M.box(s, L, y, Inches(0.1), Inches(0.88), M.SKY, radius=False)
        M.text(s, L + Inches(0.3), y + Inches(0.05), CW - Inches(0.4), Inches(0.32), k, 13, True, M.SKY_DK)
        M.text(s, L + Inches(0.3), y + Inches(0.36), CW - Inches(0.4), Inches(0.46), v, 18 if len(v) <= 30 else 14, True, M.INK,
               anchor=M.MSO_ANCHOR.MIDDLE)
        y += Inches(1.0)
    y += Inches(0.1)
    notes = [ln.strip() for ln in str(extra.get("notes") or "").splitlines() if ln.strip()]
    body = "\n".join("• " + n for n in notes) or "（請洽專案人員確認可進駐行業別、環保與水保規定）"
    ph = min(BOT - y, max(Inches(1.6), M._wrap_h(body, 17, CW - Inches(0.5)) + Inches(1.0)))   # 框跟著內容長，不留一大片空白
    M.box(s, L, y, CW, ph, M.PANEL, M.LINE, radius=False)
    M.text(s, L + Inches(0.25), y + Inches(0.12), CW - Inches(0.5), Inches(0.45), "應注意事項", 20, True, navy if card else M.SKY_DK)
    M.text(s, L + Inches(0.25), y + Inches(0.7), CW - Inches(0.5), ph - Inches(0.85), body, 17, True, M.INK)


def _neighbors_page(M, new, items, L, CW, TOP, BOT):
    """周邊廠商：2 公里內家數、主要產業長條、最近的工廠清單"""
    from collections import Counter
    from pptx.util import Inches
    s = new("周邊廠商")
    M.text(s, L, TOP, CW, Inches(0.5), f"半徑 2 公里內共 {len(items)} 家登記工廠", 20, True, M.SKY_DK)
    y = TOP + Inches(0.7)
    M.text(s, L, y, CW, Inches(0.4), "主要產業", 16, True, M.INK)
    y += Inches(0.45)
    top = Counter(c for _, _, c in items if c).most_common(6)
    mx = top[0][1] if top else 1
    bw = CW - Inches(4.2)
    for name, n in top:
        M.text(s, L, y, Inches(3.3), Inches(0.5), name.replace("製造業", ""), 14, True, M.INK, anchor=M.MSO_ANCHOR.MIDDLE)
        M.box(s, L + Inches(3.3), y + Inches(0.1), max(Inches(0.1), bw * n // mx), Inches(0.3), M.SKY, radius=False)
        M.text(s, L + Inches(3.38) + bw * n // mx, y, Inches(0.8), Inches(0.5), str(n), 14, True, M.INK, anchor=M.MSO_ANCHOR.MIDDLE)
        y += Inches(0.55)
    y += Inches(0.25)
    M.text(s, L, y, CW, Inches(0.4), "最近的工廠", 16, True, M.INK)
    y += Inches(0.45)
    rh = Inches(0.56)
    n_ = max(0, min(10, int((BOT - Inches(0.45) - y) // rh)))
    for dist, name, cat in items[:n_]:
        M.box(s, L, y, CW, rh - Inches(0.06), M.WHITE, M.LINE, radius=False)
        M.text(s, L + Inches(0.1), y, Inches(3.6), rh - Inches(0.06), name, 13 if len(name) <= 16 else 11, True, M.INK,
               anchor=M.MSO_ANCHOR.MIDDLE)
        M.text(s, L + Inches(3.75), y, CW - Inches(4.85), rh - Inches(0.06), cat.replace("製造業", ""), 11, False, M.INK,
               anchor=M.MSO_ANCHOR.MIDDLE)
        M.text(s, L + CW - Inches(1.05), y, Inches(0.95), rh - Inches(0.06), f"{dist} 米", 12, True, M.SKY_DK, M.PP_ALIGN.RIGHT,
               M.MSO_ANCHOR.MIDDLE)
        y += rh
    M.text(s, L, BOT - Inches(0.32), CW, Inches(0.3), "資料來源：經濟部生產中工廠清冊（距離依登記地址定位推估）", 10, False, M.INK)


def _team_page(M, new, mf, f, phones, show_agents, L, CW, TOP, BOT, card, navy):
    """專案團隊：免費諮詢服務＋本案承辦(公司 LOGO、電話在封底)"""
    from pptx.util import Inches
    s = new("專案團隊")
    y = TOP + Inches(0.2)
    M.text(s, L, y, CW, Inches(0.6), "富住通商用不動產　大型工業地產團隊", 22, True, navy if card else M.SKY_DK,
           M.PP_ALIGN.CENTER, M.MSO_ANCHOR.MIDDLE)
    y += Inches(0.9)
    bh = Inches(0.62) * len(mf.SERVICES) + Inches(0.9)
    M.box(s, L, y, CW, bh, M.PANEL, M.LINE)
    M.text(s, L + Inches(0.3), y + Inches(0.15), CW - Inches(0.6), Inches(0.5), "免費諮詢服務", 20, True, navy if card else M.SKY_DK)
    for i, v in enumerate(mf.SERVICES):
        yy = y + Inches(0.75) + Inches(0.62) * i
        M.gold(s, L + Inches(0.35), yy + Inches(0.13), Inches(0.3), Inches(0.3), oval=True)
        M.text(s, L + Inches(0.85), yy, CW - Inches(1.2), Inches(0.56), v, 18, True, M.INK, anchor=M.MSO_ANCHOR.MIDDLE)
    y += bh + Inches(0.5)
    agents = [(nm, phones.get(nm, "")) for nm in f["agents"][:3]] if show_agents else []
    if agents:
        M.text(s, L, y, CW, Inches(0.5), "本案承辦", 20, True, navy if card else M.SKY_DK)
        y += Inches(0.6)
    for nm, ph in agents:
        M.box(s, L, y, CW, Inches(0.8), M.WHITE, M.LINE)
        M.text(s, L + Inches(0.3), y, Inches(2.8), Inches(0.8), nm, 24, True, M.INK, anchor=M.MSO_ANCHOR.MIDDLE)
        M.text(s, L + Inches(3.1), y, CW - Inches(3.4), Inches(0.8), ph, 24, True, M.NUM, anchor=M.MSO_ANCHOR.MIDDLE)
        y += Inches(0.95)
    M.text(s, L, BOT - Inches(0.5), CW, Inches(0.45), f"{M.COMPANY}　{M.COMPANY_TEL}", 16, True, M.INK, M.PP_ALIGN.CENTER,
           M.MSO_ANCHOR.MIDDLE)
