"""📣 PO 到公司 FB 社團(2026-12-01)：整理貼文文字＋行銷簡報「分享版」每頁圖，交給主程式放剪貼簿、開資料夾、開社團。
不自動操作臉書(使用者選 A：自己貼上、自己按發佈；臉書帳號零風險)。

社團：商仲物件討論區(公司內部私密社團)。同事貼文格式：
  ～標題～ / 類別：買賣或租賃 / 產品： / 區域：(只寫鄉鎮市區，詳細地址在簡報圖裡) / 說明： / 店別： / 承辦人(電話)：
照片：7.行銷簡報\\分享版 的每頁 PNG(沒有業務人員姓名電話；同事會拿去給客戶看，自己加)。
沒有 PNG 就從分享版 PDF 轉一次(放同一個資料夾)，然後打開那個資料夾讓使用者自己選、拖進臉書(使用者 12-01：不要搞複雜)。

用法：python fb_post.py <案件資料夾> --area 仁武區 --base-dir <主程式資料夾>
輸出：一般訊息直接印；給主程式的 TEXT:<貼文檔> DIR:<圖片資料夾> OK:/WARN:/FAIL: 開頭
"""
import glob
import json
import os
import re
import shutil
import sys

# 打包版的 python_embedded 有 ._pth，不會自動把本資料夾加進 sys.path(12-02：No module named 'marketing_deck')
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

MAX_PICS = 30
INDENT = "　　　"           # 「說明：」第二行起對齊(全形空白)


BR = " ⏎ "            # 多行的 FAIL/WARN 換行改成這個(主程式一行一行讀，換回換行再顯示)


def say(t):
    if t[:5] in ("FAIL:", "WARN:"):
        t = t.replace("\n", BR)
    try:
        print(t, flush=True)
    except UnicodeEncodeError:                 # 主控台是 cp950(印不出 ⏎ 等字)→ 換成印得出的
        print(t.replace(BR, " / ").encode("cp950", "replace").decode("cp950"), flush=True)


# ───────────────────────── 文字 ─────────────────────────

def _g(d, k):
    return str(d.get(k) or "").strip()


def is_rent(d):
    return "租" in _g(d, "交易類型")


def product(d):
    """產品：型式(土地帶用途，例 土地（農地）)"""
    t = _g(d, "型式") or _g(d, "用途")
    use = _g(d, "用途")
    if t == "土地" and use and use != "土地":
        return f"土地（{use}）"
    return t


def price_line(d):
    if is_rent(d):
        r = _g(d, "租金")
        if not r:
            return ""
        s = f"租金：{r}萬/月"
        if _g(d, "押金"):
            s += f"（押金{_g(d, '押金')}）"
        return s
    p = _g(d, "總價")
    return f"總價：{p}萬" if p else ""


def desc_lines(d):
    """說明：訴求重點一行一點(拿掉「一、」「1.」這種編號前面的空白，保留編號)"""
    txt = _g(d, "訴求重點")
    lines = [re.sub(r"\s+", " ", x).strip() for x in txt.splitlines()]
    return [x for x in lines if x]


def store_short(s):
    s = (s or "").strip()
    return s[:-1] if s.endswith("店") and len(s) > 1 else s


def build_text(d, area, contacts, card_url=""):
    """contacts＝{姓名: (店別, 電話)}；card_url＝你的電子名片網址(承辦人有你本人才給)。回傳貼文文字"""
    title = _g(d, "案名") or ("租賃物件" if is_rent(d) else "出售物件")
    out = [f"～{title}～", f"類別：{'租賃' if is_rent(d) else '買賣'}"]
    if product(d):
        out.append(f"產品：{product(d)}")
    if area:
        out.append(f"區域：{area}")                  # ★只寫鄉鎮市區(使用者 12-01：詳細地址在簡報圖裡)
    if price_line(d):
        out.append(price_line(d))
    ds = desc_lines(d)
    if ds:
        out.append("說明：" + ds[0])
        out += [INDENT + x for x in ds[1:]]
    names = [n for n in (d.get("承辦人列表") or []) if n]
    stores = []
    for n in names:
        st = store_short((contacts.get(n) or ("", ""))[0])
        if st and st not in stores:
            stores.append(st)
    if stores:
        out.append("店別：" + "、".join(stores))
    if names:
        out.append("承辦人(電話)：" + "、".join(
            f"{n} {contacts[n][1]}" if contacts.get(n) and contacts[n][1] else n for n in names))
    if card_url:
        out.append(f"📇 我的電子名片：{card_url}")       # 12-03 阿生地圖的電子名片(承辦人有你本人才加)
    return "\n".join(out)


# ───────────────────────── 通訊錄 ─────────────────────────

def _fmt_phone(ph):
    ph = str(ph or "").strip().split(".")[0]
    if ph.isdigit() and not ph.startswith("0"):
        ph = "0" + ph
    if len(ph) == 10 and ph.startswith("09"):
        ph = f"{ph[:4]}-{ph[4:7]}-{ph[7:]}"
    return ph


def contacts_from_rows(rows, names):
    """通訊錄每一列(店別/職稱/姓名/電話/編號；店別是合併儲存格 → 往下沿用上一列) → {姓名: (店別, 電話)}"""
    head, store, out = None, "", {}
    for row in rows:
        c = ["" if x is None else str(x).strip() for x in row]
        if head is None:
            if "姓名" in c and "電話" in c:
                head = {k: c.index(k) for k in ("姓名", "電話")}
                head["店別"] = c.index("店別") if "店別" in c else None
            continue
        if head["店別"] is not None and len(c) > head["店別"] and c[head["店別"]]:
            store = c[head["店別"]]
        nm = c[head["姓名"]] if len(c) > head["姓名"] else ""
        if nm in names and nm not in out:
            out[nm] = (store, _fmt_phone(c[head["電話"]] if len(c) > head["電話"] else ""))
    return out


def lookup_contacts(names, base_dir=""):
    here = os.path.dirname(os.path.abspath(__file__))
    # 主程式資料夾的通訊錄(雲端同步下載的放這裡)優先，再找程式旁邊的
    paths = ([os.path.join(base_dir, "通訊錄.xlsx"), os.path.join(base_dir, "_internal", "通訊錄.xlsx")] if base_dir else []) + \
        [os.path.join(here, "通訊錄.xlsx"), os.path.join(os.path.dirname(here), "通訊錄.xlsx")]
    path = next((p for p in paths if os.path.exists(p)), None)
    if not path or not names:
        return {}
    try:
        import openpyxl
        ws = openpyxl.load_workbook(path, data_only=True).worksheets[0]     # 不用 read_only：合併儲存格才讀得到
        return contacts_from_rows(ws.iter_rows(values_only=True), set(names))
    except Exception as e:
        say(f"WARN:讀通訊錄失敗（{e}），承辦人電話請自己補")
        return {}


# ───────────────────────── 簡報圖 ─────────────────────────

def _page_no(p):
    m = re.search(r"_第(\d+)頁\.png$", p)
    return int(m.group(1)) if m else 0


def share_dir(folder):
    return os.path.join(folder, "7.行銷簡報", "分享版")


def _tag(p):
    try:
        import marketing_deck as MD
        return MD.file_tag(p)
    except Exception:
        return None


def share_tags(folder):
    """這個資料夾分享版有哪幾種版面(A4橫式/16比9/A4直式；以前沒加版面字樣的不算)"""
    order = ["A4直式", "A4橫式", "16：9"]
    ts = {_tag(p) for p in _share_files(folder, "pdf") + _share_files(folder, "pptx")} - {None}
    return sorted(ts, key=lambda t: order.index(t) if t in order else 9)


def _share_files(folder, ext, tag=None):
    """7.行銷簡報 本層和 分享版\\ 裡的分享版檔(舊版資料夾不算；~$ 是 PowerPoint 開著的暫存檔)"""
    deck = os.path.join(folder, "7.行銷簡報")
    dirs = [os.path.join(deck, t) for t in ("A4橫式", "16：9", "A4直式")] + [deck, share_dir(folder)]   # 12-03 新結構：7.行銷簡報 底下每種版面一個資料夾
    return [p for d in dirs for p in glob.glob(os.path.join(glob.escape(d), "*-分享版." + ext))
            if not os.path.basename(p).startswith("~$") and (tag is None or _tag(p) == tag)]


def share_mtime(folder):
    """這個資料夾分享版(PPT 或 PDF)最新的時間；沒有回 -1"""
    fs = _share_files(folder, "pdf") + _share_files(folder, "pptx")
    return max((os.path.getmtime(p) for p in fs), default=-1)


def latest_share_pdf(folder, convert=True, tag=None):
    """最新的分享版 PDF。PPT 比 PDF 新(剛重做、PDF 還沒轉或轉失敗)或只有 PPT → 用 PowerPoint 轉一份
    (convert=False 不轉，回 None)。★12-02 回報：只剩新 PPT 時不能拿舊 PDF 的圖。都沒有回 None"""
    pdfs, ppts = _share_files(folder, "pdf", tag), _share_files(folder, "pptx", tag)
    pdf = max(pdfs, key=os.path.getmtime) if pdfs else None
    ppt = max(ppts, key=os.path.getmtime) if ppts else None
    if pdf and not (ppt and os.path.getmtime(ppt) > os.path.getmtime(pdf) + 60):
        return pdf
    if not ppt or not convert:
        return None
    say("分享版 PPT 比 PDF 新（或還沒有 PDF），先轉成 PDF…")
    try:
        import marketing_deck as MD
        return MD.export_pdf(ppt)
    except Exception as e:
        say(f"WARN:分享版 PPT 轉 PDF 失敗（{e}），請用 PowerPoint 打開分享版 PPT 另存 PDF")
    return None


def share_pngs(pdf, out_dir):
    """out_dir 裡這份 PDF 的每頁圖(<檔名>_第01頁.png…)；比 PDF 舊很多(簡報重做過)算沒有"""
    stem = os.path.splitext(os.path.basename(pdf))[0]
    pngs = sorted(glob.glob(os.path.join(glob.escape(out_dir), glob.escape(stem) + "_第*頁.png")), key=_page_no)
    if pngs and min(os.path.getmtime(p) for p in pngs) < os.path.getmtime(pdf) - 300:
        return []
    return pngs


def render_pdf(pdf, out_dir, width=1920):
    """分享版 PDF 每頁轉成圖，放 out_dir：<檔名>_第01頁.png…(跟行銷簡報產生器一樣的名字和大小)"""
    import fitz
    os.makedirs(out_dir, exist_ok=True)
    stem = os.path.splitext(os.path.basename(pdf))[0]
    out = []
    with fitz.open(pdf) as doc:
        for i, page in enumerate(doc, 1):
            z = width / page.rect.width
            p = os.path.join(out_dir, f"{stem}_第{i:02d}頁.png")
            page.get_pixmap(matrix=fitz.Matrix(z, z), alpha=False).save(p)
            out.append(p)
    return out


def deck_roots(folder, base_dir=""):
    """行銷簡報可能存在兩個地方：案件匯出過 → 存「匯出資料夾」(跟行銷簡報產生器同一套 find_export_dir)，不然存案件資料夾。
    ★12-01 雷：只看案件資料夾 → 簡報重做後新的在匯出資料夾(Dropbox)，PO 抓到舊的"""
    roots = [folder]
    try:
        import marketing_deck as MD
        exp = MD.find_export_dir(folder, base_dir or os.path.dirname(folder))
        if exp and os.path.normcase(os.path.abspath(exp)) != os.path.normcase(os.path.abspath(folder)):
            roots.append(exp)
    except Exception:
        pass
    return roots


def pick_root(roots):
    """哪個資料夾的分享版最新就用哪個(PPT 也算：工作資料夾剛重做只有 PPT，不能跑去用匯出資料夾的舊 PDF)；都沒有回第一個"""
    best, best_t = roots[0], -1
    for r in roots:
        t = share_mtime(r)
        if t > best_t:
            best, best_t = r, t
    return best


def ensure_share_pngs(folder, base_dir="", tag=None):
    """使用者 12-01：按 PO 時檢查 7.行銷簡報\\分享版 有沒有 PNG，沒有就從分享版 PDF 轉一次(放同一個資料夾)。
    案件資料夾、匯出資料夾都找，用分享版比較新的那邊。回傳 (分享版資料夾, 圖[])；沒有分享版回 (資料夾, [])"""
    folder = pick_root(deck_roots(folder, base_dir))
    out_dir = os.path.join(folder, "7.行銷簡報", tag, "分享版圖片") if tag else share_dir(folder)
    pdf = latest_share_pdf(folder, tag=tag)
    if not pdf:
        return out_dir, []
    try:                                                 # 圖放哪跟行銷簡報產生器同一套(新結構 <版面>/分享版圖片；舊結構 分享版/<版面>)
        import marketing_deck as MD
        out_dir = MD.png_dir_for(pdf) or out_dir
    except Exception:
        pass
    pngs = share_pngs(pdf, out_dir)
    if not pngs:
        say("分享版還沒有每頁圖，從 PDF 轉…")
        pngs = render_pdf(pdf, out_dir)
    return out_dir, pngs


def text_path_for(folder):
    """貼文文字暫存檔(不放進分享版資料夾，免得選圖時混在一起)"""
    tmp = os.environ.get("TEMP") or os.path.expanduser("~")
    d = os.path.join(tmp, "landreg_fb_post")
    os.makedirs(d, exist_ok=True)
    return os.path.join(d, re.sub(r'[\\/:*?"<>|]', "", os.path.basename(folder.rstrip("\\/")))[:60] + "_貼文.txt")


# ───────────────────────── main ─────────────────────────

def main(argv):
    import argparse
    ap = argparse.ArgumentParser()
    ap.add_argument("folder")
    ap.add_argument("--area", default="")
    ap.add_argument("--base-dir", default="")
    ap.add_argument("--page", default="", help="要 PO 哪種版面(A4直式/A4橫式/16：9)；有好幾種沒指定 → 印 CHOOSE: 讓主程式問")
    a = ap.parse_args(argv)
    try:
        with open(os.path.join(a.folder, "4.其他相關", "data_final.json"), encoding="utf-8") as f:
            d = json.load(f)
    except FileNotFoundError:
        say("FAIL:這個案件還沒有物件資料（請先在物件編輯器填好、存檔）")
        return 1
    # 12-02 使用者：一次做了好幾種版面 → PO 社團用哪一種由使用者自己選
    tags = share_tags(pick_root(deck_roots(a.folder, a.base_dir)))
    page = {"16比9": "16：9", "16:9": "16：9"}.get(a.page, a.page)
    tag = page if page in tags else None
    if len(tags) > 1 and not tag:
        say("CHOOSE:" + "|".join(tags))
        return 2
    if not tag and tags:
        tag = tags[0]
    pic_dir, pngs = ensure_share_pngs(a.folder, a.base_dir, tag)
    n = len(pngs)
    if not n:
        say("FAIL:7.行銷簡報 裡沒有「分享版」簡報。\n請先做行銷簡報（要勾「放業務人員」才會另做一份分享版），做好再按一次。")
        return 1
    names = [x for x in (d.get("承辦人列表") or []) if x]
    contacts = lookup_contacts(names, a.base_dir)
    try:
        import my_card
        card = my_card.for_agents(names)
    except Exception:
        card = None
    text = build_text(d, a.area, contacts, (card or {}).get("url", ""))
    miss = [x for x in names if not (contacts.get(x) or ("", ""))[1]]
    if miss:
        say(f"WARN:通訊錄找不到 {'、'.join(miss)} 的電話，貼上後請自己補")
    if not names:
        say("WARN:物件資料沒有承辦人，貼上後請自己補承辦人和電話")
    tp = text_path_for(a.folder)
    with open(tp, "w", encoding="utf-8") as f:
        f.write(text)
    say(f"TEXT:{tp}")
    say(f"DIR:{os.path.normpath(pic_dir)}")      # 匯出紀錄存的路徑是 / 和 \ 混著，統一成 \ 再給檔案總管
    say(f"OK:貼文文字已準備好，簡報圖 {n} 張")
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
