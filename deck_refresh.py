"""行銷簡報 PPT 手動改過 → 用到時才補轉 PDF/每頁圖(使用者 12-11：簡單就好，不要背景監看、不要自動同步)。

- stale(folder)：7.行銷簡報 裡 PPT 比 PDF 新(或沒有 PDF)的簡報
- refresh(folder, say)：把這些重轉 PDF；原本有每頁圖的也重出圖
- share_stale/gate：個人版 PPT 比分享版新 → 動手前跳窗，可按「打開分享版去改」(分享版不會自動跟著改)
匯出、第 10 步送過去時呼叫；PO 社團(fb_post.latest_share_pdf)本來就會補轉；分享給同事直接拿 PPT 做，不受影響。"""
import glob
import os

SLACK = 60          # 秒；PPT 比 PDF 新超過這個才算改過(轉檔本身會差幾秒)
TAGS = ("A4橫式", "16：9", "A4直式")


def _deck_dirs(folder):
    deck = os.path.join(folder, "7.行銷簡報")
    return [d for d in [deck] + [os.path.join(deck, t) for t in TAGS] + [os.path.join(deck, "分享版")]
            if os.path.isdir(d)]


def _ppts(folder):
    out = []
    for d in _deck_dirs(folder):
        for p in glob.glob(os.path.join(glob.escape(d), "*.pptx")):
            if not os.path.basename(p).startswith("~$"):
                out.append(p)
    return out


def stale(folder):
    """PPT 比同名 PDF 新(超過 SLACK 秒)或沒有 PDF → 要重轉的 PPT 清單"""
    out = []
    for p in _ppts(folder):
        pdf = os.path.splitext(p)[0] + ".pdf"
        try:
            if not os.path.exists(pdf) or os.path.getmtime(p) > os.path.getmtime(pdf) + SLACK:
                out.append(p)
        except OSError:
            pass
    return out


def _png_dirs(pdf):
    """這份 PDF 原本有每頁圖的資料夾(簡報旁邊、個人版圖片\\、分享版圖片\\)"""
    d = os.path.dirname(pdf)
    stem = os.path.splitext(os.path.basename(pdf))[0]
    out = []
    for x in (d, os.path.join(d, "個人版圖片"), os.path.join(d, "分享版圖片")):
        if glob.glob(os.path.join(glob.escape(x), glob.escape(stem) + "_第*頁.png")):
            out.append(x)
    return out


def refresh(folder, say=print):
    """重轉 stale 的簡報；回 (成功數, 失敗數)"""
    todo = stale(folder)
    if not todo:
        return 0, 0
    import marketing_deck as MD
    ok = bad = 0
    for p in todo:
        name = os.path.basename(p)
        say(f"簡報改過了，重新轉 PDF：{name}")
        try:
            pdf = MD.export_pdf(p)
        except Exception:
            pdf = None
        if not pdf:
            bad += 1
            say(f"[警告] {name} 轉 PDF 失敗（可能正被 PowerPoint 打開或沒裝 PowerPoint），PDF 還是舊的")
            continue
        ok += 1
        dirs = _png_dirs(pdf)
        try:                                   # 分享版 PDF 在 7.行銷簡報 本層、圖在 <版面>\分享版圖片(行銷簡報產生器同一套)
            pd = MD.png_dir_for(pdf)
            stem = os.path.splitext(os.path.basename(pdf))[0]
            if pd and pd not in dirs and glob.glob(os.path.join(glob.escape(pd), glob.escape(stem) + "_第*頁.png")):
                dirs.append(pd)
        except Exception:
            pass
        for d in dirs:
            try:
                MD.export_png(pdf, out_dir=None if d == os.path.dirname(pdf) else d)
            except Exception as e:
                say(f"[警告] 每頁圖沒更新成功（{e}）")
    return ok, bad


def run_pumped(folder, say, pump):
    """在背景執行 refresh，主畫面照樣會動(pump＝畫面更新函式)；訊息回到主畫面才印"""
    import threading
    import time
    q, res = [], []
    t = threading.Thread(target=lambda: res.append(refresh(folder, q.append)), daemon=True)
    t.start()
    while t.is_alive() or q:
        while q:
            say(q.pop(0))
        pump()
        time.sleep(0.1)
    return res[0] if res else (0, 0)


def _share_of(p):
    """個人版 PPT 對應的分享版：12-10 起分享版放 7.行銷簡報 本層(個人版在 7.行銷簡報\\<版面>\\)；以前放同資料夾"""
    stem = os.path.basename(p)[:-len("-個人版.pptx")] + "-分享版.pptx"
    d = os.path.dirname(p)
    cands = [os.path.join(d, stem)]
    if os.path.basename(d) in TAGS and os.path.basename(os.path.dirname(d)) == "7.行銷簡報":
        cands.insert(0, os.path.join(os.path.dirname(d), stem))
    return next((c for c in cands if os.path.exists(c)), None)


def share_stale(folder):
    """個人版 PPT 比分享版新(手動改過個人版) → [(版面, 個人版路徑, 分享版路徑)]"""
    out = []
    for p in _ppts(folder):
        b = os.path.basename(p)
        if not b.endswith("-個人版.pptx"):
            continue
        sh = _share_of(p)
        try:
            if sh and os.path.getmtime(p) > os.path.getmtime(sh) + SLACK:
                tag = os.path.basename(os.path.dirname(p))
                out.append((tag if tag in TAGS else "簡報", p, sh))
        except OSError:
            pass
    return out


def share_notes(folder):
    """提醒文字清單(訊息欄用)"""
    return [f"{t} 的個人版改過了，分享版沒有跟著改（分享版是 PO 社團用的）。要一樣的話，請在分享版也改一次。"
            "（重做行銷簡報會照物件資料重新產生，手改的內容不會留在新的裡面）"
            for t, _p, _s in share_stale(folder)]


def _open(p):
    try:
        os.startfile(p)
        return True
    except Exception:
        return False


def _case_of(path):
    """簡報檔所在案件資料夾(7.行銷簡報 的上一層)"""
    d = os.path.dirname(os.path.abspath(path))
    while d and os.path.basename(d) != "7.行銷簡報":
        nd = os.path.dirname(d)
        if nd == d:
            return None
        d = nd
    return os.path.dirname(d) if d else None


def _agents(case_dir, base_dir=""):
    """[(姓名, 電話)…]：物件資料的承辦人(做簡報時放上去的就是這幾位)"""
    import json
    with open(os.path.join(case_dir, "4.其他相關", "data_final.json"), encoding="utf-8") as f:
        d = json.load(f)
    names = [x for x in (d.get("承辦人列表") or []) if x][:3]
    try:
        import marketing_deck as MD
        phones = MD.lookup_phones(names, base_dir or os.path.dirname(case_dir))
    except Exception:
        phones = {}
    return [(nm, phones.get(nm, "")) for nm in names]


def _move_old_share(share, tag, stamp):
    """舊的分享版 PPT/PDF/每頁圖 搬到 7.行銷簡報\\舊版\\<月日_時分秒>_<版面>_分享版\\(不刪)"""
    import shutil
    deck = os.path.dirname(share)
    while os.path.basename(deck) != "7.行銷簡報" and os.path.dirname(deck) != deck:
        deck = os.path.dirname(deck)
    dst = os.path.join(deck, "舊版", f"{stamp}_{tag}_分享版")
    os.makedirs(dst, exist_ok=True)
    stem = os.path.splitext(share)[0]
    files = [share, stem + ".pdf"]
    try:
        import marketing_deck as MD
        pd = MD.png_dir_for(stem + ".pdf")
    except Exception:
        pd = None
    for d in {x for x in (pd, os.path.dirname(share)) if x}:
        files += glob.glob(os.path.join(glob.escape(d), glob.escape(os.path.basename(stem)) + "_第*頁.png"))
    for f in files:
        if os.path.exists(f):
            shutil.move(f, os.path.join(dst, os.path.basename(f)))


def rebuild_share(personal, share, tag="簡報", base_dir="", say=print):
    """12-11 使用者：用個人版(含手改的內容)重做分享版：擦掉承辦人姓名電話、名片 QR，空下來的「專案人員：」也拿掉。
    舊分享版搬進舊版。回 True＝做好了"""
    import shutil
    import tempfile
    import time
    import deck_share as DS
    import marketing_deck as MD
    case = _case_of(personal)
    olds = _agents(case, base_dir) if case else []
    if not olds:
        say(f"[警告] {tag}：物件資料沒有承辦人，不知道要擦掉誰的姓名電話，分享版沒重做")
        return False
    tmpd = tempfile.mkdtemp(prefix="share_")
    try:
        tmp = os.path.join(tmpd, os.path.basename(share))
        n = DS.replace_in_pptx(personal, tmp, olds, ("", ""))
        if not n:
            say(f"[警告] {tag}：個人版裡找不到承辦人的姓名電話，分享版沒重做（請打開分享版自己改）")
            return False
        say(f"{tag}：用個人版重做分享版（擦掉姓名電話 {n} 處）…")
        try:
            _move_old_share(share, tag, time.strftime("%m%d_%H%M%S"))
        except PermissionError:
            say(f"[警告] {tag}：分享版正被 PowerPoint 打開，請先關掉再試")
            return False
        shutil.copy2(tmp, share)
    finally:
        shutil.rmtree(tmpd, ignore_errors=True)
    pdf = MD.export_pdf(share)
    if not pdf:
        say(f"[警告] {tag}：分享版 PPT 做好了，但轉 PDF 失敗（請用 PowerPoint 打開另存 PDF）")
        return True
    try:
        pngs = MD.export_png(pdf, out_dir=MD.png_dir_for(pdf))
        say(f"{tag}：分享版 PPT、PDF、每頁圖 {len(pngs)} 張都更新好了（舊的在 舊版 資料夾）")
    except Exception as e:
        say(f"[警告] {tag}：分享版每頁圖沒更新成功（{e}）")
    return True


def _progress(title, subtitle):
    """12-14 使用者：做的時候要有進度畫面 → 有 tk 主視窗就跳 deal_ui 的進度視窗；沒有(命令列)回 None"""
    try:
        import tkinter
        r = tkinter._default_root
        if not r:
            return None
        import deal_ui
        return deal_ui.Progress(r, title, subtitle, foot="做好這個視窗會自己關掉，接著繼續")
    except Exception:
        return None


def _tk_pump():
    try:
        import tkinter
        r = tkinter._default_root
        if r:
            r.update()
    except Exception:
        pass


def gate(folders, what, choice, say=print, pump=None, base_dir=""):
    """要匯出／送過去／PO 社團之前：個人版改過、分享版沒跟著改 → 跳窗問。
    choice(標題, 訊息, [(字, 顏色)…]) → 按鈕索引或 None。
    回 True＝照常繼續(重做好分享版、或照樣做)；False＝使用者去改分享版或關掉視窗(這次先不做)"""
    seen, items = set(), []
    for f in folders:
        for it in share_stale(f) if f else []:
            k = os.path.normcase(it[2])
            if k not in seen:
                seen.add(k)
                items.append(it)
    if not items or not choice:
        return True
    tags = "、".join(dict.fromkeys(t for t, _p, _s in items))
    msg = (f"{tags} 的個人版 PPT 改過了，分享版沒有跟著改。\n"
           "分享版是 PO 社團用的（拿掉了你的個人資料）。\n\n"
           "・用個人版重做分享版：照你改過的個人版，擦掉姓名電話、名片 QR 做成分享版（舊的搬到舊版資料夾）\n"
           "・打開分享版去改：自己在分享版改一次\n\n"
           "（重做行銷簡報會照物件資料重新產生，手改的內容不會留在新的裡面）")
    idx = choice("分享版沒跟著改", msg, [("用個人版重做分享版", "#55B092"), ("打開分享版去改", "#497DAD"),
                                    (f"照樣{what}", "#6B7280")])
    if idx == 0:
        import threading
        import time
        q, done = [], []

        def work():
            for t, p, sh in items:
                try:
                    rebuild_share(p, sh, t, base_dir, q.append)
                except Exception as e:
                    q.append(f"[警告] {t}：分享版沒重做成功（{e}）")
            done.append(1)
        prog = _progress("🎞 重做分享版中", f"照改過的個人版重做 {tags} 的分享版（約半分鐘）")
        th = threading.Thread(target=work, daemon=True)
        th.start()
        try:
            while th.is_alive() or q:
                while q:
                    t = q.pop(0)
                    say(t)
                    if prog:
                        prog.step(str(t).splitlines()[0])
                (pump or _tk_pump)()
                time.sleep(0.1)
        finally:
            if prog:
                prog.close()
        return True
    if idx == 1:
        for _t, _p, sh in items:
            _open(sh)
    return idx == 2                       # 按右上角關掉＝這次先不做
