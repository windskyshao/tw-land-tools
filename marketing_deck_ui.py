"""行銷簡報視窗：① 版型與版面 → ② 頁面內容(要哪些頁、用哪份資料，可預覽) → ③ 挑照片 → ④ 整理與確認。
pick() 回傳 (選用的照片清單, 輸出路徑, 版面, 版型, 專案人員, 封底, 色系, 頁面內容選擇) 或 None(取消)"""
import os
import sys
import queue
import threading
import tkinter as tk
try:
    import os as _os, sys as _sys
    _sys.path.insert(0, _os.path.dirname(_os.path.abspath(__file__)))
    import tk_textmenu as _tkm
    _tkm.auto()          # 輸入框/文字區右鍵：剪下、複製、貼上、全選
except Exception:
    pass
from tkinter import ttk, filedialog, messagebox

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
if SCRIPT_DIR not in sys.path:
    sys.path.insert(0, SCRIPT_DIR)
import deal_ui as ui
from PIL import Image, ImageOps, ImageTk


def _quiet_image_del():
    """12-10 使用者：做簡報時訊息欄出現一串「Exception ignored in: Image.__del__ … main thread is not in main loop」
    → 挑照片視窗關掉後(或在背景執行緒)才清縮圖，tk 已經不能用了；簡報照樣做好，只是訊息嚇人。
    清不掉就算了(這支程式做完就結束，不會累積)"""
    # 12-18 再加 tk.Variable：背景做預覽時清掉視窗的 StringVar 也會跳「RuntimeError: main thread is not in main loop」
    for cls in (tk.Image, getattr(ImageTk, "PhotoImage", None), tk.Variable):
        orig = getattr(cls, "__del__", None) if cls else None
        if not orig or getattr(orig, "_quiet", False):
            continue

        def safe(self, _orig=orig):
            try:
                _orig(self)
            except Exception:
                pass
        safe._quiet = True
        cls.__del__ = safe


_quiet_image_del()

INK = "#0F172A"
INK2 = "#1E293B"
MUTED = "#475569"      # 製作中的字(不用淡灰，仍看得清楚)
BLUE = "#0A6CDB"
BLUE_BG = "#EAF3FF"
USED = "#3E83B6"       # 有選用的框色(天空藍)
COVER = "#B88E3E"      # 封面(金)
UNUSED = "#CBD5E1"
LAYOUT = "#7C3AED"      # 格局平面圖(紫)，跟照片分類區隔


def _fit_dropdown(cb):
    """下拉選單別超出螢幕：每次打開前依選單上方/下方剩下的空間，決定一次顯示幾項(其餘用捲軸)"""
    def fit():
        try:
            import tkinter.font as tkfont
            pop = cb.tk.eval(f"ttk::combobox::PopdownWindow {cb}")
            try:
                f_ = cb.tk.call(f"{pop}.f.l", "cget", "-font")
                row = tkfont.Font(root=cb, font=f_).metrics("linespace") + 2
            except Exception:
                row = int(30 * max(1.0, cb.winfo_fpixels("1i") / 96))
            sh = cb.winfo_screenheight()
            below = sh - (cb.winfo_rooty() + cb.winfo_height()) - 60      # 留工作列
            above = cb.winfo_rooty() - 20
            n = max(5, int(max(below, above) // row) - 1)
            cb.configure(height=min(len(cb.cget("values")), n))
        except Exception:
            cb.configure(height=10)
    cb.configure(postcommand=fit)


def _guard_sep(cb, v, p):
    """下拉選到分隔線 → 退回原本的分類"""
    from marketing_deck import CAT_SEP
    last = {"v": v.get()}

    def on_sel(e=None):
        if v.get() == CAT_SEP:
            v.set(last["v"])
        else:
            last["v"] = v.get()
    cb.bind("<<ComboboxSelected>>", on_sel, add="+")
GREEN = "#1B7F3B"
LAND_LIKE = ()    # 只有橫式設計的版型(選 A4 直式會做成 A4 橫式，marketing_deck.FLAT_ONLY)；土地 12-15、工業 12-16 起都有直式


def _md(t):
    """mtime → 「12/14」"""
    import time
    try:
        lt = time.localtime(t)
        return f"{lt.tm_mon}/{lt.tm_mday}"
    except Exception:
        return ""
GOLD_FG = "#8A6416"
ORANGE = "#B35400"
FAM = "Microsoft JhengHei"
EMOJI = "Segoe UI Emoji"


def pick(photos, facts, default_out, page="a4l", on_save=None, template="building", suggest="building", show_agents=True,
         back_cover=False, theme="fzt", get_sections=None, cover_style="A", cover_style_p="A", made=None, case_dir=None,
         preview=None, preview_bg=None):
    from marketing_deck import TEMPLATES
    try:
        import ctypes
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass
    root = tk.Tk()
    ui.apply(root)
    root.title("行銷簡報")
    try:
        _ico = os.path.join(getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__))), "icon_deck.ico")
        if not os.path.exists(_ico):
            _ico = os.path.join(os.path.dirname(os.path.abspath(__file__)), "installer", "art", "icon_deck.ico")
        root.iconbitmap(default=_ico)
    except Exception:
        pass
    sc = max(1.0, root.winfo_fpixels("1i") / 96)
    sw, sh = root.winfo_screenwidth(), root.winfo_screenheight()
    W, H = min(int(1180 * sc), sw - 60), min(int(900 * sc), sh - 90)
    W = ui.place_window(root, W, H, min_w=int(980 * sc))  # 放主程式左邊，不被它壓住(回傳實際寬度)
    if not TEMPLATES.get(template, (0, 0, 0, 0, False))[4]:
        template = "building"
    from marketing_deck import PAGES
    pages = [p for p in str(page or "").split(",") if p in PAGES] or ["a4l"]     # 12-02：版面可複選(「a4l,a4p」)
    state = {"page": pages[0], "pages": pages, "template": template, "out": default_out, "show_agents": show_agents,
             "back_cover": back_cover, "theme": theme, "sections": None, "sections_tp": None, "cover": cover_style or "A",
             "cover_p": cover_style_p or "A", "made": dict(made or {}),     # made＝{版面: 做過的時間}(12-14)
             "case_dir": case_dir, "added": []}

    def sel():
        from marketing_deck import sections_to_sel
        return sections_to_sel(state["sections"]) if state["sections"] else None

    def snapshot():
        chosen = [p for p in photos if p["cat"] != "不使用"]
        return (chosen, state["out"], ",".join(state["pages"]), state["template"], state["show_agents"], state["back_cover"],
                state["theme"], sel(), state["cover"], state["cover_p"])

    def finish():
        """產生：整份預覽看過、之後沒再改 → 附上預覽那份(不再重做一次)"""
        pv = state.get("preview") or {}
        pre = {}
        if pv.get("outs") and pv.get("sig") == _sig(photos, state):
            pre = {o["page"]: {"pptx": o["pptx"], "pdf": o.get("pdf"), "cover_pptx": o.get("cover_pptx")}
                   for o in pv["outs"]}                   # 12-18 cover_pptx＝第⑤步換過封面(就用這份時再換進簡報檔)
        return snapshot() + (pre,)

    def save():
        if on_save:
            on_save(",".join(state["pages"]), state["template"], state["show_agents"], state["back_cover"], state["theme"],
                    sel() or {}, state["cover"], state["cover_p"])

    # 12-18 使用者：預覽太久 → 第④步一進來就在背景(另一個程式)照現在的選擇先做；改了東西停 3 秒再重做
    bg = _BgPreview(preview_bg) if preview_bg else None
    state["_bg"] = bg
    if bg:
        tick_st = {"sig": None, "t": 0.0}

        def tick():
            import time as _t
            try:
                if not root.winfo_exists():
                    return
            except tk.TclError:
                return
            if state.get("_step") == 4:
                cur_sig = _sig(photos, state)
                if cur_sig != bg.sig:
                    if cur_sig != tick_st["sig"]:
                        tick_st.update(sig=cur_sig, t=_t.time())
                    elif _t.time() - tick_st["t"] >= 3:
                        from marketing_deck import pages_to_make
                        snap_ = snapshot()
                        pgs = pages_to_make(snap_[2], snap_[3])
                        first = state.get("preview_tab")
                        if first in pgs:                       # 上次看的那種先做
                            pgs = [first] + [x for x in pgs if x != first]
                        bg.start(cur_sig, snap_, pgs)
            root.after(1000, tick)
        root.after(1500, tick)
        root.bind("<Destroy>", lambda e: e.widget is root and (bg.stop(), state.get("_cbg") and state["_cbg"].stop()))
    step = 1
    while True:
        state["_step"] = step
        if step == 1:
            r = _step_template(root, facts, state, suggest, sc, W, photos)
            step = 2 if r == "next" else 0
        elif step == 2:
            if get_sections and state["sections_tp"] != state["template"]:     # 換了版型 → 單元不同，重新收集
                try:
                    state["sections"] = get_sections(state["template"])
                except Exception as e:
                    print(f"（收集頁面內容失敗：{e}）", flush=True)
                    state["sections"] = []
                state["sections_tp"] = state["template"]
            elif get_sections:
                # 12-17 使用者：改了檔名、剛放進資料夾，按上一步再下一步還是沒有 → 每次進來都重新找，已經勾好的照留
                try:
                    from marketing_deck import merge_sections
                    state["sections"] = merge_sections(state["sections"], get_sections(state["template"]), state["added"])
                except Exception as e:
                    print(f"（重新找檔案失敗：{e}）", flush=True)
                state["added"] = []
            if not state["sections"]:
                step = 3
                continue
            r = _step_sections(root, state, facts, sc, W)
            step = {"back": 1, "next": 3, "refresh": 2}.get(r, 0)
        elif step == 3:
            r = _step_photos(root, photos, facts, state, sc, W)
            step = {"back": 2 if state["sections"] else 1, "next": 4}.get(r, 0)
        elif step == 4:
            r = _step_arrange(root, photos, facts, state, sc, W, can_preview=bool(preview))
            if r == "back":
                step = 3
                continue
            if r == "preview":                      # 12-17 整份預覽
                save()
                step = 5
                continue
            save()
            _close(root)
            if r != "go":
                return None
            return finish()
        elif step == 5:
            r = _step_preview(root, photos, facts, state, sc, W, preview, snapshot)
            if r in ("back", "sections"):
                step = 4 if r == "back" else 2
                continue
            if r == "again":
                save()
                continue
            save()
            _close(root)
            if r != "go":
                return None
            return finish()
        if step == 0:
            save()
            _close(root)
            return None


def _page_names(state):
    """「A4 橫式＋A4 直式」(標題用)"""
    from marketing_deck import PAGES
    return "＋".join(PAGES.get(p, PAGES["a4l"])[0] for p in state.get("pages") or [state.get("page", "a4l")])


class _BgPreview:
    """背景預覽(另一個程式做，見 marketing_deck.start_preview_job)：做好一種版面就回報一次。
    sig＝開始做時的選擇；整份預覽那步 sig 一樣就直接拿來用(adopted 之後檔案不刪)"""

    def __init__(self, launcher):
        self.launcher = launcher
        self.proc = None
        self.sig = None
        self.pages = []
        self.done_pages = {}
        self.ended = True
        self.adopted = False
        self.od = None
        self.q = queue.Queue()
        self.covers = []
        self.t0 = self.page_t0 = None

    def start(self, sig, snap, pages, covers=None):
        """pages＝要做整份的版面；covers＝只做封面的 [(版面, 樣式), …](12-18)"""
        import tempfile
        import time as _t
        self.stop()
        self.sig, self.pages, self.done_pages, self.ended, self.adopted = sig, list(pages), {}, False, False
        self.covers = [tuple(c) for c in covers or []]
        self.q = queue.Queue()
        self.od = tempfile.mkdtemp(prefix="deck_preview_")
        self.t0 = self.page_t0 = _t.time()
        try:
            self.proc = self.launcher(snap, self.od, self.pages, **({"covers": self.covers} if self.covers else {}))
        except Exception as e:
            print(f"（背景預覽沒開成：{e}）", flush=True)
            self.proc, self.ended = None, True
            return
        q, proc = self.q, self.proc

        def reader():
            import json as _j
            from marketing_deck import PREVIEW_PAGE_MARK, PREVIEW_COVER_MARK
            try:
                for line in proc.stdout:
                    line = line.rstrip("\n")
                    if line.startswith(PREVIEW_COVER_MARK):          # 只做封面的做好一張
                        try:
                            o = _j.loads(line[len(PREVIEW_COVER_MARK):])
                            q.put(("cover", (o.get("page"), o.get("style")), o))
                        except Exception:
                            pass
                    elif line.startswith(PREVIEW_PAGE_MARK):
                        try:
                            o = _j.loads(line[len(PREVIEW_PAGE_MARK):])
                            q.put(("page", o.get("page"), o))
                        except Exception:
                            pass
                    elif line.strip():
                        q.put(("log", line))
            except Exception:
                pass
            try:
                proc.wait(timeout=5)
            except Exception:
                pass
            q.put(("end", None))
        threading.Thread(target=reader, daemon=True).start()

    def active(self):
        return bool(self.proc) and not self.ended

    def current(self):
        """正在做哪一種(還沒做完的第一個)"""
        if not self.active():
            return None
        return next((p for p in self.pages if p not in self.done_pages), None)

    def poll(self):
        """拿出新的消息：("log", 字) / ("page", 版面, 那份) / ("end", None)"""
        import time as _t
        evs = []
        try:
            while True:
                ev = self.q.get_nowait()
                if ev[0] == "page" and ev[1]:
                    self.done_pages[ev[1]] = ev[2]
                    ev = ev + (_t.time() - (self.page_t0 or _t.time()),)
                    self.page_t0 = _t.time()
                elif ev[0] == "end":
                    self.ended = True
                evs.append(ev)
        except queue.Empty:
            pass
        return evs

    def stop(self):
        """不要了：程式關掉；沒被拿去用的暫存檔刪掉"""
        p, self.proc = self.proc, None
        self.ended = True
        if p and p.poll() is None:
            try:
                p.kill()
            except Exception:
                pass
        if self.od and not self.adopted:
            import shutil
            shutil.rmtree(self.od, ignore_errors=True)
        self.od = None if not self.adopted else self.od


def _close(root):
    try:
        root.destroy()
    except tk.TclError:
        pass


def _steps_bar(parent, active):
    """步驟條：① 版型與版面 → ② 頁面內容 → ③ 挑照片 → ④ 整理與確認"""
    bar = tk.Frame(parent, bg=ui.BG, padx=18, pady=10)
    bar.pack(fill=tk.X)
    names = ("版型與版面", "頁面內容", "挑照片", "整理與確認", "整份預覽")
    for i, name in enumerate(names):
        on = i + 1 == active
        done = i + 1 < active
        chip = tk.Frame(bar, bg=BLUE if on else ("#D7E7FB" if done else "#E2E8F0"), padx=14, pady=6)
        chip.pack(side=tk.LEFT)
        tk.Label(chip, text=f"{'✓' if done else i + 1}  {name}", font=(FAM, 15, "bold"),
                 fg="white" if on else (BLUE if done else MUTED), bg=chip.cget("bg")).pack()
        if i < len(names) - 1:
            tk.Label(bar, text="  ›  ", font=(FAM, 18, "bold"), fg=MUTED, bg=ui.BG).pack(side=tk.LEFT)


# ---------------------------------------------------------------- ① 版型與版面
def _step_template(root, facts, state, suggest, sc, W, photos=()):
    from marketing_deck import TEMPLATES, PAGE_CHOICES, THEMES
    stage = tk.Frame(root, bg=ui.BG)
    stage.pack(fill=tk.BOTH, expand=True)
    done = tk.StringVar(master=root)
    root.protocol("WM_DELETE_WINDOW", lambda: done.set("close"))
    ui.header(stage, "🎞 行銷簡報", f"{facts.get('short') or facts.get('title', '')}　先選版型與版面，下一步選要放哪些頁")
    foot = ui.footer(stage)
    _steps_bar(stage, 1)
    body, _cv = ui.scroll_body(stage)

    # ---- 版型 ----
    hd = tk.Frame(body, bg=ui.BG)
    hd.pack(fill=tk.X, pady=(4, 8))
    tk.Label(hd, text="選擇版型", font=(FAM, 20, "bold"), fg=INK, bg=ui.BG).pack(side=tk.LEFT)
    sname = TEMPLATES.get(suggest, TEMPLATES["building"])[1]
    tp_ = "・".join(x for x in (facts.get('type'), facts.get('use')) if x) or '—'
    tip = f"依物件「{tp_}」建議：{sname}"
    if not TEMPLATES.get(suggest, (0, 0, 0, 0, True))[4]:
        tip += "（製作中，先用大樓版）"
    tk.Label(hd, text=tip, font=(FAM, 14), fg=INK2, bg=ui.BG).pack(side=tk.LEFT, padx=16)

    grid = tk.Frame(body, bg=ui.BG)
    grid.pack(fill=tk.X)
    cols = 3
    for c in range(cols):
        grid.grid_columnconfigure(c, weight=1, uniform="tpl")
    cards = {}

    def paint_cards():
        for key, (fr, parts, ok) in cards.items():
            sel = key == state["template"]
            bg = BLUE_BG if sel else ("white" if ok else "#F1F5F9")
            fr.configure(bg=bg, highlightbackground=BLUE if sel else ("#CBD5E1" if ok else "#E2E8F0"),
                         highlightthickness=3 if sel else 1)
            for w in parts:
                try:
                    w.configure(bg=bg)
                except tk.TclError:
                    pass
            fr.check.configure(text=" ✓ 已選 " if sel else "", bg=BLUE if sel else bg)

    def fix_flat(tell=True):
        """12-15 同事：土地版型勾著 A4 直式(上次的設定、或先勾直式再換版型)→ 預覽、成品都是橫式卻沒講。
        沒有直式的版型 → 直接把 A4 直式換成 A4 橫式，並說一聲"""
        if state["template"] not in LAND_LIKE or "a4p" not in state["pages"]:
            return False
        pages = list(dict.fromkeys("a4l" if p == "a4p" else p for p in state["pages"]))
        order = [k for k, *_ in PAGE_CHOICES]
        state["pages"][:] = sorted(pages, key=order.index)
        state["page"] = state["pages"][0]
        if tell:
            ui.message(root, "這個版型沒有直式",
                       f"「{TEMPLATES[state['template']][1]}」版型只有橫式設計，沒有 A4 直式，\n"
                       "已幫你改成「A4 橫式」（一樣是 A4 紙）。\n\n"
                       "（其他版型都有 A4 直式）")
        return True

    def choose_tpl(key, ok):
        if not ok:
            ui.message(root, "製作中", f"「{TEMPLATES[key][1]}」版型還在製作中，做好會在這裡開放。\n目前先用「大樓・華廈」版。")
            return
        state["template"] = key
        fix_flat()
        if key == "factory" and state.get("theme") == "fzt":     # 工業版預設工業咖啡；還是可以在下面換色系
            state["theme"] = "ind"
            paint_themes()
        elif key in ("land", "farm") and state.get("theme") == "fzt":    # 土地・農地預設森林綠
            state["theme"] = "green"
            paint_themes()
        paint_cards()
        paint_pages()                                 # 12-14：土地/農地/工業的 A4 直式要標「會做成橫式」
        show_covers()

    for i, (key, (icon, name, fits, pages, ok)) in enumerate(TEMPLATES.items()):
        fr = tk.Frame(grid, bg="white", highlightthickness=1, highlightbackground="#CBD5E1", padx=16, pady=14,
                      cursor="hand2" if ok else "arrow")
        fr.grid(row=i // cols, column=i % cols, padx=8, pady=8, sticky="nsew")
        top = tk.Frame(fr, bg="white")
        top.pack(fill=tk.X)
        ic = tk.Label(top, text=icon, font=(EMOJI, 24), fg=INK if ok else MUTED, bg="white")
        ic.pack(side=tk.LEFT)
        t1 = tk.Label(top, text=name, font=(FAM, 19, "bold"), fg=INK if ok else MUTED, bg="white")
        t1.pack(side=tk.LEFT, padx=(8, 0))
        # 標籤放標題下一行(放標題右邊時，卡片窄會跟標題疊在一起)
        badges = tk.Frame(fr, bg="white")
        badges.pack(fill=tk.X, pady=(4, 0))
        fr.check = tk.Label(badges, text="", font=(FAM, 12, "bold"), fg="white", bg=BLUE)
        fr.check.pack(side=tk.LEFT, padx=(0, 6))
        if key == suggest:
            tk.Label(badges, text=" 建議 ", font=(FAM, 12, "bold"), fg="white", bg="#5B6472").pack(side=tk.LEFT, padx=(0, 6))
        if not ok:                                    # 能用的不必標，沒標「製作中」就是可以用
            tk.Label(badges, text=" 製作中 ", font=(FAM, 12, "bold"), fg="white", bg=ORANGE).pack(side=tk.LEFT)
        t2 = tk.Label(fr, text=f"適用：{fits}", font=(FAM, 13), fg=INK2 if ok else MUTED, bg="white", anchor="w",
                      justify="left", wraplength=int((W - 120) / cols) - 40)
        t2.pack(fill=tk.X, pady=(6, 0))
        t3 = tk.Label(fr, text=pages, font=(FAM, 12), fg=INK2 if ok else MUTED, bg="white", anchor="w",
                      justify="left", wraplength=int((W - 120) / cols) - 40)
        t3.pack(fill=tk.X, pady=(4, 0))
        parts = [top, ic, t1, badges, t2, t3]
        cards[key] = (fr, parts, ok)
        for w in [fr] + parts + [fr.check] + list(badges.winfo_children()):
            w.bind("<Button-1>", lambda e, k=key, o=ok: choose_tpl(k, o))

    # ---- 版面 ----
    hd2 = tk.Frame(body, bg=ui.BG)
    hd2.pack(fill=tk.X, pady=(16, 6))
    tk.Label(hd2, text="選擇版面", font=(FAM, 20, "bold"), fg=INK, bg=ui.BG).pack(side=tk.LEFT)
    tk.Label(hd2, text="可複選，一次做好幾種（各存一份，不會蓋掉）；列印選 A4、電視投影選 16:9", font=(FAM, 14), fg=INK2,
             bg=ui.BG).pack(side=tk.LEFT, padx=16)
    prow = tk.Frame(body, bg=ui.BG)
    prow.pack(fill=tk.X)
    for c in range(len(PAGE_CHOICES)):
        prow.grid_columnconfigure(c, weight=1, uniform="pg")
    ptiles = {}
    PH = int(78 * sc)                                 # 紙張圖示的框高

    PNAME = {k: n for k, n, *_ in PAGE_CHOICES}

    def paint_pages():
        for key, (fr, cv, parts, ok, wh) in ptiles.items():
            sel = key in state["pages"]
            ok = ok and not _flat(key)                # 12-15 使用者：沒有的不要讓人選 → 工業版的 A4 直式整格變灰
            fr.configure(cursor="hand2" if ok else "arrow")
            bg = BLUE_BG if sel else ("white" if ok else "#F1F5F9")
            fr.configure(bg=bg, highlightbackground=BLUE if sel else ("#CBD5E1" if ok else "#E2E8F0"),
                         highlightthickness=3 if sel else 1)
            for w in parts:
                w.configure(bg=bg)
            parts[1].configure(text=("✓ " if sel else "") + PNAME[key], fg=BLUE if sel else (INK if ok else MUTED))
            parts[3].configure(text=_page_note(key, ok), fg=ORANGE if not ok else GREEN)
            cv.configure(bg=bg)
            cv.delete("all")
            pw, ph = wh
            k = min((PH - 8) / ph, (PH * 1.6) / pw)
            w_, h_ = pw * k, ph * k
            cx, cy = int(PH * 1.6) // 2 + 4, PH // 2
            x0, y0 = cx - w_ / 2, cy - h_ / 2
            cv.create_rectangle(x0 + 4, y0 + 4, x0 + w_ + 4, y0 + h_ + 4, fill="#CBD5E1", outline="")
            cv.create_rectangle(x0, y0, x0 + w_, y0 + h_, fill="white", outline=BLUE if sel else "#94A3B8", width=2)
            cv.create_rectangle(x0, y0, x0 + w_, y0 + max(6, h_ * 0.13), fill=BLUE if ok else "#94A3B8", outline="")
            for j in range(3):
                yy = y0 + h_ * (0.3 + j * 0.2)
                cv.create_rectangle(x0 + w_ * 0.1, yy, x0 + w_ * (0.9 - j * 0.15), yy + max(3, h_ * 0.07),
                                    fill="#D7E7FB" if ok else "#E2E8F0", outline="")

    def _flat(key):
        """還沒有直式設計的版型(LAND_LIKE；12-16 起沒有了)：A4 直式不能選"""
        return key == "a4p" and state["template"] in LAND_LIKE

    def _page_note(key, ok):
        if _flat(key):
            return "這個版型還沒有直式，請選 A4 橫式"
        if not ok:
            return "製作中"
        t = state["made"].get(key)
        return f"已做過 {_md(t)}" if t else ""

    def choose_page(key, ok):
        if not ok:
            ui.message(root, "製作中", "A4 直式還在製作中，等各版型橫式都做好後開放。")
            return
        # 12-02 使用者：一次做好幾種版面 → 點一下勾/取消(至少留一個)
        if key in state["pages"]:
            if len(state["pages"]) == 1:
                return
            state["pages"].remove(key)
            focus = None
        else:
            if _flat(key):                            # 12-14：以前悄悄改做橫式，使用者看不懂 → 講清楚、不勾
                ui.message(root, "這個版型沒有直式",
                           f"「{TEMPLATES[state['template']][1]}」版型只有橫式設計，沒有 A4 直式。\n\n"
                           "要印 A4 紙，請選「A4 橫式」。\n"
                           "（其他版型都有 A4 直式）")
                return
            done = [p for p in state["pages"] if p in state["made"]]
            if done and len(done) == len(state["pages"]):
                # 12-14 使用者：做過 16:9 想補 A4 直式，點了變兩個都勾、16:9 又重做一次 → 先問
                old = "＋".join(PNAME[p] for p in done)
                idx = ui.choice(root, "要一起重做嗎？",
                                f"「{old}」已經做過了（{_md(max(state['made'][p] for p in done))}）。\n\n"
                                f"這次只做「{PNAME[key]}」就好，還是「{old}」也重做一次？",
                                [(f"只做 {PNAME[key]}", "primary"), (f"{old} 也重做", "ghost")], default=0)
                if idx is None:
                    return
                if idx == 0:
                    state["pages"].clear()
            state["pages"].append(key)
            focus = key
        order = [k for k, *_ in PAGE_CHOICES]
        state["pages"].sort(key=order.index)
        state["page"] = state["pages"][0]
        paint_pages()
        show_covers(focus)                            # 12-02：A4 直式有自己的封面樣式(直式縮圖)；12-14 捲到剛選的那組

    for i, (key, name, desc, pw, ph, ok) in enumerate(PAGE_CHOICES):
        fr = tk.Frame(prow, bg="white", highlightthickness=1, highlightbackground="#CBD5E1", padx=14, pady=12,
                      cursor="hand2" if ok else "arrow")
        fr.grid(row=0, column=i, padx=8, pady=6, sticky="nsew")
        cv = tk.Canvas(fr, width=int(PH * 1.6) + 10, height=PH, bg="white", highlightthickness=0)
        cv.pack(side=tk.LEFT)
        txt = tk.Frame(fr, bg="white")
        txt.pack(side=tk.LEFT, padx=(10, 0))
        a = tk.Label(txt, text=name, font=(FAM, 18, "bold"), fg=INK if ok else MUTED, bg="white", anchor="w")
        a.pack(anchor="w")
        b = tk.Label(txt, text=desc, font=(FAM, 13), fg=INK2 if ok else MUTED, bg="white", anchor="w", justify="left",
                     wraplength=max(120, int((W - 120) / len(PAGE_CHOICES)) - int(PH * 1.6) - 70))
        b.pack(anchor="w")
        c = tk.Label(txt, text="" if ok else "製作中", font=(FAM, 12, "bold"), fg=ORANGE, bg="white", anchor="w",
                     justify="left", wraplength=max(120, int((W - 120) / len(PAGE_CHOICES)) - int(PH * 1.6) - 70))
        c.pack(anchor="w")
        parts = [txt, a, b, c]
        ptiles[key] = (fr, cv, parts, ok, (pw, ph))
        for w in [fr, cv] + parts:
            w.bind("<Button-1>", lambda e, k=key, o=ok: choose_page(k, o))
    # ---- 色系 ----
    hd3 = tk.Frame(body, bg=ui.BG)
    hd3.pack(fill=tk.X, pady=(16, 6))
    tk.Label(hd3, text="選擇色系", font=(FAM, 20, "bold"), fg=INK, bg=ui.BG).pack(side=tk.LEFT)
    tk.Label(hd3, text="換頁首頁尾、卡片底色與重點字的顏色；照片、地籍圖不受影響", font=(FAM, 14), fg=INK2,
             bg=ui.BG).pack(side=tk.LEFT, padx=16)
    trow = tk.Frame(body, bg=ui.BG)
    trow.pack(fill=tk.X, pady=(0, 10))
    TCOLS = 4                                         # 色系兩排各 4 個(一排 8 個太擠，字會被切掉)
    for c in range(TCOLS):
        trow.grid_columnconfigure(c, weight=1, uniform="th")
    ttiles = {}
    TW_, TH_ = int(150 * sc), int(84 * sc)            # 小色卡(一頁簡報的縮圖)

    def _mix(c1, c2, k):
        a = [int(c1[i:i + 2], 16) for i in (0, 2, 4)]
        b = [int(c2[i:i + 2], 16) for i in (0, 2, 4)]
        return "#%02X%02X%02X" % tuple(int(a[i] + (b[i] - a[i]) * k) for i in range(3))

    def draw_swatch(cv, t):
        cv.delete("all")
        head = t["head"] or ("0276AB", "E89AB3")       # 富住通原色：公版的藍→粉
        foot = t["foot"] or ("8E1D4F", "19408F")
        hh, fh = int(TH_ * 0.2), max(4, int(TH_ * 0.07))
        cv.create_rectangle(0, 0, TW_, TH_, fill="#" + t["bg"], outline="#CBD5E1")
        for x in range(0, TW_, 3):
            k = x / TW_
            cv.create_rectangle(x, 0, x + 3, hh, fill=_mix(*head, k), outline="")
            cv.create_rectangle(x, TH_ - fh, x + 3, TH_, fill=_mix(*foot, k), outline="")
        cv.create_rectangle(8, hh * 0.3, TW_ * 0.42, hh * 0.7, fill="white", outline="")     # 標題字
        for j in range(3):                                                            # 三張卡片
            x0 = 8 + j * (TW_ - 16) / 3
            cv.create_rectangle(x0 + 2, hh + 8, x0 + (TW_ - 16) / 3 - 4, hh + 8 + TH_ * 0.22,
                                fill="white", outline="#" + t["line"])
            cv.create_rectangle(x0 + 2, hh + 8, x0 + 6, hh + 8 + TH_ * 0.22,
                                fill="#B88E3E" if j == 0 else "#" + t["sky"], outline="")
        cv.create_rectangle(8, hh + 14 + TH_ * 0.24, TW_ - 8, TH_ - fh - 6, fill="#" + t["panel"], outline="")
        for j in range(2):
            yy = hh + 20 + TH_ * 0.24 + j * TH_ * 0.12
            cv.create_rectangle(16, yy, TW_ * 0.35, yy + 4, fill="#" + t["sky_dk"], outline="")
            cv.create_rectangle(TW_ * 0.4, yy, TW_ * 0.8, yy + 4, fill="#94A3B8", outline="")

    def paint_themes():
        for key, (fr, cv, parts) in ttiles.items():
            sel = key == state.get("theme", "fzt")
            bg = BLUE_BG if sel else "white"
            fr.configure(bg=bg, highlightbackground=BLUE if sel else "#CBD5E1", highlightthickness=3 if sel else 1)
            for w in parts:
                w.configure(bg=bg)
            parts[0].configure(text=("✓ " if sel else "") + THEMES[key]["name"], fg=BLUE if sel else INK)

    def choose_theme(key):
        state["theme"] = key
        paint_themes()
        show_covers()

    for i, (key, t) in enumerate(THEMES.items()):
        fr = tk.Frame(trow, bg="white", highlightthickness=1, highlightbackground="#CBD5E1", padx=10, pady=10,
                      cursor="hand2")
        fr.grid(row=i // TCOLS, column=i % TCOLS, padx=6, pady=6, sticky="nsew")
        cv = tk.Canvas(fr, width=TW_, height=TH_, highlightthickness=0, bg="white")
        cv.pack()
        draw_swatch(cv, t)
        a = tk.Label(fr, text=t["name"], font=(FAM, 15, "bold"), fg=INK, bg="white")
        a.pack(pady=(6, 0))
        b = tk.Label(fr, text=t["desc"], font=(FAM, 12), fg=INK2, bg="white", justify="center",
                     wraplength=int((W - 120) / TCOLS) - 40)
        b.pack()
        ttiles[key] = (fr, cv, [a, b])
        for w in (fr, cv, a, b):
            w.bind("<Button-1>", lambda e, k=key: choose_theme(k))
    # ---- 封面樣式(土地・農地版)：用這個案件的封面照片做四張縮圖，點選 ----
    cov_box = tk.Frame(body, bg=ui.BG)
    cov_box.pack(fill=tk.X)
    CW_, CH_ = int(250 * sc), int(141 * sc)
    cov = {"imgs": [], "key": None}

    def cover_photo():
        for cat in ("封面", "空拍"):
            for p in photos:
                if p.get("cat") == cat and p.get("path"):
                    return p["path"]
        return next((p["path"] for p in photos if p.get("path") and p.get("cat") != "不使用"), None)

    def cover_rows():
        """要選哪幾組封面樣式：[(state 鍵, 模組名, 標題, 直式?)]。
        12-02：A4 直式有自己的三款；同時勾了橫式和直式 → 兩組都列(各選各的)"""
        tp = state["template"]
        pages = state.get("pages") or [state.get("page")]
        rows = []
        land_like = tp in LAND_LIKE                          # 只有橫式(選 A4 直式也做橫式)
        flat = list(dict.fromkeys("a4l" if p == "a4p" and land_like else p for p in pages if p))
        # 12-14 使用者：標題寫清楚是哪一種版面的封面(以前只寫「橫式」，選了 A4 直式還以為沒換)
        if tp in ("land", "farm", "villa", "shop") and any(p != "a4p" for p in pages):
            rows.append(("cover", "marketing_deck_land" if tp in ("land", "farm") else "marketing_deck_street",
                         f"選擇 {'＋'.join(PNAME[p] for p in flat if p != 'a4p')} 的封面樣式", False))
        if tp in ("building", "office") and any(p != "a4p" for p in pages):     # 12-18 大樓・商辦橫式也能選(資訊卡貼片)
            rows.append(("cover", "marketing_deck_cover", f"選擇 {'＋'.join(PNAME[p] for p in flat if p != 'a4p')} 的封面樣式",
                         False))
        if "a4p" in pages and not land_like:
            rows.append(("cover_p", "marketing_deck_portrait", "選擇 A4 直式 的封面樣式", True))
        return rows

    def focus_cover(page):
        """12-14：剛勾的版面 → 捲到它那組封面、標題亮一下"""
        hd = (cov.get("heads") or {}).get("cover_p" if page == "a4p" else "cover")
        if hd is None:
            return
        try:
            _cv.update_idletasks()
            y = hd.winfo_rooty() - body.winfo_rooty()
            _cv.yview_moveto(max(0.0, (y - 20) / max(1, body.winfo_height())))
            ws = [hd] + list(hd.winfo_children())
            for w in ws:
                w.configure(bg="#FFF3C4")
            root.after(1800, lambda: [w.configure(bg=ui.BG) for w in ws if w.winfo_exists()])
        except tk.TclError:
            pass

    def show_covers(focus=None):
        _show_covers()
        if focus:
            focus_cover(focus)

    def _show_covers():
        tp = state["template"]
        rows = cover_rows()
        # 11-27：點封面不重畫整區(重畫會讓畫面跳回最上面)→ key 不含選了哪個封面，選取只改框線顏色(paint_covers)
        key = (tp, state.get("theme"), tuple(r[:3] for r in rows)) if rows else None
        if key == cov["key"]:
            return paint_covers()
        cov["key"] = key
        y0 = _cv.yview()[0]
        for w in cov_box.winfo_children():
            w.destroy()
        cov["imgs"] = []
        cov["tiles"] = []
        cov["heads"] = {}
        if not key:
            return
        try:
            import importlib
            from PIL import ImageTk
        except Exception:
            return
        kind = "農地" if facts.get("farm") or tp == "farm" else ("建地" if facts.get("zone") else "土地")
        acc = THEMES.get(state.get("theme"), THEMES["fzt"])["sky_dk"]
        ph = cover_photo()
        for skey, modname, title, portrait in rows:
            try:
                ml = importlib.import_module(modname)
            except Exception:
                continue
            hd4 = tk.Frame(cov_box, bg=ui.BG)
            hd4.pack(fill=tk.X, pady=(16, 6))
            cov["heads"][skey] = hd4
            tk.Label(hd4, text=title, font=(FAM, 20, "bold"), fg=INK, bg=ui.BG).pack(side=tk.LEFT)
            tk.Label(hd4, text="用這個案件的封面照片示範；字的位置跟做出來的簡報一樣", font=(FAM, 14), fg=INK2,
                     bg=ui.BG).pack(side=tk.LEFT, padx=16)
            # 12-18 使用者：封面細節(售/租章、遮擋區、換封面照)搬到第⑤步整份預覽(看得到真的樣子)；這裡只選樣式
            row = tk.Frame(cov_box, bg=ui.BG)
            row.pack(fill=tk.X, pady=(0, 10))
            if state[skey] not in ml.COVER_STYLES:     # 例：存的樣式這組沒有(直式只有 A~C)
                state[skey] = "A"
            cw_, ch_ = (int(CH_ * 1.25 / 1.414), int(CH_ * 1.25)) if portrait else (CW_, CH_)
            for i, (k, (name, desc)) in enumerate(ml.COVER_STYLES.items()):
                row.grid_columnconfigure(i, weight=1, uniform="cv")
                sel = k == state[skey]
                bg = BLUE_BG if sel else "white"
                fr = tk.Frame(row, bg=bg, highlightthickness=3 if sel else 1, highlightbackground=BLUE if sel else "#CBD5E1",
                              padx=8, pady=8, cursor="hand2")
                fr.grid(row=0, column=i, padx=6, pady=6, sticky="nsew")
                try:
                    img = ImageTk.PhotoImage((ml.cover_preview(ph, k, facts, acc, cw_, ch_) if portrait or tp in ("villa", "shop", "building", "office")
                                              else ml.cover_preview(ph, k, facts, kind, acc, CW_, CH_)), master=root)
                    cov["imgs"].append(img)
                    pic = tk.Label(fr, image=img, bg=bg)
                except Exception as e:
                    pic = tk.Label(fr, text=f"（縮圖做不出來：{e}）", bg=bg, wraplength=CW_)
                pic.pack()
                a = tk.Label(fr, text=("✓ " if sel else "") + f"{k}　{name}", font=(FAM, 15, "bold"), fg=BLUE if sel else INK,
                             bg=bg)
                a.pack(pady=(6, 0))
                b = tk.Label(fr, text=desc, font=(FAM, 12), fg=INK2, bg=bg, justify="center",
                             wraplength=min(CW_, int((W - 120) / 4) - 40))
                b.pack()
                for w in (fr, pic, a, b):
                    w.bind("<Button-1>", lambda e, sk=skey, kk=k: choose_cover(sk, kk))
                cov["tiles"].append((skey, k, name, fr, pic, a, b))
        try:
            _cv.update_idletasks()
            _cv.yview_moveto(y0)                       # 換版型/色系重畫後也留在原本捲到的位置
        except Exception:
            pass

    def paint_covers():
        for skey, k, name, fr, pic, a, b in cov.get("tiles") or []:
            sel = k == state[skey]
            bg = BLUE_BG if sel else "white"
            fr.configure(bg=bg, highlightthickness=3 if sel else 1, highlightbackground=BLUE if sel else "#CBD5E1")
            for w in (pic, b):
                w.configure(bg=bg)
            a.configure(bg=bg, text=("✓ " if sel else "") + f"{k}　{name}", fg=BLUE if sel else INK)

    def choose_cover(skey, k):
        state[skey] = k
        paint_covers()

    flat0 = fix_flat(tell=False)                      # 上次存的是 A4 直式、這次是土地版 → 一開就換成 A4 橫式
    paint_cards()
    paint_pages()
    paint_themes()
    show_covers()
    if flat0:
        root.after(300, lambda: ui.message(root, "這個版型沒有直式",
                                           f"「{TEMPLATES[state['template']][1]}」版型只有橫式設計，沒有 A4 直式，\n"
                                           "上次選的「A4 直式」已改成「A4 橫式」（一樣是 A4 紙）。\n\n"
                                           "（其他版型都有 A4 直式）"))

    # ---- 頁尾 ----
    tk.Label(foot, text="選好按「下一步」選頁面內容；之後也可以按「‹ 上一步」回來改", font=(FAM, 13), fg=INK2,
             bg=foot.cget("bg")).pack(side=tk.LEFT)
    ui.button(foot, "下一步：頁面內容  ›", lambda: done.set("next"), "primary").pack(side=tk.RIGHT)
    ui.button(foot, "取消", lambda: done.set("close"), "ghost").pack(side=tk.RIGHT, padx=10)
    root.bind("<Return>", lambda e: done.set("next"))
    root.wait_variable(done)
    root.unbind("<Return>")
    r = done.get()
    try:
        stage.destroy()
    except tk.TclError:
        pass
    return r


# ---------------------------------------------------------------- ② 挑照片
def _step_photos(root, photos, facts, state, sc, W):
    from marketing_deck import CATS, CAT_MENU, CAT_SEP, LAYOUT_CAT, PAGES, TEMPLATES, caption_of
    from marketing_deck import cat_menu
    CAT_MENU = cat_menu(state.get("template"))      # 土地版只列土地用得到的分類
    stage = tk.Frame(root, bg=ui.BG)
    stage.pack(fill=tk.BOTH, expand=True)
    done = tk.StringVar(master=root)
    TW, TH = int(210 * sc), int(158 * sc)
    tname = TEMPLATES.get(state["template"], TEMPLATES["building"])[1]
    ui.header(stage, f"🎞 行銷簡報（{tname}・{_page_names(state)}）",
              f"{facts.get('short') or facts.get('title', '')}　替照片選分類、照片下方可改說明（會記住，下次自動帶回）")
    foot = ui.footer(stage)
    _steps_bar(stage, 3)

    # 上方：分類統計
    top = tk.Frame(stage, bg=ui.BG, padx=16, pady=2)
    top.pack(fill=tk.X)
    stat = tk.Label(top, text="", font=(FAM, 14, "bold"), fg=INK, bg=ui.BG, justify="left", anchor="w")
    stat.pack(side=tk.LEFT, fill=tk.X, expand=True)
    tk.Label(top, text="⭐＝「廣告」資料夾（整理過的照片）", font=(FAM, 13), fg=INK2, bg=ui.BG).pack(side=tk.RIGHT)

    body, canvas = ui.scroll_body(stage)
    cols = max(3, (W - 60) // (TW + 24))
    tiles = []
    imgs = []

    def refresh(*_):
        cnt = {}
        for p, v, fr in tiles:
            c = v.get()
            p["cat"] = c
            cnt[c] = cnt.get(c, 0) + 1
            fr.configure(highlightbackground=COVER if c == "封面" else LAYOUT if c == LAYOUT_CAT else (USED if c != "不使用" else UNUSED),
                         highlightthickness=3 if c != "不使用" else 1)
        used = [f"{c} {cnt[c]}" for c in CATS if c != "不使用" and cnt.get(c)]
        stat.configure(text=("已選：" + "・".join(used)) if used else "還沒選任何照片（把分類從「不使用」改成要放的頁面）")

    blank = tk.PhotoImage(master=root, width=TW, height=TH)
    quiet = {"on": False}
    for i, p in enumerate(photos):
        fr = tk.Frame(body, bg="white", highlightthickness=1, highlightbackground=UNUSED, padx=6, pady=6)
        fr.grid(row=i // cols, column=i % cols, padx=8, pady=8, sticky="n")
        img_lbl = tk.Label(fr, bg="#E2E8F0", image=blank, bd=0, cursor="hand2")
        img_lbl.pack()
        # 12-24 使用者：挑照片時點照片也要能放大預覽(跟②頁面內容的縮圖同一個大圖視窗：滾輪縮放、拖曳)
        img_lbl.bind("<Button-1>", lambda e, p=p: _preview(root, p["path"], p["name"]))
        name = ("⭐ " if p["ad"] else "") + p["name"]
        tk.Label(fr, text=name, font=(FAM, 12), fg=INK, bg="white", wraplength=TW, justify="left").pack(anchor="w", pady=(4, 2))
        v = tk.StringVar(master=root, value=p["cat"])
        cb = ttk.Combobox(fr, textvariable=v, values=CAT_MENU, state="readonly", height=26, font=(FAM, 13), width=10)
        _fit_dropdown(cb)
        cb.pack(anchor="w")
        _guard_sep(cb, v, p)
        v.trace_add("write", refresh)
        # 說明(照片上的小字條)：預設用檔名描述，可以改；清空＝不顯示說明
        cap = tk.StringVar(master=root, value=p["cap"] if "cap" in p else caption_of(p))
        tk.Entry(fr, textvariable=cap, font=(FAM, 12), width=max(12, TW // 14), fg=INK, relief="flat",
                 highlightthickness=1, highlightbackground=UNUSED, highlightcolor=USED).pack(anchor="w", fill=tk.X, pady=(4, 0), ipady=2)

        def on_cap(*a, p=p, cap=cap):
            if not quiet["on"]:                       # 使用者自己改的才記
                p["cap"] = cap.get()
        cap.trace_add("write", on_cap)

        def on_cat(*a, p=p, cap=cap, v=v):
            if "cap" not in p:                        # 沒改過說明 → 換分類時跟著換預設說明
                quiet["on"] = True
                p["cat"] = v.get()
                cap.set(caption_of(p))
                quiet["on"] = False
        v.trace_add("write", on_cat)
        tiles.append((p, v, fr))
        imgs.append(img_lbl)
    refresh()

    # 縮圖在背景載入(JPEG 用 draft 快速縮小)，載好再回主執行緒貼上
    q = queue.Queue()
    alive = {"on": True}

    def loader():
        for idx, p in enumerate(photos):
            if not alive["on"]:
                return
            try:
                im = Image.open(p["path"])
                im.draft("RGB", (TW * 2, TH * 2))
                im = ImageOps.exif_transpose(im).convert("RGB")
                im.thumbnail((TW, TH))
                q.put((idx, im))
            except Exception:
                q.put((idx, None))

    keep = {}

    def pump():
        if not alive["on"]:
            return
        try:
            while True:
                idx, im = q.get_nowait()
                if im is not None:
                    ph = ImageTk.PhotoImage(im)
                    keep[idx] = ph
                    imgs[idx].configure(image=ph)
        except (queue.Empty, tk.TclError):
            pass
        if len(keep) < len(photos):
            root.after(60, pump)
    threading.Thread(target=loader, daemon=True).start()
    root.after(60, pump)

    # 頁尾：按鈕先放(靠右)，路徑放剩下的空間(太長中間用…)
    out_var = tk.StringVar(master=root, value=state["out"])
    shown = tk.StringVar(master=root)

    def _short(p, n=52):
        return p if len(p) <= n else p[:24] + " … " + p[-(n - 27):]
    out_var.trace_add("write", lambda *a: shown.set(_short(out_var.get())))
    shown.set(_short(state["out"]))
    btns = tk.Frame(foot, bg=foot.cget("bg"))
    btns.pack(side=tk.RIGHT)
    left = tk.Frame(foot, bg=foot.cget("bg"))
    left.pack(side=tk.LEFT, fill=tk.X, expand=True)
    tk.Label(left, text="存到：", font=(FAM, 13, "bold"), fg=INK, bg=foot.cget("bg")).pack(side=tk.LEFT)
    tk.Label(left, textvariable=shown, font=(FAM, 12), fg=INK2, bg=foot.cget("bg"), anchor="w").pack(side=tk.LEFT)

    result = {}

    def go():
        done.set("next")

    root.protocol("WM_DELETE_WINDOW", lambda: done.set("close"))
    ui.button(btns, "‹ 上一步", lambda: done.set("back"), "ghost").pack(side=tk.LEFT, padx=(0, 8))
    # 12-18 使用者：「變更位置」看不懂、也用不到 → 拿掉(固定存案件的 7.行銷簡報，下面「存到」照樣顯示)
    ui.button(btns, "取消", lambda: done.set("close"), "ghost").pack(side=tk.LEFT, padx=(0, 8))
    ui.button(btns, "下一步：整理與確認  ›", go, "primary").pack(side=tk.LEFT)
    root.wait_variable(done)
    alive["on"] = False
    for p, v, _ in tiles:
        p["cat"] = v.get()
    state["out"] = out_var.get()
    r = done.get()
    try:
        stage.destroy()
    except tk.TclError:
        pass
    return r if r in ("back", "next") else None


# ---------------------------------------------------------------- ② 頁面內容
def _thumb(path, w, h, zoom_w=None):
    """縮圖(PDF 取第一頁)→ PIL Image；讀不到回 None"""
    try:
        if path.lower().endswith(".pdf"):
            import fitz
            doc = fitz.open(path)
            pg = doc[0]
            z = (zoom_w or w * 2) / max(pg.rect.width, 1)
            pix = pg.get_pixmap(matrix=fitz.Matrix(z, z), alpha=False)
            im = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
            doc.close()
        else:
            im = Image.open(path)
            im.draft("RGB", (w * 2, h * 2))
            im = ImageOps.exif_transpose(im).convert("RGB")
        im.thumbnail((w, h))
        return im
    except Exception:
        return None


def _preview(root, path, title):
    """點縮圖 → 大圖預覽：開啟就最大化；滑鼠滾輪縮放(以游標為中心)、按住拖曳移動；
    下方「－／＋／適合視窗／原尺寸」；雙擊＝在適合視窗與原尺寸之間切換；可用預設程式開原檔"""
    top = tk.Toplevel(root)
    top.title(f"預覽：{title}")
    top.configure(bg="#1E293B")
    try:
        top.state("zoomed")                           # 最大化
    except tk.TclError:
        sw, sh = root.winfo_screenwidth(), root.winfo_screenheight()
        top.geometry(f"{sw}x{sh - 60}+0+0")
    top.transient(root)
    bar = tk.Frame(top, bg="#1E293B", padx=12, pady=8)
    bar.pack(fill=tk.X, side=tk.BOTTOM)
    tk.Label(bar, text=os.path.basename(path), font=(FAM, 13, "bold"), fg="white", bg="#1E293B").pack(side=tk.LEFT)
    zl = tk.Label(bar, text="", font=(FAM, 13, "bold"), fg="#93C5FD", bg="#1E293B")
    zl.pack(side=tk.LEFT, padx=(16, 0))
    tk.Label(bar, text="滾輪縮放・按住拖曳移動・雙擊切換大小", font=(FAM, 12), fg="#CBD5E1", bg="#1E293B").pack(side=tk.LEFT,
                                                                                                  padx=(16, 0))
    cv = tk.Canvas(top, bg="#334155", highlightthickness=0, cursor="fleur")
    cv.pack(fill=tk.BOTH, expand=True)
    msg = cv.create_text(40, 40, text="載入中…", fill="white", font=(FAM, 16), anchor="nw")
    top.update_idletasks()
    # 原圖：PDF 用高倍率轉一次(放大也清楚)，之後縮放都從這張縮
    src = None
    try:
        if path.lower().endswith(".pdf"):
            import fitz
            doc = fitz.open(path)
            pg = doc[0]
            z = min(4.0, 3600 / max(pg.rect.width, pg.rect.height, 1))
            pix = pg.get_pixmap(matrix=fitz.Matrix(z, z), alpha=False)
            src = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
            doc.close()
        else:
            src = ImageOps.exif_transpose(Image.open(path)).convert("RGB")
    except Exception:
        src = None
    if src is None:
        cv.itemconfigure(msg, text="這個檔案無法預覽，請用「用預設程式開啟原檔」")
        ui.button(bar, "關閉", top.destroy, "ghost").pack(side=tk.RIGHT)
        return
    cv.delete(msg)
    st = {"z": 1.0, "fit": 1.0, "x": 0.0, "y": 0.0, "img": None, "job": None, "drag": None}

    def fit_scale():
        cw, ch = max(cv.winfo_width(), 200), max(cv.winfo_height(), 200)
        return min((cw - 30) / src.width, (ch - 30) / src.height)

    def render(fast=False):
        cw, ch = max(cv.winfo_width(), 200), max(cv.winfo_height(), 200)
        z = st["z"]
        # 只取畫面看得到的那一塊來縮放(放很大也不吃記憶體)
        x0 = max(0, int(-st["x"] / z)); y0 = max(0, int(-st["y"] / z))
        x1 = min(src.width, int((cw - st["x"]) / z) + 1); y1 = min(src.height, int((ch - st["y"]) / z) + 1)
        cv.delete("img")
        if x1 <= x0 or y1 <= y0:
            return
        crop = src.crop((x0, y0, x1, y1))
        w_, h_ = max(1, int((x1 - x0) * z)), max(1, int((y1 - y0) * z))
        crop = crop.resize((w_, h_), Image.BILINEAR if fast else Image.LANCZOS)
        st["img"] = ImageTk.PhotoImage(crop)
        cv.create_image(st["x"] + x0 * z, st["y"] + y0 * z, image=st["img"], anchor="nw", tags="img")
        zl.configure(text=f"{z / st['fit'] * 100:.0f}%（適合視窗＝100%）")

    def later():
        if st["job"]:
            top.after_cancel(st["job"])
        st["job"] = top.after(180, render)            # 停下來再用高品質重畫

    def set_zoom(nz, cx=None, cy=None):
        nz = max(st["fit"] * 0.5, min(nz, st["fit"] * 12, 8.0))
        cw, ch = cv.winfo_width(), cv.winfo_height()
        cx = cw / 2 if cx is None else cx
        cy = ch / 2 if cy is None else cy
        k = nz / st["z"]
        st["x"] = cx - (cx - st["x"]) * k
        st["y"] = cy - (cy - st["y"]) * k
        st["z"] = nz
        render(fast=True)
        later()

    def fit():
        st["fit"] = st["z"] = fit_scale()
        cw, ch = cv.winfo_width(), cv.winfo_height()
        st["x"] = (cw - src.width * st["z"]) / 2
        st["y"] = (ch - src.height * st["z"]) / 2
        render()

    def actual():
        set_zoom(1.0)

    def wheel(e):
        set_zoom(st["z"] * (1.2 if e.delta > 0 else 1 / 1.2), e.x, e.y)

    def press(e):
        st["drag"] = (e.x, e.y, st["x"], st["y"])

    def move(e):
        if st["drag"]:
            sx, sy, ox, oy = st["drag"]
            st["x"], st["y"] = ox + e.x - sx, oy + e.y - sy
            render(fast=True)
            later()

    def dbl(e):
        if abs(st["z"] - st["fit"]) < 1e-3:
            set_zoom(min(1.0, st["fit"] * 3) if st["fit"] < 1 else st["fit"] * 2.5, e.x, e.y)
        else:
            fit()
    cv.bind("<MouseWheel>", wheel)
    cv.bind("<ButtonPress-1>", press)
    cv.bind("<B1-Motion>", move)
    cv.bind("<ButtonRelease-1>", lambda e: st.update(drag=None))
    cv.bind("<Double-Button-1>", dbl)
    cv.bind("<Configure>", lambda e: (fit() if not st["img"] else later()))
    top.bind("<Escape>", lambda e: top.destroy())
    top.bind("<plus>", lambda e: set_zoom(st["z"] * 1.25))
    top.bind("<equal>", lambda e: set_zoom(st["z"] * 1.25))
    top.bind("<minus>", lambda e: set_zoom(st["z"] / 1.25))
    ui.button(bar, "關閉", top.destroy, "ghost").pack(side=tk.RIGHT)
    ui.button(bar, "用預設程式開啟原檔", lambda: os.startfile(path), "ghost").pack(side=tk.RIGHT, padx=(0, 8))
    ui.button(bar, "原尺寸", actual, "ghost").pack(side=tk.RIGHT, padx=(0, 8))
    ui.button(bar, "適合視窗", fit, "ghost").pack(side=tk.RIGHT, padx=(0, 8))
    ui.button(bar, "＋", lambda: set_zoom(st["z"] * 1.25), "ghost", padx=14).pack(side=tk.RIGHT, padx=(0, 8))
    ui.button(bar, "－", lambda: set_zoom(st["z"] / 1.25), "ghost", padx=14).pack(side=tk.RIGHT, padx=(0, 8))
    top.focus_set()
    top.after(80, fit)


def _factory_extra(root, sec, on):
    """工業版：分割方案(最多 4 區)、應注意事項；土地・農地版：分割方案、利多消息／現況說明。存在案件資料夾，下次打開帶回"""
    if sec.get("mod") == "land":
        import marketing_deck_land as mf
        notes_title = mf.notes_label(sec.get("farm"))
    else:
        import marketing_deck_factory as mf
        notes_title = "應注意事項（一行一點，例：地質敏感地區、集水區）"
    data = mf.load_extra(sec["case_dir"])
    dlg = tk.Toplevel(root)
    dlg.title("土地版資料" if sec.get("mod") == "land" else "工業版資料")
    dlg.configure(bg="white")
    dlg.transient(root)
    box = tk.Frame(dlg, bg="white", padx=20, pady=16)
    box.pack(fill=tk.BOTH, expand=True)
    tk.Label(box, text="分割銷售方案（不分割就留空）", font=(FAM, 16, "bold"), fg=INK, bg="white").grid(row=0, column=0, columnspan=4, sticky="w")
    for c, tx in enumerate(("區塊名稱", "坪數", "單價(萬/坪)", "說明(例：面寬63米)")):
        tk.Label(box, text=tx, font=(FAM, 14, "bold"), fg=INK2, bg="white").grid(row=1, column=c, sticky="w", padx=4, pady=(8, 2))
    old = data.get("split") or []
    rows = []
    for i in range(4):
        r = old[i] if i < len(old) else {}
        vs = [tk.StringVar(master=root, value=str(r.get(k, "") or ("ABCD"[i] if k == "name" and i < len(old) else ""))) for k in ("name", "area", "unit", "note")]
        for c, (v, w) in enumerate(zip(vs, (10, 10, 10, 26))):
            tk.Entry(box, textvariable=v, font=(FAM, 15), width=w, relief="solid", bd=1).grid(row=2 + i, column=c, padx=4, pady=3, sticky="we")
        rows.append(vs)
    tk.Label(box, text=notes_title, font=(FAM, 16, "bold"), fg=INK, bg="white").grid(row=6, column=0, columnspan=4, sticky="w", pady=(14, 4))
    txt = tk.Text(box, font=(FAM, 15), width=60, height=5, relief="solid", bd=1)
    txt.grid(row=7, column=0, columnspan=4, sticky="we")
    txt.insert("1.0", data.get("notes") or "")

    def save():
        split = [dict(zip(("name", "area", "unit", "note"), [v.get().strip() for v in vs])) for vs in rows]
        data["split"] = [r for r in split if r["area"] or r["unit"]]
        data["notes"] = txt.get("1.0", "end").strip()
        mf.save_extra(sec["case_dir"], data)
        if (data["split"] and sec["key"] == "split") or (data["notes"] and sec["key"] == "notes"):
            on.set(True)
        dlg.destroy()
    btn = tk.Frame(box, bg="white")
    btn.grid(row=8, column=0, columnspan=4, sticky="e", pady=(14, 0))
    ui.button(btn, "取消", dlg.destroy, "ghost").pack(side=tk.LEFT, padx=(0, 8))
    ui.button(btn, "存檔", save, "primary").pack(side=tk.LEFT)
    dlg.update_idletasks()
    dlg.geometry(f"+{root.winfo_rootx() + 80}+{root.winfo_rooty() + 60}")
    dlg.grab_set()
    root.wait_window(dlg)


_FIG_CACHE = {}


def _data_tile(fig_path, page, swap, tw):
    """資料頁版面小樣：頁首、圖(用這頁真的資料縮圖)、資料欄(灰條示意)。
    橫式/16:9：圖左資料右，對調＝圖右資料左；直式：圖上資料下，對調＝資料上圖下"""
    import marketing_deck as MD
    from PIL import ImageDraw
    _n, pw, ph = MD.PAGES[page]
    th = int(tw * ph / pw)
    img = Image.new("RGB", (tw, th), (246, 248, 250))
    dr = ImageDraw.Draw(img)
    inch = th / ph
    dr.rectangle((0, 0, tw, int((1.0 if page == "a4p" else 0.95) * inch)), fill=(62, 131, 182))
    dr.rectangle((0, th - int(0.3 * inch), tw, th), fill=(43, 87, 121))
    key = (fig_path, 600)
    fig = _FIG_CACHE.get(key)
    if fig is None and fig_path:
        fig = _thumb(fig_path, 600, 600)
        _FIG_CACHE[key] = fig
    m, t0, t1 = int(0.35 * inch), int(1.15 * inch), th - int(0.45 * inch)

    def put_fig(box):
        x0, y0, x1, y1 = box
        dr.rectangle(box, fill="white", outline=(190, 200, 212))
        if fig is not None:
            f = fig.copy()
            f.thumbnail((max(4, x1 - x0 - 6), max(4, y1 - y0 - 6)))
            img.paste(f, (x0 + (x1 - x0 - f.width) // 2, y0 + (y1 - y0 - f.height) // 2))
        else:                                   # 沒有檔案(做簡報時才畫的地圖、長條圖)→ 畫一個「圖」的示意
            cx, cy, r = (x0 + x1) // 2, (y0 + y1) // 2, max(4, min(x1 - x0, y1 - y0) // 4)
            dr.rectangle((x0 + 4, y0 + 4, x1 - 4, y1 - 4), fill=(226, 234, 242))
            dr.polygon([(cx - r * 2, cy + r), (cx - r // 2, cy - r), (cx + r // 2, cy + r // 3),
                        (cx + r, cy - r // 3), (cx + r * 2, cy + r)], fill=(150, 175, 205))
            dr.ellipse((cx + r, cy - r * 2, cx + r * 2 - r // 3, cy - r - r // 3), fill=(240, 190, 90))

    def put_rows(box, cols=1):
        x0, y0, x1, y1 = box
        n = 5 if cols == 1 else 3
        rh = (y1 - y0) / n
        cw = (x1 - x0 - (6 if cols == 2 else 0)) / cols
        for c in range(cols):
            for r in range(n):
                xa = x0 + c * (cw + 6)
                ya = int(y0 + r * rh)
                dr.rectangle((int(xa), ya, int(xa + cw), int(ya + rh - 4)), fill="white", outline=(200, 208, 218))
                dr.rectangle((int(xa + 5), ya + 5, int(xa + cw * 0.45), ya + 9), fill=(120, 150, 190))
    if page == "a4p":
        rows_h = int((t1 - t0) * 0.24)
        if swap:
            put_rows((m, t0, tw - m, t0 + rows_h), 2)
            put_fig((m, t0 + rows_h + 8, tw - m, t1))
        else:
            put_fig((m, t0, tw - m, t1 - rows_h - 8))
            put_rows((m, t1 - rows_h, tw - m, t1), 2)
    else:
        split = int(tw * 0.66)
        if swap:
            put_rows((m, t0, tw - split - 4, t1))
            put_fig((tw - split + 4, t0, tw - m, t1))
        else:
            put_fig((m, t0, split - 4, t1))
            put_rows((split + 4, t0, tw - m, t1))
    return img


def _data_layout_pages(sec, state):
    """這個單元在勾的版面裡，哪幾種有「對調」可選 → 小樣要畫哪幾種(橫式取一種代表＋直式)"""
    import marketing_deck as MD
    pages = list(state.get("pages") or [state.get("page") or "a4l"])
    land = [p_ for p_ in pages if p_ != "a4p"] if sec["key"] in MD.SWAP_LANDSCAPE else []
    port = ["a4p"] if ("a4p" in pages and sec["key"] in MD.SWAP_PORTRAIT) else []
    return land[:1] + port, bool(land), bool(port)


def _sub_box(card, title, note, bg, border):
    """12-18 使用者：卡片裡「用哪份資料」「這頁怎麼排」分不出來 → 各自一個框＋大字標題(＋灰字說明)"""
    box = tk.Frame(card, bg=bg, padx=10, pady=8, highlightthickness=1, highlightbackground=border)
    box.pack(fill=tk.X, pady=(10, 0), padx=(40, 0))
    hd = tk.Frame(box, bg=bg)
    hd.pack(fill=tk.X)
    tk.Label(hd, text=title, font=(FAM, 15, "bold"), fg=INK, bg=bg).pack(side=tk.LEFT)
    if note:
        tk.Label(hd, text=note, font=(FAM, 12), fg=INK2, bg=bg).pack(side=tk.LEFT, padx=(10, 0))
    return box


LAY_BG, LAY_BORDER = "#EAF2FD", "#8FB3E6"        # 「這頁怎麼排」框：淡藍底
SRC_BG, SRC_BORDER = "white", "#B8C2CF"          # 「用哪份資料」框：白底


def _data_layout_row(root, box, sec, state, sc):
    """12-17 使用者：資料頁也要能選版面 → 「原本／對調」兩個小樣(用這頁勾的那份資料縮圖)。
    第一次點＝選；點已經選的＝放大看。只在對調有作用的版面列(橫式/16:9 左右對調、直式資料移到上面)。
    12-18 放進「② 這頁怎麼排」框；回傳 refresh()：上面改勾別份資料 → 小樣跟著換"""
    import marketing_deck as MD
    shows, land, port = _data_layout_pages(sec, state)
    if not shows:
        return None
    bg = box.cget("bg")
    row = tk.Frame(box, bg=bg)
    row.pack(fill=tk.X, pady=(6, 0))
    keep = box.__dict__.setdefault("_imgs", [])
    tiles = []
    names = {"orig": "原本", "swap": "對調"}
    hint = []
    if land:
        hint.append("橫式／16:9＝圖和資料左右對調")
    if port:
        hint.append("直式＝資料移到圖上面")

    def fig():
        return (sec.get("pick") or [None])[0] or ((sec.get("cands") or [(None, "")])[0][0])

    def paint():
        cur = MD.DATA_LAYOUTS.get(sec["key"], "orig")
        for v, cell, cap, _pics in tiles:
            on = v == cur
            cell.configure(bg="#1565C0" if on else "#C9D3E0", padx=3 if on else 1, pady=3 if on else 1)
            cap.configure(text=("✓ " if on else "") + names[v], fg="white" if on else INK, bg="#1565C0" if on else "white")

    def big(v):
        import tempfile
        try:
            ims = [_data_tile(fig(), pg, v == "swap", 900 if pg != "a4p" else 640) for pg in shows]
            W_ = sum(i.width for i in ims) + 30 * (len(ims) - 1)
            out = Image.new("RGB", (W_, max(i.height for i in ims)), (40, 52, 70))
            x_ = 0
            for i in ims:
                out.paste(i, (x_, 0))
                x_ += i.width + 30
            fd, path = tempfile.mkstemp(prefix="datalay_", suffix=".png")
            os.close(fd)
            out.save(path)
            _preview(root, path, f"{sec['title']}－{names[v]}")
        except Exception as e:
            ui.message(root, "放大", f"放大不了：{e}")

    def choose(v):
        if MD.DATA_LAYOUTS.get(sec["key"], "orig") == v:      # 點已經選的 → 放大看
            big(v)
            return
        if v == "orig":
            MD.DATA_LAYOUTS.pop(sec["key"], None)
        else:
            MD.DATA_LAYOUTS[sec["key"]] = v
        paint()

    def draw(pics, v):
        for w_ in pics.winfo_children():
            w_.destroy()
        f_ = fig()
        for pg in shows:
            try:
                ph = ImageTk.PhotoImage(_data_tile(f_, pg, v == "swap", int((150 if pg != "a4p" else 86) * sc)),
                                        master=root)
                keep.append(ph)
                lb = tk.Label(pics, image=ph, bd=0, bg="white", cursor="hand2")
            except Exception:
                lb = tk.Label(pics, text="(小樣)", bg="white")
            lb.pack(side=tk.LEFT, padx=2, pady=2)
            lb.bind("<Button-1>", lambda e, v=v: choose(v))

    for v in ("orig", "swap"):
        cell = tk.Frame(row, bg="#C9D3E0", padx=1, pady=1, cursor="hand2")
        cell.pack(side=tk.LEFT, padx=(0, 10), anchor="n")
        pics = tk.Frame(cell, bg="white")
        pics.pack()
        draw(pics, v)
        cap = tk.Label(cell, text=names[v], font=(FAM, 12, "bold"), fg=INK, bg="white", cursor="hand2")
        cap.pack(fill=tk.X)
        for w_ in (cell, pics, cap):
            w_.bind("<Button-1>", lambda e, v=v: choose(v))
        tiles.append((v, cell, cap, pics))
    tk.Label(row, text="\n".join(hint), font=(FAM, 13), fg=INK, bg=bg,
             justify="left").pack(side=tk.LEFT, anchor="n", padx=(6, 0), pady=(6, 0))
    paint()
    last = {"fig": fig()}

    def refresh():
        if fig() == last["fig"]:
            return
        last["fig"] = fig()
        keep.clear()
        for v, _c, _cap, pics in tiles:
            draw(pics, v)
    return refresh


def _step_sections(root, state, facts, sc, W):
    """每個單元一張卡：大勾選＝要不要這頁；有好幾份資料的列出縮圖(點縮圖放大預覽)，勾選要用哪幾份"""
    from marketing_deck import PAGES, TEMPLATES
    stage = tk.Frame(root, bg=ui.BG)
    stage.pack(fill=tk.BOTH, expand=True)
    done = tk.StringVar(master=root)
    tname = TEMPLATES.get(state["template"], TEMPLATES["building"])[1]
    ui.header(stage, f"🎞 行銷簡報（{tname}・{_page_names(state)}）",
              f"{facts.get('short') or facts.get('title', '')}　勾選要放哪些頁、用哪份資料（點縮圖可放大預覽；會記住）")
    foot = ui.footer(stage)
    _steps_bar(stage, 2)
    tip = tk.Frame(stage, bg=ui.BG)
    tip.pack(fill=tk.X, padx=20)
    tk.Label(tip, text="封面、基本資料、照片頁一定會有；照片在下一步挑。", font=(FAM, 13), fg=MUTED, bg=ui.BG,
             anchor="w").pack(side=tk.LEFT)
    # 12-17 使用者：資料夾裡剛放進檔案、改了檔名 → 按這顆重新找(已經勾好的會留著)
    ui.button(tip, "🔄 重新找檔案", lambda: done.set("refresh"), "ghost").pack(side=tk.RIGHT)
    tk.Label(tip, text="剛放進資料夾、改了檔名：", font=(FAM, 12), fg=MUTED, bg=ui.BG).pack(side=tk.RIGHT, padx=(0, 6))
    body, canvas = ui.scroll_body(stage)
    TW, TH = int(150 * sc), int(112 * sc)
    cols = max(3, (W - 120) // (TW + 30))
    jobs = []                 # (縮圖 Label, 路徑) → 背景載入
    keep = []
    q = queue.Queue()
    alive = {"on": True}
    blank = tk.PhotoImage(master=root, width=TW, height=TH)      # 縮圖還沒載好前的空白(要留著參照，否則被回收)
    keep.append(blank)

    for sec in state["sections"]:
        card = tk.Frame(body, bg="white", highlightthickness=1, highlightbackground=UNUSED, padx=14, pady=10)
        card.pack(fill=tk.X, pady=6)
        head = tk.Frame(card, bg="white")
        head.pack(fill=tk.X)
        on = tk.BooleanVar(master=root, value=sec["on"])
        ui.big_check(head, on, enabled=not sec["empty"]).pack(side=tk.LEFT)
        tl = tk.Label(head, text=sec["title"], font=(FAM, 17, "bold"), fg=INK if not sec["empty"] else MUTED, bg="white",
                      cursor="hand2")
        tl.pack(side=tk.LEFT, padx=(10, 0))
        tk.Label(head, text=sec["empty"] or sec["desc"], font=(FAM, 13), fg=ORANGE if sec["empty"] else INK2, bg="white",
                 wraplength=W - 420, justify="left").pack(side=tk.LEFT, padx=(14, 0))

        def paint(*_, card=card, on=on):
            card.configure(highlightbackground=USED if on.get() else UNUSED, highlightthickness=2 if on.get() else 1)
        if not sec["empty"]:
            tl.bind("<Button-1>", lambda e, on=on: on.set(not on.get()))

        def on_toggle(*_, sec=sec, on=on):
            # 12-02 使用者：大勾選和下面的小勾選要連動(主從關係)。關掉 → 小勾選全取消(記住原本選哪幾份)；
            # 打開 → 恢復原本選的，一份都沒有就幫忙勾(多選全勾、單選勾第一份)
            sec["on"] = on.get()
            paint()
            vs = sec.get("_vars") or []
            if not vs:
                return
            g = sec.setdefault("_g", {"on": False})
            if on.get():
                g["on"] = True
                for o_path, o_var in vs:
                    o_var.set(o_path in sec["pick"])
                g["on"] = False
                if not any(o_var.get() for _, o_var in vs):
                    for o_path, o_var in (vs if sec["multi"] else vs[:1]):
                        o_var.set(True)
            else:
                g["on"] = True                    # 只改畫面，sec["pick"] 留著(再打開時恢復)
                for _, o_var in vs:
                    o_var.set(False)
                g["on"] = False
        on.trace_add("write", on_toggle)
        paint()
        if sec.get("editor"):
            ui.button(head, "填寫", lambda sec=sec, on=on: _factory_extra(root, sec, on), "ghost").pack(side=tk.RIGHT)
        if state.get("case_dir") and _addable(sec["key"]):
            ui.button(head, "＋ 加入檔案", lambda sec=sec: _add_files(root, state, sec, done), "ghost").pack(side=tk.RIGHT)
        # 12-18 使用者：上面版面、下面來源分不出來 → 照做事順序：① 用哪份資料(白框) ② 這頁怎麼排(淡藍框)
        has_lay = not sec["empty"] and bool(_data_layout_pages(sec, state)[0])
        refresh = {"fn": None}
        if sec["cands"]:
            src = _sub_box(card, ("① " if has_lay else "") + "用哪份資料",
                           "點縮圖放大看；" + ("可勾選多份，每份一頁" if sec["multi"] else "只能選一份"),
                           SRC_BG, SRC_BORDER)
            grid = tk.Frame(src, bg=SRC_BG)
            grid.pack(fill=tk.X, pady=(4, 0))
        if has_lay:
            lay = _sub_box(card, ("② " if sec["cands"] else "") + "這頁怎麼排", "點一下選；再點一次放大看",
                           LAY_BG, LAY_BORDER)
            try:
                refresh["fn"] = _data_layout_row(root, lay, sec, state, sc)       # 12-17 資料頁版面：原本／對調
            except Exception as e:
                print(f"（資料頁版面小樣沒畫成：{e}）", flush=True)
        if not sec["cands"]:
            continue
        for i, (path, label) in enumerate(sec["cands"]):
            cell = tk.Frame(grid, bg="white", padx=4, pady=4)
            cell.grid(row=i // cols, column=i % cols, sticky="n", padx=4, pady=4)
            th = tk.Label(cell, bg="#E2E8F0", cursor="hand2", bd=0, image=blank)
            th.pack()
            th.bind("<Button-1>", lambda e, p=path, t=label: _preview(root, p, t))
            jobs.append((th, path))
            v = tk.BooleanVar(master=root, value=path in sec["pick"] and sec["on"])
            row = tk.Frame(cell, bg="white")
            row.pack(fill=tk.X, pady=(4, 0))
            ui.big_check(row, v).pack(side=tk.LEFT)
            tk.Label(row, text=label, font=(FAM, 11, "bold"), fg=INK, bg="white", wraplength=TW - 30, justify="left",
                     anchor="w").pack(side=tk.LEFT, padx=(4, 0))

            def on_pick(*_, sec=sec, path=path, v=v, on=on, refresh=refresh):
                if (sec.get("_g") or {}).get("on"):     # 大勾選帶動的，不改記住的選擇
                    return
                root.after_idle(lambda: refresh["fn"] and refresh["fn"]())    # 換了資料 → 版面小樣跟著換
                if v.get():
                    if path not in sec["pick"]:
                        sec["pick"].append(path)
                    if not sec["multi"]:              # 單選：勾這個就取消別的
                        for o_path, o_var in sec["_vars"]:
                            if o_path != path and o_var.get():
                                o_var.set(False)
                    if not on.get():
                        on.set(True)
                else:
                    if path in sec["pick"]:
                        sec["pick"].remove(path)
                    if on.get() and not sec.get("cands_optional") and not any(o.get() for _, o in sec.get("_vars") or []):
                        on.set(False)                 # 一份都沒勾 → 這頁也不要
            v.trace_add("write", on_pick)
            sec.setdefault("_vars", []).append((path, v))

    def loader():
        for th, path in jobs:
            if not alive["on"]:
                return
            q.put((th, _thumb(path, TW, TH)))

    def pump():
        if not alive["on"]:
            return
        try:
            while True:
                th, im = q.get_nowait()
                if im is not None:
                    ph = ImageTk.PhotoImage(im)
                    keep.append(ph)
                    try:
                        th.configure(image=ph)
                    except tk.TclError:
                        pass
        except queue.Empty:
            pass
        root.after(80, pump)
    threading.Thread(target=loader, daemon=True).start()
    root.after(80, pump)

    root.protocol("WM_DELETE_WINDOW", lambda: done.set("close"))
    btns = tk.Frame(foot, bg=foot.cget("bg"))
    btns.pack(side=tk.RIGHT)
    ui.button(btns, "‹ 上一步", lambda: done.set("back"), "ghost").pack(side=tk.LEFT, padx=(0, 8))
    ui.button(btns, "取消", lambda: done.set("close"), "ghost").pack(side=tk.LEFT, padx=(0, 8))
    ui.button(btns, "下一步：挑照片  ›", lambda: done.set("next"), "primary").pack(side=tk.LEFT)
    root.wait_variable(done)
    alive["on"] = False
    for sec in state["sections"]:
        sec.pop("_vars", None)
        sec.pop("_g", None)
        if sec["cands"] and sec["on"] and not sec["pick"] and not sec.get("cands_optional"):      # 勾了單元卻一份都沒選 → 當作不要這頁
            sec["on"] = False
    r = done.get()
    try:
        stage.destroy()
    except tk.TclError:
        pass
    return r if r in ("back", "next", "refresh") else None


def _addable(key):
    try:
        from marketing_deck import ADD_FILE
        return key in ADD_FILE
    except Exception:
        return False


def _add_files(root, state, sec, done):
    """「＋ 加入檔案」：選檔 → 複製進案件對的資料夾(檔名沒有關鍵字就幫忙加，下次也找得到) → 重新找、自動勾起來"""
    from marketing_deck import ADD_FILE, add_files
    sub, kw, exts = ADD_FILE[sec["key"]]
    paths = filedialog.askopenfilenames(parent=root, title=f"選要放進「{sec['title']}」的檔案",
                                        filetypes=[("可以用的檔案", " ".join("*" + e for e in exts)), ("所有檔案", "*.*")])
    if not paths:
        return
    try:
        got = add_files(state["case_dir"], sec["key"], paths)
    except Exception as e:
        messagebox.showerror("加入檔案", f"複製失敗：{e}", parent=root)
        return
    if not got:
        messagebox.showinfo("加入檔案", "選的檔案不能用在這裡（要 " + "、".join(exts) + " 檔）。", parent=root)
        return
    print(f"已放進 {sub}：" + "、".join(os.path.basename(p) for p in got), flush=True)
    state["added"] = list(state.get("added") or []) + got
    done.set("refresh")


# ---------------------------------------------------------------- ③ 整理與確認
SEL_BG = "#EAF3FF"      # 已選用區(淡藍)
OFF_BG = "#EEF1F5"      # 不使用區(淡灰)



_THUMB_CACHE = {}        # 照片路徑 → 小圖(排法小樣用)


def _small_photo(path, size=480):
    im = _THUMB_CACHE.get((path, size))
    if im is None:
        try:
            im = Image.open(path)
            im.draft("RGB", (size, size))
            im = ImageOps.exif_transpose(im).convert("RGB")
            im.thumbnail((size, size))
        except Exception:
            im = Image.new("RGB", (200, 150), (200, 205, 212))
        _THUMB_CACHE[(path, size)] = im
    return im


def _layout_tile(items, cells, area, page, tw, size=480, theme="fzt"):
    """排法小樣：整頁縮小，照片照這種排法放進去(用真的照片)。
    12-17 使用者：放大看上面一大片白 → 頁首/頁尾照真的位置畫(以前只畫一條細邊，看起來像空白)"""
    import marketing_deck as MD
    _n, pw, ph = MD.PAGES[page]
    th = int(tw * ph / pw)
    img = Image.new("RGB", (tw, th), "white")
    from PIL import ImageDraw
    dr = ImageDraw.Draw(img)
    inch = th / ph                                   # 每吋幾點
    blue, foot = (62, 131, 182), (43, 87, 121)
    if page == "a4p" and theme == "fzt":            # 直式卡片版：米黃邊框＋底部 LOGO/頁名
        beige = (244, 236, 214)
        dr.rectangle((0, 0, tw, th), fill=beige)
        m = int(0.28 * inch)
        dr.rectangle((m, m, tw - m, th - m), fill="white")
        dr.rectangle((m, th - m - int(0.9 * inch), tw - m, th - m), fill=(236, 240, 246))
        dr.rectangle((int(tw * 0.62), th - m - int(0.62 * inch), tw - m - int(0.1 * inch), th - m - int(0.28 * inch)),
                     fill=foot)
    else:
        hh = 1.0 if page == "a4p" else MD.HEADER_H / 914400 * (ph / (MD._DESIGN[1] / 914400))
        dr.rectangle((0, 0, tw, int(hh * inch)), fill=blue)                         # 頁首
        fy = (ph - 0.27) if page == "a4p" else MD._DESIGN[2] / MD._DESIGN[1] * ph
        dr.rectangle((0, int(fy * inch), tw, th), fill=foot)                        # 頁尾
    rx = lambda v: int(MD._X(v) / MD.REAL_W * tw)
    ry = lambda v: int(MD._Y(v) / MD.REAL_H * th)
    x, y, w, h, _g = area
    dr.rectangle((rx(x), ry(y), rx(x + w), ry(y + h)), fill=(232, 237, 243))
    for p, c in zip(items, cells):
        if not c:
            continue
        X, Y, Wd, Hd = rx(c[0]), ry(c[1]), rx(c[0] + c[2]) - rx(c[0]), ry(c[1] + c[3]) - ry(c[1])
        if Wd > 2 and Hd > 2:
            img.paste(ImageOps.fit(_small_photo(p["path"], size), (Wd, Hd)), (X, Y))
    return img


def _edit_layout(root, items, cells, focus, area, page, theme, title, auto_cells, on_save):
    """12-17 使用者：要能手動調整照片大小、位置 → 「✏️ 自己排」：
    拖照片＝換位置；拉四個角＝調大小(碰到版面邊、別張照片的邊會自動對齊)；
    「調露出的部分」打勾(或按住 Ctrl 拖)＝拖照片內容，決定裁掉哪邊。存成 frac 代號(比例)＋每張露出的位置。
    12-18 使用者：要「回上一動」→ ↶ 上一步／↷ 重做(Ctrl+Z／Ctrl+Y)；
    拖到別張照片上 → 那張亮綠框「放開＝對調」，放開就兩張對調位置(看滑鼠指到哪張，不看蓋住幾成：大小不同蓋不滿)"""
    import marketing_deck as MD
    from PIL import ImageDraw
    top = tk.Toplevel(root)
    top.title(f"✏️ 自己排：{title}")
    top.configure(bg=ui.BG)
    top.transient(root)
    _n, pw, ph = MD.PAGES[page]
    sw, sh = root.winfo_screenwidth(), root.winfo_screenheight()
    if pw < ph:                                   # 直式：看高度
        H = min(sh - 300, 900)            # 上面說明＋下面按鈕約 180，要整個放得進螢幕
        Wd = int(H * pw / ph)
    else:
        Wd = min(sw - 160, 1250)
        H = int(Wd * ph / pw)
        if H > sh - 300:
            H = sh - 300
            Wd = int(H * pw / ph)
    bg = _layout_tile([], [], area, page, Wd, theme=theme).resize((Wd, H))
    x, y, w, h, gap = area
    ax0 = MD._X(x) / MD.REAL_W * Wd
    ay0 = MD._Y(y) / MD.REAL_H * H
    ax1 = MD._X(x + w) / MD.REAL_W * Wd
    ay1 = MD._Y(y + h) / MD.REAL_H * H
    AW, AH = ax1 - ax0, ay1 - ay0
    gp = MD._X(gap) / MD.REAL_W * Wd
    rects = [[(c[0] - x) / w, (c[1] - y) / h, c[2] / w, c[3] / h] for c in cells]
    focs = [list(f) if f else [0.5, 0.45] for f in focus]
    srcs = [_small_photo(p_["path"], 1000) for p_ in items]

    head = tk.Frame(top, bg=ui.BG, padx=16, pady=8)
    head.pack(fill=tk.X)
    tk.Label(head, text="拖照片＝換位置　拉四個角＝調大小（會自動對齊邊）　"
                        "勾右邊「調露出的部分」或按住 Ctrl 拖＝決定照片露出哪一塊",
             font=(FAM, 13, "bold"), fg=INK, bg=ui.BG, justify="left", wraplength=Wd + 120).pack(side=tk.LEFT)
    pan_var = tk.BooleanVar(master=top, value=False)
    pf = tk.Frame(head, bg=ui.BG)
    pf.pack(side=tk.RIGHT)
    ui.big_check(pf, pan_var).pack(side=tk.LEFT)
    pl = tk.Label(pf, text="調露出的部分", font=(FAM, 13, "bold"), fg="#0D47A1", bg=ui.BG, cursor="hand2")
    pl.pack(side=tk.LEFT, padx=(6, 0))
    pl.bind("<Button-1>", lambda e: pan_var.set(not pan_var.get()))
    cv = tk.Canvas(top, width=Wd, height=H, bg="white", highlightthickness=0)
    cv.pack(padx=16, pady=(0, 8))
    bg_img = ImageTk.PhotoImage(bg, master=top)
    cv.create_image(0, 0, image=bg_img, anchor="nw")
    imgs = [None] * len(items)
    ids = [None] * len(items)          # (圖, 框, [四角], 編號)
    HS = 9

    def px(i):
        r = rects[i]
        return ax0 + r[0] * AW, ay0 + r[1] * AH, ax0 + (r[0] + r[2]) * AW, ay0 + (r[1] + r[3]) * AH

    def render_img(i):
        X0, Y0, X1, Y1 = px(i)
        cw, ch = max(4, int(X1 - X0)), max(4, int(Y1 - Y0))
        im = ImageOps.fit(srcs[i], (cw, ch), Image.BILINEAR, centering=tuple(focs[i]))
        imgs[i] = ImageTk.PhotoImage(im, master=top)

    def draw(i, img=True):
        X0, Y0, X1, Y1 = px(i)
        if img:
            render_img(i)
        if ids[i] is None:
            im_id = cv.create_image(X0, Y0, image=imgs[i], anchor="nw", tags=(f"p{i}", "photo"))
            box = cv.create_rectangle(X0, Y0, X1, Y1, outline="#E8590C", width=2, tags=(f"p{i}",))
            hs = [cv.create_rectangle(0, 0, 0, 0, fill="white", outline="#E8590C", width=2, tags=(f"h{i}", "handle"))
                  for _ in range(4)]
            num = cv.create_text(X0 + 14, Y0 + 14, text=str(i + 1), font=(FAM, 13, "bold"), fill="white",
                                 tags=(f"p{i}",))
            ids[i] = (im_id, box, hs, num)
        im_id, box, hs, num = ids[i]
        cv.coords(im_id, X0, Y0)
        if img:
            cv.itemconfigure(im_id, image=imgs[i])
        cv.coords(box, X0, Y0, X1, Y1)
        cv.coords(num, X0 + 14, Y0 + 14)
        for k, (hx, hy) in enumerate(((X0, Y0), (X1, Y0), (X0, Y1), (X1, Y1))):
            cv.coords(hs[k], hx - HS, hy - HS, hx + HS, hy + HS)

    def raise_(i):
        im_id, box, hs, num = ids[i]
        for it in (im_id, box, num, *hs):
            cv.tag_raise(it)

    for i in range(len(items)):
        draw(i)

    def edges(skip):
        """會吸附的線：版面四邊、別張照片的邊(和邊外一個間距)"""
        xs, ys = [ax0, ax1], [ay0, ay1]
        for j in range(len(items)):
            if j == skip:
                continue
            X0, Y0, X1, Y1 = px(j)
            xs += [X0, X1, X0 - gp, X1 + gp]
            ys += [Y0, Y1, Y0 - gp, Y1 + gp]
        return xs, ys

    def snap(v, lines, tol=9):
        best = min(lines, key=lambda L: abs(L - v))
        return best if abs(best - v) <= tol else v

    st = {"i": None, "kind": None, "x": 0, "y": 0, "r0": None, "f0": None, "corner": None, "job": None,
          "snap": None, "swap": None}
    hist, redo = [], []                 # 上一步／重做：每次放開滑鼠記一筆(位置大小＋露出的部分)
    hl = {"box": None, "txt": None, "bg": None}

    def snapshot():
        return [list(r) for r in rects], [list(f) for f in focs]

    def restore(sn):
        rects[:] = [list(r) for r in sn[0]]
        focs[:] = [list(f) for f in sn[1]]
        for i in range(len(items)):
            draw(i)
        paint_hist()

    def push(sn):
        hist.append(sn)
        del hist[:-50]
        redo.clear()
        paint_hist()

    def undo(*_):
        if hist:
            redo.append(snapshot())
            restore(hist.pop())

    def redo_(*_):
        if redo:
            hist.append(snapshot())
            restore(redo.pop())

    def swap_hint(j):
        """拖到第 j 張上 → 那張亮綠框＋「放開＝對調」；j=None 收掉"""
        if j is None:
            for k_ in ("box", "txt", "bg"):
                if hl[k_]:
                    cv.delete(hl[k_])
                    hl[k_] = None
            return
        X0, Y0, X1, Y1 = px(j)
        cx, cy = (X0 + X1) / 2, (Y0 + Y1) / 2
        if hl["box"] is None:
            hl["box"] = cv.create_rectangle(X0, Y0, X1, Y1, outline="#16A34A", width=6)
            hl["bg"] = cv.create_rectangle(0, 0, 0, 0, fill="#16A34A", outline="")
            hl["txt"] = cv.create_text(cx, cy, text=f"放開＝和 {j + 1} 對調", font=(FAM, 18, "bold"), fill="white")
        cv.coords(hl["box"], X0, Y0, X1, Y1)
        cv.coords(hl["txt"], cx, cy)
        cv.itemconfigure(hl["txt"], text=f"放開＝和 {j + 1} 對調")
        bx = cv.bbox(hl["txt"])
        if bx:
            cv.coords(hl["bg"], bx[0] - 12, bx[1] - 6, bx[2] + 12, bx[3] + 6)
        for it in (hl["box"], hl["bg"], hl["txt"]):
            cv.tag_raise(it)

    def under(e, skip):
        """滑鼠指到哪一張(不算正在拖的)"""
        for j in range(len(items)):
            if j == skip:
                continue
            X0, Y0, X1, Y1 = px(j)
            if X0 <= e.x <= X1 and Y0 <= e.y <= Y1:
                return j
        return None

    def hit(e):
        cur = cv.find_withtag("current")
        if not cur:                       # 12-18 沒有「目前指著」的(剛開、鍵盤/程式觸發)→ 用按下的座標找最上面那個
            ov = [k_ for k_ in cv.find_overlapping(e.x, e.y, e.x, e.y)
                  if any(t_[:1] in "ph" and t_[1:].isdigit() for t_ in cv.gettags(k_))]
            cur = ov[-1:]
        if not cur:
            return None, None
        for t in cv.gettags(cur[0]):
            if t.startswith("h") and t[1:].isdigit():
                i = int(t[1:])
                k = ids[i][2].index(cur[0])
                return i, ("resize", k)
            if t.startswith("p") and t[1:].isdigit():
                return int(t[1:]), ("body", None)
        return None, None

    def press(e):
        i, (kind, k) = hit(e) if hit(e)[0] is not None else (None, (None, None))
        if i is None:
            return
        raise_(i)
        pan = pan_var.get() or bool(e.state & 0x0004)
        st.update(i=i, kind="resize" if kind == "resize" else ("pan" if pan else "move"), x=e.x, y=e.y,
                  r0=list(rects[i]), f0=list(focs[i]), corner=k, snap=snapshot(), swap=None)

    def motion(e):
        i = st["i"]
        if i is None:
            return
        dx, dy = e.x - st["x"], e.y - st["y"]
        r0 = st["r0"]
        if st["kind"] == "move":
            X0 = ax0 + r0[0] * AW + dx
            Y0 = ay0 + r0[1] * AH + dy
            cw, ch = r0[2] * AW, r0[3] * AH
            xs, ys = edges(i)
            sx0, sx1 = snap(X0, xs), snap(X0 + cw, xs)
            X0 = sx0 if sx0 != X0 else (sx1 - cw)
            sy0, sy1 = snap(Y0, ys), snap(Y0 + ch, ys)
            Y0 = sy0 if sy0 != Y0 else (sy1 - ch)
            X0 = min(max(X0, ax0), ax1 - cw)
            Y0 = min(max(Y0, ay0), ay1 - ch)
            rects[i][0], rects[i][1] = (X0 - ax0) / AW, (Y0 - ay0) / AH
            draw(i, img=False)
            j = under(e, i)
            st["swap"] = j
            swap_hint(j)
        elif st["kind"] == "resize":
            X0, Y0 = ax0 + r0[0] * AW, ay0 + r0[1] * AH
            X1, Y1 = X0 + r0[2] * AW, Y0 + r0[3] * AH
            k = st["corner"]
            xs, ys = edges(i)
            if k in (0, 2):
                X0 = min(max(snap(X0 + dx, xs), ax0), X1 - 40)
            else:
                X1 = max(min(snap(X1 + dx, xs), ax1), X0 + 40)
            if k in (0, 1):
                Y0 = min(max(snap(Y0 + dy, ys), ay0), Y1 - 40)
            else:
                Y1 = max(min(snap(Y1 + dy, ys), ay1), Y0 + 40)
            rects[i][:] = [(X0 - ax0) / AW, (Y0 - ay0) / AH, (X1 - X0) / AW, (Y1 - Y0) / AH]
            draw(i, img=False)
            if st["job"] is None:                 # 圖跟著變(太頻繁會卡 → 每 60ms 一次)
                st["job"] = top.after(60, lambda: (st.__setitem__("job", None), st["i"] is not None and draw(st["i"])))
        else:                                     # 調露出的部分：拖照片內容
            X0, Y0, X1, Y1 = px(i)
            cw, ch = X1 - X0, Y1 - Y0
            iw, ih = srcs[i].size
            scale = max(cw / iw, ch / ih)
            ex, ey = iw * scale - cw, ih * scale - ch
            f0 = st["f0"]
            focs[i][0] = min(1.0, max(0.0, f0[0] - (dx / ex if ex > 1 else 0)))
            focs[i][1] = min(1.0, max(0.0, f0[1] - (dy / ey if ey > 1 else 0)))
            if st["job"] is None:
                st["job"] = top.after(40, lambda: (st.__setitem__("job", None), st["i"] is not None and draw(st["i"])))

    def release(e):
        i = st["i"]
        st["i"] = None
        if i is None:
            return
        j = st.get("swap")
        st["swap"] = None
        swap_hint(None)
        if j is not None:                 # 放在別張上 → 兩張對調位置(大小跟著位置走)
            rects[i][:] = list(rects[j])
            rects[j][:] = list(st["r0"])
            draw(j)
            raise_(j)
        draw(i)
        if st["snap"] and snapshot() != st["snap"]:
            push(st["snap"])
        st["snap"] = None

    cv.bind("<ButtonPress-1>", press)
    cv.bind("<B1-Motion>", motion)
    cv.bind("<ButtonRelease-1>", release)
    cv.tag_bind("handle", "<Enter>", lambda e: cv.configure(cursor="sizing"))
    cv.tag_bind("handle", "<Leave>", lambda e: cv.configure(cursor=""))
    cv.tag_bind("photo", "<Enter>", lambda e: cv.configure(cursor="fleur"))
    cv.tag_bind("photo", "<Leave>", lambda e: cv.configure(cursor=""))

    def reset():
        sn = snapshot()
        rects[:] = [[(c[0] - x) / w, (c[1] - y) / h, c[2] / w, c[3] / h] for c in auto_cells]
        for f in focs:
            f[:] = [0.5, 0.45]
        for i in range(len(items)):
            draw(i)
        if snapshot() != sn:
            push(sn)

    def save():
        names = [os.path.basename(p_["path"]).lower() for p_ in items]
        lid = MD._frac_id(sorted(names), names, [tuple(r) for r in rects], [tuple(f) for f in focs])
        top.destroy()
        on_save(lid)

    foot = tk.Frame(top, bg=ui.BG, padx=16, pady=10)
    foot.pack(fill=tk.X)
    ui.button(foot, "↺ 回到推薦的排法", reset, "ghost").pack(side=tk.LEFT)
    b_undo = ui.button(foot, "↶ 上一步", undo, "ghost")
    b_undo.pack(side=tk.LEFT, padx=(8, 0))
    b_redo = ui.button(foot, "↷ 重做", redo_, "ghost")
    b_redo.pack(side=tk.LEFT, padx=(8, 0))
    tk.Label(foot, text="Ctrl+Z／Ctrl+Y", font=(FAM, 11), fg=INK2, bg=ui.BG).pack(side=tk.LEFT, padx=(6, 0))

    def paint_hist():
        for b_, on_ in ((b_undo, bool(hist)), (b_redo, bool(redo))):
            try:
                b_.set_enabled(on_)
            except Exception:
                pass
    paint_hist()
    for seq, fn in (("<Control-z>", undo), ("<Control-Z>", undo), ("<Control-y>", redo_), ("<Control-Y>", redo_)):
        top.bind(seq, fn)
    top._undo, top._redo, top._hist = undo, redo_, hist          # 測試用
    ui.button(foot, "✓ 用這個排法", save, "primary").pack(side=tk.RIGHT)
    ui.button(foot, "取消", top.destroy, "ghost").pack(side=tk.RIGHT, padx=(0, 8))
    top.bind("<Escape>", lambda e: top.destroy())
    top.update_idletasks()
    try:                                          # 放在螢幕正中間(用需要的大小算；剛開時實際大小還是 1)
        rw, rh = top.winfo_reqwidth(), top.winfo_reqheight()
        top.geometry(f"+{max(0, (sw - rw) // 2)}+{max(0, (sh - rh) // 2 - 20)}")
    except tk.TclError:
        pass
    top._bg = bg_img
    top.grab_set()
    return top


def _edit_cover(root, photo, facts, style, acc_hex, on_done):
    """12-18 使用者：封面要有質感、售/租可調大小換字體、要能擋掉照片的某些地方 →「🎨 售／租章・遮擋區」：
    左邊大預覽(跟做出來一樣)；在照片上拖一個框＝遮起來(模糊/馬賽克/色塊)，點框＝選取，Delete＝刪掉；
    右邊選章的樣式、字體、大小(style=None：其他版型，只有遮擋區)。↶ 上一步。按「套用」才算數。
    12-18 第二次：資訊卡、章可以直接拖(靠近九宮格會吸過去)；卡片大小三種；✨ 自動找照片空的地方放卡片；
    按住 Shift 拖＝在卡片上也能框遮擋區"""
    import marketing_deck_cover as MC
    top = tk.Toplevel(root)
    top.title("🎨 售／租章・遮擋區" if style else "🎨 遮擋區")      # style="stamp"：其他版型(只有章、遮擋區)
    top.configure(bg=ui.BG)
    top.transient(root)
    src = MC.load_photo(photo, 2000)
    if src is None:
        top.destroy()
        ui.message(root, "封面", "封面照片讀不到")
        return None
    sw, sh = root.winfo_screenwidth(), root.winfo_screenheight()
    Wd = min(sw - 520, 1100)
    H = int(Wd * 9 / 16)
    if H > sh - 330:
        H = sh - 330
        Wd = int(H * 16 / 9)
    name = os.path.basename(photo).lower()
    movable = bool(style) and style not in (MC.COMPANY, "stamp")     # 公司套版／其他版型：卡片、章位置固定，不能拖
    cur = {"stamp": MC.stamp_cfg(), "masks": [list(m) for m in MC.MASKS.get(name, [])], "sel": None, "mode": "mosaic",
           "card": MC.card_cfg()}
    hist = []
    iw, ih = src.size
    wx, wy, ww, wh = MC.fit_window(iw, ih, Wd, H)       # 預覽露出照片的哪一塊(換算框的位置用)

    def to_frac(X, Y):
        return (wx + X / Wd * ww) / iw, (wy + Y / H * wh) / ih

    def to_px(fx, fy):
        return (fx * iw - wx) / ww * Wd, (fy * ih - wy) / wh * H

    head = tk.Frame(top, bg=ui.BG, padx=16, pady=8)
    head.pack(fill=tk.X)
    tk.Label(head, text="在照片上拖一個框＝遮起來（門牌、車牌、路人、別人的招牌）　點框＝選取　Delete＝刪掉"
                        + ("\n白色虛線框（資訊卡、章）可以直接拖；要在卡片上框遮擋區，按住 Shift 拖" if movable else
                           "　右邊選售／租章" if style else ""),
             font=(FAM, 13, "bold"), fg=INK, bg=ui.BG, justify="left", wraplength=Wd + 300).pack(anchor="w")
    mid = tk.Frame(top, bg=ui.BG)
    mid.pack(padx=16)
    cv = tk.Canvas(mid, width=Wd, height=H, bg="#333", highlightthickness=0, cursor="crosshair")
    cv.pack(side=tk.LEFT, anchor="n")
    side = tk.Frame(mid, bg=ui.BG, padx=14)
    side.pack(side=tk.LEFT, anchor="n", fill=tk.Y)
    img = {"ph": None, "chips": []}

    def render():
        if style == "stamp":                       # 其他版型：照片＋章(位置照原本左上)
            pv = ImageOps.fit(MC.apply_masks(src, masks=cur["masks"]), (Wd, H), Image.LANCZOS,
                              centering=MC.FIT_CENTER).convert("RGBA")
            sim, where = MC.stamp_image(facts.get("deal"), int(MC.STAMP_SIDE * Wd), cur["stamp"])
            pv.alpha_composite(sim, (0, 0) if where == "corner" else (int(MC.STAMP_POS[0] * Wd), int(MC.STAMP_POS[1] * H)))
            pv = pv.convert("RGB")
        elif style:
            pv = MC.cover_preview(photo, style, facts, acc_hex, Wd, H, st=cur["stamp"], masks=cur["masks"], src=src, scale=1,
                                  card=cur["card"])
        else:
            pv = ImageOps.fit(MC.apply_masks(src, masks=cur["masks"]), (Wd, H), Image.LANCZOS, centering=MC.FIT_CENTER)
        img["ph"] = ImageTk.PhotoImage(pv, master=top)
        cv.delete("all")
        cv.create_image(0, 0, image=img["ph"], anchor="nw")
        for k, m in enumerate(cur["masks"]):
            x0, y0 = to_px(m[0], m[1])
            x1, y1 = to_px(m[0] + m[2], m[1] + m[3])
            on = k == cur["sel"]
            cv.create_rectangle(x0, y0, x1, y1, outline="#16A34A" if on else "#FACC15", width=4 if on else 2,
                                dash=() if on else (6, 4), tags=(f"m{k}",))
            cv.create_text(x0 + 6, y0 + 4, text=f"{k + 1} {MC.MASK_MODES.get(m[4] if len(m) > 4 else 'blur', '')}",
                           anchor="nw", font=(FAM, 12, "bold"), fill="#FACC15" if not on else "#16A34A", tags=(f"m{k}",))
        if movable:                                  # 卡片、章：白色虛線框(可以拖)
            for kind, (bx0, by0, bx1, by1) in (("card", card_px()), ("stamp", stamp_px())):
                if bx1 > bx0:
                    cv.create_rectangle(bx0, by0, bx1, by1, outline="white", width=2, dash=(5, 4), tags=(f"o_{kind}",))
        paint_side()

    def card_px():
        x_, y_, w_, h_ = MC.card_rect(cur["card"])
        return x_ * Wd, y_ * H, (x_ + w_) * Wd, (y_ + h_) * H

    def stamp_px():
        """章在預覽上的框；斜角緞帶貼角落不能拖 → 空框"""
        im_, where = MC.stamp_image(facts.get("deal"), int(MC.STAMP_SIDE * Wd), cur["stamp"])
        if where == "corner":
            return 0, 0, 0, 0
        sp = cur["stamp"]["pos"] or MC.STAMP_POS
        return sp[0] * Wd, sp[1] * H, sp[0] * Wd + im_.width, sp[1] * H + im_.height

    def snap_():
        return {**cur["stamp"]}, [list(m) for m in cur["masks"]], {**cur["card"]}

    def push(sn=None):
        hist.append(sn or snap_())
        del hist[:-50]
        paint_undo()

    def undo(*_):
        if hist:
            st_, ms, cd = hist.pop()
            cur["stamp"], cur["masks"], cur["sel"], cur["card"] = st_, ms, None, cd
            paint_undo()
            render()

    # ---- 拖框 ----
    drag = {"x": 0, "y": 0, "id": None, "kind": None, "o": None, "sn": None, "job": None}

    def mask_at(X, Y):
        for k in range(len(cur["masks"]) - 1, -1, -1):
            m = cur["masks"][k]
            x0, y0 = to_px(m[0], m[1])
            x1, y1 = to_px(m[0] + m[2], m[1] + m[3])
            if x0 <= X <= x1 and y0 <= Y <= y1:
                return k
        return None

    def inside(b, e):
        return b[2] > b[0] and b[0] <= e.x <= b[2] and b[1] <= e.y <= b[3]

    def press(e):
        kind = None
        if movable and not (e.state & 0x0001):        # 按住 Shift＝一律框遮擋區
            if inside(stamp_px(), e):
                kind = "stamp"
            elif inside(card_px(), e):
                kind = "card"
        o = None
        if kind == "card":
            x_, y_, _w, _h = MC.card_rect(cur["card"])
            o = (x_, y_)
        elif kind == "stamp":
            o = tuple(cur["stamp"]["pos"] or MC.STAMP_POS)
        drag.update(x=e.x, y=e.y, id=None, kind=kind, o=o, sn=snap_() if kind else None)

    def later_render():
        if drag["job"] is None:
            drag["job"] = top.after(70, lambda: (drag.__setitem__("job", None), render()))

    def motion(e):
        if abs(e.x - drag["x"]) + abs(e.y - drag["y"]) < 6 and drag["id"] is None and drag.get("moved") is None:
            return
        if drag["kind"] == "card":                       # 拖卡片：靠近九宮格吸過去
            drag["moved"] = True
            _x, _y, w_, h_ = MC.card_rect(cur["card"])
            nx = min(max(0.0, drag["o"][0] + (e.x - drag["x"]) / Wd), 1 - w_)
            ny = min(max(0.0, drag["o"][1] + (e.y - drag["y"]) / H), 1 - h_)
            nx, ny = MC.snap(nx, ny, w_, h_)
            cur["card"] = dict(cur["card"], x=round(nx, 4), y=round(ny, 4))
            cv.coords("o_card", *card_px())
            later_render()
            return
        if drag["kind"] == "stamp":
            drag["moved"] = True
            b = stamp_px()
            sw_, sh_ = (b[2] - b[0]) / Wd, (b[3] - b[1]) / H
            nx = min(max(0.0, drag["o"][0] + (e.x - drag["x"]) / Wd), 1 - sw_)
            ny = min(max(0.0, drag["o"][1] + (e.y - drag["y"]) / H), 1 - sh_)
            for cx_, cy_ in ((MC.STAMP_POS[0], MC.STAMP_POS[1]), (1 - MC.STAMP_POS[0] - sw_, MC.STAMP_POS[1]),
                             (MC.STAMP_POS[0], 1 - MC.STAMP_POS[1] - sh_), (1 - MC.STAMP_POS[0] - sw_, 1 - MC.STAMP_POS[1] - sh_)):
                if abs(nx - cx_) < 0.03 and abs(ny - cy_) < 0.05:     # 四個角吸過去
                    nx, ny = cx_, cy_
            cur["stamp"] = dict(cur["stamp"], pos=[round(nx, 4), round(ny, 4)])
            cv.coords("o_stamp", *stamp_px())
            later_render()
            return
        if drag["id"] is None:
            drag["id"] = cv.create_rectangle(drag["x"], drag["y"], e.x, e.y, outline="#FACC15", width=3)
        cv.coords(drag["id"], drag["x"], drag["y"], e.x, e.y)

    def release(e):
        if drag["kind"] in ("card", "stamp"):
            moved = drag.pop("moved", None)
            if moved and drag["sn"]:
                push(drag["sn"])
            drag.update(kind=None, sn=None)
            render()
            return
        drag.pop("moved", None)
        if drag["id"] is None:                       # 只是點一下 → 選框(再點空白取消)
            cur["sel"] = mask_at(e.x, e.y)
            render()
            return
        X0, X1 = sorted((max(0, min(Wd, drag["x"])), max(0, min(Wd, e.x))))
        Y0, Y1 = sorted((max(0, min(H, drag["y"])), max(0, min(H, e.y))))
        drag["id"] = None
        if X1 - X0 < 8 or Y1 - Y0 < 8:
            render()
            return
        push()
        fx0, fy0 = to_frac(X0, Y0)
        fx1, fy1 = to_frac(X1, Y1)
        cur["masks"].append([round(fx0, 4), round(fy0, 4), round(fx1 - fx0, 4), round(fy1 - fy0, 4), cur["mode"]])
        cur["sel"] = len(cur["masks"]) - 1
        render()

    def delete(*_):
        if cur["sel"] is not None and cur["sel"] < len(cur["masks"]):
            push()
            cur["masks"].pop(cur["sel"])
            cur["sel"] = None
            render()

    cv.bind("<ButtonPress-1>", press)
    cv.bind("<B1-Motion>", motion)
    cv.bind("<ButtonRelease-1>", release)
    top.bind("<Delete>", delete)
    top.bind("<Control-z>", undo)
    top.bind("<Control-Z>", undo)

    # ---- 右邊：遮擋方式＋章 ----
    def chip(parent, text, on, cmd, image=None, width=None):
        b = tk.Label(parent, text=text, image=image, compound="top" if image else None, font=(FAM, 12, "bold"),
                     fg="white" if on else INK, bg="#1565C0" if on else "white", padx=6, pady=4, cursor="hand2",
                     highlightthickness=1, highlightbackground="#9AA5B4", width=width or 0)
        b.bind("<Button-1>", lambda e: cmd())
        return b

    def set_mode(md):
        cur["mode"] = md
        if cur["sel"] is not None and cur["sel"] < len(cur["masks"]):   # 選了框 → 改那個框的方式
            push()
            m = cur["masks"][cur["sel"]]
            m[4:] = [md]
            render()
        else:
            paint_side()

    def set_stamp(k, v):
        push()
        cur["stamp"] = dict(cur["stamp"], **{k: v})
        render()

    def set_card(**kw):
        push()
        cur["card"] = dict(cur["card"], **kw)
        render()

    def auto_card():
        spot = MC.auto_spot(MC.apply_masks(src, masks=cur["masks"]), cur["card"]["size"])
        if spot:
            set_card(x=spot[0], y=spot[1])

    def paint_side():
        for w_ in side.winfo_children():
            w_.destroy()
        img["chips"] = []
        tk.Label(side, text="遮擋方式", font=(FAM, 15, "bold"), fg=INK, bg=ui.BG).pack(anchor="w")
        r_ = tk.Frame(side, bg=ui.BG)
        r_.pack(anchor="w", pady=(4, 2))
        sel_m = cur["masks"][cur["sel"]] if cur["sel"] is not None and cur["sel"] < len(cur["masks"]) else None
        now = (sel_m[4] if sel_m and len(sel_m) > 4 else cur["mode"])
        for md, nm in MC.MASK_MODES.items():
            chip(r_, nm, md == now, lambda md=md: set_mode(md)).pack(side=tk.LEFT, padx=(0, 6))
        tk.Label(side, text=(f"已選第 {cur['sel'] + 1} 個框：點上面換方式" if sel_m else
                             f"共 {len(cur['masks'])} 個遮擋框" if cur["masks"] else "還沒有遮擋框：在照片上拖一個"),
                 font=(FAM, 12), fg=INK2, bg=ui.BG).pack(anchor="w")
        if sel_m:
            ui.button(side, "✕ 刪掉這個框", delete, "ghost").pack(anchor="w", pady=(4, 0))
        if not style:
            return
        if not movable:                              # 公司套版：只選章的樣式、字體、大小
            tk.Label(side, text="售／租章", font=(FAM, 15, "bold"), fg=INK, bg=ui.BG).pack(anchor="w", pady=(16, 0))
        if movable:
            tk.Label(side, text="資訊卡", font=(FAM, 15, "bold"), fg=INK, bg=ui.BG).pack(anchor="w", pady=(16, 0))
        if movable:
            tk.Label(side, text="直接拖卡片換位置（靠近九宮格會吸過去）", font=(FAM, 12), fg=INK2, bg=ui.BG).pack(anchor="w")
            r_ = tk.Frame(side, bg=ui.BG)
            r_.pack(anchor="w", pady=(4, 0))
            tk.Label(r_, text="大小", font=(FAM, 13, "bold"), fg=INK, bg=ui.BG).pack(side=tk.LEFT, padx=(0, 6))
            for k, (nm, _k) in MC.CARD_SIZES.items():
                chip(r_, nm, k == cur["card"]["size"], lambda k=k: set_card(size=k), width=3).pack(side=tk.LEFT, padx=(0, 6))
            r_ = tk.Frame(side, bg=ui.BG)
            r_.pack(anchor="w", pady=(6, 0))
            chip(r_, "✨ 自動找空的地方", False, auto_card).pack(side=tk.LEFT, padx=(0, 6))
            chip(r_, "↺ 放回原位", False, lambda: set_card(x=None, y=None)).pack(side=tk.LEFT)
            tk.Label(side, text="售／租章（也可以直接拖）", font=(FAM, 15, "bold"), fg=INK, bg=ui.BG).pack(anchor="w",
                                                                                              pady=(14, 0))
        deal = facts.get("deal")
        grid = tk.Frame(side, bg=ui.BG)
        grid.pack(anchor="w", pady=(4, 0))
        for i, (k, nm) in enumerate(MC.STAMP_STYLES.items()):
            im, _w = MC.stamp_image(deal, 46, dict(cur["stamp"], style=k, size="M"))
            bgc = Image.new("RGBA", (96, 66), (210, 218, 228, 255))
            bgc.alpha_composite(im.resize((min(90, im.width), int(im.height * min(90, im.width) / im.width)))
                                if im.width > 90 else im, (max(0, (96 - min(90, im.width)) // 2), 4))
            ph_ = ImageTk.PhotoImage(bgc, master=top)
            img["chips"].append(ph_)
            chip(grid, nm, k == cur["stamp"]["style"], lambda k=k: set_stamp("style", k), ph_).grid(
                row=i // 3, column=i % 3, padx=3, pady=3, sticky="nsew")
        tk.Label(side, text="字體", font=(FAM, 13, "bold"), fg=INK, bg=ui.BG).pack(anchor="w", pady=(10, 0))
        r_ = tk.Frame(side, bg=ui.BG)
        r_.pack(anchor="w", pady=(4, 0))
        for k, (nm, _f, _v) in MC.STAMP_FONTS.items():
            chip(r_, nm, k == cur["stamp"]["font"], lambda k=k: set_stamp("font", k)).pack(side=tk.LEFT, padx=(0, 6))
        tk.Label(side, text="大小", font=(FAM, 13, "bold"), fg=INK, bg=ui.BG).pack(anchor="w", pady=(10, 0))
        r_ = tk.Frame(side, bg=ui.BG)
        r_.pack(anchor="w", pady=(4, 0))
        for k, (nm, *_k) in MC.STAMP_SIZES.items():
            chip(r_, nm, k == cur["stamp"]["size"], lambda k=k: set_stamp("size", k), width=4).pack(side=tk.LEFT, padx=(0, 6))
        if cur["stamp"].get("pos"):
            chip(r_, "↺ 章放回原位", False, lambda: set_stamp("pos", None)).pack(side=tk.LEFT, padx=(6, 0))
        tk.Label(side, text="章做成圖片放進簡報：\niPad、手機沒有這個字體也一樣", font=(FAM, 11), fg=INK2, bg=ui.BG,
                 justify="left").pack(anchor="w", pady=(10, 0))

    def apply():
        if style:
            MC.STAMP.clear()
            MC.STAMP.update(cur["stamp"])
            MC.CARD_POS.clear()
            MC.CARD_POS.update(cur["card"])
        if cur["masks"]:
            MC.MASKS[name] = [list(m) for m in cur["masks"]]
        else:
            MC.MASKS.pop(name, None)
        top.destroy()
        on_done()

    foot = tk.Frame(top, bg=ui.BG, padx=16, pady=10)
    foot.pack(fill=tk.X)
    b_undo = ui.button(foot, "↶ 上一步", undo, "ghost")
    b_undo.pack(side=tk.LEFT)
    tk.Label(foot, text="遮擋區記在這張照片上：照片頁用到它也會遮", font=(FAM, 12), fg=INK2, bg=ui.BG).pack(side=tk.LEFT,
                                                                                                    padx=(12, 0))
    ui.button(foot, "✓ 套用", apply, "primary").pack(side=tk.RIGHT)
    ui.button(foot, "取消", top.destroy, "ghost").pack(side=tk.RIGHT, padx=(0, 8))
    top.bind("<Escape>", lambda e: top.destroy())

    def paint_undo():
        try:
            b_undo.set_enabled(bool(hist))
        except Exception:
            pass
    paint_undo()
    render()
    top.update_idletasks()
    try:
        rw, rh = top.winfo_reqwidth(), top.winfo_reqheight()
        top.geometry(f"+{max(0, (sw - rw) // 2)}+{max(0, (sh - rh) // 2 - 20)}")
    except tk.TclError:
        pass
    top._cur, top._apply, top._undo, top._cv = cur, apply, undo, cv          # 測試用
    top.grab_set()
    return top


def _plan_panel(body, photos, state, back_cover, W, root=None, rerender=None, sc=1.0):
    """12-17 使用者：簡報像猜盲盒 → 第④步最上面先列「這份簡報大概會有哪些頁」：
    固定頁、第②步勾的資料頁、照片頁(每頁幾張、排起來會怎樣，有問題的標橘色)；改照片分類馬上跟著變。
    12-17 使用者：版面要能選 → 每個照片頁下面列 2~4 種排法的小樣(用真的照片)，點了就用那種(記住)"""
    import marketing_deck as MD
    fr = tk.Frame(body, bg="#FFF8E6", padx=14, pady=10, highlightthickness=2, highlightbackground="#E0A030")
    fr.pack(fill=tk.X, pady=(0, 12))
    tk.Label(fr, text="📋 這份簡報大概會有這些頁（要看真正的樣子 → 按下面「👀 整份預覽」）", font=(FAM, 16, "bold"),
             fg="#7A3E00", bg="#FFF8E6").pack(anchor="w")
    secs = [x.get("title") for x in (state.get("sections") or []) if x.get("on") and x.get("title")]
    tk.Label(fr, text="・固定頁：封面、物件介紹等" + ("　＋ 封底" if back_cover else ""), font=(FAM, 13, "bold"), fg=INK,
             bg="#FFF8E6", anchor="w", justify="left").pack(fill=tk.X, pady=(6, 0))
    if secs:
        tk.Label(fr, text="・資料頁（第②步勾的）：" + "、".join(secs), font=(FAM, 13, "bold"), fg=INK, bg="#FFF8E6",
                 anchor="w", justify="left", wraplength=W - 120).pack(fill=tk.X, pady=(2, 0))
    pages = list(state.get("pages") or [state.get("page") or "a4l"])
    view = state.get("lay_view") if state.get("lay_view") in pages else pages[0]
    head = tk.Frame(fr, bg="#FFF8E6")
    head.pack(fill=tk.X, pady=(4, 0))
    chosen = [p for p in photos if p["cat"] != "不使用"]
    try:
        plan = MD.photo_page_plan(chosen, state.get("template"), view, state.get("theme"))
        status = MD.plan_photo_pages(chosen, state.get("template"), view, state.get("theme"))
        opts = [MD.layout_options(items, *area, maxg=maxg) for _t, items, area, maxg in plan]
        MD.set_page(view)
        plan = MD.photo_page_plan(chosen, state.get("template"), view, state.get("theme"))   # 座標再設一次(畫小樣要用)
    except Exception as e:
        plan, status, opts = [], [], []
        tk.Label(fr, text=f"（照片頁沒辦法預估：{e}）", font=(FAM, 12), fg=INK2, bg="#FFF8E6").pack(anchor="w")
    tk.Label(head, text=f"・照片頁 {len(plan)} 頁（每頁可以點選照片怎麼排）", font=(FAM, 13, "bold"), fg=INK,
             bg="#FFF8E6").pack(side=tk.LEFT)
    if len(pages) > 1:                     # 做好幾種版面：切換看哪一種的排法(各記各的)
        tk.Label(head, text="　看：", font=(FAM, 13, "bold"), fg=INK, bg="#FFF8E6").pack(side=tk.LEFT)
        for pg in pages:
            on = pg == view
            b = tk.Label(head, text=f" {MD.PAGES[pg][0]} ", font=(FAM, 12, "bold"), cursor="hand2",
                         fg="white" if on else "#0D47A1", bg="#1565C0" if on else "#DCE9FA", padx=6, pady=2)
            b.pack(side=tk.LEFT, padx=(0, 6))
            b.bind("<Button-1>", lambda e, pg=pg: (state.__setitem__("lay_view", pg), rerender and rerender()))
    imgs = state.setdefault("_layout_imgs", [])
    imgs.clear()
    portrait = view == "a4p"
    _n, pw_, ph_ = MD.PAGES[view]
    # 12-17 使用者：小樣太小、空白多 → 依視窗寬度放大到一排剛好排滿；螢幕小放不下就那一排左右拉
    try:
        body.update_idletasks()
        avail = max(body.winfo_width(), W) - int(110 * sc)
    except tk.TclError:
        avail = W - int(110 * sc)
    lo, hi = (int(150 * sc), int(230 * sc)) if portrait else (int(210 * sc), int(330 * sc))

    def open_big(items, cells, area, title):
        """🔍 放大：用大一點的照片畫一張，開大圖預覽(可縮放)"""
        import tempfile
        try:
            big = _layout_tile(items, cells, area, view, 1000 if portrait else 1500, size=1600,
                               theme=state.get("theme") or "fzt")
            fd, path = tempfile.mkstemp(prefix="layout_", suffix=".png")
            os.close(fd)
            big.save(path)
            _preview(root, path, title)
        except Exception as e:
            ui.message(root, "放大", f"放大不了：{e}")
    for k, (title, items, area, maxg) in enumerate(plan):
        st = status[k] if k < len(status) else (title, len(items), "ok", "")
        bad = st[2] in ("blur", "gap")
        stl = tk.Label(fr, text=f"　　{'⚠' if bad else '✓'} {title}　{len(items)} 張　— {st[3]}",
                       font=(FAM, 13, "bold" if bad else "normal"), fg="#B35400" if bad else INK, bg="#FFF8E6", anchor="w",
                       justify="left", wraplength=W - 140)
        stl.pack(fill=tk.X, pady=(6, 0))
        op = opts[k] if k < len(opts) else []
        if not op or root is None:              # 1 張照片沒得排；只有推薦一種也能「自己排」
            continue
        key = MD.layout_key(items, view)
        cur = MD.PHOTO_LAYOUTS.get(key, "auto")
        if cur != "auto" and cur not in [o[0] for o in op]:
            op = op + [(cur, MD.layout_cells(cur, items, *area) or op[0][1], 0)]
        tw = max(lo, min(hi, (avail - 16 * len(op)) // len(op)))
        th = int(tw * ph_ / pw_)
        if (tw + 16) * len(op) > avail:              # 放不下 → 這一排可以左右拉
            holder = tk.Frame(fr, bg="#FFF8E6")
            holder.pack(fill=tk.X, padx=(34, 0), pady=(2, 0))
            hc = tk.Canvas(holder, bg="#FFF8E6", highlightthickness=0, height=th + int(64 * sc))
            hs = ttk.Scrollbar(holder, orient="horizontal", command=hc.xview)
            hc.configure(xscrollcommand=hs.set)
            hc.pack(fill=tk.X)
            hs.pack(fill=tk.X)
            row = tk.Frame(hc, bg="#FFF8E6")
            hc.create_window((0, 0), window=row, anchor="nw")
            row.bind("<Configure>", lambda e, hc=hc: hc.configure(scrollregion=hc.bbox("all")))
            hc.bind("<Shift-MouseWheel>", lambda e, hc=hc: hc.xview_scroll(int(-e.delta / 120), "units"))
        else:
            row = tk.Frame(fr, bg="#FFF8E6")
            row.pack(anchor="w", padx=(34, 0), pady=(2, 0))
        rs = {"cur": cur, "tiles": []}          # 這一排：目前選哪個、每個小樣的元件(換選擇只改顏色，不整頁重畫)

        def paint_row(rs=rs, stl=stl, title=title, items=items, st=st):
            for lid_, cell_, bar_, cl_, nm__ in rs["tiles"]:
                on_ = lid_ == rs["cur"]
                c1 = "#1565C0" if on_ else "#C9D3E0"
                try:
                    cell_.configure(bg=c1, padx=3 if on_ else 1, pady=3 if on_ else 1)
                    bar_.configure(bg="#1565C0" if on_ else "white")
                    cl_.configure(text=("✓ " if on_ else "") + nm__, fg="white" if on_ else INK,
                                  bg="#1565C0" if on_ else "white")
                except tk.TclError:
                    pass
            if rs["cur"] == "auto":
                txt, bad_ = f"　　{'⚠' if st[2] in ('blur', 'gap') else '✓'} {title}　{len(items)} 張　— {st[3]}", \
                    st[2] in ("blur", "gap")
                if st[3] == "用你選的排法":
                    txt, bad_ = f"　　✓ {title}　{len(items)} 張　— 推薦（自動）", False
            else:
                txt, bad_ = f"　　✓ {title}　{len(items)} 張　— 用你選的排法（再點一次可以放大、自己調）", False
            try:
                stl.configure(text=txt, fg="#B35400" if bad_ else INK, font=(FAM, 13, "bold" if bad_ else "normal"))
            except tk.TclError:
                pass

        # 12-17 使用者：要能手動調整大小、位置 → ✏️ 自己排(從 start 這種排法開始調)
        def edit_this(e=None, items=items, area=area, title=title, key=key, op=op, rs=rs, start=None):
            cur_ = start or rs["cur"]
            cells_now = MD.layout_cells(cur_, items, *area) if cur_ != "auto" else None
            cells_now = cells_now or op[0][1]
            foc = MD.layout_focus(cur_, items) if cur_ != "auto" else [None] * len(items)

            def saved(lid, key=key):
                MD.PHOTO_LAYOUTS[key] = lid
                if rerender:
                    rerender()
            MD.set_page(view)
            MD.photo_page_plan(chosen, state.get("template"), view, state.get("theme"))     # 座標設回這種版面
            _edit_layout(root, items, cells_now, foc, area, view, state.get("theme") or "fzt", title, op[0][1], saved)

        for n_, (lid, cells, _fill) in enumerate(op):
            on = lid == cur
            cell = tk.Frame(row, bg="#1565C0" if on else "#C9D3E0", padx=3 if on else 1, pady=3 if on else 1,
                            cursor="hand2")
            cell.pack(side=tk.LEFT, padx=(0, 10))
            try:
                ph = ImageTk.PhotoImage(_layout_tile(items, cells, area, view, tw, theme=state.get("theme") or "fzt"),
                                        master=root)
                imgs.append(ph)
                lb = tk.Label(cell, image=ph, bd=0, bg="white", cursor="hand2")
            except Exception:
                lb = tk.Label(cell, text="(小樣)", width=10, height=6, bg="white")
            lb.pack()
            nm_ = ("推薦（自動）" if lid == "auto" else MD.LAYOUT_NAMES.get(lid) or
                   ("自己排的" if lid.startswith("frac:") else f"排法 {n_ + 1}"))
            bar = tk.Frame(cell, bg="#1565C0" if on else "white")
            bar.pack(fill=tk.X)
            cl = tk.Label(bar, text=("✓ " if on else "") + nm_, font=(FAM, 12, "bold"), fg="white" if on else INK,
                          bg="#1565C0" if on else "white", cursor="hand2")
            cl.pack(side=tk.LEFT, padx=(6, 0), pady=2)
            zm = tk.Label(bar, text="🔍 放大", font=(FAM, 11, "bold"), fg="#0D47A1", bg="#DCE9FA", cursor="hand2",
                          padx=6, pady=1)
            zm.pack(side=tk.RIGHT, padx=4, pady=3)
            zm.bind("<Button-1>", lambda e, it=items, c=cells, a=area, t=f"{title}－{nm_}": open_big(it, c, a, t))
            rs["tiles"].append((lid, cell, bar, cl, nm_))

            def choose(e=None, lid=lid, key=key, rs=rs, paint_row=paint_row, edit_this=edit_this):
                """12-17 使用者：第一次點＝選這個(只換框色，不閃)；點已經選的＝打開大視窗(可以放大看、自己調)"""
                if lid == rs["cur"]:
                    edit_this(start=lid)
                    return
                if lid == "auto":
                    MD.PHOTO_LAYOUTS.pop(key, None)
                else:
                    MD.PHOTO_LAYOUTS[key] = lid
                rs["cur"] = lid
                paint_row()
            for w_ in (cell, lb, cl, bar):
                w_.bind("<Button-1>", choose)
        ed = tk.Frame(row, bg="#FFF3E0", highlightthickness=2, highlightbackground="#E08A00", cursor="hand2")
        ed.pack(side=tk.LEFT, padx=(4, 10), anchor="n")
        el = tk.Label(ed, text="✏️\n自己排\n（拖曳、\n拉大小）", font=(FAM, 13, "bold"), fg="#7A3E00", bg="#FFF3E0",
                      cursor="hand2", padx=14, pady=int(th * 0.25))
        el.pack()
        for w_ in (ed, el):
            w_.bind("<Button-1>", edit_this)


def _step_arrange(root, photos, facts, state, sc, W, can_preview=False):
    from marketing_deck import CATS, CAT_MENU, CAT_SEP, LAYOUT_CAT, PAGES, TEMPLATES, PHOTO_PAGES, STREET_PHOTO_PAGES, caption_of, guess_cat, ordered, split_pages
    from marketing_deck import cat_menu
    CAT_MENU = cat_menu(state.get("template"))
    from marketing_deck import photo_pages_for
    PHOTO_PAGES = photo_pages_for(state.get("template"))      # 各版型照片頁分法不同(透天外觀街景在前、店面營業空間…)
    stage = tk.Frame(root, bg=ui.BG)
    stage.pack(fill=tk.BOTH, expand=True)
    done = tk.StringVar(master=root)
    TW, TH = int(168 * sc), int(118 * sc)            # 已選用的縮圖
    SW_, SH_ = int(120 * sc), int(84 * sc)           # 不使用的縮圖(小一點)
    tname = TEMPLATES.get(state["template"], TEMPLATES["building"])[1]
    ui.header(stage, f"🎞 行銷簡報（{tname}・{_page_names(state)}）",
              f"{facts.get('short') or facts.get('title', '')}　確認每頁放哪些照片、順序、封面與說明，好了就產生")
    foot = ui.footer(stage)
    _steps_bar(stage, 4)

    # 上方工具列：封面顯示專案人員
    tool = tk.Frame(stage, bg=ui.BG, padx=16, pady=4)
    tool.pack(fill=tk.X)
    ag_var = tk.BooleanVar(master=root, value=state.get("show_agents", True))
    ui.big_check(tool, ag_var).pack(side=tk.LEFT)
    names = "、".join(facts.get("agents") or []) or "（物件編輯器沒有承辦人）"
    lab = tk.Label(tool, text=f"封面顯示專案人員：{names}", font=(FAM, 14, "bold"), fg=INK, bg=ui.BG, cursor="hand2")
    lab.pack(side=tk.LEFT, padx=(8, 0))
    lab.bind("<Button-1>", lambda e: ag_var.set(not ag_var.get()))
    # 封底(直式 LOGO＋Full Life＋公司電話)：使用者自己選要不要
    bc_var = tk.BooleanVar(master=root, value=state.get("back_cover", False))
    ui.big_check(tool, bc_var).pack(side=tk.LEFT, padx=(28, 0))
    lab2 = tk.Label(tool, text="加封底（公司 LOGO、Full Life、電話）", font=(FAM, 14, "bold"), fg=INK, bg=ui.BG, cursor="hand2")
    lab2.pack(side=tk.LEFT, padx=(8, 0))
    lab2.bind("<Button-1>", lambda e: bc_var.set(not bc_var.get()))
    # 📇 12-03：阿生地圖有開電子名片才出現；勾掉＝個人版封面不放 QR、PO 社團貼文不加名片網址(記住，下次也不放)
    card_var = None
    try:
        import my_card
        _card = my_card.load()
    except Exception:
        my_card, _card = None, None
    if _card:
        card_var = tk.BooleanVar(master=root, value=my_card.enabled())
        mine = bool(my_card.for_agents(facts.get("agents") or [], check_pref=False))
        ui.big_check(tool, card_var).pack(side=tk.LEFT, padx=(28, 0))
        lab3 = tk.Label(tool, text="放我的電子名片 QR" + ("" if mine else "（這件承辦人沒有你，不會放）"),
                        font=(FAM, 14, "bold"), fg=INK if mine else INK2, bg=ui.BG, cursor="hand2")
        lab3.pack(side=tk.LEFT, padx=(8, 0))
        lab3.bind("<Button-1>", lambda e: card_var.set(not card_var.get()))

    body, canvas = ui.scroll_body(stage)
    thumbs = {}               # (路徑, 小圖?) → PhotoImage
    labels = {}               # (路徑, 小圖?) → 目前畫面上的縮圖 Label
    pending = set()
    q = queue.Queue()
    alive = {"on": True}

    def _load(path, small):
        try:
            im = Image.open(path)
            w, h = (SW_, SH_) if small else (TW, TH)
            im.draft("RGB", (w * 2, h * 2))
            im = ImageOps.exif_transpose(im).convert("RGB")
            im.thumbnail((w, h))
            return im
        except Exception:
            return None

    def want_thumb(path, small):
        key = (path, small)
        if key in thumbs:
            return thumbs[key]
        if key not in pending:
            pending.add(key)
            threading.Thread(target=lambda: q.put((key, _load(path, small))), daemon=True).start()
        return None

    def pump():
        if not alive["on"]:
            return
        try:
            while True:
                key, im = q.get_nowait()
                if im is not None:
                    thumbs[key] = ImageTk.PhotoImage(im)
                    lb = labels.get(key)
                    if lb is not None:
                        try:
                            lb.configure(image=thumbs[key])
                        except tk.TclError:
                            pass
        except queue.Empty:
            pass
        root.after(80, pump)
    root.after(80, pump)
    blank_big = tk.PhotoImage(master=root, width=TW, height=TH)
    blank_small = tk.PhotoImage(master=root, width=SW_, height=SH_)

    def next_order():
        return max([p.get("order", 0) for p in photos] + [0]) + 1

    def set_cat(p, cat):
        if cat == p["cat"]:
            return
        if cat == "封面":                             # 封面只有一張：原本的封面回到它之前的分類
            for o in photos:
                if o is not p and o["cat"] == "封面":
                    o["cat"] = o.pop("prev", None) or guess_cat(o["name"])
                    if o["cat"] == "封面":
                        o["cat"] = "不使用"
            p["prev"] = p["cat"] if p["cat"] != "不使用" else "陽台景觀"
        p["cat"] = cat
        p["order"] = next_order()
        render()

    def move(p, items, d):
        """在同一頁裡往前/往後移一格"""
        for i, it in enumerate(items):
            it["order"] = i + 1
        i = items.index(p)
        j = i + d
        if 0 <= j < len(items):
            items[i]["order"], items[j]["order"] = items[j]["order"], items[i]["order"]
        render()

    # ===== 滑鼠拖曳排序 =====
    # 拖照片縮圖：放到別張照片上 → 插到那張的位置(跨頁就換到那一頁)；放到某頁標題/空白處 → 排到那頁最後；
    # 放到「不使用」區 → 不使用。按住不動直接放開 = 沒事(不會誤觸)
    tile_of = {}              # 照片框 Frame → 照片
    zone_of = {}              # 頁面區塊 Frame → 那頁的分類(tuple)；不使用區 → ("不使用",)
    drag = {"p": None, "x": 0, "y": 0, "on": False, "ghost": None, "hl": None}

    def _find(widget, table):
        w = widget
        while w is not None:
            if w in table:
                return w
            w = getattr(w, "master", None)
        return None

    def _highlight(fr):
        old = drag["hl"]
        if old is fr:
            return
        if old is not None:
            try:
                old.configure(highlightbackground=old._orig_hl, highlightthickness=old._orig_th)
            except tk.TclError:
                pass
        drag["hl"] = fr
        if fr is not None:
            try:
                fr._orig_hl = fr.cget("highlightbackground")
                fr._orig_th = fr.cget("highlightthickness")
                fr.configure(highlightbackground="#E8590C", highlightthickness=max(3, fr._orig_th))
            except tk.TclError:
                drag["hl"] = None

    def drag_start(e, p):
        drag.update(p=p, x=e.x_root, y=e.y_root, on=False)

    def drag_motion(e):
        p = drag["p"]
        if p is None:
            return
        if not drag["on"]:
            if abs(e.x_root - drag["x"]) + abs(e.y_root - drag["y"]) < 8:
                return
            drag["on"] = True
            g = tk.Toplevel(root)
            g.overrideredirect(True)
            g.attributes("-topmost", True)
            try:
                g.attributes("-alpha", 0.85)
            except tk.TclError:
                pass
            img = thumbs.get((p["path"], True)) or thumbs.get((p["path"], False))
            tk.Label(g, image=img, text="" if img else p["name"], font=(FAM, 12, "bold"), bg="#E8590C", fg="white",
                     bd=3, relief="solid").pack()
            drag["ghost"] = g
            root.configure(cursor="fleur")
        drag["ghost"].geometry(f"+{e.x_root + 14}+{e.y_root + 10}")
        w = root.winfo_containing(e.x_root, e.y_root)
        hit = _find(w, tile_of) if w else None
        if hit is None and w is not None:
            hit = _find(w, zone_of)
        _highlight(hit if (hit is None or tile_of.get(hit) is not p) else None)
        # 拖到捲動區的上下邊緣 → 自動捲動
        cy = canvas.winfo_rooty()
        ch = canvas.winfo_height()
        if e.y_root < cy + 50:
            canvas.yview_scroll(-1, "units")
        elif e.y_root > cy + ch - 50:
            canvas.yview_scroll(1, "units")

    def drag_end(e):
        p, was_on = drag["p"], drag["on"]
        drag.update(p=None, on=False)
        if drag["ghost"] is not None:
            drag["ghost"].destroy()
            drag["ghost"] = None
        root.configure(cursor="")
        _highlight(None)
        if p is None or not was_on:
            return
        w = root.winfo_containing(e.x_root, e.y_root)
        if w is None:
            return
        t = _find(w, tile_of)
        if t is not None:
            drop_on_photo(p, tile_of[t])
            return
        z = _find(w, zone_of)
        if z is not None:
            drop_on_zone(p, zone_of[z])

    def _group_cats(cat):
        if cat == "封面":
            return ("封面",)
        for _t, cats, _c in PHOTO_PAGES:
            if cat in cats:
                return tuple(cats)
        return (cat,)

    def drop_on_photo(p, q):
        if q is p:
            return
        if q["cat"] == "不使用":
            set_cat(p, "不使用")
            return
        if q["cat"] == "封面":
            set_cat(p, "封面")
            return
        cats = _group_cats(q["cat"])
        items = ordered([o for o in photos if o["cat"] in cats])
        same = p in items
        before = same and items.index(p) < items.index(q)
        if p["cat"] not in cats:                      # 跨頁：換成目標那頁(用目標照片的分類)
            if p["cat"] == "封面":
                p.pop("prev", None)
            p["cat"] = q["cat"]
        rest = [o for o in items if o is not p]
        k = rest.index(q) + (1 if before else 0)       # 往後拖放在目標後面、往前拖放在目標前面
        rest.insert(k, p)
        for i, o in enumerate(rest):
            o["order"] = i + 1
        render()

    def drop_on_zone(p, cats):
        if cats == ("不使用",):
            set_cat(p, "不使用")
            return
        if cats == ("封面",):
            set_cat(p, "封面")
            return
        if p["cat"] in cats:                          # 同一頁 → 排到最後
            p["order"] = next_order()
            render()
            return
        if p["cat"] == "封面":
            p.pop("prev", None)
        p["cat"] = cats[0]
        p["order"] = next_order()
        render()

    def draggable(widget, p):
        widget.configure(cursor="fleur")
        widget.bind("<ButtonPress-1>", lambda e, p=p: drag_start(e, p))
        widget.bind("<B1-Motion>", drag_motion)
        widget.bind("<ButtonRelease-1>", drag_end)

    def add_photos():
        paths = filedialog.askopenfilenames(parent=root, title="新增照片",
                                            filetypes=[("照片", "*.jpg *.jpeg *.png *.webp *.bmp"), ("全部", "*.*")])
        have = {p["name"].lower() for p in photos}
        n = 0
        for path in paths:
            nm = os.path.basename(path)
            if nm.lower() in have:
                continue
            cat = guess_cat(nm)
            photos.append({"path": path, "name": nm, "ad": False, "added": True,
                           "cat": cat if cat != "不使用" else "其他空間", "order": next_order()})
            have.add(nm.lower())
            n += 1
        if n:
            render()

    def remove_added(p):
        if ui.message(root, "移除照片", f"把「{p['name']}」從清單移除？\n（只是不放進簡報，原本的照片檔不會刪掉）", kind="ask", ok="移除"):
            photos.remove(p)
            render()

    def caption_entry(parent, p):
        cap = tk.StringVar(master=root, value=p["cap"] if "cap" in p else caption_of(p))
        e = tk.Entry(parent, textvariable=cap, font=(FAM, 12), fg=INK, relief="flat", highlightthickness=1,
                     highlightbackground=UNUSED, highlightcolor=USED, width=max(10, TW // 13))
        e.pack(fill=tk.X, pady=(4, 0), ipady=2)
        cap.trace_add("write", lambda *a: p.__setitem__("cap", cap.get()))

    def small_btn(parent, text, cmd, fg=INK, bg="#E2E8F0"):
        b = tk.Button(parent, text=text, command=cmd, font=(FAM, 12, "bold"), fg=fg, bg=bg, activebackground="#CBD5E1",
                      relief="flat", bd=0, padx=8, pady=2, cursor="hand2")
        b.pack(side=tk.LEFT, padx=(0, 4))
        return b

    def sel_tile(parent, p, items, idx, over):
        color = COVER if p["cat"] == "封面" else LAYOUT if p["cat"] == LAYOUT_CAT else (ORANGE if over else USED)
        fr = tk.Frame(parent, bg="white", highlightthickness=2, highlightbackground=color, padx=6, pady=6)
        img = want_thumb(p["path"], False)
        lb = tk.Label(fr, image=img or blank_big, bg="#E2E8F0", bd=0)
        lb.pack()
        labels[(p["path"], False)] = lb
        tile_of[fr] = p
        draggable(lb, p)
        top = tk.Frame(fr, bg="white")
        top.pack(fill=tk.X, pady=(4, 0))
        tag = "封面" if p["cat"] == "封面" else f"{idx + 1}"
        tk.Label(top, text=f" {tag} ", font=(FAM, 12, "bold"), fg="white", bg=color).pack(side=tk.LEFT)
        nm = ("⭐" if p["ad"] else "") + p["name"]
        tk.Label(top, text=nm if len(nm) <= 13 else nm[:12] + "…", font=(FAM, 11), fg=INK2, bg="white").pack(side=tk.LEFT, padx=4)
        caption_entry(fr, p)
        v = tk.StringVar(master=root, value=p["cat"])
        cb = ttk.Combobox(fr, textvariable=v, values=CAT_MENU, state="readonly", height=26, font=(FAM, 12), width=10)
        _fit_dropdown(cb)
        cb.pack(fill=tk.X, pady=(4, 0))
        cb.bind("<<ComboboxSelected>>", lambda e: set_cat(p, v.get()) if v.get() != CAT_SEP else v.set(p["cat"]))
        row = tk.Frame(fr, bg="white")
        row.pack(fill=tk.X, pady=(4, 0))
        if items is not None:
            small_btn(row, "◀", lambda: move(p, items, -1))
            small_btn(row, "▶", lambda: move(p, items, +1))
            small_btn(row, "★封面", lambda: set_cat(p, "封面"), fg=GOLD_FG, bg="#FBF1D9")
        small_btn(row, "✕", (lambda: remove_added(p)) if p.get("added") else (lambda: set_cat(p, "不使用")),
                  fg="#B42318", bg="#FDE2E1")
        return fr

    def render():
        labels.clear()
        tile_of.clear()
        zone_of.clear()
        for w in body.winfo_children():
            w.destroy()
        cols = max(3, (W - 70) // (TW + 30))
        _plan_panel(body, photos, state, bc_var.get(), W, root, render, sc)       # 12-17 這份簡報大概會有哪些頁、照片頁選排法
        # ===== 已選用 =====
        sel = tk.Frame(body, bg=SEL_BG, padx=12, pady=10, highlightthickness=1, highlightbackground="#B9D4F5")
        sel.pack(fill=tk.X, pady=(0, 12))
        used = [p for p in photos if p["cat"] != "不使用"]
        tk.Label(sel, text=f"✔ 已選用（{len(used)} 張）— 依簡報頁面順序；可用滑鼠拖曳照片排序或換頁", font=(FAM, 17, "bold"), fg=BLUE, bg=SEL_BG).pack(anchor="w")
        groups = [("封面", ("封面",), 1), (LAYOUT_CAT, (LAYOUT_CAT,), 99)] + list(PHOTO_PAGES)
        for title, cats, cap in groups:
            items = ordered([p for p in photos if p["cat"] in cats])
            gh = tk.Frame(sel, bg=SEL_BG)
            gh.pack(fill=tk.X, pady=(10, 4))
            tk.Label(gh, text=title, font=(FAM, 15, "bold"), fg=INK, bg=SEL_BG).pack(side=tk.LEFT)
            hint = f"{len(items)} 張"
            if title == "封面" and not items:
                hint = "還沒指定 → 會自動用第一張陽台景觀或外觀照（按照片上的 ★封面 指定）"
            elif title == LAYOUT_CAT:
                hint = (f"{len(items)} 張，每張自己一頁（左圖、右邊格局重點），放在照片頁前面" if items else
                        "沒有選 → 會自動找 0.謄本／4.其他相關 裡檔名有「平面圖、格局」的圖")
            elif title != "封面" and len(items) > cap:
                hint += f"（每頁最多 {cap} 張，會平均分成 {len(split_pages(len(items), cap))} 頁：{'＋'.join(map(str, split_pages(len(items), cap)))} 張）"
            tk.Label(gh, text=hint, font=(FAM, 13), fg=ORANGE if (title != "封面" and len(items) > cap) else INK2,
                     bg=SEL_BG).pack(side=tk.LEFT, padx=10)
            gh.configure(highlightthickness=3, highlightbackground=SEL_BG)
            zone_of[gh] = tuple(cats)
            if not items:
                continue
            g = tk.Frame(sel, bg=SEL_BG, highlightthickness=3, highlightbackground=SEL_BG)
            g.pack(fill=tk.X)
            zone_of[g] = tuple(cats)
            for c in range(cols):
                g.grid_columnconfigure(c, uniform="sel", minsize=TW + 16)
            page_of = [k for k, n in enumerate(split_pages(len(items), cap) if title != "封面" else [len(items)]) for _ in range(n)]
            for i, p in enumerate(items):
                over = title != "封面" and page_of[i] % 2 == 1          # 接續頁的照片用橘框標出
                sel_tile(g, p, items if title != "封面" else None, i, over).grid(
                    row=i // cols, column=i % cols, padx=6, pady=6, sticky="nsew")
        # ===== 不使用 =====
        off = tk.Frame(body, bg=OFF_BG, padx=12, pady=10, highlightthickness=1, highlightbackground="#CBD5E1")
        off.pack(fill=tk.X)
        zone_of[off] = ("不使用",)
        unused = [p for p in photos if p["cat"] == "不使用"]
        tk.Label(off, text=f"不使用（{len(unused)} 張）— 選一頁、或直接拖到上面那一頁", font=(FAM, 17, "bold"), fg=MUTED, bg=OFF_BG).pack(anchor="w")
        g2 = tk.Frame(off, bg=OFF_BG)
        g2.pack(fill=tk.X, pady=(6, 0))
        c2 = max(4, (W - 70) // (SW_ + 22))
        for c in range(c2):
            g2.grid_columnconfigure(c, uniform="off", minsize=SW_ + 10)
        for i, p in enumerate(unused):
            fr = tk.Frame(g2, bg="white", highlightthickness=1, highlightbackground="#CBD5E1", padx=4, pady=4)
            fr.grid(row=i // c2, column=i % c2, padx=4, pady=4, sticky="nsew")
            img = want_thumb(p["path"], True)
            lb = tk.Label(fr, image=img or blank_small, bg="#E2E8F0", bd=0)
            lb.pack()
            labels[(p["path"], True)] = lb
            tile_of[fr] = p
            draggable(lb, p)
            tk.Label(fr, text=(("⭐" if p["ad"] else "") + p["name"])[:14], font=(FAM, 10), fg=INK2, bg="white").pack(anchor="w")
            v = tk.StringVar(master=root, value="放到…")
            cb = ttk.Combobox(fr, textvariable=v, values=CAT_MENU[:-2], state="readonly", height=26,
                              font=(FAM, 11), width=8)
            _fit_dropdown(cb)
            cb.pack(fill=tk.X)
            cb.bind("<<ComboboxSelected>>", lambda e, p=p, v=v: set_cat(p, v.get()) if v.get() != CAT_SEP else v.set("放到…"))
        canvas.update_idletasks()
        canvas.configure(scrollregion=canvas.bbox("all"))
    render()
    # 12-17 視窗放大/縮小 → 排法小樣跟著重排大小(寬度差很多才重畫，拖曳時等停下來)
    resize = {"w": 0, "job": None}

    def on_resize(e):
        old = resize["w"]
        if old and abs(e.width - old) > 80:
            if resize["job"]:
                root.after_cancel(resize["job"])
            resize["job"] = root.after(350, lambda: (resize.__setitem__("job", None), render()))
            resize["w"] = e.width
        elif not old:
            resize["w"] = e.width
    canvas.bind("<Configure>", on_resize, add="+")

    root.protocol("WM_DELETE_WINDOW", lambda: done.set("close"))
    btns = tk.Frame(foot, bg=foot.cget("bg"))
    btns.pack(side=tk.RIGHT)
    tk.Label(foot, text="照片會依頁面大小自動壓縮（清晰、檔案不肥）", font=(FAM, 13), fg=INK2, bg=foot.cget("bg")).pack(side=tk.LEFT)
    ui.button(btns, "‹ 上一步", lambda: done.set("back"), "ghost").pack(side=tk.LEFT, padx=(0, 8))
    ui.button(btns, "＋ 新增照片…", add_photos, "ghost").pack(side=tk.LEFT, padx=(0, 8))
    ui.button(btns, "取消", lambda: done.set("close"), "ghost").pack(side=tk.LEFT, padx=(0, 8))
    if can_preview:                  # 12-17 使用者：像猜盲盒 → 先看整份做出來的樣子
        ui.button(btns, "👀 整份預覽", lambda: done.set("preview"), "accent").pack(side=tk.LEFT, padx=(0, 8))
    ui.button(btns, "🎞 產生簡報", lambda: done.set("go"), "primary").pack(side=tk.LEFT)
    root.wait_variable(done)
    alive["on"] = False
    state["show_agents"] = ag_var.get()
    state["back_cover"] = bc_var.get()
    if card_var is not None and done.get() in ("go", "preview"):
        my_card.set_enabled(card_var.get())
    r = done.get()
    try:
        stage.destroy()
    except tk.TclError:
        pass
    return r


# ---------------------------------------------------------------- ⑤ 整份預覽(12-17)
def _sig(photos, state):
    """這次的選擇(照片、分類、順序、說明、版型、版面、頁面內容…)；跟預覽時一樣＝預覽那份可以直接用"""
    try:
        import my_card
        card = my_card.enabled()
    except Exception:
        card = None
    used = [(p["path"], p["cat"], p.get("order"), p.get("cap")) for p in photos if p["cat"] != "不使用"]
    secs = [(x.get("key"), x.get("on"), tuple(x.get("pick") or ())) for x in (state.get("sections") or [])]
    try:
        import marketing_deck as MD
        lays = sorted(MD.PHOTO_LAYOUTS.items()) + sorted(MD.DATA_LAYOUTS.items())   # 12-17 照片頁排法、資料頁版面也算
        import marketing_deck_cover as MC                                            # 12-18 售/租章、遮擋區也算
        lays += [repr(sorted(MC.STAMP.items())), repr(sorted(MC.CARD_POS.items()))] + \
            sorted((k, repr(v)) for k, v in MC.MASKS.items())
    except Exception:
        lays = []
    return repr((used, state["pages"], state["template"], state["show_agents"], state["back_cover"], state["theme"],
                 secs, state["cover"], state["cover_p"], card, lays))


def _page_kind(state, title, idx, total):
    """預覽的這頁是什麼 → (種類, 對應的頁面內容單元)。種類：cover / back / photo / section / fixed"""
    import re
    from marketing_deck import photo_pages_for
    t = (title or "").replace("（續）", "")
    if not t:
        return ("cover", None) if idx == 0 else (("back", None) if idx == total - 1 and state.get("back_cover") else ("fixed", None))
    parts = {x for pt, _c, _n in photo_pages_for(state.get("template")) for x in re.split("[／｜]", pt) if x}
    if any(x in t for x in parts) or any(x in parts for x in re.split("[／｜]", t)):
        return "photo", None
    alias = {"overview": ("物件資料", "物件亮點", "物件介紹")}        # 直式頁名跟第②步的單元名不一樣的
    for sec in state.get("sections") or []:
        st = sec.get("title") or ""
        if sec.get("on") and st and (st in t or t in st or st.replace("土地", "") in t
                                     or t in alias.get(sec.get("key"), ())):
            return "section", sec
    return "fixed", None


def _cover_spec(state, pg):
    """這種版面的封面樣式是哪一組：(state 鍵, 模組名, 直式?)；工業版橫式沒有樣式可選 → None"""
    tp = state.get("template")
    if pg == "a4p":
        return "cover_p", "marketing_deck_portrait", True
    if tp in ("land", "farm"):
        return "cover", "marketing_deck_land", False
    if tp in ("villa", "shop"):
        return "cover", "marketing_deck_street", False
    if tp in ("building", "office"):
        return "cover", "marketing_deck_cover", False
    return None


def _cover_tile_img(modname, k, ph, facts, acc, portrait, tp, w, h):
    """封面樣式小樣(各模組 cover_preview 參數不一樣：土地版多一個 kind)"""
    import importlib
    ml = importlib.import_module(modname)
    if modname == "marketing_deck_land":
        kind = "農地" if facts.get("farm") or tp == "farm" else ("建地" if facts.get("zone") else "土地")
        return ml.cover_preview(ph, k, facts, kind, acc, w, h)
    return ml.cover_preview(ph, k, facts, acc, w, h)


def _set_cover_photo(photos, p):
    """指定封面照(跟第④步「★封面」一樣)：封面只有一張，原本的封面回到它之前的分類"""
    from marketing_deck import guess_cat
    if p.get("cat") == "封面":
        return
    for o in photos:
        if o is not p and o.get("cat") == "封面":
            o["cat"] = o.pop("prev", None) or guess_cat(o["name"])
            if o["cat"] == "封面":
                o["cat"] = "不使用"
    p["prev"] = p["cat"] if p.get("cat") not in (None, "不使用") else "陽台景觀"
    p["cat"] = "封面"


def _pick_cover_photo(root, photos, current=None):
    """★ 換封面照：列出照片(有用的排前面)，點一張就是它。回傳那張(取消回 None)"""
    top = tk.Toplevel(root)
    top.title("★ 換封面照")
    top.configure(bg=ui.BG)
    top.transient(root)
    res = {"p": None}
    tk.Label(top, text="點一張當封面（目前的封面框起來）", font=(FAM, 15, "bold"), fg=INK, bg=ui.BG).pack(
        anchor="w", padx=16, pady=(12, 6))
    body, canvas = ui.scroll_body(top)
    keep = []
    items = [p for p in photos if p.get("path") and p.get("cat") != "不使用"] + \
        [p for p in photos if p.get("path") and p.get("cat") == "不使用"]
    cols = 5
    for i, p in enumerate(items[:120]):
        on = p is current
        cell = tk.Frame(body, bg="#1565C0" if on else "white", padx=3, pady=3, cursor="hand2",
                        highlightthickness=1, highlightbackground="#9AA5B4")
        cell.grid(row=i // cols, column=i % cols, padx=5, pady=5)
        im = ImageOps.fit(_small_photo(p["path"], 360), (200, 140), Image.LANCZOS)
        ph = ImageTk.PhotoImage(im, master=top)
        keep.append(ph)
        lb = tk.Label(cell, image=ph, bd=0)
        lb.pack()
        cap = tk.Label(cell, text=("✓ 目前封面　" if on else "") + (p.get("cat") or ""), font=(FAM, 11, "bold"),
                       fg="white" if on else INK, bg="#1565C0" if on else "white")
        cap.pack(fill=tk.X)
        for w_ in (cell, lb, cap):
            w_.bind("<Button-1>", lambda e, p=p: (res.__setitem__("p", p), top.destroy()))
    foot = tk.Frame(top, bg=ui.BG, padx=16, pady=10)
    foot.pack(fill=tk.X)
    ui.button(foot, "取消", top.destroy, "ghost").pack(side=tk.RIGHT)
    top.geometry(f"{min(root.winfo_screenwidth() - 80, 1160)}x{min(root.winfo_screenheight() - 120, 760)}")
    top._keep = keep
    top.grab_set()
    top.wait_window()
    return res["p"]


def _timing_path():
    return os.path.join(os.environ.get("LOCALAPPDATA") or os.path.expanduser("~"), "地籍資料查詢系統", "deck_preview_time.json")


def _load_timing():
    """上次每種版面的預覽做了幾秒(顯示「上次大約幾秒」)"""
    try:
        import json
        with open(_timing_path(), encoding="utf-8") as f:
            d = json.load(f)
        return {k: float(v) for k, v in d.items()}
    except Exception:
        return {}


def _save_timing(pg, sec):
    if not sec or sec < 3:                       # 12-18 拿上次做好的(0 秒)不算，不然顯示「上次大約 0 秒」
        return
    try:
        import json
        d = _load_timing()
        d[pg] = round(sec, 1)
        os.makedirs(os.path.dirname(_timing_path()), exist_ok=True)
        with open(_timing_path(), "w", encoding="utf-8") as f:
            json.dump(d, f)
    except Exception:
        pass


def _drop_pages(MD, state, o, what, key):
    """預覽做好的那份(o)裡拿掉某個單元的頁(what="sec"，key＝單元)或封底(what="back")：
    刪 pptx 的頁(頁碼重編)、縮圖、頁名；PDF 作廢(就用這份時再轉)"""
    titles = list(o.get("titles") or [])
    pngs = list(o.get("pngs") or [])
    n = max(len(titles), len(pngs))
    if what == "back":
        st_ = dict(state, back_cover=True)
        idxs = [i for i in range(n) if _page_kind(st_, titles[i] if i < len(titles) else "", i, n)[0] == "back"]
    else:
        secs = [dict(x, on=True) if x.get("key") == key else x for x in (state.get("sections") or [])]
        st_ = dict(state, sections=secs)
        idxs = []
        for i in range(n):
            kind, sec = _page_kind(st_, titles[i] if i < len(titles) else "", i, n)
            if kind == "section" and sec and sec.get("key") == key:
                idxs.append(i)
    if not idxs:
        return 0
    MD.drop_slides(o["pptx"], idxs)
    o["titles"] = [t for i, t in enumerate(titles) if i not in idxs]
    o["pngs"] = [p for i, p in enumerate(pngs) if i not in idxs]
    o["pdf"] = None
    return len(idxs)


def _step_preview(root, photos, facts, state, sc, W, make_preview, snapshot):
    """先真的做一份(跟正式的一樣)，每頁縮圖排開；點縮圖放大。
    每頁下面：照片頁「換照片」(回第④步)、資料頁「換資料」(回第②步)／「拿掉這頁」、封底「拿掉這頁」。
    12-18 勾了好幾種版面：上面一排切換鈕(A4 橫式｜16:9｜A4 直式)，一次看一種；
    先做上次看的那種、做好就先顯示，其他在背景接著做；點還沒做好的鈕 → 它插隊下一個做。
    12-18 使用者：拿掉一頁又要等好久 →「拿掉這頁／拿掉封底」直接從做好的那份刪(不重做，頁碼重編)；
    等的時候顯示已經幾秒、上次大約幾秒。
    回 back(第④步)/sections(第②步)/again(重新預覽)/go(就用這份)/close"""
    import marketing_deck as MD
    import time as _time
    stage = tk.Frame(root, bg=ui.BG)
    stage.pack(fill=tk.BOTH, expand=True)
    done = tk.StringVar(master=root)
    ui.header(stage, "👀 整份預覽", f"{facts.get('short') or facts.get('title', '')}　這就是做出來的樣子；"
                                     "點縮圖放大看，不滿意按每頁下面的按鈕回去改")
    foot = ui.footer(stage)
    _steps_bar(stage, 5)
    snap0 = snapshot()
    order = MD.pages_to_make(snap0[2], snap0[3])
    sg = {"sig": _sig(photos, state), "snap": snap0}     # 拿掉頁之後兩個都會變(之後做的版面照新的做)
    sig = sg["sig"]
    pv = state.get("preview") or {}
    have = {}                                   # 版面 → 做好的那份
    removed = []                                # 這次拿掉的(還在做的版面做好後也要拿掉)：("sec", 單元key) / ("back", None)
    timing = _load_timing()
    t_start = {"t": None}
    bg = state.get("_bg")
    use_bg = {"on": bool(bg and bg.sig == sig and (bg.active() or bg.done_pages))}    # 背景已經照現在的選擇在做/做好了
    if use_bg["on"]:
        bg.poll()
        for pg_, o_ in bg.done_pages.items():
            if pg_ in order:
                have[pg_] = o_
                bg.adopted = True
        if have:
            state["preview"] = {"sig": sig, "outs": [have[p] for p in order if p in have]}
        if bg.active():
            t_start["t"] = bg.page_t0
    elif bg and bg.active():
        bg.stop()                                 # 背景做的是舊的選擇 → 不要了
    if pv.get("sig") == sig:                    # 沒改過 → 上次做好的直接用，只補還沒做的
        have = {o["page"]: o for o in pv.get("outs") or [] if o.get("page") in order}
    fails = {}
    cur = {"pg": state.get("preview_tab") if state.get("preview_tab") in order else order[0]}
    ctl = {"want": None, "busy": None, "leave": None}     # want＝插隊；busy＝正在做哪種；leave＝等做完要去哪
    imgs = []

    tabs_fr = tk.Frame(stage, bg=ui.BG)
    if len(order) > 1:
        tabs_fr.pack(fill=tk.X, padx=24, pady=(6, 0))
    tab_btns = {}
    # 12-18 使用者：封面要改的都放這步(看得到真的樣子)：樣式小圖、🎨 售／租章・遮擋區、★ 換封面照；改了就照新的重做
    cov_fr = tk.Frame(stage, bg="#FFF8E6", padx=12, pady=8, highlightthickness=1, highlightbackground="#E0A030")
    cov_fr.pack(fill=tk.X, padx=24, pady=(8, 0))
    cov_imgs = {}
    body, canvas = ui.scroll_body(stage)

    def tab_text(pg):
        name = MD.PAGES[pg][0]
        if pg in have:
            return f"  {name}  "
        if pg in fails:
            return f"  {name}（沒做成）  "
        return f"  {name}（{'製作中…' if ctl['busy'] == pg else '排隊中'}）  "

    def paint_tabs():
        for pg, b in tab_btns.items():
            on = pg == cur["pg"]
            b.configure(text=tab_text(pg), bg="#1E317E" if on else ("#DCE9FA" if pg in have else "#EEF1F5"),
                        fg="white" if on else ("#111827" if pg in have else "#6B7280"),
                        activebackground="#1E317E" if on else "#C9DCF6")

    def pick_tab(pg):
        cur["pg"] = pg
        state["preview_tab"] = pg
        if pg not in have and pg not in fails and ctl["busy"] != pg:
            ctl["want"] = pg                    # 插隊：下一個就做它
        paint_tabs()
        show()

    for pg in order:
        b = tk.Button(tabs_fr, text=tab_text(pg), font=(FAM, 15, "bold"), relief="flat", bd=0, padx=10, pady=6,
                      cursor="hand2", highlightthickness=1, highlightbackground="#9AA5B4",
                      command=lambda p=pg: pick_tab(p))
        b.pack(side=tk.LEFT, padx=(0, 8))
        tab_btns[pg] = b
    paint_tabs()

    log_var = tk.StringVar(master=root, value="")
    el_var = tk.StringVar(master=root, value="")         # 已經幾秒／上次大約幾秒

    def show_wait(pg):
        wait = tk.Frame(body, bg="white", padx=30, pady=26, highlightthickness=1, highlightbackground="#B9D4F5")
        wait.pack(fill=tk.X, pady=20)
        if ctl["busy"] == pg:
            t = f"正在做「{MD.PAGES[pg][0]}」的預覽（跟正式的一模一樣；大約 1～2 分鐘，要用 PowerPoint 轉成圖）…"
        else:
            t = (f"「{MD.PAGES[pg][0]}」排在下一個做，等「{MD.PAGES[ctl['busy']][0]}」做完就開始。"
                 if ctl["busy"] else f"「{MD.PAGES[pg][0]}」準備開始做…")
        tk.Label(wait, text=t, font=(FAM, 17, "bold"), fg=BLUE, bg="white", justify="left",
                 wraplength=W - 140).pack(anchor="w")
        if ctl["busy"] == pg:
            tk.Label(wait, textvariable=log_var, font=(FAM, 14), fg=INK, bg="white", justify="left",
                     wraplength=W - 140).pack(anchor="w", pady=(10, 0))
            tk.Label(wait, textvariable=el_var, font=(FAM, 14, "bold"), fg="#B45309", bg="white", justify="left",
                     wraplength=W - 140).pack(anchor="w", pady=(6, 0))
        if len(order) > 1:
            ready = [MD.PAGES[p][0] for p in order if p in have]
            if ready:
                tk.Label(wait, text=f"已經做好可以先看：{'、'.join(ready)}（點上面的鈕切換）", font=(FAM, 14, "bold"),
                         fg="#1B7F3B", bg="white", justify="left").pack(anchor="w", pady=(10, 0))

    def redo_cover():
        """封面改了 → 重做預覽(有快取，大約半分鐘)"""
        leave("again")

    # ---- 12-18 使用者：換封面樣式不要整份重做 → 預覽做好後，背景「只做封面那一頁」把各種樣式先做好(一張約 4 秒)；
    #      點做好的(⚡)馬上換第一頁；還沒做好的先做它(約 5 秒)再換。真的簡報檔在「就用這份」時才換(swap_cover)
    covers = state.setdefault("_covers", {})              # (cbase, 版面, 樣式) → {pptx, png}
    cov_ctl = {"bg": state.get("_cbg"), "want": None, "msg": "", "kind": "", "t0": None, "tip": None, "flash": 0.0}

    def style_name(skey, k):
        import importlib
        spec = next((_cover_spec(state, p) for p in order if (_cover_spec(state, p) or (None,))[0] == skey), None)
        return importlib.import_module(spec[1]).COVER_STYLES.get(k, (k,))[0] if spec else k
    launcher = getattr(state.get("_bg"), "launcher", None)

    def cbase():
        """除了封面樣式以外的選擇(章、遮擋區、照片…都算)；一樣＝做好的封面可以用"""
        return _sig(photos, dict(state, cover="*", cover_p="*"))

    def cover_pages(skey):
        return [p for p in order if p in have and (_cover_spec(state, p) or (None,))[0] == skey]

    def cover_ready(skey, k):
        pgs, base = cover_pages(skey), cbase()
        return bool(pgs) and all((base, p, k) in covers for p in pgs)

    def start_covers(first=None):
        """背景只做封面：first＝(skey, 樣式) 先做它；其他樣式接著做(目前用的那種最後，換回來也不用等)"""
        if not launcher or ctl["busy"]:
            return
        import importlib
        base, need = cbase(), []
        if first:
            need += [(p, first[1]) for p in cover_pages(first[0]) if (base, p, first[1]) not in covers]
        for p in order:
            spec = _cover_spec(state, p)
            if p not in have or not spec:
                continue
            styles = list(importlib.import_module(spec[1]).COVER_STYLES)
            cur_k = state.get(spec[0])
            for k in [x for x in styles if x != cur_k] + [cur_k]:
                if (base, p, k) not in covers and (p, k) not in need:
                    need.append((p, k))
        if not need:
            return
        cb = cov_ctl["bg"]
        if cb and cb.active() and cb.sig == base and not first:
            return                                         # 已經在做了
        cb = cb or _BgPreview(launcher)
        cb.start(base, snapshot(), [], need)
        cov_ctl["bg"] = state["_cbg"] = cb

    def apply_cover(skey, k):
        """把做好的封面換上去(預覽圖馬上換；簡報檔記下來，就用這份時再換)"""
        base = cbase()
        for p in cover_pages(skey):
            c = covers[(base, p, k)]
            o = have[p]
            o["pngs"] = [c["png"]] + list(o.get("pngs") or [])[1:]
            o["cover_pptx"] = c["pptx"]
            o["pdf"] = None
        state[skey] = k
        # 12-18 使用者：換封面要有提示，不然不知道在等什麼、好了沒 → 綠字「✓ 已換成…」＋第 1 頁亮框＋捲回最上面
        cov_ctl.update(want=None, msg=f"✓ 封面已換成「{style_name(skey, k)}」（第 1 頁）", kind="done", t0=None,
                       flash=_time.time())
        sg["sig"] = _sig(photos, state)
        sg["snap"] = snapshot()
        state["preview"] = {"sig": sg["sig"], "outs": [have[p] for p in order if p in have]}
        show()
        try:
            canvas.yview_moveto(0)
        except tk.TclError:
            pass

    def choose_cover(skey, k, force=False):
        if state.get(skey) == k and not force:
            return
        if ctl["busy"]:
            # 12-18 使用者：預覽還在做時點封面「都不會變」→ 先記下來，預覽做好就自動換(不用再點一次)
            import importlib
            spec = next((_cover_spec(state, p) for p in order if (_cover_spec(state, p) or (None,))[0] == skey), None)
            nm = importlib.import_module(spec[1]).COVER_STYLES.get(k, ("",))[0] if spec else k
            cov_ctl.update(want=(skey, k), msg=f"已記下：預覽做好就換成「{nm}」封面（不用整份重做）", kind="wait",
                           t0=None)
            paint_cover()
            return
        if cover_ready(skey, k):
            apply_cover(skey, k)
        elif launcher and cover_pages(skey):
            cov_ctl.update(want=(skey, k), msg=f"⏳ 正在做「{style_name(skey, k)}」封面…", kind="wait", t0=_time.time())
            start_covers(first=(skey, k))
            paint_cover()
        else:
            state[skey] = k
            redo_cover()

    root._deck_choose_cover = choose_cover          # 測試用

    def poll_covers():
        cb = cov_ctl["bg"]
        if not cb:
            return
        got = False
        for ev in cb.poll():
            if ev[0] == "cover":
                o = ev[2]
                if o.get("png") and os.path.exists(o.get("pptx") or ""):
                    covers[(cb.sig, ev[1][0], ev[1][1])] = o
                    cb.adopted = True                      # 檔案留著(換上去的封面要用)
                    got = True
        if got:
            w = cov_ctl["want"]
            if w and cover_ready(*w):
                apply_cover(*w)
            else:
                paint_cover()

    def paint_cover():
        for w in cov_fr.winfo_children():
            w.destroy()
        pg = cur["pg"]
        spec = _cover_spec(state, pg)
        chosen = [p for p in photos if p.get("cat") != "不使用"]
        cp = MD.cover_of(chosen, state.get("template"), pg)
        ph = cp["path"] if cp else None
        row = tk.Frame(cov_fr, bg="#FFF8E6")
        row.pack(fill=tk.X)
        tk.Label(row, text=f"封面（{MD.PAGES[pg][0]}）", font=(FAM, 15, "bold"), fg="#7A3E00", bg="#FFF8E6").pack(
            side=tk.LEFT, anchor="n", padx=(0, 10))
        tiles = tk.Frame(row, bg="#FFF8E6")
        tiles.pack(side=tk.LEFT, anchor="n")
        acc = MD.THEMES.get(state.get("theme"), MD.THEMES["fzt"])["sky_dk"]
        style = None
        if spec:
            skey, modname, portrait = spec
            import importlib
            styles = importlib.import_module(modname).COVER_STYLES
            if state.get(skey) not in styles:
                state[skey] = "A"
            style = state[skey]
            w_, h_ = (int(64 * sc), int(90 * sc)) if portrait else (int(128 * sc), int(72 * sc))
            for k, (nm, _d) in styles.items():
                on = k == state[skey]
                key = (modname, k, ph, state.get("template"), pg)
                if key not in cov_imgs:
                    try:
                        cov_imgs[key] = ImageTk.PhotoImage(
                            _cover_tile_img(modname, k, ph, facts, acc, portrait, state.get("template"), w_, h_), master=root)
                    except Exception:
                        cov_imgs[key] = None
                wanted = cov_ctl["want"] == (skey, k)      # 點了、正在做的那張：橘框「製作中」
                cell = tk.Frame(tiles, bg="#1565C0" if on else ("#E08A00" if wanted else "#C9D3E0"),
                                padx=3 if on or wanted else 1, pady=3 if on or wanted else 1,
                                cursor="hand2")
                cell.pack(side=tk.LEFT, padx=(0, 6), anchor="n")
                lb = tk.Label(cell, image=cov_imgs[key], bd=0, bg="white") if cov_imgs[key] else \
                    tk.Label(cell, text=nm, width=10, height=3, bg="white")
                lb.pack()
                ready = not on and not wanted and cover_ready(skey, k)
                cap = tk.Label(cell, text=("✓ " if on else "⏳ " if wanted else "") + nm + (" ⚡" if ready else "") +
                               ("　製作中" if wanted else ""), font=(FAM, 11, "bold"),
                               fg="white" if on else ("#B45309" if wanted else "#1B7F3B" if ready else INK),
                               bg="#1565C0" if on else "white")
                cap.pack(fill=tk.X)
                for w2 in (cell, lb, cap):
                    w2.bind("<Button-1>", lambda e, k=k, skey=skey: choose_cover(skey, k))
        btns_ = tk.Frame(row, bg="#FFF8E6")
        btns_.pack(side=tk.RIGHT, anchor="n")
        import marketing_deck_cover as MC
        ed_style = style if spec and spec[1] == "marketing_deck_cover" else "stamp"
        if ph:
            masks0 = repr(sorted(MC.MASKS.items()))

            def after_edit(spec=spec):
                # 只改了章、資訊卡 → 只影響封面：重做封面那頁就好；改了遮擋區(照片頁也可能用到那張) → 整份重做
                if repr(sorted(MC.MASKS.items())) != masks0 or not spec or not launcher:
                    redo_cover()
                else:
                    choose_cover(spec[0], state[spec[0]], force=True)
            ui.button(btns_, "🎨 售／租章・遮擋區", lambda: _edit_cover(root, ph, facts, ed_style, acc, after_edit),
                      "accent").pack(anchor="e")
        ui.button(btns_, "★ 換封面照", change_photo, "ghost").pack(anchor="e", pady=(6, 0))
        tip_ = cov_ctl["msg"] or ("點樣式就換；有 ⚡ 的已經做好，馬上換" if launcher else
                                  "點樣式就換；改了封面會照新的重做預覽（大約半分鐘）")
        col = {"done": "#1B7F3B", "wait": "#B45309"}.get(cov_ctl["kind"], INK2) if cov_ctl["msg"] else INK2
        cov_ctl["tip"] = tk.Label(cov_fr, text=tip_, font=(FAM, 13 if cov_ctl["msg"] else 12, "bold" if cov_ctl["msg"] else "normal"),
                                  fg=col, bg="#FFF8E6")
        cov_ctl["tip"].pack(anchor="w", pady=(4, 0))

    def change_photo():
        chosen = [p for p in photos if p.get("cat") != "不使用"]
        cur_p = MD.cover_of(chosen, state.get("template"), cur["pg"])
        p = _pick_cover_photo(root, photos, cur_p)
        if p is not None and p is not cur_p:
            _set_cover_photo(photos, p)
            redo_cover()

    def show():
        for w in body.winfo_children():
            w.destroy()
        imgs.clear()
        pg = cur["pg"]
        try:
            paint_cover()
        except Exception as e:
            print(f"（封面區沒畫成：{e}）", flush=True)
        if ctl["leave"] and ctl["busy"]:
            leave_msg()
        if pg in fails:
            tk.Label(body, text=f"「{MD.PAGES[pg][0]}」預覽沒做成：{fails[pg]}\n"
                                "可以按「‹ 回去改照片」再試，或直接按「🎞 就用這份」產生，做好再用 PowerPoint 打開看。",
                     font=(FAM, 16, "bold"), fg="#B42318", bg=ui.BG, justify="left",
                     wraplength=W - 80).pack(anchor="w", pady=20)
        elif pg not in have:
            show_wait(pg)
        else:
            render(have[pg])
        canvas.update_idletasks()
        canvas.configure(scrollregion=canvas.bbox("all"))
        canvas.yview_moveto(0)

    def render(o):
        pngs, titles = o.get("pngs") or [], o.get("titles") or []
        if not pngs:
            tk.Label(body, text="預覽圖做不出來（這台電腦可能沒有 PowerPoint，或轉檔失敗）。\n"
                                "可以直接按「🎞 就用這份」產生，做好再用 PowerPoint 打開看。",
                     font=(FAM, 16, "bold"), fg="#B42318", bg=ui.BG, justify="left").pack(anchor="w", pady=20)
            return
        portrait = o["page"] == "a4p"
        tw = int((190 if portrait else 290) * sc)
        th = int(tw * (11.69 / 8.27 if portrait else (7.5 / 13.33 if o["page"] == "169" else 8.27 / 11.69)))
        sec_fr = tk.Frame(body, bg=ui.BG)
        sec_fr.pack(fill=tk.X, pady=(4, 14))
        tk.Label(sec_fr, text=f"{MD.PAGES[o['page']][0]}　共 {len(pngs)} 頁", font=(FAM, 18, "bold"), fg=INK,
                 bg=ui.BG).pack(anchor="w", pady=(0, 6))
        grid = tk.Frame(sec_fr, bg=ui.BG)
        grid.pack(fill=tk.X)
        cols = max(2, (W - 60) // (tw + 26))
        for i, png in enumerate(pngs):
            title = titles[i] if i < len(titles) else ""
            kind, sec = _page_kind(state, title, i, len(pngs))
            name = title or {"cover": "封面", "back": "封底"}.get(kind, "")
            fl = i == 0 and _time.time() - cov_ctl["flash"] < 4      # 剛換封面：第 1 頁亮綠框
            cell = tk.Frame(grid, bg="white", padx=6, pady=6, highlightthickness=4 if fl else 1,
                            highlightbackground="#16A34A" if fl else "#9AA5B4")
            if fl:
                root.after(4000, lambda c=cell: c.winfo_exists() and c.configure(highlightthickness=1,
                                                                                    highlightbackground="#9AA5B4"))
            cell.grid(row=i // cols, column=i % cols, padx=6, pady=6, sticky="n")
            try:
                im = Image.open(png).convert("RGB")
                im.thumbnail((tw, th))
                ph = ImageTk.PhotoImage(im, master=root)
                imgs.append(ph)
                lb = tk.Label(cell, image=ph, bg="white", cursor="hand2", bd=0)
            except Exception:
                lb = tk.Label(cell, text="（這頁圖讀不到）", width=20, height=8, bg="#E2E8F0")
            lb.pack()
            lb.bind("<Button-1>", lambda e, p=png, t=name: _preview(root, p, f"第 {t}"))
            tk.Label(cell, text=f"第 {i + 1} 頁　{name}"[:22], font=(FAM, 12, "bold"), fg=INK, bg="white",
                     anchor="w").pack(fill=tk.X, pady=(4, 2))
            row = tk.Frame(cell, bg="white")
            row.pack(fill=tk.X)
            if kind == "photo":
                _mini(row, "🖼 換照片", lambda: leave("back"))
            elif kind == "section":
                _mini(row, "📄 換資料", lambda: leave("sections"))
                _mini(row, "✕ 拿掉這頁", lambda s_=sec: quick_remove("sec", s_), danger=True)
            elif kind == "back":
                _mini(row, "✕ 拿掉封底", lambda: quick_remove("back", None), danger=True)
            elif kind == "cover":
                _mini(row, "★ 換封面照", change_photo)

    def quick_remove(what, sec):
        """直接從做好的那幾份刪掉這頁(不重做)；還沒做的版面照新的選擇做"""
        key = sec.get("key") if sec else None
        try:
            root.configure(cursor="watch")
            root.update_idletasks()
            for pg_, o in have.items():
                _drop_pages(MD, state, o, what, key)
        except Exception as e:
            root.configure(cursor="")
            ui.message(root, "拿掉這頁", f"沒辦法直接拿掉（{e}），改成重新預覽一次。")
            if sec:
                sec["on"] = False
            else:
                state["back_cover"] = False
            leave("again")
            return
        root.configure(cursor="")
        if sec:
            sec["on"] = False
        else:
            state["back_cover"] = False
        removed.append((what, key))
        sg["sig"] = _sig(photos, state)            # 預覽那份跟現在的選擇一樣了 →「就用這份」照樣直接用
        sg["snap"] = snapshot()
        state["preview"] = {"sig": sg["sig"], "outs": [have[p] for p in order if p in have]}
        show()

    def leave_msg():
        tk.Label(body, text=f"等「{MD.PAGES[ctl['busy']][0]}」這一種做完就{'產生' if ctl['leave'] == 'go' else '離開'}"
                            "（做到一半停不下來，大約 1 分鐘）…",
                 font=(FAM, 15, "bold"), fg="#B45309", bg="#FFF4E0", padx=12, pady=8, justify="left",
                 wraplength=W - 80).pack(fill=tk.X, pady=(6, 4))

    def leave(r):
        """做預覽時不能兩份同時做(會打架)：正在做 → 等這一種做完、不再做下一種，再離開。
        背景程式在做的不會打架 → 直接走(就用這份/取消的話，pick 關掉時會停掉它)"""
        if ctl["busy"] and ctl.get("bg_busy"):
            done.set(r)
            return
        if ctl["busy"]:
            ctl["leave"] = r
            show()
        else:
            done.set(r)

    root.protocol("WM_DELETE_WINDOW", lambda: leave("close"))
    btns = tk.Frame(foot, bg=foot.cget("bg"))
    btns.pack(side=tk.RIGHT)
    tip = tk.Label(foot, text="看起來沒問題就按「就用這份」，不用再等一次", font=(FAM, 13), fg=INK2, bg=foot.cget("bg"))
    tip.pack(side=tk.LEFT)
    ui.button(btns, "‹ 回去改照片", lambda: leave("back"), "ghost").pack(side=tk.LEFT, padx=(0, 8))
    ui.button(btns, "取消", lambda: leave("close"), "ghost").pack(side=tk.LEFT, padx=(0, 8))
    ui.button(btns, "🎞 就用這份", lambda: leave("go"), "primary").pack(side=tk.LEFT)

    def todo():
        return [p for p in order if p not in have and p not in fails]

    def next_pg():
        rest = todo()
        if not rest:
            return None
        w_ = ctl["want"]
        ctl["want"] = None
        if w_ in rest:
            return w_
        return cur["pg"] if cur["pg"] in rest else rest[0]

    q = queue.Queue()
    import tempfile
    od = tempfile.mkdtemp(prefix="deck_preview_")

    stuck = {"t": _time.time(), "dumped": None}

    def hook(m):
        stuck["t"] = _time.time()               # 最後一次有進度的時間(卡住偵測用)
        q.put(("log", m))

    def work(pg):
        MD.LOG_HOOKS.append(hook)
        try:
            outs = make_preview(sg["snap"], od, [pg])
            q.put(("done", pg, (outs or [None])[0]))
        except Exception as e:
            q.put(("fail", pg, str(e)))
        finally:
            try:
                MD.LOG_HOOKS.remove(hook)
            except ValueError:
                pass

    def start_next():
        if ctl["leave"]:
            done.set(ctl["leave"])
            return
        if use_bg["on"] and bg.active() and bg.current():     # 背景程式還在做 → 等它(不另外做)
            ctl["busy"], ctl["bg_busy"] = bg.current(), True
            if not t_start["t"]:
                t_start["t"] = bg.page_t0
            tip.configure(text="背景已經在做了；做好的版面可以先看")
            paint_tabs()
            if cur["pg"] not in have:
                show()
            return
        ctl["bg_busy"] = False
        pg = next_pg()
        ctl["busy"] = pg
        if pg:
            log_var.set("")
            t_start["t"] = _time.time()
            threading.Thread(target=work, args=(pg,), daemon=True).start()
            tip.configure(text="做好的版面可以先看；其他版面在背景接著做")
        else:
            tip.configure(text="看起來沒問題就按「就用這份」，不用再等一次")
            try:
                w = cov_ctl["want"]
                if w:                             # 做的時候點過封面 → 現在換(做好了直接換，沒做好先做它)
                    cov_ctl["want"] = None
                    choose_cover(w[0], w[1], force=True)
                else:
                    start_covers()                # 全部版面都好了 → 背景先把各種封面做好(換樣式不用整份重做)
            except Exception as e:
                print(f"（封面預做沒開成：{e}）", flush=True)
        paint_tabs()
        if cur["pg"] not in have:
            show()

    def pump():
        if done.get():
            return
        try:
            poll_covers()
            if cov_ctl["want"] and cov_ctl["t0"] and cov_ctl["tip"] is not None and cov_ctl["tip"].winfo_exists():
                n_ = int(_time.time() - cov_ctl["t0"])
                cov_ctl["tip"].configure(text=f"{cov_ctl['msg']}　已經 {n_} 秒（大約 5 秒）")
        except Exception as e:
            print(f"（封面預做：{e}）", flush=True)
        if use_bg["on"] and ctl.get("bg_busy"):          # 背景程式的消息
            for ev in bg.poll():
                if ev[0] == "log":
                    log_var.set(str(ev[1]).strip()[:120])
                elif ev[0] == "page" and ev[1] in order and ev[1] not in have:
                    o_ = ev[2]
                    _save_timing(ev[1], ev[3])
                    for what, key in removed:
                        _drop_pages(MD, state, o_, what, key)
                    have[ev[1]] = o_
                    bg.adopted = True
                    state["preview"] = {"sig": sg["sig"], "outs": [have[p] for p in order if p in have]}
                    ctl["busy"] = None
                    t_start["t"] = _time.time()
                    if ev[1] == cur["pg"]:
                        show()
                    start_next()
                elif ev[0] == "end":
                    ctl["busy"] = None
                    use_bg["on"] = False                 # 背景做完(或停了)：還缺的照原本的方式做
                    start_next()
        if ctl["busy"] and t_start["t"]:
            sec_ = int(_time.time() - t_start["t"])
            prev = timing.get(ctl["busy"])
            el_var.set(f"已經 {sec_} 秒" + (f"（上次這種版面大約 {int(prev)} 秒）" if prev and prev >= 3 else ""))
            # 12-18 使用者：預覽停在同一行好幾分鐘 → 75 秒沒進度就把每條執行緒卡在哪記到檔案(下次直接查原因)
            if not ctl.get("bg_busy") and _time.time() - max(stuck["t"], t_start["t"]) > 75 and not stuck["dumped"]:
                try:
                    import faulthandler
                    import tempfile
                    pth = os.path.join(tempfile.gettempdir(), f"deck_stuck_{_time.strftime('%m%d_%H%M%S')}.txt")
                    with open(pth, "w", encoding="utf-8") as fh:
                        fh.write("最後一行：" + log_var.get() + chr(10))
                        faulthandler.dump_traceback(file=fh, all_threads=True)
                    stuck["dumped"] = pth
                    print(f"（預覽 75 秒沒有進度，卡住的位置記在 {pth}）", flush=True)
                except Exception:
                    stuck["dumped"] = "x"
            if stuck["dumped"] and stuck["dumped"] != "x":
                el_var.set(el_var.get() + "　⚠ 好像卡住了（75 秒沒有進度，已記下卡在哪，請跟我說）")
        try:
            while True:
                k, *v = q.get_nowait()
                if k == "log":
                    log_var.set(str(v[0]).strip()[:120])
                    continue
                pg, val = v
                if k == "done" and val:
                    if t_start["t"]:                 # 記下這種版面做了幾秒(下次顯示「上次大約幾秒」)
                        _save_timing(pg, _time.time() - t_start["t"])
                    for what, key in removed:        # 做的時候拿掉了頁 → 這份也拿掉
                        _drop_pages(MD, state, val, what, key)
                    have[pg] = val
                else:
                    fails[pg] = val if k == "fail" else "沒有產生檔案"
                # 做好一種就記下(回去沒改再進來不用重做；就用這份也拿得到)
                state["preview"] = {"sig": sg["sig"], "outs": [have[p] for p in order if p in have]}
                ctl["busy"] = None
                if ctl["leave"]:                # 等這一種做完要離開 → 現在走
                    done.set(ctl["leave"])
                    return
                if pg == cur["pg"]:
                    show()
                start_next()
        except queue.Empty:
            pass
        root.after(150, pump)

    show()
    start_next()
    root.after(150, pump)
    root.wait_variable(done)
    r = done.get()
    try:
        stage.destroy()
    except tk.TclError:
        pass
    return r


def _mini(parent, text, cmd, danger=False):
    b = tk.Button(parent, text=text, command=cmd, font=(FAM, 12, "bold"), fg="#B42318" if danger else "#0D47A1",
                  bg="#FDE2E1" if danger else "#DCE9FA", activebackground="#CBD5E1", relief="flat", bd=0, padx=8, pady=3,
                  cursor="hand2")
    b.pack(side=tk.LEFT, padx=(0, 6))
    return b
