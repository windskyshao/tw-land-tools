"""輸入框/文字區的滑鼠右鍵選單(剪下、複製、貼上、刪除、全選、復原)。

Tk 的輸入框預設沒有右鍵選單，使用者只能用 Ctrl+V 貼上。install(root) 呼叫一次，
這個 Tk 程式裡所有的 Entry / ttk.Entry / Combobox / Spinbox / Text(含 ScrolledText) 都會有右鍵選單，
之後新開的視窗(Toplevel)也自動有。
"""
import tkinter as tk

_CLASSES = ("Entry", "TEntry", "TCombobox", "Spinbox", "TSpinbox", "Text")
_installed = set()


def _menu_font(widget):
    try:
        import tkinter.font as tkfont
        f = tkfont.nametofont("TkDefaultFont").actual()
        return (f.get("family", "Microsoft JhengHei"), max(11, abs(int(f.get("size", 11)))))
    except Exception:
        return ("Microsoft JhengHei", 11)


def _state(w):
    try:
        return str(w.cget("state"))
    except Exception:
        return "normal"


def _has_sel(w):
    try:
        if isinstance(w, tk.Text) or w.winfo_class() == "Text":
            return bool(w.tag_ranges("sel"))
        return bool(w.selection_present())
    except Exception:
        return False


def _popup(event):
    w = event.widget
    try:
        w.focus_set()
    except Exception:
        pass
    is_text = w.winfo_class() == "Text"
    st = _state(w)
    editable = st not in ("disabled", "readonly")
    sel = _has_sel(w)
    masked = False
    try:                                   # 密碼欄(顯示 *)：不給剪下/複製，免得密碼跑到剪貼簿
        masked = (not is_text) and bool(str(w.cget("show")))
    except Exception:
        pass
    try:
        clip = bool(w.clipboard_get())
    except Exception:
        clip = False
    m = tk.Menu(w, tearoff=0, font=_menu_font(w))

    def ev(name):
        return lambda: w.event_generate(name)

    def select_all():
        try:
            if is_text:
                w.tag_add("sel", "1.0", "end-1c")
                w.mark_set("insert", "end-1c")
            else:
                w.selection_range(0, "end")
                w.icursor("end")
        except Exception:
            pass

    def delete_sel():
        try:
            if is_text:
                w.delete("sel.first", "sel.last")
            else:
                w.delete("sel.first", "sel.last")
        except Exception:
            pass

    m.add_command(label="剪下", accelerator="Ctrl+X", command=ev("<<Cut>>"),
                  state="normal" if (editable and sel and not masked) else "disabled")
    m.add_command(label="複製", accelerator="Ctrl+C", command=ev("<<Copy>>"),
                  state="normal" if (sel and not masked) else "disabled")
    m.add_command(label="貼上", accelerator="Ctrl+V", command=ev("<<Paste>>"),
                  state="normal" if (editable and clip) else "disabled")
    m.add_command(label="刪除", command=delete_sel, state="normal" if (editable and sel) else "disabled")
    m.add_separator()
    m.add_command(label="全選", accelerator="Ctrl+A", command=select_all)
    if editable:                                  # 12-14：仿 Word「插入符號」
        m.add_separator()
        m.add_command(label="插入符號…（，、。「」○…）", accelerator="Ctrl+;", command=lambda: open_symbols(w))
    if is_text and editable:
        m.add_separator()
        m.add_command(label="復原", accelerator="Ctrl+Z", command=ev("<<Undo>>"))
        m.add_command(label="重做", accelerator="Ctrl+Y", command=ev("<<Redo>>"))
    try:
        m.tk_popup(event.x_root, event.y_root)
    finally:
        m.grab_release()
    return "break"


# ---------------------------------------------------------------- 注音輸入法的字太小
# 12-14 同事：物件編輯器打注音時，注音符號/選字好小。實測 Tk 沒告訴 Windows 輸入法要用什麼字，
# 輸入法就用最舊的「System」點陣字(20px)。改成：輸入框一拿到焦點，就把輸入法的字設成微軟正黑體、
# 至少 16pt(跟著螢幕縮放，跟輸入框的字一樣大或更大)。
IME_MIN_PT = 16


def _imm():
    import ctypes
    from ctypes import wintypes
    if getattr(_imm, "lib", None) is None:
        class LOGFONTW(ctypes.Structure):
            _fields_ = [("lfHeight", wintypes.LONG), ("lfWidth", wintypes.LONG), ("lfEscapement", wintypes.LONG),
                        ("lfOrientation", wintypes.LONG), ("lfWeight", wintypes.LONG), ("lfItalic", wintypes.BYTE),
                        ("lfUnderline", wintypes.BYTE), ("lfStrikeOut", wintypes.BYTE), ("lfCharSet", wintypes.BYTE),
                        ("lfOutPrecision", wintypes.BYTE), ("lfClipPrecision", wintypes.BYTE),
                        ("lfQuality", wintypes.BYTE), ("lfPitchAndFamily", wintypes.BYTE),
                        ("lfFaceName", wintypes.WCHAR * 32)]
        lib = ctypes.windll.imm32
        lib.ImmGetContext.restype = ctypes.c_void_p
        lib.ImmGetContext.argtypes = [wintypes.HWND]
        lib.ImmReleaseContext.argtypes = [wintypes.HWND, ctypes.c_void_p]
        lib.ImmSetCompositionFontW.argtypes = [ctypes.c_void_p, ctypes.POINTER(LOGFONTW)]
        _imm.lib, _imm.LOGFONTW = lib, LOGFONTW
    return _imm.lib, _imm.LOGFONTW


def ime_px(w):
    """輸入法要用幾 px 的字：輸入框字的大小，但至少 IME_MIN_PT 點(照螢幕縮放換算)"""
    try:
        dpi = float(w.winfo_fpixels("1i"))
    except Exception:
        dpi = 96.0
    want = IME_MIN_PT * dpi / 72.0
    try:
        import tkinter.font as tkfont
        size = int(tkfont.Font(font=w.cget("font")).actual().get("size", 0))
        px = -size if size < 0 else size * dpi / 72.0
        want = max(want, px)
    except Exception:
        pass
    return int(round(want))


def _ime_font(event):
    import sys
    if sys.platform != "win32":
        return
    w = event.widget
    try:
        import ctypes
        lib, LOGFONTW = _imm()
        h = w.winfo_id()
        ctx = lib.ImmGetContext(h)
        if not ctx:
            return
        try:
            lf = LOGFONTW()
            lf.lfHeight = -ime_px(w)
            lf.lfWeight = 400
            lf.lfCharSet = 136                     # CHINESEBIG5_CHARSET
            lf.lfQuality = 5                       # CLEARTYPE_QUALITY
            lf.lfFaceName = "Microsoft JhengHei"
            lib.ImmSetCompositionFontW(ctx, ctypes.byref(lf))
        finally:
            lib.ImmReleaseContext(h, ctx)
    except Exception:
        pass


# ---------------------------------------------------------------- 插入符號(仿 Word)
# 12-14 同事習慣用 Word 的插入符號打 ，；、。「」（）○… → 任何輸入框按右鍵「插入符號…」或 Ctrl+;
# 開一個符號盤；點一下就插進「最後點過的輸入框」游標的位置，符號盤可以一直開著，換別的欄位也能用。
SYMBOLS = [
    ("標點", "，、。；：？！「」『』（）《》〈〉【】〔〕｛｝…—～·‧．“”‘’"),
    ("圖形", "○●◎◇◆□■△▲▽▼☆★※✓✔✕✗♀♂♥♡◢◣◤◥"),
    ("箭頭", "→←↑↓↗↘↖↙⇒⇔↔"),
    ("數學", "＋－×÷＝≠≒≦≧＜＞±√∞∴∵％‰°℃"),
    ("單位", "㎡㎝㎞㎏㎎㏄坪＄￥€"),
    ("編號", "①②③④⑤⑥⑦⑧⑨⑩⑪⑫⑬⑭⑮⑯⑰⑱⑲⑳㈠㈡㈢㈣㈤㈥㈦㈧㈨㈩ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ"),
    ("全形", "　０１２３４５６７８９ＡＢＣＤＥＦＧＨＩＪＫＬＭＮＯＰＱＲＳＴＵＶＷＸＹＺ"),
]
_SYM = {"win": None, "target": None, "recent_lbl": None}
RECENT_MAX = 16


def _editable(w):
    try:
        return w.winfo_exists() and w.winfo_class() in _CLASSES and _state(w) not in ("disabled", "readonly")
    except Exception:
        return False


def _track(event):
    """記住最後點過的輸入框(符號盤開著時換欄位，符號就插到新的欄位)"""
    if _editable(event.widget):
        _SYM["target"] = event.widget
        _set_target_label()


def _recent_path():
    import os
    base = os.environ.get("LOCALAPPDATA") or os.path.expanduser("~")
    return os.path.join(base, "地籍資料查詢系統", "symbols_recent.json")


def load_recent():
    import json
    try:
        with open(_recent_path(), encoding="utf-8") as f:
            v = json.load(f)
        return [s for s in v if isinstance(s, str) and s][:RECENT_MAX]
    except Exception:
        return []


def save_recent(ch):
    import json
    import os
    r = [ch] + [s for s in load_recent() if s != ch]
    try:
        os.makedirs(os.path.dirname(_recent_path()), exist_ok=True)
        with open(_recent_path(), "w", encoding="utf-8") as f:
            json.dump(r[:RECENT_MAX], f, ensure_ascii=False)
    except Exception:
        pass
    return r[:RECENT_MAX]


def insert_symbol(w, ch):
    """把符號插進輸入框游標的位置(有反白就取代反白的字)。成功回 True"""
    if not _editable(w):
        return False
    try:
        if w.winfo_class() == "Text":
            if w.tag_ranges("sel"):
                w.delete("sel.first", "sel.last")
            w.insert("insert", ch)
            w.see("insert")
        else:
            try:
                if w.selection_present():
                    w.delete("sel.first", "sel.last")
            except Exception:
                pass
            w.insert("insert", ch)
            try:
                w.xview_moveto(1.0) if w.index("insert") >= w.index("end") else None
            except Exception:
                pass
        try:
            w.event_generate("<<SymbolInserted>>")
        except Exception:
            pass
        return True
    except Exception:
        return False


def _set_target_label():
    lbl = _SYM.get("tlabel")
    if not lbl:
        return
    try:
        t = _SYM.get("target")
        ok = t is not None and _editable(t)
        lbl.configure(text="點一下符號，就插進你最後點的那一格" if ok else "先點一下要打字的那一格，再點符號",
                      fg="#1E317E" if ok else "#B45309")
    except Exception:
        pass


def open_symbols(target=None):
    """開符號盤(已經開著就叫到前面)。target＝要插入的輸入框"""
    import tkinter.font as tkfont
    if target is not None and _editable(target):
        _SYM["target"] = target
    win = _SYM.get("win")
    if win is not None:
        try:
            if win.winfo_exists():
                win.deiconify()
                win.lift()
                _set_target_label()
                return win
        except Exception:
            pass
    t = _SYM.get("target")
    owner = t.winfo_toplevel() if t is not None else tk._default_root
    win = tk.Toplevel(owner)
    _SYM["win"] = win
    win.title("插入符號")
    win.configure(bg="white")
    try:
        win.transient(owner)                       # 跟著主視窗，不設永遠最上層
    except Exception:
        pass
    fam = "Microsoft JhengHei"
    f_sym = tkfont.Font(family=fam, size=16)
    f_txt = tkfont.Font(family=fam, size=13)
    f_tab = tkfont.Font(family=fam, size=13, weight="bold")
    head = tk.Frame(win, bg="#1E317E")
    head.pack(fill="x")
    tk.Label(head, text="插入符號", font=tkfont.Font(family=fam, size=16, weight="bold"),
             fg="white", bg="#1E317E", padx=14, pady=6).pack(side="left")
    lbl = tk.Label(win, text="", font=f_txt, bg="white", anchor="w", padx=12, pady=4)
    lbl.pack(fill="x")
    _SYM["tlabel"] = lbl
    _set_target_label()

    def put(ch):
        w = _SYM.get("target")
        if not insert_symbol(w, ch):
            _set_target_label()
            try:
                win.bell()
            except Exception:
                pass
            return
        paint_recent(save_recent(ch))
        try:
            w.focus_force()                        # 回到那一格，可以接著打字
        except Exception:
            pass

    def btn(parent, ch, r, c):
        b = tk.Label(parent, text=ch, font=f_sym, width=2, bg="#F4F6FA", fg="#111827", relief="flat",
                     cursor="hand2", padx=4, pady=2, highlightthickness=1, highlightbackground="#D5DCE6")
        b.grid(row=r, column=c, padx=2, pady=2, sticky="nsew")
        b.bind("<Button-1>", lambda e, s=ch: put(s))
        b.bind("<Enter>", lambda e: e.widget.configure(bg="#FFE8C2"))
        b.bind("<Leave>", lambda e: e.widget.configure(bg="#F4F6FA"))
        return b

    COLS = 16
    rec = tk.Frame(win, bg="white", padx=10)
    rec.pack(fill="x")

    def paint_recent(items):
        for c in rec.winfo_children():
            c.destroy()
        tk.Label(rec, text="最近用過", font=f_tab, fg="#E58135", bg="white").grid(row=0, column=0, columnspan=COLS,
                                                                              sticky="w")
        if not items:
            tk.Label(rec, text="（還沒有，點過的會排在這裡）", font=f_txt, fg="#6B7280",
                     bg="white").grid(row=1, column=0, columnspan=COLS, sticky="w")
        for i, ch in enumerate(items):
            btn(rec, ch, 1 + i // COLS, i % COLS)
    paint_recent(load_recent())

    # 分類一次只秀一種(像 Word 的「子集」)，視窗才不會比螢幕高
    tabs = tk.Frame(win, bg="white", padx=10, pady=4)
    tabs.pack(fill="x")
    body = tk.Frame(win, bg="white", padx=10, pady=4)
    body.pack(fill="both", expand=True)
    tab_btns = {}
    rows_max = max((len(c) + COLS - 1) // COLS for _n, c in SYMBOLS)

    def show(name):
        for c in body.winfo_children():
            c.destroy()
        chars = dict(SYMBOLS)[name]
        for i, ch in enumerate(chars):
            btn(body, ch, i // COLS, i % COLS)
        for r in range(rows_max):                  # 每一類都留一樣高，換分類視窗不會跳
            body.grid_rowconfigure(r, minsize=f_sym.metrics("linespace") + 12)
        for n, b in tab_btns.items():
            b.configure(bg="#1E317E" if n == name else "#E8EDF5", fg="white" if n == name else "#1E317E")
        _SYM["tab"] = name

    for n, _c in SYMBOLS:
        b = tk.Label(tabs, text=n, font=f_tab, padx=12, pady=3, cursor="hand2")
        b.pack(side="left", padx=(0, 4))
        b.bind("<Button-1>", lambda e, s=n: show(s))
        tab_btns[n] = b
    show(_SYM.get("tab") or SYMBOLS[0][0])
    tk.Label(win, text="提示：符號盤可以一直開著；Esc 或右上角 ✕ 關掉。「全形」第一格空白的是全形空白。",
             font=tkfont.Font(family=fam, size=11), fg="#374151", bg="white", padx=12, pady=6,
             anchor="w", justify="left").pack(fill="x")

    def close(_e=None):
        _SYM["win"] = None
        _SYM["tlabel"] = None
        try:
            win.destroy()
        except Exception:
            pass
    win.protocol("WM_DELETE_WINDOW", close)
    win.bind("<Escape>", close)
    # 放在輸入框附近(右邊放不下就放左邊)，不超出螢幕
    try:
        win.update_idletasks()
        ww, wh = win.winfo_reqwidth(), win.winfo_reqheight()
        sw, sh = win.winfo_screenwidth(), win.winfo_screenheight()
        if t is not None:
            x = t.winfo_rootx() + t.winfo_width() + 12
            y = t.winfo_rooty() - 40
            if x + ww > sw:
                x = t.winfo_rootx() - ww - 12
        else:
            x, y = (sw - ww) // 2, (sh - wh) // 3
        x = max(0, min(x, sw - ww))
        y = max(0, min(y, sh - wh - 60))
        win.geometry(f"+{x}+{y}")
    except Exception:
        pass
    return win


def _hotkey(event):
    if _editable(event.widget):
        open_symbols(event.widget)
        return "break"


def install(root):
    """在這個 Tk 程式裡所有輸入框/文字區加上右鍵選單(重複呼叫沒關係)"""
    # 12-16：原本用 str(root) 當記號，但每個 tk.Tk() 都叫「.」→ 同一個程式另開的第二個 Tk(例：帳密管理的
    #        「設定帳密」視窗)被當成裝過了，輸入框沒有右鍵。改記在 root 自己身上
    if getattr(root, "_textmenu_installed", False):
        return
    root._textmenu_installed = True
    for cls in _CLASSES:
        try:
            # add="+"：不蓋掉程式原本綁在 class 上的右鍵功能(個別元件自己綁的優先)
            root.bind_class(cls, "<Button-3>", _popup, add="+")
            root.bind_class(cls, "<FocusIn>", _ime_font, add="+")      # 12-14 注音字太小
            root.bind_class(cls, "<FocusIn>", _track, add="+")         # 12-14 插入符號：記住最後的輸入框
            root.bind_class(cls, "<Control-semicolon>", _hotkey, add="+")
        except Exception:
            pass
    # Entry 預設沒有 Ctrl+A 全選
    try:
        root.bind_class("Entry", "<Control-a>", lambda e: (e.widget.selection_range(0, "end"), "break")[1], add="+")
        root.bind_class("TEntry", "<Control-a>", lambda e: (e.widget.selection_range(0, "end"), "break")[1], add="+")
    except Exception:
        pass


def auto():
    """之後這個程式裡建立的每個 tk.Tk() 都自動 install()(子程式開頭呼叫一次就好)"""
    if getattr(tk.Tk, "_textmenu_auto", False):
        return
    _orig = tk.Tk.__init__

    def _init(self, *a, **k):
        _orig(self, *a, **k)
        try:
            install(self)
        except Exception:
            pass
    tk.Tk.__init__ = _init
    tk.Tk._textmenu_auto = True
