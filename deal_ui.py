# -*- coding: utf-8 -*-
"""成交文件確認視窗共用樣式(業績分配表 / 實價登錄申報書)
圓角卡片(各區塊同色系色調)、圓角按鈕、漸層標題列；字 14 起跳、說明文字不用淡灰"""
import tkinter as tk
from tkinter import ttk, font as tkfont

BG = "#F1F4F8"          # 視窗底色
CARD = "#FFFFFF"
BORDER = "#D5DCE6"
PRIMARY = "#1565C0"     # 與 PDF 藍字一致
PRIMARY_DK = "#0D47A1"
ACCENT = "#F28C28"      # 富住通橘
TEXT = "#1F2937"
SUB = "#374151"         # 說明文字(看得清楚)
OK = "#2E7D32"
BAD = "#C62828"
WARN_BG = "#FFF4E5"
WARN_FG = "#8A3B00"

FAMILY = "Microsoft JhengHei"
F = (FAMILY, 14)
FB = (FAMILY, 14, "bold")
FS = (FAMILY, 13)
FH = (FAMILY, 18, "bold")
FT = (FAMILY, 15, "bold")

# 區塊色系：(主色, 淡底, 邊框)
THEMES = {
    "blue":   ("#1565C0", "#F0F6FE", "#C9DCF6"),
    "teal":   ("#00796B", "#ECF7F5", "#BFE3DD"),
    "purple": ("#5E35B1", "#F4F0FC", "#D9CDF3"),
    "orange": ("#D9700E", "#FFF6EC", "#F6D7B5"),
    "green":  ("#2E7D32", "#F0F8F0", "#C8E3C9"),
    "rose":   ("#C2185B", "#FDF0F5", "#F3C8D9"),
    "indigo": ("#3949AB", "#F1F3FC", "#CDD3F1"),
    "amber":  ("#B26A00", "#FFF8E8", "#F2DDAE"),
    "cyan":   ("#00838F", "#EBF8FA", "#BDE5EA"),
    "slate":  ("#455A64", "#F2F5F7", "#CFD8DC"),
    "brown":  ("#795548", "#F8F3F0", "#E0D2CB"),
    # 較明顯的色系(快速建立案件用)：底色、邊框都加深，三種彼此分得開
    "blue_strong":   ("#0B4FA8", "#DCEAFE", "#7FAEEB"),
    "green_strong":  ("#1B6B3A", "#D9F2E1", "#7CC79A"),
    "purple_strong": ("#5B2BB0", "#ECE3FB", "#B49BEA"),
    "orange_strong": ("#B35400", "#FFE9D2", "#F0B47A"),
}


def work_area(root):
    """桌面可用範圍(不含工作列)：(左, 上, 右, 下)，座標跟這支程式的 tk 一樣(有沒有開高 DPI 都對)"""
    try:
        import ctypes
        from ctypes import wintypes
        r = wintypes.RECT()
        if ctypes.windll.user32.SystemParametersInfoW(0x30, 0, ctypes.byref(r), 0):   # SPI_GETWORKAREA
            if r.right > r.left and r.bottom > r.top:
                return r.left, r.top, r.right, r.bottom
    except Exception:
        pass
    return 0, 0, root.winfo_screenwidth(), root.winfo_screenheight() - 48


def chrome_h():
    """視窗標題列＋上下外框的高度：geometry 設的高度只算內容，外框要另外扣，不然下面會被工作列蓋住"""
    try:
        import ctypes
        gm = ctypes.windll.user32.GetSystemMetrics
        return gm(4) + 2 * (gm(33) + gm(92))      # SM_CYCAPTION + 2×(SM_CYSIZEFRAME + SM_CXPADDEDBORDER)
    except Exception:
        return 40


def left_panel(root, W, mx=None, min_w=600, gap=12):
    """主程式左邊的面板：從螢幕最上面排到工作列上緣(12-04 使用者：面板沒頂到上面、下面的按鈕被工作列蓋住)。
    mx＝主程式視窗左緣(同一套座標)；左邊放不下 min_w 寬就置中。回 (W, H, X, Y)，W/H 是內容寬高(geometry 用)"""
    l, t, r, b = work_area(root)
    H = b - t - chrome_h()
    if mx is not None and mx - gap - l >= min_w:
        W = min(W, mx - gap - l)
        X = l + max(0, (mx - gap - l - W) // 2)
    else:
        W = min(W, r - l - 20)
        X = l + max(0, (r - l - W) // 2)
    return W, H, X, t


def fit_in_work_area(root, W, H, X, Y):
    """對話框整個放進可用範圍：太高就縮、超出下緣就往上移(不被工作列蓋住按鈕)"""
    l, t, r, b = work_area(root)
    ch = chrome_h()
    H = min(H, b - t - ch)
    W = min(W, r - l - 10)
    Y = max(t, min(Y, b - H - ch))
    X = max(l, min(X, r - W - 10))
    return W, H, X, Y


def place_window(root, W, H, min_w=860):
    """子程式主視窗的位置：主程式固定在螢幕右邊 1/3 → 放在它左邊的空間，不被主程式壓住；
    左邊放不下 min_w 寬才照舊置中。主程式位置讀程式資料夾的 window_config.json(主程式啟動時寫的)
    12-04：高度改成從螢幕最上面排到工作列上緣(以前置中又沒扣標題列，下面按鈕被工作列蓋住)"""
    import os
    import sys
    import json
    sw, sh = root.winfo_screenwidth(), root.winfo_screenheight()
    here = os.path.dirname(os.path.abspath(__file__))
    for d in (os.path.dirname(here), here, os.path.dirname(sys.executable)):     # 打包後子程式在 _internal，設定檔在上一層
        try:
            with open(os.path.join(d, "window_config.json"), encoding="utf-8") as f:
                cfg = json.load(f)
            mx = int(cfg["main_window"]["x"])
            # 主程式記的是實際像素；子程式沒開高 DPI 時座標是縮放後的(125% 時 1920→1536)，要換算才不會放太右邊被壓住
            if cfg.get("screen_width"):
                mx = int(mx * sw / int(cfg["screen_width"]))
            break
        except Exception:
            mx = None
    W, H, X, Y = left_panel(root, W, mx if (mx and mx < sw) else None, min_w=min_w)
    root.geometry(f"{W}x{H}+{X}+{Y}")
    return W                            # 實際寬度(可能被主程式擠窄)：版面的換行寬度要用這個算


def apply(root):
    root.configure(bg=BG)
    root.option_add("*Font", F)
    root.option_add("*TCombobox*Listbox.font", F)
    root.option_add("*TCombobox*Listbox.selectBackground", PRIMARY)
    st = ttk.Style(root)
    try:
        st.theme_use("clam")
    except tk.TclError:
        pass
    st.configure("TCombobox", padding=4, arrowsize=16, fieldbackground="white", background="white",
                 bordercolor=BORDER, lightcolor=BORDER, darkcolor=BORDER)
    st.map("TCombobox", bordercolor=[("focus", PRIMARY)], fieldbackground=[("readonly", "white")])
    # 下拉選單不吃滑鼠滾輪：原本游標剛好停在下拉選單上捲動頁面，會一格一格偷偷改掉選項
    # (行銷簡報的照片分類被捲成「陽台景觀」)。改成什麼都不做 → 滾輪照樣交給頁面捲動
    for ev in ("<MouseWheel>", "<Button-4>", "<Button-5>"):
        root.bind_class("TCombobox", ev, lambda e: None)
    st.configure("Vertical.TScrollbar", gripcount=0, background="#C9D2DE", troughcolor=BG, bordercolor=BG,
                 arrowcolor=SUB, relief="flat")


def _mix(c1, c2, t):
    a = [int(c1[i:i + 2], 16) for i in (1, 3, 5)]
    b = [int(c2[i:i + 2], 16) for i in (1, 3, 5)]
    return "#" + "".join(f"{int(a[k] + (b[k] - a[k]) * t):02x}" for k in range(3))


def _round_rect(cv, x0, y0, x1, y1, r, **kw):
    r = max(1, min(r, (x1 - x0) / 2, (y1 - y0) / 2))
    pts = [x0 + r, y0, x1 - r, y0, x1, y0, x1, y0 + r, x1, y1 - r, x1, y1, x1 - r, y1,
           x0 + r, y1, x0, y1, x0, y1 - r, x0, y0 + r, x0, y0]
    return cv.create_polygon(pts, smooth=True, **kw)


def header(root, title, subtitle=""):
    """漸層標題列(深藍→青綠)＋橘色標記"""
    # 高度與文字位置依字型實際行高算(跟著 Windows 顯示比例放大)；原本寫死 88px，高 DPI 筆電上兩行字會疊在一起
    lh_t = tkfont.Font(root=root, font=FH).metrics("linespace")
    lh_s = tkfont.Font(root=root, font=FS).metrics("linespace") if subtitle else 0
    pad = max(12, lh_t // 3)
    h = pad * 2 + lh_t + (lh_s + 4 if subtitle else 0)
    x0 = max(40, int(lh_t * 1.3))
    cv = tk.Canvas(root, height=h, highlightthickness=0, bg=PRIMARY_DK)
    cv.pack(fill=tk.X)

    def draw(e=None):
        cv.delete("all")
        w = max(cv.winfo_width(), 400)
        steps = 60
        for i in range(steps):
            cv.create_rectangle(w * i / steps, 0, w * (i + 1) / steps + 1, h, width=0,
                                fill=_mix("#0D47A1", "#00796B", i / (steps - 1)))
        _round_rect(cv, x0 - 20, pad, x0 - 14, h - pad, 3, fill=ACCENT, outline="")
        cv.create_text(x0, pad + lh_t / 2 if subtitle else h / 2, text=title, anchor="w", font=FH, fill="white")
        if subtitle:
            cv.create_text(x0, pad + lh_t + 4 + lh_s / 2, text=subtitle, anchor="w", font=FS, fill="#E3F2FD")
    cv.bind("<Configure>", draw)
    return cv


def footer(root):
    bar = tk.Frame(root, bg=CARD, padx=16, pady=10, highlightthickness=1, highlightbackground=BORDER)
    bar.pack(fill=tk.X, side=tk.BOTTOM)
    return bar


def scroll_body(root):
    """可捲動內容區(滑鼠滾輪)，回傳 (body, canvas)"""
    outer = tk.Frame(root, bg=BG)
    outer.pack(fill=tk.BOTH, expand=True)
    canvas = tk.Canvas(outer, highlightthickness=0, bg=BG)
    sb = ttk.Scrollbar(outer, orient="vertical", command=canvas.yview)
    body = tk.Frame(canvas, bg=BG, padx=16, pady=10)
    body.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
    win = canvas.create_window((0, 0), window=body, anchor="nw")
    canvas.bind("<Configure>", lambda e: canvas.itemconfigure(win, width=e.width))
    canvas.configure(yscrollcommand=sb.set)
    canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
    sb.pack(side=tk.RIGHT, fill=tk.Y)
    def _wheel(e):
        # 只在「這個視窗還在、而且滑鼠就在這個視窗上」時捲動；視窗關掉後不會再干擾主程式的滾輪
        try:
            if not canvas.winfo_exists():
                return
            w = canvas.winfo_containing(e.x_root, e.y_root)
            if w is None or w.winfo_toplevel() is not canvas.winfo_toplevel():
                return
            canvas.yview_scroll(int(-e.delta / 120), "units")
        except (tk.TclError, KeyError):
            pass
    canvas.bind_all("<MouseWheel>", _wheel, add="+")
    return body, canvas


def card(parent, title, hint="", theme="blue", radius=14):
    """圓角卡片(同色系淡底＋邊框，標題用主色)；回傳內容 frame。content.theme = (主色, 淡底, 邊框)"""
    main, tint, edge = THEMES.get(theme, THEMES["blue"])
    pbg = parent.cget("bg")
    cv = tk.Canvas(parent, bg=pbg, highlightthickness=0, height=40)
    cv.pack(fill=tk.X, pady=7)
    pad = radius
    inner = tk.Frame(cv, bg=tint)
    win = cv.create_window(pad + 4, pad - 2, window=inner, anchor="nw")
    head = tk.Frame(inner, bg=tint)
    head.pack(fill=tk.X, pady=(0, 8))
    bar = tk.Canvas(head, width=6, height=24, bg=tint, highlightthickness=0)
    _round_rect(bar, 0, 0, 6, 24, 3, fill=main, outline="")
    bar.pack(side=tk.LEFT, padx=(0, 10))
    tk.Label(head, text=title, font=FT, fg=main, bg=tint).pack(side=tk.LEFT)
    if hint:
        tk.Label(head, text=hint, font=FS, fg=SUB, bg=tint).pack(side=tk.LEFT, padx=(12, 0))
    content = tk.Frame(inner, bg=tint)
    content.pack(fill=tk.X)
    content.theme = (main, tint, edge)

    def fit(e=None):
        # Canvas 不會把裡面內容的寬度往外回報 → 自己把「內容需要的寬度」設成 Canvas 的最小寬，
        # 視窗才知道要多寬(高 DPI 字變大時，萬用查詢面板原本右邊被切掉)
        need = inner.winfo_reqwidth() + 2 * pad + 8
        if abs(int(float(cv.cget("width"))) - need) > 2:
            cv.configure(width=need)
        w = cv.winfo_width()
        if w < 50:
            return
        cv.itemconfigure(win, width=w - 2 * pad - 8)
        hgt = inner.winfo_reqheight() + 2 * pad - 4
        if int(float(cv.cget("height"))) != hgt:
            cv.configure(height=hgt)
        cv.delete("bg")
        _round_rect(cv, 1, 1, w - 2, hgt - 2, radius, fill=tint, outline=edge, width=1.5, tags="bg")
        cv.tag_lower("bg")
    inner.bind("<Configure>", fit)
    cv.bind("<Configure>", fit)
    return content


def note(parent, text, kind="info", wrap=900):
    if kind == "warn":
        f = tk.Frame(parent, bg=WARN_BG, padx=14, pady=8, highlightthickness=1, highlightbackground="#F5C27A")
        f.pack(fill=tk.X, pady=4)
        tk.Label(f, text="⚠  " + text, font=F, fg=WARN_FG, bg=WARN_BG, justify="left", wraplength=wrap).pack(anchor="w")
    else:
        tk.Label(parent, text="ⓘ  " + text, font=FS, fg=SUB, bg=parent.cget("bg"), justify="left",
                 wraplength=wrap).pack(anchor="w", pady=1)


def entry(parent, var, width=20, **grid):
    e = tk.Entry(parent, textvariable=var, font=F, width=width, fg=TEXT, bg="white", relief="flat",
                 highlightthickness=1, highlightbackground=BORDER, highlightcolor=PRIMARY, insertbackground=PRIMARY)
    if grid:
        e.grid(ipady=5, **grid)
    return e


def label(parent, text, bold=False, color=TEXT, **kw):
    return tk.Label(parent, text=text, font=FB if bold else F, fg=color, bg=parent.cget("bg"), **kw)


class RoundButton(tk.Canvas):
    """圓角按鈕(畫在 Canvas 上)。kind: primary/accent/ghost/chip；color 可指定主色(chip 用同色系)"""

    def __init__(self, parent, text, command, kind="primary", color=None, font=None, radius=None, padx=None, pady=None,
                 image=None, image_right=False):
        pbg = parent.cget("bg")
        main = color or PRIMARY
        if kind == "primary":
            fill, hover, fg = main, _mix(main, "#000000", 0.18), "white"
        elif kind == "accent":
            fill, hover, fg = ACCENT, "#D9731A", "white"
        elif kind == "ghost":
            fill, hover, fg = "#E3E8EF", "#D3DAE4", TEXT
        else:   # chip：同色系淡底＋主色字
            fill, hover, fg = _mix(main, "#FFFFFF", 0.86), _mix(main, "#FFFFFF", 0.74), main
        self.font = font or (FB if kind in ("primary", "accent") else F)
        f = tkfont.Font(font=self.font)
        px = padx if padx is not None else (24 if kind in ("primary", "accent", "ghost") else 14)
        py = pady if pady is not None else (10 if kind in ("primary", "accent", "ghost") else 5)
        iw = image.width() + 10 if image is not None else 0        # 可選小圖(例：阿生頭像)
        tw = f.measure(text)
        w = tw + iw + px * 2
        h = max(f.metrics("linespace"), image.height() if image is not None else 0) + py * 2
        super().__init__(parent, width=w, height=h, bg=pbg, highlightthickness=0, cursor="hand2")
        r = radius if radius is not None else h / 2
        self._shape = _round_rect(self, 1, 1, w - 1, h - 1, r, fill=fill, outline="")
        if image is not None:
            self._img = image
            ix = (w - px - image.width() / 2) if image_right else (px + image.width() / 2)
            self.create_image(ix, h / 2, image=image)
            tx = (px + tw / 2) if image_right else (px + iw + tw / 2)
        else:
            tx = w / 2
        self._text = self.create_text(tx, h / 2, text=text, font=self.font, fill=fg)
        self.fill, self.hover, self.command = fill, hover, command
        self.bind("<Enter>", lambda e: self.itemconfigure(self._shape, fill=self.hover))
        self.bind("<Leave>", lambda e: self.itemconfigure(self._shape, fill=self.fill))
        self.bind("<Button-1>", lambda e: self.command())

    def invoke(self):
        self.command()

    def set_enabled(self, on):
        """變灰、不能按(執行中或沒東西可做時)"""
        if not hasattr(self, "_cmd"):
            self._cmd, self._colors = self.command, (self.fill, self.hover, self.itemcget(self._text, "fill"))
        self.command = self._cmd if on else (lambda: None)
        self.fill, self.hover, fg = self._colors if on else ("#D5DAE1", "#D5DAE1", "#6B7280")
        self.itemconfigure(self._shape, fill=self.fill)
        self.itemconfigure(self._text, fill=fg)
        self.configure(cursor="hand2" if on else "arrow")

    def cget(self, key):
        if key == "text":
            return self.itemcget(self._text, "text")
        return super().cget(key)


def button(parent, text, command, kind="primary", color=None, **kw):
    return RoundButton(parent, text, command, kind, color, **kw)


def message(parent, title, text, kind="info", ok="確定", cancel="取消", cancel_color=None, center_screen=False):
    """取代系統 messagebox(系統的字很小、跟這些大字視窗不成比例)。
    kind="info"：只有確定，回 True；kind="ask"：確定/取消，回 True/False。字 16 起跳、置中於 parent。
    cancel_color：取消鈕也上色(例：「沒有了」也是正常的選擇，不是放棄)；center_screen：放螢幕正中間"""
    top = tk.Toplevel(parent)
    top.withdraw()
    top.title(title)
    top.configure(bg=CARD)
    top.resizable(False, False)
    top.transient(parent)
    res = {"v": False}
    sym, col = {"info": ("i", PRIMARY), "ask": ("?", ACCENT), "warn": ("!", BAD)}.get(kind, ("i", PRIMARY))
    body = tk.Frame(top, bg=CARD, padx=30, pady=26)
    body.pack(fill="both", expand=True)
    ic = tk.Canvas(body, width=44, height=44, bg=CARD, highlightthickness=0)
    ic.create_oval(2, 2, 42, 42, fill=col, outline="")
    ic.create_text(22, 22, text=sym, font=(FAMILY, 20, "bold"), fill="white")
    ic.pack(side="left", anchor="n", padx=(0, 18))
    tk.Label(body, text=text, font=(FAMILY, 16), fg=TEXT, bg=CARD, justify="left", wraplength=760).pack(side="left", anchor="w")
    bar = tk.Frame(top, bg=BG, padx=20, pady=14)
    bar.pack(fill="x")

    def done(v):
        res["v"] = v
        top.destroy()
    button(bar, ok, lambda: done(True), kind="primary", font=(FAMILY, 15, "bold")).pack(side="right")
    if kind == "ask":
        if cancel_color:
            button(bar, cancel, lambda: done(False), kind="primary", color=cancel_color,
                   font=(FAMILY, 15, "bold")).pack(side="right", padx=(0, 10))
        else:
            button(bar, cancel, lambda: done(False), kind="ghost", font=(FAMILY, 15)).pack(side="right", padx=(0, 10))
    top.bind("<Return>", lambda e: done(True))
    top.bind("<Escape>", lambda e: done(False if kind == "ask" else True))
    top.protocol("WM_DELETE_WINDOW", lambda: done(False if kind == "ask" else True))
    top.update_idletasks()
    try:
        w, h = top.winfo_reqwidth(), top.winfo_reqheight()
        if center_screen:                  # 螢幕正中間(工作列以上)
            l, t, r, b = work_area(top)
            x, y = l + (r - l - w) // 2, t + (b - t - h) // 2
        else:                              # 置中在父視窗上
            px, py = parent.winfo_rootx(), parent.winfo_rooty()
            pw, ph = parent.winfo_width(), parent.winfo_height()
            x = min(max(0, px + (pw - w) // 2), top.winfo_screenwidth() - w)     # 不要超出螢幕右邊
            y = py + (ph - h) // 3
        top.geometry(f"+{max(0, x)}+{max(0, y)}")
    except Exception:
        pass
    top.deiconify()
    top.grab_set()
    top.focus_set()
    parent.wait_window(top)
    return res["v"]


def choice(parent, title, text, buttons, kind="ask", default=0):
    """多個選項的詢問框(大字)。buttons＝[(文字, "primary"/"ghost"), …] 由左到右；回傳按下的索引，關閉/Esc 回 None。
    Enter＝default 那一顆"""
    top = tk.Toplevel(parent)
    top.withdraw()
    top.title(title)
    top.configure(bg=CARD)
    top.resizable(False, False)
    top.transient(parent)
    res = {"v": None}
    sym, col = {"info": ("i", PRIMARY), "ask": ("?", ACCENT), "warn": ("!", BAD)}.get(kind, ("?", ACCENT))
    body = tk.Frame(top, bg=CARD, padx=30, pady=26)
    body.pack(fill="both", expand=True)
    ic = tk.Canvas(body, width=44, height=44, bg=CARD, highlightthickness=0)
    ic.create_oval(2, 2, 42, 42, fill=col, outline="")
    ic.create_text(22, 22, text=sym, font=(FAMILY, 20, "bold"), fill="white")
    ic.pack(side="left", anchor="n", padx=(0, 18))
    tk.Label(body, text=text, font=(FAMILY, 16), fg=TEXT, bg=CARD, justify="left", wraplength=760).pack(side="left", anchor="w")
    bar = tk.Frame(top, bg=BG, padx=20, pady=14)
    bar.pack(fill="x")

    def done(v):
        res["v"] = v
        top.destroy()
    for i in range(len(buttons) - 1, -1, -1):          # 右邊先排，畫面上才是由左到右
        txt, k = buttons[i]
        button(bar, txt, lambda i=i: done(i), kind=k,
               font=(FAMILY, 15, "bold") if k == "primary" else (FAMILY, 15)).pack(side="right", padx=(10, 0))
    top.bind("<Return>", lambda e: done(default))
    top.bind("<Escape>", lambda e: done(None))
    top.protocol("WM_DELETE_WINDOW", lambda: done(None))
    top.update_idletasks()
    try:
        px, py = parent.winfo_rootx(), parent.winfo_rooty()
        pw, ph = parent.winfo_width(), parent.winfo_height()
        w, h = top.winfo_reqwidth(), top.winfo_reqheight()
        x = min(max(0, px + (pw - w) // 2), top.winfo_screenwidth() - w)     # 不要超出螢幕右邊
        top.geometry(f"+{max(0, x)}+{max(0, py + (ph - h) // 3)}")
    except Exception:
        pass
    top.deiconify()
    top.grab_set()
    top.focus_set()
    parent.wait_window(top)
    return res["v"]


def pick_cards(parent, title, subtitle, rows, options, badge=None, default=0):
    """有標題色帶、資訊卡、大選項卡的詢問框(12-04 使用者：「已經有同名的案件」那個彈窗好素)。
    rows＝[(標題, 內容)]；options＝[(圖示, 標題, 說明, 主題色 key)]；badge＝資訊卡右上角的綠色標籤(例：看起來是同一戶)；
    default＝建議的那個(加框＋「建議」標籤，Enter 選它)。回選項索引；取消/關閉回 None"""
    top = tk.Toplevel(parent)
    top.withdraw()
    top.title(title)
    top.configure(bg=BG)
    top.resizable(False, False)
    top.transient(parent)
    res = {"v": None}
    header(top, title, subtitle)
    body = tk.Frame(top, bg=BG, padx=24, pady=16)
    body.pack(fill="both", expand=True)

    # 資訊卡
    info = tk.Frame(body, bg=CARD, highlightbackground=BORDER, highlightthickness=1, padx=18, pady=12)
    info.pack(fill="x")
    head = tk.Frame(info, bg=CARD)
    head.pack(fill="x")
    tk.Label(head, text="📁 原本的案件資料夾", font=FT, fg=PRIMARY, bg=CARD).pack(side="left")
    if badge:
        tk.Label(head, text=f" ✓ {badge} ", font=FB, fg="white", bg=OK).pack(side="right")
    for k, v in rows:
        r = tk.Frame(info, bg=CARD)
        r.pack(fill="x", pady=(6, 0))
        tk.Label(r, text=k, font=F, fg=SUB, bg=CARD, width=9, anchor="w").pack(side="left", anchor="n")
        tk.Label(r, text=v, font=FB, fg=TEXT, bg=CARD, anchor="w", justify="left", wraplength=680).pack(side="left")

    tk.Label(body, text="要怎麼做？", font=FT, fg=TEXT, bg=BG, anchor="w").pack(fill="x", pady=(16, 6))

    def done(v):
        res["v"] = v
        top.destroy()

    for i, (icon, ttl, desc, theme) in enumerate(options):
        main, light, edge = THEMES.get(theme, THEMES["blue"])
        rec = i == default
        card = tk.Frame(body, bg=light, highlightbackground=main if rec else edge,
                        highlightthickness=3 if rec else 1, cursor="hand2")
        card.pack(fill="x", pady=5)
        bar = tk.Frame(card, bg=main, width=8)
        bar.pack(side="left", fill="y")
        d = tkfont.Font(root=top, font=(FAMILY, 20, "bold")).metrics("linespace") + 16
        ic = tk.Canvas(card, width=d, height=d, bg=light, highlightthickness=0, cursor="hand2")
        ic.create_oval(2, 2, d - 2, d - 2, fill=main, outline="")         # 彩色圓形＋白字(emoji 在這裡只有黑白)
        ic.create_text(d // 2, d // 2, text=icon, font=(FAMILY, 20, "bold"), fill="white")
        ic.pack(side="left", padx=(14, 12), pady=10)
        txt = tk.Frame(card, bg=light, cursor="hand2")
        txt.pack(side="left", fill="x", expand=True, pady=10, padx=(0, 14))
        line = tk.Frame(txt, bg=light)
        line.pack(fill="x")
        t1 = tk.Label(line, text=ttl, font=(FAMILY, 17, "bold"), fg=main, bg=light, anchor="w", cursor="hand2")
        t1.pack(side="left")
        if rec:
            tk.Label(line, text=" 建議 ", font=(FAMILY, 12, "bold"), fg="white", bg=ACCENT).pack(side="left", padx=10)
        t2 = tk.Label(txt, text=desc, font=F, fg=TEXT, bg=light, anchor="w", justify="left", wraplength=680,
                      cursor="hand2")
        t2.pack(fill="x", pady=(2, 0))
        ws = (card, ic, txt, line, t1, t2)
        for w in ws:
            w.bind("<Button-1>", lambda e, i=i: done(i))

        def hover(on, ws=ws, light=light, edge=edge, main=main, rec=rec):
            bg = _mix(light, main, 0.12) if on else light
            for w in ws:
                try:
                    w.configure(bg=bg)
                except tk.TclError:
                    pass
            card.configure(highlightbackground=main if (on or rec) else edge)
        for w in ws:
            w.bind("<Enter>", lambda e, h=hover: h(True))
            w.bind("<Leave>", lambda e, h=hover: h(False))

    foot = tk.Frame(top, bg=CARD, padx=20, pady=12, highlightthickness=1, highlightbackground=BORDER)
    foot.pack(fill="x")
    button(foot, "取消", lambda: done(None), kind="ghost", font=(FAMILY, 15)).pack(side="right")
    top.bind("<Return>", lambda e: done(default))
    top.bind("<Escape>", lambda e: done(None))
    top.protocol("WM_DELETE_WINDOW", lambda: done(None))
    top.update_idletasks()
    try:
        px, py = parent.winfo_rootx(), parent.winfo_rooty()
        pw, ph = parent.winfo_width(), parent.winfo_height()
        w, h = top.winfo_reqwidth(), top.winfo_reqheight()
        x = min(max(0, px + (pw - w) // 2), top.winfo_screenwidth() - w)
        _W, _H, x, y = fit_in_work_area(top, w, h, x, max(0, py + (ph - h) // 4))
        top.geometry(f"+{x}+{y}")
    except Exception:
        pass
    top.deiconify()
    top.grab_set()
    top.focus_set()
    parent.wait_window(top)
    return res["v"]


def segmented(parent, var, options, color=None):
    """圓角分段切換鈕：選中＝主色實心白字，其餘白底主色框"""
    main = color or PRIMARY
    pbg = parent.cget("bg")
    wrap = tk.Frame(parent, bg=pbg)
    btns = {}
    f_on, f_off = tkfont.Font(font=FB), tkfont.Font(font=F)
    for i, opt in enumerate(options):
        w = max(f_on.measure(opt), f_off.measure(opt)) + 40
        h = f_on.metrics("linespace") + 12
        cv = tk.Canvas(wrap, width=w, height=h, bg=pbg, highlightthickness=0, cursor="hand2")
        cv.grid(row=0, column=i, padx=(0 if i == 0 else 6, 0))
        cv.bind("<Button-1>", lambda e, o=opt: var.set(o))
        btns[opt] = (cv, w, h)

    def paint(*_):
        for opt, (cv, w, h) in btns.items():
            on = var.get() == opt
            cv.delete("all")
            _round_rect(cv, 1, 1, w - 1, h - 1, h / 2, fill=main if on else "white", outline=main, width=1.5)
            cv.create_text(w / 2, h / 2, text=opt, font=FB if on else F, fill="white" if on else main)
    var.trace_add("write", paint)
    paint()
    return wrap


def radio(parent, text, var, value):
    return tk.Radiobutton(parent, text=text, variable=var, value=value, font=F, fg=TEXT, bg=parent.cget("bg"),
                          activebackground=parent.cget("bg"), selectcolor="white", highlightthickness=0,
                          cursor="hand2", padx=4)


def check(parent, text, var):
    return tk.Checkbutton(parent, text=text, variable=var, font=F, fg=TEXT, bg=parent.cget("bg"),
                          activebackground=parent.cget("bg"), selectcolor="white", highlightthickness=0,
                          cursor="hand2", anchor="w", justify="left")


class BigCheck(tk.Canvas):
    """大顆圓角勾選框(取代 Windows 預設的小方框)。大小跟著字型行高(→ 也跟著 DPI 縮放)。
    radio_value 不是 None 時當圓形單選鈕用(var 為 IntVar/StringVar)"""

    def __init__(self, parent, var, color=None, enabled=True, radio_value=None, font=None):
        size = int(tkfont.Font(font=font or F).metrics("linespace") * 1.05)
        super().__init__(parent, width=size, height=size, bg=parent.cget("bg"), highlightthickness=0,
                         cursor="hand2" if enabled else "arrow")
        self.var, self.color, self.enabled, self.rv, self.size = var, color or PRIMARY, enabled, radio_value, size
        self.bind("<Button-1>", lambda e: self.toggle())
        self._tr = var.trace_add("write", lambda *a: self._draw())
        self.bind("<Destroy>", self._untrace)
        self._draw()

    def _untrace(self, e=None):
        try:
            self.var.trace_remove("write", self._tr)
        except Exception:
            pass

    def on(self):
        try:
            return self.var.get() == self.rv if self.rv is not None else bool(self.var.get())
        except tk.TclError:
            return False

    def toggle(self):
        if not self.enabled:
            return
        if self.rv is not None:
            self.var.set(self.rv)
        else:
            self.var.set(not self.var.get())

    def _draw(self):
        try:
            self.delete("all")
        except tk.TclError:
            return
        s, on = self.size, self.on()
        lw = max(2, int(s * 0.09))
        main = self.color if self.enabled else "#AEB4BD"
        if self.rv is not None:                       # 圓形單選
            self.create_oval(lw, lw, s - lw, s - lw, fill="white", outline=main if on else "#8A94A3", width=lw)
            if on:
                d = s * 0.28
                self.create_oval(d, d, s - d, s - d, fill=main, outline="")
            return
        _round_rect(self, lw / 2 + 1, lw / 2 + 1, s - lw / 2 - 1, s - lw / 2 - 1, s * 0.22,
                    fill=main if on else ("white" if self.enabled else "#EEF0F3"),
                    outline=main if on else "#8A94A3", width=lw)
        if on:                                        # 白色打勾
            self.create_line(s * 0.26, s * 0.52, s * 0.43, s * 0.69, s * 0.75, s * 0.33,
                             fill="white", width=max(2, int(s * 0.13)), capstyle="round", joinstyle="round")


def big_check(parent, var, color=None, enabled=True, font=None):
    return BigCheck(parent, var, color, enabled, None, font)


def big_radio(parent, var, value, color=None, font=None):
    return BigCheck(parent, var, color, True, value, font)


def repaint(widget):
    """把預設灰底的 Label/Frame/Check/Radio/LabelFrame 改成跟父層同底色(套舊介面用)"""
    default = {"SystemButtonFace", "#f0f0f0", "#F0F0F0", "#d9d9d9"}
    for w in widget.winfo_children():
        cls = w.winfo_class()
        try:
            pbg = w.master.cget("bg")
            if cls in ("Label", "Frame", "Labelframe", "Checkbutton", "Radiobutton") and w.cget("bg") in default:
                w.configure(bg=pbg)
                if cls in ("Checkbutton", "Radiobutton"):
                    w.configure(activebackground=pbg, selectcolor="white", highlightthickness=0)
                if cls == "Labelframe":
                    w.configure(relief="flat", bd=0)
        except tk.TclError:
            pass
        repaint(w)


def restyle_inputs(widget):
    """舊介面的 Entry 改成扁平白底細框、聚焦變藍；勾選框白底"""
    for w in widget.winfo_children():
        cls = w.winfo_class()
        try:
            if cls == "Entry":
                w.configure(relief="flat", bd=0, highlightthickness=1, highlightbackground=BORDER,
                            highlightcolor=PRIMARY, bg="white", fg=TEXT, insertbackground=PRIMARY)
                mgr = w.winfo_manager()
                if mgr == "grid":
                    w.grid_configure(ipady=4)
                elif mgr == "pack":
                    w.pack_configure(ipady=4)
            elif cls in ("Checkbutton", "Radiobutton"):
                w.configure(selectcolor="white", cursor="hand2", highlightthickness=0)
        except tk.TclError:
            pass
        restyle_inputs(w)


def date_field(parent, root, yvar, mvar, dvar, color=None, start_from=None, width=18):
    """日期欄：顯示框＋📅選日期＋清除；點了跳出月曆(民國年)。
    yvar/mvar/dvar：民國年/月/日 StringVar；start_from()：空白時月曆從哪個 (民國年, 月) 開始翻"""
    import calendar
    from datetime import date
    main = color or PRIMARY
    dark = _mix(main, "#000000", 0.25)
    pbg = parent.cget("bg")
    fr = tk.Frame(parent, bg=pbg)
    lb = tk.Label(fr, font=FB, width=width, anchor="w", bg="white", padx=10, pady=5, cursor="hand2",
                  highlightthickness=1, highlightbackground=BORDER)
    lb.pack(side=tk.LEFT)

    def show(*_):
        y, m, d = yvar.get(), mvar.get(), dvar.get()
        ok = bool(y and m and d)
        try:
            txt = f"{int(y)} 年 {int(m):02d} 月 {int(d):02d} 日" if ok else "點這裡選日期"
        except ValueError:
            txt, ok = f"{y} 年 {m} 月 {d} 日", True
        lb.config(text=txt, fg=dark if ok else SUB)

    def open_cal():
        cur = [yvar.get(), mvar.get(), dvar.get()]
        today = date.today()
        if not cur[0] and start_from:
            sf = start_from()
            if sf and sf[0]:
                cur = [str(sf[0]), str(sf[1]), ""]
        try:
            state = {"y": int(cur[0]) + 1911 if cur[0] else today.year, "m": int(cur[1]) if cur[1] else today.month}
            sel = (int(cur[0]) + 1911, int(cur[1]), int(cur[2])) if all(cur) else None
        except ValueError:
            state, sel = {"y": today.year, "m": today.month}, None
        top = tk.Toplevel(root, bg=CARD)
        top.title("選擇日期")
        top.transient(root)
        top.grab_set()
        top.resizable(False, False)
        head = tk.Frame(top, bg=dark, padx=10, pady=10)
        head.pack(fill=tk.X)
        title = tk.Label(head, font=FT, fg="white", bg=dark)
        grid = tk.Frame(top, bg=CARD, padx=14, pady=10)
        grid.pack()

        def nav(text, dm):
            b = tk.Label(head, text=text, font=FB, fg="white", bg=dark, padx=8, cursor="hand2")
            b.bind("<Button-1>", lambda e: step(dm))
            b.bind("<Enter>", lambda e: b.config(bg=main))
            b.bind("<Leave>", lambda e: b.config(bg=dark))
            return b

        def draw():
            for w in grid.winfo_children():
                w.destroy()
            y, m = state["y"], state["m"]
            title.config(text=f"民國 {y - 1911} 年  {m} 月")
            for c, wd in enumerate("日一二三四五六"):
                tk.Label(grid, text=wd, font=FB, bg=CARD, width=3,
                         fg=BAD if c in (0, 6) else SUB).grid(row=0, column=c, pady=(0, 6))
            for r, week in enumerate(calendar.Calendar(firstweekday=6).monthdayscalendar(y, m), 1):
                for c, dd in enumerate(week):
                    if not dd:
                        continue
                    is_sel = sel == (y, m, dd)
                    is_today = (y, m, dd) == (today.year, today.month, today.day)
                    bg = main if is_sel else CARD
                    fg = "white" if is_sel else (BAD if c in (0, 6) else TEXT)
                    cell = tk.Label(grid, text=str(dd), font=FB if (is_sel or is_today) else F, width=3, pady=6,
                                    bg=bg, fg=fg, cursor="hand2", highlightthickness=2,
                                    highlightbackground=ACCENT if is_today and not is_sel else bg)
                    cell.grid(row=r, column=c, padx=2, pady=2)
                    cell.bind("<Button-1>", lambda e, dd=dd: pick(dd))
                    if not is_sel:
                        hov = _mix(main, "#FFFFFF", 0.85)
                        cell.bind("<Enter>", lambda e, w=cell: w.config(bg=hov))
                        cell.bind("<Leave>", lambda e, w=cell, b=bg: w.config(bg=b))

        def step(dm):
            m = state["m"] + dm
            state["y"] += (m - 1) // 12
            state["m"] = (m - 1) % 12 + 1
            draw()

        def pick(dd):
            yvar.set(str(state["y"] - 1911))
            mvar.set(str(state["m"]))
            dvar.set(str(dd))
            top.destroy()

        nav("«", -12).pack(side=tk.LEFT)
        nav("‹", -1).pack(side=tk.LEFT)
        title.pack(side=tk.LEFT, expand=True, padx=16)
        nav("»", 12).pack(side=tk.RIGHT)
        nav("›", 1).pack(side=tk.RIGHT)
        ft = tk.Frame(top, bg=CARD, pady=10)
        ft.pack()
        button(ft, "回到今天", lambda: (state.update(y=today.year, m=today.month), draw()), "chip", main).pack(side=tk.LEFT, padx=6)
        button(ft, "取消", top.destroy, "chip", main).pack(side=tk.LEFT, padx=6)
        draw()
        top.update_idletasks()
        # 開在該日期項目(整列：日期框＋按鈕)的右側、上下置中；右邊放不下改左側，上下不超出螢幕
        tw, th = top.winfo_reqwidth(), top.winfo_reqheight()
        sw, sh = top.winfo_screenwidth(), top.winfo_screenheight()
        x = fr.winfo_rootx() + fr.winfo_width() + 12
        if x + tw > sw - 8:
            x = max(8, lb.winfo_rootx() - tw - 12)
        y = fr.winfo_rooty() + fr.winfo_height() // 2 - th // 2
        y = max(8, min(y, sh - th - 60))          # 60：留給工作列
        top.geometry(f"+{x}+{y}")
        top.update_idletasks()
        dy = top.winfo_rooty() - y                 # 視窗標題列高度：內容區要置中，外框得再往上移
        if dy > 0:
            top.geometry(f"+{x}+{max(8, y - dy)}")

    lb.bind("<Button-1>", lambda e: open_cal())
    lb.bind("<Enter>", lambda e: lb.config(highlightbackground=main))
    lb.bind("<Leave>", lambda e: lb.config(highlightbackground=BORDER))
    button(fr, "📅 選日期", open_cal, "chip", main).pack(side=tk.LEFT, padx=(10, 4))
    button(fr, "清除", lambda: [v.set("") for v in (yvar, mvar, dvar)], "chip", main).pack(side=tk.LEFT, padx=4)
    for v in (yvar, mvar, dvar):
        v.trace_add("write", show)
    show()
    fr.open = open_cal
    return fr
