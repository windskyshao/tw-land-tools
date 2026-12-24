"""12-10 使用者：回到案件／做完一步時，「下一步」的提醒要用彈窗(不是只在卡片上寫一行)，顏色要相互搭配。
跟開始面板同一套配色：藍色標題列＋阿生、白底、橘框卡片(這一步)、淡琥珀框(要注意的事)、綠色主按鈕。
不擋主程式(不鎖畫面)；Esc、✕、「等一下再做」都只是關掉。"""
import time
import tkinter as tk

import modern_ui as M
from case_flow import BigButton, ORANGE, ORANGE_DK, ORANGE_BG, INK, INK2, FAM

BLUE = "#0A6CDB"            # 跟開始面板、主程式「目前案件」同色
BLUE_SUB = "#DCE9FB"
LINE = "#C9D1DC"
GO = "#55B092"              # 綠：開始(跟「▶ 接著做這件」同色)
LATER = "#E3E8EF"           # 淡灰藍：等一下
WARN_BG, WARN_EDGE, WARN_FG = "#FFF7E0", "#E8B83A", "#7A4B00"   # 要注意的事(沒做完、待領件)
MONEY_FG = "#B42318"        # 💰 付了錢還沒領：紅字

_STATE = {"win": None}
ARM_SEC = 1.0               # 彈窗出現後這麼久內點綠色按鈕不算(防剛好點到)


def close():
    w = _STATE.get("win")
    _STATE["win"] = None
    if w is not None:
        try:
            w.destroy()
        except tk.TclError:
            pass


def show(root, headline, case_name="", step_line="", detail="", lines=(), go=None, later="等一下再做"):
    """headline＝標題(例：歡迎回來！)；step_line＝「下一步：第 6 步 地籍圖標註」；detail＝說明；
    lines＝要注意的事(上次沒做完、待領件…)；go＝(按鈕字, 函式) 或 None(只有「知道了」)"""
    close()
    bg = "#FFFFFF"
    tw = tk.Toplevel(root)
    tw.withdraw()
    _STATE["win"] = tw
    tw.title(headline)
    tw.overrideredirect(True)
    tw.configure(bg=LINE)
    # 12-10 使用者：彈窗不能永遠在最上面(去點別的程式還擋著人家)→ 不用 topmost，
    #   只跟著主程式(transient：主程式在前面它就在前面，點別的程式就退到後面)
    try:
        tw.transient(root)
    except tk.TclError:
        pass
    frame = tk.Frame(tw, bg=bg)
    frame.pack(fill=tk.BOTH, expand=True, padx=1, pady=1)
    pad = M.px(18)

    # 標題列：阿生＋標題＋案件名(拖這裡可以移動)
    head = tk.Frame(frame, bg=BLUE)
    head.pack(fill=tk.X)
    try:
        from quick_case import _cat_photo
        tw._cat = _cat_photo(tw, M.px(50), ring=3)
    except Exception:
        tw._cat = None
    if tw._cat:
        tk.Label(head, image=tw._cat, bg=BLUE).pack(side=tk.LEFT, padx=(pad, M.px(10)), pady=M.px(12))
    ht = tk.Frame(head, bg=BLUE)
    ht.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0 if tw._cat else pad, M.px(6)), pady=M.px(12))
    tk.Label(ht, text=headline, font=(FAM, 19, "bold"), bg=BLUE, fg="white", anchor="w").pack(fill=tk.X)
    if case_name:
        tk.Label(ht, text=case_name, font=(FAM, 13), bg=BLUE, fg=BLUE_SUB, anchor="w").pack(fill=tk.X)
    xb = tk.Label(head, text="✕", font=(FAM, 20, "bold"), bg=BLUE, fg="white", cursor="hand2", padx=M.px(12))
    xb.pack(side=tk.RIGHT, anchor="n", pady=M.px(6), padx=(0, M.px(4)), before=ht)
    xb.bind("<Enter>", lambda e: xb.configure(bg="#E5484D"))
    xb.bind("<Leave>", lambda e: xb.configure(bg=BLUE))
    xb.bind("<Button-1>", lambda e: close())

    drag = {}

    def press(e):
        drag.update(x=e.x_root - tw.winfo_x(), y=e.y_root - tw.winfo_y())

    def move(e):
        nx, ny = e.x_root - drag['x'], e.y_root - drag['y']
        tw.geometry(f"+{nx}+{ny}")
        if getattr(tw, "_pos", None):
            tw._pos = (nx, ny) + tuple(tw._pos[2:])     # 拖過之後，退到後面再回來要放在新位置
    for wdg in [head, ht] + [w_ for w_ in head.winfo_children() if w_ is not xb] + list(ht.winfo_children()):
        wdg.bind("<ButtonPress-1>", press)
        wdg.bind("<B1-Motion>", move)

    body = tk.Frame(frame, bg=bg)
    body.pack(fill=tk.BOTH, expand=True, padx=pad, pady=(M.px(14), 0))
    WRAP = M.px(540)

    # 要注意的事(上次沒做完、付了錢還沒領)放最上面
    if lines:
        wb = tk.Frame(body, bg=WARN_BG, highlightbackground=WARN_EDGE, highlightthickness=2)
        wb.pack(fill=tk.X, pady=(0, M.px(12)))
        tk.Label(wb, text="⚠ 要注意", font=(FAM, 14, "bold"), bg=WARN_BG, fg=WARN_FG, anchor="w").pack(
            fill=tk.X, padx=M.px(12), pady=(M.px(8), 0))
        for ln in lines:
            tk.Label(wb, text=ln, font=(FAM, 13, "bold" if ln.startswith("💰") else "normal"), bg=WARN_BG,
                     fg=MONEY_FG if ln.startswith("💰") else INK, anchor="w", justify="left",
                     wraplength=WRAP).pack(fill=tk.X, padx=M.px(12), pady=(M.px(2), 0))
        tk.Frame(wb, bg=WARN_BG, height=M.px(8)).pack()

    # 這一步：橘框卡片
    if step_line or detail:
        box = tk.Frame(body, bg=ORANGE_BG, highlightbackground=ORANGE, highlightthickness=2)
        box.pack(fill=tk.X)
        if step_line:
            tk.Label(box, text=step_line, font=(FAM, 18, "bold"), bg=ORANGE_BG, fg=ORANGE_DK, anchor="w",
                     justify="left", wraplength=WRAP).pack(fill=tk.X, padx=M.px(14), pady=(M.px(10), 0))
        if detail:
            tk.Label(box, text=detail, font=(FAM, 14), bg=ORANGE_BG, fg=INK2, anchor="w", justify="left",
                     wraplength=WRAP).pack(fill=tk.X, padx=M.px(14), pady=(M.px(4), M.px(10)))

    # 按鈕：綠色開始＋淡灰「等一下」
    row = tk.Frame(body, bg=bg)
    row.pack(fill=tk.X, pady=(M.px(14), M.px(16)))

    def do_go():
        # 12-10 使用者：業績分配表「不知何時自己開了」→ 彈窗剛好跳在要點的地方、被點到綠色按鈕；剛出現 1 秒內不算
        if time.time() - tw._shown < ARM_SEC:
            return
        close()
        if go:
            try:
                go[1]()
            except Exception as e:
                print(f"[下一步] {e}")
    if go:
        BigButton(row, "▶ " + go[0], do_go, height=M.px(46), size=17, color=GO, fg=INK).pack(fill=tk.X)
        BigButton(row, later, close, height=M.px(38), size=14, color=LATER, fg=INK2).pack(
            fill=tk.X, pady=(M.px(8), 0))
    else:
        BigButton(row, "知道了", close, height=M.px(42), size=16, color=GO, fg=INK).pack(fill=tk.X)
    tw.bind("<Escape>", lambda e: close())

    # 放在主程式左邊(不蓋住主程式的步驟卡)；左邊放不下就疊在主程式中間
    tw.update_idletasks()
    W, H = max(tw.winfo_reqwidth(), M.px(600)), tw.winfo_reqheight()
    try:
        rx, ry = root.winfo_rootx(), root.winfo_rooty()
        x = rx - W - M.px(12)
        if x < 0:
            x = rx + max(0, (root.winfo_width() - W) // 2)
        y = max(0, ry + M.px(60))
        y = min(y, max(0, tw.winfo_screenheight() - H - M.px(60)))
    except tk.TclError:
        x, y = 100, 100
    tw.geometry(f"{W}x{H}+{x}+{y}")
    tw.deiconify()
    try:
        from start_card import open_dialogs, raise_now
        dlgs = open_dialogs(root, [tw])
    except Exception:
        dlgs, raise_now = [], None
    try:
        tw.lift()
        if dlgs:
            # 12-24 使用者：已經開著的對話框(例：「載入成功」)不要被小卡蓋住、也別搶走它的焦點
            for d in dlgs:
                raise_now(d)
        else:
            tw.focus_force()
    except tk.TclError:
        pass
    tw._pos = (x, y, W, H)
    tw._shown = time.time()
    _follow_foreground(tw)
    return tw


def _follow_foreground(tw):
    """12-09 使用者：去點 LINE 卻被擋著；12-11 又說點別的程式還是被擋
    (以前主程式在前面就設「最上層」、切走再靠計時取消 → 主程式在忙時計時停住，就一直卡在最上面)。
    → 完全不設最上層：點別的程式 Windows 自己會蓋過去；主程式在前面時才把它放回主程式上面"""
    try:
        from start_card import keep_above_main
    except Exception:
        return
    keep_above_main(tw.master, lambda: [tw])
