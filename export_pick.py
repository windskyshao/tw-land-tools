"""第 10 步「更新匯出」「拿回來」：複製之前先列出要複製哪些檔案，讓使用者勾選、判斷(12-18 使用者)。
依資料夾分組；每個檔案寫「新檔」或「比較新」(兩邊的修改時間)、大小；可以全選/全不選、整個資料夾勾掉。
confirm(...) 回勾選的相對路徑清單；取消回 None"""
import os
import time
import tkinter as tk

import deal_ui as ui

FAM = "Microsoft JhengHei"
INK = "#0F172A"
INK2 = "#334155"
NEW_C = "#1B7F3B"
NEWER_C = "#B45309"


def _t(ts):
    return time.strftime("%m-%d %H:%M", time.localtime(ts)) if ts else ""


def _size(n):
    if n >= 1024 * 1024:
        return f"{n / 1024 / 1024:.1f} MB"
    return f"{max(1, n // 1024)} KB"


def groups(items):
    """依最上層資料夾分組，保持原本順序：[(資料夾名, [項目…])]；根目錄的檔案叫「(案件資料夾)」"""
    out, idx = [], {}
    for it in items:
        parts = it["rel"].replace("/", "\\").split("\\")
        top = parts[0] if len(parts) > 1 else "(案件資料夾)"
        if top not in idx:
            idx[top] = len(out)
            out.append((top, []))
        out[idx[top]][1].append(it)
    return out


def describe(it, way):
    """一個檔案的說明：新檔／比較新(這邊幾點、那邊幾點)"""
    here, there = ("這邊", "匯出那邊") if way == "push" else ("匯出那邊", "這邊")
    if it["kind"] == "新檔":
        return f"新檔（{there}沒有）　{_t(it['src_t'])}"
    return f"比較新：{here} {_t(it['src_t'])}，{there} {_t(it['dst_t'])}"


def confirm(parent, way, items, exname=""):
    """列出要複製的檔案讓使用者勾。way＝push(送到匯出的資料夾)/pull(拿回來)"""
    top = tk.Toplevel(parent)
    verb = "送到匯出的資料夾" if way == "push" else "從匯出的資料夾拿回來"
    ico = "📤" if way == "push" else "📥"
    top.title(f"{ico} 要{verb}的檔案")
    top.configure(bg=ui.BG)
    top.transient(parent)
    res = {"rels": None}
    head = tk.Frame(top, bg=ui.BG, padx=16, pady=10)
    head.pack(fill=tk.X)
    tk.Label(head, text=f"{ico} 這些檔案要{verb}（共 {len(items)} 個）", font=(FAM, 17, "bold"), fg=INK,
             bg=ui.BG).pack(anchor="w")
    tk.Label(head, text=(f"匯出的資料夾：{exname}\n" if exname else "") +
             "勾掉的這次不複製（下次還會再列出來）；只會補新檔、換成比較新的，不會刪檔",
             font=(FAM, 12), fg=INK2, bg=ui.BG, justify="left").pack(anchor="w", pady=(2, 0))
    tools = tk.Frame(head, bg=ui.BG)
    tools.pack(anchor="w", pady=(6, 0))

    foot = tk.Frame(top, bg=ui.BG, padx=16, pady=10)
    foot.pack(fill=tk.X, side=tk.BOTTOM)
    body, canvas = ui.scroll_body(top)
    vars_ = []                                     # (項目, BooleanVar)
    group_vars = []

    def count():
        n = sum(1 for _it, v in vars_ if v.get())
        cnt.configure(text=f"已勾 {n}／{len(vars_)} 個")
        return n

    for gname, gitems in groups(items):
        gf = tk.Frame(body, bg="white", highlightthickness=1, highlightbackground="#CBD5E1", padx=10, pady=6)
        gf.pack(fill=tk.X, pady=(0, 8))
        gv = tk.BooleanVar(master=top, value=True)
        hrow = tk.Frame(gf, bg="white")
        hrow.pack(fill=tk.X)
        ui.big_check(hrow, gv).pack(side=tk.LEFT)
        tk.Label(hrow, text=f"📁 {gname}（{len(gitems)} 個）", font=(FAM, 14, "bold"), fg=INK, bg="white").pack(
            side=tk.LEFT, padx=(6, 0))
        mine = []
        for it in gitems:
            v = tk.BooleanVar(master=top, value=True)
            row = tk.Frame(gf, bg="white")
            row.pack(fill=tk.X, padx=(28, 0), pady=1)
            ui.big_check(row, v).pack(side=tk.LEFT)
            name = it["rel"].replace("/", "\\").split("\\", 1)[-1] if gname != "(案件資料夾)" else it["rel"]
            tk.Label(row, text=name, font=(FAM, 12, "bold"), fg=INK, bg="white", anchor="w").pack(side=tk.LEFT, padx=(6, 10))
            tk.Label(row, text=describe(it, way), font=(FAM, 11), fg=NEW_C if it["kind"] == "新檔" else NEWER_C,
                     bg="white").pack(side=tk.LEFT)
            tk.Label(row, text=_size(it["size"]), font=(FAM, 11), fg=INK2, bg="white").pack(side=tk.RIGHT)
            v.trace_add("write", lambda *_: count())
            vars_.append((it, v))
            mine.append(v)

        def toggle_group(*_, gv=gv, mine=mine):
            for v in mine:
                if v.get() != gv.get():
                    v.set(gv.get())
        gv.trace_add("write", toggle_group)
        group_vars.append(gv)

    def set_all(on):
        for gv in group_vars:
            gv.set(on)
        for _it, v in vars_:
            v.set(on)
    ui.button(tools, "全選", lambda: set_all(True), "ghost").pack(side=tk.LEFT, padx=(0, 8))
    ui.button(tools, "全不選", lambda: set_all(False), "ghost").pack(side=tk.LEFT, padx=(0, 12))
    cnt = tk.Label(tools, text="", font=(FAM, 13, "bold"), fg=INK, bg=ui.BG)
    cnt.pack(side=tk.LEFT)

    def ok():
        picked = [it["rel"] for it, v in vars_ if v.get()]
        res["rels"] = picked
        top.destroy()

    ok_btn = ui.button(foot, f"{ico} {'送過去' if way == 'push' else '拿回來'}勾選的檔案", ok, "primary")
    ok_btn.pack(side=tk.RIGHT)
    ui.button(foot, "取消", top.destroy, "ghost").pack(side=tk.RIGHT, padx=(0, 8))
    top.bind("<Escape>", lambda e: top.destroy())
    count()
    sw, sh = parent.winfo_screenwidth(), parent.winfo_screenheight()
    W, H = min(sw - 80, 1000), min(sh - 120, 760)
    top.geometry(f"{W}x{H}+{max(0, (sw - W) // 2)}+{max(0, (sh - H) // 2 - 20)}")
    top._confirm = ok                                # 測試用
    top._vars = vars_
    top.grab_set()
    top.wait_window()
    return res["rels"]
