"""credential_helper.py — 統一帳密管理（Windows Credential Manager）

透過 keyring 套件把帳密存進 Windows 認證管理員。帳密綁 Windows 使用者帳號 + 機器，
換電腦或別人拿到 exe 都讀不到。

主要 API：
    get_or_prompt_credentials(service, label) — 取得帳密（若無則跳對話框讓使用者輸入並儲存）
    get_credentials(service)                  — 純讀取，無資料回傳 None
    save_credentials(service, user, pwd)      — 儲存
    delete_credentials(service)               — 刪除
"""
import json
import keyring
try:
    import os as _os, sys as _sys
    _sys.path.insert(0, _os.path.dirname(_os.path.abspath(__file__)))
    import tk_textmenu as _tkm
    _tkm.auto()          # 輸入框/文字區右鍵：剪下、複製、貼上、全選
except Exception:
    pass

SERVICE_PREFIX = "DiziDataQuery_"


def _full_service(service):
    return SERVICE_PREFIX + service


def get_credentials(service):
    """取得 (username, password)；無資料時回傳 (None, None)。"""
    try:
        data = keyring.get_password(_full_service(service), "credentials")
        if data:
            d = json.loads(data)
            return d.get("username"), d.get("password")
    except Exception as e:
        print(f"[credential_helper] 讀取 {service} 失敗：{e}", flush=True)
    return None, None


def save_credentials(service, username, password):
    """儲存帳密；回傳是否成功。"""
    try:
        data = json.dumps({"username": username, "password": password})
        keyring.set_password(_full_service(service), "credentials", data)
        return True
    except Exception as e:
        print(f"[credential_helper] 儲存 {service} 失敗：{e}", flush=True)
        return False


def delete_credentials(service):
    """刪除帳密（用於測試或重新設定）。"""
    try:
        keyring.delete_password(_full_service(service), "credentials")
        return True
    except Exception:
        return False


def prompt_credentials(label, default_username="", default_password=""):
    """跳出 tkinter 對話框讓使用者輸入帳密，回傳 (username, password) 或 None（取消）。

    說明：default_username 會自動填入帳號欄；default_password 為了資安**不**預填，
    每次修改都需重新輸入密碼。
    """
    import tkinter as tk
    from tkinter import messagebox

    root = tk.Tk()
    root.withdraw()

    dlg = tk.Toplevel(root)
    dlg.title(f"設定帳密 — {label}")
    dlg.geometry("540x260")
    dlg.update_idletasks()
    x = (dlg.winfo_screenwidth() - 540) // 2
    y = (dlg.winfo_screenheight() - 260) // 2
    dlg.geometry(f"+{x}+{y}")

    tk.Label(dlg, text=f"請輸入「{label}」的帳號與密碼",
             font=("Microsoft JhengHei", 12, "bold"),
             padx=15, pady=10).pack(anchor='w')
    tk.Label(dlg, text="會用 Windows 認證管理員加密儲存（綁此電腦的 Windows 帳號）",
             font=("Microsoft JhengHei", 9), fg='#666',
             padx=15).pack(anchor='w')

    form = tk.Frame(dlg)
    form.pack(fill=tk.X, padx=20, pady=10)

    tk.Label(form, text="帳號：", font=("Microsoft JhengHei", 11)).grid(row=0, column=0, sticky='w', pady=4)
    user_entry = tk.Entry(form, font=("Microsoft JhengHei", 11), width=35)
    user_entry.grid(row=0, column=1, padx=5)
    # 🔥 明確 insert 預設值，比 StringVar 在某些情況下更穩定
    if default_username:
        user_entry.insert(0, default_username)

    tk.Label(form, text="密碼：", font=("Microsoft JhengHei", 11)).grid(row=1, column=0, sticky='w', pady=4)
    pwd_entry = tk.Entry(form, font=("Microsoft JhengHei", 11), width=35, show='*')
    pwd_entry.grid(row=1, column=1, padx=5)
    # 🔥 密碼不預填（資安考量，每次修改都要重新輸入）

    result = [None]

    def on_ok():
        # 🔥 直接從 Entry 讀（保險），避免 StringVar 在貼上+編輯+焦點切換時偶發失同步
        u = user_entry.get().strip()
        p = pwd_entry.get()  # 密碼不 strip，使用者真的可能用空白當密碼字元
        empty = []
        if not u:
            empty.append("帳號")
        if not p:
            empty.append("密碼")
        if empty:
            messagebox.showwarning("提示", f"{'、'.join(empty)} 不能空白", parent=dlg)
            return
        result[0] = (u, p)
        dlg.destroy()

    def on_cancel():
        dlg.destroy()

    btn_frame = tk.Frame(dlg)
    btn_frame.pack(pady=12)
    tk.Button(btn_frame, text="儲存", font=("Microsoft JhengHei", 11),
              bg='#4CAF50', fg='white', width=10, command=on_ok).pack(side=tk.LEFT, padx=5)
    tk.Button(btn_frame, text="取消", font=("Microsoft JhengHei", 11),
              width=10, command=on_cancel).pack(side=tk.LEFT, padx=5)

    user_entry.focus_set()
    # 🔥 Enter 在帳號欄跳到密碼欄；在密碼欄送出（標準表單行為）
    user_entry.bind('<Return>', lambda e: pwd_entry.focus_set())
    pwd_entry.bind('<Return>', lambda e: on_ok())
    dlg.bind('<Escape>', lambda e: on_cancel())
    dlg.transient()
    try:
        dlg.grab_set()
    except Exception:
        pass
    root.wait_window(dlg)
    root.destroy()

    return result[0]


def get_or_prompt_credentials(service, label):
    """主介面：取得帳密；若無則跳對話框讓使用者輸入並儲存。回傳 (username, password) 或 (None, None)。"""
    user, pwd = get_credentials(service)
    if user and pwd:
        return user, pwd

    prompted = prompt_credentials(label)
    if prompted:
        save_credentials(service, prompted[0], prompted[1])
        return prompted
    return None, None


# 已知的服務清單（service_key, 顯示名稱）
# hinet 的自然人憑證另外用 _cert 後綴，username 欄存身分證號、password 欄存憑證 PIN
# 註：「全國地政電子謄本」(hinet.py) 與「電傳資訊系統(光特)」(qpt_hinet.py) 共用同一組
#     HiNet 帳密與自然人憑證，故合併成一筆 hinet / hinet_cert 管理（qpt_hinet 已改讀 hinet）。
KNOWN_SERVICES = [
    ("V523_KH", "V523 高雄市"),
    ("V523_PT", "V523 屏東縣"),
    ("104woo", "104實價網"),
    ("hinet", "全國地政電子謄本／全功能查詢"),
    ("hinet_cert", "↳ 自然人憑證（上列帳號共用）"),
    ("fulllife", "富住通（公司系統：重要設施）"),   # 2026-11-27 台灣地圖網重要設施掛了 → 改抓公司富住通
    ("591", "591房屋交易（📤 刊登到 591）"),   # 2026-12-01 案件「刊登到 591」代填用
]

# 只給富住通同事看的項目(2026-11-30 使用者:要是富住通通訊錄名單裡的人才看得到)。
# 判斷交給阿生地圖 /api/auth/company(登入的 Google 帳號 → 公司員工名冊比對，跟通訊錄下載同一套)。
STAFF_ONLY_SERVICES = {"fulllife"}
_STAFF_CACHE_DAYS = 7      # 連不上阿生地圖時，7 天內確認過是同事的照樣顯示


def is_fzt_staff(timeout=8):
    """True＝阿生地圖確認目前登入的人是富住通同事(名冊有他)。
    沒登入阿生地圖、不在名冊、被停用 → False。連不上 → 用 7 天內上次「是同事」的確認，沒有就 False。"""
    import time
    try:
        from config_manager import load_config, save_config
    except Exception:
        load_config = save_config = None
    cfg = {}
    try:
        cfg = (load_config() if load_config else {}) or {}
    except Exception:
        cfg = {}
    try:
        import landmap_login
        tok = landmap_login.token()
        if not tok:
            return False
        j = landmap_login._req("/api/auth/company", tok, timeout=timeout) or {}
    except Exception:
        j = None
    if not j or (j.get("status") not in ("OK", "LOGIN_REQUIRED")):   # 連不上 / 主機錯誤
        try:
            return time.time() - float(cfg.get("fzt_staff_ok_at") or 0) < _STAFF_CACHE_DAYS * 86400
        except Exception:
            return False
    ok = bool(j.get("ok"))
    try:
        if save_config and (ok or cfg.get("fzt_staff_ok_at")):
            cfg["fzt_staff_ok_at"] = time.time() if ok else 0
            save_config(cfg, show_message=False)
    except Exception:
        pass
    return ok


def visible_services(staff, has_saved=lambda svc: False):
    """帳密管理要列出的項目。同事限定的項目只給同事看；不是同事但這台已存過帳密的照樣列出(才清得掉)。"""
    return [(s, l) for s, l in KNOWN_SERVICES
            if s not in STAFF_ONLY_SERVICES or staff or has_saved(s)]


def open_credential_manager(parent=None):
    """開啟帳密管理對話框：列出所有服務，可設定/修改/清除"""
    import tkinter as tk
    from tkinter import messagebox

    if parent is None:
        root = tk.Tk()
        root.withdraw()
        dlg = tk.Toplevel(root)
        owns_root = True
    else:
        root = parent
        dlg = tk.Toplevel(parent)
        owns_root = False

    dlg.title("帳密管理")
    _W, _H = 860, 680                      # 12-04 上面多了「阿生地圖帳號(Google 登入)」一列
    dlg.geometry(f"{_W}x{_H}")
    dlg.update_idletasks()
    x = (dlg.winfo_screenwidth() - _W) // 2
    y = (dlg.winfo_screenheight() - _H) // 2
    try:                                   # 整個放進工作列以上
        import deal_ui as _dui
        _W, _H, x, y = _dui.fit_in_work_area(dlg, _W, _H, x, y)
    except Exception:
        pass
    dlg.geometry(f"{_W}x{_H}+{x}+{y}")

    tk.Label(dlg, text="帳密管理（Windows 認證管理員）",
             font=("Microsoft JhengHei", 13, "bold"),
             pady=8).pack()
    tk.Label(dlg, text="所有帳密以加密方式儲存於 Windows 認證管理員，僅此電腦此使用者可讀取",
             font=("Microsoft JhengHei", 9), fg='#666').pack()

    list_frame = tk.Frame(dlg)
    list_frame.pack(fill=tk.BOTH, expand=True, padx=15, pady=10)

    # 每一行的 widget 用 dict 儲存，方便 refresh
    rows = {}
    extra = []            # 表頭、未登入提示這些不屬於某一列的 widget
    # 12-04 不提供「看密碼」：查過這台筆電沒有 Windows PIN/指紋、開機免密碼，沒辦法確認坐在電腦前的是本人；
    #       密碼維持原本的設計「永遠不顯示」(修改時也不預填)，忘了就重設

    def _mask_for_display(svc, user):
        """個資遮蔽：自然人憑證（身分證號）等敏感欄位顯示時遮蔽中間段
        例：A123456789 → A12*****89
        """
        if not user:
            return user
        if svc.endswith("_cert") and len(user) >= 5:
            return user[:3] + "*" * (len(user) - 5) + user[-2:]
        return user

    def refresh_row(svc, label, row_idx):
        # 移除舊 widget
        if svc in rows:
            for w in rows[svc]:
                w.destroy()
        widgets = []

        u, _ = get_credentials(svc)
        status = _mask_for_display(svc, u) if u else "（未設定）"
        status_color = '#000' if u else '#999'

        lbl1 = tk.Label(list_frame, text=label, font=("Microsoft JhengHei", 11),
                        anchor='w', width=30)
        lbl1.grid(row=row_idx, column=0, sticky='w', pady=4)
        widgets.append(lbl1)

        lbl2 = tk.Label(list_frame, text=status, font=("Microsoft JhengHei", 11),
                        anchor='w', width=18, fg=status_color)
        lbl2.grid(row=row_idx, column=1, sticky='w', pady=4, padx=10)
        widgets.append(lbl2)

        def on_edit():
            u_now, p_now = get_credentials(svc)
            new = prompt_credentials(label,
                                     default_username=u_now or "",
                                     default_password=p_now or "")
            if new:
                save_credentials(svc, new[0], new[1])
                refresh_row(svc, label, row_idx)

        def on_delete():
            if messagebox.askyesno("確認", f"確定要清除「{label}」的帳密嗎？", parent=dlg):
                delete_credentials(svc)
                refresh_row(svc, label, row_idx)

        edit_btn = tk.Button(list_frame,
                             text="設定" if not u else "修改",
                             command=on_edit,
                             font=("Microsoft JhengHei", 10),
                             bg='#2196F3', fg='white', width=8)
        edit_btn.grid(row=row_idx, column=2, padx=4, pady=4)
        widgets.append(edit_btn)

        if u:
            del_btn = tk.Button(list_frame, text="清除",
                                command=on_delete,
                                font=("Microsoft JhengHei", 10),
                                bg='#F44336', fg='white', width=8)
            del_btn.grid(row=row_idx, column=3, padx=4, pady=4)
            widgets.append(del_btn)

        rows[svc] = widgets

    def _saved(s):
        try:
            return bool(get_credentials(s)[0])
        except Exception:
            return False

    import threading
    state = {"shown": [], "pending": [], "gen": 0}

    def _clear_list():
        for ws in list(rows.values()):
            for w in ws:
                try:
                    w.destroy()
                except Exception:
                    pass
        rows.clear()
        for w in extra:
            try:
                w.destroy()
            except Exception:
                pass
        extra.clear()

    def _build_list():
        """列出帳密(帳號名稱；密碼不顯示)。同事限定的那列背景確認後補上"""
        _clear_list()
        state["gen"] += 1
        for col, t in ((0, "服務"), (1, "目前帳號")):
            w = tk.Label(list_frame, text=t, font=("Microsoft JhengHei", 10, "bold"), anchor='w')
            w.grid(row=0, column=col, sticky='w', pady=(0, 6), padx=10 if col == 1 else 0)
            extra.append(w)
        # 同事限定的項目(富住通)先不列；背景向阿生地圖確認是同事後再補上，不讓視窗卡著等網路
        shown = visible_services(False, _saved)
        state["shown"] = shown
        state["pending"] = [x for x in KNOWN_SERVICES if x not in shown]
        for i, (svc, label) in enumerate(shown, start=1):
            refresh_row(svc, label, i)
        if state["pending"]:
            gen = state["gen"]

            def _add_staff_rows():
                try:
                    if not dlg.winfo_exists() or gen != state["gen"]:
                        return
                except Exception:
                    return
                for j, (svc, label) in enumerate(state["pending"], start=len(state["shown"]) + 1):
                    refresh_row(svc, label, j)

            def _check():
                if is_fzt_staff():
                    try:
                        dlg.after(0, _add_staff_rows)
                    except Exception:
                        pass
            threading.Thread(target=_check, daemon=True).start()

    # ── 12-04 阿生地圖帳號(Google 登入)：按了自動開瀏覽器到 Google 登入，這裡不存 Google 帳號密碼 ──
    G_BG = "#FFF8E1"
    g = tk.Frame(dlg, bg=G_BG, highlightbackground="#F0B47A", highlightthickness=1)
    g.pack(fill=tk.X, padx=15, pady=(8, 0), before=list_frame)
    g_btn = tk.Button(g, text="", font=("Microsoft JhengHei", 11, "bold"), relief="groove", cursor="hand2",
                      width=12)
    g_btn.pack(side=tk.RIGHT, padx=10, pady=6)          # 先放按鈕，名字太長也不會把按鈕擠扁
    g_lbl = tk.Label(g, text="", font=("Microsoft JhengHei", 12, "bold"), bg=G_BG, anchor="w", justify="left")
    g_lbl.pack(side=tk.LEFT, padx=10, pady=8, fill=tk.X, expand=True)
    tk.Label(dlg, text="登入後：通訊錄自動更新、看得到同事限定的項目（富住通）、行銷簡報可放你的電子名片。\n"
                       "按了會開瀏覽器到 Google 網頁登入，程式不會存你的 Google 密碼；登入一次就會記住。",
             font=("Microsoft JhengHei", 10), fg="#3A3A3C", justify="left", anchor="w"
             ).pack(fill=tk.X, padx=17, pady=(2, 0), before=list_frame)

    def _acct():
        try:
            import landmap_login
            return landmap_login.account()
        except Exception:
            return None

    def _g_refresh():
        try:
            a = _acct()
            if a:
                g_lbl.config(text=f"阿生地圖帳號（Google 登入）：👤 {a.get('name', '')}\n{a.get('email', '')}",
                             fg="#1B5E20")
                g_btn.config(text="登出", bg="#E0E0E0", fg="#1C1917", command=_g_logout)
            else:
                g_lbl.config(text="阿生地圖帳號（Google 登入）：未登入", fg="#7A3E00")
                g_btn.config(text="🔑 Google 登入", bg="#F28C28", fg="white", command=_g_login)
        except Exception:
            pass

    def _g_login():
        try:
            import landmap_login
        except Exception as e:
            messagebox.showerror("Google 登入", f"無法登入：{e}", parent=dlg)
            return

        def _done(acc):
            _g_refresh()
            if acc:
                _build_list()                  # 登入了 → 重排(同事限定的那列背景確認後補上)
        landmap_login.login(dlg, _done)

    def _g_logout():
        a = _acct() or {}
        if not messagebox.askyesno("登出", f"目前登入：{a.get('name', '')}（{a.get('email', '')}）\n\n要登出嗎？\n"
                                           "登出後通訊錄不會自動更新，富住通那一列也會先藏起來。", parent=dlg):
            return
        try:
            import landmap_login
            landmap_login.logout()
        except Exception:
            pass
        _g_refresh()
        _build_list()

    _g_refresh()
    _build_list()

    tk.Button(dlg, text="關閉", font=("Microsoft JhengHei", 11),
              width=10, command=dlg.destroy).pack(pady=10)

    if parent:
        dlg.transient(parent)
    try:
        dlg.grab_set()
    except Exception:
        pass  # 另一個視窗已 grab 時不致命，跳過
    dlg.wait_window()
    if owns_root:
        root.destroy()
