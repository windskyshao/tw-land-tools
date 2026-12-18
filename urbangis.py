import sys
import os

# 🔥 打包環境修正：將 _internal 加入 sys.path
if getattr(sys, 'frozen', False):
    # 如果是從打包的 EXE 執行
    internal_dir = os.path.dirname(os.path.abspath(__file__))
    if internal_dir not in sys.path:
        sys.path.insert(0, internal_dir)
elif '__file__' in globals():
    # 開發環境
    script_dir = os.path.dirname(os.path.abspath(__file__))
    if script_dir not in sys.path:
        sys.path.insert(0, script_dir)


import os
os.system('cls')
print("歡迎使用【高雄市都市計畫】自動化小程式，模組載入中...", flush=True)
import json
import time
import re
import ctypes
import keyboard  # 用於系統級鍵盤事件
from PIL import Image
from fpdf import FPDF
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.support.ui import WebDriverWait, Select
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException, StaleElementReferenceException, NoSuchElementException
import sys
from webdriver_helper import create_chrome_driver, verify_and_fix_chrome_window, apply_page_zoom


# 🔥 自訂例外：用於從 step 3/4 早跳出（道路用地不需要點擊+擷取建蔽容積）
class _SkipUrbanPlanQuery(Exception):
    """道路用地時，跳過點擊紅框與都市計畫圖資擷取，直接到截圖步驟"""
    pass

# 🔥 基準目錄設定（data.json 和工作資料夾的位置）
from base_dir_helper import BASE_DIR, get_data_json_path, get_work_folder


# ===== 12-18 地段罕見字比對＋背景不問人＋連續空白自動停 =====
# hinet.py、qpt_hinet.py、kaohsiung_tax.py、urbangis.py、nlma.py 五支放同一段，改一支要五支一起改
# （tests/test_rare_section_1218.py 會檢查五支一模一樣）。照阿生地圖 12-18 epaper 的改法(landmap 8ae6976/66a4fde)。
# 起因：廍後段某筆，政府選單把「廍」吞掉顯示成「後段」→比對不到→停下來問地段，背景執行一直讀到空白→無限重複，紀錄檔寫到 36GB。
#   ① 全台 212 段含 57 種 Big5 沒有的字，政府選單可能顯示成 造字(PUA)/問號/方框/整個吃掉/換成標準字(脚→腳)→都要認；
#      唯一命中才選，撞名寧可不選。
#   ② 背景執行(LAND_HEADLESS=1：網頁版案件附件、桌面版連續模式不顯示瀏覽器)沒人能選 → 印「FAIL:」直接停，不問。
#      桌面版平常是用管線把使用者打的字送進來(沒有終端機)，所以「有沒有終端機」不能拿來判斷背景。
#   ③ 總保險：沒有終端機時，連續 20 次「一下就回來的空白/沒有輸入」= 沒人在回答、卡在詢問迴圈 → 自動停。
#      網頁版/連續模式要停 12 秒以上才送答案、人打字也不會一秒內連按 20 次，回答順序不受影響。
_RARE_SEC_CHARS = set("廍磘舘槺売裡壠脚塩犂厦磱拕坔礱")
_SEC_VARIANT = {"脚": "腳", "犂": "犁", "舘": "館", "塩": "鹽", "坂": "阪", "菓": "果", "双": "雙", "猪": "豬", "笋": "筍",
                "壠": "壟", "厦": "廈", "厨": "廚", "躭": "耽", "坟": "墳", "売": "賣", "脇": "脅", "尫": "尪", "葱": "蔥",
                "鷄": "雞", "叁": "參", "蔴": "麻", "垻": "壩", "宝": "寶", "峯": "峰", "鐤": "鼎", "羗": "羌", "响": "響",
                "堺": "界", "胆": "膽"}
_SEC_WILD_CLS = "[-?？□◇◆�〓\ue000-\uf8ff\U000f0000-\U0010fffd]"   # 選單那邊的佔位字：問號/方框/造字(PUA)


def _sec_wild(c):
    o = ord(c)
    return 0xE000 <= o <= 0xF8FF or 0xF0000 <= o <= 0x10FFFD or c in "□◇◆�?？〓"


def _sec_nonbig5(c):
    if c in _RARE_SEC_CHARS:
        return True
    try:
        c.encode("cp950")
        return False
    except Exception:
        return True


def _sec_canon(s):
    return "".join(_SEC_VARIANT.get(c, c) for c in (s or "").strip())


def _sec_rare_match(target, texts):
    """地段名罕見字比對。target=要找的段名(data.json 的正確字)，texts=政府選單上的字。
    Big5 沒有的字可對到 造字/問號/方框 或「被吃掉」；其他字也允許選單那邊是造字/問號；脚↔腳 這類異體先統一。
    只有唯一命中才回 index，否則 None(寧可不選)。"""
    import re as _re
    t = _sec_canon(target)
    if not t:
        return None
    pat = ""
    for c in (target or "").strip():   # 依原字判斷：原字不在 Big5(即使有標準寫法)就可能被吃掉
        if _sec_wild(c):               # 要找的段名本身就是造字/問號 → 任何一個字都可以
            pat += "."
            continue
        alt = _re.escape(_SEC_VARIANT.get(c, c))
        pat += ("(?:%s|%s)?" if _sec_nonbig5(c) else "(?:%s|%s)") % (alt, _SEC_WILD_CLS)
    rx = _re.compile(pat)
    canon = [_sec_canon(o) for o in texts]
    hits = [i for i, o in enumerate(canon) if o and rx.fullmatch(o)]
    exact = [i for i in hits if canon[i] == t]
    if len(exact) == 1:
        return exact[0]
    if len(hits) == 1:
        return hits[0]
    same_len = [i for i in hits if len(canon[i]) == len(t)]   # 造字/問號佔位(長度不變)優先於「字被吃掉」(茄苳脚段 vs 茄苳段)
    return same_len[0] if len(same_len) == 1 else None


def _sec_headless():
    import os as _os
    return _os.environ.get("LAND_HEADLESS") == "1"


def _sec_no_pick(section):
    """地段比對不到、要請人手選之前先問這個：背景執行(沒人能選)→印 FAIL: 後回 True(呼叫端直接放棄這筆，不准問)。"""
    if not _sec_headless():
        return False
    print("FAIL: 地段『%s』在政府選單裡找不到（可能是罕見字），背景執行沒人能手選，這筆已停止" % section, flush=True)
    return True


def _ask_section_index(section):
    """請人輸入地段編號(回傳打的數字)。背景執行或沒有輸入(EOF)→報錯結束，絕不無限迴圈。"""
    if _sec_no_pick(section):
        raise RuntimeError("背景執行無法手選地段『%s』" % section)
    try:
        return int(input())
    except EOFError:
        raise RuntimeError("地段『%s』需要手選，但沒有人輸入，已停止" % section)


def _sec_input_guard(blank, t0):
    """總保險計數：『一下就回來(1 秒內)的空白或沒有輸入』連續 20 次 → 停。有人回答(非空白或等很久)就歸零。"""
    import time as _t
    if blank and _t.monotonic() - t0 < 1.0:
        _sec_input_guard.n += 1
    else:
        _sec_input_guard.n = 0
    if _sec_input_guard.n >= 20:
        print("FAIL: 程式一直在等人輸入但沒有人回答（連續 20 次空白），已自動停止", flush=True)
        if _sec_input_guard.tripped:   # 第一次的 SystemExit 被某個 except 吃掉又回來問 → 直接結束程式
            import os as _os
            _os._exit(3)
        _sec_input_guard.tripped = True
        raise SystemExit(3)


_sec_input_guard.n = 0
_sec_input_guard.tripped = False


def _sec_guarded_input(read):
    """包住原本的 input：有終端機(手動在命令列跑)照舊；沒有時(管線/背景)讀完交給總保險計數。
    EOFError 照原樣丟出(有些地方靠它走預設值)，只是也要算一次。"""
    import sys as _sys
    import time as _t
    try:
        tty = bool(_sys.stdin) and _sys.stdin.isatty()
    except Exception:
        tty = False
    if tty:
        return read()
    t0 = _t.monotonic()
    try:
        v = read()
    except EOFError:
        _sec_input_guard(True, t0)
        raise
    _sec_input_guard(not str(v).strip(), t0)
    return v
# ===== 12-18 地段罕見字比對 結束 =====


import builtins as _builtins
_orig_input = _builtins.input
def _guarded_input(prompt=''):   # ★12-18 總保險：沒終端機時連續空白自動停(見上面說明)
    return _sec_guarded_input(lambda: _orig_input(prompt))
_builtins.input = _guarded_input

# 🔥 自動偵測 DPI 縮放比例
def get_dpi_scale():
    """偵測系統 DPI 縮放比例"""
    try:
        hdc = ctypes.windll.user32.GetDC(0)
        dpi = ctypes.windll.gdi32.GetDeviceCaps(hdc, 88)  # LOGPIXELSX
        ctypes.windll.user32.ReleaseDC(0, hdc)
        dpi_scale = dpi / 96.0  # 96 DPI = 100%
        return dpi_scale
    except Exception as e:
        print(f"[WARNING] 無法偵測 DPI，使用預設值 1.0: {e}")
        return 1.0

# 🔥 視窗大小設定：從 main.py 生成的設定檔讀取，自動填滿剩餘空間
urbangis_window_width = 1024
urbangis_window_height = 1024
urbangis_window_x = 0
urbangis_window_y = 0

try:
    config_path = os.path.join(BASE_DIR, 'window_config.json')
    if os.path.exists(config_path):
        with open(config_path, 'r', encoding='utf-8') as f:
            window_config = json.load(f)

        # 取得工作區域和 main 視窗資訊
        work_area = window_config.get('work_area', {})
        main_window = window_config.get('main_window', {})

        if work_area and main_window:
            # 🔥 取得 DPI 縮放比例（優先使用配置檔，否則自動偵測）
            dpi_scale = window_config.get('dpi_scale')
            if dpi_scale is None:
                dpi_scale = get_dpi_scale()

            # 取得主程式視窗資訊
            main_x = main_window.get('x', 1280)
            main_y = main_window.get('y', 0)
            main_w = main_window.get('width', 640)
            main_h = main_window.get('height', 1020)

            # 根據主程式位置，智能計算 Chrome 視窗的位置和大小
            work_left = work_area.get('left', 0)
            work_top = work_area.get('top', 0)
            work_right = work_area.get('right', 1920)
            work_bottom = work_area.get('bottom', 1080)

            # 計算 Chrome 視窗大小：固定佔螢幕 2/3 寬度
            screen_width_physical = work_right - work_left
            chrome_width = (screen_width_physical * 2) // 3

            # 判斷主程式在螢幕的哪一側，決定 Chrome 位置
            main_window_center_x = main_x + main_w / 2
            screen_center_x = (work_left + work_right) / 2

            if main_window_center_x > screen_center_x:
                # 主程式在右側，Chrome 放左側
                chrome_x = work_left
            else:
                # 主程式在左側，Chrome 放右側
                chrome_x = work_right - chrome_width

            # 高度配合主程式高度（與主程式同高）
            chrome_y = main_y
            chrome_height = main_h

            # 確保視窗大小合理
            if chrome_width < 800:
                chrome_width = 800
            if chrome_height < 600:
                chrome_height = 600

            # 轉換為 Chrome 的邏輯像素（Selenium 使用邏輯像素）
            chrome_width_logical = int(chrome_width / dpi_scale)
            chrome_x_logical = int(chrome_x / dpi_scale)
            chrome_y_logical = int(chrome_y / dpi_scale)

            # 🔥 Chrome 視窗高度需要加上標題欄高度（約 32px 邏輯像素）
            # 這樣整個視窗（包含標題欄）才會和主程式一樣高
            CHROME_TITLEBAR_HEIGHT = 32
            chrome_height_logical = int(chrome_height / dpi_scale) + CHROME_TITLEBAR_HEIGHT

            urbangis_window_width = chrome_width_logical
            urbangis_window_height = chrome_height_logical
            urbangis_window_x = chrome_x_logical
            urbangis_window_y = chrome_y_logical
        else:
            # 舊版設定檔
            pass
    else:
        # 設定檔不存在
        pass
except Exception as e:
    print(f"[WARNING] 讀取視窗設定失敗: {e}，使用預設值")

# 讀取 JSON 數據
with open(get_data_json_path(), 'r', encoding='utf-8') as f:
    data_list = json.load(f)

if not data_list:
    print("data.json 是空的，請檢查資料。", flush=True)
    exit()

# 取得第一組資料，建立基礎目錄結構
first_entry = data_list[0]

# 🔥 檢查是否為高雄市，只有高雄市才能執行高雄都市計畫
city = first_entry.get('city', '')
if city != '高雄市':
    print(f"\033[96m目前查詢是「{city}」，非【高雄市】！\033[0m", flush=True)
    print(f"\033[96m高雄都市計畫系統僅適用於高雄市。\033[0m", flush=True)
    exit(1)

base_region = first_entry['area']
base_section = first_entry['section']
base_lot_number = first_entry['lot_number']

# 🔥 使用 get_work_folder 確保在主程式目錄下建立資料夾
base_directory = get_work_folder(f"{base_region}{base_section}-{base_lot_number}")
basic_data_dir = os.path.join(base_directory, "1.基本資料")
other_data_dir = os.path.join(base_directory, "4.其他相關")
png_dir = os.path.join(basic_data_dir, "png")

# 建立目錄結構
os.makedirs(png_dir, exist_ok=True)
os.makedirs(other_data_dir, exist_ok=True)
print(f"已建立目錄 {base_directory}", flush=True)

# 初始化 WebDriver
options = webdriver.ChromeOptions()
options.add_argument("--disable-blink-features=AutomationControlled")
# 🔥 不在啟動參數設定視窗大小，改為啟動後再調整（避免 DPI 改變時崩潰）
# options.add_argument(f"--window-size={window_width},{window_height}")
# options.add_argument("--window-position=0,0")
options.add_experimental_option("excludeSwitches", ["enable-automation"])
options.add_experimental_option('useAutomationExtension', False)
# 🔥 允許地理位置（避免網站在被拒絕時呼叫 alert 卡住 Selenium）；通知拒絕
options.add_experimental_option("prefs", {
    "profile.default_content_setting_values.geolocation": 1,
    "profile.default_content_setting_values.notifications": 2,
})
driver = create_chrome_driver(options=options)

# 🔥 用 CDP 直接授予地理位置權限（比 prefs 可靠；新版 Chrome 的 prefs 常失效）
try:
    driver.execute_cdp_cmd("Browser.grantPermissions", {"permissions": ["geolocation"]})
    print("[權限] 已自動授予地理位置權限", flush=True)
except Exception as _perm_e:
    print(f"[權限] 自動授予地理位置失敗（不影響流程）: {_perm_e}", flush=True)

# 🔥 啟動後立即設定視窗大小和位置（避免在啟動參數設定導致 DPI 改變時崩潰）
try:
    driver.set_window_size(urbangis_window_width, urbangis_window_height)
    driver.set_window_position(urbangis_window_x, urbangis_window_y)
except Exception as e:
    print(f"[WARNING] 視窗設定失敗: {e}，繼續執行")

url = "https://urbangis.kcg.gov.tw/"


# 函式：初始化頁面
def _force_chrome_foreground(driver):
    """用 AttachThreadInput 解除 Windows 前景鎖，把本支 Chrome 拉到前景，
    keyboard 的 Ctrl+- 才送得進去（背景程式直接 SetForegroundWindow 會被擋）。"""
    try:
        driver.switch_to.window(driver.current_window_handle)
    except Exception:
        pass
    try:
        import ctypes
        from ctypes import wintypes
        user32 = ctypes.windll.user32
        kernel32 = ctypes.windll.kernel32
        user32.GetWindowThreadProcessId.restype = wintypes.DWORD
        marker = "URBANZOOMWIN8741"
        old = driver.execute_script("var t=document.title;document.title=arguments[0];return t;", marker)
        time.sleep(0.25)
        found = []
        WNDENUMPROC = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)
        def _cb(hwnd, lparam):
            n = user32.GetWindowTextLengthW(hwnd)
            if n:
                buf = ctypes.create_unicode_buffer(n + 1)
                user32.GetWindowTextW(hwnd, buf, n + 1)
                if marker in buf.value:
                    found.append(hwnd)
            return True
        user32.EnumWindows(WNDENUMPROC(_cb), 0)
        try:
            driver.execute_script("document.title=arguments[0];", old)
        except Exception:
            pass
        if not found:
            print("[頁面縮放] 找不到 Chrome 視窗（無法拉前景）", flush=True)
            return False
        hwnd = found[0]
        fg = user32.GetForegroundWindow()
        fg_thread = user32.GetWindowThreadProcessId(fg, None)
        cur_thread = kernel32.GetCurrentThreadId()
        user32.AttachThreadInput(cur_thread, fg_thread, True)
        user32.ShowWindow(hwnd, 9)        # SW_RESTORE
        user32.BringWindowToTop(hwnd)
        user32.SetForegroundWindow(hwnd)
        user32.AttachThreadInput(cur_thread, fg_thread, False)
        time.sleep(0.3)
        return True
    except Exception as e:
        print(f"[頁面縮放] 拉前景失敗：{e}", flush=True)
        return False

def initialize_page(driver, url):
    driver.get(url)
    # 🔥 網頁載入後重新設定視窗大小（避免被網站重置）
    try:
        driver.set_window_size(urbangis_window_width, urbangis_window_height)
        driver.set_window_position(urbangis_window_x, urbangis_window_y)
    except:
        pass
    # 🔥 DPI 自動修正（只在 DPI 不同步時動作，正常 PC 無影響）
    verify_and_fix_chrome_window(driver)
    driver.implicitly_wait(10)

    # 🔥 自動判斷是否需要縮放頁面（解決高 DPI 或小螢幕下的排版問題）
    # 根據 DPI 決定縮放次數：150% → 2次(80%)，175% → 4次(67%)
    zoom_count = 0
    try:
        config_path = os.path.join(BASE_DIR, 'window_config.json')
        if os.path.exists(config_path):
            with open(config_path, 'r', encoding='utf-8') as f:
                config = json.load(f)

            current_dpi = config.get('dpi_scale', 1.0)
            screen_width = config.get('screen_width', 1920)
            logical_width = screen_width / current_dpi

            # 🔥 根據 DPI 和螢幕解析度決定縮放次數
            if current_dpi >= 1.75:
                zoom_count = 4  # 175% 或更高：縮放到 67%（按 4 次）
                target_zoom = "67%"
            elif current_dpi >= 1.5:
                zoom_count = 2  # 150%：縮放到 80%
                target_zoom = "80%"
            elif current_dpi >= 1.25 and logical_width < 1200:
                zoom_count = 2  # 小螢幕 + 125%：縮放到 80%
                target_zoom = "80%"
            else:
                zoom_count = 0  # 100%、125%（大螢幕）：不縮放
                target_zoom = "100%"

            if zoom_count > 0:
                print(f"[頁面縮放] 螢幕={screen_width}px, DPI={int(current_dpi * 100)}%, 邏輯寬度={logical_width:.0f}px → 縮放至 {target_zoom}", flush=True)
            else:
                print(f"[頁面縮放] 螢幕={screen_width}px, DPI={int(current_dpi * 100)}%, 邏輯寬度={logical_width:.0f}px → 不需要縮放", flush=True)
    except Exception as e:
        print(f"[頁面縮放] 偵測配置時發生錯誤: {e}，使用預設不縮放", flush=True)

    # 🔥 使用者在「Chrome縮放設定」面板調過的值優先（zoom_config.json）；沒調過才用上面的 DPI 預設
    try:
        _zcp = os.path.join(BASE_DIR, 'zoom_config.json')
        if os.path.exists(_zcp):
            _zov = json.load(open(_zcp, encoding='utf-8')).get('overrides', {}).get('urbangis')
            if _zov is not None:
                zoom_count = int(_zov)
                print(f"[頁面縮放] 採用使用者設定：縮放 {zoom_count} 次", flush=True)
    except Exception:
        pass

    apply_page_zoom(driver, zoom_count, key='urbangis', base_dir=BASE_DIR)  # 共用：拉前景→Ctrl+0→縮放→驗證→還原前景（避免打字跑到Chrome）

    # 關閉所有「關閉」按鈕的彈出視窗
    try:
        # 等待頁面載入
        time.sleep(2)

        # 使用 JavaScript 點擊所有「關閉」按鈕
        driver.execute_script("""
            var closeButtons = document.querySelectorAll('button');
            for (var i = 0; i < closeButtons.length; i++) {
                if (closeButtons[i].textContent.trim() === '關閉') {
                    closeButtons[i].click();
                    console.log('點擊了關閉按鈕');
                }
            }
        """)
        # print("已點擊所有關閉按鈕", flush=True)
        time.sleep(1)  # 等待關閉動畫完成
    except Exception as e:
        print(f"關閉視窗時發生錯誤: {e}", flush=True)

    # 關閉鷹眼圖
    try:
        close_eye_button = WebDriverWait(driver, 10).until(
            EC.presence_of_element_located((By.ID, "collapse_overviewMapBtn"))
        )
        driver.execute_script("arguments[0].click();", close_eye_button)
        # print("關閉了鷹眼圖", flush=True)
        time.sleep(0.5)  # 等待關閉動畫完成
    except TimeoutException:
        print("鷹眼圖沒有出現或無法點擊", flush=True)

import re
import csv

# 函式：擷取分區查詢彈出視窗的資料（不含建蔽率/容積率）
def extract_zone_data(driver, area='', section='', lot_number='', wait_secs=25):
    """
    從分區查詢彈出視窗中擷取土地資訊
    🔥 注意：分區查詢彈窗不包含建蔽率/容積率，這兩項只在都市計畫圖街廓資訊中才有
    🔥 修改：返回資料字典，不再直接存檔

    參數:
        driver: Selenium WebDriver
        area: 行政區（例如：'大寮區'）
        section: 地段（例如：'仁德段'）
    """
    try:
        # 🔥 原本只 sleep(2) 就抓畫面文字 -> 政府網站慢的時候資料還沒顯示，會抓到一片空白（全部未取得）。
        #    改成輪詢等「使用分區/公告現值真的出現」，而且**比對地號**，
        #    避免抓到上一筆殘留在畫面上的舊資料。
        page_text = ''
        _deadline = time.time() + wait_secs
        _ok = False
        while time.time() < _deadline:
            try:
                page_text = driver.execute_script("return document.body.innerText;") or ''
            except Exception:
                page_text = ''
            _flat = re.sub(r'[\s　]+', '', page_text)
            if '使用分區' in _flat and '公告現值' in _flat:
                if not lot_number:
                    _ok = True
                    break
                _m = re.search(r'地號[:：]([0-9\-]+)', _flat)
                if _m and _m.group(1).strip() == str(lot_number).strip():
                    _ok = True
                    break
            time.sleep(0.8)
        if not _ok:
            print(f"[等待] {wait_secs} 秒內未等到分區資料顯示（或地號對不上），仍嘗試擷取", flush=True)

        # 檢查彈出視窗是否存在
        try:
            popup_elements = driver.find_elements(By.CLASS_NAME, "esri-popup__main-container")

            if popup_elements:
                for idx, elem in enumerate(popup_elements):
                    pass
        except Exception as e:
            pass

        # 上面輪詢已經拿到 page_text，這裡不再重抓

        # 解析資料
        data_dict = {
            '地段': '',
            '地號': '',
            '使用分區': '',
            '土地面積': '',
            '公告現值': '',
            '公告地價': '',
            '附註': ''
        }

        # 使用正則表達式從整個頁面文字中提取資料
        lines = page_text.split('\n')

        for line in lines:
            # 移除所有空白字元（包括全形空格）以便比對
            line_no_space = re.sub(r'[\s　]+', '', line)  # 移除所有半形和全形空格

            # 檢查是否包含冒號（半形或全形）
            has_colon = ':' in line or '：' in line

            # 尋找「地段」
            if '地' in line_no_space and '段' in line_no_space and has_colon:
                # 使用冒號分割（支援全形和半形）
                value = re.split('[：:]', line, 1)[-1].strip()
                if value and '地號' not in value and '使用' not in value:
                    data_dict['地段'] = value
                    print(f"   找到地段: {value}", flush=True)

            # 尋找「地號」
            elif '地' in line_no_space and '號' in line_no_space and has_colon:
                value = re.split('[：:]', line, 1)[-1].strip()
                if value and '地段' not in value and '使用' not in value:
                    data_dict['地號'] = value
                    print(f"   找到地號: {value}", flush=True)

            # 尋找「使用分區」
            elif '使用' in line_no_space and '分區' in line_no_space and has_colon:
                value = re.split('[：:]', line, 1)[-1].strip()
                if value:
                    data_dict['使用分區'] = value
                    print(f"   找到使用分區: {value}", flush=True)

            # 尋找「土地面積」
            elif '土地' in line_no_space and '面積' in line_no_space and has_colon:
                value = re.split('[：:]', line, 1)[-1].strip()
                if value:
                    data_dict['土地面積'] = value
                    print(f"   找到土地面積: {value}", flush=True)

            # 尋找「公告現值」
            elif '公告' in line_no_space and '現值' in line_no_space and has_colon:
                value = re.split('[：:]', line, 1)[-1].strip()
                if value:
                    data_dict['公告現值'] = value
                    print(f"   找到公告現值: {value}", flush=True)

            # 尋找「公告地價」
            elif '公告' in line_no_space and '地價' in line_no_space and has_colon:
                value = re.split('[：:]', line, 1)[-1].strip()
                if value:
                    data_dict['公告地價'] = value
                    print(f"   找到公告地價: {value}", flush=True)

            # 尋找「附註」
            elif '附' in line_no_space and '註' in line_no_space and has_colon:
                value = re.split('[：:]', line, 1)[-1].strip()
                if value:
                    data_dict['附註'] = value
                    print(f"   找到附註: {value}", flush=True)

        # 🔥 如果網頁中沒有抓到地段，或地段不完整，使用傳入的參數補全
        if area and section:
            full_section = f"{area}{section}"
            # 如果抓到的地段只有段名，沒有行政區，則補上行政區
            if data_dict['地段'] and data_dict['地段'] == section:
                data_dict['地段'] = full_section
                print(f"   [修正] 補全地段為: {full_section}", flush=True)
            # 如果完全沒抓到地段，使用完整地段
            elif not data_dict['地段']:
                data_dict['地段'] = full_section
                print(f"   [修正] 設定地段為: {full_section}", flush=True)

        # 🔥 只在資料完整時才顯示（避免顯示空資料）
        print(f"   地段: {'✓ ' + data_dict['地段'] if data_dict['地段'] else '✗ 未取得'}", flush=True)
        print(f"   地號: {'✓ ' + data_dict['地號'] if data_dict['地號'] else '✗ 未取得'}", flush=True)
        print(f"   使用分區: {'✓ ' + data_dict['使用分區'] if data_dict['使用分區'] else '✗ 未取得'}", flush=True)
        print(f"   土地面積: {'✓ ' + data_dict['土地面積'] if data_dict['土地面積'] else '✗ 未取得'}", flush=True)
        print(f"   公告現值: {'✓ ' + data_dict['公告現值'] if data_dict['公告現值'] else '✗ 未取得'}", flush=True)
        print(f"   公告地價: {'✓ ' + data_dict['公告地價'] if data_dict['公告地價'] else '✗ 未取得'}", flush=True)

        if data_dict['地號'] and data_dict['使用分區']:
            print(f"✓ 已擷取分區查詢資料:\n   地段={data_dict['地段']}, 地號={data_dict['地號']}, 使用分區={data_dict['使用分區']}", flush=True)
        elif data_dict['地號']:
            print(f"⚠️ 部分擷取分區查詢資料:\n   地段={data_dict['地段']}, 地號={data_dict['地號']}, 使用分區=（未取得）", flush=True)
        else:
            pass

        return data_dict

    except Exception as e:
        print(f"[ERROR] 擷取分區查詢資料時發生錯誤: {e}", flush=True)
        import traceback
        traceback.print_exc()
        return None

# 🔥 政府主機健康檢查（避免政府端掛掉時，程式停在「請手動點擊」害使用者乾等）
_KCG_DOWN_REPORTED = False


def kcg_mapserver_down():
    """檢查高雄市政府地籍圖資主機(mapgis2)是否無法服務。
    2026-09-26 實測症狀：ArcGIS Web Adaptor 回 HTML
    「Could not access any server machines」，此時網站前台還活著
    （行政區/地段下拉選單載得出來），但查詢永遠回 0 筆、
    畫面停在「資料讀取中，請稍後」。
    回傳 (是否掛掉, 原因字串)。"""
    global _KCG_DOWN_REPORTED
    if _KCG_DOWN_REPORTED:
        return True, "(已確認主機無法服務)"
    import urllib.request as _ur
    import ssl as _ssl
    import re as _re
    try:
        _ctx = _ssl.create_default_context()
        _ctx.check_hostname = False
        _ctx.verify_mode = _ssl.CERT_NONE
        _req = _ur.Request("https://mapgis2.kcg.gov.tw/server/rest/services/G97_E_LNPAR_P/MapServer?f=json",
                           headers={"User-Agent": "Mozilla/5.0"})
        _body = _ur.urlopen(_req, timeout=20, context=_ctx).read(60000).decode("utf-8", "replace")
        if _body.lstrip().startswith("{"):
            return False, ""   # 回正常 JSON = 政府主機活著
        _m = _re.search(r"Could not access any server machines|Application Error", _body)
        return True, (_m.group(0) if _m else "主機回應的不是資料格式(可能維護中)")
    except Exception as _e:
        return True, "連線失敗 " + type(_e).__name__


def report_kcg_down(why):
    """把「政府主機掛掉」講清楚，只報一次。"""
    global _KCG_DOWN_REPORTED
    if _KCG_DOWN_REPORTED:
        return
    _KCG_DOWN_REPORTED = True
    print("", flush=True)
    print("=" * 62, flush=True)
    print("⚠️  高雄市政府地籍圖資主機目前無法服務（政府端問題）", flush=True)
    print("    主機回應：" + str(why), flush=True)
    print("    這不是程式或您的地段地號有錯：下拉選單載得出來，", flush=True)
    print("    但查詢永遠回 0 筆，網站畫面會一直停在「資料讀取中，請稍後」。", flush=True)
    print("    處理：本次【高雄都市計畫】查詢自動跳過，請稍後或隔天再試。", flush=True)
    print("=" * 62, flush=True)


# 🔥 地政造字容錯比對（與 nlma.py 同一套）
# 政府不同下拉選單對罕用字的存法不一樣：
#   urbangis 分區查詢 SECT   → '磚子磘段'（正確字 U+78D8，比對得到）
#   urbangis 定位查詢 SECT05 → '磚子?段'（存成半形問號 U+003F）
#   高雄 buildmis          → '磚子段'（PUA 造字碼 U+E025）
# → 跟 data.json 的正確字完全比對必定失敗，要把這些字當萬用字元

def _is_rare_placeholder_char(c):
    """判斷是不是『無法比對的字』：造字(PUA 私用區)、方框、問號等。"""
    o = ord(c)
    return (0xE000 <= o <= 0xF8FF) or (0xF0000 <= o <= 0x10FFFD) or c in '□◇◆�?？〓'


def _disp_rare(s):
    """把造字換成〔?〕再顯示，免得終端機拿私用區碼亂配字形害人看錯字。"""
    return ''.join('〔?〕' if _is_rare_placeholder_char(c) else c for c in (s or ''))


def _norm_title(t):
    """查詢結果標題去空白(網站顯示「鳳山區 勝利段2」,目標是「鳳山區勝利段2」→ 原本精確比對永遠失敗)。"""
    return re.sub(r"\s+", "", t or "")


def _lot_tail_ok(title, area, lot_number):
    """模糊比對:以行政區開頭、以地號結尾,且地號前一個字不能是數字或「-」
    (否則目標 2 號會吃到 12、22、1-2…點錯別筆地號)。"""
    t, lot = _norm_title(title), str(lot_number)
    if not (t.startswith(area) and t.endswith(lot)) or len(t) <= len(lot):
        return False
    return not (t[-len(lot) - 1].isdigit() or t[-len(lot) - 1] == "-")


def _match_section_with_rare_char(target, options, quiet=False):
    """地政造字/罕見字段名比對(名字和參數不變)。12-18 起改用 _sec_rare_match：
    除了造字/問號/方框當萬用字元，也認「字被選單吃掉」(廍後段→後段)和 脚→腳 這類標準字；唯一命中才選。"""
    return _sec_rare_match(target, options)


# 更新 select_section_with_retry 函數，當無法自動選擇到地段時提示手動選擇
# ========= 使用分區比對（避免點到鄰區的街廓抛錯建蔽容積）=========
_ZONE_CN2AR = {"一": "1", "二": "2", "三": "3", "四": "4", "五": "5",
               "六": "6", "七": "7", "八": "8", "九": "9", "十": "10"}


def _zone_key(name):
    """把使用分區名稱正規化成可比對的 key：(類別, 種別數字, 是否特定)

    例：第五種商業區   -> ("商", "5", False)
        特定第一種商業區 -> ("商", "1", True)
        特定商一（別名）   -> ("商", "1", True)
        住二（別名）       -> ("住", "2", False)

    ⚠️ 舊寫法對商業區只檢查別名「有沒有商字」，
       「特定商一」會被當成「第五種商業區」接受 -> 建蔽容積抓到鄰區的。"""
    s = re.sub(r"\s", "", str(name or ""))
    if not s:
        return None
    spec = ("特定" in s)
    kind = None
    for ch in ("住", "商", "工", "農"):
        if ch in s:
            kind = ch
            break
    if kind is None:
        # 保護區/河道/公園/機關用地…沒有種別，直接用名稱比
        return ("other", s.replace("特定", ""), spec)
    num = ""
    m = re.search(r"第([一二三四五六七八九十]|\d+)種", s)
    if m:
        num = m.group(1)
    else:
        m2 = re.search(kind + r"([一二三四五六七八九十]|\d+)", s)
        if m2:
            num = m2.group(1)
    num = _ZONE_CN2AR.get(num, num)
    return (kind, num, spec)


def _zone_match(expected, detected):
    """兩個分區名稱是不是同一種（類別+種別+特定與否都要一樣）。"""
    a, b = _zone_key(expected), _zone_key(detected)
    if not a or not b:
        return False
    return a == b


def select_section_with_retry(section_select, section_name, max_retries=8, select_id=None):
    """🔥 select_id：有給的話每輪重新抓下拉元素。
    政府的段清單是選完行政區後才 AJAX 載入的，曾發生
    「已選大寮區、段清單還是鹽埕區舊清單」就去比對
    -> 選不到、甚至可能選錯段。所以比對不中要等一下再重抓，
    不是瞬間重試完 3 次就放棄。"""
    # 清理段名中的括弧和數字，例如「內惟段四小段(0123)」變成「內惟段四小段」
    clean_section_name = re.sub(r"\(.*?\)", "", section_name).strip()
    
    for attempt in range(max_retries):
        _is_last = (attempt == max_retries - 1)
        try:
            if select_id:
                # 重新抓，避免 Vue 重建後 stale／拿到舊清單
                section_select = Select(driver.find_element(By.ID, select_id))
            options = section_select.options
            # 嘗試精確匹配已清理的段名
            for option in options:
                option_text_cleaned = re.sub(r"\(.*?\)", "", option.text).strip()
                if option_text_cleaned == clean_section_name:
                    section_select.select_by_visible_text(option.text)
                    print(f"成功選擇地段: {option.text}", flush=True)
                    return True
            
            # 🔥 造字容錯：定位查詢的下拉把罕用字存成「?」(U+003F)，
            #    例：'磚子?段' vs data.json '磚子磘段' -> 完全比對必定失敗，用萬用字元救回來
            _cleaned_opts = [re.sub(r"\(.*?\)", "", o.text).strip() for o in options]
            _rare_idx = _match_section_with_rare_char(clean_section_name, _cleaned_opts, quiet=not _is_last)
            if _rare_idx is not None:
                section_select.select_by_index(_rare_idx)
                print(f"成功選擇地段: {_disp_rare(_cleaned_opts[_rare_idx])}"
                      f"（地政造字自動對應 data.json 的「{clean_section_name}」）", flush=True)
                return True

            # 🔥 還沒比對到 -> 很可能是段清單還在 AJAX 載入（拿到上一個區的舊清單），
            #    等一下重抓再比；只有最後一次才印完整診斷清單（否則 log 會被 76 行×N 淡掉）
            if not _is_last:
                if attempt == 0:
                    print(f"等待地段清單載入中（目標：{clean_section_name}）...", flush=True)
                time.sleep(1.2)
                continue

            # 若未找到精確匹配,列印所有選項的 Unicode 碼點供診斷
            print(f"未找到精確匹配的地段: {clean_section_name}", flush=True)
            print(f"目標地段 Unicode: {[f'{c}(U+{ord(c):04X})' for c in clean_section_name]}", flush=True)
            print("網頁中可用的地段選項:", flush=True)
            for i, option in enumerate(options, 1):
                option_text_cleaned = re.sub(r"\(.*?\)", "", option.text).strip()
                unicode_repr = [f'{c}(U+{ord(c):04X})' for c in option_text_cleaned]
                print(f"  {i}. {option_text_cleaned} - Unicode: {unicode_repr}", flush=True)

        except StaleElementReferenceException:
            # print(f"嘗試重新取得選項 (第 {attempt + 1} 次)", flush=True)
            time.sleep(1)
    
    # 如果無法找到精確匹配的地段，提示使用者手動選擇
    print(f"多次嘗試後仍無法自動選擇地段: {clean_section_name}", flush=True)
    if _sec_no_pick(clean_section_name):   # ★12-18 背景沒人能手選→這筆跳過(不吃掉網頁版預排的回答、也不拿沒選好的段繼續查)
        return False
    print("請手動選擇正確的地段，然後按 Enter 繼續...", flush=True)
    input()
    return True


# 函式：處理查詢後的操作，保存 PNG
def finalize_query(driver, region, section, lot_number, png_dir, png_files, identifiers):
    try:
        # 確保圖形<path>元素加載完成
        WebDriverWait(driver, 30).until(
            EC.presence_of_element_located((By.TAG_NAME, "path"))
        )
        print("圖形<path>已出現，地圖已完成載入", flush=True)
    except TimeoutException:
        print("等待圖形<path>元素時超時，無法確認地圖是否載入完成", flush=True)
    


    # 關閉定位查詢和查詢結果視窗
    try:
        driver.execute_script("""
            var buttons = document.querySelectorAll('button[title="關閉"]');
            for (var i = 0; i < buttons.length; i++) {
                buttons[i].click();
            }
        """)
        print("已關閉定位查詢和查詢結果視窗", flush=True)
        time.sleep(1)
    except Exception as e:
        print(f"關閉視窗時發生錯誤: {e}", flush=True)

    # **新增：等待使用者調整網頁 (倒數計時 - 使用 print)**
    print("\033[93m請在接下來的 10 秒內，\n手動調整網頁縮放、移動地圖，以達到最佳截圖效果\033[0m", flush=True)
    countdown(10)
    
    # 定義 PNG 檔名
    png_filename = f"07_都市計畫使用分區-{region}{section}-{lot_number}.png"
    screenshot_path = os.path.join(png_dir, png_filename)
    
    # 保存截圖
    try:
        driver.save_screenshot(screenshot_path)
        print(f"\033[93m網頁截圖已保存為 {screenshot_path}\033[0m", flush=True)
        png_files.append(screenshot_path)  # 收集 PNG 路徑
        identifiers.append(f"{region}{section}-{lot_number}")  # 收集標識符
    except Exception as e:
        print(f"截圖時發生錯誤: {e}", flush=True)

# 函式：合併所有 PNG 成為一個 PDF
def create_combined_pdf(png_files, identifiers, pdf_dir):
    if not png_files:
        print("沒有找到任何 PNG 檔案，無法生成 PDF。", flush=True)
        return

    # 使用新命名規則合併標識符
    area_section_dict = {}
    for identifier in identifiers:
        # 僅分割前兩個值，其他部分當作 lot_number
        parts = identifier.split('-')
        region = parts[0]
        lot = '-'.join(parts[1:])  # 將後面的部分重新合併成地號
        
        if region in area_section_dict:
            area_section_dict[region].append(lot)
        else:
            area_section_dict[region] = [lot]

    # 建立檔名，將每個區域的地號以「、」分隔，並用「+」連接不同地區地段
    pdf_filename = "07_都市計畫使用分區-" + "+".join(
        [f"{region}-{','.join(lots)}" for region, lots in area_section_dict.items()]
    ) + ".pdf"

    pdf_path = os.path.join(pdf_dir, pdf_filename)

    try:
        pdf = FPDF(orientation='L', unit='mm', format='A4')  # 橫向 PDF
        for png in png_files:
            pdf.add_page()
            pdf.image(png, x=0, y=0, w=297, h=210)  # 調整大小至 A4 橫向
        pdf.output(pdf_path)
        print(f"\033[93mPDF 已經儲存至 {pdf_path}\033[0m", flush=True)
    except Exception as e:
        print(f"將 PNG 轉成 PDF 時發生錯誤: {e}", flush=True)

def countdown(duration):
    # 12-07：背景跑(LAND_HEADLESS=1，連續模式/網頁版)沒有人會手動調整畫面 → 只等 3 秒讓地圖載完。
    #   以前每筆地號倒數兩次 10 秒，5 筆地號的案件在較慢的電腦超過 360 秒被中止
    if os.environ.get("LAND_HEADLESS") == "1":
        duration = min(duration, 3)
    for i in range(duration, 0, -1):
        # 使用 print 將倒數數字輸出到 stdout
        print(f"倒數：{i} 秒", flush=True)  # 將數字轉換為字串
        time.sleep(1)
    print("倒數結束", flush=True)

# 函式:都市計畫圖資詳細查詢流程
def query_urban_planning_details(driver, area, section, lot_number, png_dir, png_files=None, identifiers=None):
    """
    在截圖完成後,執行都市計畫圖資詳細查詢流程:
    1. 關閉分區查詢的訊息彈窗
    2. 點擊比例尺選單,選擇 5000(點紅框叫出都市計畫圖資料欄)
    3. 點擊紅框區域,顯示都市計畫圖訊息
    4. 擷取都市計畫圖訊息資料（返回資料，不再存檔）
    5. 點擊比例尺選單,選擇 2500(截圖)
    6. 截圖並存檔 PNG/PDF（同時加入 png_files/identifiers，供合併 PDF 使用）

    🔥 修改：返回都市計畫圖資料字典，不再直接存檔
    """
    try:
        print("\n===== 都市計畫圖資詳細查詢流程 =====", flush=True)

        # 步驟 1: 關閉分區查詢的訊息彈窗
        print("步驟 1: 關閉分區查詢訊息彈窗...", flush=True)
        try:
            # 使用開發者工具中找到的正確選擇器
            driver.execute_script("""
                // 方法1: 找 div.titleButton.close (從開發者工具確認的選擇器)
                var closeButtons = document.querySelectorAll('div.titleButton.close');
                console.log('找到 div.titleButton.close 數量:', closeButtons.length);
                for (var i = 0; i < closeButtons.length; i++) {
                    closeButtons[i].click();
                    console.log('已點擊 div.titleButton.close', i);
                }

                // 方法2: 找標題為「關閉」的按鈕
                var titleCloseButtons = document.querySelectorAll('button[title="關閉"]');
                console.log('找到 button[title="關閉"] 數量:', titleCloseButtons.length);
                for (var i = 0; i < titleCloseButtons.length; i++) {
                    titleCloseButtons[i].click();
                    console.log('已點擊 button[title="關閉"]', i);
                }

                // 方法3: 找所有包含 titleButton 和 close 類別的元素
                var allCloseButtons = document.querySelectorAll('.titleButton.close, [class*="titleButton"][class*="close"]');
                console.log('找到 titleButton close 數量:', allCloseButtons.length);
                for (var i = 0; i < allCloseButtons.length; i++) {
                    allCloseButtons[i].click();
                    console.log('已點擊 titleButton close', i);
                }
            """)
            print("✓ 已關閉分區查詢訊息彈窗", flush=True)
            time.sleep(1)
        except Exception as e:
            print(f"關閉訊息彈窗時發生錯誤: {e}", flush=True)
            print("請手動關閉彈窗，然後按 Enter 繼續...", flush=True)
            input()

        # 步驟 2: 點擊比例尺選單,選擇 5000
        print("步驟 2: 設定地圖比例尺為 5000...", flush=True)
        try:
            scale_select_element = WebDriverWait(driver, 10).until(
                EC.presence_of_element_located((By.ID, "selScale"))
            )
            Select(scale_select_element).select_by_value("5000")
            print("✓ 已自動設定比例尺為 5000", flush=True)
            time.sleep(2)  # 等待地圖重新渲染
        except TimeoutException:
            print("⚠ 無法自動設定比例尺", flush=True)
            print("請手動點擊比例尺選單並選擇 5000,然後按 Enter 繼續...", flush=True)
            input()

        # 步驟 3: 點擊紅框區域,顯示都市計畫圖訊息（帶驗證和自動調整）
        print("步驟 3: 點擊地圖紅框區域以顯示都市計畫圖訊息...", flush=True)

        # 🔥 保存第一步的使用分區資料用於驗證
        expected_zone = None
        if len(all_zone_data) > 0:
            expected_zone = all_zone_data[-1].get('使用分區', '')
            print(f"📋 預期的使用分區（來自第一步）: {expected_zone}", flush=True)

        # 🔥 道路用地：跳過第二次點擊與建蔽容積擷取（道路本來就沒有建蔽率/容積率）
        is_road_only = bool(expected_zone) and "道路用地" in expected_zone
        skip_extract = False   # 無頭時點不到相同分區→步驟 4 不讀畫面(免得記成鄰區資料)

        click_success = False
        manual_click_needed = False

        try:
            # 🔥 道路用地：標記成功並跳出，不執行點擊邏輯
            if is_road_only:
                print("ℹ 偵測到「道路用地」，跳過第二次點擊（無建蔽容積資料可抓）", flush=True)
                click_success = True
                raise _SkipUrbanPlanQuery

            from selenium.webdriver.common.action_chains import ActionChains
            from webdriver_helper import create_chrome_driver, verify_and_fix_chrome_window

            # 先用 JavaScript 找到紅色邊框的 path 元素
            red_path_element = driver.execute_script("""
                // 尋找所有 path 元素
                var allPaths = document.querySelectorAll('path');
                console.log('找到 path 元素數量:', allPaths.length);

                // 尋找紅色邊框的 path (stroke="rgb(255, 0, 0)" 且 stroke-width="5")
                for (var i = 0; i < allPaths.length; i++) {
                    var path = allPaths[i];
                    var stroke = path.getAttribute('stroke');
                    var strokeWidth = path.getAttribute('stroke-width');
                    var fillOpacity = path.getAttribute('fill-opacity');

                    // 檢查是否為紅色邊框
                    if (stroke === 'rgb(255, 0, 0)' && strokeWidth === '5' && fillOpacity === '0') {
                        console.log('找到紅色邊框 path:', i);
                        return path;
                    }
                }
                return null;
            """)

            if red_path_element:
                actions = ActionChains(driver)
                size = red_path_element.size

                # 🔥 點擊位置：**從右往左一路掃**，每一點都要通過「使用分區相符」驗證，
                #    不符就換下一點（紅框裡可能跨兩個街廓，點錯會抓到鄰區的建蔽容積）
                _w, _h = size['width'], size['height']
                click_positions = [
                    ("右邊界中點", _w // 2, 0),
                    ("右側 3/8", (_w * 3) // 8, 0),
                    ("右側 1/4", _w // 4, 0),
                    ("右側 1/8", _w // 8, 0),
                    ("中心點", 0, 0),
                    ("左側 1/8", -(_w // 8), 0),
                    ("左側 1/4", -(_w // 4), 0),
                    ("左側 3/8", -((_w * 3) // 8), 0),
                    ("左邊界附近", -(_w // 2 - 3), 0),
                    ("中心偏上", 0, -(_h // 4)),
                    ("中心偏下", 0, _h // 4),
                ]

                for attempt, (position_name, x_offset, y_offset) in enumerate(click_positions, 1):
                    print(f"嘗試 {attempt}/{len(click_positions)}: 點擊紅框{position_name}位置...", flush=True)

                    try:
                        # 🔥 先關掉上一個彈窗，否則可能讀到上一點的舊資料而誤判相符
                        if attempt > 1:
                            try:
                                driver.execute_script("""
                                    var cs = document.querySelectorAll('div.titleButton.close, button[title="關閉"]');
                                    for (var i = 0; i < cs.length; i++) { cs[i].click(); }
                                """)
                                time.sleep(0.8)
                            except Exception:
                                pass
                        # 點擊紅框
                        actions.move_to_element_with_offset(red_path_element, x_offset, y_offset).click().perform()

                        # 🔥 等待彈窗出現（增加等待時間並檢查）
                        print(f"   等待彈窗出現...", flush=True)
                        time.sleep(3)  # 等待3秒讓彈窗完全加載

                        # 🔥 使用多種方法檢查彈窗是否出現
                        popup_appeared = False
                        for wait_attempt in range(8):  # 最多等待8秒
                            # 方法1: 檢查頁面文本
                            page_text = driver.execute_script("return document.body.innerText;")

                            # 方法2: 檢查是否有彈窗元素
                            popup_elements = driver.execute_script("""
                                var popups = document.querySelectorAll('.popup, .modal, [class*="popup"], [class*="modal"]');
                                return popups.length;
                            """)

                            if ('使用分區整編名稱' in page_text or
                                '前往分區條文申請' in page_text or
                                '計畫區名稱' in page_text or
                                popup_elements > 0):
                                popup_appeared = True
                                print(f"   ✓ 彈窗已出現（等待了 {wait_attempt + 1} 秒）", flush=True)
                                break
                            time.sleep(1)

                        if not popup_appeared:
                            print(f"   ⚠️ 等待8秒後彈窗仍未出現，跳過此位置", flush=True)
                            continue

                        # 🔥 驗證：檢查彈出的數據是否為都市計畫資訊
                        # 使用更強大的方式擷取彈窗內的文字（包含HTML結構）
                        page_text = driver.execute_script("return document.body.innerText;")
                        popup_html = driver.execute_script("""
                            var popup = document.querySelector('.esriPopupWrapper');
                            return popup ? popup.innerHTML : '';
                        """)

                        # 合併兩種來源的文字
                        lines = page_text.split('\n')

                        # 🔥 調試：打印部分頁面內容
                        relevant_lines = [line for line in lines if '計畫區' in line or '建蔽率' in line or 'MAPKEY' in line or '使用分區' in line]
                        if relevant_lines:
                            print(f"   [調試] innerText找到: {relevant_lines[:8]}", flush=True)

                        # 也從HTML中解析（更可靠）
                        if popup_html and '使用分區完整名稱' in popup_html:
                            print(f"   [調試] HTML中找到'使用分區完整名稱'欄位", flush=True)

                        # 🔥 改進的驗證方式：優先檢查"使用分區完整名稱"，備用方案檢查其他欄位
                        has_plan_data = False
                        plan_region = None
                        zone_full_name = None  # 使用分區完整名稱
                        zone_alias = None
                        building_coverage = None
                        detected_zone = None  # 最終檢測到的使用分區

                        # 先嘗試從HTML中解析（更可靠）
                        if popup_html:
                            # 使用正則表達式從HTML中提取資料
                            import re

                            # 提取使用分區完整名稱
                            match = re.search(r'使用分區完整名稱[：:\s]*</td><td[^>]*>([^<]+)</td>', popup_html)
                            if match:
                                zone_full_name = match.group(1).strip()
                                detected_zone = zone_full_name
                                has_plan_data = True
                                print(f"   ✓ 從HTML提取到使用分區完整名稱: {zone_full_name}", flush=True)

                            # 提取計畫區名稱
                            match = re.search(r'計畫區名稱[：:\s]*</td><td[^>]*>([^<]+)</td>', popup_html)
                            if match:
                                plan_region = match.group(1).strip()
                                has_plan_data = True

                            # 提取使用分區別名
                            match = re.search(r'使用分區別名[：:\s]*</td><td[^>]*>([^<]+)</td>', popup_html)
                            if match:
                                zone_alias = match.group(1).strip()

                            # 提取建蔽率
                            match = re.search(r'建蔽率[^：:]*[：:\s]*</td><td[^>]*>([^<]+)</td>', popup_html)
                            if match:
                                building_coverage = match.group(1).strip()
                                has_plan_data = True

                        # 備用方案：從innerText解析
                        if not has_plan_data:
                            for line in lines:
                                has_colon = ':' in line or '：' in line

                                # 檢查"使用分區完整名稱"
                                if '使用分區完整名稱' in line and has_colon:
                                    zone_full_name = re.split('[：:]', line, 1)[-1].strip()
                                    detected_zone = zone_full_name
                                    has_plan_data = True

                                # 檢查"計畫區名稱"
                                elif '計畫區名稱' in line and has_colon:
                                    plan_region = re.split('[：:]', line, 1)[-1].strip()
                                    has_plan_data = True

                                # 檢查"使用分區別名"
                                elif '使用分區別名' in line and has_colon:
                                    zone_alias = re.split('[：:]', line, 1)[-1].strip()
                                    if not detected_zone:
                                        detected_zone = zone_alias

                                # 檢查"建蔽率"
                                elif '建蔽率' in line and has_colon:
                                    building_coverage = re.split('[：:]', line, 1)[-1].strip()
                                    has_plan_data = True

                        # 🔥 驗證邏輯
                        if has_plan_data:
                            print(f"   ✓ 檢測到都市計畫資料:", flush=True)
                            print(f"     計畫區: {plan_region}", flush=True)
                            print(f"     使用分區完整名稱: {zone_full_name}", flush=True)
                            print(f"     使用分區別名: {zone_alias}", flush=True)
                            print(f"     建蔽率: {building_coverage}", flush=True)

                            # 🔥 驗證是否與第一步的資料匹配
                            if expected_zone and detected_zone:
                                # 🔥 用「類別+種別+特定與否」比對。
                                #    舊寫法對商業區只看別名有沒有「商」字，
                                #    「特定商一」會被當成「第五種商業區」接受
                                #    -> 第一下就收工，建蔽容積抛成鄰區的資料。
                                _ok = False
                                _why = ""
                                if zone_full_name:
                                    _ok = _zone_match(expected_zone, zone_full_name)
                                    _why = f"完整名稱「{zone_full_name}」"
                                elif zone_alias:
                                    # 別名可能省略「特定」兩字，故只比類別+種別
                                    _a, _b = _zone_key(expected_zone), _zone_key(zone_alias)
                                    _ok = bool(_a and _b and _a[:2] == _b[:2])
                                    _why = f"別名「{zone_alias}」"
                                if _ok:
                                    print(f"✅ 驗證成功！使用分區相符（{_why}）", flush=True)
                                    click_success = True
                                    break
                                else:
                                    print(f"⛔ 分區不符：預期「{expected_zone}」，"
                                          f"這一點是「{detected_zone}」 → 改點下一個位置", flush=True)
                            else:
                                # 沒有預期值可驗證，但有都市計畫資料就接受
                                print(f"✅ 檢測到都市計畫資料（無第一步資料可驗證）", flush=True)
                                click_success = True
                                break
                        else:
                            print(f"❌ 未檢測到都市計畫資料", flush=True)
                            # 關閉錯誤的彈窗
                            try:
                                driver.execute_script("""
                                    var closeButtons = document.querySelectorAll('div.titleButton.close, button[title="關閉"]');
                                    for (var i = 0; i < closeButtons.length; i++) {
                                        closeButtons[i].click();
                                    }
                                """)
                                time.sleep(1)
                            except:
                                pass

                    except Exception as e:
                        print(f"點擊位置 {position_name} 時發生錯誤: {e}", flush=True)

                if not click_success:
                    print("⚠️ 所有自動點擊位置都驗證失敗", flush=True)
                    manual_click_needed = True

            else:
                print("⚠ 未找到紅色邊框", flush=True)
                manual_click_needed = True

        except _SkipUrbanPlanQuery:
            pass  # 道路用地跳過，不視為錯誤
        except Exception as e:
            print(f"自動點擊紅框時發生錯誤: {e}", flush=True)
            manual_click_needed = True

        # 如果自動點擊失敗，請求手動點擊
        if manual_click_needed and os.environ.get("LAND_HEADLESS") == "1":
            # 🔥 無頭(網頁版案件附件)沒人能手動點:絕不能把最後點錯的「鄰區」資料欄截進去/記成這筆的建蔽容積
            #    → 關掉資料欄、照常截圖,並回報需人工核對
            try:
                driver.execute_script("""
                    var cs = document.querySelectorAll('div.titleButton.close, button[title="關閉"]');
                    for (var i = 0; i < cs.length; i++) { cs[i].click(); }
                """)
                time.sleep(1)
            except Exception:
                pass
            print(f"WARN: 都市計畫圖點不到相同分區(應為「{expected_zone}」),截圖不含資料欄,建蔽容積請人工核對", flush=True)
            manual_click_needed = False
            skip_extract = True
        if manual_click_needed:
            print("=" * 39, flush=True)
            print("🔴 需要手動操作！", flush=True)
            print(f"請手動點擊地圖上的紅框區域（使用分區應為: {expected_zone}）", flush=True)
            print("然後按 Enter 繼續...", flush=True)
            print("=" * 39, flush=True)
            input()

        # 步驟 4: 擷取都市計畫圖街廓資訊並存到 JSON
        print("步驟 4: 擷取都市計畫圖街廓資訊...", flush=True)
        try:
            # 🔥 道路用地：跳過資料擷取與比對
            if is_road_only:
                print("ℹ 道路用地，跳過建蔽容積資料擷取與比對", flush=True)
                urban_plan_data = None
                raise _SkipUrbanPlanQuery
            if skip_extract:
                print("ℹ 點不到相同分區，不擷取畫面資料(避免記成鄰區的建蔽容積)", flush=True)
                urban_plan_data = None
                raise _SkipUrbanPlanQuery

            time.sleep(2)  # 等待彈窗出現

            # 使用 JavaScript 擷取整個頁面的文字內容
            page_text = driver.execute_script("return document.body.innerText;")

            # 🔥 改為收集多筆街廓資訊（用 MAPKEY 作為分隔標識）
            all_urban_plan_entries = []  # 收集所有街廓資訊
            current_entry = None  # 當前正在解析的資料

            def create_new_entry():
                """建立新的街廓資訊資料結構"""
                return {
                    '地段': f"{area}{section}",
                    '地號': lot_number,
                    '計畫區名稱': '',
                    '使用分區完整名稱': '',
                    '使用分區別名': '',
                    '建蔽率': '',
                    '容積率': '',
                    '參考面積': '',
                    '附帶條件': '',
                    'MAPKEY': ''
                }

            # 解析文字內容
            lines = page_text.split('\n')
            for line in lines:
                has_colon = ':' in line or '：' in line

                # 🔥 遇到「計畫區名稱」表示新的一筆資料開始
                if '計畫區名稱' in line and has_colon:
                    # 如果有前一筆資料，先儲存
                    if current_entry and current_entry.get('MAPKEY'):
                        all_urban_plan_entries.append(current_entry)
                    # 建立新的資料結構
                    current_entry = create_new_entry()
                    value = re.split('[：:]', line, 1)[-1].strip()
                    if value:
                        current_entry['計畫區名稱'] = value
                        print(f"   找到計畫區名稱: {value}", flush=True)

                # 以下欄位需要 current_entry 存在
                elif current_entry is not None:
                    # 尋找「使用分區完整名稱」
                    if '使用分區完整名稱' in line and has_colon:
                        value = re.split('[：:]', line, 1)[-1].strip()
                        if value:
                            current_entry['使用分區完整名稱'] = value
                            print(f"   找到使用分區完整名稱: {value}", flush=True)

                    # 尋找「使用分區別名」
                    elif '使用分區別名' in line and has_colon:
                        value = re.split('[：:]', line, 1)[-1].strip()
                        if value:
                            current_entry['使用分區別名'] = value
                            print(f"   找到使用分區別名: {value}", flush=True)

                    # 尋找「建蔽率」（文字）
                    elif '建蔽率' in line and has_colon:
                        value = re.split('[：:]', line, 1)[-1].strip()
                        # 移除「(文字)」等標註
                        value = re.sub(r'\(.*?\)', '', value).strip()
                        if value:
                            current_entry['建蔽率'] = value
                            print(f"   找到建蔽率: {value}", flush=True)

                    # 尋找「容積率」（文字）
                    elif '容積率' in line and has_colon:
                        value = re.split('[：:]', line, 1)[-1].strip()
                        # 移除「(文字)」等標註
                        value = re.sub(r'\(.*?\)', '', value).strip()
                        if value:
                            current_entry['容積率'] = value
                            print(f"   找到容積率: {value}", flush=True)

                    # 尋找「參考面積」
                    elif '參考面積' in line and has_colon:
                        value = re.split('[：:]', line, 1)[-1].strip()
                        # 移除「(平方公尺)」等標註
                        value = re.sub(r'\(.*?\)', '', value).strip()
                        if value:
                            current_entry['參考面積'] = value
                            print(f"   找到參考面積: {value}", flush=True)

                    # 尋找「附帶條件」
                    elif '附帶條件' in line and has_colon:
                        value = re.split('[：:]', line, 1)[-1].strip()
                        if value:
                            current_entry['附帶條件'] = value
                            print(f"   找到附帶條件: {value}", flush=True)

                    # 尋找「MAPKEY」
                    elif 'MAPKEY' in line and has_colon:
                        value = re.split('[：:]', line, 1)[-1].strip()
                        if value:
                            current_entry['MAPKEY'] = value
                            print(f"   找到MAPKEY: {value}", flush=True)

            # 🔥 最後一筆資料也要儲存
            if current_entry and current_entry.get('MAPKEY'):
                all_urban_plan_entries.append(current_entry)

            # 🔥 只留跟分區查詢相符的街廓：先前點錯(鄰區)的彈窗可能還留在網頁上，
            #    整頁文字會把它也讀進來 → 建蔽容積混進鄰區的(例：住5 60/420 混進文教區 40/240)
            if all_urban_plan_entries and expected_zone:
                _good = [e for e in all_urban_plan_entries
                         if e.get('使用分區完整名稱') and _zone_match(expected_zone, e['使用分區完整名稱'])]
                if _good and len(_good) < len(all_urban_plan_entries):
                    _drop = [e.get('使用分區完整名稱', '') for e in all_urban_plan_entries if e not in _good]
                    print(f"   [過濾] 丟掉不是「{expected_zone}」的街廓資訊：{'、'.join(_drop)}（點錯的鄰區彈窗）", flush=True)
                    all_urban_plan_entries = _good

            # 🔥 回傳所有街廓資訊（列表形式）
            if all_urban_plan_entries:
                print(f"✓ 已擷取 {len(all_urban_plan_entries)} 筆都市計畫圖街廓資訊", flush=True)
                # 🔥 最後把關：擷取到的分區若跟第一步的「使用分區」不同，大聲警告。
                #    （手動點擊的情況沒經過自動驗證，這裡再檢一次，免得建蔽容積抛錯卻沒人發現）
                try:
                    if expected_zone:
                        _bad = [e.get('使用分區完整名稱', '') for e in all_urban_plan_entries
                                if e.get('使用分區完整名稱')
                                and not _zone_match(expected_zone, e.get('使用分區完整名稱', ''))]
                        if _bad:
                            print("", flush=True)
                            print("⚠️ " + "=" * 56, flush=True)
                            print(f"⚠️  警告：擷取到的使用分區跟查詢結果不一致！", flush=True)
                            print(f"    分區查詢說是：{expected_zone}", flush=True)
                            print(f"    街廓資訊卻是：{'、'.join(_bad)}", flush=True)
                            print(f"    → 建蔽率/容積率可能是**鄰區**的，請務必人工核對！", flush=True)
                            print("⚠️ " + "=" * 56, flush=True)
                            print("", flush=True)
                except Exception:
                    pass
                urban_plan_data = all_urban_plan_entries  # 回傳列表
            else:
                print(f"⚠ 未找到都市計畫圖街廓資訊", flush=True)
                urban_plan_data = None

        except _SkipUrbanPlanQuery:
            pass  # 道路用地跳過，不視為錯誤
        except Exception as e:
            print(f"擷取都市計畫圖街廓資訊時發生錯誤: {e}", flush=True)
            import traceback
            traceback.print_exc()
            urban_plan_data = None

        # 步驟 5: 點擊比例尺選單,選擇 2500
        print("步驟 5: 設定地圖比例尺為 2500...", flush=True)
        try:
            scale_select_element = WebDriverWait(driver, 10).until(
                EC.presence_of_element_located((By.ID, "selScale"))
            )
            Select(scale_select_element).select_by_value("2500")
            print("✓ 已自動設定比例尺為 2500", flush=True)
            time.sleep(2)  # 等待地圖重新渲染
        except TimeoutException:
            print("⚠ 無法自動設定比例尺", flush=True)
            print("請手動點擊比例尺選單並選擇 2500,然後按 Enter 繼續...", flush=True)
            input()

        # 步驟 6: 截圖並存檔 PNG/PDF
        print("步驟 6: 截圖並存檔...", flush=True)

        # **新增：等待使用者調整網頁 (倒數計時 - 使用 print)**
        print("\033[93m請在接下來的 10 秒內，\n手動調整網頁縮放、移動地圖，以達到最佳截圖效果\033[0m", flush=True)
        countdown(10)

        # 定義 PNG 檔名
        png_filename = f"07_都市計畫圖-{area}{section}-{lot_number}.png"
        screenshot_path = os.path.join(png_dir, png_filename)

        # 保存截圖（只存 PNG，PDF 由最後 create_combined_pdf 統一合併）
        try:
            driver.save_screenshot(screenshot_path)
            print(f"✓ 都市計畫圖截圖已保存為 {screenshot_path}", flush=True)

            # 🔥 加入合併 PDF 用的清單（與「使用分區」截圖一同合併輸出）
            # 只 append PNG 路徑；identifiers 不再重覆 append，避免 PDF 檔名出現 859,859,...
            if png_files is not None:
                png_files.append(screenshot_path)

        except Exception as e:
            print(f"截圖時發生錯誤: {e}", flush=True)

        print("===== 都市計畫圖資詳細查詢流程完成 =====\n", flush=True)

        # 🔥 返回都市計畫圖資料
        return urban_plan_data

    except Exception as e:
        print(f"都市計畫圖資詳細查詢流程發生錯誤: {e}", flush=True)
        import traceback
        traceback.print_exc()
        return None

# 🔥 初始化頁面移到迴圈內每筆做（原本這裡先做一次是多餘的，會害縮放等動作跑兩次）

# 列表來收集所有 PNG 路徑和標識符
all_png_files = []
all_identifiers = []

# 🔥 列表來收集所有都市計畫資料
all_zone_data = []  # 收集所有「分區查詢資料」
all_urban_plan_data = []  # 收集所有「都市計畫圖街廓資訊」
skipped_plan_queries = []  # 🔥 記錄跳過都市計畫圖資查詢的資料

# 迴圈處理每一筆資料
for data in data_list:
    area, section, lot_number = data['area'], data['section'], data['lot_number']
    print(f"\033[96m處理資料: 區域 = {area}, 段 = {section}, 地號 = {lot_number}\033[0m", flush=True)
    
    # 重新載入頁面並初始化
    initialize_page(driver, url)

    # 土地使用分區查詢流程
    try:
        land_use_button = WebDriverWait(driver, 20).until(
            EC.element_to_be_clickable((By.XPATH, "//button[@title='土地使用分區查詢']"))
        )
        driver.execute_script("arguments[0].click();", land_use_button)
        print("點擊了【土地使用分區查詢】", flush=True)
    except TimeoutException:
        print("土地使用分區查詢按鈕無法點擊", flush=True)
        continue

    # 行政區選擇
    try:
        dist_select_element = WebDriverWait(driver, 20).until(
            EC.presence_of_element_located((By.ID, "DIST"))
        )
        Select(dist_select_element).select_by_visible_text(area)
        print(f"已選擇行政區: {area}", flush=True)
    except (TimeoutException, StaleElementReferenceException) as e:
        print(f"選擇行政區時發生錯誤: {e}", flush=True)
        continue

    # 地段選擇
    try:
        sect_select_element = WebDriverWait(driver, 20).until(
            EC.presence_of_element_located((By.ID, "SECT"))
        )
        sect_select = Select(sect_select_element)
        if not select_section_with_retry(sect_select, section, select_id="SECT"):
            print("地段選擇失敗，跳過該查詢", flush=True)
            continue
        # print(f"已選擇地段: {section}")
    except (TimeoutException, StaleElementReferenceException, NoSuchElementException) as e:
        print(f"選擇地段時發生錯誤: {e}", flush=True)
        continue

    # 填入地號
    try:
        lot_input_element = WebDriverWait(driver, 10).until(
            EC.presence_of_element_located((By.ID, "NUMBER"))
        )
        lot_input_element.clear()
        lot_input_element.send_keys(lot_number)
        print(f"已填入地號: {lot_number}", flush=True)
    except TimeoutException:
        print("填入地號時發生錯誤", flush=True)
        continue

    # 點擊查詢按鈕
    try:
        search_button = WebDriverWait(driver, 20).until(
            EC.element_to_be_clickable((By.XPATH, "//button[@type='button' and @class='btn btn-info btn-block']"))
        )
        driver.execute_script("arguments[0].click();", search_button)
        print("成功點擊查詢按鈕", flush=True)
    except TimeoutException:
        print("查詢按鈕無法點擊，跳過該查詢", flush=True)
        continue
    time.sleep(8)
    # 點擊查詢結果項目並加入左向右、右向左的比對
    try:
        target_title = f"{area}{section}{lot_number}"
        # print(f"嘗試點擊查詢結果項目: {target_title}", flush=True)

        # 列印查詢結果項目
        result_items = driver.find_elements(By.XPATH, "//ul[@id='searchResult']/li")
        result_found = False

        # 初次嘗試精確匹配「行政區 + 地段 + 地號」
        for item in result_items:
            title_text = item.get_attribute("title")
            # print(f"查詢結果項目: {title_text}", flush=True)
            if _norm_title(title_text) == _norm_title(target_title):   # 去空白再比(網站標題區名與段名間有空白)
                result_item = item
                result_found = True
                break

        # 若無法找到完整匹配，進行模糊匹配(只有唯一一筆符合才自動點,避免 2 號吃到 12/22)
        if not result_found:
            print(f"無法找到完整匹配，嘗試模糊比對: 以『行政區』開始並以『地號』結尾", flush=True)
            _fz = [item for item in result_items if _lot_tail_ok(item.get_attribute("title"), area, lot_number)]
            if len(_fz) == 1:
                result_item = _fz[0]
                result_found = True
                print(f"模糊比對找到匹配: {result_item.get_attribute('title')}", flush=True)
            elif len(_fz) > 1:
                print(f"模糊比對有 {len(_fz)} 筆符合，為避免選錯改由您手動選擇", flush=True)

        # 若無法找到任何匹配結果，提示手動操作
        if not result_found:
            # 🔥 先分清楚是「政府主機掛掉」還是真的比對不到，別讓使用者乾等
            _down, _why = kcg_mapserver_down()
            if _down:
                report_kcg_down(_why)
                break
            print(f"無法匹配到查詢結果項目: {target_title}", flush=True)
            print("請手動點擊目標項目，然後按 Enter 繼續...", flush=True)
            input()

        # 若找到匹配結果，嘗試點擊該項目
        else:
            try:
                WebDriverWait(driver, 20).until(
                    EC.element_to_be_clickable((By.XPATH, f"//ul[@id='searchResult']/li[@title='{result_item.get_attribute('title')}']"))
                )
                driver.execute_script("arguments[0].click();", result_item)
                print(f"成功點擊查詢結果: {result_item.get_attribute('title')}", flush=True)
            except TimeoutException:
                print(f"查詢結果項目無法點擊: {result_item.get_attribute('title')}", flush=True)
                print("請手動點擊目標項目，然後按 Enter 繼續...", flush=True)
                input()

    except Exception as e:
        print(f"點擊查詢結果項目時發生錯誤: {e}", flush=True)
        print("請手動點擊目標項目，然後按 Enter 繼續...", flush=True)
        input()

    # **新增：擷取土地使用分區查詢的彈出視窗資料**
    print("正在擷取土地使用分區資料(第一次)...", flush=True)

    # 🔥 在擷取資料前重新設定視窗大小（確保視窗位置正確）
    try:
        driver.set_window_size(urbangis_window_width, urbangis_window_height)
        driver.set_window_position(urbangis_window_x, urbangis_window_y)
    except:
        pass

    zone_data_1 = extract_zone_data(driver, area, section, lot_number)
    if zone_data_1:
        all_zone_data.append(zone_data_1)
        # 🔥 只有在成功取得使用分區時才顯示
        if zone_data_1.get('使用分區'):
            print(f"✓ 成功擷取分區查詢資料(第一次): 使用分區={zone_data_1.get('使用分區')}", flush=True)
        else:
            print("⚠️ 第一次查詢：未取得使用分區資料", flush=True)
    else:
        print("❌ 警告：第一次分區查詢資料擷取失敗！", flush=True)

    # 關閉分區查詢和查詢結果
    try:
        driver.execute_script("""
            var buttons = document.querySelectorAll('button[title="關閉"]');
            for (var i = 0; i < buttons.length; i++) {
                buttons[i].click();
            }
        """)
        print("已關閉分區查詢和查詢結果視窗", flush=True)
    except Exception as e:
        print(f"關閉分區查詢視窗時發生錯誤: {e}", flush=True)

    # 定位查詢流程
    try:
        # 先檢查按鈕是否存在
        toggle_buttons = driver.find_elements(By.XPATH, "//button[@type='button' and @aria-label='Toggle navigation']")

        if toggle_buttons:
            for idx, btn in enumerate(toggle_buttons):
                pass

        # 🔥 如果按鈕被隱藏，先用 JavaScript 讓它顯示
        if toggle_buttons and not toggle_buttons[0].is_displayed():
            driver.execute_script("arguments[0].style.display = 'block';", toggle_buttons[0])
            driver.execute_script("arguments[0].style.visibility = 'visible';", toggle_buttons[0])
            time.sleep(0.5)

        # 等待按鈕可點擊（增加等待時間）
        toggle_button = WebDriverWait(driver, 20).until(
            EC.presence_of_element_located((By.XPATH, "//button[@type='button' and @aria-label='Toggle navigation']"))
        )

        # 🔥 強制使用 JavaScript 點擊（不管按鈕是否顯示）
        try:
            driver.execute_script("arguments[0].click();", toggle_button)
            print("✓ 點擊了【功能表按鈕】(JavaScript)", flush=True)
        except Exception as e1:
            raise

        time.sleep(2)  # 🔥 增加等待時間，確保選單完全展開

        # 🔥 檢查功能表是否成功展開
        try:
            menu_element = driver.find_element(By.ID, "navbarSupportedContent")
            menu_display = driver.execute_script("return window.getComputedStyle(arguments[0]).display;", menu_element)
            menu_classes = menu_element.get_attribute("class")

            # 🔥 如果功能表沒有展開，強制展開
            if menu_display == 'none' or 'show' not in menu_classes:
                driver.execute_script("arguments[0].style.display = 'block';", menu_element)
                driver.execute_script("arguments[0].classList.add('show');", menu_element)
                time.sleep(1)
        except Exception as e:
            pass

    except TimeoutException as e:
        print(f"[ERROR] 功能表按鈕無法點擊 - TimeoutException: {e}", flush=True)

        # 嘗試截圖以協助診斷
        try:
            screenshot_path = os.path.join(png_dir, f"debug_menu_button_fail_{lot_number}.png")
            driver.save_screenshot(screenshot_path)
        except:
            pass

        continue
    except Exception as e:
        print(f"[ERROR] 功能表按鈕點擊時發生未預期錯誤: {e}", flush=True)
        continue

    try:
        # 先檢查所有可能的定位查詢按鈕
        locate_buttons = driver.find_elements(By.XPATH, "//div[contains(@class, 'function_xySearch_btn')]")

        for idx, btn in enumerate(locate_buttons):
            pass

        # 嘗試找到並點擊定位查詢按鈕
        locate_search_button = WebDriverWait(driver, 20).until(
            EC.presence_of_element_located((By.XPATH, "//div[@class='m-2 font-weight-bold hoverHand function_xySearch_btn' and text()='定位查詢']"))
        )

        # 🔥 如果按鈕不可見，強制顯示
        if not locate_search_button.is_displayed():
            driver.execute_script("arguments[0].style.display = 'block';", locate_search_button)
            driver.execute_script("arguments[0].style.visibility = 'visible';", locate_search_button)
            driver.execute_script("arguments[0].style.opacity = '1';", locate_search_button)
            time.sleep(0.5)

        driver.execute_script("arguments[0].click();", locate_search_button)
        print("✓ 點擊了【定位查詢】", flush=True)

        driver.execute_script("document.getElementById('navbarSupportedContent').style.display = 'none';")
        print("✓ 已隱藏功能表選單", flush=True)
        time.sleep(1)

    except TimeoutException as e:
        print(f"[ERROR] 定位查詢按鈕無法點擊 - TimeoutException: {e}", flush=True)

        # 檢查功能表是否已展開
        try:
            menu_element = driver.find_element(By.ID, "navbarSupportedContent")
            menu_display = driver.execute_script("return window.getComputedStyle(arguments[0]).display;", menu_element)
        except:
            pass

        # 截圖診斷
        try:
            screenshot_path = os.path.join(png_dir, f"debug_locate_button_fail_{lot_number}.png")
            driver.save_screenshot(screenshot_path)
        except:
            pass

        continue
    except Exception as e:
        print(f"[ERROR] 定位查詢按鈕點擊時發生未預期錯誤: {e}", flush=True)
        continue

    try:
        dropdown = WebDriverWait(driver, 20).until(
            EC.presence_of_element_located((By.ID, "funcItemList"))
        )
        Select(dropdown).select_by_visible_text("地籍")
        print("點擊了'地籍'", flush=True)
    except TimeoutException:
        print("地籍選項無法點擊", flush=True)
        continue

    # 選擇行政區和地段、地號
    try:
        # 行政區選擇部分
        # print(f"開始選擇行政區: {area}", flush=True)
        area_select_element = WebDriverWait(driver, 20).until(
            EC.presence_of_element_located((By.ID, "DIST05"))
        )
        area_select = Select(area_select_element)
        area_select.select_by_visible_text(area)
        print(f"定位查詢 - 已選擇行政區: {area}", flush=True)

        # 地段選擇部分
        # print(f"開始選擇地段: {section}", flush=True)
        section_select_element = WebDriverWait(driver, 20).until(
            EC.presence_of_element_located((By.ID, "SECT05"))
        )
        section_select = Select(section_select_element)
        if not select_section_with_retry(section_select, section, select_id="SECT05"):
            print("地段選擇失敗", flush=True)
            continue

        # 填入地號部分
        try:
            # print(f"開始填入地號: {lot_number}", flush=True)
            lot_input_element = WebDriverWait(driver, 20).until(
                EC.presence_of_element_located((By.ID, "NUMBER05"))
            )
            
            # 清除並填入地號，重試機制以確保填入成功
            for attempt in range(3):
                lot_input_element.clear()
                lot_input_element.send_keys(lot_number)
                time.sleep(1.5)  # 等待輸入穩定
                
                # 確認地號已成功填入
                filled_lot_number = lot_input_element.get_attribute("value")
                if filled_lot_number == lot_number:
                    print(f"成功填入地號: {lot_number}", flush=True)
                    break
                else:
                    print(f"地號填入失敗，重試中 ({attempt + 1}/3)...", flush=True)
            else:
                print(f"地號填入失敗，無法確認地號: {lot_number}", flush=True)
                continue

        except TimeoutException:
            print("地號欄位載入超時", flush=True)
            continue

    except TimeoutException:
        print("行政區、地段或地號欄位載入超時", flush=True)
        continue

    # 點擊定位查詢的「查詢」按鈕
    try:
        # print("試著點擊定位查詢的查詢按鈕", flush=True)

        # 確認查詢按鈕是否出現並可點擊
        search_button = WebDriverWait(driver, 20).until(
            EC.element_to_be_clickable(
                (By.XPATH, "//div[@id='UBA030100_TOP']//button[@id='searchBtn' and contains(@class, 'btn-info')]")
            )
        )
        
        # 使用 JavaScript 點擊查詢按鈕
        driver.execute_script("arguments[0].click();", search_button)
        print("成功點擊定位查詢按鈕")
    except TimeoutException:
        print("定位查詢的查詢按鈕未出現或無法點擊，重試中...")
        continue  # 若按鈕無法點擊則跳過當前查詢
    except Exception as e:
        print(f"定位查詢按鈕操作過程中發生錯誤: {e}", flush=True)

    # 點擊查詢結果項目並加入手動點擊提示
    try:
        # 等待查詢結果區塊出現
        WebDriverWait(driver, 20).until(
            EC.presence_of_element_located((By.ID, "UBA030100_BOTTOM"))
        )

        # 格式化查詢結果的識別資訊
        target_title = f"{area}{section}{lot_number}"
        # print(f"嘗試點擊查詢結果項目: {target_title}", flush=True)

        # 🔥 等查詢結果真的出現（原本抓了就比，結果清單還沒載入就會誤判“比對不到”）
        result_items = []
        _rdl = time.time() + 15
        while time.time() < _rdl:
            result_items = driver.find_elements(By.XPATH, "//div[@id='UBA030100_BOTTOM']//ul[@id='searchResult']/li")
            if result_items:
                break
            time.sleep(0.8)

        _titles = []
        for item in result_items:
            try:
                _titles.append(item.get_attribute("title") or "")
            except Exception:
                _titles.append("")

        result_found = False
        # (1) 精確比對
        for item, title_text in zip(result_items, _titles):
            if _norm_title(title_text) == _norm_title(target_title):   # 去空白再比(網站標題「鳳山區 勝利段2」)
                result_item = item
                result_found = True
                break

        # (2) 造字容錯：結果項目的罕用字可能是問號/造字碼（等長）
        if not result_found:
            _ri = _match_section_with_rare_char(target_title, _titles, quiet=True)
            if _ri is not None:
                result_item = result_items[_ri]
                result_found = True
                print(f"造字容錯比對找到：{_disp_rare(_titles[_ri])}", flush=True)

        # (3) 模糊比對：以『行政區』開頭、以『地號』結尾
        #     （分區查詢已驗證有效：造字有時是整個消失，例「大寮區磚子段4884」少了一個字）
        if not result_found:
            _cands = [(i, t) for i, t in enumerate(_titles)
                      if t and _lot_tail_ok(t, area, lot_number)]   # 地號前一字不可是數字/-(2 號別吃到 12、22)
            if len(_cands) == 1:
                result_item = result_items[_cands[0][0]]
                result_found = True
                print(f"模糊比對找到匹配：{_disp_rare(_cands[0][1])}", flush=True)
            elif len(_cands) > 1:
                print(f"模糊比對有 {len(_cands)} 筆符合，為避免選錯改由您手動選擇", flush=True)

        if not result_found:
            if _titles:
                print(f"查詢結果共 {len(_titles)} 筆，都對不上目標「{target_title}」：", flush=True)
                for _t in _titles[:10]:
                    print(f"    {_disp_rare(_t)}", flush=True)
            # 🔥 先分清楚是「政府主機掛掉」還是真的比對不到
            _down, _why = kcg_mapserver_down()
            if _down:
                report_kcg_down(_why)
                break
            # 若無法比對到結果，暫停並提示使用者手動點擊
            print(f"無法自動匹配到查詢結果項目: {target_title}", flush=True)
            print("請手動點擊目標項目，然後按 Enter 繼續...", flush=True)
            input()
        else:
            # 確保查詢結果項目可點擊
            try:
                WebDriverWait(driver, 20).until(
                    EC.element_to_be_clickable(result_item)
                )
                driver.execute_script("arguments[0].click();", result_item)
                print(f"成功點擊查詢結果: {_disp_rare(result_item.get_attribute('title'))}", flush=True)
            except TimeoutException:
                print(f"查詢結果項目 {target_title} 無法點擊", flush=True)
                print("請手動點擊目標項目，然後按 Enter 繼續...", flush=True)
                input()

    except Exception as e:
        print(f"點擊查詢結果項目時發生錯誤: {e}")
        print("請手動點擊目標項目，然後按 Enter 繼續...", flush=True)
        input()

    # **新增：擷取定位查詢的彈出視窗資料**
    print("正在擷取定位查詢資料(第二次)...", flush=True)
    zone_data_2 = extract_zone_data(driver, area, section)

    # 🔥 檢查是否為「都市計畫外」
    is_outside_urban_plan = False
    if zone_data_2:
        all_zone_data.append(zone_data_2)
        zone_name = zone_data_2.get('使用分區', '')

        # 🔥 判斷是否為「都市計畫外」
        if '都市計畫外' in zone_name or '非都市' in zone_name:
            is_outside_urban_plan = True
            print(f"✓ 成功擷取分區查詢資料(第二次): 使用分區={zone_name}", flush=True)
            print(f"\033[93m⚠️ 偵測到「{zone_name}」，將跳過都市計畫圖資詳細查詢流程\033[0m", flush=True)
        elif zone_name:
            print(f"✓ 成功擷取分區查詢資料(第二次): 使用分區={zone_name}", flush=True)
        else:
            print("⚠️ 第二次查詢：未取得使用分區資料", flush=True)
    else:
        print("❌ 警告：第二次分區查詢資料擷取失敗！", flush=True)

    # 呼叫 finalize_query 並傳入當前資料
    finalize_query(driver, area, section, lot_number, png_dir, all_png_files, all_identifiers)

    # **新增:都市計畫圖資詳細查詢流程(在截圖完成後執行)**
    # 🔥 只有在非「都市計畫外」時才執行
    if not is_outside_urban_plan:
        urban_plan_data = query_urban_planning_details(
            driver, area, section, lot_number, png_dir,
            png_files=all_png_files
        )
        if urban_plan_data:
            # 🔥 urban_plan_data 現在是列表，展開加入
            if isinstance(urban_plan_data, list):
                all_urban_plan_data.extend(urban_plan_data)
            else:
                all_urban_plan_data.append(urban_plan_data)
    else:
        # 🔥 記錄跳過的資料，稍後在 PDF 生成後顯示
        skipped_plan_queries.append(f"{area}{section}-{lot_number}")

# 迴圈結束後，生成合併的 PDF
create_combined_pdf(all_png_files, all_identifiers, basic_data_dir)

# 🔥 顯示跳過都市計畫圖資查詢的訊息
if skipped_plan_queries:
    print(f"\033[93m⏩ 已跳過都市計畫圖資詳細查詢流程\033[0m\n", flush=True)

# 🔥 統一儲存所有都市計畫資料為一個 JSON 檔案
print("\n===== 儲存都市計畫資料 =====", flush=True)
try:
    # 🔥 過濾掉空資料：地號為空就過濾掉（地號是必要欄位）
    filtered_zone_data = []
    for zone_data in all_zone_data:
        # 🔥 地號必須有值
        if zone_data.get('地號', '').strip():
            filtered_zone_data.append(zone_data)
        else:
            print(f"   [過濾] 跳過空的分區查詢資料（地號為空）", flush=True)

    # 🔥 過濾掉空的都市計畫圖街廓資訊：地號為空就過濾掉（地號是必要欄位）
    filtered_urban_plan_data = []
    for urban_data in all_urban_plan_data:
        # 🔥 地號必須有值
        if urban_data.get('地號', '').strip():
            filtered_urban_plan_data.append(urban_data)
        else:
            print(f"   [過濾] 跳過空的都市計畫圖街廓資訊（地號為空）", flush=True)

    combined_data = {
        '分區查詢資料': filtered_zone_data,
        '都市計畫圖街廓資訊': filtered_urban_plan_data
    }

    json_filename = "都市計畫資料彙整.json"
    json_path = os.path.join(other_data_dir, json_filename)

    with open(json_path, 'w', encoding='utf-8') as f:
        json.dump(combined_data, f, ensure_ascii=False, indent=2)

    print(f"✓ 已儲存都市計畫資料至: {json_path}", flush=True)
    print(f"   分區查詢資料: {len(filtered_zone_data)} 筆（已過濾 {len(all_zone_data) - len(filtered_zone_data)} 筆空資料）", flush=True)
    print(f"   都市計畫圖街廓資訊: {len(filtered_urban_plan_data)} 筆（已過濾 {len(all_urban_plan_data) - len(filtered_urban_plan_data)} 筆空資料）", flush=True)
except Exception as e:
    print(f"儲存都市計畫資料時發生錯誤: {e}", flush=True)
    import traceback
    traceback.print_exc()

# print("查詢完成，關閉瀏覽器", flush=True)
driver.quit()

def notify_main_program():
    print("高雄都市計畫已完成執行", flush=True)

if __name__ == "__main__":
    try:
        # 子程式的主要邏輯
        # 在這裡執行子程式的操作，例如表單填寫和資料處理
        pass  # print("執行高雄都市計畫主要邏輯", flush=True)

    except Exception as e:
        print(f"高雄都市計畫執行過程中發生錯誤: {e}", flush=True)
    finally:
        # 在結尾通知主程式
        notify_main_program()