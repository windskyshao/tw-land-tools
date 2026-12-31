"""行銷簡報產生器(大樓版)：讀案件資料夾 → 挑照片 → 產生 16:9 不動產行銷報告 PPTX

資料來源：4.其他相關/data_final.json(物件編輯器)、0.謄本 建物測量成果圖 PDF、2.照片(案件資料夾＋上次匯出的資料夾)、
3.行情 實價截圖、4.其他相關/gui_map_screenshot.png(位置圖)、通訊錄.xlsx(承辦人電話)。

照過去做行銷簡報踩過的雷內建：
- 圖片事先用 PIL 裁成框的比例再放(不用 PowerPoint 裁切 srcRect，iPad/iPhone 會顯示不出來)；從零建檔 → 關聯編號連號
- 配色明亮(天空藍＋金)，不用黑底；字大(長輩看得清楚)
- 照片自動轉正(EXIF)＋微提亮

用法：python marketing_deck.py --case-dir <案件資料夾> --base-dir <主程式資料夾>
"""
import os
import re
import math
import sys
import glob
import shutil
import json
import argparse
import tempfile
from datetime import datetime

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
# 打包版 python_embedded 有 python39._pth → 不自動加腳本目錄，要自己加才 import 得到同資料夾模組
if SCRIPT_DIR not in sys.path:
    sys.path.insert(0, SCRIPT_DIR)

from PIL import Image, ImageOps, ImageEnhance
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn

# 12-14 使用者：公司名一律「富住通商用不動產」(不分店)；電話用承辦人那一店的(lookup_phones 依通訊錄店別換掉 COMPANY_TEL)
COMPANY = "富住通商用不動產"
HQ_TEL = "07-382-7999"                   # 找不到店別/那一店沒電話時用
COMPANY_TEL = HQ_TEL
DEV_CODES = []                 # 12-31 開發人員(承辦人)員工編號，lookup_phones 時從通訊錄帶(封面用)
# 店別 → 店電話(程式內備援，12-14 使用者提供)；通訊錄最上面店別列旁邊填了電話會優先用
STORE_TEL = {"至聖店": "07-557-0211", "中正店": "07-226-9777", "鳳山店": "07-382-7999",
             "楠梓店": "07-361-9797", "新興店": "07-225-5858", "台南店": "06-293-9666"}
OLD_COMPANY = "富住通不動產"             # 舊簡報上的公司名(分享給同事時順便改成新的)
FONT = "Microsoft JhengHei"

# 配色：天空藍＋金(高端、明亮，給長輩看不用黑底)
SKY = RGBColor(0x3E, 0x83, 0xB6)
SKY_DK = RGBColor(0x2B, 0x57, 0x79)
NUM = RGBColor(0x2C, 0x6C, 0x9E)
GOLD = RGBColor(0xB8, 0x8E, 0x3E)
GOLD_DK = RGBColor(0xA2, 0x7A, 0x2C)
INK = RGBColor(0x38, 0x46, 0x4F)
BG = RGBColor(0xF6, 0xFB, 0xFE)
PANEL = RGBColor(0xEA, 0xF5, 0xFC)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
LINE = RGBColor(0xC9, 0xDC, 0xEB)

# 版面用「設計座標」(13.333x7.5 吋)寫，輸出時依頁面大小換算(A4 橫式為預設，印 A4 滿版)
SW, SH = Inches(13.333), Inches(7.5)
PAGES = {"a4l": ("A4 橫式", 11.693, 8.268), "169": ("螢幕 16:9", 13.333, 7.5), "a4p": ("A4 直式", 8.268, 11.693)}
# 挑版面畫面用：(名稱, 說明, 寬, 高, 可用)
PAGE_CHOICES = [("a4l", "A4 橫式", "印成 A4 滿版（建議）", 297, 210, True),
                ("169", "螢幕 16:9", "電視、投影機播放", 16, 9, True),
                ("a4p", "A4 直式", "直式照片多、直式 DM", 210, 297, True)]
# 版型(依物件型式)：key → (圖示, 名稱, 適用, 包含頁面, 可用)
TEMPLATES = {
    "building": ("🏢", "大樓・華廈", "公寓、華廈、大樓、套房", "封面・基本資料・總覽・成果圖・室內・景觀・公設・行情", True),
    # 透天店面算透天(一整棟)；店面・商辦是大樓一樓店面、辦公室(使用者 11-11：兩個都叫「店面」分不清)
    "villa": ("🏠", "透天・別墅", "透天厝、透天店面、別墅", "滿版封面・物件亮點・樓層配置・周邊機能・街景（不用公司外框）", True),
    # 店面、商辦分開(使用者 11-11)：店面看面寬臨路、商圈、適合行業；商辦多在大樓，看樓層坪數、管理、車位，沒有面寬
    "shop": ("🏪", "店面", "一樓店面、騎樓店面、店舖", "滿版封面・面寬臨路・適合行業・商圈・街景（不用公司外框）", True),
    "office": ("🏬", "商辦", "辦公室、商辦大樓、辦公大樓", "封面・基本資料(管理費、公設比)・總覽・成果圖・辦公空間・景觀", True),
    "factory": ("🏭", "工業・廠房", "廠房、廠辦、倉庫、工業用地", "滿版實景・分割方案・交通・法規・周邊廠商・團隊", True),
    # 土地、農地合併成一個版型：農牧用地/農業區自動加「農地資訊(農舍條件)」頁、面積加寫公頃
    "land": ("🗺", "土地", "建地、重劃區土地、農地、田地", "滿版空拍・地籍・使用分區・開發試算或農舍條件・利多消息", True),
}
TEMPLATE_ALIAS = {"farm": "land"}       # 舊設定存的「農地」版 → 土地版


def is_farm(d):
    """農牧用地(非都市)或都市計畫農業區 → 土地版做成農地內容"""
    return bool(re.search(r"農牧|養殖|農業區", f'{d.get("非都市土地使用地類別", "")} {d.get("都市土地使用分區", "")}'))


def suggest_template(kind, zone="", use=""):
    """依物件編輯器的「型式」建議版型；使用分區是工業區/丁建也算工業版。
    use＝「用途」：大樓裡的辦公室、一樓店面型式寫「大樓」，要看用途才分得出商辦、店面(透天店面仍走透天版)"""
    k = str(kind or "")
    u = str(use or "")
    if not re.search(r"透天|別墅|墅|土地|建地|廠|倉庫|農|田", k):
        if re.search(r"辦公|商辦|寫字樓", u):
            return "office"
        if "店" in u:
            return "shop"
    if re.search(r"工業|丁種", str(zone or "")) and not re.search(r"透天|大樓|華廈|公寓", k):
        return "factory"
    if re.search(r"農牧|農業區", str(zone or "")) and not re.search(r"透天|大樓|華廈|公寓|廠", k):     # 型式只寫「土地」的農地
        return "land"
    for key, words in (("factory", ("廠", "倉庫")), ("land", ("土地", "建地", "農", "田")),
                       ("villa", ("透天", "別墅", "墅")), ("office", ("辦公", "商辦", "寫字樓")),
                       ("shop", ("店面", "店舖", "店"))):
        if any(w in k for w in words):
            return key
    return "building"
SX = SY = 1.0                      # 設計座標 → 實際頁面 的縮放(由 set_page 設定)
REAL_W, REAL_H = SW, SH


PAGE_TAG = {"a4l": "A4橫式", "169": "16：9", "a4p": "A4直式"}   # 12-02：檔名加版面，各版面各存一份、互不覆蓋
# 12-03 使用者：16比9 改寫 16:9 → Windows 檔名不能用半形冒號，用全形「：」(看起來一樣)；12-02 做的「16比9」檔照樣認得
LEGACY_TAGS = {"16比9": "16：9"}
PNG_PERSONAL, PNG_SHARE = "個人版圖片", "分享版圖片"


def set_page(key):
    global SX, SY, REAL_W, REAL_H, SW, SH, FOOTER_Y, PAGE_KEY
    PAGE_KEY = key if key in PAGES else "a4l"      # 12-17 照片頁選的排法依版面分開記
    SW, SH, FOOTER_Y = _DESIGN                 # A4 直式做完會改掉這幾個(一次做好幾種版面時要先還原)
    _, w, h = PAGES.get(key, PAGES["a4l"])
    REAL_W, REAL_H = Inches(w), Inches(h)
    SX, SY = REAL_W / SW, REAL_H / SH


# 色系：key → 名稱、說明、頁首漸層(左,右)、頁尾漸層(左,右)、主色、深色、數字色、頁底、卡片底、框線
# 富住通原色用公司外框圖(頁首藍→粉)；其它色系依同樣版面重畫漸層，LOGO/標語照貼
THEMES = {
    "fzt": dict(name="富住通原色", desc="藍粉漸層・公司公版", head=None, foot=None,
                sky="3E83B6", sky_dk="2B5779", num="2C6C9E", bg="F6FBFE", panel="EAF5FC", line="C9DCEB"),
    "navy": dict(name="經典深藍", desc="沉穩專業・公司套板色", head=("1E317E", "497DAD"), foot=("1E317E", "497DAD"),
                 sky="497DAD", sky_dk="1E317E", num="2A4A96", bg="F5F8FC", panel="E8EEF7", line="C5D2E6"),
    "warm": dict(name="香檳暖金", desc="明亮溫暖・豪宅長輩", head=("B8641E", "E2BC86"), foot=("8A5A2E", "C9A06A"),
                 sky="C07A35", sky_dk="6B4A2B", num="9A5B22", bg="FBF7F1", panel="F5ECDF", line="E5D3B8"),
    "green": dict(name="森林綠", desc="自然清新・土地農地", head=("2E6B47", "86B97C"), foot=("245C3B", "5E9A6C"),
                  sky="3E8E5E", sky_dk="245C3B", num="2F7A4E", bg="F5FAF6", panel="E6F2E9", line="C3DEC9"),
    "slate": dict(name="都會灰藍", desc="簡約俐落・廠辦店面", head=("37474F", "8FA4AF"), foot=("263238", "607D8B"),
                  sky="546E7A", sky_dk="263238", num="455A64", bg="F6F8F9", panel="ECEFF1", line="CFD8DC"),
}
THEMES["street"] = dict(name="炭灰琥珀", desc="店面街邊・透天專用(不用公司外框)", head=None, foot=None,
                        sky="B45309", sky_dk="1F2933", num="B45309", bg="FAF7F2", panel="F1ECE4", line="E2DACD")
THEMES["ind"] = dict(name="工業咖啡", desc="工業地產團隊・沉穩大地色", head=("3A3532", "85705A"), foot=("3A3532", "85705A"),
                     sky="85705A", sky_dk="33302E", num="6B5844", bg="FAF7F3", panel="F1EADF", line="DDD0BE")
THEME = "fzt"


COVER_STYLE = "A"          # 土地版封面樣式(A 底部漸層/B 左側直欄/C 上照片下白卡/D 左下小卡)，步驟①選


def set_theme(key):
    """換色系：改掉全域配色(版面程式都讀這幾個常數)"""
    global THEME, SKY, SKY_DK, NUM, BG, PANEL, LINE
    THEME = key if key in THEMES else "fzt"
    t = THEMES[THEME]
    SKY, SKY_DK, NUM, BG, PANEL, LINE = (RGBColor.from_string(t[k]) for k in ("sky", "sky_dk", "num", "bg", "panel", "line"))


def _X(v):
    return int(v * SX)


def _Y(v):
    return int(v * SY)
IMG_EXT = (".jpg", ".jpeg", ".png", ".webp", ".bmp")

# 照片分類(挑照片視窗的下拉選單)；依檔名關鍵字猜
LAYOUT_CAT = "格局平面圖"      # 不是照片頁：每張自己一頁「格局平面圖」(左圖右重點)，放在照片頁前面
STREET_CAT = "周邊街景"
EXT_CAT = "標的外觀"          # 原「大樓外觀」：透天、店面也適用(舊設定讀進來自動換名)
SHOP_CAT = "店面空間"
OTHER_CAT = "其他相關"        # 12-09 使用者：附近實登物件的外觀照之類(不是標的本身)→ 照片頁最後自己一頁
CATS = ["封面", "空拍", EXT_CAT, STREET_CAT, "廠房內部", "卸貨區", "辦公室", "騎樓", SHOP_CAT, "大廳公設",
        "客廳", "廳堂", "餐廳廚房", "臥室", "書房", "和室", "佛堂", "衛浴", "儲藏室", "樓梯間", "其他空間",
        "陽台景觀", "前後陽台", "頂樓露台", "庭院", "車位", "車庫",
        "基地現況", "臨路・道路", "地界・界樁", "周邊建物", "地上物・農作物", "水圳・灌溉", OTHER_CAT,
        LAYOUT_CAT, "不使用"]
# 土地版的照片分類(沒有建物：不列客廳、臥室…)；選單跟著版型換
LAND_CATS = ["封面", "空拍", "基地現況", "臨路・道路", "地界・界樁", "周邊建物", "地上物・農作物", "水圳・灌溉", STREET_CAT]
CAT_RENAME = {"大樓外觀": EXT_CAT}
CAT_SEP = "──────────"       # 下拉選單裡的分隔線(選到會自動退回)，把「格局平面圖」跟照片分類隔開
_BUILDING_CATS = [c for c in CATS[:-2] if c not in LAND_CATS or c in ("封面", "空拍", STREET_CAT)]   # 含 OTHER_CAT(在最後)
CAT_MENU = _BUILDING_CATS + [CAT_SEP, LAYOUT_CAT, CAT_SEP, "不使用"]
LAND_CAT_MENU = LAND_CATS + [OTHER_CAT, CAT_SEP, "不使用"]


# 店面、商辦不是住家：選單不列臥室、和室、佛堂…(真的有也能放「其他空間」)
SHOP_CAT_MENU = ["封面", "空拍", EXT_CAT, "騎樓", SHOP_CAT, STREET_CAT, "辦公室", "其他空間", "衛浴", "儲藏室",
                 "樓梯間", "頂樓露台", "大廳公設", "車位", "車庫", OTHER_CAT, CAT_SEP, LAYOUT_CAT, CAT_SEP, "不使用"]
OFFICE_CAT_MENU = ["封面", "空拍", EXT_CAT, "大廳公設", "辦公室", "其他空間", "衛浴", "儲藏室", "陽台景觀", "前後陽台",
                   "頂樓露台", "車位", "車庫", STREET_CAT, OTHER_CAT, CAT_SEP, LAYOUT_CAT, CAT_SEP, "不使用"]


def cat_menu(template):
    return {"land": LAND_CAT_MENU, "farm": LAND_CAT_MENU, "shop": SHOP_CAT_MENU,
            "office": OFFICE_CAT_MENU}.get(template, CAT_MENU)


_GUESS = [
    # 12-16：格局平面圖排第一 —「辦公室平面圖」「廠房配置圖」「店面格局」不要被分成辦公室/廠房內部/店面照片
    (LAYOUT_CAT, ("平面圖", "格局", "配置圖", "floorplan", "floor_plan", "layout")),
    ("地界・界樁", ("界樁", "地界", "鑑界", "界址")),
    ("水圳・灌溉", ("水圳", "灌溉", "溝渠")),
    ("地上物・農作物", ("地上物", "農作", "作物", "果樹")),
    ("臨路・道路", ("臨路", "路寬", "農路")),
    ("基地現況", ("基地", "土地現況", "空地")),
    ("空拍", ("空拍", "航拍", "drone")),
    (EXT_CAT, ("廠房外觀", "廠外")),
    ("卸貨區", ("卸貨", "碼頭", "貨櫃", "裝卸")),
    ("廠房內部", ("廠房", "廠內", "倉庫", "機台", "天車", "樑下")),
    ("辦公室", ("辦公",)),
    (STREET_CAT, ("街景", "周邊", "週邊", "街道", "路口", "巷口", "商圈", "street")),
    ("車庫", ("車庫", "garage")),
    ("車位", ("停車", "車位", "車道", "parking")),
    ("騎樓", ("騎樓",)),
    (SHOP_CAT, ("店面", "店內", "營業", "門市", "櫃台", "櫃檯", "shop", "store")),
    ("佛堂", ("佛堂", "神明", "神桌", "祖先", "公媽", "佛廳")),
    ("廳堂", ("廳堂", "正廳", "大廳堂")),
    ("書房", ("書房", "書桌", "study")),
    ("和室", ("和室", "榻榻米")),
    ("儲藏室", ("儲藏", "儲物", "置物", "收納")),
    ("樓梯間", ("樓梯", "梯間", "stair")),
    ("頂樓露台", ("頂樓", "屋頂", "露台", "rooftop")),
    ("庭院", ("庭院", "花園", "院子", "前院", "後院", "garden")),
    ("前後陽台", ("洗衣", "工作陽台", "前陽台", "後陽台", "生活陽台")),
    ("其他空間", ("更衣", "玄關", "走道", "夾層")),
    ("衛浴", ("浴", "衛", "廁", "bath")),
    ("餐廳廚房", ("廚", "餐", "kitchen")),
    ("客廳", ("客廳", "客餐", "起居", "living")),
    ("臥室", ("臥", "房間", "主臥", "bedroom")),
    ("陽台景觀", ("景觀", "視野", "夜景", "view")),
    ("前後陽台", ("陽台", "balcony")),             # 沒提到景觀的陽台 = 前/後陽台(不是每個陽台都有景觀)
    ("大廳公設", ("大廳", "公設", "健身", "ktv", "泳池", "中庭", "信箱", "交誼", "lobby", "gym")),
    (EXT_CAT, ("外觀", "大樓", "建築", "門面", "facade")),
]


LOG_HOOKS = []          # 12-17 整份預覽：行銷簡報視窗要即時顯示做到哪


_LOG_Q = None


def _log_writer():
    """訊息送給主程式(stdout 管線)的工作在另一條執行緒：主程式一時沒讀(畫面忙)，管線滿了也只卡這條，
    簡報照樣做(12-18 使用者：預覽卡在「勾選的照片已另存…」不動，視窗、主程式訊息欄都停在同一行)"""
    global _LOG_Q
    if _LOG_Q is not None:
        return _LOG_Q
    import queue
    import threading
    import atexit
    q = queue.Queue()

    def run():
        while True:
            m = q.get()
            try:
                print(m, flush=True)
            except Exception:
                pass
            q.task_done()

    threading.Thread(target=run, daemon=True).start()

    def drain():                                 # 程式結束前把還沒送出去的送完(最多等 5 秒)
        import time as _t
        t0 = _t.time()
        while q.unfinished_tasks and _t.time() - t0 < 5:
            _t.sleep(0.05)
    atexit.register(drain)
    _LOG_Q = q
    return q


def log(msg):
    for h in list(LOG_HOOKS):                    # 先更新視窗(不會卡)，再送給主程式
        try:
            h(msg)
        except Exception:
            pass
    _log_writer().put(msg)


# ---------------------------------------------------------------- 資料
def _fw2hw(s):
    """全形數字/字母 → 半形"""
    return "".join(chr(ord(c) - 0xFEE0) if "０" <= c <= "９" or "Ａ" <= c <= "Ｚ" or "ａ" <= c <= "ｚ" else c for c in str(s or ""))


def _num(v, default=None):
    try:
        return float(str(v).replace(",", "").strip())
    except (TypeError, ValueError):
        return default


def _fmt_money_wan(v):
    n = _num(v)
    if n is None:
        return str(v or "")
    return f"{n:,.0f}" if n == int(n) else f"{n:,.4f}".rstrip("0").rstrip(".")      # 6.25 萬不要變 6.2；月租 4.3236 萬照寫


_CN = {"一": 1, "二": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9, "十": 10}


def _cn_int(s):
    """十二 → 12、二十三 → 23、7 → 7(括號裡是建號/門牌，不算)"""
    s = re.sub(r"[（(].*?[）)]", "", _fw2hw(s))
    m = re.search(r"\d+", s)
    if m:
        return int(m.group())
    s = re.sub(r"[^一二三四五六七八九十]", "", s)
    if not s:
        return None
    if "十" in s:
        a, _, b = s.partition("十")
        return (_CN.get(a, 1) if a else 1) * 10 + (_CN.get(b, 0) if b else 0)
    return _CN.get(s[0])


def find_export_dir(case_dir, base_dir):
    """物件編輯器「匯出」過的資料夾(照片常放那邊)：先看這一件自己的匯出紀錄；舊版才用 config.json(只記最後一件)"""
    try:
        import case_export
        ex = case_export.find(case_dir)
        if ex and os.path.isdir(ex.get("path") or ""):
            return ex["path"]
    except Exception:
        pass
    for root in (base_dir, os.path.dirname(case_dir)):
        try:
            with open(os.path.join(root, "config.json"), "r", encoding="utf-8") as f:
                es = json.load(f).get("export_settings") or {}
        except Exception:
            continue
        cur = os.path.normcase(os.path.abspath(es.get("current_folder") or ""))
        d = os.path.join(es.get("last_export_path") or "", es.get("last_archive_name") or "")
        if es.get("last_archive_name") and cur == os.path.normcase(os.path.abspath(case_dir)) and os.path.isdir(d):
            return d
    # 對不上 → 用案件資料夾名稱(地段-地號)在上次匯出的上層找同名開頭的資料夾
    return None


def load_case(case_dir, base_dir):
    exp = find_export_dir(case_dir, base_dir)
    cands = [os.path.join(case_dir, "4.其他相關", "data_final.json")]
    if exp:
        cands.append(os.path.join(exp, "4.其他相關", "data_final.json"))
    cands = [p for p in cands if os.path.exists(p)]
    if not cands:
        raise SystemExit("找不到 data_final.json，請先在物件編輯器按「💾 儲存」")
    path = max(cands, key=os.path.getmtime)          # 兩邊都有 → 用較新的
    with open(path, "r", encoding="utf-8") as f:
        d = json.load(f)
    log(f"物件資料：{path}")
    try:
        import parking_info
        if parking_info.fill_missing(d, case_dir) or (exp and parking_info.fill_missing(d, exp)):
            pk = d.get("車位", {})
            log(f"車位：從謄本結構化補上 {pk.get('編號', '')}" + (f"，約 {pk.get('坪數')} 坪" if pk.get("坪數") else ""))
    except Exception as e:
        log(f"（補車位資訊略過：{e}）")
    return d, exp


def find_photos(case_dir, exp_dir):
    """兩個資料夾的 2.照片(含子資料夾)；「廣告」子資料夾(整理過的)排前面。同檔名只留一份"""
    found = {}
    for root in (exp_dir, case_dir):
        if not root:
            continue
        top = os.path.join(root, "2.照片")
        for r, _, fs in os.walk(top):
            for f in sorted(fs):
                if not f.lower().endswith(IMG_EXT):
                    continue
                ad = "廣告" in os.path.relpath(r, top)
                old = found.get(f.lower())
                if old and (old["ad"] or not ad):          # 同檔名：保留「廣告」那份(整理過的)
                    continue
                found[f.lower()] = {"path": os.path.join(r, f), "name": f, "ad": ad, "cat": guess_cat(f)}
    out = list(found.values())
    out.sort(key=lambda x: (not x["ad"], x["name"]))
    return out


def save_ad_copies(case_dir, chosen):
    """這次簡報勾選的照片，另存一份到案件的「2.照片\\廣告」(2026-11-27 使用者要的：之後刊登廣告直接用)。
    原圖照抄不壓縮；本來就在「廣告」裡的不再複製；同名同大小略過，同名不同檔加 _2、_3"""
    dst_dir = os.path.join(case_dir, "2.照片", "廣告")
    copied = same = 0
    for p in chosen or []:
        src = p.get("path")
        if not src or not os.path.isfile(src):
            continue
        if os.path.normcase(os.path.dirname(os.path.abspath(src))) == os.path.normcase(os.path.abspath(dst_dir)):
            continue
        os.makedirs(dst_dir, exist_ok=True)
        name = os.path.basename(src)
        dst = os.path.join(dst_dir, name)
        if os.path.exists(dst):
            if os.path.getsize(dst) == os.path.getsize(src):
                same += 1
                continue
            stem, ext = os.path.splitext(name)
            n = 2
            while os.path.exists(os.path.join(dst_dir, f"{stem}_{n}{ext}")):
                n += 1
            dst = os.path.join(dst_dir, f"{stem}_{n}{ext}")
        shutil.copy2(src, dst)
        copied += 1
    if copied or same:
        log(f"勾選的照片已另存到「2.照片\\廣告」：新存 {copied} 張" + (f"（{same} 張之前存過）" if same else ""))
    return copied


def colleague_copy_path(out):
    """行銷簡報.pptx → 行銷簡報-分享版.pptx(同資料夾；不放業務人員的那份，跟使用者自己存的分享版同名)
    12-03：個人版檔名結尾是「-個人版」→ 換成「-分享版」"""
    stem, ext = os.path.splitext(out)
    if stem.endswith("-個人版"):
        stem = stem[:-len("-個人版")]
    d, b = os.path.split(stem)
    if os.path.basename(d) in PAGE_TAG.values() and os.path.basename(os.path.dirname(d)) == "7.行銷簡報":
        # 12-10 使用者：分享版 PPT/PDF 往上移一層(放 7.行銷簡報 本層)，行政人員一看就知道哪個可以上傳公司後台
        stem = os.path.join(os.path.dirname(d), b)
    return f"{stem}-分享版{ext or '.pptx'}"


# 使用者 12-01 定的 7.行銷簡報 結構：
#   個人版 PPT/PDF(有自己的姓名電話)、分享版 PPT/PDF(給同事) 直接放 7.行銷簡報；
#   每頁 PNG 才分到子資料夾「個人版」「分享版」；重做時上一版整組搬到「舊版\<月日_時分秒>」(不刪)
DECK_PERSONAL, DECK_SHARE, DECK_OLD = "個人版", "分享版", "舊版"


def file_tag(name):
    """檔名裡的版面字樣(A4橫式/16：9/A4直式；12-02 的「16比9」也算 16：9)；以前沒加的回 None"""
    b = os.path.basename(name)
    for t in list(PAGE_TAG.values()) + list(LEGACY_TAGS):
        if f"_{t}" in b:
            return LEGACY_TAGS.get(t, t)
    return None


# 12-03 使用者定的 7.行銷簡報 結構(直觀、一種版面一個資料夾)：
#   7.行銷簡報\A4橫式\X_不動產行銷報告_A4橫式-個人版.pptx/.pdf、…-分享版.pptx/.pdf、個人版圖片\、分享版圖片\
#   7.行銷簡報\16：9\…、7.行銷簡報\A4直式\…、分享給同事\<姓名>\、舊版\<月日_時分秒>_<版面>\
def made_pages(case_dir):
    """這個案件哪些版面已經做過個人版：{版面鍵(a4l/169/a4p): 最近一次的時間 mtime}。
    12-14 使用者：做過 16:9 想補 A4 直式 → 選版面時標「已做過」，只勾新的就好(舊版、分享給同事不算)"""
    key_of = {v: k for k, v in PAGE_TAG.items()}
    out = {}
    root = os.path.join(case_dir, "7.行銷簡報")
    for p in glob.glob(os.path.join(glob.escape(root), "**", "*-個人版.pptx"), recursive=True):
        parts = os.path.relpath(p, root).split(os.sep)
        if set(parts[:-1]) & {DECK_OLD, "分享給同事"} or parts[-1].startswith("~$"):
            continue
        k = key_of.get(file_tag(p) or "")
        if k:
            out[k] = max(out.get(k, 0), os.path.getmtime(p))
    return out


def page_out(base, page):
    """7.行銷簡報\\X_不動產行銷報告.pptx + a4p → 7.行銷簡報\\A4直式\\X_不動產行銷報告_A4直式-個人版.pptx
    (base 不在 7.行銷簡報 時不分資料夾，只改檔名)"""
    t = PAGE_TAG.get(page, page)
    d, b = os.path.split(base)
    stem, ext = os.path.splitext(b)
    if os.path.basename(d) == "7.行銷簡報":
        d = os.path.join(d, t)
    return os.path.join(d, f"{stem}_{t}-個人版{ext or '.pptx'}")


def deck_root_of(path):
    """簡報檔所在的 7.行銷簡報 資料夾(新結構在 7.行銷簡報\\<版面>\\ 裡、舊結構在本層)；都不是回 None"""
    d = os.path.dirname(os.path.abspath(path))
    if os.path.basename(d) == "7.行銷簡報":
        return d
    if os.path.basename(d) in PAGE_TAG.values() and os.path.basename(os.path.dirname(d)) == "7.行銷簡報":
        return os.path.dirname(d)
    return None


def png_dir_for(pdf_path):
    """這份 PDF 的每頁圖要放哪：新結構 → 7.行銷簡報\\<版面>\\個人版圖片(或分享版圖片)；
    舊結構(PDF 在 7.行銷簡報 本層)→ 7.行銷簡報\\個人版(或分享版)\\<版面>；別的位置回 None(放 PDF 旁邊)"""
    d = os.path.dirname(os.path.abspath(pdf_path))
    share = os.path.splitext(pdf_path)[0].endswith("-分享版")
    if os.path.basename(d) in PAGE_TAG.values() and os.path.basename(os.path.dirname(d)) == "7.行銷簡報":
        return os.path.join(d, PNG_SHARE if share else PNG_PERSONAL)
    if os.path.basename(d) != "7.行銷簡報":
        return None
    if share and file_tag(pdf_path):           # 12-10 分享版 PDF 放本層 → 圖照樣放 <版面>\分享版圖片
        return os.path.join(d, file_tag(pdf_path), PNG_SHARE)
    out = os.path.join(d, DECK_SHARE if share else DECK_PERSONAL)
    t = file_tag(pdf_path)                     # 12-02 檔名有版面 → 再分一層(個人版\A4直式)
    return os.path.join(out, t) if t else out


def archive_old_deck(deck_dir, tag=None):
    """重做簡報前：7.行銷簡報 裡上一版(本層的簡報檔、個人版\\、分享版\\，還有前一版試做的 正式版\\)
    搬到 7.行銷簡報\\舊版\\<月日_時分秒>\\，讓最新的只有一份(PO FB 選圖才不會選到舊的)。
    使用者 12-01：舊版移到舊版資料夾(不刪)。回傳搬了幾個檔；檔案被 PowerPoint 開著搬不動的會留在原地"""
    import shutil
    # tag(版面，例：A4直式)：12-02 使用者「原來的橫式想保留」→ 只搬這個版面的上一份(和以前沒加版面字樣的舊檔)，別的版面不動
    dst_root = os.path.join(deck_dir, DECK_OLD, datetime.now().strftime("%m%d_%H%M%S") + (f"_{tag}" if tag else ""))
    moved = 0
    jobs = [(os.path.join(deck_dir, sub), sub) for sub in (DECK_PERSONAL, DECK_SHARE, "正式版", "分享給同事")]   # 給同事的(deck_share.py)也是舊的了
    jobs += [(os.path.join(deck_dir, t), t) for t in PAGE_TAG.values()]          # 12-03 新結構：7.行銷簡報\<版面>\
    jobs.append((deck_dir, ""))
    for src, sub in jobs:
        if not os.path.isdir(src):
            continue
        for root, dirs, files in os.walk(src):
            if sub == "":                       # 7.行銷簡報 本層：只搬簡報產生的檔，子資料夾不動
                dirs[:] = []
                files = [x for x in files if "不動產行銷報告" in x]
            for fn in files:
                if fn.startswith("~$"):
                    continue
                p = os.path.join(root, fn)
                rel = os.path.relpath(p, deck_dir)
                if tag and sub != "正式版":
                    parts = rel.split(os.sep)
                    in_tag_dir = sub in (DECK_PERSONAL, DECK_SHARE) and len(parts) > 2 and parts[1] in PAGE_TAG.values()
                    t = sub if sub in PAGE_TAG.values() else parts[1] if in_tag_dir else file_tag(fn)
                    if t and t != tag:              # 別的版面：留著
                        continue
                q = os.path.join(dst_root, rel)
                try:
                    os.makedirs(os.path.dirname(q), exist_ok=True)
                    shutil.move(p, q)
                    moved += 1
                except OSError as e:
                    log(f"（{fn} 搬不到舊版：{e}，可能正被打開）")
    for sub in ("正式版", DECK_PERSONAL, DECK_SHARE, "分享給同事") + tuple(PAGE_TAG.values()):   # 12-03 使用者：空的「正式版」資料夾還留著 → 搬空的資料夾拿掉
        _rm_empty_dirs(os.path.join(deck_dir, sub))
    return moved


def _rm_empty_dirs(path):
    """path 底下全空(沒有任何檔)就整個刪掉；有檔就不動"""
    if not os.path.isdir(path):
        return
    for root, dirs, files in os.walk(path, topdown=False):
        if not files and not os.listdir(root):
            try:
                os.rmdir(root)
            except OSError:
                pass


def tidy_legacy(deck_dir):
    """12-03：把 12-01～12-02 舊結構(簡報放 7.行銷簡報 本層、PNG 放 個人版\\<版面>、分享版\\<版面>)整理成新結構：
    有版面字樣的 → 搬進 7.行銷簡報\\<版面>\\(個人版檔名補「-個人版」，PNG 進 個人版圖片/分享版圖片)；
    沒有版面字樣的更舊檔、正式版\\ → 舊版\\<月日_時分秒>_以前版本\\。檔案被打開搬不動就留著。回傳搬了幾個檔"""
    import shutil
    if not os.path.isdir(deck_dir):
        return 0
    old_root = os.path.join(deck_dir, DECK_OLD, datetime.now().strftime("%m%d_%H%M%S") + "_以前版本")
    plan = []
    for fn in os.listdir(deck_dir):                         # 本層的簡報檔
        p = os.path.join(deck_dir, fn)
        if not os.path.isfile(p) or fn.startswith("~$") or "不動產行銷報告" not in fn:
            continue
        t = file_tag(fn)
        if not t:
            plan.append((p, os.path.join(old_root, fn)))
            continue
        stem, ext = os.path.splitext(fn)
        if stem.endswith("-分享版"):            # 12-10 起分享版就放本層(行政人員上傳公司後台用)，不搬
            continue
        if not stem.endswith("-個人版"):
            stem += "-個人版"
        plan.append((p, os.path.join(deck_dir, t, stem + ext)))
    for t in PAGE_TAG.values():                 # 12-10 以前放在 <版面>\ 裡的分享版 PPT/PDF → 搬到本層
        td = os.path.join(deck_dir, t)
        if not os.path.isdir(td):
            continue
        for fn in os.listdir(td):
            stem, ext = os.path.splitext(fn)
            if stem.endswith("-分享版") and ext.lower() in (".pptx", ".pdf") and not fn.startswith("~$") \
                    and not os.path.exists(os.path.join(deck_dir, fn)):
                plan.append((os.path.join(td, fn), os.path.join(deck_dir, fn)))
    for sub, png in ((DECK_PERSONAL, PNG_PERSONAL), (DECK_SHARE, PNG_SHARE), ("正式版", None)):
        src = os.path.join(deck_dir, sub)
        if not os.path.isdir(src):
            continue
        for root, _, files in os.walk(src):
            for fn in files:
                if fn.startswith("~$"):
                    continue
                p = os.path.join(root, fn)
                parts = os.path.relpath(p, src).split(os.sep)
                t = LEGACY_TAGS.get(parts[0], parts[0]) if len(parts) > 1 else None
                if png and t in PAGE_TAG.values():
                    plan.append((p, os.path.join(deck_dir, t, png, *parts[1:])))
                else:
                    plan.append((p, os.path.join(old_root, sub, *parts)))
    moved = 0
    for p, q in plan:
        qd, qn = os.path.split(q)
        q = os.path.join(qd, qn.replace("_16比9", "_16：9"))      # 檔名也改成 16：9
        if os.path.exists(q):
            q = os.path.join(old_root, "重複", os.path.relpath(p, deck_dir))
        try:
            os.makedirs(os.path.dirname(q), exist_ok=True)
            shutil.move(p, q)
            moved += 1
        except OSError as e:
            log(f"（{os.path.basename(p)} 整理不動：{e}，可能正被打開）")
    for sub in ("正式版", DECK_PERSONAL, DECK_SHARE):
        _rm_empty_dirs(os.path.join(deck_dir, sub))
    return moved


SETTINGS_NAME = "行銷簡報設定.json"


def settings_path(case_dir):
    return os.path.join(case_dir, "4.其他相關", SETTINGS_NAME)


def load_settings(case_dir, photos):
    """上次挑的照片分類/說明/版面/版型 → 套回 photos；回傳上次的設定 dict(沒有存過回 {})"""
    try:
        with open(settings_path(case_dir), "r", encoding="utf-8") as f:
            st = json.load(f)
    except Exception:
        return {}
    saved = st.get("photos") or {}
    have = {p["name"].lower() for p in photos}
    for path in st.get("extra") or []:               # 上次在「整理與確認」新增的照片
        if os.path.exists(path) and os.path.basename(path).lower() not in have:
            photos.append({"path": path, "name": os.path.basename(path), "ad": False, "cat": guess_cat(path), "added": True})
            have.add(os.path.basename(path).lower())
    n = 0
    old = (st.get("version") or 1) < 2          # 舊設定還沒有「格局平面圖」分類 → 當時存的「不使用」不算數
    for p in photos:
        v = saved.get(p["name"].lower())
        if v:
            if not (old and v.get("cat") == "不使用" and p["cat"] == LAYOUT_CAT):
                p["cat"] = CAT_RENAME.get(v.get("cat"), v.get("cat", p["cat"]))
                if p["cat"] not in CATS:
                    p["cat"] = "其他空間"
            if "cap" in v:
                p["cap"] = v["cap"]
            for k in ("order", "prev"):
                if k in v:
                    p[k] = v[k]
            n += 1
    log(f"已載入上次的設定（{n} 張照片的分類/說明）")
    return st


def save_settings(case_dir, photos, page, template="building", show_agents=True, back_cover=False, theme="fzt", sections=None,
                  cover_style="A", cover_style_p="A", photo_layouts=None):
    """記住這次挑的照片分類/說明/版面(存在案件資料夾 4.其他相關)"""
    st = {"version": 2, "saved": datetime.now().strftime("%Y-%m-%d %H:%M"), "page": page, "template": template,
          "photos": {p["name"].lower(): dict({"cat": p["cat"]}, **({"cap": p["cap"]} if "cap" in p else {}),
                                             **({"order": p["order"]} if "order" in p else {}),
                                             **({"prev": p["prev"]} if "prev" in p else {}))
                     for p in photos},      # 說明只記「使用者改過的」，沒改過的下次依分類/檔名自動帶
          "extra": [p["path"] for p in photos if p.get("added")],
          "show_agents": show_agents, "back_cover": back_cover, "theme": theme, "cover_style": cover_style,
          "cover_style_p": cover_style_p, "sections": sections or {},
          "photo_layouts": dict(photo_layouts if photo_layouts is not None else PHOTO_LAYOUTS),   # 12-17 照片頁選的排法
          "data_layouts": dict(DATA_LAYOUTS)}                       # 12-17 資料頁原本/對調
    try:                                                            # 12-18 售/租章、照片遮擋區
        import marketing_deck_cover as _MC
        st["stamp"] = dict(_MC.STAMP)
        st["cover_card"] = dict(_MC.CARD_POS)                       # 12-18 第二次：資訊卡位置、大小
        st["photo_masks"] = {k: [list(m) for m in v] for k, v in _MC.MASKS.items() if v}
    except Exception:
        pass
    try:
        os.makedirs(os.path.dirname(settings_path(case_dir)), exist_ok=True)
        with open(settings_path(case_dir), "w", encoding="utf-8") as f:
            json.dump(st, f, ensure_ascii=False, indent=1)
    except Exception as e:
        log(f"（設定沒存成功：{e}）")


# 照片頁：(頁名, 包含的分類, 每頁最多幾張)；順序＝簡報裡的頁面順序
PHOTO_PAGES = [("室內精選｜客餐廳", ("客廳", "廳堂", "餐廳廚房"), 4),
               ("室內精選｜臥室・衛浴", ("臥室", "書房", "和室", "佛堂", "衛浴", "儲藏室", "樓梯間", "其他空間"), 4),
               ("景觀・陽台", ("陽台景觀", "前後陽台", "頂樓露台", "庭院"), 3),
               ("大樓外觀・公設", (EXT_CAT, "大廳公設", "車位", "車庫", "騎樓", SHOP_CAT), 4),
               ("周邊環境・街景", (STREET_CAT,), 4),
               (OTHER_CAT, (OTHER_CAT,), 4)]
# 透天・店面版的照片頁：店面先看外觀、街景
STREET_PHOTO_PAGES = [("外觀・周邊街景", (EXT_CAT, STREET_CAT, "騎樓", "車位", "車庫"), 4),
                      ("店面・營業空間", (SHOP_CAT,), 4),
                      ("室內空間", ("客廳", "廳堂", "餐廳廚房", "臥室", "書房", "和室", "佛堂", "衛浴", "儲藏室", "樓梯間",
                                    "其他空間"), 4),
                      ("景觀・陽台・頂樓", ("陽台景觀", "前後陽台", "頂樓露台", "庭院", "大廳公設"), 3),
                      (OTHER_CAT, (OTHER_CAT,), 4)]


# 店面版：外觀騎樓、營業空間排前面
SHOP_PHOTO_PAGES = [("店面外觀・騎樓", (EXT_CAT, "騎樓"), 4),
                    ("店面・營業空間", (SHOP_CAT, "辦公室"), 4),
                    ("周邊街景・商圈", (STREET_CAT, "空拍"), 4),
                    ("其他空間", ("其他空間", "衛浴", "儲藏室", "樓梯間", "大廳公設", "車位", "車庫", "頂樓露台",
                                "客廳", "廳堂", "餐廳廚房", "臥室"), 4),
                    (OTHER_CAT, (OTHER_CAT,), 4)]
# 商辦版：大樓外觀大廳 → 辦公空間 → 景觀 → 車位街景
OFFICE_PHOTO_PAGES = [("大樓外觀・大廳公設", (EXT_CAT, "大廳公設", "空拍"), 4),
                      ("辦公空間", ("辦公室", "其他空間", "客廳", "廳堂", "儲藏室", "衛浴"), 4),
                      ("景觀・陽台", ("陽台景觀", "前後陽台", "頂樓露台"), 3),
                      ("車位・周邊街景", ("車位", "車庫", "騎樓", SHOP_CAT, STREET_CAT), 4),
                      (OTHER_CAT, (OTHER_CAT,), 4)]


def photo_pages_for(template):
    return {"villa": STREET_PHOTO_PAGES, "shop": SHOP_PHOTO_PAGES, "office": OFFICE_PHOTO_PAGES,
            "factory": FACTORY_PHOTO_PAGES, "land": LAND_PHOTO_PAGES, "farm": LAND_PHOTO_PAGES}.get(template, PHOTO_PAGES)


FACTORY_PHOTO_PAGES = [("空拍・外觀", ("空拍", EXT_CAT, STREET_CAT), 4),
                       ("廠房內部", ("廠房內部", "卸貨區"), 4),
                       ("辦公・其他空間", ("辦公室", "其他空間", "車位", "庭院"), 4),
                       (OTHER_CAT, (OTHER_CAT,), 4)]


# 土地・農地版：沒有室內，只有空拍、現況、街景
LAND_PHOTO_PAGES = [("空拍・基地現況", ("空拍", "基地現況", EXT_CAT, "庭院"), 4),
                    ("臨路・地界", ("臨路・道路", "地界・界樁"), 4),
                    ("地上物・水圳", ("地上物・農作物", "水圳・灌溉"), 4),
                    ("周邊建物・環境", ("周邊建物", STREET_CAT, "其他空間"), 4),
                    (OTHER_CAT, (OTHER_CAT,), 4)]


def split_pages(n, cap):
    """n 張照片、每頁最多 cap 張 → 每頁幾張(平均分配)。例 5 張每頁 4 → [3, 2]；9 張 → [3, 3, 3]"""
    if n <= 0:
        return []
    pages = (n + cap - 1) // cap
    base, extra = divmod(n, pages)
    return [base + (1 if i < extra else 0) for i in range(pages)]


def ordered(items):
    """依使用者在「整理與確認」排的順序(order)，沒排過的照原本順序"""
    return sorted(items, key=lambda p: (p.get("order", 10 ** 6), p["name"]))


def guess_cat(name):
    n = name.lower()
    if "成果圖" in n:                      # 建物測量成果圖另有專頁，不當照片
        return "不使用"
    if re.match(r"dji_\d", n):              # 空拍機(DJI)原檔名
        return "空拍"
    for cat, keys in _GUESS:
        if any(k in n for k in keys):
            return cat
    return "不使用"


def caption_of(p):
    """照片說明：檔名有描述就用(去副檔名、去英文)；IMG_xxxx 就用分類名"""
    base = os.path.splitext(p["name"])[0]
    if re.match(r"^(img|dsc|dji|pxl|s__|line_|photo|image)[\s_\-]*\d", base, re.I) or re.fullmatch(r"[A-Za-z0-9_\s\-]+", base) \
            or re.search(r"\d{4}[-_./]\d{1,2}[-_./]\d{1,2}|[上下]午\s*\d|\d{1,2}[:：]\d{2}|^\s*(相片|照片|圖片|截圖)", base):
        # 手機自動檔名(相片 2026-10-15 下午3:05:51、IMG_1234…)不是說明 → 用分類名
        return p.get("cat") if p.get("cat") not in (None, "不使用", "封面") else ""
    return re.sub(r"\s*[A-Za-z][A-Za-z\s]*$", "", base).strip()


def _fmt_tel(ph):
    """通訊錄的電話(Excel 常把開頭 0 吃掉、變成 9.12e8 之類)→ 手機 0912-345-678；市話照原樣"""
    ph = str(ph or "").strip().split(".")[0] if re.fullmatch(r"[\d.]+", str(ph or "").strip()) else str(ph or "").strip()
    if ph.isdigit() and not ph.startswith("0"):
        ph = "0" + ph
    if len(ph) == 10 and ph.startswith("09"):
        ph = f"{ph[:4]}-{ph[4:7]}-{ph[7:]}"
    return ph


def read_people(base_dir):
    """通訊錄.xlsx → ({姓名: [這個名字的每一列 (店別, 手機, 編號欄原字)]}, {店別: 店電話})。
    第 11 列附近是標題(店別/職稱/姓名/電話/編號)；店別只寫在每一段的第一列，下面的人沿用。
    標題列上面是店別清單(A 欄店名)，B 欄以後有填市話就當那一店的電話"""
    paths = [os.path.join(base_dir, "_internal", "通訊錄.xlsx"), os.path.join(base_dir, "通訊錄.xlsx"),
             os.path.join(SCRIPT_DIR, "通訊錄.xlsx")]
    path = next((p for p in paths if os.path.exists(p)), None)
    people, stores = {}, {}
    if not path:
        return people, stores
    try:
        import openpyxl
        ws = openpyxl.load_workbook(path, read_only=True, data_only=True).worksheets[0]
        head, store = None, ""
        for row in ws.iter_rows(values_only=True):
            cells = ["" if c is None else str(c).strip() for c in row]
            if head is None:
                if "姓名" in cells and "電話" in cells:
                    head = {k: (cells.index(k) if k in cells else None) for k in ("店別", "姓名", "電話", "編號")}
                elif cells and cells[0] and cells[0] != "店別":
                    tel = next((_fmt_tel(c) for c in cells[1:] if c and re.search(r"\d{3}", c)), "")
                    if tel:
                        stores[cells[0]] = tel
                continue
            if head["店別"] is not None and len(cells) > head["店別"] and cells[head["店別"]]:
                store = cells[head["店別"]]
            nm = cells[head["姓名"]] if len(cells) > head["姓名"] else ""
            ph = cells[head["電話"]] if len(cells) > head["電話"] else ""
            cd = cells[head["編號"]] if head["編號"] is not None and len(cells) > head["編號"] else ""
            if nm:
                people.setdefault(nm, []).append((store, _fmt_tel(ph), cd))
    except Exception as e:
        log(f"（讀通訊錄失敗：{e}）")
    return people, stores


def _code_ok(cd):
    """員工編號(像 C145)；「離職」之類不是編號 → 空字串"""
    cd = str(cd or "").strip().upper()
    return cd if re.fullmatch(r"[A-Z]{1,2}\d{2,5}", cd) else ""


def pick_person(rows):
    """同一個名字在通訊錄的好幾列 → (選定的那一列, 對不上)。
    12-31 Dot：原本電話取第一列、編號跳過「離職」取下一列 → 同名兩個人時電話和編號會來自不同人。
    → 電話、店別、編號一律從同一列取：先不看編號寫「離職」的列(全都是離職就照全部)，取第一列；
      剩下的列電話不一樣、或寫了兩個不同的編號(真的有同名的兩個人) → 對不上：編號不放、提醒核對，不猜。
      同一人掛好幾店(電話一樣，有的列沒填編號)不算對不上，編號用有填的那列"""
    if not rows:
        return None, False
    act = [r for r in rows if "離職" not in r[2]] or rows
    codes = {_code_ok(r[2]) for r in act} - {""}
    amb = len({r[1] for r in act}) > 1 or len(codes) > 1
    row = act[0]
    if not amb and codes and not _code_ok(row[2]):
        row = row[:2] + (codes.pop(),)          # 店別照第一列，編號用有填的那列(同一個人)
    return row, amb


def read_contacts(base_dir):
    """通訊錄.xlsx → ({姓名: (店別, 手機)}, {店別: 店電話})。同名好幾列照 pick_person 選同一列"""
    rows, stores = read_people(base_dir)
    people = {nm: pick_person(rs)[0][:2] for nm, rs in rows.items()}
    return people, stores


def store_of(name, base_dir):
    """這個人在通訊錄的店別；找不到回空字串"""
    return read_contacts(base_dir)[0].get(name, ("", ""))[0]


def store_tel(store, base_dir="", stores=None):
    """店別 → 店電話：通訊錄填的 > 程式內 STORE_TEL > 總公司"""
    if stores is None:
        stores = read_contacts(base_dir)[1] if base_dir else {}
    return stores.get(store) or STORE_TEL.get(store) or HQ_TEL


def lookup_phones(names, base_dir):
    """通訊錄找承辦人手機 {姓名: 手機}。
    12-14：順便把公司電話(COMPANY_TEL，各版型封底/頁尾都用它)換成第一位承辦人那一店的電話"""
    global COMPANY_TEL
    people, stores = read_contacts(base_dir)
    out = {nm: people[nm][1] for nm in names if nm in people and people[nm][1]}
    first = next((nm for nm in names if nm), "")
    COMPANY_TEL = store_tel(people.get(first, ("", ""))[0], stores=stores)
    global DEV_CODES
    DEV_CODES = dev_codes(names, base_dir)          # 12-31 封面放開發人員的員工編號
    for nm in same_name_conflicts(names, base_dir):
        log(f"⚠ 通訊錄有好幾位「{nm}」，電話或員工編號不一樣：封面編號先不放、電話用第一筆，請核對")
    return out


def same_name_conflicts(names, base_dir):
    """承辦人裡，通訊錄有同名好幾位、電話或編號又對不上的人"""
    rows = read_people(base_dir)[0]
    return [nm for nm in (names or []) if nm in rows and pick_person(rows[nm])[1]]


def read_codes(base_dir):
    """通訊錄.xlsx →{姓名: 員工編號}(像 C145)。編號欄寫「離職」等不是編號的不算。
    12-31 Dot：跟電話取同一列(pick_person)；同名對不上的不放"""
    out = {}
    for nm, rs in read_people(base_dir)[0].items():
        row, amb = pick_person(rs)
        cd = _code_ok(row[2])
        if cd and not amb:
            out[nm] = cd
    return out


def dev_codes(names, base_dir):
    """12-31 使用者：封面放開發人員(承辦人)的員工編號 → 簡報分享給同事、過很久也找得回是誰開發的。
    照承辦人順序，最多 3 位；通訊錄找不到的略過"""
    codes = read_codes(base_dir)
    out = []
    for nm in (names or [])[:3]:
        cd = codes.get(str(nm or "").strip())
        if cd and cd not in out:
            out.append(cd)
    return out


def codes_text(codes, per_line=1):
    """員工編號排成幾行：一行 per_line 個，用「・」隔開"""
    codes = [c for c in (codes or []) if c]
    return "\n".join("・".join(codes[i:i + per_line]) for i in range(0, len(codes), per_line))


def facts(d, case_dir=""):
    """把 data_final.json 整理成簡報要用的欄位"""
    door = _fw2hw(d.get("建物門牌", ""))
    door_short = re.sub(r"^(臺|台)?(北|中|南|高雄|新北|桃園|基隆|新竹|嘉義|苗栗|彰化|南投|雲林|屏東|宜蘭|花蓮|臺東|台東|澎湖|金門|連江)[市縣]", "", door)
    floor = None
    for k in (d.get("主建物") or {}):
        floor = _cn_int(k)
        if floor:
            break
    total_fl = _cn_int(d.get("地上層數", "")) if d.get("地上層數") else None
    age = ""
    m = re.search(r"民國\s*(\d+)\s*年", str(d.get("竣工日期", "")))
    if m:
        age = f"約 {datetime.now().year - 1911 - int(m.group(1))} 年"
    lay = d.get("格局") or {}
    layout = "".join(f"{lay.get(k)}{k}" for k in ("房", "廳", "衛") if str(lay.get(k, "")).strip())
    park = d.get("車位") or {}
    park_txt = ""
    if isinstance(park, dict) and "有" in str(park.get("有無", "")):
        park_txt = " ".join(x for x in (park.get("型式", ""), park.get("編號", "")) if x) or "有"
    points = [re.sub(r"^\s*[一二三四五六七八九十\d]+\s*[、.．]\s*", "", ln).strip()
              for ln in str(d.get("訴求重點", "")).splitlines()]
    points = [p for p in points if p]
    elev = ""
    if str(d.get("電梯", "")).startswith("有"):
        elev = f"{d.get('電梯數量')}部" if d.get("電梯數量") else "有"
        if d.get("一層幾戶"):
            elev += f"・一層 {d.get('一層幾戶')} 戶"
    tags = _door_tags(case_dir)

    def _tagged(k):
        return re.sub(r"[（(](\d+)[）)]", lambda m: f"({tags.get(m.group(1), m.group(1))})", k)
    attach = d.get("附屬建物") or {}
    attach = {_tagged(k): v for k, v in attach.items()} if isinstance(attach, dict) else {}
    attach_txt = "、".join(f"{k}{v}" for k, v in attach.items())
    by_door = {}                                # 附屬建物依門牌列：{"130號": ["陽台 2.45 坪", …]}
    for k, v in attach.items():
        n_ = _num(v)
        if n_:
            by_door.setdefault(_floor_tag(k), []).append(f"{re.split(r'[(（]', k)[0]} {n_:g} 坪")
    out = _facts_dict(d, door, door_short, floor, total_fl, age, layout, park_txt, points, elev, attach_txt)
    out["attach_by"] = "；".join((f"{t_}：" if t_ else "") + "、".join(v_) for t_, v_ in by_door.items())
    # 透天/店面：各層面積、樓層範圍、面臨道路、適合行業
    fl = []
    for k, v in (d.get("主建物") or {}).items():
        n = _num(v)
        if n:
            fl.append((_tagged(k), n))
    fl.sort(key=lambda x: _floor_order(x[0]))
    fl.sort(key=lambda x: _floor_tag(x[0]))    # 兩棟一起賣：同一門牌排在一起
    out["floors"] = fl
    nums = [_cn_int(k) for k, _ in fl if "地下" not in k and _cn_int(k)]
    if len(nums) >= 2 and total_fl:
        out["floor"] = f"{min(nums)}~{max(nums)} 樓 / 共 {total_fl} 樓"
    out["road_w"] = f"{_fmt_money_wan(d.get('面臨道路'))} 米" if _num(d.get("面臨道路")) else ""
    tr = d.get("適合行業別") or {}
    trades = [k for k, v in tr.items() if v is True and not k.startswith("其他")] if isinstance(tr, dict) else []
    if isinstance(tr, dict) and tr.get("其他_checked") and str(tr.get("其他_text", "")).strip():
        trades.append(str(tr["其他_text"]).strip())
    out["trades"] = trades
    out["above"] = total_fl
    out["below"] = _cn_int(d.get("地下層數", "")) if d.get("地下層數") else None
    out["use"] = d.get("用途", "")
    if not str(out["price"]).strip():            # 沒填價格 → 顯示「洽詢」(不要只剩一個「萬」字)
        out["price"], out["price_unit"] = "洽詢", ""
    return out


def _floor_tag(name):
    """「一層（130號）」→ 130號；沒有括號回空字串"""
    m = re.search(r"[（(](.*?)[）)]", name)
    return m.group(1) if m else ""


def _door_tags(case_dir):
    """建號 → 門牌號(謄本結構化裡的 122 → 130號)；兩棟一起賣時樓層要依門牌分開寫"""
    out = {}
    for p in sorted(glob.glob(os.path.join(case_dir, "4.其他相關", "trans_*.json")))[-1:]:
        try:
            with open(p, encoding="utf-8") as fh:
                rows = json.load(fh)
        except Exception:
            continue
        for r in rows if isinstance(rows, list) else []:
            no = re.search(r"0*(\d+)-\d+建號", str((r.get("基本資訊") or {}).get("地號建號", "")))
            door = re.search(r"(\d+(?:之\d+)?號)", _fw2hw(str((r.get("標示部") or {}).get("建物門牌", ""))))
            if no and door:
                out[no.group(1)] = door.group(1)
    return out


def plan_pages(paths):
    """多頁的成果圖 PDF(一份裡有兩棟)拆成一頁一份，後面每份一頁投影片"""
    import fitz
    out = []
    for p in paths:
        try:
            doc = fitz.open(p) if p.lower().endswith(".pdf") else None
            if doc is None or doc.page_count < 2:
                out.append(p)
                continue
            tmp = tempfile.mkdtemp(prefix="plan_")
            for i in range(doc.page_count):
                one = fitz.open()
                one.insert_pdf(doc, from_page=i, to_page=i)
                q = os.path.join(tmp, f"plan_{i + 1}.pdf")
                one.save(q)
                out.append(q)
        except Exception as e:
            log(f"（成果圖分頁失敗，用原檔：{e}）")
            out.append(p)
    return out


def _floor_order(name):
    """樓層排序：地下 → 一層、二層… → 夾層等 → 屋頂突出物"""
    n = _cn_int(name) or 0
    if "地下" in name:
        return (0, -n)
    if "騎樓" in name:                    # 騎樓在地面(一樓前面)：排在一層旁邊，不要跑到頂樓上面
        return (0.5, 0)
    if "屋頂" in name or "突出" in name:
        return (3, 0)
    return (1, n) if n else (2, 0)


def _zero(v):
    """「0」「0.00」「0.00 坪」這種沒有數值的欄位(透天沒有公設)→ 不顯示"""
    n = _num(re.sub(r"[^\d.,-]", "", str(v or "")) or None)
    return n is not None and n == 0


def _facts_dict(d, door, door_short, floor, total_fl, age, layout, park_txt, points, elev, attach_txt):
    return {
        "title": d.get("案名") or door_short,
        "short": (re.sub(r"[（(].*?[）)]", "", d.get("案名") or "").strip() or door_short)[:26],
        "door": door_short or door,
        "price": _fmt_money_wan(d.get("租金", "") if "租" in str(d.get("交易類型", "")) else d.get("總價", "")),
        "deal": "租" if "租" in str(d.get("交易類型", "")) else "售",
        "price_label": "月租" if "租" in str(d.get("交易類型", "")) else "總價",
        "price_unit": "萬/月" if "租" in str(d.get("交易類型", "")) else "萬",
        "dims": (f"{d.get('面寬')} 米 ／ {d.get('深度')} 米" if str(d.get("面寬") or "").strip() and str(d.get("深度") or "").strip()
                 else (f"面寬 {d.get('面寬')} 米" if str(d.get("面寬") or "").strip() else "")),
        "unit": d.get("建物單價", ""),
        "area": d.get("總建坪") or d.get("產權建坪", ""),
        "main": d.get("主建物坪數", ""), "attach": d.get("附屬建物坪數", ""), "attach_txt": attach_txt,
        "public": d.get("公共設施坪數", ""), "land": d.get("總地坪", ""),
        "floor": f"{floor} 樓" + (f" / 共 {total_fl} 樓" if total_fl else "") if floor else (f"共 {total_fl} 樓" if total_fl else ""),
        "age": age, "built": d.get("竣工日期", ""), "layout": layout, "park": park_txt,
        "park_ping": ((d.get("車位") or {}).get("坪數", "") if isinstance(d.get("車位"), dict) and park_txt else ""),
        "struct": d.get("建築結構", ""), "facing": d.get("座向", ""),
        "fee": f"{_fmt_money_wan(d.get('管理費'))} 元/月" if d.get("管理費") else "",
        # ★12-01：物件資料存的是「非都市土地使用地類別」＝「山坡地保育區 / 丙種建築用地」(沒有「非都市土地使用分區」這欄)，
        # 以前找錯欄位 → 使用分區頁顯示「—」。拆成分區、使用地類別兩項
        "zone": zone_split(d)[0], "landcat": zone_split(d)[1], "farm": is_farm(d),
        "elev": elev, "school": d.get("鄰近學校", ""), "district": d.get("所在商圈", ""),
        "points": points, "type": d.get("型式", ""), "use": d.get("用途", ""), "agents": d.get("承辦人列表") or [],
        "lots": re.sub(r"^(臺|台)?..[市縣]", "", _fw2hw(d.get("土地標示", ""))).strip(),
        "bcr_far": (f"{d.get('建蔽率')}% ／ {d.get('容積率')}%" if d.get("建蔽率") and d.get("容積率") else ""),
    }


# ---------------------------------------------------------------- 圖片
IMG_DPI = 200                 # 照片放進簡報的解析度(依框大小換算像素；A4 印刷清楚、檔案不肥)
IMG_MAX = 2600                # 單張長邊上限(封面滿版)
IMG_MIN = 900                 # 小格也至少這麼大(放大看不糊)


LINE_DPI = 300                # 地籍圖/成果圖這類線條小字：較高解析度＋PNG 無損(不糊)
LINE_MAX = 5000               # ★線條圖不重新取樣:原圖長邊 ≤ 此值就保留原像素(縮一點點反而讓細線、小字變糊)
PDF_LINE_ZOOM = 6.0           # PDF 線條圖轉圖倍率(6 倍 ≈ 432 dpi;成果圖/地籍圖印 A4 約 490 dpi)


CAPTIONS = {}                 # 照片路徑 → 燒在照片邊角的文字標籤範圍(0～1)；裁切時別切到(photo_captions.py 用 OCR 找)


def load_captions(paths):
    """找出照片邊角的文字標籤(例：「附近街景圖」)。結果存快取(路徑＋修改時間＋大小)，同一張不重算；
    OCR 在 python_embedded 跑(主程式沒打包 OCR)，最多等 3 分鐘，失敗就照舊置中裁"""
    import subprocess
    frozen = getattr(sys, "frozen", False)
    exe_dir = os.path.dirname(sys.executable) if frozen else os.path.dirname(os.path.abspath(__file__))
    internal = getattr(sys, "_MEIPASS", exe_dir) if frozen else exe_dir
    cache_p = os.path.join(exe_dir, "photo_captions_cache.json")
    try:
        with open(cache_p, encoding="utf-8") as f:
            cache = json.load(f)
    except Exception:
        cache = {}

    def key(p):
        st = os.stat(p)
        return f"{os.path.abspath(p)}|{int(st.st_mtime)}|{st.st_size}"
    todo = []
    for p in dict.fromkeys(paths):
        try:
            k = key(p)
        except OSError:
            continue
        if k in cache:
            CAPTIONS[p] = cache[k]
        elif p.lower().endswith((".jpg", ".jpeg", ".png", ".webp", ".bmp")):
            todo.append(p)
    if not todo:
        return
    log(f"檢查 {len(todo)} 張照片邊角有沒有文字標籤（裁切時避開）…")
    script = os.path.join(internal, "photo_captions.py")
    if frozen:
        py_dir = os.path.join(exe_dir, "python_embedded")
        py = os.path.join(py_dir, "python.exe")
        env = dict(os.environ, PYTHONHOME=py_dir, PYTHONNOUSERSITE="1",
                   PYTHONPATH=internal + os.pathsep + os.path.join(py_dir, "Lib", "site-packages"))
    else:
        py, env = sys.executable, dict(os.environ)
    env["PYTHONIOENCODING"] = "utf-8"
    tmpd = tempfile.mkdtemp(prefix="cap_")
    src, dst = os.path.join(tmpd, "in.json"), os.path.join(tmpd, "out.json")
    with open(src, "w", encoding="utf-8") as f:
        json.dump(todo, f, ensure_ascii=False)
    try:
        subprocess.run([py, script, src, dst], env=env, cwd=internal, capture_output=True, timeout=180,
                       creationflags=0x08000000)
    except Exception as e:
        log(f"（照片文字標籤檢查沒完成：{e}）")
    try:
        with open(dst, encoding="utf-8") as f:
            got = json.load(f)
    except Exception:
        got = {}
    n = 0
    for p, box in got.items():
        CAPTIONS[p] = box
        n += bool(box)
        try:
            cache[key(p)] = box
        except OSError:
            pass
    if n:
        log(f"  有 {n} 張照片邊角有文字標籤，裁切時會保留")
    try:
        with open(cache_p, "w", encoding="utf-8") as f:
            json.dump(cache, f, ensure_ascii=False)
    except Exception:
        pass


def _keep_span(lo_default, size, full, a, b):
    """裁切窗(長 size)在 0～full 之間滑動：盡量包住 [a, b](標籤)，包不住就貼齊標籤那一側"""
    start = lo_default
    if b - a <= size:
        start = min(max(start, b - size), a)
    else:
        start = 0 if a < full - b else full - size
    return int(max(0, min(start, full - size)))


def prep_image(path, box_w, box_h, mode="cover", tmpdir=None, max_side=None, enhance=True, lossless=False, focus=None):
    """事先把圖裁成框的比例(cover)或整張放進(contain)，縮小、轉正、微提亮 → 存成 JPEG/PNG 暫存檔。
    回傳 (暫存檔, 實際寬, 實際高)；contain 時寬高可能比框小"""
    im = Image.open(path)
    im = ImageOps.exif_transpose(im)
    has_alpha = im.mode in ("RGBA", "LA", "P")
    im = im.convert("RGB")
    try:                                                  # 12-18 照片上框的遮擋區(門牌、車牌…)：模糊/馬賽克/色塊
        import marketing_deck_cover as _MC
        im = _MC.apply_masks(im, path)
    except Exception:
        pass
    ratio = box_w / box_h
    w, h = im.size
    if mode == "cover":
        cap = CAPTIONS.get(path)                          # 照片邊角燒進去的字(例：「附近街景圖」)：裁切窗挪過去包住它
        if w / h > ratio:
            nw = int(h * ratio)
            x0 = (w - nw) // 2
            if cap:
                x0 = _keep_span(x0, nw, w, cap[0] * w, cap[2] * w)
            if focus:                                     # 自己排時拖過露出哪一塊
                x0 = int((w - nw) * min(1.0, max(0.0, focus[0])))
            im = im.crop((x0, 0, x0 + nw, h))
        else:
            nh = int(w / ratio)
            top = max(0, int((h - nh) * 0.45))           # 稍微偏上(天花板少、主體多)
            if cap:
                top = _keep_span(top, nh, h, cap[1] * h, cap[3] * h)
            if focus:
                top = int((h - nh) * min(1.0, max(0.0, focus[1])))
            im = im.crop((0, top, w, top + nh))
        out_w, out_h = box_w, box_h
    else:
        if w / h > ratio:
            out_w, out_h = box_w, int(box_w * h / w)
        else:
            out_w, out_h = int(box_h * w / h), box_h
    if max_side is None:          # 框寬(EMU)→吋→像素
        max_side = int(max(box_w, box_h) / 914400 * (LINE_DPI if lossless else IMG_DPI))
        max_side = max(IMG_MIN, min(3600 if lossless else IMG_MAX, max_side))
    if lossless:                  # 地籍圖/成果圖:不縮(除非大到離譜),保持原本每一個像素的清晰度
        max_side = max(max_side, LINE_MAX)
    im.thumbnail((max_side, max_side), Image.LANCZOS)
    if enhance and mode == "cover" and not lossless:
        im = ImageEnhance.Brightness(im).enhance(1.05)
        im = ImageEnhance.Color(im).enhance(1.08)
    fd, out = tempfile.mkstemp(suffix=".png" if (lossless or (has_alpha and mode != "cover")) else ".jpg", dir=tmpdir)
    os.close(fd)
    if out.endswith(".png"):
        im.save(out, "PNG")  # 12-18 PNG 不開 optimize：慢 3 倍、檔案只小 2%(預覽一份省 30 秒)
    else:
        im.save(out, "JPEG", quality=85, optimize=True, progressive=True, subsampling=0)
    return out, out_w, out_h


def _trim(im, thr=235, pad=12):
    """去掉四周白邊；貼邊的整條框線也去掉(去完再去一次白邊)"""
    g = im.convert("L")
    for _ in range(2):
        box = g.point(lambda v: 255 if v < thr else 0).getbbox()
        if not box:
            break
        g, im = g.crop(box), im.crop(box)
        w, h = g.size
        px = g.load()

        def dark_row(y):
            return sum(1 for x in range(0, w, 3) if px[x, y] < thr) > (w / 3) * 0.6

        def dark_col(x):
            return sum(1 for y in range(0, h, 3) if px[x, y] < thr) > (h / 3) * 0.6
        t, b, l, r = 0, h, 0, w
        while t < h // 4 and dark_row(t):
            t += 1
        while b > h * 3 // 4 and dark_row(b - 1):
            b -= 1
        while l < w // 4 and dark_col(l):
            l += 1
        while r > w * 3 // 4 and dark_col(r - 1):
            r -= 1
        if (t, b, l, r) == (0, h, 0, w):
            break
        g, im = g.crop((l, t, r, b)), im.crop((l, t, r, b))
    out = Image.new("RGB", (im.width + pad * 2, im.height + pad * 2), "white")
    out.paste(im, (pad, pad))
    return out


def pdf_region_png(pdf, tmpdir, clip_fn, name, zoom=PDF_LINE_ZOOM):
    """PDF 第一頁：clip_fn(頁) 回傳要裁的範圍(None=整頁)，高倍率轉圖(向量線條小字清楚)、去白邊，存 PNG"""
    import fitz
    pg = fitz.open(pdf)[0]
    clip = None
    try:
        clip = clip_fn(pg)
    except Exception as e:
        log(f"（{name} 範圍判斷失敗，用整頁：{e}）")
    im = _pdf_native_scan(pg, clip)   # ★掃描型(成果圖):直接取 PDF 內原始掃描圖、在原像素上裁,不經任何重新取樣
    out = os.path.join(tmpdir, f"{name}_{os.getpid()}.png")
    if im is not None:
        if clip is None and clip_fn is plan_clip:   # 掃描圖上的字是圖片、找不到「位置圖」→ 用影像找中間圖框
            im = _scan_plan_crop(im)
        im.save(out)   # 12-18 不 optimize(慢 3 倍)；掃描底色是淡灰,_trim 會誤判把圖切成一條 → 掃描型不用 _trim
        return out
    # 向量型(地籍圖):高倍率轉圖,線條小字越高倍越清楚
    pix = pg.get_pixmap(matrix=fitz.Matrix(zoom, zoom), clip=clip, alpha=False)
    im = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
    _trim(im).save(out)  # 12-18 PNG 不開 optimize：慢 3 倍、檔案只小 2%(預覽一份省 30 秒)
    return out


def _scan_plan_crop(im):
    """掃描型建物測量成果圖:找左邊面積表右框(寬 25~55%)與右邊簽章欄左框(寬 75~93%)兩條長直線,
    以兩線的上下端為圖框上下緣 → 只留中間「位置圖＋平面圖」。找不到就整張不裁(寧可多,不可切掉)。"""
    try:
        import numpy as np
        a = np.asarray(im.convert("L"), dtype=np.int16)
        H, W = a.shape
        thr = min(170, int(np.percentile(a, 50)) - 45)   # 依底色自適應:淡掃描的框線只有灰色(固定 150 會抓不到)
        dark = a < thr
        soft = a < int(np.percentile(a, 50)) - 25
        col = dark.sum(0) / H

        def best_in(f0, f1):   # 該區最強的一條直線,且要明顯強過方格紙格線(≥ 周圍中位數 5 倍)
            seg = col[int(W * f0):int(W * f1)]
            x = int(W * f0) + int(seg.argmax())
            return x if col[x] > max(0.18, 5 * float(np.median(seg))) else None
        xl, xr = best_in(0.25, 0.55), best_in(0.75, 0.93)
        if xl is None or xr is None or xr - xl < W * 0.3:
            return im

        def extent(x):
            ys = np.where(soft[:, max(0, x - 3):x + 4].any(1))[0]   # 掃描線會微歪 → 左右各看 3px;沿線用寬鬆門檻(淡掃描線會斷)
            best, s, prev = (0, 0), ys[0], ys[0]
            for y in ys[1:]:
                if y - prev > 25:   # 印章/筆跡/掃描淡處造成的小斷點不算斷
                    if prev - s > best[1] - best[0]:
                        best = (s, prev)
                    s = y
                prev = y
            return best if prev - s <= best[1] - best[0] else (s, prev)
        (t1, b1), (t2, b2) = extent(xl), extent(xr)
        top, bot = min(t1, t2), max(b1, b2)
        # ★最後把關:成果圖中間圖框一定很高(約原圖 75~85%)、寬約 45~65%;不像就整張不裁(淡掃描易誤判,寧可多不可切掉)
        if bot - top < H * 0.7 or not (W * 0.4 <= xr - xl <= W * 0.7):
            log("（成果圖圖框判斷不確定，整張放入）")
            return im
        return im.crop((xl + 3, int(top) + 3, xr - 2, int(bot) - 2))
    except Exception as e:
        log(f"（成果圖範圍判斷失敗，用整張：{e}）")
        return im


def _pdf_native_scan(pg, clip):
    """PDF 頁面若是「一張大掃描圖(佔頁面三成以上)、沒有向量線條」(地政建物測量成果圖就是)，取出原始掃描像素並依 clip 裁切。
    清晰度上限就是原始掃描(約 140 dpi)；轉圖再放大不會多細節、只會多一次插補 → 這裡保留原像素。不是掃描型回 None。"""
    import fitz
    import math
    try:
        if pg.get_drawings():
            return None
        best = None
        for x in pg.get_images(full=True):
            for r, m in pg.get_image_rects(x[0], transform=True):
                if r.width * r.height >= pg.rect.width * pg.rect.height * 0.3 and (best is None or r.width * r.height > best[1].width * best[1].height):
                    best = (x[0], r, m)
        if not best:
            return None
        xref, r, mat = best
        pix = fitz.Pixmap(pg.parent, xref)
        if pix.n - pix.alpha >= 4:      # CMYK → RGB
            pix = fitz.Pixmap(fitz.csRGB, pix)
        im = Image.frombytes("RGB" if pix.n - pix.alpha == 3 else "L", (pix.width, pix.height), pix.samples).convert("RGB")
        # mat:圖片單位方塊(0~1) → 頁面(未旋轉)座標;把「顯示用」頁面座標換回去 → 圖片像素。翻轉/旋轉都一併處理
        to_unrot = pg.derotation_matrix
        inv = ~mat
        clip = clip or pg.rect

        def to_px(pt):
            q = fitz.Point(pt) * to_unrot * inv
            return q.x * im.width, q.y * im.height
        pts = [to_px(p) for p in (clip.tl, clip.tr, clip.bl, clip.br)]
        xs, ys = [p[0] for p in pts], [p[1] for p in pts]
        box = (max(0, int(min(xs))), max(0, int(min(ys))), min(im.width, int(max(xs))), min(im.height, int(max(ys))))
        if box[2] - box[0] > 50 and box[3] - box[1] > 50:
            im = im.crop(box)
        # 顯示方向:若圖片在頁面上是旋轉 90/270 度擺放,轉正
        ang = round(math.degrees(math.atan2(mat.b, mat.a))) % 360 if (mat.a or mat.b) else 0
        if ang in (90, 180, 270):
            im = im.rotate(-ang, expand=True)
        if mat.a < 0 and abs(mat.b) < 1e-6 or mat.d < 0 and abs(mat.c) < 1e-6:
            pass   # (掃描檔極少鏡像;遇到再處理)
        return im
    except Exception as e:
        log(f"（取原始掃描圖失敗，改用轉圖：{e}）")
        return None


def plan_clip(pg):
    """建物測量成果圖：只留中間圖框(位置圖＋平面圖)；左邊面積表、下方「一、二、…」說明、右邊 QR 與說明都不要"""
    import fitz
    H = pg.rect.y1
    # ★12-02 回報的一件：下方說明「…竣工平面圖繪製…位置圖…」也有這幾個字，search_for 回傳順序不一定由上而下
    #   → 只取頁面上半部、最上面的那個當圖框標題(以前拿到說明那行 → 只裁到一條說明文字)
    heads = [r for t in ("位置圖", "平面圖") for r in pg.search_for(t) if r.y0 < H * 0.4]
    if not heads:
        return None
    head = min(heads, key=lambda r: (round(r.y0), r.x0))
    x0, y0 = head.x0 - 6, head.y0 - 4
    notes = sorted((r for r in pg.search_for("一、") if r.y0 > y0 + 50), key=lambda r: r.y0)
    y1 = notes[0].y0 - 3 if notes else H * 0.75
    side = pg.search_for("本建物測量成果圖之比例尺") or pg.search_for("QR")
    x1 = side[0].x0 - 12 if side else pg.rect.x1 * 0.8
    if y1 - y0 < H * 0.35 or x1 - x0 < pg.rect.x1 * 0.25:     # 圖框一定又高又寬；不像就整張放(寧可多，不可切掉)
        return None
    return fitz.Rect(x0, y0, x1, y1)


def cadastral_clip(pg):
    """地籍圖謄本：只留中間地籍圖框；上面表頭、下面比例尺與說明不要"""
    import fitz
    H = pg.rect.y1
    # 表頭固定有「資料管轄機關／核發機關／主任」，緊接著「中華民國…」日期那行；以這幾行定位表頭下緣
    # (不能用「上方 3 成的文字」判斷：地圖上的路名常落在那裡，會被截掉)
    anchors = [r.y1 for t in ("資料管轄機關", "核發機關", "主任") for r in pg.search_for(t) if r.y1 < H * 0.35]
    if anchors:
        a_y = max(anchors)
        near = [b[3] for b in pg.get_text("blocks") if a_y - 2 <= b[3] <= a_y + 26]
        top = max(near + [a_y]) + 12
    else:
        top = H * 0.18
    scale = [r for r in pg.search_for("比例尺") if r.y0 > H * 0.5]
    bottom = scale[0].y0 - 3 if scale else H * 0.93
    return fitz.Rect(pg.rect.x0 + 20, top, pg.rect.x1 - 20, bottom)


def parcel_dims(pdf):
    """地籍圖量面寬/深度(建議值)：標的外框邊長(同方向線段合併) + 標註版的路名判斷臨路邊。
    回傳 dict(frontage, depth, road, roads=[(路名, 邊長)], edges=[...]) 或 None"""
    import fitz
    pg = fitz.open(pdf)[0]
    t = pg.get_text()
    m = re.search(r"比例尺[：:\s]*1\s*/\s*([\d,]+)", t)
    if not m:
        return None
    k = 0.0254 / 72 * int(m.group(1).replace(",", ""))          # 1 pt → 公尺
    best = None
    for dr in pg.get_drawings():
        col, fill = dr.get("color"), dr.get("fill")
        red = col and col[0] > 0.8 and col[1] < 0.3 and col[2] < 0.3
        gray = fill and abs(fill[0] - fill[1]) < 0.03 and abs(fill[1] - fill[2]) < 0.03 and 0.8 < fill[0] < 0.97
        if not (red or gray):
            continue
        segs = [((it[1].x, it[1].y), (it[2].x, it[2].y)) for it in dr["items"] if it[0] == "l"]
        if len(segs) < 3:
            continue
        area = dr["rect"].width * dr["rect"].height
        score = (1 if red else 0, area)                          # 紅框(標註版的標的)優先
        if best is None or score > best[0]:
            best = (score, segs, dr["items"])
    if not best:
        return None
    segs = best[1]
    # 同方向且相連的線段合併成一條邊
    edges = []
    for a, b in segs:
        ang = math.atan2(b[1] - a[1], b[0] - a[0])
        if edges:
            pa, pb, pang = edges[-1]
            d = abs((ang - pang + math.pi) % (2 * math.pi) - math.pi)
            if d < math.radians(8) and math.dist(pb, a) < 2:
                edges[-1] = (pa, b, math.atan2(b[1] - pa[1], b[0] - pa[0]))
                continue
        edges.append((a, b, ang))
    pts = [p for s in segs for p in s]

    def seg_dist(p, a, b):
        ax, ay, bx, by = *a, *b
        dx, dy = bx - ax, by - ay
        L2 = dx * dx + dy * dy or 1e-9
        u = max(0, min(1, ((p[0] - ax) * dx + (p[1] - ay) * dy) / L2))
        return math.dist(p, (ax + u * dx, ay + u * dy))

    def line_dist(p, a, b):
        dx, dy = b[0] - a[0], b[1] - a[1]
        return abs(dy * (p[0] - a[0]) - dx * (p[1] - a[1])) / (math.hypot(dx, dy) or 1e-9)
    # 路名(標註版)：文字以 路/街/大道 結尾(直書會被拆成一字一行 → 合併)
    roads = []
    import unicodedata as _ud
    texts = [(b[0], b[1], b[2], b[3], _ud.normalize("NFKC", b[4])) for b in pg.get_text("blocks")]
    # 直書路名：PDF 會一字一個 → 同一直行、上下相鄰的單字接起來
    import unicodedata
    words = [w[:4] + (unicodedata.normalize("NFKC", w[4]),) for w in pg.get_text("words")]   # 康熙部首「⼆」→「二」
    chars = sorted([w for w in words if len(w[4]) == 1 and "一" <= w[4] <= "鿿"],
                   key=lambda w: w[1])
    cols = []
    for w in chars:
        cx = (w[0] + w[2]) / 2
        for c in cols:
            last = c[-1]
            if abs((last[0] + last[2]) / 2 - cx) < 4 and 0 <= w[1] - last[3] < (last[3] - last[1]) * 1.6:
                c.append(w)
                break
        else:
            cols.append([w])
    for c in cols:
        if len(c) >= 2:
            texts.append((min(w[0] for w in c), c[0][1], max(w[2] for w in c), c[-1][3], "".join(w[4] for w in c)))
    for b in texts:
        name = re.sub(r"\s+", "", b[4])
        if re.fullmatch(r"[一-鿿\d一二三四五六七八九十]{1,8}(路|街|大道)(\d+段|[一二三四五六七八九十]段)?", name):
            c = ((b[0] + b[2]) / 2, (b[1] + b[3]) / 2)
            e = min(edges, key=lambda e: seg_dist(c, e[0], e[1]))
            if seg_dist(c, e[0], e[1]) < 120:                   # 太遠的(圖上其他路)不算
                roads.append((name, e))
    if roads:
        name, e = max(roads, key=lambda r: math.dist(r[1][0], r[1][1]))
    else:
        name, e = None, max(edges, key=lambda e: math.dist(e[0], e[1]))
    frontage = math.dist(e[0], e[1]) * k
    depth = max(line_dist(p, e[0], e[1]) for p in pts) * k
    return {"frontage": round(frontage, 1), "depth": round(depth, 1), "road": name,
            "roads": sorted({(n, round(math.dist(x[0], x[1]) * k, 1)) for n, x in roads}, key=lambda r: -r[1]),
            "edges": sorted([round(math.dist(a, b) * k, 1) for a, b, _ in edges], reverse=True)}


def plan_dims(pdf, floor_m2=None):
    """建物測量成果圖(向量檔)→ 平面圖外框 (短邊, 長邊) 公尺；掃描檔、量不出來、或面積跟登記差太多 → None。
    做法：平面圖標籤旁的比例尺 → 平面圖區內的線段依端點相連分群(相碰的再併)→ 最大那群的最小外接矩形。
    floor_m2(該層登記面積 ㎡)有給就驗證：量出來的面積要在 0.7～1.4 倍之間才算數(寧可不給，不給錯的)"""
    import fitz
    from shapely.geometry import MultiPoint
    doc = fitz.open(pdf)
    pg = doc[0]
    words = pg.get_text("words")
    labs = [w for w in words if w[4].strip() in ("平面圖", "平面圖比例尺")]
    if not labs:
        return None
    lab = min(labs, key=lambda w: w[1])
    scs = [(abs(w[0] - lab[2]), w) for w in words
           if re.fullmatch(r"1[/:]\d{2,4}", w[4]) and abs(w[1] - lab[1]) < 6 and w[0] > lab[0]]
    if not scs:
        return None
    scale = int(re.split(r"[/:]", min(scs)[1][4])[1])
    pos = next((w for w in words if "位置圖" in w[4] and abs(w[1] - lab[1]) < 6), None)
    x0 = (pos[2] + lab[0]) / 2 + 40 if pos and pos[0] < lab[0] else pg.rect.x0
    note = next((w for w in words if "本建物係" in w[4] or w[4].startswith("二、") or w[4].startswith("一、本建物")), None)
    region = fitz.Rect(x0, lab[3] + 2, pg.rect.x1 - 150, note[1] - 2 if note else pg.rect.y1)
    segs = []
    for dr in pg.get_drawings():
        for it in dr["items"]:
            if it[0] == "l" and region.contains(it[1]) and region.contains(it[2]) and it[1].distance_to(it[2]) > 0.5:
                segs.append(((it[1].x, it[1].y), (it[2].x, it[2].y)))
    if len(segs) < 4:
        return None
    par = {}

    def find(x):
        while par.setdefault(x, x) != x:
            par[x] = par[par[x]]
            x = par[x]
        return x

    def key(p):
        return round(p[0] * 2), round(p[1] * 2)
    for a, b in segs:
        par[find(key(a))] = find(key(b))
    groups = {}
    for a, b in segs:
        groups.setdefault(find(key(a)), []).extend([a, b])
    boxes = []
    for g in groups.values():
        xs, ys = [q[0] for q in g], [q[1] for q in g]
        boxes.append([min(xs) - 3, min(ys) - 3, max(xs) + 3, max(ys) + 3, list(g)])
    merged = True
    while merged:
        merged = False
        for i in range(len(boxes)):
            for j in range(i + 1, len(boxes)):
                A, B = boxes[i], boxes[j]
                if A[0] <= B[2] and B[0] <= A[2] and A[1] <= B[3] and B[1] <= A[3]:
                    A[:4] = [min(A[0], B[0]), min(A[1], B[1]), max(A[2], B[2]), max(A[3], B[3])]
                    A[4] += B[4]
                    del boxes[j]
                    merged = True
                    break
            if merged:
                break
    pts = max((b[4] for b in boxes), key=lambda g: MultiPoint(g).convex_hull.area)
    if len(pts) < 3:
        return None
    c = list(MultiPoint(pts).minimum_rotated_rectangle.exterior.coords)
    k = 25.4 / 72 * scale / 1000
    a, b = sorted((math.dist(c[0], c[1]) * k, math.dist(c[1], c[2]) * k))
    if a < 2 or b > 80:
        return None
    if floor_m2 and not (0.7 <= a * b / floor_m2 <= 1.4):
        return None
    return round(a, 2), round(b, 2)


def cadastral_scale(pdf):
    """地籍圖比例尺文字(例：1/500)"""
    try:
        import fitz
        t = fitz.open(pdf)[0].get_text()
        m = re.search(r"比例尺[：:\s]*(1\s*/\s*[\d,]+)", t)
        return m.group(1).replace(" ", "") if m else ""
    except Exception:
        return ""


def pdf_to_png(pdf, tmpdir, zoom=2.5):
    import fitz
    doc = fitz.open(pdf)
    outs = []
    for i, pg in enumerate(doc):
        pix = pg.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
        p = os.path.join(tmpdir, f"pdf_{os.getpid()}_{i}.png")
        pix.save(p)
        outs.append(p)
        if i >= 1:
            break
    return outs


# ---------------------------------------------------------------- 版面元件
# 富住通公版素材(從「富住通不動產行銷報告公版」取出)：內容頁外框(漸層頁首＋標誌＋Full Life 頁尾，中間透明)、白字標誌
ASSET_FRAME = "fzt_frame.png"
ASSET_LOGO = "fzt_logo_hd.png"          # 公司正式白字 LOGO(2659px，印 A4 也清楚)
ASSET_LOGO_V = "fzt_logo_vertical.png"   # 直式 LOGO(封底)
ASSET_FULLLIFE = "fzt_fulllife_blue.png" # Full Life 草寫字(封底)
STAMP_RED = RGBColor(0xC4, 0x27, 0x22)   # 公司套板的售/租章紅
HEADER_H = Inches(1.0)       # 公版頁首高
FOOTER_Y = Inches(7.23)      # 公版頁尾起點
_DESIGN = (SW, SH, FOOTER_Y)
GOLD_HI = RGBColor(0xE6, 0xBE, 0x55)   # 金色漸層(亮)
GOLD_LO = RGBColor(0xB8, 0x88, 0x2B)   # 金色漸層(深)


def asset(name):
    for d in (SCRIPT_DIR, os.path.join(SCRIPT_DIR, "_internal")):
        p = os.path.join(d, name)
        if os.path.exists(p):
            return p
    return None


def _font(run, size, bold=False, color=INK):
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    run.font.name = FONT
    rpr = run._r.get_or_add_rPr()
    for tag in ("a:latin", "a:ea", "a:cs"):
        el = rpr.find(qn(tag))
        if el is None:
            el = rpr.makeelement(qn(tag), {})
            rpr.append(el)
        el.set("typeface", FONT)


def text(slide, x, y, w, h, s, size=16, bold=False, color=INK, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP,
         spacing=1.15):
    x, y, w, h = _X(x), _Y(y), _X(w), _Y(h)
    w, h = max(w, 1), max(h, 1)     # 12-03：寬高算成負的 → PowerPoint 整份打不開(轉不出 PDF)，最少 1
    if "\n" not in str(s) and h < Pt(size) * 2.7:      # 單行字：放不下就縮小字級(A4 比螢幕窄)
        while size > 10 and _text_w(s, size) > w - Inches(0.12):
            size -= 1
    else:                                               # 12-10 使用者：訴求重點太長超出版面 → 會換行的字也要放得下
        size, s = _fit_block(str(s), w, h, size, spacing)
    tb = slide.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = Inches(0.05)
    tf.margin_top = tf.margin_bottom = Inches(0.02)
    for i, line in enumerate(str(s).split("\n")):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = spacing
        r = p.add_run()
        r.text = line
        _font(r, size, bold, color)
    return tb


def box(slide, x, y, w, h, fill=WHITE, line=None, radius=True, alpha=None):
    # 12-03：寬高算成負的(例：樓層很多時透天版的長條) → PowerPoint 整份打不開、轉不出 PDF → 最少 1
    shp = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE if radius else MSO_SHAPE.RECTANGLE, _X(x), _Y(y),
                                 max(_X(w), 1), max(_Y(h), 1))
    if radius:
        shp.adjustments[0] = 0.08
    shp.fill.solid()
    shp.fill.fore_color.rgb = fill
    if alpha is not None:                 # 半透明(0~1，1=不透明)
        clr = shp.fill._xPr.find(qn("a:solidFill"))[0]
        a = clr.makeelement(qn("a:alpha"), {"val": str(int(alpha * 100000))})
        clr.append(a)
    if line:
        shp.line.color.rgb = line
        shp.line.width = Pt(1)
    else:
        shp.line.fill.background()
    shp.shadow.inherit = False
    return shp


def gold(slide, x, y, w, h, radius=True, oval=False):
    """金色漸層牌(亮金→深金，比單色土黃好看)"""
    if oval:
        shp = slide.shapes.add_shape(MSO_SHAPE.OVAL, _X(x), _Y(y), _X(w), _Y(h))
        shp.line.fill.background()
        shp.shadow.inherit = False
    else:
        shp = box(slide, x, y, w, h, GOLD, radius=radius)
    shp.fill.gradient()
    shp.fill.gradient_angle = 90
    st = shp.fill.gradient_stops
    st[0].color.rgb, st[0].position = GOLD_HI, 0.0
    st[1].color.rgb, st[1].position = GOLD_LO, 1.0
    return shp


def tone(img_path, frac=(0.0, 0.6, 0.6, 1.0), dark=0.45):
    """照片某區塊(左,上,右,下 比例)的平均色，壓暗一點 → 當半透明底色(同色系、白字看得清楚)"""
    try:
        im = Image.open(img_path).convert("RGB")
        w, h = im.size
        im = im.crop((int(w * frac[0]), int(h * frac[1]), int(w * frac[2]), int(h * frac[3]))).resize((32, 32))
        px = list(im.getdata())
        r, g, b = (sum(c[i] for c in px) / len(px) for i in range(3))
    except Exception:
        r, g, b = 0x3E, 0x83, 0xB6
    k = 1 - dark
    return RGBColor(int(r * k), int(g * k), int(b * k))


def picture(slide, path, x, y, w, h, tmpdir, mode="cover", lossless=False, focus=None):
    """放一張圖到框裡(事先裁好、不用 srcRect)。contain 時置中。回傳(圖形, 處理後的圖檔)。
    focus＝(fx, fy) 0~1：裁的時候露出哪一塊(12-17 自己排的)"""
    x, y, w, h = _X(x), _Y(y), _X(w), _Y(h)
    img, iw, ih = prep_image(path, int(w), int(h), mode, tmpdir, lossless=lossless, focus=focus)
    if mode == "contain":
        x, y = x + (w - iw) // 2, y + (h - ih) // 2
        w, h = iw, ih
    return slide.shapes.add_picture(img, x, y, w, h), img


def make_frame(tmpdir):
    """富住通外框依目前頁面大小重組：頁首/頁尾漸層拉寬，標誌、Full Life 標語保持原比例貼回(不壓扁)"""
    src = asset(ASSET_FRAME)
    if not src:
        return None
    a = Image.open(src).convert("RGBA")              # 1920x1080：頁首 0~144、頁尾 1041~1080
    k = 144.0                                        # 每設計吋的像素
    W, H = int(REAL_W / 914400 * k), int(REAL_H / 914400 * k)
    hh, fh = int(round(144 * SY)), int(round(39 * SY))
    out = Image.new("RGBA", (W, H), (0, 0, 0, 0))
    t = THEMES.get(THEME, THEMES["fzt"])

    def strip(y0, y1, sample_rows):
        row = a.crop((0, sample_rows[0], a.width, sample_rows[1])).resize((a.width, 1), Image.BOX)
        return row.resize((W, y1 - y0), Image.BILINEAR)

    def grad(h, c1, c2):
        """左→右漸層(其它色系用)"""
        c1, c2 = tuple(int(c1[i:i + 2], 16) for i in (0, 2, 4)), tuple(int(c2[i:i + 2], 16) for i in (0, 2, 4))
        row = Image.new("RGBA", (256, 1))
        for x in range(256):
            k = x / 255
            row.putpixel((x, 0), tuple(int(c1[i] + (c2[i] - c1[i]) * k) for i in range(3)) + (255,))
        return row.resize((W, h), Image.BILINEAR)
    if t["head"]:
        out.paste(grad(hh, *t["head"]), (0, 0))
        out.paste(grad(fh, *t["foot"]), (0, H - fh))
        lg = asset(ASSET_LOGO)                       # 白字透明 LOGO(公版外框裡的 LOGO 連著藍粉底，不能用)
        if lg:
            logo = Image.open(lg).convert("RGBA")
            lh = int(round(96 * SY))
            logo = logo.resize((int(logo.width * lh / logo.height), lh), Image.LANCZOS)
            out.alpha_composite(logo, (W - int(41 * SY) - logo.width, int(24 * SY)))
        # 頁尾標語「關懷・家庭・文化・國際 Full Life」：從公版取白字(亮度當透明度)貼到新漸層上
        sl = a.crop((770, 1041, 1150, 1080)).convert("L")
        sl = sl.resize((int(sl.width * SY), fh), Image.LANCZOS)
        mask = sl.point(lambda v: max(0, min(255, (v - 150) * 3)))
        white = Image.new("RGBA", sl.size, (255, 255, 255, 255))
        white.putalpha(mask)
        out.alpha_composite(white, ((W - sl.width) // 2, H - fh))
    else:
        out.paste(strip(0, hh, (0, 28)), (0, 0))
        out.paste(strip(H - fh, H, (1041, 1043)), (0, H - fh))
        logo = a.crop((1376, 22, 1880, 124))
        logo = logo.resize((int(logo.width * SY), int(logo.height * SY)), Image.LANCZOS)
        out.alpha_composite(logo, (W - int(51 * SY) - logo.width + int(10 * SY), int(22 * SY)))
        slog = a.crop((770, 1041, 1150, 1080))
        slog = slog.resize((int(slog.width * SY), fh), Image.LANCZOS)
        out.alpha_composite(slog, ((W - slog.width) // 2, H - fh))
    p = os.path.join(tmpdir, "frame.png")
    out.save(p)
    return p


def _text_w(s, size):
    """估文字寬度(中文≈1 字寬、英數≈0.55)"""
    em = sum(1.0 if ord(c) > 0x2E80 else 0.55 for c in str(s))
    return int(Pt(size) * em)


def _wrap_h(s, size, w, spacing=1.15):
    """估一段字在寬 w 的框裡換行後要多高"""
    inner = max(1, w - Inches(0.12))
    n = sum(max(1, -(-_text_w(ln, size) // inner)) for ln in str(s).split("\n"))
    return int(n * Pt(size) * 1.2 * spacing) + Inches(0.06)


def _fit_block(s, w, h, size, spacing=1.15, min_size=10):
    """12-10 使用者：訴求重點全部複製過去，有的超出版面 → 放不下先縮小字(最小 10 號)，
    最小字還放不下才從後面截掉、加「…」。回 (字級, 文字)"""
    if _wrap_h(s, size, w, spacing) <= h:
        return size, s
    while size > min_size and _wrap_h(s, size, w, spacing) > h:
        size -= 1
    if _wrap_h(s, size, w, spacing) > h:
        while len(s) > 1 and _wrap_h(s + "…", size, w, spacing) > h:
            s = s[:-1]
        s = s.rstrip("，、。；,; \n") + "…"
    return size, s


class Deck:
    def __init__(self, f, tmpdir):
        self.f, self.tmp = f, tmpdir
        self.prs = Presentation()
        self.prs.slide_width, self.prs.slide_height = REAL_W, REAL_H
        self.blank = self.prs.slide_layouts[6]
        self.n = 0
        self.titles = []            # 12-17 每頁頁名(整份預覽用；封面/封底沒頁名＝"")
        self.frame = make_frame(tmpdir)
        global LAST_DECK
        LAST_DECK = self

    def new(self, title=None):
        s = self.prs.slides.add_slide(self.blank)
        self.n += 1
        self.titles.append(title or "")
        bg = s.background.fill
        bg.solid()
        bg.fore_color.rgb = BG
        if title:
            if self.frame:              # 富住通公版外框(頁首漸層＋標誌、頁尾 Full Life)
                s.shapes.add_picture(self.frame, 0, 0, REAL_W, REAL_H)
            else:
                box(s, 0, 0, SW, HEADER_H, SKY, radius=False)
            text(s, Inches(0.45), Inches(0.1), Inches(8.6), Inches(0.8), title, 30, True, WHITE, anchor=MSO_ANCHOR.MIDDLE)
            text(s, Inches(11.9), FOOTER_Y, Inches(1.2), SH - FOOTER_Y, str(self.n), 11, True, WHITE, PP_ALIGN.RIGHT,
                 MSO_ANCHOR.MIDDLE)
        return s

    # 照片格：1 張大圖；2 張左右；3 張左大右二；4 張田字
    def photos(self, s, items, x, y, w, h, gap=Inches(0.18)):
        items = items[:4]
        # 12-02 使用者：直式照片以前被放大到版面一樣寬、下半部不見 → 依每張照片的直橫比例排(橫式可裁上下滿版、直式少裁)
        ars = [photo_ar(p["path"]) for p in items]
        pick = chosen_cells(items, x, y, w, h, gap)      # 12-17：視窗裡選過這頁的排法
        cells, fill = (pick, 1.0) if pick else smart_layout(ars, x, y, w, h, gap)
        # 12-17：放不滿先試「橫照多裁一點填滿(直照不裁)」；還是不行、又很空(例：只有兩張直式)才鋪模糊背景(12-02)
        full = fill_rows(cells, ars, x, y, w, h, gap) if fill < FILL_TRY else None
        if full:
            cells = full
        elif fill < BLUR_FILL:
            blur_backdrop(s, items[0]["path"], x, y, w, h, self.tmp)
        caps = [p["cap"] if "cap" in p else caption_of(p) for p in items]     # 挑照片視窗改過的說明優先
        # 說明條寬度：以這頁最長的說明為準(全頁一致)，不再整條橫跨蓋住照片下緣
        cap_w = int(max([_text_w(c, 14) for c in caps if c] or [0]) / SX) + Inches(0.4)
        focs = chosen_focus(items) if pick else [None] * len(items)
        for p, cap, (cx, cy, cw, ch), foc in zip(items, caps, cells, focs):
            _, img = picture(s, p["path"], cx, cy, cw, ch, self.tmp, focus=foc)
            if cap:
                bh = Inches(0.42)
                bw = min(cap_w, cw - Inches(0.3))
                bx, by = cx + Inches(0.15), cy + ch - bh - Inches(0.15)
                box(s, bx, by, bw, bh, tone(img, (0.0, 0.75, 0.5, 1.0)), alpha=0.68)
                text(s, bx + Inches(0.12), by, bw - Inches(0.2), bh, cap, 14, True, WHITE, anchor=MSO_ANCHOR.MIDDLE)


# ---------------------------------------------------------------- 各頁
def slide_cover(deck, cover, phones, show_agents=True):
    """大樓・商辦橫式封面。12-18：資訊卡 5 種貼片(COVER_STYLE，合成進照片)、售/租章樣式字體大小可選(畫成圖片)"""
    import marketing_deck_cover as MC
    f = deck.f
    s = deck.new()
    img = None
    style = COVER_STYLE if COVER_STYLE in MC.COVER_STYLES else "A"
    if style == MC.COMPANY:                         # 12-18 公司套版(照公司橫套版)
        MC.company_cover_land(sys.modules[__name__], s, f, cover, phones, show_agents, deck.tmp)
        return
    fx, fy, fw, fh = MC.card_rect()                 # 12-18 第二次：資訊卡可以拖、可以選大小
    cx, cy, cw, ch = int(fx * SW), int(fy * SH), int(fw * SW), int(fh * SH)
    k = fw / MC.CARD[2]                             # 字跟著卡片大小縮放

    def In(v):
        return int(Inches(v) * k)
    fg, bar = MC.text_colors(style)
    fg = RGBColor(*fg)
    if cover:
        # 照片＋資訊卡貼片合成一張(半透明不靠 PowerPoint 透明度，iPad/手機看起來一樣)
        img, iw, ih = prep_image(cover["path"], _X(SW), _Y(SH), "cover", deck.tmp)
        try:
            acc = tuple(int(str(SKY_DK)[i:i + 2], 16) for i in (0, 2, 4))
            comp = MC.compose_cover(Image.open(img), style, acc)            # 位置/大小照 MC.CARD_POS
            img = os.path.join(deck.tmp, f"cover_{style}_{os.path.basename(img)}")
            comp.save(img, "JPEG", quality=88, optimize=True, subsampling=0)
        except Exception as e:
            log(f"（封面貼片沒做成，用原本的：{e}）")
            style = "A0"
        s.shapes.add_picture(img, 0, 0, _X(SW), _Y(SH))
    if not cover or style == "A0":        # 沒有照片(或合成失敗)：PowerPoint 半透明卡(原本的做法)
        card = tone(img, (0.0, 0.45, 0.6, 0.95)) if img else SKY_DK
        box(s, cx, cy, cw, ch, card, alpha=0.62)
        fg, bar = WHITE, True
    if bar:
        gold(s, cx, cy, In(0.14), ch, radius=False)
    text(s, cx + In(0.4), cy + In(0.25), cw - In(0.6), In(1.3), f["title"], round(28 * k), True, fg)
    text(s, cx + In(0.4), cy + In(1.55), cw - In(0.6), In(0.5), f["door"], round(18 * k), True, fg)
    gold(s, cx + In(0.4), cy + In(2.25), In(3.8), In(0.78))
    text(s, cx + In(0.4), cy + In(2.25), In(3.8), In(0.78),
         f"{'月租' if f['deal'] == '租' else '開價'} {f['price']} {f['price_unit']}", round(28 * k), True, WHITE,
         PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
    # 左上：售／租章(12-18 樣式、字體、大小可選、可以拖；畫成圖片，iPad 沒有那個字體也一樣)
    MC.put_stamp(sys.modules[__name__], s, Inches(0.6), Inches(0.45), Inches(1.25), f["deal"], deck.tmp, use_pos=True)
    if f["park"]:
        text(s, cx + In(4.35), cy + In(2.25), In(3.2), In(0.78), "含車位", round(20 * k), True, fg, anchor=MSO_ANCHOR.MIDDLE)
    # 右上：富住通標誌(白字)放在同色系半透明底上
    logo = asset(ASSET_LOGO)
    if logo:
        lw, lh = Inches(3.9), Inches(0.72)
        box(s, SW - lw - Inches(0.75), Inches(0.4), lw + Inches(0.3), lh + Inches(0.24),
            tone(img, (0.6, 0.0, 1.0, 0.25)) if img else SKY_DK, alpha=0.55)
        rw = _X(lw)
        iw, ih = Image.open(logo).size
        s.shapes.add_picture(logo, _X(SW - lw - Inches(0.6)), _Y(Inches(0.52)), rw, int(rw * ih / iw))
    # 12-31 開發人員員工編號：右上 LOGO 底塊正下方(沒有 LOGO 就在右上角)
    MC.put_codes_pill(sys.modules[__name__], s, SW - Inches(0.45),
                      Inches(0.4) + Inches(0.72) + Inches(0.24) + Inches(0.1) if logo else Inches(0.45))
    # 右下：專案人員(原本最後一頁的聯絡資訊併到封面)
    agents = [f"{nm} {phones.get(nm, '')}".strip() for nm in f["agents"][:3]] if show_agents else []
    if agents:
        line = "專案人員：" + "　".join(agents)
        bw = int(_text_w(line, 16) / SX) + Inches(0.5)
        bx = SW - bw - Inches(0.45)
        box(s, bx, Inches(6.55), bw, Inches(0.6), tone(img, (0.55, 0.85, 1.0, 1.0)) if img else SKY_DK, alpha=0.62)
        text(s, bx + Inches(0.2), Inches(6.55), bw - Inches(0.3), Inches(0.6), line, 16, True, WHITE, anchor=MSO_ANCHOR.MIDDLE)


def slide_basic(deck):
    f = deck.f
    s = deck.new("基本資料")
    office = f.get("tpl") == "office"
    cards = [(f["price_label"], f"{f['price']}", f["price_unit"]), ("權狀坪數", f"{f['area']}", "坪"), ("格局", f["layout"] or "—", ""),
             ("樓層", f["floor"] or "—", ""), ("屋齡", f["age"] or "—", ""), ("車位", f["park"] or "無", "")]
    pub_ratio = ""
    if _num(f.get("public")) and _num(f.get("area")):
        pub_ratio = f"{_num(f['public']) / _num(f['area']) * 100:.1f}%"
    if office:                                   # 商辦：不看格局，看管理費
        cards[2] = ("管理費", f["fee"] or "—", "")
    # 上半部卡片縮小一點，空間讓給下面的明細(也是重點)
    x0, y0, cw, chh, gx, gy = Inches(0.5), Inches(1.2), Inches(3.95), Inches(1.12), Inches(0.24), Inches(0.16)
    for i, (k, v, unit) in enumerate(cards):
        x, y = x0 + (cw + gx) * (i % 3), y0 + (chh + gy) * (i // 3)
        box(s, x, y, cw, chh, WHITE, LINE)
        if i == 0:
            gold(s, x, y, Inches(0.12), chh, radius=False)
        else:
            box(s, x, y, Inches(0.12), chh, SKY, radius=False)
        text(s, x + Inches(0.3), y + Inches(0.08), cw - Inches(0.4), Inches(0.36), k, 15, True, INK)
        big = 32 if len(v) <= 6 else (26 if len(v) <= 10 else 20)
        t = text(s, x + Inches(0.3), y + Inches(0.42), cw - Inches(0.4), Inches(0.62), v, big, True, GOLD_LO if i == 0 else NUM,
                 anchor=MSO_ANCHOR.MIDDLE)
        if unit:
            r = t.text_frame.paragraphs[0].add_run()
            r.text = f" {unit}"
            _font(r, 16, True, INK)
    rows = [("主建物", f"{f['main']} 坪"), ("附屬建物", f"{f['attach']} 坪" + (f"（{f['attach_txt']}）" if f["attach_txt"] else "")),
            ("公共設施", f"{f['public']} 坪"),
            ("車位坪數", f"約 {f['park_ping']} 坪（含在公設內）" if f.get("park_ping") else ""),
            ("土地持分", f"{f['land']} 坪"), ("面寬／深度", f.get("dims_show", "")),
            ("建築結構", f["struct"]),
            ("座向", f["facing"]), ("管理費", f["fee"]), ("電梯", f["elev"]), ("使用分區", f["zone"]),
            ("竣工日期", f["built"]), ("鄰近學校", f["school"]), ("所在商圈", f["district"])]
    rows = [(k, v) for k, v in rows if str(v).strip() and not str(v).strip().startswith(" 坪") and str(v).strip() != "坪"
            and not _zero(v)]
    if office:                                   # 商辦在大樓裡：沒有面寬、學區；加公設比，管理費已在上面卡片
        rows = [(k, v) for k, v in rows if k not in ("面寬／深度", "鄰近學校", "管理費")]
        if pub_ratio:
            rows.insert(3, ("公設比", pub_ratio))
    extra = []                                   # 各層面積在成果圖頁已逐層列出，這裡不重複(字太多會被縮得很小)
    if f.get("road_w") and not office:
        extra.append(("面臨道路", f["road_w"]))
    if f.get("trades"):
        extra.append(("適合行業", "、".join(f["trades"])))
    rows = rows[:1] + extra + rows[1:]
    rows = rows[:14]
    ty = y0 + (chh + gy) * 2 + Inches(0.02)
    th = FOOTER_Y - Inches(0.12) - ty
    box(s, x0, ty, SW - Inches(1.0), th, PANEL)
    half = (len(rows) + 1) // 2
    colw = (SW - Inches(1.0)) // 2
    rh = min(Inches(0.5), (th - Inches(0.2)) // max(1, half))
    for i, (k, v) in enumerate(rows):
        cx = x0 + Inches(0.35) + colw * (i // half)
        cy = ty + Inches(0.1) + rh * (i % half)
        text(s, cx, cy, Inches(1.7), rh, k, 19, True, SKY_DK, anchor=MSO_ANCHOR.MIDDLE)
        text(s, cx + Inches(1.7), cy, colw - Inches(2.1), rh, v, 19 if len(str(v)) <= 16 else 16, True, INK, anchor=MSO_ANCHOR.MIDDLE)


def slide_overview(deck, map_png):
    f = deck.f
    s = deck.new("物件總覽")
    pts = f["points"][:5] or ["（請在物件編輯器填寫「訴求重點」）"]
    lw = Inches(6.9) if map_png else SW - Inches(1.0)
    y = Inches(1.2)
    avail = FOOTER_Y - Inches(0.1) - y
    each = min(Inches(1.3), avail // len(pts))
    for i, p in enumerate(pts):
        box(s, Inches(0.5), y, lw, each - Inches(0.14), PANEL, LINE)      # 淡色框底
        oy = y + (each - Inches(0.14) - Inches(0.55)) // 2
        gold(s, Inches(0.7), oy, Inches(0.55), Inches(0.55), oval=True)
        text(s, Inches(0.7), oy, Inches(0.55), Inches(0.55), str(i + 1), 18, True, WHITE, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
        text(s, Inches(1.45), y, lw - Inches(1.1), each - Inches(0.14), p, 17 if len(p) < 60 else 15, False, INK,
             anchor=MSO_ANCHOR.MIDDLE)
        y += each
    if map_png:
        mx, my, mw, mh = Inches(7.65), Inches(1.2), Inches(5.2), Inches(4.75)
        box(s, mx - Inches(0.08), my - Inches(0.08), mw + Inches(0.16), mh + Inches(0.16), WHITE, LINE)
        picture(s, map_png, mx, my, mw, mh, deck.tmp)
        info = "\n".join(x for x in (f"商圈：{f['district']}" if f["district"] else "", f"學區：{f['school']}" if f["school"] else "") if x)
        text(s, mx, my + mh + Inches(0.15), mw, Inches(0.9), info or f["door"], 15, True, SKY_DK)


NLSC_TILE = "https://wmts.nlsc.gov.tw/wmts/{layer}/default/GoogleMapsCompatible/{z}/{y}/{x}"


# 12-18 使用者：整份預覽太久 → 圖磚存在本機(地圖很少變)，30 天內同一格不再上網抓(一份預覽省 20 秒)
TILE_CACHE_DIR = os.path.join(os.environ.get("LOCALAPPDATA") or tempfile.gettempdir(), "地籍資料查詢系統", "tile_cache")
TILE_CACHE_DAYS = 30


def _tile_cache_path(layer, z, x, y):
    return os.path.join(TILE_CACHE_DIR, str(layer), str(z), f"{x}_{y}.img") if TILE_CACHE_DIR else None


def _fetch_tile(layer, z, x, y):
    """國土測繪中心圖磚；偶爾回 0 位元組(不是被擋)→重抓 3 次，還是空就回 None(該格留白)。
    抓到的存本機快取(TILE_CACHE_DIR)，30 天內直接用；空的不存(下次再抓)"""
    import urllib.request
    import io as _io
    import time as _time
    cp = _tile_cache_path(layer, z, x, y)
    if cp and os.path.exists(cp):
        try:
            if _time.time() - os.path.getmtime(cp) < TILE_CACHE_DAYS * 86400:
                return Image.open(cp).convert("RGB")
        except Exception:
            pass
    for _ in range(3):
        try:
            req = urllib.request.Request(NLSC_TILE.format(layer=layer, z=z, x=x, y=y), headers={"User-Agent": "Mozilla/5.0"})
            b = urllib.request.urlopen(req, timeout=15).read()
            if len(b) > 200:
                im = Image.open(_io.BytesIO(b)).convert("RGB")
                if cp:
                    try:
                        os.makedirs(os.path.dirname(cp), exist_ok=True)
                        tmp_ = cp + f".{os.getpid()}.part"
                        with open(tmp_, "wb") as fh:
                            fh.write(b)
                        os.replace(tmp_, cp)
                    except Exception:
                        pass
                return im
        except Exception:
            pass
    return None


def tile_map(lat, lng, z, w_px, h_px, layer="EMAP", rings=(), pin=True):
    """以座標為中心拼一張 w_px×h_px 的地圖(圖磚原始像素、不縮放 → 地圖上的字清楚)，畫紅色圖釘與距離圈。
    rings=[(公尺, 標籤)]。失敗回 None"""
    from concurrent.futures import ThreadPoolExecutor
    from PIL import ImageDraw, ImageFont
    n = 2 ** z
    fx = (lng + 180) / 360 * n * 256
    fy = (1 - math.log(math.tan(math.radians(lat)) + 1 / math.cos(math.radians(lat))) / math.pi) / 2 * n * 256
    x0, y0 = int(fx - w_px / 2), int(fy - h_px / 2)
    tx0, ty0, tx1, ty1 = x0 // 256, y0 // 256, (x0 + w_px) // 256, (y0 + h_px) // 256
    jobs = [(tx, ty) for ty in range(ty0, ty1 + 1) for tx in range(tx0, tx1 + 1)]
    with ThreadPoolExecutor(8) as ex:
        tiles = list(ex.map(lambda t: _fetch_tile(layer, z, t[0], t[1]), jobs))
    if sum(t is not None for t in tiles) < len(tiles) * 0.6:
        return None
    big = Image.new("RGB", ((tx1 - tx0 + 1) * 256, (ty1 - ty0 + 1) * 256), (236, 236, 236))
    for (tx, ty), t in zip(jobs, tiles):
        if t is not None:
            big.paste(t, ((tx - tx0) * 256, (ty - ty0) * 256))
    im = big.crop((x0 - tx0 * 256, y0 - ty0 * 256, x0 - tx0 * 256 + w_px, y0 - ty0 * 256 + h_px))
    dr = ImageDraw.Draw(im, "RGBA")
    cx, cy = w_px / 2, h_px / 2
    mpp = 156543.03392 * math.cos(math.radians(lat)) / n          # 每像素幾公尺
    try:
        font = ImageFont.truetype("msjhbd.ttc", max(18, int(h_px / 42)))
    except Exception:
        font = ImageFont.load_default()
    for meters, label in rings:
        r = meters / mpp
        dr.ellipse((cx - r, cy - r, cx + r, cy + r), outline=(196, 39, 34, 210), width=max(3, int(h_px / 300)))
        tw = dr.textlength(label, font=font)
        lx, ly = cx + r * 0.707 - tw / 2, cy - r * 0.707 - font.size * 0.7
        dr.rounded_rectangle((lx - 8, ly - 4, lx + tw + 8, ly + font.size * 1.3), 8, fill=(196, 39, 34, 225))
        dr.text((lx, ly), label, font=font, fill="white")
    if not pin:
        return im
    # 紅色水滴圖釘(尖端在座標上)
    pr = max(16, int(h_px / 34))
    dr.polygon([(cx, cy), (cx - pr * 0.82, cy - pr * 1.6), (cx + pr * 0.82, cy - pr * 1.6)], fill=(196, 39, 34))
    dr.ellipse((cx - pr, cy - pr * 2.6, cx + pr, cy - pr * 0.6), fill=(196, 39, 34), outline="white", width=max(3, pr // 6))
    dr.ellipse((cx - pr * 0.38, cy - pr * 1.98, cx + pr * 0.38, cy - pr * 1.22), fill="white")
    return im


def case_coords(case_dir, base_dir, d):
    """案件座標：案件資料夾 4.其他相關/data.json → 主程式 data.json(同地號才算) → 回 (lat, lng) 或 None"""
    lots = []
    for p in (os.path.join(case_dir, "4.其他相關", "data.json"), os.path.join(base_dir or "", "data.json")):
        try:
            with open(p, encoding="utf-8") as fh:
                lots = json.load(fh)
            for e in lots or []:
                c = str(e.get("coordinates", "")).split(",")
                if len(c) >= 2 and e.get("lot_number") and str(e["lot_number"]) in os.path.basename(case_dir):
                    return float(c[0]), float(c[1])
        except Exception:
            continue
    return None


def slide_location(deck, lat, lng):
    """地理位置：左邊大地圖(約 3 公里範圍、500 公尺/1 公里距離圈)，右邊航照近照＋商圈/學區/交通"""
    f = deck.f
    mx, my, mw, mh = Inches(0.5), Inches(1.2), Inches(8.3), FOOTER_Y - Inches(0.12) - Inches(1.2)
    rw_px = int(_X(mw) / 914400 * 200)                     # 200 dpi
    rh_px = int(rw_px * _Y(mh) / _X(mw))
    big = tile_map(lat, lng, 16, rw_px, rh_px, "EMAP", rings=((500, "500 公尺・步行約 6 分"), (1000, "1 公里")))
    if big is None:
        log("（地理位置：國土測繪圖磚抓不到，略過這頁）")
        return False
    s = deck.new("地理位置")
    p_big = os.path.join(deck.tmp, "loc_map.png")
    big.save(p_big)  # 12-18 PNG 不開 optimize：慢 3 倍、檔案只小 2%(預覽一份省 30 秒)
    box(s, mx - Inches(0.06), my - Inches(0.06), mw + Inches(0.12), mh + Inches(0.12), WHITE, LINE)
    picture(s, p_big, mx, my, mw, mh, deck.tmp, lossless=True)
    rx, rw = Inches(9.1), Inches(3.75)
    ah = Inches(2.55)
    aw_px = int(_X(rw) / 914400 * 200)
    ah_px = int(aw_px * _Y(ah) / _X(rw))
    aerial = tile_map(lat, lng, 18, aw_px, ah_px, "PHOTO2")
    y = Inches(1.2)
    if aerial is not None:
        p_a = os.path.join(deck.tmp, "loc_aerial.jpg")
        aerial.save(p_a, quality=90)
        box(s, rx - Inches(0.06), y - Inches(0.06), rw + Inches(0.12), ah + Inches(0.12), WHITE, LINE)
        picture(s, p_a, rx, y, rw, ah, deck.tmp)
        text(s, rx + Inches(0.1), y + ah - Inches(0.42), Inches(1.6), Inches(0.36), "航照近照", 13, True, WHITE,
             anchor=MSO_ANCHOR.MIDDLE)
        y += ah + Inches(0.2)
    traffic = ""
    for p in f.get("points") or []:                         # 從訴求重點挑出講交通的那一句
        m = re.search(r"[^，。；,]*(捷運|輕軌|車站|火車|高鐵|交流道|公車|快速道路|國道)[^，。；,]*", p)
        if m:
            traffic = m.group(0).strip()
            break
    rows = [(k, v) for k, v in (("所在商圈", f.get("district")), ("鄰近學校", f.get("school")), ("交通", traffic)) if v]
    if not rows:
        rows = [("地址", f.get("door", ""))] if f.get("door") else [("地段地號", f.get("lots", ""))]    # 土地沒有門牌
    avail = FOOTER_Y - Inches(0.55) - y
    each = min(Inches(1.05), avail // len(rows))
    for k, v in rows:
        box(s, rx, y, rw, each - Inches(0.1), PANEL, LINE)
        text(s, rx + Inches(0.18), y + Inches(0.04), rw - Inches(0.3), Inches(0.38), k, 14, True, SKY_DK)
        text(s, rx + Inches(0.18), y + Inches(0.38), rw - Inches(0.3), each - Inches(0.5), v, 15 if len(v) <= 22 else 13, True, INK)
        y += each
    text(s, rx, FOOTER_Y - Inches(0.48), rw, Inches(0.36), "圖資：內政部國土測繪中心（電子地圖、正射影像）", 11, False, INK)
    return True


def find_layouts(roots, limit=2):
    """使用者自己放的格局平面圖(0.謄本、4.其他相關、案件資料夾、2.照片(含子資料夾)裡，檔名含「平面圖/格局/配置圖」，
    不含建物測量成果圖)，最多 2 張。2.照片 只找 PDF：照片檔在「挑照片」那邊(檔名有平面圖/格局 → 自動分成格局平面圖)，
    這裡再列會重複(12-16 使用者：格局圖、平面圖也可能放在 2.照片)"""
    out = []
    for r in roots:
        cand = []
        for sub in ("0.謄本", "4.其他相關", ""):
            cand += sorted(glob.glob(os.path.join(r, sub, "*")))
        for d, _, fs in os.walk(os.path.join(r, "2.照片")):
            cand += [os.path.join(d, n) for n in sorted(fs) if n.lower().endswith(".pdf")]
        for h in cand:
            b = os.path.basename(h)
            if (h.lower().endswith((".png", ".jpg", ".jpeg", ".webp", ".pdf")) and re.search(r"平面圖|格局|配置圖", b)
                    and "成果圖" not in b and b.lower() not in {os.path.basename(x).lower() for x in out}):
                out.append(h)
    return out[:limit] if limit else out


def layout_features(f):
    """格局平面圖右邊的重點：住起來怎樣(採光、陽台、衛浴、格局特色)優先，從「訴求重點」抓；
    坪數上一頁成果圖已經列過，只有重點不夠 6 項時才補回來"""
    t = "　".join(f.get("points") or [])
    light = re.search(r"([四三雙兩二]面採光|邊間)", t)
    light = light.group(1).replace("兩面", "雙面").replace("二面", "雙面") if light else ""
    balc = re.search(r"(前後大?陽台|雙陽台|景觀陽台|大陽台|前陽台|後陽台)", t)
    balc = balc.group(1).replace("大陽台", "陽台") if balc else ""
    if balc == "陽台":
        balc = "大陽台"
    if not balc and "陽台" in (f.get("attach_txt") or ""):
        balc = "有陽台"
    bath = ""
    if re.search(r"(雙|兩|二)(套)?衛", t):
        bath = "雙衛"
    if bath and re.search(r"衛[^，。；]{0,6}開窗|開窗[^，。；]{0,4}衛", t):
        bath += "開窗"
    if not bath:
        m = re.search(r"(\d+)衛", str(f.get("layout") or ""))
        if m and int(m.group(1)) >= 2:
            bath = f"{m.group(1)} 套衛浴"
    t2 = re.sub(r"挑高(大廳|門廳|大堂)", "", t)          # 「挑高大廳」是公設，不是這戶挑高
    feats = [k for k in ("格局方正", "無暗房", "挑高", "雙主臥", "大面寬") if k in t2]
    if "方正" in t and "格局方正" not in feats:
        feats.insert(0, "格局方正")
    rows = [(k, v) for k, v in (("格局", f.get("layout")), ("採光", light), ("陽台", balc), ("衛浴", bath),
                                ("格局特色", "、".join(feats[:3])), ("座向", f.get("facing")), ("樓層", f.get("floor"))) if v]
    for k, v in (("權狀坪數", f"{f['area']} 坪" if f.get("area") else ""),
                 ("主建物", f"{f['main']} 坪" if f.get("main") else "")):
        if len(rows) < 6 and v:
            rows.append((k, v))
    return rows[:7]


def slide_layout(deck, src, cont=False):
    """格局平面圖：左邊整張圖(不裁切、原像素不糊)，右邊格局與坪數重點"""
    f = deck.f
    if src.lower().endswith(".pdf"):
        import fitz
        doc = fitz.open(src)
        pix = doc[0].get_pixmap(matrix=fitz.Matrix(4, 4), alpha=False)
        png = os.path.join(deck.tmp, f"layout_{abs(hash(src)) % 10 ** 6}.png")
        pix.save(png)
        doc.close()
    else:
        png = src
    s = deck.new("格局平面圖" + ("（續）" if cont else ""))
    x, y, w, h = Inches(0.5), Inches(1.2), Inches(8.3), FOOTER_Y - Inches(0.12) - Inches(1.2)
    box(s, x, y, w, h, WHITE, LINE)
    picture(s, png, x + Inches(0.12), y + Inches(0.12), w - Inches(0.24), h - Inches(0.24), deck.tmp, mode="contain", lossless=True)
    rx, rw = Inches(9.1), Inches(3.75)
    rows = layout_features(f)
    yy = Inches(1.2)
    each = min(Inches(0.95), (FOOTER_Y - Inches(0.7) - yy) // max(1, len(rows)))
    for k, v in rows:
        box(s, rx, yy, rw, each - Inches(0.1), PANEL, LINE)
        text(s, rx + Inches(0.2), yy, Inches(1.3), each - Inches(0.1), k, 15, True, SKY_DK, anchor=MSO_ANCHOR.MIDDLE)
        text(s, rx + Inches(1.45), yy, rw - Inches(1.6), each - Inches(0.1), str(v), 18 if len(str(v)) <= 12 else 14, True, INK,
             anchor=MSO_ANCHOR.MIDDLE)
        yy += each
    text(s, rx, FOOTER_Y - Inches(0.55), rw, Inches(0.4), "平面圖為示意，實際以現況及權狀為準", 12, False, INK)


def image_plan_png(path, tmpdir):
    """電傳謄本的成果圖是圖片檔：取原始像素(不放大縮小)、找中間圖框裁切(找不到就整張)，存 PNG 無損"""
    im = ImageOps.exif_transpose(Image.open(path)).convert("RGB")
    im = _scan_plan_crop(im)
    out = os.path.join(tmpdir, f"planimg_{os.getpid()}_{abs(hash(path)) % 10 ** 6}.png")
    im.save(out)  # 12-18 PNG 不開 optimize：慢 3 倍、檔案只小 2%(預覽一份省 30 秒)
    return out


def slide_floorplan(deck, src, cont=False):
    f = deck.f
    s = deck.new("建物測量成果圖" + ("（續）" if cont else ""))
    if src.lower().endswith(".pdf"):
        png = pdf_region_png(src, deck.tmp, plan_clip, "plan")
    else:
        png = image_plan_png(src, deck.tmp)
    x, y, w, h = Inches(0.5), Inches(1.2), Inches(8.3), FOOTER_Y - Inches(0.12) - Inches(1.2)
    box(s, x, y, w, h, WHITE, LINE)
    picture(s, png, x + Inches(0.1), y + Inches(0.1), w - Inches(0.2), h - Inches(0.2), deck.tmp, mode="contain", lossless=True)
    rx, rw = Inches(9.1), Inches(3.75)
    # 總價再秀一次(提醒)
    gold(s, rx, Inches(1.2), rw, Inches(1.05))
    text(s, rx + Inches(0.25), Inches(1.2), Inches(1.4), Inches(1.05), f["price_label"], 18, True, WHITE, anchor=MSO_ANCHOR.MIDDLE)
    pt = f"{f['price']} {f['price_unit']}"
    text(s, rx + Inches(1.2), Inches(1.2), rw - Inches(1.4), Inches(1.05), pt, 30 if len(pt) <= 7 else 24, True, WHITE,
         PP_ALIGN.RIGHT, MSO_ANCHOR.MIDDLE)
    text(s, rx, Inches(2.4), rw, Inches(0.45), "登記面積（坪）", 17, True, SKY_DK)
    rows = [("主建物", f["main"]), ("附屬建物", f["attach"]), ("公共設施", f["public"])]
    rows = [(k, v) for k, v in rows if str(v).strip() and not _zero(v)]
    if f.get("park_ping"):
        rows.append(("　其中車位", f["park_ping"]))      # 車位坪數含在公設內
    # 透天：沒有公設 → 改列各層面積(較有用)；兩棟一起賣的各層已在樓層配置頁，這裡放不下也對不上這張圖
    if f.get("floors") and len(f["floors"]) > 1 and len(rows) <= 2 and not any(_floor_tag(k) for k, _ in f["floors"]):
        rows += [("　" + k, f"{v:g}") for k, v in f["floors"][:4]]
    rows.append(("權狀合計", f["area"]))
    step = min(Inches(0.84), (FOOTER_Y - Inches(0.5) - Inches(2.9)) // len(rows))     # 依版面高度排，不跑出頁面
    rh = step - Inches(0.1)
    yy = Inches(2.9)
    for i, (k, v) in enumerate(rows):
        last = i == len(rows) - 1
        if last:
            gold(s, rx, yy, rw, rh)
        else:
            box(s, rx, yy, rw, rh, WHITE, LINE)
        sub = k.startswith("　")
        text(s, rx + Inches(0.25), yy, Inches(1.8), rh, k, 15 if sub else 17, True, WHITE if last else INK, anchor=MSO_ANCHOR.MIDDLE)
        text(s, rx + Inches(1.9), yy, Inches(1.65), rh, str(v), 18 if sub else 22, True, WHITE if last else NUM, PP_ALIGN.RIGHT,
             MSO_ANCHOR.MIDDLE)
        yy += step
    text(s, rx, yy + Inches(0.05), rw, Inches(0.6), "資料來源：地政事務所建物測量成果圖", 12, False, INK)


def slide_cadastral(deck, pdf):
    f = deck.f
    s = deck.new("地籍圖")
    png = pdf_region_png(pdf, deck.tmp, cadastral_clip, "cadastral")
    x, y, w, h = Inches(0.5), Inches(1.2), Inches(8.3), FOOTER_Y - Inches(0.12) - Inches(1.2)
    box(s, x, y, w, h, WHITE, LINE)
    picture(s, png, x + Inches(0.1), y + Inches(0.1), w - Inches(0.2), h - Inches(0.2), deck.tmp, mode="contain", lossless=True)
    rx, rw = Inches(9.1), Inches(3.75)
    text(s, rx, Inches(1.2), rw, Inches(0.45), "土地資料", 17, True, SKY_DK)
    zc = "　".join(x for x in (f["zone"], f.get("landcat") or "") if x)     # 12-01：分區、使用地類別同一格
    rows = [("地段地號", f.get("lots") or ""), ("使用分區／使用地類別" if f.get("landcat") else "使用分區", zc),
            ("建蔽／容積", f.get("bcr_far") or ""), ("土地持分", f"{f['land']} 坪" if f["land"] else ""),
            ("面寬／深度" + ("" if f.get("dims") else "（量測參考）"), f.get("dims") or f.get("dims_cad", "")),
            ("臨路", f.get("roads_show", "")),
            ("比例尺", cadastral_scale(pdf))]
    rows = [(k, v) for k, v in rows if str(v).strip()]
    yy = Inches(1.72)
    pitch = min(Inches(1.04), (FOOTER_Y - Inches(0.65) - yy) // max(1, len(rows)))   # 項目多就縮格高，不被頁尾擋住
    for k, v in rows:
        box(s, rx, yy, rw, pitch - Inches(0.1), WHITE, LINE)
        text(s, rx + Inches(0.22), yy + Inches(0.04), rw - Inches(0.3), Inches(0.34), k, 13, True, INK)
        text(s, rx + Inches(0.22), yy + Inches(0.31), rw - Inches(0.3), pitch - Inches(0.42), str(v), 15, True, NUM)
        yy += pitch
    text(s, rx, yy + Inches(0.05), rw, Inches(0.6), "資料來源：地政事務所地籍圖謄本", 12, False, INK)


def zcert_files(roots):
    """0.謄本 裡附件「使用分區證明」存的正式證明書(一個地段一份)"""
    return [p for p in _globs(roots, os.path.join("0.謄本", "使用分區證明_*.pdf"))]


def zcert_info(pdf):
    """讀證明書 PDF 文字：發文日期、字號、各筆 (段, 地號, 分區)、都市計畫名稱、有效期限(發文後 8 個月)。讀不到的欄位留空"""
    import fitz
    doc = fitz.open(pdf)
    t = "\n".join(pg.get_text() for pg in doc)
    doc.close()
    info = {"org": "", "date": "", "no": "", "plan": "", "until": "", "rows": []}
    ln = [x.strip() for x in t.splitlines() if x.strip()]
    if ln and "政府" in ln[0]:
        info["org"] = ln[0]
    m = re.search(r"中華民國\s*(\d+)\s*年\s*(\d+)\s*月\s*(\d+)\s*日", t)
    if m:
        y, mo, dd = map(int, m.groups())
        info["date"] = f"{y}/{mo:02d}/{dd:02d}"
        mo2 = mo + 8
        y2, mo2 = y + (mo2 - 1) // 12, (mo2 - 1) % 12 + 1
        import calendar
        dd2 = min(dd, calendar.monthrange(y2 + 1911, mo2)[1])     # 6/30 + 8 個月 → 2/28(沒有 2/30)
        info["until"] = f"{y2}/{mo2:02d}/{dd2:02d}"
    m = re.search(r"字第\s*(\S+)\s*號", t)
    if m:
        info["no"] = m.group(1)
    m = re.search(r"都市計畫名稱[：:]\s*(\S+)", t)
    if m:
        info["plan"] = m.group(1)
    for i, x in enumerate(ln):
        if re.fullmatch(r"\d{4}-\d{4}", x) and 0 < i < len(ln) - 1:
            a, b = x.split("-")
            lot = str(int(a)) + (f"-{int(b)}" if int(b) else "")
            zone = re.sub(r"\s*[（(]註.*$", "", ln[i + 1]).strip()
            info["rows"].append((ln[i - 1], lot, zone))
    return info


def slide_zcert(deck, pdf):
    """土地使用分區證明書：左邊整張證明書(政府正式文件、不裁內容)，右邊大字列各筆地號的分區、發文日期、有效期限"""
    s = deck.new("土地使用分區證明")
    png = pdf_region_png(pdf, deck.tmp, lambda pg: None, "zcert")
    x, y, h = Inches(0.5), Inches(1.2), FOOTER_Y - Inches(0.12) - Inches(1.2)
    w = Inches(5.6)
    box(s, x, y, w, h, WHITE, LINE)
    picture(s, png, x + Inches(0.1), y + Inches(0.1), w - Inches(0.2), h - Inches(0.2), deck.tmp, mode="contain", lossless=True)
    try:
        info = zcert_info(pdf)
    except Exception as e:
        log(f"（證明書文字讀取失敗：{e}）")
        info = {"rows": []}
    rx, rw = Inches(6.45), SW - Inches(6.45) - Inches(0.5)
    text(s, rx, Inches(1.2), rw, Inches(0.45), "證明內容", 17, True, SKY_DK)
    rows = info["rows"][:6]
    yy = Inches(1.72)
    pitch = min(Inches(0.78), Inches(3.0) // max(1, len(rows)))
    for sec, lot, zone in rows:
        box(s, rx, yy, rw, pitch - Inches(0.1), WHITE, LINE)
        text(s, rx + Inches(0.22), yy, Inches(3.7), pitch - Inches(0.1), f"{sec} {lot} 地號", 15, True, INK,
             anchor=MSO_ANCHOR.MIDDLE)
        text(s, rx + Inches(3.9), yy, rw - Inches(4.1), pitch - Inches(0.1), zone, 20 if len(zone) <= 6 else 15, True, NUM, PP_ALIGN.RIGHT,
             MSO_ANCHOR.MIDDLE)
        yy += pitch
    if len(info["rows"]) > len(rows):
        text(s, rx, yy - Inches(0.05), rw, Inches(0.35), f"…共 {len(info['rows'])} 筆，詳見左邊證明書", 13, False, INK)
        yy += Inches(0.3)
    meta = [(k, v) for k, v in (("發文日期", info.get("date") and f"民國 {info['date']}"),
                                ("有效期限", info.get("until") and f"至民國 {info['until']}（8 個月）"),
                                ("都市計畫", info.get("plan"))) if v]
    yy += Inches(0.15)
    for k, v in meta:
        text(s, rx, yy, Inches(1.4), Inches(0.42), k, 14, True, INK, anchor=MSO_ANCHOR.MIDDLE)
        text(s, rx + Inches(1.4), yy, rw - Inches(1.4), Inches(0.42), v, 15, True, SKY_DK, anchor=MSO_ANCHOR.MIDDLE)
        yy += Inches(0.46)
    org = info.get("org") or "主管機關"
    text(s, rx, max(yy + Inches(0.1), FOOTER_Y - Inches(0.95)), rw, Inches(0.8),
         f"資料來源：{org} 土地使用分區證明書（電子證明，可掃證明書上 QR-code 驗證）", 12, False, INK)


def photo_ar(path):
    """照片顯示時的 寬/高(手機直拍照片有 EXIF 轉向，要算轉正後的)。讀不到當橫式 3:2"""
    try:
        im = Image.open(path)
        w, h = im.size
        try:
            if im.getexif().get(274) in (5, 6, 7, 8):
                w, h = h, w
        except Exception:
            pass
        return w / h if w and h else 1.5
    except Exception:
        return 1.5


def _crop_room(ar):
    """這張照片顯示比例可以改多少(最小倍數, 最大倍數)：
    橫式可以變更寬(裁上下的天花板/地板)到 1.6 倍 → 一張就能滿版(使用者 12-02：橫式滿滿的好看)；變窄(裁左右)只到 1.2 倍。
    直式只能差 1.12 倍(12-02：直式被裁掉下半部)。"""
    if ar >= 1.15:
        return 1 / 1.2, 1.6
    if ar <= 0.9:
        return 1 / 1.12, 1.12
    return 1 / 1.2, 1.2


def _kept_score(ar, d):
    """照片裁成比例 d 後還留多少的「好看分數」：橫式裁上下扣得輕、其他裁法扣得重"""
    kept = min(ar, d) / max(ar, d)
    if ar >= 1.15 and d > ar:
        return kept ** 0.5
    return kept ** 2


def _partitions(n, maxg=2):
    """n 張依序分成 1~maxg 組(每組連續)：[[0..n-1]]、[[0..k-1],[k..n-1]]、(maxg=3 再加三組)"""
    idx = list(range(n))
    out = [[idx]]
    for k in range(1, n):
        out.append([idx[:k], idx[k:]])
        if maxg >= 3:
            for j in range(k + 1, n):
                out.append([idx[:k], idx[k:j], idx[j:]])
    return out


def smart_layout(ars, x, y, w, h, gap, maxg=2):
    """依照片比例排版：試「一排／兩排(上下)／兩欄(左右)」(maxg=3：A4 直式再試三排)各種分法、各種裁切程度(每張照自己的可裁範圍)，
    挑「照片總面積 × 裁切好看分數」最高的；放不滿就置中。ars＝每張的 寬/高(實際比例)。
    回傳 (每張的框 [(x, y, w, h)]、填滿分數 0~1)"""
    n = len(ars)
    if not n:
        return [], 0.0
    k = SY / SX if SX else 1.0                   # 實際比例 → 設計座標比例(A4 頁面 SX≠SY)
    best = None
    page_ar = (w * SX) / (h * SY)                # 版面的實際比例
    ts = {0.62, 0.7, 0.8, 0.9, 1.0, 1.12, 1.25, 1.4, 1.6} | {page_ar / ar for ar in ars}   # 加「剛好撐滿版面」的比例
    for t in sorted(ts):
        ds = []
        for ar in ars:
            lo, hi = _crop_room(ar)
            ds.append(min(max(ar * t, ar * lo), ar * hi))
        dk = [d * k for d in ds]
        for groups in _partitions(n, maxg):
            for mode in ("rows", "cols"):
                cells = [None] * n
                if mode == "rows":       # 每組一排，上下疊
                    nat = [(w - gap * (len(g) - 1)) / sum(dk[i] for i in g) for g in groups]
                    sc = min(1.0, (h - gap * (len(groups) - 1)) / sum(nat))
                    tot = sum(nat) * sc + gap * (len(groups) - 1)
                    cy = y + (h - tot) / 2
                    for g, rh in zip(groups, nat):
                        rh *= sc
                        rw = sum(dk[i] * rh for i in g) + gap * (len(g) - 1)
                        cx = x + (w - rw) / 2
                        for i in g:
                            cells[i] = (cx, cy, dk[i] * rh, rh)
                            cx += dk[i] * rh + gap
                        cy += rh + gap
                else:                    # 每組一欄，左右並排
                    nat = [(h - gap * (len(g) - 1)) / sum(1 / dk[i] for i in g) for g in groups]
                    sc = min(1.0, (w - gap * (len(groups) - 1)) / sum(nat))
                    tot = sum(nat) * sc + gap * (len(groups) - 1)
                    cx = x + (w - tot) / 2
                    for g, cw in zip(groups, nat):
                        cw *= sc
                        colh = sum(cw / dk[i] for i in g) + gap * (len(g) - 1)
                        cy = y + (h - colh) / 2
                        for i in g:
                            cells[i] = (cx, cy, cw, cw / dk[i])
                            cy += cw / dk[i] + gap
                        cx += cw + gap
                score = sum(c[2] * c[3] * _kept_score(ar, d) for c, ar, d in zip(cells, ars, ds))
                areas = [c[2] * c[3] for c in cells]
                if max(ars) / min(ars) < 1.3:            # 照片方向都一樣：大小差太多(一大三小)扣分 → 四張橫式排田字
                    score *= (min(areas) / max(areas)) ** 0.15
                if best is None or score > best[0] * 1.001:
                    best = (score, cells)
    return [tuple(int(v) for v in c) for c in best[1]], best[0] / float(w * h)


BLUR_FILL = 0.72              # 照片頁填不到這麼滿 → 鋪模糊背景(不再多裁照片；使用者 12-02 選「都好」，直式不想被裁)
FILL_TRY = 0.93               # 12-17：填不到這麼滿(上下/左右留白) → 先試橫照多裁一點填滿(fill_rows)
LAST_DECK = None              # 最後一次 build 的 Deck(拿頁名)


def plan_photo_pages(chosen, template, page="a4l", theme=None):
    """12-17 整理與確認(第④步)上方的「頁面規劃」：照片頁會怎麼分、每頁幾張、排起來怎樣(不用真的做簡報)。
    回傳 [(頁名, 張數, 狀態, 說明)]；狀態 ok / crop(橫照會多裁一點填滿) / blur(照片比例不合，四周鋪霧化) / gap(會留一點白)。
    分頁跟真的做的時候一樣(photo_page_plan)；這頁選過排法就照選的那種算"""
    out = []
    for title, items, (x, y, w, h, gap), maxg in photo_page_plan(chosen, template, page, theme):
        ars = [p["ar"] if "ar" in p else photo_ar(p["path"]) for p in items]
        pick = chosen_cells(items, x, y, w, h, gap)
        if pick:
            fill = sum(c[2] * c[3] for c in pick) / float(w * h)
            st, why = ("ok", "用你選的排法") if fill >= BLUR_FILL else ("gap", "用你選的排法（四周會留白）")
        else:
            cells, fill = smart_layout(ars, x, y, w, h, gap, maxg=maxg)
            if fill >= FILL_TRY:
                st, why = "ok", "排得剛好"
            elif fill_rows(cells, ars, x, y, w, h, gap):
                st, why = "crop", "橫的照片會多裁一點，把版面填滿"
            elif fill < BLUR_FILL:
                st, why = "blur", "照片比例排不滿，空的地方會鋪霧化背景（可再加一張橫的照片）"
            else:
                st, why = "gap", "四周會留一點白"
        if len(items) == 1 and st != "ok":
            why += "；這頁只有 1 張"
        out.append((title, len(items), st, why))
    return out


def fill_rows(cells, ars, x, y, w, h, gap, min_ar=1.0):
    """12-17 使用者：照片頁上下一大片霧化(A4 直式＋一張直照＋兩張扁的橫照，不裁只填得到七成)→
    改成「橫照多裁一點把版面填滿，直照不裁」：每排拉高到填滿版面高度，直照照原比例變大，
    同一排的橫照平分剩下的寬度(變得比較方)。橫照被裁到比正方形還窄、或不是一排一排的排法 → 回 None(照舊鋪霧化)"""
    n = len(cells)
    if not n:
        return None
    order = sorted(range(n), key=lambda i: (cells[i][1], cells[i][0]))
    rows = []
    for i in order:
        c = cells[i]
        if rows and abs(cells[rows[-1][0]][1] - c[1]) <= 2 and abs(cells[rows[-1][0]][3] - c[3]) <= 2:
            rows[-1].append(i)
        else:
            rows.append([i])
    for a, b in zip(rows, rows[1:]):                 # 左右並排(一欄一欄)的排法不處理
        if cells[a[0]][1] + cells[a[0]][3] > cells[b[0]][1] + 1:
            return None
    flex = [k for k, r in enumerate(rows) if any(ars[i] >= 1 for i in r)]
    if not flex:
        return None
    fixed_h = sum(cells[r[0]][3] for k, r in enumerate(rows) if k not in flex)
    flex_h = sum(cells[rows[k][0]][3] for k in flex)
    avail = h - gap * (len(rows) - 1) - fixed_h
    if flex_h <= 0 or avail <= flex_h:
        return None
    sc = avail / flex_h
    out = [None] * n
    cy = y
    for k, r in enumerate(rows):
        rh = cells[r[0]][3] * (sc if k in flex else 1)
        wid = {i: cells[i][2] / cells[i][3] * rh for i in r if ars[i] < 1}     # 直照照原比例
        fl = [i for i in r if ars[i] >= 1]
        if fl:
            rest = w - gap * (len(r) - 1) - sum(wid.values())
            tot = sum(cells[i][2] for i in fl)
            if rest <= 0 or tot <= 0:
                return None
            for i in fl:
                wid[i] = rest * cells[i][2] / tot
                if wid[i] * SX / (rh * SY) < min_ar:  # 橫照被裁得比正方形還窄 → 不要
                    return None
            cx = x
        else:
            cx = x + (w - sum(wid.values()) - gap * (len(r) - 1)) / 2
        for i in sorted(r, key=lambda i: cells[i][0]):
            out[i] = (int(cx), int(cy), int(wid[i]), int(rh))
            cx += wid[i] + gap
        cy += rh + gap
    return out


def blur_backdrop(slide, path, x, y, w, h, tmpdir):
    """照片放大模糊、調淡一點，鋪滿 (x,y,w,h)：照片四周的空白變成同色系的背景"""
    from PIL import ImageFilter
    pw = 480
    ph = max(1, int(pw * (h * SY) / (w * SX)))
    try:
        src = Image.open(path)
        src.draft("RGB", (pw, pw))
        im = ImageOps.exif_transpose(src).convert("RGB")
    except Exception:
        return None
    im = ImageOps.fit(im, (pw, ph), Image.BILINEAR).filter(ImageFilter.GaussianBlur(18))
    im = Image.blend(ImageEnhance.Color(im).enhance(0.8), Image.new("RGB", im.size, (255, 255, 255)), 0.28)
    out = os.path.join(tmpdir, f"blur_{abs(hash((path, w, h))) % 10 ** 8}.jpg")
    im.save(out, quality=85)
    return slide.shapes.add_picture(out, _X(x), _Y(y), _X(w), _Y(h))


# ---------------------------------------------------------------- 12-17 照片頁可以選排法
PHOTO_LAYOUTS = {}        # {版面:照片名排序 → 排法代號}；行銷簡報視窗選的(同一個 dict，存在行銷簡報設定.json)
PAGE_KEY = "a4l"          # 現在在做哪種版面(set_page 設)


def layout_key(items, page=None):
    """這一頁(這幾張照片)在這種版面的代號：版面＋照片檔名(排序，跟頁內順序無關)"""
    return (page or PAGE_KEY) + ":" + "/".join(sorted(os.path.basename(p["path"]).lower() for p in items))


def _layout_one(ars, groups, mode, x, y, w, h, gap):
    """跟 smart_layout 同一套算法，但分組(連續的位置)、方向(rows 一排一排／cols 一欄一欄)指定好 → (分數, 框)"""
    n = len(ars)
    k = SY / SX if SX else 1.0
    page_ar = (w * SX) / (h * SY)
    ts = {0.62, 0.7, 0.8, 0.9, 1.0, 1.12, 1.25, 1.4, 1.6} | {page_ar / ar for ar in ars}
    best = None
    for t in sorted(ts):
        ds = []
        for ar in ars:
            lo, hi = _crop_room(ar)
            ds.append(min(max(ar * t, ar * lo), ar * hi))
        dk = [d * k for d in ds]
        cells = [None] * n
        if mode == "rows":
            nat = [(w - gap * (len(g) - 1)) / sum(dk[i] for i in g) for g in groups]
            sc = min(1.0, (h - gap * (len(groups) - 1)) / sum(nat))
            tot = sum(nat) * sc + gap * (len(groups) - 1)
            cy = y + (h - tot) / 2
            for g, rh in zip(groups, nat):
                rh *= sc
                rw = sum(dk[i] * rh for i in g) + gap * (len(g) - 1)
                cx = x + (w - rw) / 2
                for i in g:
                    cells[i] = (cx, cy, dk[i] * rh, rh)
                    cx += dk[i] * rh + gap
                cy += rh + gap
        else:
            nat = [(h - gap * (len(g) - 1)) / sum(1 / dk[i] for i in g) for g in groups]
            sc = min(1.0, (w - gap * (len(groups) - 1)) / sum(nat))
            tot = sum(nat) * sc + gap * (len(groups) - 1)
            cx = x + (w - tot) / 2
            for g, cw in zip(groups, nat):
                cw *= sc
                colh = sum(cw / dk[i] for i in g) + gap * (len(g) - 1)
                cy = y + (h - colh) / 2
                for i in g:
                    cells[i] = (cx, cy, cw, cw / dk[i])
                    cy += cw / dk[i] + gap
                cx += cw + gap
        score = sum(c[2] * c[3] * _kept_score(ar, d) for c, ar, d in zip(cells, ars, ds))
        if best is None or score > best[0] * 1.001:
            best = (score, cells)
    return best[0], [tuple(int(v) for v in c) for c in best[1]]


def _finish_cells(cells, ars, x, y, w, h, gap, mode="rows"):
    """畫的時候一樣：一排一排的排法填不滿 → 橫照多裁一點填滿(直照不裁)"""
    if mode != "rows":
        return cells
    fill = sum(c[2] * c[3] for c in cells) / float(w * h)
    if fill < FILL_TRY:
        full = fill_rows(cells, ars, x, y, w, h, gap)
        if full:
            return full
    return cells


def layout_cells(lid, items, x, y, w, h, gap):
    """排法代號(「rows:a.jpg,b.jpg|c.jpg」，照片用檔名)→ 每張照片的框(照 items 的順序)；對不上回 None"""
    try:
        if lid.startswith("frac:"):               # 固定樣式／自己排的：照比例放
            fr = _parse_frac(lid, items)
            if not fr:
                return None
            return [(int(x + fr[i][0][0] * w), int(y + fr[i][0][1] * h), int(fr[i][0][2] * w), int(fr[i][0][3] * h))
                    for i in range(len(items))]
        mode, rest = lid.split(":", 1)
        names = [os.path.basename(p["path"]).lower() for p in items]
        groups_n = [g.split(",") for g in rest.split("|")]
        flat = [nm for g in groups_n for nm in g]
        if mode not in ("rows", "cols") or sorted(flat) != sorted(names):
            return None
        order = [names.index(nm) for nm in flat]
        ars = [items[i]["ar"] if "ar" in items[i] else photo_ar(items[i]["path"]) for i in order]
        groups, k = [], 0
        for g in groups_n:
            groups.append(list(range(k, k + len(g))))
            k += len(g)
        _, cells = _layout_one(ars, groups, mode, x, y, w, h, gap)
        cells = _finish_cells(cells, ars, x, y, w, h, gap, mode)
        out = [None] * len(items)
        for pos, i in enumerate(order):
            out[i] = cells[pos]
        return out
    except Exception:
        return None


def layout_focus(lid, items):
    """自己排的：每張照片在框裡露出哪一塊(0~1，左/上→右/下)；沒指定的 None(照平常的裁法)"""
    try:
        if lid and lid.startswith("frac:"):
            fr = _parse_frac(lid, items)
            if fr:
                return [fr[i][1] for i in range(len(items))]
    except Exception:
        pass
    return [None] * len(items)


def chosen_focus(items):
    return layout_focus(PHOTO_LAYOUTS.get(layout_key(items)), items)


def chosen_cells(items, x, y, w, h, gap):
    """這頁使用者在視窗選過排法 → 那種排法的框；沒選(或照片變了)→ None(照自動)"""
    lid = PHOTO_LAYOUTS.get(layout_key(items))
    return layout_cells(lid, items, x, y, w, h, gap) if lid else None


MIN_KEPT = 0.7           # 排法選項：裁上下變扁至少留七成(裁太兇的不列；裁左右另算，見 too_cropped)
LAYOUT_NAMES = {}        # 排法代號 → 樣式名稱(固定樣式才有，視窗小樣下面顯示)


def _template_fracs(n, gx, gy):
    """12-17 固定樣式(一大多小、田字…)：[(名稱, [每格(x, y, w, h)，0~1＝照片區的比例], 大格是第幾格或 None)]
    gx/gy＝照片間距佔照片區寬/高的比例"""
    out = []
    A = 0.62                                    # 大張佔 62%
    if n == 2:
        out += [("左大右小", [(0, 0, A - gx / 2, 1), (A + gx / 2, 0, 1 - A - gx / 2, 1)], 0),
                ("上大下小", [(0, 0, 1, A - gy / 2), (0, A + gy / 2, 1, 1 - A - gy / 2)], 0)]
    elif n == 3:
        rw, bh = 1 - A - gx / 2, 1 - A - gy / 2
        out += [("左一大、右兩張", [(0, 0, A - gx / 2, 1), (A + gx / 2, 0, rw, 0.5 - gy / 2),
                                   (A + gx / 2, 0.5 + gy / 2, rw, 0.5 - gy / 2)], 0),
                ("右一大、左兩張", [(1 - A + gx / 2, 0, A - gx / 2, 1), (0, 0, rw, 0.5 - gy / 2),
                                   (0, 0.5 + gy / 2, rw, 0.5 - gy / 2)], 0),
                ("上一大、下兩張", [(0, 0, 1, A - gy / 2), (0, A + gy / 2, 0.5 - gx / 2, bh),
                                   (0.5 + gx / 2, A + gy / 2, 0.5 - gx / 2, bh)], 0),
                ("下一大、上兩張", [(0, 1 - A + gy / 2, 1, A - gy / 2), (0, 0, 0.5 - gx / 2, bh),
                                   (0.5 + gx / 2, 0, 0.5 - gx / 2, bh)], 0)]
    elif n == 4:
        hw, hh = 0.5 - gx / 2, 0.5 - gy / 2
        th, tw = (1 - 2 * gy) / 3, (1 - 2 * gx) / 3
        rw, bh = 1 - A - gx / 2, 1 - A - gy / 2
        out += [("田字", [(0, 0, hw, hh), (0.5 + gx / 2, 0, hw, hh), (0, 0.5 + gy / 2, hw, hh),
                         (0.5 + gx / 2, 0.5 + gy / 2, hw, hh)], None),
                ("左一大、右三張", [(0, 0, A - gx / 2, 1)] + [(A + gx / 2, i * (th + gy), rw, th) for i in range(3)], 0),
                ("上一大、下三張", [(0, 0, 1, A - gy / 2)] + [(i * (tw + gx), A + gy / 2, tw, bh) for i in range(3)], 0)]
    return out


def _frac_id(names_sorted, assign, fracs, focus=None):
    """排法代號(固定樣式/自己排)：frac:照片序號@x,y,w,h[@fx,fy];…  照片序號＝照片檔名排序後的位置(檔名有逗號也不怕)"""
    parts = []
    for k, (nm, (fx_, fy_, fw, fh)) in enumerate(zip(assign, fracs)):
        s_ = f"{names_sorted.index(nm)}@{fx_:.4f},{fy_:.4f},{fw:.4f},{fh:.4f}"
        if focus and focus[k] is not None:
            s_ += "@%.3f,%.3f" % tuple(focus[k])
        parts.append(s_)
    return "frac:" + ";".join(parts)


def _parse_frac(lid, items):
    """frac 代號 → {照片 index: ((x,y,w,h 比例), focus 或 None)}；對不上回 None"""
    names = [os.path.basename(p["path"]).lower() for p in items]
    srt = sorted(names)
    out = {}
    for part in lid.split(":", 1)[1].split(";"):
        bits = part.split("@")
        i = int(bits[0])
        if not 0 <= i < len(srt):
            return None
        r = tuple(float(v) for v in bits[1].split(","))
        foc = tuple(float(v) for v in bits[2].split(",")) if len(bits) > 2 else None
        if len(r) != 4:
            return None
        out[names.index(srt[i])] = (r, foc)
    return out if len(out) == len(items) else None


def layout_options(items, x, y, w, h, gap, maxg=2, limit=8):
    """這頁照片可以怎麼排 → [(代號, 框[照 items 順序], 填滿比例)]，最多 limit 種、好看的在前。
    第一種＝現在自動選的那種(代號 "auto")；太空(填不到六成)、跟別種長得一樣的不列。1 張照片沒得選回 []"""
    from itertools import permutations
    n = len(items)
    if n < 2:
        return []
    names = [os.path.basename(p["path"]).lower() for p in items]
    ars = [p["ar"] if "ar" in p else photo_ar(p["path"]) for p in items]
    q = lambda c: (round((c[0] - x) / w * 25), round((c[1] - y) / h * 25), round(c[2] / w * 25), round(c[3] / h * 25))
    sig = lambda cells: tuple(sorted(q(c) for c in cells))
    area = lambda cells: sum(c[2] * c[3] for c in cells) / float(w * h)
    cells0, fill0 = smart_layout(ars, x, y, w, h, gap, maxg=maxg)
    full = fill_rows(cells0, ars, x, y, w, h, gap) if fill0 < FILL_TRY else None
    auto = full or cells0
    out = [("auto", auto, area(auto))]
    seen = {sig(auto)}
    cands = []
    for order in permutations(range(n)):
        a = [ars[i] for i in order]
        for groups in _partitions(n, maxg):
            for mode in ("rows", "cols"):
                score, cells = _layout_one(a, groups, mode, x, y, w, h, gap)
                cells = _finish_cells(cells, a, x, y, w, h, gap, mode)
                back = [None] * n
                for pos, i in enumerate(order):
                    back[i] = cells[pos]
                lid = mode + ":" + "|".join(",".join(names[order[i]] for i in g) for g in groups)
                cands.append((score, lid, back))
    # 12-17 使用者：要更多 → 加固定樣式(一大多小、田字…)，「誰當大張」每張都試
    srt = sorted(names)
    for tname, fracs, big in _template_fracs(n, gap / float(w), gap / float(h)):
        orders = [list(range(n))] if big is None else \
            [[b] + [i for i in range(n) if i != b] for b in range(n)]
        for order in orders:
            cells = [None] * n
            sc_ = 0.0
            for slot, i in enumerate(order):
                fx_, fy_, fw, fh = fracs[slot]
                c = (int(x + fx_ * w), int(y + fy_ * h), int(fw * w), int(fh * h))
                cells[i] = c
                d = c[2] * SX / (c[3] * SY)
                sc_ += c[2] * c[3] * _kept_score(ars[i], d)
            lid = _frac_id(srt, [names[i] for i in order], fracs)
            LAYOUT_NAMES[lid] = tname
            cells = layout_cells(lid, items, x, y, w, h, gap) or cells     # 跟做簡報時一樣(代號只記到小數 4 位)
            cands.append((sc_, lid, cells))
    cands.sort(key=lambda c: -c[0])

    def too_cropped(cells):
        """裁太兇：裁上下變扁(12-17 使用者嫌下排太扁)留不到七成；橫照裁左右變方留不到六成
        (把版面填滿那種本來就裁左右，使用者 12-17 選過)；直照/方的裁左右留不到八成"""
        for c, ar in zip(cells, ars):
            if not c or c[3] <= 0:
                continue
            d = c[2] * SX / (c[3] * SY)
            if d > ar:
                if ar / d < MIN_KEPT:
                    return True
            elif d / ar < (0.6 if ar >= 1.15 else 0.8):
                return True
        return False
    for score, lid, cells in cands:
        s_ = sig(cells)
        # 12-17 使用者：下排照片被裁很扁(上下裁掉近四成)→ 裁掉超過三成的排法不列(推薦那種照舊)
        if s_ in seen or area(cells) < 0.6 or too_cropped(cells):
            continue
        seen.add(s_)
        out.append((lid, cells, area(cells)))
        if len(out) >= limit:
            break
    return out


def cover_of(chosen, template, page):
    """封面用哪張(跟各版型 build 一樣的挑法)"""
    by = {c: ordered([p for p in chosen if p["cat"] == c]) for c in CATS}
    if page == "a4p":
        cats = (["封面", "空拍", "基地現況", EXT_CAT, STREET_CAT] if template in ("land", "farm", "factory")
                else ["封面", EXT_CAT, STREET_CAT, "陽台景觀", "客廳"])
    elif template == "factory":
        cats = ["封面", "空拍", EXT_CAT, STREET_CAT]
    elif template in ("land", "farm"):
        cats = ["封面", "空拍", "基地現況", EXT_CAT, STREET_CAT]
    elif template in ("villa", "shop"):
        cats = ["封面", EXT_CAT, SHOP_CAT, STREET_CAT, "陽台景觀", "客廳"]
    else:
        cats = ["封面", "陽台景觀", EXT_CAT, "客廳", "辦公室"]
    for c in cats:
        if by.get(c):
            return by[c][0]
    return None


def photo_page_plan(chosen, template, page="a4l", theme=None):
    """照片頁會怎麼分頁(跟真的做簡報一樣)→ [(頁名, 照片[], (x, y, w, h, gap), maxg)]。
    會改到頁面座標(set_page)，用完的人自己決定要不要再 set_page"""
    global SW, SH, SX, SY
    set_page(page if page in PAGES else "a4l")
    globals()["PAGE_KEY"] = page if page in PAGES else "a4l"
    portrait = page == "a4p"
    if portrait:                              # marketing_deck_portrait.build：設計單位＝實際吋
        SW, SH = REAL_W, REAL_H
        SX = SY = 1.0
        mg, foot = Inches(0.28), Inches(0.9)
        if (theme or THEME) == "fzt":
            L, R, top, bot = mg + Inches(0.3), SW - mg - Inches(0.3), mg + Inches(0.32), SH - mg - foot - Inches(0.05)
        else:
            L, R, top, bot = Inches(0.45), SW - Inches(0.45), Inches(1.15), SH - Inches(0.27) - Inches(0.12)
        area, maxg = (L, top, R - L, bot - top, Inches(0.16)), 3
    else:
        area, maxg = photo_area(), 2
    cover = cover_of(chosen, template, page)
    shuffle = portrait or template in ("factory", "land", "farm", "villa", "shop")
    groups = []
    for title, cats, cap in photo_pages_for(template):
        items = ordered([p for p in chosen if p["cat"] in cats])
        if shuffle and cover is not None and cover in items and len(items) > 1:
            items = [p for p in items if p is not cover] + [cover]
        groups.append((title, items, None, cap))
    ar_of = lambda its: [p["ar"] if "ar" in p else photo_ar(p["path"]) for p in its]
    if portrait:
        chunks = photo_chunks(groups, fill=lambda its: smart_layout(ar_of(its), *area, maxg=3)[1], lonely=0.8)
    else:
        chunks = photo_chunks(groups)
    return [(t, its, area, maxg) for t, its, _ in chunks if its]


def smart_cells(ars, x, y, w, h, gap):
    return smart_layout(ars, x, y, w, h, gap)[0]


def photo_area():
    """照片頁放照片的範圍(跟 slide_photos 一樣)"""
    top = Inches(1.2)
    return Inches(0.5), top, SW - Inches(1.0), FOOTER_Y - Inches(0.12) - top, Inches(0.18)


def page_fill(items):
    """這幾張照片放同一頁時填得多滿(0~1；已扣裁切)"""
    x, y, w, h, gap = photo_area()
    return smart_layout([p["ar"] if "ar" in p else photo_ar(p["path"]) for p in items], x, y, w, h, gap)[1]


def _join_titles(a, b):
    """「室內精選｜客餐廳」＋「室內精選｜臥室・衛浴」→「室內精選｜客餐廳／臥室・衛浴」；不同大類用「／」接"""
    pa, pb = a.split("｜", 1), b.split("｜", 1)
    if len(pa) == 2 and len(pb) == 2 and pa[0] == pb[0]:
        return f"{a}／{pb[1]}"
    return f"{a}／{b}"


def photo_chunks(groups, cap_default=4, fill=None, lonely=0.62):
    """照片頁怎麼分頁：groups＝[(標題, 照片[], 說明或 None, 每頁上限)]。
    一類太多 → 平均分成幾頁(5 張=3+2)。照片少的頁(例：一兩張直式，左右一大片空白)→ 跟下一類合在一頁，
    但只有「合起來比較滿」才合(12-02 使用者：一張橫式本來就滿版很好看，不要硬合成兩張留一堆白)。
    fill(照片[]) → 填滿分數；預設照實際照片比例算。lonely＝填滿分數低於這個才算「太空要找人合」
    (A4 直式一張橫式只填 2/3 頁 → 用 0.8，兩張橫式上下疊；同事 FB 的直式 DM 都這樣排)。回傳 [(標題, 照片[], 說明)]"""
    fill = fill or page_fill
    chunks = []
    for title, items, note, cap in groups:
        start = 0
        for k, size in enumerate(split_pages(len(items), cap or cap_default)):
            chunks.append([title + ("（續）" if k else ""), items[start:start + size], note, 1])
            start += size
    out = []
    cache = {}

    def f(its):
        key = tuple(id(x) for x in its)
        if key not in cache:
            cache[key] = fill(its)
        return cache[key]
    for c in chunks:
        p = out[-1] if out else None
        if p and p[3] < 3 and len(p[1]) + len(c[1]) <= 4:
            fa, fb, fm = f(p[1]), f(c[1]), f(p[1] + c[1])
            if min(fa, fb) < lonely and fm > max(fa, fb) + 0.05:
                p[0] = _join_titles(p[0], c[0])
                p[1] = p[1] + c[1]
                p[2] = None              # 「X 樓景觀視野」只說一類，合併後不放
                p[3] += 1
                continue
        out.append(c)
    # 同一類兩張橫式擠一頁上下很空、各自一頁都能滿版 → 分開(12-02 使用者：橫式各一頁滿滿的好看)
    final = []
    for t, its, note, n in out:
        if n == 1 and len(its) == 2 and f(its) < 0.65 and all(f([x]) > 0.85 for x in its):
            final += [[t, its[:1], note, n], [t + ("" if t.endswith("（續）") else "（續）"), its[1:], note, n]]
        else:
            final.append([t, its, note, n])
    return [(t, its, note) for t, its, note, _ in final]


def slide_photos(deck, title, items, note=None):
    if not items:
        return
    s = deck.new(title)
    top = Inches(1.2)
    bottom = FOOTER_Y - Inches(0.12) if not note else FOOTER_Y - Inches(0.7)
    deck.photos(s, items, Inches(0.5), top, SW - Inches(1.0), bottom - top)
    if note:
        text(s, Inches(0.5), bottom + Inches(0.06), SW - Inches(1.0), Inches(0.55), note, 17, True, SKY_DK, anchor=MSO_ANCHOR.MIDDLE)


def crop_104(pdf, tmpdir, rows=8, max_ratio=None):
    """104 實價網 PDF：從表格標題列往下截前幾筆成交(字大、好讀)。
    max_ratio(高/寬)有給 → 在放得下的範圍內盡量多截幾筆(最多 15 筆)"""
    import fitz
    doc = fitz.open(pdf)
    pg = doc[0]
    head = pg.search_for("交易標的")
    if not head:
        return None
    top = head[0].y0 - 6
    # 每筆左邊有編號「1.」「2.」…(在第一欄) → 用編號定位每一列，截到第 rows 筆的下緣
    want = 15 if max_ratio else rows
    ys = []
    for k in range(1, want + 2):
        hits = [r for r in pg.search_for(f"{k}.") if r.x0 < head[0].x1 + 30 and r.y0 > head[0].y1]
        if not hits:
            break
        ys.append(min(h.y0 for h in hits))
    words_all = pg.get_text("words")
    xs0 = [w[0] for w in words_all if w[1] >= top] + [w[2] for w in words_all if w[1] >= top]
    tab_w = (max(xs0) - min(xs0) + 12) if xs0 else pg.rect.width
    if len(ys) >= 2:
        pitch = (ys[-1] - ys[0]) / (len(ys) - 1)
        n = min(want, len(ys))
        if max_ratio:                       # 依版面能放的高度決定筆數
            while n > 3 and (ys[n - 1] + pitch * 0.62 - top) / tab_w > max_ratio * 1.15:   # 容許稍窄、把高度填滿
                n -= 1
        bottom = ys[n - 1] + pitch * 0.62
    else:
        bottom = min(pg.rect.y1 - 20, top + 360)
    words = pg.get_text("words")
    xs = [w[0] for w in words if top <= w[1] <= bottom] + [w[2] for w in words if top <= w[1] <= bottom]
    left, right = (min(xs) - 6, max(xs) + 6) if xs else (pg.rect.x0, pg.rect.x1)
    clip = fitz.Rect(max(0, left), top, min(pg.rect.x1, right), bottom)
    pix = pg.get_pixmap(matrix=fitz.Matrix(3, 3), clip=clip, alpha=False)
    out = os.path.join(tmpdir, f"p104_{os.getpid()}.png")
    pix.save(out)
    # 截到的這幾筆的單價(「@34.5萬」)→ 右邊顯示範圍與平均(照抄來源數字，不推算)
    units = []
    for w in pg.get_text("words", clip=clip):
        m = re.match(r"^(?:地)?[@＠]([\d.]+)萬", w[4])    # 104 用全形「＠」
        if m:
            units.append(float(m.group(1)))
    return out, [u for u in units if u > 0]


NOTE_H = Inches(0.8)          # 行情頁下方「行情說明」只留一兩行
MARKET_LW = Inches(9.75)      # 行情頁左邊表格區寬(右欄收窄，表格放大)


def market_ratio():
    """行情頁左邊表格區能放的 高/寬(實際頁面)：給 crop_104 決定截幾筆"""
    lw = MARKET_LW - Inches(0.2)
    h = FOOTER_Y - Inches(0.12) - Inches(1.2) - Inches(0.2) - Inches(0.15) - NOTE_H
    return _Y(h) / _X(lw)


def slide_market(deck, market_img, source, units=None):
    f = deck.f
    s = deck.new("市場行情")
    lx, lw = Inches(0.5), MARKET_LW
    bottom = FOOTER_Y - Inches(0.12)
    note_top = Inches(1.2)
    if market_img:
        # 表格框貼合圖片高度(A4 比螢幕高，下面空間給「行情說明」)
        iw, ih = Image.open(market_img).size
        real_w = _X(lw - Inches(0.2))
        dh = int(real_w * ih / iw / SY)
        dh = min(dh, bottom - Inches(1.2) - Inches(0.2) - Inches(0.15) - NOTE_H)
        box(s, lx, Inches(1.2), lw, dh + Inches(0.2), WHITE, LINE)
        picture(s, market_img, lx + Inches(0.1), Inches(1.3), lw - Inches(0.2), dh, deck.tmp, mode="contain")
        note_top = Inches(1.2) + dh + Inches(0.35)
    if bottom - note_top > Inches(0.4):
        box(s, lx, note_top, lw, bottom - note_top, PANEL, LINE)
        text(s, lx + Inches(0.2), note_top + Inches(0.06), lw - Inches(0.4), bottom - note_top - Inches(0.12),
             "行情說明：（請依實價登錄補充周邊近期租金行情與比較）" if f["deal"] == "租" else
             "行情說明：（請依實價登錄補充同社區、周邊近期成交與比較）", 15, False, INK, anchor=MSO_ANCHOR.MIDDLE)
    rx, rw = Inches(10.45), Inches(2.4)
    gold(s, rx, Inches(1.2), rw, Inches(1.9))
    text(s, rx + Inches(0.22), Inches(1.3), rw, Inches(0.45), "本案租金" if f["deal"] == "租" else "本案開價", 16, True, WHITE)
    text(s, rx + Inches(0.22), Inches(1.72), rw - Inches(0.35), Inches(0.75), f"{f['price']} {f['price_unit']}", 32, True, WHITE)
    if f["unit"] and f["deal"] != "租":
        text(s, rx + Inches(0.22), Inches(2.38), rw - Inches(0.35), Inches(0.68), f"建物單價約\n{f['unit']} 萬/坪", 15, True, WHITE,
             spacing=1.0)
    y = Inches(3.3)
    if units:
        box(s, rx, y, rw, Inches(2.2), WHITE, LINE)
        text(s, rx + Inches(0.2), y + Inches(0.1), rw - Inches(0.3), Inches(0.45), f"表列 {len(units)} 筆成交單價", 15, True, SKY_DK)
        text(s, rx + Inches(0.2), y + Inches(0.6), rw - Inches(0.3), Inches(0.6),
             f"{min(units):.1f}～{max(units):.1f}", 26, True, NUM)
        text(s, rx + Inches(0.2), y + Inches(1.15), rw - Inches(0.3), Inches(0.4), "萬/坪", 14, True, INK)
        text(s, rx + Inches(0.2), y + Inches(1.55), rw - Inches(0.3), Inches(0.5),
             f"平均約 {sum(units) / len(units):.1f} 萬/坪", 17, True, GOLD_LO)
        y += Inches(2.35)
    text(s, rx, y, rw, Inches(0.9), f"資料來源：{source}（提供客戶前請再查證）", 11, False, INK)


def slide_back(deck, phones, show_agents=True):
    """封底：直式 LOGO＋Full Life＋公司電話(可選)。12-11：分享版(show_agents=False)不放專案人員(以前漏了，分享版封底有自己的姓名電話)"""
    f = deck.f
    s = deck.new()
    box(s, 0, 0, SW, SH, WHITE, radius=False)
    gold(s, 0, SH - Inches(0.35), SW, Inches(0.35), radius=False)
    lv = asset(ASSET_LOGO_V)
    if lv:
        iw, ih = Image.open(lv).size
        h = _Y(Inches(3.3))
        w = int(h * iw / ih)
        s.shapes.add_picture(lv, (REAL_W - w) // 2, _Y(Inches(0.9)), w, h)
    fl = asset(ASSET_FULLLIFE)
    if fl:
        iw, ih = Image.open(fl).size
        w = _X(Inches(3.6))
        s.shapes.add_picture(fl, (REAL_W - w) // 2, _Y(Inches(4.45)), w, int(w * ih / iw))
    text(s, Inches(0.5), Inches(5.35), SW - Inches(1.0), Inches(0.7), f"{COMPANY}　{COMPANY_TEL}", 26, True, SKY_DK,
         PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
    agents = [f"{nm} {phones.get(nm, '')}".strip() for nm in f["agents"][:3]] if show_agents else []
    if agents:
        text(s, Inches(0.5), Inches(6.05), SW - Inches(1.0), Inches(0.6), "專案人員：" + "　".join(agents), 18, True, INK,
             PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)


# ---------------------------------------------------------------- 主流程
def build(case_dir, base_dir, d, exp, chosen, out_path, show_agents=True, back_cover=False, template="building", sel=None):
    """sel＝「頁面內容」步驟的選擇 {單元: {on, pick}}；None＝照預設自動帶"""
    f = facts(d, case_dir)
    f["tpl"] = template
    try:
        save_ad_copies(case_dir, chosen)
    except Exception as e:
        log(f"（照片另存到「2.照片\\廣告」失敗：{e}）")
    try:
        load_captions([p["path"] for p in chosen if p.get("path")])
    except Exception as e:
        log(f"（照片文字標籤檢查失敗：{e}）")
    if template in FLAT_ONLY and REAL_H > REAL_W:      # 只有橫式的版型(12-16 起工業版也有直式，目前沒有)
        log("（這個版型只有橫式，已改用 A4 橫式）")
        set_page("a4l")
    if template == "factory" and REAL_H > REAL_W:     # 12-16 使用者：工業版也要 A4 直式
        import marketing_deck_portrait
        return marketing_deck_portrait.build(sys.modules[__name__], case_dir, base_dir, d, exp, chosen, out_path, f,
                                             show_agents=show_agents, back_cover=True, sel=sel, template=template)
    if template == "factory":               # 工業版橫式(滿版空拍、分割方案)
        import marketing_deck_factory
        return marketing_deck_factory.build(sys.modules[__name__], case_dir, base_dir, d, exp, chosen, out_path, f,
                                            show_agents=show_agents, sel=sel)
    if template in ("land", "farm") and REAL_H > REAL_W:      # 12-15 使用者：土地版也要 A4 直式 → 直式排版(土地內容)
        import marketing_deck_portrait
        return marketing_deck_portrait.build(sys.modules[__name__], case_dir, base_dir, d, exp, chosen, out_path, f,
                                             show_agents=show_agents, back_cover=True, sel=sel, template=template)
    if template in ("land", "farm"):         # 土地版橫式(滿版空拍)
        import marketing_deck_land
        return marketing_deck_land.build(sys.modules[__name__], case_dir, base_dir, d, exp, chosen, out_path, f,
                                         show_agents=show_agents, sel=sel, farm=is_farm(d))
    if REAL_H > REAL_W:                     # A4 直式：另一套直式排版(保留富住通外框、LOGO、售/租章、封底)
        import marketing_deck_portrait
        return marketing_deck_portrait.build(sys.modules[__name__], case_dir, base_dir, d, exp, chosen, out_path, f,
                                             show_agents=show_agents, back_cover=True, sel=sel, template=template)
    if template in ("villa", "shop"):       # 店面版用透天版的版面(滿版封面、亮點數字)，內容換成店面的重點
        import marketing_deck_street
        return marketing_deck_street.build(sys.modules[__name__], case_dir, base_dir, d, exp, chosen, out_path, f,
                                           show_agents=show_agents, sel=sel, kind=template)
    f["tpl"] = template                     # 商辦版：大樓版的版面，基本資料換成管理費、公設比，照片頁換辦公空間
    tmp = tempfile.mkdtemp(prefix="deck_")
    deck = Deck(f, tmp)
    by = {c: ordered([p for p in chosen if p["cat"] == c]) for c in CATS}
    cover = (by["封面"] or by["陽台景觀"] or by[EXT_CAT] or by["客廳"] or by["辦公室"] or [None])[0]
    roots = [r for r in (case_dir, exp) if r]

    def first(pattern):
        for r in roots:
            hits = sorted(glob.glob(os.path.join(r, pattern)))
            if hits:
                return hits[0]
        return None
    map_png = first(os.path.join("4.其他相關", "gui_map_screenshot.png"))
    # 建物測量成果圖：電子謄本 PDF 優先；沒有就用電傳謄本的圖片檔(檔名含「建物測量成果圖」，可能分 _1、_2 多張)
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
    plans = plan_pages(sel_paths(sel, "plan", plans))
    cad_pdf = (cadastral_pdfs(roots) or [None])[0]
    cad_pages = sel_paths(sel, "cadastral", [cad_pdf] if cad_pdf else [])
    if cad_pages:      # 量面寬深度用：選了好幾份時，用不是行銷圖的那份(行銷圖量不準)
        cad_pdf = next((p for p in cad_pages if "_行銷" not in os.path.basename(p)), cad_pages[0])
    # 行情：使用者選的(可多份/不放)；沒選過 → 104(社區優先)、沒有才內政部；租件只用「租賃」那份
    rent = f["deal"] == "租"
    market_picks = sel_paths(sel, "market", market_default(roots, rent))

    # 面寬／深度：物件編輯器有填就用；沒填 → 有建物先量建物測量成果圖(向量檔、面積對得上才用)，
    #   再不行才依地籍圖比例尺量土地(標註版有路名可判斷臨路邊)，都標明「參考」
    f["dims_show"], f["roads_show"] = f["dims"], ""
    if not f["dims"] and plans and plans[0].lower().endswith(".pdf"):
        try:
            big = max([v for _, v in f.get("floors") or []] or [_num(f.get("main")) or 0])
            pd_ = plan_dims(plans[0], big * 3.30579 if big else None)
        except Exception as e:
            pd_ = None
            log(f"（成果圖量測失敗：{e}）")
        if pd_:
            f["dims"] = f["dims_show"] = f"約 {pd_[0]:g}／{pd_[1]:g} 米（依建物測量成果圖，參考）"
            log(f"面寬／深度：物件編輯器沒填，依建物測量成果圖量測 {f['dims_show']}")
    if cad_pdf:
        try:
            dm = parcel_dims(cad_pdf)
        except Exception as e:
            dm = None
            log(f"（地籍圖量測失敗：{e}）")
        if dm:
            f["roads_show"] = "、".join(f"{n} {l:g}米" for n, l in dm["roads"])
            if not f["dims"]:
                f["dims_show"] = f"約 {dm['frontage']:g}／{dm['depth']:g} 米（參考）"
                f["dims_cad"] = f"約 {dm['frontage']:g}／{dm['depth']:g} 米" + ("" if dm["road"] else "（未判斷臨路）")
                log(f"面寬／深度：物件編輯器沒填，依地籍圖量測建議 {f['dims_show']}")
    phones = lookup_phones(f["agents"], base_dir)
    log("製作：封面"); slide_cover(deck, cover, phones, show_agents)
    cover_done()                          # 12-18 只做封面
    log("製作：基本資料"); slide_basic(deck)
    if sel_on(sel, "overview"):
        log("製作：物件總覽"); slide_overview(deck, map_png)
    ll = case_coords(case_dir, base_dir, d) if sel_on(sel, "location") else None
    if ll:
        log("製作：地理位置（下載國土測繪地圖）")
        slide_location(deck, *ll)
    else:
        log("（data.json 沒有這個案件的座標，略過地理位置頁）")
    for src in cad_pages:
        log("製作：地籍圖"); slide_cadastral(deck, src)
    for src in sel_paths(sel, "zcert", zcert_files(roots)):
        log("製作：土地使用分區證明"); slide_zcert(deck, src)
    for i, src in enumerate(plans):
        log("製作：建物測量成果圖" + (f"（{i + 1}）" if len(plans) > 1 else "")); slide_floorplan(deck, src, cont=i > 0)
    # 格局平面圖：照片裡選了「格局平面圖」的(2.照片)優先，再加 0.謄本/4.其他相關 裡檔名有平面圖/格局的；同檔名只放一次
    layouts = [p["path"] for p in by[LAYOUT_CAT]]
    names = {os.path.basename(x).lower() for x in layouts}
    layouts += [x for x in sel_paths(sel, "layout", find_layouts(roots)) if os.path.basename(x).lower() not in names]
    for i, src in enumerate(layouts[:6]):
        log(f"製作：格局平面圖（{os.path.basename(src)}）"); slide_layout(deck, src, cont=i > 0)
    log("製作：照片頁")
    groups = []
    for title, cats, cap in photo_pages_for(template):
        items = ordered([p for p in chosen if p["cat"] in cats])
        note = None
        if "陽台景觀" in cats:
            # 頁名/「X 樓景觀視野」要跟照片相符：分類是「陽台景觀」且說明提到景觀/視野才算景觀；
            # 前後陽台(或說明沒提景觀的，例 陽台洗衣空間)不加景觀字樣
            def _cap(p):
                return (p.get("cap") if p.get("cap") is not None else caption_of(p)) or ""
            view = any(p["cat"] == "陽台景觀" and ("景" in _cap(p) or "視野" in _cap(p)) for p in items)
            plain = any(not (p["cat"] == "陽台景觀" and ("景" in _cap(p) or "視野" in _cap(p))) for p in items)
            title = "景觀・陽台" if (view and plain) else ("景觀陽台" if view else "前後陽台")
            if view and f["floor"]:
                note = f"{f['floor'].split('/')[0].strip()}景觀視野"
        groups.append((title, items, note, cap))
    for title, items, note in photo_chunks(groups):     # 太多平均分頁、太少相鄰兩類合一頁
        slide_photos(deck, title, items, note)
    market_slides(deck, f, market_picks, tmp)
    if back_cover:
        log("製作：封底"); slide_back(deck, phones, show_agents)
    unique_shape_ids(deck.prs)
    deck.prs.save(out_path)
    try:
        import shutil
        shutil.rmtree(tmp, ignore_errors=True)
    except Exception:
        pass
    return deck.n


# ---------------------------------------------------------------- 頁面內容(使用者選要不要、用哪份資料)
def _globs(roots, *pats):
    out, seen = [], set()
    for r in roots:
        for pat in pats:
            for h in sorted(glob.glob(os.path.join(r, pat))):
                k = os.path.basename(h).lower()
                if k not in seen:
                    seen.add(k)
                    out.append(h)
    return out


def cadastral_pdfs(roots):
    """0.謄本 的地籍圖 PDF：標註版在前(新的在前)，再來原檔。
    12-11 使用者：兩筆地號合成一張的標註檔叫「…_合併_標註.pdf」，以前檔名有「合併」一律略過 → 只剩原始地籍圖。
    只略過工具的中間檔(…_合併.pdf、_temp)、合併列印、行銷圖"""
    def ok(p):
        b = os.path.basename(p)
        stem = os.path.splitext(b)[0]
        return not ("_temp" in b or "合併列印" in b or stem.endswith("_合併"))
    mt = lambda p: os.path.getmtime(p) if os.path.exists(p) else 0
    allp = [c for c in _globs(roots, os.path.join("0.謄本", "*地籍圖*.pdf")) if ok(c)]
    # 12-17 使用者：電子謄本下載的地籍圖叫 114TC097145PIC1.pdf(檔名沒有「地籍圖」)→ 看 PDF 第一頁是不是「地籍圖謄本」
    try:
        import transcript_intake as TI
        seen = {os.path.basename(c).lower() for c in allp}
        allp += [c for c in _globs(roots, os.path.join("0.謄本", "*.pdf"))
                 if os.path.basename(c).lower() not in seen and ok(c) and TI.looks_cadastral(c)]
    except Exception:
        pass
    # 順序：標註 → 行銷(地籍圖工具做的行銷圖 PDF，使用者以前就會選它) → 原檔；同類新的在前
    marked = sorted((c for c in allp if "標註" in os.path.basename(c) and "_行銷" not in os.path.basename(c)),
                    key=mt, reverse=True)
    cards = sorted((c for c in allp if "_行銷" in os.path.basename(c)), key=mt, reverse=True)

    # 12-11 使用者：原始檔有好幾頁 → 也可以選工具接好的「…_合併.pdf」(一張看全部，還沒標註)
    def _pages(p):
        try:
            import fitz
            with fitz.open(p) as d_:
                return len(d_)
        except Exception:
            return 0
    merged = []
    for c in _globs(roots, os.path.join("0.謄本", "*地籍圖*_合併.pdf")):
        src = c[:-len("_合併.pdf")] + ".pdf"
        if "合併列印" not in os.path.basename(c) and (not os.path.exists(src) or _pages(src) > 1):
            merged.append(c)
    return marked + cards + merged + [c for c in allp if c not in marked and c not in cards]


def pdf_png(pdf):
    """PDF 第一頁 → PNG(暫存資料夾，同一份 PDF 沒改就不重轉)；圖片檔直接回傳；失敗回 None"""
    import hashlib
    import tempfile
    if not pdf.lower().endswith(".pdf"):
        return pdf
    try:
        h = hashlib.md5(f"{pdf}|{os.path.getmtime(pdf)}".encode("utf-8")).hexdigest()[:12]
    except OSError:
        return None
    dst = os.path.join(tempfile.gettempdir(), "landreg_card_png", h, os.path.splitext(os.path.basename(pdf))[0] + ".png")
    if not os.path.exists(dst):
        try:
            import fitz
            os.makedirs(os.path.dirname(dst), exist_ok=True)
            with fitz.open(pdf) as doc:
                doc[0].get_pixmap(matrix=fitz.Matrix(4, 4)).save(dst)      # 向量圖放大 4 倍轉，不糊
        except Exception:
            return None
    return dst


def cad_files(roots):
    """12-11 使用者：地籍圖只要一格 —— 標註、行銷、合併(原始多頁)、原始 都在裡面選一份。
    行銷圖只存成圖片(沒有 PDF)的也列進來，放在行銷 PDF 後面"""
    pdfs = cadastral_pdfs(roots)
    stems = {os.path.splitext(p)[0] for p in pdfs}
    pngs = [p for p in _globs(roots, os.path.join("0.謄本", "*_行銷*.png")) if os.path.splitext(p)[0] not in stems]
    at = max([i + 1 for i, p in enumerate(pdfs) if "_行銷" in os.path.basename(p)] +
             [i + 1 for i, p in enumerate(pdfs) if "標註" in os.path.basename(p)] + [0])
    return pdfs[:at] + pngs + pdfs[at:]


def zoning_files(roots, with_zone_png=False):
    """「使用分區」的候選：都市計畫圖、(都市計畫使用分區)、全國土地使用分區，再加國土測繪截圖。
    12-11 使用者：國土測繪有多筆土地時一張就全部看得到 → 也要能選"""
    pats = [os.path.join("1.基本資料", "png", "*都市計畫圖*.png")]
    if with_zone_png:
        pats.append(os.path.join("1.基本資料", "png", "*都市計畫使用分區*.png"))
    pats += [os.path.join("1.基本資料", "*全國土地使用分區*.pdf"), os.path.join("1.基本資料", "png", "*國土測繪*.png")]
    return _globs(roots, *pats)


def zoning_default(files):
    """預設一份：都市計畫圖是一筆一張 → 好幾筆地號時改用國土測繪(一張看全部)；否則第一份"""
    nlsc = [p for p in files if "國土測繪" in os.path.basename(p)]
    city = [p for p in files if "都市計畫圖" in os.path.basename(p)]
    if nlsc and len(city) > 1:
        return nlsc[:1]
    return files[:1]


def nlzone_files(roots):
    """國土功能分區查詢結果(附件「國土分區」：1.基本資料\\08_國土分區-*.pdf，一筆地號一份)"""
    return _globs(roots, os.path.join("1.基本資料", "*國土分區*.pdf"), os.path.join("1.基本資料", "png", "*國土分區*.png"))


def cad_default(files):
    """預設：有行銷圖用行銷圖(以前「地籍與現況」有就用它)，沒有用第一份(標註優先)"""
    return [next((p for p in files if "_行銷" in os.path.basename(p)), files[0])] if files else []


def cad_choice(sel, roots):
    """做簡報用：([要放的地籍圖，可多份], 要不要旁邊加航照)。12-11 使用者：各項要能多選
    舊設定還有「地籍與現況」(card)單元(12-11 以前)：它勾著 → 用行銷圖＋航照"""
    files = cad_files(roots)
    old = (sel or {}).get("card")
    if old is not None and "cad_aerial" not in (sel or {}):
        if old.get("on", True) and any("_行銷" in os.path.basename(p) for p in files):
            return cad_default(files), True
    return sel_paths(sel, "cadastral", cad_default(files)), sel_on(sel, "cad_aerial")


def card_images(roots):
    """地籍圖工具的「行銷圖」圖片(新的在前)。工具可以只存 PDF(存成：PDF)→ 轉成 PNG(暫存資料夾)來用；
    同名的 PNG 比 PDF 舊也用 PDF 轉的(12-11：這次行銷圖只存了 PDF，簡報說「沒有行銷圖」)"""
    import hashlib
    import tempfile
    mt = lambda p: os.path.getmtime(p) if os.path.exists(p) else 0
    pngs = _globs(roots, os.path.join("0.謄本", "*_行銷*.png"))
    out = list(pngs)
    for pdf in _globs(roots, os.path.join("0.謄本", "*_行銷*.pdf")):
        twin = os.path.splitext(pdf)[0] + ".png"
        if twin in pngs and mt(twin) >= mt(pdf):
            continue
        h = hashlib.md5(f"{pdf}|{mt(pdf)}".encode("utf-8")).hexdigest()[:12]
        dst = os.path.join(tempfile.gettempdir(), "landreg_card_png", h, os.path.splitext(os.path.basename(pdf))[0] + ".png")
        if not os.path.exists(dst):
            try:
                import fitz
                os.makedirs(os.path.dirname(dst), exist_ok=True)
                with fitz.open(pdf) as doc:
                    doc[0].get_pixmap(matrix=fitz.Matrix(4, 4)).save(dst)      # 向量圖放大 4 倍轉，不糊
            except Exception:
                continue
        if twin in out:
            out.remove(twin)
        out.append(dst)
    src_t = lambda p: mt(p) if not p.startswith(tempfile.gettempdir()) else max(
        (mt(q) for q in _globs(roots, os.path.join("0.謄本", os.path.splitext(os.path.basename(p))[0] + ".pdf"))), default=0)
    return sorted(out, key=src_t, reverse=True)


def _no_data(path):
    """104 查詢結果 PDF 寫「無成交資料」→ True(這份放進簡報只會是空表)"""
    if not path.lower().endswith(".pdf"):
        return False
    try:
        import fitz
        doc = fitz.open(path)
        t = doc[0].get_text()
        doc.close()
        return "無成交資料" in t
    except Exception:
        return False


def market_default(roots, rent):
    """沒選過時的行情預設：104(社區那份優先於地段那份，查無資料的不算)；沒有才用內政部截圖。租件只用檔名有「租賃」的"""
    p104 = [p for p in _globs(roots, os.path.join("3.行情", "104實價登錄-*.pdf"))
            if ("租賃" in os.path.basename(p)) == rent and not _no_data(p)]
    p104.sort(key=lambda p: ("段" in os.path.basename(p), os.path.basename(p)))
    if p104:
        return [p104[0]]
    pngs = [p for p in _globs(roots, os.path.join("3.行情", "*.png")) if ("租賃" in os.path.basename(p)) == rent]
    pick = [p for p in pngs if "內政部實價登錄" in os.path.basename(p)] or pngs
    return pick[:1]


def collect_sections(case_dir, exp, template, d):
    """「頁面內容」步驟要列的單元(依簡報順序)＋每個單元找得到的資料。
    回傳 [{key, title, desc, multi, cands:[(路徑, 顯示名)], pick:[預設路徑], on, empty}]
    empty＝沒資料時的說明(這種單元不能勾)"""
    f = facts(d, case_dir)
    roots = [r for r in (case_dir, exp) if r]
    rent = f["deal"] == "租"
    villa = template in ("villa", "shop")         # 店面版用透天版的頁面(亮點、周邊機能、使用分區)
    out = []

    def add(key, title, desc, cands=None, pick=None, multi=False, on=True, empty=""):
        cands = cands if cands is not None else []
        out.append({"key": key, "title": title, "desc": desc, "multi": multi,
                    "cands": [(p, _cand_label(p)) for p in cands], "pick": list(pick or []),
                    "on": bool(on) and (not empty or bool(cands)) and (not cands or bool(pick)),   # 有資料但預設一份都沒選(例：租件沒有租賃行情)→ 先不勾
                    "empty": empty if not cands else "", "needs": cands is not None})

    def add_zcert():
        zc = zcert_files(roots)
        add("zcert", "土地使用分區證明", "政府核發的正式證明書(附件「使用分區證明」申請)；一個地段一份，每份一頁", zc, zc,
            multi=True, empty="0.謄本 沒有使用分區證明(要的話到附件勾「使用分區證明」申請，要繳費)")

    if template == "factory":
        import marketing_deck_factory as mf
        ex = mf.load_extra(case_dir)
        cads = cad_files(roots)
        add("cadastral", "地籍圖", "標註、行銷圖(地籍圖工具做的)、合併、原始檔；可選多份，每份一頁", cads, cad_default(cads), multi=True,
            empty="0.謄本 沒有地籍圖謄本")
        add("cad_aerial", "地籍圖旁加航照", "地籍圖那頁右邊放航照現況（需要案件座標）", None)
        add_zcert()
        imgs = [h for h in _globs(roots, os.path.join("2.照片", "*分割*"), os.path.join("4.其他相關", "*分割*"))
                if h.lower().endswith(IMG_EXT)]
        add("split", "分割銷售方案", "按「填寫」輸入各區坪數、單價，差額自動算；圖檔檔名含「分割」會自動列出，沒圖用航照", imgs, imgs[:1],
            on=bool(ex.get("split")) or str(d.get("分割銷售", "")) == "是")
        out[-1].update(editor=True, case_dir=case_dir, cands_optional=True)
        add("location", "交通位置", "大範圍地圖(1、3 公里圈)＋航照(需要案件座標)", None)
        add("law", "法規與應注意事項", "使用分區、工廠登記＋按「填寫」輸入應注意事項", None)
        out[-1].update(editor=True, case_dir=case_dir)
        add("neighbors", "周邊廠商", "經濟部工廠清冊：2 公里內家數、主要產業、最近的工廠", None)
        plans = _globs(roots, os.path.join("0.謄本", "*建物測量成果圖*.pdf"))
        add("plan", "建物測量成果圖", "廠房才需要；可選多張，每張一頁", plans, plans[:1], multi=True, empty="0.謄本 沒有建物測量成果圖")
        mk = _globs(roots, os.path.join("3.行情", "104實價登錄-*.pdf"), os.path.join("3.行情", "*.png"))
        add("market", "市場行情", "可選 104 實價網、內政部實價，或都不放", mk, market_default(roots, rent), multi=True,
            empty="3.行情 沒有實價資料")
        return out
    if template in ("land", "farm"):
        import marketing_deck_land as ml
        farm = is_farm(d)
        ex = ml.load_extra(case_dir)
        cads = cad_files(roots)
        add("cadastral", "地籍圖", "標註、行銷圖(地籍圖工具做的)、合併、原始檔；可選多份，每份一頁", cads, cad_default(cads), multi=True,
            empty="0.謄本 沒有地籍圖謄本")
        add("cad_aerial", "地籍圖旁加航照", "地籍圖那頁右邊放航照現況（需要案件座標）", None)
        add_zcert()
        zon = zoning_files(roots)
        add("zoning", "使用分區", "都市計畫圖或國土測繪(多筆地號一張看全部)，只取地圖區＋分區、建蔽容積；可選多張，每張一頁", zon,
            zoning_default(zon), multi=True,
            empty="1.基本資料 沒有都市計畫截圖")
        nz = nlzone_files(roots)
        add("nlzone", "國土分區", "國土功能分區查詢結果(附件「國土分區」)；一筆地號一份，可選多份", nz, nz[:1], multi=True,
            empty="1.基本資料 沒有國土分區查詢結果(要的話到附件勾「國土分區」)")
        if farm:
            add("develop", "農地資訊", "面積(公頃)、農舍條件；都市計畫農業區列能做什麼、持有優勢", None)
        else:
            ok = bool(_num(d.get("總地坪")) and _num(d.get("容積率")))
            add("develop", "開發試算", "可建樓地板(基準容積)、每坪容積地價" + ("" if ok else "（物件編輯器要先填土地坪數、容積率）"),
                None, on=ok)
        imgs = [h for h in _globs(roots, os.path.join("2.照片", "*分割*"), os.path.join("4.其他相關", "*分割*"))
                if h.lower().endswith(IMG_EXT)]
        add("split", "分割銷售方案", "按「填寫」輸入各區坪數、單價，差額自動算；圖檔檔名含「分割」會自動列出，沒圖用航照", imgs, imgs[:1],
            on=bool(ex.get("split")))
        out[-1].update(editor=True, case_dir=case_dir, cands_optional=True, mod="land", farm=farm)
        add("location", "地理位置", "國土測繪中心電子地圖＋航照(需要案件座標)", None)
        fac = _globs(roots, os.path.join("1.基本資料", "*重要設施*.pdf"))
        add("facility", "周邊機能", "重要設施地圖＋距離表；可選多份，每份一頁", fac, fac[:1], multi=True,
            empty="1.基本資料 沒有「重要設施」查詢結果")
        add("notes", "現況說明" if farm else "利多消息", "按「填寫」一行一點" + ("（水源、種植現況、農路）" if farm else "（重劃、交通建設、周邊建案）"),
            None, on=bool(ex.get("notes")))
        out[-1].update(editor=True, case_dir=case_dir, mod="land", farm=farm)
        mk = _globs(roots, os.path.join("3.行情", "104實價登錄-*.pdf"), os.path.join("3.行情", "*.png"))
        add("market", "市場行情", "可選 104 實價網、內政部實價，或都不放", mk, market_default(roots, rent), multi=True,
            empty="3.行情 沒有實價資料")
        return out
    if villa:
        add("overview", "物件亮點", "面寬、臨路、坪數、樓層等數字＋物件特色", None)
        if f.get("floors"):
            add("floors", "樓層配置", "各樓層面積長條圖(透天專用)", None)
    else:
        add("overview", "物件總覽", "訴求重點＋地圖截圖", None)
    add("location", "地理位置", "國土測繪中心電子地圖＋航照(需要案件座標)", None)
    if villa:
        fac = _globs(roots, os.path.join("1.基本資料", "*重要設施*.pdf"))
        add("facility", "周邊機能", "重要設施地圖＋距離表；可選多份，每份一頁", fac, fac[:1], multi=True,
            empty="1.基本資料 沒有「重要設施」查詢結果")
        zon = zoning_files(roots, with_zone_png=True)    # 高雄以外只有全國土地使用分區；國土測繪多筆地號一張看全部
        add("zoning", "使用分區", "都市計畫圖或國土測繪，只取地圖區＋分區、建蔽容積；可選多張，每張一頁", zon, zoning_default(zon),
            multi=True,
            empty="1.基本資料 沒有都市計畫截圖")
    cads = cadastral_pdfs(roots)      # 檔名自己改過的(例：425地號畫線地籍圖)也算；兩筆合成一張的「_合併_標註」也算
    add("cadastral", "地籍圖", "地籍圖謄本(標註版優先)；可選多份，每份一頁", cads, cads[:1], multi=True,
        empty="0.謄本 沒有地籍圖謄本")
    add_zcert()
    plans =_globs(roots, os.path.join("0.謄本", "*建物測量成果圖*.pdf"))
    imgs = [h for h in _globs(roots, os.path.join("0.謄本", "*建物測量成果圖*")) if h.lower().endswith((".png", ".jpg", ".jpeg"))]
    add("plan", "建物測量成果圖", "可選多張，每張一頁", plans + imgs, plans or imgs[:3], multi=True,
        empty="0.謄本 沒有建物測量成果圖")
    lays = find_layouts(roots, limit=None)
    add("layout", "格局平面圖", "0.謄本／4.其他相關 裡檔名有平面圖、格局的圖，2.照片裡的 PDF 也算(2.照片裡的照片檔在「挑照片」選分類)", lays, lays[:4],
        multi=True, on=bool(lays), empty="沒有找到平面圖檔(可在挑照片時把照片分類成「格局平面圖」)")
    mk = _globs(roots, os.path.join("3.行情", "104實價登錄-*.pdf"), os.path.join("3.行情", "*.png"))
    mk.sort(key=lambda p: (("租賃" in os.path.basename(p)) != rent, not os.path.basename(p).startswith("104"),
                           os.path.basename(p)))
    add("market", "市場行情", "可選 104 實價網、內政部實價，或都不放；選幾份就幾頁" +
        ("（租件：請選檔名有「租賃」的）" if rent else ""), mk, market_default(roots, rent), multi=True,
        empty="3.行情 沒有實價資料，請先跑「實價登錄」「104 實價網」")
    return out


def _cand_label(path):
    b = os.path.splitext(os.path.basename(path))[0]
    for pre, tag in (("104實價登錄-", "104｜"), ("內政部實價登錄-", "內政部｜"), ("地籍圖謄本-", ""), ("建物測量成果圖-", "")):
        if b.startswith(pre):
            b = tag + b[len(pre):]
            break
    return b + ("（無成交資料）" if b.startswith("104｜") and _no_data(path) else "")


def apply_saved_sections(sections, saved):
    """上次存的選擇(on、pick)套回去；存的檔案已不存在就用預設"""
    saved = dict(saved or {})
    if "card" in saved and "cad_aerial" not in saved:      # 12-11 以前的設定：「地籍與現況」併進「地籍圖」＋「加航照」
        c_on = bool(saved.pop("card").get("on", True))
        saved["cad_aerial"] = {"on": c_on, "pick": []}
        if c_on:
            saved.pop("cadastral", None)                      # 以前用行銷圖 → 地籍圖用預設(行銷圖)
    for sec in sections:
        sv = (saved or {}).get(sec["key"])
        if not sv:
            continue
        if sv.get("none") and sec["cands"]:          # 上次存的時候沒資料、現在有了 → 用預設
            continue
        if not sec["empty"]:
            sec["on"] = bool(sv.get("on", True))
        if sec["cands"] and "pick" in sv:
            have = {p for p, _ in sec["cands"]}
            pk = [p for p in sv["pick"] if p in have]
            if pk or not sv["pick"]:
                sec["pick"] = pk
    return sections


def sections_to_sel(sections):
    # none＝存的時候這個單元根本沒資料(勾不了)；下次打開有資料了就用預設，不要照「沒勾」(12-17 地籍圖補了還是沒勾)
    return {s["key"]: dict({"on": s["on"], "pick": list(s["pick"])}, **({"none": True} if s.get("needs") and not s["cands"] else {}))
            for s in sections}


def merge_sections(old, new, added=()):
    """「頁面內容」重新找檔案(12-17 使用者：改了檔名、剛放進資料夾，按上一步再下一步還是沒有)：
    new＝重新收集的單元；old＝這次視窗裡已經勾好的。原本就有資料的單元照你勾的(不見的檔拿掉)；
    原本沒資料、現在有的 → 用預設(勾起來)；added＝剛用「＋ 加入檔案」放進來的 → 一定勾"""
    prev = {s["key"]: s for s in old or []}
    added = {os.path.normcase(os.path.abspath(p)) for p in added or ()}
    for sec in new:
        o = prev.get(sec["key"])
        have = [p for p, _ in sec["cands"]]
        if o is not None and o["cands"]:
            sec["on"] = o["on"] if not sec["empty"] else False
            if sec["cands"]:
                sec["pick"] = [p for p in o["pick"] if p in have]
        elif o is not None and not o.get("needs"):          # 沒有檔案的單元(地理位置、開發試算…)照你勾的
            sec["on"] = o["on"]
        elif o is not None and have:                         # 原本沒資料、現在有了(上次存的「沒勾」不算)→ 勾起來
            sec["pick"] = sec["pick"] or have[:1]
            sec["on"] = True
        new_ones = [p for p in have if os.path.normcase(os.path.abspath(p)) in added]
        if new_ones:
            if not sec["multi"] or not sec["on"]:            # 原本這頁沒勾 → 只用剛放進來的(不把以前記住的也帶回來)
                sec["pick"] = new_ones if sec["multi"] else new_ones[:1]
            else:
                sec["pick"] += [p for p in new_ones if p not in sec["pick"]]
            sec["on"] = True
        if o is not None:                                    # 「填寫」單元帶的東西留著
            for k in ("editor", "case_dir", "cands_optional", "mod", "farm"):
                if k in o and k not in sec:
                    sec[k] = o[k]
    return new


# 「＋ 加入檔案」：單元 → (放進哪個資料夾, 檔名要有的字(行銷簡報靠它找), 可以選的副檔名)
ADD_FILE = {
    "cadastral": ("0.謄本", "地籍圖", (".pdf",)),
    "plan": ("0.謄本", "建物測量成果圖", (".pdf", ".png", ".jpg", ".jpeg")),
    "layout": ("4.其他相關", "平面圖", (".pdf", ".png", ".jpg", ".jpeg")),
    "facility": ("1.基本資料", "重要設施", (".pdf",)),
    "zcert": ("0.謄本", "使用分區證明_", (".pdf",)),
}


def add_file_name(key, src):
    """加入檔案時的新檔名：原本檔名就有那個字就不改，沒有就在前面加(例：114TC…PIC1.pdf → 地籍圖-114TC…PIC1.pdf)"""
    b = os.path.basename(src)
    kw = ADD_FILE[key][1]
    if kw.endswith("_"):
        return b if b.startswith(kw) else kw + b
    if key == "layout" and re.search(r"平面圖|格局|配置圖", b):
        return b
    return b if kw in b else f"{kw}-{b}"


def add_files(case_dir, key, paths):
    """把選的檔「複製」進案件資料夾(原檔不動)；同名同大小當作已經有了，同名不同內容加 _2、_3…。回放進去的路徑"""
    import shutil
    sub, _kw, exts = ADD_FILE[key]
    dst_dir = os.path.join(case_dir, sub)
    os.makedirs(dst_dir, exist_ok=True)
    out = []
    for src in paths:
        if not src.lower().endswith(exts) or not os.path.isfile(src):
            continue
        name = add_file_name(key, src)
        stem, ext = os.path.splitext(name)
        dst, n = os.path.join(dst_dir, name), 1
        while os.path.exists(dst):
            if os.path.normcase(os.path.abspath(dst)) == os.path.normcase(os.path.abspath(src)) or (
                    os.path.getsize(dst) == os.path.getsize(src)):
                break
            n += 1
            dst = os.path.join(dst_dir, f"{stem}_{n}{ext}")
        if not os.path.exists(dst):
            shutil.copy2(src, dst)
        out.append(dst)
    return out


def sel_on(sel, key):
    return not sel or key not in sel or bool(sel[key].get("on", True))


def sel_paths(sel, key, default):
    """這個單元要用的檔案：沒選過 → default；關掉 → []；選過 → 使用者選的(檔案還在的)"""
    if not sel or key not in sel:
        return list(default)
    if not sel[key].get("on", True):
        return []
    pk = [p for p in sel[key].get("pick") or [] if os.path.exists(p)]
    return pk if pk or not sel[key].get("pick") else list(default)


def market_slides(deck, f, picks, tmp):
    """依選的行情檔各做一頁：104 PDF 截表格(字大)、內政部 PNG 直接放"""
    rent = f["deal"] == "租"
    n = 0
    for p in picks:
        if p.lower().endswith(".pdf"):
            try:
                r = crop_104(p, tmp, max_ratio=market_ratio())
            except Exception as e:
                r = None
                log(f"（104 實價截取失敗：{e}）")
            if not r:
                log(f"（{os.path.basename(p)} 截不到成交表格，略過）")
                continue
            img, units, src = r[0], r[1], "104 行情通實價網"
        else:
            img, units, src = p, None, "內政部實價登錄"
        log(f"製作：市場行情（{_cand_label(p)}）")
        slide_market(deck, img, src, None if rent else units)
        n += 1
    if not picks and rent:
        log("（行情頁沒有選資料；租件請先重跑「實價登錄」「104 實價網」，會自動查租賃）")
    return n


# ---------------------------------------------------------------- 12-17 資料頁版面可以選(原本／對調)
DATA_LAYOUTS = {}         # {頁面內容單元 key: "swap"}；行銷簡報視窗第②步選的(存在行銷簡報設定.json)
# 單元 key → 簡報頁名(各版型、各版面叫法不同；長的、特定的放前面：「使用分區證明」要先比「使用分區」)
SECTION_PAGES = [("zcert", ("使用分區證明",)), ("zoning", ("使用分區",)), ("cadastral", ("地籍圖",)),
                 ("plan", ("建物測量成果圖", "成果圖")), ("layout", ("格局平面圖",)), ("location", ("地理位置", "交通位置")),
                 ("facility", ("周邊機能",)), ("market", ("市場行情",)), ("floors", ("樓層配置",)),
                 ("overview", ("物件總覽", "物件亮點", "物件資料", "物件介紹"))]
# 「對調」在哪些版面有作用：橫式/16:9 整頁左右對調(每頁都行)；直式只有「圖＋下面資料欄」的頁(資料欄移到圖上面)
SWAP_PORTRAIT = ("cadastral", "zoning", "zcert", "plan")
SWAP_LANDSCAPE = ("location", "cadastral", "zoning", "zcert", "plan", "layout", "facility", "market", "floors")


def section_of(title):
    t = str(title or "").replace("（續）", "")
    for key, words in SECTION_PAGES:
        if any(w in t for w in words):
            return key
    return None


def data_swap(title):
    """這頁(頁名)使用者選了「對調」？"""
    k = section_of(title)
    return bool(k) and DATA_LAYOUTS.get(k) == "swap"


def _column_split(shapes):
    """找左右兩欄的分界(中間沒有任何東西跨過的空檔，選最寬、靠中間的)→ x；找不到回 None"""
    spans = sorted((sh.left, sh.left + sh.width) for sh in shapes)
    if len(spans) < 2:
        return None
    gaps, reach = [], spans[0][1]
    for a, b in spans[1:]:
        if a > reach:
            gaps.append((reach, a))
        reach = max(reach, b)
    lo, hi = REAL_W * 0.2, REAL_W * 0.8
    gaps = [(a, b) for a, b in gaps if lo <= (a + b) / 2 <= hi]
    if not gaps:
        return None
    a, b = max(gaps, key=lambda g: g[1] - g[0])
    return (a + b) / 2


def _apply_data_layouts(prs):
    """橫式/16:9：選了「對調」的資料頁，左右兩欄整欄對調(圖到右邊、資料欄到左邊)，欄裡面的排列不動
    (12-17 一開始每個元件各自鏡射 → 卡片裡「名稱｜數字」也反過來，改成整欄搬)。找不到兩欄分界的頁不動。
    直式不在這裡做(資料欄移到上面在 marketing_deck_portrait 的 fig_rows 做)"""
    if PAGE_KEY == "a4p" or not DATA_LAYOUTS or LAST_DECK is None or LAST_DECK.prs is not prs:
        return
    top, bot = int(_Y(HEADER_H) * 0.9), _Y(FOOTER_Y) + Inches(0.05)
    for slide, title in zip(prs.slides, LAST_DECK.titles):
        if not data_swap(title):
            continue
        body = [sh for sh in slide.shapes
                if sh.top >= top and sh.top + sh.height <= bot and sh.width < REAL_W * 0.9]
        x = _column_split(body)
        if x is None:
            continue
        left = [sh for sh in body if sh.left + sh.width <= x]
        right = [sh for sh in body if sh.left >= x]
        if not left or not right:
            continue
        a0, a1 = min(sh.left for sh in left), max(sh.left + sh.width for sh in left)
        b0, b1 = min(sh.left for sh in right), max(sh.left + sh.width for sh in right)
        da, db = b1 - a1, a0 - b0                 # 左欄往右移到右欄原本的右緣、右欄往左移到左欄原本的左緣
        for sh in left:
            sh.left = int(sh.left + da)
        for sh in right:
            sh.left = int(sh.left + db)

def unique_shape_ids(prs):
    """整份簡報的圖形編號(cNvPr id)改成不重複。
    12-17：每個版型存檔前都會叫這裡 → 順便套「資料頁對調」(_apply_data_layouts)。
    python-pptx 每頁都從 1 重新編號，iPhone 預覽(LINE 開檔就是用它)會把前一頁同編號的圖形殘影疊到下一頁
    (實例：成果圖頁冒出上一頁物件總覽的 5 個條列框、臥室頁冒出編號金圓點)"""
    _apply_data_layouts(prs)
    n = 1
    for slide in prs.slides:
        for el in slide._element.iter(qn("p:cNvPr")):
            el.set("id", str(n))
            n += 1


def _pdf_restore_images(pptx_path, pdf_path):
    """PowerPoint 轉 PDF 一定會把圖壓到約 220ppi(地籍圖 3050px→1015px，小字變糊；改列印品質也一樣)
    → 把 PDF 裡每張被縮小的圖換回簡報裡的原圖(同一頁、長寬比相同的那張)。文字仍是向量。"""
    import io
    import fitz
    prs = Presentation(pptx_path)
    doc = fitz.open(pdf_path)
    done = set()
    for slide, page in zip(prs.slides, doc):
        pics = []
        for shp in slide.shapes:
            if shp.shape_type == 13:                      # PICTURE
                try:
                    im = Image.open(io.BytesIO(shp.image.blob))
                    if im.mode in ("RGBA", "LA", "P"):    # 有透明的(LOGO)換了會失去透明，保留 PowerPoint 版
                        continue
                    pics.append([shp.image.blob, im.size[0], im.size[1], False,
                                 fitz.Rect(shp.left / 12700, shp.top / 12700, (shp.left + shp.width) / 12700,
                                           (shp.top + shp.height) / 12700)])
                except Exception:
                    pass
        for info in page.get_images(full=True):
            xref, smask, w, h = info[0], info[1], info[2], info[3]
            if xref in done or not h or smask:            # 有透明遮罩的(外框、LOGO)不換
                continue
            try:
                rects = page.get_image_rects(xref)
            except Exception:
                rects = []
            best = None
            for p in pics:
                if p[3] or p[1] <= w * 1.05 or abs(p[1] / p[2] - w / h) >= 0.01 * (w / h):
                    continue
                # ★還要「位置對得上」：只比長寬比會配錯(A4 平面圖跟整頁外框比例幾乎一樣 → 平面圖被貼成整頁背景)
                if rects and not any(abs(r.x0 - p[4].x0) < 6 and abs(r.y0 - p[4].y0) < 6 and
                                     abs(r.width - p[4].width) < 8 for r in rects):
                    continue
                best = p
                break
            if best:
                page.replace_image(xref, stream=best[0])
                best[3] = True
                done.add(xref)
    tmp = pdf_path + ".tmp.pdf"
    doc.save(tmp, garbage=3, deflate=True)
    doc.close()
    os.replace(tmp, pdf_path)
    return len(done)


def export_pdf(pptx_path):
    """用 PowerPoint 另存一份 PDF(傳 LINE/手機看最穩)。沒裝 PowerPoint 或失敗回 None。
    COM 存中文路徑會失敗 → 複製到英文暫存資料夾轉檔再搬回；PowerPoint 原本就開著時絕不 Quit(會關掉使用者的簡報)"""
    import shutil
    import subprocess
    pdf_path = os.path.splitext(pptx_path)[0] + ".pdf"
    tmpd = tempfile.mkdtemp(prefix="mdpdf_")
    src, dst = os.path.join(tmpd, "deck.pptx"), os.path.join(tmpd, "deck.pdf")
    try:
        shutil.copy2(pptx_path, src)
        ps = ("$ErrorActionPreference='Stop';"
              "$was = $null -ne (Get-Process POWERPNT -ErrorAction SilentlyContinue);"
              "$pp = New-Object -ComObject PowerPoint.Application;"
              "$p = $pp.Presentations.Open($env:MD_SRC, $true, $false, $false);"      # 🔒 路徑用環境變數傳
              "try { $p.SaveAs($env:MD_DST, 32) } finally { $p.Close() };"
              "if (-not $was) { $pp.Quit() }")
        subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-Command", ps], timeout=180,
                       capture_output=True, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
                       env=dict(os.environ, MD_SRC=src, MD_DST=dst))
        if not os.path.exists(dst):
            return None
        _pdf_restore_images(src, dst)
        shutil.copy2(dst, pdf_path)
        return pdf_path
    except Exception as e:
        log(f"（另存 PDF 失敗：{e}）")
        return None
    finally:
        shutil.rmtree(tmpd, ignore_errors=True)


def export_png(pdf_path, width=1920, out_dir=None):
    """PDF 每頁另存一張 PNG(貼 LINE、FB、591 用)：<檔名>_第01頁.png…，預設存在簡報旁邊(out_dir 有給就存那裡)；
    同名舊圖先清掉(頁數變少時不留殘頁)"""
    import fitz
    base = os.path.splitext(pdf_path)[0]
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)
        base = os.path.join(out_dir, os.path.basename(base))
    for old in glob.glob(glob.escape(base) + "_第*頁.png"):
        try:
            os.remove(old)
        except OSError:
            pass
    out = []
    with fitz.open(pdf_path) as doc:
        for i, page in enumerate(doc, 1):
            z = width / page.rect.width
            p = f"{base}_第{i:02d}頁.png"
            page.get_pixmap(matrix=fitz.Matrix(z, z), alpha=False).save(p)
            out.append(p)
    return out


def zone_split(d):
    """(使用分區, 使用地類別)。都市土地只有分區；非都市「山坡地保育區 / 丙種建築用地」拆兩項("(空白)" 當沒有)"""
    u = str(d.get("都市土地使用分區") or "").strip()
    if u:
        return u, ""
    nu = str(d.get("非都市土地使用地類別") or d.get("非都市土地使用分區") or "").replace("(空白)", "").strip()
    parts = [x.strip() for x in re.split(r"[/／]", nu) if x.strip()]
    zone = next((x for x in parts if x.endswith("區")), "")
    cat = next((x for x in parts if x.endswith("用地")), "")
    if not zone and not cat and parts:
        zone = parts[0]
    return zone, cat


def default_out_path(case_dir, exp, d):
    """存到案件資料夾的「7.行銷簡報」(這裡回傳的是基本檔名；page_out 再分到 7.行銷簡報\<版面>\、檔名加版面和「-個人版」)。
    上一版在產生時搬到「舊版」(archive_old_deck)，所以檔名固定不加時間"""
    f = facts(d, case_dir)
    # 12-01 使用者：一律存「工作資料夾」(跟謄本、附件放一起，「打開案件資料夾」看得到)；要更新 Dropbox 再按一次匯出。
    # 以前匯出過就改存匯出資料夾，使用者找不到 → exp 只拿來找照片，不再當存檔位置
    folder = os.path.join(case_dir, "7.行銷簡報")          # 個人版 PPT 直接放這裡(PNG 才放「個人版」子資料夾)
    os.makedirs(folder, exist_ok=True)
    name = re.sub(r'[\\/:*?"<>|]', "", f["door"] or os.path.basename(case_dir))
    return os.path.join(folder, f"{name}_不動產行銷報告.pptx")


def main():
    global COVER_STYLE
    ap = argparse.ArgumentParser()
    ap.add_argument("--case-dir", required=True)
    ap.add_argument("--base-dir", default=os.path.dirname(SCRIPT_DIR))
    ap.add_argument("--auto", action="store_true", help="不開挑照片視窗，直接用自動分類(測試用)")
    ap.add_argument("--out", default=None, help="輸出檔(測試用)")
    ap.add_argument("--page", default="a4l", choices=list(PAGES), help="a4l=A4 橫式(預設)、169=螢幕 16:9")
    ap.add_argument("--no-open", action="store_true", help="完成後不自動開啟(測試用)")
    ap.add_argument("--template", default="building", help="--auto 時用的版型(測試用)")
    ap.add_argument("--preview-job", default=None, help="背景先做整份預覽(視窗開的)：job.json 路徑")
    a = ap.parse_args()
    if a.preview_job:          # 背景預覽：輸出一律 UTF-8(打包版的 Python 不理 PYTHONIOENCODING，中文會變亂碼)
        try:
            sys.stdout.reconfigure(encoding="utf-8")
        except Exception:
            pass
    set_page(a.page)
    d, exp = load_case(a.case_dir, a.base_dir)
    if a.preview_job:
        return run_preview_job(a, d, exp, a.preview_job)
    photos = find_photos(a.case_dir, exp)
    log(f"照片：{len(photos)} 張（案件資料夾＋{'匯出資料夾 ' + exp if exp else '無匯出資料夾'}）")
    if a.auto:
        chosen = [p for p in photos if p["cat"] != "不使用"]
        out = a.out or default_out_path(a.case_dir, exp, d)
    else:
        import marketing_deck_ui
        last = load_settings(a.case_dir, photos)
        PHOTO_LAYOUTS.clear()                   # 12-17 上次選的照片頁排法(視窗直接改這個 dict)
        PHOTO_LAYOUTS.update(last.get("photo_layouts") or {})
        DATA_LAYOUTS.clear()
        DATA_LAYOUTS.update(last.get("data_layouts") or {})
        import marketing_deck_cover as _MC      # 12-18 售/租章樣式、照片遮擋區
        _MC.load(last)
        sug = suggest_template(d.get("型式", ""), f'{d.get("非都市土地使用地類別", "")} {d.get("都市土地使用分區", "")}',
                               d.get("用途", ""))
        res = marketing_deck_ui.pick(photos, facts(d, a.case_dir), default_out_path(a.case_dir, exp, d), last.get("page") or a.page,
                                     on_save=lambda pg, tp, ag, bc, th, sec, cs, csp: save_settings(a.case_dir, photos, pg, tp, ag, bc,
                                                                                                    th, sec, cs, csp),
                                     get_sections=lambda tp: apply_saved_sections(collect_sections(a.case_dir, exp, tp, d),
                                                                                  last.get("sections")),
                                     template=TEMPLATE_ALIAS.get(last.get("template"), last.get("template")) or
                                     (sug if TEMPLATES[sug][4] else "building"), suggest=sug,
                                     show_agents=last.get("show_agents", True), back_cover=last.get("back_cover", False),
                                     theme=last.get("theme") or "fzt", cover_style=last.get("cover_style") or "A",
                                     cover_style_p=last.get("cover_style_p") or "A", made=made_pages(a.case_dir),
                                     case_dir=a.case_dir,
                                     preview=lambda r, od, pages=None: build_preview(a, d, exp, r, od, pages),
                                     preview_bg=lambda r, od, pages, covers=None: start_preview_job(a, r, od, pages,
                                                                                                    covers))
        if not res:
            log("已取消（版型、照片分類與說明已記住，下次打開會帶回）")
            return
        prebuilt = res[10] if len(res) > 10 else {}     # 12-17：整份預覽看過、沒再改 → {版面: 那份}，不再重做
        chosen, out, page, template, show_agents, back_cover, theme, sel, cover_style, cover_style_p = res[:10]
        set_theme(theme)
    if a.auto:
        page, template, show_agents, back_cover, sel, cover_style, cover_style_p = a.page, a.template, True, False, None, "A", "A"
        prebuilt = {}
    pages = pages_to_make(page, template)
    log(f"版型：{TEMPLATES.get(template, TEMPLATES['building'])[1]}　版面：{'＋'.join(PAGES[p][0] for p in pages)}"
        f"　色系：{THEMES[THEME]['name']}")
    outs = []
    for pg in pages:                            # 12-02：可一次做好幾種版面，各存一份(檔名加版面)
        COVER_STYLE = cover_style_p if pg == "a4p" else cover_style
        set_page(pg)
        if len(pages) > 1:
            log(f"──── {PAGES[pg][0]} ────")
        o = make_one(a, d, exp, chosen, page_out(out, pg), pg, template, show_agents, back_cover, sel,
                     prebuilt=(prebuilt or {}).get(pg))
        if o:
            outs.append(o)
            # 12-03：記下用哪一版物件資料做的(之後改了租金/售價會提醒重做)
            # 12-05：每種版面各記各的，只重做直式時，橫式/16:9 還是舊的就繼續提醒
            try:
                import data_stamp
                data_stamp.mark(a.case_dir, "行銷簡報", layout=PAGE_TAG[pg])
            except Exception:
                pass
    for pre in (prebuilt or {}).values():         # 12-17 整份預覽的暫存檔用完清掉
        try:
            import shutil
            od = os.path.dirname(pre.get("pptx") or "")
            if os.path.basename(od).startswith("deck_preview_"):
                shutil.rmtree(od, ignore_errors=True)
        except Exception:
            pass
    if not a.no_open and outs:
        try:
            os.startfile(outs[0] if len(outs) == 1 else (deck_root_of(outs[0]) or os.path.dirname(os.path.abspath(outs[0]))))
        except Exception:
            pass


FLAT_ONLY = ()     # 只有橫式設計的版型(選 A4 直式會做成 A4 橫式)；12-16 起每個版型都有直式


def pages_to_make(page, template):
    """「a4l,a4p」→ ["a4l", "a4p"]；FLAT_ONLY 的版型 A4 直式改 A4 橫式(重複的只做一次)。土地 12-15、工業 12-16 起有直式"""
    out = []
    for p in str(page or "").split(","):
        p = p.strip()
        if p not in PAGES:
            continue
        if p == "a4p" and template in FLAT_ONLY:
            p = "a4l"
        if p not in out:
            out.append(p)
    return out or ["a4l"]


def add_card_qr(pptx_path, card):
    """📇 12-03：個人版放電子名片 QR。找到寫著名片本人姓名的那塊字(封面「專案人員」那類)，QR 放在它上方靠右
    (上面沒位置就放左邊)；白底圓角＋「掃我看電子名片」。整組叫 card_qr(分享給同事時 deck_share 靠這個名字拿掉)。
    回傳放在第幾頁(1 起算)，找不到姓名回 0"""
    import my_card
    prs = Presentation(pptx_path)
    W, H = prs.slide_width, prs.slide_height
    target = None
    for si, slide in enumerate(prs.slides, 1):
        for sh in slide.shapes:
            if getattr(sh, "has_text_frame", False) and sh.has_text_frame and card["name"] in sh.text_frame.text:
                target = (si, slide, sh)
                break
        if target:
            break
    if not target:
        return 0
    si, slide, sh = target
    q = int(min(W, H) * 0.15)
    pad, gap, cap = int(q * 0.07), int(q * 0.06), int(q * 0.24)
    bw, bh = q + 2 * pad, q + 2 * pad + cap
    # 不要壓到別的圖文(直式封面右下有大「售」字)：依序試 上方靠右 → 左邊(底對齊) → 上方靠左；
    # 滿版照片、底卡這種佔大半頁的不算
    others = [o for o in slide.shapes if o is not sh and o.width * o.height < W * H * 0.3 and not o.name.startswith("deco")]
    def _fit(x, y):
        x, y = max(0, min(W - bw, x)), max(0, min(H - bh, y))
        hit = any(x < o.left + o.width and o.left < x + bw and y < o.top + o.height and o.top < y + bh for o in others)
        return x, y, hit
    cands = [(sh.left + sh.width - bw, sh.top - bh - gap), (sh.left - bw - gap, sh.top + sh.height - bh),
             (sh.left, sh.top - bh - gap)]
    # 都會壓到 → 這一疊文字(標題、地址、價格…一行接一行)最上面那行的上方靠右(滿版照片款：放在照片上)
    top = sh.top
    while True:
        up = [o for o in slide.shapes if o is not sh and getattr(o, "has_text_frame", False) and o.has_text_frame
              and o.left < sh.left + sh.width and sh.left < o.left + o.width
              and top - int(H * 0.03) <= o.top + o.height <= top + int(H * 0.01) and o.top < top]
        if not up:
            break
        top = min(o.top for o in up)
    if top < sh.top:
        cands.append((sh.left + sh.width - bw, top - bh - gap))
    # 還是不行 → 包著這塊字的資訊卡上方靠右、或最大那張照片的右下角裡面
    inside = lambda o: o.left <= sh.left and o.top <= sh.top and o.left + o.width >= sh.left + sh.width and o.top + o.height >= sh.top + sh.height
    boxes = [o for o in slide.shapes if o is not sh and inside(o) and o.width * o.height < W * H * 0.85]
    if boxes:
        c = min(boxes, key=lambda o: o.width * o.height)
        cands.append((c.left + c.width - bw - gap, c.top - bh - gap))
    for st_ in [o for o in slide.shapes if o.name == "stamp"]:     # 12-18 公司套版：章在右下 → QR 放章的左邊
        cands.append((st_.left - bw - gap * 2, st_.top + st_.height - bh))
    pics = [o for o in slide.shapes if o.shape_type == 13 and o.width * o.height >= W * H * 0.2]
    if pics:
        pc = max(pics, key=lambda o: o.width * o.height)
        cands.append((min(pc.left + pc.width, W) - bw - gap * 2, min(pc.top + pc.height, H) - bh - gap * 2))
    tries = [_fit(cx, cy) for cx, cy in cands]
    x, y, _ = next((t for t in tries if not t[2]), tries[0])
    for o in list(slide.shapes):                # 裝飾字(直式封面的大「售」)被 QR 蓋到 → 讓位拿掉
        if o.name.startswith("deco") and x < o.left + o.width and o.left < x + bw and y < o.top + o.height and o.top < y + bh:
            o._element.getparent().remove(o._element)
    grp = slide.shapes.add_group_shape()
    grp.name = my_card.QR_SHAPE_NAME
    bg = grp.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, y, bw, bh)
    bg.adjustments[0] = 0.08
    bg.fill.solid()
    bg.fill.fore_color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    bg.line.fill.background()
    bg.shadow.inherit = False
    grp.shapes.add_picture(card["qr"], x + pad, y + pad, q, q)
    tb = grp.shapes.add_textbox(x, y + pad + q - int(pad * 0.4), bw, cap)
    tf = tb.text_frame
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = "掃我看電子名片"
    r.font.size = Pt(max(7, cap / 12700 * 0.5))
    r.font.bold = True
    r.font.name = "Microsoft JhengHei"
    r.font.color.rgb = RGBColor(0x22, 0x22, 0x22)
    prs.save(pptx_path)
    return si


def _add_my_card(out, d):
    """📇 12-03：承辦人有你本人、阿生地圖名片有打開 → 個人版放名片 QR"""
    try:
        import my_card
        card = my_card.for_agents(d.get("承辦人列表"))
        if card and card.get("qr"):
            at = add_card_qr(out, card)
            if at:
                log(f"✓ 第 {at} 頁放了你的電子名片 QR（{card['url']}）")
    except Exception as e:
        log(f"（電子名片 QR 沒放成功：{e}）")


def build_preview(a, d, exp, res, out_dir, pages=None):
    """12-17 使用者：行銷簡報像猜盲盒 → 第④步按「👀 整份預覽」先真的做一份(跟正式的一模一樣，含名片 QR)，
    轉成每頁小圖給視窗看。res＝pick 的選擇；回傳 [{page, pptx, pdf, pngs, titles}](每種版面一份)。
    按「就用這份」時 make_one 直接拿這份，不再重做一次。
    12-18 pages＝只做這幾種版面(預覽畫面一次做一種，先做使用者要看的那種)；不給＝全部"""
    global COVER_STYLE
    chosen, _out, page, template, show_agents, back_cover, theme, sel, cover_style, cover_style_p = res[:10]
    set_theme(theme)
    outs = []
    for pg in pages or pages_to_make(page, template):
        COVER_STYLE = cover_style_p if pg == "a4p" else cover_style
        set_page(pg)
        tag = PAGE_TAG[pg]
        log(f"──── 預覽：{PAGES[pg][0]} ────")
        out = os.path.join(out_dir, f"preview_{tag}.pptx")
        build(a.case_dir, a.base_dir, d, exp, chosen, out, show_agents, back_cover, template, sel)
        titles = list(getattr(LAST_DECK, "titles", None) or [])
        if show_agents:
            _add_my_card(out, d)
        log("正在轉成每頁的圖（要用 PowerPoint，等一下）…")
        pdf = export_pdf(out)
        pngs = export_png(pdf, width=1100, out_dir=os.path.join(out_dir, tag)) if pdf else []
        outs.append({"page": pg, "pptx": out, "pdf": pdf, "pngs": pngs, "titles": titles})
    return outs


PREVIEW_PAGE_MARK = "PREVIEW_PAGE "         # 背景預覽做好一種版面 → 印這一行＋JSON(視窗那邊讀)
PREVIEW_COVER_MARK = "PREVIEW_COVER "       # 背景做好一張封面(某版面、某樣式)

# 12-18 使用者：整份預覽出來後換封面樣式又要整份重做 → 先把各種封面「只做封面那一頁」做好，換的時候只換第一頁
COVER_ONLY = False


class CoverOnlyDone(Exception):
    pass


def cover_done():
    """各版型做完封面後叫一下：只做封面的模式 → 到這裡就停"""
    if COVER_ONLY:
        raise CoverOnlyDone()


def build_cover_preview(a, d, exp, res, out_dir, pg, style):
    """只做某版面、某封面樣式的封面一頁(含名片 QR)，轉成圖。回傳 {page, style, pptx, png}"""
    global COVER_ONLY, COVER_STYLE
    chosen, _out, page, template, show_agents, back_cover, theme, sel, cover_style, cover_style_p = res[:10]
    set_theme(theme)
    set_page(pg)
    COVER_STYLE = style
    out = os.path.join(out_dir, f"cover_{pg}_{style}.pptx")
    COVER_ONLY = True
    try:
        try:
            build(a.case_dir, a.base_dir, d, exp, chosen, out, show_agents, back_cover, template, sel)
        except CoverOnlyDone:
            pass
        prs = LAST_DECK.prs
        lst = prs.slides._sldIdLst
        while len(lst) > 1:                     # 保險：只留第一頁
            sid = lst[-1]
            prs.part.drop_rel(sid.rId)
            lst.remove(sid)
        prs.save(out)
    finally:
        COVER_ONLY = False
    if show_agents:
        _add_my_card(out, d)
    pdf = export_pdf(out)
    pngs = export_png(pdf, width=1100, out_dir=os.path.join(out_dir, f"cover_{pg}_{style}")) if pdf else []
    return {"page": pg, "style": style, "pptx": out, "png": pngs[0] if pngs else None}


def swap_cover(pptx_path, cover_pptx):
    """把預覽那份的第一頁(封面)換成 cover_pptx 的第一頁：整頁圖文(含圖片、QR)搬過去，原本的封面拿掉。
    不用 PowerPoint(python-pptx 直接搬)"""
    import copy
    from pptx.opc.constants import RELATIONSHIP_TYPE as RT
    dst = Presentation(pptx_path)
    src = Presentation(cover_pptx)
    ss = src.slides[0]
    layout = dst.slides[0].slide_layout
    ns = dst.slides.add_slide(layout)
    for shp in list(ns.shapes):                 # 版面配置帶來的預留位置不要
        shp._element.getparent().remove(shp._element)
    # 背景
    src_bg = ss._element.cSld.find(qn("p:bg"))
    if src_bg is not None:
        ns._element.cSld.insert(0, copy.deepcopy(src_bg))
    rid_map = {}
    import io as _io
    for rel in ss.part.rels.values():
        if rel.reltype == RT.IMAGE and not rel.is_external:
            # 12-18 ★不能直接 relate_to 別份簡報的圖：檔名(ppt/media/image4.png)會跟這份撞名 → zip 裡兩個同名檔，
            # PowerPoint 說「內容有問題，要修復」。當新圖片加進來(自動取不撞的名字、一樣的圖共用)
            _img_part, rid_map[rel.rId] = ns.part.get_or_add_image_part(_io.BytesIO(rel.target_part.blob))
        elif rel.reltype == RT.HYPERLINK:
            rid_map[rel.rId] = ns.part.relate_to(rel.target_ref, rel.reltype, is_external=True)
    tree = ns.shapes._spTree
    for el in ss.shapes._spTree.iterchildren():
        if el.tag.endswith("}nvGrpSpPr") or el.tag.endswith("}grpSpPr"):
            continue
        new = copy.deepcopy(el)
        for node in new.iter():
            for attr in list(node.attrib):
                if attr.startswith("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"):
                    if node.attrib[attr] in rid_map:
                        node.attrib[attr] = rid_map[node.attrib[attr]]
        tree.append(new)
    lst = dst.slides._sldIdLst
    new_id = lst[-1]
    lst.remove(new_id)
    lst.insert(0, new_id)                       # 新封面移到第一頁
    old = lst[1]
    dst.part.drop_rel(old.rId)
    lst.remove(old)
    try:
        unique_shape_ids(dst)                   # 搬過來的圖形編號跟這份不重複
    except Exception:
        pass
    dst.save(pptx_path)


def start_preview_job(a, res, out_dir, pages, covers=None):
    """12-18 使用者：預覽太久 → 第④步一進來就「另外開一個程式」照現在的選擇先做預覽。
    不能在同一個程式背景做：第④步畫排法小樣會切換頁面大小(set_page)那些全域設定，兩邊會打架。
    res＝pick 的 snapshot()；選的排法、資料頁版面、章、遮擋區也一起寫進 job.json。回傳 Popen"""
    import subprocess
    import marketing_deck_cover as MC
    chosen = [{k: v for k, v in p.items() if isinstance(v, (str, int, float, bool, type(None), list, tuple, dict))}
              for p in res[0]]
    job = {"res": [chosen] + list(res[1:10]), "pages": list(pages), "photo_layouts": dict(PHOTO_LAYOUTS),
           "data_layouts": dict(DATA_LAYOUTS), "stamp": dict(MC.STAMP), "photo_masks": dict(MC.MASKS),
           "cover_card": dict(MC.CARD_POS), "out_dir": out_dir,
           "covers": [list(c) for c in covers or []]}                 # 12-18 只做封面：[(版面, 樣式), …]
    jp = os.path.join(out_dir, "job.json")
    with open(jp, "w", encoding="utf-8") as f:
        json.dump(job, f, ensure_ascii=False, default=str)
    env = dict(os.environ, PYTHONIOENCODING="utf-8")
    return subprocess.Popen([sys.executable, os.path.abspath(__file__), "--case-dir", a.case_dir, "--base-dir", a.base_dir,
                             "--preview-job", jp], stdout=subprocess.PIPE, stderr=subprocess.STDOUT, stdin=subprocess.DEVNULL,
                            text=True, encoding="utf-8", errors="replace", env=env,
                            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))


def run_preview_job(a, d, exp, job_path):
    """背景預覽程式本體：照 job.json 一種一種做，做好一種印一行 PREVIEW_PAGE {…}"""
    import marketing_deck_cover as MC
    with open(job_path, encoding="utf-8") as f:
        job = json.load(f)
    PHOTO_LAYOUTS.clear()
    PHOTO_LAYOUTS.update(job.get("photo_layouts") or {})
    DATA_LAYOUTS.clear()
    DATA_LAYOUTS.update(job.get("data_layouts") or {})
    MC.load({"stamp": job.get("stamp"), "photo_masks": job.get("photo_masks"), "cover_card": job.get("cover_card")})
    res = tuple(job["res"])
    for pg in job.get("pages") or []:
        try:
            outs = build_preview(a, d, exp, res, job.get("out_dir") or os.path.dirname(job_path), [pg])
            print(PREVIEW_PAGE_MARK + json.dumps(outs[0]), flush=True)      # 全 ASCII(路徑有中文也不會被編碼弄壞)
        except Exception as e:
            log(f"（預覽 {PAGES.get(pg, [pg])[0]} 沒做成：{e}）")
    for pg, style in job.get("covers") or []:
        try:
            r = build_cover_preview(a, d, exp, res, job.get("out_dir") or os.path.dirname(job_path), pg, style)
            print(PREVIEW_COVER_MARK + json.dumps(r), flush=True)
        except Exception as e:
            log(f"（封面 {pg} {style} 沒做成：{e}）")
    return 0


def drop_slides(pptx_path, idxs):
    """12-18 使用者：整份預覽按「拿掉這頁」又要等好久 → 直接從預覽那份刪掉那幾頁(不重做)，
    頁尾的頁碼(兩位數字「05」)跟著重新編。回傳刪了幾頁"""
    import re as _re
    idxs = sorted({i for i in idxs if i >= 0}, reverse=True)
    if not idxs:
        return 0
    prs = Presentation(pptx_path)
    lst = prs.slides._sldIdLst
    n = len(lst)
    keep_old = [i for i in range(n) if i not in idxs]       # 留下來的每頁原本是第幾頁
    for i in idxs:
        if i < n:
            sid = lst[i]
            prs.part.drop_rel(sid.rId)
            lst.remove(sid)
    for new_i, old_i in enumerate(keep_old):
        if new_i == old_i:
            continue
        for sh in prs.slides[new_i].shapes:
            if sh.has_text_frame and _re.fullmatch(r"\d{2}", sh.text_frame.text.strip() or "x")                     and int(sh.text_frame.text) == old_i + 1:
                runs = [r for p_ in sh.text_frame.paragraphs for r in p_.runs]
                if runs:
                    runs[0].text = f"{new_i + 1:02d}"
                    for r in runs[1:]:
                        r.text = ""
    prs.save(pptx_path)
    return len([i for i in idxs if i < n])


def make_one(a, d, exp, chosen, out, page, template, show_agents, back_cover, sel, prebuilt=None):
    """做一種版面：個人版(PPT+PDF+每頁圖)＋分享版；上一份同版面的搬到舊版。回傳個人版 PPT 路徑。
    prebuilt＝整份預覽做好的那份({pptx, pdf})：直接拿來用，不再重做(12-17)"""
    root = deck_root_of(out)
    if root:
        n0 = tidy_legacy(root)                  # 12-03：舊結構(本層放簡報)先整理成一種版面一個資料夾
        if n0:
            log(f"以前的簡報檔（{n0} 個）已整理到各版面資料夾／舊版")
        mv = archive_old_deck(root, PAGE_TAG.get(page))
        if mv:
            log(f"上一份{PAGES[page][0]}簡報（{mv} 個檔）已移到「7.行銷簡報\\舊版」")
        if os.path.exists(out):                 # 舊檔正被 PowerPoint 開著搬不走 → 新的加時間，不覆蓋
            stem = os.path.splitext(out)[0]
            tail = "-個人版" if stem.endswith("-個人版") else ""
            out = f"{stem[:len(stem) - len(tail)]}_{datetime.now():%m%d_%H%M}{tail}.pptx"
    os.makedirs(os.path.dirname(os.path.abspath(out)), exist_ok=True)
    pre = prebuilt if prebuilt and os.path.exists(prebuilt.get("pptx") or "") else None
    if pre:                                     # 12-17：用整份預覽看過的那份(名片 QR 也已經放了)
        import shutil
        shutil.copy2(pre["pptx"], out)
        if pre.get("cover_pptx") and os.path.exists(pre["cover_pptx"]):     # 12-18 第⑤步換過封面 → 第一頁換掉
            try:
                swap_cover(out, pre["cover_pptx"])
                log("✓ 封面換成你在整份預覽選的樣式")
            except Exception as e:
                log(f"（換封面沒成功，照預覽原本的封面：{e}）")
        n = len(Presentation(out).slides)
        log(f"✓ 行銷簡報完成（{n} 頁，用剛才預覽的那份）：{out}")
    else:
        n = build(a.case_dir, a.base_dir, d, exp, chosen, out, show_agents, back_cover, template, sel)
        log(f"✓ 行銷簡報完成（{n} 頁）：{out}")
        if show_agents:                         # 📇 12-03：承辦人有你本人、阿生地圖名片有打開 → 個人版放名片 QR
            _add_my_card(out, d)
    pdf = None
    if pre and pre.get("pdf") and os.path.exists(pre["pdf"]):
        import shutil
        pdf = os.path.splitext(out)[0] + ".pdf"
        shutil.copy2(pre["pdf"], pdf)
    else:
        log("正在另存一份 PDF（傳 LINE、手機看用 PDF 最不會跑版）…")
        pdf = export_pdf(out)
    if pdf:
        log(f"✓ PDF：{pdf}")
        try:
            pngs = export_png(pdf, out_dir=png_dir_for(pdf))     # 7.行銷簡報\個人版\<版面>
            log(f"✓ 每頁圖檔 PNG：{len(pngs)} 張（{os.path.dirname(pngs[0]) if pngs else os.path.dirname(pdf)}）")
        except Exception as e:
            log(f"（另存 PNG 失敗：{e}）")
    else:
        log("（這台電腦沒有 PowerPoint 或轉檔失敗，未產生 PDF；可用 PowerPoint 開啟後「另存為 PDF」）")
    if show_agents:
        # 11-27 使用者：要給同事用 → 另做一份不放業務人員(姓名/電話/照片)的
        try:
            out2 = colleague_copy_path(out)
            log("另做一份「分享版」（不放業務人員，給同事用）…")
            set_page(page)                      # build 會改頁面座標(直式)，分享版重設一次
            build(a.case_dir, a.base_dir, d, exp, chosen, out2, False, back_cover, template, sel)
            log(f"✓ 分享版：{out2}")
            pdf2 = export_pdf(out2)
            if pdf2:
                log(f"✓ 分享版 PDF：{pdf2}")
                # 12-01 使用者：PO 公司 FB 社團要用分享版的圖(同事會拿去給客戶看，自己加姓名電話)
                try:
                    pngs2 = export_png(pdf2, out_dir=png_dir_for(pdf2))     # 7.行銷簡報\分享版\<版面>(PO FB 開這個資料夾)
                    log(f"✓ 分享版每頁圖檔 PNG：{len(pngs2)} 張")
                except Exception as e:
                    log(f"（分享版另存 PNG 失敗：{e}）")
        except Exception as e:
            log(f"（分享版沒做成功：{e}）")
    return out


if __name__ == "__main__":
    # 12-18 ★系統是另外開程式跑 marketing_deck.py(這裡叫 __main__)；視窗(marketing_deck_ui)、封面那些
    # 再 import marketing_deck 會拿到「另一份」：選的照片排法/資料頁版面(PHOTO_LAYOUTS/DATA_LAYOUTS)、
    # 預覽進度(LOG_HOOKS)都改到那一份，真正做簡報這份看不到(12-17 起選了排法沒套用、預覽進度一片空白)
    # → 讓 import marketing_deck 拿到的就是這一份
    sys.modules["marketing_deck"] = sys.modules[__name__]
    main()
