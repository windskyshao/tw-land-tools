"""📇 我的電子名片(2026-12-03)：阿生地圖做好的電子名片 → 桌面版拿來用
(行銷簡報個人版放名片 QR、PO 社團貼文加名片網址)。

- 主程式(有登入阿生地圖)在開行銷簡報 / PO 社團之前呼叫 refresh()：
  問阿生地圖 POST /api/card/mine(只讀自己的名片)，名片有打開(公開)就把網址存成
  %APPDATA%\\地籍資料查詢系統\\my_card.json，並畫好 QR 圖 my_card_qr.png。
- 子程式(python_embedded 跑的 marketing_deck.py、fb_post.py)只用 load() 讀這兩個檔，不連網路、不用 qrcode 套件。
- 名片網址 https://map.windsky-sky.com/c/<碼>：每人一張、碼不變、沒有期限；在阿生地圖把名片關掉，別人就看不到。
沒登入、沒做名片、名片關掉 → 檔案清掉，簡報和貼文就跟以前一樣(不放)。
"""
import json
import os
import time

BASE = "https://map.windsky-sky.com"
_DIR = os.path.join(os.environ.get("APPDATA") or os.path.expanduser("~"), "地籍資料查詢系統")
JSON_PATH = os.path.join(_DIR, "my_card.json")
QR_PATH = os.path.join(_DIR, "my_card_qr.png")
PREF_PATH = os.path.join(_DIR, "my_card_pref.json")   # 使用者勾掉「放我的電子名片」→ 記住(每台電腦各自)
QR_SHAPE_NAME = "card_qr"          # 簡報裡名片 QR 的圖形名稱(分享給同事時靠這個名字拿掉)


def card_url(code):
    return f"{BASE}/c/{code}"


def _clear():
    for p in (JSON_PATH, QR_PATH):
        try:
            os.remove(p)
        except OSError:
            pass


def make_qr(url, path):
    """名片網址 → QR 圖(黑白、留白邊；容錯 M，印小也掃得到)"""
    import qrcode
    q = qrcode.QRCode(error_correction=qrcode.constants.ERROR_CORRECT_M, box_size=12, border=2)
    q.add_data(url)
    q.make(fit=True)
    img = q.make_image(fill_color="black", back_color="white")
    os.makedirs(os.path.dirname(path), exist_ok=True)
    img.save(path)
    return path


def refresh(timeout=8):
    """主程式用：去阿生地圖讀自己的名片，更新本機檔。回傳 load() 的結果(沒有名片回 None)。
    連不上就沿用上次存的(不清掉，免得網路一抖簡報就少了 QR)"""
    try:
        import landmap_login
        tok = landmap_login.token()
    except Exception:
        return load()
    if not tok:
        _clear()
        return None
    try:
        j = landmap_login._req("/api/card/mine", tok, method="POST", timeout=timeout) or {}
    except Exception:
        return load()
    if j.get("status") == "LOGIN_REQUIRED":
        _clear()
        return None
    if j.get("status") != "OK":
        return load()
    code, card = j.get("code"), j.get("card") or {}
    if not code or not card.get("on"):
        _clear()
        return None
    d = {"url": card_url(code), "name": str(card.get("name") or "").strip(), "at": time.strftime("%Y-%m-%d %H:%M")}
    try:
        old = load() or {}
        if old.get("url") != d["url"] or not os.path.exists(QR_PATH):
            make_qr(d["url"], QR_PATH)
        os.makedirs(_DIR, exist_ok=True)
        with open(JSON_PATH, "w", encoding="utf-8") as f:
            json.dump(d, f, ensure_ascii=False)
    except Exception:
        return load()
    return load()


def load():
    """子程式用：{"url", "name", "qr"(圖檔路徑，可能沒有)} 或 None"""
    try:
        with open(JSON_PATH, encoding="utf-8") as f:
            d = json.load(f)
    except Exception:
        return None
    if not d.get("url"):
        return None
    d["qr"] = QR_PATH if os.path.exists(QR_PATH) else ""
    return d


def enabled():
    """使用者有沒有要放名片(行銷簡報畫面的勾勾；沒設過＝要放)"""
    try:
        with open(PREF_PATH, encoding="utf-8") as f:
            return bool(json.load(f).get("on", True))
    except Exception:
        return True


def set_enabled(on):
    try:
        os.makedirs(os.path.dirname(PREF_PATH), exist_ok=True)
        with open(PREF_PATH, "w", encoding="utf-8") as f:
            json.dump({"on": bool(on)}, f)
    except Exception:
        pass


def for_agents(agents, check_pref=True):
    """名片是承辦人裡的某一位(照姓名比對)才用；不是本人的案子不放；使用者勾掉也不放。回傳 load() 結果或 None"""
    if check_pref and not enabled():
        return None
    c = load()
    if not c or not c.get("name"):
        return None
    names = [str(a or "").strip() for a in (agents or [])]
    return c if c["name"] in names else None
