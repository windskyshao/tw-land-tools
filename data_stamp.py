"""物件資料版本戳記(2026-12-03)：做好的檔案是用哪一版物件資料做的

使用者 12-03：行銷簡報做好後，又在物件編輯器把租金改掉存檔，簡報裡的租金還是舊的
(簡報、物調表、業績分配表、申報書都是「做的當下」的資料，之後改物件資料不會自己跟著變)。
→ 每次產生這些檔案時記下物件資料的指紋；之後物件資料改過(指紋不同)，就提醒哪些要重做。

- 指紋＝data_final.json 的內容(不含地圖座標、縮放、圖層：移動地圖會自動存檔，不算改資料)
- 戳記存在 <案件>\\4.其他相關\\產出資料版本.json：{"行銷簡報": "指紋", "物調表": "指紋", ...}
- 以前做的(沒有戳記)：檔案比 data_final.json 舊 1 分鐘以上才算舊的
- 主程式(物調表、案件進度)和子程式(python_embedded：行銷簡報、業績分配表、申報書)都會 import，只用標準函式庫
"""
import glob
import hashlib
import json
import os

STAMP_NAME = "產出資料版本.json"
VOLATILE = {"緯度", "經度", "地圖縮放", "地圖圖層"}      # 移動地圖就會自動存檔的欄位，不算「改資料」

# 種類 → 案件資料夾(或匯出資料夾)裡找檔案的樣式
KINDS = {
    "物調表": ("物件個案調查表*.docx", "物件個案調查表*.pdf"),
    "行銷簡報": ("7.行銷簡報/*不動產行銷報告*.pptx", "7.行銷簡報/*/*不動產行銷報告*.pptx", "*不動產行銷報告*.pptx"),
    "業績分配表": ("**/業績分配表_*.pdf",),
    "申報書": ("**/實價登錄申報書*.pdf",),
}


def _df_path(case_dir):
    return os.path.join(case_dir, "4.其他相關", "data_final.json")


def fingerprint(d):
    keep = {k: v for k, v in (d or {}).items() if k not in VOLATILE}
    return hashlib.sha1(json.dumps(keep, ensure_ascii=False, sort_keys=True).encode("utf-8")).hexdigest()[:16]


def _load_df(case_dir):
    try:
        with open(_df_path(case_dir), encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return None


def _stamps(case_dir):
    try:
        with open(os.path.join(case_dir, "4.其他相關", STAMP_NAME), encoding="utf-8") as f:
            return json.load(f) or {}
    except Exception:
        return {}


def case_of(path):
    """檔案或資料夾 → 往上找到有 4.其他相關\\data_final.json 的案件資料夾；找不到回 None"""
    p = os.path.abspath(path)
    for _ in range(6):
        if os.path.exists(_df_path(p)):
            return p
        up = os.path.dirname(p)
        if up == p:
            break
        p = up
    return None


def mark(case_dir, kind):
    """產生完 kind(物調表/行銷簡報/業績分配表/申報書)後呼叫：記下目前物件資料的指紋。失敗不影響主流程"""
    try:
        d = _load_df(case_dir)
        if d is None:
            return
        st = _stamps(case_dir)
        st[kind] = fingerprint(d)
        with open(os.path.join(case_dir, "4.其他相關", STAMP_NAME), "w", encoding="utf-8") as f:
            json.dump(st, f, ensure_ascii=False, indent=1)
    except Exception:
        pass


def _newest(roots, pats):
    hits = []
    for r in roots:
        if not r:
            continue
        for p in pats:
            hits += [h for h in glob.glob(os.path.join(r, p), recursive=True)
                     if not os.path.basename(h).startswith("~$") and "-分享版" not in os.path.basename(h)
                     and os.sep + "舊版" + os.sep not in h]
    return max((os.path.getmtime(h) for h in hits), default=None)


def stale(case_dir, extra_roots=()):
    """物件資料改過、但還是舊資料做的檔案種類清單(照 KINDS 的順序)。沒做過的不算"""
    d = _load_df(case_dir)
    if d is None:
        return []
    fp = fingerprint(d)
    st = _stamps(case_dir)
    try:
        df_t = os.path.getmtime(_df_path(case_dir))
    except OSError:
        return []
    out = []
    for kind, pats in KINDS.items():
        t = _newest([case_dir, *extra_roots], pats)
        if t is None:
            continue
        if kind in st:
            if st[kind] != fp:
                out.append(kind)
        elif t < df_t - 60:
            out.append(kind)
    return out
