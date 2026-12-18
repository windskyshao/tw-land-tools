"""👥 行銷簡報分享給同事(2026-12-02)：複製「個人版」行銷簡報，把裡面你的姓名電話換成同事的，
另存 PPT＋PDF＋每頁 PNG 到 7.行銷簡報\\分享給同事\\<同事姓名>\\，讓同事直接拿去給客戶看。

做法：不重新產生簡報(照片、版面、你在 PowerPoint 自己改過的地方都保留)，只在每一頁的文字裡
把承辦人(data_final.json 的承辦人列表)的姓名、電話換掉：第一位換成同事，其他位拿掉。

用法：python deck_share.py <案件資料夾> --name 王小明 --phone 0912345678 --base-dir <主程式資料夾>
      一份放好幾位(12-17)：--name 王小明 --phone 09… --name 李大華 --phone 09…(照順序)
輸出：一般訊息直接印；給主程式的 DIR:<資料夾> OK:/WARN:/FAIL: 開頭
"""
import glob
import json
import os
import re
import shutil
import sys

# 打包版的 python_embedded 有 ._pth，不會自動把本資料夾加進 sys.path(12-02：No module named 'marketing_deck')
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

SHARE_SUB = "分享給同事"
_SEP = " 　\t"          # 姓名電話之間、幾位承辦人之間用的空白(半形、全形)


BR = " ⏎ "            # 多行的 FAIL/WARN 換行改成這個(主程式一行一行讀，換回換行再顯示)


def say(t):
    if t[:5] in ("FAIL:", "WARN:"):
        t = t.replace("\n", BR)
    try:
        print(t, flush=True)
    except UnicodeEncodeError:                 # 主控台是 cp950(印不出 ⏎ 等字)→ 換成印得出的
        print(t.replace(BR, " / ").encode("cp950", "replace").decode("cp950"), flush=True)


def fmt_phone(ph):
    """跟簡報裡一樣的寫法：0912345678 → 0912-345-678(其他照原樣)"""
    ph = str(ph or "").strip().split(".")[0]
    digits = re.sub(r"\D", "", ph)
    if digits.isdigit() and digits and not digits.startswith("0") and len(digits) == 9:
        digits = "0" + digits
    if len(digits) == 10 and digits.startswith("09"):
        return f"{digits[:4]}-{digits[4:7]}-{digits[7:]}"
    return ph


def safe_name(s):
    return re.sub(r'[\\/:*?"<>|\s]', "", str(s or "")) or "同事"


def personal_decks(folder):
    """案件資料夾裡的個人版簡報(7.行銷簡報 本層；舊案件可能直接放案件資料夾)。不含分享版、給同事的、舊版"""
    out = []
    deck = os.path.join(folder, "7.行銷簡報")
    # 12-02 實測：12-01 中途試做的版本放在 7.行銷簡報\正式版\(後來才改成放本層) → 也要找，不然說找不到個人版
    # 12-03 新結構：7.行銷簡報\<版面>\X_不動產行銷報告_<版面>-個人版.pptx
    tag_dirs = [os.path.join(deck, t) for t in ("A4橫式", "16：9", "A4直式")]
    for d in tag_dirs + [deck, os.path.join(deck, "個人版"), os.path.join(deck, "正式版"), folder]:
        for p in glob.glob(os.path.join(glob.escape(d), "*不動產行銷報告*.pptx")):
            b = os.path.basename(p)
            if b.startswith("~$") or "-分享版" in b or "-給" in b:
                continue
            out.append(p)
    return out


def find_personal_deck(folder, base_dir=""):
    """最新的個人版：案件資料夾、匯出資料夾都找(以前簡報可能存在匯出資料夾)"""
    roots = [folder]
    try:
        import marketing_deck as MD
        exp = MD.find_export_dir(folder, base_dir or os.path.dirname(folder))
        if exp and os.path.normcase(os.path.abspath(exp)) != os.path.normcase(os.path.abspath(folder)):
            roots.append(exp)
    except Exception:
        pass
    cands = [p for r in roots for p in personal_decks(r)]
    return max(cands, key=os.path.getmtime) if cands else None


def latest_per_page(folder, base_dir=""):
    """12-02：一次可做好幾種版面(檔名有 _A4橫式/_16比9/_A4直式)→ 每種版面各取最新一份，都分享給同事；
    有加版面字樣的就不用以前沒加的舊檔"""
    roots = [folder]
    try:
        import marketing_deck as MD
        exp = MD.find_export_dir(folder, base_dir or os.path.dirname(folder))
        if exp and os.path.normcase(os.path.abspath(exp)) != os.path.normcase(os.path.abspath(folder)):
            roots.append(exp)
        tag_of = MD.file_tag
    except Exception:
        tag_of = lambda p: None
    best = {}
    for p in (p for r in roots for p in personal_decks(r)):
        t = tag_of(p)
        if t not in best or os.path.getmtime(p) > os.path.getmtime(best[t]):
            best[t] = p
    if any(t for t in best):
        best.pop(None, None)
    return sorted(best.values(), key=os.path.basename)


def _tidy(t):
    """換掉姓名電話後收尾：多出來的空白併成一個、頭尾空白去掉；整行只剩空白就清空"""
    lines = []
    for ln in t.split("\n"):
        ln = re.sub("[ 　]{2,}", lambda m: "　" if "　" in m.group(0) else " ", ln).strip(_SEP)
        lines.append(ln)
    # 12-11：擦掉姓名電話(用個人版做分享版)後只剩「專案人員：」這種空標籤 → 整行拿掉(只看有換到字的段落)
    lines = ["" if re.fullmatch(r"[^：:\s]{2,6}[：:]", ln) else ln for ln in lines]
    while len(lines) > 1 and not lines[-1]:
        lines.pop()
    return "\n".join(lines)


def _team(new):
    """new 可以是一位 (姓名, 電話) 或好幾位 [(姓名, 電話)…](12-17 一份簡報放好幾位同事)"""
    if new and isinstance(new[0], str):
        return [tuple(new)]
    return [tuple(x) for x in (new or [])]


def replace_text(t, olds, new, extra=()):
    """olds＝[(姓名, 電話)…](簡報裡原本的承辦人)；new＝(同事姓名, 電話)。第一位換成同事，其他位拿掉。
    12-17：new 也可以是好幾位 → 第 i 位換成第 i 位同事(同事比原本的人多，多的另外由 _add_more_people 加)。
    extra＝[(舊字, 新字)…]：另外要換的(12-14：店電話換成同事那一店的、舊公司名換新的)。
    回傳 (新文字, 換了幾處姓名電話)；extra 換到的不算在裡面(只看「有沒有你的姓名電話」)，但文字照樣換好"""
    news = _team(new)
    pairs = [(o, r, False) for o, r in extra if o and o != r]
    for i, (nm, ph) in enumerate(olds):
        rn, rp = news[i] if i < len(news) else ("", "")
        if ph:
            pairs.append((ph, rp, True))
        if nm:
            pairs.append((nm, rn, True))
    # 長的先換(電話 → 姓名)，避免短字串吃掉長字串的一部分；用佔位字，換成的同事名字不會再被換
    pairs.sort(key=lambda x: -len(x[0]))
    n = hit = 0
    marks = {}
    for j, (old, rep, mine) in enumerate(pairs):
        if old in t:
            k = f"\x00{j}\x00"
            hit += 1
            n += t.count(old) if mine else 0
            t = t.replace(old, k)
            marks[k] = rep
    if not hit:
        return t, 0
    for k, rep in marks.items():
        t = t.replace(k, rep)
    return (_tidy(t) if n else t), n


def _text_frames(shapes):
    for sh in shapes:
        if getattr(sh, "shape_type", None) == 6 and hasattr(sh, "shapes"):     # 群組
            yield from _text_frames(sh.shapes)
            continue
        if getattr(sh, "has_text_frame", False) and sh.has_text_frame:
            yield sh.text_frame
        if getattr(sh, "has_table", False) and sh.has_table:
            for row in sh.table.rows:
                for cell in row.cells:
                    yield cell.text_frame


_R_NS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"


def _rel_ids(el):
    """el 底下所有用到的關聯編號(圖片 r:embed、連結 r:id/r:link…)"""
    return {v for e in el.iter() for k, v in e.attrib.items() if k.startswith(_R_NS)}


def _remove_card_qr(slide):
    """拿掉名片 QR：只拿掉圖形不夠，圖檔還留在 pptx 裡(解壓縮看得到)。
    12-05 外部檢查發現 → 圖形拿掉後，這頁沒人再用的關聯也一起拆，存檔時圖檔就不會被寫進去。
    (python-pptx 的 drop_rel 只數 r:id、不數圖片的 r:embed，不能用)"""
    gone = set()
    for sh in list(slide.shapes):
        if sh.name == "card_qr":
            gone |= _rel_ids(sh._element)
            sh._element.getparent().remove(sh._element)
    still = _rel_ids(slide._element)
    for rid in gone - still:
        try:
            slide.part.rels.pop(rid)
        except KeyError:
            pass


_A_NS = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
_LINK_SCHEMES = ("tel:", "sms:", "callto:", "mailto:", "line:", "whatsapp:", "skype:")


def _drop_private_parts(slide):
    """12-12 外部檢查：投影片上的姓名電話擦掉了，但講者備忘稿、註解還在 pptx 裡(打開備忘稿就看得到)
    → 分享版整份拿掉這頁的備忘稿和註解(個人版不動)"""
    for rid, rel in list(slide.part.rels.items()):
        rt = rel.reltype or ""
        if rt.endswith("/notesSlide") or rt.endswith("/comments") or "comment" in rt.rsplit("/", 1)[-1].lower():
            slide.part.rels.pop(rid)


def _bad_link(addr, olds):
    """這個超連結會不會洩漏原承辦人：電話/簡訊/信箱/LINE 連結一律算；網址裡有原承辦人電話數字或姓名也算"""
    from urllib.parse import unquote
    a = unquote(addr or "").strip()
    if a.lower().startswith(_LINK_SCHEMES):
        return True
    digits = re.sub(r"\D", "", a)
    for nm, ph in olds:
        d = re.sub(r"\D", "", ph or "")
        if len(d) >= 6 and d in digits:
            return True
        if nm and nm in a:
            return True
    return False


def _drop_private_links(slide, olds):
    """12-12 外部檢查：電話文字換掉了，但文字/圖形上的「點了打電話」超連結還連到原承辦人 → 拆掉"""
    gone = set()
    for tag in ("hlinkClick", "hlinkHover"):
        for el in list(slide._element.iter(_A_NS + tag)):
            rid = el.get(_R_NS + "id")
            addr = ""
            if rid:
                try:
                    rel = slide.part.rels[rid]
                    addr = rel.target_ref if rel.is_external else ""
                except KeyError:
                    pass
            if _bad_link(addr, olds) or _bad_link(el.get("action") or "", olds):
                el.getparent().remove(el)
                if rid:
                    gone.add(rid)
    still = _rel_ids(slide._element)
    for rid in gone - still:
        try:
            slide.part.rels.pop(rid)
        except KeyError:
            pass


def _scrub_core_props(prs, olds):
    """檔案摘要(作者/最後修改者…)若是原承辦人的名字也清掉"""
    names = [nm for nm, _ in olds if nm]
    cp = prs.core_properties
    for attr in ("author", "last_modified_by", "title", "subject", "keywords", "comments", "category"):
        try:
            v = getattr(cp, attr) or ""
        except Exception:
            continue
        if v and any(nm in v for nm in names):
            setattr(cp, attr, "")


_HOLD = "\ue000"            # 加進去的同事先放佔位字(不會被當成原承辦人再換一次)，最後才換成姓名電話


def _set_para_text(p_el, text):
    """a:p 元素：第一個 a:t 放整段字(保留字型顏色)，其他 a:t 清空"""
    ts = list(p_el.iter(_A_NS + "t"))
    if ts:
        ts[0].text = text
        for t in ts[1:]:
            t.text = ""


def _person_sep(text, nm, ph):
    """原本姓名和電話之間用的空白(半形/全形)，加進去的同事照一樣的寫法"""
    m = re.search(re.escape(nm) + r"([ 　\t]*)" + re.escape(ph), text) if ph else None
    return (m.group(1) if m else "") or ("　" if "　" in text else " ")


def _add_more_people(slide, olds, more, holds):
    """12-17 使用者：一份簡報放好幾位同事，同事比簡報裡原本的承辦人多 → 多的人加在最後一位原承辦人後面：
    ・同一行好幾位(專案人員：A 電話　B 電話) → 接在這行後面
    ・一行一位、字框還有空間(封面) → 下面多一行
    ・一位一列(聯絡資訊、專案團隊：姓名框＋電話框＋底框) → 整列複製往下排(間距照原本兩列的距離)
    加進去的先放佔位字，回傳時記在 holds(佔位字 → 真的字)"""
    from copy import deepcopy
    nm_l, ph_l = olds[-1]
    prev = olds[-2][0] if len(olds) > 1 else ""
    H = slide.part.package.presentation_part.presentation.slide_height
    others = [o for o, _ in olds[:-1] if o]

    def hold(txt):
        k = f"{_HOLD}{len(holds)}{_HOLD}"
        holds[k] = txt
        return k

    done_rows = set()
    for sh in list(slide.shapes):
        if not (getattr(sh, "has_text_frame", False) and sh.has_text_frame) or nm_l not in sh.text_frame.text:
            continue
        for para in list(sh.text_frame.paragraphs):
            t = "".join(r.text for r in para.runs)
            if nm_l not in t:
                continue
            sep = _person_sep(t, nm_l, ph_l)
            line = lambda p: f"{p[0]}{sep}{p[1]}".strip(_SEP)
            before = t[:t.index(nm_l)]
            if re.search("[：:]", before) or any(o in t for o in others):          # 同一行好幾位
                para.runs[-1].text += "　" + hold("　".join(line(p) for p in more))
                continue
            if t.strip(_SEP) not in (nm_l, line((nm_l, ph_l)), f"{nm_l}{sep}{ph_l}".strip(_SEP)):
                continue                                                         # 這行還有別的字，不動
            size = next((r.font.size for r in para.runs if r.font.size), None) or 16 * 12700
            n_lines = len([p for p in sh.text_frame.paragraphs if "".join(r.text for r in p.runs).strip()])
            room = sh.height - int(0.1 * 914400)
            pitch = 0
            if prev:                                                             # 原本兩列的距離
                up = [o for o in slide.shapes if getattr(o, "has_text_frame", False) and o.has_text_frame
                      and o.text_frame.text.strip(_SEP).startswith(prev) and o.top < sh.top]
                if up:
                    pitch = sh.top - max(o.top for o in up)
            pitch = pitch or int(sh.height * 1.2)
            # 整列複製只用在「這個字框只放這一位」(一位一列)；已經好幾行的(封面兩位一框)一律往下加行
            row_mode = (n_lines == 1 and (n_lines + len(more)) * size * 1.25 > room
                        and sh.top + sh.height + pitch * len(more) <= H)
            if not row_mode or id(sh) in done_rows:                              # 字框內多幾行
                anchor = para._p
                for p in more:
                    np_ = deepcopy(para._p)
                    _set_para_text(np_, hold(line(p)))
                    anchor.addnext(np_)
                    anchor = np_
                continue
            # 整列複製：同一高度、差不多高的圖形(底框、電話框)一起
            row = [o for o in slide.shapes
                   if abs(o.top - sh.top) <= sh.height * 0.15 and abs(o.height - sh.height) <= sh.height * 0.35
                   and (not (getattr(o, "has_text_frame", False) and o.has_text_frame)
                        or not o.text_frame.text.strip() or nm_l in o.text_frame.text
                        or (ph_l and o.text_frame.text.strip() == ph_l))]
            done_rows.update(id(o) for o in row)
            last = max((o._element for o in row), key=lambda e: list(e.getparent()).index(e))
            for k, p in enumerate(more, 1):
                for o in row:
                    el = deepcopy(o._element)
                    off = next(el.iter(_A_NS + "off"), None)
                    if off is not None:
                        off.set("y", str(int(off.get("y")) + pitch * k))
                    for cn in el.iter("{http://schemas.openxmlformats.org/presentationml/2006/main}cNvPr"):
                        cn.set("name", f"share_more_{k}_" + (cn.get("name") or ""))
                        break
                    for pe in el.iter(_A_NS + "p"):
                        tt = "".join(x.text or "" for x in pe.iter(_A_NS + "t"))
                        if nm_l in tt:
                            _set_para_text(pe, hold(tt.replace(nm_l, p[0]).replace(ph_l, p[1]) if ph_l else
                                                    tt.replace(nm_l, p[0])))
                        elif ph_l and tt.strip() == ph_l:
                            _set_para_text(pe, hold(p[1]))
                    last.addnext(el)
                    last = el
            break


def replace_in_pptx(src, dst, olds, new, extra=()):
    """src 個人版 → dst：每段文字換掉承辦人姓名電話(保留第一個 run 的字型顏色)。回傳換了幾處
    另外：備忘稿、註解整份拿掉；連到原承辦人的電話/信箱超連結拆掉；檔案摘要裡的名字清掉。
    extra＝[(舊字, 新字)…] 也一起換(店電話、公司名)；換完還是一般文字方塊，PowerPoint 裡照樣可以手動改"""
    from pptx import Presentation
    prs = Presentation(src)
    total = 0
    news = _team(new)
    olds = [o for o in olds if o[0]]
    more = news[len(olds):] if olds else []
    holds = {}
    for slide in prs.slides:                 # 📇 12-03：個人版的電子名片 QR 是你的，給同事的要拿掉(不然客戶掃到的是你)
        _remove_card_qr(slide)
        _drop_private_parts(slide)
        _drop_private_links(slide, olds)
        if more:                             # 12-17：同事比原本的承辦人多 → 先把多的人加進去(佔位字)
            _add_more_people(slide, olds, more, holds)
    _scrub_core_props(prs, olds)
    for slide in prs.slides:
        for tf in _text_frames(slide.shapes):
            for para in tf.paragraphs:
                runs = para.runs
                if not runs:
                    continue
                old = "".join(r.text for r in runs)
                t, n = replace_text(old, olds, new, extra)
                if t == old:
                    continue
                total += n
                runs[0].text = t
                for r in runs[1:]:
                    r.text = ""
    if holds:                                # 佔位字換成真的姓名電話；圖形編號重排(複製的列不重號)
        for slide in prs.slides:
            for tf in _text_frames(slide.shapes):
                for para in tf.paragraphs:
                    for r in para.runs:
                        if _HOLD in r.text:
                            r.text = re.sub(f"{_HOLD}\\d+{_HOLD}", lambda m: holds.get(m.group(0), ""), r.text)
        try:
            import marketing_deck as MD
            MD.unique_shape_ids(prs)
        except Exception:
            pass
    prs.save(dst)
    return total


def out_dir_for(folder, name):
    return os.path.join(folder, "7.行銷簡報", SHARE_SUB, safe_name(name))


def main(argv):
    import argparse
    ap = argparse.ArgumentParser()
    ap.add_argument("folder")
    # 12-17：--name/--phone 可以給好幾次＝一份簡報放好幾位同事(照給的順序)
    ap.add_argument("--name", required=True, action="append")
    ap.add_argument("--phone", action="append", default=[])
    ap.add_argument("--base-dir", default="")
    ap.add_argument("--no-pdf", action="store_true", help="不轉 PDF/PNG(測試用)")
    ap.add_argument("--layouts", default="", help="只做這幾種版面(檔名字樣，逗號分隔：A4橫式,16：9,A4直式)；空＝全部")
    a = ap.parse_args(argv)
    try:
        with open(os.path.join(a.folder, "4.其他相關", "data_final.json"), encoding="utf-8") as f:
            d = json.load(f)
    except FileNotFoundError:
        say("FAIL:這個案件還沒有物件資料（請先在物件編輯器填好、存檔）")
        return 1
    srcs = latest_per_page(a.folder, a.base_dir)
    if not srcs:
        say("FAIL:找不到個人版行銷簡報。\n請先按「🎞 行銷簡報」做一份（要勾「放業務人員」），再按分享給同事。")
        return 1
    want = [t.strip() for t in a.layouts.split(",") if t.strip()]
    if want:                                             # 12-09 使用者：分享時選哪種版面
        try:
            import marketing_deck as MD
            pick = [p for p in srcs if MD.file_tag(p) in want]
        except Exception:
            pick = srcs
        if not pick:
            say("FAIL:找不到勾選的版面（" + "、".join(want) + "）的個人版簡報，請先到行銷簡報做那一種版面。")
            return 1
        srcs = pick
    names = [x for x in (d.get("承辦人列表") or []) if x][:3]
    if not names:
        say("FAIL:物件資料沒有承辦人，不知道簡報裡要換掉誰的姓名電話。\n請在物件編輯器選好承辦人、存檔，重做一次行銷簡報。")
        return 1
    try:
        import marketing_deck as MD
        phones = MD.lookup_phones(names, a.base_dir or os.path.dirname(a.folder))
    except Exception:
        phones = {}
    olds = [(nm, phones.get(nm, "")) for nm in names]
    news = [(nm.strip(), fmt_phone(a.phone[i] if i < len(a.phone) else "")) for i, nm in enumerate(a.name) if nm.strip()]
    if not news:
        say("FAIL:沒有同事姓名")
        return 1
    new = news[0]
    who = "、".join(n for n, _ in news)
    extra = []
    try:                                                 # 12-14 使用者：店電話換成同事那一店的；公司名統一富住通商用不動產
        import marketing_deck as MD
        base = a.base_dir or os.path.dirname(a.folder)
        mine = MD.COMPANY_TEL                            # lookup_phones 已換成你那一店的電話
        theirs = MD.store_tel(MD.store_of(new[0], base), base)
        extra = [(mine, theirs), (MD.HQ_TEL, theirs), (MD.OLD_COMPANY, MD.COMPANY)]   # 舊簡報印的是總公司電話
        if theirs != mine:
            say(f"公司電話換成 {new[0]} 那一店的：{theirs}")
    except Exception as e:
        say(f"WARN:店電話沒換成（{e}），簡報裡可以自己改")
    out_dir = out_dir_for(a.folder, who)
    os.makedirs(out_dir, exist_ok=True)
    made = 0
    for src in srcs:                                     # 每種版面各做一份
        stem = os.path.splitext(os.path.basename(src))[0]
        stem = re.sub(r"-個人版$", "", stem)              # 12-03 個人版檔名結尾有「-個人版」，給同事的換成「-某某」
        stem = re.sub(r"_\d{4}_\d{4}$", "", stem)        # 舊檔被開著時加過的時間
        # 12-09 使用者：檔名不要「給」字(…_A4直式-給邵順進 → …_A4直式-邵順進)。放在 分享給同事\姓名\ 裡，
        # 找個人版的地方都不會往下找到這層；以前做的「-給某某」舊檔各處照樣排除
        dst = os.path.join(out_dir, f"{stem}-{safe_name(who)}.pptx")
        try:
            if len(news) == 1:
                n = replace_in_pptx(src, dst, olds, new, extra)
            else:                                        # 12-17 一份放好幾位
                n = replace_in_pptx(src, dst, olds, news, extra)
        except PermissionError:
            say(f"FAIL:{os.path.basename(dst)} 正被 PowerPoint 打開，請先關掉再按一次")
            return 1
        if not n:
            try:
                os.remove(dst)
            except OSError:
                pass
            say(f"（{os.path.basename(src)} 裡找不到你的姓名電話，這份跳過）")
            continue
        made += 1
        say(f"已把 {'、'.join(names)} 換成 {'、'.join(f'{x} {y}'.strip() for x, y in news)}（{n} 處）：{os.path.basename(dst)}")
        if not a.no_pdf:
            try:
                import marketing_deck as MD
                pdf = MD.export_pdf(dst)
            except Exception as e:
                pdf = None
                say(f"WARN:轉 PDF 失敗（{e}）")
            if pdf:
                try:
                    pngs = MD.export_png(pdf, out_dir=out_dir)
                    say(f"PDF 和每頁圖 {len(pngs)} 張都好了")
                except Exception as e:
                    say(f"WARN:每頁圖沒轉成功（{e}）")
            else:
                say("WARN:這台電腦沒有 PowerPoint 或轉檔失敗，只有 PPT 檔")
    if not made:
        say("FAIL:個人版簡報裡找不到你的姓名電話（做簡報時可能沒勾「放業務人員」），沒辦法換成同事的。\n"
            "請重做行銷簡報、勾「放業務人員」，再按分享給同事。")
        return 1
    nophone = [x for x, y in news if not y]
    if nophone:
        say(f"WARN:{'、'.join(nophone)} 沒有電話，簡報裡只放了姓名")
    say(f"DIR:{os.path.normpath(out_dir)}")
    say(f"OK:給 {who} 的行銷簡報做好了" + (f"（{made} 種版面）" if made > 1 else ""))
    return 0


if __name__ == "__main__":
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    try:
        sys.exit(main(sys.argv[1:]))
    except Exception as e:
        say(f"FAIL:{e}")
        sys.exit(1)
