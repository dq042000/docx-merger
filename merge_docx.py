#!/usr/bin/env python3
# /// script
# requires-python = ">=3.10"
# dependencies = ["docxcompose", "pywin32; sys_platform == 'win32'"]
# ///
"""把資料夾裡的多份 docx 依檔名排序合併成一份，並讓頁碼與目錄頁次自動正確。

各份 docx 若各自寫死了「起始頁碼」（例如第 5 份設定從第 23 頁開始），
直接合併後只要任何一份增減頁數，後面的頁碼就全錯。這支腳本：

1. 用 docxcompose 合併內容（樣式、編號、圖片）
2. 保留每份檔案的分節，每份都從新的一頁開始；第 4 份起每份從奇數頁開始（方便雙面列印），
   並在第一頁最上方插入空白行
3. 拿掉所有寫死的起始頁碼，只留第一份的，頁碼改為一路連續
4. 目錄檔（檔名含「目錄」）的表格依檔名比對每一列：缺的列補上、已無檔案的列刪除，
   頁次改成指向各份開頭書籤的 PAGEREF 欄位
5. 在 Windows 上用本機的 Word 把奇數頁分節換成實際的空白頁，重算目錄頁次並存檔；
   沒有 Word 時改設定開檔時更新欄位

用法：
    uv run merge_docx.py 報告資料夾                  # 輸出到 報告資料夾/../合併_YYYYMMDD.docx
    uv run merge_docx.py 報告資料夾 -o out.docx
    uv run merge_docx.py 報告資料夾 --toc 02_目錄.docx  # 手動指定目錄檔
    uv run merge_docx.py 報告資料夾 --no-toc            # 不處理目錄
    uv run merge_docx.py 報告資料夾 --odd-from 0        # 不強制從奇數頁開始
"""

import argparse
import re
import sys
from datetime import date
from copy import deepcopy
from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION_START
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docxcompose.composer import Composer

BOOKMARK_PREFIX = "_merge_doc_"  # 底線開頭是 Word 的隱藏書籤，不會出現在書籤清單
BLANK_LINES_FROM = 4  # 第 4 份（第一家廠商）起插入空白行


class MergeComposer(Composer):
    """修正 docxcompose 2.2.0 兩個不適用本工具的行為。"""

    def fix_section_types(self, doc):
        # 分節由 merge() 自行處理；docxcompose 會把新檔案第一節的分節類型
        # 改成最後一節的，蓋掉「從奇數頁開始」的設定
        pass

    def add_numberings(self, doc, element):
        # add_numberings 對同一個元素只配一次新 numId，元素裡若有兩組編號
        # （例如目錄表格同時有「壹、」與「（一）」），兩組會撞成同一個 ID。
        # 這裡改成一次只交給它一組編號，每組各自拿到新 ID，最後再統一改寫引用。
        refs = element.findall(".//" + qn("w:numId"))
        for num_id in dict.fromkeys(ref.get(qn("w:val")) for ref in refs):
            single = OxmlElement("w:p")
            ref = OxmlElement("w:numId")
            ref.set(qn("w:val"), num_id)
            single.append(ref)
            super().add_numberings(doc, single)
        for ref in refs:
            ref.val = self.num_id_mapping.get(ref.val, ref.val)


def body_sectpr(doc):
    return doc.element.body.find(qn("w:sectPr"))


def strip_page_starts(doc, keep_first):
    """移除所有寫死的起始頁碼；keep_first 時保留第一節的。"""
    for i, sectpr in enumerate(doc.element.body.iter(qn("w:sectPr"))):
        if keep_first and i == 0:
            continue
        pg = sectpr.find(qn("w:pgNumType"))
        if pg is not None:
            pg.attrib.pop(qn("w:start"), None)


def strip_header_footer_refs(sectpr):
    for tag in ("w:headerReference", "w:footerReference"):
        for ref in sectpr.findall(qn(tag)):
            sectpr.remove(ref)


def insert_blank_lines(doc, count):
    """在文件最上方插入 count 個空段落，段落格式沿用第一段（不含樣式、編號、分頁）。"""
    first = doc.element.body[0]
    ppr = first.find(qn("w:pPr")) if first.tag == qn("w:p") else None
    for _ in range(count):
        p = OxmlElement("w:p")
        if ppr is not None:
            new = deepcopy(ppr)
            for tag in ("w:pStyle", "w:numPr", "w:pageBreakBefore", "w:framePr", "w:sectPr"):
                for el in new.findall(qn(tag)):
                    new.remove(el)
            p.append(new)
        first.addprevious(p)


def add_bookmark(doc, name):
    """在文件第一個段落開頭放書籤，供目錄的 PAGEREF 指向。"""
    # 含表格內的段落：目錄檔開頭就是表格時，書籤才不會落到表格後面
    p = next(doc.element.body.iter(qn("w:p")), None)
    if p is None:
        p = OxmlElement("w:p")
        doc.element.body.insert(0, p)
    start = OxmlElement("w:bookmarkStart")
    start.set(qn("w:id"), "0")
    start.set(qn("w:name"), name)
    end = OxmlElement("w:bookmarkEnd")
    end.set(qn("w:id"), "0")
    ppr = p.find(qn("w:pPr"))
    pos = 0 if ppr is None else list(p).index(ppr) + 1
    p.insert(pos, start)
    p.insert(pos + 1, end)


def paragraph_text(p):
    return "".join(t.text or "" for t in p.iter(qn("w:t")))


def field_runs(rpr, instr, cached):
    """產生一個欄位：begin、指令、separate、快取顯示值、end。"""
    runs = []
    for kind in ("begin", "instr", "separate", "text", "end"):
        r = OxmlElement("w:r")
        if rpr is not None:
            r.append(deepcopy(rpr))
        if kind == "instr":
            el = OxmlElement("w:instrText")
            el.set(qn("xml:space"), "preserve")
            el.text = instr
        elif kind == "text":
            el = OxmlElement("w:t")
            el.text = cached
        else:
            el = OxmlElement("w:fldChar")
            el.set(qn("w:fldCharType"), kind)
        r.append(el)
        runs.append(r)
    return runs


def toc_title(path):
    """檔名去掉序號與結尾未閉合的括號備註，例如 20_綠化公司(未對盤點底稿 → 綠化公司。"""
    name = re.sub(r"^\d+_", "", path.stem).strip()
    return re.sub(r"[(（][^)）]*$", "", name).strip()


def compact(text):
    return re.sub(r"\s", "", text)


def cell_text(tc):
    return "".join(paragraph_text(p) for p in tc.iter(qn("w:p")))


def set_runs(p, runs, rpr):
    """把段落的文字換成 runs；rpr 為 None 時沿用段落原本第一個 run 的格式。"""
    old = p.findall(qn("w:r"))
    if rpr is None:
        rpr = old[0].find(qn("w:rPr")) if old else p.find(f"{qn('w:pPr')}/{qn('w:rPr')}")
    for r in old:
        p.remove(r)
    for r in runs(rpr):
        p.append(r)


def text_run(rpr, text):
    r = OxmlElement("w:r")
    if rpr is not None:
        r.append(deepcopy(rpr))
    t = OxmlElement("w:t")
    t.set(qn("xml:space"), "preserve")
    t.text = text
    r.append(t)
    return [r]


def link_toc(toc_doc, files, bookmarks):
    """依檔名比對目錄表格的每一列：補上缺的列、刪掉已無檔案的列，頁次換成 PAGEREF 欄位。

    目錄列＝至少兩格、最後一格是頁次數字或空白；第一格的文字是檔名（去掉序號）的開頭就算對上。
    """
    rows = [
        tr for tr in toc_doc.element.body.iter(qn("w:tr"))
        if len(tr.findall(qn("w:tc"))) >= 2
        and re.fullmatch(r"\d*", compact(cell_text(tr.findall(qn("w:tc"))[-1])))
    ]
    titles = [compact(toc_title(f)) for f in files]
    matched = {}  # 檔案序號 → 目錄列
    for tr in rows:
        name = compact(cell_text(tr.findall(qn("w:tc"))[0]))
        cands = [i for i, t in enumerate(titles) if name and t.startswith(name) and i not in matched]
        if cands:
            matched[next((i for i in cands if titles[i] == name), cands[0])] = tr
        elif compact(cell_text(tr.findall(qn("w:tc"))[-1])):
            # 有頁次卻對不到任何檔案：這份檔案已經拿掉了
            print(f"目錄：刪除「{cell_text(tr.findall(qn('w:tc'))[0]).strip()}」（找不到對應檔案）")
            tr.getparent().remove(tr)
    if not matched:
        print("警告：目錄表格裡找不到任何對應檔名的列，目錄維持原樣", file=sys.stderr)
        return False

    for i, f in enumerate(files):
        if i in matched:
            continue
        prev = max((j for j in matched if j < i), default=None)
        if prev is None:
            print(f"警告：{f.name} 前面沒有可參照的目錄列，未加入目錄", file=sys.stderr)
            continue
        # 複製上一份的列（沿用格式與自動編號），換上這份的名稱
        tr = deepcopy(matched[prev])
        for el in tr.iter():
            for attr in ("paraId", "textId"):
                el.attrib.pop(f"{{http://schemas.microsoft.com/office/word/2010/wordml}}{attr}", None)
        name_p = tr.find(qn("w:tc")).find(qn("w:p"))
        lead = re.match(r"\s*", paragraph_text(name_p)).group(0)
        rpr = name_p.findall(qn("w:r"))[-1].find(qn("w:rPr")) if name_p.findall(qn("w:r")) else None
        set_runs(name_p, lambda _: text_run(rpr, lead + toc_title(f)), rpr)
        matched[prev].addnext(tr)
        matched[i] = tr
        print(f"目錄：加入「{toc_title(f)}」")

    for i, tr in matched.items():
        page_p = tr.findall(qn("w:tc"))[-1].find(qn("w:p"))
        cached = compact(paragraph_text(page_p)) or "0"
        set_runs(page_p, lambda rpr: field_runs(rpr, f" PAGEREF {bookmarks[i]} \\h ", cached), None)
    return True


# settings.xml 的子元素有固定順序，updateFields 必須排在這些元素之前
SETTINGS_AFTER_UPDATE_FIELDS = (
    "hdrShapeDefaults", "footnotePr", "endnotePr", "compat", "docVars", "rsids",
    "mathPr", "attachedSchema", "themeFontLang", "clrSchemeMapping",
    "doNotIncludeSubdocsInStats", "doNotAutoCompressPictures", "forceUpgrade",
    "captions", "readModeInkLockDown", "smartTagType", "schemaLibrary",
    "shapeDefaults", "doNotEmbedSmartTags", "decimalSymbol", "listSeparator",
)


def set_update_fields_on_open(doc):
    settings = doc.settings.element
    el = settings.find(qn("w:updateFields"))
    if el is None:
        el = OxmlElement("w:updateFields")
        after = {qn(f"w:{name}") for name in SETTINGS_AFTER_UPDATE_FIELDS}
        anchor = next((child for child in settings if child.tag in after), None)
        if anchor is None:
            settings.append(el)
        else:
            anchor.addprevious(el)
    el.set(qn("w:val"), "true")


def merge(files, toc_file, odd_from, blank_lines):
    bookmarks = [f"{BOOKMARK_PREFIX}{i:02d}" for i in range(len(files))]
    docs = []
    for i, f in enumerate(files):
        doc = Document(f)
        strip_page_starts(doc, keep_first=(i == 0))
        if i + 1 >= BLANK_LINES_FROM:
            insert_blank_lines(doc, blank_lines)
        add_bookmark(doc, bookmarks[i])
        if odd_from and i + 1 >= odd_from:
            # 奇數頁分節：前一份結束在奇數頁時，Word 會自動補一張空白頁
            doc.sections[0].start_type = WD_SECTION_START.ODD_PAGE
        docs.append(doc)

    if toc_file is not None:
        link_toc(docs[files.index(toc_file)], files, bookmarks)

    master = docs[0]
    composer = MergeComposer(master)
    # 頁尾由第一份提供，後面各節自動沿用；不讓 docxcompose 搬動頁尾與頁碼設定
    composer.first_section_properties_added = True
    body = master.element.body

    for doc in docs[1:]:
        # 把目前最後一節的設定移進一個空段落，讓上一份檔案自成一節
        current = body_sectpr(master)
        p = OxmlElement("w:p")
        ppr = OxmlElement("w:pPr")
        ppr.append(deepcopy(current))
        p.append(ppr)
        body.insert(list(body).index(current), p)
        # 最後一節改用這份檔案的設定（頁尾沿用前面的）
        new = deepcopy(body_sectpr(doc))
        strip_header_footer_refs(new)
        body.replace(current, new)
        composer.append(doc)

    return composer


def insert_blank_pages(doc):
    """把奇數頁分節換成實際的空白頁。

    Word 的整頁模式不會顯示奇數頁分節自動補的空白頁（只有列印時才有），
    使用者看不到就會自己再插一頁。這裡改成一般的「下一頁」分節，
    需要補頁時讓上一節最後的空段落（放分節符號的那段）「段落前分頁」，形成一張真的空白頁。
    """
    wd_section_new_page, wd_section_odd_page = 2, 3
    wd_active_end_page_number = 3
    added = 0
    for i in range(2, doc.Sections.Count + 1):
        section = doc.Sections(i)
        if section.PageSetup.SectionStart != wd_section_odd_page:
            continue
        section.PageSetup.SectionStart = wd_section_new_page
        start = section.Range
        start.Collapse(1)  # wdCollapseStart
        if start.Information(wd_active_end_page_number) % 2 == 0:
            doc.Sections(i - 1).Range.Paragraphs.Last.PageBreakBefore = True
            added += 1
    return added


def update_fields_with_word(path):
    """用本機的 Word 補空白頁、重算所有欄位（目錄頁次）並存檔；不是 Windows、沒裝 Word 或失敗時回傳 False。"""
    if sys.platform != "win32":
        return False
    try:
        import win32com.client
    except ImportError:
        return False
    word = None
    try:
        # DispatchEx 開一個獨立的 Word，不會動到使用者已開啟的文件
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0  # wdAlertsNone
        doc = word.Documents.Open(str(path.resolve()), AddToRecentFiles=False)
        print(f"已補上 {insert_blank_pages(doc)} 張空白頁。")
        doc.Repaginate()
        doc.Fields.Update()
        doc.Save()
        doc.Close()
        return True
    except Exception as e:
        print(f"用 Word 重算目錄頁次失敗：{e}", file=sys.stderr)
        return False
    finally:
        if word is not None:
            word.Quit()


def main():
    parser = argparse.ArgumentParser(description="合併多份 docx 並修正頁碼與目錄頁次")
    parser.add_argument("folder", type=Path, nargs="?", help="放 docx 的資料夾，依檔名排序合併")
    parser.add_argument("-o", "--output", type=Path, help="輸出檔（預設：資料夾旁的 合併_當天日期.docx）")
    toc = parser.add_mutually_exclusive_group()
    toc.add_argument("--toc", help="目錄檔的檔名（預設：檔名含「目錄」的那份）")
    toc.add_argument("--no-toc", action="store_true", help="不改目錄頁次")
    parser.add_argument("--odd-from", type=int, default=4, metavar="N",
                        help="從第 N 份起，每份第 1 頁都排在奇數頁（預設 4；0 表示不處理）")
    parser.add_argument("--blank-lines", type=int, default=4, metavar="N",
                        help=f"第 {BLANK_LINES_FROM} 份起，每份第一頁最上方插入 N 行空白行（預設 4；0 表示不插）")
    args = parser.parse_args()
    if args.folder is None:
        # 雙擊執行檔時沒有參數；拖進主控台視窗的路徑可能帶引號
        answer = input("請把放 docx 的資料夾拖進這個視窗，再按 Enter：")
        args.folder = Path(answer.strip().strip('"'))

    # 排除 Word 開檔時產生的 ~$ 暫存鎖定檔
    files = sorted(f for f in args.folder.glob("*.docx") if not f.name.startswith("~$"))
    if len(files) < 2:
        sys.exit(f"{args.folder} 裡的 docx 少於 2 份，不需合併")

    toc_file = None
    if args.toc:
        toc_file = args.folder / args.toc
        if toc_file not in files:
            sys.exit(f"找不到目錄檔：{toc_file}")
    elif not args.no_toc:
        toc_file = next((f for f in files if "目錄" in f.name), None)

    output = args.output or args.folder.parent / f"合併_{date.today():%Y%m%d}.docx"
    composer = merge(files, toc_file, args.odd_from, args.blank_lines)
    composer.save(output)

    print(f"已合併 {len(files)} 份檔案 → {output}")
    print(f"目錄：{toc_file.name if toc_file else '未處理'}")
    if toc_file is None:
        return
    print("正在用 Word 重算目錄頁次⋯⋯")
    if update_fields_with_word(output):
        print("目錄頁次已由 Word 重算並存檔。")
    else:
        set_update_fields_on_open(composer.doc)
        composer.save(output)
        print("無法自動重算目錄頁次。請用 Word 開啟後按 Ctrl+A 全選，再按 F9 更新欄位。")


if __name__ == "__main__":
    if not getattr(sys, "frozen", False):
        main()
    else:
        # 打包成執行檔、雙擊執行時，視窗結束就會關掉；先停住讓使用者看結果
        try:
            main()
        except SystemExit as e:
            if isinstance(e.code, str):
                print(e.code)
        except Exception as e:
            print(f"發生錯誤：{e}")
        input("\n按 Enter 關閉視窗")
