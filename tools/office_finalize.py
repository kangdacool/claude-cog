# -*- coding: utf-8 -*-
"""office_finalize.py — 사람에게 넘기는 .docx · .pptx · .xlsx 의 «마지막 단계»: 그 Office 프로그램으로 열어 그대로 다시 저장.

    import sys; sys.path.insert(0, "<agent/tools 경로>")
    from office_finalize import finalize
    finalize("out/덱.pptx")                     # 확장자로 Word / PowerPoint / Excel 을 고른다
    python agent/tools/office_finalize.py FILE [FILE ...] [--author "Kang Seo"]

## 왜 있나 (2026-10-02, 실측)

연구자: 「워드에 AI 티는 다 제거했나」 → core 속성(creator)을 고친 python-docx 파일에도 이것이 남아 있었다.
그리고 「앞으로도 word 재저장을 꼭 해라. 모든 연구 파이프라인 산출물 규칙으로」 「powerpoint와 엑셀도 그렇게 해야지」.

    라이브러리     남기는 지문 (기본 템플릿에서 실측)
    python-docx    app.xml Application=「Microsoft Macintosh Word」 14.0 · 단어 수 0 · 템플릿 썸네일
    python-pptx    app.xml 「Microsoft Macintosh PowerPoint」 14.0 · description 「generated using python-pptx」
                   · lastModifiedBy 「Steve Canny」(라이브러리 저자)
    openpyxl       app.xml Application=「Microsoft Excel Compatible / Openpyxl 3.x」

core 칸을 빌더에서 고쳐도 app.xml 은 남는다. 그 프로그램으로 다시 저장하면 이 PC 의 Office 값이 된다.
`audit_doc_properties.py` 가 이 지문을 결함으로 잡는다 — 그래서 재저장을 빼먹으면 첨부 전에 걸린다.

## 지키는 것
- ⛔ `DispatchEx` 만 쓴다(새 프로세스). `Dispatch` 는 사용자가 열어 둔 Word/PowerPoint/Excel 에 붙는다
  — docx_kit.render_docx 머리말의 2026-08-25 사고.
- 저장 «전후 내용 대조»: docx 문단 글자 · pptx 슬라이드별 글자·노트 · xlsx 모든 시트의 셀 값.
  다르면 원본으로 되돌리고 멈춘다(RuntimeError). 재저장이 내용을 바꾼다면 그건 고칠 대상이지 넘길 대상이 아니다.
- 작성자 칸은 `author`(기본 Kang Seo)로, 설명·키워드·마지막 저장자 칸의 도구 흔적은 비운다.

## ⛔ 사람이 손본 산출물을 다음 빌드가 덮어쓰지 않는다 (2026-11-06)
한 원고: 연구자가 Word 로 연 v4.docx 를 빌드 3분 뒤 저장했는데, 다음 빌드가 같은 이름으로 쓰려 했다(파일이 열려 있어
PermissionError 로 막혔을 뿐 — 닫혀 있었으면 연구자의 손질이 지워졌다).
- `finalize()` 가 끝나면 그 폴더의 `.build_stamps.json` 에 (수정 시각, 크기)를 적는다.
- 이 모듈을 import 하면 python-docx · python-pptx · openpyxl 의 `save(경로)` 가 저장 «직전» 그 기록과 지금 파일을 대조한다.
  다르면 = 빌드 뒤 누가 고쳤다 → `EditedOutputError`. 새 판 번호로 저장한다. 정말 덮어쓸 때만 환경변수 `OVERWRITE_EDITED=1`.
- 기록이 없는 파일(처음 만들거나 이 장치 전의 산출물)은 막지 않는다. 저장이 성공할 때마다 기록을 고친다(한 빌드 두 번 저장 OK).
- ⚠ zip 을 직접 고치는 도구(이 모듈을 거치지 않는 저장)도 «고친 것»으로 보인다 — 그 도구 뒤에는 `stamp(path)` 를 부른다.
"""
import argparse
import json
import os
import shutil
import sys
import tempfile

for _s in (sys.stdout, sys.stderr):
    try:
        _s.reconfigure(encoding="utf-8")
    except Exception:
        pass


def _content(path):
    ext = os.path.splitext(path)[1].lower()
    if ext == ".docx":
        from docx import Document
        d = Document(path)
        cells = [c.text for t in d.tables for r in t.rows for c in r.cells]
        paras = [p.text for p in d.paragraphs]
        # Word 는 표로 끝나는 본문 뒤에 빈 문단을 하나 붙여 저장한다(문서 규격상 본문은 문단으로 끝나야 한다).
        # 끝의 빈 문단은 내용이 아니다 — 이것까지 비교하면 표로 끝나는 모든 docx 가 «내용이 달라졌다»로 거부된다(2026-10-08).
        while paras and not paras[-1].strip():
            paras.pop()
        return paras + cells
    if ext == ".pptx":
        from pptx import Presentation
        out = []
        for i, s in enumerate(Presentation(path).slides):
            for sh in s.shapes:
                if sh.has_text_frame:
                    out.append((i, sh.text_frame.text))
                if getattr(sh, "has_table", False) and sh.has_table:
                    out += [(i, c.text) for r in sh.table.rows for c in r.cells]
            if s.has_notes_slide:
                out.append((i, "NOTES", s.notes_slide.notes_text_frame.text))
        return sorted(out, key=str)
    if ext == ".xlsx":
        import openpyxl
        wb = openpyxl.load_workbook(path, data_only=False)
        return {ws.title: [[c.value for c in row] for row in ws.iter_rows()] for ws in wb.worksheets}
    raise ValueError("지원하지 않는 형식: " + ext)


def _props(com_doc, author):
    bp = com_doc.BuiltInDocumentProperties
    for k, v in (("Author", author), ("Comments", ""), ("Keywords", ""), ("Last Author", author)):
        try:
            bp(k).Value = v
        except Exception:
            pass


def _resave(src, dst, author):
    import win32com.client as W
    ext = os.path.splitext(src)[1].lower()
    if ext == ".docx":
        app = W.DispatchEx("Word.Application"); app.Visible = False; app.DisplayAlerts = 0
        try:
            d = app.Documents.Open(src, ReadOnly=True, AddToRecentFiles=False)
            _props(d, author); d.SaveAs2(dst, FileFormat=16, AddToRecentFiles=False); d.Close(False)
        finally:
            app.Quit()
    elif ext == ".pptx":
        # PowerPoint 는 한 번에 하나만 뜬다 — DispatchEx 도 사람이 열어 둔 PowerPoint 에 붙는다. 무조건 Quit 하면
        # 사람의 창을 닫고, 닫히며 OneDrive 공동편집이 열린 판과 새 판을 합쳐 저장할 수 있다(2026-10-07 하네스 덱 4쪽
        # 문장 두 번). «내가 띄운 경우에만» Quit 한다.
        try:
            W.GetActiveObject("PowerPoint.Application")
            was_running = True
        except Exception:
            was_running = False
        app = W.DispatchEx("PowerPoint.Application"); app.DisplayAlerts = 1   # ppAlertsNone
        try:
            d = app.Presentations.Open(src, ReadOnly=True, Untitled=False, WithWindow=False)
            _props(d, author); d.SaveAs(dst, 24); d.Close()                    # 24 = ppSaveAsOpenXMLPresentation
        finally:
            if not was_running:
                app.Quit()
    elif ext == ".xlsx":
        app = W.DispatchEx("Excel.Application"); app.Visible = False; app.DisplayAlerts = False
        try:
            d = app.Workbooks.Open(src, ReadOnly=True, AddToMru=False)
            _props(d, author); d.SaveAs(dst, 51); d.Close(False)               # 51 = xlOpenXMLWorkbook
        finally:
            app.Quit()
    else:
        raise ValueError("지원하지 않는 형식: " + ext)


## python-docx 기본 템플릿(default.docx)에 든 빈 참고문헌 저장소의 고유 ID. Word 로 다시 저장해도 «그대로 남는다»
## (2026-10-02 실측 — 재저장 뒤 감사 에이전트가 customXml/itemProps1.xml 에서 찾았다. 문자열 검색으로는 안 잡힌다).
## 연구자: 「그렇게 해. 앞으로도 그렇게 하고」 → 재저장 «뒤»에 그 파트를 걷는다. 검사는 audit_doc_properties ⑤.
PYDOCX_TEMPLATE_GUID = "EF278816-EC6F-A645-907D-7F25AECB1D4A"


def strip_template_customxml(path):
    """.docx 에서 python-docx 템플릿 GUID 를 가진 customXml 항목(item·itemProps·rels)을 지우고 그것을 가리키는
    관계·Content_Types 항목도 지운다. 지운 파트 이름 목록을 돌려준다(없으면 빈 목록, 파일은 그대로)."""
    import re
    import zipfile
    z = zipfile.ZipFile(path)
    names = z.namelist()
    data = {n: z.read(n) for n in names}
    infos = {n: z.getinfo(n) for n in names}
    z.close()
    drop = set()
    for n in names:
        m = re.match(r"customXml/itemProps(\d+)\.xml$", n)
        if m and PYDOCX_TEMPLATE_GUID.encode() in data[n]:
            k = m.group(1)
            drop |= {n, "customXml/item%s.xml" % k, "customXml/_rels/item%s.xml.rels" % k}
    drop &= set(names)
    if not drop:
        return []
    items = [d for d in drop if re.match(r"customXml/item\d+\.xml$", d)]
    for n in names:
        if n.endswith(".rels") and n not in drop:
            t = data[n].decode("utf-8")
            for it in items:
                t = re.sub(r'<Relationship [^>]*Target="[^"]*/%s"[^>]*/>' % re.escape(it), "", t)
            data[n] = t.encode("utf-8")
    ct = data["[Content_Types].xml"].decode("utf-8")
    for d in drop:
        ct = re.sub(r'<Override PartName="/%s"[^>]*/>' % re.escape(d), "", ct)
    data["[Content_Types].xml"] = ct.encode("utf-8")
    tmp = path + ".strip.tmp"
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as out:
        for n in names:
            if n not in drop:
                out.writestr(infos[n], data[n])
    os.replace(tmp, path)
    return sorted(drop)


STAMPS = ".build_stamps.json"


class EditedOutputError(RuntimeError):
    pass


def _stamp_file(p):
    return os.path.join(os.path.dirname(p), STAMPS)


def _state(p):
    st = os.stat(p)
    return [st.st_mtime_ns, st.st_size]


def _load_stamps(p):
    try:
        with open(_stamp_file(p), encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return {}


def stamp(path):
    """지금 이 파일 상태를 «빌드가 마지막으로 쓴 상태»로 적는다."""
    p = os.path.abspath(path)
    if not os.path.isfile(p):
        return
    d = _load_stamps(p)
    d[os.path.basename(p)] = _state(p)
    try:
        with open(_stamp_file(p), "w", encoding="utf-8") as f:
            json.dump(d, f, ensure_ascii=False, indent=0)
    except OSError:
        pass


def check_overwrite(path):
    """빌드가 마지막으로 쓴 뒤 바뀐 파일이면 EditedOutputError. 기록이 없으면 통과."""
    p = os.path.abspath(path)
    if not os.path.isfile(p) or os.environ.get("OVERWRITE_EDITED") == "1":
        return
    rec = _load_stamps(p).get(os.path.basename(p))
    if rec and rec != _state(p):
        raise EditedOutputError(
            "빌드 뒤에 누가 고친 파일이다 — 덮어쓰지 않는다: %s\n"
            "  → 새 판 번호(_v<N+1>)로 저장한다. 사람의 손질을 먼저 확인하고, 정말 덮어쓸 때만 OVERWRITE_EDITED=1" % p)


def _guard(cls, name="save"):
    orig = getattr(cls, name, None)
    if orig is None or getattr(orig, "_overwrite_guard", False):
        return

    def save(self, target, *a, **k):
        is_path = isinstance(target, (str, os.PathLike))
        if is_path:
            check_overwrite(os.fspath(target))
        out = orig(self, target, *a, **k)
        if is_path:
            stamp(os.fspath(target))
        return out
    save._overwrite_guard = True
    setattr(cls, name, save)


def install_overwrite_guard():
    for mod, attr in (("docx.document", "Document"), ("pptx.presentation", "Presentation"),
                      ("openpyxl.workbook.workbook", "Workbook")):
        try:
            m = __import__(mod, fromlist=[attr])
            _guard(getattr(m, attr))
        except Exception:
            pass


install_overwrite_guard()


def finalize(path, author="Kang Seo"):
    """그 Office 프로그램으로 다시 저장하고, 내용이 같을 때만 원본을 바꾼다. 경로를 돌려준다.
    .docx 는 재저장 뒤 python-docx 템플릿의 customXml 흔적을 걷는다(strip_template_customxml)."""
    p = os.path.abspath(path)
    before = _content(p)
    tmpdir = tempfile.mkdtemp(prefix="office_finalize_")
    dst = os.path.join(tmpdir, os.path.basename(p))
    # 원본이 아니라 «복사본»을 Office 로 연다(2026-10-07): 사람이 같은 파일을 열어 두었으면 원본 Open 이 그 창의
    # (옛) 판을 가리켰다 — 아래 내용 비교가 막아 원본은 지켜졌지만, 사람의 창을 건드리지 않는 것이 먼저다.
    src_copy = os.path.join(tmpdir, "src_copy" + os.path.splitext(p)[1])
    shutil.copyfile(p, src_copy)
    try:
        _resave(src_copy, dst, author)
        if dst.lower().endswith(".docx"):
            strip_template_customxml(dst)
        after = _content(dst)
        if after != before:
            raise RuntimeError("재저장 뒤 내용이 달라졌다 — 원본은 그대로 둔다: " + p)
        shutil.copyfile(dst, p)
    finally:
        shutil.rmtree(tmpdir, ignore_errors=True)
    # 재저장은 바이트를 바꾼다. 이 파일이 묶음 장부(_build_set.json)에 올라 있으면 해시만 새로 적는다 — 안 올라 있으면
    # 아무것도 하지 않는다(audit_build_set.refresh). 안 하면 「장부 뒤에 바뀌었다」로 운다.
    try:
        from audit_build_set import refresh
        refresh(p)
    except Exception:
        pass
    stamp(p)
    _weight_line(p)
    return p


#####  빌더 무게 한 줄  #####
# 왜 (2026-11-27 KHP T4): 덱 빌더 안의 session_feedback 이 6.3GB 기록을 통째로 읽어 7GB 를 쓰고 다른 세션의 빌드를
#   죽였는데, 빌더 쪽은 아무 말이 없었고 다른 세션이 알려 줘서야 알았다(그 원인은 596d489 에서 고쳤다).
#   거의 모든 빌더가 끝에 finalize 를 부르므로 여기서 «이 빌더 프로세스»의 최대 메모리와 걸린 시간을 찍는다.
#   WEIGHT_WARN_GB 를 넘으면 WARN — 원인을 찾을 때까지 그 빌드를 다른 세션과 겹쳐 돌리지 않는다.
#   자식 프로세스(R·PowerPoint)의 메모리는 세지 않는다.
WEIGHT_WARN_GB = 2.0


def _weight_line(p):
    try:
        import psutil
        import time
        me = psutil.Process()
        mi = me.memory_info()
        peak = getattr(mi, "peak_wset", None) or getattr(mi, "peak_rss", None) or mi.rss
        if sys.platform != "win32" and not hasattr(mi, "peak_wset"):
            import resource
            peak = max(peak, resource.getrusage(resource.RUSAGE_SELF).ru_maxrss * 1024)
        gb, sec = peak / 1024 ** 3, time.time() - me.create_time()
        tag = "WARN" if gb > WEIGHT_WARN_GB else "info"
        print("[%s] 빌더 무게: 최대 메모리 %.2f GB · 걸린 시간 %.0f초 (%s)%s"
              % (tag, gb, sec, os.path.basename(p),
                 " — %.1f GB 초과. 빌더 안에서 큰 파일을 통째로 읽는 곳을 찾는다" % WEIGHT_WARN_GB if tag == "WARN" else ""))
    except Exception:
        pass


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("files", nargs="+")
    ap.add_argument("--author", default="Kang Seo")
    a = ap.parse_args()
    for f in a.files:
        print("재저장:", finalize(f, a.author))
