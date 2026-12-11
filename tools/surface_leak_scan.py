#!/usr/bin/env python3
"""
surface_leak_scan.py — general-purpose surface-leak / meta-commentary scanner.

Generalizes pptx_kit.check_surface_leaks (which only works on python-pptx
Presentation text frames) to any text-bearing deliverable: .tex, .md, .txt
source, rendered .pdf, or .docx (paragraphs + table cells). Same philosophy,
explicitly carried over:

  `terms` has NO default and is not itself shared: what counts as a "leak" is
  register- and project-specific. Each caller supplies its own list, informed
  by output_surface.md's two-question register test:
    1. 청중이 주제에 대해 알게 되는 것인가, 내 편집의 해명인가?
    2. 이전 버전 없이 처음 만들었어도 이 문장이 여기 있을까?
  A shared default list produces false positives in one register and misses
  in another — do not add one here.

  하나의 예외가 `--rhetoric`이고, 그건 기본값이 아니라 opt-in이다. 왜 그 하나만인지는
  rhetoric_rules()의 실측이 답한다(원고 429줄: rhetoric 오탐 0건, 나머지 4범주 30건).

Gap this closes (2026-08-10, compreg_meeting_memo_260809.tex): the pptx-only
scope of check_surface_leaks meant a LaTeX meeting memo had no automated
surface-leak gate at all — two passes of manual reading each missed real
"this document is N files merged" / "an internal audit flagged this" leaks
that a caller-supplied \\-phrase list here would have caught mechanically on
the first pass.

Usage:
    python surface_leak_scan.py FILE --terms "이 메모는" "사용자가" "이전 버전"
    python surface_leak_scan.py FILE --terms-file terms.txt
    # exits 1 and prints hits if any found; exits 0 (silent) if clean

As a library:
    from surface_leak_scan import scan_text, scan_file
    hits = scan_file("memo.tex", ["사용자가", "세션에서"])
    # -> [(line_or_page, term, snippet), ...]

For .pptx specifically, don't route through here — use the pptx-editing skill's own
`audit_surface_text.py` instead. It additionally ships a small register-agnostic baseline
(mechanical English academic-writing tells, not project-specific) on top of the same
caller-supplied-terms idea via --extra-pattern, and it also catches figure/table number drift,
which this generic scanner has no concept of.
"""
import argparse
import re
from pathlib import Path
import sys

# Windows console default codepage (cp949/cp1252) can't encode arbitrary Korean/
# accented output; reconfigure stdout/stderr to UTF-8 so this never crashes on
# what it's printing rather than what it found.
for _stream in (sys.stdout, sys.stderr):
    if hasattr(_stream, "reconfigure"):
        _stream.reconfigure(encoding="utf-8", errors="replace")


def scan_text(text, terms, unit="line"):
    """Scan `text` for every string in `terms`. Returns [(line_no, term, snippet), ...].

    Matching is substring, case-sensitive (Korean/mixed-script text has no
    useful case-fold; if a project needs case-insensitive matching for an
    English-heavy document, lower() both sides before calling).
    """
    hits = []
    for i, line in enumerate(text.splitlines(), start=1):
        for term in terms:
            if term in line:
                snippet = line.strip()
                if len(snippet) > 100:
                    idx = snippet.find(term)
                    lo = max(0, idx - 30)
                    snippet = ("…" if lo > 0 else "") + snippet[lo:idx + len(term) + 30] + "…"
                hits.append((i, term, snippet))
    return hits


def _extract_pdf_text_by_page(path):
    try:
        import fitz  # PyMuPDF
    except ImportError:
        raise SystemExit("PDF scanning needs PyMuPDF: pip install pymupdf")
    doc = fitz.open(path)
    return [page.get_text() for page in doc]


def _extract_docx_blocks(path):
    """[(location, text), ...] -- paragraphs, then table cells. Added 2026-08-11: before this,
    scan_file() opened every non-PDF path as UTF-8 text, which crashes immediately on .docx
    (a zip, not text) -- the manuscript/brief genres in agent/tools/audit.py's dispatcher were
    handing out a --terms hint that errored the moment anyone actually ran it."""
    from docx import Document
    doc = Document(path)
    out = []
    for i, p in enumerate(doc.paragraphs, start=1):
        if p.text.strip():
            out.append(("paragraph %d" % i, p.text))
    for ti, table in enumerate(doc.tables, start=1):
        for ri, row in enumerate(table.rows, start=1):
            for ci, cell in enumerate(row.cells, start=1):
                t = "\n".join(cp.text for cp in cell.paragraphs)
                if t.strip():
                    out.append(("table %d row %d col %d" % (ti, ri, ci), t))
    return out


def rhetoric_rules():
    """«수사» 규칙 하나만 형식을 넘어 공유한다 — 정본은 pptx 스킬에 있고 여기선 «빌려 쓴다».

    2026-08-20 실측이 이 경계를 정했다. audit_surface_text의 5범주를 실제 원고 429줄에 그대로
    걸어보니 meta 25건·nav 1건·provenance 4건이 **전부 정상 산문**이었다("Sensitivity analyses
    addressed three threats…"는 원고의 표준 문장이고, 상호참조와 출처 표기도 마찬가지다).
    **rhetoric만 0건**이었다.
    → 그래서 통짜 탑재는 정확도를 «떨어뜨린다». 슬라이드에서 결함인 말이 원고에서는 정상이고,
      우는 게이트는 곧 꺼져서 신호가 0이 된다. 공유할 것은 **보편적인 한 범주뿐**이다.

    이 파일의 «기본 목록 없음» 설계는 그대로다 — 이건 기본값이 아니라 `--rhetoric` opt-in이다.
    """
    import os
    for cand in (os.path.join(os.path.expanduser("~"), ".claude", "skills", "pptx-editing", "scripts"),):
        if os.path.isdir(cand):
            sys.path.insert(0, cand)
            break
    import audit_surface_text as A
    return A.DEFAULT["rhetoric"], A.caps_emphasis


def _extract_hwpx_blocks(path):
    """[(location, text), ...] for .hwpx -- 정부·기관 보고서.

    추출기를 새로 쓰지 않고 `audit_text_consistency.read_hwpx()`를 재사용한다. 그쪽이 이미
    `hwpxlib`로 표 셀의 **문단 경계를 보존**해서 읽고, 그 규칙(셀 안 여러 문단 = 줄바꿈)은
    두 도구가 같아야 한다 -- 사본을 두면 조용히 갈린다.

    Added 2026-08-20. 그 전까지 hwpx는 «표면 규율» 축에 검사가 아예 없었다 --
    [[report-content-discipline]]이 통째로 그 얘기인데도. 좌표(check × DOC)로 보면
    한 칸이 비어 있던 것이고, 형식이 하나 빠진 것을 «없다»고 말할 방법이 없었다.
    """
    import os
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    from audit_text_consistency import read_hwpx
    body, cells = read_hwpx(path)          # (본문 문단들, 표 셀들)
    out = []
    for i, t in enumerate(body, start=1):
        if t.strip():
            out.append(("paragraph %d" % i, t))
    for i, t in enumerate(cells, start=1):
        if t.strip():
            out.append(("table cell %d" % i, t))
    return out


def _extract_xlsx_blocks(path):
    """[(location, text), ...] -- 시트명과 «열 제목»만. 셀 값은 읽지 않는다.

    왜 값을 안 읽나. 이 도구가 보는 것은 «사람이 읽는 표면»이고, 표에서 그것은 시트명과
    머리행이다. 값의 정합은 파이프라인의 숫자 게이트가 본다. 값까지 넣으면 오탐이 폭발해
    도구가 소음이 되고, 소음이 된 게이트는 아무도 안 본다.

    Gap this closes (2026-09-02, 한 원고): 표의 열 이름이 «다른 양»을 가리키는 것을
    (「변화 중앙값」인데 값은 중앙값의 차) 어떤 자동 검사도 못 봤다. 원고·범례·PDF 는 검사
    대상인데 표만 빠져 있었고, 그 결함은 사람이 정독해서야 나왔다.
    """
    try:
        import openpyxl
    except ImportError:
        return [("", "")]                       # 없으면 조용히 건너뛴다 -- 다른 형식은 계속 돈다
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    out = []
    for name in wb.sheetnames:
        out.append(("sheet name", name))
        ws = wb[name]
        hdr = next(ws.iter_rows(max_row=1, values_only=True), ())
        cells = [str(c) for c in hdr if c is not None and str(c).strip()]
        if cells:
            out.append(("%s: header" % name, " | ".join(cells)))
    wb.close()
    return out or [("", "")]


def blocks_of(path):
    """[(location, text), ...] for any supported format -- 읽기와 «규칙»을 가르는 지점.

    scan_file()이 형식별로 흩어져 있던 추출 분기를 여기로 모았다. 규칙(--terms, --rhetoric)은
    이제 블록만 받으므로, 새 규칙을 붙일 때 형식 분기를 다시 쓰지 않는다.
    """
    low = path.lower()
    if low.endswith(".hwpx"):
        return _extract_hwpx_blocks(path)
    if low.endswith(".docx"):
        return _extract_docx_blocks(path)
    if low.endswith(".pptx"):
        # 덱도 «산출물»이다. --rhetoric(AI 티)은 형식을 가리지 않으므로 여기서도 돌아야 한다.
        # 이 갈래가 없으면 .pptx가 평문 갈래로 떨어져 UnicodeDecodeError를 낸다(zip이라서).
        # 정본 추출기는 pptx 스킬에 있다 -- 사본을 만들지 않는다.
        rhetoric_rules()                                    # 스킬 경로를 sys.path에 올린다
        from audit_surface_text import paragraphs
        return [("slide %d" % si, t) for si, t in paragraphs(path)]
    if low.endswith(".xlsx"):
        # 표도 «산출물»이다. 시트명과 열 제목은 독자가 읽는 표면이고, 실측상 가장 자주
        # 검사에서 빠지는 자리다(2026-09-02). ⛔ 셀 값은 읽지 않는다 -- 위 함수 머리말 참조.
        return _extract_xlsx_blocks(path)
    if low.endswith(".pdf"):
        return [("p%d" % n, t) for n, t in enumerate(_extract_pdf_text_by_page(path), start=1)]
    with open(path, encoding="utf-8") as f:
        return [("", f.read())]


def scan_file(path, terms):
    """Scan a file for `terms`. .pdf gets per-page text extraction (location = page
    number); .docx/.hwpx get per-paragraph/per-cell extraction (location = paragraph or
    table-cell label); everything else is read as UTF-8 text (location = line number).
    Returns [(location, term, snippet), ...].
    """
    hits = []
    for loc, block_text in blocks_of(path):
        for line_no, term, snippet in scan_text(block_text, terms):
            if not loc:                                    # 평문: 위치 = 줄번호
                where = line_no
            elif line_no == 1 and "\n" not in block_text:  # 한 줄짜리 블록: 라벨만
                where = loc
            else:
                where = "%s, line %d" % (loc, line_no)
            hits.append((where, term, snippet))
    return hits


def scan_rhetoric(path):
    """수사(rhetoric) 규칙을 형식과 무관하게 적용한다. [(location, term, snippet), ...]."""
    pattern, caps_emphasis = rhetoric_rules()
    rx = re.compile(pattern, re.I)
    blocks = blocks_of(path)
    hits, flat = [], []
    for loc, block_text in blocks:
        for line_no, line in enumerate(block_text.splitlines(), start=1):
            if not line.strip():
                continue
            where = line_no if not loc else ("%s, line %d" % (loc, line_no) if "\n" in block_text else loc)
            flat.append((where, line.strip()))
            m = rx.search(line)
            if m:
                hits.append((where, m.group(0).strip(), line.strip()[:100]))
    # 대문자 강조는 «문서 전체»를 봐야 판정된다 -- 같은 낱말의 소문자형이 어딘가 있으면 약어가 아니다
    for _tag, where, word, why in caps_emphasis(flat):
        hits.append((where, word, why))
    return hits


def scan_premise(path):
    """세울 필요 없는 것을 세운 자리. [(location, term, snippet), ...].

    규칙은 `audit_text_consistency.py` 의 STRAWMAN / PERSON_PREMISE 를 «가져다» 쓴다.
    복제하지 않는다 — 같은 규칙이 두 파일에 손으로 복사되면 한쪽만 고쳐져 조용히 어긋난다.

    왜 여기 있나 (2026-09-05). audit.py 는 text_consistency 를 manuscript/report/text 에만
    돌린다 — slide·poster 는 그 검사를 아예 안 받고 있었다. 그런데 이 실패는 슬라이드에서
    더 세다: 불릿은 시각 앵커라 「A가 아니라 B」를 띄우면 독자 눈에 A 가 남는다.
    이 파일은 blocks_of() 가 .pptx 를 이미 읽으므로 여기가 제자리다.

    ⚠ 「A가 아니라 B」가 늘 잘못은 아니다 — A 가 이미 무대에 있으면 정당한 대조다.
      원고에서는 «경쟁 가설»(심사자가 제기할 것)이, 수업 자료에서는 «학생이 실제로 가진
      오개념»이 그렇다. 그래서 부정당한 말이 산출물 다른 곳에도 있는지를 함께 본다.
    """
    import importlib.util
    here = Path(__file__).resolve().parent
    spec = importlib.util.spec_from_file_location("atc", here / "audit_text_consistency.py")
    atc = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(atc)

    blocks = blocks_of(path)
    whole = " ".join(t for _, t in blocks)
    hits = []
    for loc, block_text in blocks:
        for line_no, line in enumerate(block_text.splitlines(), start=1):
            for pat in atc.STRAWMAN:
                for m in re.finditer(pat, line):
                    if len(re.findall(re.escape(m.group(1)), whole)) <= 1:
                        hits.append((loc or line_no, "세운 적 없는 것을 부정",
                                     line.strip()[:80]))
            for pat, label in atc.PERSON_PREMISE:
                for _ in re.finditer(pat, line):
                    hits.append((loc or line_no, label, line.strip()[:80]))
    return hits



def coined_rules():
    """«내가 지어낸 국문 표현» — 대화에서 만든 말이 산출물로 새는 것.

    왜 이것만 형식·프로젝트를 넘어 공유되나 (2026-09-11, 한 위원회 문서):
      세션 안에서 나와 사용자는 맥락을 쌓으며 말을 만든다. 그 말은 «받는 사람에게 아무 근거가
      없다». 하루에 넷이 샜고, 그중 「한 걸음 두다」는 **한국어에 없는 결합**이었다. 연구자:
      *"'한 걸음' 정말 어색한 한국어다. 너 왜그래."* · *"좀더 공부하고 와."*
      이것은 register 문제가 아니라 «없는 말을 썼다»는 문제라 어느 국문 산출물에서든 결함이다.

    ⚠ 좁게 유지한다. 이 파일의 「기본 목록 없음」 설계를 깨지 않는 것은 opt-in 이기 때문이고,
      rhetoric 이 그랬듯 «실측으로» 자리를 얻어야 한다. 늘릴 때는 오탐을 재고 늘릴 것.
    ⛔ 「완전히·전혀·모두」 같은 절대 수량어는 넣지 않았다 — 정상 산문에 흔해 오탐이 쏟아진다.
      그건 사람이 본다(korean_prose_grafting.md §6).
    """
    return {
        "한 걸음 두": "한국어에 없는 결합. 「덧붙였다」·「연결고리를 놓았다」",
        "조건을 다는": "이 대화에서만 통하는 말. 무엇을 하는 문단인지 그대로 쓴다",
        "가리키는 한 문장": "압축이 심해 뜻이 안 온다",
        "순서를 내": "「순서를 내다」는 어색한 결합. 「순위가 달랐다」",
    }


def scan_coined(path):
    """[(location, term, snippet), ...] — 지어낸 표현."""
    hits = []
    for loc, text in blocks_of(path):
        for term, why in coined_rules().items():
            i = text.find(term)
            if i >= 0:
                hits.append((loc, "%s  → %s" % (term, why),
                             text[max(0, i - 30):i + len(term) + 30].replace("\n", " ")))
    return hits


def revision_history_rules():
    """«개정 이력»만 공유한다 — 받는 사람에게 내 편집 과정을 말하는 문장.

    2026-10-27 실측(labmed/newtopic, CCLM 투고 패키지). 보내기 직전 원고·보충·커버레터·체크리스트
    네 벌을 메타 표현 12종으로 훑었더니 걸린 26건 중 **원고 쪽은 전부 저널이 요구하는 문안**이었다
    (「entire content of this manuscript」= 저자 기여 양식, 「AI」= TRIPOD+AI·ChAMAI 지침 이름과
    AI 사용 선언). 즉 `this manuscript`·`AI` 같은 말은 register 에 따라 정상이라 **공유하면 운다**.
    실제 결함은 전부 체크리스트에 있었고 모양이 하나였다 — 「이 판은 261008 초안을 대체한다」,
    「범위가 제1저자 요청으로 바뀌었다」, 「이 항목을 전에 답하던 분석이 제외됐다」. 받는 사람에게는
    근거도 쓸모도 없고 「왜 뺐나」를 묻게 만든다.

    그래서 남기는 것은 **어느 register 에서도 결함인 「개정 이력·작업 흔적」뿐**이다. 판정이 register
    에 달린 말은 넣지 않았다 — 필요하면 호출자가 `--terms` 로 준다. 「기본 목록 없음」 설계는 그대로고
    이건 opt-in 이다. rhetoric 이 그랬듯 늘릴 때는 «오탐을 재고» 늘린다.

    이 목록의 실측(2026-10-27): 손으로 고친 «뒤»의 원고·보충·커버레터·체크리스트 네 벌에 **오탐 0**,
    고치기 «전» 체크리스트에 **4/4**(formerly · replaces the · has been re-answered ·
    was removed from the study). 늘릴 때는 이 두 수를 다시 재서 적는다.
    """
    return {
        "formerly": "전에는 ~였다 — 받는 사람은 그 전을 모른다",
        "in the previous version": "이전 판 언급",
        "in the earlier version": "이전 판 언급",
        "replaces the": "무엇을 대체한다 = 내 판본 관리",
        "at the request of": "누가 시켜서 바꿨다",
        "has been re-answered": "다시 답했다 = 작업 과정",
        "was removed from the study": "뺐다는 사실 자체를 말한다",
        "이전 판": "이전 판 언급",
        "이번 판에서": "판본 관리가 산출물로 샜다",
        "요청으로 바뀌": "누가 시켜서 바꿨다",
    }


def scan_revision_history(path):
    """[(location, term, snippet), ...] — 개정 이력이 산출물 표면에 남은 것."""
    hits = []
    for loc, text in blocks_of(path):
        low = text.lower()
        for term, why in revision_history_rules().items():
            i = low.find(term.lower())
            if i >= 0:
                hits.append((loc, "%s  → %s" % (term, why),
                             text[max(0, i - 30):i + len(term) + 30].replace("\n", " ")))
    return hits


def abstract_rules():
    """초록에만 거는 규칙 — «결과가 아닌 문장»(무엇이 상관없는지·무엇을 안 썼는지·독자에게 건네는 말·평가 부사).

    2026-11-21 실측(tetration/lowbase, JAM 투고 직전). 초록 마지막 문장이
    「The value b=e^{-e}, below which the tower no longer converges, plays no role.」였다.
    `--terms-file`(36개)과 `--rhetoric` 은 0건으로 통과시켰고, 에이전트 심사 넷과 가독성 읽기도
    지나쳤다. 연구자가 PDF 를 열자마자 짚었다. 서론에서는 같은 말이 선행 문헌과의 비교라 제 일을
    하지만, 초록은 «무엇을 증명했는가»만 적는 자리다. 그래서 본문 전체가 아니라 초록에만 건다 —
    본문에 걸면 「is not used below」 같은 정상 문장에서 운다.

    opt-in(`--abstract`)이고, 걸린 문장은 «지울 후보»다: 결과 문장으로 다시 쓸 수 있으면 다시 쓰고,
    못 쓰면 초록에서 뺀다. 늘릴 때는 아래 두 수를 다시 재서 적는다.
    실측(2026-11-21): 고치기 전 `lowbase1_paper` 초록 1/1, 고친 뒤 0. 같은 우산 폴더의 다른 수학
    원고 초록 셋(EBM 투고본·EBM2·paper1_draft)에서 오탐 0. 초록이 없는 파일(allbases_draft)은
    「초록을 찾지 못했다」로 걸린다 — 못 본 것을 통과로 세지 않는다.

    ⭐ 2026-11-21 harness-supervisor: 장르 공통으로 올렸다(연구자: 「의학논문도 해당되는 규칙 아닌가」).
    의학 원고 초록 82편(여러 프로젝트의 manuscript/·submission/ 밑 .md·.docx, 중복 제거)에서 걸린 것
    1건 — 「…; notably, the cancer-related share … rose」(한 원고). 결과 문장 속 평가 부사라 «지울 후보»로 맞다.
    그래서 audit.py 가 manuscript·reading(.docx, 초록 없으면 FAIL)과 text(.tex·.md, `--abstract-optional`)에서 자동으로 부른다.
    ⚠ 아직 안 재 본 것: 의학 초록의 「This study did not assess …」「was not measured」 꼴(목록에 없다 — 넣으면
    한계를 초록에 쓰게 하는 저널에서 울 수 있다. 넣기 전에 그 저널 초록 규정과 실측 둘 다).
    """
    why_irrelevant = "무엇이 상관없는지/안 썼는지를 말한다 — 결과가 아니다"
    why_address = "독자에게 건네는 말·평가 — 초록은 결과만"
    return {
        r"\bplays? no (role|part)\b": why_irrelevant,
        r"\b(is|are) (irrelevant|immaterial)\b": why_irrelevant,
        r"\b(is|are|was|were) not (used|needed|required|assumed)\b": why_irrelevant,
        r"\bdo(es)? not (rely on|use|enter)\b": why_irrelevant,
        r"\bwe do not (claim|attempt|consider|treat|address|discuss)\b": "하지 않은 일을 말한다",
        r"\b(note|notice|observe|recall|emphasi[sz]e|stress) that\b": why_address,
        r"\bit (should|must) be (noted|emphasi[sz]ed|stressed)\b": why_address,
        r"\b(surprisingly|interestingly|remarkably|notably|unexpectedly|curiously)\b": why_address,
        r"\bas (one might|might be|is to be) expect\w*\b": why_address,
        r"\bcontrary to (what )?(one might|common|popular|the usual)\b": why_address,
        r"\bwe (also )?(remark|comment|point out|mention) that\b": why_address,
        r"역할을 하지 않": why_irrelevant,
        r"(쓰이지|사용하지|필요하지) 않": why_irrelevant,
        r"흥미롭게도|놀랍게도|주목할": why_address,
    }


def _abstract_of(raw, suffix):
    """원문에서 초록만 꺼낸다. 못 찾으면 None(통과가 아니라 «못 봄»이다)."""
    if suffix == ".tex":
        raw = re.sub(r"(?<!\\)%.*", "", raw)                       # TeX 주석
        m = re.search(r"\\begin\{abstract\}(.*?)\\end\{abstract\}", raw, re.S)
        return m.group(1) if m else None
    if suffix == ".docx":                                            # raw = 문단 목록
        # 키워드 줄은 앞머리로, 본문 절 제목은 «문단 전체»로 끊는다 — 구조화 초록 첫 문단 「Background/Objectives. …」를
        # 절 제목으로 읽어 초록이 비던 것(2026-12-09 한 원고)
        stop = re.compile(r"^(keywords?|key words|주요어|핵심어)\b"
                          r"|^(1\.?\s*)?(introduction|background|서론)\s*[:.]?$", re.I)
        for i, (t, _st) in enumerate(raw):
            if re.fullmatch(r"(abstract|초록|국문\s?초록|요약)\s*[:.]?", t, re.I):
                out = []
                for t2, st2 in raw[i + 1:i + 40]:
                    if stop.match(t2) or st2.lower().startswith(("heading", "title")):
                        break
                    out.append(t2)
                return " ".join(out) or None
        return None
    m = re.search(r"^#{1,6}\s*(abstract|초록|요약)\b[^\n]*\n(.*?)(?=^#{1,6}\s|\Z)", raw, re.S | re.M | re.I)
    return m.group(2) if m else None


def scan_abstract(path, optional=False):
    """[(location, term, snippet), ...] — 초록의 «결과가 아닌 문장». .tex/.md/.txt/.docx 를 본다.
    optional=True(`--abstract-optional`): 초록이 없으면 조용히 넘어간다 — audit.py 가 text 장르(.md 메모·.tex)에 걸 때."""
    p = Path(path)
    suf = p.suffix.lower()
    if suf not in (".tex", ".md", ".txt", ".docx"):
        return [] if optional else [("abstract", "초록 검사는 .tex/.md/.txt/.docx 만 본다", p.name)]
    if suf == ".docx":
        import docx as _docx
        raw = [(q.text.strip(), q.style.name if q.style is not None else "") for q in _docx.Document(str(p)).paragraphs]
    else:
        raw = p.read_text(encoding="utf-8-sig", errors="replace")
    body = _abstract_of(raw, suf)
    if body is None:
        return [] if optional else [("abstract", "초록을 찾지 못했다 — 검사하지 않았다", p.name)]
    flat = re.sub(r"\s+", " ", body).strip()
    sentences = re.split(r"(?<=[.!?。])\s+(?=[A-Z가-힣\\$(])", flat)
    hits = []
    for k, sent in enumerate(sentences, 1):
        for pat, why in abstract_rules().items():
            m = re.search(pat, sent, re.I)
            if m:
                hits.append(("abstract 문장 %d" % k, "%s  → %s" % (m.group(0), why), sent[:160]))
    return hits


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("file", nargs="+",
                    help="Files or globs to scan (.tex/.md/.txt/.pdf/.docx/.hwpx/.pptx/.xlsx). "
                         "여러 개를 주면 «표면 집합»으로 한 번에 검사한다 -- 게이트가 보는 "
                         "범위를 독자가 보는 범위에 맞추기 위해서다(2026-09-02).")
    ap.add_argument("--terms", nargs="+", help="Banned phrases (space-separated, quote each)")
    ap.add_argument("--terms-file", help="One banned phrase per line")
    ap.add_argument("--rhetoric", action="store_true",
                    help="«수사» 규칙(카드 제목이 수사적 기능·화살표를 말로·문장 속 대문자 강조)도 함께 검사. "
                         "5범주 중 이것만 형식·register를 넘어 안전하다 -- rhetoric_rules() 참조")
    ap.add_argument("--revision-history", action="store_true",
                    help="«개정 이력»이 표면에 남았는지 검사(이전 판·대체·요청으로 바뀜·전에는…). "
                         "register 를 넘어 안전한 것만 담았다 -- revision_history_rules() 참조")
    ap.add_argument("--coined", action="store_true",
                    help="내가 지어낸 국문 표현 (대화용 말이 산출물로 샌 것). "
                         "국문 산출물이면 형식 무관 -- coined_rules() 참조")
    ap.add_argument("--premise", action="store_true",
                    help="«세울 필요 없는 것을 세운 자리»도 검사 — 「A가 아니라 B」에서 A 가 "
                         "산출물 다른 곳에 없거나, 읽는 사람을 규정하는 전제. scan_premise() 참조")
    ap.add_argument("--abstract", action="store_true",
                    help="초록에 «결과가 아닌 문장»이 있는지 검사(plays no role · is not used · note that · "
                         "평가 부사). 원고(.tex/.md/.docx)용 -- abstract_rules() 참조")
    ap.add_argument("--abstract-optional", action="store_true",
                    help="--abstract 와 같되 초록이 없으면 조용히 넘어간다(audit.py text 장르용)")
    args = ap.parse_args()

    terms = list(args.terms or [])
    if args.terms_file:
        with open(args.terms_file, encoding="utf-8-sig") as f:      # 메모장이 붙이는 BOM 이 첫 낱말에 섞이지 않게
            ## `#` 로 시작하는 줄은 설명이다(2026-11-05: 프로젝트 목록 파일에 «왜 이 말이 금지인가»를 적을 자리가 필요했다).
            terms += [ln.strip() for ln in f if ln.strip() and not ln.lstrip().startswith("#")]
    if (not terms and not args.rhetoric and not args.premise and not args.coined
            and not args.revision_history and not args.abstract and not args.abstract_optional):
        raise SystemExit("no --terms/--terms-file/--rhetoric/--premise/--coined given — nothing to scan for")

    # ⭐ 표면 «집합»으로 돈다. 게이트가 보는 범위를 독자가 보는 범위에 맞추려면 한 파일이
    #    아니라 그 산출물이 내보내는 표면 전부를 한 번에 봐야 한다(2026-09-02).
    import glob as _glob
    paths = []
    for pat in args.file:
        got = sorted(_glob.glob(pat))
        paths.extend(got if got else [pat])          # 글롭이 안 맞으면 그대로 둔다(없으면 아래서 걸린다)

    total, scanned = 0, []
    for path in paths:
        try:
            hits = scan_file(path, terms) if terms else []
            if args.rhetoric:
                hits += scan_rhetoric(path)
            if args.revision_history:
                hits += scan_revision_history(path)
            if args.coined:
                hits += scan_coined(path)
            if args.premise:
                hits += scan_premise(path)
            if args.abstract or args.abstract_optional:
                hits += scan_abstract(path, optional=args.abstract_optional and not args.abstract)
        except FileNotFoundError:
            print(f"  없음: {path}")
            continue
        scanned.append(path)
        if hits:
            print(f"[surface leaks] {path}")
            for loc, term, snippet in hits:
                print(f"  {loc}: '{term}' in \"{snippet}\"")
            total += len(hits)

    kinds = sorted({Path(p_).suffix.lstrip(".") or "txt" for p_ in scanned})
    print(f"--- 표면 {len(scanned)}개({', '.join(kinds)}) x {len(terms)} terms"
          f"{', rhetoric' if args.rhetoric else ''}"
          f"{', coined' if args.coined else ''}"
          f"{', revision-history' if args.revision_history else ''}"
          f"{', abstract' if (args.abstract or args.abstract_optional) else ''} -> 위반 {total}")
    if total:
        sys.exit(1)


if __name__ == "__main__":
    main()
