#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
audit.py — 산출물 하나에 «적용 가능한 감사를 전부» 돌리는 단일 진입점.

왜 있나 (2026-08-10)
  감사 도구가 세 곳에 흩어져 있다 — `agent/tools/`(랩 공용), 각 스킬의 `scripts/`(공개 배포),
  `claude-config/agents/`(감사 에이전트). 어떤 산출물에 어떤 검사가 적용되는지가 **사람 기억과
  산문 문서**에만 있었고, 그래서 실제로 잊혔다: `agent/tools/`의 감사 스크립트들은 pptx-editing
  스킬의 SKILL.md에 **단 한 번도 적혀 있지 않았다**(2026-08-10에야 추가).

  같은 날 산문 드리프트 버그도 두 개 나왔다 — README가 "§1–§10"이라는데 가이드는 12절,
  SKILL.md 워크플로에 "7단계"가 두 번. **어떤 검사가 존재하는가를 산문으로 관리하면 낡는다.**

**장르로 가른다. 확장자가 아니다 (2026-08-11 재설계)**
  초판은 확장자로 검사를 골랐는데 사용자가 바로 짚었다 — *"피피티도 포스터도 원고도 문서요약도
  보고서도 다 같은걸로 잡게되네 그럼."* 맞는 지적이고, 증거가 이미 코드 안에 있었다:
  `.pptx` 안에서 포스터만 빼내려고 `is_poster()` 특례를 넣은 것 자체가 장르가 새어나온 신호였다.

  같은 확장자, 다른 규칙의 실제 사례:
    .pptx  슬라이드(본문 16pt) vs 포스터(본문 24pt). 프로파일을 잘못 고르면 18pt 포스터가 통과한다
           — 2026-08-11까지 실제로 그렇게 돌고 있었다.
    .pptx  회의 덱은 "출처: xxx.csv"가 **바람직한** 표기지만, 학술 포스터에선 내부 잔재다.
           같은 surface 검사가 한쪽에선 오탐이 된다.
    .docx  저널 투고 원고(booktabs·세로줄 금지) vs 국문 브리프(격자·zebra가 **의도된 디자인**).
           CORE.md가 명시적으로 경고하는 지점 — 저널 표 규칙을 브리프에 적용하면 멀쩡한 관습을 망가뜨린다.
    .hwpx  정부 보고서는 논문 문법도 저널 표 규칙도 넘어오지 않는다(report-audit 에이전트 담당).

  그래서 REGISTRY는 **장르**로 키를 잡고, 확장자는 장르 추정의 힌트로만 쓴다. 추정이 애매하면
  가정한 장르를 **찍어서 보여주고** `--genre`로 뒤집을 수 있게 한다. 조용히 추측하지 않는다.

설계 원칙
  - **도구를 감추지 않는다.** 인자가 필요해 자동 실행 못 하는 검사는 «수동»으로 보고하되
    **실행할 정확한 명령줄을 같이 출력한다.**
  - **커버리지를 보이게 한다.** 돌린 것 / 건너뛴 것 / 그 이유를 전부 찍는다.
  - **장르 때문에 끈 검사는 이유를 말한다.** 조용히 빠지면 «검사했다»는 착각이 남는다.
  - **PASS/FAIL 이분법을 쓰지 않는다 — [주의]가 셋째 상태다** (2026-08-22 신설).
    여러 검사기가 문서에 「완전 자동판정이 아니라 [의심] 후보를 추려 사람이 보게 한다」고
    적어 두고 exit 0으로 끝난다(term_collision · display_items · academic_prose). 이분법이면
    그 후보가 [PASS]에 묻혀 «통과 7 · 실패 0»만 남고, 읽는 사람은 볼 것이 남았다는 사실을
    모른다. 도구의 exit code는 건드리지 않고(다른 호출자가 깨진다) **출력 줄머리의 [의심]
    마커를 세어** [주의]로 승격한다. 실패가 아니므로 종료 코드는 0이지만 «남았다»는 보인다.
  - **공개 스킬은 이 파일에 의존하지 않는다.** 의존 방향은 항상 이쪽 → 스킬이다.

사용법
  python agent/tools/audit.py FILE [FILE ...]
  python agent/tools/audit.py FILE --genre brief      # 추정이 틀렸을 때
  python agent/tools/audit.py --list                  # 장르 x 검사 전체 지도
  python agent/tools/audit.py --self-check            # 등록된 도구 실재 확인

  ⭐ 인계받은(남이 만든) 산출물을 «고칠» 때 — 원본 대비 «새로 생긴» 결함만 보려면:
     python agent/tools/audit_baseline.py 대상 --baseline 원본
     (이 파일의 검사 기계를 그대로 재사용한다. 원본에 이미 있던 결함을 매 빌드마다 FAIL 로
      띄워 내가 더한 결함이 묻히는 것을 막는다. 내용으로 키를 잡아 슬라이드 재배치에도 안 흔들린다.)

종료 코드: 실패한 검사가 하나라도 있으면 1
"""
import argparse
import os
import re
import shutil
import subprocess
import tempfile
import sys

if hasattr(sys.stdout, "buffer"):
    import io
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")

HERE = os.path.dirname(os.path.abspath(__file__))
CLAUDE = os.path.dirname(os.path.dirname(HERE))
SKILLS = os.path.join(CLAUDE, "claude-config", "skills")


def _tool(*parts):
    return os.path.join(HERE, *parts)


def _skill(name, *parts):
    return os.path.join(SKILLS, name, "scripts", *parts)


def _has_powerpoint():
    if os.name != "nt":
        return False
    try:
        import win32com.client  # noqa: F401
        return True
    except Exception:
        return False


def _deck_text(path):
    """덱의 화면+노트 글자(소문자). 원문 PDF 고르기용 — 실패하면 빈 문자열."""
    try:
        from pptx import Presentation
        prs, out = Presentation(path), []
        for s in prs.slides:
            out += [sh.text_frame.text for sh in s.shapes if sh.has_text_frame]
            if s.has_notes_slide:
                out.append(s.notes_slide.notes_text_frame.text)
        return " ".join(out).lower()
    except Exception:
        return ""


def _hangul_share(path):
    """대상 글자 중 한글의 비율(0–1). 못 읽거나 글자가 적으면 None — 그때는 언어로 거르지 않는다.
    ⭐ 2026-10-31: 국문 전용 검사(kprose·ko_terms·ko_venue·academic_prose·coined)가 영문 원고에서 아무것도 안 보고
    [PASS] 로 세어졌다(한 코호트 원고: 다섯 개). 안 본 검사는 «통과»가 아니라 «해당 없음»이다."""
    try:
        if path.lower().endswith(".pptx"):
            t = _deck_text(path)
        else:
            sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
            from audit_text_consistency import read_any as _ra
            r = _ra(path)
            t = r[0] if isinstance(r, tuple) else r
            t = " ".join(t) if isinstance(t, list) else str(t)
    except (Exception, SystemExit):   # 읽기 함수가 SystemExit 로 «형식 미지원»을 알리면 .tex 감사 전체가 여기서 죽었다(2026-11-22)
        return None
    letters = re.findall(r"[A-Za-z가-힣]", t)
    if len(letters) < 200:
        return None
    return sum(1 for c in letters if "가" <= c <= "힣") / len(letters)


def _find_paper_pdf(deck):
    """남의 논문 발표 덱의 «원문» PDF 를 고른다 → (경로, 이유) 또는 (None, 못 고른 이유).
    후보 = 덱 폴더와 그 references/·papers/ 의 PDF. 덱을 PDF 로 내보낸 사본(같은 폴더 .pptx 와 이름이 같은 것)은 뺀다.
    한 폴더에 원문이 여럿이면(발표 논문 + 고찰 근거 논문) 파일명 첫 토막(저자)을 덱이 «가장 많이» 부르는 것을 고른다.
    실측 2026-10-14 물질남용 발표1: evoy 15 · kucera 7 · myran 5 → evoy(발표 논문). 1·2위가 같으면 고르지 않는다."""
    d = os.path.dirname(os.path.abspath(deck))
    stems = {os.path.splitext(f)[0].lower() for f in os.listdir(d) if f.lower().endswith(".pptx")}
    cands = []
    for sub in ("", "references", "papers"):
        dd = os.path.join(d, sub)
        if os.path.isdir(dd):
            cands += [os.path.join(dd, f) for f in os.listdir(dd)
                      if f.lower().endswith(".pdf") and os.path.splitext(f)[0].lower() not in stems]
    if not cands:
        return None, "덱 옆에 원문 PDF 가 없다"
    if len(cands) == 1:
        return cands[0], "덱 옆 유일한 PDF"
    text = _deck_text(deck)
    scored = []
    for c in cands:
        tok = re.split(r"[_\s\-.]", os.path.basename(c).lower())[0]
        scored.append((len(re.findall(r"\b%s\b" % re.escape(tok), text)) if len(tok) >= 3 else 0, tok, c))
    scored.sort(reverse=True)
    if scored[0][0] == 0 or (len(scored) > 1 and scored[0][0] == scored[1][0]):
        return None, "원문 PDF 후보 %d개 중 덱이 부르는 저자로 하나를 못 고른다" % len(cands)
    return scored[0][2], "덱이 「%s」를 %d번 부른다(다음 %d번)" % (scored[0][1], scored[0][0], scored[1][0])


def _find_ko_corpus(target):
    """국문 «용어» 대조용 목표 저널 코퍼스(`*_ko_corpus.txt.gz`)를 위로 올라가며 찾는다.
    못 찾아도 검사는 돈다 — 교과서 코퍼스만으로도 「미등재·다른 뜻」은 보인다.
    여러 개면 앞의 셋까지 함께 넘긴다(저널 코퍼스는 겹쳐 봐도 해가 없다: 대조 폭만 넓어진다).
    만드는 법은 ko_term_corpus.py 머리말."""
    import glob as _g
    d = os.path.abspath(target if os.path.isdir(target) else os.path.dirname(target))
    for _ in range(6):
        hits = sorted(_g.glob(os.path.join(d, "**", "*_ko_corpus.txt.gz"), recursive=True))
        if hits:
            out = []
            for h in hits[:3]:
                out += ["--venue-file", h]
            return out
        nd = os.path.dirname(d)
        if nd == d:
            break
        d = nd
    return None


def _find_leak_terms(target):
    """대상에서 위로 올라가며 프로젝트가 정한 표면 누출어 파일 `surface_leak_terms.txt` 를 찾는다.
    찾으면 surface_leak 에 넘길 인자, 없으면 None. 하위 폴더는 뒤지지 않는다(옆 프로젝트 것을 줍지 않게).
    ⭐ 2026-10-15: surface_leak 는 «기본 목록 없음»이 설계라(도구 머리말) 늘 [수동]이었고, 아무도 안 돌렸다.
       목록을 프로젝트가 정해 두면 그 register 의 누출어이므로 자동으로 돌려도 설계와 어긋나지 않는다."""
    d = os.path.abspath(target if os.path.isdir(target) else os.path.dirname(target))
    for _ in range(6):
        f = os.path.join(d, "surface_leak_terms.txt")
        if os.path.isfile(f):
            return ["--terms-file", f]
        nd = os.path.dirname(d)
        if nd == d:
            break
        d = nd
    return None


def _find_style_corpus(target):
    """대상에서 위로 올라가며 `*_style_corpus.json` 을 찾는다.
    찾으면 journal_fit 에 넘길 인자, 없으면 None.
    ⛔ 「가장 가까운 것 하나」만 쓴다 — 여러 개면 프로젝트가 목표 저널을 안 정한 것이고,
       그때는 조용히 고르지 말고 [수동] 으로 떨어뜨려 사람이 정하게 한다."""
    import glob as _g
    d = os.path.abspath(target if os.path.isdir(target) else os.path.dirname(target))
    for _ in range(6):
        hits = sorted(_g.glob(os.path.join(d, "**", "*_style_corpus.json"), recursive=True))
        if len(hits) == 1:
            return ["--corpus", hits[0]]
        if len(hits) > 1:
            return None          # 모호하면 사람에게
        nd = os.path.dirname(d)
        if nd == d:
            break
        d = nd
    return None


# ---------------------------------------------------------------------------
# GENRES — 장르마다 폰트 프로파일과 «이 장르에선 끄는 검사»가 다르다.
#   off  : {검사이름: 끄는 이유}. 이유를 반드시 적는다 — 조용히 빠지면 검사한 줄 안다.
# ---------------------------------------------------------------------------
GENRES = {
    # ⭐ 덱은 «누가 보는가»와 «누구의 연구인가» 두 축으로 갈린다(2026-10-14 연구자: 「내 연구를 발표하는 거랑,
    #   남의 연구를 발표하는 덱이랑 다를텐데」). slide = 내 연구 발표(학회·경진대회 구연 — 두 원고),
    #   paper = 남의 논문을 슬라이드로 걷는 발표(수업 발표·저널클럽 — 물질남용 6주차). 숫자의 출처가 다르다:
    #   내 연구는 내 output/ 표, 남의 논문은 원문 PDF. 그 전에는 6주차 덱이 경로의 「6주차」 때문에 class(학생 배포
    #   수업 슬라이드)로 잡혀 조교 운영 문구를 찾고 있었고, 원문 대조(paper_coverage)는 수동이라 안 돌았다.
    "slide":      dict(ext=[".pptx"], profile="slide-ko", label="내 연구 발표(학회·경진대회)", off={},
                       extra={"surface_text": ["--identifiers"]}),
    "paper":      dict(ext=[".pptx"], profile="slide-ko", label="남의 논문 발표(수업 발표·저널클럽)", off={},
                       extra={"surface_text": [
                           "--extra-pattern",
                           r"원문 ?오류|원문과 (다르|불일치)|오탈자|토론 ?질문|Discussion questions?"]}),
    # 내부 회의 덱은 «출처: xxx.csv»가 오히려 바람직한 register다. 학회 덱·포스터에서
    # 같은 문자열은 내부 잔재이므로, 장르로 갈라 provenance만 끈다(검사 자체는 유지).
    "meeting":    dict(ext=[".pptx"], profile="slide-ko", label="내부 회의 덱", off={},
                       extra={"surface_text": ["--skip", "provenance"]}),
    # ⭐ 학생에게 «배포되는» 수업 슬라이드 (2026-09-09 신설). 학회 덱과 둘이 다르다.
    #   ① 내부 파일명이 정상이다 — 학생이 `sample_1500B.csv` 를 직접 쳐야 한다. 안 끄면
    #      한 덱에서 provenance 오탐 12건이 나고, 그만큼 나면 도구를 안 쓰게 된다.
    #   ② 대신 «운영 레지스터»가 샌다. 조교·교수의 말(시험 운영·채점 기제·선행 참조)이
    #      학생 화면에 남는 것이 이 장르 고유의 결함이다. 2026-09-09 한 수업 2주차 덱
    #      피드백 11건 중 4건이 그것이었고 하나는 본문에 박힌 「시험 출제 범위」였다
    #      (사용자: 「학생이 보는 것과 조교나 교수가 보는 것은 엄연히 다르다」).
    #   ⚠ 목록은 좁게 — 「검정은 3주차에 배운다」 같은 정당한 범위 표시는 잡지 않는다.
    "class":      dict(ext=[".pptx"], profile="slide-ko", label="학생 배포 수업 슬라이드",
                       off={},
                       extra={"surface_text": [
                           "--skip", "provenance",
                           "--extra-pattern",
                           "시험 ?출제 ?범위|출제 ?범위|시험에 나온다|과제에 필요한|"
                           "채점은 이 열|칸이 없다|에서 이 순서를 쓴다|에서 배울 예정|"
                           "주차 이론에서"]}),
    "poster":     dict(ext=[".pptx"], profile="poster", label="학술대회 포스터",
                       off={"render_overflow":
                            "하단 푸터 띠가 설계상 존재 — 슬라이드용 «아래 가장자리» 휴리스틱이 항상 FAIL"}),
    "manuscript": dict(ext=[".docx"], profile="doc", label="저널 투고 원고", off={}),
    # ⭐ 읽기용 통합본(totale) — 저자·공저자가 «한 창에서» 읽는 사본 (2026-09-10 신설).
    #   제출본과 «같은 소스, 다른 프로파일»이고 두 가지가 설계상 다르다:
    #   ① 출처 워크북 경로와 빌드 이력을 «일부러» 싣는다(9pt 회색) — 어느 xlsx 에서 온
    #      표인지가 이 사본의 용도다. 그래서 한글·내부경로가 정상적으로 나온다.
    #   ② 표를 워크북에서 렌더하므로 「Table 1.」 «캡션»이 없다. 본문이 Table 1–4 를
    #      인용하는데 그 라벨이 문서에 없어 display_items 가 전부 «유령»으로 신고한다.
    #   ⛔ 이 둘을 실패로 두면 totale 감사가 «항상» 실패 2로 끝난다 — 늘 뜨는 경고는
    #      읽히지 않고, 그러면 진짜 실패가 그 소음에 묻힌다.
    #   ⚠ 끄는 것은 이 둘«뿐»이다. 제출본의 결함은 대개 totale 에도 있으므로 나머지
    #      (폰트·표폭·용어충돌·문자일관성·문체·수사)는 그대로 돌린다.
    "reading":    dict(ext=[".docx"], profile="doc", label="읽기용 통합본(totale)",
                       off={"docx_surface":
                            "totale 은 출처 워크북 경로·빌드 이력을 설계상 싣는다(읽는 사본). "
                            "그 검사는 «제출본»에서 돌린다 — 거기서는 0이어야 한다",
                            "display_items":
                            "totale 은 표를 워크북에서 렌더해 「Table N.」 캡션이 없다. "
                            "본문의 Table 1–4 인용이 전부 «유령»으로 잡힌다(프로젝트 제약 28). "
                            "표시물 대조는 제출본에서 한다"}),
    # 보충자료는 «저널 원고와 같은 규율»을 받되 한 가지가 구조적으로 다르다: 자기 표를
    # 자기가 인용하지 않는다. Table S1~S8 은 «본문 원고»가 부르고, 보충이 "Table 2"라고
    # 쓰면 그건 본문 표를 가리키는 정당한 상호참조다. display_items 는 문서를 자족적인
    # 것으로 보므로 그 둘을 각각 「미인용」·「유령」으로 신고한다 — 2026-08-31 psy 에서
    # 실측: 8개 전부 본문 원고에서 인용되고 있는데 8건 전부 «NEVER CITED»로 떴다.
    # ⚠️ 끄는 것은 display_items «하나»다. 나머지(표 폭·용어 충돌·문자 일관성·폰트)는
    #    그대로 돈다 — 보충도 심사자가 읽는 지면이다.
    "supplement": dict(ext=[".docx"], profile="doc", label="저널 보충자료",
                       off={"display_items":
                            "보충의 표는 «본문 원고»가 인용한다. 자족 문서로 검사하면 전 표가 "
                            "«미인용»으로, 본문 표 참조가 «유령»으로 잡힌다. 실제 인용 여부는 "
                            "build_supplement.py 의 자기검사가 본문과 대조한다"}),
    "brief":      dict(ext=[".docx"], profile="doc", label="국문 브리프·연구요약",
                       off={"verify_tables":
                            "저널 표 검사다. 브리프는 격자·zebra가 의도된 디자인이라 규칙이 다르다"}),
    "report":     dict(ext=[".hwpx"], profile="doc", label="정부·기관 보고서", off={}),
    # ⭐ 창업 갈래(2026-09-11 신설). 연구 산출물과 실패 모드가 다르다 — 상대가 «회사 밖»이고
    #   보낸 것은 안 돌아온다. 저장소 표시(«» ⭐⛔ **굵게**)가 그대로 나가면 그게 첫인상이다.
    "outbound":   dict(ext=[".md", ".txt"], profile="doc", label="대외 문안(메일·공문·신청서)",
                       off={}),
    "text":       dict(ext=[".md", ".txt", ".tex", ".pdf"], profile="doc", label="메모·원고 소스", off={}),
    # ⭐ 초록은 «메모»가 아니다 (2026-09-05 신설). 250단어가 본문 3,500단어보다 많이 읽히고,
    #   심사의 첫 관문이며, 형제 산출물(원고·학회초록·포스터)과 숫자가 어긋나기 가장 쉬운
    #   지면이다. 그런데 확장자가 .md 라 text(메모·원고 소스)로 떨어져 «가장 약한 프로파일»을
    #   받고 있었다 — 한 학회 초록이 방어적 문장을 세 판 동안 달고 통과한 자리다.
    #   ext=[] 인 것은 확장자가 아니라 «이름»으로 갈리기 때문이다(detect_genre 참조).
    "abstract":   dict(ext=[], profile="doc", label="저널·학회 초록", off={}),
    # ⭐ 커버레터 (2026-09-08 신설). 그 전에는 .docx 기본값인 manuscript 로 떨어져
    #   «저널 논문 코퍼스»와 문체를 비교당했다 — 실측: em-dash 114.9/10k 가 「코퍼스 범위
    #   밖」으로 떴는데, 편지는 논문이 아니므로 그 비교 자체가 전제 오류다(이 파일이 이미
    #   아는 함정: 전제가 맞지 않는 대상을 검사에 넣으면 정상이 결함으로 찍히고, 그러면
    #   시끄러운 검사가 되어 아무도 안 읽는다).
    #   ⛔ 끄는 것은 «전제가 다른» 셋뿐이다. 표면·용어·문자 일관성·폰트는 그대로 돈다 —
    #      편집자가 «가장 먼저» 읽는 지면이다.
    "letter":     dict(ext=[], profile="doc", label="투고 커버레터",
                       off={"journal_fit":
                            "편지는 논문이 아니다. 저널 논문 코퍼스와 문체를 비교하면 "
                            "정상 편지가 늘 이상치로 뜬다",
                            "verify_tables":
                            "표가 없다(있으면 그것이 이상하다)",
                            "display_items":
                            "표·그림이 없다. 자족 문서로 검사하면 전 인용이 «유령»이 된다"}),
    # 산출물이 아니라 «들어오는 자료원». 다른 장르가 "내가 만든 걸 감사"한다면 이건
    # "남이 준 걸 쓰기 전에 감사"다 -- 2026-08-18 사고로 신설: 열 이름은 정확히 맞는
    # 과거력 체크리스트 31열을 «제외기준의 구조화된 소스»로 반겼는데, 전 6,260행이
    # 미입력(전부 '0')인 죽은 템플릿 열이었다. 그대로 실었으면 "전원 음성"이라는 틀린
    # 데이터가 됐다. 헤더 존재 ≠ 값 존재.
    "data":       dict(ext=[".xlsx", ".csv"], profile="doc", label="입력 자료원(엑셀·CSV)", off={}),
    # ⭐ 수업 문항·케이스 (2026-09-07 신설). 그 전에는 .docx 기본값인 manuscript 로 떨어져
    #   목표 저널·xlsx 표 검사가 매번 [수동]으로 남았고, 그래서 audit.py 가 «항상»
    #   「감사 미완료」를 찍었다 — 늘 뜨는 경고는 읽히지 않는다. 수업자료에는 목표 저널도
    #   output/tables 도 «구조적으로» 없으므로 이유와 함께 끈다.
    #   대신 이 장르에만 appraisal(근거평가 도구 규격)이 붙는다.
    "teaching":   dict(ext=[], profile="doc", label="수업 문항·케이스·모범답안",
                       off={"journal_fit":
                            "투고 원고가 아니다 — 목표 저널이 없다. 대상 독자는 학생·교수다",
                            "verify_tables":
                            "표를 xlsx 로 내는 파이프라인이 아니다(output/tables 가 없다). "
                            "수치는 verify_numbers 류가 «논문 원문»에 직접 대조한다"}),
    # ⭐ 학습 읽기가이드 (2026-09-30 신설) — 연구자가 «배우는» 쪽의 교재·논문 정리본.
    #   그 전에는 .docx 기본값인 manuscript 로 떨어져, 빌드할 때마다 원고 전제의 검사
    #   둘이 «항상» 실패했다(2026-09-29 보건의료경제학 Wk2~9 여덟 편 전부).
    #   ① new_in_conclusion — 첫 절이 「결론부」로 잡혀 원문 요약 문장이 전부 신고됐다.
    #   ② display_items — 원문 그림은 «이미지»로 싣고 캡션 번호가 없다. 본문이 다른 주차
    #      원문의 Figure 1 을 이름으로 부르면 매번 «유령»으로 잡혔다.
    #   ⛔ 늘 뜨는 실패는 안 읽힌다 — 그러면 진짜 결함(작업 표식, 표 폭, 폰트)이 묻힌다.
    #   ⚠ 끄는 것은 이 둘«뿐». 표면·문자 일관성·문체·용어는 그대로 돈다 — 9pt 로 급히
    #     읽는 문서라 표면 결함이 더 비싸다. docx_surface 는 teaching 에 없지만 여기엔 건다
    #     (⭐·⚠ 표식이 실제로 이 장르에서 샜다).
    "study":      dict(ext=[], profile="doc", label="학습 읽기가이드(교재·논문 정리)",
                       off={"new_in_conclusion":
                            "원고의 결론부 구조가 없다. 절마다 원문 요약이라 첫 절이 결론부로 "
                            "잡혀 원문 문장이 신고된다",
                            "display_items":
                            "원문 그림을 이미지로 싣고 캡션 번호가 없다. 다른 주차 원문의 "
                            "Figure 를 이름으로 부르면 «유령»으로 잡힌다"}),
}

# ---------------------------------------------------------------------------
# REGISTRY — 장르별로 «무엇을 돌리는가». 이 표가 정본이다.
# ---------------------------------------------------------------------------
REGISTRY = [
    # 불가능한 지오메트리 — PowerPoint 가 «못 여는» 파일을 COM 없이 먼저 잡는다. python-pptx·
    # XML·숫자 검사가 전부 통과한 채 PowerPoint 에서만 터지던 부류(2026-10-30 fit_picture 에 EMU 를
    # 인치로 넘긴 사고). 다른 검사보다 먼저 두어 빨리 실패한다.
    dict(genres=["slide", "meeting", "class", "paper", "poster"], name="geometry",
         path=_tool("audit_geometry.py"), auto=True,
         catches="불가능한 좌표·크기(음수 크기·슬라이드 100배 초과) — PowerPoint 가 못 여는 파일"),
    dict(genres=["slide", "meeting", "class", "paper", "poster"], name="text_fit",
         path=_skill("pptx-editing", "audit_text_fit.py"), auto=True, needs="powerpoint",
         catches="텍스트가 슬라이드 밖으로 나가거나 다른 도형 위에 얹힘 (PowerPoint 실측). "
                 "표 셀은 못 본다 -> render_overflow가 담당"),
    dict(genres=["slide", "meeting", "class", "paper", "poster"], name="surface_text",
         path=_skill("pptx-editing", "audit_surface_text.py"), auto=True,
         catches="표면에 남은 편집 해명·내비게이션·재진술·내부 파일명, Figure/Table 번호 drift. "
                 "회의 덱에선 provenance가 오탐일 수 있다(출처 표기가 바람직한 register)"),
    # ⭐ 랩미팅 3부 구성의 «논문 발표» 파트 (2026-09-15 신설). 감사 전부가 통과한 덱에서
    #   논문 요약 7장을 사용자가 먼저 봤다 — 넘침·숫자·말투 검사는 «몇 장인가»를 안 본다.
    #   detect_genre 는 .pptx 를 대개 slide 로 잡으므로 slide 에도 건다. 라벨이 없으면 no-op.
    dict(genres=["slide", "meeting"], name="journal_club",
         path=_tool("audit_journal_club.py"), auto=True,
         catches="논문 발표 파트(라벨 Journal club·The paper·저널클럽…)가 표지 캡처 한 장인가 — "
                 "논문의 설계·결과·표를 슬라이드로 옮긴 것. 논문은 원문 PDF 로 발표한다"),
    # 2026-10-13 물질남용 6주차: 결과 장을 원문 표 단위로 지어 «본문에만 있는» 사용 이유 분포(47.0/32.2/20.8%)를
    #   놓쳤다. 덱→원문 숫자 대조는 누락을 못 본다. 원문 PDF 가 있어야 돈다 — paper 장르만(내 연구 덱엔 대조할 원문이
    #   없고, 랩미팅의 논문 파트는 표지 한 장이라 해당 없다). pdf_auto: 덱 옆 PDF 중 덱이 가장 많이 부르는 저자의 것.
    dict(genres=["paper"], name="paper_coverage",
         path=_tool("audit_paper_coverage.py"), auto=False, pdf_auto=True,
         hint="<원문 논문.pdf>   (덱 다음 위치인자 — 원문 결과 절의 숫자 중 덱에 없는 문장을 후보로)",
         catches="원문 결과 절 본문에만 있고 덱(화면+노트)에 없는 결과 문장 · 「data not shown」 문장. "
                 "사용: audit_paper_coverage.py DECK.pptx PAPER.pdf"),
    # 2026-09-30 한 코호트 결과 덱: 연구자가 덱을 넘기며 거듭 잡던 관례를 «덱 파일만 보고» 판정한다.
    #   전에는 그 덱의 빌더 게이트에만 있어 다음 덱이 처음부터 다시 배웠다. 첫 판은 제목 글자크기를
    #   run 에서만 찾아 kit_mono 덱의 제목을 0 개 찾았고 «모든 검사가 빈 채로 PASS» 였다 — 고쳤다.
    dict(genres=["slide", "meeting", "class", "paper"], name="deck_conventions",
         path=_tool("audit_deck_conventions.py"), auto=True,
         catches="쪽 번호가 순서와 다름(장을 옮긴 뒤) · 두 줄로 넘친 제목 · 노트 언어 섞임 · 인용 안 한 참고문헌 · "
                 "풀이 없는 약어. 코호트 이름 같은 고유 약어는 --known 으로 넘긴다"),
    # 2026-10-15 중간고사 AI 안경 대응 덱: 「봉인 띠」가 5·6쪽 본문에 먼저 나오고 7쪽 제목에서야
    #   설명됐다. 렌더·넘침·표면·구조 검사는 다 통과했고 연구자가 넘겨 보다 흐름으로 잡았다.
    #   원고엔 flow, 포스터엔 poster_selfcontained 가 있었지만 «덱의 장 순서»를 보는 검사가 없었다.
    # 2026-11-13 Paper S 공저자 회의 덱: 「7·8·9·10·12쪽 한문장 해석좀」·「2쪽에서 왜 또 우리만 아는 차이를 보여주냐」 —
    #   기존 덱 검사 16종이 옛 판을 전부 통과시켰다. 시험: 옛 판 연구자 지적 6장 중 5장(2·7·8·9·12)을 잡고 오탐 0, 반영판은 1장(14, 불릿 종합).
    dict(genres=["slide", "meeting", "class"], name="deck_takeaway",
         path=_tool("audit_deck_takeaway.py"), auto=True,
         catches="표·그림 결과 장에 «이 장이 말하는 것» 한 문장 상자가 없음(각주·숫자 불릿만) [의심] · 표지 다음 세 장에 "
                 "지난 판과의 차이(바뀐·달라진·지난 판) [의심]. 수정·개정 설명 덱은 뒤의 것을 건너뛴다"),
    dict(genres=["slide", "meeting", "class", "paper"], name="deck_term_order",
         path=_tool("audit_deck_term_order.py"), auto=True,
         catches="제목이 다루는 용어가 그 장보다 «앞 장» 본문에 먼저 나옴(설명 전 등장). 예고·질문형 "
                 "도입일 수 있어 전부 [의심] — 장을 앞으로 옮기거나 먼저 나오는 장에서 한 줄로 풀 것 · "
                 "빈 괄호로 이름만 부른 함수(loess())·약어(REML)가 첫 등장 장과 앞 장에 풀이 없음 [의심]. "
                 "구성·목차 장은 첫 등장에서 뺀다(2026-11-13 GAM 덱: 목차 낱말 오탐 16건이 진짜 결함을 묻었다). "
                 "덱 설계 파일 「감사 허용」 절의 「- 용어: 사유」는 [허용](2026-11-27 KHP T4)"),
    # 2026-11-27 KHP T4 구연덱: 6–8판에서 화면을 고치며 노트 다섯 장이 옛 숫자를 말하게 남았다 — 모든 검사 통과.
    dict(genres=["slide", "meeting", "class", "paper"], name="deck_notes_sync",
         path=_tool("audit_deck_notes_sync.py"), auto=True,
         catches="노트의 말할 부분(「참고:」 앞)에만 있고 화면(글상자·표)에 없는 숫자 · 굵은 강조 줄의 숫자를 "
                 "노트가 말하지 않음 [의심]. 그림이 있는 장의 ①은 [참고](그림 속 숫자는 못 읽는다)"),
    # 2026-10-20 한 영문 구연덱: ppt-rules 에 「본문에 백업 0」이 있었는데 같은 날 「(backup)」을 또 넣었고,
    #   이어 화면·노트 정독에서 같은 부류 여섯이 나왔다 — 위 검사 전부가 통과시킨 것들. known-bad 4판 · known-good 1판 ·
    #   다른 연구 덱 둘로 시험했다(도구 머리말).
    dict(genres=["slide", "meeting", "class", "paper"], name="deck_meta",
         path=_tool("audit_deck_meta_v3.py"), auto=True,
         catches="본문 장 화면·노트의 「백업」 · 덱 안 위치 안내 「(slide 4)」「(backup)」 · 화면의 작업 경위·검정 횟수 변명 "
                 "(「omitted from the figure」「(…확인, 2026.10)」「2 of 8 tests」) · 노트 점수 범위가 화면에 없음 [의심] · "
                 "추정치가 다른 장에 통째로 겹치는 장 [의심]"),
    # 2026-10-14 PPT 피드백 770건 층 분류: 「설계를 알았으면 미리 했을 것」이 청중 83%·흐름 66%·목표 65% — 위 검사들이
    #   안 보는 층이다. 덱 옆 설계 파일과 덱을 대조한다. 파일이 없으면 [의심](막는 것은 빌더의 deck_design.gate()).
    dict(genres=["slide", "meeting", "class", "paper", "poster"], name="deck_design",
         path=_tool("deck_design.py"), auto=True,
         catches="덱 설계 파일(<덱>.design.md) 없음 · 필수 칸(자리·청중·목표·흐름·메시지·용어표) 비었음 · "
                 "「모르는 것」이 소개한다던 장에 없음 · 안 쓰기로 한 용어가 덱에 있음 · 그림·표 장에 메시지 없음 · 뺀 장이 돌아옴"),
    dict(genres=["poster"], name="poster_selfcontained",
         path=_tool("audit_poster_selfcontained.py"), auto=True,
         catches="캡션이 길어 안 읽히는 것(렌더 줄 수 실측) + 표 머리행이 도입하는 구성개념이 "
                 "포스터 산문에 없는 것(「저건 어디서 갑자기 튀어나온거야?」) + 그림·표가 서론 아래 있는 것 + "
                 "영국식·미국식 철자 섞임(centre/center). 포스터 전용 -- "
                 "덱은 캡션 관습이 다르고 원고는 Methods 가 본문에 따로 있어 전제가 다르다"),
    dict(genres=["slide", "meeting", "class", "paper", "poster"], name="xml_integrity", path=_tool("deck_audit.py"), auto=True,
         catches="구역·줌 링크·creationId 중복·목차↔구분장 제목 불일치·고아 media"),
    dict(genres=["slide", "meeting", "class", "paper", "poster"], name="render_overflow", path=_tool("deck_render_audit.py"),
         auto=True, needs="powerpoint",
         catches="**표 행높이 확장으로 인한 잘림.** 좌표·XML 검사가 전부 통과시키는 유형"),
    dict(genres=["slide", "meeting", "class", "paper", "poster"], name="text_occlusion",
         path=_tool("audit_text_occlusion.py"), auto=True,
         catches="**글상자가 뒤에 그려진 불투명 도형(콜아웃·패널·그림)에 가려져 숨음** — text_fit·render_overflow "
                 "사각지대. 패널 먼저·글 나중(배너+제목)은 z-순서로 걸러 안 잡는다. 2026-11-02 슬14"),
    dict(genres=["slide", "meeting", "class", "paper", "poster"], name="eq_overlap", path=_tool("audit_eq_overlap.py"),
         auto=True, needs="powerpoint",
         catches="**수식(OMML)이 그려진 뒤 선·글자에 닿음** — python-pptx 는 수식 도형을 0개로 세고 넘침 검사는 "
                 "글상자만 본다(2026-10-14 수업 덱 14쪽 근호가 구분선을 가로질렀다). 수식 있는 장만 세 번 렌더해 잰다"),
    dict(genres=["slide", "meeting", "class", "paper", "poster", "manuscript", "reading", "supplement", "brief", "teaching", "letter", "study"], name="font_sizes",
         path=_tool("audit_font_sizes.py"), auto=True, profiled=True,
         catches="글자 크기 바닥값 미만 [RUN] + 그림 축소배치로 구워진 글씨가 줄어든 것 [SCALE]"),
    # .pptx/.docx만 지원(.hwpx 아직 없음) -- report 장르는 제외.
    dict(genres=["slide", "meeting", "class", "paper", "poster", "manuscript", "reading", "supplement", "brief", "teaching", "letter", "study"], name="term_collision",
         path=_tool("audit_term_collision.py"), auto=True, no_ext=[".hwpx"],
         catches="각주(†)로 정의한 용어가 다른 곳에서 다른 뜻으로 재사용됨. 완전 자동판정이 "
                 "아니라 [의심] 후보를 추려 사람이 보게 한다 -- 놓치는 것보다 과잉표시가 낫다"),
    # python-docx로 열기 때문에 .pptx를 주면 ValueError로 죽는다 (2026-08-10 확인).
    dict(genres=["manuscript", "reading", "supplement", "brief", "teaching", "study"], name="table_widths", path=_tool("audit_table_widths_v2.py"),
         auto=True, no_ext=[".hwpx"], catches="렌더 전에 «숫자가 두 줄로 쪼개질» 표 열을 예측 · **고정 폭 표의 열 폭 합이 본문 폭을 "
                 "0.25 in 넘게 초과** [OVERFLOW = 실패] (2026-11-05 v2: 보충표 둘이 7.30·7.10 in 로 여백 밖에 나간 채 네 번 "
                 "빌드를 통과했다 — 칸마다는 넉넉해서 v1 은 「안전」을 찍었다) · 0.25 in 이하는 OVER 알림"),
    # surface_leak(사람이 짠 term 목록)·rhetoric(형태)과 축이 다르다: 이쪽은 «빌더가 걷어낸다고
    # 믿었지만 실제로는 남은 것»을 만들어진 파일에서 본다. 2026-09-07 한 원고 실측:
    # 조립기의 주석 제거 규칙이 절 파일 «둘»에만 있어 나머지 넷의 한국어 103줄이 매번 통합본에
    # 실렸고, 참고문헌 추출기는 검사 «순서» 때문에 「인용키」 줄의 앞부분을 남기고 있었다.
    # 소스만 보는 검사는 둘 다 못 본다 -- 소스에는 규칙이 «있었기» 때문이다.
    # 2026-11-05 labmed: 공저자에게 가는 답장이 80줄로 초안됐고(그날 고친 것을 «빠짐없이» 본문에), 같은 대화의 열흘 전 메일은
    # 76줄이었다. 메일 본문의 «길이»를 보는 검사가 없었다. 만들어지는 자리(dooray_mail.body_text)에도 같은 검사를 걸었다.
    dict(genres=["outbound"], name="mail_body",
         path=_tool("audit_mail_body.py"), auto=True,
         catches="나가는 메일 본문의 길이 — 40줄·4,000자 초과 [FAIL] · 18줄·1,800자 초과 [의심] · 번호 붙은 질문 3개 초과 [의심]. "
                 "빠짐없는 목록은 첨부로, 본문은 요점과 «답이 없으면 못 나가는 질문»만. 긴 메일이 맞으면 --long-ok \"사유\""),
    dict(genres=["outbound", "letter"], name="outbound_marks",
         path=_tool("audit_outbound_marks.py"), auto=True,
         catches="«문안 블록» 안에 남은 작업 표시 — 경고·이모지 기호, «», 마크다운 굵게"
                 "(붙여넣으면 별표가 그대로 보인다), 문장 속 화살표, 내부 파일 경로. "
                 "블록 «밖»(우리끼리 읽는 메모)은 일부러 보지 않는다 — 거기선 표시가 일을 한다"),
    # ⭐ 문서 속성 (2026-09-21 신설). 본문을 보는 검사는 «전부» 통과하는 자리다 — 한 원고 투고
    #   메일을 보내기 직전에 두 원고 docx 의 속성이 creator="python-docx" · description="generated by
    #   python-docx" 인 것이 드러났다. python-pptx 기본값은 lastModifiedBy="Steve Canny" 다(selftest 실측).
    #   심사용(파일명에 blind·심사용) 파일은 사람 이름이 «하나라도» 있으면 결함 — 빌더가 비워도 사람이
    #   열어 저장하면 계정명이 다시 박히므로 «보내기 직전»에 돌아야 한다. 지원 밖 확장자는 건너뛰므로
    #   나가는 장르 전부에 건다("data" 는 남이 준 파일이라 뺀다).
    dict(genres=["slide", "meeting", "class", "paper", "poster", "manuscript", "reading", "supplement", "brief",
                 "report", "abstract", "letter", "teaching", "study"], name="doc_properties",
         path=_tool("audit_doc_properties.py"), auto=True,
         catches="문서 속성(작성자·마지막 저장자·설명)에 남은 라이브러리 기본값(python-docx·Steve Canny·"
                 "openpyxl)·AI/도구 이름, 그리고 심사용 파일의 사람 이름. docx·pptx·xlsx·hwpx"),
    # ⭐ 종이 크기 (2026-10-26 신설). Letter 산출물이 세 번 «종이로 뽑아 보고서야» 드러났다 — docx 빌더 둘(09-03·09-10)과
    #   R Markdown PDF(10-26). 매번 그 빌더만 고쳤고 다음은 다른 빌더에서 났다. 결과물을 본다. pptx 는 지원 밖이라 건너뛴다.
    dict(genres=["manuscript", "reading", "supplement", "brief", "report", "abstract", "letter", "teaching",
                 "study", "text", "outbound"], name="paper_size",
         path=_tool("audit_paper_size.py"), auto=True,
         catches="US Letter·Legal 종이(PDF 쪽·docx/hwpx 섹션) · PDF 를 내는 .Rmd/.qmd/.tex 에 A4 지정이 없음. "
                 "Letter 가 요구된 곳은 그 폴더에 LETTER_OK.txt(이유 한 줄)"),
    dict(genres=["manuscript", "reading", "supplement", "brief", "abstract", "letter", "study"], name="docx_surface",
         path=_tool("audit_docx_surface.py"), auto=True,
         hint="검토용 totale 은 작업 주석을 «일부러» 남긴다 → --reading-copy",
         catches="만들어진 .docx 의 «글자 노드»에 남은 한글·작업 표시 문자(⚠⛔«»)·내부 경로·"
                 "안 채운 대괄호. 한글은 국문 산출물이면 «자동으로» 건너뛴다"),
    # 2026-10-28 신설 (코호트 원고): R 열 이름 X_R/Y_R 가 본문 35곳·표 행·그림 축에 실렸고 전 검사가 통과했다
    # (약어 검사는 «정의됨»만 본다). 인쇄본에서 연구자가 발견 — 「코딩변수명이 원고에 많다」. 그림 글자는 --scripts 로.
    dict(genres=["manuscript", "reading", "supplement", "brief", "abstract", "poster"], name="code_tokens",
         path=_tool("audit_code_tokens.py"), auto=True, no_ext=[".hwpx"],
         hint="그림 패널 글자는 PNG 라 못 본다 → `--scripts R/<그림 스크립트>` 로 라벨 문자열을 함께 본다",
         catches="표 셀·그림 라벨의 snake_case 변수명·코드 연산자(>= <= != ==) [FAIL] · 본문의 변수명 [의심] — 함수 호출형·참고문헌·URL·메일·DOI·파일명은 뺀다. 그림 스크립트는 원고의 그림 파일 이름으로 찾는다"),
    # 2026-10-28 신설 (코호트 원고): 「표와 그림의 footnote에 명확한 메타발언이 보여」(10-27, 전 검사 통과 뒤 인쇄본에서) →
    # 손으로 한 번 고치고 넘어갔다가 「주석을 똑바로 보는 하네스는 왜 적용 안 하냐」. 덱에는 deck_meta 가 있었고 원고엔 없었다.
    # 실측: 지적받은 판(1819) 11건(FAIL 3) → 고친 판 0 · 22개 프로젝트 최신 원고 FAIL 0(«pre-specified» 는 참일 수 있어 의심).
    dict(genres=["manuscript", "reading", "supplement", "poster"], name="caption_meta",
         path=_tool("audit_caption_meta.py"), auto=True, no_ext=[".hwpx"],
         catches="표 각주·그림 범례(본문+보충)의 메타 발언 — 문서 자체를 가리키는 말(「here and in Figure」「축이 Figure X 와 같다」"
                 "「given in its heading」) [FAIL] · 확인 못 할 설계 주장(「pre-specified」「a priori」)·결과 서술·해명/변론"
                 "(「because」「equivalent logic」「rather than」) [의심]"),
    # 2026-10-29 신설 (코호트 원고): 두 결과(곡선 모양·보철 회복) 중 회복이 고찰 첫 문단에서 빠진 채 초록 해석·결론은 회복을
    # 앞세웠다 — 「restoration도 강조하는데 초록이 뭔가 이상해」. 문장은 다 맞고 «어디에 없는가»가 틀렸다.
    # 결과는 연구가 정한 것이라 프로젝트 MAIN_FINDINGS.txt 로 선언받는다(없으면 [의심] 한 줄로 선언을 요청).
    dict(genres=["manuscript", "reading", "supplement"], name="emphasis_sync",
         path=_tool("audit_emphasis_sync.py"), auto=True, no_ext=[".hwpx"],
         catches="선언한 주된 결과(MAIN_FINDINGS.txt)가 초록 결과·해석·RiC added value·고찰 첫 문단·결론에 다 있는가 [FAIL] · "
                 "초록 배경·연구 공백·서론 목적·함의·커버레터 [의심] · 제목 [참고]"),
    # 2026-10-30 신설 (코호트 원고): 좁은 수리를 하다 지도교수가 읽은 문장의 «틀»을 바꿔 놓고, 블라인드 검토가 그 문장을 두 번
    # 짚었는데도 「5차 감사가 넣은 문장」이라고 보고했다 — 프로젝트에 «사람이 어디까지 읽었는가»가 적혀 있지 않았다.
    # 같은 날 수리 중에 새 결함 다섯 개를 더 만들었다. 품질이 아니라 «추적 가능성»을 본다.
    dict(genres=["manuscript", "supplement", "report"], name="reviewed_drift",
         path=_tool("audit_reviewed_drift.py"), auto=True, no_ext=[".hwpx"],
         catches="사람이 마지막으로 읽은 빌드(REVIEWED_BASELINE.txt) 이후의 표현 변경이 장부"
                 "(calibration/changes_since_<기준판>.md)에 이유와 함께 적혀 있는가 — 설명 없는 변경 [FAIL] · 선언이 없으면 "
                 "[의심]. 숫자·표번호만 바뀐 문장과 표 셀은 범위 밖(verify_tables·stale_numbers 몫)"),
    # 2026-11-12 코호트 원고: 「각주 158–390자」가 프로젝트 CLAUDE.md 에 석 달 적혀 있었지만 아무도 재지 않아, 감사 라운드마다
    #   구절이 붙어 인쇄본 각주가 203–986자가 됐다(연구자가 종이로 찾음). 시험: jcp39 경고 10건 = 연구자 판정 「맞는거같은데?」,
    #   다른 원고 둘 0건. 반례: 심사자가 넣으라고 해서 길어진 각주 — 그래서 [의심]이지 FAIL 이 아니다.
    #   형제 대비 튀는 각주는 display_items 가 이미 보므로 여기서는 «읽은 판 대비 성장»만(--growth-only).
    dict(genres=["manuscript", "supplement"], name="note_growth",
         path=_tool("audit_note_length.py"), auto=True, args=["--growth-only"], no_ext=[".hwpx", ".md", ".txt", ".tex", ".pdf"],
         catches="표 각주·그림 범례가 사람이 마지막으로 읽은 판(REVIEWED_BASELINE.txt)보다 40자 이상 길어짐 [의심]. "
                 "기준판이 없으면 말만 하고 지나간다. 보충 표 번호가 바뀌면 다른 표끼리 비교될 수 있다"),
    # ⭐ 2026-10-30 코호트 원고: 저널 제한(초록 250 · 본문 3,500)을 읽는 검사가 «하나도» 없어 하루에 초록이 세 번
    #   넘쳤고 그때마다 사람이 손으로 셌다. 반대 방향 사고도 같은 공백에서 나왔다 — 안내문의 250 과 게재본
    #   중앙값 411 이 프로젝트 파일에 나란히 적혀 있었는데 다섯 세션이 «어려운 쪽»만 썼다. 그래서 이 검사는
    #   제한과 «게재본이 실제로 인쇄하는 분량»을 함께 찍는다.
    # ⭐ 2026-11-05 labmed: 본문 숫자 게이트는 「그 숫자가 산출 표 어딘가에 있는가」만 봤다. Discussion 의 0.65(원값 0.6446 —
    #   0.645 를 한 번 더 반올림)가 다른 칸에 있어 매 빌드 통과했고 독립 정독도 지나쳤다. 주장마다 «칸 하나»에서 기대 문자열을
    #   계산해 «그 문장 안에서» 찾으니 133개 중 1개가 나왔다. 주장 목록은 연구가 적는 것이라 프로젝트의 sentence_claims.py 로
    #   선언받는다(없으면 [의심] 한 줄로 선언을 요청 — MAIN_FINDINGS.txt 와 같은 방식).
    dict(genres=["manuscript"], name="sentence_ledger",
         path=_tool("sentence_ledger.py"), auto=True, args=["--project"], no_ext=[".hwpx", ".md", ".txt", ".tex", ".pdf"],
         catches="본문 숫자를 «그 문장 안에서» 원자료 칸 하나와 대조 — 어긋남·닻이 문장을 못 찾음(문장을 고쳤다) [FAIL] · "
                 "프로젝트에 sentence_claims.py 가 없으면 [의심] (숫자가 표 어딘가에 있는지만 보는 검사는 두 번 반올림한 값을 통과시킨다)"),
    dict(genres=["manuscript", "reading", "supplement", "abstract", "letter"], name="word_caps",
         path=_tool("audit_word_caps.py"), auto=True, no_ext=[".hwpx"],
         catches="목표 저널의 투고 제한(초록·본문·참고문헌·표시물 수) 대비 실측 — 초과 [FAIL] · 구조화 초록의 두 셈법이 "
                 "제한을 가로지름 [의심] · 여유 1% 이하 「더하기는 교환이다」 [참고] · 게재본 분포를 선언에 안 적음 [참고]. "
                 "제한은 원고 폴더 SUBMISSION_LIMITS.txt 에 «안내문에서 읽은 것만»"),
    dict(genres=["manuscript", "reading", "supplement", "brief", "report", "text", "abstract", "teaching", "letter", "study"], name="text_consistency",
         path=_tool("audit_text_consistency_v3.py"), auto=True,
         catches="괄호 미종결·참고문헌 결번/미인용·단위/대시/p값/콤마 표기 혼용"),
    # ⭐ 2026-10-10 연구자(인과추론 원고, 초록·서론만 읽고): 「약어를 제대로 다뤘나? OHRQoL이 뒤에도
    #   나오는지와, 조사 약어가 Introduction에 설명없이 나오는데? … 이런건 내가 말하기 전에 체크하면 좋겠는데
    #   … 약어 같은 것은 학술적 문법이라고.」 그 원고는 숫자·참고문헌·철자 검사를 전부 통과한 상태였다.
    #   덱에는 deck_conventions 의 abbrev 가 있었지만 원고 장르에는 없었다. 텍스트만 읽어 1초가 안 걸린다.
    dict(genres=["manuscript", "reading", "supplement", "abstract", "letter"], name="abbreviations",
         path=_tool("audit_abbreviations_v4.py"), auto=True, no_ext=[".hwpx"],
         catches="초록·본문 각각 첫 등장에 풀이 없는 약어 · 정의보다 먼저 쓰임 · 정의하고 다시 안 쓴 약어 [결함]; "
                 "1회만 쓰는 약어 · 두 번 풀이 · 표 안 약어가 그 표 각주에 없음 [의심]. 코호트 이름도 풀어야 "
                 "하므로 예외는 --known 또는 원고 폴더 known_abbrev.txt 로만"),
    # 2026-10-16 인과추론 원고: 「number of chronic diseases (0-6)」의 여섯 질환 이름이 본문에도 보충 변수표에도 없었다
    #   (변수표가 코드 letters[1:6] 에서 유도돼 코드북 라벨이 옮겨진 적이 없다). 지도교수 4회차에 잡힘 — 숫자·약어·
    #   참고문헌 검사는 축이 달라 못 본다. 같은 원고의 7개 사회활동·13개 통증 부위도 같은 상태였다.
    #   본문+보충을 함께 주면 «한 곳»에만 있어도 통과한다(totale 은 둘 다 담는다).
    # 2026-10-16 인과추론 원고: 고찰 한 문단에 같은 사실이 두 문장으로, 보충 S3 가 고찰 문장을 거의 그대로 — 라운드마다 문장을
    #   «덧붙이며» 생긴다. 연구자 「앞으로 다시는 재발하지 않게」. 낱말·어구 겹침만 본다(뜻만 같은 중복은 사람 몫).
    #   totale 은 보충을 이미 담으므로 한 파일로 충분하다. 7편 측정: 같은 문단 결함은 실사고 1건만, 평행 구문은 [의심].
    dict(genres=["manuscript", "reading", "supplement", "brief"], name="repeated_statements",
         path=_tool("audit_repeated_statements_v2.py"), auto=True, no_ext=[".hwpx", ".pptx"],
         catches="같은 문단에서 같은 사실을 두 문장으로(짧은 쪽 60% 이상·어구 3개 이상 겹침) [결함]; 다른 문단·본문↔보충에서 "
                 "거의 같은 문장 · 같은 문단의 평행 구문 [의심]. 제목·초록·요약상자·Methods↔Results·캡션은 정당한 반복이라 제외"),
    # 2026-12-03 labmed EDTA: 1저자가 수치는 그대로 두고 문장을 거의 다 고쳐 썼다 — 숫자 검사가 다 통과시킨 문장·구조 결함.
    #   규칙 정본 = feedback/manuscript_sentence_structure.md. 우리 판 결함 3 → 1저자 판 0, 다른 원고 9편 0(도구 머리말).
    dict(genres=["manuscript", "reading"], name="sentence_structure",
         path=_tool("audit_sentence_structure.py"), auto=True, no_ext=[".hwpx", ".pptx"],
         catches="유의하지 않은 차이를 방향으로(「more … but not significant」) · 결론에 수치 · 진단정확도인데 「reference standard」 없음 [결함]; "
                 "눈가림 문장·선정 기준·Methods 첫 문단 Figure 1·유의수준/다중비교 미기재·대명사 주어·50단어 초과 문장·한계 200단어 초과 [의심]"),
    dict(genres=["manuscript", "reading", "supplement", "brief"], name="covariate_definitions",
         path=_tool("audit_covariate_definitions.py"), auto=True, no_ext=[".hwpx", ".pptx"],
         catches="「N개를 센」 공변량(number of X (0-N) · count of N Y · X count)의 구성요소가 원고 어디에도 이름으로 "
                 "열거되지 않음 — N<=9 [결함], N>=10 [의심](도구·출처 인용으로 갈음했을 수 있다). 도구의 문항 수는 대상 아님"),
    # text_consistency와 축이 다르다: 저쪽은 «참고문헌» 번호, 이쪽은 «표·그림» 번호다.
    # 2026-08-20 한 원고에서: 보충 표를 더하며 손으로 순서를 확인했더니 원래 있던 Table S1/S2가
    # 첫 인용 순서와 반대였고, 고친 판을 이 검사로 돌리니 Figure 1/2도 같은 상태였다 --
    # 사람이 물어봐 줘야만 드러나던 축이다.
    dict(genres=["manuscript", "reading", "supplement", "brief", "teaching", "letter", "study"], name="display_items",
         path=_tool("audit_display_items_v2.py"), auto=True,
         catches="표·그림 번호가 «본문 첫 인용 순서»와 어긋남 · 인용되지 않은 고아 표시물 · "
                 "표시물이 없는 유령 인용 · 결번. 각주가 그 문서의 형제들보다 튀는 것은 [의심]"),
    # 2026-12-12 한 사망 코호트 원고의 피드백 쌍: display_items 는 «원고 전체» 순서만 봐서, 연구자가 종이에서 짚은
    #   «절 안» 순서·연이은 문장의 같은 표·고찰 두 곳의 같은 표·「To limit reverse causation」을 못 봤다.
    #   지적받은 판 소스에서 5건, 고친 판 소스에서 0건으로 시험했다.
    dict(genres=["manuscript"], name="citation_rhythm",
         path=_tool("audit_citation_rhythm.py"), auto=True, no_ext=[".hwpx", ".pptx", ".pdf", ".tex"],
         catches="연이은 두 문장의 같은 표 인용 · 고찰 다른 문단의 같은 표 · 결과 절 안의 첫 인용 순서 · "
                 "목적절의 성취 동사(To limit/rule out …) [의심] · 가정 검정 결과 문장 없음 · 보고지침 선언문 [참고]"),
    # ⛔ 2026-10-09 연구실 규칙: 사람이 피드백하기 직전·투고 직전에는 참고문헌 «원문»이 프로젝트에 있어야
    #   한다. 2-pass 장부가 EXISTS+CONTENT_OK 인 문헌의 «인쇄된 제목»이 존재하지 않는 제목이었다(T4 Fukuma).
    #   네트워크(Crossref·PubMed)를 쓰지만 references/_registry_cache.json 에 캐시한다.
    # 2026-10-15 tetration: 세션이 저자명을 user_profile 과 다르게 추측해 \author 에 넣었다. 확정형은 user_profile 에서 읽는다.
    #   .tex 는 text 장르로 떨어지므로 text 에도 걸고, 메모(.md·.txt·.pdf)는 확장자로 뺀다.
    dict(genres=["manuscript", "reading", "abstract", "letter", "text"], name="author_name",
         path=_tool("audit_author_name.py"), auto=True, no_ext=[".hwpx", ".md", ".txt", ".pdf"],
         catches="원고 머리(.tex \\author · .docx 초록 앞)의 연구자 이름이 user_profile 확정형의 «변형»"
                 "(순서 뒤바뀜·국문 뒤집힘) — 연구자 이름이 없으면 판단하지 않는다"),
    dict(genres=["manuscript", "supplement", "abstract"], name="reference_fulltext",
         path=_tool("audit_reference_fulltext_v6.py"), auto=True,
         catches="참고문헌 목록 «그대로»(제목·저자 전원·연도)를 Crossref/PubMed 등록값과 대조 + 각 문헌의 원문(PDF·전문)이 "
                 "references/ 에 있는가(PDF 1~2쪽의 DOI·제목으로 판정). 하나라도 없으면 실패 — 받는 법은 download-refs"),
    # auto=False로 «등록만» 해 둔다 — 목표 저널을 알아야 돌기 때문이다. 그게 요점이다:
    # 이렇게 두면 원고를 감사할 때마다 "목표 저널이 필요해서 안 돌았다"가 «인쇄»된다.
    # 2026-08-20 한 원고에서: 목표 저널이 미정인 채로 원고를 계속 고쳤고, 처음 재봤을 때
    # 세미콜론 145/10k(그 저널 27편의 «최대»가 80)에 1인칭 we는 Q1 미만이었다.
    # 안 정한 것이 조용하면 안 맞춘 것도 조용하다.
    # ⭐ 2026-09-08 — auto=False 의 «원래 이유»(목표 저널을 알아야 돌기 때문)는 그대로 두되,
    #   `--corpus` 캐시가 프로젝트에 있으면 «자동으로» 돈다(corpus_auto). 캐시가 저널명을
    #   품고 있고 네트워크를 쓰지 않기 때문이다(0.13초).
    #   ⛔ 이 구멍이 실제로 열려 있었다: 목표 저널이 정해져 있고 검사도 «돌렸는데», 결과가
    #      세션과 함께 사라져 투고를 결정하는 화면에 없었다. [수동] 표시는 「안 돌렸다」만
    #      말해 주고 「돌렸고 이런 잔여가 있다」는 남기지 못한다.
    #      → 캐시를 만드는 법: journal_fit.py --journal "..." --draft X --save-corpus \
    #                          references/<journal>_style_corpus.json
    dict(genres=["manuscript", "reading", "abstract", "teaching", "letter"], name="journal_fit", path=_tool("journal_fit_v2.py"), auto=False, no_ext=[".hwpx"],
         corpus_auto=True,
         hint='--journal "<목표 저널 NLM 약칭>"   (또는 --query "<PubMed 검색식>" 로 교신저자 논문 묶음 — v2. 프로젝트 CLAUDE.md에 목표 저널을 박아둘 것)',
         catches="**목표 저널 실물 대비 «형태»와 «문체»** — 섹션별 분량 배분, 문장 길이, "
                 "1인칭 비율, 세미콜론·대시 빈도. 분량 제한이 없어도 돌린다(압축 도구가 "
                 "아니라 «그 저널 수준인가»의 측정기다). 용어는 esearch 빈도로 따로 확인"),
    # 암호 걸린 워크북은 --password가 필요해 auto=False. 암호가 없으면 그냥 돌아간다.
    # 인코딩은 «파일 하나»가 아니라 폴더 전체를 봐야 방향(소스=BOM 금지 / 산출물=BOM 필수)이
    # 드러나므로 auto=False. 대상에 파일을 주면 그 파일만, 폴더를 주면 트리 전체를 본다.
    # 「진실」이 무엇인지는 사람이 정해야 한다(--truth) -> auto=False.
    dict(genres=["slide", "meeting", "class", "paper", "poster", "manuscript", "reading", "supplement", "brief", "text", "report", "letter"],
         name="stale_numbers", path=_tool("audit_stale_numbers.py"), auto=False,
         hint="--truth <실행로그·산출물>   (대상 파일이 «먼저» 오는 위치인자다 — 사이에 `--` 를 넣으면 argparse 가 거부한다)",
         catches="**박아둔 숫자가 낡았는가.** 자료를 다시 만들면 표는 재계산되지만 «그 표를 "
                 "설명하는 문장»은 손으로 쓴 상수라 조용히 거짓이 된다(`최대 VIF = 1.09 "
                 "(<= 1.08)` 처럼 같은 줄에서 자기모순). 판정이 아니라 «후보»다 — 반올림 "
                 "차이·내장자료가 함께 걸린다"),
    # stale_numbers 의 «문장판». 숫자는 출처 대조를 강제하면서 인용문은 손으로 믿고
    # 있었다 -- 2026-09-10 하루에 두 번 걸렸다(낱말 중간 절단 `효율적일`→`효율적`,
    # 어미만 바꾼 의역 `꼽힌 점은…`→`꼽혔다`). 후자는 부분문자열 검사로도 안 잡힌다.
    # 출처가 무엇인지는 사람만 아므로(--source) auto=False -- 그래서 인용이 있는 문서를
    # 감사할 때마다 「출처를 안 줘서 안 돌았다」가 인쇄된다. 그게 요점이다.
    dict(genres=["manuscript", "reading", "supplement", "brief", "report", "text", "abstract",
                 "teaching", "letter", "slide", "meeting", "class", "paper", "poster", "study"],
         name="quote_fidelity", path=_tool("audit_quote_fidelity.py"), auto=False,
         hint='--source <원고·보고서·표 등 따온 곳>',
         catches="**따옴표 안이 출처에 글자 그대로 있는가.** 낱말 중간에서 자른 것[경계]과 "
                 "어미·조사만 바꿔 놓고 따옴표를 씌운 것[의역]을 가른다. 못 찾은 것은 "
                 "[의심]으로만 -- 한국어 따옴표는 강조·용어 도입에도 쓰여 실패로 셀 수 없다"),
    # ⭐⭐ 값이 맞아도 «값들 사이의 관계»는 틀릴 수 있다 (2026-09-11, 한 위원회 발표덱).
    #   한 덱에서 최상급이 «네 번» 거짓이었다 — 「갈린 유일한 지점」(짝 문항 8개 중 여럿),
    #   「온도차가 가장 큰」(셋째), 「가장 높게 지지한」(2위), 「가장 짧다」(네 항목 동률).
    #   값은 전부 원본 표에서 왔고 **이 표의 검사 일곱 개가 전부 통과했다.** 그 축에 눈이 없었다.
    #   참·거짓은 원본을 아는 사람만 판정할 수 있으므로 auto=False — 그래서 이런 문장이
    #   있는 산출물을 감사할 때마다 「안 돌았다」가 인쇄된다. 그게 요점이다.
    dict(genres=["slide", "meeting", "class", "paper", "poster", "manuscript", "reading", "supplement",
                 "brief", "report", "text", "abstract", "teaching", "letter", "study"],
         name="absolute_claims", path=_tool("audit_absolute_claims.py"), auto=False,
         hint="<이 파일>   (인자 없음 — 그냥 돌린다)",
         catches="**「가장·유일·전부·1위·없었다」를 세어 보고 썼는가.** 값 대조는 «있는 값»만 "
                 "보고 조판 검사는 글자만 본다 — 순위·동률·유일성은 둘 다 못 본다. 판정이 "
                 "아니라 «목록»이고, 센 결과는 프로젝트 검증 스크립트에 assert 로 박는다"),
    # ⭐ 남의 국문 문서에 «이어 붙인» 부분이 그 문서와 맞는가 (2026-09-11).
    #   기존 산문 검사기(academic_prose·register·text_consistency)는 문서를 «혼자» 본다.
    #   이 축은 관계를 본다 — 원본을 줘야 하므로 auto=False. 그래서 원고를 감사할 때마다
    #   「원본을 안 줘서 안 돌았다」가 인쇄된다.
    dict(genres=["manuscript", "reading", "supplement", "brief", "report", "text", "teaching",
                 "letter", "study"], name="graft_fit", path=_tool("docx_diff.py"), auto=False,
         hint="<원본.docx> <이 파일>   (축 5 가 그것이다. 축 1~4 는 덤)",
         catches="**이어 붙인 문단이 host 의 습관과 맞는가** — 접속어를 그 문서가 쓰지 않는 "
                 "자리에 썼는가, 그 절의 문단 길이 분포를 벗어났는가. 화제가 겉도는지는 "
                 "기계가 못 본다(어휘 겹침을 시험했으나 좋은 판에 켜지고 나쁜 판에 꺼졌다)"),
    dict(genres=["data", "text", "letter"], name="encoding", path=_tool("audit_encoding.py"), auto=False,
         hint="--data-ext .csv,.txt   (폴더를 주면 트리 전체)",
         catches="**BOM 방향 위반 3종.** ① .R/.py 소스에 BOM(Rscript가 즉사) ② 한글 있는 "
                 "산출 csv/txt에 BOM 없음(Excel이 CP949로 읽어 깨짐) ③ 읽기인데 bare "
                 "utf-8(BOM을 못 벗겨 \ufeff가 본문에 섞임). 한쪽을 고치면 다른 쪽이 "
                 "깨지므로 셋을 «함께» 본다"),
    dict(genres=["data"], name="column_profile", path=_tool("profile_columns.py"), auto=True,
         hint="--only-suspect  (암호 걸린 xlsx면 --password ... 추가)",
         catches="**죽은 열·상수 열·희소 열.** 헤더는 멀쩡한데 값이 없거나 전부 같은 값인 "
                 "컬럼 -- 그대로 분석에 실으면 «전원 음성» 같은 틀린 데이터가 된다. "
                 "새 자료원을 파이프라인에 붙이기 «전에» 돌릴 것"),
    # brief에도 등록해 두고 GENRES["brief"].off에서 «이유와 함께» 끈다. 목록에서 빼버리면
    # "브리프엔 왜 이 검사가 없나"에 답이 남지 않는다 — 보이는 제외가 조용한 누락보다 낫다.
    dict(genres=["manuscript", "reading", "supplement", "brief", "teaching", "letter"], name="verify_tables", path=_tool("verify_tables.py"), auto=False,
         hint="--xlsx-dir output/tables",
         catches="렌더한 원고의 표를 «독자가 보는 대로» 검사 + 본문 추정치↔표 불일치 + 원본 xlsx 숫자가 얼마나 "
                 "실렸는지(보고만 — FAIL 은 --strict-sources. --xlsx-dir 에는 원고 표가 된 워크북만)"),
    dict(genres=["report"], name="hwpx_verify", path=_skill("hwpx-editing", "verify.py"), auto=True,
         catches="hwpx 구조 무결성 (미주 중첩 등 한글로 열어야만 드러나는 부류 포함)"),
    # needs="hancom": 렌더 기준이라 한글 COM이 필요하다. 표시가 없으면 --fast가 이걸 훅에서
    # 돌리려 들고, 훅이 한글을 띄우면 느려서 결국 가드를 끄게 된다(hwpx_guard가 audit_layout을
    # 제외한 이유와 같다).
    dict(genres=["report"], name="hwpx_layout", path=_skill("hwpx-editing", "audit_layout.py"),
         auto=True, needs="hancom",
         catches="렌더 기준 레이아웃 — 넘침·강제개행·빈 페이지"),
    dict(genres=["report"], name="hwpx_typography", path=_skill("hwpx-editing", "audit_typography.py"),
         auto=False, hint="--expect-face 휴먼명조 --expect-body-pt 10",
         catches="본문 글꼴·크기가 기관 서식과 어긋남 (기대값을 알아야 검사 가능)"),
    dict(genres=["report"], name="hwpx_crossref", path=_skill("hwpx-editing", "crossref_check.py"),
         auto=True, catches="미주·재인용 번호 대응"),
    # ⭐ 2026-11-05 국문 원고 — «나가는 형식»의 조판. docx 의 keep_with_next 를 한글이 버려 Table 2 가 한 행만
    #   남기고 갈라졌는데 글자 검사 전부가 통과였다. 셋 다 needs="render" 라 훅(--fast)에서는 안 돌고 전체 감사에서 돈다.
    #   render_evidence 는 «봤는가»를 강제하지 못한다 — 산출물보다 새 «전 쪽 모음 PNG»가 있는가만 본다(그 파일 머리말).
    dict(genres=["manuscript", "reading", "supplement", "brief", "report", "letter", "abstract"], name="page_layout",
         path=_tool("audit_page_layout.py"), auto=True, needs="render",
         catches="**렌더 기준 쪽 조판** — 고아 제목·빈 쪽·**표 갈림(캡션·머리글·한 행만 앞 쪽)**·그림 캡션 고아 [FAIL] · "
                 "큰 하단 여백·긴 표 분할 [후보]. .hwp/.hwpx 는 한글로, .docx 는 Word 로 렌더해서 본다"),
    dict(genres=["manuscript", "reading", "supplement", "brief", "report", "letter", "abstract"], name="render_evidence",
         path=_tool("audit_render_evidence.py"), auto=True, needs="render",
         catches="**«눈 확인»의 증거** — 산출물(또는 같은 stem 의 .pdf/.hwp)보다 새로 만든 전 쪽 모음 "
                 "`<stem>_sheet.png`(render_sheet.py)이 옆에 있는가. 없거나 낡았으면 [FAIL] — 만들고 «열어서» 본다"),
    # ⭐ 2026-11-05 국문 원고 — 파일마다 보는 검사가 전부 통과해도 «묶음»이 어긋날 수 있다. 같은 날 두 번:
    #   PDF 를 Acrobat 이 잡고 있어 .hwp 만 새 판이 됐고, 한글 자동화가 멈춰 넷 중 둘만 새 판이 됐다. 빌더가 남긴 장부
    #   (_build_set.json)가 없으면 [SKIP] — 장부를 안 쓰는 파이프라인에서는 아무것도 하지 않는다.
    #   빌드 «도중»에는 아래쪽이 옛 판인 것이 정상이라 훅(--fast)에서는 안 돈다.
    dict(genres=["manuscript", "reading", "supplement", "brief", "report", "letter", "abstract", "slide", "poster"],
         name="build_set", path=_tool("audit_build_set.py"), auto=True, needs="build-complete",
         catches="**묶음 일치** — 이 파일과 여기서 나온 산출물(.hwp·.pdf·답변서)이 «지금의 원천»에서 만들어졌는가. "
                 "원천이 바뀌었는데 다시 안 만든 옛 판 [FAIL] · 장부 없는 형제 산출물 [의심] · 장부 없음 [SKIP]"),
    dict(genres=["manuscript", "reading", "supplement", "brief", "slide", "poster", "paper"], name="figure_code_terms",
         path=_tool("audit_figure_code_terms.py"), auto=True, terms_auto=True,
         catches="**그림 «안» 글자** — 그림·표를 그리는 코드의 라벨 문자열(labs/xlab/legend/cap=…)에 프로젝트 금지어"
                 "(surface_leak_terms.txt)가 남았는가. 축 제목은 픽셀이라 원고 글자 검사가 못 본다 [FAIL]"),
    # 2026-08-20: report(.hwpx) 추가. 그 전까지 hwpx는 «표면 규율» 축에 검사가 0이었다 —
    # report_content_discipline이 통째로 그 얘기인데도. surface_leak_scan이 hwpx를 못 읽던 것이
    # 이유였고, audit_text_consistency.read_hwpx를 재사용해 열었다(추출기 사본을 만들지 않음).
    # ⭐ SIGN/GRADE 판정표를 담은 문서(EBM 수업 사례·근거요약·지침 초안)의 «산수»를 본다.
    # 초기 확실성 − Σ하향 + Σ상향 == 최종 확실성 인지 열마다 확인한다. 「1단계 하향」이라 써 놓고
    # 최종 등급은 안 내린 표가 실제로 있었다(2026-08-25 결핵 v5). 한 열에 결과가 둘 이상 묶여
    # 있고 하향이 그중 «하나»에만 걸릴 때 이 형태로 샌다 — 해법은 등급을 맞추는 것이 아니라
    # 열을 결과별로 쪼개는 것이다. 판정표가 없는 문서에서는 아무것도 출력하지 않으므로 auto 로 둔다.
    # 드리프트 검사(이유는 바뀌었는데 등급은 그대로)는 «--no-drift 로 꺼서» 부른다. 그 검사는
    # 이유를 고칠 때마다 뜨는 것이 정상이라 auto 로 두면 매번 실패가 되고 그러면 아무도 안 본다.
    # 쓸 때는 `--accept` 로 기준선을 저장한 뒤 판정을 고친 다음 같은 스크립트를 그냥 부른다.
    # ⭐ 근거평가 «도구»를 규격대로 썼는가 (2026-09-07 신설). grade_verdicts 가 GRADE 표의
    # 산수를 보는 자리의 «앞 단계»다 — SIGN 체크리스트·RoB 2·ROBINS-I·AMSTAR-2 의 항목번호와
    # «그 항목이 제공하는 체크박스»를 규격에 대고 본다. 2026-09-07 인사의4 실측: 자유기술
    # 칸(체크리스트2 의 1.8, 3 의 1.5)에 Yes/Does not apply 를 넣은 것을 수치검사·문체검사·
    # GRADE 산수가 «전부» 통과시켰다. 도구의 규격을 알아야만 보인다.
    # ⚠ text(.md/.txt/.tex/.pdf)에는 등록하지 «않는다» — 이 검사는 Word 표만 읽는다.
    #   등록했다가 README.md 에서 traceback + exit 1 이 나 [FAIL]로 잡혔다(2026-09-07).
    dict(genres=["teaching", "manuscript", "reading", "supplement", "brief"], name="appraisal",
         path=_tool("audit_appraisal.py"), auto=True, skip_if=r"평가표 없음",
         catches="근거평가 도구를 규격대로 썼는가 — 판정 칸이 아닌 항목에 판정을 넣었는가, "
                 "그 항목에 «없는» 선택지를 썼는가, 종합이 도메인/2.1 과 맞는가. "
                 "머리말이 규정한 예외는 [의심]으로 내려 사람이 판정한다"),
    # ⭐ 2026-09-09. 결론·환자설명에서 «크기 없는 변화»를 주장하는 버릇 — 사용자 지적:
    #   "학습자료의 문제가 아니라 너의 모든 output에서 종종 생기는 버릇이야."
    #   근거 없는 새 주장과 「절대차로 말한다」 규율을 한 번에 막는다. .docx 만 읽는다.
    dict(genres=["teaching", "manuscript", "reading", "supplement", "brief", "report", "abstract", "study"],
         name="new_in_conclusion", path=_tool("audit_new_in_conclusion.py"), auto=True,
         catches="결론·권고문·환자설명이 «크기 없는 변화»를 주장하는가 — "
                 "「조금 늘 수 있습니다」처럼 앞에 근거가 없고 크기도 안 대는 문장"),
    dict(genres=["teaching", "manuscript", "reading", "supplement", "brief", "text", "abstract"], name="grade_verdicts",
         path=_tool("audit_grade_verdicts.py"), auto=True, args=["--no-drift"],
         catches="GRADE 판정표의 산수 — 초기−Σ하향+Σ상향 ≠ 최종"),
    dict(genres=["text", "manuscript", "reading", "supplement", "brief", "report", "abstract", "teaching", "letter", "study"], name="surface_leak",
         path=_tool("surface_leak_scan.py"),
         auto=False, terms_auto=True,
         hint='--terms "이 메모는" "사용자가" "이전 버전"',
         catches="register별 표면 누출. **기본 목록이 없는 것이 설계** — 문서마다 안전한 표현이 다르다. "
                 "프로젝트 폴더에 surface_leak_terms.txt(한 줄에 하나)를 두면 audit.py 가 자동으로 돈다"),
    # ⭐ AI 티는 «모든 산출물»에 해당한다 — 덱만의 문제가 아니다. 덱·포스터는 surface_text(auto)로
    # 이미 덮여 있었는데 원고·보고서 쪽은 surface_leak이 auto=False라 사실상 안 돌았다. 그 auto=False의
    # 이유는 "호출자가 terms를 줘야 한다"였고, --rhetoric은 아무것도 안 받으므로 그 이유가 안 걸린다.
    # 그래서 같은 스크립트를 «인자 고정 + auto»인 별도 항목으로 한 번 더 등록한다.
    # 사정거리 근거는 surface_leak_scan.rhetoric_rules() 실측(원고 429줄, 오탐 0) 참조.
    # ⭐ 국문 산출물에 «내가 지어낸 말»이 새는 것 (2026-09-11 한 위원회 문서).
    #   하루에 넷이 샜고 그중 「한 걸음 두다」는 한국어에 없는 결합이었다. register 문제가
    #   아니라 «없는 말을 썼다»는 문제라 장르를 가리지 않는다. rhetoric 과 같은 이유로
    #   auto=True — 인자를 안 받는다. 목록은 좁다(실측 오탐 0: 원고·정리본·연구계획서·
    #   동의서·자유응답 422건). 늘릴 때는 오탐을 재고 늘릴 것 — surface_leak_scan.coined_rules().
    dict(genres=["manuscript", "reading", "supplement", "brief", "text", "report", "abstract",
                 "teaching", "letter", "slide", "meeting", "class", "paper", "poster", "study"], name="coined", lang="ko",
         path=_tool("surface_leak_scan.py"), auto=True, args=["--coined"],
         catches="**내가 지어낸 국문 표현** — 대화에서 만든 말이 산출물로 샌 것. "
                 "받는 사람에겐 맥락이 없다. 「소리 내어 읽어 걸리면 내가 만든 말」의 "
                 "기계 대응물 (세부 규율 = korean_prose_grafting.md)"),
    # 2026-11-21 tetration/lowbase: 초록 마지막 문장이 「… plays no role.」(결과가 아니라 «무엇이 상관없는지»)였고
    #   표면 검사·에이전트 심사 다섯이 지나쳤다. 의학 원고 초록 82편 실측 1건(정당한 후보) — 머리말 abstract_rules().
    dict(genres=["manuscript", "reading"], name="abstract_nonresult",
         path=_tool("surface_leak_scan.py"), auto=True, args=["--abstract"], no_ext=[".hwpx", ".pdf", ".txt"],
         catches="초록의 «결과가 아닌 문장» — 무엇이 상관없는지·안 썼는지(plays no role · is not used)·독자에게 건네는 말"
                 "(note that)·평가 부사(notably·interestingly) [FAIL] · 초록을 못 찾으면 그것도 FAIL(못 본 것을 통과로 세지 않는다)"),
    dict(genres=["text"], name="abstract_nonresult_src",
         path=_tool("surface_leak_scan.py"), auto=True, args=["--abstract-optional"], no_ext=[".pdf", ".txt"],
         catches=".tex·.md 원고 소스의 초록에서 같은 검사 — 초록이 없는 메모는 조용히 넘어간다"),
    dict(genres=["manuscript", "reading", "supplement", "brief", "text", "report", "abstract", "teaching", "letter", "study"], name="rhetoric",
         path=_tool("surface_leak_scan.py"), auto=True, args=["--rhetoric"],
         catches="**AI가 쓴 티** — 카드 제목이 «수사적 기능»(The hook·Key point), 화살표·≠를 말 대신, "
                 "문장 속 대문자 강조. 내용이 아니라 «형태»라서 사람이 읽어선 잘 안 걸린다"),
    # 고백형 어투. 원본 .md/.tex를 본다(조판된 .docx가 아니라) — 고칠 곳이 원고이기 때문.
    # auto=False 인 이유는 대상이 빌드 산출물이 아니라 소스 원고라서, 경로를 호출자가 준다.
    # ⭐ 국문 학술 산문 문체. rhetoric/register가 «영문 AI 티»를 보는 자리에 대응하는 국문판이
    # 비어 있었다 — brief 장르는 검사가 둘뿐이었다. 규칙은 지도교수가 «실제로 지운» 문장에서만
    # 뽑았고(한 원고 2026-08-22), 넓히기 전에 `--selftest`로 known-good을 안 잡는지 본다.
    # ⚠ 감수자 수정본을 known-good으로 쓰지 않는다 — 「심하게 느껴지는 것만」 고치신 최소 수정본이다.
    dict(genres=["manuscript", "reading", "supplement", "brief", "report", "text", "abstract", "teaching", "letter", "study"], name="academic_prose", lang="ko",
         path=_tool("audit_academic_prose.py"), auto=True,
         catches="**국문 학술 산문 문체** — ①예고·메타 문장(뒤에 나올 내용을 미리 알림) "
                 "②방법 절의 «이유» 서술(근거는 남기되 「~때문이다」를 사실 진술로) "
                 "③저널리즘 표현(사실이 아니라 분위기) ④Key findings 수치의 본문 중복 "
                 "⑤**방법 절의 «부재» 서술**(「안 한 것」은 방법이 아니라 해명이다 — 어휘가 "
                 "아니라 «구조»로 잡으므로 부정형·수동형도 걸린다). "
                 "[FAIL]은 근거가 확실한 것만, 나머지는 [의심]으로 사람에게 넘긴다"),
    # 2026-11-01 신설 — 숫자·문장·규정 감사를 다 통과한 원고를 연구자가 「리뷰어가 '아 인공지능이 썼네' 라고
    # 판단할만한 지점」으로 다시 물었고, 정독에서 나온 꼴 넷(초록 세미콜론·단서 밀집·정의한 꼬리표 되풀이·각주 긴 소수)을
    # 「앞으로도 하네스에서 이런건 좀 넣어두자」로 받았다. 전부 [의심] — 판정은 사람이 한다.
    dict(genres=["manuscript", "abstract", "supplement", "brief", "report"], name="ai_tells",
         path=_tool("audit_ai_tells.py"), auto=True,
         catches="**심사자가 AI 작성으로 읽는 꼴** — ①영문 초록 세미콜론 이어 붙이기 ②한 문단의 단서·양보절 밀집"
                 "(감사를 많이 돌린 원고일수록 심하다) ③따옴표로 정의한 꼬리표를 그대로 되풀이 ④각주의 소수 넷째 자리 이상 모수"),
    # 2026-10-14 신설 — korean-prose 스킬의 kprose 가 여기 등록돼 있지 않아 «사람이 기억해서 돌리는» 검사였고,
    # 국문 원어민 공저자가 RD 원고 67문단을 고친 결함(「재면」「움직이지」「도약」「층간」「함의 탄력성」「이 경계」)은
    # 한 번도 자동으로 걸린 적이 없었다. 그 교정에서 R28(구어·비유 서술어·비표준 번역어) · R29(선행사 없는 지시어) ·
    # R30(통계 용어 원어 병기)이 생겼다. --strict 라 WARN 도 [FAIL] — 국문 원고는 WARN 0 이 기본값이다.
    dict(genres=["manuscript", "reading", "supplement", "brief", "report", "text", "abstract", "teaching", "letter", "study"],
         name="kprose", lang="ko", path=_skill("korean-prose", "kprose.py"), auto=True, args=["--strict"],
         catches="**국문 문장 결함(korean-prose)** — 숫자 뒤 조사 · 구어·비유 서술어와 비표준 번역어(R28, 정본 "
                 "references/stat_terms_ko.tsv) · 선행사 없는 지시어(R29) · 통계 용어 첫 등장의 원어 병기(R30, INFO) · "
                 "번역투·「의」연쇄·주술 호응. WARN 도 실패로 센다"),
    # 2026-10-15 신설 — 검토 라운드의 «결정»이 다음 라운드에 뒤집히는 것을 본다. 10-14 공저자 메모로 지운 주장 둘(결론 단정·
    # 재량적 진료 해석)과 고친 사실 둘(Kato 2022·한계의 방향)이 10-15 다른 공저자 정비본에서 돌아왔는데, 연구자 «채팅»
    # 피드백만 ledger 가 잠그고 공저자 «메모» 결정은 어디에도 없었다. 잠금 파일(notes/review_locks.json)이 없는
    # 프로젝트는 「해당 없음」으로 통과한다.
    dict(genres=["manuscript", "reading", "supplement", "abstract", "report", "brief"], name="review_locks",
         path=_tool("audit_review_locks.py"), auto=True, skip_if=r"해당 없음",
         catches="**검토 라운드 결정의 되돌림** — 공저자 메모·연구자 결정으로 «정한 문장»(must_have)이 사라졌거나 "
                 "«지운 주장»(must_not)이 되살아났는가. 잠금은 프로젝트 notes/review_locks.json(결정자·이유 포함). "
                 "되살리려면 결정자 승인 뒤 잠금 파일부터 고친다"),
    # academic_prose 와 축이 다르다: 저쪽은 «문장», 이쪽은 낱말의 «소속»이다. 그리고 국문
    # 전용이다 — journal_fit·journal_term_census 는 PMC 영문 코퍼스라 국문 KCI 원고에는
    # 매번 「해당 없음」이 찍혔고, 그 자리가 2026-09-16 까지 비어 있었다.
    # 그날 실측(한 원고): 「명세」를 model specification 뜻으로 썼는데 교과서 16건·목표 저널
    # 3건이 전부 «진료비청구명세서»였다. 사전에는 있는 말이라 맞춤법·문체 검사로는 안 잡힌다.
    dict(genres=["manuscript", "reading", "supplement", "brief", "report", "text", "abstract",
                 "teaching", "letter", "study"], name="ko_terms", lang="ko",
         path=_tool("audit_ko_terms.py"), auto=True, ko_corpus_auto=True,
         catches="**국문 용어가 그 분야 교과서·목표 저널의 말인가** — ①미등재(신조어 후보) "
                 "②다른 뜻(그 «글자»는 코퍼스에 있는데 «낱말»로는 안 쓰인다) ③자료원·제도의 "
                 "공식 명칭 위반(이것만 [FAIL], 나머지는 [의심]). 코퍼스는 ko_term_corpus.py 로 "
                 "만들고, 판정한 말은 ko_terms_ok.json 에 «이유와 함께» 적으면 조용해진다. "
                 "⚠ 못 보는 것: 같은 «낱말»로 쓰되 뜻만 다른 경우(불가분성 = 경제학 vs 「불가분의 관계」)"),
    # ko_terms 의 자매 — 저쪽은 낱말의 «소속», 이쪽은 원고의 «모양»과 «서술어». 2026-09-16 연구자 질문
    # (「표·그림 과잉? 어색한 한국어·AI 말투? 이 저널의 흐름? 참신성?」)에 기계가 하나도 답하고 있지 않았다.
    # 그날 실측: 내가 새로 쓴 「평균에 녹아 사라진다」「…까지 벌어졌다」가 저널 37편·교과서 4권에 0건인데
    # kprose·academic_prose·rhetoric·register 전부 통과 — «틀린 문장»이 아니라 «그 분야가 안 쓰는 말»이었다.
    dict(genres=["manuscript", "reading", "supplement", "brief", "abstract"], name="ko_venue", lang="ko",
         path=_tool("audit_ko_venue.py"), auto=True, ko_corpus_auto=True,
         catches="**국문 원고의 «모양»이 목표 저널과 맞는가** — ①표·그림 개수 vs 저널 분포(상위 10%% 초과) "
                 "②골격(서론→연구방법→연구결과→고찰→요약 · 「따라서 본 연구는」 · 제한점 · 「결론적으로」 · 요약 한 문단) "
                 "③**낯선 서술어·연어**(저널·교과서 코퍼스에 0건인 용언 — AI 말투의 기계 대응물) "
                 "④참신성 문장 나열 + lit-scan 기록이 30일 안에 있는가. 전부 [의심] 후보, 연구 고유 표현은 ko_terms_ok.json"),
    # 2026-09-16 신설 — «배치»를 본다. 문장 검사(academic_prose·kprose·ko_venue)가 전부 통과시킨 결함 넷
    # (공백 문장이 개념 설명보다 먼저 · 정책 함의가 해석보다 먼저 · 「4절 참조」 · 결과가 방법 수식어를 되풀이)이
    # 전부 «순서»였다(한 원고, 연구자 「논리적 흐름과 학술적 글쓰기 순서도 감시해라」).
    dict(genres=["manuscript", "reading", "supplement", "brief"], name="flow",
         path=_tool("audit_flow_v3.py"), auto=True,   # v3 (2026-10-31): 방법↔결과 같은 구절은 [참고](repeated_statements 와 같은 정책) · 방법 밖 윤리 절 인정
         catches="**논리적 흐름 — 문장·문단의 «기능 순서»** — 서론(배경→정의→쓰임·한계→선행→공백→목적: 목적이 마지막인가, "
                 "공백 문단과 목적 문단이 인접한가, 정의 뒤에 쓰임·한계가 있는가) · 방법 소절 순서(자료원→대상→변수→분석→윤리) · "
                 "결과의 해석어 · 고찰(첫 문단=요약, 함의는 해석 뒤·제한점 앞, 결론이 마지막) · 「N절 참조」 상호참조 · "
                 "방법↔결과 8어절 중복 · 이웃 문단 첫머리 중복. 순서열을 찍어 주므로 `--exemplar DIR` 로 게재본과 나란히 본다. 전부 [의심]"),
    # 2026-09-16 신설 (한 원고) — 편집 라운드마다 표 행·결과 문장을 빼면서 고찰이 «결과에 없는 결과»를 말하게 될 수 있다.
    # 값 게이트(claim_*)는 값이 맞는지만 보고 «결과에 보고됐는지»는 안 본다. 연구자 「이런 부분도 audit 도구에 추가해봐」.
    # 소음 실측: 목표 저널 게재본 37편(PDF 추출) 중 27편 0건, 나머지 1–9건.
    dict(genres=["manuscript", "reading", "supplement", "brief"], name="grounding",
         path=_tool("audit_grounding.py"), auto=True,
         catches="**고찰이 결과에 없는 결과를 말하는가** — 고찰·결론의 수치가 결과·표·그림·방법 어디에도 없다(인용 문장·연도·반올림 일치는 제외) · "
                 "「X를 제외한 분석에서」처럼 특정 분석을 가리키는데 그 핵심어가 결과 «본문»에 없다(표에만 있을 수 있음). 전부 [의심]"),
    # 2026-09-21 신설 (한 원고) — 연구자 인쇄본 피드백 넷이 전부 «표의 말»이었고(전체 주석에 별표·기준 시점 없음·
    # 각주 분량·영국식 철자) 구조·숫자·문장 검사는 그 판을 전부 통과시켰다. 고치기 전 판에서 16건, 고친 판에서 참고 2건.
    # 2026-10-28 v2: 철자·「연도 없음」을 목표 저널 프로필로 판정(목표 저널 86% 영국식·표 제목 연도 11%) — v1 은 늘 미국식을 요구해
    # 한 원고에서 매번 철자 후보 10건이 떴고, 같은 칸에 진짜 결함(각주 약어 CI·NHANES 미정의 3건)이 묻혀 있었다.
    dict(genres=["manuscript", "reading", "supplement", "brief"], name="table_notes",
         path=_tool("audit_table_notes_v2.py"), auto=True, no_ext=[".hwpx"],
         catches="**표 제목·각주의 말** — 표 전체 주석에 기호(*†)를 달았다(기호가 표 안 어느 칸에도 없다·제목 끝 기호) · "
                 "제목·각주에 연도가 없어 «언제 자료인지» 모른다 · 각주에 안 풀린 약어 · 각주 없음/900자 초과 · "
                 "영문 전체의 영국식 철자(목표 저널이 영국식이면 도구에 --uk). 전부 [의심]/[참고]"),
    # 2026-11-27 신설 (tetration/dots 교양서) — 장·절 제목을 「무엇이 하나를 고르는가」「1.5!은 얼마인가」 꼴로 지었고 연구자가
    # 「요즘은 너무 인공지능 말투 … 책만이 아니라 덱이랑 원고랑 해설서등 온갖것도」. 남발이 문제라 한 문서 둘 이상만 [의심].
    # 구어 물음(「폰에서도 열린다고?」 — 연구자 본인 입문 덱)·영문 제목은 보지 않는다. 최근 산출물 70개에서 FAIL 0 · 참고 3.
    dict(genres=["slide", "meeting", "class", "paper", "manuscript", "reading", "supplement", "brief", "teaching",
                 "text", "study", "letter"], name="heading_tone",
         path=_tool("audit_heading_tone.py"), auto=True, no_ext=[".hwpx", ".tex", ".pdf"],
         catches="**제목을 글말 물음꼴로 거듭** — 장·절·슬라이드 제목이 「-는가·-은가·-ㄹ까·(물음말+)-인가」로 끝나는 것이 "
                 "한 문서에 둘 이상. 그 절에 실제로 나오는 구체적인 것(수·사람·연도·물건)으로. [의심]"),
    # 2026-11-27 신설 (국문 원고 재심) — Table 2 「Between-type share」 · Table 3 「Between-group share」가 같은 양이었고
    # 심사위원이 잡았다(지적 8). 표 문자열이 xlsx→R 이라 본문 문장 가드에 안 걸렸다. 고치기 전 판 [의심] 2 · 고친 판 0 ·
    # 다른 원고 7편에서 1편(Current smoker ↔ smoking, 같은 부류). 연구자: 「원고에서 표의 머리글의 일관성 검증 필수」.
    dict(genres=["manuscript", "reading", "supplement", "brief"], name="table_labels",
         path=_tool("audit_table_labels.py"), auto=True, no_ext=[".hwpx"],
         catches="**표마다 같은 양을 다른 낱말로** — 다른 표의 머리글·행 라벨이 머리 명사는 같고 수식어 한 낱말만 다르거나"
                 "(Between-type ↔ Between-group share) 같은 줄기 변형(smoker ↔ smoking). 같은 표 안의 범주 대비는 보지 않는다. [의심]"),
    # 2026-10-15 신설 (코호트 원고) — 규칙이 「흐름도가 없으면 정본 도구로」였다. 파이프라인이 일찍 ggplot 으로
    # 그려 둔 흐름도가 늘 «있어서» 규칙이 발동하지 않았고, 연구자가 말해야 바뀌었다(「왜 자꾸 내가 말해야지만」).
    # 생성기가 파일에 지문을 남기고, 이 검사가 흐름도 캡션 옆 그림에서 그 지문을 읽는다. 없으면 FAIL.
    dict(genres=["manuscript", "reading", "supplement", "brief"], name="flowchart_source",
         path=_tool("audit_flowchart_source.py"), auto=True, no_ext=[".hwpx", ".md", ".txt"],
         catches="**참여자 흐름도가 정본 도구(flowchart_generator)로 그려졌는가** — 흐름도·대상자 선정 캡션이 달린 "
                 "그림에서 생성기 지문(PNG Software)을 읽는다. 없으면 FAIL(ggplot·손그림·다른 도구)"),
    # 2026-10-16 신설 (코호트 원고) — 기여 문단을 사연 산문으로 썼다가 연구자: 「체계화된 기여 쓸 줄 모르냐?」
    # 「앞으로도 도구로 하자 원고에 대해서」. 메모리 규칙만으로는 안 지켜져 검사로 옮김.
    dict(genres=["manuscript", "reading"], name="contributions",
         path=_tool("audit_contributions_v3.py"), auto=True, no_ext=[".hwpx"],
         catches="**저자 기여가 CRediT 역할인가** — 「KS: conceptualization, …」 또는 「Conceptualization: Seo K, …」. "
                 "사연 산문(conceived/designed/wrote…)·CRediT 밖 역할은 FAIL. 빌더는 format_credit() 로 생성할 수 있다"),
    # 2026-10-17 신설 (std_pop_neutral) — 하루에 두 번 「계산은 맞고 문장이 두 가지로 읽혔다」(5세 구간 중앙값 2 vs 2.5 ·
    # 「no events in either group」= 둘 다 0 vs 한쪽이라도 0). 위의 수치 검사는 전부 «본문 == values == 표» 내부 일관성이라
    # 셋이 같은 계산에서 나와 통과했다. 연구자: 「수동피드백 전단계에서 원고체크를 하도록 … 반드시」.
    # v2 로 전환(2026-10-17, 실측 뒤): 표가 참고문헌 뒤에 오는 원고·부록 정의·표 행·«이름만 있고 값 없는» 부류. v1 은 남겨 둔다.
    # 소음 실측: 원고 7편 — 고치기 전 판에서 실제 2건 + 다른 원고 3건(전부 물어볼 만한 문장), 고친 판 0건.
    dict(genres=["manuscript", "reading", "supplement"], name="operational_definitions",
         path=_tool("audit_operational_definitions_v2.py"), auto=True,
         catches="**방법 절의 계산 정의가 한 가지로 읽히는가** — 관습 안 밝힌 중앙값/midpoint · 포함·제외 규칙의 "
                 "either/both/any · 조건 없는 제외 · 자리 없는 반올림 · 가중치 없는 가중평균 · 대푯값 없는 열린 연령군 · "
                 "양측/단측·유의수준 없는 「유의」. 전부 [의심] — 「이 문장만 읽은 남이 같은 숫자를 내는가」"),
    # 같은 날 — 위 린터는 증상만 본다. 두 결함을 실제로 잡은 것은 «산문에서 다시 짠» 두 번째 구현이었다.
    # 그것을 표준 산출물로: make_project.py 가 R/_verify_values.R 뼈대를 깔고, 그 스크립트가 output/verify_values.json 을 쓴다.
    # v2 로 전환(2026-10-18, 실측 17편 뒤): 설정 낱말(학습기·fold·trimming·버전…)도 판정을 요구한다 — 한 원고의 «elastic net».
    # 부록에도 돌린다(설정은 eAppendix 에 많이 적힌다). v1 은 남겨 둔다.
    dict(genres=["manuscript", "reading", "supplement"], name="recompute",
         path=_tool("audit_recompute_v2.py"), auto=True,
         catches="**독립 재계산이 있고 원고와 맞는가** — 파이프라인 프로젝트에 R/_verify_values.R 가 없으면 [의심](수동피드백 전 필수) · "
                 "그 스크립트가 파이프라인을 source()/import 하면 FAIL(독립 아님) · verify_values.json 의 불일치>0 FAIL · "
                 "원고·manuscript_values 보다 오래됐으면 [의심] · manuscript_values 키 적용률 [참고] · "
                 "방법 절의 설정 낱말이 check(claims=)/exempt_claim() 판정 없으면 [의심] · 값 없이 이름만 나온 설정 [의심]"),
    # 2026-10-17 신설 (std_pop_neutral → EpiH) — 별표 각주·약어 줄 없음·몰아 쓴 각주·본문 Box·Title Case·참고문헌 수를
    # 사람이 짚었다. 전부 «그 저널에서만» 틀린 것이라 일반 검사가 못 본다. 연구자: 「목표 저널의 말투와 평균과 방식에 맞추는」.
    # 프로필은 게재본에서 «센» 값(journal_profile.py → journal_profiles/<저널>.json). 실측: 고치기 전 판 6건, 고친 판 0건.
    # 2026-10-28 v3 (코호트 원고): 각주를 «문장» 단위로 분류(Lancet 은 한 문단에 「Data are …. HR=hazard ratio.」),
    # 셀 유의성 별표·「All estimates p<」·「Data are」 시작·각주/범례 길이. 프로필은 Europe PMC XML 로 PMC 공개 저널 어디든
    # (journal_profile_v3.py --epmc). manuscript/<저널>/ 폴더 이름으로도 찾는다. 실측: 고치기 전 판 19건, 고친 판 0건.
    # 2026-11-05 v4 (labmed → CCLM): v2·v3 은 캡션을 «Table 1. …» 꼴로만 읽었다. CCLM 식 «Table 1: …» 원고에서 표 0·그림 0 을
    # 읽고 「게재본 관행 밖으로 나간 것 없음」을 매 빌드 찍었다 — 아무것도 안 본 검사의 통과. v4 는 두 구분자를 읽고, 표가 있는데
    # 캡션을 하나도 못 읽으면 [FAIL] 로 말하고, 캡션 끝 마침표를 «양방향»으로 본다(게재본 ≥90% 가 마침표인데 원고에 없음 [의심]).
    # 실측(다른 프로젝트 40개 문서): 달라진 것 8개 — 이 원고의 옛 판, 다른 원고(Resuscitation 97–100% 마침표).
    dict(genres=["manuscript", "reading", "supplement"], name="journal_norms",
         path=_tool("audit_journal_norms_v4.py"), auto=True, no_ext=[".hwpx"],
         catches="**목표 저널 게재본 관행과 맞는가** (submission/<저널>/ 또는 manuscript/<저널>/ 이름으로 프로필을 찾는다) — "
                 "게재본 ≤10%만 쓰는 각주 표지·p값 기호 문장·셀 유의성 별표(보충표 포함)·각주 순서 · 한 줄에 몰아 쓴 각주 · "
                 "약어 줄 없음 · 제목 대소문자·마침표(있어야 할 때 없음 포함)·라벨 구분자 · 캡션을 하나도 못 읽음 [FAIL] · 본문 Box · 패키지에 Key Message 없음 · 드문 결과 서술 [의심] · "
                 "「Data are」 시작 없음 · 각주·범례 길이·참고문헌·표·그림 수가 p10–p90 밖 [참고] · "
                 "**제목**: 분석 과정의 말(replication·validation 등, 게재본 ≤10%) [FAIL] · 설계 부제 없음·부제가 설계 표기 아님 [의심] · "
                 "제목 길이 [참고]. 프로필 없으면 만드는 명령을 안내"),
    # ⛔ 2026-11-22 연구자: 「저널 양식파악은 모든 종류의 논문에 필수다. 자꾸 실수하네 에이전트들이.」 — 표본 37편을 갖고도 「저널에
    #    맞나」에 기억으로 두 번 답한 세션(tetration → JAM). journal_norms 는 PMC 표·그림만 보고 프로필이 없으면 [SKIP] 였다.
    #    이 검사는 «기록 파일»(JOURNAL_FORMAT.md: 표본 ≥10편 대조표 + 「판단:」 줄)을 요구한다. 없으면 FAIL. .tex(text 장르)도 본다.
    dict(genres=["manuscript", "text"], name="journal_format",
         path=_tool("journal_format.py"), auto=True, skip_if=r"\[해당없음\]",
         catches="**목표 저널 출판본 표본(≥10편)으로 양식을 센 기록 JOURNAL_FORMAT.md 가 있는가** — 절·소절 번호, 초록 꼴, "
                 "키워드·분류, 감사의 글·자금·이해관계·자료공개·기여문, 참고문헌 꼴(수학: 정의·정리 번호) · 「판단:」 줄 없음 [FAIL] · "
                 "표본이 스크래치패드에만 [의심]. 만드는 명령: journal_format.py survey"),
    # ⛔ 2026-12-09 연구자 체크리스트(주장 상한·좋은 논문·변수 선택 근거·단변수 분석·민감도는 필요할 때만, 민감도는 교란·왜곡·숨은 변수까지)
    #    중 게이트가 없던 다섯을 원고 옆 카드 한 장으로. 칸이 «찼는지»만 본다 — 내용 판정은 사람·manuscript-audit.
    dict(genres=["manuscript"], name="design_card",
         path=_tool("design_card.py"), auto=True, skip_if=r"\[해당없음\]",
         catches="**DESIGN_CARD.md 다섯 칸이 찼는가** — ① 설계·주장 상한 ② 기준 논문 PMID/DOI ≥2 + 대조 ③ 공변량 역할·근거"
                 "(근거가 단변수 p값이면 FAIL) ④ 보정 전·보정 후 추정값 + 해석 ⑤ 민감도마다 겨냥한 왜곡·종류, 관찰연구는 "
                 "미측정(숨은) 교란 행 또는 생략 사유. 만드는 명령: design_card.py init <원고 폴더>"),
    dict(genres=["manuscript", "reading", "supplement", "brief", "text", "abstract", "letter"], name="register",
         path=_tool("manuscript_register.py"),
         # ⚠ 여기에 SOURCE.md 를 적어 두었었다 -- 이 도구는 위치인자가 «파일 하나»뿐이라
         # 안내대로 치면 `unrecognized arguments: SOURCE.md` 로 죽는다(2026-08-27 실측).
         # 안내 문구는 «그대로 붙여 넣어 돌아가는 것»이어야 한다.
         # 🔴 2026-09-05: auto=False -> True. 근거였던 「--start/--end 가 필요하다」가 거짓이
         #   된 지 오래였다 -- 인자 없이 전문을 훑어도 정상 동작한다(실측). 그 사이 이 검사는
         #   [수동] 목록에 박혀 «한 번도 안 돌았고», 바로 이 검사가 담당하는 결함이 원고와
         #   초록에 실려 세 판을 통과했다. 안 도는 검사는 없는 검사다.
         #   구간을 좁히고 싶으면 사람이 --start/--end 로 다시 부른다.
         auto=True,
         catches="**참인데 방어적으로 읽히는 문장** — 1인칭 과정 서술·자기수정 일화 "
                 "('misled us once', 'the first version said the opposite', 'was not assumed but "
                 "checked'). 숫자 검증기는 전부 통과시킨다. 자기 오류를 많이 잡은 세션 직후일수록 "
                 "심하다. 대조구문·em-dash는 **개수만** 보고하고 실패로 치지 않는다 — 한계·사전등록·"
                 "정밀 대조는 학술 어투이므로 지우면 안 된다"),
]


DEFAULT_GUESS = "**추정** — .docx 기본값(단서 없음). 원고가 아니면 폴더에 .audit_genre 로 선언하거나 --genre"


def declared_genre(path):
    """폴더의 `.audit_genre` 선언 -> (장르, 선언 파일) 또는 None. 파일 폴더에서 위로 세 단계까지 본다.

    추측(아래 detect_genre 의 경로 키워드)보다 선언이 이긴다 — 덱 설계 파일의 「장르:」와 같은 자리.
    내용은 장르 이름 한 단어(첫 줄, # 뒤는 주석). 2026-11-06 인과추론 원고: 교신저자께 드리는 보고 문서
    (correspondence/*.docx)가 .docx 기본값 manuscript 로 잡혀 빌드마다 약어·재계산 FAIL 이 12번 났다.
    """
    d = os.path.dirname(os.path.abspath(path))
    for _ in range(4):
        f = os.path.join(d, ".audit_genre")
        if os.path.isfile(f):
            try:
                g = open(f, encoding="utf-8-sig").read().split("#")[0].split()
            except OSError:
                return None
            if g and g[0] in GENRES:
                return g[0], f
            return None
        up = os.path.dirname(d)
        if up == d:
            break
        d = up
    return None


def detect_genre(path):
    """(장르, 근거) 반환. 확실하지 않으면 그 사실을 근거 문자열로 알린다.

    확장자만으로 갈리지 않는 경우가 핵심이다:
      .pptx  캔버스 모양으로 슬라이드/포스터를 가른다 (포스터는 1장 + 큰/세로 캔버스)
      .docx  원고와 브리프는 파일만 봐선 확정할 수 없다 -> 경로 힌트로 추정하고 «추정»이라 밝힌다
    """
    ext = os.path.splitext(path)[1].lower()
    low = path.replace("\\", "/").lower()

    dec = declared_genre(path)
    if dec:
        return dec[0], "폴더 선언 %s 의 「%s」" % (os.path.relpath(dec[1], os.path.dirname(os.path.abspath(path))), dec[0])

    if ext == ".pptx":
        try:
            from pptx import Presentation
            prs = Presentation(path)
            w = prs.slide_width / 360000.0
            h = prs.slide_height / 360000.0
            n = len(prs.slides._sldIdLst)
            ## 덱 설계 파일이 장르를 정했으면 그것이 정본이다 — 아래는 파일명 추측이다.
            try:
                sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
                import deck_design
                g = deck_design.design_genre(path)
            except Exception:
                g = None
            if g:
                return g, "%d장 · 덱 설계 파일의 「장르: %s」" % (n, g)
            if n == 1 and (h > w or w > 60 or h > 60):
                return "poster", "1장 · 캔버스 %.0fx%.0fcm" % (w, h)
            # 2026-10-30: 초안·백업 장이 함께 든 포스터(2장 이상)가 slide 로 떨어져 본문 16pt 기준을 받았다.
            #   60cm 넘는 캔버스는 발표 덱에 없다 — 장 수와 무관하게 포스터. 세로 캔버스는 파일·폴더 이름이 포스터일 때만.
            if w > 60 or h > 60:
                return "poster", "%d장 · 캔버스 %.0fx%.0fcm (60cm 초과 — 장 수 무관)" % (n, w, h)
            if h > w and re.search(r"poster|포스터", low):
                return "poster", "%d장 · 세로 캔버스 %.0fx%.0fcm + 이름의 '포스터'" % (n, w, h)
            # 남의 논문 발표를 «수업보다 먼저» 본다 — 「6주차_…_수업발표」는 경로에 주차·수업이 있어 아래 class 에 걸렸다.
            #   파일 이름만 본다(수업 폴더 안의 강의 덱은 그대로 class 로).
            m = re.search(r"저널\s?클럽|journal.?club|수업\s?발표|논문\s?발표|paper.?review",
                          os.path.basename(low))
            if m:
                return "paper", "%d장 · 파일명의 '%s' — 남의 논문 발표" % (n, m.group(0))
            # 랩미팅 덱은 내 연구 + 표지 한 장짜리 논문 파트 — 출처 표기(provenance)가 정상인 내부 덱이다.
            #   조교회의 덱도 내부 회의다(수업 폴더에 있어 class 로 잡혔다). 파일명 끝 「_LM」은 이 연구실의 랩미팅 표기.
            m = (re.search(r"랩\s?미팅|lab.?meeting|조교\s?회의", low)
                 or re.search(r"(?:^|[_\s])lm(?=[_.\s]|$)", os.path.basename(low)))
            if m:
                return "meeting", "%d장 · 경로의 '%s' — 내부 회의 덱" % (n, m.group(0))
            # 학생에게 배포되는 수업 덱인가. ⛔ 「조교용·강사용」은 제외한다 — 같은 폴더에
            #   있어도 청중이 다르고, 거기서는 운영 문구가 오히려 있어야 한다.
            if (re.search(r"실습자료|수업|강의|교재|\d+주차", low)
                    and not re.search(r"조교용|강사용|내부", low)):
                return "class", "%d장 · 경로가 수업 자료(학생 배포)" % n
            return "slide", "%d장 · 캔버스 %.0fx%.0fcm" % (n, w, h)
        except Exception:
            return "slide", "캔버스를 읽지 못해 슬라이드로 가정"

    # 커버레터를 «가장 먼저» 본다 — 경로에 submission/manuscript 가 함께 있으면
    # 원고로 잡혀 버린다(2026-09-08 실측: Cover_letter.docx 가 manuscript 로 탐지됐다).
    if ext in (".md", ".txt", ".docx") and re.search(r"cover.?letter|커버레터|송부", low):
        return "letter", "파일·경로명의 'cover letter'"

    # 초록은 확장자가 아니라 «이름»으로 갈린다 — .md 로도 .docx 로도 온다. .docx 분기보다
    # 먼저 본다(경로에 submission/manuscript 가 함께 있으면 원고로 잡혀 버린다).
    if ext in (".md", ".txt", ".tex", ".docx") and re.search(r"abstract|초록", low):
        return "abstract", "파일·경로명의 'abstract/초록'"

    # 분장표·공지 같은 내부 안내문은 원고가 아니다(2026-11-05: 저장마다 원고 전제의 FAIL 4개가 떠 소음이 됐다).
    # 교수·공저자께 드리는 보고·서신은 원고가 아니다(2026-11-06 인과추론 원고 — 약어 풀이·재계산 전제가 안 맞는다).
    # IRB·연구계획서도 원고가 아니다(2026-11-06 한 위원회 IRB) — 원고로 잡혀 원문 PDF 폴더(투고 단계 규칙)를 요구했다.
    #   report 는 .hwpx 전용 검사가 섞여 .docx 에서 오류가 난다 — brief 가 맞다(실측 통과 22 · 오류 0).
    if ext in (".docx", ".md") and re.search(r"연구\s?계획서|/irb[^/]*/|irb\s?용|protocol", low):
        return "brief", "경로·파일명의 IRB·연구계획서 — 기관 제출 문서(원고 아님, 폴더에 .audit_genre 로 바꿀 수 있다)"
    if ext in (".docx", ".md") and "/correspondence/" in low:
        return "brief", "경로의 'correspondence/' — 보고·서신 문서 (폴더에 .audit_genre 로 바꿀 수 있다)"

    if ext == ".docx" and re.search(r"업무\s?분장|분장표|공지문|안내문|회람", os.path.basename(low)):
        return "text", "파일명의 안내문 어휘 — 내부 안내문(원고 아님)"

    if ext == ".docx":
        ## ⭐ 학습 읽기가이드를 «수업자료보다도 먼저» 본다 (2026-09-30). 경로에 「수업」「강의」가
        ##    같이 올 수 있는데, 그러면 teaching(문항·모범답안 규율)으로 잡힌다 — 청중이 다르다.
        if re.search(r"읽기\s?가이드|reading.?guide|study.?guide|자습.?노트", low):
            return "study", "파일·경로명의 '읽기가이드' — 학습 정리본"
        ## ⭐ 수업자료를 «원고보다 먼저» 본다 (2026-09-07). 그 전에는 .docx 기본값인
        ##    manuscript 로 떨어져 목표 저널·xlsx 표 검사가 매번 [수동]으로 남았고,
        ##    audit.py 가 «항상» 「감사 미완료」를 찍었다 — 늘 뜨는 경고는 읽히지 않는다.
        ##    ⚠ 이 목록은 «넓히라고» 있다. 새 수업 프로젝트의 이름 규칙이 안 걸리면 여기 더한다.
        ##      확실히 하려면 호출부에서 --genre teaching 을 주면 된다.
        for kw in ("답안", "문제ver", "조교용", "문항", "모범답안", "실습",
                   "수업", "강의", "교과", "조교"):
            if kw in low:
                return "teaching", "파일·경로명의 '%s' 로 **추정** (틀리면 --genre)" % kw
        ## ⭐ totale 을 «원고보다 먼저» 본다 — 파일명이 `manuscript_totale_260909.docx`
        ##    라서 뒤에 두면 'manuscript' 에 걸려 제출본 규율로 검사되고, 설계상 있어야
        ##    하는 것(출처 경로·캡션 없는 표) 때문에 «항상» 실패 2가 난다.
        if "totale" in low or "reading" in low:
            return "reading", "파일·경로명의 'totale' — 읽기용 사본 (제출본은 --genre manuscript)"
        ## ⚠️ 보충을 «원고보다 먼저» 본다 -- 파일명이 대개 "..._supplement_..." 라
        ##    manuscript 키워드와 함께 오고, 뒤에 두면 원고로 잡혀 display_items 가 헛돈다.
        ## ⭐ 2026-09-08 — BMC/Springer 는 보충자료를 **«Additional file»** 이라 부른다.
        ##    그 어휘가 없어서 Additional_file_1.docx 가 경로의 'submission' 에 먼저 걸려
        ##    **원고로** 잡혔고, 그래서 supplement 장르가 이유를 적고 꺼 둔 display_items 가
        ##    돌아 보충표 전부를 «고아»로 신고했다(2026-09-08 실측, 실제 투고 패키지에서).
        ##    ⚠ 장르가 틀리면 «검사 목록 전체»가 틀린다 — 한 검사의 오탐보다 크다.
        for kw, g in (("supplement", "supplement"), ("보충", "supplement"),
                      ("supplementary", "supplement"),
                      ("additional file", "supplement"), ("additional_file", "supplement"),
                      ("additionalfile", "supplement"),
                      ("연구요약", "brief"), ("brief", "brief"), ("요약", "brief"),
                      ("manuscript", "manuscript"), ("원고", "manuscript"),
                      ("submission", "manuscript")):
            if kw in low:
                return g, "파일·경로명의 '%s' 로 **추정** (틀리면 --genre)" % kw
        return "manuscript", DEFAULT_GUESS

    if ext == ".hwpx":
        return "report", "확장자"

    ## ⭐ .md/.txt 도 «이름»으로 가른다 (2026-09-20).
    ##    그 전에는 위 이름 라우팅이 `.docx` 안에만 있어서, .md 는 아래 확장자 루프에서
    ##    **outbound**(ext=[".md",".txt"])에 먼저 걸렸다. 실측: `manuscript/manuscript_draft_
    ##    260920.md` 가 「대외 문안」으로 탐지돼 검사 **하나만** 돌고 「통과 1 · 실패 0」이 찍혔다.
    ##    ⚠ 장르가 틀리면 한 검사의 오탐이 아니라 «검사 목록 전체»가 틀리고, 그 결과가
    ##      «초록불»이라 아무도 의심하지 않는다 — .docx 쪽에 이미 같은 사고가 두 번 적혀 있다.
    ##    ⚠ outbound 를 «가장 먼저» 본다. 대외 문안은 `docs/outbound/` 에 사는 것이 규약이고,
    ##      그 파일에도 「원고」 같은 낱말이 흔히 들어 있다.
    if ext in (".md", ".txt"):
        if re.search(r"(^|[\\/])outbound([\\/]|$)|발송|공문|신청서", low):
            return "outbound", "경로의 'outbound' — 대외 문안"
        for kw, g in (("supplement", "supplement"), ("보충", "supplement"),
                      ("supplementary", "supplement"),
                      ("연구요약", "brief"), ("brief", "brief"),
                      ("manuscript", "manuscript"), ("원고", "manuscript"),
                      ("submission", "manuscript"),
                      ("poster", "poster"), ("포스터", "poster")):
            if kw in low:
                return g, "파일·경로명의 '%s' 로 **추정** (틀리면 --genre)" % kw
        ## 표지가 없는 .md/.txt 는 «메모·원고 소스»다. 아래 확장자 루프에 맡기면 등록 순서 때문에
        ## outbound 가 먼저 걸리는데(둘 다 .md 를 선언한다), 그건 「대외로 나가는 문안」 규율이라
        ## `notes/RESULTS.md` 같은 내부 메모에 엉뚱한 검사를 돌리고 옳은 검사를 건너뛴다.
        return "text", "확장자 — 표지 없는 .md/.txt 는 메모·원고 소스로 본다"

    for g, meta in GENRES.items():
        if ext in meta["ext"]:
            return g, "확장자"
    return None, "등록된 장르 없음"


def applicable(genre):
    return [e for e in REGISTRY if genre in e["genres"]]


def build_args(entry, target, profile, tmpdir=None, extra=None):
    args = [sys.executable, entry["path"], target]
    if entry.get("profiled") and profile:
        args += ["--profile", profile]
    # deck_render_audit.py는 기본적으로 cwd에 _render/를 만든다 — 남의 저장소를 어지럽히지 않게.
    if entry["name"] == "render_overflow" and tmpdir:
        args += ["--png-dir", tmpdir]
    args += entry.get("args") or []     # 그 검사를 켜는 데 필요한 «고정» 인자 (호출자 입력이 아니다)
    args += extra or []
    return args


def self_check():
    missing = [(e["name"], e["path"]) for e in REGISTRY if not os.path.isfile(e["path"])]
    for name, p in missing:
        print("MISSING  %-16s %s" % (name, p))
    bad_genre = sorted({g for e in REGISTRY for g in e["genres"]} - set(GENRES))
    for g in bad_genre:
        print("UNKNOWN GENRE  %s" % g)
    stale = [(g, n) for g, meta in GENRES.items() for n in meta["off"]
             if not any(n == e["name"] and g in e["genres"] for e in REGISTRY)]
    for g, n_ in stale:
        print("STALE off[]    %s: '%s' 는 이 장르에 등록된 검사가 아니다" % (g, n_))
    empty = [g for g in GENRES if not applicable(g)]
    for g in empty:
        print("EMPTY GENRE    %s — 등록된 검사가 0개다 (REGISTRY의 genres에 빠졌다)" % g)
    stale += [(g, "<empty>") for g in empty]
    if missing or bad_genre or stale:
        return 1
    print("OK  도구 %d개 · 장르 %d개 · 등록 검사 %d개 전부 정합."
          % (len({e["path"] for e in REGISTRY}), len(GENRES), len(REGISTRY)))
    return 0


def show_list():
    for g, meta in GENRES.items():
        print("\n%-11s %s  (%s · profile=%s)"
              % (g, meta["label"], "/".join(meta["ext"]), meta["profile"]))
        for e in applicable(g):
            if e["name"] in meta["off"]:
                print("    OFF %-16s %s" % (e["name"], meta["off"][e["name"]]))
            else:
                mark = " " if e.get("auto") else "*"
                where = "skill" if SKILLS in e["path"] else "tools"
                print("  %s %-16s [%s] %s" % (mark, e["name"], where, e["catches"]))
    print("\n* = 인자가 필요해 자동 실행하지 않음 (명령줄을 안내한다)")
    print("OFF = 이 장르에서 의도적으로 끈 검사 (이유 명시)")
    return 0


def run_one(entry, target, profile, tmpdir=None, extra=None):
    args = build_args(entry, target, profile, tmpdir, extra)
    try:
        r = subprocess.run(args, capture_output=True, text=True,
                           encoding="utf-8", errors="replace")
    except Exception as exc:
        return "ERROR", str(exc)
    out = ((r.stdout or "") + (r.stderr or "")).strip()
    ## 🔴 도구가 «죽은» 것(traceback)은 문서의 결함이 아니다 — FAIL 로 세면 사람이 원고를 뒤진다(2026-10-30
    ##    reviewed_drift 가 드라이브가 다른 경로에서 죽어 원고 FAIL 로 집계됐다). ERROR 로 따로 세고, 감사 미완료로 남긴다.
    if r.returncode != 0 and "Traceback (most recent call last)" in out:
        return "ERROR", out
    ## 도구가 «볼 것이 없었다»고 말하면(평가표 없음·잠금 파일 없음) 통과가 아니라 해당 없음이다(2026-10-31).
    if r.returncode == 0 and entry.get("skip_if") and not re.search(r"(?m)^\s*\[의심\]", out):
        m = re.search(entry["skip_if"], out)
        if m:
            line = next((l.strip() for l in out.splitlines() if m.group(0) in l), m.group(0))
            return "N/A", line
    if r.returncode != 0:
        ## ⭐ 「그 형식을 못 읽는다」와 「결함을 찾았다」를 가른다 (2026-09-21).
        ##    docx 전용 검사(term_collision·table_widths·table_notes)에 .md 원고를 주면
        ##    python-docx 가 BadZipFile / "Package not found" 로 죽어 exit 1 이 난다. 그게
        ##    [FAIL] 로 찍히면 **모든 마크다운 원고에서 유령 실패가 상시로 뜨고**, 그러면
        ##    사람이 「실패:」 줄을 안 읽게 된다 — 늘 뜨는 경고는 경고가 아니다.
        ##    (실측 2026-09-21 한 초고: 매 실행 3건이 그것이었다.)
        ## ⚠ 좁게 잡는다 — 「파일을 못 열었다」의 서명만 보고 진짜 실패는 그대로 FAIL 로 둔다.
        low = out.lower()
        if any(k in low for k in ("badzipfile", "file is not a zip file",
                                  "package not found at", "지원하지 않는 형식")):
            return "SKIP-FORMAT", out
        return "FAIL", out
    # 🔴 PASS/FAIL 이분법이면 «[의심] 후보»가 집계에서 사라진다.
    # 여러 검사기가 문서에 「완전 자동판정이 아니라 [의심] 후보를 추려 사람이 보게 한다」고
    # 적어 두고 exit 0으로 끝난다(term_collision · display_items · academic_prose).
    # 그러면 여기서 [PASS]가 찍히고 본문이 안 보여, 「통과 7 · 실패 0」을 읽은 사람은
    # 볼 것이 남았다는 사실을 모른다. [[core]] §2⑦ — 통과한 검사는 그 검사가 «본 것»만 보증한다.
    # -> 도구의 exit code를 바꾸지 않고(다른 호출자를 깨지 않게) 출력에서 [의심]을 센다.
    # ⚠ 줄 «머리»의 마커만 센다. 본문 아무 데나 세면 도구의 안내 문구
    # (「[의심]은 후보다 — 원문을 열어…」)까지 후보로 세어 개수가 부풀었다(실측).
    n_susp = len(re.findall(r"(?m)^\s*\[의심\]", out))
    ## 🔴 도구가 «안 돌았다»고 스스로 말하면(줄 머리 [SKIP]) 통과로 세지 않는다 (2026-10-17, 인과추론 원고).
    ##    journal_norms 는 목표 저널 프로필이 없으면 [참고] 한 줄 + exit 0 이었고, 여기서 [PASS] 가 찍혔다 —
    ##    아무것도 안 본 검사가 «통과»로 집계됐다. 후보([의심])가 하나라도 있으면 그쪽이 이긴다.
    if not n_susp:
        m = re.search(r"(?m)^\s*\[SKIP\]\s*(.+)$", out)
        if m:
            return "SKIP-TOOL", m.group(1).strip()
    return ("주의" if n_susp else "PASS"), out


def audit(target, genre=None, profile=None, verbose=False, fast=False):
    if not os.path.isfile(target):
        print("없는 파일: %s" % target)
        return 1

    if genre:
        why = "--genre 로 지정"
    else:
        genre, why = detect_genre(target)
    if genre is None:
        print("\n%s\n  등록된 장르가 없다. GENRES에 추가할 것." % target)
        return 0
    ## ⭐ 2026-11-06 — 저장 훅(--fast)이 «아무 단서 없이» .docx 기본값 manuscript 로 떨어진 문서에 원고 검사를 돌리지 않는다.
    ##    그날 교수 보고 문서(correspondence)·IRB 계획서·전날 안내문이 그렇게 잡혀 저장마다 같은 FAIL 이 났다(한 세션 12번).
    ##    경로 키워드를 하나씩 더하는 것은 두더지 잡기다 — 모르면 «선언하라» 한 줄만. 손으로 돌리는 전체 감사는 그대로 원고로 본다.
    if fast and why == DEFAULT_GUESS:
        print("\n%s\n  장르 미선언 — 경로·파일명에 단서가 없어 원고 검사를 건너뛴다(저장 훅)." % target)
        print("  폴더에 .audit_genre 한 단어로 선언한다: %s" % " · ".join(
            g for g in ("manuscript", "brief", "supplement", "letter", "teaching", "study", "text") if g in GENRES))
        print("  (전체 감사: python agent/tools/audit.py <파일> [--genre …])")
        return 0

    meta = GENRES[genre]
    entries = applicable(genre)
    profile = profile or meta["profile"]

    ## ⛔ 2026-09-08 — 장르를 «새로 만들고» REGISTRY 에 등록하지 않으면 검사가 0개인 채
    ##    「통과 0 · 실패 0」이 찍힌다. 조용한 전면 통과는 검사가 없는 것보다 나쁘다 —
    ##    실측: letter 장르를 신설한 직후 커버레터가 그 상태로 「이상 없음」을 받았다.
    if not entries:
        print("\n" + "=" * 74)
        print(target)
        print("⛔ 장르 '%s' 에 등록된 검사가 «하나도» 없다 — REGISTRY 항목의 genres 에"
              % genre)
        print("   이 장르를 추가할 것. ⚠ 이 출력은 «통과»가 아니다.")
        return 1

    print("\n" + "=" * 74)
    print(target)
    print("장르: %s (%s)  ·  %s  ·  폰트 프로파일: %s"
          % (genre, meta["label"], why, profile))
    print("=" * 74)

    have_ppt = _has_powerpoint()
    tmpdir = tempfile.mkdtemp(prefix="audit_render_")
    failed, skipped, manual, off, attention = [], [], [], [], []
    errored, na = [], []
    ko_share = _hangul_share(target) if any(e.get("lang") for e in entries) else None

    for e in entries:
        if e["name"] in meta["off"]:
            off.append((e["name"], meta["off"][e["name"]]))
            continue
        if not os.path.isfile(e["path"]):
            skipped.append((e["name"], "도구 없음: %s" % e["path"]))
            continue
        ## 그 형식을 못 읽는 검사는 돌리기 «전에» 건너뛴다(2026-10-14 KHP: hwpx 원고에서 5개가
        ##    읽기 실패로 [FAIL] — 매 실행 사람이 해명했다). 옆에 빌드 docx 가 있으면 그 경로를 안내한다.
        ext = os.path.splitext(target)[1].lower()
        if ext in (e.get("no_ext") or []):
            sib = os.path.splitext(target)[0] + ".docx"
            skipped.append((e["name"], "%s 를 못 읽는다(형식 미지원) — %s"
                            % (ext, ("옆의 %s 로 다시 돌릴 것" % os.path.basename(sib))
                                    if os.path.isfile(sib) else "빌드한 .docx 로 다시 돌릴 것")))
            continue
        if e.get("lang") == "ko" and ko_share is not None and ko_share < 0.05:
            na.append((e["name"], "영문 문서(한글 %.0f%%) — 국문 전용 검사라 볼 것이 없다" % (100 * ko_share)))
            continue
        if e.get("needs") == "powerpoint" and not have_ppt:
            skipped.append((e["name"], "PowerPoint COM 없음 (Windows + pywin32 필요)"))
            continue
        # --fast: COM/렌더가 필요한 검사를 뺀다. 훅에서 부를 때 쓴다 -- 저장할 때마다
        # 한글·PowerPoint를 띄우면 훅이 느려서 «끄게» 되고, 꺼진 가드는 없는 가드다.
        if fast and e.get("needs"):
            skipped.append((e["name"], "--fast: %s 필요 (수동으로 audit.py 재실행)" % e["needs"]))
            continue
        ## ⭐ 저장된 문체 코퍼스가 있으면 [수동] 을 «자동»으로 승격한다.
        ##    없으면 아래 기존 경로로 떨어져 「목표 저널이 필요해서 안 돌았다」가 인쇄된다.
        corpus_args = None
        if e.get("corpus_auto") and not e.get("auto"):
            corpus_args = _find_style_corpus(target)
        ## 국문 용어 검사 — 목표 저널 코퍼스가 프로젝트에 있으면 함께 넘긴다. 없어도 돈다
        ## (교과서 코퍼스만으로도 보이고, 코퍼스가 아예 없으면 도구가 「검사 못 했다」를 찍는다).
        if e.get("ko_corpus_auto"):
            corpus_args = _find_ko_corpus(target)
        if e.get("terms_auto"):
            corpus_args = _find_leak_terms(target)
        if e.get("pdf_auto"):
            pdf, pdf_why = _find_paper_pdf(target)
            if not pdf:
                manual.append((e["name"], "%s — python %s %s <원문.pdf>"
                               % (pdf_why, e["path"], target)))
                continue
            corpus_args = [pdf]
            print("  (원문 %s — %s)" % (os.path.basename(pdf), pdf_why))
        if corpus_args is None and not e.get("auto"):
            ## 절대경로로 적는다 — CLAUDE 기준 상대경로는 프로젝트 폴더에서 붙여 넣으면 「파일 없음」으로 죽었다
            ## (2026-10-15 한 원고 세션: 「권하는 명령을 그대로 돌렸더니 검사가 안 됐다」).
            cmd = "python -X utf8 %s %s %s" % (e["path"], target, e.get("hint", ""))
            manual.append((e["name"], cmd.strip()))
            continue
        status, out = run_one(e, target, profile, tmpdir,
                              corpus_args or meta.get("extra", {}).get(e["name"]))
        if status == "SKIP-FORMAT":
            ## 이 검사는 «안 돌았다». 통과로도 실패로도 세지 않고 건너뜀에 이유와 함께 남긴다.
            skipped.append((e["name"], "이 파일 형식을 못 읽는다(.docx 전용) — "
                                       "원고를 빌드한 뒤 그 .docx 로 다시 돌릴 것"))
            continue
        if status == "SKIP-TOOL":
            skipped.append((e["name"], out))   # out = 도구가 댄 이유 한 줄
            continue
        if status == "N/A":
            na.append((e["name"], out))
            continue
        if status == "ERROR":
            print("  [ERROR] %s" % e["name"])
            print("        (도구가 죽었다 — 문서의 결함 판정이 아니다. 도구를 고치거나 이유를 적는다)")
            for ln in out.splitlines()[-6:]:
                print("        " + ln)
            errored.append(e["name"])
            continue
        if status == "주의":
            susp_lines = [ln for ln in out.splitlines()
                          if re.match(r"\s*\[의심\]", ln)]
            print("  [주의] %s   — 사람이 볼 후보 %d건" % (e["name"], len(susp_lines)))
            attention.append(e["name"])
            # 후보만 보여준다(전문을 쏟으면 읽지 않게 된다). 전문은 --verbose.
            for ln in (out.splitlines() if verbose else susp_lines):
                print("        " + ln)
            continue
        print("  [%s] %s" % (status, e["name"]))
        if status != "PASS":
            failed.append(e["name"])
        if out and (status != "PASS" or verbose):
            for ln in out.splitlines():
                print("        " + ln)

    for name, why_ in off:
        print("  [OFF]  %-15s %s" % (name, why_))
    for name, why_ in na:
        print("  [N/A]  %-15s %s" % (name, why_))
    for name, why_ in skipped:
        print("  [SKIP] %-15s %s" % (name, why_))
    for name, cmd in manual:
        print("  [수동] %-15s %s" % (name, cmd))

    ran = (len(entries) - len(failed) - len(attention) - len(errored) - len(na)
           - len(skipped) - len(manual) - len(off))
    print("-" * 74)
    print("통과 %d · 주의 %d · 실패 %d · 오류 %d · 해당 없음 %d · 장르상 제외 %d · 건너뜀 %d · 수동 %d"
          % (ran, len(attention), len(failed), len(errored), len(na), len(off), len(skipped), len(manual)))
    if failed:
        print("실패: " + ", ".join(failed))
    if errored:
        print("도구 오류(문서 판정 아님): " + ", ".join(errored))
    if attention:
        # 실패가 아니므로 exit code는 0이다. 그러나 «남은 것이 있다»는 사실은 보여야 한다.
        print("주의(사람이 판정): " + ", ".join(attention))
    # 🔴 [수동]이 [PASS]처럼 읽힌다 — [주의]를 셋째 상태로 만든 것과 «같은 병»의 넷째 상태다.
    #   집계줄이 「통과 8 … 실패 0」으로 시작해 「수동 5」로 끝나므로 눈이 앞만 읽는다.
    #   2026-09-05 한 원고 실측: 원고 감사 결과를 SESSION_LOG 에 «"감사 통과 8·실패 0"»
    #   이라 적었고 «5개가 안 돌았다»는 안 적었다. 그 다섯 중 하나(register)가 바로 그날
    #   놓친 결함(「참인데 방어적으로 읽히는 문장」)을 담당하는 검사였다.
    #   -> exit code 는 건드리지 않는다(다른 호출자가 깨진다). 대신 «마지막 줄»을 뺏는다.
    #      집계 뒤에 이 문장이 오면 「감사 통과」로 요약하기 어렵다. [[core]] §2⑦.
    if manual or skipped or errored:
        left = [n for n, _ in manual] + [n for n, _ in skipped] + errored
        print("⚠ 감사 미완료 — 미실행 %d개: %s" % (len(left), ", ".join(left)))
        print("  이 상태를 「감사 통과」라고 보고하지 않는다. 위 [수동] 명령을 돌리거나,")
        print("  왜 안 돌렸는지를 결과와 «함께» 적는다.")
    shutil.rmtree(tmpdir, ignore_errors=True)
    return 1 if failed or errored else 0


# ---------------------------------------------------------------------------
# --gate review — 「사람에게 넘겨도 되는가」를 한 표로 (2026-10-15 신설)
# ---------------------------------------------------------------------------
# 왜: 한 원고 세션(KHP)이 「피드백 받아도 되는 단계인가」를 참고문헌 원문·국문 문체·장부·규격 검사를 «각각» 돌려
#   손으로 합산했다. 보통 감사(audit)는 [수동]·[SKIP] 을 «미실행»으로 찍고 끝나는데, 넘기기 직전에는 그 미실행이
#   바로 남은 일이다. 이 모드는 ① 보통 감사를 «전부»(--fast 아님) 돌리고 ② [수동] 중 인자를 기계가 찾을 수 있는
#   것은 찾아 돌리며 ③ 프로젝트에 피드백 장부가 있으면 폐쇄 검사도 돌려 ④ 검사마다 한 줄 표와 판정 한 줄을 낸다.
# ⛔ 「못 돎」은 통과가 아니다 — 판정을 «안 됨»으로 만든다. 일부러 넘기는 검사는 --waive 이름=사유(10자 이상)로
#   표에 사유와 함께 남긴다(조용히 빠지는 검사를 만들지 않는다).
# 장르 무관: 무엇을 돌릴지는 REGISTRY 의 장르 라우팅이 정한다. 여기 있는 것은 «인자 찾기»뿐이다.
_GATE_LINE = re.compile(r"^  \[(PASS|FAIL|ERROR)\] (\S+)\s*$")
_GATE_ATT = re.compile(r"^  \[주의\] (\S+)\s+— 사람이 볼 후보 (\d+)건")
_GATE_REST = re.compile(r"^  \[(OFF|SKIP|수동|N/A)\]\s+(\S+)\s+(.*)$")


def _walk_up(target, names, levels=6):
    """대상에서 위로 올라가며 names 중 하나(파일명 또는 glob)가 있는 첫 폴더와 그 경로."""
    import glob as _glob
    d = os.path.abspath(target if os.path.isdir(target) else os.path.dirname(target))
    for _ in range(levels):
        for n in names:
            hit = _glob.glob(os.path.join(d, n))
            if hit:
                return d, hit[0]
        nd = os.path.dirname(d)
        if nd == d:
            break
        d = nd
    return None, None


def _gate_args(name, target):
    """[수동] 검사의 인자를 기계가 찾는다. (인자 목록, 찾은 근거) 또는 (None, 못 찾은 이유)."""
    if name == "absolute_claims":                        # 등록 hint 가 「인자 없음 — 그냥 돌린다」
        return [], "인자 없음"
    if name == "verify_tables":
        if os.path.splitext(target)[1].lower() != ".docx":
            return None, "렌더한 .docx 만 읽는다"
        root, _ = _walk_up(target, ["CLAUDE.md", "*.Rproj"])
        for sub in ("output/tables/publication", "output/tables", "Output/tables/publication", "Output/tables"):
            d = os.path.join(root, sub) if root else None
            if d and os.path.isdir(d):
                return ["--xlsx-dir", d], "표 폴더 %s" % os.path.relpath(d, root)
        return None, "프로젝트에 output/tables 가 없다(--xlsx-dir 를 사람이 정한다)"
    return None, "인자를 사람이 정해야 한다"


## ⭐ 2026-10-30 — 판정을 «적어 둔다». 그날 나는 한 빌드의 판정을 「넘겨도 됨」이라고 보고했는데, 같은 빌드를
##    다시 돌리니 「안 됨」이었다(표면 독자 기록이 그 판보다 오래됐다). 종이는 그 잘못된 보고 뒤에 나갔다.
##    게이트가 자기 판정을 추가전용 장부에 남기면, 「이 빌드의 판정이 무엇이었나」는 기억이 아니라 파일이 답한다.
def _gate_log(target, verdict, fails, notrun, att, waive):
    import datetime
    d = os.path.join(os.path.dirname(os.path.abspath(target)), "calibration")
    try:
        if not os.path.isdir(d):
            os.makedirs(d)
        new = not os.path.isfile(os.path.join(d, "gate_log.tsv"))
        with open(os.path.join(d, "gate_log.tsv"), "a", encoding="utf-8") as f:
            if new:
                f.write("# append-only. 이 파일이 판정의 정본이다 — 보고하기 전에 마지막 줄을 본다.\n")
                f.write("when\tbuild\tverdict\tFAIL\t못 돎\t주의\t면제\n")
            f.write("\t".join([datetime.datetime.now().strftime("%Y-%m-%d %H:%M"),
                               os.path.basename(target), verdict,
                               ",".join(fails) or "-", ",".join(notrun) or "-",
                               ",".join(att) or "-", ",".join(sorted(waive or {})) or "-"]) + "\n")
    except Exception as e:                      # 장부를 못 써도 판정은 이미 화면에 찍혔다
        print("  (판정 장부를 쓰지 못했다: %s)" % e)


def review_gate(target, genre=None, profile=None, verbose=False, waive=None):
    import contextlib
    import io as _io
    waive = dict(waive or {})
    bad_w = [k for k, v in waive.items() if len(v.strip()) < 10]
    if bad_w:
        print("⛔ --waive 사유가 10자 미만이다: %s" % ", ".join(bad_w))
        return 1
    buf = _io.StringIO()
    with contextlib.redirect_stdout(buf):
        audit(target, genre, profile, verbose=False, fast=False)
    out = buf.getvalue()
    m = re.search(r"^장르: (\S+) ", out, re.M)
    if not m:
        print(out)
        print("판정: 안 됨 — 감사가 장르를 정하지 못했다(위 출력)")
        return 1
    genre = m.group(1)
    profile = profile or GENRES[genre]["profile"]
    rows, details, cur = [], {}, None                     # rows: (검사, 상태, 메모)
    for ln in out.splitlines():
        if _GATE_LINE.match(ln):
            st, cur = _GATE_LINE.match(ln).groups()
            rows.append((cur, "못 돎", "도구 오류(traceback) — 문서 판정 아님") if st == "ERROR" else (cur, st, ""))
        elif _GATE_ATT.match(ln):
            cur, n = _GATE_ATT.match(ln).groups()
            rows.append((cur, "주의", "사람이 볼 후보 %s건" % n))
        elif _GATE_REST.match(ln):
            kind, name, why = _GATE_REST.match(ln).groups()
            cur = None
            if kind == "OFF":
                rows.append((name, "제외", "장르상 — " + why.strip()))
            elif kind == "N/A":
                rows.append((name, "해당 없음", why.strip()))
            elif kind == "SKIP":
                rows.append((name, "못 돎", why.strip()))
            else:
                rows.append((name, "수동", why.strip()))
        elif cur and ln.startswith("        "):
            details.setdefault(cur, []).append(ln.strip())
        elif not ln.startswith("        "):
            cur = None
    tmpdir = tempfile.mkdtemp(prefix="audit_gate_")
    final = []
    for name, st, memo in rows:
        if st == "수동":
            extra, why = _gate_args(name, target)
            e = next((x for x in REGISTRY if x["name"] == name and genre in x["genres"]), None)
            if extra is None or e is None:
                final.append((name, "못 돎", "%s — %s" % (why, memo)))
                continue
            s2, o2 = run_one(e, target, profile, tmpdir, extra)
            if s2 in ("SKIP-FORMAT", "SKIP-TOOL"):
                final.append((name, "못 돎", "이 형식을 못 읽는다" if s2 == "SKIP-FORMAT" else o2))
                continue
            if s2 == "N/A":
                final.append((name, "해당 없음", o2))
                continue
            if s2 == "ERROR":
                final.append((name, "못 돎", "도구 오류(traceback) — 문서 판정 아님"))
                details[name] = [l.strip() for l in o2.splitlines()[-6:] if l.strip()]
                continue
            n_s = len(re.findall(r"(?m)^\s*\[의심\]", o2))
            final.append((name, s2, ("자동 인자: %s" % why) +
                          (" · 후보 %d건" % n_s if s2 == "주의" else "")))
            if s2 != "PASS":
                details[name] = [l.strip() for l in o2.splitlines() if l.strip()]
        else:
            final.append((name, st, memo))
    shutil.rmtree(tmpdir, ignore_errors=True)
    ## 피드백 장부 — 프로젝트에 있으면 돈다(연구자가 정한 문장이 지워졌으면 넘기면 안 된다)
    lroot, ledger = _walk_up(target, ["feedback_ledger.csv"])
    if ledger:
        r = subprocess.run([sys.executable, "-X", "utf8", _tool("audit_feedback_closure.py"), "--root", lroot],
                           capture_output=True, text=True, encoding="utf-8", errors="replace")
        o3 = ((r.stdout or "") + (r.stderr or "")).strip()
        final.append(("feedback_ledger", "PASS" if r.returncode == 0 else "FAIL",
                      os.path.relpath(ledger, os.path.dirname(os.path.abspath(target)))))
        if r.returncode != 0:
            details["feedback_ledger"] = [l.strip() for l in o3.splitlines() if l.strip()]
    else:
        final.append(("feedback_ledger", "해당 없음", "위 폴더에 feedback_ledger.csv 없음"))
    ## 표면 독자 검토 — 기계 검사가 못 보는 «이 문장이 여기서 무엇을 하는가»(2026-10-29 신설, 코호트 원고).
    #   블라인드 시험: 지적받은 두 판에 surface_review_prompt_v1.md 로 돌린 독자는 메타 발언·코드명·결과 서술을 잡았지만
    #   제목의 «replication» 은 «경계»로만 봤고, 기계 검사는 그 제목과 각주 변론 둘을 잡았다 — 서로 대신하지 못한다.
    #   기록 = 원고 폴더(또는 calibration/)의 surface_review_*.md 로 원고보다 새것. 없으면 «못 돎» → 판정 «안 됨».
    if genre in ("manuscript", "supplement", "reading"):
        import glob as _glob
        tdir = os.path.dirname(os.path.abspath(target))
        recs = [p for p in _glob.glob(os.path.join(tdir, "surface_review_*.md")) +
                _glob.glob(os.path.join(tdir, "calibration", "surface_review_*.md"))
                if os.path.getmtime(p) >= os.path.getmtime(target)]
        if recs:
            final.append(("surface_review", "PASS", os.path.relpath(max(recs, key=os.path.getmtime), tdir)))
        else:
            final.append(("surface_review", "못 돎", "이 판의 표면 독자 검토 기록이 없다 — agent/tools/surface_review_prompt_v2.md "
                          "의 REVIEWER 부분으로 manuscript-audit 를 블라인드로 두 번 돌려 calibration/surface_review_<판>.md 에 남긴다"))
        ## 요약 표면 해시 — 그 기록이 «이 판의» 초록·결론을 읽은 것인지(2026-10-31 신설, 코호트 원고 저널 전환 밤).
        #   기록을 새 판 이름으로 복사해 두면 위 mtime 검사는 통과한다. 그날 내가 다시 쓴 Conclusions 가 그렇게 세 번 게이트를
        #   지났고 매번 다음 독자가 확정 결함을 잡았다(비교군 누락·Results 에 없는 비율·조건 탈락). 초록+결론의 해시
        #   (agent/tools/summary_hash.py)를 최신 표면 기록의 summary_hash: 줄과 맞춘다. 줄이 없으면 «주의»(옛 기록 호환), 다르면 FAIL.
        if recs:
            try:
                import summary_hash as _sh
                _cur, _got = _sh.digest(target)
                _newest = max(recs, key=os.path.getmtime)
                _seen = re.findall(r"summary_hash:\s*([0-9a-f]{12})", open(_newest, encoding="utf-8").read())
                if not _seen:
                    final.append(("summary_surface", "주의", "최신 표면 기록에 summary_hash: 줄이 없다 — 독자가 «이 판의» 초록·결론을 읽었는지 "
                                  "알 수 없다. python agent/tools/summary_hash.py <판> 의 줄을 기록에 적는다(현재 %s)" % _cur))
                elif _cur in _seen:
                    final.append(("summary_surface", "PASS", "초록·결론 해시 %s = 최신 표면 기록 %s" % (_cur, os.path.basename(_newest))))
                else:
                    final.append(("summary_surface", "FAIL", "초록·결론이 독자가 읽은 뒤 바뀌었다(기록 %s ≠ 현재 %s) — 초록·결론만 보는 확인 독자를 "
                                  "돌리고 그 기록에 새 해시를 적는다" % (_seen[-1], _cur)))
            except Exception as _ex:
                final.append(("summary_surface", "주의", "summary_hash 계산 실패: %s" % str(_ex)[:120]))
    ## 면제 — 사유와 함께 표에 남긴다
    ## 구조 독자 검토 — 서론이 큰 질문에서 목적으로 좁혀지는가, 고찰이 더 큰 그림으로 돌아가는가(2026-10-30 신설).
    #   단서어 린터(audit_flow)는 영문 원고 고찰 문장 64개 중 52개를 분류하지 못했고 «넓이»는 처음부터 안 봤다.
    #   기록 = calibration/structure_review_*.md (원고보다 새것). 원고와 그 «읽는 사본»(totale = reading) — 보충자료엔 서론·고찰이 없다.
    if genre in ("manuscript", "reading"):
        import glob as _glob
        tdir = os.path.dirname(os.path.abspath(target))
        recs = [p for p in _glob.glob(os.path.join(tdir, "structure_review_*.md")) +
                _glob.glob(os.path.join(tdir, "calibration", "structure_review_*.md"))
                if os.path.getmtime(p) >= os.path.getmtime(target)]
        if recs:
            final.append(("structure_review", "PASS", os.path.relpath(max(recs, key=os.path.getmtime), tdir)))
        else:
            final.append(("structure_review", "못 돎", "서론 깔때기·고찰 확장 독자 검토 기록이 없다 — agent/tools/"
                          "structure_review_prompt_v2.md 의 REVIEWER 부분 + funnel_exemplars.py --label <저널> 로 manuscript-audit 를 "
                          "돌려 calibration/structure_review_<판>.md 에 남긴다"))
        ## 표현 독자 검토 — 「그 학계·저널이 안 쓰는 말」(2026-10-30). 빈도 단독은 국문 394건을 못 갈랐다 → 독자가 고르고
        #   corpus_grep.py 가 증거를 댄다. 블라인드 80문장: kprose 가 놓친 어색한 문장 5건을 더 잡았다(합쳐 22/40).
        prec = [p for p in _glob.glob(os.path.join(tdir, "phrase_review_*.md")) +
                _glob.glob(os.path.join(tdir, "calibration", "phrase_review_*.md"))
                if os.path.getmtime(p) >= os.path.getmtime(target)]
        if prec:
            final.append(("phrase_review", "PASS", os.path.relpath(max(prec, key=os.path.getmtime), tdir)))
        else:
            final.append(("phrase_review", "못 돎", "표현 독자 검토 기록이 없다 — agent/tools/phrase_review_prompt_v3.md 의 "
                          "REVIEWER 부분으로 셸을 쓸 수 있는 독자를 돌려 calibration/phrase_review_<판>.md 에 남긴다"))
        ## 인용 구절 독자 검토 — 인용이 달린 «구절»이 원문이 말하는 것인가(2026-10-31 신설, 코호트 원고).
        #   REFERENCE_VERIFICATION 의 CONTENT_OK 와 원문 대조기는 «논문»을 본다. 블라인드 독자가 PDF 30편을 열자 32구절 중 15개가
        #   원문보다 세거나 정의가 달랐고, 셋은 그날 감사 루프에서 내가 고쳐 쓴 문장이었다. 기록이 원고보다 새것이어야 하므로
        #   인용 문장을 고쳐 다시 빌드하면 다시 «못 돎»이 된다 — 그게 요점이다. 인용이 하나도 없는 원고는 해당 없음.
        _txt = ""
        try:
            if target.lower().endswith(".docx"):
                import docx as _docx
                _d = _docx.Document(target)
                _txt = "\n".join(p.text for p in _d.paragraphs)
                _sup = sum(1 for p in _d.paragraphs for r_ in p.runs if r_.font.superscript and r_.text.strip()[:1].isdigit())
            else:
                _txt = open(target, encoding="utf-8", errors="replace").read()
                _sup = len(re.findall(r"\^\d[\d,\u2013-]*\^|\[\d[\d,\u2013 -]*\]", _txt))
        except Exception:
            _sup = 1
        crec = [p for p in _glob.glob(os.path.join(tdir, "citation_review_*.md")) +
                _glob.glob(os.path.join(tdir, "calibration", "citation_review_*.md"))
                if os.path.getmtime(p) >= os.path.getmtime(target)]
        if not _sup:
            final.append(("citation_review", "해당 없음", "인용 번호가 없다"))
        elif crec:
            final.append(("citation_review", "PASS", os.path.relpath(max(crec, key=os.path.getmtime), tdir)))
        else:
            final.append(("citation_review", "못 돎", "이 판의 인용 구절 대조 기록이 없다 — agent/tools/citation_review_prompt_v1.md 의 "
                          "REVIEWER 부분으로 셸을 쓸 수 있는 독자에게 원고와 references/ 를 주고 calibration/citation_review_<판>.md 에 "
                          "남긴다. 인용 문장을 고친 판마다 다시 돌린다"))
    ## 발표자료 표현 독자 검토 — 「이 분야 사람이 슬라이드에 이렇게 쓰는가」(2026-10-31, 연구자 「발표자료 한국어도 중요하잖아」).
    #   한 공모전 덱 피드백 네 라운드에서 버려진 말은 거의 다 내가 지은 라벨·풀 수 없는 약식 메모였고, 사람이 만든 덱 115개(ko_deck)와
    #   국문 학술 산문 어디에도 0건이었다. 기록 = 덱 폴더(또는 calibration/)의 phrase_review_*.md, 덱보다 새것.
    if genre in ("slide", "meeting", "class", "paper", "poster"):
        import glob as _glob
        tdir = os.path.dirname(os.path.abspath(target))
        prec = [p for p in _glob.glob(os.path.join(tdir, "phrase_review_*.md")) +
                _glob.glob(os.path.join(tdir, "calibration", "phrase_review_*.md"))
                if os.path.getmtime(p) >= os.path.getmtime(target)]
        if prec:
            final.append(("phrase_review", "PASS", os.path.relpath(max(prec, key=os.path.getmtime), tdir)))
        else:
            final.append(("phrase_review", "못 돎", "슬라이드 표현 독자 검토 기록이 없다 — deck_text_dump.py 로 글을 뽑고 "
                          "agent/tools/phrase_review_deck_prompt_v1.md 의 REVIEWER 부분으로 셸을 쓸 수 있는 독자를 돌려 "
                          "calibration/phrase_review_<덱>.md 에 남긴다"))
    ## 수리 면적 — 사람이 마지막으로 읽은 판 이후 «내가» 바꾼 문장(2026-10-31 신설, 코호트 원고. 연구자: 「너가 자꾸 고치다가
    #   실수를 새로 만드는걸 잡아야지. 앞으로 하네스에서도 항상 그 위험 강조하고」). 그날 원고의 무거운 결함(곡선 해석이 표와
    #   어긋남, NHANES III 정의, 인용 구절 15/32)은 지도교수가 읽은 판이 아니라 그 뒤 감사 루프에서 내가 고쳐 쓴 문장에서 났다.
    #   reviewed_drift 는 «설명이 있나»만 본다 — 124문장이 전부 설명돼 PASS 였다. 여기서는 «얼마나 많이 바꿨나»를 판정 옆에
    #   늘 찍고, 바뀐 문장 목록을 파일로 남겨 사람과 독자가 그 문장부터 읽게 한다. 20문장 이상이면 «주의»(사람이 볼 후보).
    repair_n = None
    if genre in ("manuscript", "supplement", "reading", "report"):
        try:
            sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
            import audit_reviewed_drift as _rd
            _r = _rd.audit(target)
        except Exception as ex:
            _r = {"state": "err", "err": str(ex)}
        if _r.get("state") == "ok":
            ch = [u for u, _sec in _r["wording"]]
            gone = [u[0] if isinstance(u, tuple) else u for u in _r["removed"]]
            repair_n = len(ch)                      # 사라진 문장은 대개 바뀐 문장의 옛 모습이라 더하지 않는다
            tdir = os.path.dirname(os.path.abspath(target))
            cdir = os.path.join(tdir, "calibration")
            lst = os.path.join(cdir if os.path.isdir(cdir) else tdir,
                               "repair_surface_%s.txt" % os.path.splitext(os.path.basename(target))[0])
            with open(lst, "w", encoding="utf-8") as f:
                f.write("# %s 이후 바뀐 문장 %d · 사라진 문장 %d — 새 결함은 대개 여기서 난다. 이 문장부터 읽는다.\n"
                        % (os.path.basename(_r["build"]), len(ch), len(gone)))
                f.write("\n## 바뀌었거나 새로 쓴 문장\n")
                for u in ch:
                    f.write("- " + u + "\n")
                f.write("\n## 사라진 문장(사람이 읽었던 것)\n")
                for u in gone:
                    f.write("- " + u + "\n")
            memo = "사람이 읽은 %s 이후 바뀐 문장 %d · 사라짐 %d — 목록 %s" % (
                os.path.basename(_r["build"]), len(ch), len(gone), os.path.relpath(lst, tdir))
            final.append(("repair_surface", "주의" if repair_n >= 20 else "PASS", memo))
            if repair_n >= 20:
                details["repair_surface"] = ["[의심] 고친 문장이 많을수록 새 결함이 많다 — 이 목록을 사람이 다시 읽거나, "
                                             "독자에게 «이 문장들만» 따로 주어 원문·결과와 대조시킨다"]
        elif _r.get("state") == "no_baseline":
            final.append(("repair_surface", "해당 없음", "REVIEWED_BASELINE.txt 가 없어 사람이 읽은 뒤 무엇을 바꿨는지 셀 수 없다"))
    final = [(n, "면제", waive[n]) if n in waive and s in ("못 돎", "FAIL", "주의") else (n, s, m_)
             for n, s, m_ in final]
    unknown_w = sorted(set(waive) - {n for n, _, _ in final})
    print("=" * 74)
    print("넘기기 전 검사 (--gate review): %s" % target)
    print("장르: %s" % genre)
    print("-" * 74)
    order = {"FAIL": 0, "못 돎": 1, "주의": 2, "면제": 3, "PASS": 4, "해당 없음": 5, "제외": 6}
    for n, s, m_ in sorted(final, key=lambda x: (order.get(x[1], 9), x[0])):
        print("  %-20s %-7s %s" % (n, s, m_[:110]))
        if s in ("FAIL", "주의") or verbose:
            ds = details.get(n) or []
            if not verbose:                               # 결함 줄을 먼저 — 머리말·진행 줄은 «왜 실패인가»가 아니다
                key = [l for l in ds if re.search(r"FAIL|\[결함\]|\[의심\]|⛔|^- |^\[", l)]
                ds = (key or ds)[:6]
            for l in ds[:40]:
                print("        " + l[:150])
    fails = [n for n, s, _ in final if s == "FAIL"]
    notrun = [n for n, s, _ in final if s == "못 돎"]
    att = [n for n, s, _ in final if s == "주의"]
    print("-" * 74)
    if unknown_w:
        print("⚠ --waive 에 이 장르에 없는 검사 이름: %s" % ", ".join(unknown_w))
    if fails or notrun:
        print("판정: 안 됨 — FAIL %d (%s) · 못 돎 %d (%s)"
              % (len(fails), ", ".join(fails) or "-", len(notrun), ", ".join(notrun) or "-"))
        print("  못 돎은 통과가 아니다. 돌리거나, 일부러 넘기면 --waive 이름=\"사유\" 로 표에 남긴다.")
        if repair_n:
            print("⚠ 수리 위험: 사람이 읽은 판 이후 문장 %d개를 바꿨다." % repair_n)
        _gate_log(target, "안 됨", fails, notrun, att, waive)
        return 1
    print("판정: 넘겨도 됨" + (" — 사람이 볼 후보: %s" % ", ".join(att) if att else ""))
    if repair_n:
        print("⚠ 수리 위험: 사람이 읽은 판 이후 문장 %d개를 바꿨다. 통과는 «그 문장들이 맞다»는 뜻이 아니다." % repair_n)
    _gate_log(target, "넘겨도 됨", fails, notrun, att, waive)
    return 0


def main():
    ap = argparse.ArgumentParser(description="산출물 감사 단일 진입점 (장르 기준)")
    ap.add_argument("files", nargs="*")
    ap.add_argument("--genre", default=None, choices=sorted(GENRES),
                    help="장르를 직접 지정 (추정이 틀렸을 때)")
    ap.add_argument("--profile", default=None, help="폰트 프로파일 강제 (기본은 장르가 정함)")
    ap.add_argument("--list", action="store_true", help="장르 x 검사 지도")
    ap.add_argument("--self-check", action="store_true", help="등록 정합성 확인")
    ap.add_argument("-v", "--verbose", action="store_true", help="통과한 검사의 출력도 표시")
    ap.add_argument("--fast", action="store_true",
                    help="COM/렌더가 필요한 검사를 뺀다 (훅에서 부를 때). 뺀 것은 [SKIP]으로 이름이 남는다")
    ap.add_argument("--gate", choices=["review"], default=None,
                    help="review = 사람에게 넘기기 전 묶음: 전부 돌리고 [수동] 인자를 찾아 돌리고 피드백 장부까지, 한 표와 판정")
    ap.add_argument("--waive", action="append", default=[], metavar='이름="사유"',
                    help="--gate 에서 일부러 넘기는 검사(사유 10자 이상, 표에 남는다). 여러 번 줄 수 있다")
    a = ap.parse_args()

    if a.self_check:
        return self_check()
    if a.list:
        return show_list()
    if not a.files:
        ap.print_help()
        return 0

    rc = 0
    if a.gate:
        waive = dict(w.split("=", 1) for w in a.waive if "=" in w)
        for f in a.files:
            rc |= review_gate(f, a.genre, a.profile, a.verbose, waive)
        return rc
    for f in a.files:
        rc |= audit(f, a.genre, a.profile, a.verbose, a.fast)
    return rc


if __name__ == "__main__":
    # Windows 콘솔은 cp949 라 한글·긴줄표(—)·기호 출력에서 UnicodeEncodeError 로 죽는다.
    # 결과를 다 만들어 놓고 «찍는 순간» 죽으므로, 부르는 쪽에는 도구가 고장난 것처럼 보인다.
    # ⚠ 모듈 최상단이 아니라 여기 두는 이유: 이 파일이 import 되기도 하면 최상단
    #    reconfigure 가 «호출자»의 인코딩을 바꾼다. 스크립트로 실행할 때만 돌게 한다.
    try:
        import sys as _s
        _s.stdout.reconfigure(encoding='utf-8', errors='replace')
        _s.stderr.reconfigure(encoding='utf-8', errors='replace')
    except AttributeError:
        pass
    sys.exit(main())
