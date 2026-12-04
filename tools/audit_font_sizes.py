"""
##################################################################
#####  FONT SIZE AUDIT — 만성 소글씨 편향을 검사로              #####
##################################################################

CORE §2①: "글씨를 항상 너무 작게 만든다. 사고 5회, '너무 크다'는 피드백은 단 한 번도 없었다."
산문 규칙으로는 반복해서 깨졌으므로 검사로 옮긴다.

세 가지를 본다 — 셋 다 다른 경로로 글씨를 작게 만든다:

  [RUN]   pptx/docx 안의 실제 글자 크기가 바닥값 미만
  [SCALE] 이미지를 native보다 작게 배치 → **그림 안에 구워진 글씨가 그 비율만큼 줄어든다.**
          11pt로 그린 축 라벨을 0.7배로 넣으면 7.7pt가 된다. XML 검사로도 숫자 대조로도
          안 잡히고, 렌더에서만 보인다.
          ⚠ **native 는 PNG 의 DPI 메타데이터에서 나온다 — 그 값이 «거짓»일 수 있다.**
          2026-09-08 실측: 논문 PDF 에서 꺼낸 출판사 그림이 실제로는 300 dpi(인쇄폭 7.00in)
          인데 메타데이터에 96 이 박혀 있었다. 그러면 native 가 21.9in 으로 읽혀 **어떤
          슬라이드에 놓아도** 축소 배치로 신고된다 — 그림을 줄인 적이 없는데도.
          → SCALE 이 «그 파일의 그림 전부»에 뜨면 먼저 `PIL.Image.open(p).info['dpi']` 를
          확인한다. PDF 에서 꺼낸 그림이면 `page.get_image_rects(xref)` 로 실제 인쇄 폭을
          재서 `im.save(out, dpi=(d, d))` 로 바로잡은 뒤 다시 볼 것.
          «한두 장만» 뜨면 그건 진짜 축소 배치다 — 글씨를 줄이지 말고 그림을 키운다.
          단 «설명용 그림»(장비 사진·부위 지도)은 대체 텍스트를 「설명용 …」으로 시작하게
          두면 바닥이 0.60 으로 낮아진다(pptx 만 — ILLUSTRATION_FLOOR 주석).
          ⭐ 2026-10-15: 배율만으로 FAIL 하지 않는다 — **놓인 크기에서 글자가 몇 pt 인가**를 잰다.
          두 원고 세션이 쪽 폭(6.5in)에 꽉 채운 그림(8in 원본 → 0.75×, 6.89in → 0.94×)을 FAIL 로 받고
          「키워라」는 답을 들었다. 쪽 폭보다 큰 그림은 줄일 수밖에 없으니 배치가 아니라 그림이 문제다.
          그래서 축소 배치를 찾으면 Windows 내장 OCR 로 단어 상자 높이를 재 «놓인 크기의 글자 pt»를 낸다
          (baked_pt — 단어 높이 ≈ 0.77 × 글자 pt, 글꼴 셋 × 7–14pt × 150/300dpi 보정, 0.72–0.82).
            · 그 pt 가 캡션 바닥 미만 → SCALE (FAIL) — 진짜 작은 글씨는 그대로 잡는다
            · 바닥 이상            → redraw (경고) — 「놓일 폭으로 다시 그려라」, 쪽 폭을 채웠으면 그렇게 적는다
            · OCR 을 못 쓰면      → 쪽 폭을 채운 그림만 redraw(잴 수 없다고 적는다), 나머지는 예전대로 SCALE
          이 값은 dpi 메타데이터와 무관하다(px 높이 × 놓인 폭 / px 폭) — 위 「거짓 dpi」에도 맞게 나온다.
  [BAKED] (poster 프로파일만) 제 크기로 놓인 그림 «안» 글자가 바닥 미만 — OCR 로 잰다. 보정·이유는 BAKED_TOL 주석
  [SRC]   R/Python 플롯 소스의 크기 리터럴(cex=, size=, fontsize=)이 바닥값 미만

Usage:
  python tools/audit_font_sizes.py FILE...            # .pptx .docx .R .py
  python tools/audit_font_sizes.py deck.pptx --profile slide-ko
  python tools/audit_font_sizes.py fig.R --min-src 10

프로파일 (pt) — **확장자가 아니라 장르로 고른다.** .pptx라고 다 slide가 아니다:
  slide-ko  본문 16 / 제목 30   한글 슬라이드 (한글은 라틴보다 조밀하다)
  slide-en  본문 14 / 제목 24
  poster    본문 24 / 제목 42   학술대회 포스터 — 벽에서 읽는다
  doc       본문 9  / 제목 11   저널 표·캡션
종료 코드: 위반 시 1

같이 볼 것: `claude-config/skills/pptx-editing/scripts/poster_kit.py`의 `min_font_report()`가
[RUN] 검사를 독립적으로(이 파일을 import하지 않고) 다시 구현하고 있다 — 공개 배포되는 스킬이라
이 사설 도구에 의존할 수 없기 때문이다. **[RUN]의 판정 로직을 바꾸면 그쪽도 봐야 한다.**
장르를 자동으로 고르는 것은 `agent/tools/audit.py`가 한다 — 이 스크립트를 직접 부를 땐 --profile을 꼭 줄 것.
"""

import argparse
import re
import sys
from pathlib import Path

sys.stdout.reconfigure(encoding="utf-8", errors="replace")

PROFILES = {
    "slide-ko": dict(body=16, title=30, caption=13),
    "slide-en": dict(body=14, title=24, caption=10),
    "doc": dict(body=9, title=11, caption=8),
    # 학술대회 포스터는 벽에서 읽는다. slide-ko(본문 16)로 검사하면 18pt 포스터가
    # 그냥 통과한다 — 2026-08-11에 이 프로파일이 없어 실제로 그렇게 돌고 있었다.
    # 바닥값 24는 poster_rules.md의 규칙(kf()의 assert와 같은 값)이다.
    "poster": dict(body=24, title=42, caption=24, baked=True),
}
## [BAKED] 제자리(native) 크기로 놓인 그림 «안» 글자도 잰다 — 포스터만(baked=True).
## 2026-10-31 IMCVP 포스터: 그림을 배치 크기 그대로 저장해 [SCALE] 이 안 돌았고, ggplot th(24)의 축 글씨가
## base−2 = 22pt 였다. 빌더 게이트는 텍스트 상자만, 이 도구는 축소 배치만 봐서 다섯 라운드 검토 동안 아무도 못 잡았다.
## 보정(ragg·Arial·300dpi, 같은 그림 두 판): 24pt 축 글씨 → 22.8 로 읽힘(0.95×) · 22pt → 20.6–21.2(0.94–0.96×).
## OCR_H_PER_PT 가 이 글꼴에서 약 5% 작게 읽으므로 바닥 × BAKED_TOL 아래만 FAIL 한다(0.92 → 24pt 바닥에서 22.1).
## 슬라이드에 켜지 않은 이유: 논문 캡처·스크린숏은 원래 작은 글씨라 오탐이 쏟아진다 — 켜려면 «설명용» 표시부터.
BAKED_TOL = 0.92
## 판 폭의 이 비율보다 좁은 그림(로고·QR·학회 배지)은 안 잰다 — 첫 실물에서 대학 로고의 표어(VERITAS LUX MEA)가 17pt 로 걸렸다.
## 포스터 그림은 단 폭(판의 약 40%)이라 12% 로 갈린다.
BAKED_MIN_W = 0.12
SCALE_FLOOR = 0.95      # native 대비 이 아래로 줄여 배치하면 구워진 글씨가 줄어든다
## «설명용 그림»(장비 사진·측정 부위 지도처럼 청중이 글씨를 «읽지» 않는 그림)은 바닥을 낮춘다.
## 2026-10-01 한 코호트 자료 소개 덱 13장: 연구자가 직접 키워 놓은 fNIRS 장비·ROI 그림이 0.94×·0.87× 로
## FAIL 이 났다 — 데이터 그림의 규칙을 삽화에 그대로 쓴 것이다. 그렇다고 검사에서 빼면 같은 표시로
## 데이터 그림이 숨는다. 그래서 «면제»가 아니라 «바닥을 낮춤»이고, 표시는 그림의 대체 텍스트(alt text,
## p:cNvPr/@descr)가 「설명용」 또는 「illustration」으로 «시작»할 때만 인정한다 — 빌더가 일부러 써야 붙는다.
ILLUSTRATION_FLOOR = 0.60
_ILLUS_RE = re.compile(r"^\s*\[?\s*(설명용|illustration)", re.I)


def _is_illustration(sh):
    try:
        return bool(_ILLUS_RE.match(sh._element.nvPicPr.cNvPr.get("descr") or ""))
    except Exception:
        return False
SRC_FLOOR = 9           # 플롯 소스의 크기 리터럴 바닥값
OCR_H_PER_PT = 0.77     # OCR 단어 상자 높이 / 글자 크기(pt) — 머리말 보정 참조
FILL_TOL = 0.97         # 놓인 폭이 본문 폭의 이만큼 이상이면 「쪽 폭을 채웠다」


def _ocr_word_heights(blob):
    """그림 안 단어 상자 높이(px) 목록. OCR 을 못 쓰면 None."""
    try:
        import asyncio
        from winrt.windows.media.ocr import OcrEngine
        from winrt.windows.globalization import Language
        from winrt.windows.graphics.imaging import BitmapDecoder
        from winrt.windows.storage.streams import InMemoryRandomAccessStream, DataWriter

        async def run():
            st = InMemoryRandomAccessStream()
            w = DataWriter(st)
            w.write_bytes(blob)
            await w.store_async()
            st.seek(0)
            bmp = await (await BitmapDecoder.create_async(st)).get_software_bitmap_async()
            eng = (OcrEngine.try_create_from_language(Language("ko"))
                   or OcrEngine.try_create_from_user_profile_languages())
            r = await eng.recognize_async(bmp)
            return [wd.bounding_rect.height for ln in r.lines for wd in ln.words if len(wd.text) >= 2]
        return asyncio.run(run())
    except Exception:
        return None


def baked_pt(blob, px_w, placed_in):
    """놓인 크기에서 그림 안 글자의 pt(작은 쪽 25% 분위). 단어가 3개 미만이거나 OCR 이 없으면 None.
    px 높이 × (놓인 폭 / px 폭) 이라 dpi 메타데이터가 거짓이어도 맞다."""
    hs = _ocr_word_heights(blob)
    if not hs or len(hs) < 3 or not px_w:
        return None
    hs = sorted(hs)
    q = hs[len(hs) // 4]
    return q * 72.0 * placed_in / px_w / OCR_H_PER_PT


def judge_scale(blob, px_w, placed, nat, floor_pt, text_widths=(), where="body", label="image"):
    """축소 배치 하나를 판정해 (where, kind, msg) 를 돌려준다. kind: SCALE(위반) · redraw(경고)."""
    ratio = placed / nat
    fill = next((w for w in text_widths if FILL_TOL * w <= placed <= 1.02 * w), None)
    pt = baked_pt(blob, px_w, placed)
    head = f"{label} placed at {ratio:.2f}× native ({placed:.2f}in vs {nat:.2f}in)"
    fill_s = f" · 본문 폭 {fill:.2f}in 을 채웠다" if fill else ""
    if pt is not None and pt < floor_pt:
        return (where, "SCALE", f"{head} — 놓인 크기에서 글씨 ≈{pt:.1f}pt < {floor_pt}pt{fill_s}"
                + (" (그림을 놓일 폭으로 다시 그려라)" if fill else ""))
    if pt is not None:
        return (where, "redraw", f"{head} — 글씨 ≈{pt:.1f}pt (바닥 {floor_pt}pt 이상){fill_s}. "
                                 f"놓일 폭으로 다시 그리면 원래 크기로 들어간다")
    if fill:
        return (where, "redraw", f"{head}{fill_s} — 글씨 크기는 잴 수 없다(OCR 없음): 렌더로 확인")
    return (where, "SCALE", f"{head} — 구워진 글씨가 그만큼 줄어든다")


def audit_pptx(path, floors):
    from pptx import Presentation
    from pptx.util import Emu
    out = []
    prs = Presentation(path)
    for i, slide in enumerate(prs.slides, 1):
        for sh in slide.shapes:
            if sh.shape_type == 13 and sh.image is not None:      # PICTURE
                try:
                    nat_w = sh.image.size[0] / (sh.image.dpi[0] or 300)
                    placed = Emu(sh.width).inches
                    illus = _is_illustration(sh)
                    floor = ILLUSTRATION_FLOOR if illus else SCALE_FLOOR
                    if nat_w and placed / nat_w < floor:
                        if illus:
                            out.append((f"slide {i}", "SCALE", f"{sh.name!r} placed at "
                                        f"{placed / nat_w:.2f}× native (설명용 그림 바닥 0.60 도 밑돈다)"))
                        else:
                            out.append(judge_scale(sh.image.blob, sh.image.size[0], placed, nat_w,
                                                   floors["caption"], where=f"slide {i}", label=repr(sh.name)))
                    elif floors.get("baked") and not illus and placed >= BAKED_MIN_W * Emu(prs.slide_width).inches:
                        pt = baked_pt(sh.image.blob, sh.image.size[0], placed)
                        if pt is not None and pt < floors["caption"] * BAKED_TOL:
                            out.append((f"slide {i}", "BAKED", f"{sh.name!r} 그림 안 글씨 ≈{pt:.1f}pt "
                                        f"(OCR, 바닥 {floors['caption']}pt — 이 도구의 24pt 실측 ≈22.8) — "
                                        "그림 스크립트의 글자 크기를 키워라(ggplot 축 글씨는 base_size−2)"))
                except Exception:
                    pass
            # ⚠ 2026-09-30: run 크기만 보던 판은 크기를 «문단 기본값(pPr/defRPr)»에 두는 빌더(kit_mono)의
            #   글자를 거의 다 건너뛰었고, 표 셀은 아예 안 봤다 — 12pt 참고문헌이 13pt 바닥값을 «통과»했다.
            #   run 크기가 없으면 문단 기본값을 쓰고, 표 셀도 같은 규칙으로 본다.
            frames = []
            if sh.has_text_frame:
                frames.append(sh.text_frame)
            if getattr(sh, "has_table", False):
                frames += [c.text_frame for row in sh.table.rows for c in row.cells]
            for p in (p for tf in frames for p in tf.paragraphs):
                for r in p.runs:
                    size = r.font.size or p.font.size
                    if size is None or not r.text.strip():
                        continue
                    pt = size.pt
                    # 두 층으로 나눈다. 캡션 바닥값 미만 = 위반. 그 사이 = 캡션이라면 의도일
                    # 수 있으므로 경고만 — 한 층으로 재면 의도한 캡션까지 전부 신고해
                    # 목록이 신뢰를 잃는다.
                    if pt < floors["caption"]:
                        out.append((f"slide {i}", "RUN",
                                    f"{pt:g}pt < {floors['caption']}pt — {sh.name!r}: "
                                    f"{r.text.strip()[:45]!r}"))
                    elif pt < floors["body"]:
                        out.append((f"slide {i}", "warn",
                                    f"{pt:g}pt < body {floors['body']}pt — {sh.name!r}: "
                                    f"{r.text.strip()[:40]!r} (캡션이면 의도일 수 있음)"))
    return out


def audit_docx(path, floors):
    from docx import Document
    from docx.shared import Emu
    out = []
    doc = Document(path)
    seen = set()
    for para in doc.paragraphs:
        for r in para.runs:
            if r.font.size is None:
                continue
            pt = r.font.size.pt
            if pt < floors["caption"] and (pt, r.text[:20]) not in seen:
                seen.add((pt, r.text[:20]))
                out.append(("body", "RUN", f"{pt:g}pt < {floors['caption']}pt — "
                                           f"{r.text.strip()[:45]!r}"))
    for t_i, tbl in enumerate(doc.tables, 1):
        for row in tbl.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    for r in para.runs:
                        if r.font.size is not None and r.font.size.pt < floors["caption"]:
                            key = (t_i, r.font.size.pt)
                            if key in seen:
                                continue
                            seen.add(key)
                            out.append((f"table {t_i}", "RUN",
                                        f"{r.font.size.pt:g}pt < {floors['caption']}pt"))
    text_widths = [Emu(s.page_width - s.left_margin - s.right_margin).inches for s in doc.sections
                   if s.page_width and s.left_margin is not None and s.right_margin is not None]
    for shape in doc.inline_shapes:
        try:
            placed = Emu(shape.width).inches
            # python-docx는 native px를 직접 안 준다 — 관계에서 이미지 바이트를 읽는다
            rid = shape._inline.graphic.graphicData.pic.blipFill.blip.embed
            part = doc.part.related_parts[rid]
            from PIL import Image
            import io
            im = Image.open(io.BytesIO(part.blob))
            dpi = (im.info.get("dpi") or (300, 300))[0] or 300
            nat = im.size[0] / dpi
            if nat and placed / nat < SCALE_FLOOR:
                out.append(judge_scale(part.blob, im.size[0], placed, nat, floors["caption"], text_widths))
        except Exception:
            pass
    return out


SRC_PATTERNS = [
    (re.compile(r"\bcex(?:\.\w+)?\s*=\s*([0-9.]+)"), "cex", 0.9),       # R base: cex는 배율
    (re.compile(r"\bsize\s*=\s*([0-9.]+)"), "size", None),               # ggplot element_text
    (re.compile(r"\bfontsize\s*=\s*([0-9.]+)"), "fontsize", None),       # matplotlib
    (re.compile(r"\bfont_size\s*=\s*([0-9.]+)"), "font_size", None),
    (re.compile(r'"font\.size"\s*:\s*([0-9.]+)'), "font.size", None),
]


def audit_source(path, min_src):
    out = []
    for ln, line in enumerate(path.read_text(encoding="utf-8", errors="replace").splitlines(), 1):
        if line.lstrip().startswith("#"):
            continue
        for pat, label, ratio_floor in SRC_PATTERNS:
            for m in pat.finditer(line):
                v = float(m.group(1))
                if ratio_floor is not None:      # cex는 배율이라 별도 바닥값
                    if v < ratio_floor:
                        out.append((f"line {ln}", "SRC", f"{label}={v:g} < {ratio_floor} (배율)"))
                elif v < min_src:
                    out.append((f"line {ln}", "SRC", f"{label}={v:g} < {min_src}pt"))
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("files", nargs="+")
    ap.add_argument("--profile", default="slide-ko", choices=sorted(PROFILES))
    ap.add_argument("--min-src", type=float, default=SRC_FLOOR)
    a = ap.parse_args()
    floors = PROFILES[a.profile]

    total = 0
    for f in a.files:
        p = Path(f)
        if not p.exists():
            print(f"!! not found: {p}")
            continue
        ext = p.suffix.lower()
        if ext == ".pptx":
            hits = audit_pptx(p, floors)
        elif ext == ".docx":
            hits = audit_docx(p, floors)
        elif ext in (".r", ".py"):
            hits = audit_source(p, a.min_src)
        else:
            print(f"-- skip (unsupported): {p.name}")
            continue
        print(f"\n== {p.name}  [{a.profile}] body≥{floors['body']} caption≥{floors['caption']}")
        if not hits:
            print("   OK")
        for where, kind, msg in hits:
            print(f"   {kind:5s} {where:10s} {msg}")
        total += sum(1 for _, k, _ in hits if k not in ("warn", "redraw"))

    print(f"\n{total} violation(s)  (warn = 캡션이면 의도일 수 있음 · redraw = 줄여 넣었지만 글씨는 바닥 이상, "
          f"종료코드에 미포함)")
    print("글씨가 안 들어가면 **줄이지 말고 상자·그림을 키운다** (CORE §2①).")
    return 1 if total else 0


if __name__ == "__main__":
    sys.exit(main())
