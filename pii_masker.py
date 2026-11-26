"""
정보공개 문서 개인정보 자동 마스킹 프로그램
------------------------------------------------
텍스트 기반 PDF에서 개인정보를 찾아 '텍스트 자체를 삭제'하고,
저장한 결과 파일을 다시 읽어 제대로 지워졌는지 검증한다.

사용법
  python pii_masker.py mask  입력.pdf [입력2.pdf ...] -o 출력폴더
  python pii_masker.py check 검사할.pdf          # 가짜 마스킹(박스만 덮음) 검사

필요 라이브러리: PyMuPDF  (pip install pymupdf)
"""
import argparse
import csv
import os
import re
import sys
from datetime import date

import pymupdf

# ─────────────────────────────────────────────
# 1. 탐지 규칙
# ─────────────────────────────────────────────

# (1) 확정 패턴: 형식이 정해진 개인정보 → 자동 마스킹
SIDO = r"[가-힣]+(?:특별시|광역시|특별자치시|특별자치도|도|시)"          # 시·도 (서울시 같은 약칭 포함)
PATTERNS = {
    # 하이픈 없는 13자리, 뒷자리 일부를 *로 가린 형태까지 (날짜 검사로 다른 숫자와 구분)
    "주민등록번호": re.compile(r"(?<!\d)\d{6}-?[1-8](?:\d{6}|\*{6})(?![\d*])"),
    # 구분자: 하이픈 / 점 / 공백 / 없음
    "휴대폰번호": re.compile(r"(?<!\d)01[016789][-. ]?\d{3,4}[-. ]?\d{4}(?!\d)"),
    # 지역번호 유선전화 (기관 대표·담당자 번호는 아래에서 공개 유지 판단)
    "유선전화": re.compile(r"(?<![\d-])0(?:2|[3-6][1-5])[-. )]\d{3,4}[-. ]\d{4}(?!\d)"),
    "이메일": re.compile(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}"),
    "주소": re.compile(
        SIDO + r"\s+[가-힣]+(?:시|군|구)\s+(?:[가-힣]+구\s+)?"     # 시·도 + 시·군·구 (+ 일반구)
        r"(?:[가-힣0-9]+(?:로|길)\s*\d+(?:-\d+)?"                   # 도로명 + 건물번호
        r"|[가-힣0-9]+(?:동|리|가)\s*\d+(?:-\d+)?)"                 # 또는 지번 주소
    ),
}

# 기관 번호로 보는 문맥: 이 단어가 번호 바로 앞(40자 이내)에 있으면 공개 유지
ORG_PHONE_CONTEXT = re.compile(r"(담당자|담당|문의|대표전화|주무관|팀장|과장)[^\n]{0,40}$")

# (2) 이름: '어떤 라벨 뒤에 적혔는가'로 판단
PRIVATE_LABELS = ["민원인", "신청인", "청구인", "신고인", "보호자", "대리인", "수령인",
                  "성명", "성함", "작성자", "이름", "대표자"]                # 비공개
PUBLIC_LABELS = ["담당자", "담당공무원", "처리자"]                         # 공개 (정보공개법 제9조①6호 라목)

SURNAMES_2 = ["남궁", "제갈", "선우", "황보", "독고", "사공", "서문"]
SURNAMES_1 = set(
    "김이박최정강조윤장임한오서신권황안송류전홍고문양손배백허유남심노하곽성차주우구민진나지엄채원천방공현함변염여추도소석선설마길연위표명기반왕금옥육인맹제모탁국어은편용예봉경봉사부가복태목형피두감음빈동온호범좌"
)

def _label_regex(labels):
    # 라벨 글자 사이 공백 허용("성 명"), 라벨 연속 허용("보호자 성함"), 구분자(:) 선택, 부서명 선택
    one = "|".join(r"\s*".join(map(re.escape, l)) for l in sorted(labels, key=len, reverse=True))
    surn2 = "|".join(SURNAMES_2)
    return re.compile(
        rf"(?P<label>(?:{one})(?:\s*(?:{one}))*)\s*[:：]?\s*"
        r"(?:[가-힣]+(?:과|팀|실|국|부|센터)\s+)?"
        rf"(?P<name>(?:{surn2})\s?[가-힣]{{1,2}}|[가-힣]{{2,4}})"     # 복성 + 외자("남궁 민") 포함
        r"(?=님|씨|께|[^가-힣]|$)"                                    # 뒤에 호칭이 붙어도 이름만
    )

LABEL_NAME = _label_regex(PRIVATE_LABELS + PUBLIC_LABELS)
ALL_LABELS = PRIVATE_LABELS + PUBLIC_LABELS


def is_valid_birthdate(rrn: str) -> bool:
    """주민번호 앞 6자리가 실제 날짜가 될 수 있는지 (뒤 첫자리로 세기 결정)"""
    rrn = rrn.replace("-", "")
    yy, mm, dd, g = int(rrn[0:2]), int(rrn[2:4]), int(rrn[4:6]), int(rrn[6])
    century = 1900 if g in (1, 2, 5, 6) else 2000
    try:
        date(century + yy, mm, dd)
        return True
    except ValueError:
        return False


# 성씨 글자로 시작하지만 이름이 아닌 서식 항목명 (표 머리글·라벨 오탐 방지)
NOT_NAMES = {
    "소속", "연락처", "연번", "주소", "직위", "직급", "서명", "성명", "이름", "전화", "전화번호",
    "휴대전화", "전자우편", "이메일", "생년월일", "주민등록번호", "비고", "부서", "기관", "담당",
    "신청", "청구", "내용", "접수", "처리", "결과", "일시", "장소", "구분", "회신", "정보",
    "주민대표", "시민단체", "간사", "위원", "위원장", "주무관", "대표", "본인", "대리인", "성함",
}


def looks_like_name(s: str) -> bool:
    s = re.sub(r"\s+", "", s)
    if s in NOT_NAMES:
        return False
    if any(s.startswith(x) for x in SURNAMES_2):
        return len(s) in (3, 4)
    return s[0] in SURNAMES_1 and len(s) in (2, 3, 4)


def normalize_label(lbl: str) -> str:
    return re.sub(r"\s+", "", lbl)


def preview(value: str) -> str:
    """리포트에 원문을 남기지 않도록 일부만 표시 (리포트 자체가 유출 경로가 되지 않게)"""
    v = value
    if len(v) <= 2:
        return v[0] + "*"
    if len(v) <= 4:
        return v[0] + "*" * (len(v) - 2) + v[-1]
    keep = max(2, len(v) // 4)
    return v[:keep] + "*" * (len(v) - 2 * keep) + v[-keep:]


# ─────────────────────────────────────────────
# 2. 페이지 텍스트 → 탐지
# ─────────────────────────────────────────────

def page_words(page):
    """단어 단위로 텍스트와 위치를 얻고, 단어를 공백으로 이어 붙인 문자열과 위치 색인을 만든다."""
    words = page.get_text("words", sort=True)   # (x0,y0,x1,y1, word, block, line, wno)
    text, spans = "", []
    for w in words:
        start = len(text)
        text += w[4]
        spans.append((start, len(text), pymupdf.Rect(w[:4]), w[4]))
        text += " "
    return text, spans


def rects_for_span(page, spans, a, b):
    """문자열 구간 [a,b)에 해당하는 실제 좌표 사각형들"""
    rects = []
    for s, e, r, word in spans:
        if e <= a or s >= b:
            continue
        lo, hi = max(a, s) - s, min(b, e) - s
        if lo == 0 and hi == len(word):
            rects.append(r)
        else:  # 단어 일부만 해당 (예: "(연락처" 의 괄호, "홍길동," 의 쉼표)
            part = word[lo:hi]
            found = page.search_for(part, clip=r + (-1, -1, 1, 1))
            rects.extend(found if found else [r])
    return rects


def detect_page(page):
    """한 페이지에서 탐지 결과 리스트 반환: dict(type, value, action, rule, rects)"""
    text, spans = page_words(page)
    hits = []

    # (1) 확정 패턴
    for kind, pat in PATTERNS.items():
        for m in pat.finditer(text):
            val = m.group()
            if kind == "주민등록번호" and not is_valid_birthdate(val):
                hits.append(dict(type=kind, value=val, action="제외", rule="생년월일 아님", rects=[]))
                continue
            if kind == "유선전화" and ORG_PHONE_CONTEXT.search(text[max(0, m.start() - 60):m.start()]):
                hits.append(dict(type=kind, value=val, action="공개 유지", rule="기관·담당자 번호", rects=[]))
                continue
            hits.append(dict(type=kind, value=val, action="마스킹", rule=f"{kind} 패턴",
                             rects=rects_for_span(page, spans, m.start(), m.end())))

    # (2-a) 같은 줄의 라벨 뒤 이름
    for m in LABEL_NAME.finditer(text):
        label, name = normalize_label(m.group("label")), m.group("name")
        if not looks_like_name(name):
            continue
        # 연속 라벨("보호자성함")은 구성 라벨이 모두 공개 라벨일 때만 공개
        parts = re.findall("|".join(sorted(ALL_LABELS, key=len, reverse=True)), label)
        if parts and all(p in PUBLIC_LABELS for p in parts):
            hits.append(dict(type="이름", value=name, action="공개 유지",
                             rule=f"공개 라벨 '{label}'", rects=[]))
        else:
            hits.append(dict(type="이름", value=name, action="마스킹",
                             rule=f"비공개 라벨 '{label}'",
                             rects=rects_for_span(page, spans, m.start("name"), m.end("name"))))

    # (2-b) 표의 열 머리글이 라벨인 경우 (참석자 명단 등)
    try:
        tables = page.find_tables().tables
    except Exception:
        tables = []
    for t in tables:
        rows = t.extract()
        # 2열 표(항목명 | 값)는 (2-a) 줄 단위 규칙이 처리 → 목록형 표(3열 이상)만 열 머리글로 판단
        if len(rows) < 2 or t.col_count < 3:
            continue
        header = [normalize_label(c or "") for c in rows[0]]
        for ci, h in enumerate(header):
            if h not in PRIVATE_LABELS and h not in PUBLIC_LABELS:
                continue
            for ri in range(1, len(rows)):
                cell_txt = (rows[ri][ci] or "").strip()
                if not re.fullmatch(r"[가-힣]{2,4}", cell_txt) or not looks_like_name(cell_txt):
                    continue
                cell = t.rows[ri].cells[ci]
                if h in PUBLIC_LABELS:
                    hits.append(dict(type="이름", value=cell_txt, action="공개 유지",
                                     rule=f"공개 열 '{h}'", rects=[]))
                else:
                    r = page.search_for(cell_txt, clip=pymupdf.Rect(cell))
                    hits.append(dict(type="이름", value=cell_txt, action="마스킹",
                                     rule=f"비공개 열 '{h}'", rects=r))

    # 같은 위치를 중복 탐지한 경우 하나만 남김
    uniq, seen = [], set()
    for h in hits:
        key = (h["type"], h["value"], h["action"], tuple(tuple(round(x) for x in r) for r in h["rects"]))
        if key not in seen:
            seen.add(key)
            uniq.append(h)
    return uniq


# ─────────────────────────────────────────────
# 3. 마스킹 + 검증
# ─────────────────────────────────────────────

def squash(s):
    return re.sub(r"\s+", "", s)


def mask_pdf(src, dst):
    doc = pymupdf.open(src)
    report, targets = [], []

    for pno, page in enumerate(doc, 1):
        hits = detect_page(page)
        for h in hits:
            if h["action"] == "마스킹":
                for r in h["rects"]:
                    # 위아래를 조금 줄여 표 테두리 선을 덮지 않게 (글자 중심은 영역 안에 남음)
                    d = r.height * 0.15
                    page.add_redact_annot(pymupdf.Rect(r.x0, r.y0 + d, r.x1, r.y1 - d),
                                          fill=(0, 0, 0))      # 삭제 영역 등록
                targets.append(h["value"])
            report.append([os.path.basename(src), pno, h["type"], preview(h["value"]),
                           h["action"], h["rule"]])
        # 텍스트 자체 삭제 (이미지·표 테두리 선은 건드리지 않음)
        page.apply_redactions(images=pymupdf.PDF_REDACT_IMAGE_NONE,
                              graphics=pymupdf.PDF_REDACT_LINE_ART_NONE)

    doc.set_metadata({})          # 작성자·제목 등 메타데이터 삭제
    doc.del_xml_metadata()
    doc.save(dst, garbage=4, deflate=True, clean=True)
    doc.close()

    # 검증 ①: 가린 값이 결과 파일 텍스트에 남아 있는가
    out = pymupdf.open(dst)
    after = squash("".join(p.get_text() for p in out))
    leftover = sorted({t for t in targets if squash(t) in after})
    # 검증 ②: 결과 파일을 다시 스캔해 새로 탐지되는 개인정보가 있는가
    rescan = [h for p in out for h in detect_page(p) if h["action"] == "마스킹"]
    meta_left = {k: v for k, v in out.metadata.items() if v and k not in ("format", "encryption")}
    out.close()
    return report, targets, leftover, rescan, meta_left


# ─────────────────────────────────────────────
# 4. 가짜 마스킹 검사: 검은 박스 아래 텍스트가 남아 있는가
# ─────────────────────────────────────────────

def check_fake_masking(path):
    doc = pymupdf.open(path)
    found = []
    for pno, page in enumerate(doc, 1):
        boxes = [pymupdf.Rect(d["rect"]) for d in page.get_drawings()
                 if d.get("fill") and max(d["fill"]) < 0.2 and d["rect"].width > 5]
        for a in page.annots() or []:          # 주석으로 덮은 박스도 확인
            if a.colors.get("fill") and max(a.colors["fill"]) < 0.2:
                boxes.append(a.rect)
        for r in boxes:
            hidden = page.get_text("text", clip=r).strip()
            if hidden:
                found.append((pno, hidden))
    doc.close()
    return found


# ─────────────────────────────────────────────
# 5. 실행부
# ─────────────────────────────────────────────

def main():
    ap = argparse.ArgumentParser(description="정보공개 문서 개인정보 자동 마스킹")
    sub = ap.add_subparsers(dest="cmd", required=True)
    m = sub.add_parser("mask", help="PDF 개인정보 마스킹")
    m.add_argument("inputs", nargs="+")
    m.add_argument("-o", "--outdir", default="masked")
    c = sub.add_parser("check", help="가짜 마스킹 검사")
    c.add_argument("inputs", nargs="+")
    a = ap.parse_args()

    if a.cmd == "check":
        bad = 0
        for f in a.inputs:
            res = check_fake_masking(f)
            if res:
                bad += 1
                print(f"[경고] {f}: 검은 박스 아래 텍스트가 남아 있음 {len(res)}곳")
                for pno, t in res:
                    print(f"   p.{pno}  → {t!r}")
            else:
                print(f"[통과] {f}: 가려진 영역 아래 남은 텍스트 없음")
        sys.exit(1 if bad else 0)

    os.makedirs(a.outdir, exist_ok=True)
    rows, problems = [], 0
    for f in a.inputs:
        dst = os.path.join(a.outdir, os.path.splitext(os.path.basename(f))[0] + "_masked.pdf")
        report, targets, leftover, rescan, meta = mask_pdf(f, dst)
        rows += report
        n_mask = sum(1 for r in report if r[4] == "마스킹")
        n_keep = sum(1 for r in report if r[4] == "공개 유지")
        status = "통과" if not (leftover or rescan or meta) else "경고"
        problems += status == "경고"
        print(f"[{status}] {os.path.basename(f)}: 마스킹 {n_mask}건, 공개 유지 {n_keep}건"
              f", 잔존 {len(leftover)}건, 재탐지 {len(rescan)}건, 메타데이터 {'없음' if not meta else meta}")
        for v in leftover:
            print(f"   ! 결과 파일에 남은 값: {preview(v)}")

    rpt = os.path.join(a.outdir, "report.csv")
    with open(rpt, "w", newline="", encoding="utf-8-sig") as fp:
        w = csv.writer(fp)
        w.writerow(["파일", "페이지", "유형", "탐지값(일부)", "처리", "근거 규칙"])
        w.writerows(rows)
    print(f"\n검토 리포트: {rpt}  ({len(rows)}행)")
    sys.exit(1 if problems else 0)


if __name__ == "__main__":
    main()
