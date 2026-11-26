"""
평가용 테스트 문서 생성기 (모두 가상 데이터)
 - 민원 처리 결과 보고서 8개, 정보공개/민원 신청서 6개, 위원회 참석자 명단 6개 = 20개
 - Word(docx)로 만든 뒤 LibreOffice로 PDF 변환 (실제 기관 문서가 HWP/Word → PDF로 만들어지는 경로와 비슷)
 - 정답표 answer_key.json: 문서별로 가려야 할 값(mask), 공개해야 할 값(keep)
   * mask 중 limit=True 는 계획서에서 '범위 밖'으로 정한 항목 (문장 속 이름, 유선전화)

사용법: python make_testdocs.py   → testdocs/*.pdf, testdocs/answer_key.json
"""
import json
import os
import random
import subprocess
import glob

from docx import Document
from docx.oxml.ns import qn
from docx.shared import Pt

R = random.Random(2026)
OUT = "testdocs"

SUR = list("김이박최정강조윤장임한오서신권황안송류홍") + ["남궁", "제갈"]
GIVEN = ["민준", "서연", "도윤", "하은", "지호", "수빈", "예준", "지우", "현우", "유진",
         "승민", "가은", "태윤", "소율", "정훈", "미경", "영수", "순자", "은지", "재원"]
DEPTS = ["주차관리과", "민원봉사과", "도시계획과", "환경위생과", "건축과", "교통행정과"]
ROADS = [("서울특별시", "은평구", "통일로"), ("서울특별시", "마포구", "월드컵로"),
         ("경기도", "고양시 덕양구", "화중로"), ("부산광역시", "해운대구", "센텀중앙로"),
         ("인천광역시", "남동구", "인하로"), ("경기도", "성남시 분당구", "판교역로"),
         ("대구광역시", "수성구", "달구벌대로"), ("광주광역시", "북구", "용봉로")]
TOPICS = ["아파트 앞 불법주차 단속 요청", "야간 공사 소음 민원", "도로 파손 보수 요청",
          "쓰레기 무단투기 단속 요청", "가로등 고장 신고", "불법 현수막 철거 요청",
          "공원 내 흡연 단속 요청", "버스정류장 시설 개선 요청"]

used = set()
def name():
    while True:
        n = R.choice(SUR) + R.choice(GIVEN)
        if n not in used:
            used.add(n)
            return n

def phone(hyphen=True):
    a, b = R.randint(1000, 9999), R.randint(1000, 9999)
    return f"010-{a}-{b}" if hyphen else f"010{a}{b}"

def rrn():
    y, m, d = R.randint(60, 99), R.randint(1, 12), R.randint(1, 28)
    return f"{y:02d}{m:02d}{d:02d}-{R.choice([1, 2])}{R.randint(0, 999999):06d}"

def fake_rrn_like():  # 형식은 같지만 날짜가 될 수 없는 번호 (예: 13월) → 가리면 안 됨
    return f"25{R.choice([13, 14, 15])}{R.randint(1, 28):02d}-{R.randint(1, 4)}{R.randint(0, 999999):06d}"

def addr():
    sido, sgg, road = R.choice(ROADS)
    return f"{sido} {sgg} {road} {R.randint(1, 300)}"

def email(n):
    return f"user{R.randint(100, 999)}@example.com"

def office():
    return f"02-{R.randint(300, 399)}-{R.randint(1000, 9999)}"


def new_doc():
    d = Document()
    st = d.styles["Normal"]
    st.font.name = "Noto Sans CJK KR"
    st.font.size = Pt(10.5)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), "Noto Sans CJK KR")
    return d

def kv_table(d, rows):
    t = d.add_table(rows=len(rows), cols=2)
    t.style = "Table Grid"
    for r, (k, v) in zip(t.rows, rows):
        r.cells[0].text, r.cells[1].text = k, v


def report_doc(i):
    """민원 처리 결과 보고서"""
    d, key = new_doc(), []
    p_name, p_ph, p_rrn, p_addr = name(), phone(R.random() < .7), rrn(), addr()
    staff, st_ph, rec = name(), office(), fake_rrn_like()
    d.add_heading("민원 처리 결과 보고서", 1)
    kv_table(d, [("접수번호", rec), ("민원인", p_name), ("주민등록번호", p_rrn),
                 ("연락처", p_ph), ("주소", p_addr), ("민원내용", TOPICS[i % len(TOPICS)]),
                 ("담당자", f"{R.choice(DEPTS)} {staff} 주무관")])
    key += [("이름", p_name, "mask"), ("주민등록번호", p_rrn, "mask"), ("휴대폰번호", p_ph, "mask"),
            ("주소", p_addr, "mask"), ("이름", staff, "keep"), ("접수번호", rec, "keep"),
            ("사무실번호", st_ph, "keep")]
    d.add_paragraph("처리경과: 현장 확인 결과 이상 없음을 확인하였으며, 관련 자료를 정리하여 조사 결과를 회신함.")
    if i % 2 == 0:   # 추가 신청인 (문장 안 라벨)
        n2, e2 = name(), email(None)
        d.add_paragraph(f"공동 신청인: {n2} (이메일 {e2})")
        key += [("이름", n2, "mask"), ("이메일", e2, "mask")]
    if i % 3 == 0:   # 범위 밖: 라벨 없이 문장 속 이름
        n3 = name()
        d.add_paragraph(f"현장 확인 시 인근 주민 {n3} 씨가 추가 의견을 제시함.")
        key += [("이름", n3, "mask", "limit")]
    d.add_paragraph(f"문의: 담당자 {staff} 주무관 ({st_ph})")
    return d, key


def apply_doc(i):
    """정보공개 청구서 / 민원 신청서"""
    d, key = new_doc(), []
    nm, ph, em, ad = name(), phone(R.random() < .5), email(None), addr()
    d.add_heading(R.choice(["정보공개 청구서", "민원 신청서"]), 1)
    kv_table(d, [("성 명", nm), ("생년월일", f"{R.randint(1960, 2004)}년 {R.randint(1, 12)}월"),
                 ("휴대전화", ph), ("전자우편", em), ("주소", ad),
                 ("청구 내용", f"{R.randint(2023, 2025)}년 {TOPICS[i % len(TOPICS)]} 관련 처리 내역 일체")])
    key += [("이름", nm, "mask"), ("휴대폰번호", ph, "mask"), ("이메일", em, "mask"), ("주소", ad, "mask")]
    if i % 2 == 1:   # 범위 밖: 유선전화
        home = f"031-{R.randint(900, 999)}-{R.randint(1000, 9999)}"
        d.add_paragraph(f"자택 전화: {home}")
        key += [("유선전화", home, "mask", "limit")]
    d.add_paragraph("위와 같이 신청합니다.")
    d.add_paragraph(f"신청인: {nm} (서명)")
    staff = name()
    d.add_paragraph(f"접수 담당자: {R.choice(DEPTS)} {staff}")
    key += [("이름", staff, "keep")]
    return d, key


def roster_doc(i):
    """위원회 참석자 명단 (표의 열 머리글이 라벨)"""
    d, key = new_doc(), []
    d.add_heading(f"제{i + 3}차 {R.choice(['도시계획', '교통안전', '환경개선'])}위원회 참석자 명단", 1)
    n = R.randint(4, 6)
    t = d.add_table(rows=n + 1, cols=4)
    t.style = "Table Grid"
    for c, h in zip(t.rows[0].cells, ["연번", "성명", "소속", "연락처"]):
        c.text = h
    for r in range(1, n + 1):
        nm, ph = name(), phone()
        vals = [str(r), nm, R.choice(["○○대학교", "시민단체", "○○협회", "주민대표"]), ph]
        for c, v in zip(t.rows[r].cells, vals):
            c.text = v
        key += [("이름", nm, "mask"), ("휴대폰번호", ph, "mask")]
    staff = name()
    d.add_paragraph(f"작성: 간사 {staff} (담당자 {staff} 주무관)")
    key += [("이름", staff, "keep")]
    return d, key


def main():
    os.makedirs(OUT, exist_ok=True)
    answer = {}
    makers = [(report_doc, 8, "report"), (apply_doc, 6, "apply"), (roster_doc, 6, "roster")]
    for fn, cnt, tag in makers:
        for i in range(cnt):
            d, key = fn(i)
            stem = f"{tag}_{i + 1:02d}"
            d.save(os.path.join(OUT, stem + ".docx"))
            answer[stem + ".pdf"] = [
                {"type": k[0], "value": k[1], "expect": k[2], "limit": len(k) > 3} for k in key]
    subprocess.run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", OUT]
                   + sorted(glob.glob(os.path.join(OUT, "*.docx"))),
                   check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    for f in glob.glob(os.path.join(OUT, "*.docx")):
        os.remove(f)
    with open(os.path.join(OUT, "answer_key.json"), "w", encoding="utf-8") as fp:
        json.dump(answer, fp, ensure_ascii=False, indent=1)
    total = sum(len(v) for v in answer.values())
    print(f"테스트 문서 {len(answer)}개, 정답 항목 {total}개 → {OUT}/")


if __name__ == "__main__":
    main()
