"""
미공개 변형 시험(holdout): v2 규칙을 완성한 '뒤에' 새로 작성한 변형 12가지.
이 결과를 보고 규칙을 고치지 않는다 → 처음 보는 문서에서의 실력을 추정하는 용도 (가상 데이터)
사용법: python holdout_test.py
"""
import os
import re
import subprocess

import pymupdf
from docx import Document
from docx.oxml.ns import qn

from pii_masker import mask_pdf

CASES = [
    ("하이픈 앞뒤 공백 휴대폰", "연락처 : 010 - 3456 - 7812", "3456"),
    ("괄호 국번 휴대폰", "휴대폰 (010) 4567-8123", "4567-8123"),
    ("공백 섞인 주민번호", "주민번호 900101 - 1234567", "1234567"),
    ("외국인등록번호", "외국인등록번호: 850315-5123456", "850315-5123456"),
    ("시·도 약칭(경기)", "주소: 경기 고양시 덕양구 화중로 104", "화중로 104"),
    ("시·군·구 없는 세종시", "주소: 세종특별자치시 한누리대로 2130", "한누리대로 2130"),
    ("동·호수 상세주소", "주소: 서울특별시 은평구 통일로 684, 101동 202호", "101동 202호"),
    ("목록에 없는 라벨(참고인)", "참고인: 한서윤", "한서윤"),
    ("라벨 뒤 괄호(성명(한글))", "성명(한글): 오민석", "오민석"),
    ("영문 이름", "성명: John Smith", "John Smith"),
    ("이름 뒤 (인)", "신청인 홍길순 (인)", "홍길순"),
    ("붙여 쓴 이메일", "이메일주소:hong_gd@naver.com", "hong_gd@naver.com"),
]


def main():
    os.makedirs("stress", exist_ok=True)
    d = Document()
    st = d.styles["Normal"]
    st.font.name = "Noto Sans CJK KR"
    st.element.rPr.rFonts.set(qn("w:eastAsia"), "Noto Sans CJK KR")
    d.add_heading("미공개 변형 시험 문서 (가상 데이터)", 1)
    for _, line, _ in CASES:
        d.add_paragraph(line)
    d.save("stress/holdout.docx")
    subprocess.run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", "stress", "stress/holdout.docx"],
                   check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    mask_pdf("stress/holdout.pdf", "stress/holdout_masked.pdf")
    out = re.sub(r"\s+", "", "".join(p.get_text() for p in pymupdf.open("stress/holdout_masked.pdf")))
    ok = 0
    for desc, _, val in CASES:
        gone = re.sub(r"\s+", "", val) not in out
        ok += gone
        print(f"  {'○ 가림' if gone else '× 놓침'}   {desc}")
    print(f"\n  처음 보는 변형 {len(CASES)}가지 중 {ok}가지 처리")


if __name__ == "__main__":
    main()
