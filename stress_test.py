"""
변형 시험: 규칙을 만들 때 예상하지 않은 표기 변형 12가지로 한계를 확인 (가상 데이터)
사용법: python stress_test.py
"""
import os
import re
import subprocess

import pymupdf
from docx import Document
from docx.oxml.ns import qn

from pii_masker import mask_pdf

CASES = [  # (설명, 문서에 들어갈 줄, 가려야 할 값)
    ("휴대폰 공백 구분", "연락처: 010 2345 6789", "010 2345 6789"),
    ("휴대폰 점 구분", "연락처: 010.2345.6790", "010.2345.6790"),
    ("주민번호 하이픈 없음", "주민등록번호: 9001011234568", "9001011234568"),
    ("주민번호 뒷자리 일부 가림", "주민등록번호: 900101-1******", "900101-1"),
    ("이메일 대문자·하위도메인", "E-mail: Hong.GD@mail.example.co.kr", "Hong.GD@mail.example.co.kr"),
    ("지번 주소", "주소: 서울특별시 은평구 불광동 123-4", "불광동 123-4"),
    ("주소 약칭(서울시)", "주소: 서울시 은평구 통일로 684", "통일로 684"),
    ("라벨 변형(청구인)", "청구인: 김하늘", "김하늘"),
    ("라벨 변형(보호자)", "보호자 성함: 박서준", "박서준"),
    ("라벨+호칭 붙음", "민원인 최지아님께서 요청", "최지아"),
    ("외자 이름 + 복성", "성명: 남궁 민", "남궁 민"),
    ("유선전화 라벨", "연락처: 031-987-6543", "031-987-6543"),
]


def main():
    os.makedirs("stress", exist_ok=True)
    d = Document()
    st = d.styles["Normal"]
    st.font.name = "Noto Sans CJK KR"
    st.element.rPr.rFonts.set(qn("w:eastAsia"), "Noto Sans CJK KR")
    d.add_heading("변형 시험 문서 (가상 데이터)", 1)
    for _, line, _ in CASES:
        d.add_paragraph(line)
    d.save("stress/stress.docx")
    subprocess.run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", "stress", "stress/stress.docx"],
                   check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    mask_pdf("stress/stress.pdf", "stress/stress_masked.pdf")
    out = re.sub(r"\s+", "", "".join(p.get_text() for p in pymupdf.open("stress/stress_masked.pdf")))
    ok = 0
    for desc, _, val in CASES:
        gone = re.sub(r"\s+", "", val) not in out
        ok += gone
        print(f"  {'○ 가림' if gone else '× 놓침'}   {desc}")
    print(f"\n  변형 {len(CASES)}가지 중 {ok}가지 처리")


if __name__ == "__main__":
    main()
