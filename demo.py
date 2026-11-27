"""
발표 시연용: python demo.py
Enter를 누를 때마다 다음 단계로 넘어갑니다. (가상 데이터 문서 사용)
"""
import os
import sys

import pymupdf

from evaluate import make_fake_masked
from pii_masker import detect_page, mask_pdf, preview

SRC = os.path.join("testdocs", "report_01.pdf")
MASKED = os.path.join("masked", "report_01_masked.pdf")
FAKE = os.path.join("fake_masked", "report_01_fake.pdf")


def step(title):
    input(f"\n[Enter] ▶ {title}")
    print("=" * 60)


def open_file(path):
    if sys.platform.startswith("win"):
        os.startfile(os.path.abspath(path))
    else:
        print(f"   (파일 위치: {os.path.abspath(path)})")


def under_boxes(path):
    """검은 상자 아래에 남은 글자 꺼내기 = PDF에서 드래그해 복사하는 것과 같음"""
    page = pymupdf.open(path)[0]
    boxes = [d["rect"] for d in page.get_drawings()
             if d.get("fill") and max(d["fill"]) < 0.2 and d["rect"].width > 5]
    return [page.get_text("text", clip=r).strip() for r in boxes]


def main():
    os.makedirs("masked", exist_ok=True)
    os.makedirs("fake_masked", exist_ok=True)
    print("정보공개 문서 개인정보 자동 마스킹 — 시연")

    step("1. 원본 문서 열기")
    open_file(SRC)
    print(f"원본: {SRC}  (민원 처리 결과 보고서, 가상 데이터)")

    step("2. 개인정보 탐지 — 무엇을 가리고 무엇을 남길지")
    for h in detect_page(pymupdf.open(SRC)[0]):
        print(f"  {h['action']:<6} {h['type']:<7} {preview(h['value']):<16} 근거: {h['rule']}")

    step("3. 마스킹 실행 + 결과 파일 다시 읽어서 검증")
    _, targets, leftover, rescan, meta = mask_pdf(SRC, MASKED)
    print(f"  가린 값 {len(targets)}개 → 결과 파일에 남은 값 {len(leftover)}개, "
          f"재탐지 {len(rescan)}개, 메타데이터 {'없음' if not meta else meta}")
    open_file(MASKED)

    step("4. 비교: 사람이 흔히 하는 방식(검은 박스만 덮기)")
    make_fake_masked(SRC, FAKE)
    open_file(FAKE)
    print("  두 파일은 눈으로 보면 똑같이 가려져 있습니다.")

    step("5. 박스 아래 글자 꺼내보기 (= 드래그해서 복사)")
    fake, real = under_boxes(FAKE), under_boxes(MASKED)
    print(f"  {'박스만 덮은 파일':<20} | 이 프로그램 결과")
    print("  " + "-" * 44)
    for i in range(max(len(fake), len(real))):
        f = fake[i] if i < len(fake) else ""
        r = (real[i] or "(없음)") if i < len(real) else ""
        print(f"  {f.replace(chr(10), ' '):<22} | {r}")
    print(f"\n  박스만 덮은 파일: {sum(1 for x in fake if x)}곳에서 원문이 나옴")
    print(f"  이 프로그램 결과: {sum(1 for x in real if x)}곳")

    print("\n시연 끝.")


if __name__ == "__main__":
    main()
