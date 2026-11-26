"""
성능 평가: 테스트 문서 20개를 마스킹하고 정답표(answer_key.json)와 비교
  - 탐지율(재현율) : 가려야 할 값 중 결과 파일에서 사라진 비율
  - 정밀도         : 프로그램이 가린 것 중 실제로 가려야 했던 것의 비율
  - 공개 유지      : 공개해야 할 값(담당 공무원 이름, 접수번호 등)이 남아 있는 비율
  - 잔존           : 가렸다고 기록했는데 결과 파일 텍스트에 남은 값의 수
  - 가짜 마스킹 비교: 검은 박스만 덮은 PDF vs 이 프로그램 결과에서 박스 아래 텍스트가 나오는지

사용법: python evaluate.py   (먼저 python make_testdocs.py 실행)
"""
import json
import os
import re
import time

import pymupdf

from pii_masker import check_fake_masking, detect_page, mask_pdf

SRC, OUT, FAKE = "testdocs", "masked", "fake_masked"
sq = lambda s: re.sub(r"\s+", "", s)


def make_fake_masked(src, dst):
    """사람이 흔히 하는 실수 재현: 검은 사각형을 위에 그리기만 하고 텍스트는 그대로 둠"""
    doc = pymupdf.open(src)
    for page in doc:
        for h in detect_page(page):
            if h["action"] == "마스킹":
                for r in h["rects"]:
                    page.draw_rect(r, color=(0, 0, 0), fill=(0, 0, 0))
    doc.save(dst)


def main():
    key = json.load(open(os.path.join(SRC, "answer_key.json"), encoding="utf-8"))
    os.makedirs(OUT, exist_ok=True)
    os.makedirs(FAKE, exist_ok=True)

    tp = fn_in = fn_lim = keep_ok = keep_bad = fp_extra = residual = 0
    n_in = n_lim = n_keep = 0
    misses, wrong = [], []
    by_type = {}
    t0 = time.time()

    for fname, items in sorted(key.items()):
        src = os.path.join(SRC, fname)
        dst = os.path.join(OUT, fname.replace(".pdf", "_masked.pdf"))
        _, targets, leftover, _, _ = mask_pdf(src, dst)
        residual += len(leftover)
        out_text = sq("".join(p.get_text() for p in pymupdf.open(dst)))

        mask_vals = {sq(i["value"]) for i in items if i["expect"] == "mask"}
        for t in set(targets):
            if sq(t) not in mask_vals:
                fp_extra += 1
                wrong.append((fname, t, "정답표에 없는 값을 가림"))

        for it in items:
            gone = sq(it["value"]) not in out_text
            bt = by_type.setdefault(it["type"], [0, 0])
            if it["expect"] == "mask":
                bt[1] += 1
                if it["limit"]:
                    n_lim += 1
                    if gone:
                        tp += 1; bt[0] += 1
                    else:
                        fn_lim += 1; misses.append((fname, it["type"], "범위 밖"))
                else:
                    n_in += 1
                    if gone:
                        tp += 1; bt[0] += 1
                    else:
                        fn_in += 1; misses.append((fname, it["type"], "범위 안"))
            else:
                n_keep += 1
                bt[1] += 1
                if gone:
                    keep_bad += 1; wrong.append((fname, it["value"], "공개해야 할 값을 가림"))
                else:
                    keep_ok += 1; bt[0] += 1

        make_fake_masked(src, os.path.join(FAKE, fname.replace(".pdf", "_fake.pdf")))

    elapsed = time.time() - t0
    n_mask = n_in + n_lim
    precision = tp / (tp + fp_extra + keep_bad) if tp else 0

    # 가짜 마스킹 검사
    fake_leak = sum(len(check_fake_masking(os.path.join(FAKE, f.replace(".pdf", "_fake.pdf")))) for f in key)
    real_leak = sum(len(check_fake_masking(os.path.join(OUT, f.replace(".pdf", "_masked.pdf")))) for f in key)

    print("=" * 52)
    print(f" 테스트 문서 {len(key)}개 · 정답 항목 {n_mask + n_keep}개 (가릴 값 {n_mask}, 공개할 값 {n_keep})")
    print("=" * 52)
    print(f" 탐지율(범위 안)    : {n_in - fn_in}/{n_in} = {(n_in - fn_in) / n_in:.1%}")
    print(f" 탐지율(전체)       : {tp}/{n_mask} = {tp / n_mask:.1%}   ← 범위 밖 {n_lim}개 포함")
    print(f" 정밀도             : {precision:.1%}   (잘못 가린 것 {fp_extra + keep_bad}건)")
    print(f" 공개 유지          : {keep_ok}/{n_keep} = {keep_ok / n_keep:.1%}")
    print(f" 잔존(재추출 검증)  : {residual}건")
    print(f" 처리 시간          : {elapsed:.1f}초 (문서당 {elapsed / len(key):.2f}초, 가짜 마스킹 생성 포함)")
    print("-" * 52)
    print(" 유형별 정확도")
    for t, (ok, tot) in sorted(by_type.items(), key=lambda x: -x[1][1]):
        print(f"   {t:<8} {ok:>3}/{tot:<3} {ok / tot:.0%}")
    print("-" * 52)
    print(f" 가짜 마스킹(박스만 덮음) PDF : 박스 아래에서 텍스트 {fake_leak}곳 복구됨")
    print(f" 이 프로그램 결과 PDF         : 박스 아래에서 텍스트 {real_leak}곳 복구됨")
    print("-" * 52)
    print(" 놓친 항목:")
    for f, t, why in misses:
        print(f"   {f:<15} {t:<6} ({why})")
    if wrong:
        print(" 잘못 가린 항목:")
        for f, v, why in wrong:
            print(f"   {f:<15} {why}")


if __name__ == "__main__":
    main()
