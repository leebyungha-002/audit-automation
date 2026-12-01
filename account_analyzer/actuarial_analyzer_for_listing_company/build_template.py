"""빈 입력 템플릿(input_data/actuarial_template.xlsx) 생성 스크립트.

실행: python build_template.py
보통은 템플릿이 필요 없다 — 계리보고서 PDF를 input_data에 넣고
`python actuarial_review.py --pdf <파일명> --company <회사>` (또는 런처에서 PDF 선택)로 실행하면
actuarial_<회사>_information_fy<연도>.xlsx 가 자동 생성된다.
PDF 자동 추출이 안 되는 계리법인 보고서라면 이 템플릿을 복사해 '보고서값' 시트를 수기로 채운다
(시트 규칙은 '작성안내' 시트 참고).
"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

from actuarial_review import INPUT_DIR, write_info_file  # noqa: E402

if __name__ == "__main__":
    os.makedirs(INPUT_DIR, exist_ok=True)
    path = os.path.join(INPUT_DIR, "actuarial_template.xlsx")
    if os.path.exists(path):
        os.remove(path)
    write_info_file(path, report_rows=[])
    print(f"템플릿 생성: {path}")
