# JET(Journal Entry Test) 앱

회사의 재무위험에 맞춰 고위험 분개를 추출하는 앱. 분개장은 기존 `journal_analyzer` 엔진으로 불러온다
(convert_journal → load_data → 회사 preprocess.py → 공통 전처리). 엔진·task_list·회사 py는 고치지 않는다.

> 개발 진행 중 — 1단계(데이터 불러오기·계정그룹·0단계 검증)까지 완료. 시나리오·엑셀 5시트·화면은 다음 단계.

## 실행 (jet_app 폴더에서)

```
python -m jet list                          # 회사 목록 (journal_analyzer 아래 data/current에 분개장이 있는 폴더)
python -m jet inspect --company ds-eco      # 1단계 검증 → output/<회사>/JET_1단계검증_*.xlsx
python -m pytest -q tests                   # 단위 테스트
```

## 폴더

| 경로 | 내용 |
|---|---|
| `jet/io/engine_adapter.py` | 기존 엔진 호출. 당기(data/current) 행만 사용 |
| `jet/io/normalize.py` | 표준 라인 테이블. 전표키는 엔진의 `전표그룹키`, 음수 금액은 반대편으로 옮겨 판정 |
| `jet/groups/rules.yaml` | 계정그룹 29개 자동 배정 규칙(위에서부터 첫 일치). 더존 숫자 코드만 코드 범위 적용 |
| `jet/checks/integrity.py` | 0단계 검증: 차대 일치, 전표번호 결번, 기간·결산일 |
| `jet/calendar_kr.py` | 휴일: 주말 + 양력 고정 공휴일 + `config/holidays.xlsx`(설·추석·대체공휴일은 여기에) |
| `profiles/<회사>.json` | 회사별 설정(질문 답변·파라미터·계정그룹 수정분) — git 제외 |
| `output/<회사>/` | 결과 엑셀 — git 제외 |

## 범위에서 뺀 것 (2026-12-21 결정)

원장 기반 시나리오(팩 I, C10, D05, D12, E12, F07, D03 체류)와 원장 대사, 입력자·승인자·수기 구분이 필요한
A03·A11, 별도 자료가 필요한 A12·A15·E13·G04, 결산 후 분개장이 필요한 B03·C04·E06,
기존 앱과 겹치는 A09(라운드 금액)·F01(특수관계자). A02·A04는 분개장에 작성일·작성자 열이 있을 때만 실행.
