# -*- coding: utf-8 -*-
"""JET 앱 화면(Streamlit 한 페이지 4단계).

실행: python -m streamlit run app.py [-- --company ds-eco]
사용자 입력은 ① 회사 선택 ② 전체 중요성 ③ 회사 위험 질문 12개. 나머지는 기본값(고급 설정에 접어 둠).
"""
import argparse
import os
import sys

import pandas as pd
import streamlit as st

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from jet import engine, pipeline, profile, risk                     # noqa: E402
from jet.cli import prepare                                         # noqa: E402
from jet.groups.mapper import GROUPS, account_table, attach_groups  # noqa: E402
from jet.io.discover import list_companies                          # noqa: E402
from jet.io.engine_adapter import LoadError                         # noqa: E402

st.set_page_config(page_title='JET 분개 테스트', layout='wide')


def _cli_company():
    ap = argparse.ArgumentParser()
    ap.add_argument('--company', default=None)
    args, _ = ap.parse_known_args(sys.argv[1:])
    return args.company


@st.cache_resource(show_spinner='기존 엔진으로 분개장을 불러오는 중… (큰 회사는 몇 분 걸림)')
def load(company):
    return prepare(company)


def with_overrides(res, overrides):
    """프로필의 계정그룹 수정분을 다시 적용(엔진 재실행 없이)."""
    acc = account_table(res['lines'], overrides)
    return {**res, 'accounts': acc, 'lines': attach_groups(res['lines'], acc)}


st.title('JET(분개 테스트)')
st.caption('회사 재무위험에 맞춰 고위험 분개를 추출합니다. 회사 자료는 이 PC 안에서만 처리합니다.')

# ── ① 파일·검증 ──
st.header('① 회사 선택·데이터 검증')
companies = pd.DataFrame(list_companies())
if companies.empty:
    st.error('journal_analyzer 아래 data/current에 분개장이 있는 회사 폴더가 없습니다.')
    st.stop()
names = companies['회사'].tolist()
default = _cli_company()
company = st.selectbox('회사 폴더', names, index=names.index(default) if default in names else 0)
st.dataframe(companies[companies['회사'] == company], hide_index=True, width='stretch')

if not st.toggle('분개장 불러오기', value=default == company, key=f'load_{company}'):
    st.info('분개장 불러오기를 켜면 기존 journal_analyzer 엔진(변환 → 불러오기 → 회사 전처리 → 공통 전처리)으로 읽습니다.')
    st.stop()
try:
    base = load(company)
except LoadError as e:
    st.error(f'불러오기 실패: {e}')
    st.stop()

prof = profile.load(company)
prof.setdefault('grade_overrides', {})
res = with_overrides(base, prof['group_overrides'])
n = res['normalize']
c1, c2, c3, c4 = st.columns(4)
c1.metric('라인', f'{n["표준 라인 수"]:,}')
c2.metric('전표', f'{n["전표 수"]:,}')
c3.metric('차변 합계', f'{res["lines"]["debit"].sum():,.0f}')
c4.metric('제외 행(합계·이월·일자 없음)', f'{n["제외: 합계·이월 행"] + n["제외: 일자 없음"] + n["제외: 전표키 없음"]:,}')
chk = res['checks']['summary']
if (chk['상태'] == '경고').any():
    st.warning('0단계 검증에 경고가 있습니다(실행은 계속 가능). 결과 요약 시트에 빨간색으로 표시됩니다.')
st.dataframe(chk, hide_index=True, width='stretch')
with st.expander(f'선택 열·표준 테이블 정보 (선택 열: {", ".join(n["선택 열"]) or "없음"})'):
    st.json({k: (v if not isinstance(v, (int, float)) else f'{v:,}') for k, v in n.items()})

acc = res['accounts']
todo = acc[(acc['신뢰도'] == '낮음') | (acc['계정그룹'] == '미분류')]
with st.expander(f'계정그룹 확인 — 미분류·신뢰도 낮음 {len(todo)}개 (전체 {len(acc)}개)', expanded=len(todo) > 0):
    if len(todo):
        edit = st.data_editor(
            todo[['계정코드', '계정과목', '대분류', '중분류', '계정그룹', '배정 근거', '당기 전표 수']],
            column_config={'계정그룹': st.column_config.SelectboxColumn('계정그룹', options=GROUPS + ['미분류'])},
            disabled=['계정코드', '계정과목', '대분류', '중분류', '배정 근거', '당기 전표 수'],
            hide_index=True, width='stretch', key=f'acc_{company}')
        if st.button('계정그룹 수정분 저장'):
            changed = edit[edit['계정그룹'] != todo['계정그룹'].values]
            for r in changed.itertuples(index=False):
                prof['group_overrides'][r.계정코드 or r.계정과목] = r.계정그룹
            profile.save(company, prof)
            st.success(f'{len(changed)}개 저장 — 프로필에 남아 다음 실행에도 적용됩니다.')
            st.rerun()
    else:
        st.write('모든 계정이 자동 배정되었습니다.')
    if prof['group_overrides']:
        st.caption(f'프로필에 저장된 수정분 {len(prof["group_overrides"])}개 적용 중')

# ── ② 회사 위험 ──
st.header('② 중요성·회사 위험')
per = res['checks']['period']
c1, c2 = st.columns(2)
materiality = c1.number_input('전체 중요성(원)', min_value=0, step=1_000_000,
                              value=int(prof['params'].get('materiality') or 0), format='%d')
period_end = c2.date_input('결산일(분개장 마지막 달 말일 자동 설정, 수정 가능)',
                           value=pd.Timestamp(prof['params'].get('period_end') or per['결산일(자동)']).date())
if not materiality:
    st.info('전체 중요성을 입력하면 위험 질문 초안과 실행이 열립니다. 추출 하한 = 중요성 × 5%.')
    st.stop()
st.caption(f'추출 하한 {materiality * 0.05:,.0f}원 · 분개장 {per["시작일"]:%Y-%m-%d} ~ {per["종료일"]:%Y-%m-%d} '
           f'({per["포함 월 수"]}개월, 중간감사 {per["중간감사 여부"]})')

ctx0 = pipeline.build_context(res, materiality, period_end)
drafts = risk.draft_answers(ctx0)
answers = {}
st.write('회사 위험 질문 — 분개장에서 읽을 수 있는 항목은 "예" 초안과 근거를 미리 채웠습니다. 확인만 하세요.')
for q, (text, packs) in risk.QUESTIONS.items():
    saved = prof['answers'].get(q)
    draft = drafts.get(q, (None, ''))
    init = saved or draft[0] or '모름'
    cols = st.columns([5, 3])
    answers[q] = cols[0].radio(f'{q}. {text} (팩 {", ".join(packs)})', risk.ANSWERS, horizontal=True,
                               index=risk.ANSWERS.index(init), key=f'{company}_{q}')
    note = ('저장된 답변' if saved else '') + (f' · 초안 근거: {draft[1]}' if draft[1] else '')
    cols[1].caption(note or '분개장으로 판단 불가 — 직접 답변')

grades = risk.pack_grades(answers)
with st.expander('팩 등급 직접 조정(이유 한 줄 필수 — 조서에 남음)'):
    overrides = {}
    for r in grades.itertuples(index=False):
        old = prof['grade_overrides'].get(r.팩, ['', ''])
        cols = st.columns([2, 2, 6])
        g = cols[0].selectbox(f'{r.팩} {r.이름}', ['자동(' + r.등급 + ')', '높음', '보통', '낮음'],
                              index=['', '높음', '보통', '낮음'].index(old[0]) if old[0] else 0, key=f'g_{company}_{r.팩}')
        why = cols[2].text_input('이유', value=old[1], key=f'gw_{company}_{r.팩}', label_visibility='collapsed',
                                 placeholder='조정 이유')
        if not g.startswith('자동'):
            if why.strip():
                overrides[r.팩] = [g, why.strip()]
            else:
                cols[1].warning('이유 필요')
grades = risk.pack_grades(answers, overrides)
st.dataframe(grades, hide_index=True, width='stretch')

with st.expander('고급 설정 — 파라미터(기본값은 작성자 실무 판단, 감사팀 검토 필요)'):
    spec = engine.param_spec()
    pover = {}
    for k, s in spec.items():
        if k in ('materiality',):
            continue
        cur = prof['params'].get(k, s['value'])
        label = f'{s.get("label", k)} [{s.get("old", "")}]'
        if isinstance(s['value'], list):
            txt = st.text_input(label, ', '.join(cur), help=s.get('basis'), key=f'p_{company}_{k}')
            pover[k] = [w.strip() for w in txt.split(',') if w.strip()]
        elif isinstance(s['value'], (int, float)):
            pover[k] = st.number_input(label, value=cur, help=s.get('basis'), key=f'p_{company}_{k}')
        else:
            txt = st.text_input(label, '' if cur is None else str(cur), help=s.get('basis'), key=f'p_{company}_{k}')
            pover[k] = txt or None
    changed_params = {k: v for k, v in pover.items() if v != spec[k]['value']}

# ── ③ 실행 ──
st.header('③ 실행')
floor_all = st.checkbox(f'추출 하한({materiality * pover.get("min_amount_ratio", 0.05):,.0f}원 기준)을 모든 시나리오에 적용 — 검토 물량 축소 '
                        f'(A13 전결한도 직하·F팩 임원 거래·G팩 급여/접대비/환금성은 금액과 무관하게 추출)', value=True)
exclude_low = st.checkbox('위험등급 낮음 팩 제외하고 실행(요약 시트에 제외 사유 기록)')
if st.button('시나리오 실행 및 결과 엑셀 만들기', type='primary'):
    prof['answers'] = answers
    prof['grade_overrides'] = overrides
    prof['params'] = {**changed_params, 'materiality': materiality,
                      **({'period_end': str(period_end)} if pd.Timestamp(period_end) != per['결산일(자동)'] else {})}
    profile.save(company, prof)
    res['profile'] = prof
    with st.spinner('시나리오 실행 중…'):
        out = pipeline.run(res, materiality, period_end, answers=answers, grade_overrides=overrides,
                           exclude_low=exclude_low, param_overrides=changed_params, floor_all=floor_all)
    st.session_state['out'] = (company, out)

# ── ④ 결과 ──
if 'out' in st.session_state and st.session_state['out'][0] == company:
    out = st.session_state['out'][1]
    st.header('④ 결과')
    v = out['vouchers']
    s = out['summary']
    c1, c2, c3 = st.columns(3)
    c1.metric('추출 시나리오', f'{(s["결과"] == "추출").sum()} / {len(s)}')
    c2.metric('추출 전표(중복 제외)', f'{len(v):,}')
    c3.metric('우선검토', f'{(v["우선검토"] == "우선검토").sum() if len(v) else 0:,}')
    colors = {'추출': 'background-color:#FFF2CC', '추출 없음': 'background-color:#E2EFDA'}
    st.dataframe(s.style.apply(lambda r: [colors.get(r['결과'], 'background-color:#E7E6E6')] * len(r), axis=1)
                 .format({'금액': '{:,.0f}'}), hide_index=True, width='stretch')
    st.subheader('우선순위 상위 전표')
    if len(v):
        st.dataframe(v.head(100).drop(columns=['검토 결과', '검토자', '비고']).style.format({'전표금액': '{:,.0f}'}),
                     hide_index=True, width='stretch')
    with open(out['path'], 'rb') as f:
        st.download_button('결과 엑셀 내려받기(6시트)', f.read(), file_name=os.path.basename(out['path']))
    st.caption(f'저장 위치: {out["path"]}')
