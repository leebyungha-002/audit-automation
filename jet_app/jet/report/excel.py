# -*- coding: utf-8 -*-
"""결과 엑셀 6시트: 요약 / 추출전표 / 시나리오별 전표 / 전표라인 / 파라미터·시나리오 / 계정그룹.

시트 연결(2026-12-22 blue sky 요청 — 요약과 추출전표가 이어지지 않아 쓰기 어렵다는 피드백):
  요약 시나리오 ID → 시나리오별 전표(그 시나리오 목록 첫 행)
  시나리오별 전표 전표키 → 추출전표(그 전표 행, 검토 결과는 여기서 한 번만 기재)
  추출전표·시나리오별 전표 전표키 → 전표라인(그 전표의 분개 첫 줄)
"""
from datetime import date, datetime

import pandas as pd
from xlsxwriter.utility import xl_col_to_name

from jet import engine
from jet.calendar_kr import holiday_note

STATUS_COLOR = {'추출': '#FFF2CC', '추출 없음': '#E2EFDA', '자료 없음': '#E7E6E6', '해당계정 없음': '#E7E6E6',
                '제외(낮음 팩)': '#E7E6E6'}
CHECK_COLOR = {'경고': '#F8CBAD', '확인': '#FFF2CC', '정상': '#E2EFDA'}
REVIEW = ['이상 없음', '추가확인', '왜곡 발견']
MONEY_COLS = {'금액', '전표금액', '차변', '대변', '값(금액)'}
SHEET_BY_SID = '시나리오별 전표'
GUIDE = ('보는 순서: ① 아래 "시나리오별 결과"에서 추출된 시나리오 ID 클릭 → ② 시나리오별 전표 시트에서 그 시나리오 '
         '전표와 추출 사유 확인 → ③ 전표키 클릭 → 추출전표 시트에서 검토 결과·검토자 기재(전표당 한 번, '
         '여러 시나리오에 걸려도 같은 칸) → 분개 줄은 추출전표의 전표키 클릭 → 전표라인 시트')


def _width(df, col):
    vals = [len(str(col))] + [len(str(x)) for x in df[col].head(300)]
    return min(max(vals) * 1.3 + 2, 60)


class _Book:
    def __init__(self, xw):
        self.xw, self.wb = xw, xw.book
        f = self.wb.add_format
        self.title = f({'bold': True, 'font_size': 14})
        self.h = f({'bold': True, 'bg_color': '#D9E1F2', 'border': 1, 'text_wrap': True, 'valign': 'top'})
        self.money = f({'num_format': '#,##0'})
        self.bold = f({'bold': True})
        self.wrap = f({'text_wrap': True, 'valign': 'top'})
        self.red = f({'bold': True, 'font_color': '#C00000'})
        self._fill = {}

    def link(self, color=None):
        """표 안 하이퍼링크 서식(테두리 + 파란 밑줄, 행 색 유지)."""
        key = ('link', color)
        if key not in self._fill:
            spec = {'border': 1, 'valign': 'top', 'font_color': '#0563C1', 'underline': 1}
            if color:
                spec['bg_color'] = color
            self._fill[key] = self.wb.add_format(spec)
        return self._fill[key]

    def fmt(self, color=None, num=None):
        """테두리 서식(+배경색, +숫자·날짜 서식). 같은 조합은 재사용."""
        key = (color, num)
        if key not in self._fill:
            spec = {'border': 1, 'valign': 'top', 'text_wrap': True}
            if color:
                spec['bg_color'] = color
            if num:
                spec['num_format'] = num
            self._fill[key] = self.wb.add_format(spec)
        return self._fill[key]

    def table(self, ws, r0, df, color_col=None, colors=None, widths=True, wrap_cols=()):
        """r0행부터 머리글+표. 색칠 열(color_col)의 값으로 행 색을 정한다. 다음 빈 행 번호를 돌려준다."""
        for j, c in enumerate(df.columns):
            ws.write(r0, j, c, self.h)
        for i, row in enumerate(df.itertuples(index=False), start=r0 + 1):
            color = colors.get(getattr(row, color_col, None) if color_col else None) if colors else None
            for j, (c, v) in enumerate(zip(df.columns, row)):
                is_date = isinstance(v, (date, datetime))
                fmt = self.fmt(color, '#,##0' if c in MONEY_COLS else ('yyyy-mm-dd' if is_date else None))
                if v is None or (isinstance(v, float) and pd.isna(v)):
                    ws.write_blank(i, j, None, fmt)
                elif is_date:
                    ws.write_datetime(i, j, pd.Timestamp(v).to_pydatetime(), fmt)
                else:
                    ws.write(i, j, v, fmt)
        if widths:
            for j, c in enumerate(df.columns):
                ws.set_column(j, j, 50 if c in wrap_cols else _width(df, c))
        return r0 + len(df) + 2


BY_SID_COLS = ['ID', '시나리오', '전표키', '일자', '전표번호', '전표금액', '이 시나리오 추출 사유',
               '걸린 시나리오 수', '우선순위 점수', '우선검토', '검토 결과(추출전표)']


def _by_scenario(results, vouchers, v_row) -> pd.DataFrame:
    """시나리오 1개 × 전표 1개 = 1행. 시나리오 순서대로, 안에서는 우선순위 점수·금액 큰 순."""
    if not len(vouchers):
        return pd.DataFrame(columns=BY_SID_COLS + ['_row'])
    vi = vouchers.set_index('전표키')
    parts = []
    for order, r in enumerate(results):
        hits = r['hits']
        if not len(hits):
            continue
        keys = [k for k in hits.index if k in vi.index]
        if not keys:
            continue
        vv = vi.loc[keys]
        parts.append(pd.DataFrame({
            '_o': order, 'ID': r['def'].id, '시나리오': r['def'].name, '전표키': keys,
            '일자': vv['일자'].values, '전표번호': vv['전표번호'].values, '전표금액': vv['전표금액'].values,
            '이 시나리오 추출 사유': hits.loc[keys].astype(str).values,
            '걸린 시나리오 수': vv['시나리오 수'].values, '우선순위 점수': vv['우선순위 점수'].values,
            '우선검토': vv['우선검토'].values, '검토 결과(추출전표)': '',
            '_row': [v_row[k] for k in keys]}))
    if not parts:
        return pd.DataFrame(columns=BY_SID_COLS + ['_row'])
    out = pd.concat(parts, ignore_index=True)
    out = out.sort_values(['_o', '우선순위 점수', '전표금액'], ascending=[True, False, False], kind='stable')
    return out.drop(columns='_o').reset_index(drop=True)


def _write_by_scenario(xw, b, by_sid, v, ln_first):
    """시나리오별 전표 시트. 전표키는 추출전표 행으로, 검토 결과는 추출전표 칸을 그대로 보여준다."""
    show = by_sid[BY_SID_COLS]
    show.to_excel(xw, sheet_name=SHEET_BY_SID, index=False)
    ws = xw.sheets[SHEET_BY_SID]
    b.table(ws, 0, show, '우선검토', {'우선검토': '#FCE4D6'}, wrap_cols=('이 시나리오 추출 사유',))
    if len(show):
        rv = xl_col_to_name(v.columns.get_loc('검토 결과'))
        c_res = BY_SID_COLS.index('검토 결과(추출전표)')
        for i, (k, row, top) in enumerate(zip(by_sid['전표키'], by_sid['_row'], by_sid['우선검토']), start=1):
            color = '#FCE4D6' if top == '우선검토' else None
            ws.write_url(i, 2, f"internal:'추출전표'!A{row}", b.link(color), string=k,
                         tip='추출전표에서 검토 결과 기재')
            ref = f"'추출전표'!{rv}{row}"
            ws.write_formula(i, c_res, f'=IF({ref}="","",{ref})', b.fmt(color))
    ws.set_column(BY_SID_COLS.index('전표키'), BY_SID_COLS.index('전표키'), 26)
    ws.freeze_panes(1, 3)
    ws.autofilter(0, 0, max(len(show), 1), len(show.columns) - 1)


def write_report(path, company, ctx, res, results, grades, vouchers, answers, exclude_note='', floor_note=''):
    """res: cli.prepare() 결과. results: engine.run_all. grades: risk.pack_grades. vouchers: risk.score_vouchers."""
    lines, accounts, checks = res['lines'], res['accounts'], res['checks']
    per = checks['period']
    params = ctx.params
    scen = []
    for r in results:
        sd, hits = r['def'], r['hits']
        scen.append({'ID': sd.id, '팩': sd.pack, '시나리오': sd.name, '구분': sd.tier, '결과': r['status'],
                     '전표 수': len(hits), '금액': float(ctx.vouchers.loc[hits.index, 'amount'].sum()) if len(hits) else 0.0,
                     '하한 미만 제외': r.get('floor_excluded', 0),
                     '추출 조건': engine.cond_text(sd, params), '비고': r['note'], '추출 후 감사절차': sd.follow_up,
                     '기존ID': sd.old_id})
    scen = pd.DataFrame(scen)
    n_hit = int((scen['결과'] == '추출').sum())
    n_run = int(scen['결과'].isin(['추출', '추출 없음']).sum())
    n_nodata = int(scen['결과'].isin(['자료 없음', '해당계정 없음']).sum())
    n_top = int((vouchers['우선검토'] == '우선검토').sum()) if len(vouchers) else 0
    warn = checks['summary'][checks['summary']['상태'] == '경고']

    # 시트 연결용 위치(엑셀 1부터 시작하는 행 번호). 추출전표·전표라인은 머리글이 1행.
    v_row = {k: i + 2 for i, k in enumerate(vouchers['전표키'])} if len(vouchers) else {}
    keys = set(vouchers['전표키']) if len(vouchers) else set()
    ln = lines[lines['voucher_key'].isin(keys)]
    ln = pd.DataFrame({'전표키': ln['voucher_key'], '원본행': ln['src_row'], '일자': ln['date'].dt.date,
                       '전표번호': ln['voucher_no'], '계정코드': ln['acct_code'], '계정과목': ln['acct_name'],
                       '계정그룹': ln['acct_group'], '차변': ln['debit'], '대변': ln['credit'],
                       '적요': ln['memo'], '거래처': ln['vendor']}).sort_values(['전표키', '원본행'])
    ln = ln.reset_index(drop=True)
    ln_first = {k: i + 2 for i, k in reversed(list(enumerate(ln['전표키'])))}
    by_sid = _by_scenario(results, vouchers, v_row)
    by_sid_first = {s: i + 2 for i, s in reversed(list(enumerate(by_sid['ID'])))}

    with pd.ExcelWriter(path, engine='xlsxwriter') as xw:
        b = _Book(xw)
        # ── 1. 요약 ──
        ws = xw.book.add_worksheet('요약')
        xw.sheets['요약'] = ws
        ws.write(0, 0, f'JET(분개 테스트) 결과 — {company}', b.title)
        ws.write(1, 0, GUIDE, b.red)
        info = [
            ('회사 폴더', company),
            ('분개장 기간', f'{per["시작일"]:%Y-%m-%d} ~ {per["종료일"]:%Y-%m-%d} ({per["포함 월 수"]}개월, 중간감사 {per["중간감사 여부"]})'),
            ('분개장 규모', f'라인 {len(lines):,}개 / 전표 {len(ctx.vouchers):,}개'),
            ('결산일 적용', f'{ctx.period_end:%Y-%m-%d}'
                         + (' (분개장 마지막 달 말일 자동 설정)' if ctx.period_end == per['결산일(자동)'] else ' (사용자 지정)')),
            ('전체 중요성', f'{params["materiality"]:,.0f}원'),
            ('추출 하한', f'{ctx.min_amount:,.0f}원 (전체 중요성 × {params["min_amount_ratio"]:.0%})'
                         + (' — 모든 시나리오에 적용(예외 제외)' if floor_note else ' — 일부 시나리오만 적용')),
            ('휴일 기준', holiday_note()),
            ('실행 일시', f'{datetime.now():%Y-%m-%d %H:%M}'),
            ('파라미터', '기본값은 기준서가 정한 값이 아니라 작성자의 실무 판단임 — 감사팀 검토 필요'),
        ]
        if floor_note:
            info.append(('하한 적용 범위', floor_note))
        if exclude_note:
            info.append(('실행 범위', exclude_note))
        for i, (k, v) in enumerate(info, start=2):
            ws.write(i, 0, k, b.bold)
            ws.write(i, 1, v, b.red if k == '파라미터' else None)
        r = len(info) + 3
        ws.write(r, 0, '0단계 데이터 검증' + (' — 경고 있음(계속 진행함)' if len(warn) else ''), b.red if len(warn) else b.bold)
        r = b.table(ws, r + 1, checks['summary'], '상태', CHECK_COLOR, widths=False)
        ws.write(r, 0, '팩별 위험등급(회사 위험 질문 답변 기준)', b.bold)
        r = b.table(ws, r + 1, grades, widths=False)
        qa = pd.DataFrame([{'질문': q, '내용': t, '영향 팩': ', '.join(p), '답변': answers.get(q, '모름(미답변)')}
                           for q, (t, p) in __import__('jet.risk', fromlist=['QUESTIONS']).QUESTIONS.items()])
        ws.write(r, 0, '회사 위험 질문 답변', b.bold)
        r = b.table(ws, r + 1, qa, widths=False)
        ws.write(r, 0, '시나리오별 결과 — 추출된 시나리오의 ID를 누르면 시나리오별 전표 시트의 해당 목록으로 이동', b.bold)
        scen_r0 = r + 1
        r = b.table(ws, scen_r0, scen, '결과', STATUS_COLOR, widths=False)
        for i, sid in enumerate(scen['ID']):
            if sid in by_sid_first:
                ws.write_url(scen_r0 + 1 + i, 0, f"internal:'{SHEET_BY_SID}'!A{by_sid_first[sid]}",
                             b.link(STATUS_COLOR.get('추출')), string=sid,
                             tip=f'{sid} 추출 전표 {int((by_sid["ID"] == sid).sum())}개 보기')
        exc = pd.DataFrame([{'ID': k, '시나리오': n, '제외 사유': why} for k, (n, why) in engine.EXCLUDED.items()])
        ws.write(r, 0, '범위에서 뺀 시나리오(대체 절차로 문서화)', b.bold)
        r = b.table(ws, r + 1, exc, widths=False)
        concl = (f'시나리오 {len(scen)}개 중 {n_run}개를 실행했고 {n_hit}개에서 전표 {len(vouchers):,}개(중복 제외)를 추출했다. '
                 f'자료 없음·해당계정 없음 {n_nodata}개와 범위 제외 {len(engine.EXCLUDED)}개는 필요 시 대체 절차를 문서화한다. '
                 + (f'검토 물량을 줄이기 위해 추출 하한({ctx.min_amount:,.0f}원, 명백히 사소한 금액 수준)을 모든 시나리오에 적용했고, '
                    f'성격이 위험 신호인 시나리오(A13, F·G팩)는 금액과 무관하게 추출했다. ' if floor_note else '')
                 + f'우선순위 점수 상위 {n_top}개 전표에 "우선검토"를 표시했으며, 추출전표 시트의 검토 결과 칸에 결론을 기록한다.')
        ws.write(r, 0, '결론', b.bold)
        ws.merge_range(r + 1, 0, r + 4, 9, concl, b.wrap)
        for j, w in enumerate([12, 8, 24, 6, 12, 8, 16, 60, 30, 50, 12]):
            ws.set_column(j, j, w)
        ws.set_column(0, 0, 18)
        ws.set_column(1, 1, 22)

        # ── 2. 추출전표 ──
        v = vouchers.copy()
        v.to_excel(xw, sheet_name='추출전표', index=False)
        ws = xw.sheets['추출전표']
        b.table(ws, 0, v, '우선검토', {'우선검토': '#FCE4D6'}, wrap_cols=('추출 사유',))
        if len(v):
            c = v.columns.get_loc('검토 결과')
            ws.data_validation(1, c, len(v), c, {'validate': 'list', 'source': REVIEW})
        ws.freeze_panes(1, 3)
        ws.autofilter(0, 0, max(len(v), 1), len(v.columns) - 1)
        # 전표키 → 전표라인 시트의 그 전표 첫 줄
        for i, (k, top) in enumerate(zip(v['전표키'], v['우선검토'])):
            if k in ln_first:
                ws.write_url(i + 1, 0, f"internal:'전표라인'!A{ln_first[k]}",
                             b.link('#FCE4D6' if top == '우선검토' else None), string=k, tip='분개 줄 보기')

        # ── 2-1. 시나리오별 전표 (시나리오 1개 × 전표 1개 = 1행) ──
        _write_by_scenario(xw, b, by_sid, v, ln_first)

        # ── 3. 전표라인 ──
        ln.to_excel(xw, sheet_name='전표라인', index=False)
        ws = xw.sheets['전표라인']
        mf = b.money
        for j, c in enumerate(ln.columns):
            ws.set_column(j, j, _width(ln, c), mf if c in MONEY_COLS else None)
        ws.freeze_panes(1, 0)
        ws.autofilter(0, 0, max(len(ln), 1), len(ln.columns) - 1)

        # ── 4. 파라미터·시나리오 ──
        spec = engine.param_spec()
        pr = pd.DataFrame([{'키': k, '항목': s.get('label', k), '기존번호': s.get('old', ''),
                            '값': (', '.join(params[k]) if isinstance(params.get(k), list)
                                  else ('' if params.get(k) is None else str(params.get(k)))),
                            '기본값 근거': s.get('basis', '')} for k, s in spec.items()])
        pr.loc[len(pr)] = {'키': '(파생)', '항목': '추출 하한', '기존번호': 'P06', '값': f'{ctx.min_amount:,.0f}',
                           '기본값 근거': '전체 중요성 × 추출 하한 비율'}
        pr.loc[len(pr)] = {'키': '(파생)', '항목': '결산일', '기존번호': 'P01', '값': f'{ctx.period_end:%Y-%m-%d}',
                           '기본값 근거': '분개장 마지막 전표일이 속한 달의 말일(수정 가능)'}
        ws = xw.book.add_worksheet('파라미터·시나리오')
        xw.sheets['파라미터·시나리오'] = ws
        ws.write(0, 0, '이번 실행에 쓴 파라미터(감사팀 검토 필요)', b.bold)
        r = b.table(ws, 1, pr, widths=False)
        defs = pd.DataFrame([{'ID': r_['def'].id, '팩': r_['def'].pack, '시나리오': r_['def'].name, '구분': r_['def'].tier,
                              '기존ID': r_['def'].old_id, '추출 조건': engine.cond_text(r_['def'], params),
                              '필요 자료': ', '.join(engine.OPTIONAL_LABELS.get(n, n) for n in r_['def'].needs) or '분개장',
                              '추출 후 감사절차': r_['def'].follow_up} for r_ in results])
        ws.write(r, 0, '시나리오 정의', b.bold)
        b.table(ws, r + 1, defs, widths=False)
        for j, w in enumerate([14, 22, 26, 30, 60, 60, 14, 50]):
            ws.set_column(j, j, w)

        # ── 5. 계정그룹 ──
        accounts.to_excel(xw, sheet_name='계정그룹', index=False)
        ws = xw.sheets['계정그룹']
        b.table(ws, 0, accounts, '신뢰도', {'낮음': '#FFF2CC'})
        ws.freeze_panes(1, 2)
        ws.autofilter(0, 0, max(len(accounts), 1), len(accounts.columns) - 1)
    return path
