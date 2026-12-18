import streamlit as st
import pandas as pd
import io, re, random
import datetime
import hashlib
from copy import copy
import math
import numpy as np
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
import overseas_upload as ou  # 다보내 해외 업로드 시트


def _dedupe_ids(values):
    """
    '판매사 품주번호' 중복 제거: 먼저 나온 값은 그대로 두고, 중복된 값은 -1, -2 ... 를 붙임.
    새로 만든 값이 다른 기존 값과 겹치지 않도록 검사. 빈 값은 건드리지 않음.
    """
    vals = list(values)
    all_vals = {str(v) for v in vals if not (pd.isna(v) or str(v).strip() == '')}
    used, out, cnt = set(), [], {}
    for v in vals:
        if pd.isna(v) or str(v).strip() == '':
            out.append(v)
            continue
        s = str(v)
        if s not in used:
            used.add(s)
            out.append(s)
            continue
        n = cnt.get(s, 0)
        while True:
            n += 1
            cand = f"{s}-{n}"
            if cand not in used and cand not in all_vals:
                break
        cnt[s] = n
        used.add(cand)
        out.append(cand)
    return out


# ───────────────────────────────────────────────────
# 금액별 포카 — 공통 헬퍼
# ───────────────────────────────────────────────────
def _scroll_top():
    """포카 설정 화면 진입 시 페이지 상단(스크롤 컨테이너 #stMain)으로 이동."""
    import streamlit.components.v1 as _stc
    _stc.html(
        "<script>setTimeout(function(){"
        "var el=window.parent.document.getElementById('stMain');"
        "if(el)el.scrollTo({top:0,behavior:'smooth'});"
        "},80);</script>",
        height=0
    )


def _insert_poka_rows(res: pd.DataFrame, df: pd.DataFrame, bonus_configs: list) -> pd.DataFrame:
    """라운드별 설정(재고/환율/기준/제한/상품정보)에 따라 포카 행을 res에 추가."""
    _df_orig = df.copy()
    _df_orig['수량'] = pd.to_numeric(_df_orig['수량'], errors='coerce').fillna(0).astype(int)
    _df_orig['상품금액'] = pd.to_numeric(_df_orig['상품금액'], errors='coerce').fillna(0).astype(float)

    # 원본 res 스냅샷 — 라운드 간 bonus row 혼입 방지
    res_snap = res.copy()
    all_bonus_rows = []

    for bc in bonus_configs:
        _bc_sel    = list(bc['selected'])
        _bc_rate   = float(bc['rate'])
        _bc_base   = int(bc['base'])
        _bc_cap    = int(bc['cap']) if bc.get('cap') is not None else None
        _bc_pname  = str(bc['상품명'])
        _bc_option = str(bc['옵션명'])
        _bc_jname  = str(bc['재고명'])
        _bc_jcode  = str(bc['재고코드'])

        def _bc_amount(row, sel=_bc_sel, rate=_bc_rate):
            if row['결제통화'] == 'USD' and row['재고명'] in sel:
                return row['상품금액'] * row['수량'] * rate
            elif row['결제통화'] == 'KRW' and row['재고명'] in sel:
                return row['상품금액'] * row['수량']
            return 0

        _df_orig['_금액'] = _df_orig.apply(_bc_amount, axis=1)
        _order_totals = _df_orig.groupby('주문번호')['_금액'].sum()

        for orig_no, total in _order_totals.items():
            qty = int(total // _bc_base)
            if _bc_cap is not None:
                qty = min(qty, _bc_cap)
            if qty <= 0:
                continue
            # 원본 스냅샷에서만 템플릿 탐색 → 이전 라운드 bonus row 혼입 없음
            mask = (
                res_snap['주문번호'].astype(str).str.startswith(str(orig_no) + '-') &
                res_snap['재고명'].isin(_bc_sel)
            )
            if not mask.any():
                continue
            tmpl = res_snap[mask].iloc[0].copy()
            tmpl['상품명']     = _bc_pname
            tmpl['옵션명']     = _bc_option
            tmpl['재고명']     = _bc_jname
            tmpl['재고코드']   = _bc_jcode
            tmpl['수량']       = qty
            tmpl['상품무게']   = 1
            tmpl['상품금액']   = 1
            tmpl['실결제금액'] = qty
            tmpl['id']         = ''
            all_bonus_rows.append(tmpl.to_dict())

    if all_bonus_rows:
        res = pd.concat([res, pd.DataFrame(all_bonus_rows, columns=res.columns)], ignore_index=True)
    return res


def _run_poka_flow(df: pd.DataFrame, box_limit_val: int = 15000):
    """금액별 포토카드 추가 UI (여러 라운드 누적 → 최종 실행)."""
    poka_step = st.session_state.get('gp_step', 1)

    if st.button("← 취소", key="gp_cancel"):
        st.session_state['gen_view'] = 'main'
        st.session_state['gp_configs'] = []
        st.session_state['gp_selected'] = []
        st.session_state.pop('gp_step', None)
        st.rerun()

    completed = st.session_state.get('gp_configs', [])
    round_no = len(completed) + 1

    # ── 완료된 라운드 요약 ──
    if completed:
        st.markdown("##### ✅ 완료된 포카 설정")
        for i, cfg in enumerate(completed, 1):
            cap_str = str(cfg['cap']) if cfg.get('cap') is not None else '무제한'
            st.info(f"라운드 {i} | 재고명: **{cfg['재고명']}** | 기준: {cfg['base']:,}원 | 최대: {cap_str}")

    # ── Step 1: 재고 체크박스 선택 ──
    if poka_step == 1:
        if st.session_state.pop('gp_scroll', False):
            _scroll_top()
        st.markdown(f"### 💰 금액별 포토카드 추가 — 라운드 {round_no} · 재고 선택")

        _df_num = pd.DataFrame(df.to_dict('records'))
        _price = pd.to_numeric(_df_num['상품금액'], errors='coerce').fillna(0)
        all_products = sorted(_df_num.loc[_price != 0, '재고명'].dropna().unique())

        # 이전 라운드에서 이미 선택된 재고 제외
        already_used = set()
        for _cfg in completed:
            already_used.update(_cfg.get('selected', []))
        poka_products = [p for p in all_products if p not in already_used]

        if not poka_products:
            st.info("선택 가능한 재고가 없습니다. 모든 재고가 이전 라운드에서 선택되었습니다.")
        else:
            saved_selected = set(st.session_state.get('gp_selected', []))
            new_selected = []

            st.markdown("##### 재고명 선택")
            if already_used:
                st.caption(f"✅ 이전 라운드에서 선택된 재고 {len(already_used)}개 제외됨")
            for prod in poka_products:
                checked = st.checkbox(prod, value=(prod in saved_selected),
                                      key=f"gp_chk_{round_no}_{prod}")
                if checked:
                    new_selected.append(prod)

            st.session_state['gp_selected'] = new_selected

            if new_selected and st.button("다음 →", key="gp_next1"):
                st.session_state['gp_step'] = 2
                st.session_state['gp_scroll'] = True
                st.rerun()

        # 선택 가능한 재고가 없는데 이미 완료된 라운드가 있으면 바로 실행 가능하도록 안내
        if not poka_products and completed:
            if st.button("✅ 실행 (완료된 설정으로)", key="gp_run_done"):
                _execute_poka(df, completed, box_limit_val)

    # ── Step 2: 환율 + 주문별 총액 + 금액 기준 + 상품정보 + 실행 ──
    elif poka_step == 2:
        if st.session_state.pop('gp_scroll', False):
            _scroll_top()
        st.markdown(f"### 💰 금액별 포토카드 추가 — 라운드 {round_no} · 설정")

        selected = list(st.session_state.get('gp_selected', []))

        rate = st.number_input(
            "환율 (USD → KRW, 선택한 재고 전체 적용)",
            min_value=1, value=1000,
            key=f"gp_rate_{round_no}"
        )

        # 주문별 총 실결제금액 계산
        _df2 = pd.DataFrame(df.to_dict('records'))
        _df2['수량'] = pd.to_numeric(_df2['수량'], errors='coerce').fillna(0).astype(int)
        _df2['상품금액'] = pd.to_numeric(_df2['상품금액'], errors='coerce').fillna(0).astype(float)

        def calc_amount(row, _sel=selected, _rate=rate):
            if row['결제통화'] == 'USD' and row['재고명'] in _sel:
                return row['상품금액'] * row['수량'] * _rate
            elif row['결제통화'] == 'KRW' and row['재고명'] in _sel:
                return row['상품금액'] * row['수량']
            return 0

        _df2['_금액'] = _df2.apply(calc_amount, axis=1)
        order_totals = _df2.groupby('주문번호')['_금액'].sum().reset_index()
        order_totals.columns = ['주문번호', '총 실결제금액']
        order_totals['총 실결제금액'] = order_totals['총 실결제금액'].astype(int)

        st.dataframe(order_totals, use_container_width=True, hide_index=True)

        st.markdown("---")
        base = st.number_input("금액 기준", min_value=1, value=50000,
                               key=f"gp_base_{round_no}")

        limit_type = st.radio("제한 여부", ["무제한", "제한"], horizontal=True,
                              key=f"gp_limit_{round_no}")

        cap = None
        if limit_type == "제한":
            cap = st.number_input("최대 수량 (제한)", min_value=1, value=7,
                                  key=f"gp_cap_{round_no}")

        def get_qty(total):
            q = int(total // base)
            if cap is not None:
                q = min(q, cap)
            return q

        order_totals['포카 수량'] = order_totals['총 실결제금액'].apply(get_qty)
        order_totals_show = order_totals[order_totals['포카 수량'] > 0]
        if not order_totals_show.empty:
            st.markdown("##### 📦 포카 지급 결과")
            st.dataframe(order_totals_show, use_container_width=True, hide_index=True)
        else:
            st.info("조건에 해당하는 주문이 없습니다.")

        # ── 포카 상품 정보 입력 ──
        st.markdown("---")
        st.markdown("##### 📝 추가할 포카 상품 정보 입력")
        bonus_pname  = st.text_input("상품명",  key=f"gp_pname_{round_no}")
        bonus_option = st.text_input("옵션명",  key=f"gp_option_{round_no}")
        bonus_jname  = st.text_input("재고명",  key=f"gp_jname_{round_no}")
        bonus_jcode  = st.text_input("재고코드", key=f"gp_jcode_{round_no}")

        all_filled = bool(bonus_pname and bonus_option and bonus_jname and bonus_jcode)

        def _build_cfg():
            return {
                'selected': list(selected),
                'rate':     int(rate),
                'base':     int(base),
                'cap':      int(cap) if cap is not None else None,
                '상품명':   str(bonus_pname),
                '옵션명':   str(bonus_option),
                '재고명':   str(bonus_jname),
                '재고코드': str(bonus_jcode),
            }

        col_prev, col_more, col_exec = st.columns([1, 2, 2])
        with col_prev:
            if st.button("← 이전", key="gp_prev"):
                st.session_state['gp_step'] = 1
                st.rerun()
        with col_more:
            if st.button("➕ 포카 1번 더 추가하기", disabled=not all_filled, key="gp_more"):
                prev = list(st.session_state.get('gp_configs', []))
                prev.append(_build_cfg())
                st.session_state['gp_configs'] = prev
                st.session_state['gp_step'] = 1
                st.session_state['gp_selected'] = []
                st.session_state['gp_scroll'] = True
                st.rerun()
        with col_exec:
            if st.button("✅ 실행", disabled=not all_filled, key="gp_run"):
                configs = list(st.session_state.get('gp_configs', []))
                configs.append(_build_cfg())
                _execute_poka(df, configs, box_limit_val)


def _keep_sheets(xlsx_bytes: bytes, keep: list) -> bytes:
    """지정한 시트만 남긴 xlsx 바이트 반환 (서식 유지)."""
    wb = load_workbook(io.BytesIO(xlsx_bytes))
    for n in list(wb.sheetnames):
        if n not in keep:
            del wb[n]
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def _rebuild_general(df: pd.DataFrame, box_limit_val: int = 15000):
    """
    저장된 작업 내역(포카 설정 / 행 추가 설정)을 기준으로 결과 파일을 처음부터 다시 생성.
    → 작업 순서(포카 먼저/행 추가 먼저)와 상관없이 최종 결과가 동일.
    """
    weights = st.session_state.get('gen_custom_weights', {})
    cfgs = st.session_state.get('gen_poka_cfgs')
    flags = st.session_state.get('gen_special_flags', {})
    special_set = {p for p, f in flags.items() if f}
    buf_all, buf_dom, buf_int = _process_general(
        df, weights, box_limit=box_limit_val, bonus_configs=(cfgs or None),
        special_set=special_set
    )
    all_b, dom_b, int_b = buf_all.getvalue(), buf_dom.getvalue(), buf_int.getvalue()

    summ = None
    op = st.session_state.get('gen_add_op')
    if op and all_b:
        all_b, summ = _apply_add_rows(all_b, op['selection'], op['code'], op['pname'],
                                      op['option'], op['jname'])
        dom_b = _keep_sheets(all_b, ['국내'])
        int_b = _keep_sheets(all_b, ['해외'])

    st.session_state['gen_buf_all'] = all_b
    st.session_state['gen_buf_dom'] = dom_b
    st.session_state['gen_buf_int'] = int_b
    st.session_state['gen_add_summary'] = summ
    return summ


def _execute_poka(df: pd.DataFrame, configs: list, box_limit_val: int = 15000):
    st.session_state['gen_poka_cfgs'] = list(configs)
    _rebuild_general(df, box_limit_val)
    st.session_state['gp_configs'] = []
    st.session_state['gp_selected'] = []
    st.session_state.pop('gp_step', None)
    st.session_state['gen_view'] = 'main'
    st.session_state['gen_flash'] = f"✅ 금액별 포토카드 추가 완료 (포카 {len(configs)}종 포함)!"
    st.rerun()


# 가격 예측 및 카테고리 설정
def _process_general(df: pd.DataFrame, weight_map: dict, box_limit: int,
                     bonus_configs: list = None, special_set: set = None):
    if special_set is None:
        special_set = set()
    df = df.copy()
    df['수량'] = pd.to_numeric(df['수량'], errors='coerce').fillna(0).astype(int)  # ← 추가

    def assign_boxes(group):
        total_weight = 0
        order_suffix = 1
        result_rows = []
        special_rows = []

        for index, row in group.iterrows():
            product_name = row['상품명']
            # 특전 상품: 무게 계산(박스 분할)에서 제외하고, 모두 '-1' 주문번호에 넣음
            if product_name in special_set:
                special_rows.append(row.copy())
                continue
            weight = weight_map.get(product_name, 0)
            qty = int(row['수량'])

            while qty > 0:
                if total_weight + weight > box_limit:
                    order_suffix += 1
                    total_weight = 0

                max_packable = (box_limit - total_weight) / weight if weight > 0 else qty
                can_pack = min(qty, math.floor(max_packable))
                if can_pack <= 0:
                    can_pack = 1

                new_row = row.copy()
                new_row['수량'] = can_pack
                new_row['주문번호'] = f"{row['주문번호']}-{order_suffix}"
                result_rows.append(new_row)

                total_weight += can_pack * weight
                qty -= can_pack

        # 특전 → 항상 '-1' 주문번호
        for row in special_rows:
            new_row = row.copy()
            new_row['주문번호'] = f"{row['주문번호']}-1"
            result_rows.append(new_row)

        return result_rows

    rows = []
    for _, grp in df.groupby('주문번호'):
        rows += assign_boxes(grp)
    res = pd.DataFrame(rows)

    # 2) 금액·통화·실결제금액
    # astype(float)를 추가하여 컬럼 타입을 실수형으로 강제 변환합니다.
    res['상품금액'] = pd.to_numeric(res['상품금액'], errors='coerce').fillna(1).astype(float)
    res['상품금액'] = res['상품금액'].replace(0, 1)
    m = (res['국가코드']!='KR') & (res['결제통화']=='KRW')
    res.loc[m, '결제통화'] = 'USD'
    # 금액 1(원래 0이었거나 특전/포카)은 그대로 1 유지, 1보다 큰 금액만 /1000
    m_div = m & (res['상품금액'] > 1)
    res.loc[m_div, '상품금액'] = res.loc[m_div, '상품금액'] / 1000
    res['실결제금액'] = res['수량']*res['상품금액']
    # 실결제금액 열이 중복 생성되지 않도록, 기존 위치를 빼고 상품금액 바로 뒤에 한 번만 배치
    cols = [c for c in res.columns if c != '실결제금액']
    cols.insert(cols.index('상품금액')+1, '실결제금액')
    res = res[cols]

    # 3) 필터링 & 컬럼 추가
    res = res[res['수량']>0].copy()
    # 국내/해외 시트: 재고명을 상품명·옵션명에 붙여넣기 (포카 행은 아래에서 따로 삽입되므로 영향 없음)
    res['상품명'] = res['재고명']
    res['옵션명'] = res['재고명']
    res.loc[res['국가명'] == "Japan", '국가명'] = "."

    # 3-1) 금액별 포카 행 삽입 (복수 라운드)
    if bonus_configs:
        res = _insert_poka_rows(res, df, bonus_configs)

    dom  = res[res['국가코드']=='KR'].copy()
    intl = res[res['국가코드']!='KR'].copy()

    # 4) 특정 상품 복제
    def dup_special(ddf):
        mask = ddf['상품명'] == "[김재중 아시아 투어MD_J-PARTY] 핀브로치"
        dup = ddf[mask].copy()
        if not dup.empty:
            dup['id'] = ""
            dup['재고코드'] = "500194"
            dup['상품명'] = "[김재중 아시아 투어MD_J-PARTY] 핀브로치 포토카드"
            dup['옵션명'] = "PIN BROOCH PHOTOCARD"
            ddf = pd.concat([ddf, dup], ignore_index=True)
        return ddf

    dom  = dup_special(dom)
    intl = dup_special(intl)

    # 5) 전화번호 포맷
    def fmt(p):
        s=re.sub(r"\D","",str(p))
        if len(s)==10 and s[:2] in ("10","70"): s="0"+s
        if len(s)==11: return f"{s[:3]}-{s[3:7]}-{s[7:]}"
        if len(s)==10: return f"{s[:3]}-{s[3:6]}-{s[6:]}"
        return s
    dom['전화번호'] = dom['전화번호'].apply(fmt)

    # 6) 국제 컬럼 보정
    # ⭐ [조건 반영] 국가코드별 희망배송사 매핑 조건 확장 규칙 적용
    intl['희망배송사'] = intl['국가코드'].map(
        # lambda c: 'sfexpress' if c == 'CN' else ('sagawa' if c == 'JP' else ('emspremium' if c in ['US', 'IT', 'CO', 'RO'] else 'ems'))
        # lambda c: 'ems' if c == 'JP' else ('emspremium' if c in ['US', 'IT', 'CO', 'RO', 'DE', 'NL', 'SE'] else 'ems')
        lambda c: 'sfexpress' if c == 'CN' else ('ems' if c == 'JP' else ('emspremium' if c in ['US', 'IT', 'CO', 'RO', 'DE', 'NL', 'SE'] else 'ems'))
    )

    intl['주'] = intl.apply(
        lambda r: r['국가명'] if pd.isna(r['주']) or str(r['주']).strip() == '' else r['주'], axis=1)

    intl['도시'] = intl.apply(
        lambda r: r['주'] if pd.isna(r['도시']) or str(r['도시']).strip() == '' else r['도시'], axis=1)

    mask_jp = intl['국가코드'] == 'JP'
    intl.loc[mask_jp, '도로명주소'] = (
        intl.loc[mask_jp, '도로명주소'].fillna('').astype(str) + ' ' +
        intl.loc[mask_jp, '상세주소'].fillna('').astype(str) + ' ' +
        intl.loc[mask_jp, '도시'].fillna('').astype(str) + ' ' +
        intl.loc[mask_jp, '주'].fillna('').astype(str)
    ).str.strip()

    intl.loc[mask_jp, ['상세주소', '주']] = ''
    intl.loc[mask_jp, ['도시']] = '.'

    # 7) 판매사 품주번호
    def gen(r,i):
        if r['상품명'].endswith("핀브로치 포토카드"):
            return str(random.randint(10**14,10**15-1))
        if pd.isna(r['id']) or str(r['id']).strip() in ('', 'nan'):
            rnd = f"{random.randint(0,9999999999):010d}"
            return f"NAN_{rnd[:3]}_{rnd[3:6]}_{rnd[6:]}"
        return f"{r['id']}-{str(r.get('배송비묶음',''))[:3]}-{i+1}"

    intl['판매사 품주번호'] = [gen(row,idx) for idx,row in intl.iterrows()]
    intl['판매사 품주번호'] = _dedupe_ids(intl['판매사 품주번호'])

    # 7-1) 금액별 포카 실행 시: 원본/국내/해외를 주문일시(B열) → 주문번호(C열) 오름차순 정렬
    if bonus_configs:
        def _sort_bc(d):
            sc = [c for c in ['주문일시', '주문번호'] if c in d.columns]
            if not sc:
                return d
            return d.sort_values(sc, ascending=True, na_position='last').reset_index(drop=True)
        df   = _sort_bc(df)
        dom  = _sort_bc(dom)
        intl = _sort_bc(intl)

    # 7-2) 최종 정리: 실결제금액 = 수량 × 상품금액 (기존 열 재계산), 해외 판매사 품주번호 중복 최종 검토
    for _d in (dom, intl):
        _d['실결제금액'] = pd.to_numeric(_d['수량'], errors='coerce') * pd.to_numeric(_d['상품금액'], errors='coerce')
    intl['판매사 품주번호'] = _dedupe_ids(intl['판매사 품주번호'])

    # 8) Excel 쓰기 & 하이라이트
    buf_all = io.BytesIO()
    with pd.ExcelWriter(buf_all, engine="openpyxl") as w:
        df.to_excel(w, sheet_name="원본", index=False)
        dom.to_excel(w, sheet_name="국내", index=False)
        intl.to_excel(w, sheet_name="해외", index=False)
        inv = (
            pd.concat([dom[['상품명','수량']], intl[['상품명','수량']]])
            .groupby("상품명", as_index=False)["수량"]
            .sum().rename(columns={"상품명":"이름","수량":"갯수"})
        )
        inv.to_excel(w, sheet_name="재고_값", index=False)
    buf_all.seek(0)

    wb     = load_workbook(buf_all)
    yellow = PatternFill("solid", fgColor="FFFF00")

    ws_d = wb["국내"]
    idx_z = dom.columns.get_loc("우편번호")+1
    idx_p = dom.columns.get_loc("전화번호")+1
    for i,row in enumerate(dom.itertuples(), start=2):
        if len(str(row.우편번호))!=5:      ws_d.cell(i,idx_z).fill=yellow
        if not str(row.전화번호).startswith("010"): ws_d.cell(i,idx_p).fill=yellow

    ws_i = wb["해외"]
    c_name = intl.columns.get_loc("받는사람")+1
    c_hk   = intl.columns.get_loc("국가코드")+1
    c_zip  = intl.columns.get_loc("우편번호")+1
    for i,row in enumerate(intl.itertuples(), start=2):
        if str(row.받는사람).isdigit(): ws_i.cell(i,c_name).fill=yellow
        if row.국가코드=="HK":
            ws_i.cell(i,c_hk).fill=yellow
            if str(row.우편번호) in {"-","0","00","000","0000","00000"}:
                ws_i.cell(i,c_zip).value="999077"

    buf_all = io.BytesIO()
    wb.save(buf_all)
    buf_all.seek(0)

    buf_dom = io.BytesIO(); buf_int = io.BytesIO()
    with pd.ExcelWriter(buf_dom, engine="openpyxl") as w2:
        dom.to_excel(w2, sheet_name="국내", index=False)
    with pd.ExcelWriter(buf_int, engine="openpyxl") as w3:
        intl.to_excel(w3, sheet_name="해외", index=False)
    buf_dom.seek(0); buf_int.seek(0)

    return buf_all, buf_dom, buf_int


# ───────────────────────────────────────────────────
# Step 3: 선택한 주문번호의 행을 복사해 새 상품 행 추가
# ───────────────────────────────────────────────────
def _ar_load_orders_impl(xlsx_bytes: bytes):
    """국내/해외 시트의 주문번호(중복 제거) 목록과, 주문번호별 존재 시트를 반환."""
    sheets = pd.read_excel(io.BytesIO(xlsx_bytes), sheet_name=['국내', '해외'],
                           usecols=['주문번호'], dtype=str)
    where = {}
    for sh in ['국내', '해외']:
        for o in sheets[sh]['주문번호'].dropna().astype(str).str.strip().unique():
            where.setdefault(o, []).append(sh)
    return sorted(where), where


_ar_load_orders = st.cache_data(show_spinner=False)(_ar_load_orders_impl)


def _apply_add_rows(xlsx_bytes: bytes, selection: dict, code: str, pname: str,
                    option: str, jname: str):
    """
    selection: {주문번호: 수량}
    '국내'/'해외' 시트에서 각 주문번호의 첫 행을 복사 → 그 주문번호 행들 바로 아래에 삽입.
      id 삭제 / 재고코드·상품명·옵션명·재고명·수량 입력 / 상품금액=1 / 실결제금액=수량×1
      '해외' 시트는 판매사 품주번호 = (앞 숫자 제거) + '-add'
    기존 서식(노란 하이라이트 등)은 openpyxl로 그대로 유지.
    """
    wb = load_workbook(io.BytesIO(xlsx_bytes))
    selection = {str(k).strip(): int(v) for k, v in selection.items()}
    summary = {'국내': 0, '해외': 0, 'qty': 0}

    for sheet in ['국내', '해외']:
        if sheet not in wb.sheetnames:
            continue
        ws = wb[sheet]
        headers = {}
        amt_cols = []   # '실결제금액' 열 (예전 파일에 중복돼 있어도 모두 같은 값으로 채움)
        for c in ws[1]:
            if c.value is None:
                continue
            name = str(c.value).strip()
            headers.setdefault(name, c.column)
            if name == '실결제금액':
                amt_cols.append(c.column)
        need = ['주문번호', '재고코드', '상품명', '옵션명', '재고명', '수량', '상품금액', '실결제금액']
        miss = [c for c in need if c not in headers]
        if miss:
            raise ValueError(f"'{sheet}' 시트에 필요한 열이 없습니다: {miss}")

        first_row, last_row = {}, {}
        for r in range(2, ws.max_row + 1):
            v = ws.cell(r, headers['주문번호']).value
            if v is None:
                continue
            key = str(v).strip()
            if key in selection:
                first_row.setdefault(key, r)
                last_row[key] = r

        # 아래쪽 행부터 삽입해야 위쪽 행 번호가 밀리지 않음
        for order in sorted(first_row, key=lambda k: last_row[k], reverse=True):
            src_r = first_row[order]
            pos = last_row[order] + 1
            qty = selection[order]
            ws.insert_rows(pos)
            for col in range(1, ws.max_column + 1):
                s = ws.cell(src_r, col)
                d = ws.cell(pos, col)
                d.value = s.value
                if s.has_style:
                    d._style = copy(s._style)

            if 'id' in headers:
                ws.cell(pos, headers['id']).value = None
            ws.cell(pos, headers['재고코드']).value = str(code)
            ws.cell(pos, headers['상품명']).value = str(pname)
            ws.cell(pos, headers['옵션명']).value = str(option)
            ws.cell(pos, headers['재고명']).value = str(jname)
            ws.cell(pos, headers['수량']).value = qty
            ws.cell(pos, headers['상품금액']).value = 1
            if '상품무게' in headers:
                ws.cell(pos, headers['상품무게']).value = 1      # 신규 행의 상품무게(AA열)는 무조건 1
            for ac in amt_cols:
                ws.cell(pos, ac).value = qty * 1     # 실결제금액 = 수량 × 상품금액(1)

            if sheet == '해외' and '판매사 품주번호' in headers:
                cur = ws.cell(src_r, headers['판매사 품주번호']).value
                cur = '' if cur is None else str(cur)
                if '-' in cur and not cur.upper().startswith('NAN_'):
                    cur = cur.split('-', 1)[1]          # 앞 숫자(id) 제거
                ws.cell(pos, headers['판매사 품주번호']).value = f"{cur}-add"

            summary[sheet] += 1
            summary['qty'] += qty

    # 마지막 작업: 해외 시트 '판매사 품주번호' 중복 최종 검토 (중복이면 -1, -2 ... 추가)
    summary['dedup'] = 0
    if '해외' in wb.sheetnames:
        wsi = wb['해외']
        hi = {str(c.value).strip(): c.column for c in wsi[1] if c.value is not None}
        if '판매사 품주번호' in hi:
            rng = list(range(2, wsi.max_row + 1))
            old = [wsi.cell(r, hi['판매사 품주번호']).value for r in rng]
            new = _dedupe_ids(old)
            for r, o, n in zip(rng, old, new):
                if o is not None and str(o) != str(n):
                    wsi.cell(r, hi['판매사 품주번호']).value = n
                    summary['dedup'] += 1

    # 재고_값 시트가 있으면 추가 수량 반영
    if '재고_값' in wb.sheetnames and summary['qty'] > 0:
        wi = wb['재고_값']
        hdr = {str(c.value).strip(): c.column for c in wi[1] if c.value is not None}
        if '이름' in hdr and '갯수' in hdr:
            found = False
            for r in range(2, wi.max_row + 1):
                if str(wi.cell(r, hdr['이름']).value).strip() == str(pname).strip():
                    wi.cell(r, hdr['갯수']).value = (wi.cell(r, hdr['갯수']).value or 0) + summary['qty']
                    found = True
                    break
            if not found:
                nr = wi.max_row + 1
                wi.cell(nr, hdr['이름']).value = str(pname)
                wi.cell(nr, hdr['갯수']).value = summary['qty']

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue(), summary


def _ar_toggle(order):
    sel = st.session_state.setdefault('ar_sel', {})
    if st.session_state.get(f"ar_chk_{order}"):
        sel.setdefault(order, 1)
    else:
        sel.pop(order, None)
        st.session_state.pop(f"ar_qty_{order}", None)


def _ar_select_many(orders_list):
    sel = st.session_state.setdefault('ar_sel', {})
    for o in orders_list:
        sel.setdefault(o, 1)


def _ar_remove(order):
    st.session_state.setdefault('ar_sel', {}).pop(order, None)
    st.session_state.pop(f"ar_qty_{order}", None)


def _ar_clear_all():
    sel = st.session_state.setdefault('ar_sel', {})
    for o in list(sel):
        st.session_state.pop(f"ar_qty_{o}", None)
    sel.clear()


def _run_add_rows(df: pd.DataFrame, box_limit_val: int = 15000):
    if st.session_state.pop('gp_scroll', False):
        _scroll_top()
    st.markdown("### 📋 당첨자 상품 추가")

    if st.button("← 취소", key="ar_cancel"):
        st.session_state['gen_view'] = 'main'
        st.session_state['ar_sel'] = {}
        st.rerun()

    # 작업 대상: 상품 나누기(및 포카 추가) 결과 파일
    src_bytes = st.session_state.get('gen_buf_all')
    if not src_bytes:
        st.info("먼저 '상품 나누기 실행'을 진행해 주세요.")
        return

    # 대상 파일이 바뀌면 선택 초기화
    sig = hashlib.md5(src_bytes).hexdigest()
    if st.session_state.get('ar_sig') != sig:
        st.session_state['ar_sig'] = sig
        st.session_state['ar_sel'] = {}

    try:
        orders, where = _ar_load_orders(src_bytes)
    except Exception as e:
        st.error(f"❌ 파일을 읽을 수 없습니다 (국내/해외 시트와 '주문번호' 열 필요): {e}")
        return

    sel = st.session_state.setdefault('ar_sel', {})

    # ── 박스: 검색 + 주문번호 리스트(체크박스) ──
    with st.container(border=True):
        # 입력하는 즉시(타이핑마다) 검색되도록 st_keyup 사용. 미설치 시 일반 입력창으로 대체.
        try:
            from st_keyup import st_keyup
            q = st_keyup("🔍 주문번호 검색", key="ar_search", debounce=250,
                         placeholder="주문번호 일부를 입력하세요") or ""
        except ImportError:
            q = st.text_input("🔍 주문번호 검색", key="ar_search",
                              placeholder="주문번호 일부를 입력하고 Enter") or ""
        qs = str(q).strip().lower()
        shown = [o for o in orders if qs in o.lower()] if qs else orders

        # 여러 주문번호 한 번에 찾기 (줄바꿈/공백/쉼표로 구분)
        # xlsx(헤더 없음, A열에 주문번호)를 올리면 아래 텍스트박스에 채워 넣음
        up_xlsx = st.file_uploader("📄 주문번호 xlsx 업로드 (1행 헤더 없음, A열에 주문번호)",
                                   type=["xlsx"], key="ar_bulk_file")
        if up_xlsx is not None:
            _sig = (up_xlsx.name, up_xlsx.size)
            if st.session_state.get("ar_bulk_file_sig") != _sig:
                try:
                    _xdf = pd.read_excel(up_xlsx, header=None, usecols=[0], dtype=str)
                    _vals = [str(v).strip() for v in _xdf.iloc[:, 0].dropna()]
                    _vals = [v for v in _vals if v and v.lower() != "nan"]
                    st.session_state["ar_bulk"] = "\n".join(_vals)
                    st.session_state["ar_bulk_file_sig"] = _sig
                    st.session_state["ar_bulk_file_msg"] = f"✅ {up_xlsx.name}: 주문번호 {len(_vals)}개를 불러왔습니다."
                except Exception as e:
                    st.session_state["ar_bulk_file_sig"] = _sig
                    st.session_state["ar_bulk_file_msg"] = f"❌ 파일을 읽지 못했습니다: {e}"
            _m = st.session_state.get("ar_bulk_file_msg")
            if _m:
                (st.success if _m.startswith("✅") else st.error)(_m)
        else:
            st.session_state.pop("ar_bulk_file_sig", None)

        bulk = st.text_area("📋 주문번호 여러 개 찾기 (한 줄에 하나씩)", key="ar_bulk", height=120,
                            placeholder="0000000000000_000000\n1111111111111_111111\n2222222222222_222222")
        tokens = []
        for t in re.split(r"[\s,;]+", str(bulk)):
            t = t.strip().lower()
            if t and t not in tokens:
                tokens.append(t)
        bulk_matched = []
        if tokens:
            not_found = []
            for t in tokens:
                # 입력한 텍스트를 포함하는 주문번호를 모두 찾음 (예: 1111111111111_111111 → ...-1, ...-2)
                # 박스 번호가 -2, -3 ... 인 것은 제외하고 -1(또는 번호 없는 것)만 남김
                hit = []
                for o in orders:
                    if t not in o.lower():
                        continue
                    _m = re.search(r"-(\d+)$", o)
                    if _m and int(_m.group(1)) > 1:
                        continue
                    hit.append(o)
                if hit:
                    bulk_matched.extend(h for h in hit if h not in bulk_matched)
                else:
                    not_found.append(t)
            hit_set = set(bulk_matched)
            shown = [o for o in shown if o in hit_set]
            st.caption(f"입력 {len(tokens)}개 → 찾은 주문번호 {len(bulk_matched)}개"
                       + (f" · 못 찾음 {len(not_found)}개" if not_found else ""))
            if not_found:
                st.warning("찾지 못한 주문번호: " + ", ".join(not_found[:20])
                           + (" …" if len(not_found) > 20 else ""))
            if bulk_matched:
                st.button(f"☑ 찾은 {len(bulk_matched)}개 모두 선택", key="ar_sel_all",
                          on_click=_ar_select_many, args=(list(bulk_matched),))
        st.caption(f"전체 {len(orders)}개 중 {len(shown)}개 표시")
        LIMIT = 300
        with st.container(height=320):
            for o in shown[:LIMIT]:
                st.session_state[f"ar_chk_{o}"] = o in sel   # 선택 상태를 항상 sel과 동기화
                st.checkbox(f"{o}  ({'/'.join(where[o])})", key=f"ar_chk_{o}",
                            on_change=_ar_toggle, args=(o,))
            if len(shown) > LIMIT:
                st.caption(f"… 외 {len(shown) - LIMIT}개 — 검색으로 범위를 좁혀 주세요.")

    # ── 선택된 주문번호 + 수량 ──
    st.markdown(f"##### ✅ 선택된 주문번호 ({len(sel)}개)")
    if not sel:
        st.caption("위 목록에서 체크하면 여기에 표시됩니다.")
    else:
        st.button("🗑 전체 삭제", key="ar_clear_all", on_click=_ar_clear_all)
    for o in list(sel):
        c1, c2, c3 = st.columns([1, 6, 3])
        c1.button("✕", key=f"ar_rm_{o}", on_click=_ar_remove, args=(o,))
        c2.markdown(f"`{o}`  ({'/'.join(where.get(o, []))})")
        sel[o] = int(c3.number_input("수량", min_value=1, value=1, step=1,
                                     key=f"ar_qty_{o}", label_visibility="collapsed"))
    if sel:
        st.caption(f"체크 {len(sel)}개 · 총 수량 {sum(sel.values())}")

    # ── 추가할 행 정보 ──
    st.markdown("---")
    st.markdown("##### 📝 추가할 행 정보")
    code   = st.text_input("재고코드", key="ar_code")
    pname  = st.text_input("상품명",  key="ar_pname")
    option = st.text_input("옵션명",  key="ar_option")
    jname  = st.text_input("재고명",  key="ar_jname")

    ready = bool(sel) and all(x.strip() for x in [code, pname, option, jname])
    if st.button("✅ 실행", disabled=not ready, key="ar_run"):
        ok = False
        try:
            st.session_state['gen_add_op'] = {
                'selection': dict(sel), 'code': code, 'pname': pname,
                'option': option, 'jname': jname,
            }
            s = _rebuild_general(df, box_limit_val)
            _dd = f", 품주번호 중복 {s['dedup']}건에 번호 추가" if s and s.get('dedup') else ""
            st.session_state['gen_flash'] = (
                f"✅ 당첨자 상품 추가 완료 — 국내 {s['국내']}행, 해외 {s['해외']}행 "
                f"(총 수량 {s['qty']}){_dd}"
            )
            ok = True
        except Exception as e:
            st.session_state['gen_add_op'] = None
            st.error(f"❌ 처리 중 오류가 발생했습니다: {e}")
        if ok:
            st.session_state['gen_view'] = 'main'
            st.session_state['ar_sel'] = {}
            st.rerun()


def run_md_general():
    st.button(
        "◀ MD 창으로 돌아가기",
        on_click=lambda: st.session_state.update(page="md_main"),
        key="back_to_md_main_from_general"
    )

    if 'gen_step' not in st.session_state:
        st.session_state.gen_step = 1
    if 'gen_df_step1' not in st.session_state:
        st.session_state.gen_df_step1 = None
    if 'gen_df_step2' not in st.session_state:
        st.session_state.gen_df_step2 = None

    def go_next():
            st.session_state.gen_step = min(2, st.session_state.gen_step + 1)
    def go_prev():
            st.session_state.gen_step = max(1, st.session_state.gen_step - 1)

    st.title("📦 MD 자동화")

    col1, col2, col3 = st.columns([1,1,1])
    with col1:
        st.button("◀ 이전 단계", on_click=go_prev)
    with col2:
        st.markdown(f"### Step {st.session_state.gen_step} / 2")
    with col3:
        st.button("다음 단계 ▶", on_click=go_next)

    st.write("---")

    if st.session_state.gen_step == 1:
        st.subheader("1️⃣ 상품 나누기 진행")

        uploaded_file = st.file_uploader("▶ CSV 파일 업로드", type=["csv"], key="fs_csv_upload")
        if uploaded_file:
            df = pd.read_csv(uploaded_file, dtype=str)
            st.session_state["gen_df"] = df
            # 새 파일을 올리면 이전 작업(포카/행 추가/결과 파일) 초기화
            _sig = f"{uploaded_file.name}:{uploaded_file.size}"
            if st.session_state.get('gen_up_sig') != _sig:
                st.session_state['gen_up_sig'] = _sig
                for _k in ['gen_poka_cfgs', 'gen_add_op', 'gen_divided', 'gen_add_summary',
                           'gen_buf_all', 'gen_buf_dom', 'gen_buf_int']:
                    st.session_state.pop(_k, None)
                st.session_state['gen_view'] = 'main'
            st.success(f"CSV 업로드 완료: {df.shape[0]}행")
        else:
            df = st.session_state.get("gen_df", None)

        if df is not None:
            product_names = sorted(df["상품명"].dropna().unique())
            saved_weights = st.session_state.get("gen_custom_weights", {})
            new_weights = {}

            st.markdown("### 🧾 상품명과 무게 입력")
            st.markdown("""<style>
            .product-box {
                display: inline-block;
                width: 260px;
                margin: 10px 12px 10px 0;
                padding: 10px 10px 8px 10px;
                border: 1px solid #ddd;
                border-radius: 6px;
                vertical-align: top;
            }
            .product-name {
                font-size: 14px;
                font-weight: 500;
                margin-bottom: 4px;
                word-break: break-word;
            }
            .stNumberInput {
                margin-top: -4px;
            }
            </style>""", unsafe_allow_html=True)

            for i, prod in enumerate(product_names):
                try:
                    default_weight = int(float(df[df["상품명"] == prod]["상품무게"].dropna().iloc[0]))
                except Exception:
                    default_weight = 100

                with st.container():
                    cols = st.columns([1])
                    with cols[0]:
                        st.markdown(f"<div class='product-box'><div class='product-name'>{prod}</div>", unsafe_allow_html=True)
                        weight = st.number_input(
                            label="",
                            min_value=1,
                            value=saved_weights.get(prod, default_weight),
                            key=f"weight_{prod}",
                            label_visibility="collapsed"
                        )
                        st.markdown("</div>", unsafe_allow_html=True)
                        new_weights[prod] = weight

            st.session_state["gen_custom_weights"] = new_weights
            st.success("✅ 모든 무게 정보가 저장되었습니다.")

            # ── 특전 상품 설정: 상품금액(X열)이 0인 상품이 있을 때만 표시 ──
            _price0 = pd.to_numeric(df['상품금액'], errors='coerce').fillna(-1)
            special_names = sorted(df.loc[_price0 == 0, '상품명'].dropna().unique())
            new_special = {}
            if special_names:
                saved_special = st.session_state.get("gen_special_flags", {})
                st.markdown("### 🎁 특전 상품 설정")
                st.caption("특전으로 지정한 상품은 무게 계산에서 제외되며, 모두 '-1' 주문번호에 들어갑니다.")

                def _gen_toggle_all():
                    val = st.session_state["gsp_master"]
                    for p in special_names:
                        st.session_state[f"gsp_{p}"] = val

                _, col_master = st.columns([4, 1])
                with col_master:
                    st.toggle("전체 특전", key="gsp_master", on_change=_gen_toggle_all)
                st.markdown('<hr style="margin:4px 0;border:none;border-top:2px solid #555;">',
                            unsafe_allow_html=True)

                for prod in special_names:
                    cur = st.session_state.get(f"gsp_{prod}", saved_special.get(prod, False))
                    c_name, c_toggle = st.columns([4, 1])
                    with c_name:
                        st.markdown(f"**{prod}**")
                    with c_toggle:
                        cur = st.toggle("특전", value=cur, key=f"gsp_{prod}")
                    new_special[prod] = cur
                    st.markdown('<hr style="margin:2px 0;border:none;border-top:1px solid #333;">',
                                unsafe_allow_html=True)

                n_sp = sum(1 for v in new_special.values() if v)
                if n_sp:
                    st.info(f"📌 특전 상품 {n_sp}개 — 각 주문의 '-1' 주문번호에 들어갑니다.")
            st.session_state["gen_special_flags"] = new_special

        if df is not None:
            view = st.session_state.get('gen_view', 'main')
            if view == 'poka':
                _run_poka_flow(df, box_limit_val=15000)
            elif view == 'add':
                _run_add_rows(df, box_limit_val=15000)
            elif view == 'dabo':
                if st.button("← 돌아가기", key="gen_dabo_back"):
                    st.session_state['gen_view'] = 'main'
                    st.rerun()
                ou.render_panel("gen_dabo", st.session_state.get('gen_buf_all'),
                                f"일반상품_{datetime.datetime.now().strftime('%y%m%d')}",
                                recent_label="최근 작업한 파일")
            else:
                if st.session_state.get('gen_flash'):
                    st.success(st.session_state.pop('gen_flash'))

                # ① 기본 작업: 상품 나누기
                if st.button("✅ 상품 나누기 실행", key="gen_run"):
                    st.session_state['gen_poka_cfgs'] = None
                    st.session_state['gen_add_op'] = None
                    st.session_state['gen_divided'] = True
                    _rebuild_general(df, 15000)
                    st.success("GENERAL 변환 처리 완료! 아래에서 추가 작업을 선택할 수 있습니다.")

                # ② 상품 나누기 이후: 금액별 포토카드 추가 / 당첨자 상품 추가 (먼저 한 작업은 완료 후 버튼 숨김)
                if st.session_state.get('gen_divided'):
                    done_p = st.session_state.get('gen_poka_cfgs') is not None
                    done_a = st.session_state.get('gen_add_op') is not None

                    # 원본 시트 다운로드 (추가 작업 위에 배치)
                    if 'gen_buf_all' in st.session_state:
                        today = datetime.datetime.now().strftime("%y%m%d")
                        st.download_button("▶ 원본 시트 다운로드",
                            st.session_state['gen_buf_all'],
                            file_name=f"일반상품_{today}_원본.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            key="gen_dl_all")
                    if st.button("📦 다보내 해외 업로드 추가", key="gen_go_dabo"):
                        st.session_state['gen_view'] = 'dabo'
                        st.rerun()
                    st.markdown("---")
                    if done_p and done_a:
                        st.info("금액별 포토카드 추가와 당첨자 상품 추가가 모두 완료되었습니다. 위의 '원본 시트 다운로드' 버튼으로 받으세요.")
                    else:
                        st.markdown("##### ➕ 추가 작업")
                        c_p, c_a = st.columns(2)
                        if not done_p:
                            with c_p:
                                if st.button("💰 금액별 포토카드 추가", key="gen_go_poka"):
                                    st.session_state['gen_view'] = 'poka'
                                    st.session_state['gp_step'] = 1
                                    st.session_state['gp_configs'] = []
                                    st.session_state['gp_selected'] = []
                                    st.session_state['gp_scroll'] = True
                                    st.rerun()
                        if not done_a:
                            with (c_a if not done_p else c_p):
                                if st.button("📋 당첨자 상품 추가", key="gen_go_add"):
                                    st.session_state['gen_view'] = 'add'
                                    st.session_state['ar_sel'] = {}
                                    st.session_state['gp_scroll'] = True
                                    st.rerun()


    elif st.session_state.gen_step == 2:
        st.subheader("2️⃣ 가격 예측 및 카테고리 설정")
        def run_md_prediction():
            PRICE_TABLE_PATH = "가격테이블.xlsx"

            xlsx_file = st.file_uploader("▶ Step1 결과물 업로드 (XLSX)", type=["xlsx"], key="xlsx_upload")
            if xlsx_file:
                wb = pd.read_excel(xlsx_file, sheet_name=None)
                df_origin = wb['원본']
                df_domestic = wb['국내']
                df_stock = wb['재고_값']
                df_domestic.columns = df_domestic.columns.str.strip()
                if '상품명' not in df_domestic.columns:
                    raise KeyError("❗ 국내 시트에 '상품명' 컬럼이 없습니다. 컬럼명을 확인하세요.")
                df_international = wb['해외']
                df_international.columns = df_international.columns.str.strip()
                if '상품명' not in df_international.columns:
                    raise KeyError("❗ 해외 시트에 '상품명' 컬럼이 없습니다. 컬럼명을 확인하세요.")

                category_options = [
                    "멤버십키트","키링", "로브", "가방", "담요", "응원봉(파우치)", "맨투맨", "숄더백", "에코백", "트랙수트", "후드",
                    "머플러", "티셔츠", "쉬폰포스터", "슬로건", "작은인형", "헤드폰", "슬리퍼", "모자류",
                    "포스터", "지류", "퍼즐", "티켓홀더백", "노트", "목걸이등악세서리", "학용품",
                    "엽서", "아크릴스탠드", "컵", "파우치", "트레이딩포토카드", "양말류", "코스터",
                    "포토카드(증정)", "포토키트", "향수","CD","앨범(키위)","앨범(일반)"
                ]

                st.subheader("1️⃣ 재고명별 카테고리 선택")
                product_names = sorted(df_stock['이름'].dropna().unique())
                category_map = {}
                for prod in product_names:
                    category_map[prod] = st.selectbox(f"{prod}", category_options, key=f"cat_{prod}")

                if st.button("✅ 예측 실행"):
                    st.success("예측 처리 중...")

                    df_domestic['카테고리'] = df_domestic['재고명'].map(category_map)
                    df_international['카테고리'] = df_international['재고명'].map(category_map)

                    weight_table = pd.read_excel(PRICE_TABLE_PATH, sheet_name='MD청구무게')
                    weight_dict = dict(zip(weight_table['카테고리'], weight_table['MD청구무게']))

                    df_domestic['실청구무게'] = df_domestic['카테고리'].map(weight_dict).fillna(0).astype(int) * df_domestic['수량']
                    df_international['실청구무게'] = df_international['카테고리'].map(weight_dict).fillna(0).astype(int) * df_international['수량']

                    def summarize(df, label):
                        df['상품무게'] = pd.to_numeric(df['상품무게'], errors='coerce').fillna(0) * df['수량']
                        summary = df.groupby('주문번호').agg({
                            '상품무게': 'sum',
                            '실청구무게': 'sum',
                            '수량': 'sum',
                            '국가코드': 'first'
                        }).reset_index()
                        summary['보정청구무게'] = summary['실청구무게'].apply(lambda x: int(math.ceil(x / 500.0)) * 500)
                        return summary

                    dom_pivot = summarize(df_domestic.copy(), '국내')
                    int_pivot = summarize(df_international.copy(), '해외')

                    price_table = pd.read_excel(PRICE_TABLE_PATH, sheet_name='해외배송백데이터')
                    price_table['무게'] = price_table['무게'].astype(int)

                    def find_prices(row):
                        matched = price_table[(price_table['국가코드'] == row['국가코드']) & (price_table['무게'] == row['보정청구무게'])]
                        if matched.empty:
                            return pd.Series([np.nan, np.nan])
                        return pd.Series([
                            matched.iloc[0]['다보내배송비'],
                            matched.iloc[0]['패박배송비']
                        ])

                    int_pivot[['다보내 예상 금액', '패박 예상 금액']] = int_pivot.apply(find_prices, axis=1)

                    def calc_labors(qty):
                        dabo = 1000 + min(1000, max(0, (qty - 4) * 50)) + 100
                        if qty >= 5:
                            fast = 1200 + (qty - 4) * 70 + 150
                        else:
                            fast = 1200 + 150
                        return pd.Series([dabo, fast])

                    int_pivot[['다보내 작업비', '패스트박스 작업비']] = int_pivot['수량'].apply(calc_labors)
                    int_pivot['다보내 총 배송비'] = int_pivot['다보내 예상 금액'] + int_pivot['다보내 작업비']
                    int_pivot['패스트박스 총 배송비'] = int_pivot['패박 예상 금액'] + int_pivot['패스트박스 작업비']

                    def add_total(df):
                        numeric_cols = df.select_dtypes(include=[np.number]).columns
                        total = df.loc[~df['주문번호'].eq('총 합계'), numeric_cols].sum()
                        total['주문번호'] = '총 합계'
                        return pd.concat([df, pd.DataFrame([total])], ignore_index=True)

                    dom_pivot[['다보내 예상 금액', '패박 예상 금액']] = dom_pivot.apply(lambda row: pd.Series([
                        2300 + 1000 + min(1000, max(0, (row['수량'] - 4) * 50)) + 100,
                        2100 + 1100 + ((row['수량'] - 4) * 70 + 150 if row['수량'] >= 5 else 150)
                    ]), axis=1)

                    dom_pivot = add_total(dom_pivot)
                    int_pivot = add_total(int_pivot)

                    dom_pivot['고객수령금액'] = dom_pivot['상품무게'].apply(lambda w: math.ceil(w / 15000) * 3000)

                    admin_price_table = pd.read_excel(PRICE_TABLE_PATH, sheet_name='프롬어드민가격테이블')
                    admin_price_table['무게'] = admin_price_table['무게'].astype(int)

                    def get_admin_price(row):
                        weight = row['상품무게']
                        country = row['국가코드']

                        if weight <= 15000:
                            rounded = math.ceil(weight / 1000) * 1000
                            match = admin_price_table[
                                (admin_price_table['국가코드'] == country) &
                                (admin_price_table['무게'] == rounded)
                            ]
                            if not match.empty:
                                return match.iloc[0]['수령금액']
                            return 0
                        else:
                            base_match = admin_price_table[
                                (admin_price_table['국가코드'] == country) &
                                (admin_price_table['무게'] == 15000)
                            ]
                            base_price = base_match.iloc[0]['수령금액'] if not base_match.empty else 0
                            excess_weight = weight - 1000
                            extra_unit_count = math.ceil(excess_weight / 1000)
                            unit_match = admin_price_table[
                                (admin_price_table['국가코드'] == country) &
                                (admin_price_table['무게'] == 1000)
                            ]
                            unit_price = unit_match.iloc[0]['수령금액'] if not unit_match.empty else 0
                            return base_price + extra_unit_count * unit_price

                    int_pivot['고객수령금액'] = int_pivot.apply(get_admin_price, axis=1)
                    int_pivot['고객수령금액'] *= 1.3

                    total_dom_rows = len(dom_pivot[dom_pivot['주문번호'] != '총 합계'])
                    total_int_rows = len(int_pivot[int_pivot['주문번호'] != '총 합계'])
                    total_rows = total_dom_rows + total_int_rows

                    ratio_international = total_int_rows / total_rows if total_rows else 0
                    ratio_japan = len(int_pivot[(int_pivot['국가코드'] == 'JP') & (int_pivot['주문번호'] != '총 합계')]) / total_rows if total_rows else 0

                    dabo_domestic_sum = dom_pivot[dom_pivot['주문번호'] != '총 합계']['다보내 예상 금액'].sum()
                    dabo_international_sum = int_pivot[int_pivot['주문번호'] != '총 합계']['다보내 총 배송비'].sum()

                    fast_domestic_sum = dom_pivot[dom_pivot['주문번호'] != '총 합계']['패박 예상 금액'].sum()
                    fast_international_sum = int_pivot[int_pivot['주문번호'] != '총 합계']['패스트박스 총 배송비'].sum()

                    diff = abs(dabo_domestic_sum + dabo_international_sum - fast_domestic_sum - fast_international_sum)
                    recommendation = "다보내" if (dabo_domestic_sum + dabo_international_sum) < (fast_domestic_sum + fast_international_sum) else "패스트박스"

                    total_customer_amount = dom_pivot[dom_pivot['주문번호'] != '총 합계']['고객수령금액'].sum() + \
                        int_pivot[int_pivot['주문번호'] != '총 합계']['고객수령금액'].sum()

                    domestic_international_ratio = f"{ratio_international * 100:.1f}%"
                    japan_ratio = f"{ratio_japan * 100:.1f}%"
                    prediction_summary = pd.DataFrame([{
                        "국내/해외비율": domestic_international_ratio,
                        "일본 비율": japan_ratio,
                        "다보내_국내예측": int(dabo_domestic_sum),
                        "다보내_해외 예측": int(dabo_international_sum),
                        "패박_국내예측": int(fast_domestic_sum),
                        "패박_해외예측": int(fast_international_sum),
                        "예측차이가격": int(diff),
                        "추천물류사": recommendation,
                        "고객수령금액": int(total_customer_amount)
                    }])
                    prediction_summary["다보내 총합"] = int(dabo_domestic_sum + dabo_international_sum)
                    prediction_summary["패박 총합"] = int(fast_domestic_sum + fast_international_sum)

                    lowest_cost = min(int(dabo_domestic_sum + dabo_international_sum), int(fast_domestic_sum + fast_international_sum))
                    recommendation_pl = int(total_customer_amount) - lowest_cost
                    prediction_summary["추천물류사P/L"] = recommendation_pl

                    output = io.BytesIO()
                    with pd.ExcelWriter(output, engine='openpyxl') as writer:
                        prediction_summary.to_excel(writer, sheet_name='예측금액', index=False, startcol=1, startrow=1)
                        ws = writer.book["예측금액"]
                        ws['B5'] = "다보내 총합"
                        ws['C5'] = "패박 총합"
                        ws['B6'] = int(dabo_domestic_sum + dabo_international_sum)
                        ws['C6'] = int(fast_domestic_sum + fast_international_sum)

                        wb['예측'] = None
                        df_origin.to_excel(writer, sheet_name='원본', index=False)
                        df_domestic.to_excel(writer, sheet_name='국내_주문서', index=False)
                        df_international.to_excel(writer, sheet_name='해외_주문서', index=False)
                        dom_pivot.to_excel(writer, sheet_name='국내_가격', index=False)
                        int_pivot.to_excel(writer, sheet_name='해외_가격', index=False)
                        inventory = df_origin.groupby('상품명')['수량'].sum().reset_index().rename(columns={'상품명': '이름', '수량': '갯수'})
                        inventory.to_excel(writer, sheet_name='재고_값', index=False)
                    output.seek(0)

                    st.success("예측 완료 ✅")
                    st.download_button("▶ 예측 결과 다운로드", output, file_name="예측결과.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                    st.subheader("📊 결과 값 요약")
                    st.dataframe(prediction_summary.style.format(na_rep="-", precision=0), use_container_width=True)

        run_md_prediction()
