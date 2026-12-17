"""다보내 해외 업로드 시트 생성 (SS / General / 앨범 공용)

엑셀의 '해외' 시트를 복사해 '해외 업로드' 시트를 만든다.
  1) P(신분증 번호), R(패키지명), S(상품명(내부용)), V(재고명) 열 삭제
  2) 주문번호 뒤에 '이지어드민 송장번호' 열 추가
  3) 상품명 뒤에 '상품명 영문', 옵션명 뒤에 '옵션명 영문' 열 추가
  4) 맨 끝에 HS CODE, LOSS 번호, TAX ID (또는 EORI 번호), 제조사 제품 ID (MPN), 표준 제품 ID (GTIN) 추가
  5) 상품명 값에 맞춰 상품명 영문 / 옵션명 영문 / HS CODE 채우기
"""
import io
import hashlib
from copy import copy

import streamlit as st
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

SRC_SHEET = "해외"
UPLOAD_SHEET = "해외 업로드"
TAIL_COLS = ["HS CODE", "LOSS 번호", "TAX ID (또는 EORI 번호)",
             "제조사 제품 ID (MPN)", "표준 제품 ID (GTIN)"]

# 삭제 대상: (정확한 헤더, 포함 키워드, 원본 열 번호(폴백))
_DELETE = [
    ("신분증 번호", "신분증", 16),        # P
    ("패키지명", "패키지", 18),          # R
    ("상품명(내부용)", "내부용", 19),     # S
    ("재고명", "재고명", 22),            # V
    ("희망배송사", "희망배송", None),     # 있으면 삭제
    ("판매사 품주번호", "품주번호", None),  # 있으면 삭제
]


def _norm(v):
    return "" if v is None else str(v).strip()


def _find_col(ws, exact, contains=None):
    heads = [_norm(c.value) for c in ws[1]]
    for i, h in enumerate(heads, 1):
        if h == exact:
            return i
    if contains:
        for i, h in enumerate(heads, 1):
            if contains in h:
                return i
    return None


def get_product_names(xlsx_bytes):
    """해외 시트 재고명 중복 제거 목록 → [(재고명, '원본' 시트의 상품명(여러 개면 ' | '로 연결))].
    해외 시트가 없으면 None."""
    wb = load_workbook(io.BytesIO(xlsx_bytes), read_only=True, data_only=True)
    try:
        if SRC_SHEET not in wb.sheetnames:
            return None

        # '원본' 시트: 재고명 → 원래 상품명
        orig = {}
        if "원본" in wb.sheetnames:
            rows0 = wb["원본"].iter_rows(values_only=True)
            h0 = next(rows0, None)
            if h0:
                h0 = [_norm(h) for h in h0]
                if "재고명" in h0 and "상품명" in h0:
                    ij0, ip0 = h0.index("재고명"), h0.index("상품명")
                    for r in rows0:
                        if max(ij0, ip0) >= len(r):
                            continue
                        j, pn = _norm(r[ij0]), _norm(r[ip0])
                        if j and pn and pn not in orig.setdefault(j, []):
                            orig[j].append(pn)

        ws = wb[SRC_SHEET]
        rows = ws.iter_rows(values_only=True)
        head = next(rows, None)
        if not head:
            return []
        heads = [_norm(h) for h in head]
        ij = heads.index("재고명") if "재고명" in heads else None
        ip = heads.index("상품명") if "상품명" in heads else None
        if ij is None and ip is None:
            ip = 19
        out, seen = [], set()
        for r in rows:
            j = _norm(r[ij]) if ij is not None and ij < len(r) else ""
            if not j:
                j = _norm(r[ip]) if ip is not None and ip < len(r) else ""
            if j and j not in seen:
                seen.add(j)
                out.append((j, " | ".join(orig.get(j, []))))
        return out
    finally:
        wb.close()


def build_upload_sheet(wb, mapping, key_mode="stock"):
    """wb 안의 '해외' 시트를 복사해 '해외 업로드' 시트 생성. mapping: {재고명: (영문명, 영문옵션, HS)}"""
    if SRC_SHEET not in wb.sheetnames:
        raise ValueError("'해외' 시트가 없습니다.")
    if UPLOAD_SHEET in wb.sheetnames:
        del wb[UPLOAD_SHEET]
    src = wb[SRC_SHEET]
    ws = wb.copy_worksheet(src)
    ws.title = UPLOAD_SHEET

    # 매칭 기준값(재고명, 없으면 상품명)을 삭제 전에 행별로 저장
    c_j = _find_col(ws, "재고명")
    c_p = _find_col(ws, "상품명")
    c_o = _find_col(ws, "옵션명")
    row_keys = {}
    for r in range(2, ws.max_row + 1):
        if key_mode == "name_opt":      # (상품명, 옵션명) 기준 — SS
            row_keys[r] = (_norm(ws.cell(r, c_p).value) if c_p else "",
                           _norm(ws.cell(r, c_o).value) if c_o else "")
            continue
        j = _norm(ws.cell(r, c_j).value) if c_j else ""   # 재고명 기준 — General/앨범
        if not j and c_p:
            j = _norm(ws.cell(r, c_p).value)
        row_keys[r] = j

    # 1) 열 삭제 (뒤에서부터)
    del_idx = set()
    for exact, kw, fallback in _DELETE:
        c = _find_col(ws, exact, kw) or fallback
        if c and c <= ws.max_column:
            del_idx.add(c)
    for c in sorted(del_idx, reverse=True):
        ws.delete_cols(c)

    def _insert_after(anchor_header, new_header):
        c = _find_col(ws, anchor_header)
        if c is None:
            raise ValueError(f"'{anchor_header}' 열을 찾지 못했습니다.")
        ws.insert_cols(c + 1)
        ws.cell(1, c + 1).value = new_header
        h = ws.cell(1, c)
        n = ws.cell(1, c + 1)
        n._style = copy(h._style)
        return c + 1

    # 2) 이지어드민 송장번호 (주문번호 뒤)
    _insert_after("주문번호", "이지어드민 송장번호")
    # 3) 상품명 영문 / 옵션명 영문
    _insert_after("상품명", "상품명 영문")
    _insert_after("옵션명", "옵션명 영문")
    # 4) 끝에 추가 열
    last = ws.max_column
    for k, h in enumerate(TAIL_COLS, 1):
        cell = ws.cell(1, last + k)
        cell.value = h
        cell._style = copy(ws.cell(1, last)._style)

    # 5) 값 채우기
    c_name_en = _find_col(ws, "상품명 영문")
    c_opt_en = _find_col(ws, "옵션명 영문")
    c_hs = _find_col(ws, "HS CODE")
    for r in range(2, ws.max_row + 1):
        key = row_keys.get(r)
        if key in mapping:
            en, opt, hs = mapping[key]
            if en:
                ws.cell(r, c_name_en).value = en
            if opt:
                ws.cell(r, c_opt_en).value = opt
            if hs:
                ws.cell(r, c_hs).value = hs

    # 시트 순서는 맨 끝 유지, 열 너비는 원본 시트 값을 쓰지 않고 기본값 사용
    return ws, get_column_letter(c_hs)


def add_upload_sheet(xlsx_bytes, mapping, key_mode="stock"):
    """xlsx 바이트 → '해외 업로드' 시트가 추가된 xlsx 바이트, HS CODE 열 문자"""
    wb = load_workbook(io.BytesIO(xlsx_bytes))
    _, hs_letter = build_upload_sheet(wb, mapping, key_mode)
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue(), hs_letter


def _k(prefix, name, field):
    return f"{prefix}_{field}_{hashlib.md5(name.encode('utf-8')).hexdigest()[:10]}"


def names_inputs(names, prefix):
    """재고명별 입력칸 3개(상품명 영문 / 옵션명 영문 / HS CODE).
    names: 문자열 또는 (재고명, 원본 상품명) 목록. 제목은 '재고명 / 원본 상품명'. 반환: {재고명: (영문명, 영문옵션, HS)}"""
    mapping = {}
    for item in names:
        j, orig = (item, "") if isinstance(item, str) else (item[0], item[1])
        label = f"{j} / {orig}" if orig and orig != j else j
        st.markdown(f"**{label}**")
        c1, c2, c3 = st.columns(3)
        en = c1.text_input("상품명 영문", key=_k(prefix, j, "en"))
        op = c2.text_input("옵션명 영문", key=_k(prefix, j, "op"))
        hs = c3.text_input("HS CODE", key=_k(prefix, j, "hs"))
        mapping[j] = (en.strip(), op.strip(), hs.strip())
    return mapping


def render_panel(prefix, recent_bytes, file_base, recent_label="최근 작업한 파일"):
    """'다보내 해외 업로드 추가' 화면. recent_bytes: 최근 작업 파일(없으면 None)"""
    st.markdown("##### 📦 다보내 해외 업로드 추가")
    options = ([f"{recent_label} 사용"] if recent_bytes else []) + ["파일 업로드"]
    src = st.radio("원본 파일", options, key=f"{prefix}_src", horizontal=True)
    if src == "파일 업로드":
        up = st.file_uploader("▶ '해외' 시트가 있는 xlsx 업로드", type=["xlsx"], key=f"{prefix}_up")
        data = up.getvalue() if up is not None else None
    else:
        data = recent_bytes
    if data is None:
        st.caption("파일을 선택하면 해외 시트의 재고명 목록이 표시됩니다.")
        return

    try:
        names = get_product_names(data)
    except Exception as e:
        st.error(f"파일을 읽지 못했습니다: {e}")
        return
    if names is None:
        st.error("'해외' 시트가 없는 파일입니다.")
        return
    if not names:
        st.info("해외 시트에 재고명이 없어 '해외 업로드' 시트를 만들 수 없습니다.")
        return

    st.caption(f"해외 시트 재고명 {len(names)}개")
    mapping = names_inputs(names, prefix)

    if st.button("✅ 해외 업로드 시트 생성", key=f"{prefix}_go"):
        try:
            out, hs_letter = add_upload_sheet(data, mapping)
            st.session_state[f"{prefix}_out"] = (out, hs_letter)
        except Exception as e:
            st.session_state.pop(f"{prefix}_out", None)
            st.error(f"생성 실패: {e}")
    res = st.session_state.get(f"{prefix}_out")
    if res:
        out, hs_letter = res
        st.success(f"'{UPLOAD_SHEET}' 시트가 추가되었습니다. (HS CODE는 {hs_letter}열)")
        st.download_button("▶ 해외 업로드 포함 파일 다운로드", out,
                           file_name=f"{file_base}_해외업로드.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                           key=f"{prefix}_dl")


# ───────────────────────────────────────────────────
# MD 무게 관리 시트의 '다보내 해외 업로드' 탭 (SS 영문명/HS CODE 저장·재사용)
#   A: 상품명 / B: 옵션명 / C: 상품명 영문 / D: 옵션명 영문 / E: HS CODE
# ───────────────────────────────────────────────────
DABO_SHEET = "다보내 해외 업로드"


def _dabo_ws():
    from weight_db import _client, WEIGHT_SPREADSHEET_ID
    sh = _client().open_by_key(WEIGHT_SPREADSHEET_ID)
    return sh.worksheet(DABO_SHEET)


@st.cache_data(ttl=120)
def _load_dabo_cached():
    """{(상품명, 옵션명): (상품명 영문, 옵션명 영문, HS CODE)} — 실패하면 예외 (실패 결과는 캐시되지 않음)"""
    vals = _dabo_ws().get_all_values()
    out = {}
    for i, r in enumerate(vals):
        r = list(r) + [""] * 5
        if i == 0 and r[0].strip() == "상품명":
            continue
        a, b = r[0].strip(), r[1].strip()
        if a:
            out[(a, b)] = (r[2].strip(), r[3].strip(), r[4].strip())
    return out


def load_dabo_db():
    """(db, 오류메시지)"""
    try:
        return _load_dabo_cached(), ""
    except Exception as e:
        return {}, f"{type(e).__name__}: {e}"


def save_dabo_rows(mapping):
    """mapping {(상품명, 옵션명): (영문명, 영문옵션, HS)} 를 시트에 적재(있으면 C~E 갱신, 없으면 추가).
    값이 모두 빈 항목은 건너뜀. 반환: (성공여부, 메시지)"""
    items = [(k, v) for k, v in mapping.items() if any(x for x in v)]
    if not items:
        return True, "저장할 입력값이 없어 시트에 적재하지 않았습니다."
    try:
        ws = _dabo_ws()
        vals = ws.get_all_values()
        idx = {}
        for i, r in enumerate(vals, 1):
            r = list(r) + [""] * 5
            if i == 1 and r[0].strip() == "상품명":
                continue
            if r[0].strip():
                idx[(r[0].strip(), r[1].strip())] = (i, tuple(x.strip() for x in r[2:5]))
        updates, appends = [], []
        for (a, b), v in items:
            if (a, b) in idx:
                row_no, old = idx[(a, b)]
                if tuple(v) != old:
                    updates.append({"range": f"C{row_no}:E{row_no}", "values": [list(v)]})
            else:
                appends.append([a, b, v[0], v[1], v[2]])
        if updates:
            ws.batch_update(updates, value_input_option="RAW")
        if appends:
            ws.append_rows(appends, value_input_option="RAW")
        _load_dabo_cached.clear()
        return True, f"'{DABO_SHEET}' 시트에 적재 완료 (신규 {len(appends)}건, 수정 {len(updates)}건)"
    except Exception as e:
        return False, f"'{DABO_SHEET}' 시트 적재 실패: {type(e).__name__}: {e}"


def pair_inputs(pairs, prefix):
    """(상품명, 옵션명)별 입력칸 3개. 시트에 저장된 값이 있으면 미리 채움. 반환: {(상품명, 옵션명): (en, op, hs)}"""
    db, err = load_dabo_db()
    if err:
        st.warning(f"'{DABO_SHEET}' 시트를 불러오지 못했습니다 — {err}")
    mapping, filled = {}, 0

    def _refresh():
        _load_dabo_cached.clear()
        for a_, b_ in pairs:
            for f_ in ("en", "op", "hs"):
                st.session_state.pop(_k(prefix, f"{a_}\x00{b_}", f_), None)

    hit = sum(1 for pr in pairs if pr in db)
    c_info, c_btn = st.columns([4, 1])
    c_info.caption(f"시트 저장 {len(db)}건 중 이번 목록 {len(pairs)}개 중 {hit}개 일치")
    c_btn.button("🔄 시트 다시 불러오기", key=f"{prefix}_reload", on_click=_refresh)
    for a, b in pairs:
        kk = f"{a}\x00{b}"
        ken, kop, khs = _k(prefix, kk, "en"), _k(prefix, kk, "op"), _k(prefix, kk, "hs")
        if (a, b) in db and ken not in st.session_state:
            v = db[(a, b)]
            st.session_state[ken], st.session_state[kop], st.session_state[khs] = v
            filled += 1
        st.markdown(f"**{a} / {b}**" if b and b != a else f"**{a}**")
        c1, c2, c3 = st.columns(3)
        en = c1.text_input("상품명 영문", key=ken)
        op = c2.text_input("옵션명 영문", key=kop)
        hs = c3.text_input("HS CODE", key=khs)
        mapping[(a, b)] = (en.strip(), op.strip(), hs.strip())
    return mapping
