# usage_log.py
# 사용 로그 기록(누가 / 언제 / 어떤 기능) + 관리자 전용 조회 화면
#
# [필요 설정 — Streamlit Cloud > Settings > Secrets]
#   admin_password = "원하는비밀번호"     # 사용 로그 화면 비밀번호 (필수, 맨 위에 입력)
#
# 저장 위치: 이미 연결되어 있는 무게 DB 구글 시트 안에 '사용로그' 탭을 자동으로 만들어 저장
#           (추가 공유/권한 설정 불필요). 구글 시트 연결이 안 되면 서버 임시 파일에 대신 기록.
import csv
import hmac
import os
import threading
from datetime import datetime, timedelta, timezone

import pandas as pd
import streamlit as st

try:
    from weight_db import WEIGHT_SPREADSHEET_ID, WEIGHT_SHEET_NAME
except Exception:                      # weight_db를 못 불러와도 로그 기능은 동작하도록
    WEIGHT_SPREADSHEET_ID, WEIGHT_SHEET_NAME = "", "재고무게DB"

LOG_TAB = "사용로그"
LOCAL_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "usage_log_local.csv")
HEADER = ["일시", "사용자", "기능", "동작", "상세"]
KST = timezone(timedelta(hours=9))

# 페이지 키 → 화면에 보일 기능 이름
PAGE_NAMES = {
    "main": "메인 메뉴",
    "album_copy_nnnnnnn_copy": "앨범 나누기",
    "md_main": "MD 나누기 (메뉴)",
    "md_fs": "MD > FS 나누기",
    "md_ss": "MD > SS 나누기",
    "md_general": "MD > 일반상품 (MD 자동화)",
    "photocard": "포토카드 개수",
    "invoice_main": "송장",
    "logistics_simulator": "물류비 시뮬레이터",
    "supplies": "부자재 관리",
    "usage_log": "사용 로그 (관리자)",
}

# 버튼 클릭 기록에서 제외할 화면(메뉴 이동용) / 라벨(단순 이동·새로고침)
_SKIP_PAGES = {"main", "md_main", "usage_log"}
_SKIP_LABEL_PREFIX = ("◀", "←", "⬅", "🔄", "다음", "이전", "✕", "취소")

_ASYNC = True                      # False면 동기 기록(테스트용)
_lock = threading.Lock()
_ws_cache = {"ws": None}


# ───────────────────────────────────────────────────
# 사용자 / 관리자 판별
# ───────────────────────────────────────────────────
def current_user() -> str:
    """로그인한 사용자의 이메일 (Streamlit Cloud 이메일 공유 로그인). 없으면 '(알 수 없음)'."""
    u = getattr(st, "user", None)
    if u is None:
        u = getattr(st, "experimental_user", None)   # 구버전 호환
    email = None
    if u is not None:
        try:
            email = u.get("email") if hasattr(u, "get") else getattr(u, "email", None)
        except Exception:
            email = getattr(u, "email", None)
    return str(email).strip().lower() if email else "(알 수 없음)"


def _secret(name, default=None):
    try:
        return st.secrets.get(name, default)
    except Exception:
        return default


def is_admin() -> bool:
    """사용 로그 화면: 비밀번호를 맞게 입력한 세션만 True."""
    return bool(st.session_state.get("ul_auth"))


def _password_gate() -> bool:
    """비밀번호 입력 화면. 통과하면 True."""
    if is_admin():
        return True
    pw = str(_secret("admin_password", "") or "")
    if not pw:
        st.error("관리자 비밀번호가 설정되어 있지 않습니다. (secrets에 admin_password 추가 필요)")
        return False
    fails = st.session_state.get("ul_fail", 0)
    if fails >= 5:
        st.error("비밀번호를 5회 틀렸습니다. 페이지를 새로고침한 뒤 다시 시도해 주세요.")
        return False
    with st.form("ul_login"):
        entered = st.text_input("관리자 비밀번호", type="password")
        ok = st.form_submit_button("확인")
    if ok:
        if hmac.compare_digest(entered.encode("utf-8"), pw.encode("utf-8")):
            st.session_state["ul_auth"] = True
            st.session_state["ul_fail"] = 0
            st.rerun()
        else:
            st.session_state["ul_fail"] = fails + 1
            st.error(f"비밀번호가 올바르지 않습니다. ({fails + 1}/5)")
    return False


# ───────────────────────────────────────────────────
# 구글 시트 연결
# ───────────────────────────────────────────────────
def _open_ws(creds_info: dict, sid: str):
    """무게 DB 시트(이미 서비스 계정에 연결됨) 안의 '사용로그' 탭을 열고, 없으면 만든다."""
    import gspread
    from google.oauth2.service_account import Credentials

    creds = Credentials.from_service_account_info(
        creds_info,
        scopes=["https://www.googleapis.com/auth/spreadsheets",
                "https://www.googleapis.com/auth/drive"],
    )
    gc = gspread.authorize(creds)
    sid = sid or WEIGHT_SPREADSHEET_ID
    sh = gc.open_by_key(sid)

    try:
        return sh.worksheet(LOG_TAB)
    except gspread.exceptions.WorksheetNotFound:
        pass

    # 무게 DB 보호: 무게 탭을 찾을 수 없는 상태에서 탭을 추가하면
    # weight_db가 '첫 번째 탭을 무게 탭으로 쓰는 규칙'이 깨질 수 있으므로 만들지 않음
    if sid == WEIGHT_SPREADSHEET_ID:
        titles = [w.title for w in sh.worksheets()]
        if WEIGHT_SHEET_NAME not in titles:
            raise RuntimeError(f"무게 시트에 '{WEIGHT_SHEET_NAME}' 탭이 없어 로그 탭을 만들지 않았습니다.")
    ws = sh.add_worksheet(title=LOG_TAB, rows=5000, cols=len(HEADER))
    ws.append_row(HEADER, value_input_option="RAW")
    return ws


def _creds_and_cfg():
    info = _secret("gcp_service_account")
    sid = str(_secret("usage_log_spreadsheet_id", "") or "")      # (선택) 다른 시트를 쓰고 싶을 때만
    return (dict(info) if info else None), sid


def _append_local(row):
    """서버 임시 파일에도 기록 (구글 시트 연결 실패 시 대비. 앱 재시작 시 사라질 수 있음)."""
    try:
        new = not os.path.exists(LOCAL_FILE)
        with open(LOCAL_FILE, "a", newline="", encoding="utf-8") as f:
            w = csv.writer(f)
            if new:
                w.writerow(HEADER)
            w.writerow(row)
    except Exception:
        pass


def _read_local() -> pd.DataFrame:
    try:
        if os.path.exists(LOCAL_FILE):
            return pd.read_csv(LOCAL_FILE, dtype=str, encoding="utf-8").fillna("")
    except Exception:
        pass
    return pd.DataFrame(columns=HEADER)


def _append(creds_info, sid, row):
    """로그 1행 추가 (임시 파일 + 구글 시트). 실패해도 앱 동작에는 영향 없음."""
    with _lock:
        _append_local(row)
    if not creds_info:
        return
    try:
        with _lock:
            ws = _ws_cache["ws"]
            if ws is None:
                ws = _ws_cache["ws"] = _open_ws(creds_info, sid)
            try:
                ws.append_row(row, value_input_option="RAW")
            except Exception:
                _ws_cache["ws"] = None            # 연결이 끊겼다면 한 번 재시도
                ws = _ws_cache["ws"] = _open_ws(creds_info, sid)
                ws.append_row(row, value_input_option="RAW")
    except Exception:
        pass


# ───────────────────────────────────────────────────
# 기록 함수
# ───────────────────────────────────────────────────
def log_event(feature: str, action: str, detail: str = ""):
    """누가(현재 로그인 사용자) / 언제 / 어떤 기능·동작을 했는지 한 줄 기록."""
    try:
        creds_info, sid = _creds_and_cfg()
        row = [datetime.now(KST).strftime("%Y-%m-%d %H:%M:%S"), current_user(),
               feature, action, detail]
        if _ASYNC:
            threading.Thread(target=_append, args=(creds_info, sid, row),
                             daemon=True).start()
        else:
            _append(creds_info, sid, row)
    except Exception:
        pass


def log_page_view(page: str):
    """화면(기능)이 바뀔 때마다 1회 기록. 같은 화면에서의 재실행(rerun)은 기록하지 않음."""
    try:
        if page == "usage_log":
            return
        if st.session_state.get("_ul_page") == page:
            return
        st.session_state["_ul_page"] = page
        log_event(PAGE_NAMES.get(page, str(page)), "접속" if page == "main" else "화면 열기")
    except Exception:
        pass


def _should_log_click(label) -> bool:
    label = str(label or "").strip()
    if not label or label.startswith(_SKIP_LABEL_PREFIX) or "새로고침" in label:
        return False
    return st.session_state.get("page", "main") not in _SKIP_PAGES


def install_tracking():
    """st.button / st.download_button 클릭을 자동 기록 (각 기능 코드를 일일이 수정하지 않아도 됨)."""
    if getattr(st.button, "_ul_wrapped", False):
        return                                     # 재실행 시 중복 적용 방지

    _orig_button = st.button
    _orig_download = st.download_button

    def _page_name():
        p = st.session_state.get("page", "main")
        return PAGE_NAMES.get(p, str(p))

    def button(label, *a, **k):
        clicked = _orig_button(label, *a, **k)
        if clicked and _should_log_click(label):
            log_event(_page_name(), "버튼", str(label))
        return clicked

    def download_button(label, *a, **k):
        clicked = _orig_download(label, *a, **k)
        if clicked and _should_log_click(label):
            log_event(_page_name(), "다운로드", str(label))
        return clicked

    button._ul_wrapped = True
    download_button._ul_wrapped = True
    st.button = button
    st.download_button = download_button


# ───────────────────────────────────────────────────
# 관리자 전용 조회 화면
# ───────────────────────────────────────────────────
@st.cache_data(ttl=30, show_spinner="로그 불러오는 중...")
def _load_logs():
    """(로그 DataFrame, 안내 문구). 구글 시트를 읽을 수 없으면 서버 임시 기록으로 대체."""
    creds_info, sid = _creds_and_cfg()
    err = "secrets에 gcp_service_account 설정이 없습니다."
    if creds_info:
        try:
            ws = _open_ws(creds_info, sid)
            df = pd.DataFrame(ws.get_all_records())
            for c in HEADER:
                if c not in df.columns:
                    df[c] = ""
            return df[HEADER], ""
        except Exception as e:
            err = f"{type(e).__name__} {e}".strip()
    df = _read_local()
    for c in HEADER:
        if c not in df.columns:
            df[c] = ""
    return df[HEADER], (f"⚠️ 구글 시트에 연결하지 못해 서버 임시 기록만 표시합니다 "
                        f"(앱이 재시작되면 사라질 수 있음). 원인: {err}")


def run_usage_log_page():
    st.button("◀ 메인으로 돌아가기", key="ul_back",
              on_click=lambda: st.session_state.update(page="main"))
    st.title("📈 사용 로그")

    # 비밀번호를 맞게 입력해야 내용 표시 (주소창에 page=usage_log 를 직접 입력해도 동일)
    if not _password_gate():
        return
    st.button("🔒 잠그기", key="ul_logout",
              on_click=lambda: st.session_state.update(ul_auth=False))

    if st.button("🔄 새로고침", key="ul_refresh"):
        _load_logs.clear()

    df, note = _load_logs()
    if note:
        st.warning(note)

    if df.empty:
        st.info("아직 기록된 로그가 없습니다.")
        return

    df = df.copy()
    df["_dt"] = pd.to_datetime(df["일시"], errors="coerce")
    df = df.sort_values("_dt", ascending=False)

    # ── 필터 ──
    now = datetime.now(KST).replace(tzinfo=None)
    period = st.radio("기간", ["오늘", "최근 7일", "최근 30일", "전체"], index=1, horizontal=True)
    if period == "오늘":
        df = df[df["_dt"] >= now.replace(hour=0, minute=0, second=0, microsecond=0)]
    elif period == "최근 7일":
        df = df[df["_dt"] >= now - timedelta(days=7)]
    elif period == "최근 30일":
        df = df[df["_dt"] >= now - timedelta(days=30)]

    c1, c2 = st.columns(2)
    users = sorted(df["사용자"].dropna().astype(str).unique())
    feats = sorted(df["기능"].dropna().astype(str).unique())
    sel_users = c1.multiselect("사용자", users, placeholder="전체")
    sel_feats = c2.multiselect("기능", feats, placeholder="전체")
    if sel_users:
        df = df[df["사용자"].isin(sel_users)]
    if sel_feats:
        df = df[df["기능"].isin(sel_feats)]

    m1, m2, m3 = st.columns(3)
    m1.metric("기록 수", f"{len(df):,}")
    m2.metric("사용자 수", f"{df['사용자'].nunique():,}")
    m3.metric("기능 수", f"{df['기능'].nunique():,}")

    if df.empty:
        st.info("조건에 맞는 로그가 없습니다.")
        return

    tab_log, tab_user, tab_feat = st.tabs(["📋 상세 로그", "👤 사용자별", "🧩 기능별"])

    with tab_log:
        view = df[HEADER]
        st.dataframe(view, width="stretch", hide_index=True)
        st.download_button("▶ CSV 다운로드", view.to_csv(index=False).encode("utf-8-sig"),
                           file_name=f"사용로그_{now.strftime('%y%m%d')}.csv", mime="text/csv",
                           key="ul_dl")

    with tab_user:
        g = (df.groupby("사용자")
               .agg(사용횟수=("일시", "count"), 마지막사용=("_dt", "max"))
               .sort_values("마지막사용", ascending=False).reset_index())
        g["마지막사용"] = g["마지막사용"].dt.strftime("%Y-%m-%d %H:%M:%S")
        st.dataframe(g, width="stretch", hide_index=True)
        st.bar_chart(df["사용자"].value_counts())

    with tab_feat:
        g = (df.groupby("기능")
               .agg(사용횟수=("일시", "count"), 사용자수=("사용자", "nunique"))
               .sort_values("사용횟수", ascending=False).reset_index())
        st.dataframe(g, width="stretch", hide_index=True)
        st.bar_chart(df["기능"].value_counts())
