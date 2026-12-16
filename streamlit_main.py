# streamlit_main.py
import streamlit as st
import streamlit.components.v1 as components
from album_copy_nnnnnnn_copy import run_album
from md_main import run_md_main, run_md_fs_page, run_md_ss_page, run_md_general_page
from invoice_main import run_invoice_main
from photocard_main import run_photocard_main
from logistics_simulator import run_logistics_simulator
from supplies_main import run_supplies_main
from usage_log import install_tracking, log_page_view, is_admin, run_usage_log_page

# 페이지 상태 초기화 (메인에서만!)
if 'page' not in st.session_state:
    # 새로고침 링크 등으로 직접 진입 시 URL 파라미터에서 페이지 복원
    st.session_state.page = st.query_params.get("page", "main")

# 송장 서브 메뉴 상태도 메인에서 기본 정의
if 'invoice_courier' not in st.session_state:
    st.session_state.invoice_courier = None
if 'invoice_region' not in st.session_state:
    st.session_state.invoice_region = None

# --- 사용 로그: 버튼/다운로드 클릭 자동 기록 + 화면(기능) 진입 기록 ---
install_tracking()
log_page_view(st.session_state.page)

# --- 페이지 이동용 콜백 함수들 ---
def to_album():
    st.session_state.page = 'album_copy_nnnnnnn_copy'

def to_md_main():
    st.session_state.page = 'md_main'

def to_invoice_main():
    st.session_state.page = 'invoice_main'
    st.session_state.invoice_courier = None
    st.session_state.invoice_region = None

def to_photocard_main():
    st.session_state.page = 'photocard'

def to_logistics_simulator():
    st.session_state.page = 'logistics_simulator'

def to_supplies():
    st.session_state.page = 'supplies'

def to_usage_log():
    st.session_state.page = 'usage_log'

# --- 화면 라우팅 처리 ---

# 1. 메인 메뉴 화면
if st.session_state.page == 'main':
    # CSS 단독 주입
    st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Noto+Sans+KR:wght@300;400;500;600&display=swap');
.stApp { background: #0f1117; font-family: 'Noto Sans KR', sans-serif; }
.stButton, .stButton > button { position: relative !important; z-index: 10 !important; pointer-events: auto !important; }
.block-container { max-width: 640px !important; padding-top: 48px !important; position: relative; z-index: 1; }
.fromm-topbar { display: flex; align-items: center; padding: 28px 0; border-bottom: 1px solid rgba(255,255,255,0.06); margin-bottom: 36px; }
.fromm-logo-mark { width: 28px; height: 28px; border-radius: 6px; margin-right: 10px; flex-shrink: 0; overflow: hidden; display: flex; align-items: center; justify-content: center; }
.fromm-logo-mark svg { width: 28px; height: 28px; display: block; }
.fromm-wordmark { font-size: 12px; font-weight: 600; letter-spacing: 3px; text-transform: uppercase; color: #e0e0e0; margin-right: 10px; }
.fromm-vdivider { width: 1px; height: 13px; background: rgba(255,255,255,0.15); margin-right: 10px; }
.fromm-system { font-size: 11px; letter-spacing: 2px; text-transform: uppercase; color: rgba(255,255,255,0.28); }
.fromm-section-header { display: flex; align-items: center; gap: 10px; margin: 0 0 8px; }
.fromm-section-label { font-size: 10px; font-weight: 600; letter-spacing: 2.5px; text-transform: uppercase; color: rgba(180,130,160,0.6); white-space: nowrap; }
.fromm-section-line { flex: 1; height: 1px; background: rgba(255,255,255,0.06); }
.fromm-section-gap { height: 20px; }
.stButton > button { width: 100% !important; background: rgba(255,255,255,0.03) !important; color: rgba(255,255,255,0.80) !important; border: 1px solid rgba(255,255,255,0.07) !important; border-radius: 10px !important; padding: 14px 16px !important; font-size: 13px !important; font-weight: 500 !important; font-family: 'Noto Sans KR', sans-serif !important; text-align: left !important; transition: background 0.18s, border-color 0.18s !important; margin-bottom: 4px !important; letter-spacing: 0.2px !important; }
.stButton > button:hover { background: rgba(200,130,170,0.07) !important; border-color: rgba(200,130,170,0.28) !important; color: #ffffff !important; }
.stButton > button:active { transform: scale(0.99) !important; }
</style>
""", unsafe_allow_html=True)

    # 헤더 HTML
    st.markdown("""
<div class="fromm-topbar">
    <div class="fromm-logo-mark"><svg width="28" height="28" viewBox="0 0 56 56" fill="none" xmlns="http://www.w3.org/2000/svg"><path d="M42.22 0H13.78C6.17 0 0 6.17 0 13.78v28.44C0 49.83 6.17 56 13.78 56h28.44C49.83 56 56 49.83 56 42.22V13.78C56 6.17 49.83 0 42.22 0Z" fill="url(#fromm_grad)"/><path d="M18.884 42.326c0 2.877 2.187 5.209 4.884 5.209 2.697 0 4.883-2.332 4.883-5.209 0-2.878-2.186-5.21-4.883-5.21h-4.884v5.21ZM18.884 16.278c0-2.876 2.275-5.208 5.08-5.208h20.315v5.208c0 2.878-2.274 5.21-5.078 5.21H23.964c-2.805 0-5.08-2.332-5.08-5.21ZM11.07 29.302c0-2.877 2.274-5.21 5.078-5.21h20.317v5.21c0 2.877-2.275 5.21-5.08 5.21H16.148c-2.804 0-5.078-2.333-5.078-5.21Z" fill="#fff"/><defs><linearGradient id="fromm_grad" x1="0" y1="0" x2="67.011" y2="21.202" gradientUnits="userSpaceOnUse"><stop offset="0.464" stop-color="#FB4866"/><stop offset="1" stop-color="#FB7E48"/></linearGradient></defs></svg></div>
    <span class="fromm-wordmark">FROMM</span>
    <span class="fromm-vdivider"></span>
    <span class="fromm-system">Logistics System</span>
</div>
<div class="fromm-section-header">
    <span class="fromm-section-label">주문서</span>
    <span class="fromm-section-line"></span>
</div>
""", unsafe_allow_html=True)

    col1, col2, col3 = st.columns(3)
    with col1:
        st.button("📀  앨범 나누기", on_click=to_album, width='stretch')
    with col2:
        st.button("🛍️  MD 나누기", on_click=to_md_main, width='stretch')
    with col3:
        st.button("🃏  포토카드 개수", on_click=to_photocard_main, width='stretch')

    st.markdown("""
<div class="fromm-section-gap"></div>
<div class="fromm-section-header">
    <span class="fromm-section-label">송장 업로드</span>
    <span class="fromm-section-line"></span>
</div>
""", unsafe_allow_html=True)

    st.button("🧾  송장", on_click=to_invoice_main, width='stretch')

    st.markdown("""
<div class="fromm-section-gap"></div>
<div class="fromm-section-header">
    <span class="fromm-section-label">물류비</span>
    <span class="fromm-section-line"></span>
</div>
""", unsafe_allow_html=True)

    st.button("📊  물류비 시뮬레이터", on_click=to_logistics_simulator, width='stretch')

    st.markdown("""
<div class="fromm-section-gap"></div>
<div class="fromm-section-header">
    <span class="fromm-section-label">부자재</span>
    <span class="fromm-section-line"></span>
</div>
""", unsafe_allow_html=True)

    st.button("📦  부자재 관리", on_click=to_supplies, width='stretch')

    # 관리자(secrets의 admin_emails)에게만 보이는 메뉴
    if is_admin():
        st.markdown("""
<div class="fromm-section-gap"></div>
<div class="fromm-section-header">
    <span class="fromm-section-label">관리자</span>
    <span class="fromm-section-line"></span>
</div>
""", unsafe_allow_html=True)
        st.button("📈  사용 로그", on_click=to_usage_log, width='stretch')

    # 상단 FROMM 로고를 클릭하면 사용 로그 화면으로 이동 (숨겨진 버튼을 JS가 대신 클릭)
    # ※ 화면 안에서 관리자 여부를 다시 확인하므로, 관리자가 아니면 내용은 볼 수 없음
    st.markdown(
        '<style>.element-container:has(#ul-open-anchor)+.element-container{display:none!important}'
        '.fromm-logo-mark{cursor:pointer}</style><div id="ul-open-anchor"></div>',
        unsafe_allow_html=True,
    )
    st.button("OPEN_USAGE_LOG", on_click=to_usage_log, key="ul_open_hidden")
    components.html(
        '<script>'
        '(function(){'
        'var doc=window.parent.document;'
        'if(doc._ulWired){return;}'
        'doc._ulWired=true;'
        'doc.addEventListener("click",function(e){'
        'var el=e.target&&e.target.closest?e.target.closest(".fromm-logo-mark"):null;'
        'if(!el){return;}'
        'var btns=doc.querySelectorAll("button");'
        'for(var i=0;i<btns.length;i++){'
        'var t=btns[i].innerText||btns[i].textContent||"";'
        'if(t.indexOf("OPEN_USAGE_LOG")!==-1){btns[i].click();return;}'
        '}},true);'
        '})()'
        '</script>',
        height=0,
        scrolling=False,
    )

# 2. 송장
elif st.session_state.page == 'invoice_main':
    run_invoice_main()

# 3. 기존 기타 페이지들
elif st.session_state.page == 'album_copy_nnnnnnn_copy':
    run_album()

elif st.session_state.page == 'md_main':
    run_md_main()

elif st.session_state.page == 'md_fs':
    run_md_fs_page()

elif st.session_state.page == 'md_ss':
    run_md_ss_page()

elif st.session_state.page == 'md_general':
    run_md_general_page()

elif st.session_state.page == 'photocard':
    run_photocard_main()

elif st.session_state.page == 'logistics_simulator':
    run_logistics_simulator()

elif st.session_state.page == 'supplies':
    run_supplies_main()

# 4. 사용 로그 (관리자 전용 — 화면 내부에서도 관리자 여부를 다시 확인)
elif st.session_state.page == 'usage_log':
    run_usage_log_page()
