import streamlit as st
import google.generativeai as genai
import requests
import xml.etree.ElementTree as ET
import json
from datetime import date, datetime, timedelta
from io import BytesIO
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

# -------------------------------------------------------------------------
# [0. 시스템 설정]
# -------------------------------------------------------------------------
st.set_page_config(page_title="AI 법률 지원 (완전 통합판)", page_icon="⚖️", layout="wide")

# 세션 상태 초기화
if 'ref_case' not in st.session_state: st.session_state['ref_case'] = ""
if 'auto_data' not in st.session_state: st.session_state['auto_data'] = {}
if 'res' not in st.session_state: st.session_state['res'] = []

# -------------------------------------------------------------------------
# [1. 데이터베이스 & 매핑 데이터]
# -------------------------------------------------------------------------
COURT_LIST = [
    "서울중앙지방법원", "서울동부지방법원", "서울남부지방법원", "서울북부지방법원", "서울서부지방법원",
    "의정부지방법원", "의정부지방법원 고양지원", "의정부지방법원 남양주지원",
    "인천지방법원", "인천지방법원 부천지원",
    "수원지방법원", "수원지방법원 성남지원", "수원지방법원 여주지원", "수원지방법원 평택지원", "수원지방법원 안산지원", "수원지방법원 안양지원",
    "춘천지방법원", "춘천지방법원 강릉지원", "춘천지방법원 원주지원",
    "대전지방법원", "대전지방법원 천안지원", "대전지방법원 서산지원",
    "청주지방법원", "청주지방법원 충주지원",
    "대구지방법원", "대구지방법원 서부지원", "대구지방법원 포항지원", "대구지방법원 김천지원",
    "부산지방법원", "부산지방법원 동부지원", "부산지방법원 서부지원",
    "울산지방법원", "창원지방법원", "창원지방법원 마산지원", "창원지방법원 진주지원",
    "광주지방법원", "광주지방법원 순천지원", "광주지방법원 목포지원",
    "전주지방법원", "전주지방법원 군산지원", "제주지방법원"
]

JURISDICTION_MAP = {
    "강남": "서울중앙지방법원", "서초": "서울중앙지방법원", "송파": "서울동부지방법원", "영등포": "서울남부지방법원",
    "노원": "서울북부지방법원", "마포": "서울서부지방법원", "고양": "의정부지방법원 고양지원", "부천": "인천지방법원 부천지원",
    "성남": "수원지방법원 성남지원", "안산": "수원지방법원 안산지원", "안양": "수원지방법원 안양지원", "천안": "대전지방법원 천안지원"
}

MIND_CARE_DB = {
    "start": {"advice": "시작이 반입니다. 권리 구제의 첫걸음을 응원합니다.", "music": "🎵 안정 클래식"},
    "wait": {"advice": "법원은 증거로 말합니다. 차분히 기다리세요.", "music": "🎵 편안한 재즈"},
    "fight": {"advice": "감정적 대응은 금물. 팩트로 승부하세요.", "music": "🎵 웅장한 음악"},
    "trial": {"advice": "재판장 앞에서는 간결하고 명확하게 답변하세요.", "music": "🎵 명상 음악"},
    "end": {"advice": "수고하셨습니다. 결과와 상관없이 당신의 노력은 가치 있습니다.", "music": "🎵 휴식 음악"}
}

SCENARIO_LOGIC = {
    "LOAN": {"label": "💰 대여금 청구"}, "DEPOSIT": {"label": "🏠 보증금 반환"},
    "TORT": {"label": "🏥 손해배상"}, "WAGE": {"label": "💼 임금 청구"},
    "SALES": {"label": "🏗️ 물품/공사대금"}, "ESTATE": {"label": "🏘️ 부동산 계약"},
    "GENERAL": {"label": "📝 일반 민사"}
}

# -------------------------------------------------------------------------
# [2. 유틸리티 함수]
# -------------------------------------------------------------------------
def get_available_models(api_key):
    if not api_key: return []
    try:
        genai.configure(api_key=api_key)
        return [m.name for m in genai.list_models() if 'generateContent' in m.supported_generation_methods]
    except: return []

def get_gemini_response(api_key, model_name, prompt):
    try:
        genai.configure(api_key=api_key)
        model = genai.GenerativeModel(model_name)
        return model.generate_content(prompt).text
    except Exception as e: return f"❌ 오류: {str(e)}"

def detect_scenario_advanced(text):
    weights = {"LOAN": ["빌려", "대여", "차용"], "DEPOSIT": ["보증금", "전세", "월세"], "TORT": ["사고", "폭행", "피해"]}
    scores = {k: sum(1 for w in v if w in text) for k, v in weights.items()}
    best = max(scores, key=scores.get)
    return (best, SCENARIO_LOGIC[best]['label']) if scores[best] > 0 else ("GENERAL", "📝 일반 민사")

def calculate_costs(amount):
    try: amt = int(str(amount).replace(",", ""))
    except: amt = 0
    if amt <= 10000000: stamp = amt * 0.005
    elif amt <= 100000000: stamp = amt * 0.0045 + 5000
    else: stamp = amt * 0.004 + 55000
    stamp = max(1000, int(stamp // 100 * 100))
    svc = 5200 * (10 if amt <= 30000000 else 15)
    return amt, stamp, svc

def create_evidence_list(text):
    evs = [e.strip() for e in text.split('\n') if e.strip()]
    return "\n".join([f"갑 제{i}호증 ({v})" for i, v in enumerate(evs, 1)])

def create_docx(title, content):
    doc = Document()
    doc.add_heading(title, 0).alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_paragraph(content)
    buf = BytesIO(); doc.save(buf); buf.seek(0)
    return buf

# -------------------------------------------------------------------------
# [UI] 사이드바 & 메인
# -------------------------------------------------------------------------
with st.sidebar:
    st.header("⚙️ 설정")
    api_key = st.text_input("Google API Key", type="password")
    models = get_available_models(api_key)
    model = st.selectbox("사용 모델", models) if models else "models/gemini-1.5-flash"
    law_id = st.text_input("법령센터 ID (선택)")
    interest_rate = st.number_input("지연 이자율(%)", value=12.0)

st.title("⚖️ AI 법률 지원 (Ultra Integration)")

tab1, tab2, tab3, tab4 = st.tabs(["📨 내용증명", "📝 소장 작성", "🔎 증거 분석", "⚖️ 판례 검색"])

# --- [TAB 1: 내용증명] ---
with tab1:
    st.subheader("소송 전 독촉 (내용증명)")
    c1, c2 = st.columns(2)
    with c1:
        snd = st.text_input("발신인", "홍길동")
        rcv = st.text_input("수신인", "김철수")
    with c2:
        addr = st.text_input("내 주소 (관할 추천)")
        rec = next((v for k, v in JURISDICTION_MAP.items() if k in addr), "직접 선택 필요")
        st.info(f"📍 추천 관할: {rec}")
    
    cd_facts = st.text_area("사건 요약", placeholder="예: 빌려준 1,000만원 미변제")
    if st.button("내용증명 생성"):
        res = get_gemini_response(api_key, model, f"{snd}가 {rcv}에게 보내는 내용증명 작성. 사유: {cd_facts}")
        st.text_area("결과", res, height=300)
        st.download_button("Word 다운로드", create_docx("내용증명서", res), "내용증명.docx")

# --- [TAB 2: 소장 작성] ---
with tab2:
    st.subheader("민사 소장 및 비용 분석")
    st.markdown("### 🗺️ 나홀로 소송 전체 흐름")
    
    
    facts = st.text_area("사건 상세 경위", height=150)
    s_key, s_lbl = detect_scenario_advanced(facts)
    st.info(f"유형 감지: {s_lbl}")
    
    col1, col2, col3 = st.columns(3)
    p_n = col1.text_input("원고 성명", snd)
    d_n = col2.text_input("피고 성명", rcv)
    amt_in = col3.text_input("청구 원금", "30000000")
    court = st.selectbox("제출 법원", COURT_LIST)
    
    ev_in = st.text_area("보유 증거 (한 줄에 하나씩)", "차용증\n이체내역서\n카톡 대화록")

    if st.button("소송 솔루션 실행"):
        amt, stamp, svc = calculate_costs(amt_in)
        ev_list = create_evidence_list(ev_in)
        
        st.divider()
        k1, k2, k3 = st.columns(3)
        k1.metric("예상 청구액", f"{amt:,}원")
        k2.metric("인지대", f"{stamp:,}원")
        k3.metric("송달료", f"{svc:,}원")
        
        prompt = f"원고 {p_n}, 피고 {d_n}, 금액 {amt}원, 사건유형 {s_lbl}. 내용: {facts}. 입증방법: {ev_list}. 전문적인 민사 소장 작성해줘."
        complaint = get_gemini_response(api_key, model, prompt)
        st.text_area("소장 초안", complaint, height=300)
        st.download_button("소장 파일 다운로드", create_docx("소  장", complaint), "소장.docx")
        
        with st.expander("📌 전자소송 및 판결 후 가이드"):
            st.markdown(f"1. [전자소송 사이트](https://ecfs.scourt.go.kr) 접속\n2. 관할법원 **{court}** 지정\n3. 승소 후 '집행문'을 받아 상대방 통장을 압류할 수 있습니다.")

# --- [TAB 3: 증거 분석] ---
with tab3:
    st.subheader("🔍 증거 능력 정밀 판독")
    ev_input = st.text_area("분석할 증거 목록")
    if st.button("증거 효력 분석"):
        prompt = f"다음 증거들의 민사소송상 증거능력을 별점(5점만점)과 보강방법으로 분석해줘: {ev_input}"
        st.markdown(get_gemini_response(api_key, model, prompt))

# --- [TAB 4: 판례 검색] ---
with tab4:
    st.subheader("⚖️ 유사 판례 검색 및 분석")
    q = st.text_input("판례 키워드")
    if st.button("검색 및 AI 분석"):
        st.warning("법령센터 API 연동 시 실제 데이터가 표시됩니다.")
        st.info(get_gemini_response(api_key, model, f"{q}와 관련된 주요 민사 판례 경향을 설명해줘."))