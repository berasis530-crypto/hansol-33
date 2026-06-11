import streamlit as st
import pandas as pd
import requests
import xml.etree.ElementTree as ET
import google.generativeai as genai
import io
import json
import re
import os
import pickle
import tempfile
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, date, timedelta
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

st.set_page_config(page_title="계정별 손금불산입 세무조정", page_icon="⚖️", layout="wide")

# ── 결과 영속성: Supabase (클라우드) + pickle (로컬 폴백) ─────────
_CACHE_FILE = os.path.join(tempfile.gettempdir(), "tax_review_last_result.pkl")

def _get_supabase():
    try:
        from supabase import create_client
        url = st.secrets.get("SUPABASE_URL", "")
        key = st.secrets.get("SUPABASE_KEY", "")
        if url and key:
            return create_client(url, key)
    except Exception:
        pass
    return None

def _save_result(df, 공포일, 시행일, 공포번호):
    data = {"df": df, "공포일": 공포일, "시행일": 시행일, "공포번호": 공포번호}
    # 1) Supabase 저장
    sb = _get_supabase()
    if sb:
        try:
            payload = {
                "df_json": df.to_json(force_ascii=False),
                "공포일": str(공포일 or ""),
                "시행일": str(시행일 or ""),
                "공포번호": str(공포번호 or ""),
            }
            # 기존 행 삭제 후 새로 삽입 (항상 최신 1건 유지)
            sb.table("tax_results").delete().neq("id", 0).execute()
            sb.table("tax_results").insert(payload).execute()
        except Exception:
            pass
    # 2) 로컬 pickle 폴백
    try:
        with open(_CACHE_FILE, "wb") as f:
            pickle.dump(data, f)
    except Exception:
        pass

def _load_result():
    # 1) Supabase에서 로드
    sb = _get_supabase()
    if sb:
        try:
            rows = sb.table("tax_results").select("*").order("created_at", desc=True).limit(1).execute().data
            if rows:
                r = rows[0]
                return {
                    "df": pd.read_json(r["df_json"]),
                    "공포일": r.get("공포일"),
                    "시행일": r.get("시행일"),
                    "공포번호": r.get("공포번호"),
                }
        except Exception:
            pass
    # 2) 로컬 pickle 폴백
    try:
        if os.path.exists(_CACHE_FILE):
            with open(_CACHE_FILE, "rb") as f:
                return pickle.load(f)
    except Exception:
        pass
    return None

# 앱 시작 시 이전 결과 복원 (session_state에 없을 때만)
if "df_result" not in st.session_state:
    cached = _load_result()
    if cached is not None:
        st.session_state["df_result"]      = cached["df"]
        st.session_state["공포일"]         = cached.get("공포일")
        st.session_state["시행일"]         = cached.get("시행일")
        st.session_state["공포번호"]       = cached.get("공포번호")
        st.session_state["uploaded_ready"] = True

OC = "hansol_hjlee"
LAW_MST = "276111"
HEADERS = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/124 Safari/537.36"}

st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600&display=swap');

* { font-family: 'Inter', sans-serif !important; }

[data-testid="stAppViewContainer"] {
    background: #eef0f5;
}
[data-testid="stMain"] > div {
    padding-top: 1.5rem;
}

/* 사이드바 */
[data-testid="stSidebar"] {
    background: #0f172a !important;
    border-right: none;
}
[data-testid="stSidebar"] * { color: #cbd5e1 !important; }
[data-testid="stSidebar"] h1,
[data-testid="stSidebar"] h2,
[data-testid="stSidebar"] h3 { color: #f1f5f9 !important; }
[data-testid="stSidebar"] .stTextInput input {
    background: #1e293b !important;
    border: 1px solid #334155 !important;
    color: #f1f5f9 !important;
    border-radius: 8px !important;
}
[data-testid="stSidebar"] .stSelectbox > div > div {
    background: #1e293b !important;
    border: 1px solid #334155 !important;
    color: #f1f5f9 !important;
}
[data-testid="stSidebar"] .stTextArea textarea {
    background: #1e293b !important;
    border: 1px solid #334155 !important;
    color: #f1f5f9 !important;
}
[data-testid="stSidebar"] hr { border-color: #1e293b !important; }

/* 메인 영역 */
h1, h2, h3 { color: #0f172a !important; font-weight: 600 !important; }
h2 { font-size: 1.3rem !important; }
h3 { font-size: 1.1rem !important; }

/* 버튼 */
.stButton > button[kind="primary"] {
    background: #1a1a2e !important;
    border: none !important;
    border-radius: 10px !important;
    font-weight: 600 !important;
    font-size: 15px !important;
    height: 52px !important;
    letter-spacing: 0.02em !important;
    transition: all 0.15s !important;
    box-shadow: 0 2px 8px rgba(26,26,46,0.25) !important;
}
.stButton > button[kind="primary"]:hover {
    background: #2d2d4e !important;
    box-shadow: 0 4px 16px rgba(26,26,46,0.35) !important;
    transform: translateY(-1px) !important;
}
.stButton > button:not([kind="primary"]) {
    border-radius: 8px !important;
    font-weight: 500 !important;
}

/* 파일 업로더 */
[data-testid="stFileUploader"] {
    background: #ffffff !important;
    border: 2px dashed #bfdbfe !important;
    border-radius: 12px !important;
    padding: 1rem !important;
}
[data-testid="stFileUploader"]:hover {
    border-color: #2563eb !important;
    background: #eff6ff !important;
}

/* 메트릭 카드 */
[data-testid="stMetric"] {
    background: #ffffff !important;
    border: 0.5px solid #e2e8f0 !important;
    border-radius: 12px !important;
    padding: 1rem 1.25rem !important;
    box-shadow: 0 1px 3px rgba(0,0,0,0.04) !important;
}
[data-testid="stMetricLabel"] { color: #64748b !important; font-size: 13px !important; }
[data-testid="stMetricValue"] { color: #0f172a !important; font-size: 1.6rem !important; font-weight: 600 !important; }

/* 탭 */
.stTabs [data-baseweb="tab-list"] {
    background: #ffffff !important;
    border-radius: 10px !important;
    padding: 4px !important;
    border: 0.5px solid #e2e8f0 !important;
    gap: 4px !important;
}
.stTabs [data-baseweb="tab"] {
    border-radius: 7px !important;
    font-weight: 500 !important;
    color: #64748b !important;
}
.stTabs [aria-selected="true"] {
    background: #1a1a2e !important;
    color: #ffffff !important;
}

/* 데이터프레임 */
[data-testid="stDataFrame"] {
    border-radius: 12px !important;
    overflow: hidden !important;
    border: 0.5px solid #e2e8f0 !important;
    box-shadow: 0 1px 3px rgba(0,0,0,0.04) !important;
}

/* 다운로드 버튼 */
[data-testid="stDownloadButton"] > button {
    background: #059669 !important;
    color: white !important;
    border: none !important;
    border-radius: 10px !important;
    font-weight: 600 !important;
    height: 52px !important;
    box-shadow: 0 2px 8px rgba(5,150,105,0.25) !important;
    transition: all 0.15s !important;
}
[data-testid="stDownloadButton"] > button:hover {
    background: #047857 !important;
    transform: translateY(-1px) !important;
    box-shadow: 0 4px 16px rgba(5,150,105,0.35) !important;
}

/* 알림 */
[data-testid="stAlert"] { border-radius: 10px !important; border-left-width: 4px !important; }

/* divider */
hr { border-color: #e2e8f0 !important; margin: 1.5rem 0 !important; }

/* radio */
.stRadio > div { gap: 8px !important; }
.stRadio label {
    background: #ffffff !important;
    border: 0.5px solid #e2e8f0 !important;
    border-radius: 8px !important;
    padding: 6px 16px !important;
    font-weight: 500 !important;
    font-size: 13px !important;
    cursor: pointer !important;
    transition: all 0.1s !important;
}
.stRadio label:hover { border-color: #1a1a2e !important; color: #1a1a2e !important; }
</style>
""", unsafe_allow_html=True)

# ── 사이드바 ──────────────────────────────────────────
with st.sidebar:
    st.markdown("""
<div style='padding:0.5rem 0 1rem'>
  <div style='font-size:11px;letter-spacing:0.1em;color:#64748b;text-transform:uppercase;margin-bottom:4px'>회계정보팀</div>
  <div style='font-size:18px;font-weight:600;color:#f1f5f9;line-height:1.3'>계정별 손금불산입<br>세무조정 시스템</div>
</div>
""", unsafe_allow_html=True)
    st.divider()
    st.markdown("### 🔑 API 설정")
    _default = ""
    try: _default = st.secrets["GEMINI_API_KEY"]
    except: pass
    gemini_key = st.text_input("Gemini API Key", value=_default, type="password", placeholder="AIza...")
    if gemini_key:
        st.success("Gemini API 연결됨")

    st.divider()
    st.markdown("### ⚙️ 처리 설정")
    batch_size = st.selectbox("AI 배치 단위", [50, 100, 200], index=1)
    show_reason = st.checkbox("판정 근거 표시", value=True)

    st.divider()
    st.markdown("### 📋 커스텀 Rule-Book")
    custom_rules = st.text_area(
        "추가 불산입 키워드 (줄바꿈 구분)",
        placeholder="예:\n임직원 제재금\n환경개선부담금 위반",
        height=120,
    )
    custom_불산입 = [r.strip() for r in custom_rules.split("\n") if r.strip()]
    st.divider()
    st.caption("LLM 기반 세금과공과 전표\n세무조정 대상 자동 분류 시스템\nv2.0 | 회계정보팀")

# ── 법령 API (캐시 1시간, User-Agent 포함) ───────────
@st.cache_data(ttl=3600)
def fetch_law():
    try:
        res = requests.get("https://www.law.go.kr/DRF/lawService.do", params={
            "OC": OC, "target": "law", "MST": LAW_MST, "type": "XML",
        }, headers=HEADERS, timeout=15)
        root = ET.fromstring(res.content.decode("utf-8"))
        for jo in root.iter("조문단위"):
            if jo.findtext("조문번호","").strip() == "21" and jo.findtext("조문여부","").strip() != "부칙":
                제목 = jo.findtext("조문제목","").strip() or "세금과 공과금의 손금불산입"
                내용 = jo.findtext("조문내용","").strip()
                호_list = [ho.findtext("호내용","").strip() for ho in jo.iter("호") if ho.findtext("호내용","").strip()]
                if 호_list:
                    return 제목, 내용, 호_list
    except:
        pass
    return None, None, []

@st.cache_data(ttl=3600)
def fetch_law_meta():
    try:
        res = requests.get("https://www.law.go.kr/DRF/lawSearch.do", params={
            "OC": OC, "target": "law", "type": "XML", "query": "법인세법",
        }, headers=HEADERS, timeout=15)
        root = ET.fromstring(res.content.decode("utf-8"))
        for law in root.iter("law"):
            if law.findtext("법령명한글","").strip() == "법인세법":
                return law.findtext("공포일자",""), law.findtext("시행일자",""), law.findtext("공포번호","")
    except:
        pass
    return None, None, None

@st.cache_data(ttl=3600)
def fetch_precedents(extra_keywords=None):
    results = []
    cutoff = (date.today() - timedelta(days=3*365)).strftime("%Y.%m.%d")  # 3년
    base_queries = ["손금불산입", "가산세 손금", "과징금 손금불산입", "세금과공과 법인세", "벌금 과태료 손금"]
    queries = list(dict.fromkeys((extra_keywords or []) + base_queries))  # 실제 항목 우선
    seen = set()
    for query in queries:
        try:
            res = requests.get("https://www.law.go.kr/DRF/lawSearch.do", params={
                "OC": OC, "target": "prec", "type": "XML", "query": query, "display": "20",
            }, headers=HEADERS, timeout=15)
            root = ET.fromstring(res.content.decode("utf-8"))
            for item in root.iter("prec"):
                선고일 = item.findtext("선고일자", "").strip()
                사건번호 = item.findtext("사건번호", "").strip()
                링크_id = item.findtext("판례일련번호", "").strip()
                if 선고일 and 선고일 >= cutoff and 사건번호 not in seen:
                    seen.add(사건번호)
                    results.append({
                        "사건명": item.findtext("사건명", "").strip(),
                        "선고일": 선고일,
                        "법원": item.findtext("법원명", "").strip() or item.findtext("데이터출처명","").strip(),
                        "사건번호": 사건번호,
                        "사건종류": item.findtext("사건종류명", "").strip(),
                        "링크": f"https://www.law.go.kr/DRF/lawService.do?OC={OC}&target=prec&ID={링크_id}&type=HTML" if 링크_id else "",
                    })
        except:
            pass
    results.sort(key=lambda x: x["선고일"], reverse=True)
    return results

# ── Rule-Book (법인세법 제21조 체계적 분석) ──────────
# ▶ 제1호: 법인세·법인지방소득세 및 이에 대한 가산세
# ▶ 제2호: 개별소비세·주세 미납액
# ▶ 제3호: 벌금·과료·과태료·가산금·강제징수비·범칙금
# ▶ 제4호: 법령상 의무 아닌 공과금
# ▶ 제5호: 법령 위반으로 부과된 공과금(과징금 등)
# ▶ 제6호: 연결납세 지급액

불산입_규칙 = [
    # ── 제1호: 법인세·법인지방소득세 및 가산세 ──────────
    ("법인지방소득세",        "법인지방소득세 본세",                   "제21조 제1호"),
    ("법인세 중간예납",       "법인세 중간예납",                      "제21조 제1호"),
    ("법인세분",             "법인세할 주민세 (법인세 부가세)",         "제21조 제1호"),
    ("법인세할",             "법인세할 주민세",                       "제21조 제1호"),
    ("가산세",               "각 세법상 의무불이행 가산세",             "제21조 제1호"),
    ("납부불성실",            "납부불성실 가산세",                     "제21조 제1호"),
    ("신고불성실",            "신고불성실 가산세",                     "제21조 제1호"),
    ("원천징수납부불성실",     "원천징수 납부불성실 가산세",             "제21조 제1호"),
    ("무신고",               "무신고 가산세",                         "제21조 제1호"),
    ("과소신고",              "과소신고 가산세",                      "제21조 제1호"),
    ("초과환급신고",          "초과환급신고 가산세",                   "제21조 제1호"),
    ("원천징수불이행",        "원천징수 불이행 가산세",                 "제21조 제1호"),
    ("지연납부",             "지연납부 가산세",                       "제21조 제1호"),
    ("세금계산서합계표",      "세금계산서합계표 미제출 가산세",          "제21조 제1호"),
    ("계산서합계표",         "계산서합계표 미제출 가산세",              "제21조 제1호"),
    # ── 제2호: 개별소비세·주세 미납액 ───────────────────
    ("개별소비세미납",        "제품 반출 후 미판매분 개별소비세 미납액", "제21조 제2호"),
    ("주세미납",             "제품 반출 후 미판매분 주세 미납액",       "제21조 제2호"),
    ("개별소비세 미납",       "개별소비세 미납액",                     "제21조 제2호"),
    ("주세 미납",            "주세 미납액",                           "제21조 제2호"),
    # ── 제3호: 벌금·과료·과태료·가산금·강제징수비·범칙금 ──
    ("벌금",                "형사 벌금",                             "제21조 제3호"),
    ("과태료",               "행정 과태료",                           "제21조 제3호"),
    ("과료",                "형사 과료",                             "제21조 제3호"),
    ("범칙금",               "세법·교통법 등 범칙금",                  "제21조 제3호"),
    ("통고처분",              "통고처분에 따른 벌금·과료 상당액",        "제21조 제3호"),
    ("가산금",               "국세·지방세 체납 가산금",                "제21조 제3호"),
    ("강제징수비",            "체납처분 강제징수비",                    "제21조 제3호"),
    ("체납처분비",            "체납처분 관련 비용",                    "제21조 제3호"),
    ("이행강제금",            "법령 의무 불이행에 따른 이행강제금",      "제21조 제3호"),
    ("행정제재금",            "행정 제재금",                           "제21조 제3호"),
    ("위반금",               "법령 위반 제재금",                      "제21조 제3호"),
    ("제재금",               "법령 위반 제재금",                      "제21조 제3호"),
    ("징계금",               "법령 위반 징계금",                      "제21조 제3호"),
    # ── 제5호: 법령 위반으로 부과된 공과금 ──────────────
    ("과징금",               "법령 위반으로 부과된 과징금",             "제21조 제5호"),
    ("대기배출초과",          "대기환경보전법 배출기준 초과 부과금",     "제21조 제5호"),
    ("수질배출초과",          "수질환경보전법 배출기준 초과 부과금",     "제21조 제5호"),
    ("폐수배출부과금",        "폐수 배출기준 초과 부과금",              "제21조 제5호"),
    ("초과배출부과금",        "환경법령 배출기준 초과 부과금",           "제21조 제5호"),
    ("부당이득징수",          "법령 위반 부당이득 징수금",              "제21조 제5호"),
    ("환경오염부과금",        "환경오염 행위에 대한 부과금",             "제21조 제5호"),
    ("위반부과금",            "법령 위반 부과금",                      "제21조 제5호"),
    ("독점규제",             "공정거래법 위반 과징금",                  "제21조 제5호"),
    ("공정거래",             "공정거래법 위반 제재",                   "제21조 제5호"),
]

# ── 계정 마스터 (H100 세금과공과 소계정) ──────────────
# 계정번호 → 소계정명 매핑
계정_마스터 = {
    "55019110": "세금과공과지방소득세(종업원분)",
    "55019190": "세금과공과인지대",
    "55019210": "세금과공과국민복지연금",
    "55019230": "세금과공과부담금",
    "55019250": "세금과공과지방세",
    "55019270": "세금과공과협회비",
    "55019330": "세금과공과취등록세",
    "55019990": "세금과공과기타",
}

산입_규칙 = [
    # ── 지방세 본세 ──────────────────────────────────
    ("재산세",               "업무용 재산 재산세",                    "제21조 열거 외"),
    ("종합부동산세",          "업무용 부동산 종합부동산세",             "제21조 열거 외"),
    ("취득세",               "자산 취득 관련 취득세",                 "제21조 열거 외"),
    ("등록면허세",            "등록·허가 관련 등록면허세",              "제21조 열거 외"),
    ("자동차세",              "업무용 차량 자동차세",                  "제21조 열거 외"),
    ("주민세 균등",           "주민세 균등분",                        "제21조 열거 외"),
    ("주민세 재산",           "주민세 재산분",                        "제21조 열거 외"),
    ("주민세 종업원",         "주민세 종업원분",                       "제21조 열거 외"),
    ("주민세종업원",          "주민세 종업원분",                       "제21조 열거 외"),
    ("주민세 사업소",         "주민세 사업소분",                       "제21조 열거 외"),
    ("주민세사업소",          "주민세 사업소분",                       "제21조 열거 외"),
    ("균등할주민세",          "주민세 균등할",                        "제21조 열거 외"),
    ("재산할주민세",          "주민세 재산할",                        "제21조 열거 외"),
    ("종업원할주민세",        "주민세 종업원할",                       "제21조 열거 외"),
    ("사업소세",             "사업소세 (주민세 사업소분)",              "제21조 열거 외"),
    ("지방교육세",            "지방교육세",                           "제21조 열거 외"),
    ("농어촌특별세",          "농어촌특별세",                         "제21조 열거 외"),
    ("레저세",               "레저세",                               "제21조 열거 외"),
    ("도축세",               "도축세",                               "제21조 열거 외"),
    ("담배소비세",            "담배소비세",                           "제21조 열거 외"),
    ("지방소비세",            "지방소비세",                           "제21조 열거 외"),
    ("주행세",               "주행세",                               "제21조 열거 외"),
    ("도시계획세",            "도시계획세 (구 세목)",                  "제21조 열거 외"),
    ("공동시설세",            "공동시설세 (구 세목)",                  "제21조 열거 외"),
    ("지방세",               "기타 지방세",                          "제21조 열거 외"),
    # ── 사회보험료 사업자부담분 ──────────────────────
    ("국민연금",              "국민연금 사업자부담분",                 "제21조 열거 외"),
    ("국민복지연금",          "국민연금 사업자부담분",                 "제21조 열거 외"),
    ("건강보험",              "국민건강보험 사업자부담분",              "제21조 열거 외"),
    ("장기요양",              "장기요양보험 사업자부담분",              "제21조 열거 외"),
    ("고용보험",              "고용보험 사업자부담분",                 "제21조 열거 외"),
    ("산재보험",              "산업재해보상보험료",                    "제21조 열거 외"),
    ("4대보험",               "4대 사회보험 사업자부담분",              "제21조 열거 외"),
    # ── 의무 부담금 ──────────────────────────────────
    ("교통유발부담금",         "교통유발부담금",                       "제21조 열거 외"),
    ("개발부담금",            "개발부담금",                           "제21조 열거 외"),
    ("농지보전부담금",         "농지보전부담금",                       "제21조 열거 외"),
    ("농지조성비",            "농지 조성비",                          "제21조 열거 외"),
    ("산지전용부담금",         "산지전용부담금",                       "제21조 열거 외"),
    ("대체조림비",            "대체조림비",                           "제21조 열거 외"),
    ("학교용지부담금",         "학교용지부담금",                       "제21조 열거 외"),
    ("소방시설부담금",         "소방시설 설치 부담금",                  "제21조 열거 외"),
    ("소방안전",              "소방안전 부담금",                       "제21조 열거 외"),
    ("환경개선부담금",         "환경개선부담금",                       "제21조 열거 외"),
    ("환경부담금",            "환경 관련 의무 부담금",                  "제21조 열거 외"),
    ("수질개선부담금",         "수질개선부담금",                       "제21조 열거 외"),
    ("폐기물부담금",           "폐기물부담금",                        "제21조 열거 외"),
    ("재활용부담금",           "재활용부담금",                        "제21조 열거 외"),
    ("전력산업기반기금",       "전력산업기반기금",                     "제21조 열거 외"),
    ("전력기금",              "전력산업기반기금",                     "제21조 열거 외"),
    ("방송통신발전기금",       "방송통신발전기금",                     "제21조 열거 외"),
    ("방통기금",              "방송통신발전기금",                     "제21조 열거 외"),
    ("장애인고용부담금",       "장애인고용촉진법 부담금",               "제21조 열거 외"),
    ("고용부담금",            "장애인 고용 부담금",                    "제21조 열거 외"),
    ("도시철도부담금",         "도시철도 건설 부담금",                  "제21조 열거 외"),
    ("광역교통부담금",         "광역교통시설 부담금",                   "제21조 열거 외"),
    ("하천부담금",            "하천 관련 부담금",                     "제21조 열거 외"),
    ("기반시설부담금",         "기반시설 부담금",                      "제21조 열거 외"),
    ("부담금",               "법령에 의한 의무 부담금",               "제21조 열거 외"),
    # ── 인지세·면허·수수료 ──────────────────────────
    ("인지세",               "계약서 등 작성 인지세",                  "제21조 열거 외"),
    ("인지대",               "인지세 (인지 구입 비용)",                "제21조 열거 외"),
    ("면허세",               "면허 관련 세금",                        "제21조 열거 외"),
    ("허가수수료",            "행정 허가 수수료",                      "제21조 열거 외"),
    ("등록수수료",            "등록 수수료",                          "제21조 열거 외"),
    ("행정수수료",            "행정 수수료",                          "제21조 열거 외"),
    ("도로점용료",            "도로 점용 사용료",                     "제21조 열거 외"),
    ("공유재산사용료",        "공유재산 사용료",                       "제21조 열거 외"),
    ("하수도사용료",          "하수도 사용료",                        "제21조 열거 외"),
    # ── 부가가치세 관련 ──────────────────────────────
    ("부가세불공제",          "매입세액 불공제분",                     "제21조 열거 외"),
    ("매입세액불공제",        "매입세액 불공제분",                     "제21조 열거 외"),
    ("부가가치세불공제",      "매입세액 불공제분",                     "제21조 열거 외"),
    ("부가세",               "매입 부가가치세 (불공제분)",              "제21조 열거 외"),
    # ── 협회·단체 회비 ───────────────────────────────
    ("협회비",               "업종 협회 회비",                        "제21조 열거 외"),
    ("조합비",               "업종 조합 회비",                        "제21조 열거 외"),
    ("회비",                 "단체 회비",                             "제21조 열거 외"),
    ("조합원부담금",          "조합원 의무 부담금",                    "제21조 열거 외"),
    ("연합회비",             "연합회 회비",                           "제21조 열거 외"),
    ("협의회비",             "협의회 회비",                           "제21조 열거 외"),
    ("연회비",               "연간 회비",                             "제21조 열거 외"),
    # ── 원천세 납부 ─────────────────────────────────
    ("원천세",               "원천징수 납부세액",                      "제21조 열거 외"),
    ("원천징수세",            "원천징수 납부세액",                     "제21조 열거 외"),
    ("소득세납부",            "원천징수 소득세 납부",                   "제21조 열거 외"),
    # ── 관세·수입 관련 ───────────────────────────────
    ("관세",                 "수입 관세",                             "제21조 열거 외"),
    ("통관수수료",            "수입 통관 수수료",                      "제21조 열거 외"),
    # ── 지방소득세 (종업원분·개인분) ─────────────────
    ("지방소득세종업원",      "지방소득세 종업원분",                    "제21조 열거 외"),
    ("지방소득세 종업원",     "지방소득세 종업원분",                    "제21조 열거 외"),
]

# 텍스트 정규화: 공백·괄호 제거 → 키워드 매칭 정확도 향상
def _norm(text):
    return re.sub(r"[\s\(\)\[\]·\-_/]", "", str(text)).lower()

def rule_based_judge(text, custom):
    t = str(text)
    t_n = _norm(t)

    # 1순위: 커스텀 불산입
    for kw in custom:
        if kw in t or _norm(kw) in t_n:
            return "손금불산입", f"커스텀: '{kw}'", "내부 Rule-Book"

    # 2순위: 손금불산입 규칙 (불산입 우선)
    for kw, desc, jo in 불산입_규칙:
        if kw in t or _norm(kw) in t_n:
            return "손금불산입", f"{desc}", jo

    # 3순위: 손금산입 규칙
    for kw, desc, jo in 산입_규칙:
        if kw in t or _norm(kw) in t_n:
            return "손금산입", f"{desc}", jo

    return None, None, None

# AI 판정 (애매한 항목만)
def ai_judge_batch_20(items, api_key):
    import time as _t
    목록 = "\n".join(f"{n}. {t}" for n, t in items)
    prompt = (
        "법인세법21조 판정. 불산입=법인세/가산세/벌금/과태료/이행강제금/과징금(위반). "
        "산입=지방세/보험료/부담금/인지세/협회비/원천세. 불명확=확인대상.\n"
        f"{목록}\n"
        '[{"번호":1,"판정":"손금산입","근거":"이유","관련조항":"해당없음"}]'
    )
    fallback = [{"번호": n, "판정": "확인대상", "근거": "수동 확인 필요", "관련조항": "-"} for n, _ in items]
    url = f"https://generativelanguage.googleapis.com/v1beta/models/gemini-2.0-flash:generateContent?key={api_key}"
    body = {"contents": [{"parts": [{"text": prompt}]}]}

    for attempt in range(3):
        try:
            resp = requests.post(url, json=body, timeout=30, headers={"Content-Type": "application/json"})
            if resp.status_code == 429:
                _t.sleep(60)
                continue
            resp.raise_for_status()
            text = resp.json()["candidates"][0]["content"]["parts"][0]["text"]
            text = re.sub(r"```[a-z]*\n?", "", text).replace("```", "").strip()
            result = json.loads(text)
            if isinstance(result, list) and result:
                return result
        except Exception:
            pass
        return fallback
    return fallback


def ai_judge(df_batch, law_body, api_key):
    pass

# ── 엑셀 리포트 생성 ──────────────────────────────────
def create_master_report(df, 공포일, 시행일, 공포번호):
    wb = Workbook()
    hdr_fill = PatternFill("solid", fgColor="1A1A2E")
    hdr_font = Font(color="FFFFFF", bold=True, size=10)
    불_fill = PatternFill("solid", fgColor="FFCCCC")
    불_font = Font(color="CC0000", bold=True)
    산_fill = PatternFill("solid", fgColor="CCFFCC")
    산_font = Font(color="006600", bold=True)
    확_fill = PatternFill("solid", fgColor="FFE0CC")
    확_font = Font(color="CC5500", bold=True)
    border = Border(left=Side(style="thin"), right=Side(style="thin"),
                    top=Side(style="thin"), bottom=Side(style="thin"))
    center = Alignment(horizontal="center", vertical="center")
    wrap = Alignment(wrap_text=True, vertical="center")

    def fmt(d):
        return f"{d[:4]}.{d[4:6]}.{d[6:]}" if d and len(d) == 8 else (d or "-")

    # 시트1: 판정결과 마스터
    ws1 = wb.active
    ws1.title = "판정결과_마스터"
    ws1.merge_cells("A1:N1")
    ws1["A1"] = "세금과공과 세무조정 대상(손금불산입) 자동 분류 시스템 - 판정결과 마스터"
    ws1["A1"].font = Font(bold=True, size=13, color="1A1A2E")
    ws1["A1"].alignment = center
    ws1.merge_cells("A2:N2")
    ws1["A2"] = (f"기준 법령: 법인세법 제21조 | 개정일: {fmt(공포일)} | 시행일: {fmt(시행일)} | "
                 f"법률 제{공포번호}호 | 출력: {datetime.now().strftime('%Y.%m.%d %H:%M')}")
    ws1["A2"].font = Font(size=9, color="666666")
    ws1["A2"].alignment = center

    headers = ["No","전기일","계정","텍스트(적요)","금액(원)","판정","판정방법","근거","관련조항","연도/월","유형","PK","통화","역분개"]
    for col, h in enumerate(headers, 1):
        c = ws1.cell(row=3, column=col, value=h)
        c.fill = hdr_fill; c.font = hdr_font; c.alignment = center; c.border = border

    for i, (_, row) in enumerate(df.iterrows(), 4):
        vals = [i-3, row.get("전기일",""), row.get("계정",""), row.get("텍스트",""),
                row.get("금액(현지 통화)",0), row.get("판정",""), row.get("판정방법",""),
                row.get("근거",""), row.get("관련조항",""), row.get("연도/월",""),
                row.get("유형",""), row.get("PK",""), row.get("통화",""), row.get("역분개","")]
        for col, val in enumerate(vals, 1):
            c = ws1.cell(row=i, column=col, value=val)
            c.border = border
            c.alignment = wrap if col in [4,8] else center
        p = ws1.cell(row=i, column=6)
        if p.value == "손금불산입": p.fill = 불_fill; p.font = 불_font
        elif p.value == "손금산입": p.fill = 산_fill; p.font = 산_font
        elif p.value == "확인대상": p.fill = 확_fill; p.font = 확_font

    for col, w in enumerate([5,12,12,40,15,10,10,40,15,10,8,6,8,12], 1):
        ws1.column_dimensions[get_column_letter(col)].width = w
    ws1.freeze_panes = "A4"

    # 시트2: 세무조정 요약
    ws2 = wb.create_sheet("세무조정_요약")
    ws2.merge_cells("A1:F1")
    ws2["A1"] = "세무조정 계산서 (손금불산입 내역)"
    ws2["A1"].font = Font(bold=True, size=13); ws2["A1"].alignment = center
    ws2.merge_cells("A2:F2")
    ws2["A2"] = f"기준: 법인세법 제21조 | 시행일: {fmt(시행일)} | 작성일: {datetime.now().strftime('%Y.%m.%d')}"
    ws2["A2"].font = Font(size=9, color="666666"); ws2["A2"].alignment = center

    for col, h in enumerate(["조항","구분","건수","금액 합계(원)","비율(%)","주요 항목"], 1):
        c = ws2.cell(row=4, column=col, value=h)
        c.fill = hdr_fill; c.font = hdr_font; c.alignment = center; c.border = border

    불_df = df[df["판정"] == "손금불산입"]
    총금액 = 불_df["금액(현지 통화)"].sum() if "금액(현지 통화)" in df.columns else 0
    조항별 = 불_df.groupby("관련조항").agg(건수=("텍스트","count"), 금액=("금액(현지 통화)","sum")).reset_index()
    for i, (_, row) in enumerate(조항별.iterrows(), 5):
        주요 = ", ".join(불_df[불_df["관련조항"]==row["관련조항"]]["텍스트"].head(3).tolist())
        비율 = round(row["금액"] / 총금액 * 100, 1) if 총금액 else 0
        for col, val in enumerate([row["관련조항"],"손금불산입",int(row["건수"]),int(row["금액"]),f"{비율}%",주요[:50]], 1):
            c = ws2.cell(row=i, column=col, value=val)
            c.border = border; c.alignment = wrap if col == 6 else center
    tr = len(조항별) + 5
    for col, val in enumerate(["합계","",int(불_df.shape[0]),"","",""], 1):
        c = ws2.cell(row=tr, column=col, value=val)
        c.border = border; c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="F0F0F0")
    if "금액(현지 통화)" in df.columns:
        ws2.cell(row=tr, column=4, value=int(총금액)).font = Font(bold=True)
    for c, w in zip("ABCDEF", [18,12,8,18,10,40]):
        ws2.column_dimensions[c].width = w

    # 시트3: 확인대상
    ws3 = wb.create_sheet("확인대상_항목")
    ws3.merge_cells("A1:G1")
    ws3["A1"] = "확인대상 항목 목록 (담당자 수동 확인 필요)"
    ws3["A1"].font = Font(bold=True, size=12, color="996600"); ws3["A1"].alignment = center
    for col, h in enumerate(["No","전기일","계정","텍스트(적요)","금액(원)","AI 근거","담당자 최종판정"], 1):
        c = ws3.cell(row=3, column=col, value=h)
        c.fill = PatternFill("solid", fgColor="FFF3CD"); c.font = Font(bold=True)
        c.alignment = center; c.border = border
    검토_df = df[df["판정"] == "확인대상"].reset_index(drop=True)
    for i, (_, row) in enumerate(검토_df.iterrows(), 4):
        for col, val in enumerate([i-3, row.get("전기일",""), row.get("계정",""),
                                    row.get("텍스트",""), row.get("금액(현지 통화)",0),
                                    row.get("근거",""), ""], 1):
            c = ws3.cell(row=i, column=col, value=val)
            c.border = border; c.alignment = wrap if col in [4,6] else center
    for c, w in zip("ABCDEFG", [5,12,12,40,15,35,15]):
        ws3.column_dimensions[c].width = w

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()

# ── 날짜 포맷 헬퍼 ────────────────────────────────────
def fmt_date(d):
    return f"{d[:4]}.{d[4:6]}.{d[6:]}" if d and len(d) == 8 else (d or "-")

# ── 탭 구성 ───────────────────────────────────────────
tab1, tab2, tab3, tab4, tab5 = st.tabs(["📋 판정", "📜 법령", "⚖️ 판례", "📖 Rule-Book", "💬 Q&A"])

# ════════════════════════════════════════════════════
# TAB1: 판정 실행
# ════════════════════════════════════════════════════
with tab1:
    st.title("⚖️ 계정별 손금불산입 세무조정")
    st.caption("SAP 원장 데이터 기반 | Rule-Book + LLM 하이브리드 판정 엔진")
    st.divider()

    st.subheader("STEP 1. SAP 원장 파일 업로드")
    uploaded = st.file_uploader("세금과공과 원장 (.xlsx)", type=["xlsx", "xls"])

    if uploaded:
        st.session_state["uploaded_ready"] = True

    if uploaded:
        df = pd.read_excel(uploaded)

        # 역분개 있는 전표 제외
        if "역분개" in df.columns:
            before = len(df)
            df = df[df["역분개"].isna() | (df["역분개"].astype(str).str.strip() == "")]
            excluded = before - len(df)
            if excluded > 0:
                st.info(f"ℹ️ 역분개 전표 {excluded:,}건 제외")

        # 계정명 자동 매핑 (내장 마스터) — 계정번호 기준
        acct_col = "계정번호" if "계정번호" in df.columns else ("계정" if "계정" in df.columns else None)
        if acct_col:
            df[acct_col] = df[acct_col].astype(str).str.strip()
            df["소계정명"] = df[acct_col].map(계정_마스터).fillna("미등록계정")

        st.success(f"✅ {len(df):,}건 로드 완료")
        c1, c2, c3 = st.columns(3)
        c1.metric("총 전표 건수", f"{len(df):,}건")
        if "금액(현지 통화)" in df.columns:
            c2.metric("총 금액", f"{int(df['금액(현지 통화)'].sum()):,}원")
        c3.metric("처리 단위", f"{batch_size}건/배치")
        st.dataframe(df.head(10), use_container_width=True, hide_index=True,
            column_config={
                "금액(현지 통화)":  st.column_config.NumberColumn(format="%,d"),
                "전표통화액":       st.column_config.NumberColumn(format="%,d"),
            })
        st.divider()

    if uploaded or st.session_state.get("uploaded_ready"):
        st.subheader("STEP 2. 자동 분류 실행")
        if not gemini_key:
            st.warning("Gemini API 키를 사이드바에 입력하세요.")
        else:
            if st.button("🤖 세무조정 자동 분류 시작", type="primary", use_container_width=True):

                total = len(df)
                log = st.container()

                # ── PHASE 1: 법령 수집 ──────────────────────────────
                ph1 = log.status("**[1/4] 법인세법 제21조 법령 수집**", expanded=True)
                ph1.write("국가법령정보센터 API 호출 중...")
                law_title, law_내용, law_호 = fetch_law()
                공포일, 시행일, 공포번호 = fetch_law_meta()
                law_body = ((law_내용 or "") + "\n" + "\n".join(
                    [f"{i+1}. {h}" for i, h in enumerate(law_호 or [])]
                )).strip() or "법인세법 제21조 각 호 해당 항목 손금불산입"
                if law_내용:
                    ph1.write(f"✅ 법령 수집 완료 — 개정일 {fmt_date(공포일)} · 시행일 {fmt_date(시행일)}")
                else:
                    ph1.write("⚠️ 법령 API 응답 없음 — 내장 Rule-Book으로 진행")
                ph1.update(label=f"**[1/4] 법령 수집 완료** (개정일 {fmt_date(공포일)})", state="complete", expanded=False)

                # ── PHASE 2: 데이터 준비 ────────────────────────────
                ph2 = log.status("**[2/4] 데이터 전처리**", expanded=True)
                df_work = df.reset_index(drop=True).copy()
                판정_list = [None] * total
                근거_list  = [None] * total
                조항_list  = [None] * total
                방법_list  = [None] * total
                ph2.write(f"총 {total:,}건 로드 완료")
                ph2.write(f"Rule-Book 규칙: 손금불산입 {len(불산입_규칙)}개 · 손금산입 {len(산입_규칙)}개" +
                          (f" · 커스텀 {len(custom_불산입)}개" if custom_불산입 else ""))
                ph2.update(label=f"**[2/4] 데이터 전처리 완료** ({total:,}건)", state="complete", expanded=False)

                # ── PHASE 3: Rule-Book 매칭 ─────────────────────────
                ph3 = log.status("**[3/4] Rule-Book 자동 매칭**", expanded=True)
                rb_progress = ph3.progress(0)
                rb_status   = ph3.empty()
                ai_needed   = []

                for i, row in df_work.iterrows():
                    판정, 근거, 조항 = rule_based_judge(row.get("텍스트", ""), custom_불산입)
                    if 판정:
                        판정_list[i] = 판정
                        근거_list[i] = 근거
                        조항_list[i] = 조항
                        방법_list[i] = "Rule-Book"
                    else:
                        ai_needed.append(i)
                    rb_progress.progress((i + 1) / total)
                    rb_status.caption(f"매칭 중: {i+1:,} / {total:,}건")

                matched = total - len(ai_needed)
                불산입_rb = sum(1 for v in 판정_list if v == "손금불산입")
                산입_rb   = sum(1 for v in 판정_list if v == "손금산입")
                rb_status.empty()
                ph3.write(f"✅ 즉시 판정: **{matched:,}건** (손금불산입 {불산입_rb:,}건 · 손금산입 {산입_rb:,}건)")
                ph3.write(f"🤖 AI 검토 대상: **{len(ai_needed):,}건**")
                ph3.update(label=f"**[3/4] Rule-Book 매칭 완료** ({matched:,}건 판정, {len(ai_needed):,}건 AI 이관)", state="complete", expanded=False)

                # ── PHASE 4: AI 판정 (20건 배치 · 레이트 리밋 자동 대기) ──
                if ai_needed:
                    BATCH = 20
                    총배치 = (len(ai_needed) - 1) // BATCH + 1
                    st.markdown(f"**[4/4] AI 판정** — {len(ai_needed):,}건 / {총배치}배치 (배치당 최대 {BATCH}건)")
                    ai_progress = st.progress(0)
                    ai_status   = st.empty()
                    ai_불산입 = ai_산입 = ai_확인 = 0
                    done = 0

                    for b_idx in range(총배치):
                        b_start   = b_idx * BATCH
                        b_end     = min(b_start + BATCH, len(ai_needed))
                        batch_idx = ai_needed[b_start:b_end]
                        items     = [(seq + 1, df_work.loc[orig_i].get("텍스트", ""))
                                     for seq, orig_i in enumerate(batch_idx)]

                        ai_status.info(f"배치 {b_idx+1}/{총배치} 처리 중... ({b_start+1}~{b_end}건 / {len(ai_needed)}건)")
                        results = ai_judge_batch_20(items, gemini_key)

                        for r in results:
                            rel = r.get("번호", 1) - 1
                            if 0 <= rel < len(batch_idx):
                                orig_i  = batch_idx[rel]
                                판정값 = r.get("판정", "확인대상")
                                판정_list[orig_i] = 판정값
                                근거_list[orig_i] = r.get("근거", "") + (" → 증빙 또는 추가 확인 필요" if 판정값 == "확인대상" else "")
                                조항_list[orig_i] = r.get("관련조항", "")
                                방법_list[orig_i] = "LLM"
                                if 판정값 == "손금불산입": ai_불산입 += 1
                                elif 판정값 == "손금산입": ai_산입 += 1
                                else: ai_확인 += 1
                                done += 1

                        ai_progress.progress(done / len(ai_needed))
                        ai_status.info(f"배치 {b_idx+1}/{총배치} 완료 | 🔴 불산입 {ai_불산입} · 🟢 산입 {ai_산입} · 🟠 확인 {ai_확인}")

                    ai_status.success(f"✅ AI 판정 완료: 손금불산입 {ai_불산입:,}건 · 손금산입 {ai_산입:,}건 · 확인대상 {ai_확인:,}건")
                else:
                    log.success("ℹ️ Rule-Book으로 전체 판정 완료 — AI 판정 불필요")

                df_work["판정"]    = 판정_list
                df_work["근거"]    = 근거_list
                df_work["관련조항"] = 조항_list
                df_work["판정방법"] = 방법_list

                total_불산입 = sum(1 for v in 판정_list if v == "손금불산입")
                total_산입   = sum(1 for v in 판정_list if v == "손금산입")
                total_확인   = sum(1 for v in 판정_list if v == "확인대상")
                log.success(
                    f"🎉 **분류 완료** — 전체 {total:,}건 | "
                    f"🔴 손금불산입 {total_불산입:,}건 · "
                    f"🟢 손금산입 {total_산입:,}건 · "
                    f"🟠 확인대상 {total_확인:,}건"
                )

                # session_state에 저장 → 필터 클릭해도 결과 유지
                st.session_state["df_result"] = df_work
                st.session_state["공포일"]    = 공포일
                st.session_state["시행일"]    = 시행일
                st.session_state["공포번호"]  = 공포번호
                # 파일 캐시 저장 → 앱 재시작 후에도 결과 복원
                _save_result(df_work, 공포일, 시행일, 공포번호)

    else:
        st.info("👆 SAP에서 추출한 세금과공과 원장 엑셀 파일을 업로드하세요.")
        st.markdown("""
**필요 컬럼 (SAP 추출 기준):**
`상태` `연도/월` `역분개` `계정번호` `유형` `PK` `텍스트` `전기일` `통화` `전표통화액` `금액(현지 통화)`
""")

    # ── 결과 표시: uploaded 여부와 무관하게 session_state 있으면 항상 표시 ──
    if "df_result" in st.session_state:
        df_work  = st.session_state["df_result"]
        공포일   = st.session_state.get("공포일")
        시행일   = st.session_state.get("시행일")
        공포번호 = st.session_state.get("공포번호")

        counts = df_work["판정"].value_counts()
        불산입_금액 = df_work[df_work["판정"]=="손금불산입"]["금액(현지 통화)"].sum() \
            if "금액(현지 통화)" in df_work.columns else 0

        st.divider()
        col_title, col_reset = st.columns([8, 1])
        col_title.subheader("STEP 3. 판정 결과")
        if col_reset.button("🗑️ 초기화", help="결과 삭제 후 새로 분류"):
            del st.session_state["df_result"]
            try: os.remove(_CACHE_FILE)
            except Exception: pass
            st.rerun()
        c1, c2, c3, c4, c5 = st.columns(5)
        c1.metric("총 건수",       f"{len(df_work):,}건")
        c2.metric("🔴 손금불산입", f"{counts.get('손금불산입',0):,}건")
        c3.metric("🟢 손금산입",   f"{counts.get('손금산입',0):,}건")
        c4.metric("🟠 확인대상",   f"{counts.get('확인대상',0):,}건")
        c5.metric("세무조정 금액", f"{int(불산입_금액):,}원")

        if counts.get("확인대상", 0) > 0:
            st.warning(f"⚠️ 확인대상 {counts.get('확인대상',0)}건 — 담당자가 직접 검토 후 최종 판정하세요.")

        st.divider()
        filter_opt = st.radio("필터", ["전체","손금불산입","손금산입","확인대상"], horizontal=True)
        show_df = df_work if filter_opt == "전체" else df_work[df_work["판정"] == filter_opt]
        cols = ["소계정명","텍스트","금액(현지 통화)","판정","판정방법"] + (["근거","관련조항"] if show_reason else [])
        avail = [c for c in cols if c in show_df.columns]
        st.dataframe(show_df[avail], use_container_width=True, hide_index=True,
            column_config={
                "금액(현지 통화)": st.column_config.NumberColumn(format="%,d"),
                "전표통화액":      st.column_config.NumberColumn(format="%,d"),
            })

        st.divider()
        st.subheader("STEP 4. 마스터 리포트 다운로드")
        report = create_master_report(df_work, 공포일, 시행일, 공포번호)
        st.download_button(
            "📥 마스터 리포트 다운로드 (Excel)",
            data=report,
            file_name=f"계정별손금불산입세무조정_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )
        st.markdown("""
**📋 리포트 구성 (3개 시트)**
- `판정결과_마스터` : 전체 전표 판정 결과
- `세무조정_요약` : 조항별 손금불산입 집계
- `확인대상_항목` : 담당자 수동 확인 목록
""")
        st.caption("⚠️ AI 판정 결과는 참고용이며, 최종 판단은 세무 전문가가 확인하세요.")

# ════════════════════════════════════════════════════
# TAB2: 법령 확인
# ════════════════════════════════════════════════════
with tab2:
    st.subheader("📜 법인세법 제21조 (실시간 수집)")
    if st.button("🔄 법령 수집", key="btn_law"):
        with st.spinner("수집 중..."):
            _title, _내용, _호 = fetch_law()
            _공포일, _시행일, _공포번호 = fetch_law_meta()

        if _내용 or _호:
            c1, c2, c3, c4 = st.columns(4)
            c1.metric("조회 기준", "현행 법령")
            c2.metric("개정(공포)일", fmt_date(_공포일))
            c3.metric("시행일", fmt_date(_시행일))
            c4.metric("법률 제호", f"제{_공포번호}호" if _공포번호 else "-")
            st.success(f"✅ 수집 완료  |  개정일 {fmt_date(_공포일)} · 시행일 {fmt_date(_시행일)}")
            st.markdown(f"#### 법인세법 제21조 {_title or ''}")
            if _내용:
                st.markdown(_내용)
            if _호:
                st.markdown("---")
                호_라벨 = ["1호 (법인세·가산세)","2호 (개별소비세·주세 미납액)",
                          "3호 (벌금·과태료·가산금 등)","4호 (의무 아닌 공과금)",
                          "5호 (법령 위반 공과금)","6호 (연결납세 지급액)"]
                for i, 호내용 in enumerate(_호):
                    라벨 = 호_라벨[i] if i < len(호_라벨) else f"{i+1}호"
                    with st.expander(f"🔴 {라벨}", expanded=(i < 3)):
                        st.markdown(호내용)
            st.caption(f"출처: 국가법령정보센터 | 조회: {datetime.now().strftime('%Y.%m.%d %H:%M')}")
        else:
            st.error("법령 수집 실패. 네트워크를 확인하거나 잠시 후 다시 시도하세요.")
    else:
        st.info("버튼을 클릭하면 국가법령정보센터에서 최신 법인세법 제21조를 수집합니다.")

# ════════════════════════════════════════════════════
# TAB3: 판례 목록
# ════════════════════════════════════════════════════
with tab3:
    st.subheader("⚖️ 관련 판례 (최근 3년)")

    # 판정 결과에서 실제 항목 키워드 추출
    _extra_kw = []
    if "df_result" in st.session_state and st.session_state["df_result"] is not None:
        df_r = st.session_state["df_result"]
        # 손금불산입·확인대상 항목의 소계정명 추출
        _kw_col = next((c for c in ["소계정명","적요","계정명"] if c in df_r.columns), None)
        if _kw_col:
            _extra_kw = (
                df_r[df_r["판정"].isin(["손금불산입","확인대상"])][_kw_col]
                .dropna().unique().tolist()
            )[:10]  # 최대 10개
        if _extra_kw:
            st.info(f"📌 업로드 데이터 기준 검색 키워드: {', '.join(_extra_kw[:5])}{'...' if len(_extra_kw)>5 else ''}")

    if st.button("🔄 판례 수집", key="btn_prec"):
        with st.spinner("국가법령정보센터 수집 중..."):
            _prec = fetch_precedents(extra_keywords=_extra_kw)
        if _prec:
            cutoff_fmt = (date.today() - timedelta(days=365)).strftime("%Y.%m.%d")
            st.success(f"✅ {len(_prec)}건 수집 완료  |  기간: {cutoff_fmt} ~ {datetime.now().strftime('%Y.%m.%d')}")

            # Gemini로 판례 요약 생성
            summaries = {}
            if gemini_key:
                with st.spinner("AI 요약 생성 중..."):
                    목록 = "\n".join(f"{i+1}. {p['사건명']}" for i, p in enumerate(_prec))
                    prompt = (
                        "아래 세무 판례들의 사건명을 보고 각각 '쟁점'과 '결론'을 한 줄씩 요약하세요.\n"
                        "형식: {\"1\": {\"쟁점\": \"...\", \"결론\": \"...\"}, ...}\n\n"
                        f"{목록}\n\nJSON만 출력:"
                    )
                    try:
                        url = f"https://generativelanguage.googleapis.com/v1beta/models/gemini-2.0-flash:generateContent?key={gemini_key}"
                        resp = requests.post(url, json={"contents": [{"parts": [{"text": prompt}]}]},
                                             timeout=30, headers={"Content-Type": "application/json"})
                        raw = resp.json()["candidates"][0]["content"]["parts"][0]["text"]
                        raw = re.sub(r"```[a-z]*\n?", "", raw).replace("```", "").strip()
                        summaries = json.loads(raw)
                    except Exception:
                        pass

            for i, p in enumerate(_prec):
                사건명 = p["사건명"]
                링크   = p.get("링크", "")
                요약   = summaries.get(str(i+1), {})
                label  = f"{p['선고일']}  |  {p['법원'] or '법원 미상'}  |  {사건명[:40]}{'...' if len(사건명)>40 else ''}"
                with st.expander(label):
                    if 요약:
                        c1, c2 = st.columns(2)
                        c1.markdown(f"**쟁점** {요약.get('쟁점','')}")
                        c2.markdown(f"**결론** {요약.get('결론','')}")
                        st.divider()
                    st.markdown(f"**사건명**: {f'[{사건명}]({링크})' if 링크 else 사건명}")
                    st.markdown(f"**사건번호**: {p['사건번호']}  |  **종류**: {p['사건종류']}")
                    if 링크:
                        st.markdown(f"[전문 보기 →]({링크})")
            st.caption("출처: 국가법령정보센터 | 요약: Gemini AI")
        else:
            st.warning("최근 1년간 수집된 관련 판례가 없습니다.")
    else:
        st.info("버튼을 클릭하면 국가법령정보센터에서 최근 1년 관련 판례를 수집합니다.")

# ════════════════════════════════════════════════════
# TAB4: Rule-Book
# ════════════════════════════════════════════════════
with tab4:
    st.subheader("📖 내장 Rule-Book (법인세법 제21조 기반)")
    col1, col2 = st.columns(2)
    with col1:
        st.markdown("#### 🔴 손금불산입")
        st.dataframe(pd.DataFrame(불산입_규칙, columns=["키워드","근거","관련조항"]),
                     use_container_width=True, hide_index=True)
    with col2:
        st.markdown("#### 🟢 손금산입")
        st.dataframe(pd.DataFrame(산입_규칙, columns=["키워드","근거","조항"]),
                     use_container_width=True, hide_index=True)
    if custom_불산입:
        st.markdown("#### 🟣 커스텀 (사이드바 입력)")
        st.write(custom_불산입)

# ════════════════════════════════════════════════════
# TAB5: 세무 Q&A 챗봇
# ════════════════════════════════════════════════════
with tab5:
    st.subheader("💬 세무 Q&A")
    st.caption("법인세법 제21조 손금불산입 관련 질문에 답변합니다.")

    if "chat_history" not in st.session_state:
        st.session_state["chat_history"] = []

    # 대화 초기화 버튼
    if st.button("🗑️ 대화 초기화", key="btn_chat_clear"):
        st.session_state["chat_history"] = []
        st.rerun()

    # 추천 질문
    if not st.session_state["chat_history"]:
        st.markdown("**자주 묻는 질문**")
        qcols = st.columns(2)
        quick_qs = [
            "과징금은 무조건 손금불산입인가요?",
            "해외 현지 법인세는 어떻게 처리하나요?",
            "주민세 종업원분은 손금산입 가능한가요?",
            "가산세와 가산금의 차이가 무엇인가요?",
        ]
        for i, q in enumerate(quick_qs):
            if qcols[i % 2].button(q, key=f"quick_{i}", use_container_width=True):
                st.session_state["chat_history"].append({"role": "user", "content": q})
                st.rerun()

    # 대화 내용 표시
    for msg in st.session_state["chat_history"]:
        with st.chat_message(msg["role"]):
            st.markdown(msg["content"])

    # AI 응답 생성 (마지막 메시지가 user이면)
    if st.session_state["chat_history"] and st.session_state["chat_history"][-1]["role"] == "user":
        if not gemini_key:
            st.warning("사이드바에 Gemini API 키를 입력하세요.")
        else:
            with st.chat_message("assistant"):
                with st.spinner("답변 생성 중..."):
                    history = st.session_state["chat_history"]
                    sys_prompt = (
                        "당신은 한국 법인세법 전문 세무사입니다. "
                        "법인세법 제21조 손금불산입 규정을 중심으로 정확하고 실용적인 답변을 제공합니다. "
                        "답변은 간결하되 근거 조항을 반드시 언급하고, 불확실한 경우 전문가 상담을 권고하세요. "
                        "답변은 한국어로 합니다."
                    )
                    contents = [{"role": "user", "parts": [{"text": sys_prompt}]},
                                {"role": "model", "parts": [{"text": "네, 법인세법 제21조 전문 세무사로서 답변 드리겠습니다."}]}]
                    for m in history:
                        role = "user" if m["role"] == "user" else "model"
                        contents.append({"role": role, "parts": [{"text": m["content"]}]})

                    url = f"https://generativelanguage.googleapis.com/v1beta/models/gemini-2.0-flash:generateContent?key={gemini_key}"
                    try:
                        resp = requests.post(url, json={"contents": contents}, timeout=30,
                                             headers={"Content-Type": "application/json"})
                        answer = resp.json()["candidates"][0]["content"]["parts"][0]["text"]
                    except Exception as e:
                        answer = f"답변 생성 중 오류가 발생했습니다: {str(e)[:50]}"

                    st.markdown(answer)
                    st.session_state["chat_history"].append({"role": "assistant", "content": answer})

    # 입력창
    if prompt := st.chat_input("세무 관련 질문을 입력하세요..."):
        st.session_state["chat_history"].append({"role": "user", "content": prompt})
        st.rerun()
