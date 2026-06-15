"""
청년 자립 지원 내비게이터 (A-1)
2026 AI 챔피언 해커톤
조건 입력 → 맞춤 정책 추천 서비스
"""

import streamlit as st
import pandas as pd
from pathlib import Path

# ─────────────────────────────────────────────
# 기본 설정
# ─────────────────────────────────────────────
st.set_page_config(
    page_title="청년 자립 지원 내비게이터",
    page_icon="🧭",
    layout="wide",
)

DATA_PATH = Path(__file__).parent / "data" / "benefits.csv"

REGIONS = ["전국", "세종", "서울", "경기", "인천", "부산", "대구", "광주", "대전", "울산", "강원", "충북", "충남", "전북", "전남", "경북", "경남", "제주"]
INCOME_LEVELS = ["잘 모름 / 무관", "중위소득 60% 이하", "중위소득 100% 이하", "중위소득 150% 이하", "중위소득 250% 이하"]
INCOME_RANK = {
    "중위소득 60% 이하": 1,
    "중위소득 100% 이하": 2,
    "중위소득 150% 이하": 3,
    "중위소득 250% 이하": 4,
}
EMPLOY_STATES = ["무관", "재직중", "미취업", "취업예정", "예비창업", "창업3년이내"]


@st.cache_data
def load_data():
    df = pd.read_csv(DATA_PATH)
    # 연령 컬럼 정리
    df["연령_최소"] = pd.to_numeric(df["연령_최소"], errors="coerce").fillna(0).astype(int)
    df["연령_최대"] = pd.to_numeric(df["연령_최대"], errors="coerce").fillna(99).astype(int)
    return df


def parse_income_threshold(text):
    """소득기준 문자열을 중위소득 비율 랭크로 변환. 매칭 안되면 None(무관)."""
    if not isinstance(text, str):
        return None
    for key, rank in INCOME_RANK.items():
        if key in text:
            return rank
    return None  # '무관', '총급여 ...', '연소득 ...' 등은 소득필터 제외 대상


def match_score(row, age, region, income_choice, employ):
    """정책 1건에 대한 적합도 점수와 탈락 사유를 계산."""
    score = 0
    reasons = []
    passed = True

    # 1) 연령 (하드 필터)
    if age is not None:
        if row["연령_최소"] <= age <= row["연령_최대"]:
            score += 40
        else:
            passed = False
            reasons.append(f"연령 요건({row['연령_최소']}~{row['연령_최대']}세) 미충족")

    # 2) 지역 (하드 필터: 전국이거나 내 지역과 일치)
    pol_region = str(row["거주지역"]).strip()
    if pol_region == "전국" or region == "전국" or pol_region == region:
        score += 25
        if pol_region == region and pol_region != "전국":
            score += 10  # 지역특화 가산점
    else:
        passed = False
        reasons.append(f"{pol_region} 지역 한정")

    # 3) 소득 (소프트: 내 소득이 기준 이하면 통과/가점, 모르면 통과)
    pol_income_rank = parse_income_threshold(row["소득기준"])
    if pol_income_rank is None or income_choice == "잘 모름 / 무관":
        score += 15
    else:
        my_rank = INCOME_RANK.get(income_choice, 99)
        if my_rank <= pol_income_rank:
            score += 20
        else:
            passed = False
            reasons.append(f"소득기준({row['소득기준']}) 초과 가능")

    # 4) 취업상태 (소프트)
    pol_emp = str(row["취업상태"]).strip()
    if pol_emp == "무관" or employ == "무관" or pol_emp == employ:
        score += 20
    else:
        # 미스매치지만 탈락은 아님 (참고용으로 낮은 점수)
        reasons.append(f"권장 대상: {pol_emp}")

    return score, passed, reasons


# ─────────────────────────────────────────────
# 헤더
# ─────────────────────────────────────────────
st.title("🧭 청년 자립 지원 내비게이터")
st.caption("나의 조건을 입력하면, 받을 수 있는 청년 지원 정책을 맞춤 추천해 드립니다. · 2026 AI 챔피언 해커톤")

df = load_data()

# ─────────────────────────────────────────────
# 사이드바: 조건 입력
# ─────────────────────────────────────────────
with st.sidebar:
    st.header("📋 내 조건 입력")
    age = st.number_input("나이 (만)", min_value=15, max_value=70, value=28, step=1)
    region = st.selectbox("거주 지역", REGIONS, index=0)
    income_choice = st.selectbox("소득 수준", INCOME_LEVELS, index=0,
                                 help="잘 모르면 '무관'을 선택하세요. 소득 무관 정책은 그대로 추천됩니다.")
    employ = st.selectbox("현재 상태", EMPLOY_STATES, index=0)

    st.divider()
    fields = st.multiselect("관심 분야 (선택)", sorted(df["분야"].unique()),
                            help="비워두면 전체 분야에서 추천합니다.")
    show_all = st.checkbox("요건 미충족 정책도 보기", value=False)

    st.divider()
    search = st.button("🔍 맞춤 정책 찾기", type="primary", use_container_width=True)

# ─────────────────────────────────────────────
# 결과 영역
# ─────────────────────────────────────────────
if not search:
    st.info("👈 왼쪽에서 조건을 입력하고 **[맞춤 정책 찾기]** 버튼을 눌러주세요.")
    with st.expander("ℹ️ 이 서비스는 무엇인가요?"):
        st.markdown(
            "- 흩어져 있는 청년 자립 지원 정책을 한 곳에서 조건별로 찾아줍니다.\n"
            "- **자산형성·주거·일자리·창업·복지·문화** 등 전 분야를 포괄합니다.\n"
            "- 입력한 나이·지역·소득·상태를 바탕으로 적합도 점수를 매겨 정렬합니다.\n"
            "- 실제 신청 전 각 정책의 **상세 링크**에서 최신 요건을 반드시 확인하세요."
        )
    st.stop()

# 분야 사전 필터
work = df.copy()
if fields:
    work = work[work["분야"].isin(fields)]

# 점수 계산
results = []
for _, row in work.iterrows():
    score, passed, reasons = match_score(row, age, region, income_choice, employ)
    results.append({"row": row, "score": score, "passed": passed, "reasons": reasons})

eligible = sorted([r for r in results if r["passed"]], key=lambda x: x["score"], reverse=True)
not_eligible = sorted([r for r in results if not r["passed"]], key=lambda x: x["score"], reverse=True)

# 요약
c1, c2, c3 = st.columns(3)
c1.metric("받을 수 있는 정책", f"{len(eligible)}건")
c2.metric("검토한 전체 정책", f"{len(results)}건")
c3.metric("내 조건", f"만 {age}세 · {region}")

st.divider()

if eligible:
    st.subheader(f"✅ 맞춤 추천 정책 {len(eligible)}건")
    for item in eligible:
        row = item["row"]
        with st.container(border=True):
            top = st.columns([3, 1])
            top[0].markdown(f"### {row['정책명']}")
            top[1].markdown(f"**적합도 {item['score']}점**")
            st.markdown(f"`{row['분야']}` · {row['운영주체']}")
            st.markdown(f"**지원내용** — {row['지원내용']}")
            meta = st.columns(3)
            meta[0].markdown(f"🎂 **연령** {row['연령_최소']}~{row['연령_최대']}세")
            meta[1].markdown(f"📍 **지역** {row['거주지역']}")
            meta[2].markdown(f"💰 **소득** {row['소득기준']}")
            st.markdown(f"📝 **신청방법** {row['신청방법']}  ·  🔗 [상세보기]({row['상세링크']})")
            if item["reasons"]:
                st.caption("참고: " + " / ".join(item["reasons"]))
else:
    st.warning("입력하신 조건에 정확히 맞는 정책을 찾지 못했습니다. 조건을 조정하거나 아래 '요건 미충족 정책'을 참고하세요.")

# 미충족 정책
if show_all and not_eligible:
    st.divider()
    st.subheader(f"⚠️ 요건 미충족 정책 {len(not_eligible)}건 (참고)")
    for item in not_eligible:
        row = item["row"]
        with st.expander(f"{row['정책명']}  ·  {row['분야']}"):
            st.markdown(f"**지원내용** — {row['지원내용']}")
            st.markdown(f"**미충족 사유** — {' / '.join(item['reasons'])}")
            st.markdown(f"🔗 [상세보기]({row['상세링크']})")

st.divider()
st.caption("※ 본 결과는 입력 조건 기반 참고용이며, 실제 지원 가능 여부는 각 기관의 최신 공고를 확인하시기 바랍니다.")
