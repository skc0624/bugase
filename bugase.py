import streamlit as st
import pandas as pd
from io import BytesIO

# --- 페이지 기본 설정 ---
st.set_page_config(
    page_title="세무사랑 연동 부가가치세 자동화 솔루션",
    page_icon="⚖️",
    layout="wide"
)

st.title("⚖️ 세무사랑(뉴젠 K랩) 카드 매입 자동 분류 & 덮어쓰기 마감 시스템")
st.caption("중복 방지 키 매칭 보장 ➔ 원클릭 자동 처리 ➔ 정밀 시각화 ➔ 세무사랑 재업로드 엑셀 생성")


# --- 핵심 자동화 로직 함수 (중복 차단 및 정밀 분류) ---
def process_card_data(df):
    """
    세무사랑 덮어쓰기(매칭) 중복 방지를 위해 데이터를 정제하고 세법 분류 및 계정코드를 부여하는 함수
    """
    df = df.copy()

    # 1. 중복 방지를 위한 키 컬럼 데이터 타입 및 포맷 고정 (지수 표기 및 날짜 틀어짐 방지)
    if "승인일자" in df.columns:
        df["승인일자"] = pd.to_datetime(df["승인일자"]).dt.strftime('%Y-%m-%d')
    if "카드번호" in df.columns:
        df["카드번호"] = df["카드번호"].astype(str)
    if "가맹점사업자번호" in df.columns:
        df["가맹점사업자번호"] = df["가맹점사업자번호"].astype(str)
    if "승인번호" in df.columns:
        df["승인번호"] = df["승인번호"].astype(str)

    df["공급가액"] = pd.to_numeric(df["공급가액"], errors='coerce').fillna(0).astype(int)
    df["세액"] = pd.to_numeric(df["세액"], errors='coerce').fillna(0).astype(int)

    # 2. 계정코드 & 세법 2차 분류 자동 실행
    account_codes = []
    account_names = []
    deduct_types = []
    reasons = []

    for _, row in df.iterrows():
        store = str(row.get("가맹점명", ""))
        note = str(row.get("사용적요/비고", ""))

        # 계정코드 & 과목 판정 (800번대 K랩 표준)
        if any(kw in store for kw in ["주유소", "칼텍스", "오일", "주차"]):
            code, name = "824", "차량유지비"
        elif any(kw in store for kw in ["마트", "알파", "문구", "다이소"]):
            code, name = "830", "소모품비"
        elif any(kw in store for kw in ["택시", "철도", "SRT", "KTX"]):
            code, name = "812", "여비교통비"
        elif "하얏트" in store or "접대" in note or "골프" in store:
            code, name = "813", "접대비"
        elif "스타벅스" in store or "식대" in note or "식당" in store:
            code, name = "811", "복리후생비"
        else:
            code, name = "830", "소모품비"

        account_codes.append(code)
        account_names.append(name)

        # 공제 / 불공제 정밀 세법 판정
        if name == "차량유지비":
            if any(kw in note for kw in ["화물차", "경차", "9인승"]):
                deduct_types.append("공제")
                reasons.append("세법상 공제 대상 차량 (화물/경차)")
            else:
                deduct_types.append("불공제")
                reasons.append("비영업용 소형승용차(8인승 이하) 관련 비용")
        elif name == "복리후생비":
            if any(kw in note for kw in ["개인", "가족"]):
                deduct_types.append("불공제")
                reasons.append("사업 불련관/개인적 경비")
            else:
                deduct_types.append("공제")
                reasons.append("임직원 복리후생 목적으로 사용")
        elif name == "접대비":
            deduct_types.append("불공제")
            reasons.append("접대비 매입세액은 세법상 불공제 대상")
        elif name == "소모품비":
            if "개인장보기" in note or "백화점" in store:
                deduct_types.append("불공제")
                reasons.append("개인적 소비 목적 물품 구매")
            else:
                deduct_types.append("공제")
                reasons.append("사업 관련 소모품/사무용품 구매")
        else:
            deduct_types.append("공제")
            reasons.append("일반 사업성 경비")

    df["계정코드"] = account_codes
    df["계정과목명"] = account_names
    df["공제구분"] = deduct_types
    df["세법 판단근거"] = reasons

    return df


# --- 탭 구성 ---
tab0, tab1, tab2, tab3, tab4 = st.tabs([
    "⚡ 원클릭 전체 자동화",
    "📥 1단계: 수집 및 1차 분류",
    "🏷️ 2단계: K랩 계정코드 매핑",
    "🔬 3단계: 세법 정밀분류 및 추출",
    "📲 4단계: 사장님 알림톡 생성"
])

# ==========================================
# TAB 0: 원클릭 전체 자동화 (신규 추가)
# ==========================================
with tab0:
    st.header("⚡ 클릭 한번에 처리하는 원클릭 자동화 모드")
    st.markdown("""
    세무사랑에서 추출한 엑셀 파일을 올리고 버튼 하나만 누르면 **중복 방지 포맷 변환, K랩 계정코드 부여, 공제/불공제 세법 정밀 판정, 업로드용 엑셀 생성**이 일괄 진행됩니다.
    """)

    col_up, col_info = st.columns([1, 1])
    with col_up:
        use_sample = st.checkbox("테스트용 샘플 데이터 사용하기", value=True, key="one_click_sample")
        uploaded_file = st.file_uploader("📂 세무사랑 추출 엑셀 파일 업로드", type=["xlsx", "xls", "csv"], key="one_click_up")

    with col_info:
        st.warning("""
        **🔒 중복 덮어쓰기 안심 가이드**
        * 이 앱은 `승인일자`, `카드번호`, `사업자번호` 포맷을 원본과 100% 동일한 **문자열(str)**로 보존합니다.
        * 세무사랑 화면을 **삭제하지 말고**, 다운로드받은 엑셀을 그대로 **[엑셀 불러오기]** 하시면 중복 없이 **계정과목과 공제구분만 완벽히 덮어씌워집니다!**
        """)

    # 데이터 로드
    raw_input_df = None
    if use_sample:
        raw_input_df = pd.DataFrame({
            "승인일자": ["2026-01-05", "2026-01-08", "2026-01-12", "2026-01-15", "2026-01-18", "2026-01-22"],
            "카드번호": ["9410-1234-5678-1234"] * 6,
            "가맹점명": ["이마트 역삼점", "GS칼텍스 강남주유소", "알파문구", "파크하얏트", "스타벅스 강남점", "현대오일뱅크"],
            "가맹점사업자번호": ["220-81-12345", "211-86-54321", "120-88-99999", "105-87-11111", "201-81-22222",
                         "114-86-33333"],
            "승인번호": ["12345678", "23456789", "34567890", "45678901", "56789012", "67890123"],
            "공급가액": [140000, 80000, 50000, 300000, 25000, 90000],
            "세액": [14000, 8000, 5000, 30000, 2500, 9000],
            "사용적요/비고": ["대표자 개인장보기", "법인 1t 화물차 주유", "사무용품 구입", "거래처 접대 식사", "야근 직원 식대", "대표자 업무용 승용차(2000cc) 주유"]
        })
    elif uploaded_file is not None:
        raw_input_df = pd.read_excel(uploaded_file) if not uploaded_file.name.endswith('.csv') else pd.read_csv(
            uploaded_file)

    if raw_input_df is not None:
        st.divider()
        if st.button("🚀 [원클릭 Execution] 전체 분류 & 세무사랑 덮어쓰기용 엑셀 즉시 생성", type="primary", use_container_width=True):
            processed_df = process_card_data(raw_input_df)
            st.session_state["oneclick_df"] = processed_df
            st.success("🎉 1초 만에 전체 정밀 분류가 완료되었습니다!")

    # 결과 시각화 및 다운로드
    if "oneclick_df" in st.session_state:
        res_df = st.session_state["oneclick_df"]

        # --- 📊 직관적인 시각화 요약 대시보드 ---
        st.subheader("📊 부가가치세 매입세액 요약 대시보드")

        total_vat = res_df["세액"].sum()
        deduct_vat = res_df[res_df["공제구분"] == "공제"]["세액"].sum()
        nondeduct_vat = res_df[res_df["공제구분"] == "불공제"]["세액"].sum()
        deduct_rate = (deduct_vat / total_vat * 100) if total_vat > 0 else 0

        kpi1, kpi2, kpi3, kpi4 = st.columns(4)
        kpi1.metric("총 수집 매입세액", f"{total_vat:,} 원")
        kpi2.metric("✅ 공제 가능 세액", f"{deduct_vat:,} 원", f"{deduct_rate:.1f}% 공제율")
        kpi3.metric("❌ 불공제 세액", f"{nondeduct_vat:,} 원", delta_color="inverse")
        kpi4.metric("총 처리 건수", f"{len(res_df)} 건")

        # 시각화 차트 (공제구분 및 계정과목 현황)
        chart_col1, chart_col2 = st.columns(2)
        with chart_col1:
            st.markdown("##### 🟢 공제 vs 🔴 불공제 세액 비중")
            deduct_summary = res_df.groupby("공제구분")["세액"].sum()
            st.bar_chart(deduct_summary)

        with chart_col2:
            st.markdown("##### 📂 계정과목별 공급가액 지출 현황")
            account_summary = res_df.groupby("계정과목명")["공급가액"].sum()
            st.bar_chart(account_summary)

        st.divider()
        st.subheader("📋 분류 완료 상세 내역")
        st.dataframe(res_df[["승인일자", "가맹점명", "공급가액", "세액", "계정코드", "계정과목명", "공제구분", "세법 판단근거", "사용적요/비고"]],
                     use_container_width=True)

        # 세무사랑 업로드 전용 양식 추출
        upload_export_df = pd.DataFrame({
            "일자": res_df["승인일자"],
            "카드번호": res_df["카드번호"],
            "가맹점명": res_df["가맹점명"],
            "사업자번호": res_df["가맹점사업자번호"],
            "승인번호": res_df.get("승인번호", ""),
            "공급가액": res_df["공급가액"],
            "세액": res_df["세액"],
            "공제구분": res_df["공제구분"],
            "계정코드": res_df["계정코드"],
            "계정과목명": res_df["계정과목명"],
            "적요": res_df["사용적요/비고"]
        })

        out_buffer = BytesIO()
        with pd.ExcelWriter(out_buffer, engine='openpyxl') as writer:
            upload_export_df.to_excel(writer, sheet_name='세무사랑업로드용', index=False)

        st.download_button(
            label="💾 [세무사랑 덮어쓰기용] 엑셀 즉시 다운로드",
            data=out_buffer.getvalue(),
            file_name="Semusarang_Overwrite_CardData.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary"
        )

# ==========================================
# TAB 1 ~ TAB 4 : 단계별 디버깅 및 세부 확인용 탭
# ==========================================
with tab1:
    st.header("📥 1단계: 세무사랑 원천 자료 수집")
    st.info("단계별 확인이 필요하신 경우 이용하세요. 한 번에 처리하시려면 '⚡ 원클릭 전체 자동화' 탭을 추천합니다.")
    if raw_input_df is not None:
        st.dataframe(raw_input_df, use_container_width=True)
        if st.button("1차 처리 실행", key="step1_btn"):
            st.session_state["step1_df"] = raw_input_df
            st.success("1단계 완료! 2단계 탭으로 이동하세요.")

with tab2:
    st.header("🏷️ 2단계: K랩 계정코드 매핑")
    if "step1_df" in st.session_state or raw_input_df is not None:
        df_target = st.session_state.get("step1_df", raw_input_df)
        if st.button("계정코드 매핑 실행", key="step2_btn"):
            processed = process_card_data(df_target)
            st.session_state["step2_df"] = processed
            st.dataframe(processed[["가맹점명", "계정코드", "계정과목명"]], use_container_width=True)
            st.success("2단계 완료! 3단계 탭으로 이동하세요.")

with tab3:
    st.header("🔬 3단계: 세법 정밀분류 및 추출")
    if "step2_df" in st.session_state:
        df_final = st.session_state["step2_df"]
        st.dataframe(df_final, use_container_width=True)
    else:
        st.info("원클릭 탭을 사용하시거나 2단계를 진행해 주세요.")

with tab4:
    st.header("📲 4단계: 사장님 납부 알림톡 생성")
    c_a, c_b = st.columns(2)
    with c_a:
        comp_name = st.text_input("상호명", value="(주)한국테크")
        ceo = st.text_input("대표자명", value="홍길동")
        s_vat = st.number_input("매출세액 (원)", value=15000000, step=100000)
    with c_b:
        p_vat = st.number_input("공제 매입세액 (원)", value=3500000, step=100000)
        v_acc = st.text_input("납부 가상계좌", value="국민은행 910-1234-56789 (예금주: 국세청)")
        d_date = st.date_input("납부 기한")

    tot_tax = s_vat - p_vat
    st.metric("💰 최종 납부 예정 세액", f"{tot_tax:,} 원")

    if st.button("📱 알림톡 문구 생성"):
        msg = f"""[OO세무회계] {ceo} 대표님, 부가가치세 신고 완료 안내입니다.

▶ 상호명: {comp_name}
▶ 매출세액: {s_vat:,}원
▶ 공제 매입세액: {p_vat:,}원
----------------------------------
▶ 최종 확정 납부세액: {tot_tax:,}원
▶ 납부 기한: {d_date.strftime('%Y년 %m월 %d일')}
▶ 납부 계좌: {v_acc}"""
        st.code(msg, language="text")