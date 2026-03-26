import streamlit as st
import pandas as pd
from datetime import datetime

# 1. 웹페이지 기본 설정
st.set_page_config(page_title="고객 매출 데이터 분석", layout="wide")

# ==========================================
# 🔒 절대 안 튕기는 VIP 자물쇠 (Session State)
if 'login_success' not in st.session_state:
    st.session_state['login_success'] = False

if not st.session_state['login_success']:
    st.sidebar.header("🔒 보안 접속")
    pwd = st.sidebar.text_input("대시보드 비밀번호를 입력하세요", type="password")
    
    if st.sidebar.button("접속하기 🚀"):
        if pwd == "0323":
            st.session_state['login_success'] = True
            st.rerun() # 비번 맞으면 새로고침 하면서 문 쾅 열어버림!
        else:
            st.sidebar.error("❌ 비밀번호가 틀렸습니다.")
            
    st.warning("👈 왼쪽 사이드바에 올바른 비밀번호를 입력하고 [접속하기] 버튼을 눌러주세요.")
    st.stop() # 문 안 열리면 밑에 코드 절대 실행 안 함
# ==========================================

st.title("💰 고객 매출 통합 대시보드")
st.markdown("---")

# 2. 사이드바 - 다중 파일 업로드
st.sidebar.header("📁 데이터 업로드")
uploaded_files = st.sidebar.file_uploader(
    "매출 엑셀(.xlsx) 또는 CSV 파일을 올려주세요", 
    type=['csv', 'xlsx', 'xls'], 
    accept_multiple_files=True
)

if uploaded_files:
    dfs = []
    for file in uploaded_files:
        if file.name.endswith(('.xlsx', '.xls')):
            all_sheets = pd.read_excel(file, sheet_name=None)
            for sheet_name, df_sheet in all_sheets.items():
                df_sheet['데이터출처'] = f"{file.name} [{sheet_name} 시트]"
                dfs.append(df_sheet)
        else:
            try:
                df_temp = pd.read_csv(file, encoding='cp949')
            except UnicodeDecodeError:
                df_temp = pd.read_csv(file, encoding='utf-8-sig')
            df_temp['데이터출처'] = file.name
            dfs.append(df_temp)
    
    # 싹 다 하나로 병합!
    df = pd.concat(dfs, ignore_index=True)

    # 3. 데이터 전처리
    for col in ['판매금액', '주문수량']:
        if col in df.columns:
            df[col] = df[col].astype(str).str.replace(',', '')
            df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0)
    
    # 날짜+시간 및 요일 추출
    if '결제일' in df.columns:
        df['결제일'] = pd.to_datetime(df['결제일'], errors='coerce')
        df = df.dropna(subset=['결제일'])
        df['순수결제일'] = df['결제일'].dt.date
        
        korean_days = {0:'월', 1:'화', 2:'수', 3:'목', 4:'금', 5:'토', 6:'일'}
        df['요일'] = df['결제일'].dt.dayofweek.map(korean_days)
        df['시간대'] = df['결제일'].dt.hour

    # 4. 사이드바 - 강력한 필터 기능
    st.sidebar.markdown("---")
    st.sidebar.header("🔍 데이터 필터")

    if '데이터출처' in df.columns:
        source_list = df['데이터출처'].unique().tolist()
        selected_source = st.sidebar.multiselect("조회할 파일/시트 선택 (비워두면 전체 합산)", source_list, default=source_list)
        if selected_source:
            df = df[df['데이터출처'].isin(selected_source)]

    if '상태' in df.columns:
        status_list = df['상태'].dropna().unique().tolist()
        selected_status = st.sidebar.multiselect("주문 상태 선택 (예: 구매확정)", status_list, default=status_list)
        if selected_status:
            df = df[df['상태'].isin(selected_status)]

    if not df.empty and '순수결제일' in df.columns:
        min_date = df['순수결제일'].min()
        max_date = df['순수결제일'].max()
        
        date_range = st.sidebar.date_input("📅 조회 기간 설정", value=(min_date, max_date), min_value=min_date, max_value=max_date)
        view_type = st.sidebar.radio("📊 트렌드 조회 기준", ["일간 (Daily)", "주간 (Weekly)", "월간 (Monthly)"])

        if len(date_range) == 2:
            start_date, end_date = date_range
            mask = (df['순수결제일'] >= start_date) & (df['순수결제일'] <= end_date)
            filtered_df = df.loc[mask].copy()

            # ==========================================
            # ⭐ NEW: 마스터 스위치가 달린 다중 선택 체크박스!
            # ==========================================
            st.markdown("---")
            st.write("🎯 분석할 그룹을 켜고 끄세요 (초기 상태: 모두 해제)")
            
            if '그룹' in filtered_df.columns:
                group_list = filtered_df['그룹'].dropna().unique().tolist()
                
                # 세션 상태(기억 장치)에 각 그룹별 체크 상태 저장 (기본값 False)
                for grp in group_list:
                    if grp not in st.session_state:
                        st.session_state[grp] = False
                
                # '전체' 체크박스를 눌렀을 때 실행될 마법의 함수!
                def toggle_select_all():
                    val = st.session_state.select_all_chk
                    for g in group_list:
                        st.session_state[g] = val
                
                # 마스터 스위치 등장!
                st.checkbox("✨ 전체 선택/해제", key='select_all_chk', on_change=toggle_select_all)
                
                cols = st.columns(len(group_list))
                selected_groups = []
                
                for i, grp in enumerate(group_list):
                    # 개별 체크박스 생성
                    if cols[i].checkbox(grp, key=grp):
                        selected_groups.append(grp)
                
                # 아무것도 체크 안 했을 때 방어막
                if not selected_groups:
                    st.warning("👈 최소 1개 이상의 그룹을 체크해주세요. (맨 앞의 '전체'를 누르면 편해요!)")
                    st.stop()
                    
                target_df = filtered_df[filtered_df['그룹'].isin(selected_groups)].copy()
                
                # 제목 텍스트 똑똑하게 바꾸기
                if len(selected_groups) == len(group_list):
                    display_group = "전체 그룹"
                else:
                    display_group = ", ".join(selected_groups)
            else:
                target_df = filtered_df.copy()
                display_group = "전체"
            # ==========================================

            # 5. KPI 전광판
            total_sales = target_df['판매금액'].sum() if '판매금액' in target_df.columns else 0
            total_orders = target_df['주문번호'].nunique() if '주문번호' in target_df.columns else 0
            total_qty = target_df['주문수량'].sum() if '주문수량' in target_df.columns else 0
            avg_order_value = total_sales / total_orders if total_orders > 0 else 0

            st.subheader(f"💡 [{display_group}] 핵심 지표 (KPI)")
            col1, col2, col3, col4 = st.columns(4)
            col1.metric("💰 총 판매금액", f"{total_sales:,.0f} 원")
            col2.metric("📦 총 주문건수", f"{total_orders:,.0f} 건")
            col3.metric("🛍️ 총 판매수량", f"{total_qty:,.0f} 개")
            col4.metric("💳 1주문당 객단가", f"{avg_order_value:,.0f} 원")
            st.markdown("---")

            # 6. 트렌드 차트
            st.subheader(f"📈 [{display_group}] 매출 추이 ({view_type})")
            if view_type == "일간 (Daily)":
                target_df['기간'] = target_df['결제일'].dt.strftime('%Y-%m-%d')
            elif view_type == "주간 (Weekly)":
                target_df['기간'] = target_df['결제일'].dt.strftime('%Y-%W주차')
            else: 
                target_df['기간'] = target_df['결제일'].dt.strftime('%Y-%m월')

            if '판매금액' in target_df.columns:
                trend_data = target_df.groupby('기간')['판매금액'].sum()
                st.line_chart(trend_data)

            st.markdown("---")

            # 7. 효자 상품 & 그룹 비율
            col_left, col_right = st.columns(2)
            
            with col_left:
                st.subheader(f"🏆 [{display_group}] 판매 수량 TOP 10 (전체)")
                if '상품명' in target_df.columns and '판매금액' in target_df.columns and '주문수량' in target_df.columns:
                    top_products = target_df.groupby('상품명', as_index=False)[['주문수량', '판매금액']].sum()
                    top_products = top_products.sort_values(by='주문수량', ascending=False).head(10)
                    top_products.reset_index(drop=True, inplace=True)
                    st.dataframe(top_products.style.format({'주문수량': '{:,.0f} 개', '판매금액': '{:,.0f} 원'}), use_container_width=True)

                st.markdown("---")
                
                st.subheader(f"🚫 [{display_group}] 판매 수량 TOP 10 (신세계 제외)")
                if '상품명' in target_df.columns and '판매금액' in target_df.columns and '주문수량' in target_df.columns:
                    filtered_products_df = target_df[~target_df['상품명'].str.contains('신세계', na=False)]
                    top_products_excl = filtered_products_df.groupby('상품명', as_index=False)[['주문수량', '판매금액']].sum()
                    top_products_excl = top_products_excl.sort_values(by='주문수량', ascending=False).head(10)
                    top_products_excl.reset_index(drop=True, inplace=True)
                    st.dataframe(top_products_excl.style.format({'주문수량': '{:,.0f} 개', '판매금액': '{:,.0f} 원'}), use_container_width=True)

            with col_right:
                st.subheader("🎨 [전체 기준] 그룹별 매출 비중")
                if '그룹' in filtered_df.columns and '판매금액' in filtered_df.columns:
                    group_data = filtered_df.groupby('그룹', as_index=False)['판매금액'].sum()
                    group_data = group_data.sort_values(by='판매금액', ascending=False)
                    st.bar_chart(group_data, x='그룹', y='판매금액', color='그룹')
            
            st.markdown("---")

            # 8. 요일/시간대별 피크타임 히트맵
            st.subheader(f"🔥 [{display_group}] 요일 및 시간대별 매출 피크타임")
            st.markdown("*(진한 붉은색일수록 매출이 높은 '핫타임'입니다)*")
            
            if '요일' in target_df.columns and '시간대' in target_df.columns and '판매금액' in target_df.columns:
                heatmap_data = target_df.pivot_table(index='시간대', columns='요일', values='판매금액', aggfunc='sum').fillna(0)
                
                day_order = ['월', '화', '수', '목', '금', '토', '일']
                existing_days = [day for day in day_order if day in heatmap_data.columns]
                heatmap_data = heatmap_data[existing_days]
                
                heatmap_data.index = [f"{int(hour)}시" for hour in heatmap_data.index]
                
                st.dataframe(
                    heatmap_data.style.background_gradient(cmap='YlOrRd', axis=None).format("{:,.0f}"),
                    use_container_width=True
                )
            
        else:
            st.warning("👈 조회할 시작일과 종료일을 모두 선택해주세요.")
    else:
        st.warning("선택하신 조건에 맞는 데이터가 없습니다.")
else:
    st.info("👈 왼쪽 사이드바에서 매출 엑셀(.xlsx) 또는 CSV 파일들을 업로드해주세요!")