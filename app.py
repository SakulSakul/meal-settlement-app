import streamlit as st
import pandas as pd
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
import io

# 웹페이지 기본 설정
st.set_page_config(page_title="식수 정산 자동화", page_icon="🍚", layout="wide")

st.title("🍚 월별 식수 정산 자동화 시스템")
st.write("원본 엑셀 파일을 업로드하면 정산 요약과 상세 내역을 자동으로 생성합니다.")

# 1. 파일 업로드 UI
st.info("📋 필요한 시트: **협력사 정보 / 협력사원 정보 / 식수 이력**")
uploaded_file = st.file_uploader("엑셀 파일(.xlsx) 업로드", type=["xlsx"])

# 단가 입력 (하드코딩 제거 — 사용자가 직접 입력)
col_p1, col_p2 = st.columns(2)
with col_p1:
    lunch_price = st.number_input("중식 단가(원)", min_value=0, value=2800, step=100)
with col_p2:
    dinner_price = st.number_input("석식 단가(원)", min_value=0, value=2500, step=100)

def normalize_key(series):
    """merge 키를 안전하게 문자열로 통일한다.

    엑셀에서 같은 코드가 한쪽은 숫자(int/float)·다른 쪽은 문자로 읽히면
    값이 같아도 매칭이 전부 실패하는 사일런트 버그가 생긴다. 또한 병합 과정에서
    NaN이 섞여 정수 컬럼이 float으로 승격되면 '50' 이 '50.0' 으로 바뀌어
    역시 매칭이 깨진다. 양쪽 키에 동일하게 적용해 이 클러스터를 일괄 해결한다.
    """
    s = series.astype(str).str.strip()
    # 1001.0 / 50.0 처럼 엑셀 숫자형이 남긴 .0 꼬리표 제거
    s = s.str.replace(r'\.0$', '', regex=True)
    return s


# 필요한 시트/컬럼 정의 (검증용)
REQUIRED_SHEETS = ['협력사 정보', '협력사원 정보', '식수 이력']
REQUIRED_COLS = {
    '협력사 정보': ['협력회사코드', '사업자등록번호', '기업규모'],
    '협력사원 정보': ['사원번호', '성명', '협력회사코드', '협력회사명'],
    '식수 이력': ['명칭', '중식', '석식'],
}

if uploaded_file is not None:
    if st.button("🚀 정산 파일 생성 및 미리보기"):
        with st.spinner("데이터를 분석하고 디자인을 적용하는 중입니다..."):
            try:
                # 2. 데이터 로드 (시트/컬럼 존재 여부 검증 — KeyError 원문 대신 안내 메시지)
                xls = pd.ExcelFile(uploaded_file)

                missing_sheets = [s for s in REQUIRED_SHEETS if s not in xls.sheet_names]
                if missing_sheets:
                    st.error(
                        "❌ 다음 시트를 찾을 수 없습니다: **" + ", ".join(missing_sheets) + "**\n\n"
                        "필요한 시트: 협력사 정보 / 협력사원 정보 / 식수 이력\n\n"
                        f"(업로드된 파일의 시트 목록: {', '.join(xls.sheet_names)})"
                    )
                    st.stop()

                df_company = pd.read_excel(xls, sheet_name='협력사 정보')
                df_employee = pd.read_excel(xls, sheet_name='협력사원 정보')
                df_meal = pd.read_excel(xls, sheet_name='식수 이력')

                # 컬럼 존재 여부 검증
                loaded = {'협력사 정보': df_company, '협력사원 정보': df_employee, '식수 이력': df_meal}
                col_errors = []
                for sheet, cols in REQUIRED_COLS.items():
                    missing = [c for c in cols if c not in loaded[sheet].columns]
                    if missing:
                        col_errors.append(f"[{sheet}] 시트에 없는 컬럼: {', '.join(missing)}")
                if col_errors:
                    st.error("❌ 필요한 컬럼이 누락되었습니다.\n\n" + "\n\n".join(col_errors))
                    st.stop()

                # 데이터 병합 및 계산
                # [근본 원인 수정] merge 키 타입 통일:
                #   엑셀에서 한쪽은 숫자, 다른 쪽은 문자로 읽히면 값이 같아도 매칭이
                #   전부 실패해 모든 행이 '기업규모 없음'으로 빠지는 사일런트 버그를 방지한다.
                #   양쪽 키를 .astype(str).str.strip() 으로 통일한다. (사원번호/협력회사코드 클러스터 일괄 처리)
                df_meal = df_meal.copy()
                df_meal['명칭'] = normalize_key(df_meal['명칭'])
                df_meal['사원번호_기준'] = df_meal['명칭']

                df_employee_sub = df_employee[['사원번호', '성명', '협력회사코드', '협력회사명']].drop_duplicates(subset=['사원번호']).copy()
                df_employee_sub['사원번호'] = normalize_key(df_employee_sub['사원번호'])
                # 협력회사코드도 병합 전에 미리 통일 (이후 NaN 승격으로 깨지지 않도록 원천에서 정규화)
                df_employee_sub['협력회사코드'] = normalize_key(df_employee_sub['협력회사코드'])
                df_merged = pd.merge(df_meal, df_employee_sub, left_on='명칭', right_on='사원번호', how='left')

                df_company_sub = df_company[['협력회사코드', '사업자등록번호', '기업규모']].drop_duplicates(subset=['협력회사코드']).copy()
                # 협력회사코드 키 타입 통일 (동일 클러스터)
                df_merged['협력회사코드'] = normalize_key(df_merged['협력회사코드'])
                df_company_sub['협력회사코드'] = normalize_key(df_company_sub['협력회사코드'])
                df_merged = pd.merge(df_merged, df_company_sub, on='협력회사코드', how='left')

                df_merged['사원번호'] = df_merged['사원번호_기준']
                df_merged['중식 지원금액'] = df_merged['중식'] * lunch_price
                df_merged['석식 지원금액'] = df_merged['석식'] * dinner_price

                # [죽은 조건 제거] pandas는 NaN을 'nan'(소문자)로 변환하므로
                #   == 'NaN' 비교는 절대 매칭되지 않는 죽은 코드다. isna()/빈문자열만 검사한다.
                mask_no_size = df_merged['기업규모'].isna() | (df_merged['기업규모'].astype(str).str.strip() == '')

                # 요약/상세 데이터 생성 함수
                def prep_summary(df):
                    sum_df = df.groupby(['협력회사명', '사업자등록번호', '기업규모'], dropna=False)[['중식', '중식 지원금액', '석식', '석식 지원금액']].sum().reset_index()
                    sum_df = sum_df.sort_values(by='사업자등록번호', ascending=True).reset_index(drop=True)
                    if not sum_df.empty:
                        sum_df.insert(0, '순서', range(1, len(sum_df) + 1))
                        sum_df['총 식수'] = sum_df['중식'].fillna(0) + sum_df['석식'].fillna(0)
                        sum_df['총 지원금액'] = sum_df['중식 지원금액'].fillna(0) + sum_df['석식 지원금액'].fillna(0)
                        totals = {'순서': '', '협력회사명': '총계', '사업자등록번호': '', '기업규모': '',
                                  '중식': sum_df['중식'].sum(), '중식 지원금액': sum_df['중식 지원금액'].sum(),
                                  '석식': sum_df['석식'].sum(), '석식 지원금액': sum_df['석식 지원금액'].sum(),
                                  '총 식수': sum_df['총 식수'].sum(), '총 지원금액': sum_df['총 지원금액'].sum()}
                        sum_df = pd.concat([sum_df, pd.DataFrame([totals])], ignore_index=True)
                    return sum_df

                def process_detail(df, cols, meal_col, amount_col):
                    res_df = df[cols].copy()
                    res_df = res_df[res_df[meal_col].notna() & (res_df[meal_col] > 0)]
                    if not res_df.empty:
                        total_row = {c: '' for c in cols}
                        total_row['사원번호'] = '총계'
                        total_row[meal_col] = res_df[meal_col].sum()
                        total_row[amount_col] = res_df[amount_col].sum()
                        res_df = pd.concat([res_df, pd.DataFrame([total_row])], ignore_index=True)
                    return res_df

                cols_lunch = ['사원번호', '성명', '협력회사명', '사업자등록번호', '기업규모', '중식', '중식 지원금액']
                cols_dinner = ['사원번호', '성명', '협력회사명', '사업자등록번호', '기업규모', '석식', '석식 지원금액']

                sum_has = prep_summary(df_merged[~mask_no_size])
                sum_no = prep_summary(df_merged[mask_no_size])
                lunch_has = process_detail(df_merged[~mask_no_size], cols_lunch, '중식', '중식 지원금액')
                lunch_no = process_detail(df_merged[mask_no_size], cols_lunch, '중식', '중식 지원금액')
                dinner_has = process_detail(df_merged[~mask_no_size], cols_dinner, '석식', '석식 지원금액')
                dinner_no = process_detail(df_merged[mask_no_size], cols_dinner, '석식', '석식 지원금액')

                # 3. 미리보기 로직 (상위 10개 + 총계 행 결합)
                def get_preview(df):
                    if len(df) > 11:
                        # 데이터가 많으면 상위 10개와 맨 마지막(총계) 행만 합쳐서 보여줌
                        return pd.concat([df.iloc[:-1].head(10), df.iloc[-1:]])
                    return df

                st.success("🎉 분석 완료! 미리보기에서 총계를 확인하세요.")
                st.info("💡 미리보기는 상위 10개 행과 최하단 '총계' 행만 표시합니다.")

                tab1, tab2, tab3 = st.tabs(["📊 정산 요약본", "🍽️ 중식 상세", "🌙 석식 상세"])

                with tab1:
                    st.write("**기업규모 있음 (상위 10개 + 총계)**")
                    st.dataframe(get_preview(sum_has), use_container_width=True)
                    st.write("**기업규모 없음 (상위 10개 + 총계)**")
                    st.dataframe(get_preview(sum_no), use_container_width=True)

                with tab2:
                    st.write("**중식 상세 - 기업규모 있음 (상위 10개 + 총계)**")
                    st.dataframe(get_preview(lunch_has), use_container_width=True)
                    st.write("**중식 상세 - 기업규모 없음 (상위 10개 + 총계)**")
                    st.dataframe(get_preview(lunch_no), use_container_width=True)

                with tab3:
                    st.write("**석식 상세 - 기업규모 있음 (상위 10개 + 총계)**")
                    st.dataframe(get_preview(dinner_has), use_container_width=True)
                    st.write("**석식 상세 - 기업규모 없음 (상위 10개 + 총계)**")
                    st.dataframe(get_preview(dinner_no), use_container_width=True)

                # 4. 엑셀 생성 및 디자인 (기존 로직 동일)
                output = io.BytesIO()
                with pd.ExcelWriter(output, engine='openpyxl') as writer:
                    sum_has.to_excel(writer, sheet_name='요약_기업규모_있음', index=False)
                    sum_no.to_excel(writer, sheet_name='요약_기업규모_없음', index=False)
                    lunch_has.to_excel(writer, sheet_name='상세_중식_기업규모_있음', index=False)
                    lunch_no.to_excel(writer, sheet_name='상세_중식_기업규모_없음', index=False)
                    dinner_has.to_excel(writer, sheet_name='상세_석식_기업규모_있음', index=False)
                    dinner_no.to_excel(writer, sheet_name='상세_석식_기업규모_없음', index=False)

                output.seek(0)
                wb = openpyxl.load_workbook(output)
                header_fill = PatternFill(start_color="87CEEB", end_color="87CEEB", fill_type="solid")
                bold_font = Font(bold=True)
                thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))

                for sheet_name in wb.sheetnames:
                    ws = wb[sheet_name]
                    for row_idx, row in enumerate(ws.iter_rows()):
                        is_header = (row_idx == 0)
                        is_total_row = any(str(cell.value) == '총계' for cell in row)
                        for cell in row:
                            cell.border = thin_border
                            if is_header:
                                cell.fill = header_fill
                                cell.font = bold_font
                                cell.alignment = Alignment(horizontal='center')
                            else:
                                if is_total_row: cell.font = bold_font
                                if isinstance(cell.value, (int, float)):
                                    cell.alignment = Alignment(horizontal='right')
                                    cell.number_format = '#,##0'
                                else:
                                    cell.alignment = Alignment(horizontal='left')
                    # 열 너비 자동 맞춤 생략(속도 최적화 위해 필요시 추가 가능)

                final_output = io.BytesIO()
                wb.save(final_output)
                final_output.seek(0)

                st.divider()
                st.download_button(
                    label="📥 전체 데이터가 포함된 엑셀 파일 다운로드",
                    data=final_output,
                    file_name="식수_정산_통합본_최종.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )

            except Exception as e:
                st.error(f"오류가 발생했습니다: {e}")
