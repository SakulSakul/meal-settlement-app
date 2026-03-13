import streamlit as st
import pandas as pd
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
import io

# 웹페이지 기본 설정
st.set_page_config(page_title="식수 정산 자동화", page_icon="🍚", layout="centered")

st.title("🍚 월별 식수 정산 자동화 시스템")
st.write("원본 엑셀 파일('협력사 정보', '협력사원 정보', '식수 이력' 시트 포함)을 아래에 업로드해주세요.")

# 1. 파일 업로드 UI 생성
uploaded_file = st.file_uploader("엑셀 파일(.xlsx) 업로드", type=["xlsx"])

if uploaded_file is not None:
    if st.button("🚀 정산 파일 자동 생성하기"):
        with st.spinner("데이터를 분석하고 예쁘게 꾸미는 중입니다... 잠시만 기다려주세요!"):
            try:
                # 2. 업로드된 파일에서 데이터 읽기
                df_company = pd.read_excel(uploaded_file, sheet_name='협력사 정보')
                df_employee = pd.read_excel(uploaded_file, sheet_name='협력사원 정보')
                df_meal = pd.read_excel(uploaded_file, sheet_name='식수 이력')

                # 데이터 병합 및 계산
                df_meal['사원번호_기준'] = df_meal['명칭']
                df_employee_sub = df_employee[['사원번호', '성명', '협력회사코드', '협력회사명']].drop_duplicates(subset=['사원번호'])
                df_merged = pd.merge(df_meal, df_employee_sub, left_on='명칭', right_on='사원번호', how='left')
                
                df_company_sub = df_company[['협력회사코드', '사업자등록번호', '기업규모']].drop_duplicates(subset=['협력회사코드'])
                df_merged = pd.merge(df_merged, df_company_sub, on='협력회사코드', how='left')
                
                df_merged['사원번호'] = df_merged['사원번호_기준']
                df_merged['중식 지원금액'] = df_merged['중식'] * 2800
                df_merged['석식 지원금액'] = df_merged['석식'] * 2500

                mask_no_size = df_merged['기업규모'].isna() | (df_merged['기업규모'] == '') | (df_merged['기업규모'].astype(str).str.strip() == 'NaN')

                # 요약 데이터 생성 함수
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

                # 상세 백데이터 생성 함수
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

                # 3. 메모리(메모리 버퍼)에 엑셀 파일 쓰기 (PC에 직접 저장하지 않고 웹에서 주기 위함)
                output = io.BytesIO()
                with pd.ExcelWriter(output, engine='openpyxl') as writer:
                    sum_has.to_excel(writer, sheet_name='요약_기업규모_있음', index=False)
                    sum_no.to_excel(writer, sheet_name='요약_기업규모_없음', index=False)
                    lunch_has.to_excel(writer, sheet_name='상세_중식_기업규모_있음', index=False)
                    lunch_no.to_excel(writer, sheet_name='상세_중식_기업규모_없음', index=False)
                    dinner_has.to_excel(writer, sheet_name='상세_석식_기업규모_있음', index=False)
                    dinner_no.to_excel(writer, sheet_name='상세_석식_기업규모_없음', index=False)
                
                output.seek(0)
                
                # 4. 디자인(서식) 적용
                wb = openpyxl.load_workbook(output)
                header_fill = PatternFill(start_color="87CEEB", end_color="87CEEB", fill_type="solid")
                header_font = Font(bold=True)
                align_left = Alignment(horizontal='left', vertical='center')
                align_right = Alignment(horizontal='right', vertical='center')
                align_center = Alignment(horizontal='center', vertical='center')
                bold_font = Font(bold=True)
                thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))

                def get_display_width(text):
                    if text is None: return 0
                    width = 0
                    for char in str(text):
                        width += 2.1 if ord(char) > 127 else 1.2
                    return width

                for sheet_name in wb.sheetnames:
                    ws = wb[sheet_name]
                    for row_idx, row in enumerate(ws.iter_rows()):
                        is_header = (row_idx == 0)
                        is_total_row = any(str(cell.value) == '총계' for cell in row)
                                
                        for cell in row:
                            cell.border = thin_border
                            if is_header:
                                cell.fill = header_fill
                                cell.font = header_font
                                cell.alignment = align_center
                            else:
                                if is_total_row: cell.font = bold_font
                                if isinstance(cell.value, (int, float)):
                                    cell.alignment = align_right
                                    cell.number_format = '#,##0'
                                elif cell.value is not None:
                                    cell.alignment = align_left
                                    
                    for col in ws.columns:
                        max_width = max([get_display_width(cell.value) for cell in col])
                        ws.column_dimensions[col[0].column_letter].width = max_width + 1.5

                # 최종 완성된 파일을 다운로드용 메모리로 저장
                final_output = io.BytesIO()
                wb.save(final_output)
                final_output.seek(0)

                st.success("🎉 정산 파일 생성이 완료되었습니다!")
                
                # 5. 다운로드 버튼 생성
                st.download_button(
                    label="📥 완성된 정산 파일 다운로드",
                    data=final_output,
                    file_name="식수_정산_통합본_최종.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
                
            except Exception as e:
                st.error(f"오류가 발생했습니다. 엑셀 파일 내 시트 이름이 맞는지 확인해주세요. (상세오류: {e})")