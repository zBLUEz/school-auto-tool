import streamlit as st
import pandas as pd
from openpyxl import load_workbook
import io
import zipfile

st.set_page_config(page_title="고등학교 분반 자동화 툴", layout="centered")
st.title("🏫 나만의 분반 자동화 시스템 (최종)")

uploaded_data = st.file_uploader("1. 나이스 데이터 엑셀 업로드 (.xlsx)", type="xlsx")
template_file = st.file_uploader("2. 기준 양식 파일 업로드 (번호입력완료.xlsx)", type="xlsx")

if uploaded_data and template_file:
    st.sidebar.header("⚙️ 세부 설정")
    # 양식 파일에서 데이터가 입력되기 시작할 행 번호 (보통 제목줄 아래인 2행)
    start_row = st.sidebar.number_input("양식 파일 데이터 시작 행", value=2)
    
    if st.button("🚀 분반 작업 시작"):
        try:
            # 나이스 데이터 로드 (2행이 제목이므로 header=1)
            df = pd.read_excel(uploaded_data, header=1)
            
            # F열(인덱스 5)부터 마지막 열까지 모든 과목 열 대상
            subject_columns = df.columns[5:] 
            
            zip_buffer = io.BytesIO()
            total_files = 0
            
            with zipfile.ZipFile(zip_buffer, "a", zipfile.ZIP_DEFLATED, False) as zip_file:
                for col_name in subject_columns:
                    # 해당 과목 열에 데이터가 있는 행만 필터링
                    subject_group = df[df[col_name].notna()]
                    
                    if subject_group.empty:
                        continue
                    
                    for div_name, group in subject_group.groupby(col_name):
                        # 숫자로 된 데이터(1, 1.0 등)는 분반이 아니므로 제외
                        div_str = str(div_name).strip()
                        if div_str.replace('.0', '').isdigit():
                            continue
                        
                        # [수정] 파일명 설정: '과목명분반.xlsx' (예: 물리학A1.xlsx)
                        clean_lec = str(col_name).strip().replace("/", "_").replace("\n", "")
                        output_filename = f"{clean_lec}{div_str}.xlsx"
                        
                        # 양식 파일 새로 불러오기
                        template_buffer = io.BytesIO(template_file.getvalue())
                        wb = load_workbook(template_buffer)
                        ws = wb.active
                        
                        # 데이터 기입 (C, D, E열의 정보를 양식의 F, G, H열로 전달)
                        for i, (_, row) in enumerate(group.iterrows()):
                            curr_row = start_row + i
                            
                            # 나이스(C, D, E열) -> 양식((번호입력완료).xlsx)의 각 열로 매칭
                            # 아래 열 문자(F, G, H)는 선생님 양식에 맞춰 자유롭게 수정 가능합니다.
                            ws[f"F{curr_row}"] = row.iloc[2] # 진급반 (C열) -> 양식 F열
                            ws[f"G{curr_row}"] = row.iloc[3] # 번호 (D열) -> 양식 G열
                            ws[f"H{curr_row}"] = row.iloc[4] # 이름 (E열) -> 양식 H열
                        
                        file_stream = io.BytesIO()
                        wb.save(file_stream)
                        zip_file.writestr(output_filename, file_stream.getvalue())
                        total_files += 1
            
            if total_files > 0:
                st.success(f"✅ 총 {total_files}개의 분반 파일이 생성되었습니다!")
                st.download_button(
                    label="📦 생성된 파일(ZIP) 다운로드",
                    data=zip_buffer.getvalue(),
                    file_name="분반결과_최종.zip",
                    mime="application/zip"
                )
            else:
                st.warning("분류할 수 있는 문자 분반(A1, B 등)이 검색되지 않았습니다.")
                
        except Exception as e:
            st.error(f"⚠️ 오류가 발생했습니다: {e}")

else:
    st.warning("나이스 데이터와 양식 파일을 모두 업로드해주세요.")