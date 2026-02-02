import streamlit as st
import pandas as pd
from datetime import datetime
import calendar
from io import BytesIO
from openpyxl import Workbook
from openpyxl.styles import Font, Border, Side, Alignment, PatternFill
import pickle
import os

# --- 1. 데이터 저장/불러오기 로직 (다중 저장 지원) ---
SAVE_FILE = "attendance_configs.pkl"

def save_all_configs(configs):
    with open(SAVE_FILE, "wb") as f:
        pickle.dump(configs, f)

def load_all_configs():
    if os.path.exists(SAVE_FILE):
        try:
            with open(SAVE_FILE, "rb") as f:
                return pickle.load(f)
        except:
            return {}
    return {}

# --- 2. 앱 화면 구성 ---
st.set_page_config(page_title="출석부 멀티 매니저", layout="wide")
st.title("🗂️ 출석부 멀티 설정 관리자")

all_configs = load_all_configs()

# 사이드바: 설정 관리
with st.sidebar:
    st.header("📂 불러오기")
    config_names = list(all_configs.keys())
    selected_config_name = st.selectbox("저장된 설정을 선택하세요", ["새로 만들기"] + config_names)
    
    current_config = all_configs.get(selected_config_name, {}) if selected_config_name != "새로 만들기" else {}

    st.divider()
    st.header("⚙️ 현재 설정 편집")
    
    uploaded_file = st.file_uploader("학생 명단 엑셀 업로드", type=['xlsx'])
    
    if uploaded_file:
        df_raw = pd.read_excel(uploaded_file)
    elif 'df' in current_config:
        df_raw = current_config['df']
        st.info(f"📍 '{selected_config_name}' 명단 사용 중")
    else:
        df_raw = None

    school_name = st.text_input("학교명", value=current_config.get('school', "금남고"))
    subject_name = st.text_input("과목명", value=current_config.get('subject', "물리학"))
    year = st.number_input("연도", value=datetime.now().year)
    month = st.number_input("월", min_value=1, max_value=12, value=datetime.now().month)

# 메인 화면
if df_raw is not None:
    # 데이터 처리 (학교명 일괄 적용)
    df_raw['원적교'] = school_name
    if '연번' not in df_raw.columns:
        df_raw['연번'] = range(1, len(df_raw) + 1)
    
    df_final = df_raw[['연번', '원적교', '학번', '이름']].dropna(subset=['이름'])
    st.subheader(f"✅ 현재 대상: {school_name} - {subject_name} ({len(df_final)}명)")

    st.divider()
    st.subheader("📅 요일 및 교시 세부 설정")
    
    def_days = current_config.get('days', [0, 1, 3, 4])
    target_days = st.multiselect("수업 요일", [0,1,2,3,4,5,6], 
                                 format_func=lambda x: ["월","화","수","목","금","토","일"][x],
                                 default=def_days)

    periods_map = {}
    if target_days:
        cols = st.columns(len(target_days))
        old_periods = current_config.get('periods', {})
        for i, d in enumerate(sorted(target_days)):
            day_name = ["월","화","수","목","금","토","일"][d]
            prev_p = str(old_periods.get(d, "2")).replace("교시", "")
            p_val = cols[i].text_input(f"{day_name} 교시", value=prev_p, key=f"p_{d}")
            periods_map[d] = f"{p_val}교시"

    exclude_dates = st.text_input("제외할 날짜 (YYYY-MM-DD)")

    col_save, col_gen = st.columns(2)
    
    with col_save:
        if st.button("💾 이 설정 저장하기"):
            config_id = f"{school_name}_{subject_name}"
            all_configs[config_id] = {
                'df': df_raw,
                'school': school_name,
                'subject': subject_name,
                'days': target_days,
                'periods': periods_map
            }
            save_all_configs(all_configs)
            st.success(f"'{config_id}' 설정이 저장되었습니다!")
            st.rerun()

    with col_gen:
        if st.button("🚀 출석부 엑셀 생성"):
            start_date = datetime(year, month, 1)
            last_day = calendar.monthrange(year, month)[1]
            all_dates = pd.date_range(start=start_date, periods=last_day)
            
            header_dates, header_periods = [], []
            for d in all_dates:
                if d.weekday() in target_days:
                    header_dates.append(f"{d.month}월 {d.day}일")
                    header_periods.append(periods_map[d.weekday()])

            wb = Workbook()
            ws = wb.active
            ws.title = f"{month}월"

            # 스타일 설정
            thin = Side(style='thin')
            border = Border(left=thin, right=thin, top=thin, bottom=thin)
            fill = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
            align = Alignment(horizontal='center', vertical='center', wrap_text=True)

            # [수정포인트] 제목 병합 - 인자 이름을 명시하여 TypeError 방지
            last_col = 4 + len(header_dates)
            ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_col)
            title_cell = ws.cell(1, 1, f"{year}학년도 {month}월 {school_name} {subject_name} 출석부")
            title_cell.font = Font(size=16, bold=True); title_cell.alignment = align

            # [수정포인트] 고정 헤더 병합 - 인자 이름을 명시하여 TypeError 방지
            headers = ['연번', '원적교', '학번', '이름']
            for i, h in enumerate(headers, 1):
                ws.merge_cells(start_row=2, start_column=i, end_row=3, end_column=i)
                c = ws.cell(2, i, h)
                c.font = Font(bold=True); c.border = border; c.fill = fill; c.alignment = align
                ws.column_dimensions[c.column_letter].width = 12

            # 가변 날짜/교시 헤더
            for i, (d_str, p_str) in enumerate(zip(header_dates, header_periods), 5):
                ws.cell(2, i, d_str).font = Font(size=9, bold=True)
                ws.cell(3, i, p_str).font = Font(size=8)
                for r in [2, 3]:
                    ws.cell(r, i).border = border; ws.cell(r, i).alignment = align
                    if r == 2: ws.cell(r, i).fill = fill
                ws.column_dimensions[ws.cell(2, i).column_letter].width = 9

            # 데이터 입력
            for r_idx, row in enumerate(df_final.values, 4):
                for c_idx, val in enumerate(row, 1):
                    c = ws.cell(r_idx, c_idx, val)
                    c.border = border; c.alignment = align
                for c_idx in range(5, last_col + 1):
                    ws.cell(r_idx, c_idx).border = border
                ws.row_dimensions[r_idx].height = 25

            fname = f"{school_name}_{subject_name}_{month}월.xlsx"
            out = BytesIO()
            wb.save(out)
            st.download_button(f"💾 {fname} 다운로드", out.getvalue(), fname)

else:
    st.warning("왼쪽에서 파일을 업로드하거나 저장된 설정을 선택하세요.")

# 설정 삭제 섹션
if config_names:
    st.divider()
    with st.expander("🗑️ 저장된 설정 삭제하기"):
        del_target = st.selectbox("삭제할 설정을 선택하세요", config_names)
        if st.button("선택한 설정 영구 삭제"):
            del all_configs[del_target]
            save_all_configs(all_configs)
            st.error(f"'{del_target}' 삭제 완료")
            st.rerun()