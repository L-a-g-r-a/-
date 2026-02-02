import streamlit as st
import pandas as pd
from datetime import datetime
import calendar
from io import BytesIO
from openpyxl import Workbook
from openpyxl.styles import Font, Border, Side, Alignment, PatternFill
import pickle
import os

# --- 1. 데이터 저장/불러오기 로직 ---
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
st.set_page_config(page_title="출석부", layout="wide")
st.title("📂 2026학년도 출석부")

all_configs = load_all_configs()

# 사이드바: 설정 관리
with st.sidebar:
    st.header("📂 저장된 설정 목록")
    config_names = list(all_configs.keys())
    selected_configs = st.multiselect("파일 하나로 합칠 수업들을 선택하세요", config_names)
    
    st.divider()
    st.header("✨ 새 수업 설정 추가")
    new_config_name = st.text_input("설정 이름 (예: 물리학 A반)", placeholder="기존 이름과 중복되면 덮어씁니다.")
    
    uploaded_file = st.file_uploader("학생 명단 엑셀 업로드", type=['xlsx'])
    teacher_input = st.text_input("담당 교사 성함", value="정현경")
    school_input = st.text_input("학교명 (명단에 없을 때 사용)", value="금남고")
    subject_input = st.text_input("과목명", value="물리학")
    
    if st.button("💾 현재 설정 저장"):
        if uploaded_file and new_config_name:
            df_new = pd.read_excel(uploaded_file)
            all_configs[new_config_name] = {
                'df': df_new,
                'teacher': teacher_input,
                'school': school_input,
                'subject': subject_input,
                'days': [0, 1, 3, 4],
                'periods': {0:"2교시", 1:"2교시", 3:"2교시", 4:"2교시"}
            }
            save_all_configs(all_configs)
            st.success(f"'{new_config_name}' 저장 완료!")
            st.rerun()
        else:
            st.error("이름과 파일을 모두 입력해주세요.")

# 메인 화면
if selected_configs:
    st.subheader("📅 날짜 및 상세 교시 설정")
    
    col1, col2 = st.columns(2)
    year = col1.number_input("학년도", value=2026) 
    month = col2.number_input("월", min_value=1, max_value=12, value=datetime.now().month)

    exclude_input = st.text_input("제외할 날짜 (예: 5/5, 5/15)")
    
    exclude_list = []
    if exclude_input:
        raw_dates = [d.strip() for d in exclude_input.split(',')]
        for rd in raw_dates:
            try:
                if '/' in rd:
                    m, d = map(int, rd.split('/'))
                    exclude_list.append(datetime(year, m, d).strftime('%Y-%m-%d'))
                elif '-' in rd:
                    exclude_list.append(pd.to_datetime(rd).strftime('%Y-%m-%d'))
            except:
                pass

    final_settings = {}
    for name in selected_configs:
        conf_teacher = all_configs[name].get('teacher', '교사')
        with st.expander(f"📍 {name} (담당: {conf_teacher}) 세부 설정", expanded=True):
            conf = all_configs[name]
            c1, c2 = st.columns([2, 3])
            
            t_days = c1.multiselect(f"{name} 수업 요일", [0,1,2,3,4,5,6], 
                                    format_func=lambda x: ["월","화","수","목","금","토","일"][x],
                                    default=conf.get('days'), key=f"days_{name}")
            
            p_map = {}
            if t_days:
                p_cols = c2.columns(len(t_days))
                for i, d in enumerate(sorted(t_days)):
                    day_nm = ["월","화","수","목","금","토","일"][d]
                    prev_p = str(conf.get('periods', {}).get(d, "2")).replace("교시", "")
                    p_val = p_cols[i].text_input(f"{day_nm}", value=prev_p, key=f"p_{name}_{d}")
                    p_map[d] = f"{p_val}교시"
            
            final_settings[name] = {'days': t_days, 'periods': p_map}

    if st.button("🚀출석부 엑셀 생성"):
        wb = Workbook()
        
        for name in selected_configs:
            conf = all_configs[name]
            setting = final_settings[name]
            t_real_name = conf.get('teacher', teacher_input)
            
            df = conf['df'].copy()
            if '원적교' not in df.columns:
                df['원적교'] = conf['school']
            if '연번' not in df.columns:
                df['연번'] = range(1, len(df) + 1)
            
            df_final = df[['연번', '원적교', '학번', '이름']].dropna(subset=['이름'])
            
            start_date = datetime(year, month, 1)
            last_day = calendar.monthrange(year, month)[1]
            all_dates = pd.date_range(start=start_date, periods=last_day)
            
            h_dates, h_periods = [], []
            for d in all_dates:
                iso_date = d.strftime('%Y-%m-%d')
                if d.weekday() in setting['days'] and iso_date not in exclude_list:
                    h_dates.append(f"{d.month}/{d.day}")
                    h_periods.append(setting['periods'].get(d.weekday()))

            ws = wb.create_sheet(title=name)
            
            # 스타일 설정
            thin = Side(style='thin')
            border = Border(left=thin, right=thin, top=thin, bottom=thin)
            fill = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
            align_center = Alignment(horizontal='center', vertical='center', wrap_text=True)
            align_right = Alignment(horizontal='right', vertical='center')

            last_col = 4 + len(h_dates)

            # [1행] 메인 제목
            ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_col)
            main_title = f"{year}학년도 {month}월 {conf['school']} {conf['subject']} 출석부"
            ws.cell(1, 1, main_title).font = Font(size=14, bold=True)
            ws.cell(1, 1).alignment = align_center

            # [2행] 교사 이름 (제목 바로 밑줄, 오른쪽 정렬)
            ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=last_col)
            teacher_line = f"담당교사: {t_real_name}  "
            ws.cell(2, 1, teacher_line).font = Font(size=11, bold=True)
            ws.cell(2, 1).alignment = align_right

            # [3~4행] 헤더 (연번, 원적교 등) - 기존보다 한 줄씩 밀림
            for i, h in enumerate(['연번', '원적교', '학번', '이름'], 1):
                ws.merge_cells(start_row=3, start_column=i, end_row=4, end_column=i)
                c = ws.cell(3, i, h)
                c.font = Font(bold=True); c.border = border; c.fill = fill; c.alignment = align_center
                ws.column_dimensions[c.column_letter].width = 10

            # 날짜/교시 헤더
            for i, (d_s, p_s) in enumerate(zip(h_dates, h_periods), 5):
                ws.cell(3, i, d_s).font = Font(size=9, bold=True)
                ws.cell(4, i, p_s).font = Font(size=8)
                for r in [3, 4]:
                    c = ws.cell(r, i)
                    c.border = border; c.alignment = align_center
                    if r == 3: c.fill = fill
                ws.column_dimensions[ws.cell(3, i).column_letter].width = 7

            # 데이터 입력 (5행부터 시작)
            for r_idx, row in enumerate(df_final.values, 5):
                for c_idx, val in enumerate(row, 1):
                    c = ws.cell(r_idx, c_idx, val)
                    c.border = border; c.alignment = align_center
                for c_idx in range(5, last_col + 1):
                    ws.cell(r_idx, c_idx).border = border
                ws.row_dimensions[r_idx].height = 20

        if "Sheet" in wb.sheetnames:
            del wb["Sheet"]
        
        out = BytesIO()
        wb.save(out)
        
        main_teacher = all_configs[selected_configs[0]].get('teacher', teacher_input)
        f_name = f"{year}학년도 {month}월 {main_teacher}.xlsx"
        
        st.divider()
        st.balloons()
        st.download_button("💾 출석부 다운로드", out.getvalue(), f_name)

# 삭제 기능
if config_names:
    st.divider()
    with st.expander("🗑️ 저장된 설정 삭제"):
        del_target = st.selectbox("삭제할 설정을 선택하세요", config_names)
        if st.button("설정 삭제"):
            del all_configs[del_target]
            save_all_configs(all_configs)
            st.error(f"'{del_target}' 삭제 완료")
            st.rerun()
