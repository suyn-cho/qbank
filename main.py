import streamlit as st
import pandas as pd
import gspread
from oauth2client.service_account import ServiceAccountCredentials
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseUpload
from docx import Document
from docx.shared import Pt
import io
import re
import time
import smtplib
import base64
import json  # json 모듈 추가됨
from datetime import datetime
from PIL import Image
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from streamlit_cropper import st_cropper

# --- 1. 기본 설정 및 디자인 적용 ---
st.set_page_config(page_title="엔젤투자 평가사 문제은행", page_icon="🦄", layout="wide")

st.markdown("""
    <style>
    .stApp {
        background: linear-gradient(135deg, #0E0C1B 0%, #1A1333 100%);
        color: #ffffff;
    }
    h1, h2, h3, p, div, label, span, li, td, th {
        color: #ffffff !important;
    }
    h1 {
        font-family: 'Helvetica', sans-serif;
        font-weight: 700;
        background: linear-gradient(to right, #a855f7, #6366f1);
        -webkit-background-clip: text;
        -webkit-text-fill-color: transparent;
        padding-bottom: 20px;
    }
    [data-testid="stSidebar"] [data-testid="stImage"] img {
        border-radius: 50%;
        object-fit: cover;
        width: 120px;
        height: 120px;
        border: 3px solid #7c3aed;
        box-shadow: 0 4px 15px rgba(124, 58, 237, 0.3);
    }
    [data-testid="stForm"] {
        background: rgba(255, 255, 255, 0.05);
        backdrop-filter: blur(15px);
        border-radius: 20px;
        padding: 30px;
        border: 1px solid rgba(255, 255, 255, 0.1);
        box-shadow: 0 8px 32px 0 rgba(31, 38, 135, 0.37);
    }
    .stTabs [data-baseweb="tab-list"] { gap: 10px; background-color: transparent; }
    .stTabs [data-baseweb="tab"] {
        background-color: rgba(255, 255, 255, 0.05);
        border-radius: 10px 10px 0 0;
        padding: 10px 20px; font-weight: bold; color: #ffffff;
        border: 1px solid rgba(255, 255, 255, 0.1); border-bottom: none;
    }
    .stTabs [aria-selected="true"] {
        background: linear-gradient(to right, #7c3aed, #4f46e5) !important;
        color: white !important; border: none;
    }
    .stTextInput > div > div > input,
    .stTextArea > div > div > textarea,
    .stSelectbox > div > div > div {
        background-color: rgba(255, 255, 255, 0.07);
        color: white; border: 1px solid rgba(255, 255, 255, 0.2); border-radius: 8px;
    }
    div.stButton > button {
        background: linear-gradient(to right, #8b5cf6, #6d28d9);
        color: white; border: none; padding: 12px 24px; font-size: 16px; font-weight: bold;
        border-radius: 12px; transition: 0.3s; box-shadow: 0 4px 15px rgba(124, 58, 237, 0.3);
    }
    div.stButton > button:hover {
        background: linear-gradient(to right, #7c3aed, #5b21b6);
        box-shadow: 0 6px 20px rgba(124, 58, 237, 0.5); transform: translateY(-2px);
    }
    section[data-testid="stSidebar"] {
        background-color: #131125; border-right: 1px solid rgba(255, 255, 255, 0.1);
    }
    [data-testid="stDataFrame"] {
        background-color: rgba(255, 255, 255, 0.05);
        border-radius: 10px; padding: 10px;
    }
    .stRadio label { color: white !important; }
    </style>
    """, unsafe_allow_html=True)


# --- [핵심 변경] 구글 인증 (로컬 파일 + 클라우드 시크릿 호환) ---
@st.cache_resource
def get_credentials():
    scope = ['https://spreadsheets.google.com/feeds', 'https://www.googleapis.com/auth/drive']

    # 1. 스트림릿 클라우드 시크릿에 'gcp_service_account'가 있는지 확인
    if "gcp_service_account" in st.secrets:
        return ServiceAccountCredentials.from_json_keyfile_dict(st.secrets["gcp_service_account"], scope)

    # 2. 없으면 로컬 파일(service_account.json) 찾기 (내 컴퓨터용)
    else:
        try:
            return ServiceAccountCredentials.from_json_keyfile_name('service_account.json', scope)
        except:
            st.error("인증 파일을 찾을 수 없습니다. (service_account.json 또는 Secrets 설정 필요)")
            return None


@st.cache_resource
def get_sheet_client():
    creds = get_credentials()
    return gspread.authorize(creds)


@st.cache_resource
def get_spreadsheet_connection():
    client = get_sheet_client()
    # secrets에 url이 있으면 쓰고, 없으면 로컬에서 찾음 (에러 방지용 안전 장치)
    if "google_sheet" in st.secrets and "url" in st.secrets["google_sheet"]:
        return client.open_by_url(st.secrets["google_sheet"]["url"])
    else:
        # 교수님이 직접 코드에 넣었던 URL이나 secrets.toml 사용
        # (편의상 배포시에는 secrets에 url도 넣는 것을 권장)
        # 일단 하드코딩된 로컬 테스트용 URL이 있다면 작동하도록 예외처리 필요하지만
        # 여기서는 st.secrets를 우선으로 하도록 유도
        try:
            return client.open_by_url(st.secrets["google_sheet"]["url"])
        except:
            st.error("구글 시트 URL을 찾을 수 없습니다. Secrets에 google_sheet.url을 설정해주세요.")
            return None


def get_sheet_object(sheet_name_or_index):
    sh = get_spreadsheet_connection()
    if isinstance(sheet_name_or_index, int):
        return sh.get_worksheet(sheet_name_or_index)
    else:
        return sh.worksheet(sheet_name_or_index)


@st.cache_data(ttl=600)
def load_data():
    sheet = get_sheet_object(0)
    df = pd.DataFrame(sheet.get_all_records())
    if '급수' in df.columns:
        df['급수'] = df['급수'].astype(str)
    return df


def load_user_data():
    sheet = get_sheet_object("users")
    return pd.DataFrame(sheet.get_all_records())


# --- 로그 함수 ---
def log_action(user_name, action_type, details):
    try:
        log_sheet = get_sheet_object("logs")
        timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        log_sheet.append_row([timestamp, user_name, action_type, details])
    except:
        pass


# --- 이미지 처리 ---
def process_image_to_base64(image_input):
    try:
        if isinstance(image_input, Image.Image):
            img = image_input
        else:
            img = Image.open(image_input)
        img = img.convert('RGB')
        img.thumbnail((150, 150))
        buffered = io.BytesIO()
        img.save(buffered, format="JPEG", quality=50)
        img_str = base64.b64encode(buffered.getvalue()).decode()
        if len(img_str) > 49000:
            st.error("이미지가 너무 복잡합니다.")
            return None
        return f"data:image/jpeg;base64,{img_str}"
    except:
        return None


# --- 메일 발송 ---
def send_approval_email(receiver_email, user_name):
    try:
        # Secrets에서 이메일 정보 가져오기
        sender_email = st.secrets["email"]["sender_address"]
        sender_password = st.secrets["email"]["sender_password"]

        smtp_server = "smtp.gmail.com"
        smtp_port = 587
        msg = MIMEMultipart()
        msg['From'] = sender_email
        msg['To'] = receiver_email
        msg['Subject'] = "[엔젤투자 평가사] 가입 승인"
        body = f"안녕하세요 {user_name}님, 가입이 승인되었습니다."
        msg.attach(MIMEText(body, 'plain'))
        server = smtplib.SMTP(smtp_server, smtp_port)
        server.starttls()
        server.login(sender_email, sender_password)
        server.send_message(msg)
        server.quit()
        return True
    except:
        return False


# --- 2. 로그인 로직 ---
if "user_info" not in st.session_state: st.session_state["user_info"] = None


def login_page():
    col1, col2, col3 = st.columns([1, 2, 1])
    with col2:
        st.markdown("<h1 style='text-align: center; border:none; font-size: 2.5em;'>🦄 엔젤투자 평가사 문제은행</h1>",
                    unsafe_allow_html=True)
        st.markdown("<p style='text-align: center; color: #b3b3b3; font-size: 1.0em;'>출제부터 관리까지, 공식 문제 관리 플랫폼</p>",
                    unsafe_allow_html=True)
        st.write(" ")

        with st.container(border=True):
            tab_login, tab_signup = st.tabs(["🔐 로그인", "📝 회원가입"])
            with tab_login:
                st.write(" ")
                login_id = st.text_input("아이디", key="login_id")
                login_pw = st.text_input("비밀번호", type="password", key="login_pw")
                if st.button("로그인", use_container_width=True):
                    try:
                        df_users = load_user_data()
                        user = df_users[df_users['아이디'] == login_id]
                        if len(user) == 0:
                            st.error("ID 없음")
                        elif str(user.iloc[0]['비밀번호']) != str(login_pw):
                            st.error("비번 불일치")
                        elif user.iloc[0]['상태'] != '승인':
                            st.warning("승인 대기 중")
                        else:
                            st.session_state["user_info"] = user.iloc[0].to_dict()
                            log_action(user.iloc[0]['이름'], "로그인", "접속")
                            st.rerun()
                    except Exception as e:
                        st.error(f"오류: {e}")

            with tab_signup:
                st.write(" ")
                with st.form("signup_form"):
                    new_id = st.text_input("아이디")
                    new_pw = st.text_input("비밀번호", type="password")
                    new_name = st.text_input("이름")
                    new_affil = st.text_input("소속")
                    new_phone = st.text_input("연락처")
                    new_email = st.text_input("이메일")
                    if st.form_submit_button("가입 신청", use_container_width=True):
                        try:
                            user_sheet = get_sheet_object("users")
                            df_users = load_user_data()
                            if new_id in df_users['아이디'].values:
                                st.error("중복 ID")
                            else:
                                user_sheet.append_row(
                                    [new_id, new_pw, new_name, new_affil, new_phone, new_email, "user", "대기", ""])
                                st.success("신청 완료")
                        except Exception as e:
                            st.error(f"오류: {e}")


if st.session_state["user_info"] is None:
    login_page()
    st.stop()

# --- 3. 메인 프로그램 ---
current_user = st.session_state["user_info"]
df = load_data()

# --- 사이드바 ---
with st.sidebar:
    profile_data = current_user.get('프로필', '')
    if profile_data:
        st.image(profile_data, width=120)
    else:
        st.image("https://cdn-icons-png.flaticon.com/512/4712/4712035.png", width=120)

    st.title(f"{current_user['이름']} 님")
    st.caption(f"{current_user['소속']}")

    with st.expander("⚙️ 프로필 설정"):
        mode = st.radio("변경 방식", ["사진 업로드 및 자르기", "캐릭터", "이니셜", "URL"])
        final_data = None
        if 'uploader_key' not in st.session_state: st.session_state['uploader_key'] = 0

        if mode == "사진 업로드 및 자르기":
            uploaded_file = st.file_uploader("이미지 선택", type=['png', 'jpg', 'jpeg'],
                                             key=f"uploader_{st.session_state['uploader_key']}")
            if uploaded_file:
                st.write("👇 **미리보기**")
                preview_ph = st.empty()

                img = Image.open(uploaded_file)
                img.thumbnail((200, 200))
                st.write("👇 **박스 내부를 잡고** 드래그")
                cropped_image = st_cropper(img, aspect_ratio=(1, 1), box_color='#7C3AED', realtime_update=True,
                                           key="cropper")

                with preview_ph:
                    st.image(cropped_image, width=120)

                if st.button("자른 이미지로 저장", use_container_width=True):
                    final_data = process_image_to_base64(cropped_image)
                    if not final_data:
                        st.error("이미지가 너무 큽니다.")
                    else:
                        st.session_state['uploader_key'] += 1

        elif mode == "캐릭터":
            avatars = {"👨‍🏫 A": "https://cdn-icons-png.flaticon.com/512/4140/4140048.png",
                       "👩‍🏫 B": "https://cdn-icons-png.flaticon.com/512/4140/4140047.png"}
            sel = st.selectbox("선택", list(avatars.keys()))
            st.image(avatars[sel], width=100)
            if st.button("저장"): final_data = avatars[sel]

        elif mode == "이니셜":
            nm = st.text_input("이니셜", value=current_user['이름'])
            if nm and st.button(
                "저장"): final_data = f"https://ui-avatars.com/api/?name={nm}&background=7C3AED&color=fff&size=200&rounded=true"

        elif mode == "URL":
            url = st.text_input("URL")
            if url and st.button("저장"): final_data = url

        if final_data:
            try:
                user_sheet = get_sheet_object("users")
                cell = user_sheet.find(str(current_user['아이디']))
                try:
                    col_idx = user_sheet.row_values(1).index("프로필") + 1
                except:
                    col_idx = 9
                user_sheet.update_cell(cell.row, col_idx, final_data)
                st.session_state["user_info"]["프로필"] = final_data
                log_action(current_user['이름'], "프로필 변경", "이미지 업데이트")
                st.success("✅ 저장되었습니다!")
                time.sleep(1)
                st.rerun()
            except Exception as e:
                st.error(f"저장 중 문제가 발생했습니다: {e}")

    st.divider()
    if st.button("로그아웃", use_container_width=True):
        st.session_state["user_info"] = None
        st.rerun()

# --- 메인 탭 ---
st.title("🦄 엔젤투자 평가사 문제은행")
st.write(" ")

admin_tabs = ["👥 사용자 관리"] if current_user['권한'] == 'admin' else []
tabs = st.tabs(["📄 시험지 생성", "➕ 문제 추가", "✏️ 문제 수정"] + admin_tabs)

# [탭 1] 시험지 생성
with tabs[0]:
    st.markdown("#### 📄 시험지 자동 생성")
    selected_level_label = st.radio("시험 급수 선택", ["1급", "2급"], horizontal=True)
    target_level = selected_level_label.replace("급", "")

    try:
        if '급수' in df.columns:
            level_df = df[df['급수'].str.contains(target_level, na=False)]
            subjects = level_df['과목'].unique() if not level_df.empty else []
        else:
            level_df = pd.DataFrame();
            subjects = []
            st.error("⚠️ 시트에 '급수' 열이 없습니다.")
    except:
        level_df = pd.DataFrame(); subjects = []

    with st.form("exam_form"):
        col1, col2 = st.columns(2)
        with col1:
            exam_name = st.text_input("시험 제목", value=f"2025년도 {selected_level_label} 자격시험")
        with col2:
            if len(subjects) > 0:
                selected_subjects = st.multiselect("출제 과목", subjects, default=subjects)
            else:
                selected_subjects = []; st.warning("⚠️ 출제 가능한 과목이 없습니다.")

        max_q = len(level_df)
        if max_q > 0:
            num_questions = st.number_input("출제 문항 수", value=min(20, max_q), min_value=1, max_value=max_q)
        else:
            st.warning("등록된 문제가 없습니다."); num_questions = 0
        generate_btn = st.form_submit_button("🚀 시험지 및 정답지 생성")

    if generate_btn:
        if num_questions == 0:
            st.error("출제할 문제가 없습니다.")
        elif len(selected_subjects) == 0:
            st.error("과목을 선택해주세요.")
        else:
            final_df = df[(df['급수'].str.contains(target_level, na=False)) & (df['과목'].isin(selected_subjects))].copy()
            if len(final_df) < num_questions:
                st.error(f"문제가 부족합니다. (가능: {len(final_df)}개)")
            else:
                exam_df = final_df.sample(frac=1).reset_index(drop=True).sort_values(by='출제횟수').head(num_questions)
                doc_exam = Document()
                doc_exam.add_heading(exam_name, 0)
                doc_ans = Document()
                doc_ans.add_heading(f"{exam_name} - 정답", 0)
                table = doc_ans.add_table(rows=1, cols=4)
                table.style = 'Table Grid'
                hdr = table.rows[0].cells
                hdr[0].text, hdr[1].text, hdr[2].text, hdr[3].text = '문항', '정답', '난이도', '해설'

                worksheet = get_sheet_object(0)
                for idx, (index, row) in enumerate(exam_df.iterrows()):
                    clean_q = re.sub(r'\[.*?\]|\(문제 ID:.*?\)', '', str(row['질문내용'])).strip()
                    doc_exam.add_paragraph(f"{idx + 1}. {clean_q}").bold = True
                    if str(row.get('보기_박스', '')).strip(): doc_exam.add_table(rows=1, cols=1).cell(0, 0).text = str(
                        row['보기_박스'])
                    for i in range(1, 6):
                        if str(row.get(f'보기{i}', '')).strip(): doc_exam.add_paragraph(
                            f"{chr(9311 + i)} {row[f'보기{i}']}")
                    doc_exam.add_paragraph("-" * 30)
                    rc = table.add_row().cells
                    rc[0].text, rc[1].text, rc[2].text, rc[3].text = str(idx + 1), str(row['정답']), str(row['난이도']), str(
                        row['해설'])
                    try:
                        c = worksheet.find(str(row['ID']))
                        cnt_col = worksheet.row_values(1).index("출제횟수") + 1
                        cur_val = worksheet.cell(c.row, cnt_col).value
                        worksheet.update_cell(c.row, cnt_col, int(cur_val or 0) + 1)
                    except:
                        pass

                load_data.clear()
                bio_exam, bio_ans = io.BytesIO(), io.BytesIO()
                doc_exam.save(bio_exam);
                doc_ans.save(bio_ans)
                st.session_state['generated_exam'] = bio_exam.getvalue()
                st.session_state['generated_ans'] = bio_ans.getvalue()
                st.session_state['exam_name_cached'] = exam_name
                log_action(current_user['이름'], "시험지 생성", f"{selected_level_label} / {exam_name}")
                st.success("✅ 생성 완료!")

    if 'generated_exam' in st.session_state:
        st.write("---")
        c1, c2 = st.columns(2)
        c1.download_button("📥 시험지", st.session_state['generated_exam'],
                           f"{st.session_state['exam_name_cached']}_시험지.docx")
        c2.download_button("📥 정답지", st.session_state['generated_ans'],
                           f"{st.session_state['exam_name_cached']}_정답지.docx")

# [탭 2] 문제 추가
with tabs[1]:
    st.markdown("#### ➕ 새로운 문제 등록")
    new_level_label = st.selectbox("급수", ["1급", "2급"])
    new_level_val = new_level_label.replace("급", "")
    c_top1, c_top2 = st.columns(2)
    all_subjects = df['과목'].unique() if '과목' in df.columns else []
    ns = c_top1.selectbox("과목", all_subjects)
    if not df.empty and '과목' in df.columns:
        chs = df[df['과목'] == ns]['챕터'].unique() if '챕터' in df.columns else []
    else:
        chs = []
    nc = c_top2.selectbox("챕터", chs) if len(chs) > 0 else c_top2.text_input("챕터 입력")

    with st.form("add_form"):
        c1, c2 = st.columns([1, 3])
        nd, nq = c1.selectbox("난이도", ["상", "중", "하"]), c2.text_area("질문")
        nb = st.text_area("보기 박스")
        rc1, rc2 = st.columns(2)
        o1, o2, o3, o4, o5 = rc1.text_input("1"), rc2.text_input("2"), rc1.text_input("3"), rc2.text_input(
            "4"), rc1.text_input("5")
        na, ne = st.columns([1, 2])[0].selectbox("정답", [1, 2, 3, 4, 5]), st.columns([1, 2])[1].text_area("해설")

        if st.form_submit_button("저장"):
            try:
                worksheet = get_sheet_object(0)
                if not df.empty:
                    nid = int(df['ID'].max()) + 1
                else:
                    nid = 1
                worksheet.append_row(
                    [nid, new_level_val, ns, nc, nd, "객관식", nq, nb, o1, o2, o3, o4, o5, int(na), ne, 0])
                load_data.clear()
                log_action(current_user['이름'], "문제 추가", f"{new_level_label} ID: {nid}")
                st.success(f"🎉 저장 완료! (ID: {nid})")
                time.sleep(1.5)
                st.rerun()
            except Exception as e:
                st.error(f"저장 실패: {e}")

# [탭 3] 문제 수정
with tabs[2]:
    st.markdown("#### ✏️ 기존 문제 수정")
    stx = st.text_input("검색어")
    if st.button("검색"):
        found = df[df['질문내용'].str.contains(stx, na=False)] if stx else pd.DataFrame()
        if not found.empty:
            st.session_state['found_df'] = found
        else:
            st.warning("결과 없음")

    if 'found_df' in st.session_state:
        tid = st.selectbox("ID 선택", st.session_state['found_df']['ID'].values)
        tg = df[df['ID'] == tid].iloc[0]
        with st.form("edit_form"):
            curr_level_raw = str(tg.get('급수', '1'))
            idx = 0 if '1' in curr_level_raw else 1
            e_level_label = st.selectbox("급수", ["1급", "2급"], index=idx)
            e_level_val = e_level_label.replace("급", "")
            eq, ebox = st.text_area("질문", tg['질문내용']), st.text_area("박스", str(tg['보기_박스']))
            c1, c2 = st.columns(2)
            eo1, eo2 = c1.text_input("1", tg['보기1']), c2.text_input("2", tg['보기2'])
            eo3, eo4 = c1.text_input("3", tg['보기3']), c2.text_input("4", tg['보기4'])
            eo5 = st.text_input("5", tg.get('보기5', ''))
            ea, ee = st.number_input("정답", 1, 5, int(tg['정답'])), st.text_area("해설", tg['해설'])

            if st.form_submit_button("수정"):
                worksheet = get_sheet_object(0)
                r = worksheet.find(str(tid)).row
                worksheet.update_cell(r, 2, e_level_val)
                cell_list = worksheet.range(f"G{r}:O{r}")
                values = [eq, ebox, eo1, eo2, eo3, eo4, eo5, ea, ee]
                for i, cell in enumerate(cell_list): cell.value = values[i]
                worksheet.update_cells(cell_list)
                load_data.clear()
                log_action(current_user['이름'], "문제 수정", f"ID: {tid}")
                st.success("✅ 수정 완료!")
                time.sleep(1.5)
                st.rerun()

# [탭 4] 관리자
if current_user['권한'] == 'admin' and len(tabs) > 3:
    with tabs[3]:
        st.markdown("#### 👥 승인 대기")
        us = get_sheet_object("users")
        pdf = load_user_data()
        pend = pdf[pdf['상태'] == '대기']
        if pend.empty:
            st.info("없음")
        else:
            for i, row in pend.iterrows():
                with st.expander(f"{row['이름']} ({row['아이디']})"):
                    if st.button("승인", key=f"app_{row['아이디']}"):
                        us.update_cell(us.find(str(row['아이디'])).row, 8, "승인")
                        load_user_data.clear()
                        send_approval_email(row['이메일'], row['이름'])
                        log_action(current_user['이름'], "회원 승인", f"{row['이름']}")
                        st.rerun()
                    if st.button("거절", key=f"rej_{row['아이디']}"):
                        us.delete_rows(us.find(str(row['아이디'])).row)
                        log_action(current_user['이름'], "회원 거절", f"{row['이름']}")
                        st.rerun()