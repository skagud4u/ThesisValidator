import streamlit as st
import pandas as pd
import os
import io
import importlib
from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseDownload
import 논문체제_검수
importlib.reload(논문체제_검수)
from 논문체제_검수 import ThesisValidator, SUPPORTED_EXTENSIONS  # 기존에 만든 검수 엔진을 임포트

import re

SCOPES = ["https://www.googleapis.com/auth/drive.readonly"]
DEFAULT_FOLDER_ID = "1-2Pqe53P3xMebf__ZcdhRz3FBY4pG6An"


def _extract_folder_id(raw_value: str) -> str:
    """폴더 ID 또는 Google Drive 폴더 URL에서 폴더 ID를 추출한다."""
    text = raw_value.strip()
    match = re.search(r"/folders/([a-zA-Z0-9_-]+)", text)
    return match.group(1) if match else text


def _get_drive_service(interactive: bool = True):
    """Google Drive API 서비스 객체를 반환한다."""
    creds = None
    if os.path.exists("token.json"):
        creds = Credentials.from_authorized_user_file("token.json", SCOPES)

    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            creds.refresh(Request())
        elif interactive:
            if not os.path.exists("credentials.json"):
                raise FileNotFoundError("credentials.json 파일이 프로그램과 같은 경로에 없습니다.")
            flow = InstalledAppFlow.from_client_secrets_file("credentials.json", SCOPES)
            creds = flow.run_local_server(port=0)
        else:
            return None
        with open("token.json", "w", encoding="utf-8") as token_file:
            token_file.write(creds.to_json())

    return build("drive", "v3", credentials=creds)


def get_drive_folder_path(drive_folder_id: str) -> str:
    """Google Drive 폴더 ID의 전체 경로명(예: 내 드라이브 > 학위논문체제 > Sample)을 조회한다."""
    try:
        service = _get_drive_service(interactive=False)
        if service is None:
            if drive_folder_id == DEFAULT_FOLDER_ID:
                return "내 드라이브 > 학위논문체제 > Sample"
            return "경로 확인 대기 (파일 불러오기 시 자동 조회)"

        names = []
        cur_id = drive_folder_id.strip()
        visited = set()
        while cur_id and cur_id not in visited:
            visited.add(cur_id)
            meta = service.files().get(
                fileId=cur_id,
                fields="id, name, parents",
                supportsAllDrives=True,
            ).execute()
            name = meta.get("name", "")
            if name == "My Drive":
                name = "내 드라이브"
            names.append(name)
            parents = meta.get("parents") or []
            cur_id = parents[0] if parents else None

        names.reverse()
        return " > ".join(names) if names else "알 수 없는 폴더"
    except Exception:
        if drive_folder_id == DEFAULT_FOLDER_ID:
            return "내 드라이브 > 학위논문체제 > Sample"
        return "폴더 경로 조회 실패 (폴더 ID 또는 권한을 확인하세요)"


def download_pdfs_from_drive(drive_folder_id: str, target_dir: str = "./Sample") -> tuple[list[str], list[str]]:
    """지정된 Google Drive 폴더의 논문 파일(PDF/Word/한글)을 로컬 폴더로 다운로드한다."""
    service = _get_drive_service(interactive=True)
    os.makedirs(target_dir, exist_ok=True)

    query = f"'{drive_folder_id.strip()}' in parents and mimeType != 'application/vnd.google-apps.folder' and trashed=false"
    target_files = []
    page_token = None
    while True:
        resp = service.files().list(
            q=query,
            fields="nextPageToken, files(id, name, size)",
            pageToken=page_token,
            supportsAllDrives=True,
            includeItemsFromAllDrives=True,
        ).execute()
        for item in resp.get("files", []):
            if item.get("name", "").lower().endswith(SUPPORTED_EXTENSIONS):
                target_files.append(item)
        page_token = resp.get("nextPageToken")
        if not page_token:
            break

    # 드라이브에 더 이상 없는 기존 로컬 파일만 정리
    drive_names = {os.path.basename(item["name"]) for item in target_files}
    locked_files = []
    for old_name in os.listdir(target_dir):
        if old_name.lower().endswith(SUPPORTED_EXTENSIONS) and old_name not in drive_names:
            try:
                os.remove(os.path.join(target_dir, old_name))
            except PermissionError:
                locked_files.append(old_name)

    downloaded = []
    for item in target_files:
        safe_name = os.path.basename(item["name"])
        dest_path = os.path.join(target_dir, safe_name)
        remote_size = int(item["size"]) if item.get("size") is not None else None
        if remote_size is not None and os.path.exists(dest_path) and os.path.getsize(dest_path) == remote_size:
            downloaded.append(safe_name)
            continue

        request = service.files().get_media(fileId=item["id"], supportsAllDrives=True)
        try:
            with io.FileIO(dest_path, "wb") as fh:
                downloader = MediaIoBaseDownload(fh, request)
                done = False
                while not done:
                    _, done = downloader.next_chunk()
            downloaded.append(safe_name)
        except PermissionError:
            if safe_name not in locked_files:
                locked_files.append(safe_name)

    return downloaded, locked_files

st.set_page_config(page_title="HYCU 대학원 학위논문 자동 검수 시스템", layout="wide")

# 타이틀 및 아코디언 가이드
st.title("🎓 HYCU 대학원 학위논문 자동 검수 시스템")
st.caption("구글 드라이브 Sample 폴더의 학위청구논문 체제 및 서식을 자동으로 검수합니다.")

with st.expander("ℹ️ 2026-2학기 주요 검수 기준 안내"):
    st.markdown("""
    - **인준서 개정 서식**: 심사위원 날인란 최하단(마지막 행)에 반드시 **'지도교수'** 서명란이 위치해야 함.
    - **페이지 번호 체계**: 국문초록~목차는 **로마자 소문자(i, ii...)**, 본문 시작부터는 **아라비아 숫자(1, 2...)**.
    - **구성 순서**: 표지 ➔ 속표지 ➔ 인준서 ➔ 국문초록 ➔ 목차 ➔ 본문 ➔ 참고문헌 ➔ 영문초록 順.
    """)

# 사이드바 설정 영역
with st.sidebar:
    st.header("⚙️ 검수 설정")
    graduate_type = st.radio("대학원 구분", ["일반(전문)대학원", "특수대학원"])

    if "drive_folder_id" not in st.session_state:
        st.session_state.drive_folder_id = DEFAULT_FOLDER_ID
    if "drive_folder_path_cache" not in st.session_state:
        st.session_state.drive_folder_path_cache = {}

    folder_id = st.session_state.drive_folder_id
    if folder_id not in st.session_state.drive_folder_path_cache:
        st.session_state.drive_folder_path_cache[folder_id] = get_drive_folder_path(folder_id)

    st.markdown("**구글 드라이브 폴더**")
    st.success(f"📁 {st.session_state.drive_folder_path_cache[folder_id]}")

    with st.expander("✏️ 폴더 ID 변경", expanded=False):
        new_folder_input = st.text_input(
            "구글 드라이브 폴더 ID (또는 폴더 URL)",
            value=folder_id,
        )
        if st.button("폴더 변경 적용", use_container_width=True):
            parsed_id = _extract_folder_id(new_folder_input)
            if parsed_id:
                st.session_state.drive_folder_id = parsed_id
                st.session_state.drive_folder_path_cache.pop(parsed_id, None)
                st.rerun()

    if os.path.exists("token.json"):
        st.caption("🟢 구글 드라이브 연결됨 (인증 완료)")
    elif os.path.exists("credentials.json"):
        st.caption("🟡 구글 드라이브 인증 대기 (불러오기 시 로그인)")
    else:
        st.caption("🔴 구글 API 인증 필요 (credentials.json 없음)")

# 탭 메뉴 구성
tab1, tab2 = st.tabs(["📊 논문 검수 진행", "📂 샘플 파일 업로드 및 직접검수"])

with tab1:
    col1, col2 = st.columns(2)
    with col1:
        if st.button("🔄 구글 드라이브에서 파일 불러오기", use_container_width=True):
            with st.spinner("구글 드라이브에서 대기 중인 논문 파일을 탐색 및 다운로드하는 중..."):
                try:
                    downloaded_files, locked_files = download_pdfs_from_drive(folder_id, target_dir="./Sample")
                    if downloaded_files:
                        st.success(f"구글 드라이브에서 총 {len(downloaded_files)}개의 학위청구논문(PDF/Word/한글) 파일을 'Sample' 폴더에 다운로드 완료했습니다.")
                    elif not locked_files:
                        st.warning("해당 구글 드라이브 폴더에서 논문 파일(PDF/Word/한글)을 찾지 못했습니다.")
                    if locked_files:
                        st.warning(f"다음 파일은 다른 프로그램(뷰어 등)에서 열려 있어 건너뛰었습니다: {', '.join(locked_files)}")
                except Exception as e:
                    st.error(f"구글 드라이브 연동 오류: {e}")
                
    with col2:
        run_btn = st.button("🔍 학위논문 일괄 서식 검수 시작", type="primary", use_container_width=True)

    if run_btn:
        st.subheader("📋 실시간 검수 수행 현황")
        progress_bar = st.progress(0)
        
        # 실제 검수 엔진 구동
        validator = ThesisValidator(target_dir="./Sample")
        # 내부 로직 수정으로 실시간 진행상황 표출 가능
        files = [f for f in os.listdir("./Sample") if f.lower().endswith(SUPPORTED_EXTENSIONS)]
        
        results = []
        for i, f in enumerate(files):
            full_path = os.path.join("./Sample", f)
            res = validator.check_thesis(full_path)
            results.append(res)
            progress_bar.progress((i + 1) / len(files))
        
        df_results = pd.DataFrame(results)
        
        # 결과를 화면에 미려하게 보여주기
        st.subheader("✨ 일괄 검수 요약 통계")
        total_cnt = len(df_results)
        pass_cnt = len(df_results[df_results['검수결과'] == '통과'])
        fail_cnt = total_cnt - pass_cnt
        
        m1, m2, m3 = st.columns(3)
        m1.metric("총 검수 대상", f"{total_cnt}건")
        m2.metric("통과 (서식 일치)", f"{pass_cnt}건", delta_color="normal")
        m3.metric("반려 (체제 보완 조치 필요)", f"{fail_cnt}건", delta="-반려")

        # 결과 데이터프레임 스타일링 (통과는 초록색, 반려/경고는 빨간색 계열)
        def style_results(val):
            if val == "통과":
                return "background-color: #E2EFDA; color: black;"
            elif val == "반려":
                return "background-color: #FCE4D6; color: black;"
            return ""

        st.dataframe(df_results.style.applymap(style_results, subset=['검수결과']), use_container_width=True)
        
        # 엑셀 다운로드 버튼 배치
        st.subheader("📥 최종 검수 리포트 출력")
        validator.run_batch_and_export() # 엑셀 파일 생성
        with open("검수결과_리포트.xlsx", "rb") as f:
            st.download_button(
                label="🟢 검수결과 리포트 Excel 다운로드",
                data=f,
                file_name="학위논문_검수결과_최종_리포트.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

with tab2:
    st.subheader("📤 개별 파일 수동 즉시 검수")
    uploaded_file = st.file_uploader("검수할 개별 논문 파일(PDF, Word, 한글)을 드래그 앤 드롭 하세요.", type=["pdf", "doc", "docx", "hwp", "hwpx"])
    if uploaded_file is not None:
        # 업로드된 임시 파일 저장 후 즉시 검증
        temp_path = f"./temp_{uploaded_file.name}"
        with open(temp_path, "wb") as f:
            f.write(uploaded_file.getbuffer())
        
        validator = ThesisValidator()
        res = validator.check_thesis(temp_path)
        
        if res["검수결과"] == "통과":
            st.success("🎉 서식이 체제 규격과 완벽하게 일치합니다!")
        else:
            st.error("🚨 보완 조치가 필요한 반려 항목이 감지되었습니다.")
            st.code(res["학생_안내문구"], language="text") # 바로 복사해서 보낼 수 있는 문자 양식 제공
            
        os.remove(temp_path) # 검수 후 임시 파일 즉시 파괴
