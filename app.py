import csv
import io
import json
import os
import pathlib
import re
import shutil
import time
from datetime import datetime
from typing import Any, Optional, TypedDict

import docx
import gspread
import numpy as np
import pandas as pd
import PyPDF2
import requests
import streamlit as st
from dotenv import load_dotenv
from google_auth_oauthlib.flow import InstalledAppFlow
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseDownload
from langchain_core.output_parsers import StrOutputParser
from langchain_core.prompts import ChatPromptTemplate
from langchain_google_genai import ChatGoogleGenerativeAI
from langchain_google_genai.chat_models import ChatGoogleGenerativeAIError
from langgraph.graph import END, StateGraph
from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter

load_dotenv()
GOOGLE_API_KEY = os.getenv("GOOGLE_API_KEY", "")
MODEL_PROVIDER = os.getenv("MODEL_PROVIDER", "ollama").strip().lower()
GEMINI_MODEL = os.getenv("GEMINI_MODEL", "gemini-2.0-flash-lite").strip()
OLLAMA_MODEL = os.getenv("OLLAMA_MODEL", "llama3.1:8b").strip()
OLLAMA_BASE_URL = os.getenv("OLLAMA_BASE_URL", "http://localhost:11434").strip()
CLIENT_SECRET_CANDIDATES = (
    "client_secrets.json",
    "client_secret_drive.json",
)
MAX_JOB_DESCRIPTION_CHARS = 2500
MAX_RESUME_CHARS = 12000
MAX_PRIORITY_RESUME_LINES = 120

SCOPES = ["https://www.googleapis.com/auth/drive",
    "https://www.googleapis.com/auth/spreadsheets"]


def find_client_secrets_file() -> Optional[str]:
    for candidate in CLIENT_SECRET_CANDIDATES:
        if os.path.exists(candidate):
            return candidate

    for filename in os.listdir("."):
        if filename.startswith("client_secret") and filename.endswith(".json"):
            return filename
    return None


def extract_google_id(url: str, resource: str) -> Optional[str]:
    patterns = {
        "folder": [r"folders/([a-zA-Z0-9_-]+)"],
        "file": [r"file/d/([a-zA-Z0-9_-]+)", r"[?&]id=([a-zA-Z0-9_-]+)"],
        "spreadsheet": [r"spreadsheets/d/([a-zA-Z0-9_-]+)"],
    }
    for pattern in patterns.get(resource, []):
        match = re.search(pattern, url)
        if match:
            return match.group(1)
    return None


def extract_drive_folder_id(url: str) -> Optional[str]:
    return extract_google_id(url, "folder")


def extract_drive_file_id(url: str) -> Optional[str]:
    return extract_google_id(url, "file")


def extract_spreadsheet_id(url: str) -> Optional[str]:
    return extract_google_id(url, "spreadsheet")


def download_drive_file(service, file_id: str, filename: str, download_dir: str) -> Optional[str]:
    if not filename.lower().endswith((".pdf", ".docx")):
        return None

    request = service.files().get_media(fileId=file_id)
    fh = io.BytesIO()
    downloader = MediaIoBaseDownload(fh, request)
    done = False
    while not done:
        _, done = downloader.next_chunk()

    fh.seek(0)
    local_path = os.path.join(download_dir, filename)
    with open(local_path, "wb") as f:
        f.write(fh.read())
    return local_path

def get_google_creds():
    if "google_creds" not in st.session_state:
        client_secrets_file = find_client_secrets_file()
        if not client_secrets_file:
            raise FileNotFoundError(
                "Missing Google OAuth client secrets JSON. Add client_secrets.json or client_secret_drive.json."
            )
        flow = InstalledAppFlow.from_client_secrets_file(client_secrets_file, SCOPES)
        creds = flow.run_local_server(port=0)
        st.session_state["google_creds"] = creds
    return st.session_state["google_creds"]

def get_drive_service():
    creds = get_google_creds()
    return build("drive", "v3", credentials=creds)

def get_sheets_client():
    creds = get_google_creds()
    return gspread.authorize(creds)

def upload_excel_to_google_sheet(filename: str, upload_target: str, sheet_name: str, client, drive_service):
    """
    Upload Excel file to Google Sheets.
    Supports both Google Drive folder links and Google Sheets links.
    """
    try:
        # Load Excel file
        df = pd.read_excel(filename)
        df = df.replace([np.inf, -np.inf], "")
        df = df.fillna("")

        # Check if upload_target is a spreadsheet link
        spreadsheet_id = extract_spreadsheet_id(upload_target)
        
        if spreadsheet_id:
            # Open existing Google Sheet
            spreadsheet = client.open_by_key(spreadsheet_id)
        else:
            # Check if it's a folder link
            folder_id = extract_folder_id(upload_target)
            if not folder_id:
                st.error("❌ Invalid link. Please provide a Google Drive folder link or Google Sheets link.")
                return None

            # Create new spreadsheet in the folder
            spreadsheet = get_or_create_resume_results_spreadsheet(
                client, drive_service, folder_id, sheet_title="Resume Results"
            )

        # Get or create worksheet
        sheet_name_input = sheet_name.strip().capitalize() if sheet_name.strip() else "Results"
        
        try:
            worksheet = spreadsheet.worksheet(sheet_name_input)
            existing = worksheet.get_all_values()
            is_sheet_empty = not existing or all(all(cell.strip() == "" for cell in row) for row in existing)
            start_row = 1 if is_sheet_empty else len(existing) + 1
        except gspread.exceptions.WorksheetNotFound:
            worksheet = spreadsheet.add_worksheet(title=sheet_name_input, rows="1000", cols=str(len(df.columns)))
            start_row = 1

        headers = df.columns.tolist()

        # Write data to Google Sheet
        if start_row == 1:
            # New sheet - write headers and data
            worksheet.update([headers] + df.values.tolist())
            data_start = 2
        else:
            # Existing sheet - append data
            worksheet.update(range_name=f"A{start_row}", values=df.values.tolist())
            data_start = start_row

        # Add formulas for Total Score column if it exists
        try:
            col_analytical = headers.index("Analytical") + 1
            col_communication = headers.index("Communication") + 1
            col_resume_questions = headers.index("Resume questions score") + 1
            col_python = headers.index("Python") + 1
            col_mldllm = headers.index("ML/DL/LLM") + 1
            total_col = headers.index("Total Score") + 1

            num_rows = len(df)
            for i in range(data_start, data_start + num_rows):
                formula = f"=SUM({col_num_to_letter(col_analytical)}{i}:{col_num_to_letter(col_mldllm)}{i})"
                worksheet.update_cell(i, total_col, formula)
        except ValueError:
            # Scoring columns don't exist yet - that's okay
            pass

        return spreadsheet

    except Exception as e:
        st.error(f"❌ Upload error: {e}")
        return None


# --- Helper Functions ---

def clean_text(text: str) -> str:
    return text.encode("utf-8", "replace").decode("utf-8", "ignore")


def compact_text(text: str) -> str:
    text = clean_text(text)
    text = text.replace("\x00", " ")
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()


def trim_text(text: str, max_chars: int) -> str:
    text = compact_text(text)
    if len(text) <= max_chars:
        return text
    return text[:max_chars].rsplit(" ", 1)[0].strip()


def prepare_job_description(text: str) -> str:
    return trim_text(text, MAX_JOB_DESCRIPTION_CHARS)


def prepare_resume_content(text: str) -> str:
    lines = [line.strip() for line in compact_text(text).splitlines() if line.strip()]
    deduped_lines = []
    seen = set()
    for line in lines:
        normalized = line.lower()
        if normalized in seen:
            continue
        seen.add(normalized)
        deduped_lines.append(line)

    priority_pattern = re.compile(
        r"(github|linkedin|email|phone|skill|project|experience|education|python|ml|machine learning|"
        r"deep learning|llm|nlp|tensorflow|pytorch|sql|data|analytics)",
        re.IGNORECASE,
    )
    priority_lines = [line for line in deduped_lines if priority_pattern.search(line)]
    remaining_lines = [line for line in deduped_lines if line not in priority_lines]
    selected_lines = priority_lines[:MAX_PRIORITY_RESUME_LINES] + remaining_lines

    result_lines = []
    total_chars = 0
    for line in selected_lines:
        line_len = len(line) + 1
        if total_chars + line_len > MAX_RESUME_CHARS:
            break
        result_lines.append(line)
        total_chars += line_len

    return "\n".join(result_lines)

def col_num_to_letter(n):
    string = ""
    while n > 0:
        n, remainder = divmod(n - 1, 26)
        string = chr(65 + remainder) + string
    return string

def extract_text_from_pdf_file(pdf_file) -> str:
    reader = PyPDF2.PdfReader(pdf_file)
    return "\n".join(page.extract_text() or "" for page in reader.pages)

def extract_text_from_docx_file(docx_file) -> str:
    doc = docx.Document(docx_file)
    return "\n".join([para.text for para in doc.paragraphs])

def get_or_create_resume_results_spreadsheet(client, drive_service, folder_id, sheet_title="Resume Results"):
    query = f"name = '{sheet_title}' and mimeType = 'application/vnd.google-apps.spreadsheet' and '{folder_id}' in parents"
    res = drive_service.files().list(q=query, fields="files(id, name, parents)").execute()
    files = res.get('files', [])
    if files:
        spreadsheet = client.open_by_key(files[0]['id'])
    else:
        spreadsheet = client.create(sheet_title)
        drive_service.files().update(
            fileId=spreadsheet.id,
            addParents=folder_id,
            removeParents="root",
            fields='id, parents').execute()
        
    spreadsheet.share(None, perm_type='anyone', role='writer')
    return spreadsheet

def list_and_download_drive_resumes(folder_url: str, download_dir: str):
    service = get_drive_service()
    folder_id = extract_drive_folder_id(folder_url)
    if folder_id:
        query = f"'{folder_id}' in parents and mimeType != 'application/vnd.google-apps.folder'"
        results = service.files().list(q=query, fields="files(id, name)").execute()
        files = results.get("files", [])

        downloaded_files = []
        for file in files:
            local_path = download_drive_file(service, file["id"], file["name"], download_dir)
            if local_path:
                downloaded_files.append(local_path)
        return downloaded_files

    file_id = extract_drive_file_id(folder_url)
    if file_id:
        metadata = service.files().get(fileId=file_id, fields="id, name").execute()
        local_path = download_drive_file(service, metadata["id"], metadata["name"], download_dir)
        if not local_path:
            raise ValueError("The provided Google Drive file is not a PDF or DOCX resume.")
        return [local_path]

    raise ValueError("Invalid Google Drive link. Please provide a folder link or a resume file link.")

def extract_json_from_text(text: str) -> Optional[dict]:
    """
    ROBUST JSON extraction that handles extra text before/after JSON.
    Finds the first { and its matching }, extracts that JSON object.
    """
    text = text.strip()
    
    # Remove markdown code blocks
    if text.startswith("```"):
        text = re.sub(r'^```(?:json|python|code)?\s*\n?', '', text, flags=re.MULTILINE)
    if text.endswith("```"):
        text = re.sub(r'\n?```\s*$', '', text, flags=re.MULTILINE)
    
    text = text.strip()
    
    # Find the first opening brace
    start_idx = text.find('{')
    if start_idx == -1:
        return None
    
    # Find the matching closing brace
    brace_count = 0
    end_idx = -1
    for i in range(start_idx, len(text)):
        if text[i] == '{':
            brace_count += 1
        elif text[i] == '}':
            brace_count -= 1
            if brace_count == 0:
                end_idx = i
                break
    
    if end_idx == -1:
        return None
    
    # Extract just the JSON object
    json_str = text[start_idx:end_idx + 1]
    
    try:
        return json.loads(json_str)
    except json.JSONDecodeError:
        return None

def get_result_filename(today: str) -> str:
    return f"resume_results_{today}.xlsx"

def extract_folder_id(drive_url):
    return extract_drive_folder_id(drive_url)

#--------------------------------

# --- Step 2: LLM Chain using JSON Format ---
def get_model_provider() -> str:
    provider = MODEL_PROVIDER if MODEL_PROVIDER in {"ollama", "gemini"} else "ollama"
    return provider


def get_llm(provider: Optional[str] = None):
    selected_provider = provider or get_model_provider()

    if selected_provider == "gemini":
        if not GOOGLE_API_KEY:
            raise ValueError(
                "GOOGLE_API_KEY is missing. Add a valid Gemini API key to .env or switch MODEL_PROVIDER to ollama."
            )

        return ChatGoogleGenerativeAI(
            model=GEMINI_MODEL,
            google_api_key=GOOGLE_API_KEY,
            temperature=0,
            max_tokens=1000,
        )

    if selected_provider == "ollama":
        try:
            from langchain_ollama import ChatOllama
        except ModuleNotFoundError as e:
            raise RuntimeError(
                "Missing dependency `langchain_ollama`. Install project requirements in the same Python "
                "environment that runs Streamlit, or launch Streamlit from the project virtualenv."
            ) from e

        return ChatOllama(
            model=OLLAMA_MODEL,
            base_url=OLLAMA_BASE_URL,
            temperature=0,
        )

    raise ValueError(f"Unsupported MODEL_PROVIDER '{selected_provider}'. Use 'ollama' or 'gemini'.")


def get_resume_screener_chain():
    prompt = ChatPromptTemplate.from_template("""
        Evaluate this resume for a machine-learning-oriented role.
        Prioritize real project experience over coursework/certifications.
        Penalize resumes with only web projects or no projects.
        Do not penalize web projects if ML/DL/LLM work is also present.
        Generate concise, targeted interview questions based on the candidate's ML/DL/LLM work.
        If no such work exists, generate conceptual ML questions.
        
        Return ONLY the JSON object with no markdown code blocks, no extra text, no reasoning.
        Do not include any text after the closing brace.

        {{
        "name": "Candidate Name",
        "score": 88,
        "green_flags": ["Flag 1", "Flag 2", "Flag 3"],
        "red_flags": ["Flag 1", "Flag 2", "Flag 3"],
        "skills": ["Skill1", "Skill2", "Skill3", "Skill4", "Skill5"],
        "interview_questions": [
            "Question 1", "Question 2", "Question 3", "Question 4", "Question 5"
        ],
        "field": "the field which he/she is pursuing from his/her university",
        "institution": "If currently studying, return only university name; otherwise, company/institute name only.",
        "github_profile": "https://github.com/username",
        "github_projects": ["https://github.com/user/project1", "https://github.com/user/project2"],
        "linkedin_links": ["https://linkedin.com/in/example"]
        }}

        Job Description:
        {job_description}

        Resume Content:
        {resume_content}
        """)
    llm = get_llm()

    return prompt | llm | StrOutputParser()


def get_ollama_setup_message() -> str:
    return (
        "Ollama is not reachable. Install/start Ollama, then pull the configured model. "
        f"Expected server: {OLLAMA_BASE_URL} | model: {OLLAMA_MODEL}. "
        "Typical setup: `ollama serve` and `ollama pull llama3.1:8b`."
    )


# --- Step 3: Push to Excel Sheet ---
def save_resume_data_to_excel(name, score, green_flags, red_flags, date,
                               timestamp, skills, interview_questions, field, institution,
                               github_links, linkedin_links):
    today = datetime.today().strftime("%Y-%m-%d")
    filename = get_result_filename(today) 
    
    sheet_name = "Results"

    def stringify(value):
        if isinstance(value, list):
            return "\n".join(str(v) for v in value if v is not None and str(v).strip())
        if value is None:
            return ""
        return str(value).strip()

    data_row = {
        "name": name,
        "score": score,
        "green_flags": stringify(green_flags),
        "red_flags": stringify(red_flags),
        "date": date,
        "timestamp": timestamp,
        "skills": stringify(skills),
        "interview_questions": stringify(interview_questions),
        "field": stringify(field),
        "institution": stringify(institution),
        "github_links": stringify(github_links),
        "linkedin_links": stringify(linkedin_links),
        "Analytical": 0,
        "Communication": 0,
        "Resume questions score": 0,
        "Python": 0,
        "ML/DL/LLM": 0,
        "Total Score": 0,
        "remarks": "",
    }

    headers = list(data_row.keys())
    values = list(data_row.values())

    if os.path.exists(filename):
        wb = load_workbook(filename)
        ws = wb[sheet_name]
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = sheet_name
        ws.append(headers)

    # Append new values
    ws.append(values)

    # Auto-fit column width
    for i, column_cells in enumerate(ws.columns, 1):
        length = max(len(str(cell.value)) if cell.value else 0 for cell in column_cells)
        ws.column_dimensions[get_column_letter(i)].width = min(length + 2, 50)

    wb.save(filename)

# --------------- SORTING AND ADDING THE SUMMATION FORMULA -------
def finalize_excel_formulas():
    today = datetime.today().strftime("%Y-%m-%d")
    
    filename = get_result_filename(today) 
    
    sheet_name = "Results"

    if not os.path.exists(filename):
        return

    wb = load_workbook(filename)
    ws = wb[sheet_name]

    headers = [cell.value for cell in ws[1]]

    try:
        col_analytical = headers.index("Analytical") + 1
        col_communication = headers.index("Communication") + 1
        col_resume_questions = headers.index("Resume questions score") + 1
        col_python = headers.index("Python") + 1
        col_mldllm = headers.index("ML/DL/LLM") + 1
        col_total_score = headers.index("Total Score") + 1
    except ValueError:
        # Columns might not exist
        return

    # Get all data rows (excluding header)
    rows = list(ws.iter_rows(min_row=2, max_row=ws.max_row, values_only=True))

    # Sort rows descending by 'score' (index 1)
    rows.sort(key=lambda r: r[1] or 0, reverse=True)

    # Clear existing data rows
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        for cell in row:
            cell.value = None

    # Write back sorted data and add the formula for Total Score
    for i, row_data in enumerate(rows, start=2):
        for j, value in enumerate(row_data, start=1):
            ws.cell(row=i, column=j, value=value)

        # Insert formula for Total Score column
        formula = f"=SUM({get_column_letter(col_analytical)}{i}:{get_column_letter(col_mldllm)}{i})"
        ws.cell(row=i, column=col_total_score, value=formula)

    # Auto-fit columns width
    for i, column_cells in enumerate(ws.columns, 1):
        length = max(len(str(cell.value)) if cell.value else 0 for cell in column_cells)
        ws.column_dimensions[get_column_letter(i)].width = min(length + 2, 50)

    wb.save(filename)


# --- Step 4: Screening Node ---
def resume_screening_node(state: dict):
    file = state["uploaded_file"]
    file_type = state["file_type"]
    job_desc = state["job_description"]

    # Extract resume text
    if file_type == "pdf":
        resume_text = extract_text_from_pdf_file(file)
    elif file_type == "docx":
        resume_text = extract_text_from_docx_file(file)
    else:
        raise ValueError("Unsupported file type")

    resume_text = prepare_resume_content(resume_text)
    job_desc = prepare_job_description(job_desc)

    # Run the LLM chain
    provider = get_model_provider()
    chain = get_resume_screener_chain()
    rate_limit_seconds = 60 / 14 if provider == "gemini" else 0
    start_time = time.time()
    
    try:
        result_text = chain.invoke({
            "resume_content": resume_text,
            "job_description": job_desc
        })
    except ChatGoogleGenerativeAIError as e:
        error_text = str(e)
        if "API_KEY_SERVICE_BLOCKED" in str(e) or "PERMISSION_DENIED" in str(e):
            raise RuntimeError(
                "Gemini access is blocked for the configured GOOGLE_API_KEY. "
                "Enable the Generative Language API for that key/project or use a valid Gemini key."
            ) from e
        if "RESOURCE_EXHAUSTED" in error_text or "429" in error_text:
            raise RuntimeError(
                "Gemini quota is exhausted for the configured API key/project. "
                "Switch MODEL_PROVIDER to ollama for local inference, or add Gemini billing/quota."
            ) from e
        raise
    except requests.exceptions.RequestException as e:
        if provider == "ollama":
            raise RuntimeError(get_ollama_setup_message()) from e
        raise RuntimeError(f"Resume screening failed: {e}") from e
    except Exception as e:
        if provider == "ollama" and any(
            marker in str(e).lower()
            for marker in ("connection refused", "failed to connect", "nodename nor servname", "name or service not known")
        ):
            raise RuntimeError(get_ollama_setup_message()) from e
        raise RuntimeError(f"Resume screening failed: {e}") from e

    # Rate limiting
    elapsed_time = time.time() - start_time
    if elapsed_time < rate_limit_seconds:
        time.sleep(rate_limit_seconds - elapsed_time)

    # Parse JSON - NEW ROBUST EXTRACTION
    result = extract_json_from_text(result_text)
    
    if result is None:
        st.error(f"❌ Failed to extract JSON from LLM response")
        st.error(f"Raw output:\n```\n{result_text[:500]}...\n```")
        raise ValueError("Could not extract valid JSON from LLM response")

    # Extract fields with defaults
    name = result.get("name", "Unknown")
    score = result.get("score", 0)
    green_flags = result.get("green_flags", [])
    red_flags = result.get("red_flags", [])
    skills = result.get("skills", [])
    interview_questions = result.get("interview_questions", [])
    field = result.get("field", "")
    institution = result.get("institution", "")
    github_links = [result.get("github_profile", "")] + result.get("github_projects", [])
    github_links = [link for link in github_links if link and isinstance(link, str) and link.strip()]
    linkedin_links = result.get("linkedin_links", [])
    linkedin_links = [link for link in linkedin_links if link and isinstance(link, str) and link.strip()]

    # Timestamp
    now = datetime.now()
    date = now.strftime("%Y-%m-%d")
    timestamp = now.strftime("%H:%M:%S")
    
    # Save to Excel
    save_resume_data_to_excel(name, score, green_flags, red_flags, date, timestamp,
                     skills, interview_questions, field, institution, github_links, linkedin_links)

    # Update state
    state.update({
        "name": name,
        "score": score,
        "green_flags": green_flags,
        "red_flags": red_flags,
        "date": date,
        "timestamp": timestamp,
        "skills": skills,
        "interview_questions": interview_questions,
        "field": field,
        "institution": institution,
        "github_links": github_links,
        "linkedin_links": linkedin_links
    })

    return state

# --- Step 5: Define State Schema and Graph ---
class ResumeScreeningState(TypedDict):
    uploaded_file: Any
    file_type: str
    job_description: str
    name: Optional[str]
    score: Optional[int]
    green_flags: Optional[list]
    red_flags: Optional[list]
    date: Optional[str]
    timestamp: Optional[str]
    skills: Optional[list]
    interview_questions: Optional[list]
    field: Optional[str]
    institution: Optional[str]
    github_links: Optional[list]
    linkedin_links: Optional[list]
    

def get_resume_screening_graph():
    builder = StateGraph(ResumeScreeningState)
    builder.add_node("screen_resume", resume_screening_node)
    builder.set_entry_point("screen_resume")
    builder.add_edge("screen_resume", END)
    return builder.compile()


# ---------- Streamlit Page ----------

def run_resume_screening_app():
    st.set_page_config(page_title="ResumeParseAI", layout="wide")
    st.subheader("📄 ResumeParseAI - Batch Resume Screening")
    
    active_provider = get_model_provider()
    active_model = OLLAMA_MODEL if active_provider == "ollama" else GEMINI_MODEL
    st.caption(f"🤖 Active LLM: {active_provider.upper()} | Model: {active_model}")
    
    if active_provider == "ollama":
        st.info("🔧 Using local Ollama inference - no rate limits!")
    else:
        st.warning("⚠️ Using Gemini API - 60 requests/min rate limit")

    # Main input section
    col1, col2 = st.columns([2, 1])
    
    with col1:
        job_description = st.text_area("📌 Paste Job Description", height=120)
    
    with col2:
        st.markdown("### ⚙️ Configuration")
        upload_choice = st.radio("Resume Source", ["Local Folder", "Google Drive"])
        use_google_sheets = st.checkbox("📤 Upload to Google Sheets", value=True)

    # Google Sheets destination
    if use_google_sheets:
        st.markdown("### 📊 Google Sheets Output")
        col1, col2 = st.columns(2)
        
        with col1:
            sheet_link = st.text_input(
                "Google Drive Folder Link or Google Sheet Link",
                help="Paste a shareable link from Google Drive folder or existing Google Sheet"
            )
        
        with col2:
            sheet_name = st.text_input(
                "Sheet Name",
                value="Candidates",
                help="Name of the worksheet (will be created if doesn't exist)"
            )

    # Resume source selection
    st.markdown("---")
    st.markdown("### 📁 Resume Source")
    
    if "resume_files" not in st.session_state:
        st.session_state.resume_files = []
    if "results" not in st.session_state:
        st.session_state.results = []
    if "processed" not in st.session_state:
        st.session_state.processed = False
    if "uploaded" not in st.session_state:
        st.session_state.uploaded = False

    if upload_choice == "Local Folder":
        resume_dir = st.text_input("📁 Full path to resume folder", placeholder="/path/to/resumes")
        if resume_dir and st.button("🔍 Load Resumes from Folder"):
            if os.path.isdir(resume_dir):
                resume_files = list(pathlib.Path(resume_dir).glob("*.pdf")) + list(pathlib.Path(resume_dir).glob("*.docx"))
                if resume_files:
                    st.session_state.resume_files = [str(path) for path in resume_files]
                    st.success(f"✅ Found {len(resume_files)} resume(s)")
                    st.info(f"Resumes: {', '.join([os.path.basename(f) for f in st.session_state.resume_files])}")
                else:
                    st.warning("⚠️ No PDF or DOCX files found in folder")
            else:
                st.error("❌ Folder path is invalid or doesn't exist")

    else:  # Google Drive
        drive_link = st.text_input("🔗 Google Drive Folder Link", placeholder="https://drive.google.com/drive/folders/...")
        if drive_link and st.button("🔍 Load Resumes from Drive"):
            temp_dir = "drive_downloads"
            os.makedirs(temp_dir, exist_ok=True)
            try:
                with st.spinner("⏳ Downloading resumes from Google Drive..."):
                    resume_files = list_and_download_drive_resumes(drive_link, temp_dir)
                if resume_files:
                    st.session_state.resume_files = resume_files
                    st.success(f"✅ Downloaded {len(resume_files)} resume(s)")
                    st.info(f"Files: {', '.join([os.path.basename(f) for f in resume_files])}")
                else:
                    st.warning("⚠️ No PDF or DOCX files found in folder")
            except Exception as e:
                st.error(f"❌ Failed to download: {e}")

    # Processing section
    st.markdown("---")
    
    if st.session_state.resume_files and job_description and not st.session_state.processed:
        if st.button("🚀 Start Processing Resumes", key="process_btn"):
            st.session_state.processed = True
            st.session_state.uploaded = False
            graph = get_resume_screening_graph()
            
            progress_bar = st.progress(0)
            status_text = st.empty()
            results_container = st.container()
            
            failed_count = 0
            
            for idx, resume_path in enumerate(st.session_state.resume_files):
                file_ext = resume_path.split('.')[-1] if isinstance(resume_path, str) else resume_path.suffix.lstrip('.')
                basename = os.path.basename(resume_path)
                
                status_text.info(f"📝 Processing ({idx+1}/{len(st.session_state.resume_files)}): {basename}")
                
                try:
                    with open(resume_path, "rb") as resume_file:
                        with st.spinner(f"🧠 Analyzing {basename}..."):
                            result = graph.invoke({
                                "uploaded_file": resume_file,
                                "file_type": file_ext.lower(),
                                "job_description": job_description,  
                            })
                        
                        st.session_state.results.append(result)
                        results_container.success(f"✅ {result['name']} | Score: {result['score']}")
                        
                except Exception as e:
                    failed_count += 1
                    results_container.error(f"❌ Failed to process {basename}: {str(e)[:100]}")
                
                progress_bar.progress((idx + 1) / len(st.session_state.resume_files))
            
            # Finalize Excel
            finalize_excel_formulas()
            
            status_text.empty()
            
            if st.session_state.results:
                success_count = len(st.session_state.results)
                st.success(f"🎉 Processing complete! {success_count} succeeded, {failed_count} failed")
                
                today = datetime.today().strftime("%Y-%m-%d")
                filename = get_result_filename(today)
                st.info(f"💾 Results saved to: {filename}")
            else:
                st.error(f"❌ All {failed_count} resumes failed to process")
    
    # Upload section
    st.markdown("---")
    
    if st.session_state.results and st.session_state.processed and use_google_sheets and not st.session_state.uploaded:
        if sheet_link and sheet_name:
            if st.button("📤 Upload Results to Google Sheets", key="upload_btn"):
                with st.spinner("⏳ Uploading to Google Sheets..."):
                    try:
                        today = datetime.today().strftime("%Y-%m-%d")
                        filename = get_result_filename(today)

                        client = get_sheets_client()
                        drive_service = get_drive_service()

                        spreadsheet = upload_excel_to_google_sheet(
                            filename, sheet_link, sheet_name, client, drive_service
                        )

                        if spreadsheet:
                            st.session_state.uploaded = True
                            st.balloons()
                            st.success("✅ Successfully uploaded to Google Sheets!")
                            st.markdown(
                                f"### 📊 [Open Google Sheet]({spreadsheet.url})",
                                unsafe_allow_html=True
                            )
                            
                            # Cleanup
                            try:
                                os.remove(filename)
                            except:
                                pass

                            if upload_choice == "Google Drive":
                                try:
                                    shutil.rmtree("drive_downloads")
                                except:
                                    pass
                        else:
                            st.error("❌ Upload failed - check Google Sheet link")
                    
                    except Exception as e:
                        st.error(f"❌ Upload error: {str(e)}")
        else:
            st.warning("⚠️ Please enter Google Sheet link and sheet name to upload")
    
    elif st.session_state.processed and use_google_sheets and st.session_state.uploaded:
        st.success("✅ Already uploaded! Refresh the page to process more resumes.")

# ---------- Run App ----------
if __name__ == "__main__":
    run_resume_screening_app()