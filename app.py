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
    client_secrets_file = find_client_secrets_file()
    if not client_secrets_file:
        st.error("Missing Google OAuth client secrets JSON. Please place it in the directory.")
        return None

    # Load Excel file
    df = pd.read_excel(filename)
    df = df.replace([np.inf, -np.inf], "")
    df = df.fillna("")

    spreadsheet_id = extract_spreadsheet_id(upload_target)
    if spreadsheet_id:
        spreadsheet = client.open_by_key(spreadsheet_id)
    else:
        folder_id = extract_folder_id(upload_target)
        if not folder_id:
            st.error("Invalid upload target. Please enter a Google Drive folder link or Google Sheets link.")
            return None

        spreadsheet = get_or_create_resume_results_spreadsheet(
            client, drive_service, folder_id, sheet_title="Resume Results"
        )

    # 2. Get or create worksheet tab
    sheet_name_input = sheet_name.strip().capitalize()
    try:
        worksheet = spreadsheet.worksheet(sheet_name_input)
        existing = worksheet.get_all_values()

        is_sheet_empty = not existing or all(
            all(cell.strip() == "" for cell in row) for row in existing
        )
        start_row = 1 if is_sheet_empty else len(existing) + 1

    except gspread.exceptions.WorksheetNotFound:
        worksheet = spreadsheet.add_worksheet(title=sheet_name_input, rows="1000", cols=str(len(df.columns)))
        start_row = 1

    headers = df.columns.tolist()

    # Write data
    if start_row == 1:
        worksheet.update([headers] + df.values.tolist())
        data_start = 2
    else:
        worksheet.update(range_name=f"A{start_row}", values=df.values.tolist())
        data_start = start_row

    # Insert formula in "Total Score" column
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

    return spreadsheet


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
        # move into folder
        drive_service.files().update(
            fileId=spreadsheet.id,
            addParents=folder_id,
            removeParents="root",
            fields='id, parents').execute()

        #if emails_input:
            #emails_to_share = [email.strip() for email in emails_input.split(",") if email.strip()]

            #for email in emails_to_share:
            #   ss.share(email, perm_type='user', role='writer')
        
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

def extract_list(block_text):
    # Extract lines starting with '-', ignoring empty lines
    return [line.strip()[2:] for line in block_text.strip().splitlines() if line.strip().startswith("-")]

def clean_json_text(text: str) -> str:
    text = text.strip()
    # Remove markdown JSON block wrapper if present
    if text.startswith("```json"):
        text = text[7:]
    if text.endswith("```"):
        text = text[:-3]
    return text.strip()

def get_result_filename(today: str) -> str:
    return f"resume_results_{today}.xlsx"

def extract_folder_id(drive_url):
    return extract_drive_folder_id(drive_url)

#--------------------------------

# --- Step 2: LLM Chain using JSON Format ---
def get_llm():
    if not GOOGLE_API_KEY:
        raise ValueError("GOOGLE_API_KEY is missing. Add a valid Gemini API key to .env.")

    return ChatGoogleGenerativeAI(
        model="gemini-2.0-flash-lite",
        google_api_key=GOOGLE_API_KEY,
        temperature=0,
        max_tokens=800,
    )


def get_resume_screener_chain():
    prompt = ChatPromptTemplate.from_template("""
        Evaluate this resume for a machine-learning-oriented role.
        Prioritize real project experience over coursework/certifications.
        Penalize resumes with only web projects or no projects.
        Do not penalize web projects if ML/DL/LLM work is also present.
        Generate concise, targeted interview questions based on the candidate's ML/DL/LLM work.
        If no such work exists, generate conceptual ML questions.
        Return valid JSON only with no markdown or commentary.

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
        "institution" : "If the candidate is currently studying, return only their university name; otherwise, return the company or institute they are working at—never include both. "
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

# --- Step 3: Push to Google Sheet ---
def push_to_sheet(name: str, score: int, green_flags: str, red_flags: str, date: str,
                  timestamp: str, skills: str, interview_qs: str,
                  github_links: str, linkedin_links: str, sheety_url: str):
    payload = {
        "sheet1": {
            "name": name,
            "score": score,
            "green_flags": green_flags,
            "red_flags": red_flags,
            "date": date,
            "timestamp": timestamp,
            "skills": skills,
            "interview_questions": interview_qs,
            "github_links": github_links,
            "linkedin_links": linkedin_links
        }
    }
    response = requests.post(sheety_url, json=payload)
    if not response.ok:
        raise Exception(f"Sheety API error: {response.status_code}, {response.text}")
    return response.json()

# OR --- Step 3: Push to Excel Sheet ---
def save_resume_data_to_excel(name, score, green_flags, red_flags, date,
                               timestamp, skills, interview_questions,field,institution,
                               github_links, linkedin_links):
    today = datetime.today().strftime("%Y-%m-%d")
    filename = get_result_filename(today) 
    
    sheet_name = "Results"

    def stringify(value):
        if isinstance(value, list):
            return "\n".join(str(v) for v in value if v is not None)
        if value is None:
            return ""
        return str(value)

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
        "institution" : stringify(institution),
        "github_links": stringify(github_links),
        "linkedin_links": stringify(linkedin_links),
        "Analytical" : 0,
        "Communication" : 0,
        "Resume questions score": 0,
        "Python" : 0,
        "ML/DL/LLM":0,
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

    col_analytical = headers.index("Analytical") + 1
    col_communication = headers.index("Communication") + 1
    col_resume_questions = headers.index("Resume questions score") + 1
    col_python = headers.index("Python") + 1
    col_mldllm = headers.index("ML/DL/LLM") + 1
    col_total_score = headers.index("Total Score") + 1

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

# OR --- Step 3: Push to csv ---
def save_resume_data_to_csv(name, score, green_flags, red_flags, date,
                            timestamp, skills, interview_questions,
                            github_links, linkedin_links,prefix=""):
    # Convert lists to readable comma-separated strings
    green_flags_str = "; ".join(green_flags) if green_flags else "-"
    red_flags_str = "; ".join(red_flags) if red_flags else "-"
    skills_str = ", ".join(skills) if skills else "-"
    interview_qs_str = " | ".join(interview_questions) if interview_questions else "-"
    github_links_str = ", ".join(github_links) if github_links else "-"
    linkedin_links_str = ", ".join(linkedin_links) if linkedin_links else "-"

    # Create filename using today's date
    today = datetime.today().strftime("%Y-%m-%d")
    filename = f"{prefix}_resume_results_{today}.csv"

    # Define the fieldnames (column headers)
    fieldnames = [
        "name", "score", "green_flags", "red_flags", "date",
        "timestamp", "skills", "interview_questions",
        "github_links", "linkedin_links"
    ]

    # Check if file already exists
    file_exists = os.path.isfile(filename)

    # Write or append the row
    with open(filename, mode='a', newline='', encoding='utf-8') as csvfile:
        writer = csv.DictWriter(csvfile, fieldnames=fieldnames)

        # Write header if file is new
        if not file_exists:
            writer.writeheader()

        # Write the row with cleaned strings
        writer.writerow({
            "name": name,
            "score": score,
            "green_flags": green_flags_str,
            "red_flags": red_flags_str,
            "date": date,
            "timestamp": timestamp,
            "skills": skills_str,
            "interview_questions": interview_qs_str,
            "github_links": github_links_str,
            "linkedin_links": linkedin_links_str
        })

# --- Step 4: Screening Node ---
def resume_screening_node(state: dict):
    file = state["uploaded_file"]
    file_type = state["file_type"]
    job_desc = state["job_description"]
    sheety_url = state.get("sheety_url")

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
    chain = get_resume_screener_chain()
    # --- Rate limit: 14 requests per minute ---
    RATE_LIMIT_SECONDS = 60 / 14  # ~4.29 seconds
    start_time = time.time()
    try:
        result_text = chain.invoke({
            "resume_content": resume_text,
            "job_description": job_desc
        })
    except ChatGoogleGenerativeAIError as e:
        if "API_KEY_SERVICE_BLOCKED" in str(e) or "PERMISSION_DENIED" in str(e):
            raise RuntimeError(
                "Gemini access is blocked for the configured GOOGLE_API_KEY. "
                "Enable the Generative Language API for that key/project or use a valid Gemini key."
            ) from e
        raise
    except Exception as e:
        raise RuntimeError(f"Resume screening failed: {e}") from e

    ## calculating whether to sleep or continue as the rate limit is 15 requests per minute
    elapsed_time = time.time() - start_time
    if elapsed_time < RATE_LIMIT_SECONDS:
        time.sleep(RATE_LIMIT_SECONDS - elapsed_time)

    try:
        cleaned_text = clean_json_text(result_text)
        result = json.loads(cleaned_text)
    except json.JSONDecodeError:
        print("Failed to parse JSON. Raw output:\n", result_text)
        raise

    name = result.get("name", "Unknown")
    score = result.get("score", 0)
    green_flags = result.get("green_flags", [])
    red_flags = result.get("red_flags", [])
    skills = result.get("skills", [])
    interview_questions = result.get("interview_questions", [])
    field=result.get("field","")
    institution=result.get("institution","")
    github_links = [result.get("github_profile", "")] + result.get("github_projects", [])
    linkedin_links = result.get("linkedin_links", [])

    # Timestamp
    now = datetime.now()
    date = now.strftime("%Y-%m-%d")
    timestamp = now.strftime("%H:%M:%S")
    
    

    # Push to csv/google sheet/txt if enabled

    save_resume_data_to_excel(name, score, green_flags, red_flags, date, timestamp,
                     skills, interview_questions,field,institution, github_links, linkedin_links)

    #save_resume_data_to_csv(name, score, green_flags, red_flags, date, timestamp,skills, interview_questions, github_links, linkedin_links)


    #with open("resume_output.txt", "a", encoding="utf-8") as f:
            #f.write(output_text)
        

    #push_to_sheet(name, score, green_flags, red_flags, date, timestamp,skills, interview_questions, github_links, linkedin_links, sheety_url)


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
        "field" : field,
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
    sheety_url: Optional[str]
    name: Optional[str]
    score: Optional[int]
    green_flags: Optional[str]
    red_flags: Optional[str]
    date: Optional[str]
    timestamp: Optional[str]
    skills: Optional[str]
    interview_questions: Optional[str]
    field : Optional[str]
    institution: Optional[str]
    github_links: Optional[str]
    linkedin_links: Optional[str]
    

def get_resume_screening_graph():
    builder = StateGraph(ResumeScreeningState)
    builder.add_node("screen_resume", resume_screening_node)
    builder.set_entry_point("screen_resume")
    builder.add_edge("screen_resume", END)
    return builder.compile()



# ---------- Streamlit Page ----------


def run_resume_screening_app():
    st.set_page_config(page_title="ResumeParseAI")
    st.subheader("📄 ResumeParseAI")

    job_description = st.text_area("📌 Paste Job Description", height=150)

    upload_to_drive_path=st.text_area("Please enter the file path where you want to upload the resume results:")
    #emails_input = st.text_input("✉️ Enter email(s) to share with (comma-separated)", value="")
    sheet_name=st.text_input("Please enter the sheet name")
    
    upload_choice = st.radio("📤 Where are the resumes?", ["Local Folder", "Google Drive Folder"])

     # Initialize session state for resume_files and results if not exist
    if "resume_files" not in st.session_state:
        st.session_state.resume_files = []
    if "results" not in st.session_state:
        st.session_state.results = []
    if "processed" not in st.session_state:
        st.session_state.processed = False
    if "uploaded" not in st.session_state:
        st.session_state.uploaded = False


    if not st.session_state.processed:
        st.session_state.results = []
        st.session_state.resume_files = []
    
        if upload_choice == "Local Folder":
            resume_dir = st.text_input("📁 Enter the full path to the local folder where resumes are present")
            if resume_dir and os.path.isdir(resume_dir):
                resume_files = list(pathlib.Path(resume_dir).glob("*.pdf")) + list(pathlib.Path(resume_dir).glob("*.docx"))
                st.session_state.resume_files = [str(path) for path in resume_files]
                resume_files = [str(path) for path in resume_files]
                
            elif resume_dir:
                st.error("❌ The provided folder path is invalid or doesn't exist.")

        elif upload_choice == "Google Drive Folder":
            drive_link = st.text_input("🔗 Paste Google Drive Folder Link where resumes are present")
            temp_dir = "drive_downloads"
            os.makedirs(temp_dir, exist_ok=True)
            if drive_link:
                try:
                    resume_files = list_and_download_drive_resumes(drive_link, temp_dir)  # <-- changed: now uses shared drive_service
                    st.session_state.resume_files = resume_files 
                except Exception as e:
                    st.error(f"❌ Failed to fetch resumes: {e}")

    if st.session_state.resume_files and job_description and not st.session_state.processed:
        st.session_state.processed = True 
        graph = get_resume_screening_graph()
        
        for resume_path in st.session_state.resume_files:
            file_ext = resume_path.suffix.lstrip('.') if isinstance(resume_path, pathlib.Path) else resume_path.split('.')[-1]
            
            with open(resume_path, "rb") as resume_file:
                st.info(f"📝 Processing: {os.path.basename(resume_path)}")
                with st.spinner("🧠 Screening resume..."):
                    try:
                        result = graph.invoke({
                            "uploaded_file": resume_file,
                            "file_type": file_ext.lower(),
                            "job_description": job_description,  
                        })
                    except Exception as e:
                        st.error(f"❌ Failed to process {os.path.basename(resume_path)}: {e}")
                        st.session_state.processed = False
                        return
                st.session_state.results.append(result)
                st.success(f"✅ Resume processed: {result['name']} (Score: {result['score']})")
                st.divider()

        
        finalize_excel_formulas()
        st.success("🎉 All resumes processed and saved!")
        
    
    if st.session_state.results and st.session_state.processed and upload_to_drive_path and not st.session_state.uploaded:
        today = datetime.today().strftime("%Y-%m-%d")
        filename = get_result_filename(today)

        today = datetime.today().strftime("%Y-%m-%d")
        filename = get_result_filename(today)

        client = get_sheets_client()
        drive_service = get_drive_service()

        spreadsheet = upload_excel_to_google_sheet(filename, upload_to_drive_path, sheet_name, client, drive_service)

        if spreadsheet:
            st.success("✅ Google Sheet updated successfully!")
            st.markdown(f"[📄 Click here to open the sheet]({spreadsheet.url})")
            try:
                os.remove(filename)
                st.info(f"🗑️ Local Excel file '{filename}' deleted after successful upload.")
            except Exception as e:
                st.warning(f"⚠️ Could not delete local file '{filename}': {e}")

            try:
                os.remove(filename)
                st.info(f"🗑️ Local Excel file '{filename}' deleted after successful upload.")
            except Exception as e:
                st.warning(f"⚠️ Could not delete local file '{filename}': {e}")

            if upload_choice == "Google Drive Folder":
                try:
                    shutil.rmtree("drive_downloads")
                    st.info("🧹 Temporary folder 'drive_downloads' cleaned up.")
                except Exception as e:
                    st.warning(f"⚠️ Could not delete 'drive_downloads' folder: {e}")

            st.markdown(f"[📄 Click here to open the sheet]({spreadsheet.url})")

        

    elif job_description:
        st.warning("⚠️ No resumes found. Please check the folder path or Drive link.")

# ---------- Run App ----------
run_resume_screening_app()



