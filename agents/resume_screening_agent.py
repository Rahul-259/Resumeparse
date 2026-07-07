from langgraph.graph import StateGraph, END
from langchain.prompts import ChatPromptTemplate
from langchain.schema.output_parser import StrOutputParser
from langchain_google_genai import ChatGoogleGenerativeAI
from typing import TypedDict, Optional
from dotenv import load_dotenv
import PyPDF2
import docx
import requests

import shutil
import re
import os
import json
import time
import logging
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')

import streamlit as st

import pathlib
from datetime import datetime
import csv

from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter

from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseDownload
from google_auth_oauthlib.flow import InstalledAppFlow
from google.auth.transport.requests import Request
import pickle
import io

import gspread

import numpy as np
import pandas as pd



# Load environment variables
load_dotenv()
GOOGLE_API_KEY = os.getenv("GOOGLE_API_KEY")
ROWS=1
CGPA = 6.5
MAX_JOB_DESCRIPTION_CHARS = 2500
MAX_RESUME_CHARS = 12000
MAX_PRIORITY_RESUME_LINES = 120
# -------- GOOGLE DRIVE FUNCTIONS ------------


SCOPES = ["https://www.googleapis.com/auth/drive",
    "https://www.googleapis.com/auth/spreadsheets"]


def extract_drive_folder_id(url: str) -> Optional[str]:
    match = re.search(r"folders/([a-zA-Z0-9_-]+)", url)
    return match.group(1) if match else None

def get_google_creds():
    if "google_creds" not in st.session_state:
        flow = InstalledAppFlow.from_client_secrets_file("client_secrets.json", SCOPES)
        creds = flow.run_local_server(port=0)
        st.session_state["google_creds"] = creds
    return st.session_state["google_creds"]

def get_drive_service():
    creds = get_google_creds()
    return build("drive", "v3", credentials=creds)

def get_sheets_client():
    creds = get_google_creds()
    return gspread.authorize(creds)
# --- The core function: upload_excel_to_google_sheet ---
def upload_excel_to_google_sheet(filename: str, upload_to_drive_path: str, sheet_name: str, client, drive_service):
    logging.info(f"Starting upload for '{filename}' to Google Sheet '{sheet_name}'.")

    if not os.path.exists("client_secrets.json"):
        st.error("Missing client_secrets.json. Please place it in the directory")
        logging.error("client_secrets.json not found.")
        return None

    folder_id = extract_folder_id(upload_to_drive_path)
    if not folder_id:
        st.error("Invalid folder URL. Please enter a valid Google Drive folder link.")
        return None

    try:
        df = pd.read_excel(filename)
        df = df.replace([np.inf, -np.inf], "")
        df = df.fillna("")
        logging.info(f"Excel file '{filename}' loaded successfully. Shape: {df.shape}")
    except Exception as e:
        st.error(f"Error loading Excel file: {e}")
        logging.error(f"Error loading Excel file '{filename}': {e}")
        return None

    df_headers = df.columns.tolist()
    logging.info(f"DataFrame headers: {df_headers}")

    spreadsheet = get_or_create_resume_results_spreadsheet(
        client, drive_service, folder_id, sheet_title="Resume Results"
    )
    if not spreadsheet:
        return None

    sheet_name_input = sheet_name.strip().capitalize()
    worksheet = None
    data_write_start_row = 1
    current_sheet_headers = [] # Initialize here to prevent UnboundLocalError

    try:
        worksheet = spreadsheet.worksheet(sheet_name_input)
        logging.info(f"Found existing worksheet tab: '{sheet_name_input}'.")
        all_values = worksheet.get_all_values()

        is_sheet_truly_empty = not all_values or all(all(cell.strip() == "" for cell in row) for row in all_values)

        if is_sheet_truly_empty:
            logging.info("Worksheet is empty. Writing headers and data from row 2.")
            worksheet.update(range_name='A1', values=[df_headers])
            current_sheet_headers = worksheet.row_values(1)
            data_write_start_row = 2
        else:
            existing_sheet_headers = worksheet.row_values(1)
            logging.info(f"Existing sheet headers: {existing_sheet_headers}")

            new_headers_to_add = [h for h in df_headers if h not in existing_sheet_headers]

            if new_headers_to_add:
                logging.info(f"Adding new headers to existing sheet: {new_headers_to_add}")
                worksheet.update(range_name=f'A1:{col_num_to_letter(len(existing_sheet_headers) + len(new_headers_to_add))}1',
                                 values=[existing_sheet_headers + new_headers_to_add])
                current_sheet_headers = worksheet.row_values(1) # Re-fetch headers after update
            else:
                current_sheet_headers = existing_sheet_headers
                logging.info("No new headers to add. Headers are consistent.")

            data_write_start_row = len(all_values) + 1
            logging.info(f"Worksheet not empty. Appending data from row {data_write_start_row}.")

    except gspread.exceptions.WorksheetNotFound:
        logging.info(f"Worksheet tab '{sheet_name_input}' not found. Creating new one.")
        worksheet = spreadsheet.add_worksheet(title=sheet_name_input, rows="1000", cols=str(len(df_headers)))
        worksheet.update(range_name='A1', values=[df_headers])
        current_sheet_headers = worksheet.row_values(1)
        data_write_start_row = 2

    aligned_df = pd.DataFrame(columns=current_sheet_headers)
    for col in current_sheet_headers:
        if col in df.columns:
            aligned_df[col] = df[col]
        else:
            aligned_df[col] = ""

    end_col_letter = col_num_to_letter(len(current_sheet_headers))
    end_row_for_data = data_write_start_row + len(aligned_df) - 1

    logging.info(f"Uploading {len(aligned_df)} rows of data to range A{data_write_start_row}:{end_col_letter}{end_row_for_data}")
    worksheet.update(
        range_name=f"A{data_write_start_row}:{end_col_letter}{end_row_for_data}",
        values=aligned_df.values.tolist()
    )
    logging.info("Data upload complete.")

    logging.info(f"Current sheet headers for formula/dropdown indexing: {current_sheet_headers}")

    try:
        col_analytical = current_sheet_headers.index("Analytical") + 1
        col_communication = current_sheet_headers.index("Communication") + 1
        col_resume_questions = current_sheet_headers.index("Resume questions score") + 1
        col_python = current_sheet_headers.index("Python") + 1
        col_mldllm = current_sheet_headers.index("ML/DL/LLM") + 1
        total_col = current_sheet_headers.index("Total Score") + 1

        num_rows_added = len(aligned_df)
        for i in range(data_write_start_row, data_write_start_row + num_rows_added):
            formula = f"=SUM({col_num_to_letter(col_analytical)}{i}:{col_num_to_letter(col_mldllm)}{i})"
            worksheet.update_cell(i, total_col, formula)
        logging.info(f"Total Score formulas applied for {num_rows_added} rows.")

    except ValueError as e:
        st.warning(f"⚠️ Missing score columns for formula: {e}. Total Score formula might not be applied correctly.")
        logging.warning(f"Missing score columns for formula: {e}")
    except Exception as e:
        st.error(f"❌ Error applying Total Score formula: {e}")
        logging.error(f"Error applying Total Score formula: {e}")


    # --- Direct Google Sheets API calls for Data Validation (Dropdown) and Conditional Formatting (Colors) ---
    logging.info("Attempting to apply dropdowns and conditional formatting via direct Google Sheets API.")

    try:
        first_round_col_index_0_based = current_sheet_headers.index("Qualified for first round")
        second_round_col_index_0_based = current_sheet_headers.index("Qualified for second round")

        sheet_id = worksheet.id # Get the GID of the current worksheet

        # Define common range parameters for formatting (from row 2, 0-indexed is 1)
        # Assuming we apply down to row 1000. Google Sheets API uses 0-indexed for start/end.
        # endRowIndex is exclusive, so for 1000 rows, it's 1000.
        # endColumnIndex is exclusive, so for one column, it's col_index + 1.
        range_params_first_round = {
            "sheetId": sheet_id,
            "startRowIndex": 1, # Row 2
            "endRowIndex": 1000,
            "startColumnIndex": first_round_col_index_0_based,
            "endColumnIndex": first_round_col_index_0_based + 1
        }
        range_params_second_round = {
            "sheetId": sheet_id,
            "startRowIndex": 1, # Row 2
            "endRowIndex": 1000,
            "startColumnIndex": second_round_col_index_0_based,
            "endColumnIndex": second_round_col_index_0_based + 1
        }

        requests = [] # List to hold all batch update requests

        # --- Data Validation Rules (Dropdowns) ---
        dropdown_options_values = [
            {"userEnteredValue": "Yes"},
            {"userEnteredValue": "No"},
            {"userEnteredValue": "Maybe"}
        ]

        # Request for first round column
        requests.append({
            "setDataValidation": {
                "range": range_params_first_round,
                "rule": {
                    "condition": {
                        "type": "ONE_OF_LIST",
                        "values": dropdown_options_values
                    },
                    "strict": True,
                    "showCustomUi": True
                }
            }
        })
        logging.info(f"Prepared Data Validation request for 'Qualified for first round' (sheetId: {sheet_id}).")

        # Request for second round column
        requests.append({
            "setDataValidation": {
                "range": range_params_second_round,
                "rule": {
                    "condition": {
                        "type": "ONE_OF_LIST",
                        "values": dropdown_options_values
                    },
                    "strict": True,
                    "showCustomUi": True
                }
            }
        })
        logging.info(f"Prepared Data Validation request for 'Qualified for second round' (sheetId: {sheet_id}).")


        # --- Conditional Formatting Rules (Colors) ---
        colors = {
            "Yes": {"red": 0.6, "green": 0.9, "blue": 0.6},    # Green
            "No": {"red": 0.9, "green": 0.6, "blue": 0.6},     # Red
            "Maybe": {"red": 0.9, "green": 0.9, "blue": 0.6}  # Yellow
        }

        for value, color_rgb in colors.items():
            # Rule for first round column
            requests.append({
                "addConditionalFormatRule": {
                    "rule": {
                        "ranges": [range_params_first_round],
                        "booleanRule": {
                            "condition": {
                                "type": "TEXT_EQ",
                                "values": [{"userEnteredValue": value}]
                            },
                            "format": {
                                "backgroundColor": color_rgb
                            }
                        }
                    }
                }
            })
            logging.info(f"Prepared Conditional Formatting rule for '{value}' in 'Qualified for first round'.")

            # Rule for second round column
            requests.append({
                "addConditionalFormatRule": {
                    "rule": {
                        "ranges": [range_params_second_round],
                        "booleanRule": {
                            "condition": {
                                "type": "TEXT_EQ",
                                "values": [{"userEnteredValue": value}]
                            },
                            "format": {
                                "backgroundColor": color_rgb
                            }
                        }
                    }
                }
            })
            logging.info(f"Prepared Conditional Formatting rule for '{value}' in 'Qualified for second round'.")

        # Execute all requests in a single batch update
        if requests:
            spreadsheet.batch_update({"requests": requests})
            logging.info(f"Successfully executed {len(requests)} batch update requests for formatting.")
            st.success("✅ Dropdowns with custom colors added/updated for 'Qualified for first round' and 'Qualified for second round' columns!")
        else:
            logging.info("No formatting requests to send.")
            st.warning("⚠️ No dropdown or conditional formatting rules were prepared.")

    except ValueError as e:
        st.warning(f"⚠️ Could not find dropdown columns: {e}. Dropdowns will not be added/updated automatically.")
        logging.warning(f"Could not find dropdown columns for formatting: {e}")
    except Exception as e:
        st.error(f"❌ Error applying dropdowns or conditional formatting via API: {e}")
        logging.error(f"Error applying dropdowns or conditional formatting via API: {e}", exc_info=True)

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
    folder_id = extract_drive_folder_id(folder_url)
    if not folder_id:
        raise ValueError("Invalid Google Drive folder URL")

    service = get_drive_service()
    # Request webViewLink along with other fields
    query = f"'{folder_id}' in parents and mimeType != 'application/vnd.google-apps.folder'"
    results = service.files().list(q=query, fields="files(id, name, webViewLink)").execute()
    files = results.get("files", [])

    downloaded_files_info = [] # CHANGE: This list will now hold dictionaries
    for file in files:
        fname = file["name"]
        file_id = file["id"]
        web_view_link = file.get("webViewLink") # Get the webViewLink
        if fname.lower().endswith((".pdf", ".docx")):
            request = service.files().get_media(fileId=file_id)
            fh = io.BytesIO()
            downloader = MediaIoBaseDownload(fh, request)
            done = False
            while not done:
                status, done = downloader.next_chunk()
            fh.seek(0)
            local_path = os.path.join(download_dir, fname)
            with open(local_path, "wb") as f:
                f.write(fh.read())
            # CHANGE: Append a dictionary containing both local_path and drive_link
            downloaded_files_info.append({"local_path": local_path, "drive_link": web_view_link})
    return downloaded_files_info # CHANGE: Return list of dictionaries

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
    match = re.search(r'/folders/([a-zA-Z0-9_-]+)', drive_url)
    return match.group(1) if match else None

#--------------------------------

# --- Step 2: LLM Chain using JSON Format ---
def get_resume_screener_chain():
    prompt = ChatPromptTemplate.from_template("""
        You are a resume screening assistant evaluating how well a candidate fits a machine learning-oriented job role.

        Your task is to:
        - Focus on actual **project experience** over coursework or certifications.
        - Penalize resumes with **only web development projects**.
        - Do **not** penalize if web development projects are combined with ML/DL/LLM-related projects.
        - If no projects are listed, heavily penalize the profile.
        - Generate a fine-grained score between 0 and 100.
        - Identify green/red flags and skills.
        - Extract GitHub and LinkedIn links from the resume text.
        - **Carefully analyze the candidate's past projects** and generate **targeted interview questions** testing the candidate's understanding of their own work.

        The interview questions should:
        - Be directly inspired by ML/DL/LLM projects mentioned in the resume.
        - Exclude questions about non-ML/DL/LLM tech stacks or unrelated fields.
        - If no relevant ML/DL/LLM projects exist, generate logical and conceptual ML-based interview questions.
        - Focus on modeling approaches, evaluation methods, challenges faced, and technical decisions.
        - Be very logical and conceptual, testing deep understanding.

        IMPORTANT: Return output as **valid JSON only**, no markdown or extra text.
        **IMPORTANT: For the 'green_flags', 'red_flags', 'skills', and 'interview_questions' lists, each individual item MUST start with '-> '.**

        Respond in **strict JSON format** as follows:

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

    llm = ChatGoogleGenerativeAI(
        model="gemini-2.0-flash-lite",
        google_api_key=GOOGLE_API_KEY,
        temperature=0,
        max_tokens=800
    )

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
                               github_links, linkedin_links, original_resume_link: Optional[str] = None): # CHANGE: Added original_resume_link parameter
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
        "Resume Link": original_resume_link if original_resume_link else "", # CHANGE: Added new column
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
        "before interview remarks":"",
        "first interview remarks" : "",
        "final interview remarks": "",
        "Qualified for first round":"",
        "Qualified for second round":"",

    }

    headers = list(data_row.keys())
    values = list(data_row.values())

    if os.path.exists(filename):
        wb = load_workbook(filename)
        if sheet_name not in wb.sheetnames: # CHANGE: Added check for sheet existence
            ws = wb.create_sheet(sheet_name)
            ws.append(headers)
        else:
            ws = wb[sheet_name]
            existing_headers = [cell.value for cell in ws[1]] # CHANGE: Added check for header consistency
            if existing_headers != headers:
                st.warning("Existing Excel sheet headers do not match. New headers will be used if creating a new sheet, or data might be misaligned.")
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
# This function is kept exactly as you provided it, as requested.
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
        formula = f"=SUM({col_num_to_letter(col_analytical)}{i}:{col_num_to_letter(col_mldllm)}{i})"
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
    file_info = state["uploaded_file_info"] # CHANGE: Expect a dictionary from session state
    file_path = file_info["local_path"] # CHANGE: Extract local path
    original_resume_link = file_info.get("drive_link") # CHANGE: Extract drive link
    
    file_type = file_path.split('.')[-1] # CHANGE: Determine file type from path
    job_desc = state["job_description"]
    sheety_url = state.get("sheety_url")

    # Extract resume text
    with open(file_path, "rb") as resume_file_obj: # CHANGE: Open the file object here
        if file_type == "pdf":
            resume_text = extract_text_from_pdf_file(resume_file_obj)
        elif file_type == "docx":
            resume_text = extract_text_from_docx_file(resume_file_obj)
        else:
            raise ValueError("Unsupported file type")

    resume_text = prepare_resume_content(resume_text)
    job_desc = prepare_job_description(job_desc)

    # Run the LLM chain
    chain = get_resume_screener_chain()
    # --- Rate limit: 14 requests per minute ---
    RATE_LIMIT_SECONDS = 60 / 14  # ~4.29 seconds
    start_time = time.time()
    result_text = chain.invoke({
        "resume_content": resume_text,
        "job_description": job_desc
    })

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
                             skills, interview_questions,field,institution, github_links, linkedin_links, original_resume_link) # CHANGE: Pass original_resume_link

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
        "linkedin_links": linkedin_links,
        "original_resume_link": original_resume_link # CHANGE: Update state with the link
    })

    return state

# --- Step 5: Define State Schema and Graph ---
class ResumeScreeningState(TypedDict):
    uploaded_file_info: dict # CHANGE: Use dict to hold {"local_path": ..., "drive_link": ...}
    # file_type: str # This is now derived inside the node, so removed
    job_description: str
    sheety_url: Optional[str]
    name: Optional[str]
    score: Optional[int]
    green_flags: Optional[str] # Restored to original type as per "no other changes"
    red_flags: Optional[str] # Restored to original type as per "no other changes"
    date: Optional[str]
    timestamp: Optional[str]
    skills: Optional[str] # Restored to original type as per "no other changes"
    interview_questions: Optional[str] # Restored to original type as per "no other changes"
    field : Optional[str]
    institution: Optional[str]
    github_links: Optional[str] # Restored to original type as per "no other changes"
    linkedin_links: Optional[str] # Restored to original type as per "no other changes"
    original_resume_link: Optional[str] # CHANGE: New field for the resume link
    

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

    # Initialize session state for resume_files_info and results if not exist
    if "resume_files_info" not in st.session_state: # CHANGE: Renamed session state variable
        st.session_state.resume_files_info = [] # Now stores list of dicts {"local_path": ..., "drive_link": ...}
    if "results" not in st.session_state:
        st.session_state.results = []
    if "processed" not in st.session_state:
        st.session_state.processed = False
    if "uploaded" not in st.session_state:
        st.session_state.uploaded = False


    if not st.session_state.processed:
        st.session_state.results = []
        st.session_state.resume_files_info = [] # CHANGE: Reset for new session
    
        if upload_choice == "Local Folder":
            resume_dir = st.text_input("📁 Enter the full path to the local folder where resumes are present")
            if resume_dir and os.path.isdir(resume_dir):
                resume_paths = list(pathlib.Path(resume_dir).glob("*.pdf")) + \
                             list(pathlib.Path(resume_dir).glob("*.docx"))
                # CHANGE: Store as list of dicts, with drive_link as None for local files
                st.session_state.resume_files_info = [{"local_path": str(p), "drive_link": None} for p in resume_paths]
            elif resume_dir:
                st.error("❌ The provided folder path is invalid or doesn't exist.")

        elif upload_choice == "Google Drive Folder":
            drive_link = st.text_input("🔗 Paste Google Drive Folder Link where resumes are present")
            temp_dir = "drive_downloads"
            os.makedirs(temp_dir, exist_ok=True)
            if drive_link:
                try:
                    # CHANGE: list_and_download_drive_resumes now returns list of dicts
                    st.session_state.resume_files_info = list_and_download_drive_resumes(drive_link, temp_dir) 
                except Exception as e:
                    st.error(f"❌ Failed to fetch resumes: {e}")

    if st.session_state.resume_files_info and job_description and not st.session_state.processed: # CHANGE: Use resume_files_info
        st.session_state.processed = True 
        graph = get_resume_screening_graph()
        
        for file_info in st.session_state.resume_files_info: # CHANGE: Iterate over file_info dictionaries
            resume_path = file_info["local_path"] # CHANGE: Extract local path
            
            # The 'file_ext' is not explicitly needed here for 'open', it's derived in the node.
            # However, the graph.invoke needs file_info dictionary.
            st.info(f"📝 Processing: {os.path.basename(resume_path)}")
            with st.spinner("🧠 Screening resume..."):
                result = graph.invoke({
                    "uploaded_file_info": file_info, # CHANGE: Pass the whole dict
                    "job_description": job_description,  
                })
            st.session_state.results.append(result)
            st.success(f"✅ Resume processed: {result['name']} (Score: {result['score']})")
            st.divider()

        
        finalize_excel_formulas() # This remains as per your original request
        st.success("🎉 All resumes processed and saved!")
        
    
    if st.session_state.results and st.session_state.processed and upload_to_drive_path and not st.session_state.uploaded:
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

        
    elif job_description:
        st.warning("⚠️ No resumes found. Please check the folder path or Drive link.")

# ---------- Run App ----------
run_resume_screening_app()
