import streamlit as st
import pandas as pd
import os
from datetime import datetime
import gspread
from google_auth_oauthlib.flow import InstalledAppFlow
from googleapiclient.discovery import build
import numpy as np
import re

def col_num_to_letter(n):
    string = ""
    while n > 0:
        n, remainder = divmod(n - 1, 26)
        string = chr(65 + remainder) + string
    return string

def extract_folder_id(drive_url):
    match = re.search(r'/folders/([a-zA-Z0-9_-]+)', drive_url)
    return match.group(1) if match else None

def upload_excel_to_gsheet():
    
    st.subheader("📤 Upload Excel Data to Google Sheet")

    upload_choice = st.radio("Do you want to upload today's Excel data to Google Sheets?", ["No", "Yes"], index=0)

    if upload_choice == "Yes":
        st.markdown("🔐 You'll be asked to authenticate via Google.")

        today = datetime.today().strftime("%Y-%m-%d")
        default_filename = f"resume_results_{today}.xlsx"
        file_path = st.text_input("📁 Path to Excel file to upload:", value=default_filename)

        folder_url = st.text_input("📂 Enter Google Drive Folder URL to save the Sheet in:", value="")

        if st.button("📤 Upload Now"):
            if not os.path.exists("client_secrets.json"):
                st.error("Missing `client_secrets.json`. Please place it in your app directory.")
                return

            if not os.path.exists(file_path):
                st.error("Excel file not found. Please check the path.")
                return

            folder_id = extract_folder_id(folder_url)
            if not folder_id:
                st.error("Invalid folder URL. Please enter a valid Google Drive folder link.")
                return

            try:
                df = pd.read_excel(file_path)
                df = df.replace([np.inf, -np.inf], "")
                df = df.fillna("")

                SCOPES = [
                    "https://www.googleapis.com/auth/spreadsheets",
                    "https://www.googleapis.com/auth/drive"
                ]

                flow = InstalledAppFlow.from_client_secrets_file('client_secrets.json', scopes=SCOPES)
                creds = flow.run_local_server(port=0)
                client = gspread.authorize(creds)

                drive_service = build('drive', 'v3', credentials=creds)

                sheet_title = f"Resume Results {today}"
                spreadsheet = client.create(sheet_title)

                spreadsheet.share(None, perm_type='anyone', role='writer')

                file_id = spreadsheet.id
                file = drive_service.files().get(fileId=file_id, fields='parents').execute()
                previous_parents = ",".join(file.get('parents'))

                drive_service.files().update(
                    fileId=file_id,
                    addParents=folder_id,
                    removeParents=previous_parents,
                    fields='id, parents'
                ).execute()

                sheet = spreadsheet.get_worksheet(0)
                sheet.clear()
                sheet.update([df.columns.values.tolist()] + df.values.tolist())

                headers = df.columns.tolist()

                try:
                    col_analytical = headers.index("Analytical") + 1
                    col_communication = headers.index("Communication") + 1
                    col_resume_questions = headers.index("Resume questions score") + 1
                    col_python = headers.index("Python") + 1
                    col_mldllm = headers.index("ML/DL/LLM") + 1
                    total_col_index = headers.index("Total Score") + 1
                except ValueError as ve:
                    st.warning(f"Column not found: {ve}")
                    total_col_index = None

                if total_col_index:
                    num_rows = len(df)
                    for i in range(2, num_rows + 2):
                        formula = f"=SUM({col_num_to_letter(col_analytical)}{i}:{col_num_to_letter(col_mldllm)}{i})"
                        sheet.update_cell(i, total_col_index, formula)

                sheet_url = f"https://docs.google.com/spreadsheets/d/{spreadsheet.id}"
                st.success("✅ Upload complete!")
                st.markdown(f"[🔗 Open Google Sheet]({sheet_url})")
                close_now = st.radio("Do you want to close this?", ["No", "Yes"], index=0)

                if close_now == "No":
                    st.info("👋 Okay, the app will now close. Thank you!")
                    st.stop()

            except Exception as e:
                st.error(f"❌ Upload failed: {e}")
                st.exception(e)

if __name__ == "__main__":
    upload_excel_to_gsheet()
