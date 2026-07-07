# 📄 ResumeParseAI — AI-Powered Resume Screener 🚀

An automated resume screening tool built using **LangGraph**, **Streamlit**, and **LLM-based evaluation** (Gemini Pro). This application intelligently parses and evaluates resumes, scores them using a rubric, and stores results in Excel or Google Sheets.

---

## ✨ Overview

**ResumeParseAI** streamlines the resume screening process by integrating:

- 🤖 LLM-based intelligent evaluation (Google Gemini Pro via LangChain)
- 📄 Resume text extraction from PDF/DOCX files
- 📤 Output delivery via `.xlsx` and Google Sheets
- 🌐 Google Drive integration for fetching resumes

The system is built using a modular LangGraph state machine architecture with clean state transitions, branching logic, and external integrations.

---

## 🧠 Architecture Overview

```mermaid
graph TD
    A1[📁 Upload Resumes (Local)] --> B[🧾 Extract Text]
    A2[🔗 Fetch Resumes (Google Drive)] --> B
    B --> C[🤖 Evaluate with Gemini LLM]
    C --> D1[📄 Save to Excel (.xlsx)]
    D1 --> D2[📊 Upload to Google Sheets]
    D2 --> E[🧹 Cleanup (Optional)]
```

- **Dual Input Paths**: Local file upload & Google Drive folder ingestion  
- **LLM Evaluation Node**: Structured scoring, flagging, and question generation  
- **Output Path**: Saves `.xlsx` → uploads to Google Sheets → optional cleanup  

---

## 🏗️ Project Structure

```bash
resume-parse-ai/
├── agents/                     # LangGraph/LLM agent logic
├── run_scripts/                # Workflow and automation
├── app.py                      # Main Streamlit interface
├── job_description             # JD input for matching
├── client_secrets.json         # Google OAuth credentials
├── .env                        # Gemini API key
├── requirements.txt            # Python dependencies
├── README.md                   # You're reading it :)
```

---

## 🚀 Features

- ✅ Upload resumes via local file or Google Drive folder  
- ✅ Extract and clean text from PDF/DOCX  
- ✅ Score resumes using Gemini-based LLM logic  
- ✅ Auto-score via custom ML/DL/LLM rubric  
- ✅ Generate conceptual interview questions  
- ✅ Save results as `.xlsx` and upload to Google Sheets  
- ✅ Automatically apply scoring formulas  
- ✅ Optional cleanup after finalization  

---

## 💻 System Requirements

- Python ≥ 3.8  
- Google Cloud Project  
- Enabled APIs:  
  - Google Drive API  
  - Google Sheets API  
- Gemini API Key (from Google Generative AI)  
- `client_secrets.json` from Google Cloud Console  

---

## ⚙️ Setup Guide

### 🔁 Clone the Repository

```bash
git clone https://github.com/your-org/resume-parse-ai.git
cd resume-parse-ai
```

### 🐍 Create & Activate Virtual Environment

```bash
python -m venv env
source env/bin/activate      # macOS/Linux
# OR
env\Scripts\activate         # Windows
```

### 📦 Install Dependencies

```bash
pip install -r requirements.txt
```

---

## 🔑 Google Cloud Setup

### 1. Enable Required APIs

- Go to [Google Cloud Console](https://console.cloud.google.com)
- Select or create a project
- Enable the following:
  - Google Drive API
  - Google Sheets API

### 2. Create `client_secrets.json`

- Go to **APIs & Services > Credentials**
- Click **Create Credentials > OAuth client ID**
- Application Type: **Desktop App**
- Download the file and save it as `client_secrets.json` in your project root

### 3. Create API Key and Save `.env`

- Go to **Credentials > Create Credentials > API Key**
- Copy your API Key
- Create a file named `.env` and paste:

```env
GOOGLE_API_KEY=your_gemini_api_key_here
```

---

## ▶️ Running the App

```bash
streamlit run app.py
```

Make sure you’re authenticated with Google (it will prompt you to connect the account if needed).

---

## 🗃️ Google Drive Integration

- **Folder Access**: Ensure the Google Drive folder is shared with either:
  - Your authenticated email, or
  - Anyone with the link (for testing)
- **How it Works**:
  - The app extracts the folder ID from the URL using regex
  - Lists all `.pdf` and `.docx` files in that folder
  - Downloads them temporarily for processing

---

## 📈 Google Sheets Integration

- **Auth**: Uses `gspread` and `google-auth`
- **Sheet Handling**:
  - Automatically creates the spreadsheet if it doesn’t exist
  - Appends to or creates the specified worksheet/tab
  - Writes data from `.xlsx` to the sheet
- **Formula Application**:
  - Computes a `Total Score` column using built-in formulas like `=SUM(...)`
- **Access Control**:
  - Default: public writer access via link (can be customized)

---

## 🧠 LLM Evaluation Logic

- **Model**: `gemini-2.0-flash` via `ChatGoogleGenerativeAI`  
- **Pipeline**: LangChain → PromptTemplate → Gemini → OutputParser  
- **Outputs**:
  - `name`, `score`, `green_flags`, `red_flags`, `skills`,`interview_questions`, `field`, `institution`, `GitHub`, `LinkedIn` , `remarks`
  
- **Evaluation Highlights**:
  - Penalizes missing ML/DL/LLM projects
  - Prioritizes applied experience over certifications
  - Returns structured JSON

---

## 📤 Output Formats

- **Excel**: `.xlsx` via `openpyxl`
  - Auto-formatting
  - Sorting
  - Formula columns
- **Google Sheets**:
  - Converted from Excel
  - Inserted into user-specified tab
  - Finalized with score sorting

---

## 🧹 Finalization Logic

- Rows sorted by `score` (descending)
- `Total Score` calculated using formulas
- Temp folders like `drive_downloads/` are deleted after upload (if enabled)

---

## 📛 License

**All Rights Reserved.**  
Unauthorized use, distribution, or modification of this codebase is strictly prohibited without prior written permission from the author or organization.

---

