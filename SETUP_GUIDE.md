# ResumeParseAI — Complete Setup Guide

A step-by-step guide to get ResumeParseAI running from scratch.

---

## Prerequisites

Before starting, make sure you have:

- **Windows, macOS, or Linux** computer
- **Python 3.9+** installed ([download here](https://www.python.org/downloads/))
- **Internet connection**
- **A Google account** (for Gmail/Drive)

---

## Step 1: Install Python

### Windows
1. Go to [python.org/downloads](https://www.python.org/downloads/)
2. Download Python 3.10 or 3.11 (not 3.13 — some packages may not support it yet)
3. Run the installer
4. **IMPORTANT**: Check **"Add Python to PATH"** at the bottom of the installer
5. Click **Install Now**

### macOS
```bash
brew install python@3.11
```
Or download from [python.org](https://www.python.org/downloads/).

### Linux (Ubuntu/Debian)
```bash
sudo apt update
sudo apt install python3 python3-pip python3-venv -y
```

### Verify installation
Open a terminal/command prompt and run:
```bash
python --version
```
You should see: `Python 3.10.x` or `Python 3.11.x`

---

## Step 2: Extract the Project

1. Unzip the `ResumeParseAI.zip` file anywhere on your computer
2. Open a terminal/command prompt inside that folder

---

## Step 3: Create a Virtual Environment

### Windows (CMD or PowerShell)
```bash
python -m venv venv
venv\Scripts\activate
```

### macOS / Linux
```bash
python3 -m venv venv
source venv/bin/activate
```

You should see `(venv)` appear in your terminal prompt.

---

## Step 4: Install Dependencies

Make sure your virtual environment is activated, then run:

```bash
pip install --upgrade pip
pip install -r requirements.txt
```

This will install all required packages:
- **streamlit** — Web UI
- **langchain**, **langchain_google_genai**, **langgraph** — LLM + workflow
- **PyPDF2**, **python-docx** — Resume file parsing
- **pandas**, **numpy**, **openpyxl** — Excel/data handling
- **gspread**, **gspread_formatting** — Google Sheets
- **python-dotenv** — Environment variables
- **google-auth-oauthlib**, **google-api-python-client**, **pydrive2** — Google APIs

---

## Step 5: Get a Gemini API Key

This app uses Google's **Gemini AI** to screen resumes. You need a free API key.

1. Go to [Google AI Studio](https://aistudio.google.com/apikey)
2. Sign in with your Google account
3. Click **"Create API Key"**
4. Select a Google Cloud project (or create one)
5. Copy the generated API key (looks like `AIzaSy...`)

---

## Step 6: Set Up Your `.env` File

1. In the project folder, find the file named **`.env.template`**
2. Rename it to **`.env`**
3. Open `.env` in a text editor (Notepad works)
4. Replace `your_gemini_api_key_here` with the API key from Step 5

**Example `.env` file:**
```
GOOGLE_API_KEY=AIzaSyD1234567890abcdefghijklmnop
```

---

## Step 7: Set Up Google OAuth Credentials (for Drive & Sheets)

This step is needed if you want to:
- Fetch resumes from Google Drive
- Upload results to Google Sheets

### 7.1 Create a Google Cloud Project
1. Go to [Google Cloud Console](https://console.cloud.google.com/)
2. Click the project dropdown at the top → **New Project**
3. Give it a name (e.g., `ResumeParseAI`) → **Create**

### 7.2 Enable Required APIs
1. In your project, go to **"APIs & Services" → "Library"**
2. Search for and enable:
   - **Google Drive API**
   - **Google Sheets API**
3. (Optional but recommended) Search for and enable:
   - **Generative Language API** (for Gemini)

### 7.3 Create OAuth 2.0 Credentials
1. Go to **"APIs & Services" → "Credentials"**
2. Click **"+ Create Credentials"** → **"OAuth client ID"**
3. If prompted, configure the **OAuth consent screen**:
   - User Type: **External**
   - App name: `ResumeParseAI`
   - Your email address
   - Save and continue (you can skip scopes and test users for now)
4. Back in **Credentials**, click **"+ Create Credentials"** → **"OAuth client ID"**
5. Application type: **"Desktop app"**
6. Name: `ResumeParseAI Desktop`
7. Click **Create**
8. Click **"Download JSON"**
9. Rename the downloaded file to **`client_secrets.json`**
10. Place it in the **project root folder** (where `requirements.txt` is)

---

## Step 8: Run the App

### 8.1 Make sure your virtual environment is activated

**Windows:**
```bash
venv\Scripts\activate
```

**macOS/Linux:**
```bash
source venv/bin/activate
```

### 8.2 Launch the app

**Option A — Full version (recommended):**
```bash
streamlit run agents/resume_screening_agent.py
```

**Option B — Older/simpler version:**
```bash
streamlit run app.py
```

### 8.3 Open in browser

Streamlit will automatically open a browser window at:
```
http://localhost:8501
```

---

## Step 9: Using the App

1. **Paste a Job Description** — Enter the ML/AI role description
2. **Choose Resume Source:**
   - **Local Folder:** Enter the full folder path on your computer (e.g., `C:\Users\YourName\Resumes` or `/Users/yourname/Resumes`)
   - **Google Drive Folder:** Paste a Google Drive folder link (must contain `.pdf` or `.docx` files)
3. **Enter Sheet Name** (e.g., `Screening Results`) — this will be the tab name in Google Sheets
4. **Enter Google Drive Upload Path** — paste the link of the Google Drive folder where results should be saved
5. The app will:
   - Process all resumes one by one (no limit — works with 100+ resumes)
   - Show each candidate's name and score in real time
   - Save all results to an Excel file and then to Google Sheets
   - Show a clickable link to the sheet

**Note on speed:** The free Gemini tier allows ~14 requests/minute, so 100 resumes takes about 7 minutes. Results are saved as each resume finishes, so you won't lose progress if something fails.

**First-time Google auth:** You'll be prompted to log into your Google account and grant permissions (Drive + Sheets access).

### What gets created automatically in Google Sheets

You don't need to manually create any columns, sheets, or formatting — the app handles everything:

**Spreadsheet:** Created in your Drive folder as "Resume Results" (reused on subsequent runs)

**Sheet tab:** Named whatever you typed in the "sheet name" box

**Columns** (auto-generated, in order):
| Column | Description |
|--------|-------------|
| name | Candidate name |
| score | LLM-generated score (0–100) |
| Resume Link | Clickable link back to the original file (only for Drive-sourced resumes) |
| green_flags | Strengths identified from resume |
| red_flags | Weaknesses or concerns |
| date / timestamp | When it was processed |
| skills | Extracted skills |
| interview_questions | Conceptual questions for interview |
| field / institution | Academic/current details |
| github_links / linkedin_links | Profile URLs |
| Analytical / Communication / Resume questions score / Python / ML/DL/LLM | Sub-scores (set to 0 — you fill these in manually after review) |
| Total Score | Auto-calculated via `=SUM(...)` formula |
| before interview remarks / first interview remarks / final interview remarks | Free-text columns for interview notes |
| Qualified for first round / Qualified for second round | Dropdowns with **Yes / No / Maybe** + green/red/yellow color coding |

**So you just paste a Drive folder link, pick a sheet name, hit go — and it's all set up for you.**

---

## Step 10: (Optional) Upload Excel to Google Sheets Later

If you run the app using resumes from a local folder and already have the Excel file (`resume_results_YYYY-MM-DD.xlsx`), you can upload it to Google Sheets separately:

```bash
streamlit run agents/drive_uploader.py
```

---

## Troubleshooting

### `Python is not recognized as an internal or external command`
- Python is not in your PATH. Reinstall Python and check **"Add Python to PATH"**

### `pip install -r requirements.txt` fails
- Try: `pip install --upgrade pip` first
- On Windows, you may need Microsoft C++ Build Tools for some packages
- Install from: [visualstudio.microsoft.com/visual-cpp-build-tools/](https://visualstudio.microsoft.com/visual-cpp-build-tools/)

### `ModuleNotFoundError: No module named 'streamlit'`
- Your virtual environment is not activated
- Run `venv\Scripts\activate` (Windows) or `source venv/bin/activate` (macOS/Linux)

### `GOOGLE_API_KEY` not found / None error
- Check that `.env` exists in the project root (not `.env.template`)
- Check that `GOOGLE_API_KEY=...` has no spaces around the `=`
- Restart the app after editing `.env`

### `client_secrets.json` not found
- Make sure the file is named exactly `client_secrets.json`
- It must be in the same folder as `requirements.txt`

### Google login says "App not verified" or "unsupported"
- This is normal for personal projects
- Click **"Advanced"** → **"Go to ResumeParseAI (unsafe)"** to proceed
- Or add your email as a **Test User** in the Google Cloud Console OAuth consent screen

### `403` or `Access Not Configured` errors
- You haven't enabled the Google Drive API or Google Sheets API in Step 7.2
- Go back to Google Cloud Console and check they're enabled

### `Rate limit` errors
- The app limits itself to 14 requests/minute (Gemini's free tier limit)
- If you have a paid tier, you can increase this in `agents/resume_screening_agent.py` (look for `RATE_LIMIT_SECONDS`)

### Resumes not being found
- Files must be `.pdf` or `.docx`
- The folder path must be an **absolute path** (e.g., `C:\Users\Name\Resumes`, not `.\Resumes`)

---

## File Structure

After setup, your project should look like:

```
ResumeParseAI/
├── agents/
│   ├── resume_screening_agent.py   Main app (Streamlit)
│   └── drive_uploader.py           Standalone Google Sheets uploader
├── app.py                          Older version of the app
├── requirements.txt                Python dependencies
├── README.md                       Project overview
├── SETUP_GUIDE.md                  This guide
├── run_scripts.txt                 Quick run commands
├── client_secrets.json             Google OAuth credentials (you create this)
├── .env                            Your API key (you create this)
├── .env.template                   Template for .env
├── code.txt                        Code snippets (reference)
└── job_description.txt             Sample job description
```

---

## Quick Start Checklist

- [ ] Python installed (`python --version`)
- [ ] Virtual environment created and activated
- [ ] `pip install -r requirements.txt` done
- [ ] Gemini API key obtained from [Google AI Studio](https://aistudio.google.com/apikey)
- [ ] `.env` file created with your API key
- [ ] Google Cloud Project created
- [ ] Google Drive API + Google Sheets API enabled
- [ ] `client_secrets.json` downloaded and placed in project root
- [ ] App launches with `streamlit run agents/resume_screening_agent.py`
- [ ] Browser opens to `http://localhost:8501`
- [ ] Can paste job description and process resumes

---

**Enjoy ResumeParseAI!**
