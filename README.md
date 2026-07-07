# 📄 ResumeParseAI — AI-Powered Resume Screener 🚀

An automated resume screening application that intelligently parses, evaluates, and ranks resumes using **AI-powered scoring** (Google Gemini or local Ollama). Built with **LangGraph**, **Streamlit**, and **Google Cloud integration**, this tool scores candidates, generates interview questions, and outputs results directly to Google Sheets.

---

## ✨ What This Does

**ResumeParseAI** automates resume screening by:

- 🤖 **AI-Powered Scoring**: Uses Google Gemini Pro (or local Ollama) to evaluate resumes against job descriptions
- 📄 **Multi-Format Support**: Processes PDF and DOCX resume files
- 📊 **Batch Processing**: Screen 5-100+ resumes in a single workflow
- 📤 **Direct to Google Sheets**: Results automatically upload and sort by score
- 🔗 **Google Drive Integration**: Pull resumes directly from Google Drive folders
- 💾 **Local & Cloud**: Excel export + Google Sheets storage
- ⚡ **No Rate Limits**: Optional local Ollama inference (unlimited processing)

---

## 🏗️ Architecture

```
┌─────────────────────────────────────────────────────────────┐
│                    RESUME SOURCE                            │
│  Local Folder (*.pdf, *.docx)  OR  Google Drive Folder      │
└──────────────────────┬──────────────────────────────────────┘
                       │
┌──────────────────────▼──────────────────────────────────────┐
│                  TEXT EXTRACTION                            │
│  PyPDF2 (PDF) / python-docx (DOCX)                          │
└──────────────────────┬──────────────────────────────────────┘
                       │
┌──────────────────────▼──────────────────────────────────────┐
│              AI EVALUATION (LLM)                            │
│  Google Gemini Pro  OR  Ollama (Local)                      │
│  ✓ Score (0-100)    ✓ Skills      ✓ Interview Questions   │
│  ✓ Green Flags      ✓ LinkedIn    ✓ GitHub Links          │
│  ✓ Red Flags        ✓ Institution ✓ Field of Study        │
└──────────────────────┬──────────────────────────────────────┘
                       │
┌──────────────────────▼──────────────────────────────────────┐
│                OUTPUT PIPELINE                              │
│  Excel (.xlsx)  →  Google Sheets  →  Sorted by Score      │
└─────────────────────────────────────────────────────────────┘
```

---

## 📋 Features

| Feature          | Details                                 |
| ---------------- | --------------------------------------- | -------------------- |
| **Resume Input** | Local folder OR Google Drive folder     |
| **File Support** | PDF (.pdf) and DOCX (.docx)             |
| **AI Models**    | Google Gemini Pro 2.0 OR Ollama (local) |
| **Scoring**      | 0-100 scale with green/red flags        |
| **Interview Q**  | Auto-generated based on resume          |
| **Batch Size**   | 1-100+ resumes per session              |
| **Output**       | Excel + Google Sheets (auto-sorted)     |
| **Rate Limit**   | Gemini: 60 req/min                      | Ollama: Unlimited    |
| **Cost**         | Gemini: Free tier available             | Ollama: Free (local) |

---

## 🔧 System Requirements

- **Python**: 3.8 or higher
- **OS**: Windows, macOS, or Linux
- **Internet**: Required (for Google Cloud / Gemini API)
- **Storage**: ~500MB (for dependencies + temp files)
- **Google Account**: For Google Cloud setup + OAuth

---

## ⚙️ Setup Instructions

### Step 0: Clone Repository

```bash
git clone https://github.com/Rahul-259/Resumeparse.git
cd resumeparse
```

---

## 🔑 PART A: Google Cloud Project Setup

This is required for Google Drive / Google Sheets integration. Follow **all** steps even if using Ollama for LLM.

### A1: Create Google Cloud Project

**What this does**: Creates an isolated environment for your app's Google permissions.

1. Go to [Google Cloud Console](https://console.cloud.google.com)
2. Click the **Project** dropdown at the top
3. Click **NEW PROJECT**
4. Enter name: `ResumeParseAI` (or your choice)
5. Click **CREATE**
6. Wait for project to be created (1-2 minutes)
7. **Select the project** from the dropdown (make sure it's active)

**Verify**: You should see your project name in the top header.

---

### A2: Enable Required APIs

**What this does**: Gives your app permission to access Google Drive and Google Sheets.

#### Enable Google Drive API:

1. In Cloud Console, search for **"Google Drive API"**
2. Click **Google Drive API**
3. Click **ENABLE**
4. Wait for it to enable (30 seconds)

#### Enable Google Sheets API:

1. Search for **"Google Sheets API"**
2. Click **Google Sheets API**
3. Click **ENABLE**
4. Wait for it to enable

#### Optional - Enable Generative Language API (if using Gemini):

1. Search for **"Generative Language API"**
2. Click **Generative Language API**
3. Click **ENABLE**

**Verify**: All three APIs show "Enabled" under your project.

---

### A3: Create OAuth 2.0 Credentials

**What this does**: Creates authentication for your app to access Google Drive/Sheets on your behalf.

1. In Cloud Console, go to **APIs & Services > Credentials**
2. Click **+ CREATE CREDENTIALS** (blue button, top)
3. Select **OAuth client ID**
4. You might see: "OAuth consent screen must be set up first"
   - Click **CONFIGURE CONSENT SCREEN**
   - Select **External** (unless you're in an organization)
   - Click **CREATE**
5. Fill in the consent screen:
   - **App name**: `ResumeParseAI`
   - **User support email**: Your email
   - **Developer contact**: Your email
   - Click **SAVE AND CONTINUE**
6. Skip scopes (click **SAVE AND CONTINUE**)
7. Add test users:
   - Click **ADD USERS**
   - Add your Gmail address (and team emails if applicable)
   - Click **SAVE AND CONTINUE**
8. Review and click **BACK TO DASHBOARD**

#### Now Create the Credentials:

1. Go back to **APIs & Services > Credentials**
2. Click **+ CREATE CREDENTIALS > OAuth client ID**
3. Select **Application type**: **Desktop app**
4. Enter name: `ResumeParseAI-Desktop`
5. Click **CREATE**
6. Click **DOWNLOAD** (or the download icon)
7. Save the file as **`client_secrets.json`** in your project root directory

**Verify**: You have `client_secrets.json` in your project folder (same level as `app.py`).

---

## 🔓 PART B: AI Model Setup

Choose **ONE** option:Ollama (local) prefrably or Google Gemini .

---

## 🌐 Option B1: Google Gemini Pro (Cloud-Based)

**Use this if**: You want cloud-based AI with no local setup.

### Step B1-1: Get Gemini API Key

**What this does**: Allows your app to call Google's Gemini LLM.

1. Go to [Google AI Studio](https://aistudio.google.com/app/apikeys)
2. Click **Create API Key**
3. Select your **Google Cloud Project** (ResumeParseAI)
4. Click **Create API key in Google Cloud Console**
5. Copy the API key shown (long string)
6. **Keep it safe** — don't share it!

### Step B1-2: Create `.env` File

**What this does**: Stores your API key securely without hardcoding.

1. In your project root, create a file named **`.env`**
2. Add these lines:

```env
# LLM Configuration


# using Ollama
OLLAMA_MODEL=llama3.1:8b
OLLAMA_BASE_URL=http://localhost:11434
MODEL_PROVIDER= ollama
# preferred would be ollama
GOOGLE_API_KEY=paste_your_api_key_here
GEMINI_MODEL=gemini-2.0-flash-lite
```

3. **Replace** `paste_your_api_key_here` with your actual Gemini API key
4. Save the file

**Verify**:

```bash
cat .env
# Should show your API key (masked if pasted correctly)
```

**Cost**: Gemini Free tier allows ~60 requests/minute. No credit card needed for testing.

---

## 💻 Option B2: Ollama (Local, No Rate Limits)

**Use this if**: You want unlimited processing without cloud costs or rate limits.

### Step B2-1: Install Ollama

1. Download from [ollama.ai](https://ollama.ai)
2. Install for your OS:
   - **Windows**: Run installer, follow prompts
   - **macOS**: Drag to Applications folder
   - **Linux**: `curl -fsSL https://ollama.ai/install.sh | sh`

### Step B2-2: Download a Model

Open Terminal/Command Prompt and run:

```bash
ollama pull llama3.1:8b
```

This downloads ~4.7GB. Grab a coffee ☕ (takes 5-10 minutes depending on internet speed).

### Step B2-3: Start Ollama Server

In a **separate terminal** (keep it running), type:

```bash
ollama serve
```

You should see output like:

```
listening on 127.0.0.1:11434
```

**Leave this terminal open** while running the app.

### Step B2-4: Update `.env` File

```env template
# LLM Configuration
MODEL_PROVIDER=ollama
OLLAMA_MODEL=llama3.1:8b
OLLAMA_BASE_URL=http://localhost:11434

# Optional - Gemini (if you want to switch later)
GOOGLE_API_KEY=your_key_here
GEMINI_MODEL=gemini-2.0-flash-lite
```

**Verify**: In your browser, visit `http://localhost:11434` — should show "Ollama is running".

---

## 📦 PART C: Install Dependencies

### Step C1: Create Virtual Environment

```bash
# macOS / Linux
python3 -m venv env
source env/bin/activate

# Windows
python -m venv env
env\Scripts\activate
```

You should see `(env)` at the start of your terminal prompt.

### Step C2: Install Python Packages

```bash
pip install --upgrade pip
pip install -r requirements.txt
```

**What gets installed**:

- `streamlit` — Web UI framework
- `langchain`, `langchain-google-genai` — LLM integration
- `pandas`, `openpyxl` — Excel handling
- `PyPDF2`, `python-docx` — Document parsing
- `google-auth-oauthlib`, `gspread` — Google integration
- `python-dotenv` — Environment variable management

**Time**: 2-5 minutes depending on internet speed.

---

## 🎯 Folder Structure

After setup, your project should look like:

```
resume-parse-ai/
├── app.py                          # Main Streamlit app (use this!)
├── resumeparse_path_fixed.py       # Alternative app (with path validation)
├── resumeparse_final_fixed.py      # Alternative app (basic)
├── .env                            # Your API key (created in Step B)
├── client_secrets.json             # Google OAuth credentials (from Step A3)
├── requirements.txt                # Python dependencies
├── README.md                       # This file
├── drive_downloads/                # Temp folder (auto-created)
├── resume_results_YYYY-MM-DD.xlsx  # Output Excel (auto-created)

```

---

## 🚀 Running the App

### Terminal 1: Start Ollama (if using Ollama)

```bash
ollama serve
# Keep this running in the background
```

### Terminal 2: Run Streamlit App

```bash
# Make sure (env) is active
streamlit run app.py
```

Your browser should open to `http://localhost:8501`.

---

## 📖 Using the App

### Workflow:

1. **Job Description** (📌)
   - Paste the job posting or requirements
   - The LLM uses this to score resumes

2. **Resume Source** (📁)
   - **Local Folder**: Paste full path to your resumes folder
     - Windows: `C:\Users\John\Documents\Resumes`
     - Mac: `/Users/john/Documents/Resumes`
     - Linux: `/home/john/Documents/Resumes`
   - **Google Drive**: Paste folder link
     - Right-click folder in Drive → Share → Copy link
     - Format: `https://drive.google.com/drive/folders/1abc...xyz`

3. **Load Resumes** (🔍)
   - Click button to find and load PDF/DOCX files
   - Should show: `✅ Found X resume(s):`

4. **Process** (🚀)
   - Click to start AI evaluation
   - Watch progress bar
   - Each resume: Extract text → Send to LLM → Parse JSON → Save

5. **Google Sheets** (📤)
   - Paste Google Drive folder link or existing Sheet link
   - Enter sheet name (e.g., "Candidates")
   - Results auto-upload and sort by score

### Expected Output:

Google Sheet with columns:

```
Name | Score | Green Flags | Red Flags | Skills | Interview Q | GitHub | LinkedIn | Field | Institution
```

---

## 🐛 Troubleshooting

### Error: "Missing client_secrets.json"

**Fix**: Did you download it in Step A3? Check it's in project root.

### Error: "GOOGLE_API_KEY is missing"

**Fix**: Check `.env` file exists and has your Gemini key (Step B1-2).

### Error: "Folder path is invalid or doesn't exist"

**Fix**:

- Use **full absolute path** (not relative)
- Windows: `C:\Users\...` (not `./Resumes`)
- Mac: `/Users/...` (not `~/Documents/...`)
- See `INSTANT_FIX.md` for detailed path help

### Error: "Ollama is not reachable"

**Fix**:

- Is Terminal 1 still running `ollama serve`?
- Check `http://localhost:11434` in browser
- Restart: `ollama serve`

### Error: "Extra data: line 34 column 1"

**Fix**: This is fixed in `resumeparse_path_fixed.py` and `resumeparse_final_fixed.py`. Use those instead of old version.

### Error: "Invalid sheet link"

**Fix**:

- Google Drive folder: `https://drive.google.com/drive/folders/...`
- Google Sheet: `https://docs.google.com/spreadsheets/d/.../edit`
- Not: Google Docs, locked folders, or plain IDs

---

## ⚙️ Configuration Options

### `.env` File Reference

```env
# Required: Choose ONE
MODEL_PROVIDER=ollama         # ollama


# Ollama Setup (if MODEL_PROVIDER=ollama)
OLLAMA_MODEL=llama3.1:8b
OLLAMA_BASE_URL=http://localhost:11434
```

### Switch Between Gemini and Ollama:

```env

# To use Ollama:
MODEL_PROVIDER=ollama

# APIs configured, switch at will
```

---

## 📊 Performance

| Provider   | Speed           | Cost        | Setup  | Rate Limit |
| ---------- | --------------- | ----------- | ------ | ---------- |
| **Gemini** | 3-5 sec/resume  | Free (tier) | Cloud  | 60 req/min |
| **Ollama** | 5-15 sec/resume | $0          | 5 mins | Unlimited  |

**Recommended**:

- **Testing**: Gemini (no setup, free)
- **Batch Processing**: Ollama (unlimited)
- **Production**: Mix both (Gemini for demos, Ollama for bulk)

---

## 🔒 Security & Privacy

- ✅ `.env` file is **not** committed to git
- ✅ `client_secrets.json` is **not** committed to git
- ✅ Add both to `.gitignore`:

```gitignore
.env
client_secrets.json
drive_downloads/
resume_results_*.xlsx
```

- ✅ Google Sheets results are **shareable** with team
- ✅ API keys are stored locally only

---

## 📁 File Descriptions

| File                         | Purpose                                            |
| ---------------------------- | -------------------------------------------------- |
| `resumeparse_path_fixed.py`  | **RECOMMENDED**: Main app with smart path handling |
| `resumeparse_final_fixed.py` | Alternative: Simpler path handling                 |
| `app.py`                     | Symlink to one of the above (your choice)          |
| `.env`                       | API keys & config (you create this)                |
| `client_secrets.json`        | Google OAuth creds (from Step A3)                  |
| `requirements.txt`           | Python dependencies                                |

---

## 🤝 For Organization Users

If you're in a Google Workspace organization:

1. Your admin might need to approve the OAuth app
2. Use your **organization email** for all Google setup
3. Test user emails should be **@yourorg.com**
4. Google Sheet results stay within org (if configured)

**Ask your Google Workspace admin to**:

- Enable Drive API for your app
- Enable Sheets API for your app
- Allow OAuth consent screen for external users (if needed)

---

## 🆘 Getting Help

### Common Fixes:

```bash
# Clear Streamlit cache
rm -rf ~/.streamlit

# Reactivate virtual environment
source env/bin/activate  # macOS/Linux
env\Scripts\activate     # Windows

# Reinstall dependencies
pip install --upgrade -r requirements.txt

# Restart app
streamlit run app.py
```

---

## 📈 Next Steps

### Day 1: Setup ✅

- [ ] Google Cloud project created
- [ ] APIs enabled
- [ ] OAuth credentials saved
- [ ] Gemini/Ollama configured
- [ ] App runs without errors

### Day 2: Test ✅

- [ ] Process 1-2 test resumes
- [ ] Verify no JSON parsing errors
- [ ] Upload to Google Sheet
- [ ] Check results are sorted by score

### Day 3: Production ✅

- [ ] Process full batch (10-50+ resumes)
- [ ] Review scores and flags
- [ ] Add manual evaluation scores
- [ ] Schedule interviews with top candidates

---

## 🎯 What's Included (Fixes & Features)

✅ **Robust JSON Parsing**: Handles extra text after JSON
✅ **Smart Path Validation**: Works with spaces, expands home dirs
✅ **Google Sheets Upload**: Auto-creates sheets, appends data
✅ **Batch Processing**: Score 100+ resumes in one session
✅ **Progress Tracking**: Real-time status and progress bar
✅ **Gemini + Ollama**: Choose your AI provider
✅ **Error Messages**: Clear, helpful debugging info
✅ **Complete Docs**: Setup guides, troubleshooting, examples

---

## 📝 License

**All Rights Reserved.** Unauthorized use, distribution, or modification of this codebase is prohibited without prior written permission.

---

## 🚀 Ready to Screen Resumes?

```bash
# 1. Activate environment
source env/bin/activate  # macOS/Linux
# OR
env\Scripts\activate     # Windows

# 2. Start Ollama (if using)
ollama serve

# 3. Run app (new terminal)
streamlit run app.py

# 4. Open browser to http://localhost:8501
# 5. Paste job description → Select resumes → Process → Upload!
```

**Happy screening!** 🎉
