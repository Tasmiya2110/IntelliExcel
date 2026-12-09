# 📊 IntelliExcel

> An AI-powered Excel utility that **generates** and **analyzes** spreadsheets from natural language using **Google Gemini**.

![Python](https://img.shields.io/badge/Python-3.10+-3776AB?logo=python&logoColor=white)
![Flask](https://img.shields.io/badge/Flask-3.x-000000?logo=flask&logoColor=white)
![Gemini](https://img.shields.io/badge/Google-Gemini-4285F4?logo=google&logoColor=white)
![License](https://img.shields.io/badge/License-MIT-green)

IntelliExcel is a Final Year Project (FYP) that lets you **describe an Excel file in plain English** and get a fully populated `.xlsx` back — or **upload an existing workbook** and receive an AI-generated analysis with trends, outliers, and insights.

---

## ✨ Features

### 🪄 Generate Mode
- Type a prompt like *"Create a budget sheet with Category, Planned, Actual, Difference and 12 rows"*
- Gemini interprets it into a **structured JSON schema** (via Pydantic)
- Backend builds a styled `.xlsx` file with headers, number formatting, and sample data
- File is streamed back to the browser and downloaded automatically
- Download history stored in `localStorage`

### 🔍 Analyze Mode
- Upload an existing `.xlsx` file
- Data is parsed with **Pandas** (first 10 rows + summary stats sent as context)
- Gemini returns a Markdown-formatted analysis: trends, anomalies, data quality, and answers to your custom questions

### 🎨 UI
- Dark-themed, responsive dashboard
- Live status indicator with loading / success / error states
- Prompt examples to get started instantly
- Recent downloads panel

---

## 🛠 Tech Stack

| Layer | Technology |
| --- | --- |
| **Backend** | Python 3.10+, Flask, Flask-CORS |
| **AI / LLM** | Google Gemini (`gemini-2.5-flash`) via `google-genai` |
| **Schema Validation** | Pydantic v2 |
| **Excel Engine** | `openpyxl` (write), `pandas` (read) |
| **Frontend** | HTML5, CSS3, Vanilla JS |
| **Icons & Fonts** | Font Awesome, Inter (Google Fonts) |

---

## 📋 Prerequisites

- **Python 3.10+**
- A **Google Gemini API key** → https://aistudio.google.com/app/apikey

---

## 🚀 Getting Started

### 1. Clone the repo
```bash
git clone https://github.com/<your-username>/intelli-excel.git
cd intelli-excel
2. Install dependencies
bash
py -m pip install openpyxl pandas flask flask-cors pydantic python-dotenv google-genai tabulate
3. Set your Gemini API key
Windows (PowerShell, current session only):

powershell
$env:GEMINI_API_KEY = "your_api_key_here"
macOS / Linux:

bash
export GEMINI_API_KEY="your_api_key_here"
Or create a .env file in the project root:

env
GEMINI_API_KEY=your_api_key_here
4. Run the backend
bash
py Excel.py
Flask starts at http://127.0.0.1:5000.

5. Open the frontend
Open main.html directly in your browser (or serve it with python -m http.server).

🧭 Usage
Generate an Excel file
Open main.html

Click Generate Data

Type a prompt, e.g.:

"Create a project timeline sheet with Task ID, Task Name, Start Date, End Date, and Status. 8 rows."

Click Generate & Download → the .xlsx downloads automatically

Analyze an Excel file
Click Analyze File

Upload a .xlsx file

Optionally add a question, e.g. "What are the top 5 customers by revenue?"

Click Run AI Analysis → results appear below

📁 Project Structure
text
intelli-excel/
├── Excel.py            # Flask backend + Gemini logic + Excel generation
├── main.html           # Frontend dashboard (single-file UI)
├── cmd.txt             # Quick setup commands (optional)
├── requirements.txt    # (recommended) pip freeze output
├── .env.example        # Sample env vars
├── .gitignore
└── README.md
🔌 API Endpoints
POST /generate-excel
Body (JSON):

json
{ "prompt": "Create a sales sheet with Product, Price, and Date. 10 rows." }
Response: binary .xlsx file (Content-Disposition: attachment).

POST /analyze-excel
Body (multipart/form-data):

Field	Type	Description
file	File	.xlsx file to analyze
prompt	Text	Optional question about the data
Response (JSON):

json
{ "analysis_summary": "## Key Insights\n- Revenue grew 23%...\n- Outlier detected in row 8..." }
⚙️ Environment Variables
Variable	Required	Description
GEMINI_API_KEY	✅ Yes	Your Google Gemini API key
🧠 How It Works
Prompt → Schema — Pydantic classes (ExcelConfig, SheetConfig, ColumnConfig) define the expected structure. Gemini is called with response_schema=ExcelConfig, forcing it to return valid JSON.

Schema → Data — generate_data_based_on_rule() fills each cell based on the data_type and data_rule returned by the LLM.

Workbook assembly — openpyxl writes headers, applies styles, sets column widths, and formats currencies/dates.

Analysis pipeline — Pandas reads the uploaded file; the first 10 rows plus df.describe() are sent to Gemini as context for a grounded analysis.

🛣 Roadmap
□ Multi-sheet prompt support in the UI
□ Charts generated automatically from data
□ Streaming analysis output
□ Docker Compose setup
□ Deploy backend to Render / Fly.io
🤝 Contributing
Fork the repo

Create a branch: git checkout -b feature/your-feature

Commit: git commit -m "Add your feature"

Push: git push origin feature/your-feature

Open a Pull Request

📄 License
Released under the MIT License. See LICENSE for details.

👤 Author
Your Name

GitHub: @your-username

LinkedIn: your-profile

⭐ If you found this project useful, give it a star!

text

---

## ⚠️ Before you push — quick fixes

Your `Excel.py` imports `openpyxl.styles` and `openpyxl.styles.PatternFill` but only imports `openpyxl.utils.datetime`. Add this at the top:

```python
import openpyxl
import openpyxl.styles   # <-- required for PatternFill / Font
Otherwise generate_excel_file() will throw AttributeError: module 'openpyxl' has no attribute 'styles'.

Also create these two files (I can generate them if you want):

.env.example
env
GEMINI_API_KEY=your_api_key_here
.gitignore
gitignore
__pycache__/
*.pyc
.env
.env.local
*.xlsx
!sample.xlsx
.venv/
venv/
.DS_Store
And generate a requirements.txt:

bash
py -m pip freeze > requirements.txt

<img width="722" height="334" alt="ss1" src="https://github.com/user-attachments/assets/72f6db17-d8c9-4d54-ac49-eeae4dcdef9c" />
<img width="556" height="331" alt="ss2" src="https://github.com/user-attachments/assets/e8b15c73-b48c-4501-9014-44de0e124d70" />
<img width="693" height="412" alt="ss3" src="https://github.com/user-attachments/assets/4bb2b877-f631-4075-9c18-242b51439a3d" />
<img width="650" height="341" alt="ss4" src="https://github.com/user-attachments/assets/b5f452f1-554c-406f-8e4f-9c1b0e812449" />
<img width="626" height="385" alt="ss5" src="https://github.com/user-attachments/assets/3fb3e821-5656-4dcb-83e9-e5cce4c95518" />

<img width="626" height="385" alt="ss5" src="https://github.com/user-attachments/assets/a3ede3b8-0afc-4a71-aa48-3396fd3a0d2e" />

<img width="556" height="331" alt="ss2" src="https://github.com/user-attachments/assets/fa6c5394-ef92-4b7c-a986-3edf90066807" />
