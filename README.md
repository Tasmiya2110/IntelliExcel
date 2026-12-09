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