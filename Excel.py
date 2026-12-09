import os
import io
import json
import random
import datetime
import openpyxl.utils.datetime
import pandas as pd # NEW: For reading uploaded Excel files
from flask import Flask, request, send_file, jsonify
from flask_cors import CORS 
from openpyxl import Workbook
from openpyxl.utils import get_column_letter

# --- Gemini/Pydantic Imports ---
from pydantic import BaseModel, Field
from typing import List, Optional
try:
    from google import genai
    from google.genai import types
    client = genai.Client()
    GEMINI_MODEL = 'gemini-2.5-flash'
except Exception as e:
    print(f"!!! WARNING: Gemini Client failed to initialize. Check GEMINI_API_KEY. Error: {e}")
    client = None

# ------------------------------------------------
# 1. Pydantic Schema Definitions (Structured Output)
# ------------------------------------------------

class ColumnConfig(BaseModel):
    """Configuration for a single column."""
    header: str = Field(description="The exact title of the column (e.g., 'Product Name').")
    data_type: str = Field(description="The primary data type: 'Text', 'Integer', 'Float', 'Date', or 'Currency'.")
    data_rule: str = Field(description="A natural language description of how to populate this column (e.g., 'random 5-digit integers', 'US currency format', or 'list of country names: USA, Canada, Mexico').")

class SheetConfig(BaseModel):
    """Configuration for a single Excel sheet."""
    name: str = Field(description="The name of the worksheet tab (e.g., 'Q4 Sales Data').")
    columns: List[ColumnConfig] = Field(description="A list of ColumnConfig objects.")
    row_count: int = Field(description="The total number of data rows to generate (excluding the header row). Default to 10 if not specified by the user.")

class ExcelConfig(BaseModel):
    """The final structured configuration for the entire Excel file."""
    filename: str = Field(description="The base filename for the Excel file, without the .xlsx extension.")
    sheets: List[SheetConfig] = Field(description="A list of SheetConfig objects.")

# ------------------------------------------------
# 2. Core Logic Functions
# ------------------------------------------------

def parse_prompt_to_config(prompt: str) -> dict:
    """Uses the Gemini LLM to interpret the prompt and return a structured JSON."""
    if not client:
        raise ConnectionError("Gemini client is not initialized. Cannot parse prompt.")

    system_instruction = (
        "You are an AI assistant specialized in converting natural language requests "
        "into a structured JSON configuration for generating an Excel file. "
        "Strictly adhere to the provided JSON schema. Ensure the response is ONLY the JSON object. "
        "Default the row_count to 10 if not explicitly given by the user."
    )
    
    try:
        response = client.models.generate_content(
            model=GEMINI_MODEL,
            contents=f"User Request: {prompt}",
            config=types.GenerateContentConfig(
                system_instruction=system_instruction,
                response_mime_type="application/json",
                response_schema=ExcelConfig,
                temperature=0.0
            )
        )
        
        config_data = json.loads(response.text)
        ExcelConfig.model_validate(config_data) 
        return config_data

    except Exception as e:
        raise ValueError(f"Failed to interpret prompt with AI. Detail: {e}")

def generate_data_based_on_rule(data_type: str, data_rule: str, row_index: int):
    """Generates a single data point based on the LLM's inferred type and rule."""
    
    data_type = data_type.lower()
    data_rule = data_rule.lower()
    
    if data_type == 'integer':
        if 'id' in data_rule or 'index' in data_rule:
            return row_index
        if 'random 5-digit' in data_rule:
            return random.randint(10000, 99999)
        return random.randint(1, 100)
    
    elif data_type == 'float' or data_type == 'currency':
        base_value = random.uniform(50.0, 5000.0)
        return round(base_value, 2)
    
    elif data_type == 'date':
        days_ago = random.randint(1, 365)
        return datetime.datetime.now().date() - datetime.timedelta(days=days_ago)

    elif data_type == 'text':
        if 'name' in data_rule and 'product' not in data_rule:
            names = ['Alice Smith', 'Bob Johnson', 'Charlie Brown', 'Dana White', 'Eve Adams']
            return random.choice(names)
        if 'product' in data_rule:
            products = ['Laptop Pro', '4K Monitor', 'Mechanical Keyboard', 'Wireless Mouse', 'Noise Cancelling Headset']
            return random.choice(products)
        if 'status' in data_rule:
            statuses = ['Complete', 'Pending', 'In Progress', 'Blocked', 'Review']
            return random.choice(statuses)

    return f"Sample Data {row_index}"

def generate_excel_file(config: dict) -> io.BytesIO:
    """Generates an Excel file based on the parsed configuration dictionary."""
    wb = Workbook()
    
    HEADER_FILL = openpyxl.styles.PatternFill(start_color="5E72E4", end_color="5E72E4", fill_type="solid")
    HEADER_FONT = openpyxl.styles.Font(bold=True, color="FFFFFF")

    for i, sheet_config in enumerate(config['sheets']):
        ws = wb.active if i == 0 else wb.create_sheet(sheet_config['name'])
        ws.title = sheet_config['name']
            
        columns = sheet_config['columns']
        max_rows = sheet_config.get('row_count', 10)
        
        # Write Headers
        for col_index, col in enumerate(columns):
            cell = ws.cell(row=1, column=col_index + 1, value=col['header'])
            cell.font = HEADER_FONT
            cell.fill = HEADER_FILL
            ws.column_dimensions[get_column_letter(col_index + 1)].width = 25
            
        # Write Data
        for row_index in range(1, max_rows + 1): 
            for col_index, col in enumerate(columns):
                value = generate_data_based_on_rule(
                    data_type=col['data_type'], 
                    data_rule=col['data_rule'], 
                    row_index=row_index
                )
                
                cell = ws.cell(row=row_index + 1, column=col_index + 1, value=value)
                
                # Apply number formatting
                if col['data_type'].lower() == 'currency':
                    if 'usd' in col['data_rule'].lower() or 'dollar' in col['data_rule'].lower():
                        cell.number_format = '$#,##0.00'
                    else:
                        cell.number_format = '#,##0.00' 
                elif col['data_type'].lower() == 'date':
                    cell.number_format = 'YYYY-MM-DD'

    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return buffer

# ------------------------------------------------
# 3. Flask Application Setup (API Routes)
# ------------------------------------------------

app = Flask(__name__)
CORS(app) 

# --- ROUTE 1: GENERATION ---
@app.route('/generate-excel', methods=['POST'])
def handle_excel_generation():
    try:
        data = request.get_json()
        prompt = data.get('prompt')

        if not prompt:
            return jsonify({'error': 'No prompt provided.'}), 400

        config = parse_prompt_to_config(prompt)
        excel_stream = generate_excel_file(config)
        
        filename = config['filename'].replace(' ', '_').replace('.xlsx', '') + '.xlsx'

        return send_file(
            excel_stream,
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            as_attachment=True,
            download_name=filename
        )

    except ConnectionError as e:
        return jsonify({'error': f'Server Config Error: {str(e)} (Check your GEMINI_API_KEY).'}), 500
    except ValueError as e:
        return jsonify({'error': f'AI Interpretation Failed: {str(e)}'}), 500
    except Exception as e:
        print(f"An unexpected error occurred: {e}")
        return jsonify({'error': f'Internal Server Error: {str(e)}'}), 500

# --- ROUTE 2: ANALYSIS ---
@app.route('/analyze-excel', methods=['POST'])
def handle_excel_analysis():
    if not client:
        return jsonify({'error': 'Gemini AI service not available.'}), 503

    try:
        # 1. Handle File Upload
        if 'file' not in request.files:
            return jsonify({'error': 'No file part in the request.'}), 400
        
        file = request.files['file']
        if file.filename == '' or not file.filename.endswith('.xlsx'):
            return jsonify({'error': 'Invalid file type. Please upload a .xlsx file.'}), 400
        
        # 2. Read File and Prepare Data (using Pandas)
        file_stream = io.BytesIO(file.read())
        df = pd.read_excel(file_stream, engine='openpyxl')
        
        # Prepare data context for the LLM
        data_sample = df.head(10).to_markdown(index=False) 
        data_summary = df.describe(include='all').T.to_markdown()

        # 3. Get User Prompt
        user_prompt = request.form.get('prompt', 'Provide a high-level summary of this data.')
        
        # 4. Prepare Context for Gemini
        prompt_template = f"""
        You are a Data Analyst AI. Analyze the provided Excel data sample and summary statistics. 
        
        User Query: {user_prompt}
        
        --- DATA STRUCTURE & SAMPLE (First 10 Rows) ---
        {data_sample}
        
        --- SUMMARY STATISTICS ---
        {data_summary}
        
        --- TASK ---
        Based on the data and the user's query, provide a detailed analysis in bullet points, 
        identifying key trends, outliers, data quality issues, and answering the user's specific question.
        Ensure the output is clean, readable text using Markdown formatting.
        """
        
        # 5. Call Gemini for Analysis
        response = client.models.generate_content(
            model=GEMINI_MODEL,
            contents=prompt_template,
            config=types.GenerateContentConfig(temperature=0.1) 
        )
        
        return jsonify({'analysis_summary': response.text}), 200

    except Exception as e:
        print(f"Analysis error: {e}")
        return jsonify({'error': f'Processing failed: {str(e)}. Ensure the file is a valid .xlsx format.'}), 500

if __name__ == '__main__':
    app.run(debug=True, port=5000)

