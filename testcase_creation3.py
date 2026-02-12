import os
import time
import json
import streamlit as st
import pandas as pd
from datetime import datetime
from dotenv import load_dotenv
from openpyxl import load_workbook
import google.generativeai as genai
from google.api_core.exceptions import ResourceExhausted

# =========================
# GEMINI CONFIG
# =========================
API_KEY = os.getenv("GEMINI_API_KEY")
MODEL_NAME = "gemini-flash-latest"

genai.configure(api_key=API_KEY)
model = genai.GenerativeModel(MODEL_NAME)

# =========================
# OUTPUT EXCEL FILE
# =========================
OUTPUT_FILE = "DocuChat_TestCases_Final.xlsx"

COLUMNS = [
    "Scenario ID",
    "Scenario Title",
    "Test Case ID",
    "Test Case Title",
    "Preconditions",
    "Test Type",
    "Automation Feasible",
    "Test Data",
    "Step #",
    "Test Step Description",
    "Expected Result"
]

# =========================
# UPDATED MASTER PROMPT
# =========================
MASTER_PROMPT = """
You are a Senior QA Expert and Test Engineer.

Your task is to generate COMPLETE, EXECUTION-READY test scenarios and detailed manual test cases for the DocuChat application.

=====================================
SCENARIOS AND TEST CASES REQUIREMENTS
=====================================

1. Generate scenarios strictly in this order:

CHAT MODULE:
1) Chat initialization
2) Empty queries
3) Long queries
4) Chat history save/edit/delete
5) Model & chat type combinations
6) Document validation
7) Chunking integrity
8) Tips & tricks
9) Saved prompts
10) Context reuse & token limits
11) Map reduce
12) Title validation
13) Regenerate response
14) Copy button
15) API logging

FILE MANAGEMENT MODULE:
1) User specific file access
2) Upload supported files
3) Unsupported/damaged files
4) .exe validation
5) File size limit (4GB)
6) Multi-file upload
7) Delete file
8) OCR API logging
9) Map reduce

PROMPT LIBRARY MODULE:
1) Add prompt
2) Edit prompt
3) Copy prompt
4) Delete prompt
5) Persistence checks
6) Special characters
7) Multiline prompts
8) Global vs User access validation

2. Do NOT skip any feature.
3. Each feature must have at least one scenario.
4. Generate exactly 5 test cases per scenario:
   - 3 Positive
   - 1 Negative
   - 1 Edge
5. Scenario IDs and Test Case IDs must be sequential with no gaps.

====================
GENERATION RULES
====================

1. Generate multiple test scenarios (TS001, TS002, …)
2. Under each scenario, generate detailed test cases (TC001, TC002, …)
3. Include Functional, Positive, Negative, Edge, Performance, and Security scenarios
4. Each test case must contain 6-10 manual execution steps
5. Include Preconditions, Test Data, Automation Feasible fields

6. For EACH module, generate as many scenarios as needed to cover ALL features listed.

7. For EACH scenario, generate MULTIPLE detailed test cases (minimum 5-8 test cases per scenario).

8. Test cases must include:

   - Positive cases
   - Negative cases
   - Edge cases
   - Security cases
   - Performance cases

9. Do NOT limit output to only one test case per scenario.
   Every scenario must be expanded with maximum possible coverage.

10. Ensure at least:

   - every scenarios per module is covered with multiple test cases
   - all features listed are covered by multiple test cases
   - 80-100 total test cases overall

Generate the maximum number of test cases possible for each scenario until all functionality is fully covered.


=========================================================
OUTPUT FORMAT RULE (MANDATORY)
=========================================================

You MUST return output ONLY in valid JSON format.

Do NOT return markdown
Do NOT return tables
Do NOT return explanations
Do NOT include any extra text outside JSON

=========================================================
STRICT JSON OUTPUT FORMAT
=========================================================

Return exactly like this structure:

{
  "scenarios": [
    {
      "scenario_id": "TS001",
      "scenario_title": "Scenario Title Here",
      "testcases": [
        {
          "testcase_id": "TC001",
          "title": "Test Case Title Here",
          "preconditions": "Preconditions text",
          "test_type": "Functional / Positive / Negative / Security / Performance",
          "automation_feasible": "Yes/No",
          "test_data": "Required test data",
          "steps": [
            "Step 1 description",
            "Step 2 description",
            "Step 3 description"
          ],
          "expected_result": "Expected behavior after executing all steps"
        }
      ]
    }
  ]
}

=========================================================

Now generate COMPLETE scenarios and test cases for the requirement below.
"""

# =========================
# CALL GEMINI
# =========================

def generate_testcases(requirement_text, uploaded_content=""):

    prompt = MASTER_PROMPT

    if uploaded_content:
        prompt += f"\n\nUploaded File Knowledge Base:\n{uploaded_content}\n"

    prompt += f"\n\nUser Requirement:\n{requirement_text}"

    while True:
        try:
            response = model.generate_content(prompt)
            return response.text

        except ResourceExhausted:
            st.warning("Quota exceeded. Waiting 30 seconds...")
            time.sleep(30)

        except Exception as e:
            st.error(f"Gemini Error: {e}")
            return None


# =========================
# PARSE AI RESPONSE TO EXCEL ROWS
# =========================

def parse_testcases(ai_text):

    rows = []

    try:
        data = json.loads(ai_text)
    except Exception as e:
        st.error("AI Output is not valid JSON. Parsing failed.")
        st.text(ai_text)
        return []

    for scenario in data["scenarios"]:

        sid = scenario["scenario_id"]
        stitle = scenario["scenario_title"]

        for tc in scenario["testcases"]:

            tcid = tc["testcase_id"]

            for i, step in enumerate(tc["steps"], start=1):

                rows.append({
                    "Scenario ID": sid if i == 1 else "",
                    "Scenario Title": stitle if i == 1 else "",
                    "Test Case ID": tcid if i == 1 else "",
                    "Test Case Title": tc["title"] if i == 1 else "",
                    "Preconditions": tc["preconditions"] if i == 1 else "",
                    "Test Type": tc["test_type"] if i == 1 else "",
                    "Automation Feasible": tc["automation_feasible"] if i == 1 else "",
                    "Test Data": tc["test_data"] if i == 1 else "",
                    "Step #": i,
                    "Test Step Description": step,
                    "Expected Result": tc["expected_result"] if i == len(tc["steps"]) else ""
                })

            # blank row to show separation between test cases
            rows.append({col: "" for col in COLUMNS})

    return rows

# =========================
# SAVE TO EXCEL (NEW SHEET WITH TIMESTAMP EACH TIME)
# =========================

def save_to_excel(rows):
    df = pd.DataFrame(rows, columns=COLUMNS)

    sheet_name = "Run_" + datetime.now().strftime("%Y%m%d_%H%M%S")

    try:
        if os.path.exists(OUTPUT_FILE):
            with pd.ExcelWriter(
                OUTPUT_FILE,
                engine="openpyxl",
                mode="a",
                if_sheet_exists="new"
            ) as writer:
                df.to_excel(writer, sheet_name=sheet_name, index=False)

        else:
            with pd.ExcelWriter(
                OUTPUT_FILE,
                engine="openpyxl"
            ) as writer:
                df.to_excel(writer, sheet_name=sheet_name, index=False)

    except PermissionError:
        st.error("Please close the Excel file before generating again.")
        return df

    return df

# =========================
# STREAMLIT UI
# =========================
st.set_page_config(page_title="DocuChat Test Case Generator", layout="wide")

st.title("DocuChat - AI Test Case Generator")

# -------------------------
# Module Selection
# -------------------------
module = st.selectbox(
    "Select Module",
    [
        "Chat",
        "File Management",
        "Prompt Library"
    ]
)

# -------------------------
# Chat Type + Model (Only if Chat Module)
# -------------------------
selected_chat_type = None

if module == "Chat":
    col1, col2 = st.columns(2)

    with col1:
        selected_model = st.selectbox(
            "Select Model",
            [
                "4.1 Mini CRT - Smaller, Faster Version of GPT-4.1",
                "5 CRT - Smartest non-reasoning model",
                "o1 CRT - Reasoning Model"
            ]
        )

    with col2:
        selected_chat_type = st.selectbox(
            "Select Chat Type",
            [
                "Basic Chat",
                "Chat with Documents",
                "Document Review",
                "Code Assistant - Python"
            ]
        )

# -------------------------
# Requirement Input
# -------------------------

st.subheader("Requirement / Scenario Input")

requirement_text = st.text_area(
    label="Requirement Input",
    height=160,
    placeholder="Enter requirement or scenario here...",
    label_visibility="collapsed"
)

# -------------------------
# Upload Section (Only for File Management Module)
# -------------------------

uploaded_content = ""

if module == "File Management":
    st.markdown("### Upload Supporting Document (Optional)")

    uploaded_file = st.file_uploader(
        "Upload Dataset / User Story File",
        type=["json", "txt", "csv", "xlsx"]
    )

    if uploaded_file:
        try:
            uploaded_content = uploaded_file.read().decode("utf-8")
            st.success("File uploaded successfully!")
        except:
            st.error("Unable to read the uploaded file.")

# -------------------------
# Generate Button
# -------------------------

if st.button("Generate Test Cases"):

    if not requirement_text.strip():
        st.warning("Please enter a requirement first.")
        st.stop()

    with st.spinner("Generating Test cases..."):

        ai_output = generate_testcases(requirement_text, uploaded_content)

        if ai_output:
            st.subheader("Generated Output")
            st.text_area("Raw Output", ai_output, height=350)

            rows = parse_testcases(ai_output)
            df = save_to_excel(rows)

            st.success("Excel File Generated Successfully!")

            st.dataframe(df, use_container_width=True)

            with open(OUTPUT_FILE, "rb") as f:
                st.download_button(
                    "Download Excel Test Cases",
                    data=f,
                    file_name=OUTPUT_FILE,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
