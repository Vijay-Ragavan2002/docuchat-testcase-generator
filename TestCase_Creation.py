import os
import json
import streamlit as st
import pandas as pd
from datetime import datetime
from dotenv import load_dotenv
import google.generativeai as genai
from google.api_core.exceptions import ResourceExhausted

load_dotenv()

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
OUTPUT_FILE = "TestCases.xlsx"

COLUMNS = [
    "Scenario ID", "Scenario Title", "Test Case ID", "Test Case Title",
    "Preconditions", "Test Type", "Automation Feasible", "Test Data",
    "Step #", "Test Step Description", "Expected Result"
]

# =========================
# FEATURES JSON DATABASE
# =========================
FEATURES_FILE = "features_db.json"

DEFAULT_FEATURES = {
    "Chat": {
        "Chat Initialization": "Verify that a new chat session starts correctly, loads UI components, and is ready for user input.",
        "Empty Queries": "Test behavior when user submits an empty or whitespace-only message.",
        "Long Queries": "Test behavior when user submits extremely long text inputs exceeding normal limits.",
        "Chat History Save/Edit/Delete": "Verify that chat conversations can be saved, renamed, edited, and deleted from history.",
        "Model & Chat Type Combinations": "Test all valid and invalid combinations of AI models and chat types (Basic, Doc Review, etc.).",
        "Document Validation": "Verify that only supported document formats are accepted and properly validated before chat.",
        "Chunking Integrity": "Test that documents are split into correct chunks and context is preserved across chunks.",
        "Tips & Tricks": "Verify that the Tips & Tricks section loads, displays helpful guidance, and is accessible to users.",
        "Saved Prompts": "Test the ability to save, retrieve, and reuse prompts from the saved prompts panel.",
        "Context Reuse & Token Limits": "Verify behavior when chat context approaches or exceeds the token limit.",
        "Map Reduce": "Test map-reduce processing for large documents that exceed single-context window size.",
        "Title Validation": "Verify auto-generated and manually-set chat titles behave correctly.",
        "Regenerate Response": "Test the ability to regenerate AI responses for the same input.",
        "Copy Button": "Verify the copy-to-clipboard functionality for AI responses.",
        "API Logging": "Ensure all API calls are correctly logged with timestamps, tokens used, and response metadata."
    },
    "File Management": {
        "User Specific File Access": "Verify that users can only access their own uploaded files, not files from other users.",
        "Upload Supported Files": "Test upload of all supported file types (PDF, DOCX, TXT, etc.) and verify successful processing.",
        "Unsupported/Damaged Files": "Test behavior when uploading unsupported formats or corrupted/damaged files.",
        ".exe Validation": "Verify that executable files (.exe, .bat, .sh) are blocked from being uploaded.",
        "File Size Limit (4GB)": "Test boundary conditions around the 4GB file size limit for uploads.",
        "Multi-file Upload": "Test uploading multiple files simultaneously and verify all are processed correctly.",
        "Delete File": "Verify files can be deleted and are removed from storage and the UI.",
        "OCR API Logging": "Ensure OCR processing API calls are logged correctly with file metadata.",
        "Map Reduce for Files": "Test map-reduce processing applied to large files during document analysis."
    },
    "Prompt Library": {
        "Add Prompt": "Test adding new prompts to the prompt library with title, description, and content.",
        "Edit Prompt": "Verify that existing prompts can be edited and changes are saved correctly.",
        "Copy Prompt": "Test the copy functionality to duplicate prompts within the library.",
        "Delete Prompt": "Verify that prompts can be deleted and are removed from the library permanently.",
        "Persistence Checks": "Verify that prompts persist across sessions and after page refresh.",
        "Special Characters": "Test prompts containing special characters, emojis, HTML tags, and SQL-like strings.",
        "Multiline Prompts": "Verify that multiline prompts are stored and displayed with correct formatting.",
        "Global vs User Access Validation": "Test that global prompts are accessible to all users and user-specific prompts are private."
    }
}

# =========================
# LOAD / SAVE FEATURES DB
# =========================
def load_features():
    if os.path.exists(FEATURES_FILE):
        with open(FEATURES_FILE, "r") as f:
            return json.load(f)
    save_features(DEFAULT_FEATURES)
    return DEFAULT_FEATURES

def save_features(features):
    with open(FEATURES_FILE, "w") as f:
        json.dump(features, f, indent=2)

# =========================
# DYNAMIC PROMPT BUILDER  (maximized output)
# =========================
def build_prompt(module, feature, feature_desc, test_types, existing_tc_titles=None):
    counts = {"Positive": 5, "Negative": 4, "Edge": 4}
    type_lines = []
    for t in ["Positive", "Negative", "Edge"]:
        if t in test_types:
            type_lines.append(f"  - {counts[t]} {t} test cases")
    type_block = "\n".join(type_lines) if type_lines else "  - 5 Positive\n  - 4 Negative\n  - 4 Edge"

    total_min = sum(counts[t] for t in test_types if t in counts)

    existing_block = ""
    if existing_tc_titles:
        titles_str = "\n".join(f"  - {t}" for t in existing_tc_titles[:60])
        existing_block = f"""
========================================
EXISTING TEST CASES — DO NOT DUPLICATE
========================================
The titles below already exist. Do NOT generate test cases identical or functionally similar to any of these:

{titles_str}

"""

    prompt = f"""You are a Principal QA Architect with 15+ years of experience in enterprise application testing.

Your task: Generate the MAXIMUM number of COMPLETE, EXECUTION-READY test scenarios and manual test cases possible.

========================================
MODULE & FEATURE UNDER TEST
========================================
Module      : {module}
Feature     : {feature}
Description : {feature_desc}

========================================
REQUIRED TEST CASE TYPES & MINIMUM COUNTS
========================================
You MUST generate AT LEAST these counts per type:
{type_block}

TOTAL MINIMUM: {total_min} test cases. Generate MORE if the feature complexity warrants it.
Aim for maximum coverage — do not stop at the minimum.

{existing_block}
========================================
SCENARIOS TO COVER (generate ALL that apply)
========================================
For this feature, create separate test scenarios for each of the following angles:
  1. Happy path / standard user flow
  2. UI/UX behavior and rendering
  3. Input validation and boundary values
  4. Error handling and failure states
  5. Data persistence and state management
  6. API request/response behavior
  7. Performance under load or large data
  8. Security — unauthorized access, injection, privilege escalation
  9. Cross-browser / cross-device behavior (if applicable)
  10. Concurrency — multiple users or simultaneous actions

Only skip a scenario angle if it is completely irrelevant to the feature.

========================================
TEST CASE QUALITY RULES
========================================
1. Each test case MUST have 7–10 numbered execution steps minimum
2. Steps must be specific and actionable — a junior tester must be able to follow them without clarification
3. Never write vague steps like "verify it works" or "check the output"
4. Each step must reference exact UI elements, field names, button labels, or API endpoints
5. Preconditions must be fully specified (user role, login state, data setup, browser, etc.)
6. Test Data must include specific realistic values — not placeholders like "some text"
7. Expected Results must describe exact visible outcomes: UI messages, status codes, data changes
8. Automation Feasible: "Yes" for deterministic repeatable flows, "No" for visual/UX/exploratory ones
9. Test Case IDs must be globally sequential (TC001, TC002, TC003 ... no resets between scenarios)
10. Scenario IDs must be sequential (TS001, TS002, ...)

========================================
OUTPUT FORMAT — STRICT JSON ONLY
========================================
Return ONLY valid JSON. No markdown, no code fences, no commentary, no text before or after.

{{
  "scenarios": [
    {{
      "scenario_id": "TS001",
      "scenario_title": "Clear descriptive scenario title",
      "testcases": [
        {{
          "testcase_id": "TC001",
          "title": "Clear descriptive test case title",
          "preconditions": "User is logged in as [role]. Browser: Chrome 120+. Feature X is enabled. Test data Y is pre-loaded.",
          "test_type": "Positive",
          "automation_feasible": "Yes",
          "test_data": "Specific realistic values: username='testuser@org.com', file='sample_10mb.pdf', query='Summarize section 3'",
          "steps": [
            "Step 1: Open the application and navigate to [specific page/section].",
            "Step 2: Click the [exact button/link name] button located at [position].",
            "Step 3: Enter [specific value] into the [field name] input field.",
            "Step 4: ...",
            "Step 7: Observe the response displayed in the [panel/section name]."
          ],
          "expected_result": "The system displays [exact message/state]. The [field/section] shows [specific value]. API returns HTTP 200 with [specific payload field] populated."
        }}
      ]
    }}
  ]
}}
"""
    return prompt

# =========================
# CALL GEMINI
# =========================
def generate_testcases(prompt):
    try:
        response = model.generate_content(prompt)
        return response.text
    except ResourceExhausted:
        return "__QUOTA_EXCEEDED__"
    except Exception as e:
        return f"__ERROR__: {e}"

# =========================
# PARSE AI RESPONSE
# =========================
def parse_testcases(ai_text):
    rows = []
    clean = ai_text.strip()
    # Strip markdown fences if model adds them
    if "```" in clean:
        parts = clean.split("```")
        for p in parts:
            stripped = p.strip()
            if stripped.startswith("json"):
                clean = stripped[4:].strip()
                break
            elif stripped.startswith("{"):
                clean = stripped
                break
    try:
        data = json.loads(clean)
    except Exception:
        return [], clean  # return raw text as error

    for scenario in data.get("scenarios", []):
        sid = scenario.get("scenario_id", "")
        stitle = scenario.get("scenario_title", "")
        for tc in scenario.get("testcases", []):
            tcid = tc.get("testcase_id", "")
            steps = tc.get("steps", [])
            for i, step in enumerate(steps, start=1):
                import re as _re
                # Remove any leading "Step N:" or "Step N -" prefix so it doesn't duplicate the Step # column
                clean_step = _re.sub(r"^[Ss]tep\s*\d+\s*[:\-–—]?\s*", "", step.strip())
                rows.append({
                    "Scenario ID":        sid if i == 1 else "",
                    "Scenario Title":     stitle if i == 1 else "",
                    "Test Case ID":       tcid if i == 1 else "",
                    "Test Case Title":    tc.get("title", "") if i == 1 else "",
                    "Preconditions":      tc.get("preconditions", "") if i == 1 else "",
                    "Test Type":          tc.get("test_type", "") if i == 1 else "",
                    "Automation Feasible":tc.get("automation_feasible", "") if i == 1 else "",
                    "Test Data":          tc.get("test_data", "") if i == 1 else "",
                    "Step #":             f"Step {i}",
                    "Test Step Description": clean_step,
                    "Expected Result":    tc.get("expected_result", "") if i == len(steps) else ""
                })
            rows.append({col: "" for col in COLUMNS})
    return rows, None

# =========================
# SAVE TO EXCEL
# =========================
def save_to_excel(rows):
    df = pd.DataFrame(rows, columns=COLUMNS)
    sheet_name = "Run_" + datetime.now().strftime("%Y%m%d_%H%M%S")
    try:
        if os.path.exists(OUTPUT_FILE):
            with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl", mode="a", if_sheet_exists="new") as writer:
                df.to_excel(writer, sheet_name=sheet_name, index=False)
        else:
            with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
                df.to_excel(writer, sheet_name=sheet_name, index=False)
    except PermissionError:
        st.error("Please close the Excel file before generating again.")
        return None
    return df

# =========================
# EXTRACT EXISTING TC TITLES
# =========================
def extract_existing_titles(uploaded_file):
    try:
        xl = pd.ExcelFile(uploaded_file)
        titles = []
        for sheet in xl.sheet_names:
            df = xl.parse(sheet)
            if "Test Case Title" in df.columns:
                titles += df["Test Case Title"].dropna().tolist()
        return list(set(str(t).strip() for t in titles if str(t).strip()))
    except Exception as e:
        st.error(f"Could not read uploaded Excel: {e}")
        return []

# =========================
# PAGE CONFIG
# =========================
st.set_page_config(
    page_title="AI Test Case Generator",
    layout="wide"
)

# =========================
# GLOBAL CSS — fixes all visual issues
# =========================
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap');

/* ── Base ───────────────────────────────────────── */
html, body, [class*="css"], .stApp {
    font-family: 'Inter', 'Segoe UI', sans-serif !important;
    background-color: #f0ecf9 !important;
}

/* ── Sidebar ─────────────────────────────────────── */
[data-testid="stSidebar"] {
    background: #ffffff !important;
    border-right: 1.5px solid #ddd5f0 !important;
}
[data-testid="stSidebar"] * {
    color: #3a1f6e !important;
}
[data-testid="stSidebar"] .stRadio label span {
    color: #3a1f6e !important;
    font-weight: 600 !important;
    font-size: 0.95rem !important;
}
[data-testid="stSidebar"] p,
[data-testid="stSidebar"] .stCaption {
    color: #6b5a8a !important;
}
[data-testid="stSidebar"] h2,
[data-testid="stSidebar"] h3 {
    color: #3a1f6e !important;
    font-size: 0.85rem !important;
    text-transform: uppercase !important;
    letter-spacing: 0.08em !important;
    margin-bottom: 6px !important;
}

/* ── Top Header banner ───────────────────────────── */
.app-header {
    background: linear-gradient(135deg, #5c2d8a 0%, #7b3fa0 55%, #9b59c4 100%);
    border-radius: 14px;
    padding: 20px 28px;
    margin-bottom: 22px;
    display: flex;
    align-items: center;
    gap: 16px;
    box-shadow: 0 6px 24px rgba(92,45,138,0.28);
}
.app-header-icon { font-size: 2.2rem; line-height:1; }
.app-header-title {
    color: #ffffff;
    font-size: 1.4rem;
    font-weight: 700;
    margin: 0;
    line-height: 1.25;
}
.app-header-sub {
    color: rgba(255,255,255,0.72);
    font-size: 0.82rem;
    margin: 2px 0 0 0;
}

/* ── Section label ───────────────────────────────── */
.section-label {
    font-size: 0.7rem;
    font-weight: 700;
    text-transform: uppercase;
    letter-spacing: 0.1em;
    color: #7b3fa0;
    margin: 18px 0 10px 0;
    padding-bottom: 6px;
    border-bottom: 1.5px solid #e0d3f5;
}

/* ── Card container ──────────────────────────────── */
.card {
    background: #ffffff;
    border-radius: 12px;
    padding: 18px 20px 20px 20px;
    margin-bottom: 16px;
    border: 1px solid #e2d8f5;
    box-shadow: 0 2px 10px rgba(92,45,138,0.07);
}

/* ── Badge ───────────────────────────────────────── */
.badge {
    display: inline-block;
    background: #ede5f8;
    color: #5c2d8a;
    border-radius: 20px;
    padding: 4px 14px;
    font-size: 0.78rem;
    font-weight: 600;
    margin: 3px 4px 3px 0;
    border: 1px solid #d4c3ef;
}

/* ── Selectbox — fix invisible text ──────────────── */
.stSelectbox label,
.stSelectbox label p {
    color: #3a1f6e !important;
    font-weight: 600 !important;
    font-size: 0.9rem !important;
}
.stSelectbox > div > div {
    background: #ffffff !important;
    border: 1.5px solid #c4b0e8 !important;
    border-radius: 8px !important;
    color: #1a0a3e !important;
}
.stSelectbox > div > div > div {
    color: #1a0a3e !important;
}
/* the selected value text */
[data-testid="stSelectbox"] span {
    color: #1a0a3e !important;
    font-weight: 500 !important;
}

/* ── Text area ───────────────────────────────────── */
.stTextArea label,
.stTextArea label p {
    color: #3a1f6e !important;
    font-weight: 600 !important;
    font-size: 0.9rem !important;
}
.stTextArea textarea {
    background: #faf8fd !important;
    border: 1.5px solid #c4b0e8 !important;
    border-radius: 8px !important;
    color: #1a0a3e !important;
    font-size: 0.88rem !important;
}
.stTextArea textarea:focus {
    border-color: #7b3fa0 !important;
    box-shadow: 0 0 0 3px rgba(123,63,160,0.13) !important;
}
/* editable textarea active state */
.stTextArea textarea:disabled {
    background: #f3effe !important;
    color: #000000 !important;
    -webkit-text-fill-color: #000000 !important;
    opacity: 1 !important;
    cursor: text !important;
}

/* ── Text input ──────────────────────────────────── */
.stTextInput label,
.stTextInput label p {
    color: #3a1f6e !important;
    font-weight: 600 !important;
}
.stTextInput input {
    background: #ffffff !important;
    border: 1.5px solid #c4b0e8 !important;
    border-radius: 8px !important;
    color: #1a0a3e !important;
}
.stTextInput input:focus {
    border-color: #7b3fa0 !important;
    box-shadow: 0 0 0 3px rgba(123,63,160,0.13) !important;
}

/* ── Checkbox — fix label wrapping & color ───────── */
.stCheckbox {
    margin-bottom: 2px;
}
.stCheckbox label {
    align-items: center !important;
    gap: 8px !important;
    white-space: nowrap !important;
}
.stCheckbox label span,
.stCheckbox label p,
.stCheckbox label div,
.stCheckbox span[data-baseweb] p,
.stCheckbox p {
    color: #000000 !important;
    font-weight: 600 !important;
    font-size: 0.9rem !important;
    white-space: nowrap !important;
}
/* catch-all for any nested element inside checkbox label */
[data-testid="stCheckbox"] label > div > p,
[data-testid="stCheckbox"] label > div,
[data-testid="stCheckbox"] p,
[data-testid="stCheckbox"] span {
    color: #000000 !important;
    font-weight: 600 !important;
}
.stCheckbox input[type="checkbox"] {
    accent-color: #7b3fa0 !important;
    width: 16px !important;
    height: 16px !important;
}

/* ── Radio (sidebar) ─────────────────────────────── */
.stRadio > label {
    color: #3a1f6e !important;
    font-weight: 700 !important;
}
.stRadio input[type="radio"] {
    accent-color: #7b3fa0 !important;
}

/* ── Buttons ─────────────────────────────────────── */
.stButton > button {
    background-color: #7b3fa0 !important;
    color: #ffffff !important;
    border: none !important;
    border-radius: 8px !important;
    font-weight: 600 !important;
    font-size: 0.9rem !important;
    padding: 10px 20px !important;
    box-shadow: 0 2px 8px rgba(123,63,160,0.25) !important;
    transition: all 0.18s ease !important;
    width: 100%;
}
.stButton > button:hover {
    background-color: #5c2d8a !important;
    box-shadow: 0 4px 14px rgba(92,45,138,0.38) !important;
    transform: translateY(-1px) !important;
}
.stButton > button:active {
    transform: translateY(0) !important;
}

/* ── Download button ─────────────────────────────── */
.stDownloadButton > button {
    background-color: #2d8a4f !important;
    color: #ffffff !important;
    border: none !important;
    border-radius: 8px !important;
    font-weight: 600 !important;
    width: 100%;
    box-shadow: 0 2px 8px rgba(45,138,79,0.25) !important;
}
.stDownloadButton > button:hover {
    background-color: #1f6b3a !important;
}

/* ── Expander ────────────────────────────────────── */
[data-testid="stExpander"] > details > summary {
    background: #f0ebfa !important;
    border: 1px solid #ddd0f5 !important;
    border-radius: 8px !important;
    color: #5c2d8a !important;
    font-weight: 600 !important;
    padding: 10px 14px !important;
}
[data-testid="stExpander"] > details > summary:hover {
    background: #e8e0f8 !important;
}
[data-testid="stExpander"] > details[open] > summary {
    border-radius: 8px 8px 0 0 !important;
}
[data-testid="stExpander"] > details > div {
    background: #faf8fd !important;
    border: 1px solid #ddd0f5 !important;
    border-top: none !important;
    border-radius: 0 0 8px 8px !important;
    padding: 14px !important;
}

/* ── File uploader ───────────────────────────────── */
[data-testid="stFileUploader"] {
    border: 2px dashed #c4b0e8 !important;
    border-radius: 10px !important;
    background: #faf8fd !important;
    padding: 8px !important;
}
[data-testid="stFileUploader"] label,
[data-testid="stFileUploader"] label p {
    color: #3a1f6e !important;
    font-weight: 600 !important;
}
/* Drag-and-drop inner box text (white on dark bg) */
[data-testid="stFileUploader"] section {
    background: #1a0a3e !important;
    border-radius: 8px !important;
}
[data-testid="stFileUploader"] section * {
    color: #ffffff !important;
}
/* Force file type hint (e.g. "XLSX") to lowercase display */
[data-testid="stFileUploader"] section small,
[data-testid="stFileUploader"] section span,
[data-testid="stFileUploader"] section p {
    text-transform: lowercase !important;
    color: #ffffff !important;
}
/* "Browse files" button inside uploader */
[data-testid="stFileUploader"] section button {
    background-color: #7b3fa0 !important;
    color: #ffffff !important;
    border: none !important;
    border-radius: 6px !important;
    font-weight: 600 !important;
    text-transform: none !important;
}

/* ── Dataframe ───────────────────────────────────── */
.stDataFrame {
    border-radius: 10px !important;
    border: 1px solid #e2d8f5 !important;
    overflow: hidden !important;
}

/* ── Alerts — force all text to black ───────────── */
[data-testid="stAlert"] {
    border-radius: 8px !important;
}
/* warning (yellow) */
[data-testid="stAlert"][kind="warning"] p,
[data-testid="stAlert"][kind="warning"] div,
[data-testid="stAlert"][kind="warning"] span,
div[data-testid="stAlert"] > div > p,
div[data-testid="stAlert"] > div > div > p {
    color: #000000 !important;
    font-weight: 500 !important;
}
/* info (blue/purple) */
[data-testid="stNotification"] p,
[data-testid="stNotification"] span,
/* catch-all: every alert type */
[data-testid="stAlert"] p,
[data-testid="stAlert"] span,
[data-testid="stAlert"] li,
[data-testid="stAlert"] div {
    color: #000000 !important;
    font-weight: 500 !important;
}
/* st.info box */
div[class*="stInfo"] p,
div[class*="stInfo"] span,
/* st.warning box */
div[class*="stWarning"] p,
div[class*="stWarning"] span,
/* st.success box */
div[class*="stSuccess"] p,
div[class*="stSuccess"] span,
/* st.error box */
div[class*="stError"] p,
div[class*="stError"] span {
    color: #000000 !important;
    font-weight: 500 !important;
}

/* ── Spinner text ────────────────────────────────── */
.stSpinner p { color: #5c2d8a !important; font-weight: 600 !important; }

/* ── Divider ─────────────────────────────────────── */
hr { border-color: #e0d3f5 !important; margin: 14px 0 !important; }
</style>
""", unsafe_allow_html=True)

# =========================
# SESSION STATE INIT
# =========================
if "features_db" not in st.session_state:
    st.session_state.features_db = load_features()
if "last_ai_output" not in st.session_state:
    st.session_state.last_ai_output = None
if "generation_done" not in st.session_state:
    st.session_state.generation_done = False
if "quota_exceeded" not in st.session_state:
    st.session_state.quota_exceeded = False

features_db = st.session_state.features_db

# =========================
# TOP HEADER
# =========================
st.markdown("""
<div class="app-header">
    <div>
        <p class="app-header-title">AI Test Case Generator</p>
        <p class="app-header-sub">Automated test case generation</p>
    </div>
</div>
""", unsafe_allow_html=True)

# =========================
# SIDEBAR
# =========================
with st.sidebar:
    st.markdown("### Module")
    module = st.radio(
        "Select Module",
        list(features_db.keys()),
        label_visibility="collapsed"
    )
    st.markdown("---")
    st.markdown("### Existing Test Cases")
    st.caption("Upload a previously generated Excel to avoid duplicates in the new output")
    uploaded_existing = st.file_uploader(
        "Upload existing .xlsx",
        type=["xlsx"],
        key="existing_tc_upload"
    )
    existing_titles = []
    if uploaded_existing:
        existing_titles = extract_existing_titles(uploaded_existing)
        st.success(f"{len(existing_titles)} existing titles loaded.")

# =========================
# MAIN LAYOUT — two columns
# =========================
col_left, col_right = st.columns([1, 1.8], gap="large")

# ── LEFT COLUMN ──────────────────────────────────────────
with col_left:

    # Feature Selection
    st.markdown('<p class="section-label">Feature Selection</p>', unsafe_allow_html=True)

    features_in_module = features_db.get(module, {})
    feature_names = list(features_in_module.keys())

    selected_feature = st.selectbox(
        "Select Feature",
        feature_names,
        key="feature_select"
    )

    feature_desc = st.text_area(
        "Feature Description",
        value=features_in_module.get(selected_feature, ""),
        height=90,
        key="feature_desc_display",
        help="\U0001f4a1 Add extra context here. Changes are only used for this generation — nothing is saved."
    )

    # Add New Feature expander
    with st.expander("Add New Feature"):
        new_feat_name = st.text_input(
            "Feature Name",
            placeholder="e.g., Export Chat as PDF",
            key="new_feat_name"
        )
        new_feat_desc = st.text_area(
            "Feature Description",
            height=75,
            placeholder="Describe what this feature does and what needs testing.",
            key="new_feat_desc"
        )
        add_to_module = st.selectbox(
            "Add to Module",
            list(features_db.keys()),
            key="add_module_sel"
        )
        if st.button("Add Feature", key="add_feat_btn"):
            if new_feat_name.strip() and new_feat_desc.strip():
                features_db[add_to_module][new_feat_name.strip()] = new_feat_desc.strip()
                st.session_state.features_db = features_db
                save_features(features_db)
                st.success(f"'{new_feat_name.strip()}' added to {add_to_module}!")
                st.rerun()
            else:
                st.warning("Please fill in both fields.")

    # Test Case Types — use rows, not cramped 3-column layout
    st.markdown('<p class="section-label">Test Case Types to Generate</p>', unsafe_allow_html=True)

    inc_positive = st.checkbox("Positive  — valid inputs, happy-path flows", value=True, key="chk_pos")
    inc_negative = st.checkbox("Negative  — invalid inputs, error handling", value=True, key="chk_neg")
    inc_edge     = st.checkbox("Edge         — boundary conditions, extremes", value=True, key="chk_edge")

    selected_types = []
    if inc_positive: selected_types.append("Positive")
    if inc_negative: selected_types.append("Negative")
    if inc_edge:     selected_types.append("Edge")

    if selected_types:
        badges = "".join(f'<span class="badge">{t}</span>' for t in selected_types)
        st.markdown(f"<p style='margin:8px 0 4px 0; color:#3a1f6e; font-size:0.85rem; font-weight:600;'>Will generate:</p>{badges}",
                    unsafe_allow_html=True)
    else:
        st.warning("Select at least one test case type.")

    st.markdown("<br>", unsafe_allow_html=True)

    # Generate button
    gen_clicked = st.button("Generate Test Cases", key="gen_btn", use_container_width=True)

    # Retry button — only shown after quota error
    retry_clicked = False
    if st.session_state.quota_exceeded:
        st.warning("Quota/token limit hit on the last attempt.")
        retry_clicked = st.button("Retry Generation", key="retry_btn", use_container_width=True)

# ── RIGHT COLUMN ─────────────────────────────────────────
with col_right:

    # Dynamic Prompt Preview — always visible
    st.markdown('<p class="section-label">Dynamic Prompt Preview</p>', unsafe_allow_html=True)

    if selected_feature and selected_types:
        live_prompt = build_prompt(
            module,
            selected_feature,
            features_db[module].get(selected_feature, ""),
            selected_types,
            existing_titles or None
        )
        st.text_area(
            "Prompt preview",
            value=live_prompt,
            height=280,
            key="prompt_preview",
            label_visibility="collapsed"
        )
    else:
        st.info("Select a feature and at least one test case type to see the prompt.")

    # ── GENERATION TRIGGER ────────────────────────────────
    if gen_clicked or retry_clicked:
        if not selected_types:
            st.error("Please select at least one test case type.")
        else:
            prompt = build_prompt(
                module,
                selected_feature,
                features_db[module].get(selected_feature, ""),
                selected_types,
                existing_titles or None
            )
            st.session_state.quota_exceeded = False
            st.session_state.generation_done = False

            with st.spinner("Generating test cases — this may take 30-60 seconds for large outputs…"):
                ai_output = generate_testcases(prompt)

            if ai_output == "__QUOTA_EXCEEDED__":
                st.session_state.quota_exceeded = True
                st.error("Quota exceeded or token limit reached. Click **Retry** to try again.")
            elif ai_output and ai_output.startswith("__ERROR__"):
                st.error(f"Generation failed: {ai_output.replace('__ERROR__: ', '')}")
            elif ai_output:
                st.session_state.last_ai_output = ai_output
                st.session_state.generation_done = True

    # ── OUTPUT DISPLAY ────────────────────────────────────
    if st.session_state.generation_done and st.session_state.last_ai_output:
        ai_output = st.session_state.last_ai_output

        with st.expander("View Raw AI Output"):
            st.text_area(
                "Raw JSON from Gemini",
                value=ai_output,
                height=200,
                label_visibility="collapsed"
            )

        rows, parse_error = parse_testcases(ai_output)

        if parse_error:
            st.error("Failed to parse JSON. See raw output above.")
            st.code(parse_error[:2000], language="text")
        elif rows:
            df = save_to_excel(rows)
            if df is not None:
                tc_count = len([r for r in rows if r.get("Test Case ID")])
                st.success(f"Generated **{tc_count} test cases** across **{len(df[df['Scenario ID'] != ''])}** scenario rows.")

                st.markdown('<p class="section-label">Preview</p>', unsafe_allow_html=True)
                display_df = df[df["Test Case ID"] != ""].copy()
                st.dataframe(
                    display_df[[
                        "Scenario ID", "Scenario Title",
                        "Test Case ID", "Test Case Title",
                        "Test Type", "Automation Feasible"
                    ]],
                    use_container_width=True,
                    height=300
                )

                st.markdown("<br>", unsafe_allow_html=True)
                with open(OUTPUT_FILE, "rb") as f:
                    st.download_button(
                        label="Download Excel Test Cases",
                        data=f,
                        file_name=OUTPUT_FILE,
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True
                    )
        else:
            st.warning("No test cases parsed. Check the raw output above.")
