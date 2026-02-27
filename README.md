# AI Test Case Generator

A Streamlit-based tool that generates execution-ready QA test cases using Google Gemini AI and exports them to Excel.

---

## Features

- **Dynamic prompt generation** — prompts are auto-built based on the selected module and feature
- **Three modules covered** — Chat, File Management, Prompt Library
- **Test case types** — generate Positive, Negative, and Edge cases independently or in combination
- **Duplicate prevention** — upload a previously generated Excel file to avoid regenerating existing test cases
- **Add custom features** — add new features with descriptions via the UI; persisted to `features_db.json`
- **Editable feature descriptions** — augment feature context before generation without modifying the database
- **Retry on quota limit** — a retry button appears automatically if the Gemini API quota is exceeded
- **Excel export** — each generation run creates a new timestamped sheet in `TestCases_Final.xlsx`

---

## Project Structure

```
├── TestCase_Creation.py   # Main Streamlit application
├── features_db.json       # Feature database (auto-created on first run)
├── TestCases.xlsx         # Generated test cases (auto-created on first generation)
├── .env                   # API key (you must create this)
├── requirements.txt
└── README.md
```

---

## Prerequisites

- Python 3.9 or higher
- A Google Gemini API key — get one at [aistudio.google.com](https://aistudio.google.com)

---

## Setup & Run

**1. Clone the repository**
```bash
git clone <your-repo-url>
cd <project-folder>
```

**2. Create and activate a virtual environment** *(recommended)*
```bash
python -m venv venv

# Windows
venv\Scripts\activate

# macOS / Linux
source venv/bin/activate
```

**3. Install dependencies**
```bash
pip install -r requirements.txt
```

**4. Create your `.env` file**

Create a file named `.env` in the project root and add your Gemini API key:
```
GEMINI_API_KEY=your_api_key_here
```

**5. Run the app**
```bash
streamlit run testcase_creation_final.py
```

The app will open automatically at `http://localhost:8501`

---

## How to Use

1. **Select a module** from the sidebar (Chat / File Management / Prompt Library)
2. **Select a feature** from the dropdown
3. Optionally **edit the Feature Description** to add extra context for that generation
4. **Choose test case types** — Positive, Negative, Edge (any combination)
5. *(Optional)* Upload a previously generated Excel in the sidebar to skip duplicate test cases
6. Click **Generate Test Cases**
7. Preview the results and click **Download Excel Test Cases**

---

## Feature Database

On first run, `features_db.json` is auto-created from the defaults built into the app.
From that point on, the app reads exclusively from `features_db.json`.

- **To add a feature via UI** — use the "Add New Feature" expander in the app
- **To edit an existing feature** — edit `features_db.json` directly and restart the app
- **To reset to defaults** — delete `features_db.json` and restart; it will be regenerated

---

## Excel Output

Each time you generate test cases, a new sheet is added to `TestCases_Final.xlsx` with the naming format:

```
Run_YYYYMMDD_HHMMSS
```

This means previous runs are never overwritten — all generations are preserved in separate sheets.

**Columns in each sheet:**

| Column | Description |
|---|---|
| Scenario ID | e.g. TS001 |
| Scenario Title | Descriptive scenario name |
| Test Case ID | e.g. TC001 (globally sequential) |
| Test Case Title | Descriptive test case name |
| Preconditions | Setup required before execution |
| Test Type | Positive / Negative / Edge |
| Automation Feasible | Yes / No |
| Test Data | Specific realistic test values |
| Step # | Step 1, Step 2, Step 3 … |
| Test Step Description | Exact manual execution instruction |
| Expected Result | Precise verifiable outcome |

---

## Notes

- If generation stops due to a quota limit, a **Retry** button appears automatically — no need to re-fill any fields
- The Feature Description box is editable before each generation; any changes are session-only and not saved to the database
- Make sure `TestCases_Final.xlsx` is **closed** in Excel before generating, otherwise the save will fail

---

## Troubleshooting

| Issue | Fix |
|---|---|
| `GEMINI_API_KEY not found` | Make sure `.env` file exists in the project root with the correct key |
| `PermissionError` on Excel save | Close `TestCases_Final.xlsx` in Excel and try again |
| JSON parse error on generation | The model returned malformed output — click Retry or rephrase the feature description |
| Features not updating after edit | Delete `features_db.json` and restart if you edited `DEFAULT_FEATURES` in the code |