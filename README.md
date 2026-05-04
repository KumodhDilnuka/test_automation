# 🔤 Transliteration Accuracy Testing – Singlish to Sinhala

An automated testing tool that evaluates the accuracy of **Singlish → Sinhala** transliteration using the [Pixel's Suite Chat Translator](https://www.pixelssuite.com/chat-translator).

The script reads test cases from an Excel file, types each Singlish input into the translator, captures the Sinhala output, and compares it with the expected result — marking each test case as **PASS** or **FAIL**.

---

## 📋 Prerequisites

Before setting up the project, make sure you have:

| Requirement | Version | Notes |
|------------|---------|-------|
| **Python** | 3.11 or 3.12 | Download from [python.org](https://www.python.org/downloads/) |
| **Google Chrome** | Latest | Download from [google.com/chrome](https://www.google.com/chrome/) |
| **pip** | Latest | Comes with Python (upgrade with `pip install -U pip`) |

> ⚠️ During Python installation, make sure to check **"Add Python to PATH"**.

---

## 🚀 Setup Instructions

### Step 1: Extract the Project

1. Save the ZIP file to your **D: drive**
2. Extract it so the folder structure is:
   ```
   D:\test_automation\
   ├── test_automation.py
   ├── Assignment 1 - Test cases.xlsx
   ├── requirements.txt
   └── README.md
   ```

### Step 2: Open Command Prompt

1. Press `Win + R`, type `cmd`, and press Enter
2. Navigate to the project folder:
   ```cmd
   cd /d D:\test_automation
   ```

### Step 3: Create a Virtual Environment (Recommended)

```cmd
python -m venv venv
venv\Scripts\activate
```

> You should see `(venv)` appear at the beginning of your command prompt.

### Step 4: Install Dependencies

```cmd
pip install -U pip
pip install -r requirements.txt
```

### Step 5: Install Playwright Browsers

```cmd
playwright install
```

This downloads the Chromium browser that Playwright uses for automation.

---

## 📝 Preparing Test Cases

1. Open **`Assignment 1 - Test cases.xlsx`** in Excel
2. Fill in the following columns:

   | Column | What to enter |
   |--------|--------------|
   | **Test Case ID** | A unique ID like TC001, TC002, etc. |
   | **Input length type** | `S` (Short), `M` (Medium), or `L` (Long) |
   | **Input** | The Singlish text to transliterate |
   | **Expected output** | The expected Sinhala translation |

3. **DO NOT** enter values under `Actual output` or `Status` — the script fills these automatically.

4. **⚠️ IMPORTANT: Close the Excel file before running the script!**
   (The script cannot write to a file that's open in Excel)

---

## ▶️ Running the Script

### Basic Usage

```cmd
python test_automation.py --excel "Assignment 1 - Test cases.xlsx" --url "https://www.pixelssuite.com/chat-translator"
```

### Full Command (with all options)

```cmd
python test_automation.py --excel "Assignment 1 - Test cases.xlsx" --url "https://www.pixelssuite.com/chat-translator" --wait-ms 5000 --type-delay-ms 80 --slow-mo-ms 200 --save-every 1 --keep-open
```

### Command-Line Options

| Option | Default | Description |
|--------|---------|-------------|
| `--excel` | `Assignment 1 - Test cases.xlsx` | Path to the Excel test cases file |
| `--url` | `https://www.pixelssuite.com/chat-translator` | URL of the transliteration tool |
| `--wait-ms` | `5000` | Wait time (ms) after clicking Transliterate |
| `--type-delay-ms` | `80` | Delay (ms) between each keystroke |
| `--slow-mo-ms` | `200` | Slow-motion delay for all browser actions |
| `--save-every` | `1` | Save Excel after every N test cases |
| `--keep-open` | *(off)* | Keep browser open after all tests finish |

---

## 📊 Understanding Results

After the script runs, reopen the Excel file. You'll see two columns filled in:

| Status | Meaning |
|--------|---------|
| **PASS** ✅ | Actual output matches the expected output exactly |
| **FAIL** ❌ | Actual output is different from expected output |
| **COLLECTED** 📥 | No expected output was provided — output was just captured |
| **ERROR** ⚠️ | Something went wrong while testing this row |

### Terminal Output Example

```
🔄 Testing [TC001]: "mama"
   → ✅ PASS
🔄 Testing [TC002]: "oya kohomada"
   → ❌ FAIL
     Expected: ඔය කොහොමද
     Actual:   ඔයා කොහොමද

📊 TEST SUMMARY
──────────────────────────────────────
   Total processed : 10
   ✅ Passed       : 8
   ❌ Failed       : 2
   📥 Collected    : 0
──────────────────────────────────────
```

---

## ✏️ Post-Test: Adding Manual Columns

After reviewing the results, add two additional columns in Excel next to the `Status` column:

| Column | Description |
|--------|-------------|
| **Singlish input types covered** | What types of Singlish inputs are tested (e.g., single word, sentence, numbers, mixed) |
| **Evidence or rationale for the input type covered** | Explanation of why this input type was chosen for testing |

Fill these columns manually based on your assessment.

---

## 🔧 Troubleshooting

| Problem | Solution |
|---------|----------|
| `Python was not found` | Install Python and check "Add to PATH" during installation |
| `ModuleNotFoundError: No module named 'playwright'` | Run `pip install -r requirements.txt` |
| `Error saving Excel file` | Close the Excel file before running the script |
| `Could not find textareas on the page` | Check your internet connection; the website may be down |
| `Timeout waiting for element` | Increase `--wait-ms` (e.g., `--wait-ms 10000`) |
| Browser doesn't open | Run `playwright install` to download the browser |

---

## 📁 Project Structure

```
test_automation/
├── test_automation.py                 # Main automation script
├── Assignment 1 - Test cases.xlsx     # Excel file with test cases
├── requirements.txt                   # Python dependencies
└── README.md                          # This file
```

---

## 📌 Important Notes

- Always **close the Excel file** before running the script
- The script uses **Chromium** browser (installed by Playwright)
- An **internet connection** is required to access the transliteration website
- Results are saved to the **same Excel file** after each test case
- If the script is interrupted, results processed so far are already saved
