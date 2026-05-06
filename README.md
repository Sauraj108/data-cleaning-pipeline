# 🧹 Data Cleaning & Reporting Automation Pipeline

Automated pipeline for cleaning, analyzing, and reporting data using Python.  
Built with **Pandas**, **Openpyxl**, **Seaborn**, and **Matplotlib**.

---

## 📌 Features

- ✅ Auto-loads CSV and Excel files from a folder
- ✅ Removes duplicate records
- ✅ Handles missing values (median fill / flagging)
- ✅ Standardizes data (date formats, whitespace, case)
- ✅ Validates data types for each column
- ✅ Generates summary tables (by Category, Region, etc.)
- ✅ Exports Bar chart and Line chart automatically
- ✅ Creates Excel report with 3 sheets: Cleaned Data, Summary, Metadata
- ✅ Optional email notification after pipeline runs

---

## 📁 Folder Structure

```
DataPipeline/
│
├── pipeline.py           ← Main script (yahi chalana hai)
├── README.md             ← Ye file
│
├── input_data/           ← Apni CSV/Excel files yahan daalo
├── output_reports/       ← Cleaned Excel report yahan aayegi
└── charts/               ← Bar aur Line charts yahan save honge
```

---

## ⚙️ Setup — Pehli baar kaise setup kare

### 1. Python Install karo
[python.org](https://python.org) se Python 3.11+ download karo.  
Install karte waqt **"Add Python to PATH"** zaroor tick karo.

### 2. Required Libraries Install karo
CMD ya Terminal mein ye command chalao:

```bash
pip install pandas openpyxl seaborn matplotlib
```

### 3. Folder Structure banao

```
C:\DataPipeline\
├── input_data\
├── output_reports\
└── charts\
```

### 4. Script Run karo

```bash
python C:\DataPipeline\pipeline.py
```

---

## 📊 Output Files

| File | Location | Description |
|------|----------|-------------|
| `cleaned_report_YYYYMMDD_HHMMSS.xlsx` | `output_reports/` | 3-sheet Excel report |
| `bar_chart.png` | `charts/` | Category-wise distribution |
| `line_chart.png` | `charts/` | Time series trend (agar date column ho) |

---

## 📧 Email Notification (Optional)

`pipeline.py` ke end mein ye section uncomment karo:

```python
send_email_notification(
    stats        = stats,
    to_email     = "recipient@gmail.com",
    from_email   = "your_email@gmail.com",
    app_password = "xxxx xxxx xxxx xxxx"   # Gmail App Password
)
```

**Gmail App Password kaise banaye:**
1. [myaccount.google.com](https://myaccount.google.com) → Security
2. 2-Step Verification ON karo
3. App Passwords → Name: `DataPipeline` → Create
4. 16 digit password copy karo → script mein paste karo

---

## ⏰ Auto Schedule (Windows Task Scheduler)

Pipeline ko daily weekdays (Mon–Fri) automatically chalane ke liye:

1. Start → `Task Scheduler` kholo
2. `Create Basic Task` → Name: `DataPipeline_Weekdays`
3. Trigger: `Daily` → Time: `09:00 AM`
4. Action: `Start a program`
   - Program: `python`
   - Arguments: `C:\DataPipeline\pipeline.py`
5. Properties → Triggers → Edit → Mon to Fri only tick karo

---

## 🔁 Reuse for Different Datasets

Koi bhi nayi CSV/Excel file `input_data/` folder mein daalo aur script chalao — automatically process ho jayegi!

Individual functions bhi alag se use kar sakte ho:

```python
from pipeline import remove_duplicates, handle_missing_values, standardize_data

df, removed = remove_duplicates(df)
df, missing = handle_missing_values(df)
df = standardize_data(df)
```

---

## 🛠️ Tech Stack

| Tool | Version | Use |
|------|---------|-----|
| Python | 3.11+ | Core language |
| Pandas | Latest | Data manipulation |
| Openpyxl | Latest | Excel read/write |
| Seaborn | Latest | Charts |
| Matplotlib | Latest | Chart rendering |

---

## 👨‍💻 Author

Made with ❤️ for automating repetitive data workflows.
