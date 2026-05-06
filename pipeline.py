"""
====================================================
  DATA CLEANING & REPORTING AUTOMATION PIPELINE
  Banaya gaya: Step-by-step samajhne ke liye
====================================================

KAISE USE KARO:
1. Apni CSV/Excel files 'input_data' folder mein daalo
2. Neeche FILE PATH set karo (Line 30 ke paas)
3. Terminal mein type karo: python pipeline.py
4. 'output_reports' folder mein cleaned Excel file milegi!
"""

import os
import glob
import pandas as pd
import numpy as np
import matplotlib
matplotlib.use('Agg')  # Server/no-display mode
import matplotlib.pyplot as plt
import seaborn as sns
from datetime import datetime
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
import smtplib
from email.mime.text import MIMEText


# ============================================================
#  STEP 1: FILE PATHS — YAHAN APNA FOLDER PATH SET KARO
# ============================================================

INPUT_FOLDER  = r"C:\DataPipeline\input_data"      # <-- Yahan apna input folder daalo
OUTPUT_FOLDER = r"C:\DataPipeline\output_reports"  # <-- Yahan output folder
CHARTS_FOLDER = r"C:\DataPipeline\charts"          # <-- Charts yahan save honge

# Folders automatically create ho jayenge agar exist nahi karte
for folder in [INPUT_FOLDER, OUTPUT_FOLDER, CHARTS_FOLDER]:
    os.makedirs(folder, exist_ok=True)


# ============================================================
#  STEP 2: DATA LOAD KARO — CSV ya Excel dono chalega
# ============================================================

def load_all_files(folder_path):
    """
    Folder se saari CSV aur Excel files load karta hai.
    Ek badi dataframe mein combine karta hai.
    """
    all_data = []
    files_found = []

    # CSV files dhundho
    csv_files  = glob.glob(os.path.join(folder_path, "*.csv"))
    # Excel files dhundho
    xlsx_files = glob.glob(os.path.join(folder_path, "*.xlsx"))
    excel_files = glob.glob(os.path.join(folder_path, "*.xls"))

    all_files = csv_files + xlsx_files + excel_files

    if not all_files:
        print("⚠️  Koi file nahi mili! Check karo input_data folder mein files hain.")
        return pd.DataFrame(), []

    for file in all_files:
        try:
            if file.endswith(".csv"):
                try:
                    df = pd.read_csv(file, encoding='utf-8', encoding_errors='replace')
                except TypeError:
                    # Purane pandas ke liye fallback
                    df = pd.read_csv(file, encoding='latin-1')
            else:
                df = pd.read_excel(file)

            df['_source_file'] = os.path.basename(file)  # Track karo konsi file se aya
            all_data.append(df)
            files_found.append(os.path.basename(file))
            print(f"✅ Loaded: {os.path.basename(file)} — {len(df)} rows")
        except Exception as e:
            print(f"❌ Error loading {file}: {e}")

    if all_data:
        combined = pd.concat(all_data, ignore_index=True)
        print(f"\n📊 Total rows loaded: {len(combined)}")
        return combined, files_found
    return pd.DataFrame(), []


# ============================================================
#  STEP 3: CLEANING FUNCTIONS — Data saaf karna
# ============================================================

def remove_duplicates(df):
    """Duplicate rows hata do"""
    before = len(df)
    # _source_file column ko ignore karke duplicates check karo
    cols = [c for c in df.columns if c != '_source_file']
    df = df.drop_duplicates(subset=cols)
    after = len(df)
    removed = before - after
    print(f"🔁 Duplicates removed: {removed}")
    return df, removed


def handle_missing_values(df):
    """
    Missing values handle karo:
    - Numbers ke liye: mean se fill karo
    - Text ke liye: 'Unknown' se fill karo
    - Date ke liye: mark karo
    """
    missing_report = {}

    for col in df.columns:
        missing_count = df[col].isna().sum()
        if missing_count > 0:
            missing_report[col] = missing_count

            # Number column hai?
            if pd.api.types.is_numeric_dtype(df[col]):
                fill_val = df[col].median()  # Median use karo (outliers se safe)
                df[col] = df[col].fillna(fill_val)
                print(f"📝 '{col}': {missing_count} missing → filled with median ({fill_val:.2f})")

            # Date column hai?
            elif 'date' in col.lower() or 'time' in col.lower():
                df[col] = df[col].fillna('DATE_MISSING')
                print(f"📅 '{col}': {missing_count} missing → flagged as DATE_MISSING")

            # Text column hai?
            else:
                df[col] = df[col].fillna('Unknown')
                print(f"📝 '{col}': {missing_count} missing → filled with 'Unknown'")

    if not missing_report:
        print("✅ Koi missing values nahi mili!")

    return df, missing_report


def standardize_data(df):
    """
    Data standardize karo:
    - Text columns: trim spaces, consistent case
    - Date columns: standard format mein convert
    - Whitespace remove karo
    """
    for col in df.columns:
        if col.startswith('_'):
            continue

        # Text/string columns ke liye
        if df[col].dtype == object:
            df[col] = df[col].astype(str).str.strip()  # Extra spaces hataao
            df[col] = df[col].str.title()               # Har word ka pehla letter capital

            # Date jaisi column hai? Try to parse
            if any(keyword in col.lower() for keyword in ['date', 'time', 'dt']):
                try:
                    df[col] = pd.to_datetime(df[col], errors='coerce')
                    df[col] = df[col].dt.strftime('%Y-%m-%d')  # Standard format: YYYY-MM-DD
                    print(f"📅 '{col}': Date format standardized to YYYY-MM-DD")
                except Exception:
                    pass

    print("✅ Data standardization complete!")
    return df


def validate_data_types(df):
    """
    Har column ka data type check karo aur report karo.
    Ye function sirf report karta hai, change nahi karta.
    """
    type_report = {}
    print("\n📋 Column Data Types:")
    for col in df.columns:
        dtype = str(df[col].dtype)
        null_count = df[col].isna().sum()
        unique_count = df[col].nunique()
        type_report[col] = {
            'dtype': dtype,
            'null_count': null_count,
            'unique_values': unique_count
        }
        print(f"   {col}: {dtype} | Nulls: {null_count} | Unique: {unique_count}")

    return type_report


# ============================================================
#  STEP 4: SUMMARY TABLES — Data summarize karo
# ============================================================

def generate_summary(df):
    """
    Key columns ke basis pe summary table banao.
    Date, Category, Region columns automatically detect karta hai.
    """
    summary_frames = {}

    # Basic statistics
    numeric_cols = df.select_dtypes(include=[np.number]).columns.tolist()
    if numeric_cols:
        summary_frames['Overall Stats'] = df[numeric_cols].describe().round(2)

    # Category columns dhundho
    category_keywords = ['category', 'cat', 'type', 'region', 'area', 'city',
                         'department', 'dept', 'product', 'status']
    for col in df.columns:
        if any(kw in col.lower() for kw in category_keywords):
            if df[col].nunique() < 50:  # Too many unique values = skip
                if numeric_cols:
                    grp = df.groupby(col)[numeric_cols[:3]].agg(['sum', 'mean', 'count']).round(2)
                    summary_frames[f'By {col}'] = grp
                    print(f"📊 Summary created: By {col}")

    return summary_frames


# ============================================================
#  STEP 5: CHARTS — Visual summaries banao
# ============================================================

def generate_charts(df, charts_folder):
    """
    Automatically charts banao:
    - Bar chart: categorical distributions
    - Line chart: time series trends
    """
    sns.set_style("whitegrid")
    plt.rcParams.update({'font.size': 11})
    chart_files = []

    numeric_cols = df.select_dtypes(include=[np.number]).columns.tolist()

    # --- Bar Chart: Distribution of first categorical column ---
    cat_cols = df.select_dtypes(include=['object']).columns
    cat_cols = [c for c in cat_cols if df[c].nunique() < 20 and c != '_source_file']

    if cat_cols and numeric_cols:
        col_to_plot = cat_cols[0]
        num_col = numeric_cols[0]

        fig, ax = plt.subplots(figsize=(10, 5))
        plot_data = df.groupby(col_to_plot)[num_col].sum().sort_values(ascending=False).head(15)
        plot_df = plot_data.reset_index()
        plot_df.columns = [col_to_plot, num_col]
        sns.barplot(data=plot_df, x=col_to_plot, y=num_col, hue=col_to_plot, palette='Blues_d', legend=False, ax=ax)
        ax.set_title(f'{num_col} by {col_to_plot}', fontsize=14, fontweight='bold')
        ax.set_xlabel(col_to_plot)
        ax.set_ylabel(num_col)
        plt.xticks(rotation=45, ha='right')
        plt.tight_layout()

        chart_path = os.path.join(charts_folder, 'bar_chart.png')
        plt.savefig(chart_path, dpi=150, bbox_inches='tight')
        plt.close()
        chart_files.append(chart_path)
        print(f"📊 Bar chart saved: bar_chart.png")

    # --- Line Chart: Time series (agar date column ho) ---
    date_cols = [c for c in df.columns if 'date' in c.lower() or 'time' in c.lower()]

    if date_cols and numeric_cols:
        date_col = date_cols[0]
        num_col  = numeric_cols[0]

        try:
            temp_df = df.copy()
            temp_df[date_col] = pd.to_datetime(temp_df[date_col], errors='coerce')
            temp_df = temp_df.dropna(subset=[date_col])

            if len(temp_df) > 1:
                trend = temp_df.groupby(date_col)[num_col].sum().reset_index()
                trend = trend.sort_values(date_col)

                fig, ax = plt.subplots(figsize=(12, 5))
                sns.lineplot(data=trend, x=date_col, y=num_col, marker='o', color='steelblue', ax=ax)
                ax.set_title(f'{num_col} Trend Over Time', fontsize=14, fontweight='bold')
                ax.set_xlabel('Date')
                ax.set_ylabel(num_col)
                plt.xticks(rotation=45, ha='right')
                plt.tight_layout()

                chart_path = os.path.join(charts_folder, 'line_chart.png')
                plt.savefig(chart_path, dpi=150, bbox_inches='tight')
                plt.close()
                chart_files.append(chart_path)
                print(f"📈 Line chart saved: line_chart.png")
        except Exception as e:
            print(f"⚠️  Line chart skip: {e}")

    return chart_files


# ============================================================
#  STEP 6: EXCEL REPORT BANAO — Multiple sheets ke saath
# ============================================================

def export_to_excel(df, summary_frames, type_report, stats, output_folder):
    """
    Final Excel file banao with 3 sheets:
    1. Cleaned Data   — saaf data
    2. Summary        — grouped summaries
    3. Metadata       — processing info
    """
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    output_path = os.path.join(output_folder, f"cleaned_report_{timestamp}.xlsx")

    with pd.ExcelWriter(output_path, engine='openpyxl') as writer:

        # --- Sheet 1: Cleaned Data ---
        df_export = df.drop(columns=['_source_file'], errors='ignore')
        df_export.to_excel(writer, sheet_name='Cleaned Data', index=False)

        # --- Sheet 2: Summary ---
        row_start = 0
        for title, frame in summary_frames.items():
            frame.to_excel(writer, sheet_name='Summary', startrow=row_start)
            row_start += len(frame) + 3  # Gap between tables

        if not summary_frames:
            pd.DataFrame({'Info': ['Summary not available — add category columns']}).to_excel(
                writer, sheet_name='Summary', index=False)

        # --- Sheet 3: Metadata ---
        meta_data = {
            'Field': [
                'Report Generated On',
                'Total Rows (After Cleaning)',
                'Total Columns',
                'Original Rows',
                'Rows Removed (Duplicates)',
                'Missing Values Handled',
                'Source Files'
            ],
            'Value': [
                datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                stats.get('final_rows', 'N/A'),
                stats.get('total_cols', 'N/A'),
                stats.get('original_rows', 'N/A'),
                stats.get('duplicates_removed', 0),
                str(stats.get('missing_handled', {}))[:200],
                ', '.join(stats.get('files_loaded', []))
            ]
        }
        pd.DataFrame(meta_data).to_excel(writer, sheet_name='Metadata', index=False)

    # Excel ko stylish banao
    _style_excel(output_path)
    print(f"\n✅ Report saved: {output_path}")
    return output_path


def _style_excel(filepath):
    """Excel mein colors aur formatting lagao"""
    try:
        wb = load_workbook(filepath)
        header_fill   = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
        header_font   = Font(color="FFFFFF", bold=True, size=11)
        header_align  = Alignment(horizontal='center', vertical='center')

        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            # Header row style karo
            for cell in ws[1]:
                cell.fill      = header_fill
                cell.font      = header_font
                cell.alignment = header_align
            # Column width auto-fit
            for col in ws.columns:
                max_len = max((len(str(c.value)) for c in col if c.value), default=10)
                ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 40)

        wb.save(filepath)
    except Exception as e:
        print(f"⚠️  Style apply nahi ho saka: {e}")


# ============================================================
#  STEP 7 (OPTIONAL): EMAIL NOTIFICATION
# ============================================================

def send_email_notification(stats, to_email, from_email, app_password):
    """
    Cleaning summary email karo.

    SETUP:
    1. Gmail use karo
    2. Gmail Settings → Security → 2-Step Verification ON karo
    3. App Passwords → "Mail" ke liye password generate karo
    4. Neeche wale variables fill karo
    """
    subject = f"Data Pipeline Report — {datetime.now().strftime('%Y-%m-%d')}"
    body = f"""
Namaste!

Aaj ki Data Cleaning Report:

✅ Original Rows   : {stats.get('original_rows', 'N/A')}
🔁 Duplicates Removed : {stats.get('duplicates_removed', 0)}
📝 Final Clean Rows   : {stats.get('final_rows', 'N/A')}
📁 Files Processed    : {', '.join(stats.get('files_loaded', []))}

Report file output_reports folder mein save ho gayi hai.

— Data Pipeline Bot
    """
    try:
        msg = MIMEText(body)
        msg['Subject'] = subject
        msg['From']    = from_email
        msg['To']      = to_email

        with smtplib.SMTP_SSL('smtp.gmail.com', 465) as server:
            server.login(from_email, app_password)
            server.send_message(msg)
        print("📧 Email notification sent!")
    except Exception as e:
        print(f"⚠️  Email send nahi hua: {e}")


# ============================================================
#  MAIN FUNCTION — Sab kuch yahan jodta hai
# ============================================================

def run_pipeline():
    print("=" * 60)
    print("  DATA CLEANING PIPELINE START")
    print(f"  Time: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    print("=" * 60)

    # 1. Data Load
    print("\n📂 Step 1: Files load ho rahi hain...")
    df, files_loaded = load_all_files(INPUT_FOLDER)
    if df.empty:
        print("❌ Pipeline band: Koi data nahi mila.")
        return
    original_rows = len(df)

    # 2. Clean Karo
    print("\n🧹 Step 2: Duplicates hata rahe hain...")
    df, duplicates_removed = remove_duplicates(df)

    print("\n📝 Step 3: Missing values fill kar rahe hain...")
    df, missing_report = handle_missing_values(df)

    print("\n🔤 Step 4: Data standardize kar rahe hain...")
    df = standardize_data(df)

    print("\n🔍 Step 5: Data types validate kar rahe hain...")
    type_report = validate_data_types(df)

    # 3. Summary
    print("\n📊 Step 6: Summary tables bana rahe hain...")
    summary_frames = generate_summary(df)

    # 4. Charts
    print("\n🎨 Step 7: Charts bana rahe hain...")
    chart_files = generate_charts(df, CHARTS_FOLDER)

    # 5. Stats collect karo
    stats = {
        'original_rows'     : original_rows,
        'final_rows'        : len(df),
        'total_cols'        : len(df.columns),
        'duplicates_removed': duplicates_removed,
        'missing_handled'   : missing_report,
        'files_loaded'      : files_loaded,
    }

    # 6. Export
    print("\n💾 Step 8: Excel report export kar rahe hain...")
    output_file = export_to_excel(df, summary_frames, type_report, stats, OUTPUT_FOLDER)

    # 7. Summary Print
    print("\n" + "=" * 60)
    print("  PIPELINE COMPLETE! 🎉")
    print("=" * 60)
    print(f"  Original Rows  : {original_rows}")
    print(f"  Clean Rows     : {len(df)}")
    print(f"  Removed        : {duplicates_removed} duplicates")
    print(f"  Charts Saved   : {len(chart_files)}")
    print(f"  Report Path    : {output_file}")
    print("=" * 60)

    # OPTIONAL: Email bhejo (apna email/password fill karo)
    # send_email_notification(
    #     stats       = stats,
    #     to_email    = "tumhara_email@gmail.com",
    #     from_email  = "tumhara_email@gmail.com",
    #     app_password= "xxxx xxxx xxxx xxxx"   # Gmail App Password
    # )

    return df


# ============================================================
#  SCRIPT DIRECTLY CHALAO YA SCHEDULE KARO
# ============================================================
if __name__ == "__main__":
    run_pipeline()
