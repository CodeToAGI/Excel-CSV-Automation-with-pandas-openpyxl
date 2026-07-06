import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils.dataframe import dataframe_to_rows

# ====================== CONFIG ======================
CSV_FILE = 'sales.csv'          # ← Change to your own CSV file
OUTPUT_EXCEL = 'clean_report.xlsx'

print("🚀 Starting ReportBot Challenge Solution...\n")

# ====================== STEP 1: LOAD ======================
df = pd.read_csv(CSV_FILE, encoding='utf-8')
print("✅ Step 1: File loaded successfully!")
print(f"   Shape: {df.shape}")
print(f"   Columns: {list(df.columns)}")
print("\n" + "="*60)

# ====================== STEP 2: EXPLORE ======================
print("🔍 Exploring data...")
print(df.info())
print("\nMissing values:")
print(df.isnull().sum())
print("\n" + "="*60)

# ====================== STEP 2: CLEAN ======================
print("🧹 Cleaning data...")

# Drop rows with any missing values
df = df.dropna()

# Fix data types
if 'Sales' in df.columns:
    df['Sales'] = pd.to_numeric(df['Sales'], errors='coerce')

# Strip whitespace from text columns
for col in df.select_dtypes(include='object').columns:
    df[col] = df[col].str.strip()

# Remove duplicates
df = df.drop_duplicates()

print(f"✅ After cleaning: {df.shape[0]} rows remaining")
print("\n" + "="*60)

# ====================== STEP 3: FILTER ======================
# Example: Filter high sales (change condition as needed)
if 'Sales' in df.columns:
    high_sales = df[df['Sales'] > 1000].copy()
    print(f"✅ Filtered: {len(high_sales)} rows where Sales > 1000")
else:
    high_sales = df.copy()
    print("✅ No 'Sales' column — using full cleaned data")

# Sort by Sales (descending)
if 'Sales' in high_sales.columns:
    high_sales = high_sales.sort_values('Sales', ascending=False)

print("\n" + "="*60)

# ====================== STEP 4: WRITE FORMATTED EXCEL ======================
print("📊 Creating formatted Excel report...")

wb = Workbook()
ws = wb.active
ws.title = "Clean Data"

# Write data
for r in dataframe_to_rows(high_sales, index=False, header=True):
    ws.append(r)

# Style header
header_font = Font(bold=True, color="00FF00")
header_fill = PatternFill(start_color="002200", end_color="002200", fill_type="solid")

for cell in ws[1]:
    cell.font = header_font
    cell.fill = header_fill

# Auto-adjust column widths
for column in ws.columns:
    max_length = 0
    column_letter = column[0].column_letter
    for cell in column:
        try:
            if len(str(cell.value)) > max_length:
                max_length = len(str(cell.value))
        except:
            pass
    adjusted_width = min(max_length + 2, 50)
    ws.column_dimensions[column_letter].width = adjusted_width

# ====================== BONUS: Summary Sheet ======================
ws_summary = wb.create_sheet(title="Summary")

# Groupby example
if 'Region' in df.columns and 'Sales' in df.columns:
    summary = df.groupby('Region')['Sales'].agg(['sum', 'count', 'mean']).round(2)
    summary = summary.reset_index()
    
    for r in dataframe_to_rows(summary, index=False, header=True):
        ws_summary.append(r)
    
    # Style summary header
    for cell in ws_summary[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(start_color="1e3a8a", end_color="1e3a8a", fill_type="solid")

print(f"✅ Report saved as: {OUTPUT_EXCEL}")
print("   → Two sheets: 'Clean Data' + 'Summary'")

wb.save(OUTPUT_EXCEL)
print("\n🎉 Challenge COMPLETE! Open the Excel file and check your results.")
