import os
import pandas as pd
import tabula
import re

# -----------------------------
# CONFIGURATION
# -----------------------------
PDF_FOLDER = "C:\\Users\\vaith\\Downloads\\Statements\\Vaithi\\"          # Folder containing PDF files
OUTPUT_EXCEL = "C:\\Users\\vaith\\Downloads\\Statements\\Extracted\\combined_output.xlsx"


def fill_nan_columns(df):
    cols = []
    for i, c in enumerate(df.columns):
        if pd.isna(c) or str(c).strip() == '':
            cols.append(f'col_{i}')
        else:
            cols.append(str(c).strip())
    df = df.copy()
    df.columns = cols
    return df
def flatten_columns(df):
    if isinstance(df.columns, pd.MultiIndex):
        df = df.copy()
        df.columns = [' '.join([str(x).strip() for x in col if str(x) != 'nan']).strip() for col in df.columns.values]
    # drop Unnamed columns if they are truly empty
   # df = df.loc[:, ~df.columns.astype(str).str.lower().str.startswith('unnamed')]
    return df
def normalize_columns(df):
    df = df.copy()
    df.columns = [str(c).strip().lower().replace('\n', ' ').replace('\r', '') for c in df.columns]
    return df
def collapse_row_text(df):
    df = df.copy()
    # join non-NaN values in each row into a single string
    df['row_text'] = (
        df.astype(str)
          .replace('nan', pd.NA)
          .apply(lambda row: ' '.join([str(x) for x in row if pd.notna(x)]), axis=1)
          .str.replace(r'\s+', ' ', regex=True)
          .str.strip()
    )
    return df
def parse_transactions(df):
    df = collapse_row_text(df)
    records = []
    date_re = r'^(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)\s+\d{1,2}'
    for txt in df['row_text']:
        if not txt:
            continue
        # Example parsing: extract date, description, amount at end
        date_match = re.match(date_re, txt)
        date = date_match.group(0) if date_match else ''
        nums = re.findall(r'(-?\d{1,3}(?:[,\d]*\d)?(?:\.\d{1,2})?)', txt)
        amount = nums[-1] if nums else ''
        # crude split: remove amount from end to get description
        desc = txt
        if amount:
            desc = txt[:txt.rfind(amount)].strip()
        records.append({'Date': date, 'Description': desc, 'Amount': amount})
    out = pd.DataFrame(records)
    # clean amount
    out['Amount'] = (
        out['Amount'].astype(str)
        .str.replace(',', '')
        .str.strip()
        .replace('', pd.NA)
    )
    out['Amount'] = pd.to_numeric(out['Amount'], errors='coerce')
    return out
def fix_columns(df):
    df = df.copy()

    # Drop unnamed columns
    df = df.loc[:, ~df.columns.astype(str).str.lower().str.startswith('unnamed')]

    # Normalize known columns
    rename_map = {
        'date description': 'date_description',
        'balance ($)': 'Amount',
        'from your account ($)': 'from your account ($)',
        'to your account ($)': 'to your account ($)'
    }
    df = df.rename(columns=rename_map)

    # Split date + description
    if 'date_description' in df.columns:
        df[['Date', 'Description']] = df['date_description'].str.extract(
            r'^(?P<Date>[A-Za-z]{3}\s+\d{1,2})\s+(?P<Description>.*)$'
        )
        df = df.drop(columns=['date_description'])

    # Ensure Amount column exists
    if 'Amount' not in df.columns:
        df['Amount'] = None

    # Reorder
    desired = ['Date', 'Description', 'from your account ($)', 'to your account ($)', 'Amount']
    df = df.reindex(columns=desired)

    return df
def drop_irrelevant_rows(df):
    """
    Removes garbage rows after the header and keeps only rows
    that start with a valid date like 'Jul 23', 'Aug 01', etc.
    """
    df = df.copy()

    # Collapse each row into a single text string (ignoring NaNs)
    df['row_text'] = (
        df.astype(str)
          .replace('nan', '')
          .apply(lambda row: ' '.join([x for x in row if x.strip() != '']), axis=1)
          .str.replace(r'\s+', ' ', regex=True)
          .str.strip()
    )

    # Regex for dates like "Jul 23"
    date_re = r'^(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)\s+\d{1,2}'

    # Find the first row that starts with a date
    start_idx = None
    for i, txt in enumerate(df['row_text']):
        if re.match(date_re, txt):
            start_idx = i
            break

    # If no valid row found, return empty DF
    if start_idx is None:
        return df.iloc[0:0]

    # Keep only rows from the first valid transaction onward
    cleaned = df.iloc[start_idx:].reset_index(drop=True)

    # Remove helper column
    cleaned = cleaned.drop(columns=['row_text'])

    return cleaned
def clean_columns(df):
    print("Original DF:")
    print("COLUMNS:", df.columns.tolist())
    df = fill_nan_columns(df)
    df = flatten_columns(df)
    df = normalize_columns(df)
    df = fix_columns(df) 
    df = drop_irrelevant_rows(df)
    print("After cleaning:")
    print("COLUMNS:", df.columns.tolist())

    return df
def is_transaction_table(df):
    """
    Returns True if ANY row in the table contains a valid date like 'May 20'.
    This ensures continuation pages are not dropped.
    """
    date_re = r'(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)\s+\d{1,2}'

    for _, row in df.iterrows():
        text = ' '.join([str(x) for x in row if str(x).strip() not in ('', 'nan')])
        if re.search(date_re, text):
            return True

    return False



# -----------------------------
# FUNCTION: Extract tables from a single PDF
# -----------------------------
def extract_pdf_tables(pdf_path):
    try:
        tables = tabula.read_pdf(pdf_path, pages="all", multiple_tables=True)
        return tables
    except Exception as e:
        print(f"Error reading {pdf_path}: {e}")
        return []
# -----------------------------
# MAIN PROCESS
# -----------------------------
def process_pdfs_to_excel():
    all_dataframes = []  # For consolidated sheet
    writer = pd.ExcelWriter(OUTPUT_EXCEL, engine="xlsxwriter")

    pdf_files = [f for f in os.listdir(PDF_FOLDER) if f.lower().endswith(".pdf")]

    if not pdf_files:
        print("No PDF files found in folder.")
        return

    sheet_counter = 2  # Sheet1 is reserved for consolidated data

    for pdf in pdf_files:
        pdf_path = os.path.join(PDF_FOLDER, pdf)
        print(f"Processing: {pdf}")

        tables = extract_pdf_tables(pdf_path)
        if not tables:
         dfs = pd.DataFrame()   # empty result
        else:
         tables = [t for t in tables if isinstance(t, pd.DataFrame) and not t.empty]
         valid_tables = []
        for df in tables:
            if is_transaction_table(df):
                valid_tables.append(df)
            else:
                print("Skipping non-transaction table:", df.columns.tolist())

        tables = [clean_columns(df) for df in valid_tables]
        dfs = pd.concat(tables, ignore_index=True) if tables else pd.DataFrame()
       # dfs = parse_transactions(dfs)
        tables = [dfs]
        print(tables)
        if not tables:
            print(f"No tables found in {pdf}")
            continue

        # Combine all tables from this PDF into one sheet
        combined_pdf_df = pd.concat(tables, ignore_index=True)

        # Add to consolidated list
        all_dataframes.append(combined_pdf_df)

        # Write this PDF's data to its own sheet
        sheet_name = f"PDF_{sheet_counter-1}"
        combined_pdf_df.to_excel(writer, sheet_name=pdf, index=False)

        sheet_counter += 1

    # -----------------------------
    # WRITE CONSOLIDATED SHEET
    # -----------------------------
    if all_dataframes:
        consolidated_df = pd.concat(all_dataframes, ignore_index=True)
        consolidated_df.to_excel(writer, sheet_name="Consolidated", index=False)
    else:
        print("No data extracted from any PDF.")

    writer.close()
    print(f"\nExcel file created: {OUTPUT_EXCEL}")


# -----------------------------
# RUN SCRIPT
# -----------------------------
if __name__ == "__main__":
    process_pdfs_to_excel()