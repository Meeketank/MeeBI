import re
import datetime as dt
from dateutil import parser as date_parser

def parse_advanced_date(val_str: str) -> str | None:
    val_str = val_str.strip()
    if not val_str:
        return None
        
    MONTH_MAP = {
        'jan': 1, 'feb': 2, 'mar': 3, 'apr': 4, 'may': 5, 'jun': 6,
        'jul': 7, 'aug': 8, 'sep': 9, 'oct': 10, 'nov': 11, 'dec': 12,
        'january': 1, 'february': 2, 'march': 3, 'april': 4, 'june': 6,
        'july': 7, 'august': 8, 'september': 9, 'october': 10, 'november': 11, 'december': 12
    }
    
    # 1. Check for Month-YY (e.g. Sep-51, Oct-37, Jan-72) or Month-YYYY
    m_letters_digits = re.match(r'^([A-Za-z]+)-(\d{2,4})$', val_str)
    if m_letters_digits:
        m_name = m_letters_digits.group(1).lower()
        yr_str = m_letters_digits.group(2)
        if m_name in MONTH_MAP:
            m_num = MONTH_MAP[m_name]
            if len(yr_str) == 2:
                yy = int(yr_str)
                curr_yy = dt.datetime.now().year % 100
                year = (1900 + yy) if yy > (curr_yy + 10) else (2000 + yy)
            else:
                year = int(yr_str)
            return f"{year:04d}-{m_num:02d}-01"
            
    # 2. Check for YY-Month (e.g. 51-Sep) or YYYY-Month
    m_digits_letters = re.match(r'^(\d{2,4})-([A-Za-z]+)$', val_str)
    if m_digits_letters:
        yr_str = m_digits_letters.group(1)
        m_name = m_digits_letters.group(2).lower()
        if m_name in MONTH_MAP:
            m_num = MONTH_MAP[m_name]
            if len(yr_str) == 2:
                yy = int(yr_str)
                curr_yy = dt.datetime.now().year % 100
                year = (1900 + yy) if yy > (curr_yy + 10) else (2000 + yy)
            else:
                year = int(yr_str)
            return f"{year:04d}-{m_num:02d}-01"

    # 3. ISO Date with time suffix (e.g., 1972-01-01 00:00:00)
    m_iso = re.match(r'^(\d{4})[-/](\d{2})[-/](\d{2})', val_str)
    if m_iso:
        return f"{m_iso.group(1)}-{m_iso.group(2)}-{m_iso.group(3)}"

    # 4. Standard fallback
    try:
        if val_str.isdigit() and len(val_str) < 4:
            return None
        parsed = date_parser.parse(val_str)
        return parsed.strftime('%Y-%m-%d')
    except Exception:
        return None

def is_total_row(row: dict) -> bool:
    """Detects if a row is a subtotal or total row based on cell values."""
    for val in row.values():
        if val is not None:
            v_str = str(val).lower().strip()
            if v_str in ["total", "subtotal", "sum", "grand total", "grand_total", "totals"]:
                return True
            # Check if cell starts with "total "
            if v_str.startswith("total ") or v_str.startswith("subtotal "):
                return True
    return False

def clean_and_trace_table(headers: list[str], rows: list[dict], schema: dict) -> tuple[list[dict], list[dict]]:
    """
    Cleans table rows and traces the exact cleaning actions executed.
    Returns:
      (cleaned_rows, traces)
    """
    traces = []
    
    # 1. Purge completely empty rows
    initial_count = len(rows)
    non_empty_rows = []
    for r in rows:
        # Check if row has at least one cell that is not None and not empty string
        has_val = any(v is not None and str(v).strip() != "" for v in r.values())
        if has_val:
            non_empty_rows.append(r)
            
    empty_removed = initial_count - len(non_empty_rows)
    if empty_removed > 0:
        traces.append({
            "action": "Purged Empty Rows",
            "description": f"Removed {empty_removed} completely blank rows from the dataset."
        })
        
    # 2. Detect and purge subtotal/total rows
    filtered_rows = []
    total_removed = 0
    for r in non_empty_rows:
        if is_total_row(r):
            total_removed += 1
        else:
            filtered_rows.append(r)
            
    if total_removed > 0:
        traces.append({
            "action": "Purged Subtotal/Total Rows",
            "description": f"Identified and removed {total_removed} summary/total rows to prevent double counting during analysis."
        })
        
    # 3. Purge duplicate rows
    seen_fingerprints = set()
    deduped_rows = []
    for r in filtered_rows:
        # Create a hashable fingerprint (tuple of sorted items)
        fingerprint = tuple(sorted((k, str(v)) for k, v in r.items()))
        if fingerprint not in seen_fingerprints:
            seen_fingerprints.add(fingerprint)
            deduped_rows.append(r)
            
    duplicates_removed = len(filtered_rows) - len(deduped_rows)
    if duplicates_removed > 0:
        traces.append({
            "action": "Deduplicated Rows",
            "description": f"Removed {duplicates_removed} duplicate records."
        })
        
    # 4. Standardize Columns (trim spaces, parse dates, parse numeric text)
    cleaned_rows = []
    date_cols_standardized = set()
    numeric_cols_standardized = set()
    
    for r in deduped_rows:
        new_row = {}
        for col, val in r.items():
            col_profile = schema.get(col, {})
            data_type = col_profile.get("data_type", "Text")
            
            if val is None or str(val).strip() == "" or str(val).strip().lower() == "nan":
                new_row[col] = None
                continue
                
            val_str = str(val).strip()
            
            if data_type == "Date":
                # Standardize date to ISO
                parsed_date = parse_advanced_date(val_str)
                if parsed_date:
                    new_row[col] = parsed_date
                    date_cols_standardized.add(col)
                else:
                    new_row[col] = val_str
            elif data_type in ["Numeric", "Currency", "Percentage"]:
                # Cast to float/int
                cleaned = re.sub(r'[₹$€%, ]', '', val_str)
                try:
                    if '.' in cleaned:
                        new_row[col] = float(cleaned)
                    else:
                        new_row[col] = int(cleaned)
                    numeric_cols_standardized.add(col)
                except ValueError:
                    new_row[col] = val_str
            else:
                # Text/Categorical
                new_row[col] = val_str
                
        cleaned_rows.append(new_row)
        
    if date_cols_standardized:
        traces.append({
            "action": "Standardized Dates",
            "description": f"Parsed and standardized date fields to ISO format (YYYY-MM-DD) for columns: {', '.join(date_cols_standardized)}."
        })
        
    if numeric_cols_standardized:
        traces.append({
            "action": "Cleaned Numeric Values",
            "description": f"Parsed and cleaned numeric formats (casting numeric strings to actual numbers and stripping currency/percent symbols) for columns: {', '.join(numeric_cols_standardized)}."
        })
        
    return cleaned_rows, traces
