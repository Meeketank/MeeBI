import re
import datetime as dt
from datetime import datetime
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

DATE_REGEXES = [
    re.compile(r'^\d{4}-\d{2}-\d{2}$'),  # YYYY-MM-DD
    re.compile(r'^\d{2}-\d{2}-\d{4}$'),  # DD-MM-YYYY
    re.compile(r'^\d{2}/\d{2}/\d{4}$'),  # DD/MM/YYYY or MM/DD/YYYY
    re.compile(r'^\d{2}-[A-Za-z]{3}-\d{4}$'),  # DD-MMM-YYYY (e.g. 15-Jan-2024)
    re.compile(r'^[A-Za-z]{3}-\d{2}$'),  # MMM-YY (e.g. Jan-24)
]

def is_date_string(val: str) -> bool:
    val_str = str(val).strip()
    if not val_str:
        return False
        
    for r in DATE_REGEXES:
        if r.match(val_str):
            return True
            
    # Try advanced parsing
    return parse_advanced_date(val_str) is not None

def clean_numeric_str(val: str) -> str:
    """Removes currency symbols, percentages, commas and spaces."""
    if not isinstance(val, str):
        return str(val)
    s = val.strip()
    # Remove symbols ₹, $, €, %, commas
    s = re.sub(r'[₹$€%, ]', '', s)
    return s

def profile_column(col_name: str, values: list) -> dict:
    """
    Analyzes list of values for a column and infers:
    - data_type: 'Date' | 'Currency' | 'Percentage' | 'Numeric' | 'Categorical' | 'Text' | 'Identifier'
    - classification: 'Measure' | 'Dimension'
    - stats: min, max, average, cardinality, missing_pct
    """
    non_null_vals = [v for v in values if v is not None and str(v).strip() != "" and str(v).strip().lower() != "nan"]
    total_count = len(values)
    non_null_count = len(non_null_vals)
    
    if total_count == 0:
        return {
            "data_type": "Text",
            "classification": "Dimension",
            "missing_pct": 100.0,
            "cardinality": 0
        }
        
    missing_pct = ((total_count - non_null_count) / total_count) * 100.0
    unique_vals = set(str(v).strip() for v in non_null_vals)
    cardinality = len(unique_vals)
    cardinality_pct = (cardinality / non_null_count * 100.0) if non_null_count > 0 else 0
    
    # 1. Check if column is a Date column
    date_matches = 0
    for v in non_null_vals:
        if isinstance(v, datetime) or isinstance(v, datetime.date.__class__):
            date_matches += 1
        elif is_date_string(v):
            date_matches += 1
            
    if non_null_count > 0 and (date_matches / non_null_count) >= 0.8:
        return {
            "data_type": "Date",
            "classification": "Dimension",
            "missing_pct": missing_pct,
            "cardinality": cardinality
        }
        
    # 2. Check if column is Numeric (including Currency and Percentage)
    numeric_matches = 0
    converted_floats = []
    has_percentage_symbols = False
    has_currency_symbols = False
    
    for v in non_null_vals:
        if isinstance(v, (int, float)):
            numeric_matches += 1
            converted_floats.append(float(v))
        else:
            v_str = str(v).strip()
            if '%' in v_str:
                has_percentage_symbols = True
            if any(sym in v_str for sym in ['₹', '$', '€', 'USD', 'INR', 'EUR']):
                has_currency_symbols = True
                
            cleaned = clean_numeric_str(v_str)
            try:
                val_f = float(cleaned)
                numeric_matches += 1
                converted_floats.append(val_f)
            except ValueError:
                pass
                
    if non_null_count > 0 and (numeric_matches / non_null_count) >= 0.8:
        # Determine exact sub-type
        col_name_lower = col_name.lower()
        
        is_percentage = has_percentage_symbols or any(kw in col_name_lower for kw in ['roi', 'percentage', 'rate', 'interest', '%', 'pct'])
        is_currency = has_currency_symbols or any(kw in col_name_lower for kw in ['amount', 'price', 'net', 'sales', 'revenue', 'usd', 'inr', 'fees', 'cost', 'taxes'])
        
        # Identifiers (like Zip, Year, ID) are numbers but are Dimensions
        is_id_like = any(kw in col_name_lower for kw in ['id', 'zip', 'code', 'year', 'sno', 'serial'])
        
        data_type = "Numeric"
        if is_percentage:
            data_type = "Percentage"
        elif is_currency:
            data_type = "Currency"
            
        classification = "Dimension" if is_id_like else "Measure"
        
        stats = {
            "min": min(converted_floats) if converted_floats else 0,
            "max": max(converted_floats) if converted_floats else 0,
            "avg": (sum(converted_floats) / len(converted_floats)) if converted_floats else 0
        }
        
        return {
            "data_type": data_type,
            "classification": classification,
            "missing_pct": missing_pct,
            "cardinality": cardinality,
            "stats": stats
        }
        
    # 3. Check for Identifier (high cardinality strings)
    col_name_lower = col_name.lower()
    if cardinality_pct >= 90.0 and cardinality > 10 and any(kw in col_name_lower for kw in ['id', 'key', 'code', 'serial', 'number', 'ref']):
        return {
            "data_type": "Identifier",
            "classification": "Dimension",
            "missing_pct": missing_pct,
            "cardinality": cardinality
        }
        
    # 4. Check for Categorical (low cardinality strings)
    if cardinality_pct < 15.0 or cardinality < 15:
        return {
            "data_type": "Categorical",
            "classification": "Dimension",
            "missing_pct": missing_pct,
            "cardinality": cardinality,
            "unique_values": list(unique_vals)[:20] # Return unique sample values for UI
        }
        
    # 5. Default to Text
    return {
        "data_type": "Text",
        "classification": "Dimension",
        "missing_pct": missing_pct,
        "cardinality": cardinality
    }

def profile_table(headers: list[str], rows: list[dict]) -> dict:
    """Profiles all columns in a table and returns a structured dictionary schema."""
    schema = {}
    for h in headers:
        col_vals = [r.get(h) for r in rows]
        schema[h] = profile_column(h, col_vals)
    return schema
