import openpyxl
from openpyxl.utils import get_column_letter
import os
import datetime as dt
import re

def get_excel_grid(sheet) -> list[list[any]]:
    """Reads all cells from a sheet and returns as a 2D grid (list of lists)."""
    grid = []
    max_row = sheet.max_row
    max_col = sheet.max_column
    
    # If the sheet is empty
    if max_row <= 1 and max_col <= 1 and sheet.cell(row=1, column=1).value is None:
        return []
        
    for r in range(1, max_row + 1):
        row_vals = []
        for c in range(1, max_col + 1):
            row_vals.append(sheet.cell(row=r, column=c).value)
        grid.append(row_vals)
    return grid

def find_contiguous_blocks(grid: list[list[any]], pad_distance: int = 1) -> list[dict]:
    """
    Finds contiguous blocks of non-empty cells in a 2D grid using BFS.
    Groups cells that are close to each other (defined by pad_distance) into a single table.
    """
    if not grid:
        return []
        
    rows = len(grid)
    cols = len(grid[0])
    
    # Binary occupancy mask
    occupied = [[False for _ in range(cols)] for _ in range(rows)]
    for r in range(rows):
        for c in range(cols):
            val = grid[r][c]
            if val is not None and str(val).strip() != "":
                occupied[r][c] = True
                
    visited = [[False for _ in range(cols)] for _ in range(rows)]
    blocks = []
    
    for r in range(rows):
        for c in range(cols):
            if occupied[r][c] and not visited[r][c]:
                # Start BFS to find the component
                component_cells = []
                queue = [(r, c)]
                visited[r][c] = True
                
                while queue:
                    curr_r, curr_c = queue.pop(0)
                    component_cells.append((curr_r, curr_c))
                    
                    # Search window based on padding distance
                    min_nr = max(0, curr_r - pad_distance)
                    max_nr = min(rows - 1, curr_r + pad_distance)
                    min_nc = max(0, curr_c - pad_distance)
                    max_nc = min(cols - 1, curr_c + pad_distance)
                    
                    for nr in range(min_nr, max_nr + 1):
                        for nc in range(min_nc, max_nc + 1):
                            if occupied[nr][nc] and not visited[nr][nc]:
                                visited[nr][nc] = True
                                queue.append((nr, nc))
                                
                # Determine bounding box of the component
                all_rs = [cell[0] for cell in component_cells]
                all_cs = [cell[1] for cell in component_cells]
                
                min_r, max_r = min(all_rs), max(all_rs)
                min_c, max_c = min(all_cs), max(all_cs)
                
                # Check minimum size (must have at least 2 rows and 2 columns)
                if (max_r - min_r >= 1) and (max_c - min_c >= 1):
                    blocks.append({
                        "min_row": min_r,
                        "max_row": max_r,
                        "min_col": min_c,
                        "max_col": max_c
                    })
                    
    return blocks

def find_header_row_index(sub_grid: list[list[any]]) -> int:
    """Grades the first few rows of a sub-grid to detect the most likely header row index."""
    if not sub_grid:
        return 0
        
    best_score = -1
    best_idx = 0
    
    header_keywords = {
        'id', 'name', 'date', 'amount', 'qty', 'quantity', 'total', 'net',
        'revenue', 'sales', 'cost', 'tax', 'customer', 'client', 'product',
        'price', 'category', 'status', 'description', 'value', 'type'
    }
    
    max_scan = min(len(sub_grid), 10)
    for idx in range(max_scan):
        row = sub_grid[idx]
        non_empty = [c for c in row if c is not None and str(c).strip() != ""]
        if not non_empty:
            continue
            
        # 1. Density
        density = len(non_empty) / len(row)
        
        # 2. Percentage of string types (not pure numeric string)
        string_count = 0
        for c in non_empty:
            c_str = str(c).strip()
            # Check if it's a number
            try:
                float(c_str.replace('%', '').replace('$', '').replace(',', ''))
            except ValueError:
                string_count += 1
                
        string_ratio = string_count / len(non_empty) if non_empty else 0
        
        # 3. Keyword matches
        kw_matches = sum(1 for c in non_empty if isinstance(c, str) and any(k in str(c).lower() for k in header_keywords))
        
        # 4. Uniqueness
        unique_ratio = len(set(str(c).strip() for c in non_empty)) / len(non_empty) if non_empty else 0
        
        # Combined weighted score
        score = (density * 2.0) + (string_ratio * 3.0) + (unique_ratio * 2.5) + (kw_matches * 1.5)
        
        if score > best_score:
            best_score = score
            best_idx = idx
            
    return best_idx

def format_excel_header(h_val) -> str:
    if h_val is None:
        return ""
        
    if isinstance(h_val, (dt.datetime, dt.date)):
        if h_val.day == 1:
            return h_val.strftime('%b-%y')  # e.g., 'Jan-72', 'Sep-51'
        else:
            return h_val.strftime('%d-%b-%y')  # e.g., '15-Jan-24'
            
    h_str = str(h_val).strip()
    
    # Check if the string matches an ISO datetime or date representation
    # e.g. 1972-01-01 00:00:00 or 1972-01-01T00:00:00
    m_iso = re.match(r'^(\d{4})[-/](\d{2})[-/](\d{2})(?:[T\s]\d{2}:\d{2}:\d{2}(?:\.\d+)?)?$', h_str)
    if m_iso:
        try:
            year = int(m_iso.group(1))
            month = int(m_iso.group(2))
            day = int(m_iso.group(3))
            d = dt.date(year, month, day)
            if d.day == 1:
                return d.strftime('%b-%y')
            else:
                return d.strftime('%d-%b-%y')
        except ValueError:
            pass
            
    return h_str

def detect_tables_in_workbook(filepath: str) -> dict:
    """
    Loads workbook and returns a structured dictionary of detected tables per sheet.
    """
    if not os.path.exists(filepath):
        return {"error": "File not found"}
        
    wb = openpyxl.load_workbook(filepath, data_only=True)
    results = {}
    
    for s_name in wb.sheetnames:
        sheet = wb[s_name]
        grid = get_excel_grid(sheet)
        if not grid:
            continue
            
        # Detect disjoint table blocks in the sheet grid
        blocks = find_contiguous_blocks(grid, pad_distance=1)
        detected_tables = []
        
        for idx, block in enumerate(blocks):
            # Try to find a title/label in the cell immediately above the table block
            extracted_title = ""
            if block["min_row"] > 0:
                row_above_idx = block["min_row"] - 1
                for col_idx in range(block["min_col"], min(block["max_col"] + 1, block["min_col"] + 3)):
                    cell_val = grid[row_above_idx][col_idx]
                    if cell_val is not None and str(cell_val).strip() != "":
                        cleaned_val = str(cell_val).strip()
                        if 2 < len(cleaned_val) < 40:
                            cleaned_title = "".join(c if c.isalnum() or c == "_" else "_" for c in cleaned_val)
                            cleaned_title = re.sub(r"_+", "_", cleaned_title).strip("_")
                            if cleaned_title:
                                extracted_title = cleaned_title
                                break

            if extracted_title:
                table_id = f"{s_name}_{extracted_title}_Table_{idx + 1}"
            else:
                table_id = f"{s_name}_Table_{idx + 1}"

            # Extract sub-grid representing this block
            sub_grid = []
            for r in range(block["min_row"], block["max_row"] + 1):
                row_vals = []
                for c in range(block["min_col"], block["max_col"] + 1):
                    row_vals.append(grid[r][c])
                sub_grid.append(row_vals)
                
            # Detect header index in the block sub-grid
            rel_header_idx = find_header_row_index(sub_grid)
            
            # The header labels
            raw_headers = sub_grid[rel_header_idx]
            headers = []
            name_counts = {}
            for col_idx, h_val in enumerate(raw_headers):
                h_name = format_excel_header(h_val)
                if h_name == "":
                    h_name = f"Column_{col_idx + 1}"
                
                # De-duplicate column names
                if h_name in name_counts:
                    name_counts[h_name] += 1
                    headers.append(f"{h_name}_{name_counts[h_name]}")
                else:
                    name_counts[h_name] = 1
                    headers.append(h_name)
            
            # Extract rows below header as data rows
            data_rows = []
            for r in range(rel_header_idx + 1, len(sub_grid)):
                row_vals = sub_grid[r]
                # Skip completely blank rows
                if not any(c is not None and str(c).strip() != "" for c in row_vals):
                    continue
                row_dict = {}
                for col_idx, h_name in enumerate(headers):
                    val = row_vals[col_idx] if col_idx < len(row_vals) else None
                    row_dict[h_name] = val
                data_rows.append(row_dict)
                
            # Format sheet ranges (e.g. A3:E50)
            range_str = f"{get_column_letter(block['min_col'] + 1)}{block['min_row'] + 1}:{get_column_letter(block['max_col'] + 1)}{block['max_row'] + 1}"
            
            detected_tables.append({
                "table_id": table_id,
                "sheet_name": s_name,
                "range": range_str,
                "headers": headers,
                "num_rows": len(data_rows),
                "num_cols": len(headers),
                "rows_preview": data_rows[:5],  # 5 rows for UI review
                "all_rows": data_rows,
                "relative_header_idx": rel_header_idx,
                "bbox": block
            })
            
        results[s_name] = detected_tables
        
    relationships = detect_table_relationships(results)
    return {
        "tables": results,
        "relationships": relationships
    }

import difflib

def clean_concept_str(s: str) -> str:
    """Normalize string for robust fuzzy comparison."""
    if not s:
        return ""
    return "".join(c for c in str(s).lower() if c.isalnum())

def get_similarity_score(s1: str, s2: str) -> float:
    """Calculates string similarity ratio using difflib SequenceMatcher."""
    clean1 = clean_concept_str(s1)
    clean2 = clean_concept_str(s2)
    if not clean1 or not clean2:
        return 0.0
    if clean1 == clean2:
        return 1.0
    if clean1 in clean2 or clean2 in clean1:
        return 0.9
    return difflib.SequenceMatcher(None, clean1, clean2).ratio()

def detect_table_relationships(all_tables_by_sheet: dict) -> list[dict]:
    """
    Scans all detected tables across all sheets, and automatically finds
    columns that have matching/similar names and significant value overlaps.
    """
    flat_tables = []
    for sheet_name, tables in all_tables_by_sheet.items():
        flat_tables.extend(tables)
        
    relations = []
    
    # Compare all pairs of tables
    for i in range(len(flat_tables)):
        for j in range(i + 1, len(flat_tables)):
            t1 = flat_tables[i]
            t2 = flat_tables[j]
            
            for c1 in t1["headers"]:
                for c2 in t2["headers"]:
                    # Compute name similarity
                    name_sim = get_similarity_score(c1, c2)
                    
                    # Compute value overlap
                    vals1 = [r.get(c1) for r in t1["all_rows"] if r.get(c1) is not None]
                    vals2 = [r.get(c2) for r in t2["all_rows"] if r.get(c2) is not None]
                    
                    # Convert to set of string representations (skip float-like metrics/dates/empty)
                    set1 = set(str(v).strip() for v in vals1 if str(v).strip() != "" and not isinstance(v, float))
                    set2 = set(str(v).strip() for v in vals2 if str(v).strip() != "" and not isinstance(v, float))
                    
                    if len(set1) <= 1 or len(set2) <= 1:
                        continue
                        
                    intersection = set1.intersection(set2)
                    min_len = min(len(set1), len(set2))
                    overlap_ratio = len(intersection) / min_len if min_len > 0 else 0.0
                    
                    # Heuristics
                    score = 0.0
                    if name_sim > 0.85:
                        score = (name_sim * 0.5) + (overlap_ratio * 0.5)
                    elif name_sim > 0.5 and overlap_ratio > 0.3:
                        score = (name_sim * 0.3) + (overlap_ratio * 0.7)
                    elif overlap_ratio > 0.7:
                        score = (name_sim * 0.1) + (overlap_ratio * 0.9)
                        
                    if score > 0.5:
                        relations.append({
                            "id": f"{t1['table_id']}.{c1}__to__{t2['table_id']}.{c2}",
                            "left_table": t1["table_id"],
                            "left_col": c1,
                            "right_table": t2["table_id"],
                            "right_col": c2,
                            "confidence": int(score * 100),
                            "overlap_count": len(intersection)
                        })
                        
    # Sort relations by confidence descending
    relations.sort(key=lambda x: x["confidence"], reverse=True)
    return relations
