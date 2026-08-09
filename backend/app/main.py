from fastapi import FastAPI, UploadFile, File, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from pydantic import BaseModel
import shutil
import os
import polars as pl

# Import engine logic
from app.engine.detector import detect_tables_in_workbook
from app.engine.profiler import profile_table
from app.engine.normalizer import map_table_headers
from app.engine.cleaner import clean_and_trace_table

app = FastAPI(title="MeeBI Data Analytics API")

# Configure CORS so React frontend can talk to backend
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],  # For local/offline private network
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

TEMP_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.dirname(__file__))), "temp")
STORE_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.dirname(__file__))), "data_store")

os.makedirs(TEMP_DIR, exist_ok=True)
os.makedirs(STORE_DIR, exist_ok=True)

class ProfileRequest(BaseModel):
    headers: list[str]
    rows: list[dict]

class CleanRequest(BaseModel):
    headers: list[str]
    rows: list[dict]
    schema_definition: dict

class SaveRequest(BaseModel):
    table_id: str
    headers: list[str]
    rows: list[dict]

class JoinRequest(BaseModel):
    left_table_name: str
    left_col: str
    right_table_name: str
    right_col: str
    left_rows: list[dict]
    right_rows: list[dict]

@app.get("/api/health")
def health_check():
    return {"status": "healthy", "engine": "local-no-ai"}

@app.post("/api/upload")
async def upload_file(file: UploadFile = File(...)):
    """
    Accepts file upload, partitions it into disjoint table blocks, 
    and returns detected tables and relationships for user review.
    """
    if not (file.filename.endswith(".xlsx") or file.filename.endswith(".xls")):
        raise HTTPException(status_code=400, detail="Only Excel files (.xlsx or .xls) are supported.")
        
    temp_path = os.path.join(TEMP_DIR, file.filename)
    try:
        with open(temp_path, "wb") as buffer:
            shutil.copyfileobj(file.file, buffer)
            
        analysis_data = detect_tables_in_workbook(temp_path)
        
        # Clean up temp file after analysis
        if os.path.exists(temp_path):
            os.remove(temp_path)
            
        return {
            "filename": file.filename,
            "sheets_detected": list(analysis_data["tables"].keys()),
            "tables": analysis_data["tables"],
            "relationships": analysis_data["relationships"]
        }
    except Exception as e:
        if os.path.exists(temp_path):
            os.remove(temp_path)
        raise HTTPException(status_code=500, detail=f"Ingestion analysis failed: {str(e)}")

@app.post("/api/join")
def join_tables_endpoint(payload: JoinRequest):
    """
    Statelessly joins two tables on a common key column, profiles the result, 
    and returns the merged table layout and metadata.
    """
    try:
        df_left = pl.DataFrame(payload.left_rows)
        df_right = pl.DataFrame(payload.right_rows)
        
        # Perform inner join, adding suffix to columns of the right table in case of collision
        joined_df = df_left.join(
            df_right, 
            left_on=payload.left_col, 
            right_on=payload.right_col, 
            how="inner", 
            suffix="_right"
        )
        
        headers = joined_df.columns
        rows = joined_df.to_dicts()
        
        schema = profile_table(headers, rows)
        suggested_mappings = map_table_headers(headers)
        
        return {
            "table_id": f"Clubbed_{payload.left_table_name}_&_{payload.right_table_name}",
            "range": "Merged Dataset",
            "headers": headers,
            "num_rows": len(rows),
            "num_cols": len(headers),
            "all_rows": rows,
            "rows_preview": rows[:5],
            "schema": schema,
            "semantic_mappings": suggested_mappings
        }
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Joining tables failed: {str(e)}")

@app.post("/api/profile")
def profile_table_endpoint(payload: ProfileRequest):
    """
    Profiles columns (infers data types, calculates statistics) and 
    maps column headers to standardized concept normalization.
    """
    try:
        schema = profile_table(payload.headers, payload.rows)
        suggested_mappings = map_table_headers(payload.headers)
        return {
            "schema": schema,
            "semantic_mappings": suggested_mappings
        }
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Column profiling failed: {str(e)}")

@app.post("/api/clean")
def clean_table_endpoint(payload: CleanRequest):
    """
    Executes tracing cleanups (deduplication, date standardization, 
    number cleaning, total rows removal) and logs traces.
    """
    try:
        cleaned_rows, traces = clean_and_trace_table(
            payload.headers, 
            payload.rows, 
            payload.schema_definition
        )
        return {
            "cleaned_rows": cleaned_rows,
            "traces": traces
        }
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Cleaning pipeline failed: {str(e)}")

@app.post("/api/save")
def save_table_endpoint(payload: SaveRequest):
    """
    Saves a cleaned table to high-performance local Parquet format for fast querying.
    """
    try:
        safe_id = "".join(c for c in payload.table_id if c.isalnum() or c in ("-", "_"))
        parquet_path = os.path.join(STORE_DIR, f"{safe_id}.parquet")
        
        # Parse data rows using Polars
        df = pl.DataFrame(payload.rows)
        
        # Save to Parquet
        df.write_parquet(parquet_path)
        
        return {
            "status": "saved",
            "table_id": payload.table_id,
            "file_path": parquet_path,
            "num_rows": len(df),
            "num_cols": len(df.columns)
        }
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Failed to commit table to Parquet: {str(e)}")
