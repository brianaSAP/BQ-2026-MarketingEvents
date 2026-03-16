"""
Marketing Events Tracker - FastAPI Backend
Reads Excel file and provides API for calendar view with filtering
"""

from fastapi import FastAPI, UploadFile, File, Query
from fastapi.staticfiles import StaticFiles
from fastapi.responses import HTMLResponse, JSONResponse
from fastapi.middleware.cors import CORSMiddleware
import pandas as pd
from datetime import datetime, date
from typing import Optional
import json
import os

app = FastAPI(title="Marketing Events Tracker")

# CORS for local development
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

# Global storage for events data
events_data = []

# Sheets to skip (templates, non-event data)
SKIP_SHEETS = {"2026 Template", "2026 STET", "World Cup Schedule"}


def parse_date(date_val) -> Optional[str]:
    """Parse various date formats to ISO string"""
    if pd.isna(date_val):
        return None
    if isinstance(date_val, (datetime, date)):
        return date_val.strftime("%Y-%m-%d")
    if isinstance(date_val, str):
        for fmt in ["%Y-%m-%d", "%m/%d/%Y", "%d/%m/%Y", "%m-%d-%Y", "%d-%m-%Y"]:
            try:
                return datetime.strptime(date_val, fmt).strftime("%Y-%m-%d")
            except ValueError:
                continue
    return str(date_val) if date_val else None


def extract_url(val) -> str:
    """Extract a valid URL from a cell value"""
    if pd.isna(val):
        return ""
    val_str = str(val).strip()
    # Check if it's a valid URL
    if val_str.startswith(('http://', 'https://')):
        # If multiple URLs, take the first one
        return val_str.split()[0].split(',')[0].strip()
    return ""


def normalize_columns(df: pd.DataFrame) -> pd.DataFrame:
    """Normalize column names by stripping whitespace and mapping to internal names"""
    # Strip whitespace from column names
    df.columns = [col.strip() if isinstance(col, str) else col for col in df.columns]
    
    # Map columns by partial match
    col_patterns = {
        "status": ["Status"],
        "quarter": ["Quarter"],
        "start_date": ["Start Date"],
        "finish_date": ["Finish Date"],
        "geo_location": ["Geo Location"],
        "format": ["Format"],
        "event_name": ["Event Name"],
        "idp": ["IDP"],
        "hosts": ["Hosts"],
        "website_link": ["Website Link"],
    }
    
    rename_map = {}
    for internal_name, patterns in col_patterns.items():
        for col in df.columns:
            col_str = str(col)
            for pattern in patterns:
                if pattern.lower() in col_str.lower():
                    rename_map[col] = internal_name
                    break
    
    return df.rename(columns=rename_map)


def load_excel(file_path: str) -> list[dict]:
    """Load events from all sheets in Excel file"""
    try:
        xlsx = pd.ExcelFile(file_path, engine="openpyxl")
    except Exception:
        xlsx = pd.ExcelFile(file_path)
    
    all_events = []
    
    for sheet_name in xlsx.sheet_names:
        # Skip template and non-event sheets
        if sheet_name in SKIP_SHEETS:
            continue
        
        try:
            # Read with nrows limit to avoid loading millions of empty rows
            df = pd.read_excel(xlsx, sheet_name=sheet_name, nrows=500)
        except Exception as e:
            print(f"Error reading sheet {sheet_name}: {e}")
            continue
        
        # Normalize column names
        df = normalize_columns(df)
        
        # Use sheet name as region if geo_location column is empty/missing
        sheet_region = sheet_name
        
        for _, row in df.iterrows():
            # Skip rows without event names
            event_name = row.get("event_name")
            if pd.isna(event_name) or str(event_name).strip() == "":
                continue
            
            # Get geo location from column or use sheet name
            geo = row.get("geo_location")
            if pd.isna(geo) or str(geo).strip() == "":
                geo = sheet_region
            else:
                geo = str(geo).strip()
            
            event = {
                "id": len(all_events) + 1,
                "status": str(row.get("status", "TBD")).strip() if pd.notna(row.get("status")) else "TBD",
                "quarter": str(row.get("quarter", "")).strip() if pd.notna(row.get("quarter")) else "",
                "start_date": parse_date(row.get("start_date")),
                "finish_date": parse_date(row.get("finish_date")),
                "geo_location": geo,
                "format": str(row.get("format", "")).strip() if pd.notna(row.get("format")) else "",
                "event_name": str(event_name).strip(),
                "idp": str(row.get("idp", "")).strip() if pd.notna(row.get("idp")) else "",
                "hosts": str(row.get("hosts", "")).strip() if pd.notna(row.get("hosts")) else "",
                "website_link": extract_url(row.get("website_link")),
                "region_sheet": sheet_region,  # Track which sheet this came from
            }
            all_events.append(event)
    
    print(f"Loaded {len(all_events)} events from {len(xlsx.sheet_names)} sheets")
    return all_events


def load_excel_single_sheet(file_path: str) -> list[dict]:
    """Fallback: Load events from single-sheet Excel file"""
    try:
        df = pd.read_excel(file_path, engine="openpyxl")
    except Exception:
        df = pd.read_excel(file_path)
    
    df = normalize_columns(df)
    
    events = []
    for _, row in df.iterrows():
        event_name = row.get("event_name")
        if pd.isna(event_name) or str(event_name).strip() == "":
            continue
            
        event = {
            "id": len(events) + 1,
            "status": str(row.get("status", "TBD")).strip() if pd.notna(row.get("status")) else "TBD",
            "quarter": str(row.get("quarter", "")).strip() if pd.notna(row.get("quarter")) else "",
            "start_date": parse_date(row.get("start_date")),
            "finish_date": parse_date(row.get("finish_date")),
            "geo_location": str(row.get("geo_location", "")).strip() if pd.notna(row.get("geo_location")) else "",
            "format": str(row.get("format", "")).strip() if pd.notna(row.get("format")) else "",
            "event_name": str(row.get("event_name", "")).strip() if pd.notna(row.get("event_name")) else "Unnamed Event",
            "idp": str(row.get("idp", "")).strip() if pd.notna(row.get("idp")) else "",
            "hosts": str(row.get("hosts", "")).strip() if pd.notna(row.get("hosts")) else "",
        }
        # Only include events with at least a name or date
        if event["event_name"] or event["start_date"]:
            events.append(event)
    
    return events


@app.on_event("startup")
async def startup_event():
    """Load default Excel file on startup if exists"""
    global events_data
    default_file = os.path.join(os.path.dirname(__file__), "data", "events.xlsx")
    if os.path.exists(default_file):
        events_data = load_excel(default_file)
        print(f"Loaded {len(events_data)} events from {default_file}")


@app.post("/api/upload")
async def upload_excel(file: UploadFile = File(...)):
    """Upload and parse Excel file"""
    global events_data
    
    if not file.filename.endswith((".xlsx", ".xls")):
        return JSONResponse(
            status_code=400,
            content={"error": "Please upload an Excel file (.xlsx or .xls)"}
        )
    
    # Save uploaded file
    data_dir = os.path.join(os.path.dirname(__file__), "data")
    os.makedirs(data_dir, exist_ok=True)
    file_path = os.path.join(data_dir, "events.xlsx")
    
    with open(file_path, "wb") as f:
        content = await file.read()
        f.write(content)
    
    # Parse the file
    try:
        events_data = load_excel(file_path)
        return {"message": f"Successfully loaded {len(events_data)} events", "count": len(events_data)}
    except Exception as e:
        return JSONResponse(status_code=400, content={"error": f"Error parsing Excel: {str(e)}"})


@app.get("/api/events")
async def get_events(
    region: Optional[str] = Query(None, description="Filter by geo location"),
    status: Optional[str] = Query(None, description="Filter by status"),
    format: Optional[str] = Query(None, description="Filter by format"),
    quarter: Optional[str] = Query(None, description="Filter by quarter"),
    hosts: Optional[str] = Query(None, description="Filter by host"),
    start_date: Optional[str] = Query(None, description="Filter events starting from this date"),
    end_date: Optional[str] = Query(None, description="Filter events ending before this date"),
):
    """Get all events with optional filters"""
    filtered = events_data.copy()
    
    if region:
        filtered = [e for e in filtered if region.lower() in e["geo_location"].lower()]
    
    if status:
        filtered = [e for e in filtered if status.lower() == e["status"].lower()]
    
    if format:
        filtered = [e for e in filtered if format.lower() in e["format"].lower()]
    
    if quarter:
        filtered = [e for e in filtered if quarter.lower() in e["quarter"].lower()]
    
    if hosts:
        filtered = [e for e in filtered if hosts.lower() in e["hosts"].lower()]
    
    if start_date:
        filtered = [e for e in filtered if e["start_date"] and e["start_date"] >= start_date]
    
    if end_date:
        filtered = [e for e in filtered if e["start_date"] and e["start_date"] <= end_date]
    
    return {"events": filtered, "total": len(filtered)}


@app.get("/api/filters")
async def get_filter_options():
    """Get unique values for filter dropdowns"""
    regions = sorted(set(e["geo_location"] for e in events_data if e["geo_location"]))
    statuses = sorted(set(e["status"] for e in events_data if e["status"]))
    formats = sorted(set(e["format"] for e in events_data if e["format"]))
    quarters = sorted(set(e["quarter"] for e in events_data if e["quarter"]))
    hosts = sorted(set(e["hosts"] for e in events_data if e["hosts"]))
    
    return {
        "regions": regions,
        "statuses": statuses,
        "formats": formats,
        "quarters": quarters,
        "hosts": hosts,
    }


@app.get("/", response_class=HTMLResponse)
async def root():
    """Serve the main HTML page"""
    html_path = os.path.join(os.path.dirname(__file__), "static", "index.html")
    if os.path.exists(html_path):
        with open(html_path, "r") as f:
            return HTMLResponse(content=f.read())
    return HTMLResponse(content="<h1>Marketing Events Tracker</h1><p>Static files not found.</p>")


# Mount static files
static_dir = os.path.join(os.path.dirname(__file__), "static")
if os.path.exists(static_dir):
    app.mount("/static", StaticFiles(directory=static_dir), name="static")


if __name__ == "__main__":
    import uvicorn
    uvicorn.run(app, host="0.0.0.0", port=8000, reload=True)
