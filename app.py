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

# Column mapping from Excel to internal names
COLUMN_MAP = {
    "Status (Confirmed, TBD, Cancelled)": "status",
    "Status": "status",
    "Quarter": "quarter",
    "Start Date": "start_date",
    "Finish Date": "finish_date",
    "Geo Location": "geo_location",
    "Format (In-Person, Virtual, Hybrid)": "format",
    "Format": "format",
    "Event Name (with Industry)": "event_name",
    "Event Name": "event_name",
    "IDP": "idp",
    "Hosts (SAP hosted, 3rd party, SAP LeanIX, SAP Signavio, BTM, Part)": "hosts",
    "Hosts": "hosts",
}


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


def load_excel(file_path: str) -> list[dict]:
    """Load events from Excel file"""
    try:
        df = pd.read_excel(file_path, engine="openpyxl")
    except Exception:
        df = pd.read_excel(file_path)
    
    # Rename columns based on mapping
    for old_col, new_col in COLUMN_MAP.items():
        if old_col in df.columns:
            df = df.rename(columns={old_col: new_col})
    
    events = []
    for _, row in df.iterrows():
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
    
    return {
        "regions": regions,
        "statuses": statuses,
        "formats": formats,
        "quarters": quarters,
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
