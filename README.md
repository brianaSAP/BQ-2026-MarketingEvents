# BQ 2026 Marketing Events Tracker

A Python web application to track and visualize upcoming marketing events from Excel files.

## Features

- 📅 **Calendar View** - See events on a monthly calendar
- 📋 **List View** - Sortable table view of all events
- 🔍 **Filtering** - Filter by Region, Status, Format, Quarter
- 📤 **Excel Upload** - Upload your marketing events spreadsheet
- 🎨 **Status Colors** - Green (Confirmed), Yellow (TBD), Red (Cancelled)
- 📱 **Responsive** - Works on desktop and mobile

## Quick Start

### 1. Install dependencies

```bash
python -m venv venv
source venv/bin/activate  # On Windows: venv\Scripts\activate
pip install -r requirements.txt
```

### 2. Run the application

```bash
python app.py
```

Or with uvicorn:

```bash
uvicorn app:app --reload --port 8000
```

### 3. Open in browser

Navigate to: **http://localhost:8000**

### 4. Upload your Excel file

Click "Upload Excel" and select your marketing events spreadsheet.

## Excel Format

Your Excel file should have these columns (headers in first row):

| Column | Description |
|--------|-------------|
| Status (Confirmed, TBD, Cancelled) | Event status |
| Quarter | Q1, Q2, Q3, Q4 |
| Start Date | Event start date |
| Finish Date | Event end date |
| Geo Location | Region/country |
| Format (In-Person, Virtual, Hybrid) | Event format |
| Event Name (with Industry) | Name of the event |
| IDP | IDP reference |
| Hosts | Who is hosting (SAP, 3rd party, etc.) |

## Project Structure

```
BQ-2026-MarketingEvents/
├── app.py              # FastAPI backend
├── requirements.txt    # Python dependencies
├── README.md          # This file
├── data/              # Uploaded Excel files stored here
│   └── events.xlsx    # Your uploaded file
└── static/
    └── index.html     # Frontend (Tailwind CSS)
```

## API Endpoints

- `GET /` - Main application
- `GET /api/events` - Get all events (with optional filters)
- `GET /api/filters` - Get available filter options
- `POST /api/upload` - Upload Excel file

### Filter Parameters

```
GET /api/events?region=EMEA&status=Confirmed&format=Virtual&quarter=Q2
```

## Tech Stack

- **Backend**: Python + FastAPI
- **Frontend**: HTML + Tailwind CSS
- **Excel Parsing**: pandas + openpyxl

## Development

```bash
# Run with auto-reload
uvicorn app:app --reload --host 0.0.0.0 --port 8000
```

## License

Internal use only - BQ 2026 Marketing Team
