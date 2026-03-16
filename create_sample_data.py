"""Generate sample marketing events Excel file"""
import pandas as pd

events = [
    {"Status": "Confirmed", "Quarter": "Q2", "Start Date": "2026-04-15", "Finish Date": "2026-04-17", "Geo Location": "EMEA", "Format": "In-Person", "Event Name": "SAP TechEd Barcelona", "IDP": "IDP-001", "Hosts": "SAP hosted"},
    {"Status": "Confirmed", "Quarter": "Q2", "Start Date": "2026-05-20", "Finish Date": "2026-05-22", "Geo Location": "NA", "Format": "In-Person", "Event Name": "Sapphire Orlando - Manufacturing", "IDP": "IDP-002", "Hosts": "SAP hosted"},
    {"Status": "TBD", "Quarter": "Q2", "Start Date": "2026-06-10", "Finish Date": "2026-06-10", "Geo Location": "APJ", "Format": "Virtual", "Event Name": "Digital Supply Chain Summit Asia", "IDP": "IDP-003", "Hosts": "3rd party"},
    {"Status": "Confirmed", "Quarter": "Q3", "Start Date": "2026-07-08", "Finish Date": "2026-07-10", "Geo Location": "EMEA", "Format": "Hybrid", "Event Name": "SAP Innovation Day London", "IDP": "IDP-004", "Hosts": "SAP hosted"},
    {"Status": "TBD", "Quarter": "Q3", "Start Date": "2026-08-15", "Finish Date": "2026-08-16", "Geo Location": "NA", "Format": "In-Person", "Event Name": "BTM Customer Summit NYC", "IDP": "IDP-005", "Hosts": "BTM"},
    {"Status": "Confirmed", "Quarter": "Q3", "Start Date": "2026-09-22", "Finish Date": "2026-09-24", "Geo Location": "LATAM", "Format": "In-Person", "Event Name": "SAP NOW Brazil", "IDP": "IDP-006", "Hosts": "SAP hosted"},
    {"Status": "Cancelled", "Quarter": "Q3", "Start Date": "2026-09-05", "Finish Date": "2026-09-05", "Geo Location": "EMEA", "Format": "Virtual", "Event Name": "Signavio Process Mining Webinar", "IDP": "IDP-007", "Hosts": "SAP Signavio"},
    {"Status": "TBD", "Quarter": "Q4", "Start Date": "2026-10-12", "Finish Date": "2026-10-14", "Geo Location": "APJ", "Format": "In-Person", "Event Name": "SAP TechEd Sydney", "IDP": "IDP-008", "Hosts": "SAP hosted"},
    {"Status": "Confirmed", "Quarter": "Q4", "Start Date": "2026-11-18", "Finish Date": "2026-11-20", "Geo Location": "NA", "Format": "Hybrid", "Event Name": "LeanIX Enterprise Architecture Summit", "IDP": "IDP-009", "Hosts": "SAP LeanIX"},
    {"Status": "TBD", "Quarter": "Q1", "Start Date": "2026-03-25", "Finish Date": "2026-03-26", "Geo Location": "EMEA", "Format": "In-Person", "Event Name": "Digital Transformation Forum Berlin", "IDP": "IDP-010", "Hosts": "3rd party"},
]

df = pd.DataFrame(events)

# Rename to match actual Excel headers
df = df.rename(columns={
    "Status": "Status (Confirmed, TBD, Cancelled)",
    "Format": "Format (In-Person, Virtual, Hybrid)",
    "Event Name": "Event Name (with Industry)",
    "Hosts": "Hosts (SAP hosted, 3rd party, SAP LeanIX, SAP Signavio, BTM, Part)"
})

df["Start Date"] = pd.to_datetime(df["Start Date"])
df["Finish Date"] = pd.to_datetime(df["Finish Date"])

df.to_excel("data/events.xlsx", index=False)
print(f"Created sample events.xlsx with {len(df)} events")
