#!/usr/bin/env python3
"""
Swiggy Simulator - Web App for Login Bonus Calculation

Replicates the logic from the Google Sheets:
- Eligible pods (input sheet)
- raw-WK_19_DOJ (input sheet)
- main (output sheet with formulas)

Structure from Week 23 Excel:
- Row 2: Headers (Week, DOJ, Day, FOD, SW FOD, LHS, CPFOD, Cost, Day0, Day1, ...)
- Rows 3-9: Hit rates (values 0.0-0.4 range for day offsets 0-50)
- Row 10: Empty
- Row 11: Headers again for FOD block
- Rows 12-18: FOD values per day
- Row 19: Total (8406)
- Row 23: average callout amount = 496.66
- Row 25: Overall Cost = 5,528,097.78
- Row 27: "Planned cost" section
- Rows 28-35: Cost calculations (Week, DOJ, Day, FOD, then 7 calculated cost columns)

Formula mapping:
- FOD (col D): COUNTUNIQUEIFS of DE_IDs where DOJ date and criticality match
- LHS (col F): SUMIFS of login hours where city and DOJ match
- CPFOD (col G): amount_l1 * l1 + amount_l2 * (l2 - l1)
- Cost (col H+): FOD * hit_rate_day * CPFOD or similar
- Hit rates (cols I-BG): SUMIFS of HIT column where DOJ date and days_from_doj match
"""

import os
import sys
import json
import math
from datetime import datetime, timedelta
from typing import Optional, List, Dict, Any
from pathlib import Path

import pandas as pd
from fastapi import FastAPI, Request, UploadFile, File, Form
from fastapi.responses import HTMLResponse, JSONResponse
from fastapi.staticfiles import StaticFiles
from fastapi.templating import Jinja2Templates
from pydantic import BaseModel

app = FastAPI(title="Swiggy Simulator")

templates = Jinja2Templates(directory="templates")

# In-memory data stores
eligible_pods_data: List[Dict[str, Any]] = []
raw_doj_data: List[Dict[str, Any]] = []
excel_data: Optional[Dict[str, Any]] = None

# Configuration
SPREADSHEET_START_DATE = datetime(2026, 5, 4)
NUM_DAYS = 60  # Columns I to BG (day offsets 0-59)

class EligiblePod(BaseModel):
    city: str
    pod_type: str
    criticality: str
    callouts: float = 0
    l1: float = 15.0
    l2: float = 25.0
    bonus_l1: float = 0
    bonus_l2: float = 0
    fob: float = 0
    amount_l1: float = 0
    amount_l2: float = 0
    expected_joinings: float = 0
    target_orders: float = 0

@app.get("/", response_class=HTMLResponse)
async def index(request: Request):
    return templates.TemplateResponse(request, "index.html")

@app.get("/api/pods")
async def get_pods():
    return JSONResponse(content=eligible_pods_data)

@app.post("/api/pods")
async def add_pod(pod: EligiblePod):
    pod_dict = pod.model_dump()
    pod_dict["id"] = len(eligible_pods_data) + 1
    pod_dict["pod_key"] = f"{pod.city}_{pod.pod_type}"
    eligible_pods_data.append(pod_dict)
    return JSONResponse(content={"status": "success", "pod": pod_dict})

@app.delete("/api/pods/{pod_id}")
async def delete_pod(pod_id: int):
    global eligible_pods_data
    eligible_pods_data = [p for p in eligible_pods_data if p.get("id") != pod_id]
    return JSONResponse(content={"status": "success"})

@app.post("/api/upload/raw-doj")
async def upload_raw_doj(file: UploadFile = File(...)):
    global raw_doj_data
    content = await file.read()
    filename = file.filename.lower()
    
    if filename.endswith('.csv'):
        df = pd.read_csv(pd.io.common.BytesIO(content))
    elif filename.endswith(('.xlsx', '.xls')):
        df = pd.read_excel(pd.io.common.BytesIO(content))
    else:
        return JSONResponse(content={"error": "Unsupported file format"}, status_code=400)
    
    raw_doj_data = df.to_dict(orient="records")
    return JSONResponse(content={"status": "success", "rows": len(raw_doj_data)})

@app.post("/api/raw-doj")
async def add_raw_doj_entry(entry: dict):
    raw_doj_data.append(entry)
    return JSONResponse(content={"status": "success", "total": len(raw_doj_data)})

@app.delete("/api/raw-doj/{index}")
async def delete_raw_doj_entry(index: int):
    global raw_doj_data
    if 0 <= index < len(raw_doj_data):
        raw_doj_data.pop(index)
    return JSONResponse(content={"status": "success"})

@app.get("/api/raw-doj")
async def get_raw_doj():
    return JSONResponse(content=raw_doj_data)

@app.get("/api/excel-data")
async def get_excel_data():
    if excel_data:
        return JSONResponse(content=excel_data)
    return JSONResponse(content={"error": "No Excel data loaded"}, status_code=404)

@app.post("/api/load-excel")
async def load_excel_file():
    global excel_data
    excel_path = Path("data/Week 23 - Joining bonus (1).xlsx")
    
    if not excel_path.exists():
        return JSONResponse(content={"error": "Excel file not found"}, status_code=404)
    
    excel_data = load_excel_file_data(excel_path)
    return JSONResponse(content={"status": "success", "data": excel_data})

@app.post("/api/calculate")
async def calculate():
    if not eligible_pods_data:
        return JSONResponse(content={"error": "No pods data available"}, status_code=400)
    
    result = calculate_main_sheet()
    return JSONResponse(content=result)

def load_excel_file_data(filepath: Path) -> Dict[str, Any]:
    """Load and parse the Excel file into structured data."""
    df = pd.read_excel(filepath, header=None)
    
    # Extract hit rates block (rows 3-9, columns 8+)
    hit_rates_block = []
    for row_idx in range(3, 10):
        if row_idx < len(df):
            row_data = []
            for col_idx in range(8, df.shape[1]):
                val = df.iloc[row_idx, col_idx]
                if pd.notna(val):
                    row_data.append(float(val))
                else:
                    row_data.append(0.0)
            hit_rates_block.append(row_data)
    
    # Extract FOD values (rows 12-18, column 3)
    fod_values = []
    for row_idx in range(12, 19):
        if row_idx < len(df):
            val = df.iloc[row_idx, 3]
            if pd.notna(val):
                fod_values.append(float(val))
    
    # Extract average callout amount (row 23, column 5)
    avg_callout = 0.0
    if 23 < len(df):
        val = df.iloc[23, 5]
        if pd.notna(val):
            avg_callout = float(val)
    
    # Extract overall cost (row 25, column 5)
    overall_cost = 0.0
    if 25 < len(df):
        val = df.iloc[25, 5]
        if pd.notna(val):
            overall_cost = float(val)
    
    # Extract planned cost block (rows 29-35, columns 8+)
    planned_costs = []
    for row_idx in range(29, 36):
        if row_idx < len(df):
            row_data = []
            for col_idx in range(8, df.shape[1]):
                val = df.iloc[row_idx, col_idx]
                if pd.notna(val):
                    row_data.append(float(val))
                else:
                    row_data.append(0.0)
            planned_costs.append(row_data)
    
    return {
        "hit_rates": hit_rates_block,
        "fod_values": fod_values,
        "avg_callout": avg_callout,
        "overall_cost": overall_cost,
        "planned_costs": planned_costs,
        "start_date": SPREADSHEET_START_DATE.strftime("%Y-%m-%d"),
        "num_days": NUM_DAYS
    }

def calculate_fod(doj_date: datetime, criticality: str) -> float:
    """
    Replicates: COUNTUNIQUEIFS('raw-WK_19_DOJ'!$O:$O, 'raw-WK_19_DOJ'!$A:$A, DOJ, 'raw-WK_19_DOJ'!$R:$R, criticality)
    Counts unique DE_IDs where DOJ date matches and criticality matches
    """
    matching = [
        r for r in raw_doj_data 
        if r.get("doj") == doj_date.strftime("%Y-%m-%d") and r.get("criticality") == criticality
    ]
    unique_de_ids = set(r.get("de_id") for r in matching if r.get("de_id"))
    return float(len(unique_de_ids))

def calculate_lhs(doj_date: datetime, city: str) -> float:
    """
    Replicates: SUMIFS from raw data for LHS calculation
    Sum of login hours for matching city and date
    """
    matching = [
        r for r in raw_doj_data 
        if r.get("doj") == doj_date.strftime("%Y-%m-%d") and r.get("city") == city
    ]
    return sum(float(r.get("lhs", 0)) for r in matching)

def calculate_hit_rate(doj_date: datetime, days_from_doj: int) -> float:
    """
    Replicates: SUMIFS('raw-WK_19_DOJ'!$W:$W, 'raw-WK_19_DOJ'!$A:$A, DOJ, 'raw-WK_19_DOJ'!$H:$H, days)
    Sums the HIT column (W) where DOJ date and days from DOJ match
    """
    matching = [
        r for r in raw_doj_data 
        if r.get("doj") == doj_date.strftime("%Y-%m-%d") and r.get("days_from_doj") == days_from_doj
    ]
    return sum(float(r.get("hit", 0)) for r in matching)

def calculate_cpfod(pod: Dict[str, Any]) -> float:
    """
    Replicates: amount_l1 * l1 + amount_l2 * (l2 - l1)
    Cost per first order date
    """
    amount_l1 = pod.get("amount_l1", 0) or pod.get("bonus_l1", 0)
    amount_l2 = pod.get("amount_l2", 0) or pod.get("bonus_l2", 0)
    l1 = pod.get("l1", 15)
    l2 = pod.get("l2", 25)
    
    return amount_l1 * l1 + amount_l2 * (l2 - l1)

def calculate_cost(fod: float, hit_rate: float, cpfod: float) -> float:
    """
    Replicates: Cost = FOD * hit_rate * CPFOD
    Based on the pattern seen in the Excel data
    """
    return fod * hit_rate * cpfod

def calculate_main_sheet() -> Dict[str, Any]:
    """
    Replicates the 'main' sheet calculations with proper formula mapping
    """
    # Calculate average callout amount from Eligible pods
    if eligible_pods_data:
        avg_callout = sum(p.get("callouts", 0) for p in eligible_pods_data) / len(eligible_pods_data)
    else:
        avg_callout = excel_data.get("avg_callout", 496.66) if excel_data else 496.66
    
    # Build date range (7 days starting from May 4, 2026)
    dates = [SPREADSHEET_START_DATE + timedelta(days=i) for i in range(7)]
    
    # Calculate FOD, hit rates, CPFOD, and Cost for each day
    output_data = []
    total_cost = 0.0
    
    for i, date in enumerate(dates):
        row_data = {
            "week": date.isocalendar()[1],
            "doj": date.strftime("%Y-%m-%d"),
            "day": date.strftime("%a"),
            "fod": 0.0,
            "sw_fod": 0.0,
            "lhs": 0.0,
            "cpfod": 0.0,
            "cost": 0.0,
            "hit_rates": [],
            "daily_costs": []
        }
        
        # Aggregate FOD across all pods for this day
        total_fod = 0.0
        total_lhs = 0.0
        total_cpfod = 0.0
        
        for pod in eligible_pods_data:
            fod = calculate_fod(date, pod.get("criticality", ""))
            lhs = calculate_lhs(date, pod.get("city", ""))
            cpfod = calculate_cpfod(pod)
            
            total_fod += fod
            total_lhs += lhs
            total_cpfod += cpfod
        
        # Calculate hit rates for each day offset (0-59)
        hit_rates = []
        for day_offset in range(NUM_DAYS):
            hr = calculate_hit_rate(date, day_offset)
            hit_rates.append(hr)
        
        # Calculate cost: FOD * hit_rate[0] * CPFOD (using day 0 hit rate)
        if hit_rates:
            cost = calculate_cost(total_fod, hit_rates[0], total_cpfod)
        else:
            cost = 0.0
        
        total_cost += cost
        
        row_data["fod"] = total_fod
        row_data["lhs"] = total_lhs
        row_data["cpfod"] = total_cpfod
        row_data["cost"] = cost
        row_data["hit_rates"] = hit_rates
        row_data["daily_costs"] = [calculate_cost(total_fod, hr, total_cpfod) for hr in hit_rates]
        
        output_data.append(row_data)
    
    return {
        "output": output_data,
        "total_cost": total_cost,
        "avg_callout": avg_callout,
        "num_pods": len(eligible_pods_data),
        "num_days": NUM_DAYS,
        "dates": [d.strftime("%Y-%m-%d") for d in dates],
        "calculation_time": datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    }

@app.on_event("startup")
async def startup_event():
    """Load Excel data on startup if available."""
    global excel_data
    excel_path = Path("data/Week 23 - Joining bonus (1).xlsx")
    
    if excel_path.exists():
        try:
            excel_data = load_excel_file_data(excel_path)
            print(f"✓ Loaded Excel data: {excel_path}")
            print(f"  - Average callout: {excel_data.get('avg_callout', 'N/A')}")
            print(f"  - Overall cost: {excel_data.get('overall_cost', 'N/A')}")
            print(f"  - Hit rates rows: {len(excel_data.get('hit_rates', []))}")
            print(f"  - FOD values: {len(excel_data.get('fod_values', []))}")
        except Exception as e:
            print(f"⚠ Failed to load Excel data: {e}")
    else:
        print(f"⚠ Excel file not found: {excel_path}")

if __name__ == "__main__":
    import uvicorn
    uvicorn.run(app, host="0.0.0.0", port=8000)
