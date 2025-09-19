import os
import io
import json
from typing import Dict, Any, List, Tuple

from fastapi import FastAPI, Query
from fastapi.responses import StreamingResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel
import pandas as pd

# Excel formatting
from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment
from openpyxl.utils import get_column_letter

# Gemini AI
import google.generativeai as genai

# ------------------------
# Setup Gemini API key
# ------------------------
GEMINI_API_KEY = os.getenv("GOOGLE_API_KEY")
if not GEMINI_API_KEY:
    GEMINI_API_KEY = "AIzaSyDm5Pz3k2FdAMc9eoHnrSTPVfysep1EB4M"

if not GEMINI_API_KEY:
    raise RuntimeError("Please set GOOGLE_API_KEY environment variable")

genai.configure(api_key=GEMINI_API_KEY)
model = genai.GenerativeModel("gemini-1.5-flash")

# ------------------------
# FastAPI app
# ------------------------
app = FastAPI(title="Autonomous Strategic Finance - SaaS Forecast")

# Mount frontend static files
app.mount("/static", StaticFiles(directory="static"), name="static")

@app.get("/ui")
async def ui():
    return {"url": "/static/index.html"}

# ------------------------
# Pydantic model
# ------------------------
class ForecastRequest(BaseModel):
    duration_months: int = 12
    sales_reps_added_per_month: int = 2
    avg_customers_per_rep_per_month: float = 1.5
    monthly_marketing_spend: float = 200000.0
    avg_CAC: float = 1200.0
    conversion_rate: float = 0.45
    revenue_per_large_customer: float = 15000.0
    revenue_per_smb_customer: float = 10000.0
    allocation_sales: float = 0.7
    allocation_marketing: float = 0.3

# ------------------------
# Heuristic parser fallback
# ------------------------
def heuristic_parse(query: str) -> Dict[str, Any]:
    import re
    q = query.lower()
    out = {}

    m = re.search(r"(\d+)\s*months?", q)
    if m:
        out["duration_months"] = int(m.group(1))

    m = re.search(r"(\d+)\s*(?:sales reps|reps|salespeople)", q)
    if m:
        out["sales_reps_added_per_month"] = int(m.group(1))

    m = re.search(r"₹?([\d,]+)\s*(?:marketing|ad|spend)", q)
    if m:
        out["monthly_marketing_spend"] = float(m.group(1).replace(",", ""))

    m = re.search(r"cac\s*₹?([\d,]+)", q)
    if m:
        out["avg_CAC"] = float(m.group(1).replace(",", ""))

    m = re.search(r"(\d+)%\s*conv", q)
    if m:
        out["conversion_rate"] = float(m.group(1)) / 100.0

    return out

# ------------------------
# Gemini AI parser
# ------------------------
def gemini_parse_to_params(query: str) -> Dict[str, Any]:
    prompt = f"""
You are a JSON-only API. Never write text outside JSON.

From this query, extract these fields if present:
- duration_months (int)
- sales_reps_added_per_month (int)
- avg_customers_per_rep_per_month (float)
- monthly_marketing_spend (float)
- avg_CAC (float)
- conversion_rate (float)
- revenue_per_large_customer (float)
- revenue_per_smb_customer (float)
- allocation_sales (float)
- allocation_marketing (float)

User query:
\"\"\"{query}\"\"\"

Return ONLY valid JSON like this:

{{
  "duration_months": 12,
  "sales_reps_added_per_month": 2,
  "avg_CAC": 1200,
  "monthly_marketing_spend": 200000,
  "revenue_per_large_customer": 15000,
  "revenue_per_smb_customer": 10000,
  "allocation_sales": 0.7,
  "allocation_marketing": 0.3
}}
"""
    try:
        response = model.generate_content(prompt)
        raw = response.text.strip()
        if raw.startswith("```"):
            raw = raw.split("```", 2)[-1].strip()
        return json.loads(raw)
    except Exception:
        return heuristic_parse(query)

# ------------------------
# Forecast Logic
# ------------------------
def run_forecast(req: ForecastRequest) -> Tuple[pd.DataFrame, pd.DataFrame]:
    months = list(range(1, req.duration_months + 1))

    cumulative_reps = []
    reps = 0
    for _ in months:
        reps += req.sales_reps_added_per_month
        cumulative_reps.append(reps)

    # Large customers
    new_large_per_month = []
    cumulative_large = []
    cum_large = 0
    for r in cumulative_reps:
        new_large = int(round(r * req.avg_customers_per_rep_per_month * req.allocation_sales))
        monthly_new = max(0, new_large - cum_large)
        cum_large += monthly_new
        new_large_per_month.append(monthly_new)
        cumulative_large.append(cum_large)

    # SMB customers
    new_smb_per_month = []
    cumulative_smb = []
    cum_smb = 0
    for _ in months:
        leads = (req.monthly_marketing_spend * req.allocation_marketing) / max(1.0, req.avg_CAC)
        paying = int(round(leads * req.conversion_rate))
        cum_smb += paying
        new_smb_per_month.append(paying)
        cumulative_smb.append(cum_smb)

    large_revenue = [c * (req.revenue_per_large_customer / 12.0) for c in cumulative_large]
    smb_revenue = [c * (req.revenue_per_smb_customer / 12.0) for c in cumulative_smb]
    total_revenue = [a+b for a,b in zip(large_revenue, smb_revenue)]

    df = pd.DataFrame({
        "Month": [f"M{m}" for m in months],
        "CumulativeSalesReps": cumulative_reps,
        "NewLargeCustomersThisMonth": new_large_per_month,
        "CumulativeLargeCustomers": cumulative_large,
        "LargeRevenue": large_revenue,
        "NewSMBThisMonth": new_smb_per_month,
        "CumulativeSMBCustomers": cumulative_smb,
        "SMBRevenue": smb_revenue,
        "TotalRevenue": total_revenue
    })

    inputs_df = pd.DataFrame([req.dict()])
    return df, inputs_df

# ------------------------
# Excel Writer
# ------------------------
def build_excel_bytes(main_df: pd.DataFrame, inputs_df: pd.DataFrame) -> bytes:
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        inputs_df.to_excel(writer, sheet_name="Forecast", index=False, startrow=0)
        main_df.to_excel(writer, sheet_name="Forecast", index=False, startrow=4)
    buffer.seek(0)
    wb = load_workbook(buffer)
    ws = wb["Forecast"]

    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="left")

    header_row = 5
    for col in range(1, ws.max_column + 1):
        cell = ws.cell(row=header_row, column=col)
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center")

    for column_cells in ws.columns:
        max_length = 0
        col_letter = get_column_letter(column_cells[0].column)
        for cell in column_cells:
            if cell.value is None:
                continue
            val = str(cell.value)
            max_length = max(max_length, len(val))
        ws.column_dimensions[col_letter].width = max(10, max_length + 2)

    out_buf = io.BytesIO()
    wb.save(out_buf)
    out_buf.seek(0)
    return out_buf.read()

# ------------------------
# API Endpoints
# ------------------------
@app.get("/")
async def root():
    return {"message": "Autonomous Strategic Finance - SaaS Forecast API"}

@app.get("/forecast")
async def forecast(q: str = Query("Forecast revenue default")):
    params = gemini_parse_to_params(q)
    forecast_request = ForecastRequest(**{**ForecastRequest().dict(), **params})
    df, inputs_df = run_forecast(forecast_request)
    excel_bytes = build_excel_bytes(df, inputs_df)

    return {
        "inputs": inputs_df.to_dict(orient="records"),
        "forecast": df.to_dict(orient="records"),
        "excel_download_url": f"/download_excel?q={q}"
    }

@app.get("/download_excel")
async def download_excel(q: str = Query("Forecast revenue default")):
    params = gemini_parse_to_params(q)
    forecast_request = ForecastRequest(**{**ForecastRequest().dict(), **params})
    df, inputs_df = run_forecast(forecast_request)
    excel_bytes = build_excel_bytes(df, inputs_df)

    return StreamingResponse(
        io.BytesIO(excel_bytes),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f"attachment; filename=forecast.xlsx"}
    )
