from fastapi import FastAPI, Form, Request
from fastapi.responses import HTMLResponse
from fastapi.templating import Jinja2Templates
from openpyxl import Workbook, load_workbook
import os

app = FastAPI()
templates = Jinja2Templates(directory="templates")

@app.get("/", response_class=HTMLResponse)
async def form_get(request: Request):
    return templates.TemplateResponse("form.html", {"request": request})

@app.post("/", response_class=HTMLResponse)
async def form_post(
    request: Request,
    name: str = Form(...),
    gender: str = Form(...),
    contact: str = Form(...)
):
    file_path = "users.xlsx"
    if not os.path.exists(file_path):
        wb = Workbook()
        ws = wb.active
        ws.append(["Name", "Gender", "Contact Number"])
    else:
        wb = load_workbook(file_path)
        ws = wb.active
    ws.append([name, gender, contact])
    wb.save(file_path)
    wb.close()
    return HTMLResponse(content=f"Thank you, {name}. Your data has been saved!")
