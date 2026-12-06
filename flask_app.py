import os
import io
import json
import logging
from flask import Flask, request
from PIL import Image
from pydantic import BaseModel, Field
from typing import Optional, List
import google.genai as genai
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import CellIsRule
import requests

app = Flask(__name__)

logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

TELEGRAM_BOT_TOKEN = os.getenv("TELEGRAM_BOT_TOKEN", "9144967872:AAFt5YT4ub3QzfpwbltTnx24gK_NdC0svjc")
GEMINI_API_KEY = os.getenv("GEMINI_API_KEY", "AQ.Ab8RN6KHRSc7gytgEUEKin0KtVhrXYu4-8STcAr68qJjw1RJKA")

CONSUMPTION_RATES = {
    "Thermoplastic Spray": 2.5,
    "Thermoplastic Screed": 4.5,
    "Waterborne Spray": 0.5,
    "Modified Acrylic Waterborne cycle track spray": 0.45,
    "Resurfacer first coat": 2.5,
    "Resurfacer Second Coat": 1.5,
    "Sealer": 0.062,
    "MMA 0401 Traffic": 5.0,
    "MMA 0402 Paver": 5.0,
    "Glass Beads": 0.45
}

class DRSItem(BaseModel):
    item_code: str = Field(description="كود البند مثل: 651, 619, 623.4, 657")
    unit: str = Field(description="وحدة القياس: m² أو Nos")
    nos: int = Field(description="العدد الصحيح (Nos)")
    length: Optional[float] = Field(None, description="الطول بالمتر، فارغ إذا كان شعاراً")
    width: Optional[float] = Field(None, description="العرض بالمتر، فارغ إذا كان شعاراً")
    is_logo: bool = Field(False, description="True إذا كان شعار أو رمز (Logo)")
    color: str = Field(description="اللون مثل: Yellow (Y) أو White (W) أو Blue")
    method: str = Field(description="طريقة التنفيذ مثل: HND أو MCH")
    remarks: str = Field("", description="الملاحظات أو المنطقة")

class DRSReport(BaseModel):
    drs_no: str = Field(description="رقم التقرير (DRS NO) مثل 15177")
    contractor: str = Field(description="اسم المقاول")
    client: str = Field(description="اسم العميل")
    date: str = Field(description="تاريخ التقرير بصيغة YYYY-MM-DD")
    location: str = Field(description="الموقع أو اسم الطريق")
    job_type: str = Field(description="نوع العمل مثل New Job & Re-Painting")
    paint_type: str = Field(description="نوع الطلاء")
    job_task_no: str = Field(description="رقم المهمة أو المشروع")
    foreman_info: str = Field(description="اسم الفورمان ورقمه")
    rep_info: str = Field(description="اسم ممثل العميل وتاريخ التوقيع")
    items: List[DRSItem] = Field(description="قائمة بنود العمل")

def generate_excel_bytes(report_data: dict) -> io.BytesIO:
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    drs_no = str(report_data.get("drs_no", "Report")).strip()
    paint_type = report_data.get("paint_type", "Thermoplastic Spray")
    sheet_name = f"DRS_{drs_no}"[:31]
    summary_sheet_name = f"Summary_{drs_no}"[:31]

    ws = wb.create_sheet(title=sheet_name)
    ws.views.sheetView[0].showGridLines = True

    navy_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    light_blue_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    zebra_fill = PatternFill(start_color="F9FAFC", end_color="F9FAFC", fill_type="solid")
    total_fill = PatternFill(start_color="E9EDF4", end_color="E9EDF4", fill_type="solid")

    green_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
    light_green_fill = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
    red_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")

    white_bold = Font(name="Calibri", size=12, bold=True, color="FFFFFF")
    header_label_font = Font(name="Calibri", size=10, bold=True, color="1F4E78")
    value_bold_font = Font(name="Calibri", size=10, bold=True, color="000000")
    table_header_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    regular_font = Font(name="Calibri", size=10, bold=False, color="000000")
    total_font = Font(name="Calibri", size=10, bold=True, color="000000")

    thin_side = Side(style="thin", color="BFBFBF")
    med_navy = Side(style="medium", color="1F4E78")
    double_bottom = Side(style="double", color="1F4E78")
    grid_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    total_border = Border(left=thin_side, right=thin_side, top=med_navy, bottom=double_bottom)

    ws.merge_cells("A1:K1")
    ws["A1"] = "PRISMO GULF LLC — DAILY JOB RECORD SHEET (DRS) & QA/QC KPI MONITOR"
    ws["A1"].fill = navy_fill
    ws["A1"].font = white_bold
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 28

    meta_rows = [
        (2, "Contractor:", report_data.get("contractor", ""), "DRS NO:", drs_no),
        (3, "Client:", report_data.get("client", ""), "Date:", report_data.get("date", "")),
        (4, "Location:", report_data.get("location", ""), "Job Type:", report_data.get("job_type", "")),
        (5, "Paint Type:", paint_type, "Job / Task No:", report_data.get("job_task_no", "")),
    ]

    for r, lbl1, val1, lbl2, val2 in meta_rows:
        ws.row_dimensions[r].height = 20
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=6)
        ws.merge_cells(start_row=r, start_column=7, end_row=r, end_column=8)
        ws.merge_cells(start_row=r, start_column=9, end_row=r, end_column=11)

        ws.cell(r, 1, lbl1).fill = light_blue_fill
        ws.cell(r, 1).font = header_label_font
        ws.cell(r, 3, val1).font = value_bold_font
        ws.cell(r, 7, lbl2).fill = light_blue_fill
        ws.cell(r, 7).font = header_label_font
        ws.cell(r, 9, val2).font = value_bold_font
        for c in range(1, 12):
            ws.cell(r, c).border = grid_border

    ws.row_dimensions[6].height = 10

    headers = ["Item #", "Item Code", "Unit", "Nos", "Length (m)", "Width (m)", "Color", "Method", "Calc. Area (m²)", "Calc. Count (Nos)", "Remarks / Zone"]
    ws.row_dimensions[7].height = 24
    for col_idx, text in enumerate(headers, start=1):
        cell = ws.cell(7, col_idx, text)
        cell.fill = navy_fill
        cell.font = table_header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = grid_border

    items = report_data.get("items", [])
    start_row = 8
    unique_code_color = []

    for idx, item in enumerate(items, start=1):
        r = start_row + idx - 1
        ws.row_dimensions[r].height = 20
        is_logo = item.get("is_logo", False)
        code = str(item.get("item_code", ""))
        color = str(item.get("color", ""))
        unit = "Nos" if is_logo else item.get("unit", "m²")
        nos = item.get("nos", 1)

        if (code, color, unit) not in unique_code_color:
            unique_code_color.append((code, color, unit))

        ws.cell(r, 1, idx)
        ws.cell(r, 2, code)
        ws.cell(r, 3, unit)
        ws.cell(r, 4, nos)

        if is_logo:
            ws.cell(r, 5, "Logo")
            ws.cell(r, 6, "-")
            ws.cell(r, 9, 0)
            ws.cell(r, 10, f"=D{r}")
        else:
            l_val = item.get("length")
            w_val = item.get("width")
            ws.cell(r, 5, l_val if l_val is not None else 0)
            ws.cell(r, 6, w_val if w_val is not None else 0)
            if l_val is not None and w_val is not None:
                ws.cell(r, 9, f"=ROUND(D{r}*E{r}*F{r}, 2)")
            elif l_val is not None:
                ws.cell(r, 9, f"=ROUND(D{r}*E{r}, 2)")
            else:
                ws.cell(r, 9, 0)
            ws.cell(r, 10, 0)

        ws.cell(r, 7, color)
        ws.cell(r, 8, item.get("method", ""))
        ws.cell(r, 11, item.get("remarks", ""))

        for c in range(1, 12):
            cell = ws.cell(r, c)
            if idx % 2 == 0:
                cell.fill = zebra_fill
            cell.font = regular_font
            cell.border = grid_border

    end_row = start_row + max(len(items), 1) - 1
    total_row = end_row + 1

    ws.row_dimensions[total_row].height = 24
    ws.merge_cells(start_row=total_row, start_column=1, end_row=total_row, end_column=3)
    ws.cell(total_row, 1, "TOTAL EXECUTED WORK")
    ws.cell(total_row, 4, f"=SUM(D{start_row}:D{end_row})")
    ws.cell(total_row, 9, f"=SUM(I{start_row}:I{end_row})")
    ws.cell(total_row, 10, f"=SUM(J{start_row}:J{end_row})")
    ws.cell(total_row, 11, "Total Area (m²) & Logos (Nos)")

    for c in range(1, 12):
        cell = ws.cell(total_row, c)
        cell.fill = total_fill
        cell.font = total_font
        cell.border = total_border

    base_rate = CONSUMPTION_RATES.get(paint_type, 2.5)
    ws.conditional_formatting.add(f"I8:I{end_row}", CellIsRule(operator='lessThanOrEqual', formula=[str(base_rate)], fill=green_fill))
    ws.conditional_formatting.add(f"I8:I{end_row}", CellIsRule(operator='between', formula=[str(base_rate), str(base_rate * 1.15)], fill=light_green_fill))
    ws.conditional_formatting.add(f"I8:I{end_row}", CellIsRule(operator='greaterThan', formula=[str(base_rate * 1.15)], fill=red_fill))

    sig_row = total_row + 2
    ws.merge_cells(start_row=sig_row, start_column=1, end_row=sig_row, end_column=5)
    ws.merge_cells(start_row=sig_row, start_column=6, end_row=sig_row, end_column=11)
    ws.cell(sig_row, 1, f"Foreman: {report_data.get('foreman_info', 'N/A')}").fill = light_blue_fill
    ws.cell(sig_row, 6, f"Client Rep: {report_data.get('rep_info', 'N/A')}").fill = light_blue_fill
    for c in range(1, 12):
        ws.cell(sig_row, c).border = grid_border

    col_widths = [9, 13, 9, 9, 13, 12, 14, 11, 17, 18, 36]
    for idx, width in enumerate(col_widths, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = width

    ws_sum = wb.create_sheet(title=summary_sheet_name)
    ws_sum.views.sheetView[0].showGridLines = True
    ws_sum.merge_cells("A1:F1")
    ws_sum["A1"] = f"SUMMARY OF EXECUTED QUANTITIES — DRS NO: {drs_no}"
    ws_sum["A1"].fill = navy_fill
    ws_sum["A1"].font = white_bold

    sum_headers = ["Item Code", "Color", "Unit", "Total Nos", "Total Area (m²)", "Total Logos (Nos)"]
    for col_idx, text in enumerate(sum_headers, start=1):
        ws_sum.cell(3, col_idx, text).fill = navy_fill
        ws_sum.cell(3, col_idx).font = table_header_font

    sum_start = 4
    for idx, (code, color, unit) in enumerate(unique_code_color, start=1):
        r = sum_start + idx - 1
        ws_sum.cell(r, 1, code)
        ws_sum.cell(r, 2, color)
        ws_sum.cell(r, 3, unit)
        ws_sum.cell(r, 4, f"=SUMIFS({sheet_name}!$D${start_row}:$D${end_row}, {sheet_name}!$B${start_row}:$B${end_row}, A{r}, {sheet_name}!$G${start_row}:$G${end_row}, B{r})")
        ws_sum.cell(r, 5, f"=SUMIFS({sheet_name}!$I${start_row}:$I${end_row}, {sheet_name}!$B${start_row}:$B${end_row}, A{r}, {sheet_name}!$G${start_row}:$G${end_row}, B{r})")
        ws_sum.cell(r, 6, f"=SUMIFS({sheet_name}!$J${start_row}:$J${end_row}, {sheet_name}!$B${start_row}:$B${end_row}, A{r}, {sheet_name}!$G${start_row}:$G${end_row}, B{r})")

    output_buffer = io.BytesIO()
    wb.save(output_buffer)
    output_buffer.seek(0)
    return output_buffer

@app.route(f"/{TELEGRAM_BOT_TOKEN}", methods=["POST"])
def webhook():
    update = request.get_json()
    if update and "message" in update and "photo" in update["message"]:
        msg = update["message"]
        chat_id = msg["chat"]["id"]
        file_id = msg["photo"][-1]["file_id"]

        requests.post(f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendMessage", json={
            "chat_id": chat_id,
            "text": "⏳ جاري تحليل تقرير DRS ومعالجة معدلات الاستهلاك الهندسية..."
        })

        try:
            file_info_res = requests.get(f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/getFile?file_id={file_id}").json()
            file_path = file_info_res["result"]["file_path"]
            image_url = f"https://api.telegram.org/file/bot{TELEGRAM_BOT_TOKEN}/{file_path}"
            
            image_bytes = requests.get(image_url).content
            image = Image.open(io.BytesIO(image_bytes))

            client = genai.Client(api_key=GEMINI_API_KEY)
            prompt = """
            قم بتحليل صورة تقرير العمل اليومي (DRS) لشركة PRISMO GULF LLC بدقة هندسية متناهية.
            استخرج بيانات الترويسة (بما فيها نوع الطلاء Paint Type بدقة من القائمة: Thermoplastic Spray, Thermoplastic Screed, Waterborne Spray, Modified Acrylic Waterborne cycle track spray, Resurfacer, Sealer, MMA) وبنود العمل بالكامل.
            """
            response = client.models.generate_content(
                model='gemini-2.5-flash',
                contents=[image, prompt],
                config={
                    'response_mime_type': 'application/json',
                    'response_schema': DRSReport,
                },
            )
            
            result_data = json.loads(response.text)
            excel_buffer = generate_excel_bytes(result_data)
            drs_number = result_data.get('drs_no', 'Report')
            file_name = f"DRS_{drs_number}_QA_QC_Report.xlsx"

            files = {'document': (file_name, excel_buffer.getvalue())}
            data = {
                'chat_id': chat_id,
                'caption': f"✅ تم توليد تقرير الجودة الشامل DRS رقم: {drs_number} مع مؤشرات التلوين الشرطي للاستهلاك!"
            }
            requests.post(f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendDocument", data=data, files=files)

        except Exception as e:
            logger.error(f"Error: {e}")
            requests.post(f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendMessage", json={
                "chat_id": chat_id,
                "text": "❌ حدث خطأ أثناء المعالجة: تأكد من وضوح الصورة."
            })

    return "OK", 200

@app.route("/")
def index():
    return "Prismo DRS Bot is running via Webhook!"