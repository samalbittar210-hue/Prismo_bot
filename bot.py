import io
import json
import logging
import os
import re

from google import genai
from google.genai import types
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd
from PIL import Image
from telegram import Update
from telegram.ext import ApplicationBuilder, CommandHandler, ContextTypes, MessageHandler, filters

# إعداد السجلات لمتابعة عمل البوت
logging.basicConfig(
    format="%(asctime)s - %(name)s - %(levelname)s - %(message)s",
    level=logging.INFO,
)
logger = logging.getLogger(__name__)

# قراءة المفاتيح من متغيرات البيئة (آمن ومناسب للاستضافة السحابية)
TELEGRAM_BOT_TOKEN = os.environ.get("TELEGRAM_BOT_TOKEN", "").strip()
GEMINI_API_KEY = os.environ.get("GEMINI_API_KEY", "").strip()

if not TELEGRAM_BOT_TOKEN or not GEMINI_API_KEY:
  raise ValueError(
      "يرجى ضبط متغيرات البيئة TELEGRAM_BOT_TOKEN و GEMINI_API_KEY قبل التشغيل."
  )

# تهيئة عميل Gemini
client = genai.Client(api_key=GEMINI_API_KEY)

SYSTEM_PROMPT = """
أنت مساعد متخصص في قراءة صور نماذج التقارير اليومية (Daily Report Sheet) وتحويلها إلى بيانات جدولية دقيقة.
المطلوب:
1. استخرج جميع صفوف وأعمدة الجدول الرئيسي الموجود في الصورة بدقة دون اختراع بيانات.
2. إذا كانت هناك خلية فارغة أو غير واضحة، ضع علامة "?" أو اتركها فارغة "" بدلاً من التخمين.
3. أعد النتيجة بصيغة JSON صالحة فقط بدون أي نص إضافي أو علامات Markdown خارج JSON.
الشكل المطلوب:
{
  "report_title": "عنوان التقرير إن وجد أو Daily Report",
  "report_date": "التاريخ إن وجد أو فارغ",
  "headers": ["العمود 1", "العمود 2", "..."],
  "rows": [
    ["قيمة 1", "قيمة 2", "..."]
  ]
}
"""


def extract_json_payload(raw_text: str) -> dict:
  """استخراج وتنظيف JSON من رد النموذج بأمان."""
  cleaned = raw_text.strip()
  cleaned = re.sub(r"^```(?:json)?\s*", "", cleaned, flags=re.IGNORECASE)
  cleaned = re.sub(r"\s*```$", "", cleaned)
  return json.loads(cleaned)


def parse_report_image(image: Image.Image) -> dict:
  """إرسال الصورة إلى Gemini لاستخراج بيانات التقرير اليومي."""
  # تصغير الصورة قليلاً إذا كانت ضخمة جداً لتسريع الرفع وتقليل استهلاك البيانات على الهاتف
  max_side = 2048
  if max(image.size) > max_side:
    image = image.copy()
    image.thumbnail((max_side, max_side))

  response = client.models.generate_content(
      model="gemini-2.5-flash",
      contents=[
          image,
          "اقرأ صورة التقرير اليومي هذه واستخرج الجدول والبيانات المطلوبة بصيغة JSON فقط.",
      ],
      config=types.GenerateContentConfig(
          system_instruction=SYSTEM_PROMPT,
          temperature=0.1,
          response_mime_type="application/json",
      ),
  )

  if not response.text:
    raise ValueError("لم يتم استلام نص من النموذج.")

  data = extract_json_payload(response.text)
  headers = data.get("headers") or ["البيان", "القيمة", "ملاحظات"]
  rows = data.get("rows") or []

  # توحيد طول كل صف ليتطابق مع عدد الأعمدة
  col_count = len(headers)
  normalized_rows = []
  for row in rows:
    if not isinstance(row, list):
      continue
    padded = list(row[:col_count]) + [""] * max(0, col_count - len(row))
    normalized_rows.append(padded)

  return {
      "report_title": str(data.get("report_title") or "Daily Report"),
      "report_date": str(data.get("report_date") or ""),
      "headers": [str(h) for h in headers],
      "rows": normalized_rows,
  }


def has_arabic_text(text: str) -> bool:
  return bool(re.search(r"[\u0600-\u06FF]", text))


def build_excel_bytes(parsed: dict) -> bytes:
  """بناء ملف Excel منسق واحترافي وإرجاعه كـ bytes."""
  headers = parsed["headers"]
  rows = parsed["rows"]
  title = parsed["report_title"]
  report_date = parsed["report_date"]

  df = pd.DataFrame(rows, columns=headers) if rows else pd.DataFrame(columns=headers)

  output = io.BytesIO()
  with pd.ExcelWriter(output, engine="openpyxl") as writer:
    sheet_name = "Daily Report"
    start_row = 4 if report_date else 3
    df.to_excel(
        writer, index=False, sheet_name=sheet_name, startrow=start_row
    )

    wb = writer.book
    ws = writer.sheets[sheet_name]

    # تحديد الاتجاه (يمين لليسار إذا كان المحتوى عربياً)
    sample_text = title + " " + " ".join(headers)
    is_rtl = has_arabic_text(sample_text)
    ws.views.sheetView[0].rightToLeft = is_rtl

    # تنسيق العنوان الرئيسي والتاريخ
    ws["A1"] = title
    ws["A1"].font = Font(name="Calibri", size=15, bold=True, color="FFFFFF")
    ws["A1"].fill = PatternFill(
        start_color="1F4E78", end_color="1F4E78", fill_type="solid"
    )
    ws["A1"].alignment = Alignment(
        horizontal="right" if is_rtl else "left", vertical="center"
    )
    ws.row_dimensions[1].height = 28

    if report_date:
      ws["A2"] = f"Date / التاريخ: {report_date}"
      ws["A2"].font = Font(name="Calibri", size=11, italic=True, color="333333")
      ws.row_dimensions[2].height = 20

    # أنماط الجدول
    header_fill = PatternFill(
        start_color="2F5597", end_color="2F5597", fill_type="solid"
    )
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    zebra_fill = PatternFill(
        start_color="F2F5F9", end_color="F2F5F9", fill_type="solid"
    )
    body_font = Font(name="Calibri", size=11, color="111111")

    thin_side = Side(border_style="thin", color="BFBFBF")
    cell_border = Border(
        left=thin_side, right=thin_side, top=thin_side, bottom=thin_side
    )

    header_row_idx = start_row + 1
    ws.row_dimensions[header_row_idx].height = 24

    for col_idx in range(1, len(headers) + 1):
      cell = ws.cell(row=header_row_idx, column=col_idx)
      cell.fill = header_fill
      cell.font = header_font
      cell.border = cell_border
      cell.alignment = Alignment(
          horizontal="center", vertical="center", wrap_text=True
      )

    # دمج شريط العنوان على عرض الجدول
    if len(headers) > 1:
      ws.merge_cells(
          start_row=1, start_column=1, end_row=1, end_column=len(headers)
      )
      if report_date:
        ws.merge_cells(
            start_row=2, start_column=1, end_row=2, end_column=len(headers)
        )

    # تنسيق صفوف البيانات
    for r_offset in range(len(rows)):
      row_idx = header_row_idx + 1 + r_offset
      ws.row_dimensions[row_idx].height = 21
      use_zebra = r_offset % 2 == 1
      for c_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=row_idx, column=c_idx)
        cell.font = body_font
        cell.border = cell_border
        if use_zebra:
          cell.fill = zebra_fill
        cell.alignment = Alignment(
            horizontal="right" if is_rtl else "left",
            vertical="center",
            wrap_text=True,
        )

    # ضبط عرض الأعمدة تلقائياً مع حد أدنى وأقصى
    for c_idx in range(1, len(headers) + 1):
      col_letter = get_column_letter(c_idx)
      max_len = len(str(headers[c_idx - 1]))
      for r_offset in range(len(rows)):
        val_str = str(rows[r_offset][c_idx - 1] or "")
        max_len = max(max_len, len(val_str))
      ws.column_dimensions[col_letter].width = min(max(max_len + 6, 14), 45)

    ws.freeze_panes = f"A{header_row_idx + 1}"

  return output.getvalue()


async def start_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
  await update.message.reply_text(
      "أهلاً بك 👋\n\n"
      "أرسل صورة ورقة التقرير اليومي (Daily Report Sheet) — سواء بالتقاطها مباشرة بكاميرا الهاتف أو برفعها كصورة/ملف — وسأحوّلها لك إلى ملف Excel منسق جاهز للتحميل."
  )


async def handle_photo_or_image(
    update: Update, context: ContextTypes.DEFAULT_TYPE
):
  msg = update.message
  if not msg:
    return

  tg_file = None
  filename_base = "Daily_Report"

  if msg.photo:
    # أعلى دقة متاحة للصورة المرسلة
    tg_file = await msg.photo[-1].get_file()
  elif msg.document and msg.document.mime_type and msg.document.mime_type.startswith("image/"):
    tg_file = await msg.document.get_file()
    if msg.document.file_name:
      filename_base = os.path.splitext(msg.document.file_name)[0]
  else:
    await msg.reply_text(
        "يرجى إرسال صورة واضحة للتقرير اليومي (Photo أو ملف صورة PNG/JPG)."
    )
    return

  status_msg = await msg.reply_text(
      "⏳ جاري قراءة التقرير وتحويله إلى ملف Excel احترافي..."
  )

  try:
    image_bytes_io = io.BytesIO()
    await tg_file.download_to_memory(out=image_bytes_io)
    image_bytes_io.seek(0)

    pil_image = Image.open(image_bytes_io).convert("RGB")
    parsed = parse_report_image(pil_image)
    excel_bytes = build_excel_bytes(parsed)

    safe_name = re.sub(r"[^\w\-]+", "_", filename_base).strip("_") or "Daily_Report"
    date_part = f"_{re.sub(r'[^\w\-]+', '_', parsed['report_date'])}" if parsed["report_date"] else ""
    out_filename = f"{safe_name}{date_part}.xlsx"

    await msg.reply_document(
        document=io.BytesIO(excel_bytes),
        filename=out_filename,
        caption=(
            f"✅ تم تجهيز الملف: *{parsed['report_title']}*\n"
            f"عدد الصفوف المستخرجة: `{len(parsed['rows'])}`"
        ),
        parse_mode="Markdown",
    )
    await status_msg.delete()

  except json.JSONDecodeError:
    logger.exception("فشل تحليل JSON من رد النموذج")
    await status_msg.edit_text(
        "⚠️ تعذّر تنسيق بيانات الجدول تلقائياً من هذه الصورة. جرّب التقاط صورة أوضح وبإضاءة أفضل."
    )
  except Exception as exc:
    logger.exception("خطأ أثناء معالجة التقرير")
    await status_msg.edit_text(
        f"⚠️ حدث خطأ أثناء المعالجة: {str(exc)[:200]}"
    )


def main():
  app = ApplicationBuilder().token(TELEGRAM_BOT_TOKEN).build()
  app.add_handler(CommandHandler("start", start_command))
  app.add_handler(MessageHandler(filters.PHOTO | filters.Document.IMAGE, handle_photo_or_image))

  logger.info("Bot is running...")
  app.run_polling(drop_pending_updates=True)


if __name__ == "__main__":
  main()