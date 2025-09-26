# =========================
# Imports
# =========================
import os
import pandas as pd
from datetime import datetime
from django.conf import settings
from django.shortcuts import render
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.drawing.image import Image
from PIL import Image as PILImage, ImageDraw, ImageFont


# =========================
# Views
# =========================
def call_data(request):
    """Render the call data analytics page."""
    return render(request, "call_data/call_data.html")


def wrangle(file):
    """
    Reads an uploaded Excel file, processes the call data,
    and generates a professionally styled pivot report:
      - Gentle alternating row bands
      - Merged Caller MSISDN groups
      - Per-caller subtotals
      - Grand total
      - Watermark + sheet protection
    """

    # =========================
    # Load & clean raw data
    # =========================
    df = pd.read_excel(file)

    Capture_Time = df["Capture Time"].str.split(" ", expand=True)
    df[["Date", "Time"]] = Capture_Time
    df["Date"] = pd.to_datetime(df["Date"], format="%Y-%m-%d", errors="coerce").dt.date
    df["Time"] = pd.to_datetime(df["Time"], errors="coerce").dt.floor("H").dt.time.astype(str)
    df["Month"] = pd.to_datetime(df["Date"]).dt.to_period("M").astype(str)

    df = df.drop(columns=["Capture Time", "Main File"], errors="ignore")
    df["Caller MSISDN"] = df["Caller MSISDN"].astype(str)

    cols = ["Date", "Time", "Month", "Duration"] + [
        col for col in df.columns if col not in ["Date", "Time", "Month", "Duration"]
    ]
    df = df[cols]

    df["coordinates"] = df["Caller Latitude"].astype(str) + ", " + df["Caller Longitude"].astype(str)
    df = df[df["Caller Latitude"].notnull() & df["Caller Longitude"].notnull()]
    df = df[df["Caller MSISDN"].notnull()]
    df["Duration"] = pd.to_timedelta(df["Duration"], errors="coerce").dt.total_seconds()
    df = df[df["Duration"] >= 10]

    # =========================
    # Pivot table analysis
    # =========================
    pivot_analysis = pd.pivot_table(
        df,
        index=["Caller MSISDN", "coordinates"],
        columns=["Time"],
        values="Callee MSISDN",
        aggfunc="count",
        fill_value=0
    )
    pivot_analysis["Total Calls"] = pivot_analysis.sum(axis=1)
    pivot_analysis = pivot_analysis.reset_index()
    pivot_analysis.dropna(subset=["Caller MSISDN"], inplace=True)

    pivot_analysis = pivot_analysis.sort_values(
        by=["Total Calls", "Caller MSISDN"],
        ascending=[False, True]
    )

    # =========================
    # Export to Excel
    # =========================
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    export_path = os.path.join(settings.MEDIA_ROOT, f"styled_report_{timestamp}.xlsx")

    with pd.ExcelWriter(export_path, engine="openpyxl") as writer:
        pivot_analysis.to_excel(writer, sheet_name="Caller Analysis", index=False)

    wb = load_workbook(export_path)
    ws = wb["Caller Analysis"]

    # =========================
    # Styling
    # =========================
    thin_border = Border(
        left=Side(style="thin", color="BFBFBF"),
        right=Side(style="thin", color="BFBFBF"),
        top=Side(style="thin", color="BFBFBF"),
        bottom=Side(style="thin", color="BFBFBF")
    )
    bold_border = Border(
        left=Side(style="medium", color="808080"),
        right=Side(style="medium", color="808080"),
        top=Side(style="medium", color="808080"),
        bottom=Side(style="medium", color="808080")
    )

    # Header style (soft steel blue)
    header_fill = PatternFill(start_color="B7CCE3", fill_type="solid")
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = Font(bold=True, color="1F1F1F")  # dark gray
        cell.alignment = Alignment(horizontal="center", vertical="center")

    # Alternating row colors (white & light gray)
    row_colors = ["FFFFFF", "F2F2F2"]

    # Subtotal row style (light lavender)
    subtotal_fill = PatternFill(start_color="D9D2E9", fill_type="solid")

    # Grand total row style (light gold)
    grandtotal_fill = PatternFill(start_color="FFF2CC", fill_type="solid")

    # =========================
    # Insert subtotal rows per MSISDN
    # =========================
    row = 2
    color_idx = 0
    while row <= ws.max_row:
        msisdn = ws[f"A{row}"].value
        start_row = row

        # group end
        while row <= ws.max_row and ws[f"A{row}"].value == msisdn:
            # apply alternating row fill
            for col in range(1, ws.max_column + 1):
                cell = ws.cell(row=row, column=col)
                cell.fill = PatternFill(start_color=row_colors[color_idx % 2], fill_type="solid")
                cell.border = thin_border
            row += 1
        end_row = row - 1

        # merge Caller MSISDN cells
        ws.merge_cells(start_row=start_row, start_column=1, end_row=end_row, end_column=1)
        ws[f"A{start_row}"].alignment = Alignment(vertical="center", horizontal="center")

        # subtotal row
        subtotal_row = row
        ws.insert_rows(subtotal_row)
        ws[f"A{subtotal_row}"] = f"{msisdn} TOTAL"

        for col in range(2, ws.max_column + 1):
            col_letter = ws.cell(row=1, column=col).column_letter
            ws[f"{col_letter}{subtotal_row}"] = f"=SUM({col_letter}{start_row}:{col_letter}{end_row})"

        # style subtotal row
        for col in range(1, ws.max_column + 1):
            cell = ws.cell(row=subtotal_row, column=col)
            cell.font = Font(bold=True, color="000000")
            cell.fill = subtotal_fill
            cell.alignment = Alignment(horizontal="center")
            cell.border = bold_border

        row = subtotal_row + 1
        color_idx += 1  # alternate group color

    # =========================
    # Add grand total row
    # =========================
    last_row = ws.max_row + 1
    ws[f"A{last_row}"] = "GRAND TOTAL"

    for col in range(2, ws.max_column + 1):
        col_letter = ws.cell(row=1, column=col).column_letter
        ws[f"{col_letter}{last_row}"] = f"=SUM({col_letter}2:{col_letter}{last_row-1})"

    for col in range(1, ws.max_column + 1):
        cell = ws.cell(row=last_row, column=col)
        cell.font = Font(bold=True, color="000000")
        cell.fill = grandtotal_fill
        cell.alignment = Alignment(horizontal="center")
        cell.border = bold_border

    # =========================
    # Auto column width
    # =========================
    for col in ws.columns:
        max_length = 0
        col_letter = col[0].column_letter
        for cell in col:
            try:
                if cell.value:
                    max_length = max(max_length, len(str(cell.value)))
            except:
                pass
        ws.column_dimensions[col_letter].width = max_length + 2

    # =========================
    # Watermark (gentle gray)
    # =========================
    watermark_text = "Powered by Analytics Hub"
    img = PILImage.new("RGBA", (800, 800), (255, 255, 255, 0))
    draw = ImageDraw.Draw(img)
    try:
        font = ImageFont.truetype("arial.ttf", 60)
    except:
        font = ImageFont.load_default()
    draw.text((100, 400), watermark_text, fill=(128, 128, 128, 80), font=font, anchor="mm")  # gray, transparent
    img = img.rotate(45, expand=1)

    img_path = os.path.join(settings.MEDIA_ROOT, "watermark.png")
    img.save(img_path)
    wm = Image(img_path)
    wm.width, wm.height = 600, 600
    ws.add_image(wm, "C5")

    # Protect sheet
    ws.protection.objects = True
    wb.save(export_path)

    return df, pivot_analysis, export_path


def process_file(request):
    analyzed_data = None
    download_link = None

    if request.method == "POST" and request.FILES.get("file"):
        uploaded_file = request.FILES["file"]

        try:
            df, pivot, export_path = wrangle(uploaded_file)

            # Preview pivot table
            analyzed_data = pivot.head(20).to_html(classes="table table-striped", index=False)

            # Download link
            filename = os.path.basename(export_path)
            download_link = settings.MEDIA_URL + filename

        except Exception as e:
            analyzed_data = f"<p style='color:red;'>Error: {str(e)}</p>"

    return render(request, "call_data/call_data.html", {
        "analyzed_data": analyzed_data,
        "download_link": download_link,
        "tab_active": "processSection"
    })