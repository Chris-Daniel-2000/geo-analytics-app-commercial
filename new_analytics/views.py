from django.shortcuts import render
import pandas as pd
import os
from django.conf import settings
from datetime import datetime
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.drawing.image import Image
from PIL import Image as PILImage, ImageDraw, ImageFont


def new_analytics(request):
    """
    Render the new analytics page.
    """
    return render(request, 'new_analytics/new_analytics.html')


def wrangle(path):
    """
    Cleans and filters Excel data for two duration ranges:
    - 30–300 minutes
    - >300 minutes
    Returns:
        df1, pivot1, df2, pivot2
    """
    df = pd.read_excel(path)
    df.columns = ["Device", "Status", "Start", "End", "Duration", "Stop position", "Fuel consumption"]
    df.dropna(subset=["Device", "Status", "Start", "End", "Duration", "Stop position", "Fuel consumption"], inplace=True)
    df.drop(df.index[0], inplace=True)
    df.drop(columns=["Fuel consumption"], inplace=True)
    df = df[df["Status"] == "Stopped"]

    # -------------------------
    # Clean + enrich location/time
    # -------------------------
    lat_long = df["Stop position"].str.split(",", expand=True)
    lat_long.columns = ["Latitude", "Longitude"]
    df[["Latitude", "Longitude"]] = lat_long.astype(float).round(4)
    df["Concat_location_rounded"] = df["Latitude"].astype(str) + "," + df["Longitude"].astype(str)

    df["Start"] = pd.to_datetime(df["Start"], format="%Y-%m-%d %H:%M:%S", errors="coerce")
    df["End"] = pd.to_datetime(df["End"], format="%Y-%m-%d %H:%M:%S", errors="coerce")

    # Round to the hour for pivoting
    df["Analysis_Time"] = (
        pd.to_datetime(df["End"], errors="coerce")
        .dt.floor("H")
        .dt.time.astype(str)
    )

    df["Duration_Calcuated_minutes"] = ((df["End"] - df["Start"]).dt.total_seconds() / 60).round(2)

    # -------------------------
    # 30–300 minutes
    # -------------------------
    df1 = df[(df["Duration_Calcuated_minutes"] > 30) & (df["Duration_Calcuated_minutes"] < 300)].copy()
    pivot1 = pd.pivot_table(
        df1,
        index="Concat_location_rounded",
        columns="Analysis_Time",
        values="Device",
        aggfunc="count",
        fill_value=0
    )
    pivot1["Total Stops"] = pivot1.sum(axis=1)
    pivot1 = pivot1.reset_index()
    pivot1.dropna(subset=["Concat_location_rounded"], inplace=True)
    pivot1 = pivot1.sort_values(by=["Total Stops", "Concat_location_rounded"], ascending=[False, True])

    # -------------------------
    # >300 minutes
    # -------------------------
    df2 = df[df["Duration_Calcuated_minutes"] > 300].copy()
    pivot2 = pd.pivot_table(
        df2,
        index="Concat_location_rounded",
        columns="Analysis_Time",
        values="Device",
        aggfunc="count",
        fill_value=0
    )
    pivot2["Total Stops"] = pivot2.sum(axis=1)
    pivot2 = pivot2.reset_index()
    pivot2.dropna(subset=["Concat_location_rounded"], inplace=True)
    pivot2 = pivot2.sort_values(by=["Total Stops", "Concat_location_rounded"], ascending=[False, True])

    return df1, pivot1, df2, pivot2


def style_pivot_sheet(ws):
    """Apply professional styling to pivot table sheets."""
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)
    thin_border = Border(
        left=Side(style="thin", color="000000"),
        right=Side(style="thin", color="000000"),
        top=Side(style="thin", color="000000"),
        bottom=Side(style="thin", color="000000")
    )

    # Apply styles to header row
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = thin_border

    # Apply styles to data cells
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, max_col=ws.max_column):
        for cell in row:
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = thin_border


def add_watermark(ws, text="Analytics Hub"):
    """Add a watermark text diagonally in the sheet."""
    # Create an image with PIL
    img = PILImage.new("RGBA", (500, 500), (255, 255, 255, 0))
    draw = ImageDraw.Draw(img)
    try:
        font = ImageFont.truetype("arial.ttf", 40)
    except:
        font = ImageFont.load_default()
    draw.text((50, 220), text, fill=(200, 200, 200, 120), font=font)

    # Save temporarily
    temp_img = os.path.join(settings.MEDIA_ROOT, "watermark.png")
    img.save(temp_img)

    # Insert image in sheet
    image = Image(temp_img)
    image.anchor = "E5"
    ws.add_image(image)


def process_file(request):
    analyzed_data = None
    download_link = None

    if request.method == "POST" and request.FILES.get("file"):
        uploaded_file = request.FILES["file"]

        try:
            # Call wrangle and unpack results
            df1, pivot1, df2, pivot2 = wrangle(uploaded_file)

            # For preview, show top 20 rows of 30–300 min pivot
            preview_df = pivot1.head(20)
            analyzed_data = preview_df.to_html(classes="table table-striped", index=False)

            # Ensure MEDIA_ROOT exists
            os.makedirs(settings.MEDIA_ROOT, exist_ok=True)

            # Save processed results
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            filename = f"processed_results_{timestamp}.xlsx"
            filepath = os.path.join(settings.MEDIA_ROOT, filename)
            with pd.ExcelWriter(filepath, engine="openpyxl") as writer:
                df1.to_excel(writer, sheet_name="30-300min Stops", index=False)
                pivot1.to_excel(writer, sheet_name="30-300min Pivot", index=False)
                df2.to_excel(writer, sheet_name=">300min Stops", index=False)
                pivot2.to_excel(writer, sheet_name=">300min Pivot", index=False)

            # Reopen workbook for styling
            wb = load_workbook(filepath)

            # Style pivot sheets only
            for sheet_name in ["30-300min Pivot", ">300min Pivot"]:
                ws = wb[sheet_name]
                style_pivot_sheet(ws)
                add_watermark(ws, text="Analytics Hub")

            wb.save(filepath)

            # Download link
            download_link = settings.MEDIA_URL + filename

        except Exception as e:
            analyzed_data = f"<p style='color:red;'>Error: {str(e)}</p>"

    return render(request, "new_analytics/new_analytics.html", {
        "analyzed_data": analyzed_data,
        "download_link": download_link,
        "tab_active": "processSection"
    })