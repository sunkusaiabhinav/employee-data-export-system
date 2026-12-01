import csv
import io
import json
import re
import zipfile
from html import escape
from typing import Annotated, Any, Literal

from fastapi import FastAPI, HTTPException
from fastapi.responses import Response
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from pydantic import BaseModel, ConfigDict, Field
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT
from reportlab.lib.pagesizes import A4, landscape, portrait
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import inch
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle


class ExportStyle(BaseModel):
    model_config = ConfigDict(extra="forbid")

    header_background: str = Field(default="#1F4E78", pattern=r"^#[0-9A-Fa-f]{6}$")
    header_color: str = Field(default="#FFFFFF", pattern=r"^#[0-9A-Fa-f]{6}$")
    alternate_row_background: str = Field(
        default="#F2F2F2", pattern=r"^#[0-9A-Fa-f]{6}$"
    )
    font_name: str = Field(default="Calibri", min_length=1, max_length=50)
    font_size: int = Field(default=10, ge=6, le=48)
    alignment: Literal["left", "center", "right"] = "center"
    freeze_header: bool = True
    auto_filter: bool = True
    pdf_font: Literal["Helvetica", "Times-Roman", "Courier"] = "Helvetica"
    pdf_font_size: int = Field(default=8, ge=5, le=14)
    pdf_orientation: Literal["landscape", "portrait"] = "landscape"
    column_widths: dict[str, Annotated[int, Field(ge=1, le=80)]] = Field(
        default_factory=dict
    )
    column_labels: dict[str, str] = Field(default_factory=dict)


class CsvOptions(BaseModel):
    model_config = ConfigDict(extra="forbid")

    delimiter: str = Field(default=",", min_length=1, max_length=1)
    include_bom: bool = False


class ExportRequest(BaseModel):
    model_config = ConfigDict(
        extra="forbid",
        json_schema_extra={
            "examples": [
                {
                    "format": "pdf",
                    "filename": "employees",
                    "title": "Employee Report",
                    "data": [
                        {
                            "employee_id": "EMP001",
                            "name": "Arjun Reddy",
                            "department": "Engineering",
                            "salary": 65000,
                        },
                        {
                            "employee_id": "EMP002",
                            "name": "Priya Sharma",
                            "department": "Human Resources",
                            "salary": 45000,
                        },
                    ],
                    "style": {
                        "header_background": "#1F4E78",
                        "header_color": "#FFFFFF",
                        "alternate_row_background": "#F2F2F2",
                        "alignment": "center",
                        "pdf_font": "Helvetica",
                        "pdf_font_size": 9,
                        "pdf_orientation": "landscape",
                    },
                }
            ]
        },
    )

    format: Literal["xlsx", "csv", "pdf", "all"]
    data: list[dict[str, Any]] = Field(min_length=1, max_length=10000)
    filename: str | None = Field(default=None, max_length=100)
    title: str | None = Field(default=None, max_length=120)
    style: ExportStyle = Field(default_factory=ExportStyle)
    csv_options: CsvOptions = Field(default_factory=CsvOptions)


app = FastAPI(
    title="Data Export API",
    description="Create styled Excel and PDF reports, or configurable CSV files.",
    version="1.0.0",
)


@app.get("/health")
def health() -> dict[str, str]:
    return {"status": "ok"}


@app.post("/api/export")
def export_data(request: ExportRequest) -> Response:
    columns = list(dict.fromkeys(key for row in request.data for key in row))
    if not columns:
        raise HTTPException(status_code=422, detail="Each data row must contain fields.")

    rows = [
        {column: _cell_value(row.get(column)) for column in columns}
        for row in request.data
    ]
    if request.format == "all":
        files = {
            "xlsx": _create_excel(columns, rows, request),
            "csv": _create_csv(columns, rows, request.csv_options),
            "pdf": _create_pdf(columns, rows, request),
        }
        archive_buffer = io.BytesIO()
        with zipfile.ZipFile(
            archive_buffer, mode="w", compression=zipfile.ZIP_DEFLATED
        ) as archive:
            for file_format, content in files.items():
                archive.writestr(
                    _safe_filename(request.filename, file_format), content
                )
        content = archive_buffer.getvalue()
        filename = _safe_filename(request.filename, "zip")
        media_type = "application/zip"
    elif request.format == "xlsx":
        content = _create_excel(columns, rows, request)
        filename = _safe_filename(request.filename, request.format)
        media_type = (
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
    elif request.format == "csv":
        content = _create_csv(columns, rows, request.csv_options)
        filename = _safe_filename(request.filename, request.format)
        media_type = "text/csv; charset=utf-8"
    else:
        content = _create_pdf(columns, rows, request)
        filename = _safe_filename(request.filename, request.format)
        media_type = "application/pdf"

    return Response(
        content=content,
        media_type=media_type,
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


def _cell_value(value: Any) -> Any:
    if isinstance(value, (dict, list)):
        return json.dumps(value, ensure_ascii=False)
    return value


def _safe_filename(filename: str | None, file_format: str) -> str:
    basename = re.split(r"[\\/]", filename or "data_export")[-1]
    if "." in basename:
        basename = basename.rsplit(".", 1)[0]
    basename = re.sub(r"[^A-Za-z0-9_-]+", "_", basename).strip("_")
    return f"{basename or 'data_export'}.{file_format}"


def _create_excel(
    columns: list[str], rows: list[dict[str, Any]], request: ExportRequest
) -> bytes:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Data"
    style = request.style
    header_row = 1

    if request.title:
        worksheet.merge_cells(
            start_row=1, start_column=1, end_row=1, end_column=len(columns)
        )
        title_cell = worksheet.cell(row=1, column=1, value=request.title)
        title_cell.font = Font(
            name=style.font_name, size=style.font_size + 2, bold=True
        )
        header_row = 2

    for column_index, column in enumerate(columns, start=1):
        header = worksheet.cell(
            row=header_row,
            column=column_index,
            value=style.column_labels.get(column, column),
        )
        header.font = Font(
            name=style.font_name, bold=True, color=style.header_color[1:]
        )
        header.fill = PatternFill(
            fill_type="solid", fgColor=style.header_background[1:]
        )
        header.alignment = Alignment(horizontal=style.alignment, vertical="center")

    for row_index, row in enumerate(rows, start=header_row + 1):
        for column_index, column in enumerate(columns, start=1):
            cell = worksheet.cell(row=row_index, column=column_index, value=row[column])
            cell.font = Font(name=style.font_name, size=style.font_size)
            cell.alignment = Alignment(horizontal=style.alignment, vertical="center")
            if (row_index - header_row) % 2 == 0:
                cell.fill = PatternFill(
                    fill_type="solid", fgColor=style.alternate_row_background[1:]
                )

    if style.freeze_header:
        worksheet.freeze_panes = f"A{header_row + 1}"
    if style.auto_filter:
        last_cell = worksheet.cell(
            row=header_row + len(rows), column=len(columns)
        ).coordinate
        worksheet.auto_filter.ref = f"A{header_row}:{last_cell}"

    for column_index, column in enumerate(columns, start=1):
        letter = worksheet.cell(row=header_row, column=column_index).column_letter
        if column in style.column_widths:
            worksheet.column_dimensions[letter].width = style.column_widths[column]
        else:
            values = [str(style.column_labels.get(column, column))]
            values.extend(str(row[column] or "") for row in rows)
            worksheet.column_dimensions[letter].width = min(
                max(map(len, values)) + 2, 60
            )

    buffer = io.BytesIO()
    workbook.save(buffer)
    return buffer.getvalue()


def _create_csv(
    columns: list[str], rows: list[dict[str, Any]], options: CsvOptions
) -> bytes:
    text_buffer = io.StringIO(newline="")
    writer = csv.DictWriter(
        text_buffer, fieldnames=columns, delimiter=options.delimiter
    )
    writer.writeheader()
    writer.writerows(rows)
    encoding = "utf-8-sig" if options.include_bom else "utf-8"
    return text_buffer.getvalue().encode(encoding)


def _create_pdf(
    columns: list[str], rows: list[dict[str, Any]], request: ExportRequest
) -> bytes:
    buffer = io.BytesIO()
    page_size = (
        landscape(A4)
        if request.style.pdf_orientation == "landscape"
        else portrait(A4)
    )
    document = SimpleDocTemplate(
        buffer,
        pagesize=page_size,
        leftMargin=0.35 * inch,
        rightMargin=0.35 * inch,
        topMargin=0.4 * inch,
        bottomMargin=0.4 * inch,
    )
    styles = getSampleStyleSheet()
    elements: list[Any] = []
    if request.title:
        elements.append(Paragraph(escape(request.title), styles["Title"]))
        elements.append(Spacer(1, 0.2 * inch))

    style = request.style
    pdf_alignment = {
        "left": TA_LEFT,
        "center": TA_CENTER,
        "right": TA_RIGHT,
    }[style.alignment]
    bold_fonts = {
        "Helvetica": "Helvetica-Bold",
        "Times-Roman": "Times-Bold",
        "Courier": "Courier-Bold",
    }
    header_style = ParagraphStyle(
        "ExportHeader",
        parent=styles["BodyText"],
        fontName=bold_fonts[style.pdf_font],
        fontSize=style.pdf_font_size,
        leading=style.pdf_font_size + 2,
        textColor=colors.HexColor(style.header_color),
        alignment=pdf_alignment,
    )
    body_style = ParagraphStyle(
        "ExportBody",
        parent=styles["BodyText"],
        fontName=style.pdf_font,
        fontSize=style.pdf_font_size,
        leading=style.pdf_font_size + 2,
        alignment=pdf_alignment,
    )
    table_data = [
        [
            Paragraph(
                escape(style.column_labels.get(column, column)),
                header_style,
            )
            for column in columns
        ]
    ]
    table_data.extend(
        [
            [
                Paragraph(
                    escape(str(row[column] if row[column] is not None else "")),
                    body_style,
                )
                for column in columns
            ]
            for row in rows
        ]
    )
    available_width = page_size[0] - document.leftMargin - document.rightMargin
    table = Table(
        table_data,
        colWidths=[available_width / len(columns)] * len(columns),
        repeatRows=1,
        splitByRow=1,
    )
    table.setStyle(
        TableStyle(
            [
                (
                    "BACKGROUND",
                    (0, 0),
                    (-1, 0),
                    colors.HexColor(style.header_background),
                ),
                ("FONTNAME", (0, 0), (-1, -1), style.pdf_font),
                ("FONTSIZE", (0, 0), (-1, -1), style.pdf_font_size),
                ("ALIGN", (0, 0), (-1, -1), style.alignment.upper()),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("GRID", (0, 0), (-1, -1), 0.4, colors.grey),
                (
                    "ROWBACKGROUNDS",
                    (0, 1),
                    (-1, -1),
                    [colors.white, colors.HexColor(style.alternate_row_background)],
                ),
                ("TOPPADDING", (0, 0), (-1, -1), 5),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
            ]
        )
    )
    elements.append(table)
    document.build(elements)
    return buffer.getvalue()
