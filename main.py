from __future__ import annotations

import io
import re
from collections import defaultdict
from dataclasses import dataclass, field
from pathlib import Path
from typing import Optional

import fitz
from fastapi import FastAPI, File, HTTPException, Request, UploadFile
from fastapi.responses import FileResponse, HTMLResponse, JSONResponse, StreamingResponse
from fastapi.staticfiles import StaticFiles
from fastapi.templating import Jinja2Templates
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

BASE_DIR = Path(__file__).resolve().parent
TEMPLATES_DIR = BASE_DIR / "templates"
STATIC_DIR = BASE_DIR / "static"
OUTPUT_DIR = BASE_DIR.parent / "output"
OUTPUT_DIR.mkdir(exist_ok=True)

app = FastAPI(title="ASN TOOL GM EXPORT", version="2.0.0")
app.mount("/static", StaticFiles(directory=STATIC_DIR), name="static")
templates = Jinja2Templates(directory=TEMPLATES_DIR)


ITEM_RE = re.compile(r"\b(\d{9})\b")
REV_RE = re.compile(r"\b(0[1-9])\b")
ASN_RE = re.compile(r"ASN No:\s*([A-Z0-9-]+)", re.I)
ETA_RE = re.compile(r"ETA:\s*([0-9:-]{10,16}\s*[0-9:]{0,5})", re.I)
PACKING_RE = re.compile(r"(\d+)\*(\d+)\+(\d+)")
ROW_RE = re.compile(
    r"^(?P<seq>\d+)\s+"
    r"(?P<po>\S+)\s+"
    r"(?P<item>\d{9})\s+"
    r"(?P<rev>0\d)\s+"
    r"(?P<qty>\d+)\s+"
    r"(?P<uom>[A-Z]+)\s+"
    r"(?P<net>[\d.]+)\s+"
    r"(?P<pack>\d+\*\d+\+\d+)\s+"
    r"So:\s*(?P<so>\d+)\s+"
    r"(?P<lot>XC\d+)\s+"
    r"(?P<line>[A-Z]\d-[A-Z0-9-]+)$"
)

THIN = Side(style="thin", color="C7CEDB")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
HEADER_FILL = PatternFill("solid", fgColor="1F3B6D")
SUB_FILL = PatternFill("solid", fgColor="DCE6F1")
TOTAL_FILL = PatternFill("solid", fgColor="E2F0D9")
YELLOW_FILL = PatternFill("solid", fgColor="FFF2CC")
WHITE_FONT = Font(color="FFFFFF", bold=True)
BOLD = Font(bold=True)
CENTER = Alignment(horizontal="center", vertical="center")
LEFT = Alignment(horizontal="left", vertical="center")


@dataclass
class ItemRow:
    seq: int
    po_no: str
    item: str
    rev: str
    quantity: int
    packing: int
    thung_chan: int
    pcs_le: int
    line_no: str
    lot_no: str = ""
    so_no: str = ""


@dataclass
class ASNData:
    asn_no: str
    eta: str
    security: str = ""
    e_id: str = ""
    group_name: str = "CPT"
    source_name: str = ""
    items: list[ItemRow] = field(default_factory=list)

    @property
    def total_quantity(self) -> int:
        return sum(i.quantity for i in self.items)

    @property
    def total_thung_chan(self) -> int:
        return sum(i.thung_chan for i in self.items)

    @property
    def total_pcs_le(self) -> int:
        return sum(i.pcs_le for i in self.items)

    @property
    def total_line_no(self) -> str:
        if not self.items:
            return ""
        ordered = []
        for item in self.items:
            if item.line_no not in ordered:
                ordered.append(item.line_no)
        return ", ".join(ordered)


def clean_pdf_text(raw: str) -> str:
    text = raw.replace("\u3000", " ").replace("：", ":")
    text = text.replace("\r", "\n")
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\n+", "\n", text)
    return text


def parse_packing_spec(spec: str) -> tuple[int, int, int]:
    match = PACKING_RE.search(spec or "")
    if not match:
        return 0, 0, 0
    return int(match.group(1)), int(match.group(2)), int(match.group(3))


def infer_group(line_no: str) -> str:
    value = (line_no or "").upper()
    if value.startswith("C"):
        return "CPT"
    if value.startswith("O"):
        return "OP"
    if value.startswith("G"):
        return "GP"
    return "CPT"


def parse_delivery_note(pdf_bytes: bytes, source_name: str) -> ASNData:
    try:
        doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    except Exception as exc:
        raise HTTPException(status_code=400, detail=f"Không đọc được PDF {source_name}: {exc}") from exc

    raw_text_parts: list[str] = []
    for page in doc:
        raw_text_parts.append(page.get_text("text"))
    doc.close()

    text = clean_pdf_text("\n".join(raw_text_parts))

    asn_match = ASN_RE.search(text)
    eta_match = ETA_RE.search(text)
    if not asn_match:
        raise HTTPException(status_code=400, detail=f"Không tìm thấy ASN No trong file {source_name}")

    asn = ASNData(
        asn_no=asn_match.group(1).strip(),
        eta=eta_match.group(1).strip() if eta_match else "",
        source_name=source_name,
    )

    lines = [ln.strip() for ln in text.split("\n") if ln.strip()]
    merged_lines: list[str] = []
    i = 0
    while i < len(lines):
        line = lines[i]
        if re.match(r"^\d+\s+\S+\s+\d{9}\s+0\d\s+\d+\s+[A-Z]+\s+[\d.]+\s+\d+\*\d+\+\d+\s+So:\s*\d+$", line):
            if i + 2 < len(lines) and re.match(r"^XC\d+$", lines[i + 1]) and re.match(r"^[A-Z]\d-[A-Z0-9-]+$", lines[i + 2]):
                merged_lines.append(f"{line} {lines[i + 1]} {lines[i + 2]}")
                i += 3
                continue
        merged_lines.append(line)
        i += 1

    for line in merged_lines:
        match = ROW_RE.match(line)
        if not match:
            continue
        packing, thung_chan, pcs_le = parse_packing_spec(match.group("pack"))
        item = ItemRow(
            seq=int(match.group("seq")),
            po_no=match.group("po"),
            item=match.group("item"),
            rev=match.group("rev"),
            quantity=int(match.group("qty")),
            packing=packing,
            thung_chan=thung_chan,
            pcs_le=pcs_le,
            line_no=match.group("line"),
            lot_no=match.group("lot"),
            so_no=match.group("so"),
        )
        asn.items.append(item)

    if not asn.items:
        tokens = [ln.strip() for ln in lines if ln.strip()]
        start_idx = None
        for idx in range(len(tokens) - 2):
            if tokens[idx].isdigit() and re.fullmatch(r"\S+-\d+", tokens[idx + 1]) and ITEM_RE.fullmatch(tokens[idx + 2]):
                start_idx = idx
                break

        if start_idx is not None:
            i = start_idx
            while i < len(tokens):
                if tokens[i].lower().startswith("total quantity"):
                    break
                if not tokens[i].isdigit():
                    i += 1
                    continue
                if i + 10 >= len(tokens):
                    break
                seq = int(tokens[i]); i += 1
                po_no = tokens[i]; i += 1
                item_no = tokens[i]; i += 1
                rev = tokens[i]; i += 1
                qty = tokens[i]; i += 1
                uom = tokens[i]; i += 1
                net = tokens[i]; i += 1  # noqa: F841
                pack_spec = tokens[i]; i += 1
                so_token = tokens[i]; i += 1
                so_no = re.sub(r"\D", "", so_token)
                if not so_no and i < len(tokens):
                    so_no = re.sub(r"\D", "", tokens[i])
                    i += 1
                lot_no = tokens[i] if i < len(tokens) else ""
                i += 1
                line_no = tokens[i] if i < len(tokens) else ""
                i += 1
                if not (ITEM_RE.fullmatch(item_no) and re.fullmatch(r"0[1-9]", rev) and qty.isdigit()):
                    continue
                packing, thung_chan, pcs_le = parse_packing_spec(pack_spec)
                asn.items.append(ItemRow(
                    seq=seq,
                    po_no=po_no,
                    item=item_no,
                    rev=rev,
                    quantity=int(qty),
                    packing=packing,
                    thung_chan=thung_chan,
                    pcs_le=pcs_le,
                    line_no=line_no,
                    lot_no=lot_no,
                    so_no=so_no,
                ))

    if not asn.items:
        raise HTTPException(status_code=400, detail=f"Không nhận dạng được dòng hàng trong file {source_name}")

    asn.group_name = infer_group(asn.items[0].line_no)
    return asn


def set_col_widths(ws) -> None:
    widths = {
        "A": 7,
        "B": 18,
        "C": 8,
        "D": 12,
        "E": 10,
        "F": 12,
        "G": 10,
        "H": 16,
    }
    for col, width in widths.items():
        ws.column_dimensions[col].width = width


def draw_title(ws, title: str) -> None:
    ws.merge_cells("A1:H1")
    cell = ws["A1"]
    cell.value = title
    cell.fill = HEADER_FILL
    cell.font = WHITE_FONT
    cell.alignment = CENTER
    cell.border = BORDER
    ws.row_dimensions[1].height = 22


def write_asn_block(ws, start_row: int, data: ASNData) -> int:
    r = start_row

    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=8)
    c = ws.cell(r, 1)
    c.value = f"ASN No: {data.asn_no}"
    c.fill = SUB_FILL
    c.font = BOLD
    c.alignment = LEFT
    for col in range(1, 9):
        ws.cell(r, col).border = BORDER
        ws.cell(r, col).fill = SUB_FILL
    r += 1

    meta = [
        (1, f"ETA: {data.eta}"),
        (3, f"E ID: {data.e_id}"),
        (5, f"Security: {data.security}"),
        (7, f"Nhóm: {data.group_name}"),
    ]
    for col in range(1, 9):
        ws.cell(r, col).fill = SUB_FILL
        ws.cell(r, col).border = BORDER
    for col, value in meta:
        cell = ws.cell(r, col)
        cell.value = value
        cell.font = BOLD if col == 1 else Font(bold=True, size=10)
        cell.alignment = LEFT
    r += 1

    headers = ["STT", "Item", "rev", "Quantity", "Packing", "Thùng Chẵn", "PCS lẻ", "Line No."]
    for idx, header in enumerate(headers, start=1):
        cell = ws.cell(r, idx)
        cell.value = header
        cell.fill = HEADER_FILL
        cell.font = WHITE_FONT
        cell.alignment = CENTER
        cell.border = BORDER
    ws.row_dimensions[r].height = 21
    r += 1

    for item in data.items:
        row_values = [
            item.seq,
            item.item,
            item.rev,
            item.quantity,
            item.packing,
            item.thung_chan,
            item.pcs_le,
            item.line_no,
        ]
        for idx, value in enumerate(row_values, start=1):
            cell = ws.cell(r, idx)
            cell.value = value
            cell.border = BORDER
            cell.alignment = CENTER if idx != 2 else LEFT
            if idx in (5, 6, 7):
                cell.fill = YELLOW_FILL
        r += 1

    total_values = [
        "TỔNG ASN",
        "",
        "",
        data.total_quantity,
        "",
        data.total_thung_chan,
        data.total_pcs_le,
        data.total_line_no,
    ]
    for idx, value in enumerate(total_values, start=1):
        cell = ws.cell(r, idx)
        cell.value = value
        cell.border = BORDER
        cell.fill = TOTAL_FILL
        cell.font = BOLD
        cell.alignment = CENTER
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
    r += 2
    return r


def build_workbook(asns: list[ASNData]) -> io.BytesIO:
    wb = Workbook()
    first = True
    by_group: dict[str, list[ASNData]] = defaultdict(list)
    for asn in asns:
        by_group[asn.group_name].append(asn)

    ordered_sheets = ["CPT", "OP", "GP"]
    created = {}
    for group in ordered_sheets:
        if first:
            ws = wb.active
            ws.title = group
            first = False
        else:
            ws = wb.create_sheet(group)
        created[group] = ws
        set_col_widths(ws)
        draw_title(ws, f"ASN TOOL GM - {group}")
        row = 3
        if by_group[group]:
            for asn in by_group[group]:
                row = write_asn_block(ws, row, asn)
        else:
            ws.merge_cells("A3:H3")
            ws["A3"] = "Chưa có dữ liệu"
            ws["A3"].alignment = CENTER
            ws["A3"].font = BOLD

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output


@app.get("/", response_class=HTMLResponse)
async def home(request: Request):
    return templates.TemplateResponse("index.html", {"request": request})


@app.get("/health")
async def health():
    return {"status": "ok"}


@app.post("/api/parse")
async def parse_only(files: list[UploadFile] = File(...)):
    results = []
    for file in files:
        data = await file.read()
        asn = parse_delivery_note(data, file.filename or "upload.pdf")
        results.append(
            {
                "asn_no": asn.asn_no,
                "eta": asn.eta,
                "group": asn.group_name,
                "total_quantity": asn.total_quantity,
                "total_thung_chan": asn.total_thung_chan,
                "total_pcs_le": asn.total_pcs_le,
                "items": [item.__dict__ for item in asn.items],
            }
        )
    return JSONResponse({"count": len(results), "results": results})


@app.post("/export")
async def export_excel(files: list[UploadFile] = File(...)):
    if not files:
        raise HTTPException(status_code=400, detail="Vui lòng chọn ít nhất 1 file PDF")

    parsed: list[ASNData] = []
    for file in files:
        if not (file.filename or "").lower().endswith(".pdf"):
            raise HTTPException(status_code=400, detail=f"{file.filename} không phải file PDF")
        pdf_bytes = await file.read()
        parsed.append(parse_delivery_note(pdf_bytes, file.filename or "upload.pdf"))

    parsed.sort(key=lambda x: (x.group_name, x.asn_no))
    workbook = build_workbook(parsed)
    filename = "ASN_TOOL_GM_EXPORT.xlsx"
    return StreamingResponse(
        workbook,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


@app.get("/manifest.json")
async def manifest():
    return FileResponse(STATIC_DIR / "manifest.json", media_type="application/manifest+json")


@app.get("/service-worker.js")
async def sw():
    return FileResponse(STATIC_DIR / "service-worker.js", media_type="application/javascript")
