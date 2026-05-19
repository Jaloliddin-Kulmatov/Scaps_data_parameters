from __future__ import annotations

import re
import io
from datetime import datetime

from fastapi import FastAPI, File, UploadFile, HTTPException
from fastapi.responses import StreamingResponse
from fastapi.middleware.cors import CORSMiddleware

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

app = FastAPI()
app.add_middleware(CORSMiddleware, allow_origins=["*"], allow_methods=["POST"], allow_headers=["*"])

# ── Parameter map ────────────────────────────────────────────────────────────

PARAM_MAP = {
    "voc":   ("Voc",  "V"),
    "jsc":   ("Jsc",  "mA/cm²"),
    "j_sc":  ("Jsc",  "mA/cm²"),
    "ff":    ("FF",   "%"),
    "eta":   ("PCE",  "%"),
    "v_mpp": ("Vmpp", "V"),
    "vmpp":  ("Vmpp", "V"),
    "j_mpp": ("Jmpp", "mA/cm²"),
    "jmpp":  ("Jmpp", "mA/cm²"),
}

# Solar cell output params — always shown last in a fixed order
CANONICAL_ORDER = ["Voc", "Jsc", "FF", "PCE", "Vmpp", "Jmpp"]

# Matches any "name [unit]:   value" or "layer>>param[unit]:  value" line
_EXTRA_RE = re.compile(r"^(.+?)\s*\[([^\]]+)\]\s*:\s*([\d.eE+\-]+)")


# ── Parser ───────────────────────────────────────────────────────────────────

def parse_iv_text(filename: str, text: str) -> list[dict]:
    lines = text.splitlines()

    block_starts = []
    for i, line in enumerate(lines):
        s = line.strip()
        if re.match(r"SCAPS\s+\d+", s) or re.match(r"Single shot simulation", s):
            block_starts.append(i)

    filtered = [block_starts[0]] if block_starts else [0]
    for s in block_starts[1:]:
        if s - filtered[-1] > 5:
            filtered.append(s)
    if not filtered or filtered[0] != 0:
        filtered.insert(0, 0)

    blocks = []
    for idx, start in enumerate(filtered):
        end = filtered[idx + 1] if idx + 1 < len(filtered) else len(lines)
        blocks.append(lines[start:end])

    results = []
    for block_lines in blocks:
        sim = _parse_block(filename, block_lines, len(results) + 1)
        if sim:
            results.append(sim)

    if not results:
        sim = _parse_block(filename, lines, 1)
        if sim:
            results.append(sim)

    return results


def _parse_block(filename: str, lines: list, default_num: int) -> dict | None:
    result = {"filename": filename, "sim_num": default_num, "temp_K": None, "params": {}}
    state = "header"

    for line in lines:
        s = line.strip()

        m = re.match(r"Single shot simulation\s*#\s*(\d+)", s, re.IGNORECASE)
        if m:
            result["sim_num"] = int(m.group(1))
            continue

        m = re.match(r"Temperature\t\s*([\d.eE+\-]+)\s*\tK", line)
        if m:
            try:
                result["temp_K"] = float(m.group(1))
            except ValueError:
                pass
            continue

        if "v(V)" in s and state == "header":
            state = "iv_data"
            continue

        if state == "iv_data":
            if "solar cell param" in s.lower():
                state = "params"
            continue

        if state == "params" and "\t" in line:
            parts = line.split("\t")
            if len(parts) >= 2:
                raw_name = parts[0].strip().rstrip("= ").strip()
                raw_val  = parts[1].strip()
                raw_unit = parts[2].strip() if len(parts) > 2 else ""
                _store_param(result["params"], raw_name, raw_unit, raw_val)

    # Second pass: extract ALL colon-separated "name[unit]: value" parameters
    for line in lines:
        m = _EXTRA_RE.match(line.strip())
        if not m:
            continue
        name = m.group(1).strip()
        unit = m.group(2).strip()
        try:
            val = float(m.group(3))
        except ValueError:
            continue
        # Skip params already captured by the solar-cell-params section
        if name not in result["params"]:
            result["params"].setdefault(name, (val, unit))

    # Surface tab-format temperature if not already found via colon format
    if result["temp_K"] is not None:
        result["params"].setdefault("temperature [K]", (result["temp_K"], "K"))

    return result if result["params"] else None


def _store_param(params: dict, raw_name: str, raw_unit: str, raw_val: str):
    key = raw_name.lower().replace("-", "").replace("_", "").replace(" ", "")
    for alias in sorted(PARAM_MAP, key=len, reverse=True):
        if alias.replace("_", "") == key:
            canonical, unit = PARAM_MAP[alias]
            try:
                params[canonical] = (float(raw_val), unit or raw_unit)
            except ValueError:
                pass
            return


# ── Excel styles ──────────────────────────────────────────────────────────────

H_FILL  = PatternFill("solid", fgColor="1F4E79")
SH_FILL = PatternFill("solid", fgColor="2E75B6")
LB_FILL = PatternFill("solid", fgColor="BDD7EE")
TS_FILL = PatternFill("solid", fgColor="EBF0FA")
A_FILL  = PatternFill("solid", fgColor="D9E1F2")
W_FILL  = PatternFill("solid", fgColor="FFFFFF")

H_FONT  = Font(bold=True, color="FFFFFF", size=13)
SH_FONT = Font(bold=True, color="FFFFFF", size=10)
IT_FONT = Font(italic=True, size=9, color="595959")
N_FONT  = Font(size=10)
B_FONT  = Font(bold=True, size=10)

CENTER = Alignment(horizontal="center", vertical="center")
LEFT   = Alignment(horizontal="left",   vertical="center")


def _border():
    s = Side(style="thin", color="BFBFBF")
    return Border(left=s, right=s, top=s, bottom=s)


def _unit(param: str, sims: list) -> str:
    for s in sims:
        if param in s["params"]:
            return s["params"][param][1]
    return ""


def _all_params(sims: list) -> list:
    found = set()
    for s in sims:
        found.update(s["params"].keys())
    solar  = [p for p in CANONICAL_ORDER if p in found]
    extras = sorted(found - set(CANONICAL_ORDER))   # all auto-discovered params
    return extras + solar                            # input params first, results last


def export_excel_bytes(all_sims: list) -> io.BytesIO:
    params  = _all_params(all_sims)
    headers = ["File", "Sim #"] + params
    units   = ["", ""] + [_unit(p, all_sims) for p in params]
    n_cols  = len(headers)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Results"
    ws.sheet_view.showGridLines = False

    ws.merge_cells(f"A1:{get_column_letter(n_cols)}1")
    c = ws["A1"]
    c.value, c.font, c.fill, c.alignment = "SCAPS IV Results", H_FONT, H_FILL, CENTER
    ws.row_dimensions[1].height = 28

    ws.merge_cells(f"A2:{get_column_letter(n_cols)}2")
    c = ws["A2"]
    c.value = f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')} — {len(all_sims)} simulations"
    c.font, c.fill, c.alignment = IT_FONT, TS_FILL, CENTER

    for ci, h in enumerate(headers, 1):
        c = ws.cell(3, ci, h)
        c.font, c.fill, c.alignment, c.border = SH_FONT, SH_FILL, CENTER, _border()

    for ci, u in enumerate(units, 1):
        c = ws.cell(4, ci, u or "—")
        c.font, c.fill, c.alignment, c.border = IT_FONT, LB_FILL, CENTER, _border()

    for ri, s in enumerate(all_sims, 5):
        fill = A_FILL if ri % 2 == 1 else W_FILL
        c = ws.cell(ri, 1, s["filename"])
        c.font, c.fill, c.alignment, c.border = B_FONT, fill, LEFT, _border()
        c = ws.cell(ri, 2, s["sim_num"])
        c.font, c.fill, c.alignment, c.border = N_FONT, fill, CENTER, _border()
        for ci, p in enumerate(params, 3):
            val, _ = s["params"].get(p, ("", ""))
            c = ws.cell(ri, ci)
            if val != "":
                c.value, c.number_format = round(val, 4), "0.0000"
            else:
                c.value = "—"
            c.font, c.fill, c.alignment, c.border = N_FONT, fill, CENTER, _border()

    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 7
    for ci in range(3, n_cols + 1):
        ws.column_dimensions[get_column_letter(ci)].width = 13
    ws.freeze_panes = "C5"

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


# ── Endpoint ──────────────────────────────────────────────────────────────────

ALLOWED_EXTENSIONS = {".iv", ".dat", ".txt"}


@app.post("/")
async def process_files(files: list[UploadFile] = File(...)):
    all_sims: list[dict] = []
    skipped: list[str] = []

    for upload in files:
        ext = "." + upload.filename.rsplit(".", 1)[-1].lower() if "." in upload.filename else ""
        if ext not in ALLOWED_EXTENSIONS:
            skipped.append(upload.filename)
            continue
        content = await upload.read()
        text = content.decode("utf-8", errors="replace")
        sims = parse_iv_text(upload.filename, text)
        all_sims.extend(sims)

    if not all_sims:
        msg = "No simulation data found."
        if skipped:
            msg += f" Skipped unsupported files: {', '.join(skipped)}"
        raise HTTPException(status_code=422, detail=msg)

    buf = export_excel_bytes(all_sims)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")

    return StreamingResponse(
        buf,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="scaps_results_{timestamp}.xlsx"'},
    )

# Vercel passes the full URL path to the ASGI app, so register both
app.add_api_route("/api/process", process_files, methods=["POST"])
