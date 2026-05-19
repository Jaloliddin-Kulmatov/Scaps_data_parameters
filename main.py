"""
SCAPS 3.3.12 IV Extractor
Parses SCAPS-1D .iv output files and writes all results into ONE Excel sheet.

Usage:
    python main.py                       # scan current directory
    python main.py path/to/iv/folder     # scan folder
    python main.py file1.iv file2.iv     # specific files
"""

import re
import sys
import glob
from pathlib import Path
from datetime import datetime

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    print("openpyxl is required.  Install with:  pip install openpyxl")
    sys.exit(1)


# ── Parameter map ───────────────────────────────────────────────────────────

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


# ── Parser ──────────────────────────────────────────────────────────────────

def parse_iv_file(filepath: Path) -> list[dict]:
    """Return a list of simulation dicts parsed from one .iv file."""
    try:
        text = filepath.read_text(encoding="utf-8", errors="replace")
    except OSError as e:
        print(f"  [ERROR] Cannot read {filepath}: {e}")
        return []

    lines = text.splitlines()

    # Find block start positions (each SCAPS version header = new simulation)
    block_starts = []
    for i, line in enumerate(lines):
        s = line.strip()
        if re.match(r"SCAPS\s+\d+", s) or re.match(r"Single shot simulation", s):
            block_starts.append(i)

    # Remove starts that are within 5 lines of the previous (adjacent headers)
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
        sim = _parse_block(filepath.name, block_lines, len(results) + 1)
        if sim:
            results.append(sim)

    if not results:
        sim = _parse_block(filepath.name, lines, 1)
        if sim:
            results.append(sim)

    return results


def _parse_block(filename: str, lines: list[str], default_num: int) -> dict | None:
    result = {
        "filename": filename,
        "sim_num":  default_num,
        "temp_K":   None,
        "params":   {},
    }

    state = "header"
    iv_col_v, iv_col_j = 0, 1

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
            cols = [c.strip() for c in s.split("\t")]
            v_idx = next((i for i, c in enumerate(cols) if c.lower().startswith("v(")), 0)
            j_idx = next((i for i, c in enumerate(cols) if c.lower().startswith("jtot")), 1)
            iv_col_v, iv_col_j = v_idx, j_idx
            state = "iv_data"
            continue

        if state == "iv_data":
            if not s:
                continue
            if "solar cell param" in s.lower():
                state = "params"
                continue
            continue  # skip raw IV rows — not needed for single-sheet output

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


def collect_files(sources: list[str]) -> list[Path]:
    files = []
    for src in sources:
        p = Path(src)
        if p.is_file() and p.suffix.lower() in (".iv", ".dat", ".txt"):
            files.append(p)
        elif p.is_dir():
            files.extend(sorted(p.glob("**/*.iv")) + sorted(p.glob("**/*.IV")))
        else:
            files.extend(Path(f) for f in glob.glob(src, recursive=True))
    seen, unique = set(), []
    for f in files:
        r = f.resolve()
        if r not in seen:
            seen.add(r)
            unique.append(f)
    return unique


def _all_params(sims: list[dict]) -> list[str]:
    found = set()
    for s in sims:
        found.update(s["params"].keys())
    solar  = [p for p in CANONICAL_ORDER if p in found]
    extras = sorted(found - set(CANONICAL_ORDER))   # all auto-discovered params
    return extras + solar                            # input params first, results last


# ── Excel styles ─────────────────────────────────────────────────────────────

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


# ── Excel export — single sheet ──────────────────────────────────────────────

def export_excel(all_sims: list[dict], out_path: Path):
    params = _all_params(all_sims)
    headers = ["File", "Sim #"] + params
    units   = ["", ""] + [_unit(p, all_sims) for p in params]
    n_cols  = len(headers)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Results"
    ws.sheet_view.showGridLines = False

    # ── Row 1: title ────────────────────────────────────────────────────────
    ws.merge_cells(f"A1:{get_column_letter(n_cols)}1")
    c = ws["A1"]
    c.value     = "SCAPS IV Results"
    c.font      = H_FONT
    c.fill      = H_FILL
    c.alignment = CENTER
    ws.row_dimensions[1].height = 28

    # ── Row 2: timestamp ────────────────────────────────────────────────────
    ws.merge_cells(f"A2:{get_column_letter(n_cols)}2")
    c = ws["A2"]
    c.value     = f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')} — {len(all_sims)} simulations"
    c.font      = IT_FONT
    c.fill      = TS_FILL
    c.alignment = CENTER

    # ── Row 3: column headers ───────────────────────────────────────────────
    for ci, h in enumerate(headers, 1):
        c = ws.cell(3, ci, h)
        c.font, c.fill, c.alignment, c.border = SH_FONT, SH_FILL, CENTER, _border()

    # ── Row 4: units ────────────────────────────────────────────────────────
    for ci, u in enumerate(units, 1):
        c = ws.cell(4, ci, u or "—")
        c.font, c.fill, c.alignment, c.border = IT_FONT, LB_FILL, CENTER, _border()

    # ── Rows 5+: data ───────────────────────────────────────────────────────
    for ri, s in enumerate(all_sims, 5):
        fill = A_FILL if ri % 2 == 1 else W_FILL

        # File
        c = ws.cell(ri, 1, s["filename"])
        c.font, c.fill, c.alignment, c.border = B_FONT, fill, LEFT, _border()

        # Sim #
        c = ws.cell(ri, 2, s["sim_num"])
        c.font, c.fill, c.alignment, c.border = N_FONT, fill, CENTER, _border()

        # Parameters
        for ci, p in enumerate(params, 3):
            val, _ = s["params"].get(p, ("", ""))
            c = ws.cell(ri, ci)
            if val != "":
                c.value         = round(val, 4)
                c.number_format = "0.0000"
            else:
                c.value = "—"
            c.font, c.fill, c.alignment, c.border = N_FONT, fill, CENTER, _border()

    # ── Column widths ────────────────────────────────────────────────────────
    ws.column_dimensions["A"].width = 22   # File
    ws.column_dimensions["B"].width = 7    # Sim #
    for ci in range(3, n_cols + 1):
        ws.column_dimensions[get_column_letter(ci)].width = 13

    ws.freeze_panes = "C5"

    wb.save(out_path)
    print(f"  Saved: {out_path.name}  ({len(all_sims)} rows)")


def _unit(param: str, sims: list[dict]) -> str:
    for s in sims:
        if param in s["params"]:
            return s["params"][param][1]
    return ""


# ── Main ─────────────────────────────────────────────────────────────────────

def main():
    args = sys.argv[1:] or ["."]

    print("SCAPS IV Extractor")
    print("=" * 40)

    files = collect_files(args)
    if not files:
        print("No .iv files found.")
        print("Usage: python main.py [folder_or_file ...]")
        sys.exit(1)

    all_sims: list[dict] = []
    for fp in files:
        print(f"  Parsing: {fp.name}")
        sims = parse_iv_file(fp)
        if sims:
            print(f"    {len(sims)} simulation(s) found")
            all_sims.extend(sims)
        else:
            print("    No data found")

    if not all_sims:
        print("Nothing to export.")
        sys.exit(1)

    ref     = files[0].parent
    out     = ref / f"scaps_results_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    print(f"\nExporting {len(all_sims)} simulations to Excel...")
    export_excel(all_sims, out)
    print(f"\nDone: {out.resolve()}")


if __name__ == "__main__":
    main()
