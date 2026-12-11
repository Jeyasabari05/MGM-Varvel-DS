"""MGM Varvel motor datasheet selector. Source workbooks stay the authority."""
from __future__ import annotations

import json
import hashlib
import mimetypes
import re
import sys
import threading
import webbrowser
from collections import defaultdict
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import unquote, urlparse

try:
    from openpyxl import load_workbook
    import pymupdf as fitz
except ImportError as exc:
    raise SystemExit(f"Missing dependency: {exc.name}. Install packages from requirements.txt")

ROOT = Path(__file__).resolve().parent
SOURCES = ROOT / "data" / "source_files" / "Motor"
PDF = ROOT / "templates" / "DS-025-2028.pdf"
STATIC = ROOT / "static"
RH_GEARBOX_DIR = ROOT / "data" / "source_files" / "Gearbox" / "RH"
RH_GEARBOX_SOURCE = RH_GEARBOX_DIR / "RH_Series.xlsx"
RH_PDF = RH_GEARBOX_DIR / "RH_UpdatedOP.pdf"
RH_MOUNTING_IMAGE = RH_GEARBOX_DIR / "drawing.jpeg"
RH_OIL_PLUG_IMAGE = RH_GEARBOX_DIR / "drawing_no_gridlines_clean.png"
SOURCE_CLASS = {
    "1. BA - IE3 - AC.xlsx": (("BAX", "BAHX"), "IE3", "AC"),
    "2. BA - IE3 - DC.xlsx": ("BAX", "IE3", "DC"),
    "3. BM - IE3.xlsx": ("BMX", "IE3", None),
    "4. SM - IE3.xlsx": (None, "IE3", None),
    "5. BA - IE2 - AC.xlsx": (("BAX", "BAHX"), "IE2", "AC"),
    "6. BA - IE2 - DC.xlsx": ("BAX", "IE2", "DC"),
    "7. BM - IE2.xlsx": ("BMX", "IE2", "DC"),
    "8. SM - IE2.xlsx": ("SMX", "IE2", None),
}

def clean(v):
    if v is None: return None
    if isinstance(v, float) and v.is_integer(): return str(int(v))
    s = str(v).strip()
    return s if s else None

def excel_display(v, number_format="General"):
    """Respect the cell's displayed precision while retaining source units."""
    if v is None: return None
    if isinstance(v, (int, float)) and number_format and number_format != "General":
        decimals = re.search(r"\.([0#]+)", number_format)
        if decimals: return f"{v:.{len(decimals.group(1))}f}"
        if number_format.startswith("0") and "." not in number_format: return str(int(round(v)))
    return clean(v)

def read_sources():
    records, errors = [], []
    for name, (family_hint, class_hint, brake_hint) in SOURCE_CLASS.items():
        path = SOURCES / name
        if not path.exists():
            errors.append(f"Missing source file: {name}"); continue
        try:
            # Random cell access is used because the worksheets store each motor in a
            # column. Non-streaming mode avoids reparsing worksheet XML per cell.
            wb = load_workbook(path, data_only=True, read_only=False)
            if not wb.worksheets: errors.append(f"No worksheet in {name}"); continue
            ws = wb.worksheets[0]
            for col in range(4, ws.max_column + 1):
                motor_kind = clean(ws.cell(1, col).value)
                power = clean(ws.cell(2, col).value)
                frame = clean(ws.cell(4, col).value)
                if not power or not frame or not motor_kind: continue
                if motor_kind.startswith("BAHX"):
                    family = "BAHX"
                elif motor_kind.startswith("BAX"):
                    family = "BAX"
                elif motor_kind == "BMX":
                    family = "BMX"
                elif motor_kind == "SMX":
                    family = "SMX"
                else:
                    family = None
                allowed_families = family_hint if isinstance(family_hint, tuple) else (family_hint,)
                if not family or (family_hint and family not in allowed_families): continue
                values = {}
                parent_label = None
                for row in range(1, ws.max_row + 1):
                    label = clean(ws.cell(row, 2).value)
                    sublabel = clean(ws.cell(row, 3).value)
                    cell=ws.cell(row, col)
                    value = excel_display(cell.value, cell.number_format)
                    if label:
                        parent_label = label
                        key = label
                        if label in ("Bearing", "Material") and sublabel: key = f"{label} - {sublabel}"
                        values[key] = value
                        if label in ("Efficiency", "Power Factor") and sublabel:
                            values[f"{label} {sublabel}"] = value
                    elif row in (21, 22):
                        values[f"Efficiency {clean(ws.cell(row, 3).value)}"] = value
                    elif row in (24, 25):
                        values[f"Power Factor {clean(ws.cell(row, 3).value)}"] = value
                    elif parent_label in ("Bearing", "Material") and sublabel in ("DE", "NDE", "Housing", "Flange"):
                        values[f"{parent_label} - {sublabel}"] = value
                eff = values.get("Efficiency Class") or class_hint
                if class_hint and eff != class_hint: continue
                brake_type = values.get("Brake type") or brake_hint
                if brake_type and brake_type.strip().upper() in ("AC", "DC"):
                    brake_type = brake_type.strip().upper()
                records.append({"family": family, "efficiency": eff, "power": power, "frame": frame,
                    "brakeType": brake_type, "source": name, "column": col, "values": values})
            wb.close()
        except Exception as exc:
            errors.append(f"Could not read {name}: {exc}")
    return records, errors

RECORDS, SOURCE_ERRORS = read_sources()
SOURCE_SIGNATURE = None
SOURCE_LOCK = threading.Lock()

def source_signature():
    signature = []
    for name in SOURCE_CLASS:
        path = SOURCES / name
        try:
            stat = path.stat()
            digest = hashlib.sha256(path.read_bytes()).hexdigest()
            signature.append((name, stat.st_mtime_ns, stat.st_size, digest))
        except OSError:
            signature.append((name, None, None, None))
    return tuple(signature)

def refresh_sources_if_changed():
    """Reload the workbook catalog after a saved source file changes."""
    global RECORDS, SOURCE_ERRORS, SOURCE_SIGNATURE
    current_signature = source_signature()
    if current_signature == SOURCE_SIGNATURE:
        return
    with SOURCE_LOCK:
        current_signature = source_signature()
        if current_signature == SOURCE_SIGNATURE:
            return
        records, errors = read_sources()
        RECORDS, SOURCE_ERRORS = records, errors
        SOURCE_SIGNATURE = source_signature()

RH_GEARBOX_SIGNATURE = None
RH_GEARBOX_CACHE = None
RH_GEARBOX_LOCK = threading.Lock()

def rh_gearbox_signature():
    try:
        return hashlib.sha256(RH_GEARBOX_SOURCE.read_bytes()).hexdigest()
    except OSError:
        return None

def read_rh_gearbox_catalog():
    if not RH_GEARBOX_SOURCE.is_file():
        raise FileNotFoundError("The RH gearbox source workbook is missing.")
    wb = load_workbook(RH_GEARBOX_SOURCE, data_only=True, read_only=True)
    try:
        torque_ws = wb["Input Torque"]
        ratio_ws = wb["Ratio Table"]
        arranged_ws = wb["Arranged Data"]
        power_ws = wb["Power Data"]
        speed_columns = {}
        for col in range(2, torque_ws.max_column + 1):
            header = clean(torque_ws.cell(1, col).value)
            match = re.search(r"@\s*([\d.]+)\s*rpm", header or "", re.I)
            if match:
                speed_columns[match.group(1)] = col
        torques = {}
        powers = set()
        for row in range(2, torque_ws.max_row + 1):
            raw_power = torque_ws.cell(row, 1).value
            if not isinstance(raw_power, (int, float)):
                continue
            power = clean(raw_power)
            powers.add(power)
            torques[power] = {}
            for speed, col in speed_columns.items():
                value = torque_ws.cell(row, col).value
                if isinstance(value, (int, float)):
                    torques[power][speed] = value
        ratios_by_size = {}
        for row in range(2, ratio_ws.max_row + 1):
            size = clean(ratio_ws.cell(row, 1).value)
            ratio = ratio_ws.cell(row, 2).value
            rated_torque = ratio_ws.cell(row, 3).value
            if not size or not isinstance(ratio, (int, float)) or not isinstance(rated_torque, (int, float)):
                continue
            ratios_by_size.setdefault(size, []).append({"ratio": ratio, "ratedOutputTorque": rated_torque})
        for entries in ratios_by_size.values():
            entries.sort(key=lambda item: item["ratio"])
        arranged = {}
        for row in arranged_ws.iter_rows(min_row=2, values_only=True):
            power_value, speed_value, torque, size_value, ratio_value = row[:5]
            if not all(isinstance(value, (int, float)) for value in (power_value, speed_value, ratio_value)):
                continue
            size = clean(size_value)
            if not size:
                continue
            key = "|".join((clean(power_value), clean(speed_value), size, clean(ratio_value)))
            arranged[key] = {
                "nominalOutputTorque": row[5],
                "outputTorque": row[6],
                "serviceFactor": row[7],
                "inputShaftDimension": clean(row[8]),
                "outputShaftType": clean(row[9]),
                "outputShaftDimension": clean(row[10]),
                "weight": row[11],
                "lubricantQuantities": {mount: row[index] for mount, index in (("M1", 12), ("M3", 13), ("M5", 14), ("M6", 15))},
            }
        input_shaft_dimensions = {
            clean(power_ws.cell(row, 1).value): clean(power_ws.cell(row, 2).value)
            for row in range(2, power_ws.max_row + 1)
            if isinstance(power_ws.cell(row, 1).value, (int, float)) and clean(power_ws.cell(row, 2).value)
        }
        return {
            "powers": sorted(powers, key=float),
            "speeds": list(speed_columns),
            "sizes": list(ratios_by_size),
            "inputTorques": torques,
            "inputShaftDimensions": input_shaft_dimensions,
            "ratiosBySize": ratios_by_size,
            "arrangedData": arranged,
        }
    finally:
        wb.close()

def rh_gearbox_catalog():
    global RH_GEARBOX_SIGNATURE, RH_GEARBOX_CACHE
    signature = rh_gearbox_signature()
    if signature is None:
        raise FileNotFoundError("The RH gearbox source workbook is missing.")
    if signature == RH_GEARBOX_SIGNATURE and RH_GEARBOX_CACHE is not None:
        return RH_GEARBOX_CACHE
    with RH_GEARBOX_LOCK:
        signature = rh_gearbox_signature()
        if signature != RH_GEARBOX_SIGNATURE or RH_GEARBOX_CACHE is None:
            RH_GEARBOX_CACHE = read_rh_gearbox_catalog()
            RH_GEARBOX_SIGNATURE = signature
    return RH_GEARBOX_CACHE

def available():
    family_order = ("BAX", "BMX", "SMX", "BAHX")
    present_families = {r["family"] for r in RECORDS}
    return {"families": [family for family in family_order if family in present_families], "classes": sorted({r["efficiency"] for r in RECORDS if r["efficiency"]}),
            "records": len(RECORDS), "sourceErrors": SOURCE_ERRORS}

def diagnostic_report():
    groups=defaultdict(list)
    for r in RECORDS: groups[(r["family"],r["efficiency"],r["power"])].append(r)
    issues=[]
    for (family,efficiency,power),rows in groups.items():
        configs=defaultdict(list)
        for r in rows: configs[r["brakeType"]].append(r)
        for brake_type,config_rows in configs.items():
            issue=conflicts(config_rows)
            if issue:
                issues.append({"family":family,"efficiency":efficiency,"power":power,"brakeType":brake_type,"fields":issue["fields"],"sources":issue["sources"],
                               "values":[{"source":r["source"],"values":{k:r["values"].get(k) for k in issue["fields"]}} for r in config_rows]})
    return {"recordCount":len(RECORDS),"sourceErrors":SOURCE_ERRORS,"conflicts":issues}

def select_options(q):
    family, cls, power = q.get("family"), q.get("efficiency"), q.get("power")
    base = [r for r in RECORDS if not family or r["family"] == family]
    powers = sorted({r["power"] for r in base}, key=lambda x: float(x))
    rows = [r for r in base if not power or r["power"] == power]
    poles = sorted({r["values"].get("No. of Poles") for r in rows if r["values"].get("No. of Poles")})
    if q.get("noOfPoles"):
        rows = [r for r in rows if r["values"].get("No. of Poles") == q["noOfPoles"]]
    efficiencies = sorted({r["efficiency"] for r in rows if r["efficiency"]})
    if cls:
        rows = [r for r in rows if r["efficiency"] == cls]

    def option_value(record, field):
        value = record["values"].get(field)
        if field == "Insulation Class" and value:
            match = re.search(r"\(([FH])\)", value, re.I)
            return match.group(1).upper() if match else None
        if field == "Degree of protection" and value:
            return re.sub(r"\s+", "", value).upper()
        if field == "Mounting" and value:
            return re.sub(r"^IM\s*", "", value, flags=re.I).upper()
        if field == "Method of cooling" and value:
            return re.sub(r"IC\s*(\d+)", r"IC \1", value, flags=re.I)
        return value

    config_fields = {
        "insulationClass": "Insulation Class",
        "protection": "Degree of protection",
        "mounting": "Mounting",
        "coolingMethod": "Method of cooling",
    }
    # Each option list is calculated from source rows matching all prior choices.
    option_rows = {}
    prior = list(rows)
    for query_key, source_key in config_fields.items():
        option_rows[query_key] = sorted({option_value(r, source_key) for r in prior if option_value(r, source_key)})
        selected = q.get(query_key)
        if selected:
            prior = [r for r in prior if option_value(r, source_key) == selected]
    brake_types = sorted({r["brakeType"] for r in prior if r["brakeType"]})
    selected_brake = q.get("brakeType")
    matches = [r for r in prior if not selected_brake or r["brakeType"] == selected_brake]
    frames = sorted({r["frame"] for r in matches})
    merged_sources = None
    if same_motor_data(matches):
        merged_sources = sorted({r["source"] for r in matches})
        matches = [matches[0]]
    record = matches[0] if len(matches) == 1 else None
    if record and merged_sources: record = dict(record, source=" + ".join(merged_sources))
    return {"powers": powers, "poles": poles, "efficiencies": efficiencies,
            "insulationClasses": option_rows["insulationClass"],
            "protections": option_rows["protection"], "mountings": option_rows["mounting"],
            "coolingMethods": option_rows["coolingMethod"], "brakeTypes": brake_types, "frames": frames, "record": record,
            "recordCount": len(matches), "conflict": conflicts(matches)}

def conflicts(rows):
    if len(rows) < 2: return None
    # AC and DC brake records are separate valid configurations. Only compare
    # duplicate records after the brake configuration has disambiguated them.
    if len({r.get("brakeType") for r in rows}) > 1: return None
    ignored = {"Motor Type", "Data Sheet No.", "PD Drg No.", "TB Drg No.", "Load Vs Efficiency curve", "Load Vs power factor curve", "Torque speed curve", "Current Vs time curve", "Current Vs Speed curve", "Thermal withstand curve", "Brake type", "Input supply voltage", "No. of Phase", "Brake coil voltage", "Brake torque", "Brake safety factor", "Brake reaction time", "Brake current"}
    keys = set().union(*(r["values"].keys() for r in rows)) - ignored
    diff = [k for k in sorted(keys) if len({r["values"].get(k) for r in rows}) > 1]
    return {"sources": [r["source"] for r in rows], "fields": diff} if diff else None

def same_motor_data(rows):
    return len(rows) > 1 and not conflicts(rows) and len({r["brakeType"] for r in rows}) == 1

def record_view(r):
    if not r: return None
    return {"family": r["family"], "efficiency": r["efficiency"], "power": r["power"], "frame": r["frame"], "brakeType": r["brakeType"], "source": r["source"], "values": r["values"]}

# Reference page rows and labels are retained. Only value glyphs are erased/redrawn.
PDF_ROWS = {
    "rated power": (2, 0), "number of poles": (3, 0), "frame size": (4, 0), "type of mounting": (5, 0),
    "rated voltage": (6, 0), "rated frequency": (8, 0), "stator connection": (7, 0), "rated current": (9, 0),
    "rated speed": (10, 0), "rated torque": (11, 0), "efficiency class": (12, 0), "duty type": (13, 0),
    "insulation class": (14, 0), "temperature rise class": (14, 0), "degree of protection": (15, 0),
    "method of cooling": (16, 0), "locked rotor current": (17, 0), "locked rotor torque": (18, 0),
    "breakdown torque": (19, 0), "reference standard": (52, 0), "bearing": (30, 1), "bearing nde": (31, 1),
    "bearing life time": (32, 1), "lubrication type": (33, 1), "voltage variation": (38, 1),
    "frequency variation": (39, 1), "combined variation": (40, 1), "environmental condition": (26, 1),
    "direction of rotation": (10, 1), "housing material": (34, 1), "flange material": (35, 1),
    "motor weight": (36, 1), "lifting eyebot size": (37, 1), "terminal box position (view from nde)": (41, 1),
    "type of terminal box": (43, 1), "material of terminal box": (42, 1), "terminal size": (44, 1),
    "no. of terminals": (45, 1), "cable entry thread size": (46, 1), "no. of cable glands": (47, 1),
    "cable diameter": (48, 1), "max. cable size": (49, 1), "painting cycle": (50, 1),
    "color / paint shade **": (51, 1), "vibration severity grade": (53, 1),
    "sound pressure level - 50hz": (54, 1), "brake type": (55, 0), "brake torque": (59, 1),
    "brake safety factor": (60, 1), "input supply voltage": (56, 0), "no. of phase": (57, 0),
    "brake reaction time": (61, 1), "brake coil voltage": (58, 0), "brake current": (62, 1),
}

def pdf_value_for(label, rec):
    vals = rec["values"]
    row, side = PDF_ROWS.get(label, (None, None))
    if label == "direction of rotation": return "Bi-directional"
    if label == "rated power": return rec["power"]
    if label == "frame size": return rec["frame"]
    if label == "type of mounting":
        s=vals.get("Mounting"); return s.replace("IM ", "") if s else None
    if label == "bearing": return vals.get("Bearing - DE")
    if label == "bearing nde": return vals.get("Bearing - NDE")
    if label == "voltage variation" or label == "frequency variation" or label == "combined variation":
        v=vals.get({"voltage variation":"Voltage variation","frequency variation":"Frequency variation","combined variation":"Combined variation"}[label])
        return v.replace("%", "").strip() if v else None
    if label == "sound pressure level - 50hz":
        return vals.get("Sound pressure level - 50Hz")
    if label == "rated voltage":
        voltage=vals.get("Rated Voltage")
        pair=re.fullmatch(r"\s*(.*?)\s*/\s*(.*?)\s*", voltage or "")
        return f"{pair.group(1)}\u0394 / {pair.group(2)}Y" if pair else voltage
    if label == "input supply voltage": return vals.get("Input supply voltage")
    if label == "brake coil voltage": return vals.get("Brake coil voltage")
    if label == "brake type": return rec.get("brakeType")
    if label == "temperature rise class":
        v=vals.get("Insulation Class", "")
        m=re.search(r"utilized to\s+(\d+)\s*\(([A-Z])\)", v, re.I)
        return m.group(2) if m else None
    if label in ("locked rotor current", "locked rotor torque", "breakdown torque"):
        source_key={"locked rotor current":"Current - Locked rotor / Rated", "locked rotor torque":"Torque - Locked rotor / Rated", "breakdown torque":"Torque - Breakdown / Rated"}[label]
        source_value=vals.get(source_key)
        return None if source_value and source_value.strip().lower() in {"italy", "n/a", "-"} else source_value
    if row is None: return None
    value = vals.get({"rated power":"Power Rating", "number of poles":"No. of Poles", "frame size":"Frame Size",
                      "type of mounting":"Mounting", "rated voltage":"Rated Voltage", "rated frequency":"Rated Frequency",
                      "stator connection":"Stator Connection", "rated current":"Rated Current", "rated speed":"Rated Speed",
                      "rated torque":"Rated Torque", "efficiency class":"Efficiency Class", "duty type":"Duty Type",
                      "insulation class":"Insulation Class", "degree of protection":"Degree of protection",
                      "method of cooling":"Method of cooling", "locked rotor current":"Current - Locked rotor / Rated",
                      "locked rotor torque":"Torque - Locked rotor / Rated", "breakdown torque":"Torque - Breakdown / Rated",
                      "reference standard":"Reference standard", "bearing life time":"Bearing life time",
                      "lubrication type":"Lubrication type", "voltage variation":"Voltage variation", "frequency variation":"Frequency variation",
                      "combined variation":"Combined variation", "environmental condition":"Environmental condition", "housing material":"Material - Housing",
                      "flange material":"Material - Flange", "motor weight":"Motor weight", "lifting eyebot size":"Lifting eyebolt size",
                      "terminal box position (view from nde)":"Terminal box position", "type of terminal box":"Type of terminal box",
                      "material of terminal box":"Material of terminal box", "terminal size":"Terminal size", "no. of terminals":"No of terminals",
                      "cable entry thread size":"Cable entry thread size", "no. of cable glands":"No. of cable glands",
                      "cable diameter":"Cable diameter (min - max)", "max. cable size":"Max. Cable size", "painting cycle":"Painting cycle",
                      "color / paint shade **":"Color / Paint Shade", "vibration severity grade":"Vibration severity grade",
                      "brake torque":"Brake torque", "brake safety factor":"Brake safety factor", "no. of phase":"No. of Phase",
                      "brake reaction time":"Brake reaction time", "brake current":"Brake current"}.get(label, ""))
    if value and value.lower() in {"italy", "n/a", "-"}: return None
    if label == "method of cooling" and value: return value.replace("IC411", "IC 411")
    if label == "degree of protection" and value: return value.replace("IP ", "IP")
    if label == "reference standard" and value: return value.replace(" : ", ":").replace(" / ", "/")
    if label == "insulation class" and value:
        m=re.search(r"\(([A-Z])\)", value)
        return m.group(1) if m else None
    return value

def generate_pdf(rec):
    if not PDF.exists(): raise ValueError("Reference PDF template is missing.")
    if not rec: raise ValueError("The selected motor combination is not available in the supplied workbooks.")
    doc=fitz.open(PDF); page=doc[0]
    logo_info=page.get_images(full=True)
    logo=None
    if logo_info:
        xref=logo_info[0][0]
        rects=page.get_image_rects(xref)
        if rects: logo=(xref,fitz.Rect(rects[0]))
    # Remove reference sample values while keeping the grid, labels, logo and page layout.
    spans=[]
    for block in page.get_text("dict")["blocks"]:
        for line in block.get("lines", []):
            for span in line.get("spans", []):
                spans.append(span)
    value_bands=[(220,298,65,498),(480,561,65,582)]
    for s in spans:
        x0,y0,x1,y1=s["bbox"]
        if any(x0>=a and x0<=b and c<=y0<=d for a,b,c,d in value_bands):
            page.add_redact_annot(fitz.Rect(x0-0.5,y0-0.6,x1+0.5,y1+0.7),fill=(1,1,1))
        if 220<=x0<=260 and 518<=y0<=582:
            page.add_redact_annot(fitz.Rect(x0-0.5,y0-0.6,x1+0.5,y1+0.7),fill=(1,1,1))
        if x0>=222 and y0>=32 and y1<=47 and x1<590:
            page.add_redact_annot(fitz.Rect(x0-0.5,y0-0.6,x1+0.5,y1+0.7),fill=(1,1,1))
        if not rec.get("brakeType") and s["text"].endswith("(Brake motor)"):
            page.add_redact_annot(fitz.Rect(x0-0.5,y0-0.6,x1+0.5,y1+0.7),fill=(1,1,1))
        if s["text"].strip() == "** Aluminium parts are unpainted":
            page.add_redact_annot(fitz.Rect(x0-0.5,y0-0.6,x1+0.5,y1+0.7),fill=(1,1,1))
        if 560 <= x0 <= 563 and 417 <= y0 <= 421:
            page.add_redact_annot(fitz.Rect(x0-0.5,y0-0.6,x1+0.5,y1+0.7),fill=(1,1,1))
        if rec.get("brakeType")=="DC" and 275<=x0<=285 and 565<=y0<=572:
            # The reference's static suffix says AC; the DC workbook specifies a DC brake coil.
            page.add_redact_annot(fitz.Rect(x0-0.5,y0-0.6,x1+0.5,y1+0.7),fill=(1,1,1))
    page.apply_redactions(images=0,graphics=0)
    if rec.get("family") == "SMX":
        # SMX datasheets have no brake block; move the Special Designs heading
        # directly below the motor specifications and retain one full-width area.
        page.draw_rect(fitz.Rect(55.56,499.8,588.36,599.88),color=None,fill=(1,1,1),overlay=True)
        page.insert_text((61.56,510.6),"Special Designs",fontname="hebo",fontsize=10.06,color=(0,0,0),overlay=True)
        page.draw_line(fitz.Point(55.56,516.48),fitz.Point(588.36,516.48),color=(0,0,0),width=0.6,overlay=True)
        page.draw_line(fitz.Point(587.94,499.8),fitz.Point(587.94,749.16),color=(0,0,0),width=0.84,overlay=True)
    values={}
    for label,(row,side) in PDF_ROWS.items():
        if row is None or label=="temperature rise class": continue
        y={2:68.7,3:85.3,4:102.0,5:118.7,6:135.4,7:168.7,8:152.1,9:185.4,10:202.1,11:218.8,12:235.5,13:252.1,14:268.8,15:302.2,16:318.9,17:335.5,18:352.2,19:368.9,26:185.4,30:68.7,31:85.3,32:102.0,33:118.7,34:218.8,35:235.5,36:252.1,37:268.8,38:135.4,39:152.1,40:168.7,41:285.5,42:318.9,43:302.2,44:335.5,45:352.2,46:368.9,47:385.6,48:402.3,49:418.9,50:435.6,51:452.3,52:485.7,53:469.0,54:485.7,55:519.0,56:535.7,57:552.4,58:569.1,59:519.0,60:535.7,61:552.4,62:569.1}.get(row)
        if y is None: continue
        val=pdf_value_for(label,rec)
        if val:
            # The efficiency, power-factor rows are handled by their load-specific worksheet rows below.
            values[(side,y)]=val
    values[(0,68.7)]=rec["power"]
    temperature=pdf_value_for("temperature rise class",rec)
    if temperature: values[(0,285.5)]=temperature
    for y, key in [(385.6,"Efficiency 1"),(402.3,"Efficiency 0.75"),(418.9,"Efficiency 0.5"),
                   (435.6,"Power Factor 1"),(452.3,"Power Factor 0.75"),(469.0,"Power Factor 0.5")]:
        val=rec["values"].get(key)
        if val and val.lower()!="italy": values[(0,y)]=val
    leftx,rightx=224.2,487.9
    for (side,y),val in values.items():
        x=leftx if side==0 else rightx
        if len(val)>29: val=val[:27]+"…"
        max_width=(319-x if side==0 else 580-x)-4
        font_size=min(8.4,max(6.0,max_width/max(fitz.get_text_length(val,fontname="helv",fontsize=8.4),1)*8.4))
        voltage_font=Path("C:/Windows/Fonts/arial.ttf")
        if side==0 and y==135.4 and voltage_font.exists():
            page.insert_text((x,y+9.6),val,fontname="ArialVoltage",fontfile=str(voltage_font),fontsize=font_size,color=(0,0,0),overlay=True)
        else:
            page.insert_text((x,y+9.6),val,fontname="helv",fontsize=font_size,color=(0,0,0),overlay=True)
    # Record descriptor and revision metadata.
    page.insert_text((296.4,211.7),"rpm",fontname="helv",fontsize=8.4,color=(0,0,0),overlay=True)
    right_unit_edge = 586.1
    cable_diameter_unit_x = 566.0
    units = [("mm\u00b2",427.7,cable_diameter_unit_x), ("dB",494.4,cable_diameter_unit_x)]
    if rec.get("family") != "SMX":
        units.append(("m.sec",561.1,None))
    for unit, baseline, aligned_x in units:
        unit_x = aligned_x if aligned_x is not None else right_unit_edge - fitz.get_text_length(unit,fontname="helv",fontsize=8.4)
        page.insert_text((unit_x,baseline),unit,fontname="helv",fontsize=8.4,color=(0,0,0),overlay=True)
    tolerance_note = "** The tolerance for Sound pressure level is \u00b13dB."
    note_x = 277.5
    page.insert_text((note_x,758.4),tolerance_note,fontname="heit",fontsize=7.3,color=(0,0,0),overlay=True)
    aluminium_x = note_x + fitz.get_text_length(tolerance_note,fontname="heit",fontsize=7.3) + 12
    page.insert_text((aluminium_x,758.4),"** Aluminium parts are unpainted",fontname="heit",fontsize=7.3,color=(0,0,0),overlay=True)
    insulation=pdf_value_for("insulation class",rec)
    insulation_tag=f", CL{insulation}" if insulation else ""
    voltage=re.sub(r"\s*/\s*", ".", rec["values"].get("Rated Voltage") or "")
    mounting=re.sub(r"^IM\s*", "", rec["values"].get("Mounting") or "", flags=re.I)
    protection=re.sub(r"\s+", "", rec["values"].get("Degree of protection") or "")
    desc=f"{rec['family']} {rec['frame']} {rec['values'].get('No. of Poles','')} {voltage} {rec['values'].get('Rated Frequency','')} {mounting}, P-{rec['power']}kW, {rec['efficiency']}{insulation_tag}, {protection}, {rec['values'].get('Duty Type','')}"
    page.insert_text((224.3,43.4),desc[:90],fontname="hebo",fontsize=8.2,color=(0,0,0),overlay=True)
    if logo:
        logo_path=ROOT/"assets"/"company-logo-transparent.png"
        if logo_path.exists():
            logo_bytes=logo_path.read_bytes()
            logo_pix=fitz.Pixmap(logo_bytes)
            slot=logo[1]
            scale=min(slot.width/logo_pix.width,slot.height/logo_pix.height)
            width,height=logo_pix.width*scale,logo_pix.height*scale
            fitted=fitz.Rect(slot.x0+(slot.width-width)/2,slot.y0+(slot.height-height)/2,
                             slot.x0+(slot.width+width)/2,slot.y0+(slot.height+height)/2)
            page.delete_image(logo[0])
            page.insert_image(fitted,stream=logo_bytes,overlay=True)
    if not rec.get("brakeType"):
        page.insert_text((224.3,29.6),"Data sheet - Three phase - Squirrel cage motors",fontname="hebo",fontsize=10.06,color=(0,0,0),overlay=True)
    elif rec.get("brakeType")=="DC":
        page.insert_text((280.7,578.7),"(DC)   V",fontname="helv",fontsize=8.4,color=(0,0,0),overlay=True)
    return doc.tobytes(garbage=4,deflate=True)

def rh_source_text(rec, key):
    value = (rec.get("values") or {}).get(key)
    if value is None:
        return None
    value = str(value).strip()
    return None if value.lower() in {"", "italy", "n/a", "-", "none"} else value

def rh_number(value, places=2):
    if value is None:
        return None
    number = float(value)
    return f"{number:.{places}f}".rstrip("0").rstrip(".")

def rh_template_values(rec, selection):
    catalog = rh_gearbox_catalog()
    power = str(selection.get("gearboxPower", ""))
    speed = str(selection.get("gearboxSpeed", ""))
    size = str(selection.get("gearboxSize", ""))
    try:
        ratio = float(selection.get("gearboxRatio"))
    except (TypeError, ValueError):
        raise ValueError("Select an RH gearbox ratio before downloading the datasheet.")
    ratio_entry = next((entry for entry in catalog["ratiosBySize"].get(size, [])
                        if float(entry["ratio"]) == ratio), None)
    input_torque = catalog["inputTorques"].get(power, {}).get(speed)
    arranged_key = "|".join((power, speed, size, rh_number(ratio)))
    arranged = catalog.get("arrangedData", {}).get(arranged_key)
    if power not in catalog["powers"] or speed not in catalog["speeds"] or not ratio_entry or input_torque is None or not arranged:
        raise ValueError("The selected RH power, speed, size, and ratio do not match the RH source workbook.")
    if abs(float(rec.get("power", -1)) - float(power)) > 1e-9:
        raise ValueError("Motor rated power must match the selected RH gearbox power.")

    input_shaft_type = clean(selection.get("inputShaftType"))
    input_mounting_position = clean(selection.get("inputMountingPosition"))
    gearbox_efficiency = clean(selection.get("gearboxEfficiency"))
    if gearbox_efficiency not in {"96", "94"}:
        raise ValueError("Select a gearbox efficiency.")
    if input_shaft_type not in {"IEC Adaptor", "Solid", "Custom"}:
        raise ValueError("Select an input shaft type.")
    if input_mounting_position not in {"M1", "M3", "M5", "M6"}:
        raise ValueError("Select an input mounting position.")

    output_torque = arranged.get("outputTorque")
    output_speed = float(speed) / ratio
    service_factor = arranged.get("serviceFactor")
    get = lambda key: rh_source_text(rec, key)

    voltage = get("Rated Voltage")
    if voltage:
        voltage_parts = re.split(r"\s*/\s*", voltage)
        if len(voltage_parts) == 2:
            low = re.sub(r"\s*(?:\u0394)?\s*$", "", voltage_parts[0], flags=re.I).strip()
            high = re.sub(r"\s*Y\s*$", "", voltage_parts[1], flags=re.I).strip()
            voltage = f"{low}\u0394 / {high}Y"
    insulation = get("Insulation Class")
    if insulation:
        match = re.search(r"\(([A-Z])\)", insulation)
        if match:
            insulation = match.group(1)
    protection = get("Degree of protection")
    duty = get("Duty Type")
    if duty and duty.upper() == "S1":
        duty = "S1-100"
    brake_supply = get("Brake coil supply") or get("Input supply voltage") or get("Brake coil voltage")
    brake_frequency = get("Rated Frequency")
    if brake_supply and brake_frequency:
        brake_supply = re.sub(r"\s*V\s*$", "", brake_supply, flags=re.I).strip()
        brake_frequency = re.sub(r"\s*Hz\s*$", "", brake_frequency, flags=re.I).strip()
        brake_supply = f"{brake_supply}V / {brake_frequency}Hz"
    source_shaft_dimension = clean(catalog.get("inputShaftDimensions", {}).get(power))
    shaft_designation = (f"IEC {source_shaft_dimension}"
                         if input_shaft_type == "IEC Adaptor" and source_shaft_dimension
                         else input_shaft_type if input_shaft_type != "IEC Adaptor" else "")
    raw_catalog_voltage = get("Rated Voltage") or ""
    voltage_parts = re.split(r"\s*/\s*", raw_catalog_voltage)
    if len(voltage_parts) == 2:
        voltage_parts = [re.sub(r"[^0-9.]", "", part) for part in voltage_parts]
        catalog_voltage = f"{voltage_parts[0]}.{voltage_parts[1]}" if all(voltage_parts) else raw_catalog_voltage
    else:
        catalog_voltage = raw_catalog_voltage
    motor_type_code = re.sub(r"\s*-\s*", "-", get("Motor Type") or rec.get("family") or "")
    motor_frame = clean(rec.get("frame")) or get("Frame size") or ""
    motor_poles = get("No. of Poles") or ""
    motor_frequency = get("Rated Frequency") or ""
    motor_mounting = re.sub(r"^IM\s*", "", get("Mounting") or "", flags=re.I).strip()
    protection_code = re.sub(r"\s+", "", protection or "")
    duty_code = re.sub(r"[-\s]*100%?\s*$", "", duty or "", flags=re.I)
    designation_parts = [
        size, shaft_designation, f"n1={speed}rpm", f"i={rh_number(ratio)}:1",
        input_mounting_position, "+", motor_type_code, motor_frame, motor_poles,
        catalog_voltage, motor_frequency, motor_mounting + "," if motor_mounting else "",
        f"P-{power}kW,", f"{rec.get('efficiency') or get('Efficiency Class')}," if (rec.get("efficiency") or get("Efficiency Class")) else "",
        f"CL{insulation}," if insulation else "", f"{protection_code}," if protection_code else "", duty_code,
    ]
    catalog_line = " ".join(part for part in designation_parts if part)

    output_shaft_dimension = clean(arranged.get("outputShaftDimension"))
    if output_shaft_dimension:
        output_shaft_dimension = re.sub(r"^\s*[\u00D8\u00F8]\s*", "", output_shaft_dimension)
        output_shaft_dimension = re.sub(r"\s*H7\s*$", "", output_shaft_dimension, flags=re.I)
        output_shaft_dimension = f"\u00D8{output_shaft_dimension}H7"

    if input_shaft_type == "IEC Adaptor":
        source_dimension = clean(catalog.get("inputShaftDimensions", {}).get(power))
        input_shaft_dimension = f"IEC {source_dimension}" if source_dimension else None
    else:
        input_shaft_dimension = None
    lubricant_quantity = arranged.get("lubricantQuantities", {}).get(input_mounting_position)

    return {
        "catalog_designation": catalog_line,
        "product_description": "Parallel Helical Hoist (RH Series)",
        "rated_motor_power": power,
        "rated_motor_speed": get("Rated Speed"),
        "overall_gear_ratio": rh_number(ratio),
        "output_speed": rh_number(output_speed),
        "output_torque": rh_number(output_torque),
        "service_factor": rh_number(service_factor),
        "nominal_output_torque": rh_number(arranged.get("nominalOutputTorque")),
        "gearbox_efficiency": gearbox_efficiency,
        "output_shaft_type": "Hollow shaft with keyway",
        "output_shaft_dimensions": output_shaft_dimension,
        "input_shaft_type": input_shaft_type,
        "input_shaft_dimensions": input_shaft_dimension,
        "output_shaft_overhung_load": None,
        "direction_of_rotation": get("Direction of rotation") or "Bi-directional",
        "mounting_position": input_mounting_position,
        "flange_diameter": None,
        "lubricant_type": get("Lubricant type") or "ISO VG 320",
        "lubricant_quantity": rh_number(lubricant_quantity),
        "motor_type": get("Motor Type") or rec.get("family"),
        "number_of_poles": get("No. of Poles"),
        "motor_voltage": voltage,
        "frequency": get("Rated Frequency"),
        "rated_current": get("Rated Current"),
        "duration_factor": duty,
        "efficiency_class": rec.get("efficiency") or get("Efficiency Class"),
        "efficiency": get("Efficiency 1"),
        "power_factor": get("Power Factor 1"),
        "insulation_class": insulation,
        "protection_class": protection,
        "brake_coil_supply": brake_supply,
        "finished_paint_colour": get("Color / Paint Shade"),
        "weight": rh_number(arranged.get("weight")),
    }

def replace_rh_position_images(page):
    """Swap the RH mounting and oil plug illustrations without changing their headings."""
    if not RH_MOUNTING_IMAGE.is_file() or not RH_OIL_PLUG_IMAGE.is_file():
        raise ValueError("The RH mounting or oil plug position image is missing.")

    mounting_headings = page.search_for("Mounting Positions")
    oil_headings = page.search_for("Oil Plug Positions")
    if not mounting_headings or not oil_headings:
        raise ValueError("The RH output PDF is missing the mounting or oil plug section heading.")

    panel_center = page.rect.width * 0.725
    mounting_heading = min(mounting_headings, key=lambda rect: abs((rect.x0 + rect.x1) / 2 - panel_center))
    oil_heading = min(oil_headings, key=lambda rect: abs((rect.x0 + rect.x1) / 2 - panel_center))
    mounting_top = max(rect.y1 for rect in mounting_headings) + 4
    mounting_bottom = oil_heading.y0 - 4

    following_headings = [
        rect for title in ("Special Designs", "Special Features")
        for rect in page.search_for(title) if rect.y0 > oil_heading.y1
    ]
    oil_bottom = min((rect.y0 for rect in following_headings), default=page.rect.height - 36) - 4
    oil_top = oil_heading.y1 + 4

    # These illustrations occupy the right-hand panel; keep the panel borders and
    # headings clear, and fit the complete source image inside the available area.
    left = page.rect.width * 0.505 + 3
    right = page.rect.width - 38
    if right <= left or mounting_bottom <= mounting_top or oil_bottom <= oil_top:
        raise ValueError("The RH output PDF position illustration areas could not be located.")

    for top, bottom, image_path, image_left, image_right in (
        (mounting_top, mounting_bottom, RH_MOUNTING_IMAGE, left, right),
        (oil_top, oil_bottom, RH_OIL_PLUG_IMAGE, left - 4, right + 4),
    ):
        area = fitz.Rect(image_left, top, image_right, bottom)
        page.draw_rect(area, color=(1, 1, 1), fill=(1, 1, 1), width=1, overlay=True)
        page.insert_image(area, filename=str(image_path), keep_proportion=True, overlay=True)

    horizontal_rules = [
        drawing["rect"] for drawing in page.get_drawings()
        if drawing.get("fill") == (0.0, 0.0, 0.0)
        and drawing["rect"].x0 > page.rect.width * 0.48
        and drawing["rect"].width > page.rect.width * 0.4
        and drawing["rect"].height <= 1.2
    ]
    for heading in (mounting_heading, oil_heading):
        top_rule = max(
            (rule for rule in horizontal_rules
             if heading.y0 - 4 <= rule.y0 and rule.y1 <= heading.y0 + 0.25),
            key=lambda rule: rule.y1,
            default=None,
        )
        bottom_rule = min(
            (rule for rule in horizontal_rules
             if heading.y1 + 2 <= rule.y0 <= heading.y1 + 7),
            key=lambda rule: abs((rule.y0 + rule.y1) / 2 - (heading.y1 + 4.3)),
            default=None,
        )
        if top_rule is None or bottom_rule is None:
            raise ValueError("The RH output PDF heading rules could not be located.")
        rule_left = min(top_rule.x0, bottom_rule.x0)
        rule_right = max(top_rule.x1, bottom_rule.x1)
        # Clear thin or duplicate template rules before drawing one bold rule on
        # each side of the heading. Keep the white cleanup outside the title.
        page.draw_rect(
            fitz.Rect(rule_left, top_rule.y0 - 0.2, rule_right, top_rule.y1 + 0.2),
            color=(1, 1, 1), fill=(1, 1, 1), overlay=True,
        )
        page.draw_rect(
            fitz.Rect(rule_left, heading.y1 + 0.6, rule_right, bottom_rule.y1 + 0.6),
            color=(1, 1, 1), fill=(1, 1, 1), overlay=True,
        )
        page.draw_line(
            fitz.Point(rule_left, (top_rule.y0 + top_rule.y1) / 2),
            fitz.Point(rule_right, (top_rule.y0 + top_rule.y1) / 2),
            color=(0, 0, 0), width=1.5, overlay=True,
        )
        page.draw_line(
            fitz.Point(rule_left, (bottom_rule.y0 + bottom_rule.y1) / 2),
            fitz.Point(rule_right, (bottom_rule.y0 + bottom_rule.y1) / 2),
            color=(0, 0, 0), width=1.5, overlay=True,
        )


def generate_rh_pdf(rec, selection):
    if not RH_PDF.is_file():
        raise ValueError("The RH output PDF template is missing.")
    if not rec:
        raise ValueError("The selected motor combination is not available in the supplied workbooks.")
    values = rh_template_values(rec, selection)
    doc = fitz.open(RH_PDF)
    page = doc[0]
    replace_rh_position_images(page)
    spans = [span for block in page.get_text("dict")["blocks"]
             for line in block.get("lines", []) for span in line.get("spans", [])]
    field_spans = sorted(
        (span for span in spans if abs(span["bbox"][0] - 221.4) < 1.0 and 155 <= span["bbox"][1] <= 706),
        key=lambda span: span["bbox"][1],
    )
    field_keys = [
        "rated_motor_power", "rated_motor_speed", "overall_gear_ratio", "output_speed", "output_torque", "service_factor",
        "nominal_output_torque", "gearbox_efficiency", "output_shaft_type", "output_shaft_dimensions", "input_shaft_type",
        "input_shaft_dimensions", "output_shaft_overhung_load", "direction_of_rotation", "mounting_position", "flange_diameter",
        "lubricant_type", "lubricant_quantity", "motor_type", "number_of_poles", "motor_voltage", "frequency", "rated_current",
        "duration_factor", "efficiency_class", "efficiency", "power_factor", "insulation_class", "protection_class",
        "brake_coil_supply", "finished_paint_colour", "weight",
    ]
    if len(field_spans) != len(field_keys):
        raise ValueError("The RH output PDF layout does not match the expected value fields.")

    redactions = []
    positions = {}
    for span, key in zip(field_spans, field_keys):
        x0, y0, x1, y1 = span["bbox"]
        redactions.append((fitz.Rect(x0 - 0.5, y0 - 0.6, x1 + 0.5, y1 + 0.7), key))
        positions[key] = (span["origin"], span["size"])
    for span in spans:
        x0, y0, x1, y1 = span["bbox"]
        text = span["text"].strip()
        if x0 < 40 and 85 <= y0 <= 100 and text:
            redactions.append((fitz.Rect(x0 - 0.5, y0 - 0.6, x1 + 0.5, y1 + 0.7), "catalog_designation"))
            positions["catalog_designation"] = (span["origin"], span["size"])
        elif x0 < 40 and 103 <= y0 <= 116 and text:
            redactions.append((fitz.Rect(x0 - 0.5, y0 - 0.6, x1 + 0.5, y1 + 0.7), "product_description"))
            positions["product_description"] = (span["origin"], span["size"])
        elif x0 < 40 and 720 <= y0 <= 790 and text:
            redactions.append((fitz.Rect(x0 - 0.5, y0 - 0.6, x1 + 0.5, y1 + 0.7), None))
    for rect, _ in redactions:
        page.add_redact_annot(rect, fill=(1, 1, 1), cross_out=False)
    page.apply_redactions(images=0, graphics=0)

    font_file = Path("C:/Windows/Fonts/calibri.ttf")
    font_name = "RHCalibri" if font_file.is_file() else "helv"
    font = fitz.Font(fontfile=str(font_file)) if font_file.is_file() else fitz.Font("helv")
    for key, (origin, original_size) in positions.items():
        value = values.get(key)
        if not value:
            continue
        size = min(float(original_size), 10.0)
        if key == "output_shaft_type":
            max_width = 105
        elif key == "output_shaft_dimensions":
            max_width = 98
        elif key in {"catalog_designation", "product_description"}:
            max_width = page.rect.width - origin[0] - 25
        else:
            max_width = 98
        width = font.text_length(str(value), fontsize=size)
        if width > max_width:
            size = max(7.0, size * max_width / width)
        page.insert_text(origin, str(value), fontname=font_name,
                         fontfile=str(font_file) if font_file.is_file() else None,
                         fontsize=size, color=(0, 0, 0), overlay=True)
    return doc.tobytes(garbage=4, deflate=True)

class Handler(BaseHTTPRequestHandler):
    def log_message(self, fmt, *args): print("%s - %s"%(self.address_string(),fmt%args))
    def respond(self, code, body, content_type="application/json; charset=utf-8", headers=None):
        self.send_response(code); self.send_header("Content-Type",content_type); self.send_header("Cache-Control","no-store")
        for k,v in (headers or {}).items(): self.send_header(k,v)
        self.end_headers(); self.wfile.write(body if isinstance(body,bytes) else body.encode())
    def do_GET(self):
        path=urlparse(self.path).path
        if path in ("/api/meta", "/api/diagnostics", "/api/options"):
            refresh_sources_if_changed()
        if path == "/api/gearbox/rh":
            try:
                public_catalog = {key: value for key, value in rh_gearbox_catalog().items() if key != "arrangedData"}
                return self.respond(200, json.dumps(public_catalog))
            except Exception as exc:
                return self.respond(500, json.dumps({"error": str(exc)}))
        if path=="/api/meta": return self.respond(200,json.dumps(available()))
        if path=="/api/diagnostics": return self.respond(200,json.dumps(diagnostic_report()))
        if path=="/api/options":
            import urllib.parse
            return self.respond(200,json.dumps(select_options(dict(urllib.parse.parse_qsl(urlparse(self.path).query)))))
        if path=="/" or path=="/index.html": path="/index.html"
        if path.startswith("/assets/"): target=ROOT/path.lstrip("/")
        else: target=STATIC/path.lstrip("/")
        if not target.resolve().is_relative_to(ROOT.resolve()) or not target.is_file(): return self.respond(404,"Not found","text/plain")
        ctype=mimetypes.guess_type(target.name)[0] or "application/octet-stream"
        return self.respond(200,target.read_bytes(),ctype)
    def do_POST(self):
        request_path = urlparse(self.path).path
        if request_path not in ("/api/datasheet", "/api/datasheet/rh"):
            return self.respond(404,"Not found","text/plain")
        try:
            refresh_sources_if_changed()
            data=json.loads(self.rfile.read(int(self.headers.get("Content-Length",0))))
            required=("family","power","noOfPoles","efficiency","insulationClass","protection","mounting","coolingMethod")
            missing=[key for key in required if not data.get(key)]
            if missing: raise ValueError("Complete all motor configuration fields before generating the datasheet.")
            options=select_options(data); rec=options.get("record")
            if options.get("brakeTypes") and not data.get("brakeType"):
                raise ValueError("Select a brake configuration available in the source workbook.")
            if options.get("conflict"): raise ValueError("Conflicting workbook values found for this motor/power/class. Resolve the source data before generating a datasheet.")
            if options.get("recordCount")!=1 or not rec: raise ValueError("Selected combination is missing or ambiguous in the supplied Excel data.")
            if request_path == "/api/datasheet/rh" or data.get("series") == "rh":
                # Generate the RH-specific supplied layout. The renderer also
                # validates the selected values against RH_Series.xlsx.
                pdf = generate_rh_pdf(rec, data)
                safe_size = re.sub(r"[^A-Za-z0-9.-]", "", str(data.get("gearboxSize", "RH")))
                filename = f"RH_Datasheet_{safe_size}_{rec['power']}kW.pdf".replace(" ", "")
            else:
                pdf=generate_pdf(rec)
                filename=f"Motor_Datasheet_{rec['family']}_{rec['power']}kW_{rec['efficiency']}.pdf".replace(" ","")
            return self.respond(200,pdf,"application/pdf",{"Content-Disposition":f'attachment; filename="{filename}"'})
        except Exception as exc: return self.respond(400,json.dumps({"error":str(exc)}))

if __name__=="__main__":
    host="127.0.0.1"; port=int(sys.argv[1]) if len(sys.argv)>1 else 8765
    print(f"MGM Varvel selector available at http://{host}:{port}")
    if SOURCE_ERRORS: print("Source warnings:", *SOURCE_ERRORS, sep="\n- ")
    server=ThreadingHTTPServer((host,port),Handler)
    if getattr(sys,"frozen",False):
        threading.Timer(0.8,lambda:webbrowser.open(f"http://{host}:{port}",new=2)).start()
    server.serve_forever()
