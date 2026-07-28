"""
CAD -> Excel extractor.

DWG / DGN are closed binary formats. Nothing parses them directly and reliably.
The route that always works is: convert to DXF (open, documented), then read the
DXF. This script does both halves.

    py cad_extract.py plan.dwg --out outputs/plan.xlsx

What it pulls out of the drawing:
  INSERT entities   -> block name, count, insertion point, layer  (the "objects")
  ATTRIB tags       -> the data the drafter attached to each block (mark, size, type)
  DIMENSION         -> the measurements the designer actually wrote
  TEXT / MTEXT      -> callouts and annotations
  LAYER table       -> trade / category split

Every row carries a confidence flag. See CONFIDENCE below.
"""

import argparse
import os
import re
import shutil
import subprocess
import sys
import tempfile
from collections import Counter, defaultdict

import ezdxf
from ezdxf.document import Drawing
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------- confidence
#
# HIGH   the value was written in the file as data - a block attribute, a
#        dimension the designer placed, a block name. Nobody inferred it.
# LOW    the value was inferred - geometry we measured ourselves, or text we
#        associated with a block by proximity. Estimator must verify.
#
HIGH = "HIGH"
LOW = "LOW"

ODA_SEARCH = [
    r"C:\Program Files\ODA\ODAFileConverter\ODAFileConverter.exe",
    r"C:\Program Files\ODA\ODAFileConverter 25.12.0\ODAFileConverter.exe",
    r"C:\Program Files (x86)\ODA\ODAFileConverter\ODAFileConverter.exe",
]


# ------------------------------------------------------------------ convert
def find_oda():
    """Locate the ODA File Converter, the free DWG/DGN -> DXF bridge."""
    hit = shutil.which("ODAFileConverter")
    if hit:
        return hit
    for path in ODA_SEARCH:
        if os.path.isfile(path):
            return path
    # Version numbers move around; sweep the install root once.
    root = r"C:\Program Files\ODA"
    if os.path.isdir(root):
        for entry in os.listdir(root):
            candidate = os.path.join(root, entry, "ODAFileConverter.exe")
            if os.path.isfile(candidate):
                return candidate
    return None


def to_dxf(source, workdir):
    """Return a path to a DXF. Converts DWG/DGN first if that's what we were given."""
    ext = os.path.splitext(source)[1].lower()
    if ext == ".dxf":
        return source
    if ext not in (".dwg", ".dgn"):
        sys.exit(f"Unsupported input '{ext}'. Give me a .dwg, .dgn or .dxf.")

    oda = find_oda()
    if not oda:
        sys.exit(
            f"{ext.upper()} needs conversion to DXF and ODA File Converter was not found.\n"
            "Install it free from https://www.opendesign.com/guestfiles/oda_file_converter\n"
            "then re-run. (Or export a DXF from your CAD app and pass that instead.)"
        )

    indir = os.path.join(workdir, "in")
    outdir = os.path.join(workdir, "out")
    os.makedirs(indir, exist_ok=True)
    os.makedirs(outdir, exist_ok=True)
    shutil.copy2(source, indir)

    # args: inDir outDir outVer outType recurse audit [filter]
    subprocess.run(
        [oda, indir, outdir, "ACAD2018", "DXF", "0", "1", f"*{ext}"],
        check=False,
        capture_output=True,
    )

    produced = [f for f in os.listdir(outdir) if f.lower().endswith(".dxf")]
    if not produced:
        # ODA writes the real reason to a sibling <name>.dxf.err file. Surface
        # it verbatim instead of guessing - the actual cause is usually far
        # more specific (e.g. an old DGN V7 file ODA cannot read).
        errs = [f for f in os.listdir(outdir) if f.lower().endswith(".err")]
        detail = ""
        for e in errs:
            with open(os.path.join(outdir, e), errors="replace") as fh:
                detail += fh.read().strip() + "\n"
        hint = ""
        if ext == ".dgn" and (
            "group code" in detail.lower() or "drawing header" in detail.lower()
        ):
            # The free ODA File Converter lists DGN in its GUI but many builds
            # (incl. QT6 27.1) ship without the DGN reader module, so it tries
            # to parse the DGN as a DWG and fails on the header. Confirmed by
            # the absence of any TG_/Teigha module in the install folder.
            hint = (
                "\nThis ODA File Converter build cannot read DGN - it has no DGN "
                "reader module, so it fails on the header. DGN is not supported "
                "by this route. Open the file in MicroStation (or Bentley View, "
                "free) and export it as DWG or DXF, then run that instead."
            )
        sys.exit(
            "ODA ran but produced no DXF.\n"
            + (f"ODA reported:\n{detail}" if detail else
               "No error detail was written - the file may be corrupt or "
               "password protected.")
            + hint
        )
    return os.path.join(outdir, produced[0])


# ------------------------------------------------------------------ extract
# Revit, Civil3D and friends do not export a clean block name. They export the
# family name with a per-instance id and the source view glued on the end:
#   "Concrete-Rectangular-Column - 12 x 18-891361-FLOOR PLAN - 1ST FLOOR"
#   "Concrete-Rectangular-Column - 12 x 18-V1-FLOOR PLAN - 1ST FLOOR"
# Grouping on that raw string gives 30 lines of qty 1 instead of one line of
# qty 30, which defeats the entire point of a takeoff. Strip the noise so
# identical elements collapse together; the raw name is kept on every BLOCKS
# row so any line can still be traced back to the file.
VIEW_SUFFIX = re.compile(
    r"-(FLOOR PLAN|CEILING PLAN|ROOF PLAN|SITE PLAN|ELEVATION|SECTION|DETAIL|VIEW)\b.*$",
    re.IGNORECASE,
)
# Trailing instance discriminators: "-891361" (Revit's element id) or "-V1".
INSTANCE_SUFFIX = re.compile(r"-(?:V\d+|\d{4,})$", re.IGNORECASE)


# Binding an xref renames its blocks to "DRAWINGNAME$0$REALNAME". The counter
# increments on every re-bind, so the same block can appear as $0$, $1$, $2$.
# Only the tail is the actual block.
XREF_BIND = re.compile(r"^.*\$\d+\$")


def normalise_block_name(name):
    """Collapse per-instance export noise so identical elements group as one."""
    cleaned = XREF_BIND.sub("", name)
    cleaned = VIEW_SUFFIX.sub("", cleaned)
    # Ids can stack: "...-12 x 18-891361-V1" once the view is gone.
    while True:
        stripped = INSTANCE_SUFFIX.sub("", cleaned)
        if stripped == cleaned:
            break
        cleaned = stripped
    cleaned = cleaned.strip(" -")
    # Never return an empty label - if stripping ate the whole name, keep the
    # original rather than emitting a blank takeoff line.
    return cleaned or name.strip()


def extract_blocks(msp):
    """One row per block instance, with its attributes flattened out."""
    rows = []
    attr_keys = set()
    for ins in msp.query("INSERT"):
        attrs = {}
        for att in ins.attribs:
            tag = (att.dxf.tag or "").strip()
            if tag:
                attrs[tag] = (att.dxf.text or "").strip()
                attr_keys.add(tag)
        pt = ins.dxf.insert
        rows.append(
            {
                "block": normalise_block_name(ins.dxf.name),
                "block_raw": ins.dxf.name,
                "layer": ins.dxf.layer,
                "x": round(pt.x, 3),
                "y": round(pt.y, 3),
                "rotation": round(ins.dxf.rotation, 2),
                # An INSERT can be an array; each cell is a real instance.
                "count": max(1, int(ins.dxf.row_count) * int(ins.dxf.column_count)),
                "attrs": attrs,
                # Named block + its own attributes = data the drafter authored.
                "confidence": HIGH if attrs else LOW,
                "note": "" if attrs else "Block carries no attributes - identified by block name only",
            }
        )
    return rows, sorted(attr_keys)


def extract_dimensions(msp):
    """Dimensions the designer placed. The measurement is authored data."""
    rows = []
    for dim in msp.query("DIMENSION"):
        measurement = dim.get_measurement()
        # Angular dims return a float too, but the override text wins if present.
        override = (dim.dxf.get("text", "") or "").strip()
        shown = override if override not in ("", "<>") else ""
        rows.append(
            {
                "layer": dim.dxf.layer,
                "type": dim.dimtype,
                "measurement": round(measurement, 3) if isinstance(measurement, float) else measurement,
                "text_override": shown,
                "confidence": HIGH,
                "note": "Override text differs from measured value" if shown else "",
            }
        )
    return rows


def extract_text(msp):
    rows = []
    for e in msp.query("TEXT MTEXT"):
        content = e.plain_text().strip() if e.dxftype() == "MTEXT" else (e.dxf.text or "").strip()
        if not content:
            continue
        pt = e.dxf.insert
        rows.append(
            {
                "layer": e.dxf.layer,
                "text": content,
                "x": round(pt.x, 3),
                "y": round(pt.y, 3),
                "confidence": HIGH,
            }
        )
    return rows


# ------------------------------------------------------- layer classification
# Block attributes turned out to be a dead end on real files: across 429 block
# instances in the test corpus exactly one carried attribute data, and that one
# was a synthetic sample. Layer names are the signal that is actually always
# there - every entity in every DXF has one, including drawings with no blocks.
#
# Professional AEC drawings follow the AIA / ISO 13567 layer convention:
#
#     A - GLAZ - SILL
#     ^    ^      ^
#     |    |      `- minor code (optional, ignored here)
#     |    `-------- major code: what the thing is
#     `------------- discipline: A=arch S=struct M=mech E=elec P=plumb
#                                C=civil G=general L=landscape Q=equipment
#
# Two things fall out of this that we cannot get any other way:
#   1. what an element IS, without needing attributes, and
#   2. whether it is a real building element or just annotation.
# (2) matters most. Grid heads and section arrows are drafting furniture, not
# things you buy - counting them as takeoff lines is how a sheet loses trust.

DISCIPLINE = {
    "A": "Architectural", "S": "Structural", "M": "Mechanical",
    "E": "Electrical", "P": "Plumbing", "F": "Fire Protection",
    "C": "Civil", "L": "Landscape", "G": "General", "Q": "Equipment",
    "I": "Interiors", "T": "Telecom",
}

# Major code -> (element category, unit). Unit is the estimator's default:
# things you count are EA, things you run are LM, things you cover are m2.
MAJOR_CODE = {
    "DOOR": ("Doors", "EA"),
    "GLAZ": ("Windows / Glazing", "EA"),
    "WALL": ("Walls", "LM"),
    "PRTN": ("Partitions", "LM"),
    "COLS": ("Columns", "EA"),
    "BEAM": ("Beams", "LM"),
    "SLAB": ("Slabs", "m2"),
    "FLOR": ("Floor", "m2"),
    "ROOF": ("Roof", "m2"),
    "STRS": ("Stairs", "EA"),
    "FURN": ("Furniture", "EA"),
    "EQPM": ("Equipment", "EA"),
    "FIXT": ("Fixtures", "EA"),
    "PLMB": ("Plumbing", "EA"),
    "HVAC": ("HVAC", "EA"),
    "DUCT": ("Ductwork", "LM"),
    "PIPE": ("Pipework", "LM"),
    "LITE": ("Lighting", "EA"),
    "POWR": ("Power", "EA"),
    "CLNG": ("Ceilings", "m2"),
    "AREA": ("Areas", "m2"),
    "SITE": ("Site", "m2"),
    "PARK": ("Parking", "EA"),

    # Spanish and Italian codes. Real drawings from Spanish- and Italian-
    # speaking offices spell the layer out in full ('A-puertas', 'A-sanitarios',
    # 'ARREDI') rather than using the 4-letter AIA code, so the discipline
    # letter matched but the category was lost. Singular and plural both appear.
    # -- Spanish --
    "PUERTA": ("Doors", "EA"), "PUERTAS": ("Doors", "EA"),
    "VENTANA": ("Windows / Glazing", "EA"), "VENTANAS": ("Windows / Glazing", "EA"),
    "MURO": ("Walls", "LM"), "MUROS": ("Walls", "LM"),
    "TABIQUE": ("Partitions", "LM"), "TABIQUES": ("Partitions", "LM"),
    "COLUMNA": ("Columns", "EA"), "COLUMNAS": ("Columns", "EA"),
    "VIGA": ("Beams", "LM"), "VIGAS": ("Beams", "LM"),
    "LOSA": ("Slabs", "m2"), "LOSAS": ("Slabs", "m2"),
    "PISO": ("Floor", "m2"), "PISOS": ("Floor", "m2"),
    "TECHO": ("Roof", "m2"), "TECHOS": ("Roof", "m2"), "CUBIERTA": ("Roof", "m2"),
    "ESCALERA": ("Stairs", "EA"), "ESCALERAS": ("Stairs", "EA"),
    "MOBILIARIO": ("Furniture", "EA"), "MUEBLE": ("Furniture", "EA"),
    "MUEBLES": ("Furniture", "EA"),
    "EQUIPO": ("Equipment", "EA"), "EQUIPOS": ("Equipment", "EA"),
    "SANITARIO": ("Fixtures", "EA"), "SANITARIOS": ("Fixtures", "EA"),
    "APARATO": ("Fixtures", "EA"), "APARATOS": ("Fixtures", "EA"),
    "ILUMINACION": ("Lighting", "EA"), "LUMINARIA": ("Lighting", "EA"),
    "ESTACIONAMIENTO": ("Parking", "EA"),
    # Spanish AIA-style 4-letter abbreviations (from the airport drawing).
    "PRTA": ("Doors", "EA"), "VNTS": ("Windows / Glazing", "EA"),
    "VNTN": ("Windows / Glazing", "EA"), "MBLS": ("Furniture", "EA"),
    "CLMN": ("Columns", "EA"), "SNTR": ("Fixtures", "EA"),
    "EQPO": ("Equipment", "EA"),
    # -- Italian --
    "PORTA": ("Doors", "EA"), "PORTE": ("Doors", "EA"),
    "FINESTRA": ("Windows / Glazing", "EA"), "FINESTRE": ("Windows / Glazing", "EA"),
    "MURI": ("Walls", "LM"), "PARETE": ("Walls", "LM"), "PARETI": ("Walls", "LM"),
    "PILASTRO": ("Columns", "EA"), "PILASTRI": ("Columns", "EA"),
    "TRAVE": ("Beams", "LM"), "TRAVI": ("Beams", "LM"),
    "SOLAIO": ("Slabs", "m2"),
    "SCALA": ("Stairs", "EA"), "SCALE": ("Stairs", "EA"),
    "ARREDO": ("Furniture", "EA"), "ARREDI": ("Furniture", "EA"),
    "IMPIANTO": ("Equipment", "EA"), "IMPIANTI": ("Equipment", "EA"),
}

# Major codes that are drawing furniture, never a purchasable element.
ANNOTATION_CODES = {
    "ANNO", "SYMB", "TEXT", "DIMS", "NOTE", "IDEN", "TTLB", "GRID",
    "SECT", "ELEV", "DETL", "KEYN", "REVS", "PATT", "HATC", "LEGN",
    # Spanish / Italian annotation words seen in real files.
    "COTA", "COTAS", "NOTA", "NOTAS", "SIMBOLO", "SIMBOLOS", "TEXTO",
    "TEXTOS", "EJE", "EJES", "NIVEL", "NIVELES", "CORTE", "CORTES",
    "LEYENDA", "TITULO", "SIMBOLI", "QUOTE", "TESTO", "TESTI", "LEGENDA",
    "SIMB", "ACHU", "DBJO",
}

ELEMENT = "element"
ANNOTATION = "annotation"
UNKNOWN = "unknown"


def classify_layer(layer):
    """Layer name -> (discipline, category, unit, kind).

    Returns kind=ELEMENT for real building elements, ANNOTATION for drafting
    furniture, UNKNOWN when the layer does not follow the standard.
    """
    raw = (layer or "").strip()
    # Split on the usual separators; AIA uses '-', some offices use '_'.
    parts = [p for p in re.split(r"[-_\s]+", raw.upper()) if p]
    if not parts:
        return ("", "", "EA", UNKNOWN)

    disc = DISCIPLINE.get(parts[0]) if len(parts[0]) == 1 else None
    codes = parts[1:] if disc else parts

    # Annotation wins wherever it appears: "A-ANNO-DIMS" and "S-GRID-IDEN" are
    # both furniture even though S-GRID sits under a real discipline.
    if any(c in ANNOTATION_CODES for c in codes):
        return (disc or "", "Annotation", "EA", ANNOTATION)

    for c in codes:
        if c in MAJOR_CODE:
            category, unit = MAJOR_CODE[c]
            return (disc or "", category, unit, ELEMENT)

    # Recognised discipline but unrecognised major code - still worth knowing.
    if disc:
        return (disc, "", "EA", UNKNOWN)
    return ("", "", "EA", UNKNOWN)


# Sizes embedded in Revit-style block names: "... - 12 x 18", "900x2100".
# Inch marks survive export as " or, once the file has been through a system
# that strips quotes, as a trailing underscore: 'Single-Flush - 36_ x 84_'.
SIZE_IN_NAME = re.compile(
    r"""(?<![\w.])(\d+(?:\.\d+)?)["_]?\s*[xX]\s*(\d+(?:\.\d+)?)["_]?""")


def spec_from_name(name):
    """Pull a size out of a block name. Revit packs real data in there."""
    m = SIZE_IN_NAME.search(name)
    return f"{m.group(1)} x {m.group(2)}" if m else ""


def _clean_label(text):
    """Flatten a text label to one line for use as a description.

    Commas are normalised to spaces so 'MCCB,36KA' and 'MCCB 36KA' - the same
    breaker written two ways - collapse onto one takeoff line.
    """
    return re.sub(r"\s+", " ", text.replace(",", " ")).strip()


def associate_nearest_text(block_rows, text_rows):
    """Bind each block to the text label sitting closest to it.

    MEP symbols carry no spec in their name - 'ELEC0302' appears 154 times and
    the actual rating (63A MCCB, 10A MCB, ...) lives in the text placed beside
    each one. This recovers it.

    The test is scale-free on purpose: a label is accepted only when it is
    nearer to the block than the nearest OTHER block is. No absolute distance
    threshold, so it behaves the same whether the drawing is drawn in
    millimetres, metres or inches. When a symbol is not clearly closer to any
    one label than to its neighbours, we bind nothing rather than guess.
    """
    for b in block_rows:
        b.setdefault("near_text", "")
    labels = [(t["x"], t["y"], _clean_label(t["text"])) for t in text_rows
              if t["text"].strip()]
    if not labels or len(block_rows) < 1:
        return
    # A KD-tree turns the two nearest-neighbour searches from O(n^2) - which is
    # ~50s on a 4500-block drawing - into O(n log n). The answer is identical:
    # nearest is still nearest. Fall back to the plain loop if SciPy is absent.
    try:
        import numpy as np
        from scipy.spatial import cKDTree
    except ImportError:
        _associate_bruteforce(block_rows, labels)
        return

    bpts = np.array([(b["x"], b["y"]) for b in block_rows], dtype=float)
    tpts = np.array([(x, y) for x, y, _ in labels], dtype=float)
    # Nearest text label to each block.
    tdist, tidx = cKDTree(tpts).query(bpts, k=1)
    # Nearest OTHER block: k=2 because the first hit is the block itself (d=0).
    if len(block_rows) >= 2:
        bdist, _ = cKDTree(bpts).query(bpts, k=2)
        near_block = bdist[:, 1]
    else:
        near_block = np.full(len(block_rows), np.inf)
    for i, b in enumerate(block_rows):
        if tdist[i] <= near_block[i]:
            b["near_text"] = labels[tidx[i]][2]


def _associate_bruteforce(block_rows, labels):
    """O(n^2) fallback for associate_nearest_text when SciPy is unavailable."""
    pts = [(b["x"], b["y"]) for b in block_rows]
    for i, b in enumerate(block_rows):
        bx, by = pts[i]
        best_t, lbl = None, ""
        for tx, ty, txt in labels:
            d = (tx - bx) ** 2 + (ty - by) ** 2
            if best_t is None or d < best_t:
                best_t, lbl = d, txt
        best_b = None
        for j, (ox, oy) in enumerate(pts):
            if j == i:
                continue
            d = (ox - bx) ** 2 + (oy - by) ** 2
            if best_b is None or d < best_b:
                best_b = d
        if best_b is None or best_t <= best_b:
            b["near_text"] = lbl


def resolve_spec(row, kind):
    """Best available spec for one block instance, and how much to trust it.

    Priority: block attributes > size in block name > nearest text label.
    Returns (spec, source, confidence). Annotation never earns a spec.
    """
    attrs = sorted(f"{k}={v}" for k, v in row["attrs"].items() if v)
    if attrs:
        spec = "; ".join(attrs[:6]) + (" ..." if len(attrs) > 6 else "")
        return spec, "block attributes", HIGH
    size = spec_from_name(row["block"])
    if size:
        return size, "block name", HIGH
    near = row.get("near_text", "")
    if near and kind != ANNOTATION:
        return near, "nearest text", LOW
    return "", "", LOW


def summarise(block_rows):
    """Resolve each instance to a spec, then group identical specs into lines.

    Grouping by the resolved spec (not just the block name) is what lets a
    generic MEP symbol split into real line items: 'ELEC0302 near 63A MCCB'
    and 'ELEC0302 near 10A MCB' become separate priced rows, while a column
    whose spec is a constant '12 x 18' stays a single line.
    """
    groups = {}
    for r in block_rows:
        disc, category, unit, kind = classify_layer(r["layer"])
        spec, source, conf = resolve_spec(r, kind)
        key = (r["block"], r["layer"], spec)
        g = groups.get(key)
        if g is None:
            if kind == ANNOTATION:
                conf = LOW
                note = "Annotation layer - drafting symbol, not a building element. Exclude from pricing."
            elif source == "block name":
                note = "Size read from block name - confirm units against the drawing"
            elif source == "nearest text":
                note = "Description taken from the nearest text label - verify it belongs to this element"
            elif kind == UNKNOWN and not spec:
                note = "Layer not in a recognised standard and no spec data - verify manually"
            else:
                note = "" if spec else "No spec data - verify this is a real element, not a symbol/legend entry"
            g = groups[key] = {
                "element": r["block"], "layer": r["layer"], "discipline": disc,
                "category": category, "kind": kind, "unit": unit, "qty": 0,
                "spec": spec, "source": source, "confidence": conf, "note": note,
            }
        g["qty"] += r["count"]

    out = list(groups.values())
    # Real elements first, annotation last - the estimator reads top-down.
    order = {ELEMENT: 0, UNKNOWN: 1, ANNOTATION: 2}
    out.sort(key=lambda r: (order[r["kind"]], -r["qty"]))
    return out


# -------------------------------------------------------------------- excel
HEADER_FILL = PatternFill("solid", fgColor="1F3864")
HEADER_FONT = Font(bold=True, color="FFFFFF")
LOW_FILL = PatternFill("solid", fgColor="FFF2CC")


def write_sheet(wb, title, headers, rows):
    ws = wb.create_sheet(title)
    ws.append(headers)
    for cell in ws[1]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(vertical="center")
    conf_col = headers.index("Confidence") + 1 if "Confidence" in headers else None
    for row in rows:
        ws.append(row)
        if conf_col and ws.cell(ws.max_row, conf_col).value == LOW:
            for cell in ws[ws.max_row]:
                cell.fill = LOW_FILL
    widths = [len(h) for h in headers]
    for row in rows:
        for i, val in enumerate(row):
            widths[i] = max(widths[i], min(len(str(val)) if val is not None else 0, 60))
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w + 2
    ws.freeze_panes = "A2"
    return ws


# ------------------------------------------------------------ schedule match
# The counts a plan gives you are accurate, but they can't say WHICH door a
# "322" is - that spec lives in the door/window schedule, which is a separate
# thing. When the estimator supplies the schedule (a small CSV of mark ->
# description), we count each mark on the plan and stamp its real spec on,
# turning LOW "verify type" lines into HIGH, priced-ready ones.
#
# Marks are matched two ways, best first:
#   1. block name equals the mark   (D1 placed as a block) - exact, reliable
#   2. a text label equals the mark (D1 written beside an exploded door)
# Block matching is preferred because a placed block is an unambiguous object;
# text matching is the fallback for drawings exploded into loose geometry, and
# is flagged as such because stray "D1"s (legends, notes) can inflate a count.


def load_schedule(path):
    """Read a schedule CSV -> list of {mark, description, unit}.

    Accepts flexible headers: the mark column may be called mark/tag/type/ref,
    the description column description/desc/spec/detail, the unit column unit.
    """
    import csv
    rows = []
    with open(path, newline="", encoding="utf-8-sig") as fh:
        reader = csv.DictReader(fh)
        cols = {c.lower().strip(): c for c in (reader.fieldnames or [])}

        def pick(*names):
            for n in names:
                if n in cols:
                    return cols[n]
            return None

        mcol = pick("mark", "tag", "type", "ref", "code")
        dcol = pick("description", "desc", "spec", "detail", "size")
        ucol = pick("unit", "uom")
        if not mcol:
            sys.exit("Schedule CSV needs a 'mark' (or tag/type/ref) column.")
        for r in reader:
            mark = (r.get(mcol) or "").strip()
            if not mark:
                continue
            rows.append({
                "mark": mark,
                "description": (r.get(dcol) or "").strip() if dcol else "",
                "unit": (r.get(ucol) or "EA").strip() if ucol else "EA",
            })
    return rows


def schedule_takeoff(block_rows, text_rows, schedule):
    """Count each schedule mark on the plan and attach its spec. HIGH lines."""
    block_names = Counter()
    for b in block_rows:
        block_names[b["block"].strip().upper()] += b["count"]
    text_marks = Counter(t["text"].strip().upper() for t in text_rows)

    out = []
    for item in schedule:
        key = item["mark"].strip().upper()
        if block_names.get(key):
            qty, method = block_names[key], "block"
        elif text_marks.get(key):
            qty, method = text_marks[key], "text tag"
        else:
            qty, method = 0, "not found"
        note = {
            "block": "Counted from placed blocks - reliable.",
            "text tag": "Counted from text tags (drawing has no matching blocks) - "
                        "a stray tag in a legend or note can inflate this; sanity-check.",
            "not found": "This mark is in the schedule but was not found on the plan.",
        }[method]
        out.append({
            "mark": item["mark"], "description": item["description"],
            "unit": item["unit"], "qty": qty, "method": method,
            # Spec is authored (from the schedule); the count carries the caveat.
            "confidence": HIGH if qty and method == "block" else LOW,
            "note": note,
        })
    out.sort(key=lambda r: -r["qty"])
    return out


def build_workbook(doc: Drawing, source_name, out_path, schedule=None):
    msp = doc.modelspace()
    block_rows, attr_keys = extract_blocks(msp)
    dim_rows = extract_dimensions(msp)
    text_rows = extract_text(msp)
    associate_nearest_text(block_rows, text_rows)
    summary = summarise(block_rows)

    wb = Workbook()
    wb.remove(wb.active)

    # TAKEOFF - the sheet an estimator actually prices.
    write_sheet(
        wb,
        "Takeoff",
        ["Item No", "Discipline", "Category", "Element", "Layer", "Description",
         "Spec Source", "Unit", "Quantity", "Rate", "Total", "Confidence", "Notes"],
        [
            [i, r["discipline"], r["category"], r["element"], r["layer"], r["spec"],
             r["source"], r["unit"], r["qty"], None, None, r["confidence"], r["note"]]
            for i, r in enumerate(summary, 1)
        ],
    )
    ws = wb["Takeoff"]
    for row in range(2, ws.max_row + 1):
        # Quantity I * Rate J -> Total K
        ws.cell(row, 11).value = f"=I{row}*J{row}"

    # SCHEDULE TAKEOFF - only when the estimator supplied a schedule. This is
    # the specced, priced-ready view: mark -> real description -> quantity.
    sched_rows = schedule_takeoff(block_rows, text_rows, schedule) if schedule else []
    if sched_rows:
        write_sheet(
            wb,
            "Schedule Takeoff",
            ["Item No", "Mark", "Description (from schedule)", "Unit",
             "Quantity", "Rate", "Total", "Count Method", "Confidence", "Notes"],
            [
                [i, r["mark"], r["description"], r["unit"], r["qty"],
                 None, None, r["method"], r["confidence"], r["note"]]
                for i, r in enumerate(sched_rows, 1)
            ],
        )
        sw = wb["Schedule Takeoff"]
        for row in range(2, sw.max_row + 1):
            sw.cell(row, 7).value = f"=E{row}*F{row}"  # Qty * Rate -> Total
        # Put it right after Takeoff so it reads as the headline priced view.
        wb.move_sheet("Schedule Takeoff", -(len(wb.sheetnames) - 2))

    # BLOCKS - every instance, every attribute. The audit trail.
    write_sheet(
        wb,
        "Blocks",
        ["Block", "Block (as exported)", "Layer", "X", "Y", "Rotation", "Count",
         *attr_keys, "Confidence", "Notes"],
        [
            [r["block"], r["block_raw"], r["layer"], r["x"], r["y"], r["rotation"], r["count"],
             *[r["attrs"].get(k, "") for k in attr_keys], r["confidence"], r["note"]]
            for r in block_rows
        ],
    )

    write_sheet(
        wb,
        "Dimensions",
        ["Layer", "Dim Type", "Measurement", "Text Override", "Confidence", "Notes"],
        [[r["layer"], r["type"], r["measurement"], r["text_override"], r["confidence"], r["note"]] for r in dim_rows],
    )

    write_sheet(
        wb,
        "Text",
        ["Layer", "Text", "X", "Y", "Confidence"],
        [[r["layer"], r["text"], r["x"], r["y"], r["confidence"]] for r in text_rows],
    )

    layer_counts = Counter(r["layer"] for r in block_rows)
    write_sheet(
        wb,
        "Layers",
        ["Layer", "Blocks on layer", "Frozen", "Off"],
        [
            [lyr.dxf.name, layer_counts.get(lyr.dxf.name, 0), bool(lyr.is_frozen()), not bool(lyr.is_on())]
            for lyr in doc.layers
        ],
    )

    ws = wb.create_sheet("Run Info", 0)
    units = doc.header.get("$INSUNITS", 0)
    for row in [
        ["Source file", source_name],
        ["DXF version", doc.dxfversion],
        ["Drawing units ($INSUNITS)", units],
        ["Block instances", sum(r["count"] for r in block_rows)],
        ["Distinct block types", len({r["block"] for r in block_rows})],
        ["Dimensions", len(dim_rows)],
        ["Text objects", len(text_rows)],
        [],
        ["HIGH", "Value authored in the file (block attribute, placed dimension, block name)."],
        ["LOW", "Inferred - verify manually before pricing. Highlighted yellow."],
        [],
        ["Rate and Total", "Left blank / formula only. The estimator fills rates in."],
    ]:
        ws.append(row)
    ws.column_dimensions["A"].width = 28
    ws.column_dimensions["B"].width = 80
    for r in range(1, 8):
        ws.cell(r, 1).font = Font(bold=True)

    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    wb.save(out_path)
    return summary, block_rows, dim_rows, text_rows


# --------------------------------------------------------------------- main
def main():
    ap = argparse.ArgumentParser(description="Extract block data, dimensions and tags from CAD into Excel.")
    ap.add_argument("source", help="Path to a .dwg, .dgn or .dxf file")
    ap.add_argument("--out", help="Output .xlsx path (default: outputs/<name>.xlsx)")
    ap.add_argument("--keep-dxf", help="Also save the converted DXF here")
    ap.add_argument("--schedule", help="Optional door/window/element schedule CSV "
                    "(columns: mark, description, unit). Produces a specced, "
                    "priced-ready 'Schedule Takeoff' sheet.")
    args = ap.parse_args()

    if not os.path.isfile(args.source):
        sys.exit(f"File not found: {args.source}")

    stem = os.path.splitext(os.path.basename(args.source))[0]
    out_path = args.out or os.path.join("outputs", f"{stem}-cad-extract.xlsx")

    with tempfile.TemporaryDirectory() as workdir:
        dxf_path = to_dxf(args.source, workdir)
        if args.keep_dxf and dxf_path != args.source:
            shutil.copy2(dxf_path, args.keep_dxf)
        try:
            doc = ezdxf.readfile(dxf_path)
        except ezdxf.DXFStructureError as exc:
            sys.exit(f"DXF is malformed: {exc}")
        schedule = load_schedule(args.schedule) if args.schedule else None
        summary, blocks, dims, texts = build_workbook(
            doc, os.path.basename(args.source), out_path, schedule=schedule)

    print(f"Wrote {out_path}")
    print(f"  {sum(r['qty'] for r in summary)} block instances across {len(summary)} takeoff lines")
    print(f"  {len(dims)} dimensions, {len(texts)} text objects")
    if schedule:
        st = schedule_takeoff(blocks, texts, schedule)
        found = [r for r in st if r["qty"]]
        print(f"  SCHEDULE: matched {len(found)}/{len(st)} marks -> "
              f"{sum(r['qty'] for r in found)} specced items:")
        for r in st:
            tail = f"({r['method']})" if r["qty"] else "(NOT FOUND on plan)"
            print(f"    - {r['mark']}: {r['qty']:>4}  {r['description'][:34]:34} {tail}")
    if not summary:
        # An empty takeoff is a real answer, not a failure - say so plainly so
        # nobody assumes the tool broke.
        print(
            "  NOTE: this drawing contains no block references. It is drawn as "
            "loose geometry (lines, arcs, polylines), so there is nothing to "
            "count by block. Quantities must come from the dimensions and text "
            "sheets, or from a measured takeoff."
        )
    low = [r for r in summary if r["confidence"] == LOW]
    if low:
        print(f"  {len(low)} takeoff lines are LOW confidence (no attribute data) - verify these:")
        for r in low[:10]:
            print(f"    - {r['element']} on {r['layer']}: {r['qty']}")


if __name__ == "__main__":
    main()
