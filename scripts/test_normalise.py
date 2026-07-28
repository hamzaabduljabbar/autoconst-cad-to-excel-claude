"""Block-name normalisation cases, all taken from real exported drawings.

Every string below was observed in an actual file in test-files/real/. If a
case here regresses, quantities silently split across duplicate takeoff lines,
which is the failure mode that makes the whole tool untrustworthy.

    py test_normalise.py
"""

from cad_extract import (
    schedule_takeoff,
    HIGH,
    LOW,
    ANNOTATION,
    ELEMENT,
    UNKNOWN,
    classify_layer,
    normalise_block_name as N,
    spec_from_name,
)

CASES = [
    # Revit: family name + element id + source view. These three are the same
    # 12x18 column and must land on one takeoff line.
    ("Concrete-Rectangular-Column - 12 x 18-891361-FLOOR PLAN - 1ST FLOOR",
     "Concrete-Rectangular-Column - 12 x 18"),
    ("Concrete-Rectangular-Column - 12 x 18-V1-FLOOR PLAN - 1ST FLOOR",
     "Concrete-Rectangular-Column - 12 x 18"),
    ("Concrete-Rectangular-Column - 12 x 18-V2-FLOOR PLAN - 1ST FLOOR",
     "Concrete-Rectangular-Column - 12 x 18"),
    # Same family exported from a different view still groups together.
    ("Section - Section Head - Filled-22785-FLOOR PLAN - 5TH FLOOR",
     "Section - Section Head - Filled"),
    ("Parking_Stall_Multiple - 9x18 - STANDARD-948767-FLOOR PLAN - 1ST FLOOR",
     "Parking_Stall_Multiple - 9x18 - STANDARD"),
    # AutoCAD xref bind mangling.
    ("E-YNCX-102-EN$0$AN", "AN"),
    ("SITE$3$GRID-HEAD", "GRID-HEAD"),
    # Already-clean names must survive untouched.
    ("WINDOW_TAG", "WINDOW_TAG"),
    ("SECTION_ARROW", "SECTION_ARROW"),
    ("ELEC0302", "ELEC0302"),
    ("COIL_1", "COIL_1"),
    # A size that ends in digits is not an instance id - only 4+ digit runs are.
    ("Door - 900", "Door - 900"),
    # Stripping must never yield an empty label.
    ("V1", "V1"),
]


# Layer -> (category, unit, kind). Every layer below was observed in a real
# file in test-files/real/. The kind column is the one that matters: calling
# annotation an element puts grid heads and section arrows in a priced sheet.
LAYER_CASES = [
    ("A-DOOR", "Doors", "EA", ELEMENT),
    ("A-GLAZ", "Windows / Glazing", "EA", ELEMENT),
    ("A-WALL-FULL", "Walls", "LM", ELEMENT),
    ("A-WALL-PRTN", "Walls", "LM", ELEMENT),
    ("S-COLS", "Columns", "EA", ELEMENT),
    ("S-STRS", "Stairs", "EA", ELEMENT),
    ("A-MEP-PLMB", "Plumbing", "EA", ELEMENT),
    ("A-FLOR", "Floor", "m2", ELEMENT),
    ("A-FURN", "Furniture", "EA", ELEMENT),
    # Annotation must never be classed as an element.
    ("A-ANNO-TEXT", "Annotation", "EA", ANNOTATION),
    ("A-ANNO-DIMS", "Annotation", "EA", ANNOTATION),
    ("G-ANNO-SYMB", "Annotation", "EA", ANNOTATION),
    ("A-ANNO-SECT", "Annotation", "EA", ANNOTATION),
    ("A-TTLB", "Annotation", "EA", ANNOTATION),
    # S-GRID-IDEN sits under a real discipline but is still furniture.
    ("S-GRID-IDEN", "Annotation", "EA", ANNOTATION),
    ("A-GRID", "Annotation", "EA", ANNOTATION),
    ("A-WALL-PATT", "Annotation", "EA", ANNOTATION),
    # Spanish layers (from the airport and stadium drawings).
    ("A-puertas", "Doors", "EA", ELEMENT),
    ("A-sanitarios", "Fixtures", "EA", ELEMENT),
    ("A-mobiliario", "Furniture", "EA", ELEMENT),
    ("A-mobiliario-equipos", "Furniture", "EA", ELEMENT),
    ("A-muros", "Walls", "LM", ELEMENT),
    ("A-columnas", "Columns", "EA", ELEMENT),
    ("A-cotas", "Annotation", "EA", ANNOTATION),
    ("A-niveles", "Annotation", "EA", ANNOTATION),
    # Italian layers (from the emergency-hospital drawing).
    ("ARREDI", "Furniture", "EA", ELEMENT),
    ("A-porte", "Doors", "EA", ELEMENT),
    # Junk and non-standard layers must degrade quietly, not crash.
    ("0", "", "EA", UNKNOWN),
    ("hatch", "", "EA", UNKNOWN),
    ("-ME-E-Sch DB", "", "EA", UNKNOWN),
    ("", "", "EA", UNKNOWN),
]

SPEC_CASES = [
    ("Concrete-Rectangular-Column - 12 x 18", "12 x 18"),
    ("Parking_Stall_Multiple - 9x18 - STANDARD", "9 x 18"),
    ("Single-Flush - 36_ x 84_", "36 x 84"),
    ("WINDOW_TAG", ""),
    ("COIL_1", ""),
]


def check_schedule():
    """Schedule matching: block match = HIGH, text-tag fallback = LOW, and a
    mark absent from the plan is reported, not silently dropped."""
    blocks = [
        {"block": "DOOR1", "count": 3},
        {"block": "DOOR1", "count": 1},   # 4 door blocks total
        {"block": "WINDOW_TAG", "count": 2},
    ]
    texts = [{"text": "D1"}, {"text": "D1"}, {"text": "W9"}]  # exploded tags
    schedule = [
        {"mark": "DOOR1", "description": "Timber door", "unit": "EA"},
        {"mark": "D1", "description": "Sliding door", "unit": "EA"},
        {"mark": "ZZ9", "description": "Nonexistent", "unit": "EA"},
    ]
    out = {r["mark"]: r for r in schedule_takeoff(blocks, texts, schedule)}
    problems = []
    if not (out["DOOR1"]["qty"] == 4 and out["DOOR1"]["method"] == "block"
            and out["DOOR1"]["confidence"] == HIGH):
        problems.append(f"DOOR1 block match wrong: {out['DOOR1']}")
    if not (out["D1"]["qty"] == 2 and out["D1"]["method"] == "text tag"
            and out["D1"]["confidence"] == LOW):
        problems.append(f"D1 text-tag match wrong: {out['D1']}")
    if not (out["ZZ9"]["qty"] == 0 and out["ZZ9"]["method"] == "not found"):
        problems.append(f"ZZ9 should be not found: {out['ZZ9']}")
    return problems


def main():
    failed = 0
    for p in check_schedule():
        failed += 1
        print(f"FAIL schedule: {p}")
    for raw, expected in CASES:
        got = N(raw)
        if got != expected:
            failed += 1
            print(f"FAIL name {raw!r}\n  expected {expected!r}\n  got      {got!r}")

    for layer, category, unit, kind in LAYER_CASES:
        _, got_cat, got_unit, got_kind = classify_layer(layer)
        if (got_cat, got_unit, got_kind) != (category, unit, kind):
            failed += 1
            print(f"FAIL layer {layer!r}\n  expected {(category, unit, kind)}\n"
                  f"  got      {(got_cat, got_unit, got_kind)}")

    for raw, expected in SPEC_CASES:
        got = spec_from_name(raw)
        if got != expected:
            failed += 1
            print(f"FAIL spec {raw!r}\n  expected {expected!r}\n  got      {got!r}")

    total = len(CASES) + len(LAYER_CASES) + len(SPEC_CASES)
    if failed:
        raise SystemExit(f"{failed}/{total} failed")
    print(f"{total}/{total} passed")


if __name__ == "__main__":
    main()
