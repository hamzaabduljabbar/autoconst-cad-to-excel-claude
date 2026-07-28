---
name: cad-data-extract
description: Turn a CAD file (DWG or DXF) into a structured Excel takeoff - block counts grouped into line items, dimensions, text callouts and layers, with a discipline/category and a HIGH/LOW confidence flag on every row. Use when a user has a CAD drawing (not a PDF) and wants quantities, a schedule of elements, or the drafter's data pulled into a spreadsheet.
---

# CAD Data Extract

A PDF drawing has thrown its data away. A **CAD file still has it** — every door
is a named block, every dimension is a real measured value (not pixels), and the
layer each element sits on tells you what trade it belongs to. Reading a CAD file
is therefore far more reliable than reading a drawing image. This skill pulls that
data straight into Excel and does the estimator's first-pass counting.

## The format problem, and the way around it

DWG (Autodesk) is a **closed binary format** with no reliable direct parser.
Everyone — including commercial tools — solves it the same way:

```
DWG  --[ODA File Converter]-->  DXF  --[ezdxf]-->  rows  --[openpyxl]-->  Excel
```

DXF is the open, documented cousin of DWG. Convert once, then parse freely.
`scripts/cad_extract.py` does the whole chain — it detects the input type and
only converts when it has to. A `.dxf` input skips the converter entirely.

**DGN is not supported.** The free ODA File Converter ships without a DGN reader
module, so it cannot convert Bentley files. If a user has a `.dgn`, tell them to
open it in MicroStation or the free Bentley View and export DWG or DXF.

## Run it

```
py scripts/cad_extract.py inputs/plan.dwg --out outputs/plan-takeoff.xlsx
```

Options: `--out <path>` (default `outputs/<name>.xlsx`), `--keep-dxf <path>` to
save the converted DXF for inspection, `--schedule <csv>` to add specs from a
door/window schedule (see below). Setup and the ODA install are in `SETUP.md`.
If ODA is missing or a file cannot be read, the script says so and surfaces the
real error — it never silently produces a half result.

## Adding a schedule for accurate specs

A plan gives accurate **counts**, but not the spec of each element — that lives
in the schedule. If the user has the door/window/element schedule, take it as a
CSV (`mark, description, unit`) and pass `--schedule`. The tool counts each mark
on the plan (placed blocks first, text tags as a fallback for exploded drawings)
and produces a **Schedule Takeoff** sheet with the real spec on every line at
HIGH confidence (block match) or LOW (text-tag fallback, which can be inflated by
stray tags). When a user's takeoff is all LOW because the drawing has no
attributes, ask whether they can supply the schedule — that is the path to a
specced, priced-ready takeoff. A marks-not-found row means the schedule lists a
mark that is not on the plan; report it rather than hiding it.

## What makes this more than a block counter

The value is not the extraction — it's the cleanup real files need. Raw block
counts from an exported drawing are unusable; four things fix that:

1. **Name normalisation.** Revit exports the same column 30 different ways
   (`...-891361-FLOOR PLAN - 1ST FLOOR`, `...-V1-...`). AutoCAD renames bound
   xref blocks to `DWG$0$NAME`. Both are collapsed so identical elements land on
   **one** line with the right quantity, not 30 lines of qty 1.

2. **Layer classification.** Professional drawings follow the AIA / ISO 13567
   layer standard (`S-COLS`, `A-DOOR`, `A-GLAZ`). The script reads the discipline
   (Structural, Architectural, MEP…), the element category, and a sensible unit
   (EA to count, LM to run, m² to cover) straight off the layer.

3. **Annotation quarantine.** Grid bubbles, section arrows and title blocks live
   on `*-ANNO-*` / `*-GRID-*` layers. They are drafting furniture, not something
   you buy — they are flagged and sorted to the bottom, out of the priced rows.

4. **Nearest-text association (for MEP).** Electrical/mechanical symbols carry no
   spec in their name — `ELEC0302` appears 154 times and the rating (63A MCCB,
   10A MCB…) lives in the text beside each one. Each symbol is bound to its
   closest label *when that label is nearer than the nearest other symbol* — a
   scale-free rule that works in mm, m or inches. This turns an opaque electrical
   file into a real breaker schedule. Always LOW confidence — it is an inference.

## What comes out

Six sheets:

| Sheet | What it holds |
|---|---|
| **Run Info** | Source file, units (`$INSUNITS`), counts, and any conversion notes. |
| **Takeoff** | The priced view. One row per element type: Discipline, Category, Element, Layer, Description, **Spec Source**, Unit, Quantity, blank Rate, `=Qty*Rate` Total, Confidence, Notes. |
| **Blocks** | Every single block instance with X/Y, rotation, layer, attributes. The audit trail behind the Takeoff numbers. |
| **Dimensions** | Every DIMENSION entity — the measured value plus any override text. |
| **Text** | TEXT and MTEXT callouts with coordinates. |
| **Layers** | Full layer table with block counts per layer — the fastest way to split by trade. |

Rate and Total are always left for the estimator. Never fill them in.

## Confidence and Spec Source — state them every time

Every Takeoff row says where its description came from (**Spec Source**) and how
much to trust it (**Confidence**):

| Spec Source | Confidence | Meaning |
|---|---|---|
| block attributes | HIGH | The drafter typed this data into the block. Authored. |
| block name | HIGH | Size parsed from the block name (Revit packs it in there). |
| nearest text | LOW | Inferred from the label beside the symbol. Verify it belongs. |
| *(none)* | LOW | No spec found — could be a real element or a legend symbol. |

LOW rows are the ones that bite. When reporting results, always say how many
LOW lines there are and name them.

## Reading the output for the user

1. Run the script, then read the **Run Info** and **Takeoff** sheets.
2. Report the totals, then immediately flag the LOW lines by name.
3. Watch for these specific traps and call them out:
   - **Exploded drawings** — block count near zero but the drawing is clearly
     full of content means it was exploded into raw lines. Say so; don't invent.
   - **Units** — `$INSUNITS = 0` means unitless, so any dimension is a bare
     number and its unit is unconfirmed. Say so.
   - **Paperspace** — this reads modelspace only (correct); if counts look low the
     elements may live in a layout.
4. Never add a quantity that isn't in the file. If something can't be determined,
   leave it blank and flag it.

## Extending it

The layer and unit maps (`MAJOR_CODE`, `DISCIPLINE`, `ANNOTATION_CODES` in
`scripts/cad_extract.py`) are plain dictionaries — add your office's layer codes
there. `test_normalise.py` holds the regression cases; every string in it was
taken from a real drawing, so add new ones as you meet new files.
