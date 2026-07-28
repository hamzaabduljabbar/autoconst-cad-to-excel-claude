# CAD → Excel Takeoff (a Claude skill)

Turn a construction **CAD file into a structured Excel takeoff** — the counted
list of elements an estimator normally builds by hand. Drawing in, spreadsheet
out.

A PDF drawing has thrown its data away. A CAD file still has it: every door is a
named block, every dimension is a real measured value, and every element's layer
tells you what trade it belongs to. This tool reads that data straight out and
does the first-pass counting for you.

## What it does

- **Reads DWG and DXF** (DWG via the free ODA File Converter; DXF directly)
- **Groups blocks into real line items** — collapses Revit's per-instance naming
  and AutoCAD's xref-bind mangling so 30 identical columns are one line of qty 30
- **Classifies by discipline and trade** from AIA/ISO layer names (Structural /
  Columns, Architectural / Doors, …) with a sensible unit (EA, LM, m²)
- **Quarantines annotation** — grid bubbles, section arrows and title blocks are
  flagged and kept out of the priced rows
- **Recovers MEP specs** — binds opaque electrical symbols to the rating text
  beside them, turning a wall of codes into a real breaker schedule
- **Flags confidence** — HIGH when the value was authored in the file, LOW when
  it was inferred and a human should verify

## Quick start

```
py -m pip install -r requirements.txt
py scripts/cad_extract.py inputs/plan.dwg --out outputs/plan-takeoff.xlsx
```

Full setup (including the ODA install) is in [SETUP.md](SETUP.md). How the skill
thinks and reads its own output is in [SKILL.md](SKILL.md).

## For a more accurate takeoff, add the schedule

The plan gives you accurate **counts** — but it can't say *which* door a door is;
that spec lives in the door/window/element **schedule**. Give the tool that
schedule as a small CSV and it counts each mark on the plan and stamps on its
real spec, turning "verify type" lines into priced-ready ones:

```
py scripts/cad_extract.py inputs/plan.dwg --out outputs/plan.xlsx --schedule schedule.csv
```

The CSV just needs a `mark` column and a `description` column (one row per door /
window / element type). You get an extra **Schedule Takeoff** sheet:

| Mark | Description (from schedule) | Qty | Confidence |
|---|---|---|---|
| DOOR1 | Interior door, 810 x 2100, hollow-core timber | 72 | **HIGH** |
| GLAZ1 | Fixed window, 1200 x 1500, double-glazed | 45 | **HIGH** |

Same drawing, every line now carries its real spec. A full worked before/after
example is in [`examples/`](examples/). **Plan alone → accurate counts. Plan +
schedule → accurate counts *and* specs.**

> This does not OCR or auto-parse a schedule graphic — those tables are drawn
> differently in every office and reading them is unreliable. You supply the
> schedule as a short CSV (a few minutes for the 8–20 rows a schedule has); the
> tool does the counting and matching, which is the tedious, error-prone part.

## Tested on real drawings

Not demo files — real project drawings, in several languages, up to 39 MB:

| Drawing | What it proved |
|---|---|
| Revit column plan | Clean counts, HIGH confidence (30 columns) |
| AutoCAD AIA sample | Multi-discipline split (Arch / Struct / Mech); **+ schedule → 184 specced lines at HIGH** |
| Airport & stadium (Spanish) | Multilingual classification — 900 and 2,371 blocks categorised |
| Electrical board | Opaque symbols → real breaker schedule via nearby text |
| **Residence (Spanish)** | **Real CUADRO DE VANOS schedule matched to plan marks → 47 specced door/window lines** |
| 39 MB residential tower | Handled at scale without crashing |

Accuracy was verified by converting a DWG and comparing every count against an
**independently exported DXF** of the same drawing — every element matched.
`scripts/test_normalise.py` holds the regression suite (49 cases), each taken
from a real file.

## Scope and honesty

It counts **blocks**. If a drawing was exploded into raw lines there is nothing
to count — and the tool says so rather than inventing numbers. MEP descriptions
are inferred and flagged LOW. It is a fast first pass that saves the estimator
hours, then a human confirms the flagged rows. It does not price anything — Rate
and Total are always left blank.

DGN (Bentley) is not supported; export DWG or DXF from MicroStation. See
[LICENSING.md](LICENSING.md) for how this relates to other CAD tooling.

## License

MIT — see [LICENSE](LICENSE).
