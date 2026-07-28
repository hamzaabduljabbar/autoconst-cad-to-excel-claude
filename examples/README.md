# Worked example — counts vs. counts + schedule

This shows the two ways the tool runs, on the same drawing.

## 1. Plan only → accurate counts

```
py scripts/cad_extract.py inputs/plan.dwg --out outputs/plan.xlsx
```

You get a takeoff with correct **quantities**, but the exact spec of each
element is flagged **LOW** — the drawing didn't say which door a door is.
See [`autocad-BEFORE-counts-only.csv`](autocad-BEFORE-counts-only.csv).

## 2. Plan + schedule → specced, priced-ready

Give it the door/window/element schedule as a small CSV
(see [`example-schedule.csv`](example-schedule.csv) — columns `mark, description, unit`):

```
py scripts/cad_extract.py inputs/plan.dwg --out outputs/plan.xlsx --schedule schedule.csv
```

The tool counts each schedule **mark** on the plan and stamps on its real spec.
See [`autocad-AFTER-with-schedule.csv`](autocad-AFTER-with-schedule.csv):

| Mark | Description (from schedule) | Qty | Method | Confidence |
|---|---|---|---|---|
| DOOR1 | Interior door, 810 x 2100, hollow-core timber | 72 | block | **HIGH** |
| GLAZ1 | Fixed window, 1200 x 1500, double-glazed | 45 | block | **HIGH** |
| SILL1 | Window sill, precast concrete | 45 | block | **HIGH** |
| EQB | HVAC equipment – boxed unit | 22 | block | **HIGH** |

Same drawing, now every line carries its real spec at **HIGH** confidence.

## How marks are matched — and how accurate each is

| Method | When it's used | Accuracy |
|---|---|---|
| **block** | the mark is a placed block (DOOR1, D1) | High — a placed block is one unambiguous object |
| **text tag** | the drawing is *exploded* (no blocks), the mark is text beside the element | Lower — a stray "D1" in a legend or note can inflate the count, so these are flagged for a sanity-check |

Prefer drawings that use blocks. On exploded drawings the tool falls back to
counting text tags and tells you it did.

## Getting the schedule CSV

The schedule is a separate sheet in the drawing set. Export or type its rows
into a CSV with a `mark` column and a `description` column — one row per door /
window / element type. That's all the tool needs to turn counts into specs.
The CSV here is illustrative; replace the descriptions with the real schedule.
