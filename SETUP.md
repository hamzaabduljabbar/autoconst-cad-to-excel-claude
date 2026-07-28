# Setup

## 1. Python packages

```
py -m pip install -r requirements.txt
```

## 2. ODA File Converter (only needed for DWG)

DXF files work without it. DWG must be converted to DXF first.

1. Download the free converter: https://www.opendesign.com/guestfiles/oda_file_converter
2. Install with the defaults. On Windows it lands in
   `C:\Program Files\ODA\ODAFileConverter <version>\`.
3. The script finds it automatically. If it doesn't, add that folder to your PATH.

It is free for this use and is the same bridge commercial CAD tools rely on.

**No ODA, no problem** — open the file in your CAD app and *Save As → DXF*, then
run the script on the DXF.

**DGN (Bentley) is not supported.** The free ODA File Converter ships without a
DGN reader, so it cannot convert `.dgn` files. Open the DGN in MicroStation or
the free Bentley View and export DWG or DXF, then run the script on that.

## 3. Folders

```
cad-data-extract/
├── SKILL.md
├── SETUP.md
├── requirements.txt
├── scripts/cad_extract.py
├── inputs/          <- put your .dwg / .dxf here
└── outputs/         <- Excel lands here
```

## 4. Smoke test

```
py scripts/cad_extract.py inputs/your-file.dxf --out outputs/test.xlsx
```

You should see a line count summary and a list of LOW-confidence rows.

## Troubleshooting

| Symptom | Cause / fix |
|---|---|
| "ODA File Converter was not found" | Not installed, or installed somewhere unusual. Install it, or export DXF from your CAD app. |
| "ODA ran but produced no DXF" | The script prints ODA's own error. A `.dgn` file will fail here — ODA has no DGN reader; export DWG/DXF instead. Otherwise the file may be corrupt or password protected. |
| Almost no blocks found | The drawing was exploded into raw lines. Block extraction can't work; nothing to fix in the script. |
| Counts far too high | Legend, north point or title-block symbols got counted. Check the Layers sheet and exclude those layers. |
| Dimensions look like bare numbers | `$INSUNITS` is 0 (unitless) — see Run Info. Confirm units with whoever issued the drawing. |
