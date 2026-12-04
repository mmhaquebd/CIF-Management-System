# CIF Management System

A Windows desktop app that turns Excel case data into filled **Suspected Measles
Case Investigation Forms (CIF)**, ready to print. Answers are drawn directly onto
a scan of the real paper form, so each PDF looks exactly like a hand-filled CIF.

Developed by IVD, WHO Cox's Bazar. **Version 2.**

## What it does

1. **Builds a data template** — pick your source export and the app creates
   `CIF_Data_Template.xlsx` with the right headers, dropdowns and mapped data.
2. **Generates CIF PDFs** from the completed template, for:
   - all cases in the sheet
   - a single Case ID (e.g. `10-24-2026-3`)
   - a **Case ID range** (e.g. `10-24-2026-1` to `10-24-2026-15`)

PDFs are saved to a `generated_cifs` folder, one file per case.

## Using the ready-made app (no Python needed)

Download `CIF_Management_System.exe` from the **Releases** page of this
repository, put it in the same folder as your `CIF_Data_Template.xlsx`, and
double-click it.

Windows may show *"Windows protected your PC"* because the exe isn't digitally
signed — click **More info → Run anyway**.

## Running from source

Requires Python 3.9+ on Windows, macOS or Linux.

```
python -m pip install -r requirements.txt
python cif_app.py
```

### Command line (optional)

```
python generate_cif_overlay.py --all
python generate_cif_overlay.py --case-id 10-24-2026-3
python generate_cif_overlay.py --case-range 10-24-2026-1 10-24-2026-15
```

Other options: `--excel path\to\file.xlsx`, `--outdir some\folder`,
`--background path\to\image.png`.

**How the Case ID range works:** both ends are included; each part is compared
as a number (so `3` comes before `12`, and `003` equals `3`); a range typed
backwards is swapped automatically; PDFs come out in Case ID order.

## Building the .exe yourself

On Windows, double-click `build_exe.bat`. The exe appears in the `dist` folder.

## Files

| File | Purpose |
|---|---|
| `cif_app.py` | The desktop app (Tkinter) |
| `generate_cif_overlay.py` | Draws case data onto the form and writes PDFs |
| `build_template_from_source.py` | Builds `CIF_Data_Template.xlsx` from a source export |
| `import_from_source.py` | Command-line tool to append source rows to an existing template |
| `cif_background.png` | Scan of the blank CIF form, used as the page background |
| `assets/app_icon.png` | App icon |
| `build_exe.bat` | One-click Windows build script |

## Adjusting field positions

Text and checkbox positions are `(x, y)` pairs near the top of
`generate_cif_overlay.py` (`TEXT_FIELDS`, `CENTERED_FIELDS`, `CHECKBOX_FIELDS`).
If a field prints slightly off, nudge its coordinates there.

## Data privacy

Case data contains patient information. The `.gitignore` blocks Excel, CSV and
PDF files so they are never committed — **do not upload real case data to this
repository.**

## Feedback

Contact mdhaque@who.int
