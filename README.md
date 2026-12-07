# Haystack Workbook Validator

A production-ready Windows desktop application that validates and corrects
Project Haystack workbooks using Discovery CSV data and reference master files.

---

## Features

| Feature | Description |
|---|---|
| Duplicate point detection | Highlights duplicate `dis` / identifier rows in yellow |
| fullTagSet correction | Looks up missing tags in `flat_Name_Convention.xlsx` and fills them (green highlight) |
| Point rescue | Rescues unmapped points from `unmappedPointList` via `master_dictionary_trane_v2.xlsx` |
| Equipment rescue | Finds equipment in the Discovery CSV missing from `EquipList` |
| Equipment fullTagSet | Generates equipment tags from the Equipment Master sheet with bracket highlighting |
| Heating / cooling tags | Adds `dxCool` / `chilledWaterCool` / `hotWaterReheat` / `elecHeat` / `gasHeat` / `coolOnly` etc. to VAV, AHU/RTU/FCU and unit-heater `fullTagSet` from the unit's own points, Discovery valve/coil companion equipment (e.g. `HW Valves - VAV 1-58`) and site context. `noHeat` / `coolOnly` / `noCool` placeholders disproved by the unit's own heat/cool points are replaced. When the points don't make the heating / cooling type clear, `unknownHeating` / `unknownCooling` is added (candidate tags listed in ReviewNotes). Changed cells are light green; existing kind tags that contradict the evidence (e.g. `elecHeat` vs a hot water valve, `dxCool` on a 'Heat Only' unit) are flagged orange (not changed). Logic in `utils/heating_cooling_tags.py` |
| Processing summary | Writes a `ProcessingSummary` sheet with counters, errors, and timestamp |
| Dark / light theme | Toggle between themes from the **View** menu |
| Drag-and-drop upload | Drag files from Explorer directly onto each input card |
| Background processing | `QThread`-based worker keeps the UI responsive during long runs |
| Persistent settings | Output folder and theme preference are saved between sessions |

---

## Project Structure

```
Haystack_workbook_generator2/
│
├── main.py                         # Entry point
├── config.py                       # All constants, colour codes, column aliases
├── requirements.txt
├── build_windows.bat               # PyInstaller build script
│
├── models/
│   ├── processing_config.py        # Input file paths + feature toggles
│   └── processing_result.py        # Run statistics + error list
│
├── utils/
│   ├── logger.py                   # Centralised logging factory (file + Qt signal)
│   ├── excel_formatter.py          # openpyxl style helpers & rich-text bracket highlighting
│   └── tag_builder.py              # Haystack tag normalisation & search-key construction
│
├── processors/
│   ├── base_processor.py           # Abstract base (logging helpers, ws→df utility)
│   ├── pointlist_processor.py      # Duplicate detection + fullTagSet fill
│   ├── unmapped_processor.py       # Rescue from unmappedPointList
│   ├── equiplist_processor.py      # Equipment rescue + fullTagSet generation
│   └── summary_processor.py        # ProcessingSummary sheet writer
│
├── services/
│   ├── workbook_service.py         # File I/O: load all inputs, save output
│   └── processing_service.py       # QThread worker — orchestrates the pipeline
│
└── ui/
    ├── styles.py                   # Dark & light QSS stylesheets
    ├── file_upload_widget.py       # Drag-and-drop file selection card
    ├── console_log_widget.py       # Colour-coded, scrolling log panel
    ├── summary_widget.py           # Post-run statistics table
    └── main_window.py              # Top-level application window
```

---

## Prerequisites

| Requirement | Version |
|---|---|
| Python | 3.11 or later |
| PySide6 | ≥ 6.6.0 |
| pandas | ≥ 2.1.0 |
| openpyxl | ≥ 3.1.2 (rich-text support) |
| numpy | ≥ 1.26.0 |

---

## Installation

```bash
# 1 — Clone / copy the project
cd Haystack_workbook_generator2

# 2 — Create a virtual environment (recommended)
python -m venv .venv
.venv\Scripts\activate      # Windows

# 3 — Install dependencies
pip install -r requirements.txt

# 4 — Launch
python main.py
```

---

## Usage

1. **Load files** — Click **Browse…** or drag files from Explorer onto each card:
   - Discovery CSV
   - Haystack Workbook (`.xlsx`)
   - `flat_Name_Convention.xlsx`
   - `master_dictionary_trane_v2.xlsx`
2. **Select Output Folder** — where the corrected workbook will be saved.
3. **Configure options** — enable/disable individual processing steps.
4. **Click ▶ Start Processing** — the progress bar and log panel update in real time.
5. **Click 📂 Open Output** — opens the corrected workbook in Excel when complete.

The corrected workbook is saved as `<original_name>_CORRECTED.xlsx`.

---

## Reference Files

### flat_Name_Convention.xlsx

| Sheet | Purpose |
|---|---|
| `flat_Name_Convention` | Point tag lookup — columns `bbPointName` / `primaryKey` as search keys; columns H–O (0-based indices 7–14) contain the tag data |
| `Equipment Master` | Equipment fullTagSet reference — column `Haystack Essential Equipment Level Tags` |

### master_dictionary_trane_v2.xlsx

Both sheets are searched.  Required columns:

| Column | Description |
|---|---|
| `tisDisplayName` | TIS display name (search key) |
| `mapped_name` | Haystack mapped name |

---

## Output Workbook Sheets

| Sheet | Description |
|---|---|
| *(original sheets)* | Preserved from the source workbook |
| `PointList` | Updated in-place: yellow duplicate rows, light-green changed cells, `ValidationNotes` column added |
| `rescuedPoints` | Rescued points: green rows = rescued, red rows = not rescued |
| `rescuedEquip` | Equipment found in Discovery CSV but missing from EquipList |
| `ProcessingSummary` | Counters, errors, warnings, and timestamp |

---

## Heating / cooling review (`HeatCoolReview` column)

Every VAV / AHU / RTU / FCU / unit-heater row in `EquipList` / `rescuedEquip` gets a short,
colour-coded review cell: `STATUS: what to do | −removed +added`. Hover the `fullTagSet`
cell for the full evidence.

| Colour | Status | What to do |
|---|---|---|
| 🟢 Green | `OK` | Nothing. Tags set from clear point evidence, a previous issue is resolved, or no change needed |
| 🩷 Pink | `VERIFY` | An inferred tag was added (e.g. `hotWaterHeat` from the site's hot water system). Confirm it, then **clear the cell** — it turns green on the next run |
| 🟠 Orange | `ACTION` | Replace `unknownHeating` / `unknownCooling` in `fullTagSet` with the real tag (candidates listed) |
| 🔴 Red | `CONFLICT` | An existing tag contradicts the evidence (e.g. `dxCool` on a "Heat Only" unit). Fix the tag |

A whole column of green means there is nothing left to do. Once you replace an
`unknownHeating` / `unknownCooling`, that choice is recorded ("heating confirmed by user")
and is never changed by later runs.

---

## Excel Formatting Reference

Each colour has one meaning, whether it is on a whole row or a single cell. The
reason is always in the row's `ValidationNotes` / `ReviewNotes`. The same legend
is written at the bottom of the `ProcessingSummary` sheet.

| Colour | Meaning |
|---|---|
| 🟡 Yellow (`FFFF00`) | Duplicate point (row) |
| 🟢 Light green (`90EE90`) | Value changed automatically by the tool (cell: `dis`, `unit`, `addressType`, `fullTagSet`, …) |
| 🟢 Green (`00CC44`) | Row added or rescued by the tool |
| 🩷 Pink (`FF99CC`) | Not changed, or a tag was inferred: please verify |
| 🟠 Orange (`FFA500`) | Manual action needed: fix the cell, move the point, or delete the row (candidate for deletion) |
| 🔴 Red (`FF6B6B`) | Could not rescue / resolve, conflicting tag, or missing value |
| Gold text | Bracket terms in equipment fullTagSet (e.g. `[cooling]`) |
| Light blue / peach / lavender / grey rows | Orphan point category in rescuedPoints (waterside / airside / BBAI control / non-HVAC) |

---

## Building a Windows Executable

```batch
build_windows.bat
```

The resulting `dist\HaystackValidator.exe` is a single-file portable executable
that does **not** require Python to be installed on the target machine.

For a directory-based build (faster startup):

```batch
python -m PyInstaller --name HaystackValidator --windowed --clean --noconfirm main.py
```

---

## Logging

Log files are written to `%USERPROFILE%\.haystack_validator\logs\run_<timestamp>.log`.
The in-app console panel displays `INFO`-level and above records in real time.

---

## Architecture Notes

- **`ProcessingConfig`** is the single source of truth for a processing run;
  it is created by the UI and passed to `ProcessingWorker`.
- **`ProcessingResult`** accumulates counters and errors; every processor
  reads and writes the same shared instance.
- **`ProcessingWorker`** (a `QThread`) orchestrates all five processors in
  sequence, emitting `progress` and `log_message` signals back to the UI.
- **`WorkbookService`** handles all file I/O; it is stateless between calls.
- Each processor inherits `BaseProcessor` and overrides `process() -> bool`.

---

## License

Internal Trane Technologies tool — not for external distribution.
