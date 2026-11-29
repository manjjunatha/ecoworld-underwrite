# Build scripts

These scripts generated every file in this repo. They were run in a Linux build environment; paths inside the scripts point to that environment's working folder and need editing to run elsewhere.

| Script | What it does |
|---|---|
| `model_core.py` | Independent Python replica of the Excel model. Used to audit the workbook (Excel and Python agree exactly) and to fill the Excel data-table caches |
| `build_xlsx.py` | Builds the 5-tab Excel model with live formulas, check-sums and What-If data tables |
| `patch_dt.py` | Writes cached values into the data-table cells so they display before Excel recalculates |
| `dump.py` | Reads model outputs into `numbers.json`, which every document uses — so all numbers match the model |
| `charts.py` | Charts for the memo and report (matplotlib) |
| `memo.py`, `report.py` | IC memo and plain-English report (ReportLab) |
| `deck.js` | 12-slide deck with native charts (pptxgenjs) |
| `video.py`, `voice.py` | 3-minute captioned video and synthetic voice-over (ffmpeg, flite) |
| `docs_gen.py` | README, facts table and companion documents |

Order: `build_xlsx.py` → recalculate in Excel/LibreOffice → `patch_dt.py` → `dump.py` → `charts.py` → `memo.py`, `report.py`, `deck.js` → `video.py` → `voice.py`.
