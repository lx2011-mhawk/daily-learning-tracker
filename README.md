# Daily Learning Tracker

Personal workspace for daily coding practice and tracking progress across a 4-column log (**Date**, **Topic**, **Description**, **Link / What Practiced**).

## Files
- **`practice/`** — Daily practice scripts and notes
- **`daily_learning_progress.xlsx`** — Formatted local Excel report (`Daily Progress` + `Manager Summary` tabs)
- **`tracker.py`** — CLI for logging entries, scanning `practice/`, and building the Excel report
- **`entries.json`** — Structured log store

## Usage
- **Scan `practice/` files:** `python tracker.py scan`
- **Add an entry:** `python tracker.py add --topic "Topic Name" --description "What I learned" --practiced "What I practiced" --link "https://..."`
- **View progress:** `python tracker.py list`
- **Open Excel workbook:** `python tracker.py open`
