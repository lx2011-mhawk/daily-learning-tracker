# Practice Workspace

Save your daily practice scripts or notes in this folder (`.py`, `.js`, `.ts`, `.sql`, `.md`, `.txt`, etc.).

## Optional Header Comments

If you add optional metadata lines near the top of a practice file, `tracker.py scan` extracts them into your 4-column report (`Date`, `Topic`, `Description`, `Link / What Practiced`):

```python
# Topic: Python List Comprehensions
# Description: Practiced list comprehensions and filtering.
# Practiced: Solved 5 small exercises
# Link: practice/2026-12-04_list_comprehensions.py
```

If you skip those comments, `scan` infers **Date** (from the `YYYY-MM-DD_` filename prefix or file modified date), **Topic** (from the filename), and **Description** automatically.

## Commands

Run from the repository root:

```powershell
python tracker.py scan
python tracker.py add --topic "Topic Name" --description "What I learned" --practiced "What I practiced" --link "https://..."
python tracker.py list
python tracker.py open
```
