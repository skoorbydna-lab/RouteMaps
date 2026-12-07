# Maths Route Maps

A web app for the Maths department to see every class's route map and tick off topics as they are taught.

- **My classes** – choose your initials to see your classes, who you share them with, lesson times, progress, and each teacher's "next" topic.
- **Class view** – the route map as a line of topic tiles. "Done today" ticks a topic with today's date; completed tiles turn green, your next topic is amber, a colleague's next is blue.
- **Department** – every class's progress, last topic completed and what's next.
- **Route maps** – every scheme of work with the original route map slides.
- **Timetable** – the full department timetable for Week A/B.

## Files

| File | What it is |
|---|---|
| `index.html` | The whole app (HTML, CSS and JavaScript in one file) |
| `data.json` | Classes, staff, timetable and route map topics, generated from the department's spreadsheets and PowerPoints |
| `*.png`, `cm/*.jpg` | Images of the original route map slides |
| `scripts/build_data.py` | Rebuilds `data.json` from the source spreadsheets and PowerPoints |

## Saving progress

Ticks and "next" choices are saved to a shared database when the app is opened from its claude.ai link. Opened anywhere else (for example GitHub Pages, or the file on your computer), the app still works but ticks are only saved in that browser.

## Updating for a new year

Put the new timetable, planners and route maps in a folder and run:

```
pip install openpyxl python-pptx
python scripts/build_data.py path/to/source/folder data.json
```

The script looks for files by name (for example `Timetable`, `Y7_Route_Map_Planner`, `GCSE_Higher`, `ALevel_Route_Map`), so keep similar file names.
