# Fitness Tracker

A local-first Windows desktop workout tracker built with Python and Tkinter.

## Features

- Log workouts by category and exercise
- Track weight, repetitions, resistance bands, and custom exercises
- View workout history and built-in chart summaries
- Maintain a daily and weekly checklist
- Import and export workout data as CSV or XLSX
- Store data locally in SQLite

## Requirements

- Windows
- Python 3.10 or newer
- Pillow
- Tkinter (included with the standard Python installer on Windows)

## Run from source

From the repository root:

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
python ".\Open Source\Main2.py"
```

## Data storage

The app stores workout data in `workouts.sqlite3` next to `Main2.py`. It is created automatically on first run and should not be committed to source control.

Export a backup from the app before moving or reinstalling it.

## Tests

```powershell
python -m unittest discover -s tests -v
```

## Contributing

Bug reports and pull requests are welcome. Use a separate branch, keep changes focused, and include tests for behavioral fixes.

## License

MIT. See [LICENSE](LICENSE).
