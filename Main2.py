import calendar
import csv
import json
import math
import sqlite3
import tkinter as tk
import webbrowser
import zipfile
from datetime import date, datetime, timedelta
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from xml.etree import ElementTree as ET

APP_DIR = Path(__file__).resolve().parent

BG = "#090d14"
SURFACE = "#111a27"
SURFACE_LIGHT = "#192538"
BLUE = "#3987ff"
BLUE_DARK = "#173c70"
TEXT = "#f4f7fc"
MUTED = "#93a2b8"
LINE = "#26354a"
GREEN = "#39d9a2"
FONT = "Segoe UI"
DATABASE_PATH = APP_DIR / "workouts.sqlite3"


ARM_SUBCATEGORIES = {
    "Biceps": [
        "Barbell Curl",
        "Dumbbell Curl",
        "Hammer Curl",
        "Preacher Curl",
        "Incline Dumbbell Curl",
    ],
    "Triceps": [
        "Close-Grip Bench Press",
        "Tricep Pushdown",
        "Skull Crushers",
        "Overhead Tricep Extension",
        "Dips",
    ],
}

CATEGORIES = {
    "Chest": [
        "Barbell Bench Press",
        "Incline Dumbbell Press",
        "Decline Bench Press",
        "Dumbbell Bench Press",
        "Chest Flyes",
        "Cable Flyes",
        "Push-Ups",
        "Weighted Push-Ups",
        "Dips (brystfokus)",
        "Machine Chest Press",
    ],
    "Core": [
        "Plank",
        "Side Plank",
        "Hanging Leg Raises",
        "Cable Crunches",
        "Ab Wheel Rollouts",
        "Russian Twists",
        "Sit-Ups",
        "Bicycle Crunches",
        "Mountain Climbers",
        "Reverse Crunches",
    ],
    "Shoulders": [
        "Overhead Press",
        "Dumbbell Shoulder Press",
        "Arnold Press",
        "Lateral Raises",
        "Front Raises",
        "Rear Delt Flyes",
        "Face Pulls",
        "Upright Rows",
        "Machine Shoulder Press",
        "Landmine Press",
    ],
    "Arms": [
        exercise
        for exercises in ARM_SUBCATEGORIES.values()
        for exercise in exercises
    ],
    "Back": [
        "Pull-Ups",
        "Chin-Ups",
        "Barbell Row",
        "Dumbbell Row",
        "T-Bar Row",
        "Lat Pulldown",
        "Seated Cable Row",
        "Deadlift",
        "Chest-Supported Row",
        "Straight-Arm Pulldown",
    ],
    "Legs": [
        "Back Squat",
        "Front Squat",
        "Leg Press",
        "Romanian Deadlift",
        "Walking Lunges",
        "Bulgarian Split Squat",
        "Leg Extension",
        "Leg Curl",
        "Hip Thrust",
        "Standing Calf Raises",
    ],
}

CATEGORY_FOR_EXERCISE = {
    exercise: category
    for category, exercises in CATEGORIES.items()
    for exercise in exercises
}
CATEGORY_IMPORT_ALIASES = {
    "Chest Day": "Chest",
    "Arm Day": "Arms",
    "Back Day": "Back",
    "Leg Day": "Legs",
}
BANDS = ("Yellow Band", "Red Band", "Black Band", "Bodyweight")
BAND_LEVEL = {band: index for index, band in enumerate(BANDS, start=1)}
ADDITIONAL_WEIGHT_EXERCISES = {
    "Pull-Ups",
    "Chin-Ups",
    "Dips",
    "Dips (brystfokus)",
    "Push-Ups",
    "Weighted Push-Ups",
}
EXCEL_HEADERS = ("Date", "Category", "Exercise", "Weight", "Reps", "Band")
XLSX_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
DOC_REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
DAILY_GREEN = "#4bd18c"
DAILY_DARK_GREEN = "#173b2b"
FIXED_RUN_DISTANCE_KM = 5
DAILY_HABITS = ()


class WorkoutStore:
    def __init__(self, path=None, include_daily_checklist=True):
        self.connection = sqlite3.connect(str(path or DATABASE_PATH))
        self.connection.row_factory = sqlite3.Row
        self.connection.execute("PRAGMA foreign_keys = ON")
        self.connection.execute(
            """
            CREATE TABLE IF NOT EXISTS workouts (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                workout_date TEXT NOT NULL,
                category TEXT NOT NULL,
                exercise TEXT NOT NULL,
                weight REAL,
                reps TEXT NOT NULL CHECK (length(trim(reps)) > 0),
                band TEXT,
                created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
            )
            """
        )
        self.connection.execute(
            """
            CREATE TABLE IF NOT EXISTS custom_exercises (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                category TEXT NOT NULL,
                exercise TEXT NOT NULL COLLATE NOCASE,
                created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
                UNIQUE(category, exercise)
            )
            """
        )
        self.connection.execute(
            """
            CREATE TABLE IF NOT EXISTS deleted_exercises (
                category TEXT NOT NULL,
                exercise TEXT NOT NULL COLLATE NOCASE,
                deleted_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
                PRIMARY KEY(category, exercise)
            )
            """
        )
        reps_column = next(
            column
            for column in self.connection.execute("PRAGMA table_info(workouts)")
            if column["name"] == "reps"
        )
        if reps_column["type"].upper() != "TEXT":
            with self.connection:
                self.connection.execute("ALTER TABLE workouts RENAME TO workouts_legacy")
                self.connection.execute(
                    """
                    CREATE TABLE workouts (
                        id INTEGER PRIMARY KEY AUTOINCREMENT,
                        workout_date TEXT NOT NULL,
                        category TEXT NOT NULL,
                        exercise TEXT NOT NULL,
                        weight REAL,
                        reps TEXT NOT NULL CHECK (length(trim(reps)) > 0),
                        band TEXT,
                        created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
                    )
                    """
                )
                self.connection.execute(
                    """
                    INSERT INTO workouts
                        (id, workout_date, category, exercise, weight, reps, band, created_at)
                    SELECT id, workout_date, category, exercise, weight,
                           CAST(reps AS TEXT), band, created_at
                    FROM workouts_legacy
                    """
                )
                self.connection.execute("DROP TABLE workouts_legacy")
        self.connection.execute(
            "CREATE INDEX IF NOT EXISTS workouts_by_exercise_date "
            "ON workouts (exercise, workout_date, id)"
        )
        with self.connection:
            for legacy_category, canonical_category in CATEGORY_IMPORT_ALIASES.items():
                self.connection.execute(
                    "UPDATE workouts SET category = ? WHERE category = ?",
                    (canonical_category, legacy_category),
                )
        self.connection.commit()
        if include_daily_checklist:
            self._initialize_daily_checklist()

    def _initialize_daily_checklist(self):
        self.connection.executescript(
            """
            CREATE TABLE IF NOT EXISTS daily_habits (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL UNIQUE,
                kind TEXT NOT NULL CHECK (kind IN ('binary', 'minimum', 'maximum')),
                target REAL,
                unit TEXT NOT NULL DEFAULT '',
                position INTEGER NOT NULL,
                active INTEGER NOT NULL DEFAULT 1
            );
            CREATE TABLE IF NOT EXISTS daily_entries (
                entry_date TEXT NOT NULL,
                habit_id INTEGER NOT NULL REFERENCES daily_habits(id) ON DELETE CASCADE,
                value REAL NOT NULL,
                PRIMARY KEY (entry_date, habit_id)
            );
            CREATE TABLE IF NOT EXISTS weekly_checklists (
                week_start TEXT PRIMARY KEY,
                easy_run INTEGER NOT NULL DEFAULT 0 CHECK (easy_run IN (0, 1)),
                interval_run INTEGER NOT NULL DEFAULT 0 CHECK (interval_run IN (0, 1)),
                long_run INTEGER NOT NULL DEFAULT 0 CHECK (long_run IN (0, 1)),
                gym_workouts INTEGER NOT NULL DEFAULT 0 CHECK (gym_workouts >= 0),
                long_run_distance REAL NOT NULL DEFAULT 0
                    CHECK (long_run_distance >= 0)
            );
            CREATE TABLE IF NOT EXISTS weekly_extra_workouts (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                week_start TEXT NOT NULL
                    REFERENCES weekly_checklists(week_start) ON DELETE CASCADE,
                activity TEXT NOT NULL CHECK (activity IN ('Run', 'Bike', 'Swim')),
                distance_km REAL NOT NULL CHECK (distance_km > 0)
            );
            """
        )
        weekly_columns = {
            row["name"]
            for row in self.connection.execute(
                "PRAGMA table_info(weekly_checklists)"
            )
        }
        if "long_run_distance" not in weekly_columns:
            self.connection.execute(
                "ALTER TABLE weekly_checklists "
                "ADD COLUMN long_run_distance REAL NOT NULL DEFAULT 0 "
                "CHECK (long_run_distance >= 0)"
            )
        with self.connection:
            for name, kind, target, unit, position in DAILY_HABITS:
                self.connection.execute(
                    "INSERT OR IGNORE INTO daily_habits "
                    "(name, kind, target, unit, position) VALUES (?, ?, ?, ?, ?)",
                    (name, kind, target, unit, position),
                )

    def history(self, exercise):
        return self.connection.execute(
            "SELECT * FROM workouts WHERE exercise = ? "
            "ORDER BY workout_date DESC, id DESC",
            (exercise,),
        ).fetchall()

    def custom_exercises(self, category):
        return self.connection.execute(
            "SELECT exercise FROM custom_exercises "
            "WHERE category = ? ORDER BY id",
            (category,),
        ).fetchall()

    def deleted_exercises(self, category):
        return {
            row["exercise"].casefold()
            for row in self.connection.execute(
                "SELECT exercise FROM deleted_exercises WHERE category = ?",
                (category,),
            )
        }

    def add_custom_exercise(self, category, exercise):
        name = exercise.strip()
        if category not in CATEGORIES:
            raise ValueError("Choose a valid workout category.")
        if not name:
            raise ValueError("Enter an exercise name.")

        built_in = next(
            (
                (built_in_category, built_in_name)
                for built_in_category, names in CATEGORIES.items()
                for built_in_name in names
                if built_in_name.casefold() == name.casefold()
            ),
            None,
        )
        if built_in is not None:
            built_in_category, built_in_name = built_in
            if built_in_category == category and name.casefold() in self.deleted_exercises(category):
                with self.connection:
                    self.connection.execute(
                        "DELETE FROM deleted_exercises "
                        "WHERE category = ? AND exercise = ?",
                        (category, built_in_name),
                    )
                return built_in_name
            raise ValueError("An exercise with that name already exists.")

        existing_names = {
            name.casefold() for name in CATEGORY_FOR_EXERCISE
        }
        existing_names.update(
            row["exercise"].casefold()
            for row in self.connection.execute(
                "SELECT exercise FROM custom_exercises"
            )
        )
        existing_names.update(
            row["exercise"].casefold()
            for row in self.connection.execute(
                "SELECT DISTINCT exercise FROM workouts"
            )
        )
        if name.casefold() in existing_names:
            raise ValueError("An exercise with that name already exists.")

        with self.connection:
            self.connection.execute(
                "DELETE FROM deleted_exercises WHERE category = ? AND exercise = ?",
                (category, name),
            )
            self.connection.execute(
                "INSERT INTO custom_exercises (category, exercise) VALUES (?, ?)",
                (category, name),
            )
        return name

    def delete_exercise(self, category, exercise):
        if category not in CATEGORIES:
            raise ValueError("Choose a valid workout category.")
        with self.connection:
            self.connection.execute(
                "INSERT OR IGNORE INTO deleted_exercises (category, exercise) "
                "VALUES (?, ?)",
                (category, exercise),
            )
            self.connection.execute(
                "DELETE FROM custom_exercises "
                "WHERE category = ? AND exercise = ?",
                (category, exercise),
            )
            self.connection.execute(
                "DELETE FROM workouts WHERE exercise = ?",
                (exercise,),
            )

    def save(self, category, exercise, workout_date, weight, reps, band, workout_id=None):
        if workout_id is None:
            self.connection.execute(
                "INSERT INTO workouts "
                "(workout_date, category, exercise, weight, reps, band) "
                "VALUES (?, ?, ?, ?, ?, ?)",
                (workout_date, category, exercise, weight, reps, band),
            )
        else:
            self.connection.execute(
                "UPDATE workouts SET workout_date = ?, weight = ?, reps = ?, band = ? "
                "WHERE id = ?",
                (workout_date, weight, reps, band, workout_id),
            )
        self.connection.commit()

    def delete(self, workout_id):
        self.connection.execute("DELETE FROM workouts WHERE id = ?", (workout_id,))
        self.connection.commit()

    def insert_many(self, rows):
        with self.connection:
            self.connection.executemany(
                "INSERT INTO workouts "
                "(workout_date, category, exercise, weight, reps, band) "
                "VALUES (?, ?, ?, ?, ?, ?)",
                rows,
            )

    def all_workouts(self):
        return self.connection.execute(
            "SELECT * FROM workouts ORDER BY workout_date, id"
        ).fetchall()

    def daily_habits(self):
        return self.connection.execute(
            "SELECT * FROM daily_habits WHERE active = 1 ORDER BY position, id"
        ).fetchall()

    def daily_values_for_date(self, entry_date):
        rows = self.connection.execute(
            "SELECT habit_id, value FROM daily_entries WHERE entry_date = ?",
            (entry_date,),
        ).fetchall()
        return {row["habit_id"]: row["value"] for row in rows}

    def all_daily_entries(self):
        return self.connection.execute(
            """
            SELECT e.entry_date, e.habit_id, e.value,
                   h.name, h.kind, h.target, h.unit, h.position
            FROM daily_entries e
            JOIN daily_habits h ON h.id = e.habit_id
            WHERE h.active = 1
            ORDER BY e.entry_date, h.position, h.id
            """
        ).fetchall()

    def save_daily_values(self, entry_date, values):
        with self.connection:
            self.connection.executemany(
                """
                INSERT INTO daily_entries (entry_date, habit_id, value)
                VALUES (?, ?, ?)
                ON CONFLICT(entry_date, habit_id)
                DO UPDATE SET value = excluded.value
                """,
                [
                    (entry_date, habit_id, value)
                    for habit_id, value in values.items()
                ],
            )

    def import_daily_values(self, rows):
        with self.connection:
            self.connection.executemany(
                """
                INSERT INTO daily_entries (entry_date, habit_id, value)
                VALUES (?, ?, ?)
                ON CONFLICT(entry_date, habit_id)
                DO UPDATE SET value = excluded.value
                """,
                rows,
            )

    def add_daily_habit(self, name, kind, target, unit):
        next_position = self.connection.execute(
            "SELECT COALESCE(MAX(position), -1) + 1 FROM daily_habits"
        ).fetchone()[0]
        with self.connection:
            self.connection.execute(
                "INSERT INTO daily_habits (name, kind, target, unit, position) "
                "VALUES (?, ?, ?, ?, ?)",
                (name, kind, target, unit, next_position),
            )

    def delete_daily_habit(self, habit_id):
        with self.connection:
            self.connection.execute(
                "DELETE FROM daily_habits WHERE id = ?",
                (habit_id,),
            )

    def weekly_checklist_for_week(self, week_start):
        row = self.connection.execute(
            "SELECT * FROM weekly_checklists WHERE week_start = ?",
            (week_start,),
        ).fetchone()
        if row is None:
            return {
                "easy_run": 0,
                "interval_run": 0,
                "long_run": 0,
                "gym_workouts": 0,
                "long_run_distance": 0,
            }
        return dict(row)

    def weekly_extra_workouts_for_week(self, week_start):
        return self.connection.execute(
            "SELECT activity, distance_km FROM weekly_extra_workouts "
            "WHERE week_start = ? ORDER BY id",
            (week_start,),
        ).fetchall()

    def all_weekly_extra_workouts(self):
        return self.connection.execute(
            "SELECT week_start, activity, distance_km "
            "FROM weekly_extra_workouts ORDER BY week_start, id"
        ).fetchall()

    def _replace_weekly_extra_workouts(self, week_start, extra_workouts):
        self.connection.execute(
            "DELETE FROM weekly_extra_workouts WHERE week_start = ?",
            (week_start,),
        )
        self.connection.executemany(
            "INSERT INTO weekly_extra_workouts (week_start, activity, distance_km) "
            "VALUES (?, ?, ?)",
            [
                (week_start, activity, distance_km)
                for activity, distance_km in extra_workouts
            ],
        )

    def save_weekly_extra_workouts(self, week_start, extra_workouts):
        with self.connection:
            self.connection.execute(
                "INSERT OR IGNORE INTO weekly_checklists (week_start) VALUES (?)",
                (week_start,),
            )
            self._replace_weekly_extra_workouts(week_start, extra_workouts)

    def save_weekly_checklist(self, week_start, values, extra_workouts=()):
        with self.connection:
            self.connection.execute(
                """
                INSERT INTO weekly_checklists
                    (week_start, easy_run, interval_run, long_run, gym_workouts,
                     long_run_distance)
                VALUES (?, ?, ?, ?, ?, ?)
                ON CONFLICT(week_start) DO UPDATE SET
                    easy_run = excluded.easy_run,
                    interval_run = excluded.interval_run,
                    long_run = excluded.long_run,
                    gym_workouts = excluded.gym_workouts,
                    long_run_distance = excluded.long_run_distance
                """,
                (
                    week_start,
                    values["easy_run"],
                    values["interval_run"],
                    values["long_run"],
                    values["gym_workouts"],
                    values["long_run_distance"],
                ),
            )
            self._replace_weekly_extra_workouts(week_start, extra_workouts)

    def all_weekly_checklists(self):
        return self.connection.execute(
            "SELECT * FROM weekly_checklists ORDER BY week_start"
        ).fetchall()

    def close(self):
        self.connection.close()


def is_special_exercise(exercise):
    return exercise in ("Pull Ups", "Muscle Up", "Archer Pushups")


def _parse_reps(value):
    text = str(value).strip()
    if "/" in text:
        sides = text.split("/")
        if len(sides) != 2:
            raise ValueError("Enter reps as a number or as two side counts, e.g. 10/10.")
        try:
            side_counts = [int(side.strip()) for side in sides]
        except ValueError as error:
            raise ValueError("Each side's reps must be a whole number.") from error
        if any(count <= 0 for count in side_counts):
            raise ValueError("Reps must be greater than zero.")
        return "%d/%d" % (side_counts[0], side_counts[1])
    try:
        number = float(text)
    except ValueError as error:
        raise ValueError("Reps must be a whole number.") from error
    if not number.is_integer():
        raise ValueError("Reps must be a whole number.")
    reps = int(number)
    if reps <= 0:
        raise ValueError("Reps must be greater than zero.")
    return reps


def _reps_for_chart(value):
    parsed = _parse_reps(value)
    if isinstance(parsed, str):
        left, right = (int(side) for side in parsed.split("/"))
        return (left + right) / 2
    return float(parsed)


def _reps_for_volume(value):
    parsed = _parse_reps(value)
    if isinstance(parsed, str):
        return sum(int(side) for side in parsed.split("/"))
    return parsed


def _display_reps(value):
    parsed = _parse_reps(value)
    return parsed if isinstance(parsed, str) else str(parsed)


def _column_index(reference):
    letters = "".join(character for character in reference if character.isalpha())
    number = 0
    for letter in letters.upper():
        number = number * 26 + ord(letter) - ord("A") + 1
    return number - 1


def _xlsx_rows(path):
    with zipfile.ZipFile(path, "r") as workbook:
        workbook_xml = ET.fromstring(workbook.read("xl/workbook.xml"))
        relationships_xml = ET.fromstring(workbook.read("xl/_rels/workbook.xml.rels"))
        relations = {
            relation.attrib["Id"]: relation.attrib["Target"]
            for relation in relationships_xml.findall(
                "{%s}Relationship" % PKG_REL_NS
            )
        }
        first_sheet = workbook_xml.find(
            ".//{%s}sheet" % XLSX_NS
        )
        if first_sheet is None:
            raise ValueError("This Excel file has no worksheets.")
        relation_id = first_sheet.attrib["{%s}id" % DOC_REL_NS]
        target = relations.get(relation_id)
        if not target:
            raise ValueError("The first worksheet could not be located.")
        sheet_path = target.lstrip("/")
        if not sheet_path.startswith("xl/"):
            sheet_path = "xl/" + sheet_path

        shared_strings = []
        if "xl/sharedStrings.xml" in workbook.namelist():
            strings_xml = ET.fromstring(workbook.read("xl/sharedStrings.xml"))
            for item in strings_xml.findall("{%s}si" % XLSX_NS):
                shared_strings.append(
                    "".join(node.text or "" for node in item.iter("{%s}t" % XLSX_NS))
                )

        sheet_xml = ET.fromstring(workbook.read(sheet_path))
        rows = []
        for row in sheet_xml.findall(".//{%s}sheetData/{%s}row" % (XLSX_NS, XLSX_NS)):
            values = []
            for cell in row.findall("{%s}c" % XLSX_NS):
                index = _column_index(cell.attrib.get("r", "A1"))
                while len(values) <= index:
                    values.append("")
                cell_type = cell.attrib.get("t")
                if cell_type == "inlineStr":
                    text = "".join(
                        node.text or ""
                        for node in cell.iter("{%s}t" % XLSX_NS)
                    )
                else:
                    value_node = cell.find("{%s}v" % XLSX_NS)
                    text = value_node.text if value_node is not None else ""
                    if cell_type == "s" and text:
                        text = shared_strings[int(text)]
                values[index] = text
            rows.append(values)
        return rows


def _xlsx_cell(reference, value):
    if value is None or value == "":
        return '<c r="%s"/>' % reference
    if isinstance(value, (int, float)):
        text = str(value)
        return '<c r="%s"><v>%s</v></c>' % (reference, text)
    safe_text = (
        str(value)
        .replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
    )
    return (
        '<c r="%s" t="inlineStr"><is><t xml:space="preserve">%s'
        "</t></is></c>" % (reference, safe_text)
    )


def export_xlsx(path, workouts):
    rows = [EXCEL_HEADERS]
    for workout in workouts:
        rows.append(
            (
                workout["workout_date"],
                workout["category"],
                workout["exercise"],
                workout["weight"],
                workout["reps"],
                workout["band"],
            )
        )
    sheet_rows = []
    for row_number, values in enumerate(rows, start=1):
        cells = "".join(
            _xlsx_cell("%s%d" % (column, row_number), value)
            for column, value in zip(("A", "B", "C", "D", "E", "F"), values)
        )
        sheet_rows.append('<row r="%d">%s</row>' % (row_number, cells))
    sheet = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="%s"><sheetData>%s</sheetData></worksheet>'
        % (XLSX_NS, "".join(sheet_rows))
    )
    workbook_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="%s" xmlns:r="%s"><sheets>'
        '<sheet name="Workouts" sheetId="1" r:id="rId1"/>'
        "</sheets></workbook>" % (XLSX_NS, DOC_REL_NS)
    )
    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/worksheets/sheet1.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        "</Types>"
    )
    package_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="%s"><Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
        'Target="xl/workbook.xml"/></Relationships>' % PKG_REL_NS
    )
    workbook_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="%s"><Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
        'Target="worksheets/sheet1.xml"/></Relationships>' % PKG_REL_NS
    )
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as workbook:
        workbook.writestr("[Content_Types].xml", content_types)
        workbook.writestr("_rels/.rels", package_rels)
        workbook.writestr("xl/workbook.xml", workbook_xml)
        workbook.writestr("xl/_rels/workbook.xml.rels", workbook_rels)
        workbook.writestr("xl/worksheets/sheet1.xml", sheet)


def _normalize_header(value):
    return " ".join(str(value or "").strip().lower().replace("_", " ").split())


def _date_value(value):
    text = str(value or "").strip()
    try:
        return date.fromisoformat(text[:10]).isoformat()
    except ValueError:
        pass
    for pattern in ("%m/%d/%Y", "%d/%m/%Y", "%d-%m-%Y"):
        try:
            return datetime.strptime(text, pattern).date().isoformat()
        except ValueError:
            continue
    try:
        excel_days = float(text)
        if excel_days > 1000:
            return (date(1899, 12, 30) + timedelta(days=excel_days)).isoformat()
    except ValueError:
        pass
    raise ValueError("Invalid workout date: %s" % text)


def _number_from_text(value):
    text = str(value or "").strip().lower().replace("kg", "").strip()
    if text.startswith("single"):
        text = text[len("single"):].strip()
    if text in ("", "body", "bodyweight", "body weight"):
        return 0.0
    return float(text.replace(",", "."))


def import_records(path, allow_custom=False):
    if Path(path).suffix.lower() == ".xlsx":
        rows = _xlsx_rows(path)
    else:
        with open(path, "r", encoding="utf-8-sig", newline="") as source:
            rows = list(csv.reader(source))
    if not rows:
        raise ValueError("The selected file is empty.")
    headers = [_normalize_header(value) for value in rows[0]]
    aliases = {
        "date": ("date", "workout date"),
        "category": ("category", "day", "workout category"),
        "exercise": ("exercise", "movement"),
        "weight": ("weight", "weight kg", "kg", "load", "added weight", "additional weight"),
        "reps": ("reps", "rep", "repetitions"),
        "band": ("band", "band color", "resistance", "assistance", "assistance band"),
    }
    columns = {}
    for field, names in aliases.items():
        for name in names:
            if name in headers:
                columns[field] = headers.index(name)
                break
    missing = [field for field in ("date", "exercise", "reps") if field not in columns]
    if missing:
        raise ValueError(
            "The spreadsheet needs columns for Date, Exercise, and Reps. "
            "Optional columns: Category, Weight, Band."
        )

    def get(row, field):
        index = columns.get(field)
        return row[index] if index is not None and index < len(row) else ""

    imported = []
    for line_number, row in enumerate(rows[1:], start=2):
        if not any(str(value).strip() for value in row):
            continue
        try:
            exercise = str(get(row, "exercise")).strip()
            category_value = str(get(row, "category")).strip()
            category = CATEGORY_IMPORT_ALIASES.get(
                category_value,
                category_value or CATEGORY_FOR_EXERCISE.get(exercise),
            )
            if exercise not in CATEGORY_FOR_EXERCISE and not allow_custom:
                raise ValueError("Unknown exercise: %s" % exercise)
            if category not in CATEGORIES:
                raise ValueError("Unknown workout category: %s" % category)
            if exercise == "Muscle Up":
                band_value = str(get(row, "band") or get(row, "weight")).strip()
                band_value = band_value.title()
                band_aliases = {
                    "Yellow": "Yellow Band",
                    "Red": "Red Band",
                    "Black": "Black Band",
                    "Bodyweight": "Bodyweight",
                    "Body Weight": "Bodyweight",
                }
                band = band_aliases.get(band_value, band_value)
                if band not in BANDS:
                    raise ValueError("Unknown Muscle Up band: %s" % band_value)
                weight = None
            elif exercise == "Archer Pushups":
                band = None
                weight = None
            else:
                band = None
                weight = _number_from_text(get(row, "weight"))
            reps = _parse_reps(get(row, "reps"))
            imported.append(
                (
                    _date_value(get(row, "date")),
                    category,
                    exercise,
                    weight,
                    reps,
                    band,
                )
            )
        except (ValueError, TypeError) as error:
            raise ValueError("Row %d: %s" % (line_number, error)) from error
    return imported


def _xlsx_column_name(index):
    letters = ""
    number = index + 1
    while number:
        number, remainder = divmod(number - 1, 26)
        letters = chr(ord("A") + remainder) + letters
    return letters


def export_daily_xlsx(path, headers, rows):
    sheet_rows = []
    for row_number, values in enumerate([headers, *rows], start=1):
        cells = "".join(
            _xlsx_cell("%s%d" % (_xlsx_column_name(index), row_number), value)
            for index, value in enumerate(values)
        )
        sheet_rows.append('<row r="%d">%s</row>' % (row_number, cells))
    sheet = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="%s"><sheetData>%s</sheetData></worksheet>'
        % (XLSX_NS, "".join(sheet_rows))
    )
    workbook_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="%s" xmlns:r="%s"><sheets>'
        '<sheet name="Daily Checklist" sheetId="1" r:id="rId1"/>'
        "</sheets></workbook>" % (XLSX_NS, DOC_REL_NS)
    )
    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/worksheets/sheet1.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        "</Types>"
    )
    package_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="%s"><Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
        'Target="xl/workbook.xml"/></Relationships>' % PKG_REL_NS
    )
    workbook_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="%s"><Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
        'Target="worksheets/sheet1.xml"/></Relationships>' % PKG_REL_NS
    )
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as workbook:
        workbook.writestr("[Content_Types].xml", content_types)
        workbook.writestr("_rels/.rels", package_rels)
        workbook.writestr("xl/workbook.xml", workbook_xml)
        workbook.writestr("xl/_rels/workbook.xml.rels", workbook_rels)
        workbook.writestr("xl/worksheets/sheet1.xml", sheet)


def _parse_daily_value(habit, value):
    if value is None or str(value).strip() == "":
        return None
    if habit["kind"] == "binary":
        if isinstance(value, bool):
            return int(value)
        text = str(value).strip().lower()
        if text in ("yes", "true", "done", "completed", "1"):
            return 1
        if text in ("no", "false", "not done", "not completed", "0"):
            return 0
        try:
            number = float(text.replace(",", "."))
            if number in (0, 1):
                return int(number)
        except ValueError:
            pass
        raise ValueError("Binary habits must be Yes/No or 1/0.")
    try:
        number = float(str(value).strip().replace(",", "."))
    except ValueError as error:
        raise ValueError("Enter a valid number for %s." % habit["name"]) from error
    if not math.isfinite(number) or number < 0:
        raise ValueError("%s must be zero or greater." % habit["name"])
    return number


def _habit_goal_met(habit, value):
    if habit["kind"] == "binary":
        return bool(value)
    if habit["kind"] == "minimum":
        return value >= habit["target"]
    return value <= habit["target"]


def import_daily_records(path, habits):
    extension = Path(path).suffix.lower()
    if extension == ".json":
        with open(path, "r", encoding="utf-8-sig") as source:
            data = json.load(source)
        records = data.get("entries", []) if isinstance(data, dict) else data
        if not isinstance(records, list):
            raise ValueError("The JSON file must contain a list of daily entries.")
    elif extension == ".xlsx":
        rows = _xlsx_rows(path)
        if not rows:
            raise ValueError("The Excel file is empty.")
        headers = [str(value).strip() for value in rows[0]]
        records = [
            dict(zip(headers, row))
            for row in rows[1:]
            if any(str(value).strip() for value in row)
        ]
    else:
        raise ValueError("Choose a JSON or Excel (.xlsx) file.")

    aliases = {}
    for habit in habits:
        aliases[habit["id"]] = {_normalize_header(habit["name"]): habit}
    imported = []
    for row_number, record in enumerate(records, start=1):
        if not isinstance(record, dict):
            raise ValueError("Entry %d must be an object." % row_number)
        record_values = {
            _normalize_header(key): value for key, value in record.items()
        }
        entry_date = _date_value(record_values.get("date", ""))
        raw_values = record.get("values", record)
        if not isinstance(raw_values, dict):
            raise ValueError("Entry %d has invalid habit values." % row_number)
        normalized_values = {
            _normalize_header(key): value for key, value in raw_values.items()
        }
        added = 0
        for habit in habits:
            value = None
            found = False
            for alias in aliases[habit["id"]]:
                if alias in normalized_values:
                    value = normalized_values[alias]
                    found = True
                    break
            if not found or value is None or str(value).strip() == "":
                continue
            try:
                parsed_value = _parse_daily_value(habit, value)
            except ValueError as error:
                raise ValueError("Entry %d: %s" % (row_number, error)) from error
            imported.append((entry_date, habit["id"], parsed_value))
            added += 1
        if not added:
            raise ValueError("Entry %d does not contain any recognized habits." % row_number)
    return imported


class WorkoutTracker:
    def __init__(
        self,
        root,
        database_path=DATABASE_PATH,
    ):
        self.root = root
        self.database_path = database_path
        self.include_daily_checklist = True
        self.closed = False
        self.root.title("Fitness Tracker")
        self.root.geometry("470x900")
        self.root.minsize(360, 650)
        self.root.configure(bg=BG)
        self.store = WorkoutStore(database_path)
        self.current_page = "home"
        self.current_category = None
        self.current_exercise = None
        self.editing_id = None
        self.checklist_selected_date = date.today()
        self.checklist_month = self.checklist_selected_date.replace(day=1)
        self.checklist_drafts = {}
        self.checklist_value_vars = {}
        self.checklist_toggle_buttons = {}
        self.search_var = tk.StringVar()
        self.search_var.trace_add("write", self._search_changed)
        self._build_layout()
        self.show_main_menu()
        self.root.protocol("WM_DELETE_WINDOW", self._close)

    def _build_layout(self):
        self.header = tk.Frame(self.root, bg=BG, padx=20, pady=14)
        self.header.pack(fill="x")
        self.brand_image = tk.PhotoImage(
            master=self.root,
            file=str(APP_DIR / "Pictures" / "JDP IV - Brand Token - 2.png"),
        ).subsample(6, 6)
        tk.Label(
            self.header,
            image=self.brand_image,
            bg=BG,
            borderwidth=0,
        ).pack(side="left")

        self.search_frame = tk.Frame(self.root, bg=BG, padx=20, pady=12)
        tk.Label(
            self.search_frame,
            text="SEARCH EXERCISES",
            bg=BG,
            fg=MUTED,
            font=(FONT, 8, "bold"),
        ).pack(anchor="w", pady=(0, 5))
        self.search_entry = tk.Entry(
            self.search_frame,
            textvariable=self.search_var,
            bg=SURFACE,
            fg=TEXT,
            insertbackground=TEXT,
            relief="flat",
            font=(FONT, 11),
            highlightthickness=1,
            highlightbackground=LINE,
            highlightcolor=BLUE,
        )
        self.search_entry.pack(fill="x", ipady=10, padx=1)
        self.search_entry.bind("<Return>", self._open_first_search_result)

        body = tk.Frame(self.root, bg=BG)
        body.pack(fill="both", expand=True)
        self.canvas = tk.Canvas(body, bg=BG, highlightthickness=0, borderwidth=0)
        self.scrollbar = tk.Scrollbar(
            body,
            orient="vertical",
            command=self.canvas.yview,
            bg=BG,
            troughcolor=BG,
            activebackground=BLUE,
            bd=0,
            highlightthickness=0,
        )
        self.content = tk.Frame(self.canvas, bg=BG, padx=20, pady=8)
        self.content_window = self.canvas.create_window(
            (0, 0), window=self.content, anchor="nw"
        )
        self.canvas.configure(yscrollcommand=self.scrollbar.set)
        self.canvas.pack(side="left", fill="both", expand=True)
        self.scrollbar.pack(side="right", fill="y")
        self.content.bind(
            "<Configure>",
            lambda _event: self.canvas.configure(
                scrollregion=self.canvas.bbox("all")
            ),
        )
        self.canvas.bind(
            "<Configure>",
            lambda event: self.canvas.itemconfigure(
                self.content_window, width=event.width
            ),
        )
        self.root.bind_all("<MouseWheel>", self._scroll)

    def _scroll(self, event):
        units = int(-event.delta / 120)
        if units == 0 and event.delta:
            units = -1 if event.delta > 0 else 1
        if units:
            self.canvas.yview_scroll(units, "units")

    def _search_changed(self, *_args):
        if self.current_page == "home":
            self.show_home()

    def _open_first_search_result(self, _event):
        matches = self._matching_exercises()
        if matches:
            category, exercise = matches[0]
            self.show_exercise(category, exercise)

    def _matching_exercises(self):
        query = self.search_var.get().strip().casefold()
        return [
            (category, exercise)
            for category, exercises in CATEGORIES.items()
            for exercise in self._exercises_for_category(category)
            if query in exercise.casefold()
        ]

    def _exercises_for_category(self, category):
        deleted_exercises = self.store.deleted_exercises(category)
        exercises = [
            exercise
            for exercise in CATEGORIES[category]
            if exercise.casefold() not in deleted_exercises
        ]
        known_exercises = {exercise.casefold() for exercise in exercises}
        custom_rows = self.store.custom_exercises(category)
        for row in custom_rows:
            exercise = row["exercise"]
            if (
                exercise.casefold() not in deleted_exercises
                and exercise.casefold() not in known_exercises
            ):
                exercises.append(exercise)
                known_exercises.add(exercise.casefold())
        return exercises

    def _clear(self):
        for child in self.content.winfo_children():
            child.destroy()
        self.canvas.yview_moveto(0)

    def _text(self, parent, text, size=10, color=TEXT, bold=False, bg=None, **options):
        return tk.Label(
            parent,
            text=text,
            bg=bg or parent.cget("bg"),
            fg=color,
            font=(FONT, size, "bold" if bold else "normal"),
            justify="left",
            anchor="w",
            **options
        )

    def _card(self, parent=None, color=SURFACE, padding=15):
        return tk.Frame(
            parent or self.content,
            bg=color,
            padx=padding,
            pady=padding,
            highlightthickness=1,
            highlightbackground=LINE,
        )

    def _heading(self, title, subtitle=None):
        self._text(self.content, title, 23, TEXT, True).pack(
            anchor="w", pady=(8, 3)
        )
        if subtitle:
            self._text(self.content, subtitle, 10, MUTED).pack(
                anchor="w", pady=(0, 13)
            )

    def _section(self, title, detail=None, parent=None):
        row = tk.Frame(parent or self.content, bg=BG)
        row.pack(fill="x", pady=(18, 8))
        self._text(row, title, 14, TEXT, True, bg=BG).pack(side="left")
        if detail:
            self._text(row, detail, 9, MUTED, bg=BG).pack(side="right")

    def show_main_menu(self):
        self.current_page = "main_menu"
        self.current_category = None
        self.current_exercise = None
        self.search_frame.pack_forget()
        if self.search_var.get():
            self.search_var.set("")
        self._clear()

        hero = self._card(color=SURFACE, padding=24)
        hero.pack(fill="x", pady=(20, 18))
        self._text(hero, "Fitness Tracker", 28, TEXT, True, bg=SURFACE).pack(
            anchor="w"
        )
        self._text(
            hero,
            "What would you like to do today?",
            10,
            MUTED,
            bg=SURFACE,
        ).pack(anchor="w", pady=(5, 0))

        tk.Button(
            self.content,
            text="Gym Logs  ›",
            command=self.show_home,
            bg=BLUE_DARK,
            fg=TEXT,
            activebackground=BLUE,
            activeforeground=TEXT,
            relief="flat",
            anchor="w",
            padx=20,
            pady=18,
            font=(FONT, 14, "bold"),
            cursor="hand2",
        ).pack(fill="x", pady=6)
        if self.include_daily_checklist:
            tk.Button(
                self.content,
                text="Other Workouts  ›",
                command=self.show_weekly_checklist,
                bg="#205a46",
                fg=TEXT,
                activebackground="#2b775a",
                activeforeground=TEXT,
                relief="flat",
                anchor="w",
                padx=20,
                pady=18,
                font=(FONT, 14, "bold"),
                cursor="hand2",
            ).pack(fill="x", pady=6)
            tk.Button(
                self.content,
                text="Daily Checklist  ›",
                command=self.show_checklist,
                bg=DAILY_DARK_GREEN,
                fg=TEXT,
                activebackground=DAILY_GREEN,
                activeforeground=BG,
                relief="flat",
                anchor="w",
                padx=20,
                pady=18,
                font=(FONT, 14, "bold"),
                cursor="hand2",
            ).pack(fill="x", pady=6)
            tk.Button(
                self.content,
                text="Tutorial  ›",
                command=self.show_tutorial,
                bg=SURFACE_LIGHT,
                fg=TEXT,
                activebackground=LINE,
                activeforeground=TEXT,
                relief="flat",
                anchor="w",
                padx=20,
                pady=18,
                font=(FONT, 14, "bold"),
                cursor="hand2",
            ).pack(fill="x", pady=6)

        footer = tk.Frame(self.content, bg=BG)
        footer.pack(fill="x", pady=(28, 14))
        self._text(
            footer,
            "Made by Josva Dalsgaard Pedersen",
            9,
            MUTED,
            bg=BG,
        ).pack(anchor="center")
        tk.Button(
            footer,
            text="Instagram: @josva_dalsgaard_pedersen",
            command=lambda: webbrowser.open(
                "https://www.instagram.com/josva_dalsgaard_pedersen/"
            ),
            bg=BG,
            fg="#7bbcff",
            activebackground=BG,
            activeforeground=TEXT,
            relief="flat",
            borderwidth=0,
            font=(FONT, 9, "underline"),
            cursor="hand2",
        ).pack(anchor="center", pady=(3, 0))

    def show_tutorial(self):
        self.current_page = "tutorial"
        self.current_category = None
        self.current_exercise = None
        self.search_frame.pack_forget()
        self._clear()
        self._back_button("Main menu", self.show_main_menu)
        self._heading(
            "How to use the tracker",
            "A quick guide to logging workouts and daily habits.",
        )

        sections = (
            (
                "Gym Logs",
                (
                    "1. Open Gym Logs, choose a workout category, then select an exercise.",
                    "2. Enter the workout date, reps, and weight in kilograms when applicable. "
                    "Leave weight blank for bodyweight-only sets.",
                    "3. For one-sided reps, enter both sides like 10/10. Otherwise enter a "
                    "whole number, such as 10.",
                    "4. Select Save workout. Your entry appears in the exercise history, "
                    "where you can edit or delete it later.",
                ),
            ),
            (
                "Daily Checklist",
                (
                    "1. Open Daily Checklist. It starts empty, so select Add a habit to "
                    "create the habits you want to track.",
                    "2. Choose Yes / No for a simple check, or a numeric minimum or maximum "
                    "if you want to track a value against a goal.",
                    "3. Pick a date in the calendar, fill in each habit, then select "
                    "Save daily check-in. Use the calendar to review or update another day.",
                ),
            ),
            (
                "Other Workouts",
                (
                    "1. Open Other Workouts and mark Easy Run, Interval Run, or Long Run "
                    "as completed. Easy and interval runs count as 5 km each.",
                    "2. Enter the long-run distance in kilometers when you mark Long Run "
                    "as completed, and enter how many gym workouts you did that week.",
                    "3. Select Save Other Workouts to save the weekly check-in.",
                    "4. To add another activity, choose Run, Bike, or Swim, enter its "
                    "distance in kilometers, then select Save extra workouts.",
                ),
            ),
        )
        for title, steps in sections:
            self._section(title)
            card = self._card(padding=13)
            card.pack(fill="x")
            for step in steps:
                self._text(
                    card,
                    step,
                    9,
                    TEXT,
                    bg=SURFACE,
                    wraplength=380,
                ).pack(anchor="w", fill="x", pady=4)

    def show_weekly_checklist(self):
        self.current_page = "weekly_checklist"
        self.current_category = None
        self.current_exercise = None
        self.search_frame.pack_forget()
        self._render_weekly_checklist()

    def _render_weekly_checklist(self):
        today = date.today()
        week_start = today - timedelta(days=today.weekday())
        week_end = week_start + timedelta(days=6)
        week_start_text = week_start.isoformat()
        values = self.store.weekly_checklist_for_week(week_start_text)
        extra_workouts = self.store.weekly_extra_workouts_for_week(
            week_start_text
        )
        self.weekly_checklist_week_start = week_start_text
        self.weekly_run_vars = {}

        self._clear()
        self._back_button("Main menu", self.show_main_menu)
        self._heading(
            "Other Workouts",
            "Week of %s - %s"
            % (week_start.strftime("%b %d"), week_end.strftime("%b %d, %Y")),
        )
        self._section("Workout check-in")
        card = self._card(color="#10251c", padding=14)
        card.pack(fill="x")

        for key, label in (
            ("easy_run", "Easy Run"),
            ("interval_run", "Interval Run"),
            ("long_run", "Long Run"),
        ):
            row = tk.Frame(card, bg="#10251c")
            row.pack(fill="x", pady=3)
            self._text(row, label, 10, TEXT, bg="#10251c").pack(side="left")
            value_var = tk.IntVar(master=self.root, value=values[key])
            button = tk.Button(
                row,
                width=8,
                relief="flat",
                padx=8,
                pady=6,
                font=(FONT, 8, "bold"),
                cursor="hand2",
            )
            self._configure_weekly_toggle_button(button, value_var.get())
            button.configure(
                command=lambda var=value_var, toggle=button:
                self._toggle_weekly_checklist_value(var, toggle)
            )
            button.pack(side="right")
            self.weekly_run_vars[key] = value_var

            if key == "long_run":
                distance_row = tk.Frame(card, bg="#10251c")
                distance_row.pack(fill="x", pady=(1, 5))
                self._text(
                    distance_row,
                    "Long Run distance (km)",
                    9,
                    MUTED,
                    bg="#10251c",
                ).pack(side="left")
                distance = values["long_run_distance"]
                distance_text = self._format_number(distance) if distance else ""
                self.weekly_long_run_distance_var = tk.StringVar(
                    master=self.root,
                    value=distance_text,
                )
                tk.Entry(
                    distance_row,
                    textvariable=self.weekly_long_run_distance_var,
                    width=8,
                    bg=BG,
                    fg=TEXT,
                    insertbackground=TEXT,
                    relief="flat",
                    justify="right",
                    font=(FONT, 10),
                    highlightthickness=1,
                    highlightbackground=LINE,
                    highlightcolor=DAILY_GREEN,
                ).pack(side="right", ipady=5)

        gym_row = tk.Frame(card, bg="#10251c")
        gym_row.pack(fill="x", pady=3)
        self._text(gym_row, "Gym workouts", 10, TEXT, bg="#10251c").pack(
            side="left"
        )
        self.weekly_gym_workouts_var = tk.StringVar(
            master=self.root,
            value=str(values["gym_workouts"]),
        )
        tk.Entry(
            gym_row,
            textvariable=self.weekly_gym_workouts_var,
            width=8,
            bg=BG,
            fg=TEXT,
            insertbackground=TEXT,
            relief="flat",
            justify="right",
            font=(FONT, 10),
            highlightthickness=1,
            highlightbackground=LINE,
            highlightcolor=DAILY_GREEN,
        ).pack(side="right", ipady=5)

        actions = tk.Frame(card, bg="#10251c")
        actions.pack(fill="x", pady=(10, 0))
        tk.Button(
            actions,
            text="Save Other Workouts",
            command=self._save_weekly_checklist,
            bg=DAILY_GREEN,
            fg=BG,
            activebackground="#76e2a8",
            activeforeground=BG,
            relief="flat",
            padx=12,
            pady=8,
            font=(FONT, 9, "bold"),
            cursor="hand2",
        ).pack(side="left")
        self.weekly_checklist_status = self._text(
            actions, "", 8, DAILY_GREEN, bg="#10251c"
        )
        self.weekly_checklist_status.pack(side="left", padx=(10, 0))
        self._render_weekly_extra_workouts(extra_workouts)
        self.weekly_summary_frame = tk.Frame(self.content, bg=BG)
        self.weekly_summary_frame.pack(fill="x")
        self._refresh_weekly_summary()

    def _render_weekly_extra_workouts(self, extra_workouts):
        self._section("Extra Workouts")
        card = self._card(color="#10251c", padding=14)
        card.pack(fill="x")
        self._text(
            card,
            "Choose an activity and enter its distance in kilometers.",
            9,
            MUTED,
            bg="#10251c",
        ).pack(anchor="w", pady=(0, 6))
        self.weekly_extra_workouts_frame = tk.Frame(card, bg="#10251c")
        self.weekly_extra_workouts_frame.pack(fill="x")
        self.weekly_extra_workout_rows = []
        for workout in extra_workouts:
            self._add_weekly_extra_workout_row(
                workout["activity"],
                self._format_number(workout["distance_km"]),
            )
        if not extra_workouts:
            self._add_weekly_extra_workout_row()
        actions = tk.Frame(card, bg="#10251c")
        actions.pack(fill="x", pady=(6, 0))
        tk.Button(
            actions,
            text="+ Add another workout",
            command=self._add_weekly_extra_workout_row,
            bg="#10251c",
            fg=DAILY_GREEN,
            activebackground="#10251c",
            activeforeground=TEXT,
            relief="flat",
            font=(FONT, 9, "bold"),
            cursor="hand2",
        ).pack(side="left")
        tk.Button(
            actions,
            text="Save extra workouts",
            command=self._save_weekly_extra_workouts,
            bg=DAILY_GREEN,
            fg=BG,
            activebackground="#76e2a8",
            activeforeground=BG,
            relief="flat",
            padx=12,
            pady=7,
            font=(FONT, 9, "bold"),
            cursor="hand2",
        ).pack(side="right")
        self.weekly_extra_workouts_status = self._text(
            card, "", 8, DAILY_GREEN, bg="#10251c"
        )
        self.weekly_extra_workouts_status.pack(anchor="w", pady=(4, 0))

    def _add_weekly_extra_workout_row(self, activity="", distance=""):
        row = tk.Frame(self.weekly_extra_workouts_frame, bg="#10251c")
        row.pack(fill="x", pady=3)
        activity_var = tk.StringVar(master=self.root, value=activity)
        ttk.Combobox(
            row,
            textvariable=activity_var,
            values=("Run", "Bike", "Swim"),
            state="readonly",
            width=8,
            font=(FONT, 9),
        ).pack(side="left")
        distance_var = tk.StringVar(master=self.root, value=distance)
        tk.Entry(
            row,
            textvariable=distance_var,
            width=8,
            bg=BG,
            fg=TEXT,
            insertbackground=TEXT,
            relief="flat",
            justify="right",
            font=(FONT, 10),
            highlightthickness=1,
            highlightbackground=LINE,
            highlightcolor=DAILY_GREEN,
        ).pack(side="left", padx=(8, 3), ipady=5)
        self._text(row, "km", 9, MUTED, bg="#10251c").pack(side="left")

        row_data = {
            "activity": activity_var,
            "distance": distance_var,
            "frame": row,
        }

        def remove_row():
            self.weekly_extra_workout_rows.remove(row_data)
            row.destroy()

        tk.Button(
            row,
            text="Remove",
            command=remove_row,
            bg=SURFACE_LIGHT,
            fg="#ff8e9b",
            activebackground=SURFACE,
            activeforeground=TEXT,
            relief="flat",
            padx=7,
            pady=5,
            font=(FONT, 8, "bold"),
            cursor="hand2",
        ).pack(side="right")
        self.weekly_extra_workout_rows.append(row_data)

    @staticmethod
    def _configure_weekly_toggle_button(button, value):
        done = bool(value)
        button.configure(
            text="Yes" if done else "No",
            bg=DAILY_DARK_GREEN if done else SURFACE_LIGHT,
            fg=DAILY_GREEN if done else MUTED,
            activebackground=DAILY_GREEN if done else LINE,
            activeforeground=BG if done else TEXT,
        )

    def _toggle_weekly_checklist_value(self, variable, button):
        variable.set(0 if variable.get() else 1)
        self._configure_weekly_toggle_button(button, variable.get())

    def _save_weekly_checklist(self):
        gym_workouts_text = self.weekly_gym_workouts_var.get().strip()
        try:
            gym_workouts = int(gym_workouts_text)
            if gym_workouts < 0:
                raise ValueError
        except ValueError:
            messagebox.showerror(
                "Invalid gym workouts",
                "Enter a whole number of zero or greater.",
                parent=self.root,
            )
            return

        values = {
            key: variable.get()
            for key, variable in self.weekly_run_vars.items()
        }
        values["gym_workouts"] = gym_workouts
        distance_text = self.weekly_long_run_distance_var.get().strip()
        try:
            long_run_distance = (
                float(distance_text.replace(",", ".")) if distance_text else 0
            )
            if not math.isfinite(long_run_distance) or long_run_distance < 0:
                raise ValueError
            if values["long_run"] and long_run_distance <= 0:
                raise ValueError
        except ValueError:
            messagebox.showerror(
                "Invalid long run distance",
                "Enter a valid distance; Long Run needs a distance above zero when marked Yes.",
                parent=self.root,
            )
            return
        values["long_run_distance"] = long_run_distance
        extra_workouts = self._collect_weekly_extra_workouts()
        if extra_workouts is None:
            return
        try:
            self.store.save_weekly_checklist(
                self.weekly_checklist_week_start,
                values,
                extra_workouts,
            )
        except sqlite3.Error as error:
            messagebox.showerror(
                "Could not save Other Workouts",
                str(error),
                parent=self.root,
            )
            return
        self._render_weekly_checklist()
        self.weekly_checklist_status.configure(text="Saved for this week.")

    def _collect_weekly_extra_workouts(self):
        extra_workouts = []
        for row in self.weekly_extra_workout_rows:
            activity = row["activity"].get().strip()
            distance_text = row["distance"].get().strip()
            if not activity and not distance_text:
                continue
            if activity not in ("Run", "Bike", "Swim"):
                messagebox.showerror(
                    "Choose an extra workout",
                    "Choose Run, Bike, or Swim for each extra workout.",
                    parent=self.root,
                )
                return None
            try:
                distance = float(distance_text.replace(",", "."))
                if not math.isfinite(distance) or distance <= 0:
                    raise ValueError
            except ValueError:
                messagebox.showerror(
                    "Invalid extra workout distance",
                    "Enter a distance greater than zero for each extra workout.",
                    parent=self.root,
                )
                return None
            extra_workouts.append((activity, distance))
        return extra_workouts

    def _save_weekly_extra_workouts(self):
        extra_workouts = self._collect_weekly_extra_workouts()
        if extra_workouts is None:
            return
        try:
            self.store.save_weekly_extra_workouts(
                self.weekly_checklist_week_start,
                extra_workouts,
            )
        except sqlite3.Error as error:
            messagebox.showerror(
                "Could not save extra workouts",
                str(error),
                parent=self.root,
            )
            return
        self.weekly_extra_workouts_status.configure(text="Saved.")
        self._refresh_weekly_summary()

    def _weekly_month_stats(self, month):
        all_rows = self.store.all_weekly_checklists()
        month_key = month.strftime("%Y-%m")
        rows = [
            row for row in all_rows
            if row["week_start"].startswith(month_key)
        ]
        extra_workouts = [
            row for row in self.store.all_weekly_extra_workouts()
            if row["week_start"].startswith(month_key)
        ]
        weekly_rows = {row["week_start"]: row for row in all_rows}

        def all_runs_completed(row):
            return row is not None and all(
                row[key] for key in ("easy_run", "interval_run", "long_run")
            )

        today = date.today()
        week_start = today - timedelta(days=today.weekday())
        if not all_runs_completed(weekly_rows.get(week_start.isoformat())):
            week_start -= timedelta(days=7)
        streak = 0
        while all_runs_completed(weekly_rows.get(week_start.isoformat())):
            streak += 1
            week_start -= timedelta(days=7)

        return {
            "rows": rows,
            "easy_runs": sum(row["easy_run"] for row in rows),
            "interval_runs": sum(row["interval_run"] for row in rows),
            "long_runs": sum(row["long_run"] for row in rows),
            "run_count": (
                sum(
                    row["easy_run"] + row["interval_run"] + row["long_run"]
                    for row in rows
                )
                + sum(
                    row["activity"] == "Run"
                    for row in extra_workouts
                )
            ),
            "gym_workouts": sum(row["gym_workouts"] for row in rows),
            "bike_count": sum(
                row["activity"] == "Bike"
                for row in extra_workouts
            ),
            "swim_count": sum(
                row["activity"] == "Swim"
                for row in extra_workouts
            ),
            "distance_km": (
                sum(self._weekly_distance_km(row) for row in rows)
                + sum(
                    row["distance_km"]
                    for row in extra_workouts
                    if row["activity"] == "Run"
                )
            ),
            "streak": streak,
            "extra_workouts": extra_workouts,
        }

    @staticmethod
    def _weekly_distance_km(row):
        fixed_distance = FIXED_RUN_DISTANCE_KM * (
            row["easy_run"] + row["interval_run"]
        )
        long_run_distance = row["long_run_distance"] if row["long_run"] else 0
        return fixed_distance + long_run_distance

    def _refresh_weekly_summary(self):
        for child in self.weekly_summary_frame.winfo_children():
            child.destroy()
        month = date.today().replace(day=1)
        month_stats = self._weekly_month_stats(month)
        self._render_weekly_monthly_stats(
            month_stats,
            month,
            parent=self.weekly_summary_frame,
        )
        self._render_weekly_charts(
            month_stats["rows"],
            month_stats["extra_workouts"],
            parent=self.weekly_summary_frame,
        )

    def _render_weekly_monthly_stats(self, stats, month, parent=None):
        parent = parent or self.content
        self._section(
            "Monthly statistics",
            month.strftime("%B %Y"),
            parent=parent,
        )
        streak_card = self._card(parent=parent, color="#10251c", padding=12)
        streak_card.pack(fill="x", pady=(0, 6))
        self._text(
            streak_card,
            "🔥 %d week streak" % stats["streak"],
            14,
            DAILY_GREEN,
            True,
            bg="#10251c",
        ).pack(anchor="w")

        distance_card = self._card(parent=parent, padding=12)
        distance_card.pack(fill="x", pady=(0, 6))
        self._text(
            distance_card,
            "%s km" % self._format_number(stats["distance_km"]),
            18,
            DAILY_GREEN,
            True,
            bg=SURFACE,
        ).pack(anchor="w")
        self._text(
            distance_card,
            "Total running distance this month",
            8,
            MUTED,
            bg=SURFACE,
        ).pack(anchor="w", pady=(3, 0))

        card = self._card(parent=parent, padding=12)
        card.pack(fill="x")
        columns = (
            ("Total runs", stats["run_count"]),
            ("Gym workouts", stats["gym_workouts"]),
            ("Bike sessions", stats["bike_count"]),
            ("Swim sessions", stats["swim_count"]),
        )
        for index, (label, value) in enumerate(columns):
            column = tk.Frame(card, bg=SURFACE)
            column.grid(row=0, column=index, sticky="ew", padx=4)
            card.columnconfigure(index, weight=1)
            self._text(column, str(value), 15, DAILY_GREEN, True, bg=SURFACE).pack(
                anchor="w"
            )
            self._text(column, label, 8, MUTED, bg=SURFACE).pack(
                anchor="w", pady=(3, 0)
            )

    def _render_weekly_charts(self, rows, extra_workouts, parent=None):
        parent = parent or self.content
        self._section("Progress charts", parent=parent)
        extra_runs_by_week = {}
        for workout in extra_workouts:
            if workout["activity"] == "Run":
                week_start = workout["week_start"]
                extra_runs_by_week[week_start] = (
                    extra_runs_by_week.get(week_start, 0)
                    + workout["distance_km"]
                )
        runs = [
            (
                row["week_start"],
                row["easy_run"] + row["interval_run"] + row["long_run"],
            )
            for row in rows
        ]
        gym_workouts = [
            (row["week_start"], row["gym_workouts"])
            for row in rows
        ]
        distance = [
            (
                row["week_start"],
                self._weekly_distance_km(row)
                + extra_runs_by_week.get(row["week_start"], 0),
            )
            for row in rows
        ]
        self._chart(
            "Runs completed each week (out of 3)",
            runs,
            accent=DAILY_GREEN,
            parent=parent,
        )
        self._chart(
            "Gym workouts each week",
            gym_workouts,
            accent=BLUE,
            parent=parent,
        )
        self._chart(
            "Running distance each week (km)",
            distance,
            accent=DAILY_GREEN,
            parent=parent,
        )

    def show_home(self):
        self.current_page = "home"
        self.current_category = None
        self.current_exercise = None
        self.search_frame.pack(fill="x", after=self.header)
        self._clear()
        self._back_button("Main menu", self.show_main_menu)
        query = self.search_var.get().strip()
        self._text(self.content, "Your training, in one place.", 11, MUTED).pack(
            anchor="w", pady=(2, 12)
        )
        summary = self._summary()
        hero = self._card(color=SURFACE, padding=16)
        hero.pack(fill="x", pady=(0, 14))
        tk.Label(
            hero,
            text="✦",
            bg=SURFACE,
            fg=BLUE,
            font=(FONT, 27, "bold"),
        ).pack(side="left", padx=(0, 14))
        summary_text = tk.Frame(hero, bg=SURFACE)
        summary_text.pack(side="left", fill="x", expand=True)
        self._text(summary_text, "%d day streak" % summary["streak"], 16, TEXT, True).pack(
            anchor="w"
        )
        self._text(
            summary_text,
            "%d workouts this month  ·  %s kg volume"
            % (summary["month_workouts"], self._format_number(summary["month_volume"])),
            9,
            MUTED,
        ).pack(anchor="w", pady=(4, 0))

        if query:
            matches = self._matching_exercises()
            self._section("Search results", "%d exercises" % len(matches))
            if not matches:
                self._text(
                    self.content, "No exercises match “%s”." % query, 10, MUTED
                ).pack(anchor="w", pady=10)
            for category, exercise in matches:
                self._exercise_button(category, exercise)
            return

        self._section("Workout categories", "%d" % len(CATEGORIES))
        category_icons = {
            "Chest": "▰",
            "Core": "◉",
            "Shoulders": "↔",
            "Arms": "↗",
            "Back": "↔",
            "Legs": "⌁",
        }
        for category, exercises in CATEGORIES.items():
            card = self._card(padding=14)
            card.pack(fill="x", pady=5)
            card.columnconfigure(1, weight=1)
            tk.Label(
                card,
                text=category_icons[category],
                bg=SURFACE,
                fg=BLUE,
                font=(FONT, 20, "bold"),
                width=3,
            ).grid(row=0, column=0, rowspan=2, sticky="w")
            self._text(card, category, 13, TEXT, True).grid(
                row=0, column=1, sticky="w"
            )
            self._text(
                card,
                "%d exercises" % len(self._exercises_for_category(category)),
                9,
                MUTED,
            ).grid(
                row=1, column=1, sticky="w", pady=(3, 0)
            )
            button = tk.Button(
                card,
                text="Open  ›",
                command=lambda name=category: self.show_category(name),
                bg=SURFACE_LIGHT,
                fg=TEXT,
                activebackground=BLUE_DARK,
                activeforeground=TEXT,
                relief="flat",
                padx=13,
                pady=9,
                font=(FONT, 9, "bold"),
                cursor="hand2",
            )
            button.grid(row=0, column=2, rowspan=2, padx=(10, 0))

    def show_checklist(self):
        self.current_page = "checklist"
        self.current_category = None
        self.current_exercise = None
        self.search_frame.pack_forget()
        self._render_checklist()

    def _render_checklist(self):
        self._clear()
        selected = self.checklist_selected_date
        selected_text = selected.isoformat()
        habits = self.store.daily_habits()
        saved_values = self.store.daily_values_for_date(selected_text)
        draft_values = self.checklist_drafts.get(selected_text, {})
        self._back_button("Main menu", self.show_main_menu)
        self._heading(
            "Daily checklist",
            "Check in for %s" % selected.strftime("%A, %B %d, %Y"),
        )

        scores = self._daily_completion_scores()
        month_stats = self._checklist_month_stats(self.checklist_month)
        hero = self._card(color="#10251c", padding=15)
        hero.pack(fill="x", pady=(2, 8))
        hero.columnconfigure(0, weight=1)
        self._text(
            hero,
            "%d day streak" % self._checklist_streak(scores),
            15,
            TEXT,
            True,
            bg="#10251c",
        ).grid(row=0, column=0, sticky="w")
        self._text(
            hero,
            "%s: %d%% average completion"
            % (
                self.checklist_month.strftime("%B"),
                round(month_stats["average"] * 100),
            ),
            9,
            DAILY_GREEN,
            True,
            bg="#10251c",
        ).grid(row=1, column=0, sticky="w", pady=(4, 0))

        self._section("Daily check-in")
        form = self._card(padding=13)
        form.pack(fill="x")
        self.checklist_value_vars = {}
        self.checklist_toggle_buttons = {}
        if not habits:
            self._text(
                form,
                "No habits yet. Add a habit to start tracking.",
                9,
                MUTED,
                bg=SURFACE,
            ).pack(anchor="w")
        for habit in habits:
            row = tk.Frame(form, bg=SURFACE)
            row.pack(fill="x", pady=5)
            info = tk.Frame(row, bg=SURFACE)
            info.pack(side="left", fill="x", expand=True)
            self._text(info, habit["name"], 10, TEXT, True, bg=SURFACE).pack(
                anchor="w"
            )
            target_text = self._habit_target_text(habit)
            if target_text:
                self._text(info, target_text, 8, MUTED, bg=SURFACE).pack(
                    anchor="w", pady=(2, 0)
                )
            draft_value = draft_values.get(habit["id"], saved_values.get(habit["id"]))
            if habit["kind"] == "binary":
                value_var = tk.IntVar(value=int(draft_value or 0))
                button = tk.Button(
                    row,
                    relief="flat",
                    padx=14,
                    pady=8,
                    width=11,
                    font=(FONT, 8, "bold"),
                    cursor="hand2",
                )
                self._configure_binary_button(button, value_var.get())
                button.configure(
                    command=lambda var=value_var, toggle=button, day=selected_text,
                    habit_id=habit["id"]: self._toggle_checklist_value(
                        var, toggle, day, habit_id
                    )
                )
                button.pack(side="right", padx=(8, 0))
                self.checklist_toggle_buttons[habit["id"]] = button
                value_var.trace_add(
                    "write",
                    lambda *_args, var=value_var, day=selected_text, habit_id=habit["id"]:
                    self._remember_checklist_value(day, habit_id, var.get()),
                )
            else:
                initial = "" if draft_value is None else self._display_daily_number(draft_value)
                value_var = tk.StringVar(value=initial)
                entry = tk.Entry(
                    row,
                    textvariable=value_var,
                    width=11,
                    bg=BG,
                    fg=TEXT,
                    insertbackground=TEXT,
                    relief="flat",
                    justify="right",
                    font=(FONT, 10),
                    highlightthickness=1,
                    highlightbackground=LINE,
                    highlightcolor=DAILY_GREEN,
                )
                entry.pack(side="right", ipady=7, padx=(8, 0))
                value_var.trace_add(
                    "write",
                    lambda *_args, var=value_var, day=selected_text, habit_id=habit["id"]:
                    self._remember_checklist_value(day, habit_id, var.get()),
                )
            self.checklist_value_vars[habit["id"]] = value_var
            tk.Button(
                row,
                text="Delete",
                command=lambda habit_id=habit["id"], name=habit["name"]:
                self._delete_daily_habit(habit_id, name),
                bg=SURFACE_LIGHT,
                fg="#ff8e9b",
                activebackground=SURFACE,
                activeforeground=TEXT,
                relief="flat",
                padx=9,
                pady=7,
                font=(FONT, 8, "bold"),
                cursor="hand2",
            ).pack(side="right", padx=(8, 0))

        if habits:
            tk.Button(
                form,
                text="Save daily check-in",
                command=self._save_checklist,
                bg=DAILY_GREEN,
                fg=BG,
                activebackground="#76e2a8",
                activeforeground=BG,
                relief="flat",
                padx=16,
                pady=11,
                font=(FONT, 10, "bold"),
                cursor="hand2",
            ).pack(fill="x", pady=(10, 4))
        tk.Button(
            self.content,
            text="+  Add a habit",
            command=self._add_daily_habit_dialog,
            bg=BG,
            fg=DAILY_GREEN,
            activebackground=BG,
            activeforeground=TEXT,
            relief="flat",
            font=(FONT, 9, "bold"),
            cursor="hand2",
        ).pack(anchor="w", pady=(8, 0))

        self._render_checklist_calendar(scores)
        self._render_checklist_statistics(month_stats)
        self._render_checklist_charts(month_stats["rows"])

    def _delete_daily_habit(self, habit_id, name):
        if not messagebox.askyesno(
            "Delete habit?",
            'Are you sure you want to delete "%s"?' % name,
            parent=self.root,
        ):
            return
        try:
            self.store.delete_daily_habit(habit_id)
        except sqlite3.Error as error:
            messagebox.showerror("Could not delete habit", str(error), parent=self.root)
            return
        for draft in self.checklist_drafts.values():
            draft.pop(habit_id, None)
        self._render_checklist()

    def _habit_target_text(self, habit):
        if habit["kind"] == "binary":
            return "Yes / No"
        target = self._display_daily_number(habit["target"])
        operator = "≥" if habit["kind"] == "minimum" else "≤"
        suffix = " " + habit["unit"] if habit["unit"] else ""
        return "Goal: %s %s%s" % (operator, target, suffix)

    @staticmethod
    def _display_daily_number(value):
        number = float(value)
        return str(int(number)) if number.is_integer() else ("%g" % number)

    def _configure_binary_button(self, button, value):
        done = bool(value)
        button.configure(
            text="DONE" if done else "NOT DONE",
            bg=DAILY_DARK_GREEN if done else SURFACE_LIGHT,
            fg=DAILY_GREEN if done else MUTED,
            activebackground=DAILY_GREEN if done else LINE,
            activeforeground=BG if done else TEXT,
        )

    def _remember_checklist_value(self, entry_date, habit_id, value):
        self.checklist_drafts.setdefault(entry_date, {})[habit_id] = value

    def _toggle_checklist_value(self, variable, button, entry_date, habit_id):
        variable.set(0 if variable.get() else 1)
        self._configure_binary_button(button, variable.get())
        self._remember_checklist_value(entry_date, habit_id, variable.get())

    def _save_checklist(self):
        entry_date = self.checklist_selected_date.isoformat()
        try:
            values = {}
            for habit in self.store.daily_habits():
                raw_value = self.checklist_value_vars[habit["id"]].get()
                if habit["kind"] != "binary" and str(raw_value).strip() == "":
                    raise ValueError("Enter a value for %s." % habit["name"])
                values[habit["id"]] = _parse_daily_value(habit, raw_value)
            self.store.save_daily_values(entry_date, values)
        except ValueError as error:
            messagebox.showerror("Check your entries", str(error), parent=self.root)
            return
        except sqlite3.Error as error:
            messagebox.showerror(
                "Could not save daily check-in", str(error), parent=self.root
            )
            return
        self.checklist_drafts.pop(entry_date, None)
        self._render_checklist()

    def _checklist_completion_scores(self, rows=None):
        rows = self.store.all_daily_entries() if rows is None else rows
        habits = {habit["id"]: habit for habit in self.store.daily_habits()}
        grouped = {}
        for row in rows:
            grouped.setdefault(row["entry_date"], []).append(row)
        scores = {}
        for entry_date, entries in grouped.items():
            successes = sum(
                1
                for entry in entries
                if _habit_goal_met(habits[entry["habit_id"]], entry["value"])
            )
            scores[entry_date] = (successes, len(entries))
        return scores

    def _daily_completion_scores(self):
        completion = self._checklist_completion_scores()
        return {
            entry_date: success / total
            for entry_date, (success, total) in completion.items()
            if total
        }

    def _checklist_streak(self, scores):
        today = date.today()
        cursor = today if scores.get(today.isoformat()) == 1 else today - timedelta(days=1)
        streak = 0
        while scores.get(cursor.isoformat()) == 1:
            streak += 1
            cursor -= timedelta(days=1)
        return streak

    def _checklist_month_stats(self, month):
        month_key = month.strftime("%Y-%m")
        all_rows = self.store.all_daily_entries()
        rows = [row for row in all_rows if row["entry_date"].startswith(month_key)]
        completion = self._checklist_completion_scores(rows)
        scores = [
            success / total for success, total in completion.values() if total
        ]
        habits = self.store.daily_habits()
        habit_stats = {}
        for habit in habits:
            matching = [
                row for row in rows if row["habit_id"] == habit["id"]
            ]
            success_count = sum(
                1
                for row in matching
                if _habit_goal_met(habit, row["value"])
            )
            habit_stats[habit["id"]] = (success_count, len(matching))
        return {
            "rows": rows,
            "dates": sorted(completion),
            "average": sum(scores) / len(scores) if scores else 0,
            "perfect_days": sum(score == 1 for score in scores),
            "habit_stats": habit_stats,
        }

    def _render_checklist_calendar(self, scores):
        self._section("Calendar", self.checklist_month.strftime("%B %Y"))
        controls = tk.Frame(self.content, bg=BG)
        controls.pack(fill="x", pady=(0, 7))
        tk.Button(
            controls,
            text="‹",
            command=lambda: self._change_checklist_month(-1),
            bg=SURFACE,
            fg=TEXT,
            activebackground=SURFACE_LIGHT,
            activeforeground=TEXT,
            relief="flat",
            width=4,
            pady=7,
            cursor="hand2",
        ).pack(side="left")
        self._text(
            controls, self.checklist_month.strftime("%B %Y"), 11, TEXT, True, bg=BG
        ).pack(side="left", expand=True)
        tk.Button(
            controls,
            text="›",
            command=lambda: self._change_checklist_month(1),
            bg=SURFACE,
            fg=TEXT,
            activebackground=SURFACE_LIGHT,
            activeforeground=TEXT,
            relief="flat",
            width=4,
            pady=7,
            cursor="hand2",
        ).pack(side="right")

        grid = self._card(padding=8)
        grid.pack(fill="x")
        for column, weekday in enumerate(("M", "T", "W", "T", "F", "S", "S")):
            grid.columnconfigure(column, weight=1)
            self._text(grid, weekday, 8, MUTED, True, bg=SURFACE).grid(
                row=0, column=column, pady=(0, 4)
            )
        weeks = calendar.Calendar(firstweekday=calendar.MONDAY).monthdayscalendar(
            self.checklist_month.year, self.checklist_month.month
        )
        for week_index, week in enumerate(weeks, start=1):
            for weekday_index, day_number in enumerate(week):
                if day_number == 0:
                    tk.Label(grid, text="", bg=SURFACE).grid(
                        row=week_index, column=weekday_index, sticky="nsew", padx=2, pady=2
                    )
                    continue
                day = date(
                    self.checklist_month.year,
                    self.checklist_month.month,
                    day_number,
                )
                day_key = day.isoformat()
                score = scores.get(day_key)
                background = self._heatmap_color(score)
                tk.Button(
                    grid,
                    text=str(day_number),
                    command=lambda selected=day: self._select_checklist_date(selected),
                    bg=background,
                    fg=TEXT,
                    activebackground=DAILY_GREEN,
                    activeforeground=BG,
                    relief="solid" if day == self.checklist_selected_date else "flat",
                    bd=1 if day == self.checklist_selected_date else 0,
                    highlightthickness=0,
                    font=(FONT, 8, "bold"),
                    cursor="hand2",
                ).grid(
                    row=week_index,
                    column=weekday_index,
                    sticky="nsew",
                    padx=2,
                    pady=2,
                    ipady=6,
                )
        self._text(
            self.content,
            "Heatmap: no check-in  ·  lower to higher completion",
            8,
            MUTED,
        ).pack(anchor="w", pady=(5, 0))

    @staticmethod
    def _heatmap_color(score):
        if score is None:
            return SURFACE_LIGHT
        if score >= 1:
            return "#23683f"
        if score >= 0.75:
            return "#2c5d3c"
        if score >= 0.5:
            return "#355443"
        if score > 0:
            return "#33424a"
        return "#3b3338"

    def _select_checklist_date(self, selected):
        self.checklist_selected_date = selected
        self.checklist_month = selected.replace(day=1)
        self._render_checklist()

    def _change_checklist_month(self, offset):
        month_index = self.checklist_month.year * 12 + self.checklist_month.month - 1 + offset
        year, month_index = divmod(month_index, 12)
        month = month_index + 1
        self.checklist_month = date(year, month, 1)
        self.checklist_selected_date = self.checklist_month
        self._render_checklist()

    def _render_checklist_statistics(self, stats):
        self._section("Monthly statistics", "%s" % self.checklist_month.strftime("%B"))
        card = self._card(padding=12)
        card.pack(fill="x")
        summary_row = tk.Frame(card, bg=SURFACE)
        summary_row.pack(fill="x")
        columns = (
            ("Check-in days", str(len(stats["dates"]))),
            ("Average", "%d%%" % round(stats["average"] * 100)),
            ("Perfect days", str(stats["perfect_days"])),
        )
        for index, (label, value) in enumerate(columns):
            column = tk.Frame(summary_row, bg=SURFACE)
            column.grid(row=0, column=index, sticky="ew", padx=4)
            summary_row.columnconfigure(index, weight=1)
            self._text(column, value, 15, DAILY_GREEN, True, bg=SURFACE).pack(
                anchor="w"
            )
            self._text(column, label, 8, MUTED, bg=SURFACE).pack(
                anchor="w", pady=(3, 0)
            )
        for habit in self.store.daily_habits():
            successes, attempts = stats["habit_stats"][habit["id"]]
            percent = round(successes / attempts * 100) if attempts else 0
            row = tk.Frame(card, bg=SURFACE)
            row.pack(fill="x", pady=(10, 0))
            self._text(row, habit["name"], 9, TEXT, bg=SURFACE).pack(side="left")
            self._text(
                row,
                "%d/%d · %d%%" % (successes, attempts, percent),
                9,
                DAILY_GREEN if attempts else MUTED,
                True,
                bg=SURFACE,
            ).pack(side="right")

    def _render_checklist_charts(self, rows):
        self._section("Progress charts")
        numeric_habits = {}
        for row in rows:
            if row["kind"] != "binary":
                numeric_habits.setdefault(row["name"], []).append(
                    (row["entry_date"], row["value"])
                )
        for name, points in numeric_habits.items():
            self._chart(name, points, accent=DAILY_GREEN)
        daily_scores = self._checklist_completion_scores(rows)
        completion = [
            (
                entry_date,
                successes / total * 100,
            )
            for entry_date, (successes, total) in sorted(daily_scores.items())
            if total
        ]
        self._chart("Daily completion score (%)", completion, accent=DAILY_GREEN)

    def _add_daily_habit_dialog(self):
        dialog = tk.Toplevel(self.root)
        dialog.title("Add a habit")
        dialog.geometry("360x410")
        dialog.resizable(False, False)
        dialog.configure(bg=BG)
        dialog.transient(self.root)
        dialog.grab_set()
        panel = tk.Frame(dialog, bg=BG, padx=22, pady=18)
        panel.pack(fill="both", expand=True)
        self._text(panel, "Add a habit", 18, TEXT, True, bg=BG).pack(
            anchor="w", pady=(0, 12)
        )
        name_var = tk.StringVar()
        kind_var = tk.StringVar(value="Yes / No")
        target_var = tk.StringVar()
        unit_var = tk.StringVar()

        def field(label, variable, parent=panel):
            self._text(parent, label, 9, MUTED, True, bg=BG).pack(
                anchor="w", pady=(7, 4)
            )
            entry = tk.Entry(
                parent,
                textvariable=variable,
                bg=SURFACE,
                fg=TEXT,
                insertbackground=TEXT,
                relief="flat",
                font=(FONT, 10),
                highlightthickness=1,
                highlightbackground=LINE,
                highlightcolor=DAILY_GREEN,
            )
            entry.pack(fill="x", ipady=7)
            return entry

        field("Habit name", name_var)
        self._text(panel, "Tracking type", 9, MUTED, True, bg=BG).pack(
            anchor="w", pady=(10, 4)
        )
        kind_combo = ttk.Combobox(
            panel,
            textvariable=kind_var,
            values=("Yes / No", "Number - minimum", "Number - maximum"),
            state="readonly",
            font=(FONT, 10),
        )
        kind_combo.pack(fill="x", ipady=4)
        target_entry = field("Goal target (numeric habits)", target_var)
        field("Unit (optional)", unit_var)

        def update_target(*_args):
            if kind_var.get() == "Yes / No":
                target_entry.configure(state="disabled")
                target_var.set("")
            else:
                target_entry.configure(state="normal")
                if not target_var.get():
                    target_var.set("8" if kind_var.get() == "Number - minimum" else "0")

        kind_var.trace_add("write", update_target)
        update_target()

        def save_habit():
            name = name_var.get().strip()
            if not name:
                messagebox.showerror("Missing name", "Enter a habit name.", parent=dialog)
                return
            if any(
                habit["name"].casefold() == name.casefold()
                for habit in self.store.daily_habits()
            ):
                messagebox.showerror(
                    "Habit already exists",
                    "Choose a name that is not already in your checklist.",
                    parent=dialog,
                )
                return
            try:
                selected_kind = kind_var.get()
                if selected_kind == "Yes / No":
                    kind, target = "binary", None
                else:
                    target = float(target_var.get().strip().replace(",", "."))
                    if not math.isfinite(target) or target < 0:
                        raise ValueError("The goal must be zero or greater.")
                    kind = (
                        "minimum"
                        if selected_kind == "Number - minimum"
                        else "maximum"
                    )
            except ValueError as error:
                messagebox.showerror("Invalid goal", str(error), parent=dialog)
                return
            try:
                self.store.add_daily_habit(
                    name, kind, target, unit_var.get().strip()
                )
            except sqlite3.Error as error:
                messagebox.showerror("Could not add habit", str(error), parent=dialog)
                return
            dialog.destroy()
            self._render_checklist()

        tk.Button(
            panel,
            text="Add habit",
            command=save_habit,
            bg=DAILY_GREEN,
            fg=BG,
            activebackground="#76e2a8",
            activeforeground=BG,
            relief="flat",
            pady=10,
            font=(FONT, 10, "bold"),
            cursor="hand2",
        ).pack(fill="x", pady=(16, 0))

    def export_checklist_data(self):
        path = filedialog.asksaveasfilename(
            parent=self.root,
            title="Export daily checklist",
            defaultextension=".json",
            filetypes=[
                ("JSON file", "*.json"),
                ("Excel workbook", "*.xlsx"),
            ],
            initialfile="daily-checklist.json",
        )
        if not path:
            return
        habits = self.store.daily_habits()
        grouped = {}
        for row in self.store.all_daily_entries():
            grouped.setdefault(row["entry_date"], {})[row["name"]] = row["value"]
        try:
            if Path(path).suffix.lower() == ".xlsx":
                headers = ["Date"] + [habit["name"] for habit in habits]
                rows = []
                for entry_date, values in sorted(grouped.items()):
                    rows.append(
                        [entry_date]
                        + [
                            self._plain_daily_number(values.get(habit["name"]))
                            for habit in habits
                        ]
                    )
                export_daily_xlsx(path, headers, rows)
            else:
                payload = {
                    "habits": [
                        {
                            "name": habit["name"],
                            "kind": habit["kind"],
                            "target": habit["target"],
                            "unit": habit["unit"],
                        }
                        for habit in habits
                    ],
                    "entries": [
                        {
                            "date": entry_date,
                            "values": {
                                name: self._plain_daily_number(value)
                                for name, value in values.items()
                            },
                        }
                        for entry_date, values in sorted(grouped.items())
                    ],
                }
                with open(path, "w", encoding="utf-8") as target:
                    json.dump(payload, target, ensure_ascii=False, indent=2)
        except (OSError, zipfile.BadZipFile) as error:
            messagebox.showerror("Export failed", str(error), parent=self.root)
            return
        messagebox.showinfo(
            "Export complete",
            "Exported %d daily check-ins." % len(grouped),
            parent=self.root,
        )

    def import_checklist_data(self):
        path = filedialog.askopenfilename(
            parent=self.root,
            title="Import daily checklist",
            filetypes=[
                ("JSON or Excel", "*.json *.xlsx"),
                ("JSON file", "*.json"),
                ("Excel workbook", "*.xlsx"),
            ],
        )
        if not path:
            return
        try:
            imported = import_daily_records(path, self.store.daily_habits())
            if not imported:
                raise ValueError("The selected file contains no checklist values.")
            self.store.import_daily_values(imported)
        except (
            OSError,
            ValueError,
            json.JSONDecodeError,
            zipfile.BadZipFile,
            ET.ParseError,
        ) as error:
            messagebox.showerror("Import failed", str(error), parent=self.root)
            return
        imported_dates = {row[0] for row in imported}
        self.checklist_drafts.clear()
        messagebox.showinfo(
            "Import complete",
            "Imported values for %d dates." % len(imported_dates),
            parent=self.root,
        )
        self._render_checklist()

    @staticmethod
    def _plain_daily_number(value):
        if value is None:
            return None
        number = float(value)
        return int(number) if number.is_integer() else number

    def _summary(self):
        today = date.today()
        rows = self.store.all_workouts()
        training_dates = sorted({row["workout_date"] for row in rows})
        if training_dates:
            latest = date.fromisoformat(training_dates[-1])
            cursor = today if today.isoformat() in training_dates else today - timedelta(days=1)
            streak = 0
            while cursor.isoformat() in training_dates:
                streak += 1
                cursor -= timedelta(days=1)
            if latest < today - timedelta(days=1):
                streak = 0
        else:
            streak = 0
        month_rows = [
            row for row in rows if row["workout_date"][:7] == today.strftime("%Y-%m")
        ]
        weekly_workouts = 0
        if self.include_daily_checklist:
            month_key = today.strftime("%Y-%m")
            weekly_workouts = sum(
                row["gym_workouts"]
                + row["easy_run"]
                + row["interval_run"]
                + row["long_run"]
                for row in self.store.all_weekly_checklists()
                if row["week_start"].startswith(month_key)
            )
            weekly_workouts += sum(
                row["activity"] in ("Run", "Bike", "Swim")
                for row in self.store.all_weekly_extra_workouts()
                if row["week_start"].startswith(month_key)
            )
        month_volume = sum(
            (row["weight"] or 0) * _reps_for_volume(row["reps"])
            for row in month_rows
            if row["weight"] is not None
        )
        return {
            "streak": streak,
            "month_workouts": weekly_workouts,
            "month_volume": month_volume,
        }

    def _exercise_button(self, category, exercise):
        card = self._card(padding=12)
        card.pack(fill="x", pady=4)
        card.columnconfigure(0, weight=1)
        self._text(card, exercise, 11, TEXT, True).grid(row=0, column=0, sticky="w")
        self._text(card, category, 9, MUTED).grid(
            row=1, column=0, sticky="w", pady=(3, 0)
        )
        tk.Button(
            card,
            text="Open  ›",
            command=lambda c=category, e=exercise: self.show_exercise(c, e),
            bg=SURFACE_LIGHT,
            fg=TEXT,
            activebackground=BLUE_DARK,
            activeforeground=TEXT,
            relief="flat",
            padx=13,
            pady=8,
            font=(FONT, 9, "bold"),
            cursor="hand2",
        ).grid(row=0, column=1, rowspan=2, padx=(8, 0))
        tk.Button(
            card,
            text="Delete",
            command=lambda c=category, e=exercise: self._confirm_delete_exercise(
                c, e
            ),
            bg=SURFACE,
            fg="#ff8e9b",
            activebackground=SURFACE_LIGHT,
            activeforeground=TEXT,
            relief="flat",
            padx=10,
            pady=8,
            font=(FONT, 8, "bold"),
            cursor="hand2",
        ).grid(row=0, column=2, rowspan=2, padx=(6, 0))

    def show_category(self, category):
        self.current_page = "category"
        self.current_category = category
        self.current_exercise = None
        self.search_frame.pack_forget()
        self._clear()
        self._back_button("All workout categories", self.show_home)
        exercises = self._exercises_for_category(category)
        self._heading(category, "%d exercises" % len(exercises))
        if category == "Arms":
            grouped_exercises = set()
            for subcategory, names in ARM_SUBCATEGORIES.items():
                self._section(subcategory)
                for exercise in exercises:
                    if exercise in names:
                        self._exercise_button(category, exercise)
                        grouped_exercises.add(exercise)
            other_exercises = [
                exercise for exercise in exercises if exercise not in grouped_exercises
            ]
            if other_exercises:
                self._section("Other")
                for exercise in other_exercises:
                    self._exercise_button(category, exercise)
        else:
            for exercise in exercises:
                self._exercise_button(category, exercise)
        tk.Button(
            self.content,
            text="Add exercise",
            command=lambda name=category: self._open_add_exercise_dialog(name),
            bg=BLUE_DARK,
            fg=TEXT,
            activebackground=BLUE,
            activeforeground=TEXT,
            relief="flat",
            padx=14,
            pady=11,
            font=(FONT, 10, "bold"),
            cursor="hand2",
        ).pack(fill="x", pady=(10, 18))

    def _confirm_delete_exercise(self, category, exercise):
        if not messagebox.askyesno(
            "Delete exercise?",
            'Are you sure you want to delete "%s"?\n\n'
            "All workout history for this exercise will also be permanently deleted."
            % exercise,
            parent=self.root,
        ):
            return
        try:
            self.store.delete_exercise(category, exercise)
        except (ValueError, sqlite3.Error) as error:
            messagebox.showerror(
                "Could not delete exercise", str(error), parent=self.root
            )
            return
        self.show_category(category)

    def _open_add_exercise_dialog(self, category):
        dialog = tk.Toplevel(self.root)
        dialog.title("Add exercise")
        dialog.configure(bg=BG)
        dialog.resizable(False, False)
        dialog.transient(self.root)
        dialog.geometry("350x205")

        card = self._card(parent=dialog, padding=16)
        card.pack(fill="both", expand=True, padx=14, pady=14)
        self._text(card, "Add exercise to %s" % category, 14, TEXT, True).pack(
            anchor="w", pady=(0, 12)
        )
        self._text(card, "Exercise name", 9, MUTED, True, bg=SURFACE).pack(
            anchor="w", pady=(0, 5)
        )
        name_var = tk.StringVar()
        entry = tk.Entry(
            card,
            textvariable=name_var,
            bg=BG,
            fg=TEXT,
            insertbackground=TEXT,
            relief="flat",
            font=(FONT, 11),
            highlightthickness=1,
            highlightbackground=LINE,
            highlightcolor=BLUE,
        )
        entry.pack(fill="x", ipady=8, pady=(0, 12))

        actions = tk.Frame(card, bg=SURFACE)
        actions.pack(fill="x")
        tk.Button(
            actions,
            text="Cancel",
            command=dialog.destroy,
            bg=SURFACE_LIGHT,
            fg=TEXT,
            activebackground=LINE,
            activeforeground=TEXT,
            relief="flat",
            padx=14,
            pady=8,
            font=(FONT, 9, "bold"),
            cursor="hand2",
        ).pack(side="right")

        def save_exercise():
            try:
                self.store.add_custom_exercise(category, name_var.get())
            except ValueError as error:
                messagebox.showwarning(
                    "Check exercise name", str(error), parent=dialog
                )
                return
            except sqlite3.Error as error:
                messagebox.showerror(
                    "Could not add exercise", str(error), parent=dialog
                )
                return
            dialog.destroy()
            self.show_category(category)

        tk.Button(
            actions,
            text="Add exercise",
            command=save_exercise,
            bg=BLUE,
            fg=TEXT,
            activebackground="#2471e8",
            activeforeground=TEXT,
            relief="flat",
            padx=14,
            pady=8,
            font=(FONT, 9, "bold"),
            cursor="hand2",
        ).pack(side="right", padx=(0, 7))
        dialog.bind("<Return>", lambda _event: save_exercise())
        dialog.grab_set()
        entry.focus_set()

    def _back_button(self, text, command):
        tk.Button(
            self.content,
            text="‹  " + text,
            command=command,
            bg=BG,
            fg=BLUE,
            activebackground=BG,
            activeforeground=TEXT,
            relief="flat",
            font=(FONT, 9, "bold"),
            cursor="hand2",
        ).pack(anchor="w", pady=(0, 5))

    def show_exercise(self, category, exercise):
        self.current_page = "exercise"
        self.current_category = category
        self.current_exercise = exercise
        self.editing_id = None
        self.search_frame.pack_forget()
        self._render_exercise()

    def _render_exercise(self):
        exercise = self.current_exercise
        history = self.store.history(exercise)
        self._clear()
        self._back_button(
            self.current_category,
            lambda: self.show_category(self.current_category),
        )
        self._heading(exercise, self.current_category)

        last_card = self._card(color=SURFACE, padding=15)
        last_card.pack(fill="x", pady=(3, 6))
        self._text(last_card, "LAST WORKOUT", 8, MUTED, True, bg=SURFACE).pack(
            anchor="w"
        )
        if history:
            last = history[0]
            if exercise == "Muscle Up":
                description = "%s  ·  %s reps" % (
                    last["band"],
                    _display_reps(last["reps"]),
                )
            elif exercise == "Archer Pushups":
                description = "%s reps" % _display_reps(last["reps"])
            elif exercise in ADDITIONAL_WEIGHT_EXERCISES:
                added = last["weight"] or 0
                load = "Bodyweight" if not added else "Bodyweight + %s kg" % self._format_number(added)
                description = "%s  ·  %s reps" % (load, _display_reps(last["reps"]))
            else:
                description = "%s kg  ·  %s reps" % (
                    self._format_number(last["weight"] or 0),
                    _display_reps(last["reps"]),
                )
            self._text(last_card, description, 17, TEXT, True, bg=SURFACE).pack(
                anchor="w", pady=(6, 2)
            )
            self._text(last_card, last["workout_date"], 9, MUTED, bg=SURFACE).pack(
                anchor="w"
            )
        else:
            self._text(last_card, "No workouts logged yet.", 13, TEXT, True, bg=SURFACE).pack(
                anchor="w", pady=(7, 0)
            )

        self._section("New workout" if self.editing_id is None else "Edit workout")
        self._build_entry_form()
        self._build_chart_section(history)
        self._build_history(history)

    def _build_entry_form(self):
        self.form_card = self._card(padding=15)
        self.form_card.pack(fill="x")
        exercise = self.current_exercise
        latest = self.store.history(exercise)
        initial = latest[0] if latest else None
        self.date_var = tk.StringVar(value=date.today().isoformat())
        self.reps_var = tk.StringVar()
        self.weight_var = tk.StringVar()
        self.band_var = tk.StringVar(value=BANDS[0])
        if self.editing_id is not None:
            row = next((entry for entry in latest if entry["id"] == self.editing_id), None)
            if row:
                self.date_var.set(row["workout_date"])
                self.reps_var.set(str(row["reps"]))
                self.weight_var.set(
                    "" if row["weight"] is None else self._format_number(row["weight"])
                )
                self.band_var.set(row["band"] or BANDS[0])
        elif initial:
            self.reps_var.set("")
            if initial["weight"] is not None:
                self.weight_var.set(self._format_number(initial["weight"]))
            if initial["band"]:
                self.band_var.set(initial["band"])

        self._field_label("Date (YYYY-MM-DD)")
        self._entry(self.date_var)
        if exercise == "Muscle Up":
            self._field_label("Band color")
            combo = ttk.Combobox(
                self.form_card,
                textvariable=self.band_var,
                values=BANDS,
                state="readonly",
                font=(FONT, 11),
            )
            combo.pack(fill="x", pady=(0, 10), ipady=5)
        elif exercise not in ("Archer Pushups",):
            label = (
                "Additional weight (kg, optional)"
                if exercise in ADDITIONAL_WEIGHT_EXERCISES
                else "Weight (kg, optional)"
            )
            self._field_label(label)
            self._entry(self.weight_var)
        self._field_label("Reps (or e.g. 10/10)")
        self._entry(self.reps_var)
        actions = tk.Frame(self.form_card, bg=SURFACE)
        actions.pack(fill="x", pady=(6, 0))
        tk.Button(
            actions,
            text="Update workout" if self.editing_id is not None else "Save workout",
            command=self._save_form,
            bg=BLUE,
            fg=TEXT,
            activebackground="#2471e8",
            activeforeground=TEXT,
            relief="flat",
            padx=17,
            pady=11,
            font=(FONT, 10, "bold"),
            cursor="hand2",
        ).pack(side="left", fill="x", expand=True)
        if self.editing_id is not None:
            tk.Button(
                actions,
                text="Cancel",
                command=self._cancel_edit,
                bg=SURFACE_LIGHT,
                fg=TEXT,
                activebackground=LINE,
                activeforeground=TEXT,
                relief="flat",
                padx=14,
                pady=11,
                font=(FONT, 9, "bold"),
                cursor="hand2",
            ).pack(side="left", padx=(8, 0))

    def _field_label(self, label):
        self._text(self.form_card, label, 9, MUTED, True, bg=SURFACE).pack(
            anchor="w", pady=(4, 5)
        )

    def _entry(self, variable):
        entry = tk.Entry(
            self.form_card,
            textvariable=variable,
            bg=BG,
            fg=TEXT,
            insertbackground=TEXT,
            relief="flat",
            font=(FONT, 11),
            highlightthickness=1,
            highlightbackground=LINE,
            highlightcolor=BLUE,
        )
        entry.pack(fill="x", ipady=9, pady=(0, 9))
        return entry

    def _save_form(self):
        try:
            workout_date = _date_value(self.date_var.get())
            reps = _parse_reps(self.reps_var.get())
            exercise = self.current_exercise
            weight = None
            band = None
            if exercise == "Muscle Up":
                band = self.band_var.get()
                if band not in BANDS:
                    raise ValueError("Choose a valid resistance band.")
            elif exercise not in ("Archer Pushups",):
                weight = _number_from_text(self.weight_var.get())
                if not math.isfinite(weight) or weight < 0:
                    raise ValueError("Weight must be zero or greater.")
        except ValueError as error:
            messagebox.showerror("Check your workout", str(error), parent=self.root)
            return
        try:
            self.store.save(
                self.current_category,
                self.current_exercise,
                workout_date,
                weight,
                reps,
                band,
                self.editing_id,
            )
        except sqlite3.Error as error:
            messagebox.showerror("Could not save workout", str(error), parent=self.root)
            return
        self.editing_id = None
        self._render_exercise()

    def _cancel_edit(self):
        self.editing_id = None
        self._render_exercise()

    def _build_chart_section(self, history):
        self._section("Progress")
        reverse_history = list(reversed(history))
        if self.current_exercise == "Muscle Up":
            charts = [
                (
                    "Band resistance",
                    [(row["workout_date"], BAND_LEVEL.get(row["band"], 0)) for row in reverse_history],
                    "Band level: Yellow → Red → Black → Bodyweight",
                ),
                (
                    "Reps",
                    [
                        (row["workout_date"], _reps_for_chart(row["reps"]))
                        for row in reverse_history
                    ],
                    None,
                ),
            ]
        elif self.current_exercise == "Archer Pushups":
            charts = [
                ("Weight", [], "This exercise is tracked by reps only."),
                (
                    "Reps",
                    [
                        (row["workout_date"], _reps_for_chart(row["reps"]))
                        for row in reverse_history
                    ],
                    None,
                ),
            ]
        else:
            charts = [
                (
                    (
                        "Additional weight"
                        if self.current_exercise in ADDITIONAL_WEIGHT_EXERCISES
                        else "Weight"
                    ),
                    [
                        (row["workout_date"], row["weight"] or 0)
                        for row in reverse_history
                    ],
                    None,
                ),
                (
                    "Reps",
                    [
                        (row["workout_date"], _reps_for_chart(row["reps"]))
                        for row in reverse_history
                    ],
                    None,
                ),
            ]
        for title, points, note in charts:
            self._chart(title, points, note)
        if self.current_exercise == "Muscle Up":
            self._chart(
                "Estimated 1RM",
                [],
                "Not applicable for band-resistance workouts.",
            )
        elif self.current_exercise == "Archer Pushups":
            self._chart(
                "Estimated 1RM",
                [],
                "This exercise is tracked by reps only.",
            )
        else:
            self._chart(
                (
                    "Estimated 1RM (added load)"
                    if self.current_exercise in ADDITIONAL_WEIGHT_EXERCISES
                    else "Estimated 1RM"
                ),
                [
                    (
                        row["workout_date"],
                        (row["weight"] or 0)
                        * (1 + _reps_for_chart(row["reps"]) / 30),
                    )
                    for row in reverse_history
                ],
                (
                    "Estimate uses additional weight only; bodyweight is not included."
                    if self.current_exercise in ADDITIONAL_WEIGHT_EXERCISES
                    else None
                ),
            )
        if history:
            first = history[-1]
            last = history[0]
            if (
                first["weight"] is not None
                and last["weight"] is not None
                and first["weight"] > 0
            ):
                change = ((last["weight"] - first["weight"]) / first["weight"]) * 100
                self._text(
                    self.content,
                    "Weight change since first log: %+.1f%%" % change,
                    9,
                    GREEN if change >= 0 else MUTED,
                ).pack(anchor="w", pady=(2, 0))

    def _chart(self, title, points, note=None, accent=BLUE, parent=None):
        card = self._card(parent=parent, padding=12)
        card.pack(fill="x", pady=5)
        self._text(card, title, 11, TEXT, True, bg=SURFACE).pack(anchor="w")
        if note:
            self._text(card, note, 8, MUTED, bg=SURFACE).pack(
                anchor="w", pady=(3, 2)
            )
        chart = tk.Canvas(
            card, height=160, bg=SURFACE, highlightthickness=0, borderwidth=0
        )
        chart.pack(fill="x", pady=(4, 0))
        chart.bind(
            "<Configure>",
            lambda event, canvas=chart, data=points, heading=title, color=accent: self._draw_chart(
                canvas, event.width, event.height, data, heading, color
            ),
        )
        chart.after(
            80,
            lambda canvas=chart, heading=title, data=points, color=accent: self._draw_chart(
                canvas, max(canvas.winfo_width(), 280), 160, data, heading, color
            ),
        )

    def _draw_chart(self, canvas, width, height, points, title, accent=BLUE):
        canvas.delete("all")
        left, right, top, bottom = 42, width - 12, 12, height - 27
        if not points:
            canvas.create_text(
                width / 2,
                height / 2,
                text="No data yet",
                fill=MUTED,
                font=(FONT, 9),
            )
            return
        values = [point[1] for point in points]
        low, high = min(values), max(values)
        if low == high:
            padding = max(abs(low) * 0.15, 1)
            low -= padding
            high += padding
        else:
            padding = (high - low) * 0.15
            low -= padding
            high += padding
        for grid_index in range(4):
            fraction = grid_index / 3
            y = top + (bottom - top) * fraction
            value = high - (high - low) * fraction
            canvas.create_line(left, y, right, y, fill=LINE, dash=(2, 4))
            canvas.create_text(
                left - 6,
                y,
                text=self._format_number(value),
                fill=MUTED,
                anchor="e",
                font=(FONT, 7),
            )
        positions = []
        for index, (workout_date, value) in enumerate(points):
            x = (
                left
                if len(points) == 1
                else left + (right - left) * index / (len(points) - 1)
            )
            y = bottom - (value - low) / (high - low) * (bottom - top)
            positions.append((x, y))
        if len(positions) > 1:
            for first, second in zip(positions, positions[1:]):
                canvas.create_line(
                    first[0], first[1], second[0], second[1], fill=accent, width=2
                )
        for position in positions:
            canvas.create_oval(
                position[0] - 3,
                position[1] - 3,
                position[0] + 3,
                position[1] + 3,
                fill=accent,
                outline=TEXT,
                width=1,
            )
        for index in sorted({0, len(points) // 2, len(points) - 1}):
            x = positions[index][0]
            anchor = "w" if index == 0 else "e" if index == len(points) - 1 else "center"
            canvas.create_text(
                x,
                height - 8,
                text=points[index][0][5:],
                fill=MUTED,
                anchor=anchor,
                font=(FONT, 7),
            )

    def _build_history(self, history):
        self._section("Workout history", "%d entries" % len(history))
        if not history:
            self._text(
                self.content,
                "Your saved workouts will appear here, newest first.",
                10,
                MUTED,
            ).pack(anchor="w", pady=(2, 18))
            return
        for row in history:
            card = self._card(padding=12)
            card.pack(fill="x", pady=4)
            if self.current_exercise == "Muscle Up":
                details = "%s  ·  %s reps" % (
                    row["band"],
                    _display_reps(row["reps"]),
                )
            elif self.current_exercise == "Archer Pushups":
                details = "%s reps" % _display_reps(row["reps"])
            elif self.current_exercise in ADDITIONAL_WEIGHT_EXERCISES:
                added = row["weight"] or 0
                load = "Bodyweight" if not added else "Bodyweight + %s kg" % self._format_number(added)
                details = "%s  ·  %s reps" % (load, _display_reps(row["reps"]))
            else:
                details = "%s kg  ·  %s reps" % (
                    self._format_number(row["weight"] or 0),
                    _display_reps(row["reps"]),
                )
            info = tk.Frame(card, bg=SURFACE)
            info.pack(fill="x")
            self._text(info, row["workout_date"], 9, MUTED, bg=SURFACE).pack(side="left")
            self._text(info, details, 10, TEXT, True, bg=SURFACE).pack(side="right")
            actions = tk.Frame(card, bg=SURFACE)
            actions.pack(fill="x", pady=(8, 0))
            tk.Button(
                actions,
                text="Edit",
                command=lambda workout_id=row["id"]: self._edit_workout(workout_id),
                bg=SURFACE_LIGHT,
                fg=TEXT,
                activebackground=BLUE_DARK,
                activeforeground=TEXT,
                relief="flat",
                padx=12,
                pady=6,
                font=(FONT, 8, "bold"),
                cursor="hand2",
            ).pack(side="left")
            tk.Button(
                actions,
                text="Delete",
                command=lambda workout_id=row["id"]: self._delete_workout(workout_id),
                bg=SURFACE,
                fg="#ff8e9b",
                activebackground=SURFACE_LIGHT,
                activeforeground=TEXT,
                relief="flat",
                padx=12,
                pady=6,
                font=(FONT, 8, "bold"),
                cursor="hand2",
            ).pack(side="left", padx=(7, 0))

    def _edit_workout(self, workout_id):
        self.editing_id = workout_id
        self._render_exercise()
        self.canvas.yview_moveto(0)

    def _delete_workout(self, workout_id):
        if not messagebox.askyesno(
            "Delete workout?",
            "This workout entry will be permanently deleted.",
            parent=self.root,
        ):
            return
        try:
            self.store.delete(workout_id)
        except sqlite3.Error as error:
            messagebox.showerror("Could not delete workout", str(error), parent=self.root)
            return
        self._render_exercise()

    def export_data(self):
        path = filedialog.asksaveasfilename(
            parent=self.root,
            title="Export workout data",
            defaultextension=".xlsx",
            filetypes=[
                ("Excel workbook", "*.xlsx"),
                ("CSV file", "*.csv"),
            ],
            initialfile="workout-history.xlsx",
        )
        if not path:
            return
        workouts = self.store.all_workouts()
        try:
            if Path(path).suffix.lower() == ".csv":
                with open(path, "w", encoding="utf-8-sig", newline="") as target:
                    writer = csv.writer(target)
                    writer.writerow(EXCEL_HEADERS)
                    for workout in workouts:
                        writer.writerow(
                            (
                                workout["workout_date"],
                                workout["category"],
                                workout["exercise"],
                                workout["weight"],
                                workout["reps"],
                                workout["band"],
                            )
                        )
            else:
                export_xlsx(path, workouts)
        except (OSError, zipfile.BadZipFile) as error:
            messagebox.showerror("Export failed", str(error), parent=self.root)
            return
        messagebox.showinfo(
            "Export complete",
            "Exported %d workout entries." % len(workouts),
            parent=self.root,
        )

    def import_data(self):
        path = filedialog.askopenfilename(
            parent=self.root,
            title="Import workout data",
            filetypes=[
                ("Excel or CSV", "*.xlsx *.csv"),
                ("Excel workbook", "*.xlsx"),
                ("CSV file", "*.csv"),
            ],
        )
        if not path:
            return
        try:
            rows = import_records(
                path,
                allow_custom=True,
            )
            if rows:
                self.store.insert_many(rows)
        except (OSError, ValueError, zipfile.BadZipFile, ET.ParseError) as error:
            messagebox.showerror("Import failed", str(error), parent=self.root)
            return
        messagebox.showinfo(
            "Import complete",
            "Imported %d workout entries." % len(rows),
            parent=self.root,
        )
        if self.current_page == "home":
            self.show_home()
        elif self.current_page == "exercise":
            self._render_exercise()

    @staticmethod
    def _format_number(number):
        return ("%g" % number)

    def _close(self):
        if self.closed:
            return
        self.closed = True
        self.store.close()
        self.root.destroy()


def main():
    root = tk.Tk()
    WorkoutTracker(root)
    root.mainloop()


if __name__ == "__main__":
    main()