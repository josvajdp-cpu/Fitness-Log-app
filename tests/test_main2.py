import importlib.util
import tempfile
import unittest
from pathlib import Path


APP_PATH = Path(__file__).resolve().parents[1] / "Main2.py"
SPEC = importlib.util.spec_from_file_location("fitness_tracker_main", APP_PATH)
MAIN = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(MAIN)


class WorkoutStoreTests(unittest.TestCase):
    def test_database_schema_and_crud_round_trip(self):
        with tempfile.TemporaryDirectory() as temporary_directory:
            database_path = Path(temporary_directory) / "test.sqlite3"
            store = MAIN.WorkoutStore(database_path, include_daily_checklist=True)
            try:
                store.insert_many(
                    [
                        ("2026-12-11", "Chest", "Barbell Bench Press", 80.0, "8", None),
                    ]
                )
                workouts = store.all_workouts()
                self.assertEqual(len(workouts), 1)
                self.assertEqual(workouts[0]["exercise"], "Barbell Bench Press")
                store.delete(workouts[0]["id"])
                self.assertEqual(store.all_workouts(), [])
            finally:
                store.close()

    def test_custom_exercise_validation(self):
        with tempfile.TemporaryDirectory() as temporary_directory:
            database_path = Path(temporary_directory) / "test.sqlite3"
            store = MAIN.WorkoutStore(database_path, include_daily_checklist=False)
            try:
                with self.assertRaises(ValueError):
                    store.add_custom_exercise("Invalid", "New Exercise")
                with self.assertRaises(ValueError):
                    store.add_custom_exercise("Chest", "")
                self.assertEqual(
                    store.add_custom_exercise("Chest", "Cable Bench Press"),
                    "Cable Bench Press",
                )
            finally:
                store.close()


class ImportExportTests(unittest.TestCase):
    def test_csv_round_trip(self):
        with tempfile.TemporaryDirectory() as temporary_directory:
            csv_path = Path(temporary_directory) / "workouts.csv"
            csv_path.write_text(
                "Date,Category,Exercise,Weight,Reps,Band\n"
                "2026-12-11,Chest,Barbell Bench Press,80,8,\n",
                encoding="utf-8",
            )
            rows = MAIN.import_records(csv_path, allow_custom=True)
            self.assertEqual(len(rows), 1)
            self.assertEqual(rows[0][2], "Barbell Bench Press")


if __name__ == "__main__":
    unittest.main()
