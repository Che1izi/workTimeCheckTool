import json
import tempfile
import unittest
from datetime import date, time
from pathlib import Path

from openpyxl import Workbook

from work_time_checker import (
    Config,
    collect_work_hours,
    find_shortfalls,
    load_config,
    parse_hours,
)


class WorkTimeCheckerTests(unittest.TestCase):
    def setUp(self):
        self.config = Config(
            sheet_index=2,
            name_column="入力者",
            date_column="日付",
            hours_column="工数",
            required_hours=8,
        )

    def create_excel(self, directory: Path) -> Path:
        workbook = Workbook()
        workbook.active.title = "说明"
        sheet = workbook.create_sheet("工数")
        sheet.append(["无关内容"])
        sheet.append(["入力者", "日付", "プロジェクト", "工数"])
        sheet.append(["张智淇", date(2026, 5, 7), "-", time(7, 0)])
        sheet.append([None, date(2026, 5, 7), "-", time(1, 0)])
        sheet.append([None, date(2026, 5, 8), "-", time(7, 30)])
        sheet.append(["朱子康", "2026/05/07", "-", "6:30"])
        path = directory / "work.xlsx"
        workbook.save(path)
        workbook.close()
        return path

    def test_collects_repeated_rows_and_carries_name_forward(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            totals = collect_work_hours(self.create_excel(Path(temp_dir)), self.config)

        self.assertEqual(totals[("张智淇", date(2026, 5, 7))], 8)
        self.assertEqual(totals[("张智淇", date(2026, 5, 8))], 7.5)
        self.assertEqual(totals[("朱子康", date(2026, 5, 7))], 6.5)

    def test_finds_only_days_below_required_hours(self):
        totals = {
            ("甲", date(2026, 5, 7)): 8,
            ("甲", date(2026, 5, 8)): 7,
            ("乙", date(2026, 5, 7)): 6.5,
            ("乙", date(2026, 5, 9)): 2,
        }

        self.assertEqual(
            find_shortfalls(totals, 8),
            [
                ("乙", date(2026, 5, 7), 6.5),
                ("甲", date(2026, 5, 8), 7),
            ],
        )

    def test_ignores_weekend_shortfalls(self):
        totals = {
            ("甲", date(2026, 5, 9)): 1,
            ("乙", date(2026, 5, 10)): 0.5,
        }

        self.assertEqual(find_shortfalls(totals, 8), [])

    def test_loads_column_names_from_config(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            path = Path(temp_dir) / "config.json"
            path.write_text(
                json.dumps(
                    {
                        "sheet_index": 2,
                        "columns": {"name": "姓名", "date": "日期", "hours": "时间"},
                        "required_hours": 7.5,
                    },
                    ensure_ascii=False,
                ),
                encoding="utf-8",
            )
            config = load_config(path)

        self.assertEqual(config.name_column, "姓名")
        self.assertEqual(config.required_hours, 7.5)

    def test_skips_header_word_in_explanatory_text(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            workbook = Workbook()
            workbook.active.title = "说明"
            sheet = workbook.create_sheet("工数")
            sheet.append(["入力者"])
            sheet.append(["入力者", "日付", "工数"])
            sheet.append(["甲", date(2026, 5, 7), 7.5])
            path = Path(temp_dir) / "work.xlsx"
            workbook.save(path)
            workbook.close()

            totals = collect_work_hours(path, self.config)

        self.assertEqual(totals[("甲", date(2026, 5, 7))], 7.5)

    def test_numeric_hours_are_decimal_hours(self):
        self.assertEqual(parse_hours(0.5, 2), 0.5)

    def test_rejects_non_finite_hours(self):
        with self.assertRaisesRegex(ValueError, "无法识别"):
            parse_hours(float("nan"), 2)


if __name__ == "__main__":
    unittest.main()
