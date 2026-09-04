from __future__ import annotations

import argparse
import json
import math
import sys
from collections import defaultdict
from dataclasses import dataclass
from datetime import date, datetime, time, timedelta
from pathlib import Path
from typing import Any

from openpyxl import load_workbook


@dataclass(frozen=True)
class Config:
    sheet_index: int
    name_column: str
    date_column: str
    hours_column: str
    required_hours: float

# 配置控制台输出编码为 UTF-8
def configure_console() -> None:
    for stream in (sys.stdout, sys.stderr):
        reconfigure = getattr(stream, "reconfigure", None) # 从 stream 中获取 reconfigure 方法
        if reconfigure is not None:
            reconfigure(encoding="utf-8", errors="replace")


def load_config(path: Path) -> Config:
    try:
        raw = json.loads(path.read_text(encoding="utf-8"))
        columns = raw["columns"]
        config = Config(
            sheet_index=int(raw.get("sheet_index", 2)),
            name_column=str(columns["name"]),
            date_column=str(columns["date"]),
            hours_column=str(columns["hours"]),
            required_hours=float(raw.get("required_hours", 8)),
        )
    except (OSError, KeyError, TypeError, ValueError, json.JSONDecodeError) as exc:
        raise ValueError(f"无法读取配置文件 {path}: {exc}") from exc

    if config.sheet_index < 1:
        raise ValueError("配置项 sheet_index 必须大于等于 1")
    if config.required_hours < 0:
        raise ValueError("配置项 required_hours 不能小于 0")
    return config


def _normalized_text(value: Any) -> str:
    return str(value).strip() if value is not None else ""


def find_headers(sheet: Any, config: Config) -> tuple[int, dict[str, int]]:
    name_header = config.name_column.strip()
    candidate_row = None
    for row in sheet.iter_rows():
        for cell in row:
            if _normalized_text(cell.value) != name_header:
                continue

            candidate_row = cell.row
            headers = {
                _normalized_text(header_cell.value): header_cell.column
                for header_cell in sheet[cell.row]
                if header_cell.value is not None
            }
            requested = {
                "name": config.name_column.strip(),
                "date": config.date_column.strip(),
                "hours": config.hours_column.strip(),
            }
            missing = [title for title in requested.values() if title not in headers]
            if missing:
                continue
            return cell.row, {key: headers[title] for key, title in requested.items()}

    if candidate_row is not None:
        raise ValueError(
            f"找到“{name_header}”，但其所在行缺少“{config.date_column}”或“{config.hours_column}”列"
        )
    raise ValueError(f"在工作表“{sheet.title}”中找不到列标题“{name_header}”")


def parse_date(value: Any, row_number: int) -> date:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, str):
        text = value.strip()
        for pattern in ("%Y/%m/%d", "%Y-%m-%d", "%Y.%m.%d"):
            try:
                return datetime.strptime(text, pattern).date()
            except ValueError:
                pass
    raise ValueError(f"第 {row_number} 行的日付无法识别: {value!r}")


def parse_hours(value: Any, row_number: int) -> float:
    if isinstance(value, bool):
        raise ValueError(f"第 {row_number} 行的工数无法识别: {value!r}")
    if isinstance(value, timedelta):
        return value.total_seconds() / 3600
    if isinstance(value, (datetime, time)):
        return value.hour + value.minute / 60 + value.second / 3600
    if isinstance(value, (int, float)):
        hours = float(value)
        if math.isfinite(hours) and hours >= 0:
            return hours
        raise ValueError(f"第 {row_number} 行的工数无法识别: {value!r}")
    if isinstance(value, str):
        text = value.strip()
        try:
            parts = [float(part) for part in text.split(":")]
        except ValueError:
            parts = []
        if len(parts) in (2, 3):
            hours, minutes = parts[0], parts[1]
            seconds = parts[2] if len(parts) == 3 else 0
            if hours >= 0 and 0 <= minutes < 60 and 0 <= seconds < 60:
                return hours + minutes / 60 + seconds / 3600
        try:
            hours = float(text)
            if math.isfinite(hours) and hours >= 0:
                return hours
        except ValueError:
            pass
    raise ValueError(f"第 {row_number} 行的工数无法识别: {value!r}")


def collect_work_hours(excel_path: Path, config: Config) -> dict[tuple[str, date], float]:
    if not excel_path.is_file():
        raise ValueError(f"Excel 文件不存在: {excel_path}")

    try:
        workbook = load_workbook(excel_path, data_only=True, read_only=True)
    except Exception as exc:
        raise ValueError(f"无法打开 Excel 文件 {excel_path}: {exc}") from exc

    try:
        if len(workbook.worksheets) < config.sheet_index:
            raise ValueError(
                f"Excel 只有 {len(workbook.worksheets)} 个工作表，无法读取第 {config.sheet_index} 个"
            )
        sheet = workbook.worksheets[config.sheet_index - 1]
        header_row, columns = find_headers(sheet, config)
        totals: dict[tuple[str, date], float] = defaultdict(float)
        current_name = ""

        for row_number in range(header_row + 1, sheet.max_row + 1):
            name_value = _normalized_text(sheet.cell(row_number, columns["name"]).value)
            if name_value:
                current_name = name_value

            date_value = sheet.cell(row_number, columns["date"]).value
            hours_value = sheet.cell(row_number, columns["hours"]).value
            if date_value in (None, "") and hours_value in (None, ""):
                continue
            if not current_name:
                raise ValueError(f"第 {row_number} 行存在工时数据，但入力者为空")
            if date_value in (None, "") or hours_value in (None, ""):
                raise ValueError(f"第 {row_number} 行的日付或工数为空")

            work_date = parse_date(date_value, row_number)
            totals[(current_name, work_date)] += parse_hours(hours_value, row_number)
        return dict(totals)
    finally:
        workbook.close()


def find_shortfalls(
    totals: dict[tuple[str, date], float], required_hours: float
) -> list[tuple[str, date, float]]:
    return sorted(
        (
            (name, work_date, hours)
            for (name, work_date), hours in totals.items()
            if work_date.weekday() < 5 and hours + 1e-9 < required_hours
        ),
        key=lambda item: (item[0], item[1]),
    )


def main(argv: list[str] | None = None) -> int:
    configure_console()
    parser = argparse.ArgumentParser(description="检查 Excel 中每天工数不足的人员")
    parser.add_argument("excel", nargs="?", help="要检查的 Excel 文件路径")
    parser.add_argument(
        "--config",
        default=str(Path(__file__).with_name("config.json")),
        help="配置文件路径（默认使用程序同目录下的 config.json）",
    )
    args = parser.parse_args(argv)
    excel_input = args.excel or input("请输入 Excel 文件路径: ").strip().strip('"')

    try:
        config = load_config(Path(args.config))
        totals = collect_work_hours(Path(excel_input), config)
        shortfalls = find_shortfalls(totals, config.required_hours)
    except ValueError as exc:
        print(f"错误: {exc}", file=sys.stderr)
        return 1

    if not shortfalls:
        print(f"所有已记录日期的工数均已达到 {config.required_hours:g} 小时。")
        return 0

    print(f"以下人员在对应日期的工数不足 {config.required_hours:g} 小时：")
    print("入力者\t日付\t合计工数")
    for name, work_date, hours in shortfalls:
        print(f"{name}\t{work_date:%Y/%m/%d}\t{hours:g} 小时")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
