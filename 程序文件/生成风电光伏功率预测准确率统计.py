from __future__ import annotations

import csv
import re
import sys
from copy import copy
from datetime import datetime
from pathlib import Path
from statistics import mean

PROGRAM_DIR = Path(__file__).resolve().parent
PROJECT_DIR = PROGRAM_DIR.parent if PROGRAM_DIR.name == "程序文件" else PROGRAM_DIR
DATA_SOURCE_DIR = PROJECT_DIR / "数据源文件"
OUTPUT_DIR = PROJECT_DIR / "生成文件"
LOCAL_DEPS_DIR = PROGRAM_DIR / "离线依赖"
if LOCAL_DEPS_DIR.exists():
    sys.path.insert(0, str(LOCAL_DEPS_DIR))

from openpyxl import load_workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Color, Font, PatternFill


PRIVATE_TEMPLATE_FILE = PROGRAM_DIR / "风电:光伏功率预测准确率统计（2026模版）.xlsx"
SAMPLE_TEMPLATE_FILE = PROGRAM_DIR / "风电光伏功率预测准确率统计（示例模版）.xlsx"
TEMPLATE_FILE = PRIVATE_TEMPLATE_FILE if PRIVATE_TEMPLATE_FILE.exists() else SAMPLE_TEMPLATE_FILE
LOG_FILE = OUTPUT_DIR / "处理日志.txt"

REPORT_PENALTY_COLUMNS = [
    "短期预测上报考核电量(MWh)",
    "超短期预测上报率考核电量(MWh)",
    "中期预测上报考核电量(MWh)",
]

ACCURACY_COLUMNS = {
    "短期": "短期预测准确率(%)",
    "超短期": "超短期预测准确率(%)",
    "中期": "中期预测准确率(%)",
}

WARNING_FILL = PatternFill(fill_type="solid", fgColor=Color(theme=9, tint=0.6))
WARNING_FONT = Font(color="C00000")

WIND_ACCURACY_THRESHOLDS = {
    "短期": 0.60,
    "超短期": 0.65,
    "中期": 0.40,
}

PV_ACCURACY_THRESHOLDS = {
    "短期": 0.65,
    "超短期": 0.70,
    "中期": 0.45,
}


def normalize_header(value: object) -> str:
    """去掉表头内的空格和换行，兼容源表字段中的隐藏空白。"""
    return re.sub(r"\s+", "", "" if value is None else str(value))


def to_float(value: object) -> float | None:
    """把源表数值转成 float；空白、横杠、斜杠按缺失值处理。"""
    if value is None:
        return None
    text = str(value).strip().replace(",", "")
    if text in {"", "/", "\\", "-", "--", "—"}:
        return None
    try:
        return float(text)
    except ValueError:
        return None


def read_csv_rows(path: Path) -> list[dict[str, object]]:
    """读取 CSV，按常见中文编码依次尝试。"""
    last_error: Exception | None = None
    for encoding in ("utf-8-sig", "gb18030", "gbk"):
        try:
            with path.open("r", newline="", encoding=encoding) as f:
                reader = csv.DictReader(f)
                return [dict(row) for row in reader]
        except Exception as exc:
            last_error = exc
    raise RuntimeError(f"无法读取 CSV：{path.name}，最后错误：{last_error}")


def read_xlsx_rows(path: Path) -> list[dict[str, object]]:
    """读取 Excel 的首个工作表，第一行作为表头。"""
    wb = load_workbook(path, data_only=True, read_only=True)
    ws = wb.active
    rows = ws.iter_rows(values_only=True)
    headers = next(rows)
    result = []
    for row in rows:
        result.append({headers[i]: row[i] if i < len(row) else None for i in range(len(headers))})
    return result


def read_rows(path: Path) -> list[dict[str, object]]:
    """按文件扩展名分派读取逻辑。"""
    if path.suffix.lower() == ".csv":
        return read_csv_rows(path)
    if path.suffix.lower() in {".xlsx", ".xlsm"}:
        return read_xlsx_rows(path)
    raise RuntimeError(f"不支持的文件类型：{path.name}")


def station_from_filename(path: Path) -> str:
    """从不同月份不完全一致的文件名中提取标准场站名称。"""
    name = path.stem
    for marker in (
        "光伏功率预测免考后考核日信息数据",
        "光伏功率预测免考前考核日信息数据",
        "风功率预测考核免考后日信息数据",
        "风功率预测考核免考前日信息数据",
    ):
        if marker in name:
            name = name.split(marker, 1)[0]
            break
    previous = None
    while previous != name:
        previous = name
        name = re.sub(r"(风|光)$", "", name)
        name = re.sub(r"\d{1,2}月份?$", "", name)
    return name


def month_from_rows(rows: list[dict[str, object]]) -> tuple[int, int]:
    for row in rows:
        date_value = row.get("日期")
        if isinstance(date_value, datetime):
            return date_value.year, date_value.month
        if date_value:
            match = re.search(r"(\d{4})[-/年](\d{1,2})", str(date_value))
            if match:
                return int(match.group(1)), int(match.group(2))
    raise RuntimeError("源表中未找到可识别的日期")


def list_source_files(source_dir: Path) -> list[Path]:
    """只选功率预测日信息数据，明确排除数据合格率文件和系统隐藏文件。"""
    return sorted(
        p
        for p in source_dir.iterdir()
        if p.is_file()
        and p.name != ".DS_Store"
        and not p.name.startswith("._")
        and "功率预测" in p.name
        and ("免考后" in p.name or "免考前" in p.name)
        and "数据合格率" not in p.name
        and p.suffix.lower() in {".csv", ".xlsx", ".xlsm"}
    )


def detect_source_month(source_dir: Path) -> tuple[int, int]:
    detected_months: set[tuple[int, int]] = set()
    for path in list_source_files(source_dir):
        rows = read_rows(path)
        if rows:
            detected_months.add(month_from_rows(rows))
    if len(detected_months) != 1:
        raise RuntimeError(f"{source_dir.name} 的源文件月份不一致或无法识别：{sorted(detected_months)}")
    return next(iter(detected_months))


def find_source_dirs() -> list[tuple[int, int, Path]]:
    """查找所有月份数据目录，并按源表年月排序。"""
    candidates: list[tuple[int, int, Path]] = []
    search_root = DATA_SOURCE_DIR if DATA_SOURCE_DIR.exists() else PROJECT_DIR
    ignored_dirs = {"生成文件", "生成文件夹", "程序文件", "离线依赖", ".运行环境", "__pycache__", "tests"}
    for path in search_root.iterdir():
        if not path.is_dir() or path.name in ignored_dirs:
            continue
        if not list_source_files(path):
            continue
        year, month = detect_source_month(path)
        candidates.append((year, month, path))

    if not candidates:
        raise RuntimeError(
            "未找到月份数据文件夹。请把数据放在“数据源文件”目录，例如：数据源文件/两个细则-6月功率预测及数据合格率数据"
        )

    candidates.sort(key=lambda item: (item[0], item[1], item[2].name))
    return candidates


def output_file_for_month(year: int, month: int) -> Path:
    """根据源表年月生成固定输出文件名，用于跳过已生成月份。"""
    return OUTPUT_DIR / f"风电:光伏功率预测准确率统计（{year}年{month}月）.xlsx"


def calculate_metrics(rows: list[dict[str, object]]) -> dict[str, float | int]:
    """按业务口径计算单个场站的月度上报率、缺报天数和预测准确率。"""
    normalized_rows: list[dict[str, object]] = []
    for row in rows:
        normalized_rows.append({normalize_header(k): v for k, v in row.items()})

    penalty_daily_values: dict[str, list[float]] = {col: [] for col in REPORT_PENALTY_COLUMNS}
    insufficient_days = 0
    accuracy_values: dict[str, list[float]] = {key: [] for key in ACCURACY_COLUMNS}

    for row in normalized_rows:
        day_has_penalty = False
        for col in REPORT_PENALTY_COLUMNS:
            value = to_float(row.get(normalize_header(col)))
            penalty_daily_values[col].append(value or 0.0)
            if value and value > 0:
                day_has_penalty = True
        if day_has_penalty:
            insufficient_days += 1

        for key, col in ACCURACY_COLUMNS.items():
            value = to_float(row.get(normalize_header(col)))
            if value is not None:
                accuracy_values[key].append(value)

    report_rates = []
    for col in REPORT_PENALTY_COLUMNS:
        daily_average = mean(penalty_daily_values[col]) if penalty_daily_values[col] else 0.0
        report_rates.append(1 - daily_average * 0.01)

    return {
        "上报率": mean(report_rates) if report_rates else None,
        "上报率不足100%的天数": insufficient_days,
        "短期": mean(accuracy_values["短期"]) / 100 if accuracy_values["短期"] else None,
        "超短期": mean(accuracy_values["超短期"]) / 100 if accuracy_values["超短期"] else None,
        "中期": mean(accuracy_values["中期"]) / 100 if accuracy_values["中期"] else None,
    }


def copy_style(source, target) -> None:
    target.font = copy(source.font)
    target.fill = copy(source.fill)
    target.border = copy(source.border)
    target.alignment = copy(source.alignment)
    target.number_format = source.number_format
    target.protection = copy(source.protection)


def warning_rule(operator: str, formula: str) -> CellIsRule:
    return CellIsRule(operator=operator, formula=[formula], fill=WARNING_FILL, font=WARNING_FONT)


def add_conditional_warning_rules(ws) -> None:
    """写入 Excel 条件格式，让标记随单元格数值自动变化。"""
    ws.conditional_formatting._cf_rules.clear()
    ws.conditional_formatting.add(f"B3:B{ws.max_row}", warning_rule("lessThan", "1"))
    ws.conditional_formatting.add(f"C3:C{ws.max_row}", warning_rule("greaterThan", "0"))

    wind_rows: list[int] = []
    pv_rows: list[int] = []
    for row in range(3, ws.max_row + 1):
        station = str(ws.cell(row=row, column=1).value or "")
        if "光伏" in station:
            pv_rows.append(row)
        else:
            wind_rows.append(row)

    for rows, thresholds in ((wind_rows, WIND_ACCURACY_THRESHOLDS), (pv_rows, PV_ACCURACY_THRESHOLDS)):
        if not rows:
            continue
        start, end = min(rows), max(rows)
        ws.conditional_formatting.add(f"D{start}:D{end}", warning_rule("lessThan", str(thresholds["短期"])))
        ws.conditional_formatting.add(f"E{start}:E{end}", warning_rule("lessThan", str(thresholds["超短期"])))
        ws.conditional_formatting.add(f"F{start}:F{end}", warning_rule("lessThan", str(thresholds["中期"])))


def generate_for_source_dir(source_dir: Path) -> tuple[Path, list[str]]:
    """处理单个月份数据目录，输出对应月份结果文件。"""
    source_files = list_source_files(source_dir)
    if not source_files:
        raise RuntimeError("未找到“功率预测免考后考核日信息数据”源文件")

    station_metrics: dict[str, dict[str, float | int]] = {}
    detected_months: set[tuple[int, int]] = set()
    warnings: list[str] = []
    for path in source_files:
        station = station_from_filename(path)
        rows = read_rows(path)
        if not rows:
            raise RuntimeError(f"源文件为空：{path.name}")
        if station in station_metrics:
            warnings.append(f"重复源文件场站：{station}，后读取的文件覆盖前一个结果：{path.name}")
        station_metrics[station] = calculate_metrics(rows)
        detected_months.add(month_from_rows(rows))

    if len(detected_months) != 1:
        raise RuntimeError(f"源文件月份不一致：{sorted(detected_months)}")
    year, month = next(iter(detected_months))
    month_label = f"{month}月"

    wb = load_workbook(TEMPLATE_FILE)
    ws = wb.active
    ws.title = month_label
    ws["B1"] = month_label

    missing_stations: list[str] = []
    template_stations: set[str] = set()
    for row in range(3, ws.max_row + 1):
        station = ws.cell(row=row, column=1).value
        if not station:
            continue
        station_name = str(station).strip()
        template_stations.add(station_name)
        metrics = station_metrics.get(station_name)
        if metrics is None:
            missing_stations.append(station_name)
            continue
        values = [
            metrics["上报率"],
            metrics["上报率不足100%的天数"],
            metrics["短期"],
            metrics["超短期"],
            metrics["中期"],
        ]
        for offset, value in enumerate(values, start=2):
            cell = ws.cell(row=row, column=offset)
            cell.value = value
            copy_style(ws.cell(row=3, column=offset), cell)

    extra_stations = sorted(set(station_metrics) - template_stations)
    if missing_stations:
        warnings.append(f"模板中有但本月源数据缺失，已保留空白：{', '.join(missing_stations)}")
    if extra_stations:
        warnings.append(f"源数据中有但模板未列出，未写入：{', '.join(extra_stations)}")

    add_conditional_warning_rules(ws)

    OUTPUT_DIR.mkdir(exist_ok=True)
    output_file = output_file_for_month(year, month)
    wb.save(output_file)
    print(f"使用数据文件夹：{source_dir}")
    print(output_file)
    for warning in warnings:
        print(f"提示：{warning}")
    return output_file, warnings


def main() -> None:
    output_files: list[Path] = []
    skipped_files: list[Path] = []
    log_lines: list[str] = []
    for year, month, source_dir in find_source_dirs():
        output_file = output_file_for_month(year, month)
        if output_file.exists():
            skipped_files.append(output_file)
            print(f"已跳过：{output_file}（输出文件已存在）")
            log_lines.append(f"数据文件夹：{source_dir.name}")
            log_lines.append(f"输出文件：{output_file.name}")
            log_lines.append("提示：已跳过，输出文件已存在。如需重新生成，请先手动删除该输出文件。")
            log_lines.append("")
            continue
        output_file, warnings = generate_for_source_dir(source_dir)
        output_files.append(output_file)
        log_lines.append(f"数据文件夹：{source_dir.name}")
        log_lines.append(f"输出文件：{output_file.name}")
        if warnings:
            log_lines.extend(f"提示：{warning}" for warning in warnings)
        else:
            log_lines.append("提示：无")
        log_lines.append("")
    OUTPUT_DIR.mkdir(exist_ok=True)
    LOG_FILE.write_text("\n".join(log_lines), encoding="utf-8")
    print(f"处理日志：{LOG_FILE}")
    print(f"共生成 {len(output_files)} 个文件，跳过 {len(skipped_files)} 个已存在文件。")


if __name__ == "__main__":
    main()
