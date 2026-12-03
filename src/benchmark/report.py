"""共享周报流程：读取一次导出数据，生成 Excel，按需填充 PPT 和发布。"""
from __future__ import annotations

import logging
import subprocess
import sys
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from time import time

import pandas as pd

from .config import DEFAULT_PPT_PATH, DEFAULT_PUBLIC_OUTPUT_DIR
from .data_loader import (
    REQUIRED_COLUMNS, COL_ENDTIME, COL_FLAG, COL_WEEK, load_yield_data, resolve_data_source,
    validate_yield,
)
from .excel_writer import write_excel
from .goal_loader import GoalTable, load_goal_table
from .processor import build_all_reports
from .rule_loader import load_rules
from .week_calc import PeriodSelection, select_periods


def optional_goals(value: str) -> Path | None:
    if not value:
        return None
    path = Path(value)
    if path.is_file():
        return path
    logging.getLogger("benchmark").warning("SRC 文件 %s 不存在，回退到原始数据目标", path)
    return None


@dataclass(frozen=True)
class WeeklyOutput:
    template: Path = Path(DEFAULT_PPT_PATH)
    public_dir: Path | None = Path(DEFAULT_PUBLIC_OUTPUT_DIR)
    output: Path | None = None
    order_rules: Path | None = None
    left: float = 0.2
    top: float = 1.5


def read_report_data(
    path: Path, today: datetime | None, weeks_count: int, *,
    check_weekly: bool, min_rows: int = 100, max_age_hours: float | None = None,
) -> tuple[pd.DataFrame, PeriodSelection]:
    if max_age_hours is not None:
        age_hours = (time() - path.stat().st_mtime) / 3600
        if age_hours > max_age_hours:
            raise ValueError(f"CSV 已导出 {age_hours:.1f} 小时，超过 {max_age_hours:g} 小时限制")
    df = load_yield_data(path)
    logging.getLogger("benchmark").info("Loaded %d rows, columns: %d", len(df), len(df.columns))
    if check_weekly:
        missing = REQUIRED_COLUMNS.difference(df.columns)
        if missing:
            raise ValueError(f"导出缺少字段: {', '.join(sorted(missing))}")
        if len(df) < min_rows:
            raise ValueError(f"导出只有 {len(df)} 行，最少需要 {min_rows} 行")
    reference = today or datetime.now()
    periods = select_periods(df, reference, weeks_count=weeks_count)
    if check_weekly:
        ends = df.loc[(df[COL_FLAG] == "W") & (df[COL_WEEK] == periods.prev_week), COL_ENDTIME]
        last_end = ends.max()
        if pd.isna(last_end) or not 1 <= (reference.date() - last_end.date()).days <= 7:
            raise ValueError(f"CSV 未覆盖基准日期 {reference:%Y-%m-%d} 的上一完整财周；"
                             f"{periods.prev_week} 结束于 {last_end}。请更新共享 CSV")
    return df, periods


def _run_script(name: str, *arguments: object) -> None:
    base = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parents[2]))
    cmd = ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File",
           str(base / "scripts" / name), *map(str, arguments)]
    log = logging.getLogger("benchmark")
    with subprocess.Popen(cmd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True,
                          encoding="utf-8", errors="replace", creationflags=subprocess.CREATE_NO_WINDOW) as proc:
        for line in proc.stdout:
            log.info("%s", line.rstrip())
        if proc.wait() != 0:
            raise RuntimeError(f"{name} 执行失败 (exit={proc.returncode})，请查看运行日志")


def update_ppt(excel: Path, rules: Path, template: Path, left: float, top: float,
               *, output: Path | None = None, week_label: str = "") -> None:
    args = ["-RulePath", rules, "-ReportPath", excel, "-PptPath", template,
            "-LeftInch", left, "-TopInch", top]
    if output is not None:
        args.extend(["-OutputPptPath", output, "-ReportWeekLabel", week_label])
    _run_script("paste_excel_to_ppt.ps1", *args)


def run(
    *,
    data_path: Path,
    rule_path: Path,
    output_path: Path | None,
    src_goals_path: Path | None = None,
    today: datetime | None = None,
    weeks_count: int = 9,
    log_file: Path | None = None,
    weekly: WeeklyOutput | None = None,
    min_rows: int = 100,
    max_age_hours: float | None = None,
) -> dict:
    """主流程, 返回元数据字典 (供 GUI 显示).

    Raises:
        ValueError: 数据/规则非法。
        FileNotFoundError: 输入文件缺失。
    """
    log = logging.getLogger("benchmark")
    resolved_data_path = resolve_data_source(data_path)
    if resolved_data_path != data_path:
        log.info("Loading raw data: %s (auto-selected from %s)", resolved_data_path, data_path)
    else:
        log.info("Loading raw data: %s", resolved_data_path)
    df, periods = read_report_data(
        resolved_data_path, today, weeks_count, check_weekly=weekly is not None,
        min_rows=min_rows, max_age_hours=max_age_hours,
    )

    df_validated = validate_yield(df)
    bad = (~df_validated["YIELD_OK"]).sum()
    if bad:
        log.warning("LT_YIELD 与 LT_OUTQTY/LT_INQTY 校验失败 %d 行 (容差 1e-3)", int(bad))
    else:
        log.info("LT_YIELD 校验通过 (容差 1e-3)")

    log.info("Loading rules: %s", rule_path)
    rules = load_rules(rule_path)
    log.info("Loaded %d product rule(s)", len(rules.products))

    goals: GoalTable | None = None
    if src_goals_path is not None:
        log.info("Loading SRC goal table: %s", src_goals_path)
        goals = load_goal_table(src_goals_path)
        log.info(
            "Loaded SRC tables: %s",
            ", ".join(sorted(goals.known_tables())) or "<none>",
        )
    else:
        log.info("未提供 --src-goals, 使用原始数据列里的 Goal/S-Goal")

    today_str = today.strftime("%Y-%m-%d") if isinstance(today, datetime) else "now"
    weeks_disp = (
        f"{periods.weeks_window[0]}..{periods.weeks_window[-1]} "
        f"({len(periods.weeks_window)} weeks)"
        if periods.weeks_window
        else "<none>"
    )
    log.info(
        "推算结果: 基准日期=%s -> 当前周=%s, 上一周=%s, 周窗口=%s, 上一月=%s, 上一季=%s",
        today_str,
        periods.current_week,
        periods.prev_week,
        weeks_disp,
        periods.month,
        periods.quarter,
    )

    reports = build_all_reports(df, rules, periods, goals=goals)
    log.info("Built %d product reports", len(reports))
    total_missing = 0
    for r in reports:
        miss = sum(1 for row in r.rows if row.goal_missing)
        total_missing += miss
        log.info("  - %-22s rows=%-3d missing_goal=%d", r.name, len(r.rows), miss)
        for row in r.rows:
            if row.goal_missing:
                log.warning(
                    "    [missing goal] %s | families=%s | step=%s | mtech=%s | %sD",
                    r.name,
                    "/".join(row.families) or "<none>",
                    row.step_code,
                    row.mtech or "<none>",
                    row.dieqty,
                )
    if goals is not None:
        log.info(
            "共 %d 行的 Goal/S-Goal 在 SRC 中未找到 (yield 单元格用绿底黄字标识)",
            total_missing,
        )

    if output_path is None:
        run_dir = Path("output") / datetime.now().strftime("%Y%m%d_%H%M%S_%f")
        output_path = run_dir / "INAND_weekly_benchmark.xlsx"
    out = write_excel(reports, output_path)
    log.info("Saved Excel: %s", out)

    result = {
        "data": str(resolved_data_path),
        "data_requested": str(data_path),
        "rules": str(rule_path),
        "src_goals": str(src_goals_path) if src_goals_path else None,
        "output": str(out),
        "output_actual": str(out),  # 真正写入的路径 (锁占用时可能加了时间戳)
        "rows": len(df),
        "yield_validation_failures": int(bad),
        "missing_goal_rows": total_missing,
        "products": [(r.name, len(r.rows)) for r in reports],
        "periods": {
            "current_week": periods.current_week,
            "prev_week": periods.prev_week,
            "month": periods.month,
            "quarter": periods.quarter,
            "weeks_window": list(periods.weeks_window),
        },
    }
    if weekly is not None:
        year, week = periods.prev_week.split("FW")
        week = f"{int(week):02}"
        ppt = weekly.output or out.parent / f"SDSS INAND YIELD WW{week}_{year}_benchmark.pptx"
        if ppt.resolve() == weekly.template.resolve():
            raise ValueError("周报输出与 PPT 模板同名，请选择独立的输出位置")
        update_ppt(out, weekly.order_rules or rule_path, weekly.template, weekly.left, weekly.top,
                   output=ppt, week_label=f"W{week}'{year[-2:]}")
        if weekly.public_dir is not None:
            _run_script("sync_weekly_report.ps1", "-ReportWeek", periods.prev_week,
                        "-ExcelPath", out, "-PptPath", ppt, "-PublicOutputDir", weekly.public_dir)
        result.update(excel=str(out), ppt=str(ppt), public_dir=str(weekly.public_dir or ""))
    return result
