"""命令行入口: 一条命令完成 Spotfire 数据 -> Excel 报表."""

from __future__ import annotations

import argparse
import logging
import sys
from datetime import datetime
from pathlib import Path

from .config import (
    DEFAULT_DATA_PATH,
    DEFAULT_OUTPUT_PATH,
    DEFAULT_PPT_PATH,
    DEFAULT_PUBLIC_OUTPUT_DIR,
    DEFAULT_RULE_PATH,
    DEFAULT_SRC_GOALS_PATH,
)
from .data_loader import resolve_data_source
from .report import WeeklyOutput, optional_goals, read_report_data, run


def _setup_logging(verbose: bool, log_file: Path | None = None) -> None:
    handlers: list[logging.Handler] = [logging.StreamHandler(sys.stdout)]
    if log_file is not None:
        log_file.parent.mkdir(parents=True, exist_ok=True)
        handlers.append(logging.FileHandler(log_file, encoding="utf-8"))
    logging.basicConfig(
        level=logging.DEBUG if verbose else logging.INFO,
        format="%(asctime)s | %(levelname)-7s | %(name)s | %(message)s",
        handlers=handlers,
    )


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    p = argparse.ArgumentParser(
        prog="benchmark",
        description="Spotfire 原始数据 -> INAND weekly benchmark Excel",
    )
    mode = p.add_mutually_exclusive_group()
    mode.add_argument("--weekly", action="store_true", help="生成本周 Excel、PPT 并同步到公共盘")
    mode.add_argument("--check", action="store_true", help="只核对共享导出和报告财周")
    p.add_argument("--ppt-template", type=Path, default=Path(DEFAULT_PPT_PATH))
    p.add_argument("--output-ppt", type=Path)
    p.add_argument("--public-dir", type=Path, default=Path(DEFAULT_PUBLIC_OUTPUT_DIR))
    p.add_argument("--skip-sync", action="store_true", help="仅生成本地报告")
    p.add_argument("--max-age-hours", type=float, help="显式限制文件修改时间；手动重跑默认按财周判断")
    p.add_argument("--min-rows", type=int, default=100)
    p.add_argument("--left-inch", type=float, default=0.2)
    p.add_argument("--top-inch", type=float, default=1.5)
    p.add_argument(
        "--data",
        default=DEFAULT_DATA_PATH,
        help="原始数据 .txt/.csv (同名 .csv 会优先)",
    )
    p.add_argument("--rules", default=DEFAULT_RULE_PATH, help="规则 .xlsx")
    p.add_argument(
        "--src-goals",
        default=DEFAULT_SRC_GOALS_PATH,
        help="Goal/S-Goal 参考 SRC .xlsx; 留空字符串则不使用",
    )
    p.add_argument(
        "--output",
        type=Path,
        help="输出 Excel 路径",
    )
    p.add_argument(
        "--today",
        default=None,
        help="指定 today (YYYY-MM-DD), 默认本机当前时间",
    )
    p.add_argument("--weeks", type=int, default=9, help="window 中包含的 week 数 (默认 9)")
    p.add_argument("--log-file", default="logs/run.log", help="日志文件路径")
    p.add_argument("-v", "--verbose", action="store_true")
    return p.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    args = parse_args(argv)
    today = (
        datetime.strptime(args.today, "%Y-%m-%d") if args.today else None
    )
    log_file = Path(args.log_file) if args.log_file else None
    _setup_logging(args.verbose, log_file)
    try:
        if args.check:
            source = resolve_data_source(args.data)
            df, periods = read_report_data(
                source, today, args.weeks, check_weekly=True,
                min_rows=args.min_rows, max_age_hours=args.max_age_hours,
            )
            logging.getLogger("benchmark").info("导出校验通过: %s | %d 行 | 报告周 %s", source, len(df), periods.prev_week)
            return 0
        weekly = WeeklyOutput(
            template=args.ppt_template, output=args.output_ppt,
            public_dir=None if args.skip_sync else args.public_dir, left=args.left_inch, top=args.top_inch,
        ) if args.weekly else None
        run(
            weekly=weekly, min_rows=args.min_rows, max_age_hours=args.max_age_hours,
            data_path=Path(args.data),
            rule_path=Path(args.rules),
            output_path=args.output or (None if args.weekly else Path(DEFAULT_OUTPUT_PATH)),
            src_goals_path=optional_goals(args.src_goals),
            today=today,
            weeks_count=args.weeks,
            log_file=log_file,
        )
    except Exception as exc:  # pragma: no cover - 仅打印
        logging.getLogger("benchmark").exception("运行失败: %s", exc)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
