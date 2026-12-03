"""Weekly runs use one export and one fiscal period across Excel, PPT and the share."""
import os
from datetime import datetime
from pathlib import Path
from unittest.mock import Mock

import pytest

from benchmark import report


def test_weekly_uses_same_workbook_and_period(synth_yield_text, real_rule_path, tmp_path, monkeypatch):
    # A manual export can still cover the report week several days after it was written.
    os.utime(synth_yield_text, (1, 1))
    loader = Mock(wraps=report.load_yield_data)
    monkeypatch.setattr(report, "load_yield_data", loader)
    paste, publish = Mock(), Mock()
    monkeypatch.setattr(report, "update_ppt", paste)
    monkeypatch.setattr(report, "_run_script", publish)
    public = tmp_path / "share"
    settings = report.WeeklyOutput(template=tmp_path / "template.pptx", public_dir=public)
    result = report.run(data_path=synth_yield_text, rule_path=real_rule_path,
                        output_path=tmp_path / "weekly.xlsx", today=datetime(2026, 5, 18),
                        weekly=settings, min_rows=1)
    excel, ppt = Path(result["excel"]), Path(result["ppt"])
    assert excel.is_file()
    loader.assert_called_once_with(synth_yield_text)
    paste.assert_called_once_with(excel, real_rule_path, settings.template, 0.2, 1.5,
                                 output=ppt, week_label="W46'26")
    publish.assert_called_once_with("sync_weekly_report.ps1", "-ReportWeek", "2026FW46",
                                    "-ExcelPath", excel, "-PptPath", ppt, "-PublicOutputDir", public)


def test_stale_export_cannot_publish(synth_yield_text, real_rule_path, tmp_path):
    output = tmp_path / "stale.xlsx"
    with pytest.raises(ValueError, match="上一完整财周"):
        report.run(data_path=synth_yield_text, rule_path=real_rule_path, output_path=output,
                   today=datetime(2026, 6, 15), weekly=report.WeeklyOutput(), min_rows=1)
    assert not output.exists()


def test_explicit_age_limit_still_applies(synth_yield_text):
    os.utime(synth_yield_text, (1, 1))
    with pytest.raises(ValueError, match="36 小时限制"):
        report.read_report_data(synth_yield_text, datetime(2026, 5, 18), 9, check_weekly=True,
                                min_rows=1, max_age_hours=36)
