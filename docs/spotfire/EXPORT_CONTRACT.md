# Spotfire 周报数据源

每周手动导出完整的 `PN_TEST_STEPID_YIELD` 表，保存到以下固定路径。

```text
\\cvpfilip03\SDSS_MFG_Data\ENG_Data\Tempfile\ADolph\Spotfire_file\PN_TEST_STEPID_YIELD.csv
```

CSV 使用逗号分隔，带列名，支持 UTF-8 或带 BOM 的 UTF-16。历史 TXT 可通过参数用于回放。
运行 `uv run python main.py --check` 核对导出的字段、行数和报告周。手动运行和可选周二任务见 [项目说明](../../README.md)。

## 字段

以下列必须存在（大小写敏感）：

- `PYDATE`
- `WEEK`
- `STARTTIME`
- `ENDTIME`
- `FLAG`
- `FAMILY`
- `TECH`
- `DIEQTY`
- `MTECH`
- `DEVICE`
- `STEPID_YIELD`
- `LT_INQTY/Volume` 或 `LT_INQTY`（两者之一）
- `LT_OUTQTY`
- `LT_YIELD`

说明：
- 当前程序会自动将 `LT_INQTY` 归一为内部列 `LT_INQTY/Volume`。
