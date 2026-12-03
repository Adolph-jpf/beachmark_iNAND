# INAND Weekly Benchmark

## 每周怎么跑

1. 手动运行 Spotfire 导出，将本周更新的文件保存为
   `\\cvpfilip03\SDSS_MFG_Data\ENG_Data\Tempfile\ADolph\Spotfire_file\PN_TEST_STEPID_YIELD.csv`。
2. 在项目目录执行下面的命令，或打开 GUI 点击 **生成并同步本周报告**。
3. 到同级的 `output` 公共目录查看 Excel 和 PowerPoint。例如报告周为 `2027FW21` 时，文件名是
   `WW21_2027_bechmark.xlsx` 和 `WW21_2027_bechmark.pptx`。同周重跑更新这两个文件。

```powershell
uv run python main.py --weekly
```

**公共盘输出目录**

```text
\\cvpfilip03\SDSS_MFG_Data\ENG_Data\Tempfile\ADolph\Spotfire_file\output
```

本机需要 Windows 桌面版 Excel 和 PowerPoint。首次使用源码时在项目目录运行 `uv sync`。
`Rule_list.xlsx`、`bachmark SRC.xlsx` 和 `SDSS INAND YIELD WW45_2026_benchmark.pptx` 默认从项目目录读取。
周报先在本地 `output/<运行时间>/` 生成，再把同一批 Excel 和 PPT 同步到公共盘。公共盘文件被占用时，关闭文件后重跑。

## 入口和校验

| 需要做什么 | 命令 |
| --- | --- |
| 手动生成并同步 | `uv run python main.py --weekly` |
| 打开 GUI | `uv run python main.py --gui` |
| 只检查导出、字段和报告周 | `uv run python main.py --check` |
| 生成两份报告，仅保存本地 | `uv run python main.py --weekly --skip-sync` |
| 只生成 Excel | `uv run python main.py` |
| 查看路径、日期、阈值等覆盖参数 | `uv run python main.py --help` |

原 PowerShell 入口 `scripts/run_all_to_ppt.ps1` 调用同一周报流程，兼容原有参数。
GUI 也支持单独生成 Excel，或用已有 Excel 更新指定 PPT。后者会修改所选 PPT。
周报流程检查 14 个字段、最少 100 行，以及选定报告周的结束日期是否位于基准日期前 1 至 7 天。
手动重跑按源数据内的财周判断；需要限制导出文件年龄时，可指定 `--max-age-hours`。
历史回放可用 `--today YYYY-MM-DD --skip-sync`。日志默认位于 `logs/run.log`。

## 可选周二调度

Spotfire 输入由使用者更新。Windows 任务只负责读取共享 CSV 和生成报告。
需要时运行 `scripts/register_tuesday_online_task.ps1`，注册后周二从 06:00 起每半小时尝试一次，
每周成功一次后跳过后续触发。调度默认另检查导出文件不超过 36 小时，手动入口可在其他日期独立运行。

```powershell
powershell -ExecutionPolicy Bypass -File scripts/manage_tuesday_task.ps1 -Action status
powershell -ExecutionPolicy Bypass -File scripts/manage_tuesday_task.ps1 -Action logs
```

管理脚本还支持 `run`、`stop`、`enable`、`disable` 和 `unregister`。
调度日志位于 `%LOCALAPPDATA%\INANDBenchmark`。

## 数据如何进入报告

- `FLAG`、`WEEK`、`STARTTIME` 和 `ENDTIME` 决定财周。报告使用上一完整周，并展示上一季、上一月及截至报告周的最近九周。
- `Rule_list.xlsx` 定义产品、family、步骤和 PPT 页码。同一产品内按 `MTECH / DIEQTY / STEPID_YIELD` 分组，跨 family 汇总数量，良率为总出量除以总入量。
- `bachmark SRC.xlsx` 提供 SDSS 的 Goal 和 S-Goal。缺失目标时保留良率，并以绿底黄字提示。该期投入不足 1K 时良率留空，报告周末列显示 `No volume`。
- 良率高于 S-Goal 为绿底黑字，介于 Goal 与 S-Goal（含边界）为绿底红字；低于 Goal 但差距在 1 个百分点内为黄底黑字，超过 1 个百分点为红底白字。
- Excel 每个产品一张表。PowerPoint 使用规则表第三张表的映射，把同一份 Excel 的产品表贴到对应页，并更新报告周文字。

输入字段见 [Spotfire 导出契约](docs/spotfire/EXPORT_CONTRACT.md)。排查导出错误可查阅 [Spotfire 故障处理](docs/spotfire/RUNBOOK_FALLBACK.md)。
开发验证执行 `uv run pytest -q`，本地 GUI 构建见 [发布说明](RELEASE.md)。

## 规则字段约定

* ``Rule_list.xlsx`` 多值字段(``DIEQTY`` / ``MTECH`` / ``Device`` / ``STEPID_YIELD``)
  支持 ``,``、``&``、``;`` 或换行作为分隔符 (例如 Macaw 规则里 ``7215&7010``)。
  ``All`` 或留空表示不过滤。
* ``bachmark SRC.xlsx`` 中:
  * **sheet 名 = product table 名** (与 Rule_list 的 ``Product table name`` 大小写/空格不敏感匹配)。
  * **A 列**: 合并单元格, 最后一个空格分隔的 token 是 step code (``SU``/``SK``/``SB``/``S9``/...);
    程序在 A 列里再用正则 ``\d+(?:Gb|Tb)`` 提取 mtech (``64Gb``/``256Gb``/``512Tb``...)。
  * **C 列 Assy** 只取 ``SDSS``。
  * 查表规则: 按 ``(product_table, step_code, dieqty, mtech)`` 匹配;
    匹配不到 → missing (绿底黄字)。
  * mtech 单位归一规则: ``Tb`` 与 ``Gb`` 按容量等价换算后再比较
    (例如 ``1Tb == 1024Gb``)；``512Tb`` 与 ``512Gb`` 这种容量不同的值仍视为不匹配。
  * step code 兼容规则: 若原始 step 含后缀（例如 ``SV_-25C``），会先尝试全值匹配，
    再尝试前缀匹配（``SV``）以适配 SRC 中的简写 step。
  * 入参 mtech 为空时 (极少, 原始数据 ``MTECH`` 列空白), 退到 SRC 中无 mtech
    标注的 entry, 否则取该 (step, die) 的第一条。
* 原始数据 ``GOAL_BEFORE`` / ``YIELD_TARGET`` 仅在 **未提供 ``--src-goals``** 时作 fallback;
  即使其中出现 ``Goal > S-Goal`` 的脏数据, 程序按颜色规则照常处理, 不强制纠正。
