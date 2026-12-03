# Spotfire 导出故障处理

手动运行 Spotfire 并保存共享 CSV 后，在项目目录执行 `uv run python main.py --check`。
若失败，核对共享文件位置、表头和数据内的财周。通过后执行 `uv run python main.py --weekly`。
输入与输出见 [每周运行](../../README.md)。

以下为使用 Spotfire Job 导出时的故障记录。

## Missing Data：`PESET_GOAL` 弹窗（临时绕过）

当前导出 job `PN_TEST_STEPID_YIELD.xml` 打开的是整份业务分析
`/BusinessUnits/BG/_Users/ShirlyLiu/E2E_Yield/E2E_YIELD`。
打开时会刷新所有数据表。`PESET_GOAL` 依赖 `ALLYIELD_MYSQL`，库连不上就会弹出：

> Some part of the data table 'PESET_GOAL' could not be loaded.

本项目只导出 `PN_TEST_STEPID_YIELD`，不消费 `PESET_GOAL`。
但 **Automation Services / 服务器 Job 不能点 OK 继续**，弹窗即失败。
XML 任务本身没有 “Ignore Missing Data” 开关，改 XML 无效。

### 临时修复（Analyst 本地，约 5 分钟）

1. 用 Spotfire Analyst 打开 Library 分析 `E2E_YIELD`。
2. 弹窗出现时点 **OK**（本地可以忽略）。
3. `Data` → `Data table properties` → 选中 **PESET_GOAL**。
4. `Data loading` 从 `Always new data` 改为 **`Stored data`**
   （或 `Embedded in analysis` / `New data when possible`）。
5. 保存回 Library（或另存为专用导出分析后再改 XML 的 `AnalysisPath`）。
6. 重新跑 Automation Job：打开时不再连 MySQL，就不会弹 Missing Data。

注意：这只是临时绕过。`PESET_GOAL` 在库恢复前不会刷新；不影响
`PN_TEST_STEPID_YIELD.csv` 导出。库恢复后把该表改回 `Always new data`。

### 更稳妥的中期做法

按 [`SPOTFIRE_ANALYSIS_BUILD_GUIDE.md`](./SPOTFIRE_ANALYSIS_BUILD_GUIDE.md)
单独做一个只含 `PN_TEST_STEPID_YIELD` 的导出 Analysis，避免业务分析里其他表拖垮调度。
