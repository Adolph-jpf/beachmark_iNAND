# INAND Benchmark 本地构建

在包含正式规则和 PPT 模板的项目目录运行：

```powershell
uv sync
uv run pytest -q
powershell -ExecutionPolicy Bypass -File scripts/build_windows_exe.ps1
```

双击 `dist/INANDBenchmark.exe` 打开 GUI。源码也可用 `uv run python main.py --gui` 打开同一界面。
运行机需要安装桌面版 Excel 和 PowerPoint，具备共享 CSV 的读取权限及公共 `output` 目录的写入权限。
单独交付 GUI 时，随附 `Rule_list.xlsx`、`bachmark SRC.xlsx` 和 PPT 模板，放在 EXE 同一目录。
日常命令、公共盘位置和报告命名见 [每周怎么跑](README.md)。
