# CGPA Calculator V3.0

V3.0 以 V2.0 的主程序 `cgpa_app.py` 为基础，课程数据从 V2.0 原样复制到
`cgpa_data.json`。

## 运行

方式一：双击 `Double-Click to Run.command`。

方式二：在终端中执行：

```bash
cd ~/Dev/useful_tools/cgpa-calculator/V3.0
python3 cgpa_app.py
```

本机默认 `python3` / `python` 已指向 `~/.local/bin/python3.15`（Python 3.15.3，
Tk 9.0）。不要用 `/usr/bin/python3` 这个系统路径：它是 Python 3.9 + Tk 8.5.9，
在当前 macOS 上打开 Tk 窗口时会卡死（连一个只有 Label 的最小窗口都会卡住，与
CGPA 代码本身无关）。V3.0 检测到 Tk < 8.6 时会直接打印提示并退出，而不是打开
一个卡死的窗口。

不需要安装任何第三方包。

## V3.0「先跑起来」这一步改了什么

- 修复启动失败：V2.0 在文件开头直接 `import openpyxl`，本机的 Python 没有安装
  openpyxl，启动就会报 `ModuleNotFoundError: No module named 'openpyxl'`。
  V3.0 把 openpyxl 改为可选依赖——只有导入旧的 Excel 文件时才需要它，
  平时启动、计算、编辑、保存均不依赖它。
- 新增双击启动脚本 `Double-Click to Run.command`。
- 增加旧 Tk 检测：macOS 自带 Python 3.9 的 Tk 8.5.9 会卡死，程序会给出提示；
  启动脚本只选择 Tk 8.6+ 的解释器（本机是 `~/.local/bin/python3.15`）。
- 窗口标题加上 V3.0 标识。
- 启动时默认最大化窗口（`state("zoomed")`），铺满屏幕可用区域。
- 排版优化：缩窄表格列宽并让长课程名自动换行；底部汇总卡片按内容自适应高度，
  收紧图表高度，避免 1200×740 窗口下被裁切；修正图表学期缩写（AY25 S1）和
  数据标签与 Y 轴刻度重叠的问题。
- 宽度分配：课程表占用剩余宽度（全屏下约 918px），右侧趋势图固定约 360px；
  课程名的换行宽度随表格变宽/变窄自动调整。

如果以后要从 `CGPA Calculator.xlsx` 导入数据，可以安装可选依赖：

```bash
python3 -m pip install openpyxl
```

## 已在本机验证

- `python3` → `~/.local/bin/python3.15`（Python 3.15.3，Tk 9.0）：正常启动，原有
  6 个学期数据正确加载；编辑、保存、添加/删除学期、图表筛选均跑通。
- `/usr/bin/python3`（Python 3.9.6，Tk 8.5.9）：Tk 窗口会卡死，现会在启动时
  被明确拦下并提示改用上面的 Python 3.15。

旧的 Python 3.13.17 已卸载，现在 uv 管理的 Python 只保留 3.15.3。
