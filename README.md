# 江南红本铜价单价对照工具（纯桌面版）

一个基于 Python Tkinter 的 Windows 桌面工具：导入报价工作簿，自动识别铜价，按**电压等级、型号、规格**拆分对照，查看铜价斜率、拟合 R² 与同铜价价差，并导出多工作表 Excel。

- 纯桌面窗口：**不打开浏览器、不启动本地 HTTP 服务、不监听端口、不联网**
- 只读原始 `.xls / .xlsx`，不修改源文件；数据只在内存中处理
- Windows 10 / 11 x64；Python 3.10+（开发和打包使用 Python 3.12）

> **本仓库只包含源码、合成数据测试、构建脚本和通用文档。** 不包含任何真实报价表、真实样例 Excel、截图、预编译 exe、发布压缩包或旧版浏览器界面。

## 功能

- 原生 Tkinter 桌面窗口，无需浏览器
- 自动识别铜价：文件名中的“铜价 + 数字”优先，其次工作表名、表内“铜价/CU”文字
- 识别相邻的“规格 / 单价”成对列，保留原表页签与单元格位置
- 按型号中明示的 `KV` 值或 `voltage_rules.json` 的型号映射划分电压等级
- 规格 × 报价矩阵：按电压等级筛选、关键词搜索、按铜价/日期排序列、分页
- 右侧分析卡：最小二乘斜率（每千元铜价变化）、R²、散点与拟合线、同铜价最大价差、单价/铜价区间
- 导出 Excel：文件识别、铜价对照矩阵、按电压等级分列、明细数据、规律分析等工作表

## 从源码运行

```powershell
python -m pip install -r requirements.txt
python desktop_app.py
# 可选：启动时直接载入自己的报价表或文件夹
python desktop_app.py --open "D:\your\quote-folder"
```

`--open` 或位置参数可重复传入多个文件/文件夹。`--version` 输出版本；`--self-test SOURCE EXPORT` 是无界面的诊断入口，用自己提供的表格目录运行并在退出前导出 Excel。

## 测试

```powershell
python -m unittest discover -s tests -v
```

测试只使用临时目录和合成的工作簿数据，不需要任何外部报价文件；覆盖铜价/日期/电压识别、金额解析、异常文件、相邻规格-单价列解析、线性拟合、同铜价价差、文件收集、筛选和排序。

真实数据的完整界面流程（筛选、搜索、翻页、文件/文件夹对话框、导出线程）可以在本地用 `desktop_app.py --open` 手动验证；相关真实数据不提交到本仓库。

## 构建 Windows exe

```powershell
python tools/make_icon.py
python tools/build_exe.py
```

- 使用 PyInstaller `--onefile --windowed`，入口为 `desktop_app.py`；只附带 `voltage_rules.json` 和生成的 `assets/app.ico`。
- 克隆仓库不包含二进制 `app.ico`；`build_exe.py` 发现图标缺失时会先调用 `tools/make_icon.py` 用系统微软雅黑粗体生成图标（Windows）。
- 生成 `dist\江南红本铜价单价工具.exe`；未签名的本地程序首次运行可能触发 SmartScreen，需要选择“更多信息 → 仍要运行”。
- 没有安装 PyInstaller 时先执行 `python -m pip install -r requirements.txt`。

## 项目结构

```text
desktop_app.py         Tkinter 窗口、线程与队列、导入/导出、筛选搜索、矩阵、分析卡、绘图
pricing_core.py        xls/xlsx 解析、铜价识别、电压分类、汇总与最小二乘统计
export_xlsx.py         XlsxWriter 多工作表导出与样式
voltage_rules.json     电压等级顺序、型号映射、口径备注
assets/                Windows 版本信息（app.ico 由 make_icon.py 生成）
tests/                 基于合成数据的单元测试
tools/                 图标生成与 PyInstaller 打包脚本
```

## 实现说明

- 解析与导出在后台线程执行；工作线程只向 `queue.Queue` 投递回调，由主线程的 `after` 队列泵统一更新 Tk 控件。
- 侧栏和分析卡的 `Configure` 回调只更新 `scrollregion`，不回写控件高度、不动态切换滚动条显隐，避免 Tk 重排事件循环。
- 电压等级中带 `KV` 的型号采用明示值；其余根据 `voltage_rules.json` 的常用标准映射推定。**推定结果仅用于报价对照，实际投标请以厂家技术参数为准。**
- 原表单价为 `0` 视为未报价：界面与导出中保留 0，但不参与斜率、R² 与同铜价价差统计。
- 坐标轴与拟合图使用 Tk Canvas 原生绘制，无额外绘图依赖。

## 已知边界

- 布局识别假设“规格列与单价列相邻、成对横向重复”；合并大表头、竖排或额外备注列需要扩展解析规则。
- 不支持 PDF、图片 OCR、加密工作簿。
- 文件对话框使用 Windows 常见的 `tkinter.filedialog`；本仓库不含测试用真实报价数据。

## 数据与隐私

工具不发起网络请求、不打开浏览器、不监听端口，也不写入运行日志；文件内容只在内存中处理，清空或退出即释放。