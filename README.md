# FileForge 文件工坊

> **全能文件批处理工作站** — 106+ 个批量功能覆盖文件名称、内容、属性、格式转换、合并拆分、水印、图片处理与压缩解压，一个桌面应用全部搞定。

![Python](https://img.shields.io/badge/Python-3.8%2B-blue)
![License](https://img.shields.io/badge/License-MIT-green)
![Platform](https://img.shields.io/badge/Platform-Windows-lightgrey)

FileForge（文件工坊）定位为「全能文件批处理工作站」：不同于只做改名/分类的轻量整理工具，它内置统一功能框架（注册表驱动 UI + 批量引擎 + 撤销系统），把办公文档、PDF、图片、压缩包的批量处理收进同一个窗口——选文件夹、选功能、填参数、预览执行，全程可撤销。

## 功能总览

按 9 大分类共 **106 个功能**（其中 1 项规划中）：

| 分类 | 数量 | 代表能力 |
|------|-----:|----------|
| 文件名称 | 7 | 按规则批量改名（文件/文件夹/扩展名）、编排序号、导入 Excel 清单替换名称 |
| 文件内容 | 42 | 文本行级编辑/编码转换；Word/Excel/PPT/PDF 页眉页脚、图片、批注、空白内容、宏、二维码批量增删；按规则或 Excel 清单查找替换 |
| 数据提取 | 5 | 提取文档图片、Word/PPT/PDF 按页提取、提取文件/文件夹路径清单 |
| 文件属性 | 7 | Office/PDF/图片元数据清空与修改、四类文档密码保护添加与删除 |
| 格式转换 | 13 | Word/Excel/PPT/PDF/文本/HTML/JSON/图片/SVG/CAD/Markdown/XPS/OFD 互转 |
| 合并拆分 | 13 | Word/Excel/CSV/PPT/PDF/文本拆分与合并、图片合并 |
| 文件水印 | 9 | Word/Excel/PPT/PDF/图片添加水印、删除水印、文档内嵌图片加水印 |
| 图片处理 | 3 | 图片压缩（宽高/画质）、旋转裁剪翻转编辑、颜色模型转换 |
| 压缩解压 | 7 | 四类文档优化压缩、文件/文件夹打包 zip/7z、压缩包解压 |

**规划中（planned）**：

| 功能 | 原因 |
|------|------|
| OFD 转换为其它格式 | OFD（国产版式文档）无可用开源 Python 解析库，且无 LibreOffice 官方支持；目前 UI 中标记「规划中」禁止执行 |

## 安装

```bash
git clone https://github.com/MRQC-st/easy-file-organizer.git
cd easy-file-organizer
pip install -r requirements.txt
```

**可选依赖 LibreOffice**：格式转换类的 Word/Excel/PPT/文本/HTML/Markdown 通道依赖 LibreOffice headless（免费开源）。未安装时程序正常启动，仅上述转换在执行时报「未检测到 LibreOffice」提示并给出下载地址；SVG/CAD/PDF 内部渲染、图片处理、压缩解压等其余功能不受影响。安装后 soffice 位于 PATH 或默认路径（`C:\Program Files\LibreOffice\program`）即可被自动检测。

## 快速上手

```bash
python main.py
```

1. 左侧预览区选择目标文件夹（支持拖拽）；
2. 右侧操作面板选择模块——前五个为经典整理模块（批量改名/分类/清理去重/导出/文件操作），**功能中心**承载全部 106 个注册表功能；
3. 功能中心按「分类 → 功能」两级树选择功能，填参数后执行，底部日志区实时输出，误操作可一键撤销。

## 打包为 EXE

```powershell
# Windows PowerShell（5.1+ 兼容）
.\scripts\build_exe.ps1
```

脚本自动安装构建依赖（PyInstaller，已钉 py3.8 可用版本）、onefile 打包（含图标与资源），并运行冒烟验证（启动不崩、主窗口出现、自动打开 3 个模块页 + 3 个功能页）。产物：`dist\FileForge.exe`。

## 运行测试

```bash
python -m pytest tests/ -v
```

每个功能至少 1 个自动化测试（构造样例文件 → 执行 → 断言产物），核心引擎（规则/撤销/任务）全覆盖。

## 系统要求

- Windows 10 / 11
- Python 3.8+（源码运行）
- 可选：LibreOffice（格式转换主通道）

## 免责声明

> 本工具执行批量文件操作，操作前请备份重要文件。批量操作具有不可逆性，建议先使用预览功能确认后再执行。使用本软件产生的任何数据丢失或损坏，开发者不承担责任。

## License

MIT © 2026 MRQC-st
