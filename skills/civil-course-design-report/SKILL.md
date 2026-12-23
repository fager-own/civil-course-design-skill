---
name: civil-course-design-report
description: >-
  Use this skill when creating, styling, redrawing, or exporting civil and
  structural engineering course design reports (especially reinforced concrete
  beam/bridge design, Word DOCX + PDF reports, minimalist black-and-white
  engineering figures, and clean university covers). Enforces template-style
  presentation without flashy colors or bloated commentary, native Word OMML
  equations, full-grid tables, strict calculation verification, and visual PDF QA.
---

# 土木工程课程设计报告与极简黑白绘图工作流

本技能封装了一套经过实战验证的**极简黑白工程风格**课程设计报告生成、工程绘图、规范防错核查与 Word/PDF 导出验收流程，适用于土木与结构工程类课程设计。

## 1. 核心风格铁律（朴素、直观、一目了然）

1. **禁止花哨与盲目优化**：
   - 严禁彩色底纹、渐变背景、圆角提示框、多余注释或自夸式“优化说明”。
   - 行文简洁克制，直接呈现公式、代入过程、验算结果与结论，便于阅卷教师快速核对得分点。
2. **封面与可选目录**：
   - 封面支持自动加载 `resources/school_logo.{png,jpg,jpeg}` 校徽图片（未放置校徽时自动生成纯文字封面），采用无边框两列表格对齐下划线（学期、专业、年级、姓名、学号、授课教师、成绩评定）。
   - **目录页按需开关**：默认按用户需求启用或关闭（`include_toc=False/True`）。开启时插入 Word 自动 `TOC` 域，并通过 Word COM 调整内置目录样式压缩至单页内。
3. **正文版式与全框表格**：
   - 标题：一级黑体居中 15 pt，二级黑体 12 pt，三级黑体 10.5 pt（均启用 `keep_with_next`）；正文宋体 10.5 pt，1.28 倍行距，首行缩进 0.74 cm，全黑色字体。
   - 数学公式：统一使用原生 Word OMML 公式（`Cambria Math` + 宋体），避免纯文本凑公式或模糊截图。
   - 表格：采用标准**全框黑白表格**（外框 6/8 pt，内框 4/8 pt），首行启用跨页重复标题行（`tblHeader`），数据行禁止跨页断开（`cantSplit`）；**表格后严禁追加空段落**，避免换页处产生空白页。
   - 图表引入：所有图、表必须连续编号（如 `图 2.1`、`表 3.1`），并在正文先行引用。
4. **极简黑白工程线条图**：
   - 统一纯白底黑线（`fc='white', ec='black'`），300 DPI PNG 输出；主筋实心黑圆、构造筋/腰筋空心白圆、引线箭头简洁清晰。
   - 字体使用 `['Microsoft YaHei', 'SimHei', 'DejaVu Sans']`，**避免将 `SimSun` 置于首位**（`SimSun` 缺失 Unicode 负号 `U+2212` 会导致图中负号消失）。
   - 内力包络图跨中采样点数必须取**奇数**（如 `np.linspace(0, L, 201)`），数值格式化采用 `+1e-6` 避免银行家舍入与正文四舍五入产生 `0.01` 尾差。

## 2. 标准执行流程

### 第一步：审题与核查参数
1. 核对题目 PDF / Excel 参数表（个人参数、荷载是否叠加、钢筋/混凝土牌号、环境类别、教师规定的章节顺序）。
2. 若涉及混凝土受弯构件或简支伸臂梁，先阅读 [concrete_beam_checklist.md](./references/concrete_beam_checklist.md) 逐项防错。
3. 若同一班级存在多份设计任务，采用不同截面形式（如单箱单室箱梁 vs Π 形双肋梁）并独立核算，避免雷同。
4. 如用户未提前说明，确认三项配置：是否需要目录页、封面授课教师姓名、是否需要与个人任务书拼装为融合版 PDF。

### 第二步：先编程算准，再出图成文
1. 先通过 Python 脚本核验全部内力、配筋、复核、抗剪、裂缝与挠度计算，确保所有规范限值满足。
2. 调用 [minimal_fig_kit.py](./scripts/minimal_fig_kit.py) 生成全套极简黑白 300 DPI PNG 工程图，确认控制台**零字形警告**。
3. 调用 [report_kit.py](./scripts/report_kit.py) 生成 `.docx` 报告。

### 第三步：Word COM 导出与逐页视觉验收（必做）
1. 在 Windows 环境运行导出与渲染脚本 [export_and_verify.ps1](./scripts/export_and_verify.ps1)（路径替换为本 skill 实际安装位置）：
   ```powershell
   powershell -ExecutionPolicy Bypass -File "<skill-dir>/scripts/export_and_verify.ps1" `
     -DocxPath "<绝对路径.docx>" -OutCheckDir "<验收图目录>" [-UpdateToc] [-TaskPdfPath "<个人任务书.pdf>" -MergedPdfPath "<融合版.pdf>"]
   ```
   - **Windows COM 避坑**：优先使用 `$d.SaveAs2([ref]([string]$pdf), [ref]17)` 导出 PDF（避免 `ExportAsFixedFormat` 偶发挂起）；刷新目录仅调用 `$d.TablesOfContents.Item(1).Update()`，**切勿**紧跟 `$d.Fields.Update()` 以防隐藏弹窗死锁。
2. 检查脚本输出的每页字符数确认无空白页，并逐页查看渲染出的 PNG，核查：
   - 封面下划线对齐、不溢出第二页；
   - （若启用目录）目录严格占单页、页码正确；
   - 工程图负号、极值、支座符号和尺寸标注清晰无重叠，且与正文公式和表格**零尾差**；
   - 无孤立标题、无异常断页、无空白页。

## 3. 附带模块索引
- 校徽占位目录：[resources/README.md](./resources/README.md)
- Word 排版复用库：[scripts/report_kit.py](./scripts/report_kit.py)
- 极简黑白绘图库：[scripts/minimal_fig_kit.py](./scripts/minimal_fig_kit.py)
- PDF 导出与验收脚本：[scripts/export_and_verify.ps1](./scripts/export_and_verify.ps1)
- 混凝土课程设计防错清单：[references/concrete_beam_checklist.md](./references/concrete_beam_checklist.md)
