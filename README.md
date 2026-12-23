# Civil Course Design Report Skill

一套面向**土木 / 结构工程课程设计**的 AI Agent Skill（同时兼容 Antigravity Plugin 标准结构），专注生成**极简黑白工程线条图**与**规范、清爽、可直接打印的 Word (`.docx`) / PDF 设计计算书**。

> 设计理念：**朴素直观、一目了然、拒绝花哨**——去掉多余的彩色色块、提示框和冗余注释，把精力放在规范计算准确、原生公式排版、黑白线稿清晰和逐页视觉验收上。

---

## 核心特性

- **极简黑白工程绘图库 (`minimal_fig_kit.py`)**
  - 纯白底黑线、300 DPI PNG 输出，风格贴合经典工科课程设计教材与规范图纸。
  - 内置简支伸臂梁影响线与基本组合弯矩/剪力包络图一键生成，采用奇数跨中采样点 + 舍入防尾差处理，确保图示极值与正文公式完全一致。
  - 默认使用 `Microsoft YaHei` / `SimHei` 字体组合，避免 `SimSun` 缺失 Unicode 负号（`U+2212`）导致的负号丢失问题。
- **Word 原生排版复用库 (`report_kit.py`)**
  - 原生 **OMML** Word 公式构建器（`Cambria Math` + 宋体），非截图、可直接在 Word 中编辑。
  - 自动识别变量中英文下标（如 `M_中,d`、`f_y`、`A_s,min`）。
  - 标准全框黑白表格（表头跨页重复、行不跨页断开、无尾段空白页）。
  - 通用高校封面模板（支持放置校徽自动渲染，未放置时自动生成简洁纯文字封面）+ **可选自动目录页**（`include_toc=True/False`）。
- **混凝土结构课程设计防错清单 (`concrete_beam_checklist.md`)**
  - 覆盖 GB 50068-2018 与 GB 50010-2010（2015 年版）高频易错点：分区荷载 vs 叠加荷载区分、左支座左右剪力非对称最不利布载、支座负弯矩有效受压翼缘判别、三类配筋率分母区别（最小配筋率 / 裂缝 / 刚度）、截面复核触发条件及伸臂端转角叠加挠度验算。
- **Windows Word COM 一键导出与视觉验收 (`export_and_verify.ps1`)**
  - 自动更新 Word 自动目录并压缩至单页、调用 `SaveAs2` 稳定导出 PDF、检测空白页、用 PyMuPDF 逐页渲染 PNG 用于肉眼验收，并支持与个人任务书拼装为打印融合版 PDF。

---

## 仓库目录结构

```text
civil-course-design-skill/
├── README.md                                  # 项目说明
├── LICENSE                                    # MIT 开源协议
├── plugin.json                                # Antigravity Plugin 清单
├── requirements.txt                           # Python 依赖
├── examples/
│   └── demo_overhang_beam.py                  # 可直接运行的最小示例（脱敏虚拟参数）
└── skills/
    └── civil-course-design-report/
        ├── SKILL.md                           # Agent 技能主指令
        ├── resources/
        │   └── README.md                      # 校徽图片占位说明（可放入 school_logo.png）
        ├── scripts/
        │   ├── report_kit.py                  # python-docx 极简黑白排版工具库
        │   ├── minimal_fig_kit.py             # matplotlib 极简黑白工程绘图库
        │   └── export_and_verify.ps1          # Word COM 导出与逐页视觉验收脚本
        └── references/
            └── concrete_beam_checklist.md     # 混凝土课程设计防错清单
```

---

## 安装与使用

### 1. 克隆仓库并安装 Python 依赖

```bash
git clone https://github.com/fager-own/civil-course-design-skill.git
cd civil-course-design-skill
pip install -r requirements.txt
```

### 2. 作为 Agent Skill / Plugin 使用

- **Antigravity（作为全局 Skill）**：将 `skills/civil-course-design-report/` 复制到：
  - Windows：`%USERPROFILE%\.gemini\config\skills\civil-course-design-report\`
  - macOS / Linux：`~/.gemini/config/skills/civil-course-design-report/`
- **Antigravity（作为全局 Plugin）**：将整个仓库目录复制到 `~/.gemini/config/plugins/civil-course-design-report/`。
- **项目级使用（团队协作 / 其他 Agent）**：将 `skills/civil-course-design-report/` 放入你的工作区 `.agents/skills/`（或 `.claude/skills/`）目录中。

### 3. （可选）添加你的学校校徽

将校徽图片放入 `skills/civil-course-design-report/resources/` 并命名为 `school_logo.png`（或 `.jpg` / `.jpeg`），封面会自动居中排版；不放图片则生成干净的纯文字封面。

### 4. 快速体验示例

```bash
python examples/demo_overhang_beam.py
```

运行后会在 `examples/output/` 生成全套极简黑白影响线、弯矩/剪力包络图及一份完整的示例 Word 报告 `demo_report.docx`。

---

## Roadmap（后续扩展计划）

- [ ] 支持更多截面绘制模板（单箱单室箱梁、Π 形双肋梁、T 形梁、矩形梁参数化一键绘图）
- [ ] 增加预应力混凝土简支梁与双向板课程设计防错清单
- [ ] 增加 LaTeX / Typst 极简工程模板导出选项
- [ ] 完善跨平台（LibreOffice）无 Word 环境下的 PDF 导出脚本

---

## License

本项目基于 [MIT License](./LICENSE) 开源，欢迎 Fork、提 Issue 与 PR。
