# thesis-format-workflow

一套通用的中文毕业论文（`.docx`）**修改、审校与排版工程化工作流技能**（Agent Skill）。

不绑定任何特定院校的固定模板，也不预设具体学科领域，以**用户提供的参考范本**为唯一格式基准，覆盖从版本基线、分层审校、跨源一致性核验、去 AI 味、底层 OOXML 安全操作到 PDF 复查的完整闭环。

## 核心特性

- **六阶段标准作业流程（Stage 0 ～ Stage 5）**：Git 基线与批注提取 → P0～P3 四级审计 → 跨源交叉核验 → 学术润色与去 AI 味 → OOXML 安全排版 → PDF 版式核查与计数防回归。
- **P0 ～ P3 四级审计矩阵**：按答辩风险将问题分为口径逻辑硬伤（P0）、计算与验证错误（P1）、批注遗留与缺图（P2）、措辞与排版细节（P3），先审后改。
- **六条跨源交叉核验链路**：打通“摘要↔绪论↔结论、正文↔表格↔图注、理论公式↔计算与验证结果、方法实现描述↔附录材料/代码、上标引用↔参考文献、标题↔自动目录”。
- **OOXML 防误删保护**：明确区分真正空段与包含 `m:oMath`、`w:drawing`、`w:sectPr`、`w:br`、`w:fldChar` 等元素的段落，避免批量清理误删公式或图片。
- **可配置体检与排版脚本**：支持统计公式/图片数量，检测默认字体、页边距、样式定义、公式制表位、未加超链接的上标引用、图片缩进/居中及表格单元格首行缩进。

## 目录结构

```text
thesis-format-workflow/
├── SKILL.md                  # 完整六阶段 SOP、对照表、红线规范与脚本说明
├── README.md                 # 项目说明与接入指南
├── .gitignore
└── scripts/
    └── format_thesis.py      # 可配置的 .docx 格式体检（audit）与应用（apply）脚本
```

## 接入为 Agent Skill

将本仓库克隆或复制到你的 Agent 技能目录（如 `~/.codex/skills/`、`~/.gemini/config/skills/` 或项目级 skills 目录）：

```bash
git clone https://github.com/tongshaonb666-glitch/thesis-format-workflow.git
```

在对话中提供目标 `.docx` 初稿以及参考范本/格式要求，Agent 即可按 `SKILL.md` 中的工作流执行审校与排版。

## CLI 脚本用法

### 环境依赖

- Python 3.10+
- [`python-docx`](https://python-docx.readthedocs.io/)

```bash
pip install python-docx
```

### 运行命令

```bash
# 1. 只读体检（输出统计计数 + 格式问题列表，不改动原文件）
python scripts/format_thesis.py audit "<目标初稿.docx>"

# 2. 应用基础格式并输出到新文件（推荐）
python scripts/format_thesis.py apply "<目标初稿.docx>" -o "<统一格式后.docx>"

# 3. 省略 -o 时自动生成 *_bak.docx 备份后再就地应用
python scripts/format_thesis.py apply "<目标初稿.docx>"
```

## 按目标范本自定义参数

打开 `scripts/format_thesis.py`，根据你提供的参考范本修改顶部常量即可：

- `PORTRAIT_PAGE`：纵向正文节纸张尺寸、上下左右页边距、页眉/页脚距边界距离。
- `DOC_DEFAULTS_FONTS`：默认西文字体（`ascii` / `hAnsi` / `cs`）与中文字体（`eastAsia`）。

> 提示：应用脚本后请运行 `audit` 复查、导出 PDF 逐页检查留白与三线表渲染（尤其是 WPS 兼容性），并在 Word/WPS 中 `Ctrl+A` 后按 `F9` 更新目录及交叉引用域。
