# SCU Academic PPT Skill

支持按原 Excel 栏目梳理论文、组织研究论述和制作中文科研汇报：以**一个总体研究目标统领各研究点**，每个点的问题、研究现状、研究内容、技术路线、实验方案与可能的创新点一一对应，各点共同实现总体目标。总体研究目标固定放在“研究内容”板块的第一页，先讲整体目标，再概述各点关系。按背景、问题、现状与缺口、研究内容、技术路线、验证与结果形成论述闭环，讲清**贡献、关键关系和证据支持的结论**。保留六模块导航及绿色页眉校徽风格，结果与分析归入第六模块。按任务范围核验材料，直接复用可信内容，不默认增加确认或过程文档。

**每次研究 PPT 的固定流程：先完成 Excel 关键内容梳理 → 再组织 PPT 论述与页面 → 制作 PPT → 同步交付 Excel 与 PPT。** Excel 是制作过程自然形成的配套产物，无需用户另行要求。统一由 [scu-academic-ppt](skills/scu-academic-ppt/SKILL.md) 完成：先按内置 [Excel 内容梳理规则](skills/scu-academic-ppt/references/research-outline.md) 生成实际工作簿并重新评判，再组织 PPT 内容与页面；关键句直接出现在对应页面的标题或正文中，并由解释和证据支撑。

Excel 固定生成“论文梳理”和“六部分核心观点”两张表，沿用原八栏及逐点对应，共有目标在三点行中合并。整篇先讲通“研究对象与背景 → 研究问题 → 现状能解决与未解决的部分 → 由缺口引出的研究内容 → 技术路线 → 实验设计 → 实际结果与路线评价 → 回答原问题并评估总体目标”；每行再落实一个研究点的对应论证。Excel 完成后及 PPT 成稿后，按 [重新评判机制](skills/scu-academic-ppt/references/story-review.md) 找出并修正断点，再复核前后联系；格式检查不代替内容推导。第二张表承载核心观点稿；制作 PPT 前页码写“待编排”，成稿后同步实际页码及关键内容，一同交付 `.xlsx` 与 `.pptx`。生成器与成稿检查见 [Excel 固定格式](skills/scu-academic-ppt/references/excel-format.md)。

每次输出默认使用内置标准封面：左侧白底与深绿大标题，短绿线下放研究主题，右侧四分之一为通高绿色竖栏与白色校徽。封面已写入生成器，并保存在 [内置样式模板](skills/scu-academic-ppt/assets/style-template.pptx) 的第一页。

## 安装

只安装 `scu-academic-ppt` 一个 skill，已内置 Excel 梳理、逻辑重新评判、表格生成和 PPT 制作流程。

```bash
skill_dir="${CODEX_HOME:-$HOME/.codex}/skills/scu-academic-ppt"
mkdir -p "$skill_dir"
cp -R skills/scu-academic-ppt/. "$skill_dir/"
```

## 使用

```text
请使用 $scu-academic-ppt，根据项目材料先完成配套 Excel 的关键内容梳理，再组织论述和制作科研汇报；各部分关键句直接写入 PPT，讲清贡献、方法与证据，最后一同交付 Excel 与 PPT。
```

PPT 依赖：Python 3.10+、`python-pptx`、Pillow；渲染另需 LibreOffice 和 `pdftoppm`。Excel 生成使用工作区自带 Node.js 与 `@oai/artifact-tool`，格式定稿与检查仅依赖 Python 标准库。详见 [SKILL.md](skills/scu-academic-ppt/SKILL.md)、[JSON 格式](skills/scu-academic-ppt/references/content-format.md) 和 [版式示例](examples/clean-layout/简洁版式示例.pptx)。
