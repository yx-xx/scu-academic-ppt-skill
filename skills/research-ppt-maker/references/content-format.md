# Content JSON

The generator accepts UTF-8 JSON. Paths are resolved relative to the JSON file. Only `title` and at least one non-empty section are required.

## Top-Level Fields

| Field | Type | Purpose |
| --- | --- | --- |
| `title` | string | Cover title. |
| `subtitle` | string | Optional cover subtitle. |
| `presenter`, `advisor`, `institution`, `date` | string | Optional cover metadata. |
| `cover_image` | string | Optional image path. |
| `navigation` | string[] | Optional navigator override; one to six labels. |
| `section_colors` | object | Optional mapping from section names to low-saturation six-digit hex accent colors. It never changes the green header. |
| `sections` | object[] | Ordered content sections. |
| `closing` | string or false | Closing text; defaults to `感谢聆听，敬请指正`. |

Each section uses `name` and either `slides` or the fields of a single slide directly. An optional section-level `color` overrides `section_colors` for that section. Do not create empty section slides simply to fill the navigator.

## Slide Fields

Common fields are `title`, `layout`, `summary`, `sources`, and `page_label`. `sources` can be a string or string array.

- `bullets`: `bullets` is an array of strings or `{ "label": "...", "text": "..." }`. Optional `images` accepts paths or `{ "path": "...", "caption": "..." }`.
- `comparison`: `columns` is an array of two to four `{ "title": "...", "bullets": [...] }` objects.
- `process`: `flow` is an array of three to six strings or `{ "title": "...", "text": "..." }` objects.
- `table`: `table` contains `headers` and `rows`; keep at most six columns and eight body rows per slide.
- `image_grid`: `images` contains one to six image paths or objects with `path` and `caption`.
- `cards`: `cards` contains two to six objects with `title` and `text`.

If `layout` is absent, the generator infers `process` from `flow`, `comparison` from `columns`, `table` from `table`, `image_grid` from `images` without bullets, and otherwise uses `bullets`.

## Example

```json
{
  "title": "面向复杂环境的智能系统研究",
  "subtitle": "开题汇报",
  "presenter": "姓名",
  "advisor": "指导教师",
  "institution": "学院 / 实验室",
  "date": "2026年9月",
  "navigation": ["研究背景", "研究问题", "研究现状", "研究内容", "技术路线", "实验设计"],
  "sections": [
    {
      "name": "研究背景",
      "slides": [
        {
          "title": "应用需求持续增长",
          "summary": "复杂环境要求系统同时具备准确感知、快速响应与稳定执行能力。",
          "bullets": [
            {"label": "场景", "text": "真实环境具有遮挡、动态变化与数据稀缺等特征"},
            {"label": "挑战", "text": "单一模块优化难以保证端到端任务表现"},
            {"label": "机会", "text": "融合建模与协同优化为系统级提升提供新路径"}
          ]
        }
      ]
    },
    {
      "name": "技术路线",
      "slides": [
        {
          "title": "总体技术路线",
          "layout": "process",
          "flow": [
            {"title": "数据构建", "text": "采集与清洗"},
            {"title": "模型设计", "text": "联合表示学习"},
            {"title": "策略优化", "text": "约束下求解"},
            {"title": "系统验证", "text": "消融与对比实验"}
          ]
        }
      ]
    },
    {
      "name": "实验设计",
      "slides": [
        {
          "title": "评价指标与对比方案",
          "layout": "table",
          "table": {
            "headers": ["实验组", "变量", "主要指标", "目的"],
            "rows": [
              ["基线", "原始方法", "准确率 / 时延", "建立参考"],
              ["完整方法", "全部模块", "准确率 / 时延", "验证整体效果"],
              ["消融实验", "移除单模块", "性能变化", "分析模块贡献"]
            ]
          }
        }
      ]
    }
  ]
}
```

## Content Limits

- Keep slide titles under roughly 28 Chinese characters.
- Keep summaries under roughly 70 Chinese characters.
- Use no more than seven bullet points, six process stages, six images, six table columns, or eight table rows on one slide.
- Split long tables and long arguments across slides; do not rely on tiny text.
