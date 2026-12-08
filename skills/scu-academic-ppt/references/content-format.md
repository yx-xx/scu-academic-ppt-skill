# Content JSON

Scale preparation to the task using [SKILL.md](../SKILL.md), and keep the content source aligned with the final deck. Read [content-planning.md](content-planning.md) when selecting or reorganizing content.

The generator accepts UTF-8 JSON. Paths are resolved relative to the JSON file. `title` and all six non-empty sections are required: 研究背景、研究问题、研究现状、研究内容、技术路线、实验设计, in that order.

## Top-Level Fields

| Field | Type | Purpose |
| --- | --- | --- |
| `title` | string | Complete editable cover title; a source-backed short paper/method name may be paired with the full topic in `subtitle`. |
| `subtitle` | string | Optional cover subtitle. |
| `presenter`, `advisor`, `institution`, `date` | string | Optional cover metadata. |
| `cover_image` | string | Only when the user explicitly requests an extra cover picture. It fits in the lower-left area without changing the default white/green split or cropping the picture. |
| `logo` | string | Optional replacement school-emblem image path; otherwise uses the skill asset. |
| `navigation` | string[] | Optional; defaults to `["研究背景", "研究问题", "研究现状", "研究内容", "技术路线", "实验设计"]`. When supplied, must equal that exact list. |
| `section_colors` | object | Optional mapping from section names to low-saturation six-digit hex accent colors. It never changes the green header. |
| `page_numbers` | boolean | Defaults to `false`. Set to `true` only when requested; adds bottom-right `current / total` numbering on all slides, including cover and closing. Validate with `--allow-page-numbers`. |
| `presentation_type` | string | Optional presentation type: `研究方案`、`中期进展`、`阶段结果`、`学术答辩` or `方法介绍`. It can help plan conclusion strength and page allocation; it is not a generation requirement. |
| `audience` | string | Optional planning note identifying the main audience and their expected prior knowledge. |
| `objective` | string | Optional planning note stating what the audience should understand, assess, or decide. |
| `duration_minutes` | number | Optional positive planned speaking time. |
| `argument_architecture` | string | Optional local planning emphasis retained for compatibility, for example `question_answer` or `model_mechanism`. It does not replace the research logic in [argument-architecture.md](argument-architecture.md). |
| `story_review` | boolean | Optional legacy boolean. It adds no required fields and does not certify content review. Inspect the visible deck using [story-review.md](story-review.md), regardless of this value. |
| `argument` | object | Optional planning object. Any of `why_it_matters`、`question_or_claim`、`what_is_missing`、`what_this_work_does`、`how_it_is_supported`、`what_can_be_concluded` may be recorded as useful; no complete set is required. Not automatically displayed. |
| `sections` | object[] | Exactly six content sections with the fixed module names and order. |
| `closing` | string or false | Closing text; defaults to `感谢聆听，敬请指正`. |

The default cover follows the fixed white-left/green-right layout in [SKILL.md](../SKILL.md#默认封面). The generator keeps all title and metadata text editable, fits long titles within the white region, and reports an error when text cannot fit instead of truncating it. Omitted metadata does not produce placeholder names or dates.

Each section uses a unique string `name` and either a non-empty `slides` array or the fields of a single slide directly. An optional section-level `color` overrides `section_colors` for that section. Do not create empty section slides simply to fill the navigator.

The six modules are built into this skill. Every project must use them even when the user does not repeat their names. Place project topics such as 总体方案、核心机制、数据构建、当前进展、验证计划 inside the appropriate module as slide titles or content. For missing material, keep the module and use an explicit `待补充` note. Cover and closing are separate from `sections`. The generator rejects other chapter lists even when `navigation` and `sections[].name` agree. The validator checks the fixed navigation with or without a source JSON; `--content content.json` additionally checks page counts, content-title sequence, and each content slide's active module.

## Research Logic and Results

Follow the research logic and results placement in SKILL.md, with detailed reasoning guidance in [argument-architecture.md](argument-architecture.md). Complete and check the mandatory companion Excel workbook before organizing the PPT narrative or pages. Optional JSON metadata or an additional traceability table can assist planning; these extra aids do not replace that workbook or prove that the visible argument works.

Keep one overall research goal for the entire thesis. Present that goal visibly on the first slide of the 研究内容 section (`sections[3].slides[0]`, or the section itself when using single-slide fields), before outlining how the research points jointly support it. Each research point must retain its corresponding problem, prior work and gap, research content, technical route, experiment plan, and possible innovation. Use consistent point names or labels across modules, show how the points jointly serve the overall goal in the research-content overview, and assess that goal from the combined evidence at the end. Shared data or experiments must state which points they support. Preserve the actual number of research points; the three-point example is not a required count for every thesis. These are content requirements, not new mandatory JSON fields or navigation items. The existing `objective` field describes the presentation purpose for the audience; it is not the overall research goal.

Inside `sections[5]` (`实验设计`), arrange the experiment design, actual results, interpretation, and answers to the opening questions. Use distinct result pages when results exist. `argument_role: "evidence"` can mark results, `"interpretation"` their analysis, and `"conclusion"` the question-by-question answer; design pages may use `"route"` or `"question"`. One role per slide describes its main purpose, not every detail. A proposal states the planned tests and missing results instead of fabricating outcomes. Do not add a seventh navigation item for results. Paper chapter headings need not follow the PPT navigator.

## Slide Fields

Common fields are `title`, `layout`, and `summary`. Optional planning fields are `argument_role`, `answers`, `depends_on`, `leads_to`, and `evidence_status`; `argument_role`, when supplied, may be `context`, `question`, `prior`, `gap`, `claim`, `mechanism`, `route`, `evidence`, `interpretation`, `limitation`, or `conclusion`. These fields document the argument and evidence boundary but are not automatically displayed or required. `evidence_status` is a descriptive string appropriate to the evidence, such as 实测结果、理论证明、文献综合 or 待验证假设; it is not a fixed five-state taxonomy. Necessary evidence qualifications and sources must appear in the visible content, rather than only in metadata. The generator does not add footer text, and page numbers are opt-in through `page_numbers`; place necessary citations and figure credits in the relevant bullet, table cell, or image caption.

- `bullets`: `bullets` is an array of strings or `{ "label": "...", "text": "..." }`. Alternatively, `body` is a newline-separated string; use one of `bullets` and `body`. Optional `images` accepts paths or `{ "path": "...", "caption": "...", "fit": "contain" }`; use it for a diagram, algorithm overview, trajectory, qualitative example, or result figure when that visual is part of the reasoning.
- `comparison`: `columns` is an array of two to four `{ "title": "...", "bullets": [...] }` objects.
- `process`: `flow` is an array of three to six strings or `{ "title": "...", "text": "..." }` objects. Use it for an end-to-end algorithm path, execution loop, data pipeline, or experiment route; include the meaningful input/output and feedback relation in the step text.
- `table`: `table` contains `headers` and `rows`; keep at most six columns and eight body rows per slide.
- `image_grid`: `images` contains one to six image paths or objects with `path`, `caption`, and optional `fit`. Use it for several scenes, trajectories, plots, or complementary visual evidence; do not shrink detailed diagrams into unreadable thumbnails. The default `fit: "contain"` preserves a complete diagram or plot; `fit: "cover"` fills the allotted area by cropping a photograph without stretching it.
- `cards`: `cards` contains two to six objects with `title` and `text`.

If `layout` is absent, the generator infers `process` from `flow`, `comparison` from `columns`, `table` from `table`, `cards` from `cards`, `image_grid` from `images` without `bullets` or `body`, and otherwise uses `bullets`.

Each slide must contain usable content for its layout. Titles should help identify the page’s actual point or specific question; metadata cannot compensate for a missing explanation. A title or summary alone is insufficient; use an explicit `待补充` bullet when appropriate. Do not mix layout payloads such as `table` plus `bullets`, or `flow` plus `images`: the generator rejects content that a layout would ignore. The built-in combination is `bullets` (or `body`) with optional `images`. When other relationships need a shared page, use the custom-body workflow in [body-layouts.md](body-layouts.md), preserving the shared style and source alignment. Split content only when that improves understanding; a one-off composition need not become a generic generator feature. Errors identify the section and slide so the source can be corrected without silently dropping content.

Before organizing slide content, layout, or generation, save and review the actual companion `.xlsx` required by [SKILL.md](../SKILL.md); its 六部分核心观点 sheet holds the core-argument draft. Mark page references as 待编排 at this stage, update them to actual slides after generation, and deliver the synchronized `.xlsx` and `.pptx` together. Put each section's essential statement explicitly in a visible `title`, body text, or suitable `summary`, with the necessary explanation and evidence. Planning fields and speaker notes do not display that argument. A section heading, module name, chart, or score alone cannot replace its substantive point. Use the main title or body for central claims; do not shrink them into captions or force long arguments into the summary band.

## Example

Minimal structure with explicitly missing evidence; replace the notes with source-backed content. See [example-content.json](example-content.json) for a hypothetical six-module argument and layout example with no required story metadata. Its literature gaps, hypotheses, and experiments are explicitly unverified; replace them with task-relevant project evidence and verified sources for a real deck.

```json
{
  "title": "科研汇报（结构示例）",
  "sections": [
    {
      "name": "研究背景",
      "bullets": [
        "待补充：应用场景、研究动机与需求"
      ]
    },
    {
      "name": "研究问题",
      "bullets": [
        "待补充：问题定义、挑战与目标"
      ]
    },
    {
      "name": "研究现状",
      "bullets": [
        "待补充：已有方法、文献及局限"
      ]
    },
    {
      "name": "研究内容",
      "bullets": [
        "待补充：一个总体研究目标、各研究点的内容及共同实现目标的关系"
      ]
    },
    {
      "name": "技术路线",
      "bullets": [
        "待补充：数据构建与实现流程"
      ]
    },
    {
      "name": "实验设计",
      "bullets": [
        "待补充：实验设计、实际结果、分析与研究问题回扣；未完成结果明确标为待验证"
      ]
    }
  ]
}
```

## Content Limits

- Keep slide titles under roughly 28 Chinese characters.
- Keep summaries to roughly 45 Chinese characters so they fit the 16 pt summary band; move longer arguments into the slide body or another slide.
- Keep image captions concise; captions and table cells use at least 16 pt, like other substantive slide content.
- Use no more than seven bullet points, six process stages, six images, six table columns, or eight table rows on one slide.
- Split long tables and long arguments across slides; do not rely on tiny text.
