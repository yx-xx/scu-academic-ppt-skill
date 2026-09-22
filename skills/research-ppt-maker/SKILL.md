---
name: research-ppt-maker
description: Create or revise Chinese academic and research presentation decks in the user's green-header, school-emblem style. Use when the user provides research material and asks for a PPT, research defense deck, proposal deck, technical report, or slides matching the supplied reference presentation.
---

# Research PPT Maker

Turn the user's source material into a concise, evidence-faithful research deck. The defining visual system is a full-width green header, a white school emblem at the upper left, and a persistent horizontal research-section navigator.

## Workflow

1. Read all supplied material and inspect any supplied PPT before drafting. Treat the closest user-supplied PPT as the visual authority; use this skill's defaults only where it is silent.
2. Build a slide outline around the material actually available. The usual navigator is `研究背景 / 研究问题 / 研究现状 / 研究内容 / 技术路线 / 实验设计`; rename or omit a section only when the source content calls for it.
3. Preserve claims, numbers, citations, equations, and terminology. Do not invent experimental results, references, participants, dates, or technical details. Mark unresolved facts in the working JSON, not as polished claims in the deck.
4. Prefer one argument per slide. Split dense source material instead of shrinking it below readable presentation sizes. Use diagrams, tables, and source visuals when they make the argument easier to scan.
5. Read [references/content-format.md](references/content-format.md), create a UTF-8 JSON file, and run:

   ```bash
   python3 scripts/make_ppt.py content.json output.pptx
   ```

6. Run structural checks:

   ```bash
   python3 scripts/validate_ppt.py output.pptx
   ```

7. Render the deck and visually inspect every slide for overflow, bad crops, weak contrast, and accidental overlap:

   ```bash
   python3 scripts/render_ppt.py output.pptx --output-dir rendered
   ```

8. Revise and repeat validation after every material edit. Deliver the `.pptx`; keep intermediate JSON or rendered previews only when they help the user continue editing.

## Non-Negotiable Style

- Use 16:9 slides and a white body. Keep the full-width header band fixed at `#54814F`; section colors must never recolor that band.
- Keep the school emblem at the upper left. Use [assets/school-emblem.png](assets/school-emblem.png) unless the user supplies a replacement.
- Show the navigator on every content slide. Make the active section bright white and larger; keep inactive sections subdued. Keep its underline visually attached to the label with only a small gap; the default generator uses a `0.03 in` gap below the navigation text box.
- Use `微软雅黑` for body and navigation text and `黑体` for major titles. Use common cross-platform fallbacks when those fonts are unavailable.
- Keep body text at 16 pt or larger in ordinary layouts. A slide with more than seven substantive bullets must be split.
- Do not repeat the active section name in a separate upper-right badge; the header navigator already provides that context.
- Give each section one consistent, low-saturation accent for title outlines, content frames, markers, cards, process nodes, table headers, captions, and summary bands. Default mapping: background `#5E7658`, problem `#936158`, status `#587080`, content `#4F7471`, route `#706677`, experiment `#87704E`. Keep the header itself green.
- Derive pale fills and lighter borders from the section accent. Avoid vivid, neon, or highly saturated colors; use cyan only for a genuinely important technical highlight, not decoration.
- Preserve generous white space. Avoid decorative gradients, floating ornaments, and unnecessary card stacks.
- Include source notes in the slide footer when the material supplies citations or external figures.

## Layout Selection

- `bullets`: claim plus supporting points; optionally pair with one or two images.
- `comparison`: two to four alternatives, prior methods, or before/after states.
- `process`: technical route, method stages, or an experiment pipeline.
- `table`: controlled comparisons, parameters, datasets, or quantitative results.
- `image_grid`: experimental scenes, qualitative results, or application examples.
- `cards`: a compact set of research questions, contributions, or metrics.

Let `make_ppt.py` infer the layout from `flow`, `columns`, `table`, or `images` when `layout` is omitted. Use [assets/style-template.pptx](assets/style-template.pptx) only as a visual fallback; the JSON generator is the editable source of truth.

## Visual Evidence

Use user-provided figures first. Crop photographs without distorting them. Never fabricate charts or results. If an explanatory diagram is needed, build it from editable PowerPoint shapes when practical; use a generated bitmap only when the user has authorized image generation and the image is illustrative rather than evidentiary.
