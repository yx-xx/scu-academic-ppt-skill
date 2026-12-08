# Body Layouts

Keep the green header and the fixed six-module navigator: 研究背景、研究问题、研究现状、研究内容、技术路线、实验设计. Use the common content left edge at 0.72 in, a white unboxed title with a slim accent, and a fine rule below it. Start ordinary body content around 2.50 in. The body may be diagram-dominant when the algorithm relation is the main point; do not force every slide into a text-first layout. Leave room for the optional pale summary strip at 6.48 in; do not add another outer frame.

## Choose the Structure

- **Bullets**: use short bold labels followed by quieter supporting text when there are a few main points. Keep dense points in a single text level and split overly long arguments. Avoid numbering points that do not form a sequence.
- **Comparison**: align alternatives in equally sized pale rectangular columns with a small accent rule. Use dark text rather than a large colored heading block. Align corresponding points so the reader can compare directly.
- **Process**: show real stages along a fine connected timeline, with small numbered nodes, concise stage titles, and short supporting text. For an algorithm, include the meaningful input, output, condition, or feedback relation so the process explains execution rather than just naming modules. Avoid oversized rounded boxes and heavy arrows.
- **Table**: use a light header, dark labels, subtle alternating row fills, and horizontal rules. Align the first column left and comparable values consistently. Preserve readable text rather than compressing a wide table.
- **Images**: allocate most of the figure area to the images, with plain captions underneath. Use images for system diagrams, algorithm flows, trajectories, qualitative examples, plots, or task scenes when they reduce explanation burden. Use a balanced 2 × 2 grid for four simple figures. Use one or two detailed plots per slide; larger grids are for simple scenes or overview thumbnails, not for shrinking plot labels. Keep diagrams and plots complete with `fit: "contain"`; use `fit: "cover"` only for photographs that tolerate cropping.
- **Cards**: use flat pale panels only for genuinely parallel questions, contributions, or metrics. Align titles and explanations left; use a balanced 2 × 2 grid for four cards. Avoid large empty pill shapes, shadows, and nested cards.

Use 26–28 pt for ordinary slide titles, about 20–21 pt for short labels, and 18–20 pt for ordinary text when space allows. Keep substantive content at least 16 pt. Emphasize titles and key labels rather than making entire paragraphs bold. Use one section accent, dark main text, and muted supporting text; do not add a separate color to every item.

The summary is a single optional takeaway in a pale strip with dark text, not a second title or a persistent footer. Necessary citations belong next to their claim, table, or figure. Always inspect rendered slides: structural checks do not establish visual quality.


## Choose the visual for the relationship

State what the audience should understand from a figure before choosing its form. A variable relation, spatial arrangement, derivation, before/after comparison, or evidence plot may explain the study better than a system architecture. Label the relevant objects, relations, and conditions; distinguish causation, association, and logical dependency. Boxes and arrows alone do not explain a mechanism.

For complex material, establish enough of the whole to locate the detail. Reusing a figure with different highlights can preserve context. Use only the global, local, and evidence views the argument needs; there is no required figure inventory. A negative result figure should explain whether it challenges the hypothesis, identifies a boundary, or leaves the claim unevaluable.

## Custom bodies within the shared style

The six JSON layouts are conveniences. When a table and explanatory diagram must be read together, or a derivation needs spatial annotation, preserve that relationship on the same page if it remains readable. Do not force it into disconnected slides or shrink it to fit a preset.

Use the generator for the shared deck framework, then adjust the relevant body with editable PowerPoint shapes or `python-pptx`, reusing helpers such as `add_text`, `add_shape`, and `add_figure` as useful. Preserve the header, emblem, navigator, title, active module, section palette, shape names used by validation, and readable type sizes. Keep the final content and source aligned. Do not pass mixed JSON payloads that the preset would ignore; its content-loss guard remains in place.

Render and inspect modified pages and their transitions, then run structural validation against the matching source. A reusable improvement can be added to the generator later; a one-off composition does not require a new generic layout or component system.
