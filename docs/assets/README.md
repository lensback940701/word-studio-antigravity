# README visual assets

- `word-studio-hero.png`: AI-generated concept illustration, not an application screenshot. Created with the built-in image generation tool on 2026-12-09; a second edit removed pseudo-text from the tracked-change illustration.
- `workflow.svg`: deterministic diagram of the actual live Word and offline DOCX routes. It embeds outlined lettering and has no remote fonts or scripts. Semantic source: [workflow.mmd](../diagrams/workflow.mmd). Redraw with [draw_workflow.py](../../scripts/draw_workflow.py).

## Hero generation prompt

```text
Use case: ads-marketing
Asset type: wide GitHub README hero illustration for an open-source plugin, landscape about 2:1.
Primary request: A polished editorial software illustration for Word Studio for Antigravity. The central idea is that a Microsoft Word document stays open while the user collaborates with AI on that same active document, using comments and tracked changes.
Scene and subject: On a luminous warm-white background, show two elegant floating desktop windows connected by a subtle continuous blue-and-teal loop. The left window is a conceptual Word document with a clearly visible page, blue text selection, a small comment card, red deleted text and green inserted text. The right is a conceptual Antigravity App conversation with a small inline document preview and an AI reply. Both windows remain open. The connection conveys user-directed interaction on one document, not automatic background synchronization. No people.
Style: sophisticated calm product illustration, crisp geometry with slight depth and soft shadows, refined typography, plenty of negative space, deep navy lettering, restrained cobalt blue and teal accents. Not a screenshot; not photorealistic. No official Microsoft, Google or Antigravity logos or brand icons.
Composition: large left-aligned title in the upper quarter, two conceptual windows across the center and lower half. Maintain a clear visual hierarchy and make the document page the focal point. Render interface body text as short abstract lines, not legible gibberish.
Text verbatim and only these meaningful headings: "WORD STUDIO"; beneath it "FOR ANTIGRAVITY"; in the two window title bars "Word" and "Antigravity App"; a small bottom tagline "Keep Word open. Keep the conversation going."
Constraints: no feature matrix, no arrows with technical labels, no exact product screenshot, no fake statistics, no watermarks. Do not depict a closed Word window or duplicated output documents. The final asset should look appropriate at the top of a serious open-source project README.
```

## Final targeted edit

```text
Use case: precise-object-edit. This is the generated Word Studio README hero illustration. Change ONLY the tracked-changes row near the lower left of the Word page: remove every nonsensical letter there and replace that row with two simple clean abstract text bars, a short thin red bar with a red strike-through stroke across its center and a longer green bar inside pale green highlighting, with no letters or words in that row. Preserve absolutely all other composition, colors, spacing, connected open windows, typography, and the exact existing heading/title-bar/tagline texts. This is a minimal cleanup of that one row, not a redesign.
```
