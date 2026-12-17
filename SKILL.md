---
name: academic-template-adaptation
description: Adapt a research presentation to the actual native PowerPoint template, preserving editable slides, figure proportions and traceable scientific evidence; verify the rendered PDF and per-slide previews.
---

# Academic template and layout adaptation

Read the actual /input/case.json and task.md before planning. Discover the supplied target presentation, any actual starting presentation, full paper/data and the case's output contract, audience, slide count and talk time. Never invent input paths, results, sources, figure labels or numeric evidence. Do not use a generic presentation if the mandatory template is unavailable.

## A short execution path

1. Run the inventory from the installed Skill directory:

       python /skills/weekly-skill/inspect_input.py --input /input --out /app/work/inspection.json

   Read the actual files and use the inventory to identify unique master/layout choices, available native title/text/figure slots and source page/slide locators. A template and the deck being migrated are separate artifacts. Inspect the actual populated pages, especially title, dense results, and last slide. Read figures, captions and methods from the full source; don't infer a chart's result from a filename. Use the case's actual audience, timing and page constraints, not the synthetic example.
2. Write /app/work/plan.json with slides in required order. For a format-only migration set each slide's one-based source_slide, retain content and native visual objects, and select a real compatible target layout. Omit title, bullets and notes to inherit original values for a format-only case. Carry over source wording and units; revised wording is a separate authorized change. Use unchanged figure/table semantics, reference IDs, notes, units and uncertainty. For creation, provide title, bullet strings and short speaker notes with a pacing/transition cue (seconds: per-slide positive number for case timing), one claim per slide, supported by source quotes. Prefer an exact unique layout name or inspect and use a zero-based layout index. Keep a coherent research question → method → evidence → conclusion spine within the fixed count; do not exceed the stated duration. Lay out code/figures/readable notes using the original source; respect required logos, footer, page IDs and fonts, and do not substitute new branding. If the case explicitly specifies footer_text, date_text, or slide_number, use those case-wide or per-slide values and the actual optional template slots; never recycle sample-slide values. Preserve figure aspect and keep caption inside the slide. Never shrink body copy below the template's readable limit to force a fit.
3. Supply evidence entries on each claim-bearing slide: file path relative to /input, page (PDF) / slide (PPTX) / line (text) where available, short literal source quote, and the exact authored claim. Use real figure or section locators when available. An actual image can be placed using visual.path from /input. For a source PDF figure, pass visual.source_pdf, visual.page (one-based physical PDF page), visual.bbox [x0, y0, x1, y1] (top-left physical PDF points), and visual.caption. The helper renders the actual cropped source and records page, bounds and image hash; inspect the crop for labels, axes and legend. For recovered starting-deck content, record that it was inherited; it is not a license to invent independent evidence. Explicitly note disputed numbers, absent source pages, unsupported edits and font substitutions.
4. Run the editable and rendered delivery:

       python /skills/weekly-skill/run.py --input /input --work /app/work --output /app/output --plan /app/work/plan.json

   Expect presentation.pptx, an actual LibreOffice presentation.pdf, previews/slide-NNN.png, and result.json when supported. The output directory must start empty. For iterative work run into a fresh staging directory and place only the verified final artifacts in /app/output; keep an honest partial promptly if a requirement cannot be fulfilled. If the real output contract differs in field meanings, precise paths, enum values or nesting, honor that case contract using the actual artifact paths and measured checks. Never populate a required field with a fabricated artifact.
5. Open the real PNGs/PDF, including the long-text/results page and the last slide; compare with original deck and source page. Inspect main claim, caption, footers, text wrapping, margins, figures and charts after rendering, not just strings in XML. A nominal name/size match does not prove template fidelity or glyph quality. Record page, affected object, original and new layouts, severity and exact remedy or reason for every material deviation. Technical checks do not grade the paper's science. Leave an editable partial with an explanation if the renderer cannot produce or validate the requested preview.

## Practical safeguards

- Inspect space before templating; split only within the original page count and never omit a required result. Move evidence detail to notes only when the case permits. Do not map two required objects to the same placeholder or cover the footer with new content.
- Keep legitimate figures as source images or native charts/tables; use natural aspect ratios, maintain numeric series, units and text, and document scaling/crop. Keep visual thumbnails separate; a deck of slides flattened into images is not an editable result.
- Don't flatten or pretend to preserve shapes the helper cannot carry. Know which editable shapes are supported; mark SmartArt, media, failed export, missing fonts, unmatched layouts or incompatible native objects in result.json and provide next steps.
- After a fix reopen the PPTX and rerender from the final native bytes. Confirm all slide numbers and evidence links still correspond. Do not substitute the synthetic example for any official input. One inventory, one grounded plan, one real render, then targeted corrections usually suffice within the time/request budgets.
