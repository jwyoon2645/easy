---
name: ppt-executive-redesign
description: Analyze an existing PPTX end-to-end and create a management-ready redesign while preserving source facts. Use for requests to tear apart, audit, summarize, redesign, or executive-brief a PowerPoint deck, especially Korean business, sales, strategy, and performance presentations.
---

# PPT Executive Redesign

Turn an existing PowerPoint into a concise, decision-oriented executive presentation without overwriting the source.

## Non-Negotiable Rules

- Preserve the source PPTX. Always create a separately named output file.
- Treat all extracted numbers, dates, customer names, product names, and statuses as source facts.
- Do not silently correct suspected errors. Show them on a data-quality slide or in the completion report.
- Clearly distinguish actual, target, cumulative, forecast, opportunity, and risk-adjusted forecast.
- Recalculate important percentages and totals from displayed inputs. Flag differences caused by rounding or inconsistent formulas.
- Keep detailed source tables in an appendix when they are removed from the main narrative.
- Use a minimum of 8 pt for appendix tables and 10 pt for normal body text.
- Use 16:9 unless the source or user explicitly requires another ratio.
- Prefer editable native PowerPoint shapes, text, tables, and charts over slide screenshots.
- Do not claim visual rendering was checked unless PowerPoint, LibreOffice, or another renderer was actually used.

## Workflow

### 1. Locate And Protect The Source

1. Resolve `@//server/share/...` paths as UNC paths when appropriate.
2. Verify the exact source file exists.
3. Record the source path and create an output name such as `(PPT스킬 리디자인).pptx`.
4. Never save over the original.

### 2. Prepare The PPTX Toolchain

Check for:

- Microsoft PowerPoint COM automation on Windows.
- LibreOffice `soffice` for rendering or PDF conversion.
- Python package `python-pptx` for package-level inspection and generation.
- Pillow for image inspection.

If `python-pptx` is missing, install it with:

```powershell
python -m pip install python-pptx
```

Use `scripts/inspect_pptx.py` to extract structure and content:

```powershell
python scripts/inspect_pptx.py "source.pptx" "report.json"
```

### 3. Audit Every Slide

For every slide, capture:

- Slide number and layout.
- Text in reading order.
- Tables and all cell values.
- Charts, chart types, series names, categories, and embedded values when available.
- Images, dimensions, and placement.
- Fonts, font sizes, colors, and recurring layout patterns.
- Out-of-bounds objects and unusually small text.

Build a slide-by-slide content map before redesigning.

### 4. Recalculate And Diagnose

Recalculate and compare:

- Actual divided by target.
- Cumulative divided by annual target.
- Remaining gap.
- Forecast versus target.
- Component sums versus displayed totals.
- Group subtotals versus grand totals.
- Margin versus markup when cost and selling price are shown.

Classify findings as:

- Executive insight.
- Rounding difference.
- Ambiguous definition.
- Likely typo.
- Formula or reconciliation issue.

Do not alter ambiguous data without source confirmation.

### 5. Build The Executive Story

Default narrative for sales and performance decks:

1. Cover.
2. Enterprise scorecard.
3. Landing forecast and gap bridge.
4. Executive decisions and top risks.
5. Business-unit scorecard.
6. Variance drivers and actions.
7. Business-unit risks and deadlines.
8. Cross-functional execution roadmap.
9. Data-quality review.
10. Management action register.
11. Detailed source tables as appendices.

Lead with the decision, not the reporting template. Remove repeated section mechanics while preserving facts.

### 6. Design System

Use a restrained corporate system unless the source has a strong established brand:

- Background: near-white `#F5F7FA`.
- Primary ink: navy `#10233F`.
- Positive/action: green `#00703C`.
- Secondary/data: blue `#2563EB`.
- Risk/watch: orange `#E97132`.
- Critical/error: red `#C43D3D`.
- Muted text: slate `#64748B`.
- Korean font: `맑은 고딕` or an installed corporate Korean font.

Apply:

- One clear takeaway per slide.
- Consistent KPI cards.
- Direct chart labels where practical.
- Limited decoration and generous margins.
- Repeated business-unit section structure.
- Status labels such as contracted, ordered, under review, proposed, and at risk.

### 7. Preserve Detail

When compressing a source deck:

- Keep all decision-relevant facts in the main deck.
- Move dense operational narratives and product-level tables to appendices.
- Repeat table headers across appendix slides.
- Keep original units visible.
- State when figures are aggregated from rounded detail.

### 8. Validate The Output

Run the included validator:

```powershell
python scripts/validate_pptx.py "redesigned.pptx"
```

Also test the PPTX ZIP package:

```powershell
python -m zipfile -t "redesigned.pptx"
```

Required checks:

- File opens through `python-pptx`.
- Slide count is plausible.
- No empty slides.
- No negative coordinates.
- No objects extend outside the slide.
- No text smaller than 8 pt.
- Critical KPIs and appendix tables are present.
- Output copy hash matches the generated local file when copied to another location.

If rendering is available, render every slide and inspect for clipping, overlap, broken glyphs, chart-label collisions, and unreadable tables.

### 9. Completion Report

Report:

- Exact output path.
- Slide count and major sections.
- Most important executive insights.
- Data-quality items that remain unresolved.
- Validation performed and any limitations.
- Confirmation that the original file was not modified.

## Included Scripts

- `scripts/inspect_pptx.py`: Extracts presentation metadata, slide text, tables, chart series, shape positions, fonts, and colors into JSON.
- `scripts/validate_pptx.py`: Checks slide dimensions, empty slides, out-of-bounds shapes, and text smaller than 8 pt.
