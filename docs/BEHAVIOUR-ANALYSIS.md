# Behaviour analysis and parity

How Chart Craft's behaviour was worked out, and how far it matches.

## Method

Black-box only:

1. Read the public think-cell user manual for what each chart and annotation does.
2. Read the chart parts (standard Office Open XML) inside the presentations in the
   user's own folder, to see which chart kinds occur and to import them.
3. Re-implement the behaviour from scratch and pin it with tests.

think-cell's program was **not** decompiled or disassembled, and its private data
objects were not parsed. No think-cell code, templates or artwork are included.

Pages used: [chart annotations](https://www.thinkcell.com/en/resources/manual/chartdecorations),
[column, line and area charts](https://www.thinkcell.com/en/resources/manual/column-line-area-charts),
[waterfall charts](https://www.thinkcell.com/en/resources/manual/waterfall). Pie, scatter,
Mekko and Gantt behaviour comes from general knowledge of these chart families; their
manual pages were not read for this analysis.

## Calculation rules reconstructed

| Rule | Chart Craft |
| --- | --- |
| CAGR = (end / start)^(1/n) − 1, n from the category years or dates, 30/360 for part years | `src/core/calc.js` |
| Difference arrow modes: relative, relative reversed, absolute | `difference()` |
| Waterfall `e` cell: total of the running sum; several segments per column, one `e` at most | `resolveWaterfall()` |
| `e` in the first column is solved backwards from the last column | `resolveWaterfall()` |
| Mixed-sign column: the running sum continues from the signed total | `resolveWaterfall()` |
| Removing a connector starts a new sum | waterfall `breaks` |
| A moved connector continues the sum from that column's level | waterfall `from` |
| Average value line: arithmetic mean of totals; width-weighted on Mekko | `src/core/annotations.js` |
| 100% value can be overridden by a `100%=` row | `categoryData()` |
| Missing line and area values are interpolated unless turned off | `interpolate()` |

## Parity

**Yes** works. **Part** works with the stated gap. **No** is not built.

| Function | Status | Gap |
| --- | --- | --- |
| Stacked, clustered, 100% columns and bars | Yes | |
| Segment order (sheet, reverse, ascending, descending) | Yes | Waterfall and area: sheet or reverse |
| Gap width, category gaps | Part | Set in the panel, not by dragging |
| Stacked clustered columns | Part | Built with gap 0 and category gaps |
| Butterfly | Yes | Own chart type |
| Line, smoothing, markers, interpolation | Yes | |
| Date or number X axis on line charts | Yes | Dates automatic; plain numbers when chosen |
| Secondary Y axis | Yes | |
| Error bars, football field | Part | One low/high pair per line chart |
| Stacked and 100% area | Yes | |
| Combination chart | Yes | |
| Waterfall, build-up and build-down | Yes | |
| Waterfall connectors: remove, restore, start from an earlier column | Part | In the app and pane, not on the slide; one connector into each column |
| Force a waterfall column to the baseline | Part | By removing its connector; no force-top option |
| Mekko (% and unit axis), ridge | Yes | |
| Pie, doughnut | Yes | |
| Scatter, bubble, trend line, partition lines | Yes | |
| Gantt: tasks, milestones, groups, today line | Part | One bar per row; no brackets or dependencies |
| Total and level difference arrows, drag to columns | Yes | Ends cannot attach to a value line |
| Difference label as % of datasheet 100% | Yes | |
| CAGR arrows, including one per successive selected pair | Yes | |
| Series CAGR in series labels | Yes | |
| Value lines, nudge with arrow keys | Part | Label side is fixed |
| 100% indicator | Part | Right side only |
| Series connectors | Part | Whole chart, not per segment |
| Universal connectors | Part | Free arrows; they do not snap to objects |
| Axis break | Yes | |
| Excel data links | Part | Desktop app only |
| Automation from data files | Part | Own JSON format, not think-cell's |
| Harvey balls, checkboxes, process flow, text boxes, tables | Yes | |
| Agenda | Part | A list; does not update itself |
| On-slide floating toolbar, right-click menu, live dragging | No | Not offered by the Office add-in API |
| Slide library of templates | Part | Imports the native charts from your files only |

Radar and sunburst are also included because the user's files contain them.
