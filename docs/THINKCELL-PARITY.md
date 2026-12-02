# Matching think-cell: what it does, and where Chart Craft stands

Goal (from Hamza): Chart Craft should behave like think-cell overall. This file records think-cell's behaviour as seen by using it
in PowerPoint for Mac (screenshots in `docs/e2e/19-21`), plus Hamza's own reference screenshots. Only behaviour and layout are copied;
no think-cell code, icons or files are used.

| think-cell behaviour (observed) | Chart Craft |
|---|---|
| Ribbon: Library, one **Charts** gallery of 16 tiles (Stacked Column/Bar, 100%, Clustered, Build-Up/Build-Down Waterfall, Mekko % axis, Combination, Line/Profile, Stacked Area, 100% Area, Mekko unit axis, Pie, Doughnut, Scatter, Bubble, Gantt/Timeline) | **Done**: same single gallery, same order and names; other types under "More charts" |
| Element buttons (text box, shapes, harvey, checkbox, table, images), Data Links, Slide Workbook, New Excel Link | Partly: text box, shapes, harvey, checkbox, table; no Data Links / images / Excel links on the ribbon (Edit in Excel exists) |
| Align / Distribute / Swap / Scale object groups on the ribbon | **Done** (Align, Distribute, Size, Swap, On slide) |
| CAGR arrow: straight arrow rising with the data, oval label on it | **Done** (this branch) |
| Level-difference arrow with anchors at both ends, shown as % or figure | **Done** (anchor dots, Start/End, % / Figure) |
| Click a value label: floating panel with value type (Absolute/Percentage), the value field, x10^n scale, font, colour, rotation, "Convert to editable text" | **Done as a selection card in the pane**: Labels (Absolute/Percentage/Value (percent)), Value field, Show in (x10^0 to x10^9), Decimals, font size, text colour. No rotation, no "Convert to editable text". Observed: Percentage relabelled the chart; Value 29 to 45 updated the total |
| Click a segment: drag handles change its value; live tooltip "Series 3 21.8"; floating panel: segment order, category order, font, text colour, fill, outline, chart-type switcher row | **Mostly done** in the pane: Segments / Categories order, series fill, hide labels, font, text colour, chart-type row. No outline in the card (ribbon Outline works), no drag handles, no tooltip (Office JS) |
| Click a category label: edit in place, writes to the datasheet | Same as labels: retype, Apply slide edits |
| Radial menu around a selected chart (Excel, delete, size, align, break axis, totals, legend, series connectors, ...) | Substitute: button strip below the slide (Data, Excel, CAGR, Diff, Avg, Text). Office JS has no way to draw a floating menu over the slide |
| Datasheet icon at the chart's bottom-right | Substitute: Data/Excel on the strip |
| New chart fills an empty content placeholder (orange highlight) and replaces it | **Done** (rectangle taken from the slide or its layout; observed). No highlight while hovering (Office JS) |
| Axis break handles, segment value labels formats, series connectors, totals | Exist in the desktop editor's chart options; not reachable from slide handles |

## Hard limits of Office JS (cannot match)
No mouse hover/drag events on the slide, no floating menus or tooltips over the slide, no right-click menus, no grouping of redraws into one Undo step, and Mac PowerPoint
does not auto-load developer add-ins. Anything above marked "Substitute" is the nearest thing possible.

## Next candidates (largest gaps first)
1. Data Links / Slide Workbook equivalents.
2. Label rotation and "convert to editable text" in the selection card.
3. Image elements on the ribbon.
