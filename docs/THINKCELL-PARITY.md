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
| Click a value label: floating panel with value type (Absolute/Percentage), the value field, x10^n scale, font, colour, rotation, "Convert to editable text" | Missing; labels are edited by retyping on the slide, Apply slide edits |
| Click a segment: drag handles change its value; live tooltip "Series 3 21.8"; floating panel: segment order, category order, font, text colour, fill, outline, chart-type switcher row | Partly: chart-type row now in the pane (this branch); fill/outline/text colour via ribbon Format; no segment/category sort, no value drag handles, no tooltip |
| Click a category label: edit in place, writes to the datasheet | Same as labels: retype, Apply slide edits |
| Radial menu around a selected chart (Excel, delete, size, align, break axis, totals, legend, series connectors, ...) | Substitute: button strip below the slide (Data, Excel, CAGR, Diff, Avg, Text). Office JS has no way to draw a floating menu over the slide |
| Datasheet icon at the chart's bottom-right | Substitute: Data/Excel on the strip |
| New chart fills an empty content placeholder (orange highlight) and replaces it | Partly: empty placeholders under a chart are removed; the chart does not take the placeholder's exact rectangle |
| Axis break handles, segment value labels formats, series connectors, totals | Exist in the desktop editor's chart options; not reachable from slide handles |

## Hard limits of Office JS (cannot match)
No mouse hover/drag events on the slide, no floating menus or tooltips over the slide, no right-click menus, no grouping of redraws into one Undo step, and Mac PowerPoint
does not auto-load developer add-ins. Anything above marked "Substitute" is the nearest thing possible.

## Next candidates (largest gaps first)
1. Segment/category order and value-type (Absolute/Percentage) options on the pane's selection card.
2. New chart takes an empty placeholder's exact rectangle.
3. Data Links / Slide Workbook equivalents.
