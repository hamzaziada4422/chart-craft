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

## Round 4: click menu and drag
think-cell's floating menus and tooltips are native windows over the slide; Office JS cannot create those. Chart Craft now shows round buttons
(Excel, Data, CAGR, Difference, Average, Text, Delete) above a clicked chart, drawn as temporary shapes. Observed in PowerPoint: they appear on click.
Drops are applied automatically: resizing a segment (Services 2022 17 to 33) changed its value, and dragging a CAGR arrow head onto 2024 changed it to +17.3%.
Caveats: the buttons are shapes, so print with nothing selected; leftovers saved in a file are removed when the add-in loads; slide-show clean-up was not tested.

## Round 5: how think-cell previews an arrow drag, and what Chart Craft does instead
Observed on think-cell's own chart (`docs/e2e/34`): select a CAGR arrow and anchor glyphs show on both ends with a tooltip (Begin / End / Time span). While dragging an end,
the arrow redraws live to the column under the cursor (blue ghost, anchor glyph on the target, old anchor ringed red) and the label recalculates only on release.
Office JS gives no mouse events, so a live drag preview is impossible. Chart Craft shows the same information after one click: click an orange dot and the dot turns green, a blue dotted ghost
line and the new figure appear on the slide and in the pane; click the same dot again to place it, or another dot to try it (`docs/e2e/31-32`).
Two change-arrow kinds, as think-cell has: **Change from the top** (anchors on column tops only) and **Level change** (anchors on every segment level) (`docs/e2e/33`).
The pane now says what is selected and what to do next, shows a visual chart gallery when nothing is selected, and lists a chart's arrows with Move ends / Show as % or figure / Remove (`docs/e2e/29-30`).

## Round 6: bracket arrows and dragging, tested in PowerPoint
- **Change from the top** is now think-cell's elbow: beside the bars (right of horizontal bars, above columns), figure in an oval on the connector (`docs/e2e/35`, `37`). Observed in PowerPoint on columns and bars.
- **Drag an end** (click the arrow twice, grab one of its two small green handles): while the mouse is down PowerPoint answers add-ins nothing, so no live ghost is possible
  (`docs/e2e/38` shows PowerPoint's own size tooltip). On release the end snaps to the nearest red ring, the figure recalculates, the oval stays centred, and the chart stays selected.
  Observed: columns 2024 to 2023 (−15%), then to 2021 (−38%); bars 2024 to 2022 (−27%) (`docs/e2e/36`).
- A drop with no column nearby snaps back (unit-tested; the live attempt was inconclusive). Handles are small: starting the drag 10 points off the handle draws a selection marquee instead.
- Still different from think-cell: no live preview during the drag, no flipping an arrow to the bottom of the chart by dragging its body.
