# End-to-end test in real PowerPoint (macOS)

Tested on 1 Dec 2026 on a Mac with Microsoft PowerPoint for Mac, in a blank presentation, with the
add-in loaded from a running Chart Craft (dev build, `npm start`). Windows was not tested here.
Screenshots are in [`docs/e2e`](e2e).

## Worked (observed in PowerPoint)

- Chart Craft tab shows all seven groups; the right-most group (Fill/Outline) is clipped by the window width.
- All 23 chart types insert onto the current slide as native shapes with the right numbers.
- Datasheet edits redraw the chart on the slide; no extra slides or charts appear on redraw.
- CAGR arrow (+17.8%); after retyping a label on the slide (42 to 60) and **Apply slide edits**, the total (98),
  the CAGR (+12.0%) and the datasheet all follow.
- Moving and resizing the chart on the slide re-lays out the chart cleanly.
- Selecting a chart or a part of it, also on another slide, loads it into the pane (after the fixes below).
- Text box element, Swap on two shapes, Format > Fill (Orange), single-shape Align to the slide.
- Library (from the pane): file picker, chart read from a think-cell demo deck, added to the slide.
- Import Excel/CSV: file picker, import dialog, data replaced, slide redrawn; the pane's Undo restores the data.
- After quitting and reopening PowerPoint the pane loads and works.

## Failed, root cause and fix

| # | What I saw | Root cause | Fix |
|---|---|---|---|
| 1 | Pane said "changes not on the slide yet" after the slide was already redrawn | `apply()` never refreshed the status line after the redraw | `show()` at the end of `apply()` (`src/addin/taskpane.js`) |
| 2 | Pane did not follow a selected chart on another slide | Selection errors were swallowed (`.catch(() => {})`) and a PowerPoint call that never answered froze the queue behind it | Outcomes and errors now show in the pane; every PowerPoint call has a 45 s timeout (`src/addin/ppt.js`). After a PowerPoint restart the selection follows correctly. I did not reproduce the original failure on the fixed code, so the exact trigger is not proven. |
| 3 | An empty "Click to add text" placeholder sat under a new chart, took its clicks and showed its icons through it | New charts were added without touching existing empty placeholders | `withoutEmptyPlaceholders` removes empty content placeholders the chart covers; titles and filled boxes stay (`src/core/export/inject.js`, tested) |
| 4 | Ribbon **Library** left PowerPoint on "Chart Craft is working on your Library" for good | The ribbon command waited for a file picker, which needs a click inside the pane | The ribbon button now opens the pane and focuses its Library button (`taskpane.js`, `scripts/pane-check.cjs`) |
| 5 | Align Left/Centre/Right/Top/Middle/Bottom with one shape selected: "Select at least 2 shapes" | Align only worked between shapes | One shape aligns to the slide edges, as PowerPoint's own Align does (`src/addin/arrange.js`, tested) |

Tab note: ribbon and pane share one script runtime that PowerPoint keeps until it quits. After changing add-in code,
quit PowerPoint fully; closing the pane is not enough. (This is why I restarted PowerPoint twice.)

## Still broken or not fixable here

- **Undo**: one redraw takes three Undo steps in PowerPoint and the first step shows a duplicate slide (`07-undo-leaves-duplicate-slide.jpg`).
  Charts are redrawn by inserting a new slide and deleting the old one, and Office JS cannot group those into one undo step.
  Also, selecting the chart afterwards re-applies pending slide edits, which can redo what you just undid.
- **Mac loading**: the add-in has to be clicked under Home > Add-ins > Developer Add-ins on every PowerPoint start (documented in the README).
- **Overlap**: a new chart is placed on top of an existing chart on the same slide (the Library chart covers the first one).
- **Layout**: the pane's datasheet button row and the Library dialog are cramped at the pane's width.
- **Console**: Office.js's own telemetry frame is blocked by the pane's CSP (harmless warning).

## Not tested

- **Remove Add-in** on this Mac: it deletes the keychain trust and registration, and re-adding may need a keychain password I cannot enter,
  so I did not risk breaking the working setup. Only the unit test with recorded commands covers it.
- Windows PowerPoint, PowerPoint on the web, drag of CAGR arrows with the mouse onto columns (covered only by the simulated-PowerPoint check),
  Distribute, Order, Group, the remaining chart-type menus beyond insertion, and Harvey-ball/checkbox elements.
- Microsoft's manifest validator was not run.

## Compared with think-cell: gaps that Office JS can still close

- Group several loose shapes' alignment to the **selection** (done) and to **guides**; think-cell snaps while dragging, Office JS has no drag events.
- Put new charts into an empty content placeholder's rectangle (instead of the full slide) and avoid overlapping existing charts.
- Group redraw and slide swap into one undo step is **not** possible; a possible mitigation is to redraw shapes in place instead of replacing the slide.
- Out of reach in Office JS: mouse events on the slide, floating toolbar, right-click menu.

## Round 2: editing on the slide, and the leftovers

- **On-slide edit strip**: select a chart (or any part of it) and a strip of buttons appears in the grey area just below the
  slide, under the chart: **Data, Excel, CAGR, Diff, Avg, Text**. They are ordinary shapes named `CCUI·action·chartId`, placed
  *outside* the slide, so they are never shown in a slide show, printed or exported; they are removed when the chart is
  deselected and before any redraw. Observed: CAGR button added +17.8%; the strip returned afterwards.
- **Edit in Excel** (strip button and pane button): the running Chart Craft app writes the numbers to an .xlsx, opens it in the
  default spreadsheet app, and the pane takes the numbers back whenever the file is saved. Observed: Excel opened; I emulated the save
  by writing a changed workbook (Hardware 2021: 42 to 70); the slide chart, total, CAGR (+8.3%) and datasheet followed within seconds.
  Real clicks inside Excel were not driven.
- **Overlap fixed**: a new chart goes in free space; if the first chart fills the slide it moves to the left half and the new one takes the right half (observed).
- **Narrow pane**: datasheet buttons wrap and dialogs use the full width (observed).
- **Not possible in Office JS** and so still the case: a hover icon at the chart's corner, a floating toolbar on the slide itself and a right-click menu
  (no mouse events or custom UI on the slide); the grey-area strip is the closest substitute. Real PowerPoint also adds undo steps for the strip's shapes.
- **Undo** is unchanged: redraws still swap the slide (3 undo steps). Patching shapes in place was judged too risky for lines and custom paths.
- **Mac loading** is unchanged: developer add-ins must be clicked once per PowerPoint start.

## Round 3: anchors for CAGR and difference arrows

Select a CAGR or difference arrow (or add one from the strip) and **anchor dots** appear on every column total and on every lower segment of stacked columns (or line points). The strip shows
**Start / End / % / Figure / Done** (% and Figure only for difference arrows). Pick Start or End, click a dot, and the arrow is re-anchored and its figure recalculated.
Observed in PowerPoint: CAGR end moved from 2025 to 2024 gave +52.2% (matches (282/80)^(1/3)-1); a new difference arrow defaulted to 2024 to 2025 (-45%), Figure showed -128, moving its start to 2022 gave +60.
Done (or deselecting) removes the dots. Dots are on the slide only while editing; do not present with an arrow still selected.
