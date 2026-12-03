# Chart Craft

Consulting-style charts for macOS and Windows, inside PowerPoint or as a standalone app.

Chart Craft is an independent implementation written from public documentation of
how this class of tool behaves. It contains no code, templates or artwork from
think-cell, and is not affiliated with or endorsed by think-cell.

## Download

| | |
|---|---|
| **Windows** (recommended for sharing) | [**Download Chart-Craft-Setup.exe**](https://github.com/hamzaziada4422/chart-craft/releases/latest/download/Chart-Craft-Setup.exe) |
| Mac, Apple silicon | [Chart-Craft-Mac-AppleSilicon.dmg](https://github.com/hamzaziada4422/chart-craft/releases/latest/download/Chart-Craft-Mac-AppleSilicon.dmg) |
| Mac, Intel | [Chart-Craft-Mac-Intel.dmg](https://github.com/hamzaziada4422/chart-craft/releases/latest/download/Chart-Craft-Mac-Intel.dmg) |

These links always give the newest version. You need Microsoft 365 PowerPoint for the add-in; the app also works on its own.

## Get started (for people you share this with)

**Windows: three clicks**
1. Run `Chart-Craft-Setup.exe`. It installs for your user only and opens straight away.
   If Windows says it protected your PC (the file is not code-signed): **More info → Run anyway**.
2. Chart Craft offers to add itself to PowerPoint: choose **Set up**, then **Yes** on the Windows
   security prompt about the `localhost` certificate. From then on it starts quietly with Windows
   (look for its icon near the clock), so the add-in always works.
3. Close PowerPoint completely, open it again, and use the **Chart Craft** tab.

(To undo it: in Chart Craft choose **PowerPoint → Remove Add-in**, then uninstall Chart Craft in Windows Settings.)

**Updates:** from version 1.5.1 on, Chart Craft checks GitHub once a day. On Windows it downloads the new
installer and asks **Restart and update**; on a Mac it offers the download. **Help → Check for Updates…** checks
right away. Copies older than 1.5.1 cannot update themselves: install the new version once from the link above
(it installs over the old one and keeps your settings).

**Mac**
1. Download the DMG (`arm64` for Apple silicon, `x64` for Intel) and drag Chart Craft
   to Applications. First launch: **System Settings → Privacy & Security → Open Anyway**.
2. Open PowerPoint once, then in Chart Craft press **Add to PowerPoint** and enter your
   password when macOS asks.
3. Quit and reopen PowerPoint. Pick **Chart Craft** under **Home → Add-ins** (it is
   listed under *Developer Add-ins*). On a Mac, PowerPoint does not load developer
   add-ins by itself: do this once **every time you start PowerPoint**, and the
   **Chart Craft** tab appears. After updating Chart Craft, quit PowerPoint fully so it
   loads the new code.

Keep Chart Craft running while you use the tab. **PowerPoint → Remove Add-in** undoes
the setup.

**If the tab does not appear:** check Chart Craft is running, quit PowerPoint fully and
reopen it, then look under **Home → Add-ins** for developer add-ins. Work or school
accounts may block add-ins that did not come from the store.

## What it does

- **23 chart types**: stacked, clustered and 100% columns and bars; line, stacked and
  100% area, combination; waterfall (build-up and build-down); Mekko (% and unit
  axis); pie, doughnut, sunburst; scatter, bubble; Gantt; football field, radar,
  butterfly.
- **Annotations that recalculate**: CAGR arrows, difference arrows, value and average
  lines, series connectors, 100% indicator, axis breaks, error bars, trend lines,
  text boxes, arrows, Harvey balls, checkboxes, pictures.
- **Edit on the slide (PowerPoint tab)**: click a chart and a row of round buttons appears above it (Excel, Data, CAGR,
  Difference, Average, Text, Delete); they are removed when you deselect or start a slide
  show, so deselect before printing. Change-from-the-top arrows are drawn like think-cell's: an elbow beside the bars
  with the figure on it. Click an arrow twice (chart, then arrow), drag one of its small green handles
  onto another column or bar: it snaps to the nearest red ring and recalculates when you let go.
  PowerPoint gives add-ins no feedback while the mouse is down, so there is no live preview of the landing
  spot; click a red ring instead to preview the new figure and click it again to place it. A resized
  column segment changes its value. Select a CAGR or difference arrow to get
  anchor dots on every column and segment: pick Start or End, click a dot, and the figure
  recalculates (difference arrows switch between % and a figure). The pane shows a card for
  the selected label or segment (value, labels as absolute or percentage, scale, decimals,
  segment and category order, fill, font) and a chart-type row. **Edit in Excel** opens the
  numbers in your spreadsheet app and takes them back when you save.
- **Datasheet**: paste from Excel, import `.xlsx`/`.csv`, keep a chart linked to a file.
- **PowerPoint**: native editable shapes, one group per chart. Chart data travels with
  the chart.
- **Chart library**: convert the native charts in your own `.pptx`/`.potx` files into
  editable Chart Craft charts.
- **Export**: PowerPoint, PDF, PNG, SVG, clipboard. Headless rendering for automation.

## Install

Download from the repository's **Releases** page (or build locally into `dist/`).

| Platform | File |
| --- | --- |
| Mac with Apple silicon | `Chart-Craft-1.5.1-mac-arm64.dmg` |
| Intel Mac | `Chart-Craft-1.5.1-mac-x64.dmg` |
| Windows installer | `Chart-Craft-1.5.1-win-x64-setup.exe` |
| Windows, no install | `Chart-Craft-1.5.1-win-x64-portable.exe` |

The builds are **not signed with a paid developer certificate**.

- macOS: after copying to Applications, the first launch is blocked. Open
  *System Settings → Privacy & Security* and choose **Open Anyway**.
- Windows: SmartScreen shows a warning. Choose *More info → Run anyway*.

## Use it inside PowerPoint

1. Open Chart Craft and press **Add to PowerPoint** (or menu *PowerPoint → Set Up Add-in*).
   It creates a certificate for `localhost`, trusts it for your user account and
   registers the add-in. *PowerPoint → Remove Add-in* undoes this.
2. Quit PowerPoint and open it again. On a Mac pick **Chart Craft** from
   *Home → Add-ins* the first time.
3. Use the **Chart Craft** ribbon tab. Charts are drawn on the current slide. Select a
   placeholder or rectangle first to drop a chart into that area.
4. Select a chart and open **Datasheet** to edit it; it redraws in place. Move or resize
   it as usual and the next update lays it out at that size.

### The ribbon tab

| Group | Buttons |
| --- | --- |
| Insert | Library, and menus for every chart type |
| Elements | Text box, rounded box, process flow, Harvey ball, checkbox, connector |
| Objects | Table, agenda, shapes |
| Chart | Datasheet, apply slide edits, annotate, import Excel |
| Align | Left, centre, right, top, middle, bottom (one button each) |
| Arrange | Distribute and stack, same size and scale, swap, centre or fit on slide, bring to front / send to back, group / ungroup |
| Format | Fill, outline, text colour, text style (bold, size, alignment, bullets), switch decimal symbols, new / duplicate slide |

### Editing on the slide itself

Click into a chart on the slide and change it with PowerPoint's own tools:

| Do this on the slide | Result when you click away (or press *Apply slide edits*) |
| --- | --- |
| Retype a value label | The datasheet value changes and the chart redraws |
| Retype a category or series name | The datasheet name changes |
| Recolour a bar or slice | That colour is kept |
| Drag a label | The label stays where you put it |
| Delete a label, arrow or note | It stays removed |
| Drag an end of a CAGR or difference arrow onto another column | The arrow reattaches and recalculates |
| Move or resize the whole chart | It is laid out again at that size |

Totals are calculated, so a retyped total is put back. Labels showing percentages keep
your typed text without changing the data.

### Dragging arrows in the pane or the app

Drag the **CAGR arrow** or **Difference arrow** button onto a column to add one. Click an
arrow, then drag its round ends to other columns or segments.

Keep Chart Craft running while you use the add-in. It needs Microsoft 365 PowerPoint
with PowerPoint JavaScript API 1.8.

### Limits compared with a compiled PowerPoint add-in

The add-in uses Microsoft's Office JavaScript API.

- There are no mouse events on the slide: no floating toolbar, right-click menu or live
  recalculation while dragging there. Slide edits are applied when you click away from
  the chart or press *Apply slide edits*.
- A redraw replaces the slide with an updated copy. PowerPoint records two undo steps,
  and the slide gets a new internal id, so links pointing at that slide must be re-added.
- On a Mac, PowerPoint places add-in tabs after its own tabs, and add-in tabs cannot
  contain PowerPoint's built-in font or paragraph groups.
- Changes to the shapes inside a chart other than those listed above are overwritten on
  the next redraw.

## How the behaviour was worked out

See [docs/BEHAVIOUR-ANALYSIS.md](docs/BEHAVIOUR-ANALYSIS.md): method, the calculation
rules reconstructed, and a function-by-function parity list including what is missing.

## Automation

```bash
node scripts/render.js examples/all-charts.chartcraft out.pptx
```

The packaged app accepts `--render <project.json> <out.pptx|svg|pdf>`. A minimal input:

```json
{ "slides": [ { "title": "Revenue", "type": "waterfall",
  "data": [["", "2025", "Price", "Volume", "2026"], ["Bridge", "100", "12", "-4", "e"]] } ] }
```

## Develop

```bash
npm install
npm test
npm start
npm run dist:mac
npm run dist:win
```

`src/core` is the chart engine (no DOM, runs in Node), `src/renderer` the editor,
`src/addin` the PowerPoint pane, `src/main` the Electron shell and add-in installer.
