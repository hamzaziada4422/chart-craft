import { $, h } from './dom.js';

const sections = [
  ['Build a chart', ['Pick a type in the Chart tab, then type or paste data into the datasheet.', 'Import an Excel or CSV file, and keep it linked so the chart follows the file.', 'Add more charts to a slide for dashboards; drag the round handle to move, the square one to resize.']],
  ['Select and format', ['Click a segment, point or legend entry to format it in the Element tab.', 'Shift-click to select several. Right-click anything for actions.', 'Drag any label or arrow to reposition it. Delete hides a label or removes an annotation.', 'Double-click a segment to jump to its cell in the datasheet.']],
  ['Annotations', ['Drag an arrow button from the Annotate tab onto a column, or click an arrow and drag its round ends.', 'CAGR and difference arrows recalculate whenever the data changes.', 'Shift-click two columns, then add an arrow to connect exactly those.', 'Value lines can follow the average (weighted by width on Mekko charts).']],
  ['Waterfalls', ['Type e in a cell to calculate a total or subtotal. Negative numbers step down.', 'An e in the first column is calculated backwards from the last column.', 'Delete a connector to start a new sum.']],
  ['Share', ['Export PowerPoint writes native shapes grouped per chart; Chart Craft can reopen that file to edit the data again (edits made to shapes in PowerPoint are not read back).', 'PNG, SVG, PDF and copy-to-clipboard are also available.']],
  ['Inside PowerPoint', ['Press Add to PowerPoint once, then reopen PowerPoint.', 'Pick a chart on the Chart Craft ribbon tab: it is drawn on the current slide as native shapes.', 'Select a chart to edit its datasheet; it redraws in place. Move or resize it on the slide as usual.', 'On the slide you can retype numbers and names, recolour bars, move or delete labels and drag arrow ends onto other columns. Click away from the chart, or press Apply slide edits.', 'Keep this app running while you use the add-in.']],
  ['PowerPoint files and library', ['Import charts reads the native charts of any .pptx or .potx and rebuilds them as editable Chart Craft slides.', 'Library browses a folder you choose on this computer: import charts, insert pictures and icons, or open a file in PowerPoint. Nothing is copied into the app; follow the licence of the files you use.']],
  ['Shortcuts', ['⌘/Ctrl + N, O, S, Shift+S — new, open, save, save as', '⌘/Ctrl + Z / Shift+Z (Ctrl+Y) — undo, redo', '⌘/Ctrl + E — export PowerPoint · ⌘/Ctrl + I — import data · ⌘/Ctrl + Shift + C — copy slide', 'Arrow keys nudge the selected annotation (Shift for larger steps)']],
];

export function showHelp() {
  const dialog = $('#dialog');
  dialog.oncancel = null;
  dialog.replaceChildren(
    h('h2', {}, 'How to use Chart Craft'),
    ...sections.flatMap(([title, items]) => [h('h3', {}, title), h('ul', {}, items.map((i) => h('li', {}, i)))]),
    h('div', { class: 'buttons', style: 'margin-top:14px' }, h('button', { class: 'primary', onclick: () => dialog.close() }, 'Close')),
  );
  dialog.showModal();
}
