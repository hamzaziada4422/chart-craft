// What every ribbon button does. Ids here must match the manifest.

import { CHART_TYPES } from '../core/charts/registry.js';
import { ARRANGE } from './arrange.js';
import { COLORS, TEXT_ACTIONS } from './format.js';

export const INSERT_PREFIX = 'insert_';

export const ELEMENT_COMMANDS = [
  { id: 'annotate_cagr', label: 'CAGR arrow', tip: 'Compound annual growth between the first and last column.' },
  { id: 'annotate_diff', label: 'Change from the top', tip: 'Change between the tops of two columns (their totals).' },
  { id: 'annotate_level', label: 'Level change', tip: 'Change between two levels: any segment of a column, not only its top.' },
  { id: 'annotate_mean', label: 'Average line', tip: 'A line at the average of the column totals.' },
  { id: 'add_text', label: 'Text box', tip: 'A text box that travels with the chart.' },
  { id: 'add_harvey', label: 'Harvey ball', tip: 'A Harvey ball on the chart.' },
  { id: 'add_checkbox', label: 'Checkbox', tip: 'A tick box on the chart.' },
];

export const SLIDE_COMMANDS = [
  { id: 'apply_slide_edits', label: 'Apply slide edits', tip: 'Redraw the chart using the numbers, names and colours you changed on the slide.' },
];

export const insertCommands = () => CHART_TYPES.map((t) => ({
  id: `${INSERT_PREFIX}${t.id}`, type: t.id, group: t.group, label: t.label, tip: `Draw a ${t.label.toLowerCase()} chart on this slide.`,
}));

const element = (key, label, tip) => ({ id: `element_${key}`, element: key, label, tip });

export const ELEMENT_BUTTONS = [
  element('textbox', 'Text box', 'Add a text box to this slide.'),
  element('roundbox', 'Rounded box', 'Add a rounded rectangle with text.'),
  element('process', 'Process flow', 'Add a four-step process flow.'),
  element('connector', 'Connector', 'Add an arrow you can attach to shapes.'),
  element('table', 'Table', 'Add a table to this slide.'),
  element('agenda', 'Agenda', 'Add a numbered agenda.'),
];

export const HARVEY_BUTTONS = [
  element('harvey0', 'Empty', 'Add an empty Harvey ball.'), element('harvey25', 'Quarter', 'Add a Harvey ball, one quarter.'),
  element('harvey50', 'Half', 'Add a Harvey ball, half.'), element('harvey75', 'Three quarters', 'Add a Harvey ball, three quarters.'),
  element('harvey100', 'Full', 'Add a full Harvey ball.'),
];

export const CHECK_BUTTONS = [
  element('tick', 'Ticked', 'Add a ticked checkbox.'), element('cross', 'Crossed', 'Add a crossed checkbox.'), element('emptybox', 'Empty', 'Add an empty checkbox.'),
];

export const SHAPE_BUTTONS = [
  element('rect', 'Rectangle', 'Add a rectangle.'), element('ellipse', 'Oval', 'Add an oval.'), element('triangle', 'Triangle', 'Add a triangle.'),
  element('diamond', 'Diamond', 'Add a diamond.'), element('chevron', 'Chevron', 'Add a chevron.'), element('blockarrow', 'Block arrow', 'Add a block arrow.'),
  element('callout', 'Callout', 'Add a callout.'),
];

export const arrangeCommands = (...ops) => ops.map((op) => ({ id: `arrange_${op}`, arrange: op, label: ARRANGE[op], tip: `${ARRANGE[op]}: applies to the selected shapes.` }));

const colorCommands = (kind, noun, none) => [
  ...COLORS.map(([hex, name]) => ({ id: `${kind}_${hex}`, format: { kind, value: hex }, label: name, tip: `${name} ${noun} for the selected shapes.` })),
  ...(none ? [{ id: `${kind}_none`, format: { kind, value: 'none' }, label: none, tip: `${none} on the selected shapes.` }] : []),
];

export const FILL_COMMANDS = colorCommands('fill', 'fill', 'No fill');
export const OUTLINE_COMMANDS = colorCommands('outline', 'outline', 'No outline');
export const FONT_COMMANDS = colorCommands('font', 'text colour');
export const TEXT_COMMANDS = Object.entries(TEXT_ACTIONS).map(([key, a]) => ({ id: `text_${key}`, format: { kind: 'text', value: key }, label: a.label, tip: `${a.label} in the selected shapes.` }));

export const ORDER_COMMANDS = [
  { id: 'order_front', order: 'front', label: 'Bring to front', tip: 'Put the selected shapes in front of everything.' },
  { id: 'order_forward', order: 'forward', label: 'Bring forward', tip: 'Move the selected shapes up one layer.' },
  { id: 'order_backward', order: 'backward', label: 'Send backward', tip: 'Move the selected shapes down one layer.' },
  { id: 'order_back', order: 'back', label: 'Send to back', tip: 'Put the selected shapes behind everything.' },
];

export const GROUP_COMMANDS = [
  { id: 'group_make', grouping: 'group', label: 'Group', tip: 'Group the selected shapes.' },
  { id: 'group_break', grouping: 'ungroup', label: 'Ungroup', tip: 'Ungroup the selected group.' },
];

export const SLIDE_PAGE_COMMANDS = [
  { id: 'slide_new', page: 'new', label: 'New slide', tip: 'Add a blank slide.' },
  { id: 'slide_duplicate', page: 'duplicate', label: 'Duplicate slide', tip: 'Copy the current slide.' },
];

export const TOOL_COMMANDS = [
  { id: 'switch_decimals', label: 'Switch decimals', tip: 'Swap decimal points and commas in the selected text boxes.' },
];

/** Buttons that need the pane open. */
export const PANE_COMMANDS = [
  { id: 'open_library', label: 'Library', tip: 'Drop in charts from your own PowerPoint files.' },
  { id: 'open_data', label: 'Import Excel', tip: 'Fill the selected chart from an Excel or CSV file.' },
];

/** The Chart Craft tab: groups of buttons and menus. `icon` names a generated icon. */
export function ribbon() {
  const inserts = insertCommands();
  const menu = (id, label, icon, commands) => ({ id, label, icon, commands });
  const button = (command, icon, label = command.label) => ({ id: command.id, label, icon, command });
  const find = (list, id) => list.find((c) => c.id === id);
  return [
    { id: 'Charts', label: 'Insert', controls: [
      button(find(PANE_COMMANDS, 'open_library'), 'library'),
      menu('Charts', 'Charts', 'column', gallery(inserts)),
      menu('MoreCharts', 'More charts', 'gantt', rest(inserts)),
    ] },
    { id: 'Elements', label: 'Elements', controls: [
      button(find(ELEMENT_BUTTONS, 'element_textbox'), 'textbox'),
      button(find(ELEMENT_BUTTONS, 'element_roundbox'), 'roundbox'),
      button(find(ELEMENT_BUTTONS, 'element_process'), 'process'),
      menu('Harvey', 'Harvey ball', 'harvey', HARVEY_BUTTONS),
      menu('Check', 'Checkbox', 'checkbox', CHECK_BUTTONS),
      button(find(ELEMENT_BUTTONS, 'element_connector'), 'connector'),
    ] },
    { id: 'Objects', label: 'Objects', controls: [
      button(find(ELEMENT_BUTTONS, 'element_table'), 'table'),
      button(find(ELEMENT_BUTTONS, 'element_agenda'), 'agenda'),
      menu('Shapes', 'Shapes', 'shapes', SHAPE_BUTTONS),
    ] },
    { id: 'Data', label: 'Chart', controls: [
      { id: 'Pane', label: 'Datasheet', icon: 'datasheet', pane: true },
      button(SLIDE_COMMANDS[0], 'apply'),
      menu('Annotate', 'Annotate', 'cagr', ELEMENT_COMMANDS),
      button(find(PANE_COMMANDS, 'open_data'), 'import'),
    ] },
    // alignment gets one button each, so it is a single click away
    { id: 'Align', label: 'Align', controls: ['align_left', 'align_center', 'align_right', 'align_top', 'align_middle', 'align_bottom']
      .map((op) => button(arrangeCommands(op)[0], op.replace('_', ''), { align_left: 'Left', align_center: 'Centre', align_right: 'Right', align_top: 'Top', align_middle: 'Middle', align_bottom: 'Bottom' }[op])) },
    { id: 'Arrange', label: 'Arrange', controls: [
      menu('Distribute', 'Distribute', 'distribute', arrangeCommands('distribute_h', 'distribute_v', 'stack_h', 'stack_v')),
      menu('Size', 'Size', 'size', arrangeCommands('same_width', 'same_height', 'same_size', 'scale_up', 'scale_down')),
      button(arrangeCommands('swap')[0], 'swap', 'Swap'),
      menu('OnSlide', 'On slide', 'onslide', arrangeCommands('slide_center', 'slide_middle', 'slide_fill')),
      menu('Order', 'Order', 'order', ORDER_COMMANDS),
      menu('Group', 'Group', 'group', GROUP_COMMANDS),
    ] },
    { id: 'Format', label: 'Format', controls: [
      menu('Fill', 'Fill', 'fill', FILL_COMMANDS),
      menu('Outline', 'Outline', 'outline', OUTLINE_COMMANDS),
      menu('FontColor', 'Text colour', 'fontcolor', FONT_COMMANDS),
      menu('Text', 'Text', 'textformat', TEXT_COMMANDS),
      button(TOOL_COMMANDS[0], 'decimals', 'Decimals'),
      menu('Slides', 'Slide', 'slides', SLIDE_PAGE_COMMANDS),
    ] },
  ];
}

/** The chart gallery in the order and with the names think-cell shows them. */
export const GALLERY = [
  ['stacked', 'Stacked Column/Bar'], ['percent', '100% Column/Bar'], ['clustered', 'Clustered Column/Bar'],
  ['waterfall', 'Build-Up Waterfall'], ['waterfallDown', 'Build-Down Waterfall'], ['mekko', 'Mekko (% Axis)'],
  ['combo', 'Combination'], ['line', 'Line/Profile'], ['area', 'Stacked Area'], ['area100', '100% Area'],
  ['mekkoUnit', 'Mekko (Unit Axis)'], ['pie', 'Pie'], ['doughnut', 'Doughnut'], ['scatter', 'Scatter'], ['bubble', 'Bubble'], ['gantt', 'Gantt/Timeline'],
];
const gallery = (inserts) => GALLERY.map(([type, label]) => inserts.find((c) => c.type === type) && { ...inserts.find((c) => c.type === type), label }).filter(Boolean);
const rest = (inserts) => inserts.filter((c) => !GALLERY.some(([type]) => type === c.type));

export const allCommands = () => ribbon().flatMap((g) => g.controls.flatMap((c) => (c.commands ? c.commands : c.command ? [c.command] : [])));

/** The annotation or element a ribbon command adds to a chart. */
export function elementFor(command, chart) {
  const last = Math.max(0, (chart.sheet?.[0]?.length || 2) - 2);
  const series = chart.type === 'line' ? { series: 0 } : {};
  const need = (types) => {
    if (!types.includes(chart.type)) throw new Error('That annotation works on column, bar, line, area, waterfall and Mekko charts.');
  };
  const columns = ['stacked', 'clustered', 'percent', 'combo', 'waterfall', 'line', 'area', 'area100', 'mekko', 'mekkoUnit'];
  switch (command) {
    case 'annotate_cagr': need(columns); return { type: 'cagr', from: 0, to: last };
    case 'annotate_diff': need(columns); return { type: 'diff', kind: 'top', from: { cat: Math.max(0, last - 1), ...series }, to: { cat: last, ...series }, mode: 'rel' };
    case 'annotate_level': need(columns); return { type: 'diff', kind: 'level', from: { cat: Math.max(0, last - 1), series: 0 }, to: { cat: last, series: 0 }, mode: 'rel' };
    case 'annotate_mean': need([...columns, 'football']); return { type: 'valueline', value: 'mean' };
    case 'add_text': return { type: 'text', text: 'Text', x: 0.4, y: 0.02, box: true };
    case 'add_harvey': return { type: 'harvey', x: 0.04, y: 0.06, fraction: 0.5, r: 11 };
    case 'add_checkbox': return { type: 'checkbox', x: 0.1, y: 0.06, state: 'check', r: 9 };
    default: throw new Error(`Unknown command ${command}`);
  }
}
