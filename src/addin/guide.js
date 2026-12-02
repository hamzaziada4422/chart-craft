// What the pane says and offers for the current situation, in plain words.

import { h } from '../renderer/dom.js';
import { typeThumbnail } from '../renderer/inspector.js';
import { categoryData, normalizeSheet } from '../core/data.js';
import { GALLERY } from './commands.js';

/** The headline, the next step and the buttons for the situation. Pure, so it can be tested. */
export function guideModel({ linked, chart, selected, session }) {
  const annotations = (chart?.options?.annotations || []).filter((a) => a.type === 'cagr' || a.type === 'diff');
  const names = chart ? categoryData(normalizeSheet(chart.sheet)).categories : [];
  const arrows = annotations.map((a) => {
    const from = a.type === 'cagr' ? a.from : a.from?.cat;
    const to = a.type === 'cagr' ? a.to : a.to?.cat;
    return {
      id: a.id, type: a.type, mode: a.mode || 'rel',
      label: `${a.type === 'cagr' ? 'Growth arrow (CAGR)' : a.kind === 'level' ? 'Level change arrow' : 'Change-from-the-top arrow'}: ${names[from] ?? from} to ${names[to] ?? to}`,
    };
  });
  if (!linked) {
    return {
      headline: 'No chart selected',
      hint: 'Pick a chart type below. It is drawn on your current slide, ready to edit. To change a chart that is already on a slide, click it.',
      gallery: true, actions: [], arrows: [],
    };
  }
  if (session) {
    const arrow = annotations.find((a) => a.id === session.annoId);
    const end = session.end === 'tail' ? 'start' : 'end';
    const noun = arrow?.type === 'diff' ? (arrow.kind === 'level' ? 'level change arrow' : 'change-from-the-top arrow') : 'growth arrow';
    const mark = (on) => (on ? '● ' : '');
    return {
      headline: `Moving the ${noun}`,
      hint: session.preview
        ? `Preview: ${session.preview}. Click the same red ring again to place it, or click another dot to try that one.`
        : `Now click an red ring on the slide to preview moving the ${end} of the arrow there. Pick which end below.`,
      gallery: false,
      actions: [
        { id: 'tail', label: `${mark(session.end === 'tail')}Move the start`, tip: 'The next red ring you click becomes the start of the arrow' },
        { id: 'head', label: `${mark(session.end === 'head')}Move the end`, tip: 'The next red ring you click becomes the end of the arrow' },
        ...(arrow?.type === 'diff' ? [
          { id: 'pct', label: `${mark(arrow.mode !== 'abs')}Show as %`, tip: 'Show the change as a percentage' },
          { id: 'fig', label: `${mark(arrow.mode === 'abs')}Show as figure`, tip: 'Show the change as a number' },
        ] : []),
        { id: 'done', label: 'Done', primary: true, tip: 'Stop moving the arrow and remove the red rings' },
      ],
      arrows,
    };
  }
  const actions = [
    { id: 'excel', label: 'Edit in Excel', tip: 'Opens the numbers in Excel. Save the workbook and the chart updates.' },
    { id: 'annotate_cagr', label: 'Add growth arrow (CAGR)', tip: 'A rising arrow with the yearly growth rate' },
    { id: 'annotate_diff', label: 'Add change from the top', tip: 'The difference between the tops of two columns, as % or a figure' },
    { id: 'annotate_level', label: 'Add level change', tip: 'The difference between two levels, e.g. one segment of a column and the same segment in another' },
    { id: 'annotate_mean', label: 'Add average line', tip: 'A line at the average of the columns' },
    { id: 'add_text', label: 'Add text box', tip: 'A note that travels with the chart' },
    { id: 'delete', label: 'Delete chart', tip: 'Removes the chart from the slide', danger: true },
  ];
  if (selected) {
    return {
      headline: `Selected: ${selected}`,
      hint: 'Change it in the box below, or drag it on the slide: the chart updates by itself when you let go.',
      gallery: false, actions, arrows,
    };
  }
  return {
    headline: 'Chart on your slide',
    hint: 'Click a column, label or arrow on the slide to edit it. To move an arrow: click it twice (the first click selects the chart, the second the arrow), then drag one of its two small green handles onto another column (red rings show where it can land; it snaps to the nearest and the figure recalculates when you let go). The buttons above the chart add arrows and notes.',
    gallery: false, actions, arrows,
  };
}

/** Draw the model. `on` receives ('act' | 'insert' | 'arrow-move' | 'arrow-remove' | 'arrow-mode', payload). */
export function renderGuide(root, model, on) {
  const { headline, hint, gallery, actions, arrows } = model;
  root.replaceChildren(
    h('div', { class: 'guide-head' }, headline),
    h('p', { class: 'guide-hint' }, hint),
  );
  if (gallery) {
    root.append(h('div', { class: 'gallery guide-gallery' }, GALLERY.map(([id, label]) => h('button', {
      'data-type': id, title: `Add a ${label} chart to the slide`, onclick: () => on('insert', id),
    }, typeThumbnail(id), label))));
  }
  if (actions.length) {
    root.append(h('div', { class: 'guide-actions' }, actions.map((a) => h('button', {
      class: `${a.primary ? 'primary' : ''} ${a.danger ? 'danger' : ''}`.trim(), title: a.tip || a.label, 'data-act': a.id, onclick: () => on('act', a.id),
    }, a.label))));
  }
  if (arrows.length) {
    root.append(h('div', { class: 'guide-arrows' },
      h('div', { class: 'guide-sub' }, 'Arrows on this chart'),
      ...arrows.map((a) => h('div', { class: 'guide-arrow' },
        h('span', {}, a.label),
        h('button', { title: 'Show anchor dots on the columns, then click one to move an end of this arrow', onclick: () => on('arrow-move', a.id) }, 'Move ends'),
        ...(a.type === 'diff' ? [h('button', { title: 'Switch between a percentage and a figure', onclick: () => on('arrow-mode', a.id) }, a.mode === 'abs' ? 'Show as %' : 'Show as figure')] : []),
        h('button', { title: 'Remove this arrow', onclick: () => on('arrow-remove', a.id) }, 'Remove')))));
  }
}
