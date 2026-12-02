// Everything that talks to PowerPoint. The Office globals are passed in, so the
// logic can be exercised without PowerPoint.

import { drawOnSlide, inspectSlide, addElement, defaultSlideFrame, TAG } from '../core/export/inject.js';
import { arrange, switchDecimals } from './arrange.js';
import { formatShape, TEXT_ACTIONS, ORDER } from './format.js';
import { exportPptx } from '../core/export/pptx.js';
import { readEdits, parseShapeName } from '../core/export/readback.js';

export const toBase64 = (bytes) => {
  let binary = '';
  for (let i = 0; i < bytes.length; i += 0x8000) binary += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
  return btoa(binary);
};

export const fromBase64 = (value) => Uint8Array.from(atob(value), (c) => c.charCodeAt(0));

export function createHost({ PowerPoint, Office }) {
  const supports = (version) => Boolean(Office?.context?.requirements?.isSetSupported('PowerPointApi', version));

  const need = () => {
    if (!PowerPoint || !supports('1.8')) {
      throw new Error('Drawing on a slide needs a newer PowerPoint (PowerPointApi 1.8). Update Microsoft 365 and try again.');
    }
  };

  // PowerPoint calls must not overlap: each one waits for the one before
  let queue = Promise.resolve();
  const serial = (job) => {
    const result = queue.then(() => PowerPoint.run(job));
    queue = result.catch(() => {});
    return result;
  };

  async function slideIds(context) {
    const slides = context.presentation.slides;
    slides.load('items/id');
    await context.sync();
    return slides.items.map((s) => s.id);
  }

  async function currentSlideId(context) {
    const selected = context.presentation.getSelectedSlides();
    selected.load('items/id');
    await context.sync();
    const id = selected.items[0]?.id || (await slideIds(context))[0];
    if (!id) throw new Error('Add a slide to the presentation first.');
    return id;
  }

  async function exportSlide(context, id) {
    const result = context.presentation.slides.getItem(id).exportAsBase64();
    await context.sync();
    return fromBase64(result.value);
  }

  /**
   * Swap the slide for its redrawn copy. Insert first, so a failure loses nothing.
   * With keepSelection the user stays where they are instead of jumping to the chart.
   */
  async function commit(context, slideId, bytes, shapeName, { keepSelection = false } = {}) {
    const viewing = keepSelection ? await currentSlideId(context) : slideId;
    const before = await slideIds(context);
    context.presentation.insertSlidesFromBase64(toBase64(bytes), { formatting: 'UseDestinationTheme', targetSlideId: slideId });
    await context.sync();
    const added = (await slideIds(context)).find((id) => !before.includes(id));
    if (!added) throw new Error('PowerPoint did not accept the redrawn slide. Nothing was changed.');
    try {
      context.presentation.slides.getItem(slideId).delete();
      await context.sync();
    } catch (error) {
      // the original cannot be removed (locked or final): take the copy back out so no duplicate is left
      try {
        context.presentation.slides.getItem(added).delete();
        await context.sync();
      } catch { /* nothing more to do */ }
      throw new Error('PowerPoint would not replace this slide. The presentation may be read-only or marked as final. Nothing was changed.');
    }
    try {
      context.presentation.setSelectedSlides([viewing === slideId ? added : viewing]);
      await context.sync();
    } catch { /* the swap itself succeeded; keeping the view is a convenience */ }
    let shapeId = null;
    try {
      const shapes = context.presentation.slides.getItem(added).shapes;
      shapes.load('items/id,items/name');
      await context.sync();
      shapeId = shapes.items.find((s) => s.name === shapeName)?.id || null;
      if (shapeId && !keepSelection) {
        context.presentation.slides.getItem(added).setSelectedShapes([shapeId]);
        await context.sync();
      }
    } catch { /* selecting the new chart is a convenience */ }
    return { slideId: added, shapeId, previous: slideId };
  }

  /**
   * Every redraw gives a slide a new id, so a remembered id can be stale. Fall
   * back to the slide being viewed if it holds the chart.
   */
  async function locate(context, slideId, chartId) {
    if ((await slideIds(context)).includes(slideId)) return slideId;
    const viewing = await currentSlideId(context);
    const info = await inspectSlide(await exportSlide(context, viewing));
    return info.charts.some((c) => c.payload.chart.id === chartId) ? viewing : null;
  }

  async function selectedShapes(context) {
    const shapes = context.presentation.getSelectedShapes();
    shapes.load('items/id,items/type');
    await context.sync();
    if (!shapes.items.length) throw new Error('Select one or more shapes first.');
    return shapes.items;
  }

  /** The rectangle of a selected non-chart shape, used as a drop target. */
  async function selectedBox(context) {
    const shapes = context.presentation.getSelectedShapes();
    shapes.load('items/id,items/left,items/top,items/width,items/height');
    await context.sync();
    const s = shapes.items[0];
    if (!s || !(s.width >= 120 && s.height >= 80)) return null;
    const tag = s.tags.getItemOrNullObject(TAG);
    tag.load('value');
    await context.sync();
    return tag.isNullObject ? { x: s.left, y: s.top, w: s.width, h: s.height } : null;
  }

  return {
    supports,

    /** Drop charts onto the current slide. Several charts are tiled in a grid. */
    insertCharts(items, { useTheme = false } = {}) {
      need();
      return serial(async (context) => {
        const slideId = await currentSlideId(context);
        const target = items.length === 1 ? await selectedBox(context) : null;
        let bytes = await exportSlide(context, slideId);
        const info = await inspectSlide(bytes);
        const { width, height } = info;
        let area = target || defaultSlideFrame(width, height);
        if (!target && info.charts.length) {
          // a new chart never lands exactly on top of an existing one: cascade it down and to the right
          const step = 24 * (1 + (info.charts.length - 1) % 3);
          area = { x: area.x + step, y: area.y + step, w: area.w - step, h: area.h - step };
        }
        const columns = Math.ceil(Math.sqrt(items.length));
        const rows = Math.ceil(items.length / columns);
        const gap = items.length > 1 ? 10 : 0;
        const w = (area.w - gap * (columns - 1)) / columns;
        const h = (area.h - gap * (rows - 1)) / rows;
        let last = null;
        for (const [i, item] of items.entries()) {
          const frame = { x: area.x + (i % columns) * (w + gap), y: area.y + Math.floor(i / columns) * (h + gap), w, h };
          last = await drawOnSlide(bytes, { chart: item.chart, style: item.style, useTheme, frame, insert: true });
          bytes = last.bytes;
        }
        const placed = await commit(context, slideId, bytes, last.shapeName);
        return { ...placed, chartId: last.payload.chart.id, chart: last.payload.chart };
      });
    },

    /**
     * What is selected on the slide: a whole chart, or one shape inside a chart
     * (then `part` says which segment, label or arrow it is). Null otherwise.
     */
    selectedChart() {
      need();
      return serial(async (context) => {
        const shapes = context.presentation.getSelectedShapes();
        shapes.load('items/id,items/name');
        await context.sync();
        if (!shapes.items.length) return null;
        const tags = shapes.items.map((s) => {
          const tag = s.tags.getItemOrNullObject(TAG);
          tag.load('value');
          return tag;
        });
        await context.sync();
        const index = tags.findIndex((t) => !t.isNullObject);
        const slideId = await currentSlideId(context);
        if (index >= 0) {
          let payload;
          try { payload = JSON.parse(tags[index].value); } catch { return null; }
          return payload?.chart ? { slideId, shapeId: shapes.items[index].id, payload, part: null } : null;
        }
        const mark = shapes.items.map((s) => parseShapeName(s.name)).find(Boolean);
        if (!mark) return null;
        const found = (await inspectSlide(await exportSlide(context, slideId))).charts.find((c) => c.payload.chart.id === mark.chartId);
        if (!found) return null;
        return { slideId, shapeId: found.shapeId, payload: found.payload, part: found.payload.parts?.find((p) => p.i === mark.index) || null };
      });
    },

    /**
     * Fold changes made directly on the slide into the chart and redraw it.
     * Returns null when nothing was changed by hand (the slide is then untouched).
     */
    applySlideEdits({ slideId, chartId }, { keepSelection = true } = {}) {
      need();
      return serial(async (context) => {
        const at = await locate(context, slideId, chartId);
        if (!at) return null;
        const bytes = await exportSlide(context, at);
        const found = (await inspectSlide(bytes)).charts.find((c) => c.payload.chart.id === chartId);
        if (!found) return null;
        const { chart, changes } = readEdits(found.payload, found.shapes);
        if (!changes.length) return null;
        const result = await drawOnSlide(bytes, { chart, style: found.payload.style, useTheme: found.payload.useTheme, shapeId: found.shapeId });
        const placed = await commit(context, at, result.bytes, result.shapeName, { keepSelection });
        return { ...placed, chartId, chart: result.payload.chart, style: found.payload.style, changes };
      });
    },

    /** Redraw a chart where it is, keeping the rest of the slide. */
    updateChart({ slideId, shapeId, chart, style, useTheme, keepSelection = false }) {
      need();
      return serial(async (context) => {
        const at = await locate(context, slideId, chart.id);
        if (!at) throw new Error('That chart’s slide has changed. Select the chart again.');
        const bytes = await exportSlide(context, at);
        const present = (await inspectSlide(bytes)).charts.filter((c) => c.payload.chart.id === chart.id);
        if (!present.length) throw new Error('That chart is no longer on the slide. Select it again.');
        const target = present.find((c) => c.shapeId === String(shapeId ?? '').split('#')[0]) || present[0];
        // keep what was changed by hand on the slide, and lay the datasheet and option edits from the pane on top
        const folded = readEdits(target.payload, target.shapes);
        if (folded.changes.length) {
          const before = target.payload.chart.options || {};
          const options = { ...folded.chart.options };
          for (const [key, value] of Object.entries(chart.options || {})) {
            if (JSON.stringify(value) !== JSON.stringify(before[key])) options[key] = value;
          }
          // cell by cell: the pane wins where it changed a cell, the slide wins everywhere else
          const old = target.payload.chart.sheet || [];
          // a row or column was added or removed in the pane: cells no longer line up, so the pane's sheet wins
          const sameShape = old.length === chart.sheet.length && (old[0]?.length || 0) === (chart.sheet[0]?.length || 0);
          const sheet = sameShape ? folded.chart.sheet.map((row) => [...row]) : chart.sheet.map((row) => [...row]);
          if (sameShape) {
            chart.sheet.forEach((row, r) => row.forEach((value, c) => {
              if (value !== (old[r]?.[c] ?? '')) {
                sheet[r] = sheet[r] || [];
                sheet[r][c] = value;
              }
            }));
          }
          chart = { ...folded.chart, ...chart, options, sheet };
        }
        const result = await drawOnSlide(bytes, { chart, style, useTheme, shapeId: String(shapeId ?? '').split('#')[0] });
        const placed = await commit(context, at, result.bytes, result.shapeName, { keepSelection });
        return { ...placed, chartId: chart.id, chart: result.payload.chart };
      });
    },

    /** Drop a ribbon element (text box, Harvey ball, table …) onto the current slide. */
    insertElement(key) {
      need();
      return serial(async (context) => {
        const slideId = await currentSlideId(context);
        const result = await addElement(await exportSlide(context, slideId), key);
        return commit(context, slideId, result.bytes, result.shapeName);
      });
    },

    /** Align, distribute, resize or swap the selected shapes in place. */
    arrangeShapes(op) {
      if (!supports('1.5')) throw new Error('Update PowerPoint to arrange shapes from Chart Craft.');
      return serial(async (context) => {
        const shapes = context.presentation.getSelectedShapes();
        shapes.load('items/id,items/left,items/top,items/width,items/height');
        await context.sync();
        let slide = null;
        if (op.startsWith('slide_')) {
          need();
          slide = await inspectSlide(await exportSlide(context, await currentSlideId(context)));
        }
        const next = arrange(shapes.items, op, slide);
        shapes.items.forEach((shape, i) => {
          for (const key of ['left', 'top', 'width', 'height']) if (Math.abs(shape[key] - next[i][key]) > 0.01) shape[key] = next[i][key];
        });
        await context.sync();
        return next.length;
      });
    },

    /** Fill, outline, text colour and text style of the selected shapes. */
    formatShapes(action) {
      if (!supports('1.5')) throw new Error('Update PowerPoint to format shapes from Chart Craft.');
      return serial(async (context) => {
        const shapes = await selectedShapes(context);
        const toggle = action.kind === 'text' && TEXT_ACTIONS[action.value]?.load;
        if (toggle) {
          shapes.forEach((s) => s.load(toggle));
          await context.sync();
        }
        shapes.forEach((s) => formatShape(s, action, shapes));
        await context.sync();
        return shapes.length;
      });
    },

    orderShapes(direction) {
      need();
      return serial(async (context) => {
        const shapes = await selectedShapes(context);
        // moving several to the front keeps their order only if applied one by one
        const list = direction === 'back' || direction === 'backward' ? [...shapes].reverse() : shapes;
        list.forEach((s) => s.setZOrder(ORDER[direction]));
        await context.sync();
        return shapes.length;
      });
    },

    groupShapes(mode) {
      need();
      return serial(async (context) => {
        const shapes = await selectedShapes(context);
        if (mode === 'group') {
          if (shapes.length < 2) throw new Error('Select at least 2 shapes to group.');
          context.presentation.slides.getItem(await currentSlideId(context)).shapes.addGroup(shapes.map((s) => s.id));
        } else {
          const groups = shapes.filter((s) => s.type === 'Group');
          if (!groups.length) throw new Error('Select a group to ungroup.');
          groups.forEach((s) => s.group.ungroup());
        }
        await context.sync();
        return shapes.length;
      });
    },

    slidePage(action) {
      need();
      return serial(async (context) => {
        if (action === 'new') {
          context.presentation.slides.add();
          await context.sync();
          return;
        }
        const id = await currentSlideId(context);
        context.presentation.insertSlidesFromBase64(toBase64(await exportSlide(context, id)), { formatting: 'UseDestinationTheme', targetSlideId: id });
        await context.sync();
      });
    },

    /** Swap decimal points and commas in the selected shapes' text. */
    switchDecimalSymbols() {
      if (!supports('1.5')) throw new Error('Update PowerPoint to use this button.');
      return serial(async (context) => {
        const shapes = context.presentation.getSelectedShapes();
        shapes.load('items/id');
        await context.sync();
        const ranges = shapes.items.map((s) => {
          const range = s.textFrame.textRange;
          range.load('text');
          return range;
        });
        if (!ranges.length) throw new Error('Select one or more text boxes first.');
        await context.sync();
        let changed = 0;
        for (const range of ranges) {
          const next = switchDecimals(range.text);
          if (next !== range.text) { range.text = next; changed++; }
        }
        await context.sync();
        return changed;
      });
    },

    /** Add whole slides (for importing many charts at once). */
    insertSlides(project) {
      if (!supports('1.5')) throw new Error('Update PowerPoint to add slides from Chart Craft.');
      return serial(async (context) => {
        const target = await currentSlideId(context).catch(() => null);
        const { bytes } = await exportPptx(project, { embed: false });
        context.presentation.insertSlidesFromBase64(toBase64(bytes), { formatting: 'KeepSourceFormatting', ...(target ? { targetSlideId: target } : {}) });
        await context.sync();
      });
    },
  };
}
