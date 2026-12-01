// An in-memory stand-in for the parts of PowerPoint's JavaScript API we use.
// Slides are real one-slide .pptx packages, so tags and shapes are read from XML.
import { inspectSlide, treeChildren } from '../../src/core/export/inject.js';
import { readZip } from '../../src/core/zip.js';
import { fromBase64, toBase64 } from '../../src/addin/ppt.js';

export async function createFakePowerPoint(packages, { api = '1.8' } = {}) {
  let counter = 256;
  const fake = {
    slides: packages.map((bytes) => ({ id: `${counter++}#`, bytes })),
    selectedSlide: null,
    selectedShapes: [],
    rejectInsert: false,
    exports: 0,
  };

  async function shapesOf(slide) {
    const zip = readZip(slide.bytes);
    const xml = new TextDecoder().decode(await zip.get('ppt/slides/slide1.xml')());
    const { charts } = await inspectSlide(slide.bytes);
    return treeChildren(xml).children
      .filter((c) => ['p:sp', 'p:grpSp', 'p:cxnSp', 'p:pic'].includes(c.name))
      .map((c) => {
        const head = xml.slice(c.start, c.end);
        const id = /<p:cNvPr[^>]*?\sid="(\d+)"/.exec(head)[1];
        const name = /<p:cNvPr[^>]*?\sname="([^"]*)"/.exec(head)[1];
        const chart = charts.find((x) => x.shapeId === id);
        return {
          id, name, left: 0, top: 0, width: 10, height: 10,
          tags: { getItemOrNullObject: () => (chart ? { isNullObject: false, value: JSON.stringify(chart.payload), load() {} } : { isNullObject: true, load() {} }) },
        };
      });
  }

  fake.PowerPoint = {
    async run(job) {
      const pending = [];
      const later = (fn) => pending.push(fn);
      const find = (id) => fake.slides.find((s) => s.id === id);
      const slideApi = (id) => ({
        exportAsBase64() {
          const result = {};
          later(() => { fake.exports++; result.value = toBase64(find(id).bytes); });
          return result;
        },
        delete: () => later(() => { fake.slides = fake.slides.filter((s) => s.id !== id); }),
        setSelectedShapes: (ids) => later(() => { fake.selectedShapes = ids; }),
        shapes: {
          items: [],
          load() { later(async () => { this.items = await shapesOf(find(id)); }); },
        },
      });
      const context = {
        async sync() {
          while (pending.length) await pending.shift()();
        },
        presentation: {
          slides: {
            items: [],
            load() { later(() => { this.items = fake.slides.map((s) => ({ id: s.id })); }); },
            getItem: slideApi,
          },
          getSelectedSlides() {
            return {
              items: [],
              load() { later(() => { this.items = [{ id: fake.selectedSlide || fake.slides[0].id }]; }); },
            };
          },
          setSelectedSlides: (ids) => later(() => { [fake.selectedSlide] = ids; }),
          getSelectedShapes() {
            return {
              items: [],
              load() {
                later(async () => {
                  const slide = find(fake.selectedSlide) || fake.slides[0];
                  this.items = (await shapesOf(slide)).filter((s) => fake.selectedShapes.includes(s.id));
                });
              },
            };
          },
          insertSlidesFromBase64: (value, { targetSlideId } = {}) => later(() => {
            if (fake.rejectInsert) return;
            const at = fake.slides.findIndex((s) => s.id === targetSlideId);
            fake.slides.splice(at < 0 ? fake.slides.length : at + 1, 0, { id: `${counter++}#`, bytes: fromBase64(value) });
          }),
        },
      };
      return job(context);
    },
  };
  fake.Office = { context: { requirements: { isSetSupported: (_n, v) => Number(v.split('.')[1]) <= Number(api.split('.')[1]) } } };
  return fake;
}
