// Render a project or automation file without opening a window.
import { loadProject, renderSlide } from '../core/project.js';
import { exportPptx } from '../core/export/pptx.js';
import { sceneToSvg } from '../core/export/svg.js';

export async function renderFile(input, output, fs) {
  const project = loadProject(await fs.readFile(input, 'utf8'));
  if (/\.pptx$/i.test(output)) {
    const { bytes, errors } = await exportPptx(project);
    if (errors.length) throw new Error(errors.map((e) => e.message).join('; '));
    await fs.writeFile(output, bytes);
    return [output];
  }
  if (/\.svg$/i.test(output)) {
    const written = [];
    for (let i = 0; i < project.slides.length; i++) {
      const { scene, errors } = renderSlide(project, i);
      if (errors.length) throw new Error(errors.map((e) => e.message).join('; '));
      const name = project.slides.length === 1 ? output : output.replace(/\.svg$/i, `-${i + 1}.svg`);
      await fs.writeFile(name, sceneToSvg(scene));
      written.push(name);
    }
    return written;
  }
  if (/\.pdf$/i.test(output) && fs.printPdf) {
    const svgs = project.slides.map((_, i) => {
      const { scene, errors } = renderSlide(project, i);
      if (errors.length) throw new Error(errors.map((e) => e.message).join('; '));
      return sceneToSvg(scene);
    });
    await fs.writeFile(output, await fs.printPdf(svgs));
    return [output];
  }
  throw new Error(fs.printPdf ? 'Output must end in .pptx, .svg or .pdf' : 'Output must end in .pptx or .svg (PDF needs the desktop app)');
}
