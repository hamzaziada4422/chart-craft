// Small DOM helpers.

export const $ = (selector, root = document) => root.querySelector(selector);

export function h(tag, props = {}, ...children) {
  const el = document.createElement(tag);
  for (const [key, value] of Object.entries(props)) {
    if (value == null || value === false) continue;
    if (key.startsWith('on')) el.addEventListener(key.slice(2).toLowerCase(), value);
    else if (key === 'class') el.className = value;
    else if (key === 'style') el.style.cssText = value;
    else if (key === 'value' || key === 'checked' || key === 'selected') el[key] = value;
    else el.setAttribute(key, value === true ? '' : value);
  }
  el.append(...children.flat().filter((c) => c != null && c !== false));
  return el;
}

/** Parse trusted SVG markup produced by sceneToSvg. */
export function svgElement(markup) {
  const doc = new DOMParser().parseFromString(markup, 'image/svg+xml');
  return document.importNode(doc.documentElement, true);
}

let statusTimer = null;
export function status(message, isError = false) {
  // the PowerPoint pane shows messages in a bar at its top, where they cannot be missed
  const bar = document.querySelector('#ppt-message');
  if (bar) {
    bar.textContent = message;
    bar.classList.toggle('error', isError);
    bar.hidden = !message;
    clearTimeout(bar._timer);
    bar._timer = setTimeout(() => { bar.hidden = true; }, isError ? 12000 : 5000);
  }
  const el = $('#status');
  el.textContent = message;
  el.title = message;
  el.classList.toggle('error', isError);
  clearTimeout(statusTimer);
  statusTimer = setTimeout(() => { el.textContent = ''; }, isError ? 9000 : 4000);
}
