// A small, forgiving XML reader for Office parts (no entities beyond the standard
// five and numeric references, no DTD processing).

const decode = (s) => s.replace(/&(#x?[0-9a-fA-F]+|amp|lt|gt|quot|apos);/g, (_, e) => {
  if (e[0] === '#') {
    const code = parseInt(e.slice(e[1] === 'x' ? 2 : 1), e[1] === 'x' ? 16 : 10);
    return code <= 0x10ffff ? String.fromCodePoint(code) : '';
  }
  return { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" }[e];
});

const TOKEN = /<!\[CDATA\[([\s\S]*?)\]\]>|<!--[\s\S]*?-->|<[?!][^>]*>|<\/([^\s>]+)\s*>|<([^\s/>]+)((?:\s+[^\s=/>]+\s*=\s*(?:"[^"]*"|'[^']*'))*)\s*(\/?)>|([^<]+)/g;

/** Element: {name (without prefix), attrs, children, text} */
export function parseXml(source) {
  const root = { name: '#root', attrs: {}, children: [], text: '' };
  const stack = [root];
  for (const m of String(source).matchAll(TOKEN)) {
    const [, cdata, close, open, attrs, selfClosing, text] = m;
    const top = stack[stack.length - 1];
    if (open) {
      const node = { name: open.replace(/^[^:]*:/, ''), attrs: {}, children: [], text: '' };
      for (const a of (attrs || '').matchAll(/([^\s=]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)) node.attrs[a[1]] = decode(a[2] ?? a[3]);
      top.children.push(node);
      if (!selfClosing) {
        if (stack.length > 200) throw new Error('XML is nested too deeply.');
        stack.push(node);
      }
    } else if (close) {
      if (stack.length > 1) stack.pop();
    } else if (text != null) top.text += decode(text);
    else if (cdata != null) top.text += cdata;
  }
  return root;
}

export const child = (node, ...path) => path.reduce((n, name) => n?.children.find((c) => c.name === name), node);
export const children = (node, name) => node?.children.filter((c) => c.name === name) || [];

export function descendants(node, name, out = []) {
  for (const c of node?.children || []) {
    if (c.name === name) out.push(c);
    descendants(c, name, out);
  }
  return out;
}

export const find = (node, name) => descendants(node, name)[0];
export const val = (node, ...path) => child(node, ...path)?.attrs.val;
