// A strict well-formedness check for the XML we generate.
export function assertWellFormed(xml, name = 'xml') {
  const stack = [];
  const body = xml.replace(/<\?[\s\S]*?\?>/g, '').replace(/<!--[\s\S]*?-->/g, '');
  const tag = /<(\/?)([A-Za-z_][\w.:-]*)((?:\s+[\w.:-]+\s*=\s*(?:"[^"<]*"|'[^'<]*'))*)\s*(\/?)>/g;
  let last = 0;
  for (const m of body.matchAll(tag)) {
    const between = body.slice(last, m.index);
    if (between.includes('<') || /&(?!(amp|lt|gt|quot|apos|#\d+|#x[0-9a-fA-F]+);)/.test(between)) throw new Error(`${name}: bad text near "${between.slice(0, 60)}"`);
    if (/&(?!(amp|lt|gt|quot|apos|#\d+|#x[0-9a-fA-F]+);)/.test(m[3])) throw new Error(`${name}: bad attribute in <${m[2]}>`);
    const attrs = [...m[3].matchAll(/([\w.:-]+)\s*=/g)].map((a) => a[1]);
    if (new Set(attrs).size !== attrs.length) throw new Error(`${name}: repeated attribute in <${m[2]}>`);
    if (m[1]) {
      if (stack.pop() !== m[2]) throw new Error(`${name}: mismatched </${m[2]}>`);
    } else if (!m[4]) stack.push(m[2]);
    last = m.index + m[0].length;
  }
  if (stack.length || body.slice(last).trim()) throw new Error(`${name}: unclosed ${stack.join(',')}`);
}
