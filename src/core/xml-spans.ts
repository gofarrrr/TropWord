export interface XmlElementSpan {
  name: string;
  start: number;
  openEnd: number;
  closeStart: number;
  end: number;
  children: XmlElementSpan[];
}

// Finds literal source ranges for surgical edits. XML validation is a separate step.
export function indexXmlElements(xml: string): XmlElementSpan[] {
  const tokens = /<!--[^]*?-->|<!\[CDATA\[[^]*?\]\]>|<\?[^]*?\?>|<(\/?)([\w:.-]+)(?=[\s/>])(?:[^"'<>]|"[^"]*"|'[^']*')*>/g;
  const roots: XmlElementSpan[] = [];
  const stack: XmlElementSpan[] = [];
  for (const token of xml.matchAll(tokens)) {
    const [tag, closing, name] = token;
    if (!name) continue;
    const start = token.index;
    const end = start + tag.length;
    const parent = stack.at(-1);
    if (closing) {
      if (parent?.name === name) {
        parent.closeStart = start;
        parent.end = end;
        stack.pop();
      }
      continue;
    }
    const element = { name, start, openEnd: end, closeStart: end, end, children: [] };
    (parent?.children ?? roots).push(element);
    if (!tag.endsWith('/>')) stack.push(element);
  }
  return roots;
}
