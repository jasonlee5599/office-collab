const DRAWING = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const STRICT_DRAWING = 'http://purl.oclc.org/ooxml/drawingml/main';
const serializer = new XMLSerializer();

interface Range {
  start: number;
  end: number;
  value: string;
}

interface ElementSource {
  start: number;
  body: number;
  close: number;
  end: number;
  empty: boolean;
}

export interface Change {
  node: Element;
  apply(): void;
  revert(): void;
}

export function drawing(node: Element) {
  return node.namespaceURI === DRAWING || node.namespaceURI === STRICT_DRAWING;
}

export function parseXml(source: string): XMLDocument {
  if (/<!DOCTYPE/i.test(source)) throw new Error('PPTX XML 包含不受支持的文档类型声明');
  const xml = new DOMParser().parseFromString(source, 'application/xml');
  if (xml.getElementsByTagNameNS('http://www.mozilla.org/newlayout/xml/parsererror.xml', 'parsererror').length) {
    throw new Error('PPTX 内存在无法读取的 XML');
  }
  return xml;
}

function escapedText(xml: Document, value: string) {
  return serializer.serializeToString(xml.createTextNode(value)).replace(/\r/g, '&#13;');
}

export function textChanges(nodes: Element[], value: string): Change[] {
  if (/[^\u0009\u000A\u000D\u0020-\uD7FF\uE000-\uFFFD\u{10000}-\u{10FFFF}]/u.test(value)) {
    throw new Error('文字包含 PowerPoint XML 不支持的字符');
  }
  const characters = Array.from(value);
  let cursor = 0;
  return nodes.flatMap((node, index) => {
    const original = node.textContent ?? '';
    const next = index === nodes.length - 1
      ? characters.slice(cursor).join('')
      : characters.slice(cursor, cursor + Array.from(original).length).join('');
    cursor += Array.from(original).length;
    return next === original ? [] : [{
      node,
      apply: () => { node.textContent = next; },
      revert: () => { node.textContent = original; },
    }];
  });
}

export function moveChange(node: Element, x: number, y: number): Change {
  const previousX = node.getAttribute('x')!;
  const previousY = node.getAttribute('y')!;
  return {
    node,
    apply() {
      node.setAttribute('x', String(x));
      node.setAttribute('y', String(y));
    },
    revert() {
      node.setAttribute('x', previousX);
      node.setAttribute('y', previousY);
    },
  };
}

// The DOM identifies nodes. Their lexical ranges keep unrelated XML byte-for-byte intact,
// including namespace prefixes, indentation, attribute order and entity spellings.
export function patchSlide(source: string, xml: XMLDocument, changed: Iterable<Element>) {
  const requested = new Set(changed);
  const elements = Array.from(xml.getElementsByTagName('*'));
  const stack: ElementSource[] = [];
  const locations = new Map<Element, ElementSource>();
  const tags = /<!--[\s\S]*?-->|<!\[CDATA\[[\s\S]*?\]\]>|<\?[\s\S]*?\?>|<\/?[^!?][^<>"']*(?:(?:"[^"]*"|'[^']*')[^<>"']*)*>/g;
  let index = 0;
  for (const match of source.matchAll(tags)) {
    const tag = match[0];
    if (tag.startsWith('<!') || tag.startsWith('<?')) continue;
    const start = match.index;
    const end = start + tag.length;
    if (tag.startsWith('</')) {
      const opened = stack.pop();
      if (!opened) throw new Error('无法确认 PPTX XML 写回位置');
      opened.close = start;
      opened.end = end;
      continue;
    }
    const node = elements[index++];
    if (!node || tag.slice(1).match(/^[^\s/>]+/)?.[0] !== node.tagName) {
      throw new Error('无法确认 PPTX XML 节点映射');
    }
    const empty = tag.endsWith('/>');
    const location = { start, body: end, close: end, end, empty };
    if (requested.has(node)) locations.set(node, location);
    if (!empty) stack.push(location);
  }
  if (index !== elements.length || stack.length || locations.size !== requested.size) {
    throw new Error('PPTX XML 节点映射不完整');
  }
  const ranges: Range[] = [];
  for (const [node, location] of locations) {
    if (!drawing(node)) throw new Error('无效的绘图节点写回');
    if (node.localName === 't') {
      const value = escapedText(xml, node.textContent ?? '');
      if (location.empty) {
        ranges.push({ start: location.body - 2, end: location.body, value: `>${value}</${node.tagName}>` });
      } else {
        ranges.push({ start: location.body, end: location.close, value });
      }
    } else if (node.localName === 'off') {
      const opening = source.slice(location.start, location.body);
      const attributes = /\s+([^\s=<>]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;
      for (const match of opening.matchAll(attributes)) {
        const name = match[1];
        if (name !== 'x' && name !== 'y') continue;
        const quote = match[2] === undefined ? "'" : '"';
        const start = location.start + match.index + match[0].indexOf(quote) + 1;
        const value = node.getAttribute(name)!;
        if (!/^-?\d+$/.test(value)) throw new Error('坐标超出 PPTX 支持范围');
        ranges.push({ start, end: start + (match[2] ?? match[3]).length, value });
      }
    } else {
      throw new Error('未授权写回的 PPTX 节点');
    }
  }
  let output = source;
  for (const { start, end, value } of ranges.sort((a, b) => b.start - a.start)) {
    output = output.slice(0, start) + value + output.slice(end);
  }
  return output;
}
