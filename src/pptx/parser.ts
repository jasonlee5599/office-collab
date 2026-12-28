import JSZip from 'jszip';
import { drawing, parseXml, patchSlide } from './patcher';

export const EMU = 9525;
export const kids = (node: Element | undefined, name?: string): Element[] =>
  Array.from(node?.children ?? []).filter(child => !name || child.localName === name);
export const child = (node: Element | undefined, name: string) => kids(node, name)[0];
export const descendants = (node: Element | undefined, name: string) =>
  Array.from(node?.getElementsByTagNameNS('*', name) ?? []);
export const attr = (node: Element | undefined, key: string) => node?.getAttribute(key) ?? undefined;
export function number(node: Element | undefined, key: string, fallback = 0) {
  const value = Number(attr(node, key) ?? fallback);
  return Number.isFinite(value) ? value : fallback;
}
export function relId(node: Element | undefined, key = 'id') {
  return Array.from(node?.attributes ?? []).find(attribute =>
    attribute.localName === key && attribute.namespaceURI?.endsWith('/relationships'),
  )?.value;
}
export function textNodes(node: Element | undefined) {
  return descendants(node, 't').filter(drawing);
}
export function nodeText(nodes: Element[]) {
  return nodes.map(node => node.textContent ?? '').join('');
}

export interface Box {
  x: number;
  y: number;
  w: number;
  h: number;
}

interface Transform {
  node: Element;
  box: Box;
  angle: number;
  flipX: boolean;
  flipY: boolean;
  off?: Element;
  childBox?: Box;
}

interface Part {
  path: string;
  xml: XMLDocument;
  source: string;
  encoding: 'utf-8' | 'utf-16le' | 'utf-16be';
}

export interface Resources {
  theme: Record<string, string>;
  images: Map<string, string>;
  charts: Map<string, Element>;
  inherited: Element[];
}

export interface Slide extends Part {
  layers: { tree: Element; resources: Resources }[];
  background: string;
  backgroundImage?: string;
  label: string;
  original: Map<Element, string>;
}

function extent(off: Element | undefined, ext: Element | undefined): Box {
  return { x: number(off, 'x'), y: number(off, 'y'), w: number(ext, 'cx'), h: number(ext, 'cy') };
}

export function properties(node: Element) {
  return child(node, node.localName === 'grpSp' ? 'grpSpPr' : 'spPr');
}

function findTransform(node: Element) {
  return child(properties(node), 'xfrm') ?? child(node, 'xfrm');
}

export function placeholder(node: Element) {
  return child(child(kids(node).find(item => item.localName.startsWith('nv')), 'nvPr'), 'ph');
}

export function placeholderSources(node: Element, resources: Resources) {
  const ph = placeholder(node);
  if (!ph) return [];
  const index = attr(ph, 'idx');
  const type = attr(ph, 'type') ?? 'obj';
  return resources.inherited.flatMap(tree => {
    const found = kids(tree).find(candidate => {
      const ph = placeholder(candidate);
      return ph && (index !== undefined ? attr(ph, 'idx') === index : (attr(ph, 'type') ?? 'obj') === type);
    });
    return found ? [found] : [];
  });
}

export function transformFor(node: Element, resources: Resources): Transform | undefined {
  const own = findTransform(node);
  const inherited = placeholderSources(node, resources).map(findTransform);
  const transform = own ?? inherited.find(Boolean);
  if (!transform) return;
  const off = child(own, 'off');
  const location = child(transform, 'off') ?? inherited.map(item => child(item, 'off')).find(Boolean);
  const dimensions = child(transform, 'ext') ?? inherited.map(item => child(item, 'ext')).find(Boolean);
  if (!location || !dimensions) return;
  const chOff = child(transform, 'chOff');
  const chExt = child(transform, 'chExt');
  return {
    node: transform,
    box: extent(location, dimensions),
    angle: number(transform, 'rot') / 60000,
    flipX: ['1', 'true'].includes(attr(transform, 'flipH') ?? ''),
    flipY: ['1', 'true'].includes(attr(transform, 'flipV') ?? ''),
    off: off?.hasAttribute('x') && off.hasAttribute('y') ? off : undefined,
    childBox: chOff && chExt ? extent(chOff, chExt) : undefined,
  };
}

const DEFAULT_THEME: Record<string, string> = {
  dk1: '#000000', lt1: '#ffffff', dk2: '#1f2937', lt2: '#f1f5f9',
  accent1: '#4472c4', accent2: '#ed7d31', accent3: '#a5a5a5', accent4: '#ffc000',
  accent5: '#5b9bd5', accent6: '#70ad47', hlink: '#0563c1', folHlink: '#954f72',
};
const DEFAULT_MAP: Record<string, string> = { tx1: 'dk1', tx2: 'dk2', bg1: 'lt1', bg2: 'lt2' };

export function color(node: Element | undefined, theme: Resources['theme'], fallback = '') {
  if (!node) return fallback;
  const value = attr(node, 'val') ?? '';
  let hex = fallback;
  if (node.localName === 'srgbClr' && /^[a-f0-9]{6}$/i.test(value)) hex = '#' + value;
  if (node.localName === 'sysClr' && /^[a-f0-9]{6}$/i.test(attr(node, 'lastClr') ?? '')) {
    hex = '#' + attr(node, 'lastClr');
  }
  if (node.localName === 'schemeClr') hex = theme[value] ?? fallback;
  if (!/^#[a-f0-9]{6}$/i.test(hex)) return hex;
  const rgb = hex.slice(1).match(/../g)!.map(value => parseInt(value, 16));
  const tint = child(node, 'tint');
  const shade = child(node, 'shade');
  const alpha = number(child(node, 'alpha'), 'val', 100000) / 100000;
  if (!tint && !shade && alpha === 1) return hex;
  const adjusted = rgb.map(channel => {
    const shaded = channel * number(shade, 'val', 100000) / 100000;
    return Math.round(shaded + (255 - shaded) * number(tint, 'val') / 100000);
  });
  return `rgba(${adjusted.join(',')},${alpha})`;
}

export function fill(node: Element | undefined, resources: Resources, fallback = '') {
  if (child(node, 'noFill')) return 'transparent';
  const solid = child(node, 'solidFill');
  if (solid) return color(kids(solid)[0], resources.theme, fallback);
  const gradient = child(node, 'gradFill');
  if (gradient) {
    const stops = kids(child(gradient, 'gsLst'), 'gs').map(stop =>
      `${color(kids(stop)[0], resources.theme, 'transparent')} ${number(stop, 'pos') / 1000}%`,
    );
    if (stops.length >= 2) return `linear-gradient(${90 + number(child(gradient, 'lin'), 'ang') / 60000}deg,${stops.join(',')})`;
  }
  return fallback;
}

interface Relation { target: string; type: string }

function resolvePath(source: string, target: string) {
  const parts = target.startsWith('/') ? [] : source.split('/').slice(0, -1);
  for (const segment of target.split('/')) {
    if (segment === '..') parts.pop();
    else if (segment && segment !== '.') parts.push(segment);
  }
  return parts.join('/');
}

const imageTypes: Record<string, string> = {
  png: 'image/png', jpeg: 'image/jpeg', jpg: 'image/jpeg', gif: 'image/gif',
  webp: 'image/webp', bmp: 'image/bmp', svg: 'image/svg+xml', avif: 'image/avif',
};

function xmlEncoding(bytes: Uint8Array): Part['encoding'] {
  if ((bytes[0] === 255 && bytes[1] === 254) || (bytes[0] === 60 && bytes[1] === 0)) return 'utf-16le';
  if ((bytes[0] === 254 && bytes[1] === 255) || (bytes[0] === 0 && bytes[1] === 60)) return 'utf-16be';
  return 'utf-8';
}

function encodeXml(source: string, encoding: Part['encoding']) {
  if (encoding === 'utf-8') return new TextEncoder().encode(source);
  const bytes = new Uint8Array(source.length * 2);
  const view = new DataView(bytes.buffer);
  for (let index = 0; index < source.length; index++) {
    view.setUint16(index * 2, source.charCodeAt(index), encoding === 'utf-16le');
  }
  return bytes;
}

export type SlideUpdates = { slide: Slide; source: string; baseline: Map<Element, string> }[];

export function nodeValue(node: Element) {
  return node.localName === 'off' ? `${attr(node, 'x')},${attr(node, 'y')}` : node.textContent ?? '';
}

export async function openPresentation(bytes: Uint8Array) {
  const zip: JSZip & { comment?: string } = await JSZip.loadAsync(bytes);
  const parts = new Map<string, Promise<Part | undefined>>();
  const objectUrls = new Map<string, Promise<string>>();
  const relations = new Map<string, Promise<Map<string, Relation>>>();

  function read(path: string | undefined): Promise<Part | undefined> {
    if (!path) return Promise.resolve(undefined);
    let part = parts.get(path);
    if (!part) {
      part = (async () => {
        const file = zip.file(path);
        if (!file) return;
        const raw = await file.async('uint8array');
        const encoding = xmlEncoding(raw);
        const source = new TextDecoder(encoding, { fatal: true, ignoreBOM: true }).decode(raw);
        return { path, source, encoding, xml: parseXml(source) };
      })();
      parts.set(path, part);
    }
    return part;
  }

  function readRelations(path: string) {
    let request = relations.get(path);
    if (!request) {
      const offset = path.lastIndexOf('/') + 1;
      request = read(path.slice(0, offset) + '_rels/' + path.slice(offset) + '.rels').then(part => {
        const found = new Map<string, Relation>();
        for (const item of kids(part?.xml.documentElement, 'Relationship')) {
          if (attr(item, 'TargetMode') === 'External') continue;
          const id = attr(item, 'Id');
          const target = attr(item, 'Target');
          const type = attr(item, 'Type')?.split('/').at(-1);
          if (id && target && type) found.set(id, { target: resolvePath(path, target), type });
        }
        return found;
      });
      relations.set(path, request);
    }
    return request;
  }

  async function relationPath(path: string | undefined, type: string) {
    if (!path) return;
    return Array.from((await readRelations(path)).values()).find(relation => relation.type === type)?.target;
  }

  function imageUrl(path: string) {
    let url = objectUrls.get(path);
    if (!url) {
      const mime = imageTypes[path.split('.').at(-1)?.toLowerCase() ?? ''];
      const image = mime ? zip.file(path) : null;
      url = image
        ? image.async('arraybuffer').then(content => URL.createObjectURL(new Blob([content], { type: mime })))
        : Promise.resolve('');
      objectUrls.set(path, url);
    }
    return url;
  }

  async function loadResources(part: Part, theme: Resources['theme'], inherited: Element[]) {
    const images = new Map<string, string>();
    const charts = new Map<string, Element>();
    await Promise.all(Array.from(await readRelations(part.path), async ([id, rel]) => {
      if (rel.type === 'image') {
        const url = await imageUrl(rel.target);
        if (url) images.set(id, url);
      } else if (rel.type === 'chart') {
        const chart = await read(rel.target);
        if (chart) charts.set(id, chart.xml.documentElement);
      }
    }));
    return { images, charts, theme, inherited };
  }

  const presentation = await read('ppt/presentation.xml');
  if (!presentation) throw new Error('文件缺少 PPTX 演示稿清单');
  const root = presentation.xml.documentElement;
  const size = child(root, 'sldSz');
  const width = number(size, 'cx', 12192000) / EMU;
  const height = number(size, 'cy', 6858000) / EMU;
  if (width <= 0 || height <= 0) throw new Error('PPTX 幻灯片尺寸无效');
  const slideRelations = await readRelations(presentation.path);
  const order = kids(child(root, 'sldIdLst'), 'sldId');
  if (!order.length) throw new Error('此演示稿没有幻灯片');

  const slides = await Promise.all(order.map(async element => {
    const entry = slideRelations.get(relId(element) ?? '');
    const part = await read(entry?.target);
    if (!part) throw new Error('PPTX 清单引用的幻灯片缺失');
    const layout = await read(await relationPath(part.path, 'slideLayout'));
    const master = await read(await relationPath(layout?.path, 'slideMaster'));
    const themePart = await read(await relationPath(master?.path, 'theme'));
    const theme = { ...DEFAULT_THEME };
    for (const slot of kids(descendants(themePart?.xml.documentElement, 'clrScheme')[0])) {
      theme[slot.localName] = color(kids(slot)[0], theme, theme[slot.localName]);
    }
    const override = child(child(part.xml.documentElement, 'clrMapOvr'), 'overrideClrMapping')
      ?? child(child(layout?.xml.documentElement, 'clrMapOvr'), 'overrideClrMapping')
      ?? child(master?.xml.documentElement, 'clrMap');
    for (const [key, target] of Object.entries(DEFAULT_MAP)) theme[key] = theme[attr(override, key) ?? target];
    for (const attribute of Array.from(override?.attributes ?? [])) {
      if (theme[attribute.value]) theme[attribute.localName] = theme[attribute.value];
    }
    const layers: Slide['layers'] = [];
    let background = '#ffffff';
    let backgroundImage: string | undefined;
    const inherited: Element[] = [];
    for (const current of [master, layout, part]) {
      if (!current) continue;
      const common = child(current.xml.documentElement, 'cSld');
      const tree = child(common, 'spTree');
      if (!tree) continue;
      const resources = await loadResources(current, theme, [...inherited].reverse());
      const bg = child(common, 'bg');
      if (bg) {
        const props = child(bg, 'bgPr');
        const ref = child(bg, 'bgRef');
        background = fill(props, resources, color(kids(ref)[0], theme, background));
        backgroundImage = resources.images.get(relId(child(child(props, 'blipFill'), 'blip'), 'embed') ?? '');
      }
      if (current === part || (attr(part.xml.documentElement, 'showMasterSp') !== '0'
        && (current !== master || attr(layout?.xml.documentElement, 'showMasterSp') !== '0'))) {
        layers.push({ tree, resources });
      }
      inherited.push(tree);
    }
    const tree = layers.at(-1)?.tree;
    if (!tree || tree.ownerDocument !== part.xml) throw new Error('PPTX 幻灯片缺少形状树');
    const titleShape = kids(tree).find(shape => ['title', 'ctrTitle'].includes(attr(placeholder(shape), 'type') ?? ''));
    return {
      ...part, layers, background, backgroundImage,
      label: nodeText(textNodes(titleShape)).trim(),
      original: new Map<Element, string>(),
    };
  }));

  return {
    width, height, slides,
    pending(): SlideUpdates {
      return slides.flatMap(slide => {
        const baseline = new Map<Element, string>();
        for (const [node, value] of slide.original) {
          if (value !== nodeValue(node)) baseline.set(node, nodeValue(node));
        }
        return baseline.size ? [{ slide, baseline, source: patchSlide(slide.source, slide.xml, baseline.keys()) }] : [];
      });
    },
    async export(updates: SlideUpdates) {
      const output = new JSZip();
      output.files = { ...zip.files };
      for (const { slide, source } of updates) {
        const entry = zip.file(slide.path)!;
        output.file(slide.path, encodeXml(source, slide.encoding), {
          createFolders: false,
          date: entry.date,
          comment: entry.comment,
          unixPermissions: entry.unixPermissions ?? undefined,
          dosPermissions: entry.dosPermissions ?? undefined,
        });
      }
      return output.generateAsync({ type: 'uint8array', compression: 'DEFLATE', comment: zip.comment });
    },
    accept(updates: SlideUpdates) {
      for (const { slide, source, baseline } of updates) {
        slide.source = source;
        for (const [node, value] of baseline) slide.original.set(node, value);
      }
    },
    dispose() {
      for (const url of objectUrls.values()) void url.then(value => { if (value) URL.revokeObjectURL(value); }, () => {});
    },
  };
}

export type Presentation = Awaited<ReturnType<typeof openPresentation>>;
