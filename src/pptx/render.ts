import type { Target, TargetKind } from './hit-test';
import {
  EMU, attr, child, color, descendants, fill, kids, nodeText, number, placeholder,
  placeholderSources, properties, relId, textNodes, transformFor,
  type Box, type Resources, type Slide,
} from './parser';

const shapeNames = new Set(['sp', 'grpSp', 'graphicFrame', 'pic', 'cxnSp', 'contentPart']);
const px = (emu: number) => `${emu / EMU}px`;

function element<K extends keyof HTMLElementTagNameMap>(tag: K, className?: string) {
  const node = document.createElement(tag);
  if (className) node.className = className;
  return node;
}

function locate(node: HTMLElement, box: Box) {
  Object.assign(node.style, { left: px(box.x), top: px(box.y), width: px(box.w), height: px(box.h) });
}

function formatText(node: HTMLElement, format: Element | undefined, resources: Resources) {
  if (!format) return;
  const size = number(format, 'sz');
  if (size > 0) node.style.fontSize = `${size / 75}px`;
  const font = attr(child(format, 'latin'), 'typeface');
  if (font && !font.startsWith('+')) node.style.fontFamily = `"${font.replace(/["\\\n\r]/g, '')}", sans-serif`;
  if (format.hasAttribute('b')) node.style.fontWeight = attr(format, 'b') === '1' ? '700' : '400';
  if (format.hasAttribute('i')) node.style.fontStyle = attr(format, 'i') === '1' ? 'italic' : 'normal';
  if (format.hasAttribute('u') && attr(format, 'u') !== 'none') node.style.textDecoration = 'underline';
  node.style.color = fill(format, resources, node.style.color);
}

interface Paragraph {
  node: HTMLElement;
  ink: HTMLElement;
  text: Element[];
  index: number;
}

function paragraphs(body: Element | undefined, inherit: Element[], resources: Resources): { node: HTMLElement; lines: Paragraph[] } {
  const wrapper = element('div', 'shape-text');
  const bodyPr = child(body, 'bodyPr');
  const inheritedProps = inherit.map(node => child(node, 'bodyPr'));
  const bodyAttr = (key: string) => attr(bodyPr, key)
    ?? inheritedProps.map(node => attr(node, key)).find(value => value !== undefined);
  const margin = (key: string, fallback: number) => {
    const result = Number(bodyAttr(key) ?? fallback);
    return px(Number.isFinite(result) ? result : fallback);
  };
  wrapper.style.padding = [
    margin('tIns', 45720), margin('rIns', 91440), margin('bIns', 45720), margin('lIns', 91440),
  ].join(' ');
  wrapper.style.justifyContent = bodyAttr('anchor') === 'ctr' ? 'center'
    : bodyAttr('anchor') === 'b' ? 'flex-end' : 'flex-start';
  const wrap = bodyAttr('wrap') !== 'none';
  const lines = kids(body, 'p').map((paragraph, index) => {
    const line = element('div', 'pptx-paragraph');
    const ink = element('span', 'paragraph-ink');
    line.append(ink);
    const props = child(paragraph, 'pPr');
    const level = number(props, 'lvl');
    const style = `lvl${level + 1}pPr`;
    const fallbacks = [
      child(child(body, 'lstStyle'), style),
      ...inherit.flatMap(parent => [child(kids(parent, 'p')[0], 'pPr'), child(child(parent, 'lstStyle'), style)]),
    ];
    const inherited = fallbacks.find(Boolean);
    const property = (key: string) => attr(props, key) ?? attr(inherited, key);
    const align = property('algn') ?? 'l';
    const bullet = child(props, 'buNone') ? undefined : child(props, 'buChar') ?? child(inherited, 'buChar');
    line.style.textAlign = ({ ctr: 'center', r: 'right', just: 'justify' } as Record<string, string>)[align] ?? 'left';
    line.style.paddingInlineStart = px(Math.max(0, Number(property('marL') ?? 0) || 0));
    line.style.paddingInlineEnd = px(Math.max(0, Number(property('marR') ?? 0) || 0));
    if (bullet) {
      const marker = element('span', 'paragraph-bullet');
      marker.textContent = attr(bullet, 'char') ?? '•';
      ink.append(marker);
    }
    if (!wrap) ink.style.whiteSpace = 'pre';
    formatText(line, child(inherited, 'defRPr'), resources);
    formatText(line, child(props, 'defRPr'), resources);
    const lineSpacing = child(props, 'lnSpc');
    const percent = child(lineSpacing, 'spcPct');
    const points = child(lineSpacing, 'spcPts');
    if (percent) line.style.lineHeight = String(number(percent, 'val') / 100000);
    if (points) line.style.lineHeight = `${number(points, 'val') / 75}px`;
    for (const [kind, side] of [['spcBef', 'paddingTop'], ['spcAft', 'paddingBottom']] as const) {
      const spacing = child(child(props, kind), 'spcPts');
      if (spacing) line.style[side] = `${number(spacing, 'val') / 75}px`;
    }
    for (const run of kids(paragraph)) {
      if (run.localName === 'br') {
        ink.append(element('br'));
      } else if (run.localName === 'r' || run.localName === 'fld') {
        const segment = element('span');
        formatText(segment, child(run, 'rPr'), resources);
        segment.textContent = child(run, 't')?.textContent ?? '';
        ink.append(segment);
      }
    }
    wrapper.append(line);
    return { node: line, ink, text: textNodes(paragraph), index };
  });
  return { node: wrapper, lines };
}

function image(node: HTMLElement, blipFill: Element | undefined, resources: Resources) {
  const blips = descendants(blipFill, 'blip');
  const url = blips.map(blip => resources.images.get(relId(blip, 'embed') ?? '')).find(Boolean);
  if (!url) return false;
  const img = element('img');
  img.alt = '';
  img.draggable = false;
  img.src = url;
  const crop = child(blipFill, 'srcRect');
  const left = number(crop, 'l') / 1000;
  const top = number(crop, 't') / 1000;
  const width = Math.max(1, 100 - left - number(crop, 'r') / 1000);
  const height = Math.max(1, 100 - top - number(crop, 'b') / 1000);
  Object.assign(img.style, {
    width: `${10000 / width}%`, height: `${10000 / height}%`, left: `${-left * 100 / width}%`,
    top: `${-top * 100 / height}%`,
  });
  const clip = element('div', 'picture-content');
  clip.append(img);
  node.append(clip);
  return true;
}

function fallback(node: HTMLElement, label: string) {
  const graphic = element('div', 'graphic-content');
  graphic.textContent = label;
  node.append(graphic);
}

function chart(node: HTMLElement, definition: Element | undefined, resources: Resources) {
  const plot = descendants(definition, 'plotArea')[0];
  const drawing = kids(plot).find(item => item.localName.endsWith('Chart'));
  const series = kids(drawing, 'ser');
  if (!series.length) return false;
  const title = nodeText(textNodes(descendants(definition, 'title')[0]));
  const layout = element('div', 'chart-content');
  if (title) {
    const heading = element('div', 'chart-title');
    heading.textContent = title;
    layout.append(heading);
  }
  const chartType = drawing!.localName;
  const valuesOf = (item: Element, key: string) => descendants(child(item, key), 'pt').map(point => child(point, 'v')?.textContent ?? '');
  const palette = Array.from({ length: 6 }, (_, index) => resources.theme[`accent${index + 1}`]);
  if (/^(doughnut|pie)Chart$/.test(chartType)) {
    const values = valuesOf(series[0], 'val').map(value => Math.max(0, Number(value) || 0));
    const categories = valuesOf(series[0], 'cat');
    const total = values.reduce((sum, value) => sum + value, 0);
    if (!total) return false;
    const wheel = element('div', 'chart-wheel');
    let start = 0;
    const legend = element('div', 'chart-legend');
    const segments = values.map((value, index) => {
      const explicit = kids(series[0], 'dPt').find(point => number(child(point, 'idx'), 'val', -1) === index);
      const swatch = fill(child(explicit, 'spPr'), resources, palette[index % palette.length]);
      const end = start + 100 * value / total;
      const stop = `${swatch} ${start}% ${end}%`;
      start = end;
      if (categories[index]) {
        const key = element('span');
        const dot = element('i');
        dot.style.background = swatch;
        key.append(dot, categories[index]);
        legend.append(key);
      }
      return stop;
    });
    wheel.style.background = `conic-gradient(${segments.join(',')})`;
    if (chartType === 'doughnutChart') {
      const hole = number(child(drawing, 'holeSize'), 'val', 50);
      wheel.style.maskImage = `radial-gradient(closest-side, transparent ${hole}%, black ${hole + 1}%)`;
    }
    layout.append(wheel, legend);
  } else if (chartType === 'barChart') {
    const bars = element('div', 'chart-bars');
    const values = series.map(item => valuesOf(item, 'val').map(value => Number(value) || 0));
    const max = Math.max(1, ...values.flat().map(Math.abs));
    const categories = valuesOf(series[0], 'cat');
    for (let index = 0; index < Math.max(...values.map(item => item.length)); index++) {
      const column = element('div', 'chart-column');
      column.title = categories[index] ?? '';
      for (const [seriesIndex, valuesOfSeries] of values.entries()) {
        const bar = element('span');
        const value = valuesOfSeries[index] ?? 0;
        bar.style.height = `${100 * Math.abs(value) / max}%`;
        bar.style.background = fill(child(series[seriesIndex], 'spPr'), resources, palette[seriesIndex % palette.length]);
        bar.title = String(value);
        column.append(bar);
      }
      bars.append(column);
    }
    layout.append(bars);
  } else {
    return false;
  }
  node.append(layout);
  return true;
}

function table(node: HTMLElement, definition: Element, target: Target, targets: Target[], resources: Resources, box: Box) {
  const view = element('table', 'pptx-table');
  const columns = kids(child(definition, 'tblGrid'), 'gridCol');
  const totalWidth = columns.reduce((sum, col) => sum + number(col, 'w'), 0) || box.w || 1;
  const group = element('colgroup');
  for (const col of columns) {
    const column = element('col');
    column.style.width = `${100 * number(col, 'w') / totalWidth}%`;
    group.append(column);
  }
  view.append(group);
  const body = element('tbody');
  const rows = kids(definition, 'tr');
  const totalHeight = rows.reduce((sum, row) => sum + number(row, 'h'), 0) || box.h || 1;
  const props = child(definition, 'tblPr');
  const hasHeader = attr(props, 'firstRow') === '1' || attr(props, 'firstRow') === 'true';
  const headers = hasHeader ? kids(rows[0], 'tc').map(tc => nodeText(textNodes(child(tc, 'txBody'))).trim()) : [];
  for (const [rowIndex, row] of rows.entries()) {
    const tr = element('tr');
    tr.style.height = `${100 * number(row, 'h') / totalHeight}%`;
    const header = hasHeader && rowIndex === 0;
    const dataRow = rowIndex + (hasHeader ? 0 : 1);
    const rowLabel = header ? '表头' : `第${dataRow}行`;
    const rowId = header ? `${target.id}:HEADER_ROW` : `${target.id}:R${dataRow}`;
    const rowTarget: Target = {
      ...target, id: rowId, kind: 'row', element: tr, label: rowLabel, parent: target, offset: undefined,
    };
    targets.push(rowTarget);
    for (const [columnIndex, cell] of kids(row, 'tc').entries()) {
      if (['1', 'true'].includes(attr(cell, 'hMerge') ?? '') || ['1', 'true'].includes(attr(cell, 'vMerge') ?? '')) continue;
      const td = element('td');
      td.colSpan = Math.max(1, number(cell, 'gridSpan', 1));
      td.rowSpan = Math.max(1, number(cell, 'rowSpan', 1));
      const cellProps = child(cell, 'tcPr');
      const fallbackColor = hasHeader && !rowIndex ? resources.theme.accent1
        : ['1', 'true'].includes(attr(props, 'bandRow') ?? '') && rowIndex % 2 ? '#eaf0f8' : '#ffffff';
      td.style.background = fill(cellProps, resources, fallbackColor);
      const content = paragraphs(child(cell, 'txBody'), [], resources);
      if (hasHeader && !rowIndex) td.style.color = '#ffffff';
      const anchor = attr(cellProps, 'anchor');
      for (const [key, side] of [['marL', 'paddingLeft'], ['marR', 'paddingRight'], ['marT', 'paddingTop'], ['marB', 'paddingBottom']] as const) {
        if (cellProps?.hasAttribute(key)) content.node.style[side] = px(number(cellProps, key));
      }
      if (anchor === 'ctr' || anchor === 'b') content.node.style.justifyContent = anchor === 'ctr' ? 'center' : 'flex-end';
      for (const [key, side] of [['lnL', 'borderLeft'], ['lnR', 'borderRight'], ['lnT', 'borderTop'], ['lnB', 'borderBottom']] as const) {
        const line = child(cellProps, key);
        if (line) td.style[side] = child(line, 'noFill') ? 'none'
          : `${px(number(line, 'w', EMU))} solid ${fill(line, resources, '#bac6d4')}`;
      }
      td.append(content.node);
      tr.append(td);
      const id = header ? `${target.id}:H${columnIndex + 1}` : `${rowId}C${columnIndex + 1}`;
      const label = `单元格(${rowLabel},${headers[columnIndex] || `第${columnIndex + 1}列`})`;
      targets.push({
        ...rowTarget, id, kind: 'cell', element: td, label, parent: rowTarget,
        text: content.lines.map(line => line.text),
      });
    }
    body.append(tr);
  }
  view.append(body);
  node.append(view);
}

export function renderSlide(slide: Slide, node: HTMLElement): Target[] {
  const targets: Target[] = [];
  node.replaceChildren();
  node.style.background = slide.background;
  if (slide.backgroundImage) {
    node.style.backgroundImage = `url("${slide.backgroundImage}")`;
    node.style.backgroundSize = '100% 100%';
  }
  const renderShapes = (
    source: Element, layer: HTMLElement, resources: Resources, interactive: boolean,
    parent?: Target, parentTransforms: DOMMatrixReadOnly[] = [],
  ) => {
    for (const [index, shape] of kids(source).entries()) {
      if (!shapeNames.has(shape.localName) || (!interactive && placeholder(shape))) continue;
      const transform = transformFor(shape, resources);
      if (!transform) continue;
      const { box, angle, flipX, flipY, childBox } = transform;
      const item = element('div', 'slide-shape');
      const inner = element('div', 'shape-body');
      item.append(inner);
      layer.append(item);
      const meta = child(kids(shape).find(item => item.localName.startsWith('nv')), 'cNvPr');
      if (['1', 'true'].includes(attr(meta, 'hidden') ?? '')) {
        item.remove();
        continue;
      }
      const id = attr(meta, 'id') ?? `${parent?.id ?? 'shape'}-${index}`;
      const transformMatrix = new DOMMatrix().rotate(angle).scale(flipX ? -1 : 1, flipY ? -1 : 1);
      item.style.transform = transformMatrix.toString();
      locate(item, { ...box, w: Math.max(EMU, box.w), h: Math.max(EMU, box.h) });
      const graphic = descendants(shape, 'graphicData')[0];
      const tableBody = child(graphic, 'tbl');
      const chartId = relId(child(graphic, 'chart'));
      const textBody = child(shape, 'txBody');
      let kind: TargetKind = 'shape';
      if (shape.localName === 'grpSp') kind = 'group';
      else if (shape.localName === 'pic') kind = 'picture';
      else if (tableBody) kind = 'table';
      else if (chartId) kind = 'chart';
      else if (shape.localName === 'graphicFrame' || shape.localName === 'contentPart') kind = 'graphic';
      const labels = { shape: '形状', group: '组合', table: '表格', picture: '图片', chart: '图表', graphic: '图形' };
      const target: Target = {
        id, kind, label: `${labels[kind]}#${id}`, element: item, parent,
        offset: transform.off, parentTransforms,
      };
      target.movable = target.offset ? target : parent?.movable;
      item.dataset.kind = kind;
      const name = attr(meta, 'name');
      if (name) item.setAttribute('aria-label', name);
      if (interactive) targets.push(target);
      if (kind === 'group') {
        if (childBox?.w && childBox.h) {
          const sublayer = element('div', 'group-content');
          const scaleX = box.w / childBox.w;
          const scaleY = box.h / childBox.h;
          const childMatrix = new DOMMatrix().scale(scaleX, scaleY).translate(-childBox.x / EMU, -childBox.y / EMU);
          sublayer.style.transform = childMatrix.toString();
          inner.append(sublayer);
          renderShapes(shape, sublayer, resources, interactive, target, [...parentTransforms, transformMatrix, childMatrix]);
        } else {
          renderShapes(shape, inner, resources, interactive, target, [...parentTransforms, transformMatrix]);
        }
        continue;
      }
      if (tableBody) {
        table(inner, tableBody, target, interactive ? targets : [], resources, box);
        continue;
      }
      if (kind === 'picture') {
        if (!image(inner, child(shape, 'blipFill'), resources)) fallback(inner, '图片');
        continue;
      }
      if (kind === 'chart' || kind === 'graphic') {
        if (!chart(inner, resources.charts.get(chartId ?? ''), resources)) fallback(inner, labels[kind]);
        continue;
      }
      const props = properties(shape);
      const style = child(shape, 'style');
      const fillRef = child(style, 'fillRef');
      const shapeFill = number(fillRef, 'idx') > 0 ? color(kids(fillRef)[0], resources.theme) : '';
      inner.style.background = fill(props, resources, shapeFill);
      image(inner, child(props, 'blipFill'), resources);
      const line = child(props, 'ln');
      const lineRef = child(style, 'lnRef');
      if (line && !child(line, 'noFill')) {
        inner.style.border = `${px(number(line, 'w', EMU))} solid ${fill(line, resources, color(kids(lineRef)[0], resources.theme, '#94a3b8'))}`;
      }
      const geometry = attr(child(props, 'prstGeom'), 'prst');
      if (geometry === 'roundRect') inner.style.borderRadius = '12px';
      if (geometry === 'ellipse') inner.style.borderRadius = '50%';
      if (shape.localName === 'cxnSp' || geometry === 'line') {
        inner.classList.add('pptx-line');
        inner.style.setProperty('--stroke', fill(line, resources, color(kids(lineRef)[0], resources.theme, '#64748b')));
      }
      if (!textBody) continue;
      const inherited = placeholderSources(shape, resources).map(node => child(node, 'txBody'))
        .filter((node): node is Element => Boolean(node));
      const text = paragraphs(textBody, inherited, resources);
      const font = child(style, 'fontRef');
      const textColor = color(kids(font)[0], resources.theme, resources.theme.tx1);
      text.node.style.color = textColor;
      inner.append(text.node);
      const leaves = text.lines.filter(line => nodeText(line.text).trim());
      if (leaves.length > 1) {
        for (const line of leaves) {
          const paragraphId = `${id}:P${line.index + 1}`;
          if (interactive) targets.push({
            ...target, id: paragraphId, kind: 'paragraph', element: line.ink,
            label: `段落#${line.index + 1}`, parent: target, offset: undefined, text: [line.text],
          });
        }
      } else if (leaves.length) {
        target.text = [leaves[0].text];
        // A text box's clickable area follows the ink, even if its original textbox was stretched wide.
        if (!inner.style.background && !inner.style.border && geometry !== 'roundRect') {
          target.element = leaves[0].ink;
        }
      }
    }
  };
  for (const { tree, resources } of slide.layers) {
    renderShapes(tree, node, resources, tree.ownerDocument === slide.xml);
  }
  for (const target of targets) {
    target.element.dataset.pickId = target.id;
    if (target.text?.some(line => line.length)) target.element.dataset.editable = 'true';
  }
  return targets;
}
