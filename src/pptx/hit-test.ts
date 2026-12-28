export type TargetKind = 'shape' | 'group' | 'table' | 'row' | 'cell' | 'paragraph' | 'picture' | 'chart' | 'graphic';

export interface Target {
  id: string;
  kind: TargetKind;
  element: HTMLElement;
  label: string;
  parent?: Target;
  text?: Element[][];
  offset?: Element;
  movable?: Target;
  parentTransforms: DOMMatrixReadOnly[];
}

export function hitTest(targets: Target[], x: number, y: number) {
  let winner: Target | undefined;
  let winnerArea = Infinity;
  let winnerContainer = true;
  for (const target of targets) {
    const box = target.element.getBoundingClientRect();
    if (!box.width || !box.height || x < box.left || y < box.top || x >= box.right || y >= box.bottom) continue;
    const container = target.kind === 'group' || target.kind === 'row' || target.kind === 'table'
      || (target.kind === 'shape' && !target.text);
    const area = box.width * box.height;
    // A card's full-size background should select the group around it.
    if (winner && target.parent === winner && winner.kind === 'group'
      && target.kind === 'shape' && !target.text && area >= winnerArea * .98) continue;
    if (!winner || (winnerContainer && !container) || (winnerContainer === container && area <= winnerArea)) {
      winner = target;
      winnerArea = area;
      winnerContainer = container;
    }
  }
  return winner;
}

export function targetText(target: Target) {
  return target.text?.map(line => line.map(node => node.textContent ?? '').join('')).join('\n') ?? '';
}

export function annotationPath(page: number, target: Target) {
  const labels = [];
  let current: Target | undefined = target;
  while (current) {
    // Cell labels already include the row.
    if (current.kind !== 'row' || target.kind === 'row') {
      labels.unshift(current === target.parent && target.kind === 'paragraph'
        ? `形状卡片#${current.id}` : current.label);
    }
    current = current.parent;
  }
  const quote = Array.from(targetText(target).replace(/\s+/g, ' ').replace(/[\[\]]/g, '').trim());
  const snippet = quote.length > 14 ? quote.slice(0, 13).join('') + '…' : quote.join('');
  return `[PPT选区 P${String(page + 1).padStart(2, '0')} · ${labels.join('›')}${snippet ? `「${snippet}」` : ''}]`;
}

export function parents(target: Target) {
  if (!target.parent) return [];
  if (target.kind === 'cell' && target.parent.parent) return [target.parent, target.parent.parent];
  return [target.parent];
}

export const parentLabel = (target: Target) =>
  target.kind === 'row' ? '整行' : target.kind === 'table' ? '整表' : target.kind === 'group' ? '整卡' : '整张卡片';
