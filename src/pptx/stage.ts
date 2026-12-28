import './stage.css';
import { appendAnnotation, copyAnnotation, currentInfo, errorCode, hostMode, readArtifact, writeArtifact } from '../bridge/mira';
import { annotationPath, hitTest, parentLabel, parents, targetText, type Target } from './hit-test';
import { History } from './history';
import { EMU, nodeValue, openPresentation, type Presentation, type SlideUpdates } from './parser';
import { moveChange, textChanges, type Change } from './patcher';
import { renderSlide } from './render';

function byId<T extends HTMLElement = HTMLElement>(id: string) {
  return document.getElementById(id) as T;
}

const pane = byId('pluginPane');
const viewport = byId('stageViewport');
const surface = byId('stageSurface');
const canvas = byId('slideCanvas');
const rail = byId('thumbRail');
const message = byId('openMessage');
const status = byId('saveStatusPill');
const annotateButton = byId<HTMLButtonElement>('btnModeAnnotate');
const editButton = byId<HTMLButtonElement>('btnModeEdit');
const undoButton = byId<HTMLButtonElement>('btnUndo');
const redoButton = byId<HTMLButtonElement>('btnRedo');
const saveButton = byId<HTMLButtonElement>('btnSave');
const writeTextButton = byId<HTMLButtonElement>('btnEditTextNow');
const dragGrip = byId<HTMLButtonElement>('editDragGrip');
const hoverFrame = byId('hoverFrame');
const selectionFrame = byId('selectionFrame');
const editPill = byId('editPill');
const comment = byId<HTMLFormElement>('commentPopover');
const commentInput = byId<HTMLInputElement>('commentInput');
const confirmComment = byId<HTMLButtonElement>('btnConfirmComment');
const lastCommentBar = byId('lastCommentBar');
const lastCommentText = byId('lastCommentText');
const conflictDialog = byId<HTMLDialogElement>('conflictModal');
const toast = byId('toast');

let deck: Presentation | undefined;
let baseHash = '';
let page = 0;
let scale = 1;
let zoom = 1;
let mode: 'annotate' | 'edit' = 'annotate';
let targets: Target[] = [];
let selected: Target | undefined;
let hovered: Target | undefined;
let loading = false;
let saving = false;
let conflict = false;
let checking = false;
let changePending = false;
let commenting = false;
let lastCommentAt = -Infinity;
let lastCommentLine = '';
let dirtyReported = false;
let toastTimer = 0;
let history = new History();
let editor: HTMLTextAreaElement | undefined;
let finishEditing: ((apply: boolean) => void) | undefined;

interface Drag {
  pointer: number;
  handle: HTMLElement;
  item: HTMLElement;
  target: Target;
  x: number;
  y: number;
  originX: number;
  originY: number;
  dx: number;
  dy: number;
  inverse: DOMMatrixReadOnly;
  moved: boolean;
}
let drag: Drag | undefined;
let suppressDragClick = false;
let pickStart: { x: number; y: number } | undefined;

function notify(text: string) {
  const ui = window.space?.ui;
  if (ui?.toast) {
    ui.toast(text);
    return;
  }
  toast.textContent = text;
  toast.hidden = false;
  window.clearTimeout(toastTimer);
  toastTimer = window.setTimeout(() => { toast.hidden = true; }, 4300);
}

function hasChanges() {
  return Boolean(deck?.slides.some(slide =>
    Array.from(slide.original).some(([node, value]) => value !== nodeValue(node)),
  ));
}

function locked() {
  return hostMode() !== 'edit' || loading || saving;
}

function canEdit() {
  return mode === 'edit' && !locked();
}

function updateBar() {
  const dirty = hasChanges();
  if (hostMode() !== 'edit') mode = 'annotate';
  pane.classList.toggle('work-mode-annotate', mode === 'annotate');
  pane.classList.toggle('work-mode-edit', mode === 'edit');
  editButton.disabled = !deck || locked();
  annotateButton.disabled = loading || saving;
  annotateButton.setAttribute('aria-selected', String(mode === 'annotate'));
  editButton.setAttribute('aria-selected', String(mode === 'edit'));
  saveButton.disabled = !deck || locked() || !dirty;
  undoButton.disabled = !canEdit() || !history.canUndo;
  redoButton.disabled = !canEdit() || !history.canRedo;
  status.classList.toggle('dirty', dirty || conflict);
  byId('tabDirtyDot').hidden = !dirty;
  status.textContent = loading ? '正在打开演示稿…'
    : saving ? '正在保存…'
    : conflict ? '文件已在外部更新'
    : dirty ? '未保存修改'
    : !deck ? '演示稿未打开'
    : hostMode() === 'view' ? '只读预览' : '已同步';
  if (dirty !== dirtyReported) {
    dirtyReported = dirty;
    window.space?.ui.dirty?.(dirty);
  }
}

function targetBox(target: Target) {
  const bounds = target.element.getBoundingClientRect();
  const origin = surface.getBoundingClientRect();
  return { x: bounds.left - origin.left, y: bounds.top - origin.top, w: bounds.width, h: bounds.height };
}

function position(node: HTMLElement, x: number, y: number, w?: number, h?: number) {
  node.style.left = `${x}px`;
  node.style.top = `${y}px`;
  if (w !== undefined) node.style.width = `${w}px`;
  if (h !== undefined) node.style.height = `${h}px`;
}

function layoutFloat(node: HTMLElement, box: ReturnType<typeof targetBox>) {
  const surfaceBox = surface.getBoundingClientRect();
  const viewportBox = viewport.getBoundingClientRect();
  const left = Math.max(-4, viewportBox.left - surfaceBox.left + 4);
  const right = Math.min(surface.clientWidth + 4, viewportBox.right - surfaceBox.left - 4);
  const top = viewportBox.top - surfaceBox.top + 4;
  const bottom = viewportBox.bottom - surfaceBox.top - 4;
  const width = Math.max(130, right - left);
  node.style.maxWidth = `${width}px`;
  const above = box.y - node.offsetHeight - 8;
  const below = box.y + box.h + 8;
  const y = above >= top ? above : Math.max(top, Math.min(below, bottom - node.offsetHeight));
  position(node, Math.max(left, Math.min(box.x, right - node.offsetWidth)), y);
}

function updateOverlay() {
  hoverFrame.hidden = !hovered || hovered === selected || Boolean(editor) || Boolean(drag?.moved);
  if (!hoverFrame.hidden && hovered) {
    const box = targetBox(hovered);
    position(hoverFrame, box.x, box.y, box.w, box.h);
    hoverFrame.toggleAttribute('data-at-top', box.y < 21);
    const text = hovered.kind === 'shape' ? targetText(hovered).trim() : '';
    byId('hoverTag').textContent = text && Array.from(text).length <= 14 ? `${hovered.label}「${text}」` : hovered.label;
  }
  selectionFrame.hidden = !selected;
  editPill.hidden = !selected || mode !== 'edit' || Boolean(editor);
  comment.hidden = !selected || mode !== 'annotate';
  byId('statusTargetHint').textContent = selected
    ? `已选 ${annotationPath(page, selected).replace(/^\[PPT选区 P\d+ · |\]$/g, '')}` : '';
  if (!selected) return;
  const box = targetBox(selected);
  position(selectionFrame, box.x, box.y, box.w, box.h);
  if (!editPill.hidden) layoutFloat(editPill, box);
  if (!comment.hidden) layoutFloat(comment, box);
  if (editor) position(editor, box.x / scale, box.y / scale, Math.max(box.w, 95) / scale, Math.max(box.h, 30) / scale);
}

function setParentButtons(container: HTMLElement, target: Target) {
  container.replaceChildren(...parents(target).map(parent => {
    const button = document.createElement('button');
    button.type = 'button';
    button.dataset.escalateId = parent.id;
    button.textContent = `⤴ ${parentLabel(parent)}`;
    button.addEventListener('click', () => select(parent, true));
    return button;
  }));
}

function select(target: Target | undefined, keepDraft = false) {
  if (target !== selected && !keepDraft) commentInput.value = '';
  selected = target;
  if (selected) {
    byId('popoverTargetName').textContent = selected.label;
    byId('popoverTargetName').title = annotationPath(page, selected);
    setParentButtons(byId('popoverParents'), selected);
    setParentButtons(byId('editParentBtns'), selected);
    writeTextButton.disabled = !selected.text?.some(line => line.length);
    dragGrip.disabled = !selected.movable?.offset;
  }
  updateOverlay();
}

function fit() {
  if (!deck) return;
  const pad = window.innerWidth <= 610 ? 24 : 56;
  // At 100%, the signed prototype caps auto-fit at one screen pixel per slide point.
  const maxFitScale = EMU / 12700;
  scale = Math.max(.025, Math.min(maxFitScale, (viewport.clientWidth - pad) / deck.width, (viewport.clientHeight - pad) / deck.height)) * zoom;
  surface.style.width = `${deck.width * scale}px`;
  surface.style.height = `${deck.height * scale}px`;
  canvas.style.width = `${deck.width}px`;
  canvas.style.height = `${deck.height}px`;
  canvas.style.transform = `scale(${scale})`;
  for (const frame of rail.querySelectorAll<HTMLElement>('.thumb-preview')) {
    (frame.firstElementChild as HTMLElement).style.transform = `scale(${frame.clientWidth / deck.width})`;
  }
  updateOverlay();
}

function drawCurrent(targetId?: string) {
  if (!deck) return;
  hovered = undefined;
  targets = renderSlide(deck.slides[page], canvas);
  canvas.dataset.page = String(page + 1);
  select(targetId ? targets.find(target => target.id === targetId) : undefined, Boolean(targetId));
  for (const [index, button] of Array.from(rail.children).entries()) {
    if (index === page) button.setAttribute('aria-current', 'page');
    else button.removeAttribute('aria-current');
  }
  byId('pageIndicator').textContent = `第 ${page + 1} 页 / 共 ${deck.slides.length} 页`;
}

function drawThumbnail(index: number) {
  if (!deck) return;
  const node = rail.children[index]?.querySelector<HTMLElement>('.thumb-slide');
  if (node) renderSlide(deck.slides[index], node);
}

function buildRail() {
  if (!deck) return;
  const { slides, width, height } = deck;
  rail.replaceChildren(...slides.map((slide, index) => {
    const button = document.createElement('button');
    button.type = 'button';
    button.className = 'thumb-tile';
    button.dataset.slideIndex = String(index);
    button.setAttribute('aria-label', `第 ${index + 1} 页${slide.label ? ` · ${slide.label}` : ''}`);
    const number = document.createElement('span');
    number.className = 'thumb-number';
    number.textContent = String(index + 1);
    const preview = document.createElement('span');
    preview.className = 'thumb-preview';
    preview.style.aspectRatio = `${width} / ${height}`;
    const artwork = document.createElement('span');
    artwork.className = 'thumb-slide';
    artwork.setAttribute('aria-hidden', 'true');
    artwork.style.width = `${width}px`;
    artwork.style.height = `${height}px`;
    preview.append(artwork);
    button.append(number, preview);
    button.addEventListener('click', () => {
      if (!loading && !saving && index !== page) {
        finishEditing?.(true);
        endDrag(false);
        page = index;
        drawCurrent();
      }
    });
    return button;
  }));
  slides.forEach((_, index) => drawThumbnail(index));
}

async function load() {
  if (loading || saving) return;
  loading = true;
  updateBar();
  try {
    const { info, bytes } = await readArtifact();
    const next = await openPresentation(bytes);
    deck?.dispose();
    deck = next;
    baseHash = info.hash;
    page = Math.min(page, deck.slides.length - 1);
    history = new History();
    conflict = false;
    byId('docTitle').textContent = info.name;
    byId('docTitle').title = info.name;
    document.title = `${info.name} · 办公协同画布`;
    surface.hidden = false;
    message.hidden = true;
    buildRail();
    drawCurrent();
    fit();
  } catch (error) {
    const reason = error instanceof Error ? error.message : '无法打开演示稿';
    if (deck) {
      notify(reason);
    } else {
      message.replaceChildren();
      const text = document.createElement('div');
      text.textContent = reason;
      const retry = document.createElement('button');
      retry.type = 'button';
      retry.textContent = '重新读取';
      retry.className = 'bar-btn';
      retry.addEventListener('click', () => void load());
      message.append(text, retry);
    }
  } finally {
    loading = false;
    updateBar();
    reconcilePending();
  }
}

function applyChanges(changes: Change[]) {
  if (!deck || !changes.length) return;
  const original = deck.slides[page].original;
  for (const { node } of changes) {
    if (!original.has(node)) original.set(node, nodeValue(node));
  }
  history.record(page, changes);
  drawCurrent(selected?.id);
  drawThumbnail(page);
  fit();
  updateBar();
}

function changeMode(next: 'annotate' | 'edit') {
  if (!deck || loading || saving || (next === 'edit' && locked())) return;
  finishEditing?.(true);
  endDrag(false);
  mode = next;
  commentInput.value = '';
  updateBar();
  updateOverlay();
}

function editText() {
  if (!selected || !canEdit() || editor) return;
  const lines = selected.text;
  if (!lines?.some(line => line.length)) {
    const message = ['chart', 'picture', 'graphic', 'group'].includes(selected.kind)
      ? '可切换到批注模式，请 AI 修改此图形' : '此选区没有可直接修改的文字，请点选单元格或段落';
    notify(message);
    return;
  }
  const input = document.createElement('textarea');
  const value = targetText(selected);
  const ink = selected.element;
  const rect = ink.getBoundingClientRect();
  const style = getComputedStyle(ink);
  input.value = value;
  input.className = 'inline-editor';
  input.setAttribute('aria-label', '原位修改文字');
  input.style.fontSize = `${Math.max(13, Math.min(30, parseFloat(style.fontSize) * scale)) / scale}px`;
  if (rect.height < 45) input.rows = 1;
  canvas.append(input);
  editor = input;
  finishEditing = apply => {
    finishEditing = undefined;
    editor = undefined;
    input.remove();
    if (apply && input.value !== value && canEdit()) {
      try {
        const edited = input.value.split('\n');
        if (lines.length > 1 && edited.length !== lines.length) throw new Error('请保留单元格原有的段落行数');
        applyChanges(lines.flatMap((line, index) => textChanges(line, lines.length === 1 ? input.value : edited[index])));
      } catch (error) {
        notify(error instanceof Error ? error.message : '无法更新文字');
      }
    }
    updateOverlay();
  };
  input.addEventListener('blur', () => finishEditing?.(true), { once: true });
  input.addEventListener('keydown', event => {
    if (event.isComposing) return;
    if (event.key === 'Escape' || (event.key === 'Enter' && !event.shiftKey)) {
      event.preventDefault();
      event.stopPropagation();
      finishEditing?.(event.key !== 'Escape');
    }
  });
  updateOverlay();
  input.focus();
  input.select();
}

function undoRedo(redo: boolean) {
  if (!canEdit()) return;
  finishEditing?.(true);
  const index = redo ? history.redo() : history.undo();
  if (index === undefined) return;
  const target = index === page ? selected?.id : undefined;
  page = index;
  drawCurrent(target);
  drawThumbnail(page);
  rail.children[page]?.scrollIntoView({ block: 'nearest' });
  fit();
  updateBar();
}

function beginDrag(event: PointerEvent, target: Target | undefined) {
  if (event.currentTarget === canvas) suppressDragClick = false;
  const movable = target?.movable;
  if (!canEdit() || event.button !== 0 || !movable?.offset || editor || drag) return;
  const handle = event.currentTarget as HTMLElement;
  const item = movable.element.closest<HTMLElement>('.slide-shape');
  if (!item) return;
  const matrix = movable.parentTransforms.reduce((acc, part) => acc.multiply(part), new DOMMatrix().scale(scale));
  const inverse = matrix.inverse();
  if (!Number.isFinite(inverse.a)) return;
  drag = {
    pointer: event.pointerId, handle, item, target: movable, x: event.clientX, y: event.clientY,
    originX: Number(movable.offset.getAttribute('x')), originY: Number(movable.offset.getAttribute('y')),
    dx: 0, dy: 0, inverse, moved: false,
  };
  handle.setPointerCapture(event.pointerId);
}

function moveDrag(event: PointerEvent) {
  if (!drag || drag.pointer !== event.pointerId) return;
  if (!canEdit()) return endDrag(false);
  const x = event.clientX - drag.x;
  const y = event.clientY - drag.y;
  if (!drag.moved && Math.hypot(x, y) < 4) return;
  if (!drag.moved) {
    drag.moved = true;
    if (selected?.movable !== drag.target) select(drag.target);
  }
  const point = new DOMPoint(x, y, 0, 0).matrixTransform(drag.inverse);
  drag.dx = Math.round(point.x * EMU);
  drag.dy = Math.round(point.y * EMU);
  drag.item.style.left = `${(drag.originX + drag.dx) / EMU}px`;
  drag.item.style.top = `${(drag.originY + drag.dy) / EMU}px`;
  hovered = undefined;
  updateOverlay();
}

function endDrag(apply: boolean) {
  if (!drag) return;
  const current = drag;
  drag = undefined;
  if (current.handle.hasPointerCapture(current.pointer)) current.handle.releasePointerCapture(current.pointer);
  if (!current.moved) return;
  suppressDragClick = current.handle === canvas;
  if (apply && canEdit() && (current.dx || current.dy)) {
    applyChanges([moveChange(current.target.offset!, current.originX + current.dx, current.originY + current.dy)]);
  } else {
    drawCurrent(selected?.id);
  }
}

function showConflict() {
  conflict = true;
  updateBar();
  if (!conflictDialog.open) conflictDialog.showModal();
}

function reconcilePending() {
  if (!changePending || checking || loading || saving || !deck) return;
  checking = true;
  changePending = false;
  const checkedHash = baseHash;
  void currentInfo().then(info => {
    if (baseHash !== checkedHash) {
      changePending = true;
      return;
    }
    if (info.hash === baseHash) return;
    if (hasChanges() || editor || drag || saving) {
      conflict = true;
      updateBar();
    } else {
      void load();
    }
  }).catch(() => notify('暂时无法检查磁盘版本，保存时会再次核对。')).finally(() => {
    checking = false;
    reconcilePending();
  });
}

async function save() {
  if (!deck || locked() || !hasChanges()) return;
  if (conflict) return showConflict();
  let updates: SlideUpdates = [];
  const current = deck;
  // Reserve the host write from this gesture before serializing XML or recompressing the package.
  const task = writeArtifact(baseHash, () => {
    updates = current.pending();
    return current.export(updates);
  });
  saving = true;
  updateBar();
  let rejectedAsConflict = false;
  try {
    const result = await task;
    if (!result.hash) throw new Error('保存结果缺少文件版本，请重新打开演示稿核对');
    baseHash = result.hash;
    current.accept(updates);
    notify('已保存到演示稿');
  } catch (error) {
    rejectedAsConflict = errorCode(error) === 'conflict';
    if (!rejectedAsConflict) notify(errorCode(error) === 'needs_gesture'
      ? '保存操作需要重新确认，请再点一次保存'
      : error instanceof Error ? error.message : '保存失败，画布修改已保留');
  } finally {
    saving = false;
    if (rejectedAsConflict) showConflict();
    updateBar();
    reconcilePending();
  }
}

canvas.addEventListener('pointermove', event => {
  if (drag || editor || loading || saving) return;
  const target = hitTest(targets, event.clientX, event.clientY);
  if (target !== hovered) {
    hovered = target;
    updateOverlay();
  }
});
canvas.addEventListener('pointerleave', () => {
  hovered = undefined;
  updateOverlay();
});
canvas.addEventListener('click', event => {
  if (event.target === editor) return;
  const start = pickStart;
  pickStart = undefined;
  if (start && Math.hypot(event.clientX - start.x, event.clientY - start.y) > 4) return;
  if (suppressDragClick) {
    suppressDragClick = false;
    return;
  }
  if (loading || saving) return;
  const target = hitTest(targets, event.clientX, event.clientY);
  if (target !== selected) select(target);
});
canvas.addEventListener('dblclick', event => {
  if (event.target === editor) return;
  if (!canEdit()) return;
  const target = hitTest(targets, event.clientX, event.clientY);
  if (target && selected !== target) select(target);
  if (target) editText();
});
canvas.addEventListener('pointerdown', event => {
  pickStart = mode === 'annotate' ? { x: event.clientX, y: event.clientY } : undefined;
  beginDrag(event, hitTest(targets, event.clientX, event.clientY));
});
dragGrip.addEventListener('pointerdown', event => beginDrag(event, selected));
for (const handle of [canvas, dragGrip]) {
  handle.addEventListener('pointermove', moveDrag);
  handle.addEventListener('pointerup', () => endDrag(true));
  handle.addEventListener('pointercancel', () => endDrag(false));
  handle.addEventListener('lostpointercapture', () => endDrag(false));
}

function formatComment(target: Target) {
  const draft = commentInput.value.trim();
  return draft ? `${annotationPath(page, target)} ${draft.replace(/[\r\n]+/g, ' ')}` : '';
}

async function copyComment(line: string, automatic = false) {
  if (!line) {
    notify('请先填写批注意见');
    commentInput.focus();
    return;
  }
  try {
    await copyAnnotation(line);
    notify(automatic ? '无法回填，批注已复制到剪贴板' : '批注已复制到剪贴板');
  } catch {
    notify('无法写入剪贴板，批注已保留');
  }
}

byId('btnCopyComment').addEventListener('click', () => {
  if (selected && mode === 'annotate') void copyComment(formatComment(selected) || lastCommentLine);
});
byId('btnCopyLastComment').addEventListener('click', () => void copyComment(lastCommentLine));

comment.addEventListener('submit', async event => {
  event.preventDefault();
  const target = selected;
  if (!target || mode !== 'annotate' || commenting || loading || saving) return;
  const line = formatComment(target);
  if (!line) {
    notify('请先填写批注意见');
    commentInput.focus();
    return;
  }
  if (line === lastCommentLine && performance.now() - lastCommentAt < 350) return;
  commenting = true;
  lastCommentLine = line;
  lastCommentAt = performance.now();
  lastCommentText.textContent = line;
  lastCommentText.title = line;
  lastCommentBar.hidden = false;
  commentInput.value = '';
  confirmComment.disabled = true;
  try {
    if (!await appendAnnotation(line)) await copyComment(line, true);
  } finally {
    commenting = false;
    confirmComment.disabled = false;
  }
});

conflictDialog.addEventListener('close', () => {
  if (conflictDialog.returnValue === 'reload') void load();
  conflictDialog.returnValue = '';
});
annotateButton.addEventListener('click', () => changeMode('annotate'));
editButton.addEventListener('click', () => changeMode('edit'));
writeTextButton.addEventListener('click', editText);
undoButton.addEventListener('click', () => undoRedo(false));
redoButton.addEventListener('click', () => undoRedo(true));
saveButton.addEventListener('click', () => {
  finishEditing?.(true);
  endDrag(false);
  void save();
});
for (const [id, step] of [['btnZoomOut', -.15], ['btnZoomIn', .15]] as const) {
  byId(id).addEventListener('click', () => {
    zoom = Math.min(3, Math.max(.5, zoom + step));
    byId('zoomLabel').textContent = `${Math.round(zoom * 100)}%`;
    fit();
  });
}
document.addEventListener('keydown', event => {
  if (event.defaultPrevented || event.isComposing || conflictDialog.open) return;
  const key = event.key.toLowerCase();
  if ((event.metaKey || event.ctrlKey) && key === 's') {
    event.preventDefault();
    finishEditing?.(true);
    endDrag(false);
    void save();
  } else if ((event.metaKey || event.ctrlKey) && key === 'z' && !(event.target instanceof HTMLInputElement)
    && !(event.target instanceof HTMLTextAreaElement)) {
    event.preventDefault();
    undoRedo(event.shiftKey);
  } else if (key === 'escape' && !editor) {
    endDrag(false);
    select(undefined);
  }
});
viewport.addEventListener('scroll', updateOverlay, { passive: true });
const observer = new ResizeObserver(fit);
observer.observe(viewport);
observer.observe(rail);
let unsubscribe = window.space?.artifact.onChange(() => {
  changePending = true;
  reconcilePending();
});
const unsubscribeSave = window.space?.ui.onSave?.(() => {
  finishEditing?.(true);
  endDrag(false);
  void save();
});
window.addEventListener('pagehide', event => {
  if (event.persisted) return;
  unsubscribe?.();
  unsubscribe = undefined;
  unsubscribeSave?.();
  observer.disconnect();
  deck?.dispose();
});
void load();
