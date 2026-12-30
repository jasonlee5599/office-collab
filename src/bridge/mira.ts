export interface ArtifactInfo {
  name: string;
  size: number;
  hash: string;
  mode?: 'view' | 'edit';
}

interface Space {
  artifact: {
    meta(): ArtifactInfo | null;
    info(): Promise<ArtifactInfo>;
    read(offset: number, length: number): Promise<{ base64: string }>;
    writeBegin(): Promise<{ writeId: string }>;
    writeChunk(writeId: string, offset: number, base64: string): Promise<unknown>;
    commit(options: { writeId: string; baseHash: string }): Promise<{ hash: string }>;
    onChange(callback: () => void): () => void;
  };
  ui: {
    fillComposer?(text: string, options: { mode: 'append' }): void | Promise<void | { ok: boolean; code?: string }>;
    toast?(text: string): void;
    dirty?(dirty: boolean): void;
    onSave?(callback: () => void): () => void;
  };
}

declare global {
  interface Window {
    space?: Space;
  }
}

const CHUNK = 512 * 1024;

export function errorCode(error: unknown): string {
  return typeof error === 'object' && error !== null && 'code' in error ? String(error.code) : '';
}

export function hostMode() {
  return window.space?.artifact.meta()?.mode === 'edit' ? 'edit' : 'view';
}

export async function currentInfo(): Promise<ArtifactInfo> {
  const artifact = window.space?.artifact;
  if (!artifact) throw new Error('请在文件标签页中打开 PowerPoint 演示稿');
  const info = await artifact.info();
  if (!info.hash || !Number.isSafeInteger(info.size) || info.size < 1) {
    throw new Error('文件为空或宿主未返回文件版本');
  }
  return { ...info, name: info.name || artifact.meta()?.name || '演示稿.pptx' };
}

export async function readArtifact() {
  const artifact = window.space?.artifact;
  if (!artifact) throw new Error('请在文件标签页中打开 PowerPoint 演示稿');
  // The SDK is injected before the bootstrap message that supplies the file handle.
  for (let attempt = 0; attempt < 40 && !artifact.meta(); attempt++) {
    await new Promise<void>(resolve => window.setTimeout(resolve, 100));
  }
  if (!artifact.meta()) throw new Error('宿主未提供文件句柄，请重新打开标签页');
  for (let attempt = 0; attempt < 3; attempt++) {
    const info = await currentInfo();
    const bytes = new Uint8Array(info.size);
    let complete = true;
    for (let offset = 0; offset < bytes.length; offset += 4 * CHUNK) {
      const reads = [];
      for (let start = offset; start < Math.min(offset + 4 * CHUNK, bytes.length); start += CHUNK) {
        const length = Math.min(CHUNK, bytes.length - start);
        reads.push(artifact.read(start, length).then(({ base64 }) => {
          const raw = atob(base64);
          if (raw.length !== length) {
            complete = false;
            return;
          }
          for (let index = 0; index < raw.length; index++) bytes[start + index] = raw.charCodeAt(index);
        }));
      }
      await Promise.all(reads);
      if (!complete) break;
    }
    if (complete && (await currentInfo()).hash === info.hash) return { info, bytes };
  }
  throw new Error('文件仍在更新，请稍后重试');
}

export async function writeArtifact(baseHash: string, exportBytes: () => Promise<Uint8Array>) {
  const artifact = window.space!.artifact;
  const { writeId } = await artifact.writeBegin();
  if (!writeId) throw new Error('宿主未返回写入会话');
  const bytes = await exportBytes();
  for (let offset = 0; offset < bytes.length; offset += CHUNK) {
    const chunk = bytes.subarray(offset, offset + CHUNK);
    let binary = '';
    for (let start = 0; start < chunk.length; start += 8192) {
      binary += String.fromCharCode(...chunk.subarray(start, start + 8192));
    }
    await artifact.writeChunk(writeId, offset, btoa(binary));
  }
  return artifact.commit({ writeId, baseHash });
}

export async function appendAnnotation(line: string): Promise<boolean> {
  const ui = window.space?.ui;
  if (!ui?.fillComposer) return false;
  try {
    const result = await ui.fillComposer(line, { mode: 'append' });
    // Mira 0.0.941+ answers { ok: false, code } when nothing was filled in; older versions acknowledge nothing.
    return !(result && result.ok === false);
  } catch {
    return false;
  }
}

export async function copyAnnotation(line: string) {
  const policy = (document as Document & { featurePolicy?: { allowsFeature(name: string): boolean } }).featurePolicy;
  if (navigator.clipboard && policy?.allowsFeature('clipboard-write') !== false) {
    try {
      await navigator.clipboard.writeText(line);
      return;
    } catch {
      // Sandboxed viewer frames may block the async Clipboard API.
    }
  }
  const focus = document.activeElement;
  const field = document.createElement('textarea');
  field.value = line;
  field.readOnly = true;
  field.tabIndex = -1;
  Object.assign(field.style, { position: 'fixed', top: '0', left: '0', opacity: '0' });
  document.body.append(field);
  try {
    field.select();
    if (!document.execCommand('copy')) throw new Error('无法写入剪贴板');
  } finally {
    field.remove();
    if (focus instanceof HTMLElement) focus.focus({ preventScroll: true });
  }
}
