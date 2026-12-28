import type { Change } from './patcher';

interface Step {
  slide: number;
  changes: Change[];
}

export class History {
  private past: Step[] = [];
  private future: Step[] = [];

  get canUndo() { return this.past.length > 0; }
  get canRedo() { return this.future.length > 0; }

  record(slide: number, changes: Change[]) {
    if (!changes.length) return;
    for (const change of changes) change.apply();
    this.past.push({ slide, changes });
    if (this.past.length > 50) this.past.shift();
    this.future = [];
  }

  undo() {
    const step = this.past.pop();
    if (!step) return;
    for (const change of [...step.changes].reverse()) change.revert();
    this.future.push(step);
    return step.slide;
  }

  redo() {
    const step = this.future.pop();
    if (!step) return;
    for (const change of step.changes) change.apply();
    this.past.push(step);
    return step.slide;
  }
}
