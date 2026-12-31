/**
 * The form dialog every command uses. Licensed under MIT OR Apache-2.0.
 */

import { renderIconSvg } from '@rspreadsheet/theme';

export interface DialogButtons {
  readonly close: string;
  readonly cancel: string;
  readonly ok: string;
}

export type RefEditMode = 'cell' | 'range' | 'formula-range';

export interface DialogSpec {
  readonly title: string;
  /** Keep a trailing `…` verbatim (for user-supplied titles rather than menu labels). */
  readonly literalTitle?: boolean;
  readonly okLabel?: string;
  readonly widthPx?: number;
  /** Docks the dialog to the right side of the workspace without blocking worksheet clicks. */
  readonly dock?: 'right';
  /** Optional CSS selector inside dialog body to receive initial focus on open. */
  readonly initialFocusSelector?: string;
  /** Optional cleanup hook invoked whenever the dialog closes (OK, Cancel, Escape, or X). */
  readonly onDispose?: () => void;
  /** Adds the fields. Called once, before the dialog is shown. */
  build(form: DialogForm): void;
  /**
   * Runs on OK or Enter. A returned text says what to correct and keeps the dialog open, as does an
   * exception; otherwise the dialog closes.
   */
  submit(): string | void | Promise<string | void>;
  /** Runs when the user leaves without OK. `false` leaves out the Cancel button. */
  readonly cancel?: false | (() => void);
  /** A second action, shown on the left. The dialog closes after it succeeds. */
  readonly secondary?: { readonly label: string; run(): void | Promise<void> };
}

type Choice = readonly [value: string, label: string];

/** Fields are returned as plain elements: read `value` or `checked` from them. */
export class DialogForm {
  constructor(readonly body: HTMLElement) {}

  private field<T extends HTMLElement>(label: string, control: T): T {
    const wrap = document.createElement('label');
    wrap.className = 'rs-field';
    const caption = document.createElement('span');
    caption.textContent = label;
    wrap.append(caption, control);
    this.body.append(wrap);
    return control;
  }

  text(label: string, value = '', maxLength?: number): HTMLInputElement {
    const input = document.createElement('input');
    input.type = 'text';
    input.className = 'rs-input';
    input.value = value;
    if (maxLength) input.maxLength = maxLength;
    return this.field(label, input);
  }

  /** Cell or range address input (`RefEdit`) allowing direct click/drag selection on the worksheet grid. */
  range(
    label: string,
    value = '',
    options: { readonly mode?: RefEditMode; readonly sheetPrefix?: string } = {},
  ): HTMLInputElement {
    const wrap = document.createElement('div');
    wrap.className = 'rs-ref-edit-wrap';
    const input = document.createElement('input');
    input.type = 'text';
    input.className = 'rs-input';
    input.value = value;
    input.dataset['rsRefEdit'] = options.mode ?? 'range';
    if (options.sheetPrefix) {
      input.dataset['rsRefSheet'] = options.sheetPrefix;
    }
    const badge = document.createElement('i');
    badge.className = 'rs-ref-edit-badge';
    badge.setAttribute('aria-hidden', 'true');
    badge.innerHTML = renderIconSvg('table', { size: 13 });
    input.addEventListener('focus', () => {
      let cur: HTMLElement | null = input.parentElement;
      while (cur && !cur.classList?.contains('rs-modal-scrim')) {
        cur = cur.parentElement;
      }
      if (cur) {
        cur.dataset['refPicking'] = 'true';
      }
    });
    wrap.append(input, badge);
    this.field(label, wrap);
    return input;
  }

  multiline(label: string, value = '', rows = 4): HTMLTextAreaElement {
    const input = document.createElement('textarea');
    input.className = 'rs-input rs-textarea';
    input.rows = rows;
    input.value = value;
    return this.field(label, input);
  }

  select(label: string, options: readonly Choice[], value?: string): HTMLSelectElement {
    const select = document.createElement('select');
    select.className = 'rs-select';
    for (const [id, text] of options) {
      const opt = document.createElement('option');
      opt.value = id;
      opt.textContent = text;
      if (id === value) opt.selected = true;
      select.append(opt);
    }
    if (value !== undefined) {
      select.value = value;
    }
    return this.field(label, select);
  }

  color(label: string, value: string): HTMLInputElement {
    const input = document.createElement('input');
    input.type = 'color';
    input.className = 'rs-input rs-input-color';
    input.value = value;
    return this.field(label, input);
  }

  check(label: string, checked = false): HTMLInputElement {
    return this.toggle('checkbox', label, checked);
  }

  /** One choice out of a few, all visible. */
  choice(legend: string, options: readonly Choice[], value: string): { readonly value: string; onChange(run: () => void): void } {
    const group = document.createElement('fieldset');
    group.className = 'rs-choice';
    const title = document.createElement('legend');
    title.textContent = legend;
    group.append(title);
    this.body.append(group);
    const inner = new DialogForm(group);
    const name = `rs-choice-${this.body.querySelectorAll('fieldset').length}`;
    const inputs = options.map(([id, text]) => {
      const input = inner.toggle('radio', text, id === value);
      input.name = name;
      input.value = id;
      return input;
    });
    return {
      get value() {
        return inputs.find((input) => input.checked)?.value ?? value;
      },
      onChange: (run) => group.addEventListener('change', run),
    };
  }

  note(text: string): HTMLParagraphElement {
    const note = document.createElement('p');
    note.className = 'rs-dialog-note';
    note.textContent = text;
    this.body.append(note);
    return note;
  }

  /** Fields side by side. */
  row(build: (form: DialogForm) => void): HTMLElement {
    const row = document.createElement('div');
    row.className = 'rs-field-row';
    this.body.append(row);
    build(new DialogForm(row));
    return row;
  }

  /** Fields that `clear` removes, to be added again when the answers above them change. */
  group(): { readonly form: DialogForm; readonly element: HTMLElement; clear(): void } {
    const element = document.createElement('div');
    element.className = 'rs-dialog-form rs-dialog-section';
    this.body.append(element);
    return { form: new DialogForm(element), element, clear: () => element.replaceChildren() };
  }

  /** A button among the fields. */
  button(label: string, run: () => void): HTMLButtonElement {
    const button = document.createElement('button');
    button.type = 'button';
    button.className = 'rs-btn rs-btn-secondary';
    button.textContent = label;
    button.addEventListener('click', run);
    this.body.append(button);
    return button;
  }

  /** A small table. `head` may hold controls. */
  table(head: readonly (string | HTMLElement)[], rows: readonly (readonly string[])[]): HTMLTableElement {
    const wrap = document.createElement('div');
    wrap.className = 'rs-dialog-table';
    const table = document.createElement('table');
    const titles = table.createTHead().insertRow();
    for (const title of head) {
      const cell = document.createElement('th');
      cell.append(title);
      titles.append(cell);
    }
    const body = table.createTBody();
    for (const row of rows) {
      const line = body.insertRow();
      for (const i of head.keys()) line.insertCell().textContent = row[i] ?? '';
    }
    wrap.append(table);
    this.body.append(wrap);
    return table;
  }

  /** Fields that depend on others: `build` runs again each time the returned function is called. */
  section(build: (form: DialogForm) => void): () => void {
    const part = document.createElement('div');
    part.className = 'rs-dialog-section';
    this.body.append(part);
    const redraw = (): void => {
      part.replaceChildren();
      build(new DialogForm(part));
    };
    redraw();
    return redraw;
  }

  /** Fields the user opens when needed. */
  fold(label: string, open: boolean, build: (form: DialogForm) => void): void {
    const fold = document.createElement('details');
    fold.className = 'rs-dialog-fold';
    fold.open = open;
    const caption = document.createElement('summary');
    caption.textContent = label;
    const part = document.createElement('div');
    part.className = 'rs-dialog-section';
    fold.append(caption, part);
    this.body.append(fold);
    build(new DialogForm(part));
  }

  private toggle(type: 'checkbox' | 'radio', label: string, checked: boolean): HTMLInputElement {
    const wrap = document.createElement('label');
    wrap.className = 'rs-check';
    const input = document.createElement('input');
    input.type = type;
    input.checked = checked;
    const caption = document.createElement('span');
    caption.textContent = label;
    wrap.append(input, caption);
    this.body.append(wrap);
    return input;
  }
}

/** Shows the dialog in `layer`. `close(true)` gives the focus back to where it was. */
export function showDialog(
  layer: HTMLElement,
  spec: DialogSpec,
  buttons: DialogButtons,
  close: (restoreFocus: boolean) => void,
  describeError: (error: unknown) => string,
): void {
  const button = (className: string, label: string, run: () => void): HTMLButtonElement => {
    const el = document.createElement('button');
    el.type = 'button';
    el.className = `rs-btn ${className}`;
    el.textContent = label;
    el.addEventListener('click', run);
    return el;
  };

  let disposed = false;
  const finishClose = (restoreFocus: boolean): void => {
    if (!disposed) {
      disposed = true;
      spec.onDispose?.();
    }
    close(restoreFocus);
  };

  const cancel = (): void => {
    finishClose(true);
    if (spec.cancel) spec.cancel();
  };

  const scrim = document.createElement('div');
  scrim.className = 'rs-modal-scrim';
  if (spec.dock === 'right') {
    scrim.dataset['dock'] = 'right';
  }
  const dialog = document.createElement('div');
  dialog.className = 'rs-dialog';
  dialog.style.width = `min(${spec.widthPx ?? 420}px, 100%)`;
  dialog.setAttribute('role', 'dialog');
  // Safari gives no focus to a clicked checkbox or button: it goes to the dialog, where Enter and Escape are heard.
  dialog.tabIndex = -1;
  dialog.setAttribute('aria-modal', spec.dock === 'right' ? 'false' : 'true');
  // A menu label ends in … because it opens a dialog; the dialog's own title does not.
  const heading = spec.literalTitle ? spec.title : spec.title.replace(/…$/, '');
  dialog.setAttribute('aria-label', heading);

  const head = document.createElement('div');
  head.className = 'rs-dialog-head';
  const title = document.createElement('span');
  title.textContent = heading;
  const closeX = button('', '', cancel);
  closeX.title = buttons.close;
  closeX.setAttribute('aria-label', buttons.close);
  closeX.innerHTML = renderIconSvg('x', { size: 16 });
  head.append(title, closeX);

  const body = document.createElement('div');
  body.className = 'rs-dialog-body rs-dialog-form';
  spec.build(new DialogForm(body));

  const problem = document.createElement('div');
  problem.className = 'rs-dialog-error';
  problem.setAttribute('role', 'alert');
  problem.hidden = true;

  const ok = button('rs-btn-primary', spec.okLabel ?? buttons.ok, () => void submit());
  const submit = async (): Promise<void> => {
    if (ok.disabled) return;
    ok.disabled = true;
    problem.hidden = true;
    let toCorrect: string | void;
    try {
      toCorrect = await spec.submit();
    } catch (error) {
      toCorrect = describeError(error);
    }
    ok.disabled = false;
    if (!toCorrect) {
      // The command may have opened another dialog in place of this one.
      if (scrim.isConnected) finishClose(true);
      return;
    }
    problem.textContent = toCorrect;
    problem.hidden = false;
    problem.scrollIntoView({ block: 'nearest' });
  };

  const foot = document.createElement('div');
  foot.className = 'rs-dialog-foot';
  if (spec.secondary) {
    const { label, run } = spec.secondary;
    const second = button('rs-btn-secondary rs-dialog-secondary', label, () => {
      void (async () => {
        if (second.disabled) return;
        second.disabled = true;
        problem.hidden = true;
        try {
          await run();
          if (scrim.isConnected) finishClose(true);
        } catch (error) {
          second.disabled = false;
          problem.textContent = describeError(error);
          problem.hidden = false;
          problem.scrollIntoView({ block: 'nearest' });
        }
      })();
    });
    foot.append(second);
  }
  if (spec.cancel !== false) foot.append(button('rs-btn-secondary', buttons.cancel, cancel));
  foot.append(ok);

  dialog.addEventListener('keydown', (event) => {
    event.stopPropagation();
    if (event.key === 'Escape') {
      event.preventDefault();
      cancel();
    } else if (event.key === 'Enter' && !event.isComposing && (event.target === dialog || (event.target as Element).matches('input, select'))) {
      event.preventDefault();
      void submit();
    } else if (event.key === 'Tab') {
      const stops = Array.from(dialog.querySelectorAll<HTMLElement>('button, input, select, textarea, summary')).filter(
        (el) => !(el as HTMLButtonElement).disabled && el.offsetParent !== null,
      );
      const edge = event.shiftKey ? stops[0] : stops.at(-1);
      if (event.target === edge || (event.shiftKey && event.target === dialog)) {
        event.preventDefault();
        (event.shiftKey ? stops[atEdgeIdx(stops, !event.shiftKey)] : stops[0])?.focus();
      }
    }
  });

  const syncRefPickingState = (target: EventTarget | null): void => {
    const el = target as HTMLElement | null;
    if (el && typeof el.dataset === 'object' && el.dataset['rsRefEdit']) {
      scrim.dataset['refPicking'] = 'true';
    } else if (el && dialog.contains(el)) {
      delete scrim.dataset['refPicking'];
    }
  };
  dialog.addEventListener('focusin', (ev) => syncRefPickingState(ev.target));

  dialog.append(head, body, problem, foot);
  scrim.append(dialog);
  layer.append(scrim);
  const preferredFocus = spec.initialFocusSelector
    ? body.querySelector<HTMLElement>(spec.initialFocusSelector)
    : null;
  const firstFocus =
    preferredFocus ??
    body.querySelector<HTMLElement>('input, select, textarea') ??
    body.querySelector<HTMLElement>('input') ??
    body.querySelector<HTMLElement>('select') ??
    ok;
  firstFocus.focus({ preventScroll: true });
  syncRefPickingState(firstFocus);
}

function atEdgeIdx(stops: readonly HTMLElement[], last: boolean): number {
  return last ? Math.max(0, stops.length - 1) : 0;
}
