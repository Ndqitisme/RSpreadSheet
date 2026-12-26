/**
 * The form dialog every command uses. Licensed under MIT OR Apache-2.0.
 */

import { renderIconSvg } from '@rspreadsheet/theme';

export interface DialogButtons {
  readonly close: string;
  readonly cancel: string;
  readonly ok: string;
}

export interface DialogSpec {
  readonly title: string;
  readonly okLabel?: string;
  readonly widthPx?: number;
  /** Adds the fields. Called once, before the dialog is shown. */
  build(form: DialogForm): void;
  /**
   * Runs on OK or Enter. A returned text says what to correct and keeps the dialog open, as does an
   * exception; otherwise the dialog closes.
   */
  submit(): string | void | Promise<string | void>;
  /** A second action, shown on the left. The dialog closes after it. */
  readonly secondary?: { readonly label: string; run(): void };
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
    for (const [id, text] of options) select.append(new Option(text, id, false, id === value));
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

  const scrim = document.createElement('div');
  scrim.className = 'rs-modal-scrim';
  const dialog = document.createElement('div');
  dialog.className = 'rs-dialog';
  dialog.style.width = `min(${spec.widthPx ?? 420}px, 100%)`;
  dialog.setAttribute('role', 'dialog');
  dialog.setAttribute('aria-modal', 'true');
  dialog.setAttribute('aria-label', spec.title);

  const head = document.createElement('div');
  head.className = 'rs-dialog-head';
  const title = document.createElement('span');
  title.textContent = spec.title;
  const closeX = button('', '', () => close(true));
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
      if (scrim.isConnected) close(true);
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
      close(true);
      run();
    });
    foot.append(second);
  }
  foot.append(button('rs-btn-secondary', buttons.cancel, () => close(true)), ok);

  dialog.addEventListener('keydown', (event) => {
    event.stopPropagation();
    if (event.key === 'Escape') {
      event.preventDefault();
      close(true);
    } else if (event.key === 'Enter' && !event.isComposing && (event.target as Element).matches('input, select')) {
      event.preventDefault();
      void submit();
    } else if (event.key === 'Tab') {
      const stops = Array.from(dialog.querySelectorAll<HTMLElement>('button, input, select, textarea')).filter(
        (el) => !(el as HTMLButtonElement).disabled && el.offsetParent !== null,
      );
      const edge = event.shiftKey ? stops[0] : stops.at(-1);
      if (event.target === edge) {
        event.preventDefault();
        (event.shiftKey ? stops.at(-1) : stops[0])?.focus();
      }
    }
  });

  dialog.append(head, body, problem, foot);
  scrim.append(dialog);
  layer.append(scrim);
  (body.querySelector<HTMLElement>('input, select, textarea') ?? ok).focus({ preventScroll: true });
}
