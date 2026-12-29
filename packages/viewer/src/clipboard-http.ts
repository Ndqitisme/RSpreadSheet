/**
 * `@rspreadsheet/viewer` — Non-secure HTTP, iframe & ShadowDOM-safe Clipboard Writer.
 *
 * Writes BOTH `text/html` and `text/plain` (preserving rows, columns, Vietnamese & CJK).
 * Uses `navigator.clipboard.write` in secure contexts and falls back synchronously to a
 * `document.body` offscreen `<textarea>` + capture `copy` listener + `document.execCommand('copy')`
 * on non-secure HTTP LAN hosts (e.g. `http://intranet.local`). Never silently swallows failures.
 * Licensed under MIT OR Apache-2.0.
 */

export interface ClipboardPayload {
  readonly tsv: string;
  readonly html: string;
}

export interface ClipboardWriteResult {
  readonly ok: boolean;
  readonly method: 'async-api' | 'exec-command' | 'none';
  readonly error?: unknown;
}

/**
 * Synchronous `document.execCommand('copy')` fallback writing both `text/html` and `text/plain`.
 * Must run synchronously inside a user gesture (click / Ctrl+C) on non-secure HTTP.
 */
export function writeClipboardSyncFallback(
  payload: ClipboardPayload,
  doc: Document = document,
): boolean {
  if (!doc || typeof doc.execCommand !== 'function' || !doc.body) {
    return false;
  }

  const prevFocus = doc.activeElement as HTMLElement | null;
  const textarea = doc.createElement('textarea');
  textarea.value = payload.tsv;
  textarea.setAttribute('readonly', '');
  textarea.style.cssText =
    'position:fixed;top:-9999px;left:-9999px;width:1px;height:1px;opacity:0;pointer-events:none;';

  let intercepted = false;
  const onCopy = (ev: ClipboardEvent): void => {
    if (!ev.clipboardData) return;
    ev.preventDefault();
    ev.stopImmediatePropagation?.();
    ev.clipboardData.setData('text/plain', payload.tsv);
    if (payload.html) {
      ev.clipboardData.setData('text/html', payload.html);
    }
    intercepted = true;
  };

  doc.addEventListener('copy', onCopy, { capture: true });
  doc.body.appendChild(textarea);
  let execOk = false;
  try {
    textarea.focus({ preventScroll: true });
    textarea.select();
    textarea.setSelectionRange(0, textarea.value.length);
    execOk = doc.execCommand('copy');
  } catch {
    execOk = false;
  } finally {
    doc.removeEventListener('copy', onCopy, { capture: true });
    textarea.remove();
    if (prevFocus && typeof prevFocus.focus === 'function') {
      try {
        prevFocus.focus({ preventScroll: true });
      } catch { // hygiene-ignore: HYG-EMPTY-CATCH -- khôi phục tiêu điểm DOM sau sao chép clipboard không được phá vỡ kết quả sao chép
        // Ignore focus restore failure on detached elements.
      }
    }
  }

  return execOk || intercepted;
}

/**
 * Writes `payload` (`tsv` + `html`) to the clipboard across HTTP LAN, HTTPS, iframe, and Shadow DOM.
 */
export async function writeClipboardPayload(
  payload: ClipboardPayload,
  doc: Document | undefined = typeof document !== 'undefined' ? document : undefined,
): Promise<ClipboardWriteResult> {
  const isSecure = typeof window === 'undefined' ? false : Boolean(window.isSecureContext);
  const clip = typeof navigator !== 'undefined' ? navigator.clipboard : undefined;

  // On non-secure HTTP (e.g. plain-HTTP LAN servers), invoke synchronous `execCommand('copy')` immediately
  // while the user gesture activation is still active (before any `await` drops activation!).
  if (!isSecure || !clip) {
    if (doc && writeClipboardSyncFallback(payload, doc)) {
      return { ok: true, method: 'exec-command' };
    }
    return {
      ok: false,
      method: 'none',
      error: new Error('Clipboard write unavailable in current context.'),
    };
  }

  // Secure context: try ClipboardItem (HTML + TSV), then writeText, then sync fallback.
  try {
    if (typeof clip.write === 'function' && typeof ClipboardItem !== 'undefined' && payload.html) {
      const item = new ClipboardItem({
        'text/plain': new Blob([payload.tsv], { type: 'text/plain' }),
        'text/html': new Blob([payload.html], { type: 'text/html' }),
      });
      await clip.write([item]);
      return { ok: true, method: 'async-api' };
    }
    if (typeof clip.writeText === 'function') {
      await clip.writeText(payload.tsv);
      return { ok: true, method: 'async-api' };
    }
  } catch (err) {
    if (doc && writeClipboardSyncFallback(payload, doc)) {
      return { ok: true, method: 'exec-command' };
    }
    return { ok: false, method: 'none', error: err };
  }

  if (doc && writeClipboardSyncFallback(payload, doc)) {
    return { ok: true, method: 'exec-command' };
  }
  return { ok: false, method: 'none', error: new Error('Clipboard write failed.') };
}
