/** Small helpers shared by the modules of the desktop user interface. */

export function uint8ToBase64(bytes) {
  const chunkSize = 0x8000;
  let binary = '';
  for (let i = 0; i < bytes.length; i += chunkSize) {
    const slice = bytes.subarray(i, Math.min(bytes.length, i + chunkSize));
    binary += String.fromCharCode(...slice);
  }
  return btoa(binary);
}

export function base64ToUint8(base64) {
  if (!base64) return new Uint8Array(0);
  const binary = atob(base64);
  const out = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i += 1) {
    out[i] = binary.charCodeAt(i);
  }
  return out;
}

export function tryDesktopProbe(probe, fallback = null) {
  try {
    return probe();
  } catch {
    return fallback;
  }
}

export async function tryAsyncBestEffort(task) {
  try {
    await task();
    return true;
  } catch {
    return false;
  }
}

export function setElementText(id, text) {
  const node = document.getElementById(id);
  if (node) node.textContent = text;
}

export function setSelectOptionText(selectId, value, text) {
  const sel = document.getElementById(selectId);
  const opt = sel?.querySelector?.(`option[value="${value}"]`);
  if (opt) opt.textContent = text;
}

export async function copyTextToClipboard(text) {
  const wroteNative = await tryAsyncBestEffort(async () => {
    if (typeof navigator === 'undefined' || typeof navigator.clipboard?.writeText !== 'function') {
      throw new Error('Clipboard API unavailable');
    }
    await navigator.clipboard.writeText(text);
  });
  if (wroteNative) return true;
  try {
    const ta = document.createElement('textarea');
    ta.value = text;
    ta.setAttribute('readonly', '');
    if (ta.style) {
      ta.style.position = 'fixed';
      ta.style.opacity = '0';
    }
    document.body?.appendChild?.(ta);
    ta.select?.();
    const copied = typeof document.execCommand === 'function' ? Boolean(document.execCommand('copy')) : false;
    ta.remove?.();
    return copied;
  } catch {
    return false;
  }
}

export function normalizeDesktopDisplayPath(raw) {
  const s = String(raw || '').trim();
  if (!s) return '';
  if (/^[\\/]{2}[?.][\\/]unc[\\/]/i.test(s)) {
    const tail = s.slice(8).replace(/^[\\/]+/, '').replace(/[\\/]+/g, '\\');
    return tail ? `\\\\${tail}` : '';
  }
  if (/^[\\/]{2}\?[\\/]/.test(s)) {
    return s.slice(4).replace(/[\\/]+/g, '\\');
  }
  if (/^[\\/]{2}[^?./\\]/.test(s)) {
    const tail = s.slice(2).replace(/^[\\/]+/, '').replace(/[\\/]+/g, '\\');
    return tail ? `\\\\${tail}` : '';
  }
  return s;
}
