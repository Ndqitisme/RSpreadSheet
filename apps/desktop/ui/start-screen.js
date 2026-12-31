import { listWorkbookTemplates, resolveLocalizedTemplateCopy } from './host.js';
import { normalizeDesktopDisplayPath } from './util.js';

/** Recent files and workbook templates of the start screen. */
export function createStartScreen({ l10n, locale, isBusy, openRecentFile, removeRecentFile, createFromTemplate }) {
  const recentListEl = document.getElementById('rs-recent-list');
  const recentEmptyEl = document.getElementById('rs-recent-empty');
  const templateGridEl = document.getElementById('rs-template-grid');

  function buildRecentFileIconSvg() {
    return '<svg xmlns="http://www.w3.org/2000/svg" width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M15 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V7Z"/><path d="M14 2v4a2 2 0 0 0 2 2h4M8 13h2M14 13h2M8 17h2M14 17h2"/></svg>';
  }

  function renderRecentFiles(recentFiles) {
    if (!recentListEl || !recentEmptyEl) return;
    recentListEl.innerHTML = '';
    if (recentFiles.length === 0) {
      recentListEl.hidden = true;
      recentEmptyEl.hidden = false;
      return;
    }
    recentListEl.hidden = false;
    recentEmptyEl.hidden = true;
    const m = l10n();

    for (const entry of recentFiles) {
      const cleanPath = normalizeDesktopDisplayPath(entry.path);
      const row = document.createElement('div');
      row.className = 'rs-recent-item';
      row.setAttribute?.('role', 'listitem');

      const openBtn = document.createElement('button');
      openBtn.type = 'button';
      openBtn.className = 'rs-recent-open-btn';
      openBtn.dataset.recentPath = cleanPath;
      openBtn.title = cleanPath;

      const iconWrap = document.createElement('span');
      iconWrap.className = 'rs-recent-file-icon';
      iconWrap.dataset.format = entry.formatBadge || 'XLSX';
      iconWrap.innerHTML = buildRecentFileIconSvg();

      const meta = document.createElement('span');
      meta.className = 'rs-recent-meta';

      const nameRow = document.createElement('span');
      nameRow.className = 'rs-recent-name-row';
      const nameSpan = document.createElement('span');
      nameSpan.className = 'rs-recent-name';
      nameSpan.textContent = entry.title || entry.path;
      const badgeSpan = document.createElement('span');
      badgeSpan.className = 'rs-recent-badge';
      badgeSpan.textContent = entry.formatBadge || 'XLSX';
      nameRow.append(nameSpan, badgeSpan);

      const folderSpan = document.createElement('span');
      folderSpan.className = 'rs-recent-folder';
      folderSpan.textContent = entry.folderDisplay || cleanPath;
      meta.append(nameRow, folderSpan);
      openBtn.append(iconWrap, meta);
      openBtn.addEventListener('click', () => {
        if (!isBusy()) void openRecentFile(cleanPath);
      });

      const removeBtn = document.createElement('button');
      removeBtn.type = 'button';
      removeBtn.className = 'rs-recent-remove-btn';
      const rmLabel = m.recentRemoveAria(entry.title || cleanPath);
      removeBtn.title = rmLabel;
      removeBtn.setAttribute?.('aria-label', rmLabel);
      removeBtn.innerHTML =
        '<svg xmlns="http://www.w3.org/2000/svg" width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M18 6 6 18M6 6l12 12"/></svg>';
      removeBtn.addEventListener('click', (ev) => {
        ev.stopPropagation();
        if (!isBusy()) void removeRecentFile(cleanPath);
      });

      row.append(openBtn, removeBtn);
      recentListEl.appendChild(row);
    }
  }

  function buildMiniGridTableElement(preview) {
    const cols = preview.columns || ['A', 'B', 'C'];
    const table = document.createElement('table');
    table.className = 'rs-mini-table';
    table.dataset.cols = String(cols.length);
    table.setAttribute?.('aria-hidden', 'true');
    if (preview.headerBg && table.style?.setProperty) {
      table.style.setProperty('--rs-tpl-header-bg', preview.headerBg);
    }

    const thead = document.createElement('thead');
    const htr = document.createElement('tr');
    const corner = document.createElement('th');
    corner.className = 'rs-mini-corner';
    htr.appendChild(corner);
    for (const colLetter of cols) {
      const th = document.createElement('th');
      th.className = 'rs-mini-col-hdr';
      th.textContent = colLetter;
      htr.appendChild(th);
    }
    thead.appendChild(htr);
    table.appendChild(thead);

    const tbody = document.createElement('tbody');
    const activeCell = preview.activeCell || null;
    (preview.rows || []).forEach((rowCellsSpec, rIdx) => {
      const tr = document.createElement('tr');
      const rth = document.createElement('th');
      rth.className = 'rs-mini-row-hdr';
      rth.textContent = String(rIdx + 1);
      tr.appendChild(rth);

      let logicalCol = 0;
      for (const cellSpec of rowCellsSpec) {
        const td = document.createElement('td');
        td.className = 'rs-mini-cell';
        if (cellSpec.span && cellSpec.span > 1) {
          td.colSpan = cellSpec.span;
          td.setAttribute?.('colspan', String(cellSpec.span));
        }
        if (cellSpec.align) td.dataset.align = cellSpec.align;
        if (cellSpec.tone) td.dataset.tone = cellSpec.tone;
        td.textContent = resolveLocalizedTemplateCopy(cellSpec.text, locale());
        if (activeCell && activeCell[0] === rIdx && activeCell[1] === logicalCol) {
          td.dataset.activeCell = 'true';
          const handle = document.createElement('span');
          handle.className = 'rs-mini-fill-handle';
          td.appendChild(handle);
        }
        tr.appendChild(td);
        logicalCol += cellSpec.span || 1;
      }
      tbody.appendChild(tr);
    });
    table.appendChild(tbody);
    return table;
  }

  function renderTemplateGallery() {
    if (!templateGridEl) return;
    templateGridEl.innerHTML = '';
    const catalog = listWorkbookTemplates();
    for (const spec of catalog) {
      const card = document.createElement('button');
      card.type = 'button';
      card.id = `rs-template-card-${spec.id}`;
      card.className = 'rs-template-card';
      card.dataset.templateId = spec.id;
      card.setAttribute?.('role', 'listitem');

      const frame = document.createElement('div');
      frame.className = 'rs-template-preview-frame';
      if (spec.preview?.featuredBlankFrame) {
        frame.dataset.featured = 'true';
      }
      const sheetBox = document.createElement('div');
      sheetBox.className = 'rs-mini-sheet';
      sheetBox.appendChild(buildMiniGridTableElement(spec.preview || { columns: ['A', 'B', 'C'], rows: [] }));
      frame.appendChild(sheetBox);

      const caption = document.createElement('div');
      caption.className = 'rs-template-caption';
      const nameEl = document.createElement('span');
      nameEl.className = 'rs-template-name';
      const localizedName = resolveLocalizedTemplateCopy(spec.name, locale());
      nameEl.textContent = localizedName;
      const subEl = document.createElement('span');
      subEl.className = 'rs-template-sub';
      subEl.textContent = resolveLocalizedTemplateCopy(spec.subtitle, locale());
      caption.append(nameEl, subEl);

      card.setAttribute?.('aria-label', localizedName);
      card.append(frame, caption);
      card.addEventListener('click', () => {
        if (!isBusy()) void createFromTemplate(spec.id);
      });
      templateGridEl.appendChild(card);
    }
  }

  templateGridEl?.addEventListener('keydown', (ev) => {
    const cards = Array.from(templateGridEl.querySelectorAll?.('.rs-template-card') || []);
    if (cards.length === 0) return;
    const curIdx = cards.indexOf(document.activeElement);
    if (curIdx < 0) return;
    const firstTop = cards[0]?.getBoundingClientRect?.()?.top ?? 0;
    let cols = 0;
    for (const c of cards) {
      const top = c.getBoundingClientRect?.()?.top ?? 0;
      if (Math.abs(top - firstTop) <= 4) cols += 1;
      else break;
    }
    const stepCols = Math.max(1, cols);
    let nextIdx = curIdx;
    if (ev.key === 'ArrowRight') nextIdx = Math.min(cards.length - 1, curIdx + 1);
    else if (ev.key === 'ArrowLeft') nextIdx = Math.max(0, curIdx - 1);
    else if (ev.key === 'ArrowDown') nextIdx = Math.min(cards.length - 1, curIdx + stepCols);
    else if (ev.key === 'ArrowUp') nextIdx = Math.max(0, curIdx - stepCols);
    else if (ev.key === 'Home') nextIdx = 0;
    else if (ev.key === 'End') nextIdx = cards.length - 1;
    else return;
    ev.preventDefault();
    cards[nextIdx]?.focus?.();
  });

  return { renderRecentFiles, renderTemplateGallery };
}
