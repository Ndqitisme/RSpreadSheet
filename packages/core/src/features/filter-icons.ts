/** The part of the filter popup that filters by the icons of conditional formats. Licensed under MIT OR Apache-2.0. */

import type { IconFilter } from '../backend.js';
import { iconsPicture } from '../rule-icons.js';
import type { FeatureHost } from './feature.js';

/** One button for each icon in the column, or `null` when it shows none. `done` runs after a choice. */
export function iconFilterPanel(host: FeatureHost, col: number, done: () => void): HTMLElement | null {
  const { backend, sheet } = host;
  const { icons, active } = backend.getColumnIcons?.(sheet, col) ?? { icons: [], active: null };
  if (!backend.setFilterIcon || icons.length === 0) return null;
  const title = host.say({ vi: 'Lọc theo biểu tượng ô', en: 'Filter by Cell Icon', zh: '按单元格图标筛选' });
  const panel = document.createElement('div');
  panel.className = 'rs-filter-color-panel';
  const heading = document.createElement('div');
  heading.className = 'rs-filter-color-heading';
  heading.textContent = title;
  const chips = document.createElement('div');
  chips.className = 'rs-filter-color-chips';
  panel.append(heading, chips);

  const choice = (item: IconFilter, className: string): HTMLButtonElement => {
    const button = document.createElement('button');
    button.type = 'button';
    button.className = className;
    button.dataset['filterIcon'] = `${item.set}:${item.icon ?? ''}`;
    // Cells without an icon are the same whatever the set.
    const pressed = active?.icon === item.icon && (item.icon === null || active.set === item.set);
    button.setAttribute('aria-pressed', String(pressed));
    button.addEventListener('click', () => {
      host.edit((b) => b.setFilterIcon!(sheet, col, item));
      done();
    });
    return button;
  };
  for (const item of icons) {
    if (item.icon === null) {
      const none = choice(item, 'rs-filter-color-text-btn');
      none.textContent = host.say({ vi: 'Không có biểu tượng', en: 'No Cell Icon', zh: '无单元格图标' });
      panel.append(none);
      continue;
    }
    const chip = choice(item, 'rs-filter-color-chip');
    chip.style.background = 'var(--rs-bg-surface)';
    chip.title = `${title}: ${item.icon + 1}/${item.set[0]}`;
    chip.setAttribute('aria-label', chip.title);
    chip.append(iconsPicture(item.set, [item.icon]));
    chips.append(chip);
  }
  return panel;
}
