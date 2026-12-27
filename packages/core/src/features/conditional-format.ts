/** Conditional formatting: a new rule, the rules of the sheet, and clearing. Licensed under MIT OR Apache-2.0. */

import { renderIconSvg } from '@rspreadsheet/theme';
import type { ConditionalFormat } from '../rules.js';
import type { Feature, FeatureHost, Localized } from './feature.js';
import { describeRule, openRuleDialog, ruleSample } from './format-rule.js';
import { formatRanges, selectedRanges } from './ranges.js';

function newRule(host: FeatureHost, done?: () => void): void {
  openRuleDialog(host, { ranges: selectedRanges(host), at: host.activeCell }, done);
}

/** Lists the rules of the sheet. Each change applies at once and is one Undo step. */
function openRuleManager(host: FeatureHost): void {
  const { sheet, backend } = host;
  const reopen = (): void => openRuleManager(host);

  host.openDialog({
    title: host.say(manageRules.label),
    okLabel: host.messages.close,
    widthPx: 760,
    build: (form) => {
      const redraw = form.section((part) => {
        const rules = backend.listConditionalFormats!(sheet, host.activeCell);
        part.note(
          rules.length > 0
            ? host.say({
                vi: 'Quy tắc ở trên được ưu tiên hơn quy tắc ở dưới. Thay đổi được áp dụng ngay.',
                en: 'A rule takes precedence over the ones below it. Changes apply immediately.',
                zh: '上方规则优先于下方规则，更改将立即生效。',
              })
            : host.say({
                vi: 'Chọn vùng ô, sau đó bấm "Quy tắc mới" để hiển thị quy tắc tại đây.',
                en: 'Select cells, then click "New rule" to show the rule here.',
                zh: '选择单元格区域，然后点击“新建规则”在此显示规则。',
              }),
        );
        const list = document.createElement('div');
        list.className = 'rs-rule-list';
        list.append(...rules.map((rule, i) => ruleRow(host, rules, rule, i, update, reopen)));
        const add = commandButton(host.say({ vi: 'Quy tắc mới', en: 'New rule', zh: '新建规则' }), () => newRule(host, reopen));
        part.body.append(list, add);
      });
      /** Applies a change, then gives the focus back to the button used. */
      function update(change: () => void, id: string, command: string): void {
        host.edit(change);
        redraw();
        const next = form.body.querySelector<HTMLElement>(`[data-rule="${id}"] [data-command="${command}"]:enabled`);
        (next ?? form.body.querySelector<HTMLElement>('button:enabled'))?.focus();
      }
    },
    submit: () => undefined,
    cancel: false,
  });
}

function commandButton(label: string, run: () => void, icon?: { readonly svg: string; readonly name: string }): HTMLButtonElement {
  const button = document.createElement('button');
  button.type = 'button';
  button.className = `rs-btn ${icon ? '' : 'rs-btn-secondary'}`;
  if (icon) {
    button.innerHTML = icon.svg;
    button.title = label;
    button.setAttribute('aria-label', label);
    button.dataset['command'] = icon.name;
  } else {
    button.textContent = label;
  }
  button.addEventListener('click', run);
  return button;
}

function ruleRow(
  host: FeatureHost,
  rules: readonly ConditionalFormat[],
  rule: ConditionalFormat,
  index: number,
  update: (change: () => void, id: string, command: string) => void,
  reopen: () => void,
): HTMLElement {
  const { sheet, backend } = host;
  const { id } = rule;
  const move = (name: string, label: Localized, to: number): HTMLButtonElement => {
    const button = commandButton(
      host.say(label),
      () => {
        const ids = rules.map((r) => r.id);
        ids.splice(to, 0, ...ids.splice(index, 1));
        update(() => backend.orderConditionalFormats!(sheet, ids), id, name);
      },
      { svg: renderIconSvg('chevron-down', { size: 16 }), name },
    );
    button.disabled = to < 0 || to >= rules.length;
    return button;
  };

  const text = document.createElement('div');
  text.className = 'rs-rule-text';
  const what = document.createElement('strong');
  what.textContent = describeRule(host, rule);
  const where = document.createElement('span');
  where.textContent = formatRanges(rule.ranges, host.locale);
  text.append(what, where);
  text.title = `${what.textContent}\n${where.textContent}`;

  const row = document.createElement('div');
  row.className = 'rs-rule-row';
  row.dataset['rule'] = id;
  row.append(
    move('up', { vi: 'Chuyển lên', en: 'Move up', zh: '上移' }, index - 1),
    move('down', { vi: 'Chuyển xuống', en: 'Move down', zh: '下移' }, index + 1),
    text,
    ruleSample(rule),
  );

  const stop = document.createElement('label');
  stop.className = 'rs-check';
  // Colour scales, data bars and icon sets do not have the option.
  if ('style' in rule) {
    const box = document.createElement('input');
    box.type = 'checkbox';
    box.checked = rule.stopIfTrue;
    box.dataset['command'] = 'stop';
    box.addEventListener('change', () =>
      update(
        () => backend.setConditionalFormat!(sheet, id, rule.ranges, { ...rule, stopIfTrue: box.checked }, rule.at),
        id,
        'stop',
      ),
    );
    stop.append(box, host.say({ vi: 'Dừng nếu đúng', en: 'Stop if true', zh: '如果为真则停止' }));
  }
  row.append(
    stop,
    commandButton(host.say({ vi: 'Sửa', en: 'Edit', zh: '编辑' }), () => openRuleDialog(host, rule, reopen)),
    commandButton(
      host.say({ vi: 'Xóa', en: 'Delete', zh: '删除' }),
      () => update(() => backend.removeConditionalFormat!(sheet, id), id, 'delete'),
      { svg: renderIconSvg('delete', { size: 16 }), name: 'delete' },
    ),
  );
  return row;
}

const isSupported: Feature['isSupported'] = (backend) => Boolean(backend.setConditionalFormat);

export const newFormatRule: Feature = {
  id: 'conditional-format',
  label: { vi: 'Định dạng có điều kiện…', en: 'Conditional Formatting…', zh: '条件格式…' },
  icon: 'rule-format',
  menu: 'format',
  edits: true,
  isSupported,
  isEnabled: (host) => host.selections.length > 0,
  run: (host) => newRule(host),
};

export const manageRules: Feature = {
  id: 'conditional-format-rules',
  label: { vi: 'Quản lý quy tắc định dạng…', en: 'Manage Formatting Rules…', zh: '管理格式规则…' },
  icon: 'settings',
  menu: 'format',
  edits: true,
  isSupported,
  run: openRuleManager,
};

export const clearFormatRules: Feature = {
  id: 'conditional-format-clear',
  label: { vi: 'Xóa định dạng có điều kiện', en: 'Clear Conditional Formatting', zh: '清除条件格式' },
  icon: 'delete',
  menu: 'format',
  edits: true,
  isSupported,
  isEnabled: (host) => host.selections.length > 0,
  run: (host) => {
    const ranges = selectedRanges(host);
    host.edit((b) => b.clearConditionalFormats!(host.sheet, ranges));
  },
};
