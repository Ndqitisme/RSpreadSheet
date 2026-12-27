/** What the user is asked when an entry breaks a validation rule. Licensed under MIT OR Apache-2.0. */

import type { ValidationAlert } from '../rules.js';
import type { DialogSpec } from './dialog.js';
import type { FeatureHost } from './feature.js';

const NO_MATCH = {
  vi: 'Giá trị này không khớp với quy tắc xác thực dữ liệu của ô.',
  en: 'This value does not match the data validation rule of the cell.',
  zh: '此值与该单元格定义的数据验证限制不匹配。',
};

export function validationAlertDialog(
  host: FeatureHost,
  alert: ValidationAlert,
  answers: { accept(): void; cancel(): void; retry(): void },
): DialogSpec {
  return {
    title: alert.title || host.say({ vi: 'Xác thực dữ liệu', en: 'Data validation', zh: '数据验证' }),
    literalTitle: true,
    widthPx: 380,
    build: (form) => {
      form.note(alert.message || host.say(NO_MATCH)).style.color = 'inherit';
      if (alert.style === 'warning') {
        form.note(host.say({ vi: 'Bạn có muốn dùng giá trị này không?', en: 'Do you want to use this value?', zh: '是否仍要使用此值？' }));
      }
    },
    cancel: answers.cancel,
    ...{
      stop: {
        okLabel: host.say({ vi: 'Thử lại', en: 'Retry', zh: '重试' }),
        submit: answers.retry,
      },
      warning: {
        okLabel: host.say({ vi: 'Có', en: 'Yes', zh: '是' }),
        submit: answers.accept,
        secondary: { label: host.say({ vi: 'Không', en: 'No', zh: '否' }), run: answers.retry },
      },
      information: { submit: answers.accept },
    }[alert.style],
  };
}
