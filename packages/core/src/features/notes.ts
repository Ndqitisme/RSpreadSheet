/** Notes on cells. Licensed under MIT OR Apache-2.0. */

import type { Feature, FeatureHost } from './feature.js';

const noteAt = ({ backend, sheet, activeCell }: FeatureHost) =>
  backend.getCellSnapshot(sheet, activeCell.row, activeCell.col);

export const noteFeatures: readonly Feature[] = [
  {
    id: 'edit-note',
    label: { vi: 'Thêm hoặc sửa ghi chú…', en: 'Add or Edit Note…', zh: '添加或编辑批注…' },
    icon: 'comment',
    menu: 'insert',
    contexts: ['cell'],
    shortcut: 'Shift+F2',
    edits: true,
    run(host) {
      const { row, col } = host.activeCell;
      const { comment, commentAuthor } = noteAt(host);
      let text!: HTMLTextAreaElement;
      host.openDialog({
        title: comment
          ? host.say({ vi: 'Sửa ghi chú', en: 'Edit Note', zh: '编辑批注' })
          : host.say({ vi: 'Thêm ghi chú', en: 'Add Note', zh: '添加批注' }),
        build(form) {
          text = form.multiline(host.say({ vi: 'Nội dung', en: 'Text', zh: '内容' }), comment, 6);
          if (commentAuthor) {
            form.note(host.say({ vi: `Người viết: ${commentAuthor}`, en: `Author: ${commentAuthor}`, zh: `作者：${commentAuthor}` }));
          }
        },
        submit: () =>
          host.edit((b) => b.setCellComment(host.sheet, row, col, text.value.trim() || null, host.userName)),
      });
    },
  },
  {
    id: 'delete-note',
    label: { vi: 'Xóa ghi chú', en: 'Delete Note', zh: '删除批注' },
    icon: 'delete',
    contexts: ['cell'],
    edits: true,
    isEnabled: (host) => noteAt(host).comment !== undefined,
    run(host) {
      const { row, col } = host.activeCell;
      host.edit((b) => b.setCellComment(host.sheet, row, col, null));
    },
  },
];
