// hygiene-ignore: HYG-CMT-RATIO -- tệp định nghĩa hợp đồng giao diện lệnh FeatureHost và Feature
/**
 * What a spreadsheet command needs to appear in the menus and to work on the open sheet.
 * Licensed under MIT OR Apache-2.0.
 */

import type { IconName } from '@rspreadsheet/theme';
import type { CellCoord, CellRange } from '@rspreadsheet/plugin-sdk';
import type { PasteOptions, SheetBackend } from '../backend.js';
import type { ChromeMessages } from '../chrome.js';
import type { DrawingRect } from '../drawing-geometry.js';
import type { SupportedLocaleId } from '../clipboard.js';
import type { HyperlinkTarget } from '../rules.js';
import type { DialogSpec } from './dialog.js';

export interface Localized {
  readonly vi: string;
  readonly en: string;
  readonly zh?: string;
  /** What `{0}`, `{1}`… in the texts stand for. */
  readonly values?: readonly (string | number)[];
}

/** Says texts in the language of `host`; `values` stand for `{0}`, `{1}`… in them. */
export const sayer =
  (host: Pick<FeatureHost, 'say'>) =>
  (vi: string, en: string, zh: string, ...values: (string | number)[]): string =>
    host.say({ vi, en, zh, values });

/** Toolbar menus, in the order they are shown. */
export type FeatureMenu = 'data' | 'insert' | 'format' | 'view';
/** Right-click menus. */
export type FeatureContext = 'cell' | 'row-header' | 'col-header' | 'sheet-tab';

/** The open sheet as a command sees it. */
export interface FeatureHost {
  readonly backend: SheetBackend;
  readonly sheet: number;
  readonly activeCell: CellCoord;
  /** The range selected last. */
  readonly selection: CellRange;
  readonly selections: readonly CellRange[];
  readonly locale: SupportedLocaleId;
  readonly messages: ChromeMessages;
  readonly readOnly: boolean;
  /** Name of the user in a shared workbook, otherwise blank. */
  readonly userName: string;

  /** The text for the language of the grid. */
  say(text: Localized): string;
  /** Runs a change as one Undo step. Does nothing while read-only; an engine error is shown to the user. */
  edit<T>(change: (backend: SheetBackend) => T): T | undefined;
  select(range: CellRange): void;
  /** Pastes what was copied last, here or in another program. False when there is nothing to paste. */
  paste(options: PasteOptions): Promise<boolean>;
  openDialog(spec: DialogSpec): void;
  /** Follows a link of the cell `at`. */
  openLink(link: HyperlinkTarget, at: CellCoord): void;
  /** The part of the open sheet that is on show, in pixels of the sheet. */
  visibleArea?(): DrawingRect;
  /** Selects a picture or chart of the open sheet. */
  selectDrawing?(id: number): void;
  /** Tells the user the outcome of a command that leaves nothing to see. */
  notify(text: string): void;
  /** Whether the Focus Cell Crosshair overlay is enabled. */
  readonly focusCrosshair?: boolean;
  /** Toggles the Focus Cell Crosshair overlay without mutating workbook data. */
  setFocusCrosshair?(enabled: boolean): void;
  /** Refreshes view-only chrome (e.g. active local Filter View banner) after local view mutations. */
  syncViewState?(localOnly?: boolean): void;
  /** Opens the 1-click Excel swatch popover for a worksheet tab color. */
  openTabColorPopover?(sheetIndex: number): boolean;
  /** Subscribes to active cell / selection changes while a docked inspector is open. */
  subscribeSelectionChange?(listener: () => void): () => void;
}

export interface Feature {
  readonly id: string;
  readonly label: Localized;
  readonly icon: IconName;
  readonly menu?: FeatureMenu;
  readonly contexts?: readonly FeatureContext[];
  /** Shown beside the label; the key itself is handled by the input controller. */
  readonly shortcut?: string;
  /** Changes the workbook, so it is not offered while read-only. */
  readonly edits: boolean;
  /** Whether the backend can do this. A command it cannot do is not listed. */
  isSupported?(backend: SheetBackend): boolean;
  isEnabled?(host: FeatureHost, sheetTab?: number): boolean;
  /** Optional checked state rendered beside toggle menu items. */
  isChecked?(host: FeatureHost): boolean;
  /** `sheetTab` is the tab that was right-clicked. */
  run(host: FeatureHost, sheetTab?: number): void;
}

/** `host.edit` for a dialog: throws the reason of a refused edit, which the dialog shows. */
export function editOrThrow<T>(host: FeatureHost, change: (backend: SheetBackend) => T): T | undefined {
  let refusal: { readonly reason: unknown } | undefined;
  const result = host.edit((backend) => {
    try {
      return change(backend);
    } catch (reason) {
      refusal = { reason };
      return undefined;
    }
  });
  if (refusal) throw refusal.reason;
  return result;
}
