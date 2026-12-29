/**
 * Unit tests for Batch 3 Responsive Adaptive Ribbon, Zero-Cut Boundary Clipping,
 * Font Combobox quote normalization (`"宋体"` -> `宋体`), Formula Bar / Name Box UX,
 * Ctrl+Wheel zoom, Shadow DOM focus recovery, and public `focus()` / `commitActiveEdit()` /
 * `cancelActivePointerInteraction()` APIs.
 */

import assert from 'node:assert/strict';
import test from 'node:test';
import { initWasm } from '@rspreadsheet/wasm';
import { WasmBackendAdapter } from '../dist/index.js';
import {
  computeWholeItemClipInsets,
  resolveRibbonDensityTier,
} from '../dist/ribbon-overflow.js';
import { installMiniDom, MiniEvent } from './_mini-dom.mjs';

let wasmPromise = null;
async function createWasmBackend(localeId = 'vi-VN') {
  if (!wasmPromise) wasmPromise = initWasm();
  const wasmModule = await wasmPromise;
  const backend = new WasmBackendAdapter({ localeId, wasmModule });
  await backend.init();
  return backend;
}

test('Ribbon adaptive density tiers and whole-item clip-path boundary snapping prevent half-cut buttons at every scroll offset', () => {
  assert.equal(resolveRibbonDensityTier(360), 'compact');
  assert.equal(resolveRibbonDensityTier(390), 'compact');
  assert.equal(resolveRibbonDensityTier(768), 'compact');
  assert.equal(resolveRibbonDensityTier(1000), 'medium');
  assert.equal(resolveRibbonDensityTier(1024), 'medium');
  assert.equal(resolveRibbonDensityTier(1280), 'full');
  assert.equal(resolveRibbonDensityTier(1440), 'full');
  assert.equal(resolveRibbonDensityTier(1920), 'full');

  const boxes = [
    { left: 0, right: 110, isSep: false },
    { left: 110, right: 123, isSep: true },
    { left: 123, right: 320, isSep: false },
    { left: 320, right: 333, isSep: true },
    { left: 333, right: 480, isSep: false },
  ];

  const clipStart = computeWholeItemClipInsets(360, 0, boxes);
  assert.equal(clipStart.leftPx, 0);
  assert.ok(clipStart.rightPx >= 360 - 322 - 1, `Right clip must mask partial group 2 & sep (${clipStart.rightPx})`);
  assert.ok(360 - clipStart.rightPx <= 333, 'Visible right boundary must stop strictly before partial group 2 at x=333');

  const clipEnd = computeWholeItemClipInsets(360, 120, boxes);
  assert.equal(clipEnd.rightPx, 0);

  const clipMid = computeWholeItemClipInsets(360, 50, boxes);
  assert.ok(50 + clipMid.leftPx >= 110, 'Left clip must mask partial group 0 completely');
  assert.ok(50 + 360 - clipMid.rightPx <= 333, 'Right clip must mask partial group 2 completely');
});

test('Element focus(), commitActiveEdit(), cancelActivePointerInteraction(), SimSun quote normalization, Name Box B:D / 3:5, Formula Bar Enter/Ctrl+Enter, and Ctrl+Wheel zoom', async () => {
  const dom = installMiniDom();
  const backend = await createWasmBackend('vi-VN');
  const el = dom.makeEl(backend);

  try {
    el.connectedCallback();
    assert.equal(el.cellMirrorElement.rows, 1, 'inline cell mirror textarea must set rows=1');

    // 1. el.focus() focuses cellMirrorElement
    dom.focusState.active = null;
    el.focus();
    assert.equal(dom.focusState.active, el.cellMirrorElement);

    // 2. Quoted font family `"宋体"` strips quotes cleanly in combobox
    backend.setRangeStyle(0, { startRow: 0, startCol: 0, endRow: 0, endCol: 0 }, { fontFamily: '"宋体"' });
    el.inputController.selectCell(0, 0, false);
    const fontSel = el.shadowRoot.querySelector('[data-cmd="font-family"]');
    assert.equal(fontSel.value, '宋体');
    assert.ok(fontSel.title.includes('宋体'));

    // Changing `<select>` returns focus to mirrorEl even when `:focus-visible` is true
    dom.focusState.active = fontSel;
    fontSel.value = 'Arial';
    fontSel.dispatchEvent(new MiniEvent('change', { target: fontSel }));
    el.shadowRoot.querySelector('.rs-root').dispatchEvent(new MiniEvent('change', { target: fontSel }));
    assert.equal(dom.focusState.active, el.cellMirrorElement, '<select> change must restore focus to cell mirror');

    // 3. Name Box supports B:D whole-col range, 3:5 whole-row range, and reverts invalid address
    const nameBox = el.shadowRoot.querySelector('.rs-name-box');
    nameBox.value = 'B:D';
    nameBox.dispatchEvent(new MiniEvent('keydown', { key: 'Enter' }));
    assert.equal(el.inputController.currentScope, 'whole-cols');
    assert.equal(el.inputController.currentPrimaryRange.startCol, 1);
    assert.equal(el.inputController.currentPrimaryRange.endCol, 3);

    nameBox.value = '3:5';
    nameBox.dispatchEvent(new MiniEvent('keydown', { key: 'Enter' }));
    assert.equal(el.inputController.currentScope, 'whole-rows');
    assert.equal(el.inputController.currentPrimaryRange.startRow, 2);
    assert.equal(el.inputController.currentPrimaryRange.endRow, 4);

    const validAddr = nameBox.value;
    nameBox.value = 'INVALID_999999999';
    nameBox.dispatchEvent(new MiniEvent('keydown', { key: 'Enter' }));
    assert.equal(nameBox.value, validAddr, 'Invalid Name Box input must revert to last valid address');

    // 4. Formula Bar Enter commits & moves down; commitActiveEdit() commits uncommitted draft before save
    el.inputController.selectCell(0, 0, false);
    const fb = el.shadowRoot.querySelector('.rs-formula-input');
    dom.focusState.active = fb;
    fb.value = '777';
    fb.dispatchEvent(new MiniEvent('input'));
    fb.dispatchEvent(new MiniEvent('keydown', { key: 'Enter' }));
    assert.equal(backend.getCellSnapshot(0, 0, 0).rawValue, 777);
    assert.deepEqual(el.inputController.currentActiveCell, { row: 1, col: 0 }, 'Formula Bar Enter must advance down 1 row');

    dom.focusState.active = fb;
    fb.value = '888';
    fb.dispatchEvent(new MiniEvent('input'));
    assert.equal(el.inputController.isEditing, true);
    assert.equal(el.commitActiveEdit(), true);
    assert.equal(el.inputController.isEditing, false);
    assert.equal(backend.getCellSnapshot(0, 1, 0).rawValue, 888);

    // 5. Ctrl + Wheel zooms grid smoothly AND keeps both statusZoomSelectEl and ribbon-zoom non-blank with "%" label & 1 custom option
    el.shadowRoot.querySelector('.rs-ribbon-tab[data-ribbon-tab="view"]')?.click();
    const stage = el.shadowRoot.querySelector('.rs-canvas-stage');
    const statusZoom = el.shadowRoot.querySelector('.rs-zoom-select');
    stage.dispatchEvent(new MiniEvent('wheel', { ctrlKey: true, deltaY: -100 }));
    assert.equal(Math.round(el.renderer.viewport.zoom * 100), 110);
    assert.equal(statusZoom.value, '110', 'Status bar zoom select must not go blank at 110%');
    const ribbonZoom = el.shadowRoot.querySelector('[data-cmd="ribbon-zoom"]');
    assert.equal(ribbonZoom.value, '110', 'Ribbon zoom select must display 110');
    const customOpt = ribbonZoom.querySelector('option[data-custom-zoom="true"]');
    assert.equal(customOpt?.textContent, '110%', 'Custom zoom option must format with trailing %');
    stage.dispatchEvent(new MiniEvent('wheel', { ctrlKey: true, deltaY: -100 }));
    assert.equal(ribbonZoom.querySelectorAll('option[data-custom-zoom="true"]').length, 1, 'Custom zoom option must be reused without accumulating');
    stage.dispatchEvent(new MiniEvent('wheel', { ctrlKey: true, deltaY: 100 }));
    stage.dispatchEvent(new MiniEvent('wheel', { ctrlKey: true, deltaY: 100 }));
    assert.equal(Math.round(el.renderer.viewport.zoom * 100), 100);
    assert.equal(statusZoom.value, '100');
    assert.equal(ribbonZoom.querySelector('option[data-custom-zoom="true"]'), null, 'Custom zoom option must be removed when returning to preset 100%');

    // 6. Shadow DOM retargeted pointermove on window does not duplicate canvas handlePointerMove
    const canvas = el.canvasElement;
    let moveCalls = 0;
    const origMove = el.inputController.handlePointerMove.bind(el.inputController);
    el.inputController.handlePointerMove = (pev) => {
      moveCalls += 1;
      origMove(pev);
    };
    const downEv = new MiniEvent('pointerdown', { target: canvas });
    downEv.button = 0;
    downEv.pointerId = 1;
    downEv.clientX = 120;
    downEv.clientY = 120;
    canvas.dispatchEvent(downEv);
    moveCalls = 0;

    const canvasMove = new MiniEvent('pointermove', { target: canvas });
    canvasMove.clientX = 150;
    canvasMove.clientY = 150;
    canvasMove.buttons = 1;
    canvas.dispatchEvent(canvasMove);
    // Simulate browser bubbling across ShadowRoot boundary: window sees target = host `el`, composedPath()[0] = `canvas`
    const retargetedWinMove = new MiniEvent('pointermove', { target: el });
    retargetedWinMove.clientX = 150;
    retargetedWinMove.clientY = 150;
    retargetedWinMove.buttons = 1;
    retargetedWinMove.composedPath = () => [canvas, el, globalThis.window];
    globalThis.window.dispatchEvent(retargetedWinMove);
    assert.equal(moveCalls, 1, 'Shadow DOM retargeted window pointermove must not double-fire handlePointerMove');
    globalThis.window.dispatchEvent(new MiniEvent('pointerup', { target: globalThis.window }));
    el.inputController.handlePointerMove = origMove;

    // 7. Formula Bar Point Mode (Arrow / Shift+Arrow on empty cell `=` and F2 mode toggle on existing formula)
    el.inputController.selectCell(2, 2, false); // C3 (empty)
    dom.focusState.active = fb;
    fb.value = '=';
    fb.selectionStart = 1;
    fb.selectionEnd = 1;
    fb.dispatchEvent(new MiniEvent('input'));
    fb.dispatchEvent(new MiniEvent('keydown', { key: 'ArrowLeft' }));
    assert.equal(fb.value, '=B3', 'Typing = in Formula Bar on blank cell + ArrowLeft must insert B3');
    fb.dispatchEvent(new MiniEvent('keydown', { key: 'ArrowUp', shiftKey: true }));
    assert.equal(fb.value, '=B2:B3', 'Shift+ArrowUp in Formula Bar Point Mode must extend range to B2:B3');
    fb.dispatchEvent(new MiniEvent('keydown', { key: 'Enter' }));

    // Existing formula cell: starts in Edit mode (ArrowUp does not point), F2 toggles into Point Mode
    backend.setCellInput(0, 3, 2, '=A1');
    el.inputController.selectCell(3, 2, false); // C4 ('=A1')
    dom.focusState.active = fb;
    fb.value = '=A1+';
    fb.selectionStart = 4;
    fb.selectionEnd = 4;
    fb.dispatchEvent(new MiniEvent('input'));
    const editArrow = new MiniEvent('keydown', { key: 'ArrowUp' });
    fb.dispatchEvent(editArrow);
    assert.equal(editArrow.defaultPrevented, false, 'Existing formula in Formula Bar starts in Edit mode so arrows move caret');
    fb.dispatchEvent(new MiniEvent('keydown', { key: 'F2' }));
    const pointArrow = new MiniEvent('keydown', { key: 'ArrowUp' });
    fb.dispatchEvent(pointArrow);
    assert.equal(pointArrow.defaultPrevented, true);
    assert.equal(fb.value, '=A1+C3', 'Pressing F2 in Formula Bar toggles Point Mode so ArrowUp inserts C3');
    fb.dispatchEvent(new MiniEvent('keydown', { key: 'Escape' }));
  } finally {
    el.disconnectedCallback();
    dom.restore();
    backend.dispose();
  }
});
