/**
 * Where the command categories stand (rail on the left, bar on top) and what names the command cards.
 * Licensed under MIT OR Apache-2.0.
 */

import assert from 'node:assert/strict';
import test from 'node:test';
import { StandaloneLightBackend } from '../dist/index.js';
import { installMiniDom } from './_mini-dom.mjs';

const mount = (dom, attrs = {}) => {
  const el = dom.makeEl(new StandaloneLightBackend({ rows: 20, cols: 8 }));
  for (const [name, value] of Object.entries(attrs)) el.setAttribute(name, value);
  el.connectedCallback();
  const root = el.shadowRoot.querySelector('.rs-root');
  const resize = (width, height) => {
    root.getBoundingClientRect = () => ({ left: 0, top: 0, width, height, right: width, bottom: height });
    el.resizeViewport();
    return root.dataset.nav;
  };
  return { el, root, resize };
};

test('the categories stand in a rail where the host is roomy and on top where it is not', () => {
  const dom = installMiniDom();
  try {
    const { el, root, resize } = mount(dom);
    assert.equal(root.dataset.nav, 'rail', 'the first paint already has its layout');
    assert.equal(resize(1099, 800), 'top');
    assert.equal(resize(1100, 560), 'rail');
    assert.equal(resize(1600, 559), 'top');
    assert.equal(resize(1600, 900), 'rail');

    el.setAttribute('ribbon', 'top');
    el.attributeChangedCallback?.('ribbon', null, 'top');
    assert.equal(root.dataset.nav, 'top');
    el.removeAttribute('ribbon');
    el.attributeChangedCallback?.('ribbon', 'top', null);
    assert.equal(root.dataset.nav, 'rail');

    el.setAttribute('compact-toolbar', '');
    el.attributeChangedCallback?.('compact-toolbar', null, '');
    assert.equal(root.dataset.nav, 'top', 'the one-row toolbar has no categories to put in a rail');
    el.disconnectedCallback();
  } finally {
    dom.restore();
  }
});

test('a viewer, and a host that hides the toolbar itself, get no empty rail', () => {
  const dom = installMiniDom();
  const prev = globalThis.getComputedStyle;
  try {
    const viewer = mount(dom, { viewer: '' });
    assert.equal(viewer.root.dataset.nav, 'top');
    viewer.el.disconnectedCallback();

    const { el, resize } = mount(dom);
    globalThis.getComputedStyle = () => ({ display: 'none', getPropertyValue: () => '' });
    assert.equal(resize(1600, 900), 'top');
    el.disconnectedCallback();
  } finally {
    globalThis.getComputedStyle = prev;
    dom.restore();
  }
});

test('every command card is named, and both arrow directions walk the categories', () => {
  const dom = installMiniDom();
  try {
    const { el } = mount(dom);
    const toolbar = el.shadowRoot.querySelector('.rs-toolbar');
    for (const id of ['home', 'insert', 'page-layout', 'formulas', 'data', 'view']) {
      el.activeRibbonTab = id;
      const groups = toolbar.querySelectorAll('.rs-ribbon-group');
      assert.ok(groups.length > 0, id);
      for (const group of groups) {
        assert.equal(group.getAttribute('role'), 'group', id);
        assert.ok(group.getAttribute('aria-label'), `${id}: a command card has no name`);
      }
    }

    el.activeRibbonTab = 'home';
    const press = (key) => {
      const open = toolbar.querySelectorAll('.rs-ribbon-tab').find((t) => t.getAttribute('aria-checked') === 'true');
      const ev = new CustomEvent('keydown');
      ev.key = key;
      open.dispatchEvent(ev);
      return el.activeRibbonTab;
    };
    assert.equal(press('ArrowDown'), 'insert');
    assert.equal(press('ArrowRight'), 'page-layout');
    assert.equal(press('ArrowUp'), 'insert');
    assert.equal(press('ArrowLeft'), 'home');
    assert.equal(press('ArrowUp'), 'view');
    el.disconnectedCallback();
  } finally {
    dom.restore();
  }
});
