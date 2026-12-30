/** Motion of the chrome: what slides, from where, and that nothing does without the API or with reduced motion. */
import assert from 'node:assert/strict';
import { test } from 'node:test';
import {
  bindOverlayMotion,
  flashBlock,
  glideIndicator,
  indicatorBox,
  settleTabs,
  slideInFrom,
  tabPositions,
} from '../dist/motion.js';

function element({ left = 0, top = 0, width = 100, reduced = false, animates = true, id, transform = 'none' } = {}) {
  const played = [];
  const el = {
    dataset: id === undefined ? {} : { sheetId: id },
    isConnected: true,
    clientWidth: 800,
    clientHeight: 600,
    children: [],
    append(child) {
      this.children.push(child);
      child.remove = () => this.children.splice(this.children.indexOf(child), 1);
    },
    getBoundingClientRect: () => ({ left, top, width }),
    ownerDocument: {
      defaultView: {
        matchMedia: () => ({ matches: reduced }),
        getComputedStyle: () => ({ transform }),
      },
      createElement: () => element(),
    },
    played,
  };
  el.ownerDocument.createElement = () => {
    const child = { style: {}, setAttribute() {}, played: [] };
    child.animate = (frames, options) => {
      const animation = { frames, options };
      child.played.push(animation);
      return animation;
    };
    return child;
  };
  if (animates) {
    el.animate = (frames, options) => {
      played.push({ frames, options });
      return {};
    };
  }
  return el;
}

test('the indicator slides from the tab it leaves, at that tab\'s width', () => {
  const from = indicatorBox(element({ left: 40, width: 60 }), '::after');
  const to = element({ left: 200, width: 120 });
  glideIndicator(from, to, '::after');
  assert.equal(to.played.length, 1);
  assert.equal(to.played[0].frames[0].transform, 'translate(-160px, 0px) scaleX(0.5)');
  assert.equal(to.played[0].frames.at(-1).transform, 'none');
  assert.equal(to.played[0].options.pseudoElement, '::after');
  assert.ok(to.played[0].options.duration <= 200, 'a glide stays under 200 ms');
});

test('an interrupted slide goes on from where the indicator is drawn', () => {
  globalThis.DOMMatrixReadOnly = class {
    a = 0.5;
    e = -80;
    f = 12;
  };
  try {
    const box = indicatorBox(element({ left: 200, top: 10, width: 120, transform: 'matrix(...)' }), '::before');
    assert.deepEqual(box, { left: 120, top: 22, width: 60 });
  } finally {
    delete globalThis.DOMMatrixReadOnly;
  }
});

test('nothing moves with reduced motion, without the Web Animations API or without a start', () => {
  for (const still of [{ reduced: true }, { animates: false }]) {
    const el = element(still);
    assert.equal(indicatorBox(el, '::after'), null);
    glideIndicator({ left: 0, top: 0, width: 10 }, el, '::after');
    slideInFrom(el, 1);
    settleTabs(new Map([['1', 0]]), [el]);
    flashBlock(el, { left: 0, top: 0, right: 10, bottom: 10 });
    assert.equal(el.played.length, 0);
    assert.equal(el.children.length, 0);
  }
  const to = element({ left: 50 });
  glideIndicator(null, to, '::after');
  glideIndicator({ left: 50, top: 0, width: 100 }, to, '::after');
  assert.equal(to.played.length, 0);
});

test('reordered tabs move, one new tab rises, another workbook appears at once', () => {
  const before = tabPositions([element({ id: 'a', left: 0 }), element({ id: 'b', left: 100 })]);
  assert.deepEqual([...before], [['a', 0], ['b', 100]]);

  const [b, a, added] = [element({ id: 'b', left: 0 }), element({ id: 'a', left: 100 }), element({ id: 'c', left: 200 })];
  settleTabs(before, [b, a, added]);
  assert.equal(b.played[0].frames[0].transform, 'translateX(100px)');
  assert.equal(a.played[0].frames[0].transform, 'translateX(-100px)');
  assert.equal(added.played[0].frames[0].opacity, 0);

  const other = [element({ id: 'x' }), element({ id: 'y' })];
  settleTabs(before, other);
  assert.ok(other.every((tab) => tab.played.length === 0));
});

test('a filled block flashes only where it is on screen, and leaves nothing behind', () => {
  const stage = element();
  flashBlock(stage, { left: -50, top: 580, right: 120, bottom: 900 });
  const [flash] = stage.children;
  assert.match(flash.style.cssText, /left:0px;top:580px;width:120px;height:20px/);
  flash.played[0].onfinish();
  assert.equal(stage.children.length, 0);

  flashBlock(stage, { left: 0, top: 700, right: 100, bottom: 900 });
  assert.equal(stage.children.length, 0);
});

test('A closing dialog fades from its open state: its copy does not play the opening again', () => {
  const steps = [];
  let report;
  const observer = globalThis.MutationObserver;
  globalThis.MutationObserver = class {
    constructor(callback) {
      report = callback;
    }
    observe() {}
    disconnect() {}
  };
  const node = (over = {}) => ({
    style: {},
    dataset: {},
    classList: { contains: (name) => name === 'rs-modal-scrim' },
    setAttribute() {},
    removeAttribute() {},
    append() {},
    remove() {},
    getElementsByTagName: () => [],
    querySelectorAll: () => [],
    ...over,
  });
  try {
    const copy = node({
      getAnimations: () => [{ cancel: () => steps.push('opening stopped') }],
      animate: () => (steps.push('fade'), {}),
    });
    const root = node({
      isConnected: true,
      attachShadow() {},
      getRootNode: () => node({ adoptedStyleSheets: [{}] }),
      ownerDocument: {
        defaultView: { matchMedia: () => ({ matches: false }) },
        createElement: () => node({ isConnected: true, attachShadow: () => node() }),
      },
      animate() {},
    });
    bindOverlayMotion(root, node());
    report([{ addedNodes: [], removedNodes: [node({ cloneNode: () => copy })] }]);
    assert.deepEqual(steps, ['opening stopped', 'fade']);
  } finally {
    globalThis.MutationObserver = observer;
  }
});
