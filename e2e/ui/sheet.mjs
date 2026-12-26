/** Drives one grid the way a user does. Licensed under MIT OR Apache-2.0. */

export class Sheet {
  constructor(page, host) {
    this.page = page;
    this.host = host;
    this.keys = page.keyboard;
  }

  /** Two frames: one for the grid to schedule its drawing, one for it to happen. */
  settle() {
    return this.page.evaluate(
      () => new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(() => setTimeout(r)))),
    );
  }

  fill(rows) {
    return this.host.evaluate((el, data) => {
      data.forEach((row, r) =>
        row.forEach((v, c) => v !== '' && el.backend.setCellInput(0, r, c, String(v))),
      );
    }, rows);
  }

  call(method, ...args) {
    return this.host.evaluate((el, [m, a]) => el.backend[m](...a), [method, args]);
  }

  async cell(row, col, sheet) {
    return this.host.evaluate(
      (el, [r, c, s]) => el.backend.getCellSnapshot(s ?? el.backend.getActiveSheetIndex(), r, c),
      [row, col, sheet],
    );
  }

  async show(row, col) {
    return (await this.cell(row, col)).displayText;
  }

  /** Where a cell is on the page, computed from the layout the user sees. */
  async box(row, col) {
    return this.host.evaluate(
      (el, [r, c]) => {
        const b = el.backend;
        const s = b.getActiveSheetIndex();
        const m = b.getSheetMetrics(s);
        const { scrollX, scrollY, zoom = 1 } = el.renderer.viewport;
        const at = el.canvasElement.getBoundingClientRect();
        return {
          x: at.x + zoom * (m.rowHeaderWidthPx + b.getColOffsetPx(s, c) - (c < m.frozenCols ? 0 : scrollX)),
          y: at.y + zoom * (m.colHeaderHeightPx + b.getRowOffsetPx(s, r) - (r < m.frozenRows ? 0 : scrollY)),
          width: zoom * b.getColWidthPx(s, c),
          height: zoom * b.getRowHeightPx(s, r),
        };
      },
      [row, col],
    );
  }

  async click(row, col, options) {
    const b = await this.box(row, col);
    await this.page.mouse.click(b.x + b.width / 2, b.y + b.height / 2, options);
  }

  async drag(from, to) {
    await this.page.mouse.move(from.x, from.y);
    await this.page.mouse.down();
    for (let i = 1; i <= 8; i++) {
      await this.page.mouse.move(from.x + ((to.x - from.x) * i) / 8, from.y + ((to.y - from.y) * i) / 8);
    }
    await this.page.mouse.up();
    await this.settle();
  }

  async select(r1, c1, r2, c2) {
    const [a, b] = [await this.box(r1, c1), await this.box(r2, c2)];
    await this.drag(
      { x: a.x + a.width / 2, y: a.y + a.height / 2 },
      { x: b.x + b.width / 2, y: b.y + b.height / 2 },
    );
  }

  async type(...lines) {
    for (const line of lines) {
      await this.keys.type(line);
      await this.keys.press('Enter');
    }
    await this.settle();
  }

  /** What the canvas shows, in drawing order. */
  async drawn() {
    await this.settle();
    return this.host.evaluate((el) => {
      el.renderer.renderNow();
      return el.canvasElement.drawn ?? [];
    });
  }

  async drawnTexts() {
    return (await this.drawn()).map((d) => d.text);
  }

  /** Colour of the page at a point, as `[r, g, b]`. */
  async pixel(x, y) {
    await this.settle();
    return this.host.evaluate(
      (el, [px, py]) => {
        const at = el.canvasElement.getBoundingClientRect();
        const k = el.canvasElement.width / at.width;
        const data = el.canvasElement
          .getContext('2d')
          .getImageData(Math.round((px - at.x) * k), Math.round((py - at.y) * k), 1, 1).data;
        return [...data.slice(0, 3)];
      },
      [x, y],
    );
  }

  tool(name) {
    return this.host.getByRole('button', { name, exact: false }).first();
  }

  menu(name) {
    return this.host.getByRole('menuitem', { name }).first();
  }

  get formula() {
    return this.host.locator('.rs-formula-input').inputValue();
  }

  /** Saves the workbook and opens it again in the same grid. */
  reopen() {
    return this.host.evaluate(async (el) => el.loadBytes(await el.saveXlsx()));
  }
}
