/**
 * Just enough XML to read a chart part and to write it back with only the edited places changed.
 * Licensed under MIT OR Apache-2.0.
 */

export interface XmlNode {
  /** As written, with its prefix. */
  tag: string;
  /** The attributes as written, from the blank before the first one. */
  attrs: string;
  /** Text, comments and the like stay as written. */
  kids: (XmlNode | string)[];
}

export interface XmlFile {
  /** What stands before the root element. */
  readonly head: string;
  readonly root: XmlNode;
}

const TOKEN = /<!--[\s\S]*?-->|<!\[CDATA\[[\s\S]*?\]\]>|<[?!][^>]*>|<(\/?)([^\s/>]+)((?:"[^"]*"|'[^']*'|[^"'>])*?)(\/?)>/g;

export function parseXml(xml: string): XmlFile | null {
  const top: XmlNode = { tag: '', attrs: '', kids: [] };
  const open: XmlNode[] = [top];
  let done = 0;
  for (const token of xml.matchAll(TOKEN)) {
    const parent = open[open.length - 1]!;
    if (token.index > done) parent.kids.push(xml.slice(done, token.index));
    done = token.index + token[0].length;
    const [raw, closing, tag, attrs, empty] = token;
    if (!tag) {
      parent.kids.push(raw);
    } else if (closing) {
      if (open.length < 2 || parent.tag !== tag) return null;
      open.pop();
    } else {
      const node: XmlNode = { tag, attrs: attrs!, kids: [] };
      parent.kids.push(node);
      if (!empty) open.push(node);
    }
  }
  const at = top.kids.findIndex((kid) => typeof kid !== 'string');
  if (open.length !== 1 || at < 0) return null;
  return { head: top.kids.slice(0, at).join(''), root: top.kids[at] as XmlNode };
}

export function writeXml(node: XmlNode | string): string {
  if (typeof node === 'string') return node;
  const inside = node.kids.map(writeXml).join('');
  return inside ? `<${node.tag}${node.attrs}>${inside}</${node.tag}>` : `<${node.tag}${node.attrs.trimEnd()}/>`;
}

const ENTITIES: Readonly<Record<string, string>> = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };

const unescapeXml = (text: string): string =>
  text.replace(/&(?:#(\d+)|#x([\da-f]+)|(\w+));/gi, (all, dec, hex, name) => {
    if (name) return ENTITIES[name] ?? all;
    const code = dec ? Number(dec) : parseInt(hex, 16);
    return code <= 0x10ffff ? String.fromCodePoint(code) : all;
  });

export const escapeXml = (text: string): string =>
  text
    // eslint-disable-next-line no-control-regex
    .replace(/[\0-\x08\x0b\x0c\x0e-\x1f]/g, '')
    .replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]!);

export const localName = (node: XmlNode): string => node.tag.slice(node.tag.indexOf(':') + 1);

export const elements = (node: XmlNode | undefined): XmlNode[] =>
  (node?.kids ?? []).filter((kid): kid is XmlNode => typeof kid !== 'string');

export const kidsOf = (node: XmlNode | undefined, name: string): XmlNode[] =>
  elements(node).filter((kid) => localName(kid) === name);

/** The element at a path of names below `node`. */
export function kidOf(node: XmlNode | undefined, ...path: readonly string[]): XmlNode | undefined {
  for (const name of path) node = elements(node).find((kid) => localName(kid) === name);
  return node;
}

export function attrOf(node: XmlNode | undefined, name: string): string | undefined {
  const found = node && new RegExp(`(?:^|[\\s:])${name}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`).exec(node.attrs);
  return found ? unescapeXml(found[1] ?? found[2] ?? '') : undefined;
}

/** `val` of the element at `path`. */
export const valOf = (node: XmlNode | undefined, ...path: readonly string[]): string | undefined =>
  attrOf(kidOf(node, ...path), 'val');

export function numberOf(node: XmlNode | undefined, ...path: readonly string[]): number | undefined {
  const value = Number.parseFloat(valOf(node, ...path) ?? '');
  return Number.isFinite(value) ? value : undefined;
}

/** A flag element: on when it stands there without a value, `missing` when it does not stand there. */
export function flagOf(node: XmlNode | undefined, name: string, missing = false): boolean {
  const flag = kidOf(node, name);
  return flag ? !['0', 'false'].includes(attrOf(flag, 'val') ?? '1') : missing;
}

export const textOf = (node: XmlNode | undefined): string =>
  (node?.kids ?? [])
    .map((kid) =>
      typeof kid !== 'string' ? textOf(kid) : kid.startsWith('<![CDATA[') ? kid.slice(9, -3) : kid[0] === '<' ? '' : unescapeXml(kid),
    )
    .join('');

/** Every element below `node` in document order, itself first. */
export function* walk(node: XmlNode): Generator<XmlNode> {
  yield node;
  for (const kid of elements(node)) yield* walk(kid);
}

/** The formulas of a chart part, in the order the engine numbers them. */
export const formulaNodes = (root: XmlNode): XmlNode[] =>
  [...walk(root)].filter((node) => /^(f|sqref)$/.test(localName(node)) && node.kids.length > 0);
