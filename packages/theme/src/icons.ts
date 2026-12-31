/**
 * @rspreadsheet/theme — Self-hosted Lucide SVG Icons (zero runtime/CDN dependencies)
 * Licensed under MIT OR Apache-2.0; icon geometry derived from Lucide (ISC, see LICENSE-LUCIDE).
 *
 * Every icon is stored as a single compact SVG path `d` string on the standard 24x24 Lucide grid
 * (`strokeWidth = 1.5`, `strokeLinecap = "round"`, `strokeLinejoin = "round"`), making it directly
 * usable both in SVG DOM (`renderIconSvg`) and HTML5 Canvas (`new Path2D(ICONS[name])`).
 */

export const ICONS = Object.freeze({
  bold: 'M6 12h9a4 4 0 0 1 0 8H7a1 1 0 0 1-1-1V5a1 1 0 0 1 1-1h7a4 4 0 0 1 0 8',
  italic: 'M19 4h-9 M14 20H5 M15 4 9 20',
  underline: 'M6 4v6a6 6 0 0 0 12 0V4 M4 20h16',
  strikethrough: 'M16 4H9a3 3 0 0 0-2.83 4 M14 12a4 4 0 0 1 0 8H6 M4 12h16',
  'align-left': 'M15 12H3 M17 18H3 M21 6H3',
  'align-center': 'M17 12H7 M19 18H5 M21 6H3',
  'align-right': 'M21 12H9 M21 18H7 M21 6H3',
  wrap: 'M3 6h18 M3 12h15a3 3 0 1 1 0 6h-4 M16 16l-2 2 2 2 M3 18h7',
  merge: 'M12 21v-6 M12 9V3 M3 15h18 M3 9h18 M5 3h14a2 2 0 0 1 2 2v14a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2Z',
  borders: 'M12 3v18 M3 12h18 M5 3h14a2 2 0 0 1 2 2v14a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2Z',
  'fill-color': 'm19 11-8-8-8.6 8.6a2 2 0 0 0 0 2.8l5.2 5.2c.8.8 2 .8 2.8 0L19 11Z M5 2 10 7 M2 13h15 M22 20a2 2 0 1 1-4 0c0-1.6 1.7-2.4 2-4 .3 1.6 2 2.4 2 4Z',
  'text-format': 'M3 18 8 6l5 12 M4.7 14h6.6 M16 8h5 M16 12h5 M16 16h5',
  'text-color': 'M4 20h16 M6 16 12 4l6 12 M8 12h8',
  undo: 'M9 14 4 9l5-5 M4 9h10.5a5.5 5.5 0 0 1 5.5 5.5a5.5 5.5 0 0 1-5.5 5.5H11',
  redo: 'm15 14 5-5-5-5 M20 9H9.5A5.5 5.5 0 0 0 4 14.5A5.5 5.5 0 0 0 9.5 20H13',
  copy: 'M10 8h10a2 2 0 0 1 2 2v10a2 2 0 0 1-2 2H10a2 2 0 0 1-2-2V10a2 2 0 0 1 2-2Z M4 16a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h10a2 2 0 0 1 2 2',
  cut: 'M9 6a3 3 0 1 1-6 0a3 3 0 0 1 6 0Z M9 18a3 3 0 1 1-6 0a3 3 0 0 1 6 0Z M8.12 8.12 12 12 M20 4 8.12 15.88 M14.8 14.8 20 20',
  paste: 'M9 2h6a1 1 0 0 1 1 1v2a1 1 0 0 1-1 1H9a1 1 0 0 1-1-1V3a1 1 0 0 1 1-1Z M16 4h2a2 2 0 0 1 2 2v14a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2V6a2 2 0 0 1 2-2h2',
  'format-painter': 'M4 2h12a2 2 0 0 1 2 2v2a2 2 0 0 1-2 2H4a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2Z M10 16v-2a2 2 0 0 1 2-2h8a2 2 0 0 0 2-2V7a2 2 0 0 0-2-2h-2 M9 16h2a1 1 0 0 1 1 1v4a1 1 0 0 1-1 1H9a1 1 0 0 1-1-1v-4a1 1 0 0 1 1-1Z',
  filter: 'M22 3H2l8 9.46V19l4 2v-8.54L22 3Z',
  'sort-asc': 'm3 8 4-4 4 4 M7 4v16 M11 12h4 M11 16h7 M11 20h10',
  'sort-desc': 'm3 16 4 4 4-4 M7 20V4 M11 4h10 M11 8h7 M11 12h4',
  freeze: 'M2 12h20 M12 2v20 M20 16l-4-4 4-4 M4 8l4 4-4 4 M16 4l-4 4-4-4 M8 20l4-4 4 4',
  sum: 'M18 7V5a1 1 0 0 0-1-1H6.5a.5.5 0 0 0-.4.8l4.5 6a2 2 0 0 1 0 2.4l-4.5 6a.5.5 0 0 0 .4.8H17a1 1 0 0 0 1-1v-2',
  'insert-row': 'M9 3h11a1 1 0 0 1 1 1v4a1 1 0 0 1-1 1H9a1 1 0 0 1-1-1V4a1 1 0 0 1 1-1Z M2 9l3 3-3 3 M9 15h11a1 1 0 0 1 1 1v4a1 1 0 0 1-1 1H9a1 1 0 0 1-1-1v-4a1 1 0 0 1 1-1Z',
  'insert-col': 'M4 8h4a1 1 0 0 1 1 1v11a1 1 0 0 1-1 1H4a1 1 0 0 1-1-1V9a1 1 0 0 1 1-1Z M9 2l3 3 3-3 M16 8h4a1 1 0 0 1 1 1v11a1 1 0 0 1-1 1h-4a1 1 0 0 1-1-1V9a1 1 0 0 1 1-1Z',
  delete: 'M3 6h18 M19 6v14c0 1-1 2-2 2H7c-1 0-2-1-2-2V6 M8 6V4c0-1 1-2 2-2h4c1 0 2 1 2 2v2 M10 11v6 M14 11v6',
  search: 'M11 3a8 8 0 1 0 0 16 8 8 0 1 0 0-16Z M21 21l-4.3-4.3',
  print: 'M6 18H4a2 2 0 0 1-2-2v-5a2 2 0 0 1 2-2h16a2 2 0 0 1 2 2v5a2 2 0 0 1-2 2h-2 M6 9V3a1 1 0 0 1 1-1h10a1 1 0 0 1 1 1v6 M7 14h10a1 1 0 0 1 1 1v6a1 1 0 0 1-1 1H7a1 1 0 0 1-1-1v-6a1 1 0 0 1 1-1Z',
  download: 'M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4 M7 10l5 5 5-5 M12 15V3',
  upload: 'M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4 M17 8l-5-5-5 5 M12 3v12',
  'share-lan': 'M17 16h4a1 1 0 0 1 1 1v4a1 1 0 0 1-1 1h-4a1 1 0 0 1-1-1v-4a1 1 0 0 1 1-1Z M3 16h4a1 1 0 0 1 1 1v4a1 1 0 0 1-1 1H3a1 1 0 0 1-1-1v-4a1 1 0 0 1 1-1Z M10 2h4a1 1 0 0 1 1 1v4a1 1 0 0 1-1 1h-4a1 1 0 0 1-1-1V3a1 1 0 0 1 1-1Z M5 16v-3a1 1 0 0 1 1-1h12a1 1 0 0 1 1 1v3 M12 12V8',
  globe: 'M12 2a10 10 0 1 0 0 20 10 10 0 1 0 0-20Z M12 2a14.5 14.5 0 0 0 0 20 14.5 14.5 0 0 0 0-20Z M2 12h20',
  sun: 'M12 8a4 4 0 1 0 0 8 4 4 0 1 0 0-8Z M12 2v2 M12 20v2 M4.93 4.93l1.41 1.41 M17.66 17.66l1.41 1.41 M2 12h2 M20 12h2 M6.34 17.66l-1.41 1.41 M19.07 4.93l-1.41 1.41',
  moon: 'M12 3a6 6 0 0 0 9 9 9 9 0 1 1-9-9Z',
  plus: 'M5 12h14 M12 5v14',
  'chevron-down': 'M6 9l6 6 6-6',
  'chevron-left': 'm15 18-6-6 6-6',
  'chevron-right': 'm9 18 6-6-6-6',
  x: 'M18 6 6 18 M6 6l12 12',
  check: 'M20 6 9 17l-5-5',
  lock: 'M5 11h14a2 2 0 0 1 2 2v7a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-7a2 2 0 0 1 2-2Z M7 11V7a5 5 0 0 1 10 0v4',
  eye: 'M2.06 12.35a1 1 0 0 1 0-.7 10.75 10.75 0 0 1 19.88 0 1 1 0 0 1 0 .7 10.75 10.75 0 0 1-19.88 0Z M12 9a3 3 0 1 0 0 6 3 3 0 1 0 0-6Z',
  'eye-off': 'M10.73 5.08a10.74 10.74 0 0 1 11.2 6.57 1 1 0 0 1 0 .7 10.75 10.75 0 0 1-1.44 2.49 M14.08 14.16a3 3 0 0 1-4.24-4.24 M17.48 17.5a10.75 10.75 0 0 1-15.42-5.15 1 1 0 0 1 0-.7 10.75 10.75 0 0 1 4.45-5.14 M2 2l20 20',
  'arrow-left': 'm12 19-7-7 7-7 M19 12H5',
  'arrow-right': 'M5 12h14 M12 5l7 7-7 7',
  link: 'M10 13a5 5 0 0 0 7.54.54l3-3a5 5 0 0 0-7.07-7.07l-1.72 1.71 M14 11a5 5 0 0 0-7.54-.54l-3 3a5 5 0 0 0 7.07 7.07l1.71-1.71',
  unlink: 'm18.84 12.25 1.72-1.71a5 5 0 0 0-7.07-7.07l-1.72 1.71 M5.17 11.75l-1.71 1.71a5 5 0 0 0 7.07 7.07l1.71-1.71 M8 2v3 M2 8h3 M16 19v3 M19 16h3',
  'external-link': 'M15 3h6v6 M10 14 21 3 M18 13v6a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V8a2 2 0 0 1 2-2h6',
  tag: 'M12.6 2.6A2 2 0 0 0 11.2 2H4a2 2 0 0 0-2 2v7.2a2 2 0 0 0 .6 1.4l8.7 8.7a2.4 2.4 0 0 0 3.4 0l6.6-6.6a2.4 2.4 0 0 0 0-3.4Z M7.5 7.5h.01',
  comment: 'M21 15a2 2 0 0 1-2 2H7l-4 4V5a2 2 0 0 1 2-2h14a2 2 0 0 1 2 2Z',
  chart: 'M3 3v16a2 2 0 0 0 2 2h16 M18 17V9 M13 17V5 M8 17v-3',
  'list-check': 'm3 17 2 2 4-4 M3 7l2 2 4-4 M13 6h8 M13 12h8 M13 18h8',
  'rule-format': 'M5 3h14a2 2 0 0 1 2 2v14a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2Z M7 8h10 M7 12h6 M7 16h3',
  table: 'M12 3v18 M5 3h14a2 2 0 0 1 2 2v14a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2Z M3 9h18 M3 15h18',
  settings: 'M12.22 2h-.44a2 2 0 0 0-2 2v.18a2 2 0 0 1-1 1.73l-.43.25a2 2 0 0 1-2 0l-.15-.08a2 2 0 0 0-2.73.73l-.22.38a2 2 0 0 0 .73 2.73l.15.1a2 2 0 0 1 1 1.72v.51a2 2 0 0 1-1 1.74l-.15.09a2 2 0 0 0-.73 2.73l.22.38a2 2 0 0 0 2.73.73l.15-.08a2 2 0 0 1 2 0l.43.25a2 2 0 0 1 1 1.73V20a2 2 0 0 0 2 2h.44a2 2 0 0 0 2-2v-.18a2 2 0 0 1 1-1.73l.43-.25a2 2 0 0 1 2 0l.15.08a2 2 0 0 0 2.73-.73l.22-.39a2 2 0 0 0-.73-2.73l-.15-.08a2 2 0 0 1-1-1.74v-.5a2 2 0 0 1 1-1.74l.15-.09a2 2 0 0 0 .73-2.73l-.22-.38a2 2 0 0 0-2.73-.73l-.15.08a2 2 0 0 1-2 0l-.43-.25a2 2 0 0 1-1-1.73V4a2 2 0 0 0-2-2Z M12 9a3 3 0 1 0 0 6 3 3 0 1 0 0-6Z',
  menu: 'M4 6h16 M4 12h16 M4 18h16',
  save: 'M15.2 3a2 2 0 0 1 1.4.6l3.8 3.8a2 2 0 0 1 .6 1.4V19a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2z M17 21v-7a1 1 0 0 0-1-1H8a1 1 0 0 0-1 1v7 M7 3v4a1 1 0 0 0 1 1h7',
  'folder-open': 'm6 14 1.5-2.9A2 2 0 0 1 9.24 10H20a2 2 0 0 1 1.94 2.5l-1.54 6a2 2 0 0 1-1.95 1.5H4a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h3.9a2 2 0 0 1 1.69.9l.81 1.2a2 2 0 0 0 1.67.9H18a2 2 0 0 1 2 2v2',
  'layout-template': 'M4 3h16a1 1 0 0 1 1 1v5a1 1 0 0 1-1 1H4a1 1 0 0 1-1-1V4a1 1 0 0 1 1-1Z M4 14h7a1 1 0 0 1 1 1v5a1 1 0 0 1-1 1H4a1 1 0 0 1-1-1v-5a1 1 0 0 1 1-1Z M16 14h4a1 1 0 0 1 1 1v5a1 1 0 0 1-1 1h-4a1 1 0 0 1-1-1v-5a1 1 0 0 1 1-1Z',
  'chevron-up': 'm18 15-6-6-6 6',
  'a-arrow-up': 'M3.5 13h6 M2 16l4.5-9 4.5 9 M18 16V7 M14 11l4-4 4 4',
  'a-arrow-down': 'M3.5 13h6 M2 16l4.5-9 4.5 9 M18 7v9 M14 12l4 4 4-4',
  'valign-top': 'M4 5h16 M4 9h10 M4 13h14',
  'valign-middle': 'M4 8h16 M4 12h10 M4 16h14',
  'valign-bottom': 'M4 11h16 M4 15h10 M4 19h14',
  'indent-increase': 'M21 6H11 M21 12H11 M21 18H11 M3 8l4 4-4 4',
  'indent-decrease': 'M21 6H11 M21 12H11 M21 18H11 M7 8l-4 4 4 4',
  currency: 'M12 2v20 M17 5H9.5a3.5 3.5 0 0 0 0 7h5a3.5 3.5 0 0 1 0 7H6',
  percent: 'M19 5 5 19 M4 6.5a2.5 2.5 0 1 0 5 0a2.5 2.5 0 1 0-5 0 M15 17.5a2.5 2.5 0 1 0 5 0a2.5 2.5 0 1 0-5 0',
  hash: 'M4 9h16 M4 15h16 M10 3 8 21 M16 3 14 21',
  'decimal-inc': 'M4 11h.01 M8 8a2 2 0 1 1 4 0v4a2 2 0 1 1-4 0Z M15 8a2 2 0 1 1 4 0v4a2 2 0 1 1-4 0Z M7 19h10 M14 16l3 3-3 3',
  'decimal-dec': 'M4 11h.01 M8 8a2 2 0 1 1 4 0v4a2 2 0 1 1-4 0Z M15 8a2 2 0 1 1 4 0v4a2 2 0 1 1-4 0Z M17 19H7 M10 16l-3 3 3 3',
  eraser: 'm7 21-4.3-4.3c-1-1-1-2.5 0-3.4l9.6-9.6c1-1 2.5-1 3.4 0l5.6 5.6c1 1 1 2.5 0 3.4L13 21 M22 21H7 M5 11l9 9',
  'check-square': 'm9 11 3 3L22 4 M21 12v7a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h11',
  'file-spreadsheet': 'M15 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V7Z M14 2v4a2 2 0 0 0 2 2h4 M8 13h2 M14 13h2 M8 17h2 M14 17h2',
  'grid-3x3': 'M5 3h14a2 2 0 0 1 2 2v14a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2Z M3 9h18 M3 15h18 M9 3v18 M15 3v18',
  crosshair: 'M12 2a10 10 0 1 0 0 20 10 10 0 1 0 0-20Z M22 12h-4 M6 12H2 M12 6V2 M12 22v-4',
  calculator: 'M6 2h12a2 2 0 0 1 2 2v16a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2Z M8 6h8v4H8V6Z M8 14h.01 M12 14h.01 M16 14h.01 M8 18h.01 M12 18h.01 M16 18h.01',
  sparkles: 'M9.937 15.5A2 2 0 0 0 8.5 14.063l-6.135-1.582a.5.5 0 0 1 0-.962L8.5 9.936A2 2 0 0 0 9.937 8.5l1.582-6.135a.5.5 0 0 1 .963 0L14.063 8.5A2 2 0 0 0 15.5 9.937l6.135 1.581a.5.5 0 0 1 0 .964L15.5 14.063a2 2 0 0 0-1.437 1.437l-1.582 6.135a.5.5 0 0 1-.963 0z M20 3v4 M22 5h-4 M4 17v2 M5 18H3',
  'columns-2': 'M5 3h14a2 2 0 0 1 2 2v14a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2Z M12 3v18',
  layers: 'm12.83 2.18a2 2 0 0 0-1.66 0L2.6 6.08a1 1 0 0 0 0 1.83l8.58 3.91a2 2 0 0 0 1.66 0l8.58-3.9a1 1 0 0 0 0-1.83Z m-10.23 9.79 8.58 3.9a2 2 0 0 0 1.66 0l8.58-3.9 m-18.82 4.99 8.58 3.9a2 2 0 0 0 1.66 0l8.58-3.9',
  'zoom-in': 'M11 3a8 8 0 1 0 0 16 8 8 0 1 0 0-16Z M21 21l-4.35-4.35 M11 8v6 M8 11h6',
  'copy-x': 'm12 13.5 4 4 M16 13.5l-4 4 M8 8h12a2 2 0 0 1 2 2v10a2 2 0 0 1-2 2H8a2 2 0 0 1-2-2V10a2 2 0 0 1 2-2Z M4 16a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h10a2 2 0 0 1 2 2',
  heart: 'M19 14c1.49-1.46 3-3.21 3-5.5A5.5 5.5 0 0 0 16.5 3c-1.76 0-3 .5-4.5 2-1.5-1.5-2.74-2-4.5-2A5.5 5.5 0 0 0 2 8.5c0 2.3 1.5 4.05 3 5.5l7 7Z',
  pencil: 'M17 3a2.85 2.83 0 1 1 4 4L7.5 20.5 2 22l1.5-5.5Z M15 5l4 4',
  'border-bottom': 'M4 20h16 M4 4h.01 M9 4h.01 M15 4h.01 M20 4h.01 M4 9h.01 M20 9h.01 M4 15h.01 M20 15h.01 M12 12h.01',
  'border-top': 'M4 4h16 M4 20h.01 M9 20h.01 M15 20h.01 M20 20h.01 M4 9h.01 M20 9h.01 M4 15h.01 M20 15h.01 M12 12h.01',
  'border-left': 'M4 4v16 M20 4h.01 M20 9h.01 M20 15h.01 M20 20h.01 M9 4h.01 M15 4h.01 M9 20h.01 M15 20h.01 M12 12h.01',
  'border-right': 'M20 4v16 M4 4h.01 M4 9h.01 M4 15h.01 M4 20h.01 M9 4h.01 M15 4h.01 M9 20h.01 M15 20h.01 M12 12h.01',
  'border-none': 'M4 4h.01 M9 4h.01 M15 4h.01 M20 4h.01 M4 9h.01 M12 9h.01 M20 9h.01 M4 15h.01 M12 15h.01 M20 15h.01 M4 20h.01 M9 20h.01 M15 20h.01 M20 20h.01',
  'border-outer': 'M4 4h16v16H4Z M12 8v.01 M12 12v.01 M12 16v.01 M8 12h.01 M16 12h.01',
  'border-thick-outer': 'M3.5 3.5h17v17h-17Z M5 5h14v14H5Z M12 9v.01 M12 15v.01 M9 12h.01 M15 12h.01',
  'border-double-bottom': 'M4 18h16 M4 21h16 M4 4h.01 M12 4h.01 M20 4h.01 M4 11h.01 M20 11h.01',
  'border-top-double-bottom': 'M4 4h16 M4 18h16 M4 21h16 M4 11h.01 M12 11h.01 M20 11h.01',
} as const);

export type IconName = keyof typeof ICONS;

export const ICON_NAMES: readonly IconName[] = Object.freeze(
  Object.keys(ICONS) as IconName[],
);

export const DEFAULT_ICON_SIZE = 16;
export const DEFAULT_ICON_STROKE_WIDTH = 1.5;

/**
 * Single source of the RSpreadsheet brand mark (`viewBox="0 0 1024 1024"`, transparent background):
 * a white slab "R" over a slanted sheet that turns into a flying arrow, in red, orange, cyan and navy.
 * `docs/images/logo.svg` is the same drawing with finer coordinates.
 */
export const BRAND_LOGO_SVG =
  '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1024 1024" width="64" height="64">' +
  '<path fill="#162133" d="M12 894l187-398c16-38 45-64 84-76l442-138 82-8 15 27v65l-19 50-1 17 69-70-5 67-87 92c-51 55-98 77-170 98l-92 34c-36 12-45 32-60 60-13 26-37 46-64 57zM757 235l20-2 73-16-49 47-66 6z"/>' +
  '<path fill="#0F1629" d="M1011 137l-72 141-55 56 6-78 56-65zM1012 159l-93 344-19-72-23-9 5-71 53-53-15 68 28-81zM533 750l-31 75c-25 12-53 18-80 23l30-73zM435 780l-28 68c-41 2-81-5-118-21zM456 760c29-30 25-62 66-82l41-2-24 57z"/>' +
  '<path fill="#E74722" d="M219 531l17-35c10-20 28-34 48-43l57-17-31 66zM185 605l28-60 91-28-28 60zM149 680l29-61 91-28-28 60zM114 755l29-61 92-29-28 61zM76 837l31-68 93-29-30 67zM325 498l31-67 104-32-30 66zM461 425l14-31 104-32-30 66-32 23h-56zM810 335l32-34 36-33-6 78-69 70zM676 461c-20 22-48 65-74 76l-20-15v-28l45-14c17-5 33-12 49-19zM698 130c-6 46-28 85-64 113l-117 69 141-57c-6 14-13 28-23 39l-352 110c-46 14-76 39-97 83l-54 115c13-64 23-142 67-193 30-35 57-44 98-60 141-53 282-125 401-219zM623 721l-29 74-74 23 31-74z"/>' +
  '<path fill="#07B1D0" d="M291 572l28-60 94-29v51zM257 647l28-61 105-32-28 59zM470 490h51l-9 14-42 12zM470 529l40-13-11 23h-29zM378 609l16-39h6v32zM222 721l28-60 106-33-28 60zM343 683l28-61 20-6v52zM185 802l30-66 107-34-30 65zM307 762l30-65 31-9 13-13h56c-7 31-29 55-59 65zM564 423l30-66 15-5 103-2c-43 42-91 58-148 73zM549 440l80-25c39-14 72-37 102-66l65-1-32 38-34 25c-37 30-81 53-128 64l-33 11zM644 340c37-15 74-35 105-60l40-4-63 62zM1010 138l-120 117-70 7 52-51zM842 498l-66 111c-32 49-71 75-128 89l29-70c48-18 91-49 126-88z"/>' +
  '<path fill="#0F86AA" d="M797 348l-8 81c-20 22-43 44-69 60l10-76zM658 634l-28 70-73 23 25-61 18-14z"/>' +
  '<path fill="#D13F23" d="M663 235l55-4 59 4-38 35h-9zM917 379l2 122-42-79z"/>' +
  '<path fill="#FE7430" d="M744 337l64-63 70-6-68 67zM774 462c-50 74-99 122-188 148l-121 35 26-58 107-34c70-18 123-41 176-91zM663 235l323-97-118 62-91 35zM771 640l-18 41c-29 61-76 94-141 109l30-75c52-13 94-33 129-75z"/>' +
  '<path fill="#fff" fill-rule="evenodd" stroke="#0F1629" stroke-width="32" stroke-miterlimit="6" paint-order="stroke" d="M386 442h125c44 0 81 20 81 69 0 31-16 53-45 66l35 55 20 4v37h-64l-46-89h-31v47l19 4v38h-94v-38l19-4v-148l-19-3zM461 484h43c19 0 31 12 31 30 0 20-12 30-31 32h-43z"/>' +
  '</svg>';

/**
 * The same mark for small sizes (below 32px): the "R" is 1.5 times larger and the slivers around it
 * are left out, so the letter still reads at 16px. Also used for `favicon.svg` and the small `.ico` sizes.
 */
export const BRAND_LOGO_SMALL_SVG =
  '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1024 1024" width="64" height="64">' +
  '<path fill="#162133" d="M0 903l192-408c16-38 46-65 85-77l453-141 84-8 16 27v67l-20 51-1 17 71-72-5 69-89 94c-53 57-101 79-174 100l-95 35c-37 13-46 33-61 62-14 27-38 47-65 58zM763 228l21-2 74-16-50 48-68 6z"/>' +
  '<path fill="#0F1629" d="M1023 128l-74 144-56 58 6-81 57-66zM1024 151l-95 351-19-73-24-9 5-73 54-54-15 70 28-84zM533 756l-31 76c-26 13-54 19-82 24l30-74zM433 787l-29 69c-41 3-83-5-121-21zM454 766c31-31 26-63 68-84l42-2-24 59z"/>' +
  '<path fill="#E74722" d="M212 531l17-36c11-20 29-34 50-43l58-18-32 68zM177 607l29-62 93-28-29 61zM141 684l29-62 94-29-29 62zM105 761l29-62 94-30-29 62zM65 845l33-69 95-30-32 68zM817 331l33-35 37-34-6 80-71 72zM680 459c-21 23-50 67-76 78l-20-15v-28l46-15c17-5 34-12 50-20zM702 121c-5 47-28 87-66 116l-119 71 145-59c-6 14-14 29-24 40l-361 112c-46 15-78 41-98 85l-56 118c14-65 24-145 69-197 31-36 57-46 99-62 146-54 289-127 411-224zM626 726l-30 76-75 24 30-76z"/>' +
  '<path fill="#07B1D0" d="M286 574l28-62 97-30v53zM251 650l28-62 108-33-28 61zM215 726l29-62 108-34-28 62zM339 688l29-63 20-7v54zM177 809l31-68 109-34-31 66zM302 768l31-66 31-10 14-13h57c-7 32-29 56-61 66zM566 421l30-68 16-5 105-2c-44 43-94 59-151 75zM550 439l82-26c39-14 74-38 104-68l67-1-33 39-35 25c-38 32-83 55-131 66l-33 11zM648 336c37-16 75-36 107-62l40-3-64 62zM1022 129l-123 120-72 7 54-52zM850 498l-67 113c-33 51-73 77-131 92l29-73c49-18 93-50 129-89z"/>' +
  '<path fill="#0F86AA" d="M803 344l-7 83c-21 23-45 45-71 62l10-79zM662 637l-29 72-74 23 25-62 19-14z"/>' +
  '<path fill="#D13F23" d="M667 229l56-4 60 4-39 35-9 1zM926 376l2 125-42-81z"/>' +
  '<path fill="#FE7430" d="M749 333l66-64 72-7-70 69zM781 461c-52 76-102 125-193 151l-124 36 26-60 110-34c72-19 126-42 181-93zM667 229l330-100-121 64-93 36zM777 643l-19 42c-29 63-77 97-143 112l30-77c53-13 97-34 132-77z"/>' +
  '<path fill="#fff" fill-rule="evenodd" stroke="#0F1629" stroke-width="44" stroke-miterlimit="6" paint-order="stroke" d="M327 377h192c68 0 125 32 125 107 0 47-24 81-68 100l52 85 32 6v57h-99l-70-136h-48v72l29 6v58h-145v-58l30-6v-227l-30-6zM443 441h66c29 0 47 19 47 48 0 29-18 46-47 48h-66z"/>' +
  '</svg>';

export interface RenderBrandLogoOptions {
  /** Optional CSS class attribute. */
  readonly className?: string;
  /** Accessible label; when omitted, `aria-hidden="true"` is emitted. */
  readonly ariaLabel?: string;
}

/**
 * Renders the self-contained RSpreadsheet brand mark at the requested pixel size. Below 32px it uses
 * `BRAND_LOGO_SMALL_SVG`.
 */
export function renderBrandLogoSvg(
  size: number = 28,
  options: RenderBrandLogoOptions = {},
): string {
  const safeSize = Number.isFinite(size) && size > 0 ? Math.round(size) : 28;
  const classAttr = options.className ? ` class="${escapeAttr(options.className)}"` : '';
  const ariaAttr = options.ariaLabel
    ? ` role="img" aria-label="${escapeAttr(options.ariaLabel)}"`
    : ' aria-hidden="true"';

  return (safeSize < 32 ? BRAND_LOGO_SMALL_SVG : BRAND_LOGO_SVG).replace(
    'width="64" height="64">',
    `width="${safeSize}" height="${safeSize}"${classAttr}${ariaAttr}>`,
  );
}

export interface RenderIconSvgOptions {
  /** Pixel width and height of the SVG element (default: 16). */
  readonly size?: number;
  /** Stroke thickness (default: 1.5, matching docs/DESIGN.md). */
  readonly strokeWidth?: number;
  /** Stroke color (default: "currentColor"). */
  readonly color?: string;
  /** Optional CSS class attribute. */
  readonly className?: string;
  /** Accessible label; when omitted, `aria-hidden="true"` is emitted. */
  readonly ariaLabel?: string;
}

/** Type guard checking whether a string is a built-in icon name. */
export function hasIcon(name: string): name is IconName {
  return Object.hasOwn(ICONS, name);
}

/** Returns the SVG path `d` string for a built-in icon. */
export function getIconPath(name: IconName): string {
  if (!hasIcon(name)) {
    throw new RangeError(`Unknown icon name: "${String(name)}"`);
  }
  return ICONS[name];
}

/** Renders a self-contained, attribute-escaped `<svg>` markup string for any built-in icon. */
export function renderIconSvg(
  name: IconName,
  options: RenderIconSvgOptions = {},
): string {
  if (!hasIcon(name)) {
    throw new RangeError(`Unknown icon name: "${String(name)}"`);
  }
  const path = ICONS[name];
  const size = options.size ?? DEFAULT_ICON_SIZE;
  const strokeWidth = options.strokeWidth ?? DEFAULT_ICON_STROKE_WIDTH;
  const color = escapeAttr(options.color ?? 'currentColor');
  const classAttr = options.className ? ` class="${escapeAttr(options.className)}"` : '';
  const ariaAttr = options.ariaLabel
    ? ` role="img" aria-label="${escapeAttr(options.ariaLabel)}"`
    : ' aria-hidden="true"';

  return (
    `<svg xmlns="http://www.w3.org/2000/svg" width="${size}" height="${size}" viewBox="0 0 24 24"` +
    ` fill="none" stroke="${color}" stroke-width="${strokeWidth}"` +
    ` stroke-linecap="round" stroke-linejoin="round"${classAttr}${ariaAttr}>` +
    `<path d="${path}"/></svg>`
  );
}

function escapeAttr(value: string): string {
  return value
    .replace(/&/g, '&amp;')
    .replace(/"/g, '&quot;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}
