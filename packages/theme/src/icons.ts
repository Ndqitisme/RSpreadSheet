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
  '<path fill="#E74722" d="M613 825l-21 91 92-36 21-90zM106 581l41-162c10-42 51-83 91-97l306-108c10-18 22-35 28-55-39 24-81 44-125 54 75-50 120-79 130-176-35 35-69 69-111 95l-28 17-44 24-42 22-33 15-87 39c-95 42-133 148-130 245l1 45z"/>' +
  '<path fill="#FE7430" d="M726 782l-20 89c86-27 136-107 154-191-36 48-78 79-134 102zM607 116l80 45v3l26-5 38-36 251-116z"/>' +
  '<path fill="#D13F23" d="M904 349l4 4 57 96 1-6-23-158-36 50z"/>' +
  '<path fill="#07B1D0" d="M754 662l-22 95c109-40 160-162 162-271-31 74-73 132-140 176z"/>' +
  '<path fill="#0F86AA" d="M688 691v34h-53l-17 76 92-35 21-92z"/>' +
  '<path fill="#D13F23" d="M607 116l80 45v3l26-5 38-36z"/>' +
  '<path fill="#0F1629" d="M310 941c45 21 99 24 148 18l18-82zM498 869l-20 89 91-31 22-93zM712 157l-23 5-125 44-325 114c-45 16-84 57-95 103l-38 161v1l-106 439 416-151c34-12 64-44 78-77 17-41 14-63 61-85l7 15h32c-26 15-56 23-66 56l-10 32-17 32 95-36 19-84h14 60v-67c80-42 142-88 172-177l45-133 2-13 34-46 24 158 58-448-26 9-249 113z"/>' +
  '<path fill="#E74722" d="M85 858l-23 97 110-40 23-96zM113 741l-22 94 109-39 22-94zM141 624l-22 94 108-39 22-94zM170 507l-23 94 107-38 22-94zM673 431l3 59 42-86zM175 484l107-38 24-103-58 20c-27 10-53 39-60 67zM327 335l-24 104 35-13v-83h92l11-48zM463 287l-13 56h105l22-96zM809 166l-52 65 75 3 5 106 56-80-5-98z"/>' +
  '<path fill="#FE7430" d="M518 686l18-11-18-37zM622 572l30 49 20 4c95-43 142-120 167-217-36 51-78 95-136 123-18 8-41 12-58 22-8 5-15 13-23 19z"/>' +
  '<path fill="#07B1D0" d="M217 811l-23 97 116-43 23-96zM354 761l-22 96 68-24c28-10 52-39 59-67l9-39h-19zM362 727l-3 12 33-12zM244 694l-22 94 116-41 4-19-4-3v-65zM271 578l-22 94 89-32v-11l28-6v-79zM504 493c3 1 16 3 17 0 1-2 0-4 1-6zM491 451v27l37-13 3-14zM298 461l-22 94 90-32v-76l-18-4zM742 250c-45 53-76 78-140 103 28 15 47 31 63 59 36-19 61-47 90-74v119l64-91-6-113zM598 244l-23 98 37-13c42-15 79-45 105-80zM726 171c-27 23-56 39-87 55l94 4 50-62zM825 146l79-4 118-140-156 93z"/>' +
  '<path fill="#FE7430" d="M809 166l-52 65 74 3 57-72z"/>' +
  '<path fill="#0F86AA" d="M755 336v121l64-91-6-113z"/>' +
  '<path fill="#fff" d="M362 367v55l27 5v216l-27 6v54h132v-54l-26-6v-69h44l64 129h91v-54l-29-6-48-80c14-8 27-15 38-27 15-17 22-37 24-59 5-64-43-110-106-110zM468 518v-91h66c53 0 49 91-3 91z"/>' +
  '</svg>';

/**
 * The same mark for small sizes (below 32px): the "R" is 1.4 times larger and the slivers around it
 * are left out, so the letter still reads at 16px. Also used for `favicon.svg` and the small `.ico` sizes.
 */
export const BRAND_LOGO_SMALL_SVG =
  '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1024 1024" width="64" height="64">' +
  '<path fill="#E74722" d="M613 825l-21 91 92-36 21-90zM106 581l41-162c10-42 51-83 91-97l306-108c10-18 22-35 28-55-39 24-81 44-125 54 75-50 120-79 130-176-35 35-69 69-111 95l-28 17-44 24-42 22-33 15-87 39c-95 42-133 148-130 245l1 45z"/>' +
  '<path fill="#FE7430" d="M726 782l-20 89c86-27 136-107 154-191-36 48-78 79-134 102zM607 116l80 45v3l26-5 38-36 251-116z"/>' +
  '<path fill="#D13F23" d="M904 349l4 4 57 96 1-6-23-158-36 50z"/>' +
  '<path fill="#07B1D0" d="M754 662l-22 95c109-40 160-162 162-271-31 74-73 132-140 176z"/>' +
  '<path fill="#0F86AA" d="M688 691v34h-53l-17 76 92-35 21-92z"/>' +
  '<path fill="#D13F23" d="M607 116l80 45v3l26-5 38-36z"/>' +
  '<path fill="#0F1629" d="M310 941c45 21 99 24 148 18l18-82zM498 869l-20 89 91-31 22-93zM712 157l-23 5-125 44-325 114c-45 16-84 57-95 103l-38 161v1l-106 439 416-151c34-12 64-44 78-77 17-41 14-63 61-85l7 15h32c-26 15-56 23-66 56l-10 32-17 32 95-36 19-84h14 60v-67c80-42 142-88 172-177l45-133 2-13 34-46 24 158 58-448-26 9-249 113z"/>' +
  '<path fill="#E74722" d="M85 858l-23 97 110-40 23-96zM113 741l-22 94 109-39 22-94zM141 624l-22 94 108-39 22-94zM170 507l-23 94 107-38 22-94zM175 484l107-38 24-103-58 20c-27 10-53 39-60 67zM463 287l-13 56h105l22-96zM809 166l-52 65 75 3 5 106 56-80-5-98z"/>' +
  '<path fill="#FE7430" d="M622 572l30 49 20 4c95-43 142-120 167-217-36 51-78 95-136 123-18 8-41 12-58 22-8 5-15 13-23 19z"/>' +
  '<path fill="#07B1D0" d="M217 811l-23 97 116-43 23-96zM354 761l-22 96 68-24c28-10 52-39 59-67l9-39h-19zM244 694l-22 94 116-41 4-19-4-3v-65zM271 578l-22 94 89-32v-11l28-6v-79zM742 250c-45 53-76 78-140 103 28 15 47 31 63 59 36-19 61-47 90-74v119l64-91-6-113zM598 244l-23 98 37-13c42-15 79-45 105-80zM726 171c-27 23-56 39-87 55l94 4 50-62zM825 146l79-4 118-140-156 93z"/>' +
  '<path fill="#FE7430" d="M809 166l-52 65 74 3 57-72z"/>' +
  '<path fill="#0F86AA" d="M755 336v121l64-91-6-113z"/>' +
  '<path fill="#fff" stroke="#0F1629" stroke-width="50" stroke-miterlimit="6" paint-order="stroke" d="M301 300v77l38 7v302l-38 9v75h185v-75l-37-9v-96h62l90 180h127v-75l-41-9-67-112c20-11 38-21 53-38 21-23 31-51 34-82 7-90-60-154-148-154zM449 511v-127h93c74 0 68 127-4 127z"/>' +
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
