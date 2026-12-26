import { WasmBackendAdapter } from '@rspreadsheet/core';
import { RSpreadsheet } from '@rspreadsheet/react';
import { StrictMode, createElement as h, useEffect, useRef, useState } from 'react';
import { createRoot } from 'react-dom/client';

window.events = [];

function Sheet(props) {
  const ref = useRef(null);
  const [backend, setBackend] = useState();
  useEffect(() => {
    const adapter = new WasmBackendAdapter();
    void adapter.init().then(() => setBackend(adapter));
    return () => adapter.dispose();
  }, []);
  useEffect(() => {
    window.api = ref.current;
    window.book = backend;
  });
  return h(RSpreadsheet, {
    ref,
    backend,
    style: { display: 'block', height: 500 },
    onCellChange: (e) => window.events.push(['cell', e.kind, e.snapshot?.displayText]),
    onSheetChange: (e) => window.events.push(['sheet', e.kind]),
    onError: (e) => window.events.push(['error', e.message]),
    ...props,
  });
}

const root = createRoot(document.getElementById('root'));
window.render = (props) => root.render(h(StrictMode, null, props && h(Sheet, props)));
window.render({});
window.ready = true;
