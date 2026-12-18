// Đọc file DWG ngay trong trình duyệt (WebAssembly), không gửi file đi đâu.
// Trả về đường, đa tuyến, block và nhãn số đo trên mọi layer; layer "0AL-" là layer người dùng đánh dấu để bóc.
import { LibreDwg, Dwg_File_Type } from './vendor/libredwg/dist/libredwg-web.js';

let lib = null;
const say = (m) => self.postMessage({ type: 'log', m });

self.onmessage = async (e) => {
  const { id, name, buf } = e.data;
  try {
    if (!lib) {
      say('Khởi động bộ đọc DWG (lần đầu mất vài giây)…');
      lib = await LibreDwg.create(new URL('./vendor/libredwg/wasm', import.meta.url).href);
    }
    say(`Đang đọc ${name} (${(buf.byteLength / 1048576).toFixed(1)} MB)…`);
    const t0 = performance.now();
    const dwg = lib.dwg_read_data(new Uint8Array(buf), Dwg_File_Type.DWG);
    if (!dwg) throw new Error('Không đọc được file: có thể không phải DWG, file hỏng hoặc phiên bản chưa hỗ trợ.');
    const db = lib.convert(dwg);
    try { lib.dwg_free && lib.dwg_free(dwg); } catch (_) {}
    const ents = db.entities || [];
    const layers = {};
    const items = [];
    const texts = [];
    const circles = [];
    const AXL = /^(?:[A-Z]{1,2}|\d{1,2}[A-Z]?|[A-Z]\d{1,2}|\d{1,2}[.\-]\d{1,2})'?$/i;
    let nax = 0;
    const clean = (t) => String(t || '').replace(/\\[A-Za-z][^;\\{}]*;/g, '').replace(/[{}]/g, '').replace(/\\P/g, ' ').trim();
    for (const x of ents) {
      const L = String(x.layer || '').normalize('NFC');
      layers[L] = (layers[L] || 0) + 1;
      const mark = /^0AL-/i.test(L);
      if (!mark && items.length + texts.length > 150000) continue;
      if (x.type === 'LWPOLYLINE' && Array.isArray(x.vertices)) {
        items.push({ l: L, h: x.handle, c: ((x.flag & 1) === 1 || (x.flag & 512) === 512), v: x.vertices.map((p) => [p.x, p.y]) });
      } else if (x.type === 'LINE' && x.startPoint && x.endPoint) {
        items.push({ l: L, h: x.handle, c: false, v: [[x.startPoint.x, x.startPoint.y], [x.endPoint.x, x.endPoint.y]] });
      } else if (x.type === 'CIRCLE' && x.center) {
        if (circles.length < 30000 && x.radius >= 100 && x.radius <= 2500) circles.push({ l: L, x: x.center.x, y: x.center.y, r: x.radius });
      } else if ((x.type === 'TEXT' || x.type === 'MTEXT' || x.type === 'ATTRIB')) {
        const src = x.type === 'ATTRIB' && x.text && typeof x.text === 'object' ? x.text : x;
        const t = clean(typeof src.text === 'string' ? src.text : (src.contents ?? x.contents));
        const al = (src.halign || src.valign) && src.endPoint ? src.endPoint : null;
        const p = al || x.insertionPoint || src.startPoint || {};
        if (t && t.length <= 5 && AXL.test(t) && nax < 20000) { nax++; texts.push({ l: L, t, x: p.x, y: p.y, ax: 1 }); continue; }
        if (t && (mark || /\d\s*[xX×*]\s*\d|\d\s*m2?\b|[+-]\s?\d{1,3}[.,]\d{3}|TẦNG|HẦM|BLOCK|MÁI/i.test(t)) && texts.length < 20000) texts.push({ l: L, t, x: p.x, y: p.y });
      } else if (x.type === 'INSERT' && x.insertionPoint) {
        items.push({ l: L, h: x.handle, c: false, ins: x.name || x.blockName || '', v: [[x.insertionPoint.x, x.insertionPoint.y]] });
      } else if ((x.type === 'POLYLINE2D' || x.type === 'POLYLINE') && Array.isArray(x.vertices)) {
        items.push({ l: L, h: x.handle, c: ((x.flag & 1) === 1 || (x.flag & 512) === 512), v: x.vertices.map((p) => [p.x ?? p.point?.x, p.y ?? p.point?.y]) });
      }
    }
    self.postMessage({ type: 'done', id, name, ms: Math.round(performance.now() - t0), total: ents.length, layers, items, texts, circles });
  } catch (err) {
    self.postMessage({ type: 'error', id, name, err: String((err && err.message) || err) });
  }
};
