/* Lập HỒ SƠ THANH TOÁN đợt mới từ chính file đợt trước của anh Thắng (HĐ 333A).
   Sửa thẳng vào XML của file gốc, chỉ đúng các ô cần đổi; mọi phần khác (định dạng, hình, công thức, sheet khác) giữ nguyên từng byte.
   Làm như tools/lap_dot_moi.ps1 + ghi_dbkl.ps1:
     1. THKL cột E (lũy kế kỳ trước) = giá trị cột G của đợt trước (hoặc KL được duyệt).
     2. KLHT cột M: đặt lại phần làm tròn để khớp cột O đợt trước.
     3. GTTT mục (i): thêm dòng "Thanh toán đợt N-1".
     4. Đổi số đợt (COVER!B11, GTTT!D7) và ngày giai đoạn (GTTT!A9).
     5. Ghi các mục DBKL mới vào cuối sheet DBKL của block, cộng vào SUBTOTAL của đúng dòng công việc (không chèn giữa sheet nên không ô công thức nào bị xô lệch).
   Excel tự tính lại toàn bộ khi mở (fullCalcOnLoad). Dùng được cả trong trình duyệt và Node (truyền JSZip vào). */
(function (root) {
  const XE = (s) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  const XU = (s) => String(s).replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&#(\d+);/g, (_, n) => String.fromCharCode(+n)).replace(/&amp;/g, '&');
  const colN = (c) => { let n = 0; for (const ch of c) n = n * 26 + ch.charCodeAt(0) - 64; return n; };
  const colL = (n) => { let s = ''; while (n) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = (n - 1 - m) / 26; } return s; };
  const CELL_RE = /<c r="([A-Z]+)(\d+)"([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;

  class Book {
    static async open(JSZip, data) {
      const b = new Book(); b.zip = await JSZip.loadAsync(data); b.sheets = {}; b.dirty = new Set(); b.log = [];
      b.wbXml = await b.zip.file('xl/workbook.xml').async('string');
      const rels = await b.zip.file('xl/_rels/workbook.xml.rels').async('string');
      const rid = {}; for (const m of rels.matchAll(/<Relationship [^>]*?Id="([^"]+)"[^>]*?Target="([^"]+)"/g)) rid[m[1]] = m[2];
      for (const m of rels.matchAll(/<Relationship [^>]*?Target="([^"]+)"[^>]*?Id="([^"]+)"/g)) rid[m[2]] = rid[m[2]] || m[1];
      b.path = {}; for (const m of b.wbXml.matchAll(/<sheet [^>]*?name="([^"]+)"[^>]*?r:id="([^"]+)"/g)) { const t = rid[m[2]]; b.path[XU(m[1])] = 'xl/' + t.replace(/^\/?xl\//, ''); }
      b.sst = [];
      const sf = b.zip.file('xl/sharedStrings.xml');
      if (sf) { const x = await sf.async('string'); for (const m of x.matchAll(/<si>([\s\S]*?)<\/si>/g)) b.sst.push(XU([...m[1].matchAll(/<t[^>]*>([\s\S]*?)<\/t>/g)].map((q) => q[1]).join(''))); }
      return b;
    }
    has(name) { return !!this.path[name]; }
    async xml(name) { if (!(name in this.sheets)) { const p = this.path[name]; if (!p) throw new Error('Không có sheet ' + name); this.sheets[name] = await this.zip.file(p).async('string'); } return this.sheets[name]; }
    rowSpan(x, r) { const k = x.indexOf(`<row r="${r}"`); if (k < 0) return null; const gt = x.indexOf('>', k); if (x[gt - 1] === '/') return [k, gt + 1, true]; const e = x.indexOf('</row>', gt); return [k, e + 6, false]; }
    parse(attrs, inner) {
      const s = (attrs.match(/ s="(\d+)"/) || [])[1], t = (attrs.match(/ t="(\w+)"/) || [])[1];
      let f = null, shared = false, v = null, text = null;
      if (inner) {
        const fm = inner.match(/<f([^>]*?)(?:\/>|>([\s\S]*?)<\/f>)/); if (fm) { f = fm[2] != null ? XU(fm[2]) : ''; shared = / t="shared"/.test(fm[1]); }
        const vm = inner.match(/<v>([\s\S]*?)<\/v>/); if (vm) v = XU(vm[1]);
        const im = inner.match(/<is>([\s\S]*?)<\/is>/); if (im) text = XU([...im[1].matchAll(/<t[^>]*>([\s\S]*?)<\/t>/g)].map((q) => q[1]).join(''));
      }
      if (t === 's' && v != null) text = this.sst[+v]; else if (t === 'str' && v != null) text = v;
      const num = t == null || t === 'n' ? (v != null && v !== '' ? +v : null) : null;
      return { s, t, f, shared, v, text, num };
    }
    async row(name, r) {
      const x = await this.xml(name), sp = this.rowSpan(x, r), o = {}; if (!sp || sp[2]) return o;
      const seg = x.slice(sp[0], sp[1]); for (const m of seg.matchAll(CELL_RE)) o[m[1]] = this.parse(m[3], m[4]); return o;
    }
    async cell(name, ref) { const m = ref.match(/^([A-Z]+)(\d+)$/); return (await this.row(name, +m[2]))[m[1]] || {}; }
    cellXml(ref, val, s) {
      const sa = s != null ? ` s="${s}"` : '';
      if (val == null) return `<c r="${ref}"${sa}/>`;
      if (typeof val === 'number') return isFinite(val) ? `<c r="${ref}"${sa}><v>${val}</v></c>` : `<c r="${ref}"${sa}/>`;
      const str = String(val);
      if (str.startsWith('=')) return `<c r="${ref}"${sa}><f>${XE(str.slice(1))}</f></c>`;
      return `<c r="${ref}"${sa} t="inlineStr"><is><t xml:space="preserve">${XE(str)}</t></is></c>`;
    }
    async set(name, ref, val, keepStyle = true) {
      let x = await this.xml(name); const [, col, rs] = ref.match(/^([A-Z]+)(\d+)$/), r = +rs;
      let sp = this.rowSpan(x, r);
      if (!sp) { // thêm dòng mới đúng thứ tự
        let at = x.indexOf('</sheetData>'); const re = /<row r="(\d+)"/g; let m; while ((m = re.exec(x))) { if (+m[1] > r) { at = m.index; break; } }
        x = x.slice(0, at) + `<row r="${r}"></row>` + x.slice(at); sp = this.rowSpan(x, r);
      } else if (sp[2]) { const seg = x.slice(sp[0], sp[1]).replace(/\/>$/, '></row>'); x = x.slice(0, sp[0]) + seg + x.slice(sp[1]); sp = this.rowSpan(x, r); }
      let seg = x.slice(sp[0], sp[1]); let done = false;
      seg = seg.replace(CELL_RE, (all, c, rr, attrs, inner) => {
        if (c !== col || +rr !== r) return all; done = true;
        const old = this.parse(attrs, inner); if (old.shared && old.f) this.log.push(`[CẦN XEM] ${name}!${ref} là ô gốc của công thức dùng chung: không sửa`);
        if (old.shared && old.f) return all;
        return this.cellXml(ref, val, keepStyle ? old.s : null);
      });
      if (!done) { // chèn ô theo thứ tự cột
        const n = colN(col); let pos = seg.lastIndexOf('</row>'); const re = /<c r="([A-Z]+)\d+"/g; let m;
        while ((m = re.exec(seg))) { if (colN(m[1]) > n) { pos = m.index; break; } }
        seg = seg.slice(0, pos) + this.cellXml(ref, val, null) + seg.slice(pos);
      }
      this.sheets[name] = x.slice(0, sp[0]) + seg + x.slice(sp[1]); this.dirty.add(name);
    }
    async lastRow(name) { const x = await this.xml(name); const k = x.lastIndexOf('<row r="'); return k < 0 ? 0 : +x.slice(k + 8, x.indexOf('"', k + 8)); }
    async appendRows(name, rows) { // rows: [{r, cells:{col:{v,s}}, ht}]
      let x = await this.xml(name);
      const xmlRows = rows.map((o) => `<row r="${o.r}"${o.ht ? ` ht="${o.ht}" customHeight="1"` : ''}>` + Object.keys(o.cells).sort((a, b) => colN(a) - colN(b)).map((c) => this.cellXml(c + o.r, o.cells[c].v, o.cells[c].s)).join('') + '</row>').join('');
      const at = x.lastIndexOf('</sheetData>'); x = x.slice(0, at) + xmlRows + x.slice(at);
      const last = rows.length ? rows[rows.length - 1].r : 0;
      x = x.replace(/<dimension ref="([A-Z]+)(\d+):([A-Z]+)(\d+)"/, (a, c1, r1, c2, r2) => `<dimension ref="${c1}${r1}:${c2}${Math.max(+r2, last)}"`);
      this.sheets[name] = x; this.dirty.add(name);
    }
    async save() {
      for (const n of this.dirty) this.zip.file(this.path[n], this.sheets[n]);
      if (this.zip.file('xl/calcChain.xml')) { // công thức đổi: bỏ chuỗi tính cũ, Excel tự lập lại
        this.zip.remove('xl/calcChain.xml');
        const ct = await this.zip.file('[Content_Types].xml').async('string'); this.zip.file('[Content_Types].xml', ct.replace(/<Override [^>]*PartName="\/xl\/calcChain\.xml"[^>]*\/>/, ''));
        const rl = await this.zip.file('xl/_rels/workbook.xml.rels').async('string'); this.zip.file('xl/_rels/workbook.xml.rels', rl.replace(/<Relationship [^>]*Target="calcChain\.xml"[^>]*\/>/, ''));
      }
      let w = this.wbXml;
      w = /<calcPr[^>]*\/>/.test(w) ? w.replace(/<calcPr([^>]*?)\/>/, (a, at) => `<calcPr${at.replace(/ fullCalcOnLoad="\d"/, '')} fullCalcOnLoad="1"/>`) : w.replace('</workbook>', '<calcPr fullCalcOnLoad="1"/></workbook>');
      this.zip.file('xl/workbook.xml', w);
      return this.zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE', compressionOptions: { level: 6 } });
    }
  }

  // mã hạng mục (I.1-001…) → dòng THKL, sheet DBKL và dòng công việc, đọc từ chính file
  async function mapCodes(b) {
    const map = {}, last = await b.lastRow('THKL'); let sec = '', cnt = 0;
    for (let r = 15; r <= last; r++) {
      const c = await b.row('THKL', r); const a = c.A || {};
      const lab = a.text != null ? String(a.text).trim() : null;
      if (lab && /^([IVXLC]+(\.\d+)+|[A-Z])$/.test(lab)) { sec = lab; continue; }
      const g = c.G || {}; const m = (g.f || '').match(/^\+?'?([^'!]+)'?!K(\d+)$/);
      if (!sec || !g.f) continue;
      cnt++; const code = `${sec}-${String(cnt).padStart(3, '0')}`; if (map[code]) continue;
      map[code] = { thkl: r, ten: (c.B || {}).text || '', dv: (c.C || {}).text || '', sheet: m ? m[1] : null, row: m ? +m[2] : null, gF: g.f };
    }
    return map;
  }

  function addMonth(dmy) { const [d, m, y] = dmy.split('/').map(Number); const dt = new Date(y, m, d); if (dt.getMonth() !== (m % 12)) dt.setDate(0); return `${String(dt.getDate()).padStart(2, '0')}/${String(dt.getMonth() + 1).padStart(2, '0')}/${dt.getFullYear()}`; }

  async function chuyenDot(b, o) { // o: {dot, daThanhToan, duyet:{thklRow:KL}, tuNgay, denNgay}
    const L = b.log, dot = +o.dot, duyet = o.duyet || {};
    const g67 = await b.cell('GTTT', 'C67'), g15 = await b.cell('GTTT', 'C15');
    const cu = { k: g67.num, c: g15.num };
    L.push(`Đợt trước: thực hiện đến cuối kỳ (c) = ${fm(cu.c)}; thanh toán lần này (k) = ${fm(cu.k)}`);
    // 1. THKL E = G
    const lastT = await b.lastRow('THKL'); let n1 = 0; const Gv = {};
    for (let r = 15; r <= lastT; r++) {
      const c = await b.row('THKL', r); const E = c.E || {}, G = c.G || {};
      if (G.f != null && G.f !== '' && (E.f == null)) { const v = duyet[r] != null ? +duyet[r] : (G.num ?? 0); Gv[r] = v; await b.set('THKL', 'E' + r, v); n1++; if (duyet[r] != null) L.push(`THKL dòng ${r}: dùng KL được duyệt ${duyet[r]} thay cho KL trình ${G.num}`); }
    }
    L.push(`THKL: chuyển lũy kế cột G sang cột E cho ${n1} dòng.`);
    // 2. KLHT M khớp O cũ
    const lastK = await b.lastRow('KLHT'); let nm = 0; const chinh = [];
    for (let r = 15; r <= lastK; r++) {
      const c = await b.row('KLHT', r); const M = c.M || {};
      if (!M.f || M.shared) continue;
      const mm = M.f.match(/^(ROUND\(J(\d+)\*H\2(\*[\d.]+)?,0\))([+-]\d+)?$/); if (!mm || +mm[2] !== r) continue;
      nm++;
      const jf = ((c.J || {}).f || '').match(/^\+?THKL!E(\d+)$/); const H = (c.H || {}).num, O = (c.O || {}).num;
      if (!jf || H == null || O == null) { await b.set('KLHT', 'M' + r, '=' + mm[1]); continue; }
      const tr = +jf[1]; if (duyet[tr] != null) { await b.set('KLHT', 'M' + r, '=' + mm[1]); continue; }
      const Ev = Gv[tr] != null ? Gv[tr] : ((await b.cell('THKL', 'E' + tr)).num || 0);
      const x = mm[3] ? +mm[3].slice(1) : 1; const nv = Math.sign(Ev * H * x) * Math.round(Math.abs(Ev * H * x)); const d = Math.round(O - nv);
      if (Math.abs(d) > 5) { L.push(`[CẦN XEM] KLHT M${r}: lệch ${fm(d)} đ so với đợt trước, không tự chỉnh`); await b.set('KLHT', 'M' + r, '=' + mm[1] + (mm[4] || '')); continue; }
      await b.set('KLHT', 'M' + r, '=' + mm[1] + (d ? (d > 0 ? '+' : '') + d : '')); if (d) chinh.push(`M${r} (${d > 0 ? '+' : ''}${d})`);
    }
    L.push(`KLHT: ${nm} ô thành tiền lũy kế kỳ trước; chỉnh làm tròn ở ${chinh.length} ô${chinh.length ? ': ' + chinh.join(', ') : ''}.`);
    // 3. GTTT (i)
    const c32 = await b.cell('GTTT', 'C32'); let dau = 33, cuoi = 42; const rm = (c32.f || '').match(/C(\d+):C(\d+)/); if (rm) { dau = +rm[1]; cuoi = +rm[2]; }
    let trong = null; for (let r = dau; r <= cuoi; r++) { const c = await b.row('GTTT', r); const B = c.B || {}, C = c.C || {}; if (!B.text && B.num == null && !C.f && C.num == null) { trong = r; break; } }
    const tam = !(o.daThanhToan > 0); const soTT = tam ? (cu.k || 0) : +o.daThanhToan;
    if (trong) { await b.set('GTTT', 'B' + trong, `Thanh toán đợt ${dot - 1}`); await b.set('GTTT', 'C' + trong, Math.round(soTT)); L.push(`GTTT: dòng ${trong} "Thanh toán đợt ${dot - 1}" = ${fm(soTT)}${tam ? ' (TẠM lấy số trình (k) đợt trước, chưa có số duyệt)' : ' (số duyệt)'}`); }
    else L.push('[CẦN XEM] GTTT: hết dòng trống ở mục (i), chưa thêm "Thanh toán đợt ' + (dot - 1) + '"');
    // 4. số đợt, ngày
    const so = String(dot).padStart(2, '0');
    const b11 = await b.cell('COVER', 'B11'); if (b11.text) await b.set('COVER', 'B11', b11.text.replace(/ĐỢT\s*\d+/, 'ĐỢT ' + so));
    const d7 = await b.cell('GTTT', 'D7'); if (d7.text) await b.set('GTTT', 'D7', d7.text.replace(/giai đoạn:\s*\d+/, 'giai đoạn: ' + so));
    const a9 = await b.cell('GTTT', 'A9'); let tu = o.tuNgay, den = o.denNgay;
    if (a9.text) { const m = a9.text.match(/từ ngày (\d{1,2}\/\d{1,2}\/\d{4}) đến ngày (\d{1,2}\/\d{1,2}\/\d{4})/); if (m) { tu = tu || addMonth(m[1]); den = den || addMonth(m[2]); await b.set('GTTT', 'A9', a9.text.replace(m[0], `từ ngày ${tu} đến ngày ${den}`)); } }
    L.push(`Đổi số đợt thành ${so}; giai đoạn từ ${tu} đến ${den} [CẦN XÁC NHẬN ngày].`);
    // 5. công thức đọc số có dấu phẩy thập phân (=RIGHT(D12,4)/100 với D12 = "030x58,5"): bọc NUMBERVALUE để mọi máy tính như nhau
    let nNV = 0;
    for (const sh of Object.keys(b.path).filter((n) => /^DBKL-(KC|HT)/.test(n))) {
      let x = await b.xml(sh); if (!/(LEFT|RIGHT|MID)\(\$?D\$?\d+/.test(x)) continue;
      const comma = new Set();
      for (const m of x.matchAll(/<c r="D(\d+)"([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) { const c = b.parse(m[2], m[3]); if (c.text && /\d,\d/.test(c.text)) comma.add(+m[1]); }
      if (!comma.size) continue; let n = 0;
      x = x.replace(/<f>([^<]*?)<\/f>/g, (all, f) => {
        const g = XU(f).replace(/(?<![A-Z.])((LEFT|RIGHT|MID)\((\$?D\$?(\d+)),[^()]*\))/g, (mm, whole, fn, ref, row) => (comma.has(+row) ? `_xlfn.NUMBERVALUE(${whole},",",".")` : whole));
        if (g === XU(f)) return all; n++; return `<f>${XE(g)}</f>`; });
      if (n) { b.sheets[sh] = x; b.dirty.add(sh); nNV += n; }
    }
    if (nNV) L.push(`Sửa ${nNV} công thức đọc số có dấu phẩy thập phân (bọc NUMBERVALUE) để máy nào cũng tính được, như bước 5 của lap_dot_moi.ps1.`);
    return { cu, soTT, tam, tu, den };
  }

  // ghi mục DBKL: items = [{code, cv:{C,D,div}, mucs:[{B,C,D,E,L,N,R,kids:[{B,C,D,E,F,Ff,G,Gf,H,Hf,I,If,Jf,Jv,L}]}], dot}]
  async function ghiDBKL(b, codes, items, dot) {
    const L = b.log, by = new Map(), skip = [];
    for (const it of items) { const m = codes[it.code]; if (!m || !m.sheet || !b.has(m.sheet)) { skip.push(it); continue; } const k = m.sheet + '|' + m.row; if (!by.has(k)) by.set(k, { m, list: [] }); by.get(k).list.push(it); }
    skip.forEach((it) => L.push(`[CẦN XEM] Không tìm thấy dòng công việc DBKL cho mã ${it.code} (${it.cv.C}): chưa ghi`));
    const done = [];
    for (const { m, list } of by.values()) {
      const sh = m.sheet, cvR = m.row, cvC = await b.row(sh, cvR);
      const kf = (cvC.K || {}).f || '', jf = (cvC.J || {}).f || '';
      const km = kf.match(/SUBTOTAL\(9,K(\d+):K(\d+)\)/); if (!km) { L.push(`[CẦN XEM] ${sh}!K${cvR} không phải SUBTOTAL: ${kf}`); continue; }
      const a = +km[1], z = +km[2];
      // dòng mẫu định dạng và số mục tiếp theo
      let mucS = null, ctS = null, major = 0;
      for (let r = a; r <= z; r++) { const c = await b.row(sh, r); const t = (c.C || {}).text || ''; const mm = t.match(/^(\d+)\.(\d+)\s/); if (mm) { major = Math.max(major, +mm[1]); if (!mucS) { mucS = c; ctS = await b.row(sh, r + 1); } } }
      const st = (src, col) => (src && src[col] ? src[col].s : undefined);
      const kc = /KC/.test(sh), bvCol = kc ? 'Q' : 'R';
      let r = (await b.lastRow(sh)) + 2; const first = r; const rows = [];
      rows.push({ r, cells: { C: { v: `${(cvC.C || {}).text || list[0].cv.C} — bổ sung đợt ${dot} (cộng vào dòng ${cvR})`, s: st(mucS, 'C') } } }); r++;
      let mi = 0; const nMaj = major + 1;
      for (const it of list) for (const mu of it.mucs) {
        mi++; const mr = r, ln = mu.kids.length, lr = mr + ln;
        const name = String(mu.C || '').replace(/^\d+(\.\d+)?\.?\s+/, '');
        rows.push({ r: mr, cells: { B: { v: mu.B || null, s: st(mucS, 'B') }, C: { v: `${nMaj}.${mi} ${name}`, s: st(mucS, 'C') }, D: { v: 'Số tầng', s: st(mucS, 'D') }, E: { v: mu.trung ? 0 : +mu.E || 1, s: st(mucS, 'E') },
          J: { v: `=SUBTOTAL(9,J${mr + 1}:J${lr})`, s: st(mucS, 'J') }, K: { v: `=SUBTOTAL(9,K${mr + 1}:K${lr})`, s: st(mucS, 'K') }, L: { v: mu.trung ? `x0: đã tính ở dòng ${mu.trung.r} (${mu.trung.L.replace(/\s+/g, ' ').trim()})` : `Đợt ${dot}`, s: st(mucS, 'L') }, N: { v: mu.N || null, s: st(mucS, 'N') }, [bvCol]: { v: mu.R || null, s: st(mucS, bvCol) } } });
        r++;
        for (const k of mu.kids) {
          const cells = { B: { v: k.B || mu.B || null, s: st(ctS, 'B') }, C: { v: k.C || '', s: st(ctS, 'C') }, D: { v: k.D === '' || k.D == null ? null : k.D, s: st(ctS, 'D') }, E: { v: +k.E || 0, s: st(ctS, 'E') } };
          for (const col of ['F', 'G', 'H', 'I']) { const f = k[col + 'f']; cells[col] = { v: f ? '=' + String(f).replace(/\{r\}/g, r) : (k[col] == null || isNaN(k[col]) ? null : +k[col]), s: st(ctS, col) }; }
          cells.J = { v: '=' + String(k.Jf || 'PRODUCT(F{r}:I{r})').replace(/\{r\}/g, r), s: st(ctS, 'J') };
          cells.K = { v: `=E${r}*J${r}*$E$${mr}`, s: st(ctS, 'K') }; if (k.L) cells.L = { v: k.L, s: st(ctS, 'L') };
          rows.push({ r, cells }); r++;
        }
      }
      const last = r - 1; await b.appendRows(sh, rows);
      const add = (f, col) => f.replace(new RegExp(`SUBTOTAL\\(9,${col}(\\d+):${col}(\\d+)\\)`), (s) => `(${s}+SUBTOTAL(9,${col}${first}:${col}${last}))`);
      await b.set(sh, 'K' + cvR, '=' + add(kf, 'K')); if (/SUBTOTAL\(9,J/.test(jf)) await b.set(sh, 'J' + cvR, '=' + add(jf, 'J'));
      const kl = list.reduce((s, it) => s + it.mucs.reduce((q, mu) => q + mu.kids.reduce((w, k) => w + (+k.Jv || 0) * (+k.E || 0), 0) * (mu.trung ? 0 : +mu.E || 1), 0), 0);
      done.push({ code: list[0].code, sheet: sh, cvRow: cvR, rows: `${first}-${last}`, muc: mi, kl });
      L.push(`${sh}: công việc dòng ${cvR} (${list[0].code}) thêm ${mi} mục ở dòng ${first}-${last}, cộng vào SUBTOTAL; khối lượng thêm ≈ ${kl.toFixed(3)} (đơn vị dòng chi tiết)`);
    }
    return { done, skip };
  }
  // các mục đã có trong DBKL của file đợt trước: để không trình lại phần đã thanh toán
  const bo = (t) => String(t || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/đ/gi, 'd').toLowerCase();
  function khoaMuc(t) { // san: tập chỉ số tầng (hầm B3 = -2, B2 = -1, B1 = 0, tầng 1 = 1…); cột vách tính theo đoạn, dầm sàn theo tầng
    const x = bo(t).replace(/^\s*\d+(\.\d+)*\.?\s+/, '').replace(/block\s*\d+(\.\d+)?/g, ' ').replace(/tang\s*/g, 't').replace(/\bt\s+(\d)/g, 't$1').replace(/\bb(\d)[a-z]\b/g, 'b$1');
    const ck = ['vtb', 'vtm1', 'vtm2', 'vtm', 'bien', 'san moi', 'thang bo', 'be nuoc', 'cot', 'vach', 'dam', 'san'].find((w) => x.includes(w)) || '';
    const so = (a, n) => (a === 'b' ? 1 - +n : +n), d = [];
    const y = x.replace(/\bt(\d+)((?:\s*,\s*\d+)+)/g, (m, a, r) => 't' + a + r.replace(/(\d+)/g, 't$1'));
    const T = [...y.matchAll(/\b([bt])(\d+)\b/g)]; let khoang = false;
    T.forEach((m, k) => { d.push(so(m[1], m[2])); if (k && /^\s*(?:-|den|~|->)\s*(?:ham\s*)?$/.test(y.slice(T[k - 1].index + T[k - 1][0].length, m.index))) { khoang = true; for (let v = d[d.length - 2] + 1; v < d[d.length - 1]; v++) d.splice(-1, 0, v); } });
    const dung = !['dam', 'san', 'san moi'].includes(ck); const san = new Set(d); if (dung && khoang && san.size > 1) san.delete(Math.max(...san));
    return { san: [...san], ck };
  }
  const loaiCV = (t) => { const x = bo(t); return /cot thep/.test(x) ? 'thep' : /van khuon|van tuong|van /.test(x) ? 'vk' : /be tong/.test(x) ? 'bt' : ''; };
  async function docMuc(b) { // [{sheet,r,C,L,N,loai,san,ck,K}]
    const out = [];
    for (const sh of Object.keys(b.path).filter((n) => /^DBKL-KC \d/.test(n))) {
      const x = await b.xml(sh); let loai = '';
      for (const m of x.matchAll(/<row r="(\d+)"[^>]*?(?<!\/)>([\s\S]*?)<\/row>/g)) {
        const o = {}; for (const c of m[2].matchAll(CELL_RE)) if ('ACDJKLN'.includes(c[1])) o[c[1]] = b.parse(c[3], c[4]);
        const C = (o.C || {}).text || ''; if (!C) continue;
        if (/^\s*\d+(\.\d+)+\.?\s/.test(C)) { const L = (o.L || {}).text || ''; if (/đợt/i.test(L)) out.push({ sheet: sh, r: +m[1], C, L, N: (o.N || {}).text || '', loai, K: (o.K || {}).num, ...khoaMuc(C) }); }
        else if ((o.D || {}).text && loaiCV(C) && /SUBTOTAL/.test((o.K || {}).f || '')) loai = loaiCV(C);
      }
    }
    return out;
  }
  function timTrung(muc, block, cvTen, mucTen, tang) { // trả về mục cũ bao trọn phạm vi; chỉ trùng một phần thì .phan = true
    const k = khoaMuc(mucTen), loai = loaiCV(cvTen); if (!k.san.length && tang) k.san = khoaMuc(/^\d/.test(tang) ? 'T' + tang : tang).san; if (!k.san.length || !loai) return null;
    const cv = ['cot', 'vach']; const L = muc.filter((q) => q.sheet === 'DBKL-KC ' + block && q.loai === loai && (q.ck === k.ck || (cv.includes(q.ck) && cv.includes(k.ck))) && k.san.some((s) => q.san.includes(s)));
    const du = L.find((q) => k.san.every((s) => q.san.includes(s))); if (du) return du;
    return L.length ? { ...L[0], phan: true } : null;
  }
  const fm = (v) => (v == null ? '—' : Math.round(v).toLocaleString('vi-VN'));
  const api = { Book, mapCodes, chuyenDot, ghiDBKL, docMuc, timTrung, colL, colN };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.HSTT = api;
})(typeof window !== 'undefined' ? window : globalThis);
