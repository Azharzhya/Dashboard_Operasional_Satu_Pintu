/* Menu Laporan Harian. Memakai helper dari dashboard.js: h, put, fmt, api, session, toast, askConfirm, loadXLSX, menuOn. */
const LH_PAGES = ['rencana', 'realisasi', 'report'];
const LH_BLOK = [['masuk', 'Anggota Masuk'], ['keluar', 'Anggota Keluar'], ['disburse', 'Disburse'], ['os', 'Outstanding'], ['par', 'Outstanding PAR']];
const lh = { data: null, draft: {}, busy: false, f: null };
const lhBal = k => k === 'os' || k === 'par';
const lhN = v => v == null || v === '' ? '-' : fmt(Number(v));
const lhPct = (a, b) => b ? (a / b * 100).toFixed(1).replace('.', ',') + '%' : '-';

function lhReset() { lh.data = null; lh.draft = {}; lh.busy = false; lh.f = null; const e = $('p-lh'); if (e) e.replaceChildren(); }
function openLhPage(k) { state.lhPage = k; selectTab('lh'); }
function selectLhPage(k) {
  if (LH_PAGES.indexOf(k) < 0 || !menuOn('lh.' + k)) k = LH_PAGES.find(x => menuOn('lh.' + x)) || 'rencana';
  state.lhPage = k;
  document.querySelectorAll('[data-lhpage]').forEach(b => b.setAttribute('aria-pressed', String(b.dataset.lhpage === k)));
  lhDraw(); lhLoad();
}
async function lhCall(action, data) { return api(action, Object.assign({ token: (session.get() || {}).token }, data)); }
async function lhLoad() {
  const r = await lhCall('webLhList');
  if (!r || !r.ok) { put($('p-lh'), h('p', { class: 'note err', text: (r && r.error) || 'Gagal memuat data.' })); return; }
  lh.data = r; lhDraw();
}
async function lhSend(action, data, done, key) {
  if (lh.busy) return;
  lh.busy = true;
  const r = await lhCall(action, Object.assign({ tanggal: lh.data.today }, data));
  lh.busy = false;
  if (!r || !r.ok) return toast((r && r.error) || 'Gagal menyimpan.', true);
  if (key) Object.keys(lh.draft).forEach(k => { if (k.startsWith(key)) delete lh.draft[k]; });
  toast(done); lhLoad();
}
function lhTable(heads, rows) {
  return h('div', { class: 'lh-scroll' }, h('table', { class: 'lh-tbl' },
    h('thead', null, h('tr', null, heads.map(t => h('th', { text: t })))),
    h('tbody', null, rows.length ? rows.map(r => h('tr', null, r.map(c => h('td', null, c)))) : h('tr', null, h('td', { colspan: heads.length, text: 'Belum ada data.' })))));
}
function lhDraw() {
  const k = state.lhPage || 'rencana', d = lh.data;
  const title = { rencana: 'Rencana', realisasi: 'Realisasi', report: 'Report: Rencana vs Realisasi' }[k];
  const root = [h('h1', { class: 'ph', text: title })];
  if (!d) return put($('p-lh'), root, h('p', { class: 'note', text: 'Memuat data…' }));
  put($('p-lh'), root, k === 'report' ? lhReport(d) : lhEntry(d, k));
}

function lhEntry(d, tahap) {
  const real = tahap === 'realisasi', out = [];
  const rec = d.rows.find(r => r.tanggal === d.today && r.cabang.toUpperCase() === String(d.cabang).toUpperCase());
  const approved = rec && rec.status === 'Approved';
  if (!d.canInput) out.push(h('p', { class: 'note', text: 'Akun ini hanya dapat melihat data. Input dilakukan oleh Branch Manager cabang.' }));
  else if (real && !approved) out.push(h('p', { class: 'note', text: 'Form Realisasi muncul setelah Rencana hari ini di-Approve.' }));
  else {
    out.push(h('p', { class: 'lead', text: d.cabang + ', ' + d.today + (approved ? ', Rencana Approved' : ', Draft') }));
    LH_BLOK.forEach(([b, label]) => out.push(lhForm(rec, tahap, b, label, approved)));
    if (!real && !approved) out.push(h('button', { type: 'button', class: 'btn fit', text: 'Approve Rencana', onclick: async () => {
      if (Object.keys(lh.draft).some(x => x.startsWith('rencana.'))) return toast('Masih ada isian yang belum di-Save.', true);
      if (await askConfirm('Approve Rencana?', 'Rencana hari ini akan dikunci dan form Realisasi dibuka.', 'Approve')) lhSend('webLhApprove', {}, 'Rencana Approved.');
    } }));
  }
  const old = d.rows.filter(r => r.tanggal < d.today && (!real || Object.keys(r.realisasi).length)).sort((a, b) => b.tanggal.localeCompare(a.tanggal));
  const detail = h('div');
  out.push(h('h2', { class: 'lh-h2', text: 'Riwayat ' + (real ? 'Realisasi' : 'Rencana') }),
    lhTable(['Tanggal', 'Cabang', real ? 'Status Report' : 'Status', 'Aksi'], old.map(r => {
      const n = Object.keys(r.realisasi).length;
      return [r.tanggal, r.cabang, real ? (n === 5 ? 'Lengkap di Report' : n + '/5 di Report') : r.status,
        h('button', { type: 'button', class: 'btn ghost sm', text: 'Lihat', onclick: () => { put(detail, h('h2', { class: 'lh-h2', text: r.cabang + ', ' + r.tanggal }), lhDetail([r], real)); detail.scrollIntoView({ block: 'nearest' }); } })];
    })), detail);
  return out;
}

function lhForm(rec, tahap, b, label, approved) {
  const real = tahap === 'realisasi', saved = rec && rec[tahap][b], plan = (rec && rec.rencana[b]) || {};
  const locked = !real && approved, key = tahap + '.' + b + '.', inputs = {};
  const unit = b === 'masuk' || b === 'keluar' ? ' (orang)' : ' (Rp)';
  const field = (name, text, num) => {
    const i = h(num ? 'input' : 'textarea', { class: 'kas-in', inputmode: num ? 'numeric' : null, maxlength: num ? 19 : 1000, rows: num ? null : 2, disabled: locked });
    const v = key + name in lh.draft ? lh.draft[key + name] : (saved ? saved[name] : '');
    i.value = v == null || v === '' ? '' : num ? fmt(Number(v)) : v;
    i.addEventListener('input', () => {
      let raw = i.value;
      if (num) { raw = raw.replace(/\D/g, ''); i.value = raw ? fmt(Number(raw)) : ''; }
      lh.draft[key + name] = raw;
    });
    inputs[name] = { el: i, num: num };
    return h('label', { class: 'kas-field' }, h('span', { text: text }), i);
  };
  const ro = (text, v) => h('div', { class: 'lh-ro' }, h('span', { text: text }), h('b', { text: v }));
  const kids = [];
  if (!lhBal(b)) {
    if (real) kids.push(ro('Rencana' + unit, lhN(plan.jumlah)), field('jumlah', 'Realisasi' + unit, true), ro('Rincian rencana', plan.rincian || '-'), field('rincian', 'Rincian realisasi'));
    else kids.push(field('jumlah', 'Rencana' + unit, true), field('rincian', 'Rincian rencana'));
  } else if (real) kids.push(ro(label + ' kemarin', lhN(plan.kemarin)), field('besok', 'Realisasi besok (aktual)', true), ro('Rencana besok', lhN(plan.besok)));
  else kids.push(field('kemarin', label + ' kemarin (Rp)', true), field('besok', 'Rencana ' + label + ' besok (Rp)', true));
  if (real) kids.push(field('ket', 'Keterangan'));
  return h('section', { class: 'wo-panel' }, h('h2', { class: 'lh-h2', text: label + (saved ? ' (tersimpan)' : '') }),
    h('div', { class: 'kas-grid kas-grid-2' }, kids),
    locked ? null : h('div', { class: 'lh-act' },
      h('button', { type: 'button', class: 'btn fit', text: 'Save', onclick: () => {
        const data = {};
        for (const n in inputs) data[n] = inputs[n].num ? inputs[n].el.value.replace(/\D/g, '') : inputs[n].el.value.trim();
        lhSend('webLhSave', { tahap: tahap, blok: b, data: JSON.stringify(data) }, label + ' tersimpan.', key);
      } }),
      h('button', { type: 'button', class: 'btn danger', text: 'Delete', disabled: !saved, onclick: async () => {
        if (await askConfirm('Hapus data?', label + ' (' + tahap + ') hari ini akan dihapus.', 'Hapus')) lhSend('webLhDelete', { tahap: tahap, blok: b }, label + ' dihapus.', key);
      } })));
}

// Baris rincian per tanggal, cabang, dan blok
function lhLines(rows, real) {
  const out = [];
  rows.forEach(r => LH_BLOK.forEach(([b, label]) => {
    const p = r.rencana[b] || {}, a = r.realisasi[b] || {};
    const x = lhBal(b) ? p.kemarin : p.jumlah, y = lhBal(b) ? (real ? a.besok : p.besok) : (real ? a.jumlah : undefined);
    out.push([r.tanggal, r.cabang, label, x == null ? '' : x, y == null ? '' : y, x == null || y == null ? '' : y - x,
      x == null || y == null ? '-' : lhPct(y, x), p.rincian || '', a.rincian || '', a.ket || '']);
  }));
  return out;
}
const LH_COLS = ['Tanggal', 'Cabang', 'Indikator', 'Rencana / Kemarin', 'Realisasi / Besok', 'Selisih', '% Capaian', 'Rincian Rencana', 'Rincian Realisasi', 'Keterangan'];
function lhDetail(rows, real) {
  return lhTable(LH_COLS.slice(2), lhLines(rows, real).map(l => l.slice(2).map((v, i) => i > 0 && i < 4 ? lhN(v) : v || '-')));
}
// Arus (masuk, keluar, disburse) dijumlah; saldo (Outstanding, PAR) = kemarin paling awal vs besok paling akhir tiap cabang.
function lhSum(rows) {
  const asc = rows.slice().sort((a, b) => a.tanggal.localeCompare(b.tanggal));
  return LH_BLOK.map(([b, label]) => {
    const list = asc.filter(r => r.rencana[b] && r.realisasi[b]);
    let x = 0, y = 0;
    if (lhBal(b)) {
      const by = {};
      list.forEach(r => { by[r.cabang] = by[r.cabang] || { x: r.rencana[b].kemarin }; by[r.cabang].y = r.realisasi[b].besok; });
      Object.values(by).forEach(v => { x += v.x; y += v.y; });
    } else list.forEach(r => { x += r.rencana[b].jumlah; y += r.realisasi[b].jumlah; });
    return { b: b, label: label, n: list.length, x: x, y: y };
  });
}

function lhReport(d) {
  const f = lh.f = lh.f || { from: d.today, to: d.today, cab: '' };
  const names = [...new Set((d.branches.length ? d.branches : d.rows.map(r => r.cabang)))].sort();
  const rows = d.rows.filter(r => Object.keys(r.realisasi).length && r.tanggal >= f.from && r.tanggal <= f.to && (!f.cab || r.cabang === f.cab));
  const sum = lhSum(rows);
  const date = (k, text) => h('label', { class: 'kas-field' }, h('span', { text: text }),
    h('input', { type: 'date', class: 'kas-in', value: f[k], onchange: e => { f[k] = e.target.value || d.today; lhDraw(); } }));
  const sel = h('select', { class: 'kas-in', disabled: !!d.cabang, onchange: e => { f.cab = e.target.value; lhDraw(); } },
    d.cabang ? h('option', { value: '', text: d.cabang }) : [h('option', { value: '', text: 'Semua cabang' }), names.map(n => h('option', { value: n, text: n }))]);
  sel.value = f.cab;
  return [
    h('div', { class: 'kas-grid' }, date('from', 'Dari tanggal'), date('to', 'Sampai tanggal'), h('label', { class: 'kas-field' }, h('span', { text: 'Cabang' }), sel),
      h('button', { type: 'button', class: 'btn fit lh-dl', text: 'Download Excel', disabled: !lhInRange(d, f).length, onclick: () => lhExport(d, f) })),
    h('div', { class: 'lh-cards' }, sum.map(s => h('div', { class: 'lh-card' }, h('span', { text: s.label }), h('b', { text: s.n ? lhPct(s.y, s.x) : '-' })))),
    lhTable(['Kategori / Indikator', 'Rencana / Kemarin', 'Realisasi / Besok', 'Selisih', '% Capaian'], sum.map(s => s.n
      ? [s.label, lhN(s.x), lhN(s.y), h('span', { class: s.y === s.x ? '' : (s.y > s.x) === (s.b !== 'keluar' && s.b !== 'par') ? 'lh-good' : 'lh-bad', text: (s.y > s.x ? '+' : '') + lhN(s.y - s.x) }), lhPct(s.y, s.x)]
      : [s.label, '-', '-', '-', '-'])),
    h('h2', { class: 'lh-h2', text: 'Rincian per cabang' }), lhTable(LH_COLS, lhLines(rows, true).map(l => l.map((v, i) => i > 2 && i < 6 ? lhN(v) : v || '-')))
  ];
}
// Unduhan Excel mengikuti format "LAPORAN HARIAN CABANG"
const LH_URUT = ['CIKALONG KULON', 'MANDE', 'CIPANAS', 'WARUNG KONDANG', 'BOJONG PICUNG', 'CUGENANG', 'CIBEBER', 'SUKARAJA', 'KARANGTENGAH', 'BAROS', 'SUKANAGARA', 'SAGARANTEN', 'WARUNG KIARA', 'PELABUHAN RATU', 'SINDANGBARANG', 'SURADE', 'SUKALUYU', 'TANGGEUNG'];
const lhKey = s => String(s || '').trim().toUpperCase().replace(/\s+/g, ' ');
const lhInRange = (d, f) => d.rows.filter(r => r.status === 'Approved' && r.tanggal >= f.from && r.tanggal <= f.to && (!f.cab || r.cabang === f.cab));

async function lhExport(d, f) {
  try {
    await loadXLSX();
    const rows = lhInRange(d, f).sort((a, b) => a.tanggal.localeCompare(b.tanggal));
    const names = new Map();
    (f.cab ? [f.cab] : d.branches.length ? d.branches : (d.semua || []).concat(d.rows.map(r => r.cabang)))
      .forEach(n => names.set(lhKey(n), n));
    const urut = k => { const i = LH_URUT.indexOf(k); return i < 0 ? 999 : i; };
    const list = [...names.keys()].sort((a, b) => urut(a) - urut(b) || a.localeCompare(b));

    const thin = { style: 'thin', color: { rgb: '000000' } };
    const border = { top: thin, bottom: thin, left: thin, right: thin };
    const NUM = '_-* #,##0_-;\\-* #,##0_-;_-* "-"??_-;_-@_-';
    const ws = {};
    const put = (ref, v, o) => {
      o = o || {};
      const s = { font: { name: o.font || 'Calibri', sz: o.sz || 11 }, alignment: { vertical: 'center', wrapText: !!o.wrap } };
      if (o.center) s.alignment.horizontal = 'center';
      if (!o.plain) s.border = border;
      if (o.fill) s.fill = { patternType: 'solid', fgColor: { rgb: o.fill } };
      const c = typeof v === 'number' ? { t: 'n', v: v, z: NUM } : { t: 's', v: v == null ? '' : String(v) };
      if (o.f) { c.f = o.f; c.z = NUM; }
      if (c.z) s.numFmt = c.z;
      c.s = s; ws[ref] = c;
    };
    const merges = [];
    const merge = a => merges.push(XLSX.utils.decode_range(a));

    put('A1', 'LAPORAN HARIAN CABANG ', { plain: true }); merge('A1:S1');
    // kolom, judul baris 2, warna, subjudul baris 3
    [['A', 'NO'], ['B', 'CABANG'], ['C', 'WIL KKORDINASI'], ['D', 'MEMBER', 'FFFF00', ['AM', 'AK']], ['F', 'NET', 'FFFF00'], ['G', 'KET/ ALASAN', 'FFFF00'],
      ['H', 'DISBURSE', '92D050', ['TARGET', 'REALIASI']], ['J', 'DEV', '92D050'], ['K', 'KET/ ALASAN', '92D050'],
      ['L', 'OUTSTANDING LOAN', '00B0F0', ['AWAL', 'AKHIR']], ['N', 'DEV', '00B0F0'], ['O', 'KET/ ALASAN', '00B0F0'],
      ['P', 'OUTSTANDING LOAN', '92D050', ['AWAL', 'AKHIR']], ['R', 'DEV', '92D050'], ['S', 'KET/ ALASAN', '92D050']
    ].forEach(([col, title, fill, sub]) => {
      const next = String.fromCharCode(col.charCodeAt(0) + 1), o = { fill: fill, center: true };
      put(col + '2', title, o);
      if (sub) { put(next + '2', '', o); put(col + '3', sub[0], o); put(next + '3', sub[1], o); merge(col + '2:' + next + '2'); }
      else { put(col + '3', '', o); merge(col + '2:' + col + '3'); }
    });

    const total = {}, heights = [];
    const add = (col, v) => { total[col] = (total[col] || 0) + (Number(v) || 0); };
    let wide = 12.29;
    list.forEach((key, i) => {
      const n = i + 4, mine = rows.filter(r => lhKey(r.cabang) === key), v = {};
      const sum = (col, src, blok, field) => mine.forEach(r => { const o = r[src][blok]; if (o && o[field] != null) v[col] = (v[col] || 0) + o[field]; });
      sum('D', 'realisasi', 'masuk', 'jumlah'); sum('E', 'realisasi', 'keluar', 'jumlah');
      sum('H', 'rencana', 'disburse', 'jumlah'); sum('I', 'realisasi', 'disburse', 'jumlah');
      // Saldo: AWAL dari tanggal paling awal, AKHIR dari realisasi paling akhir
      [['L', 'M', 'os'], ['P', 'Q', 'par']].forEach(([a, b, blok]) => {
        const done = mine.filter(r => r.realisasi[blok]);
        const first = done[0] || mine.find(r => r.rencana[blok]);
        if (first && first.rencana[blok]) v[a] = first.rencana[blok].kemarin;
        if (done.length) v[b] = done[done.length - 1].realisasi[blok].besok;
      });
      const ket = blok => mine.map(r => { const t = r.realisasi[blok] && r.realisasi[blok].ket; return t ? (f.from === f.to ? '' : r.tanggal + ': ') + t : ''; }).filter(Boolean).join('; ');
      const am = ket('masuk'), ak = ket('keluar');
      const text = { G: [am && 'AM: ' + am, ak && 'AK: ' + ak].filter(Boolean).join('; '), K: ket('disburse'), O: ket('os'), S: ket('par') };
      const coord = (d.coord || {})[key] || '';
      wide = Math.max(wide, coord.length + 2);

      put('A' + n, i + 1);
      ws['A' + n].z = ws['A' + n].s.numFmt = '0';
      put('B' + n, names.get(key), { font: 'Arial', sz: 8 });
      put('C' + n, coord);
      ['D', 'E', 'H', 'I', 'L', 'M', 'P', 'Q'].forEach(c => { put(c + n, c in v ? v[c] : '', {}); ws[c + n].z = ws[c + n].s.numFmt = NUM; add(c, v[c]); });
      [['F', 'D', 'E'], ['J', 'H', 'I'], ['N', 'L', 'M'], ['R', 'P', 'Q']].forEach(([c, a, b]) => {
        const saldo = c === 'N' || c === 'R', blank = saldo && !(b in v);   // saldo tanpa AKHIR tidak dihitung selisihnya
        const val = blank ? '' : (v[a] || 0) - (v[b] || 0);
        put(c + n, val, { f: saldo ? 'IF(' + b + n + '="","",' + a + n + '-' + b + n + ')' : a + n + '-' + b + n });
        add(c, val);
      });
      Object.keys(text).forEach(c => put(c + n, text[c], { wrap: true }));
      const lines = Math.max(1, ...Object.values(text).map(t => Math.ceil(t.length / 24)));
      heights[n - 1] = { hpt: Math.max(15.75, lines * 15) };
    });

    const last = list.length + 3, t = last + 1;
    ['A', 'B', 'C', 'G', 'K', 'O', 'S'].forEach(c => put(c + t, c === 'A' ? 'SUB TOTAL REG J' : '', { center: true }));
    merge('A' + t + ':C' + t);
    ['D', 'E', 'F', 'H', 'I', 'J', 'L', 'M', 'N', 'P', 'Q', 'R'].forEach(c => put(c + t, total[c] || 0, { f: 'SUM(' + c + '4:' + c + last + ')' }));

    ws['!ref'] = 'A1:S' + t;
    ws['!merges'] = merges;
    ws['!rows'] = heights;
    ws['!cols'] = [3.86, 15.71, wide, 5.14, 5.14, 5.14, 21.29, 15.14, 15.14, 15.14, 24.43, 15.86, 15.86, 15.86, 15.43, 16.86, 16.86, 16.86, 24.71].map(w => ({ wch: w - 0.83 }));
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Sheet1');
    XLSX.writeFile(wb, 'Laporan_Harian_Cabang_' + f.from + (f.to === f.from ? '' : '_sd_' + f.to) + '.xlsx');
  } catch (e) { console.error(e); toast('Gagal membuat file Excel.', true); }
}
