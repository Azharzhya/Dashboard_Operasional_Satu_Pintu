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
      h('button', { type: 'button', class: 'btn fit lh-dl', text: 'Download Excel', disabled: !rows.length, onclick: () => lhExport(rows, sum, f) })),
    h('div', { class: 'lh-cards' }, sum.map(s => h('div', { class: 'lh-card' }, h('span', { text: s.label }), h('b', { text: s.n ? lhPct(s.y, s.x) : '-' })))),
    lhTable(['Kategori / Indikator', 'Rencana / Kemarin', 'Realisasi / Besok', 'Selisih', '% Capaian'], sum.map(s => s.n
      ? [s.label, lhN(s.x), lhN(s.y), h('span', { class: s.y === s.x ? '' : (s.y > s.x) === (s.b !== 'keluar' && s.b !== 'par') ? 'lh-good' : 'lh-bad', text: (s.y > s.x ? '+' : '') + lhN(s.y - s.x) }), lhPct(s.y, s.x)]
      : [s.label, '-', '-', '-', '-'])),
    h('h2', { class: 'lh-h2', text: 'Rincian per cabang' }), lhTable(LH_COLS, lhLines(rows, true).map(l => l.map((v, i) => i > 2 && i < 6 ? lhN(v) : v || '-')))
  ];
}
async function lhExport(rows, sum, f) {
  try {
    await loadXLSX();
    const wb = XLSX.utils.book_new();
    const add = (name, aoa) => { const ws = XLSX.utils.aoa_to_sheet(aoa); ws['!cols'] = aoa[0].map(() => ({ wch: 20 })); XLSX.utils.book_append_sheet(wb, ws, name); };
    add('Ringkasan', [['Kategori / Indikator', 'Rencana / Kemarin', 'Realisasi / Besok', 'Selisih', '% Capaian']].concat(sum.map(s => s.n ? [s.label, s.x, s.y, s.y - s.x, lhPct(s.y, s.x)] : [s.label, '', '', '', '-'])));
    add('Rincian', [LH_COLS].concat(lhLines(rows, true)));
    XLSX.writeFile(wb, 'Laporan_Harian_' + f.from + '_sd_' + f.to + '.xlsx');
  } catch (e) { toast('Gagal membuat file Excel.', true); }
}
