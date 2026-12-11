/* =====================================================================
   Lampiran Audit — berkas Word (.docx) dibuat langsung di browser (docx-js)
   VI  Formulir Kesesuaian Audit
   VII Formulir Ketidaksesuaian dan Tindak Lanjut Ketidaksesuaian Audit
   VIII Formulir Rekapitulasi Ketidaksesuaian
   Tanpa server: data diambil dari state aplikasi (S) lalu diunduh sebagai .docx
   ===================================================================== */
'use strict';
const LP = { F: 'Arial', SZ: 20, KODE: { Kritikal: 'KRT', Mayor: 'MYR', Minor: 'MNR' } };
const LP_BLN = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'];
const LP_DEF = [
  { id: 'vi', no: 'VI', judul: 'Formulir Kesesuaian Audit', ket: 'Sub elemen yang nilai auditnya sama dengan nilai maksimum, lengkap dengan uraian kesesuaiannya.', slug: 'Formulir_Kesesuaian' },
  { id: 'vii', no: 'VII', judul: 'Formulir Ketidaksesuaian dan Tindak Lanjut', ket: 'Satu formulir dua halaman per ketidaksesuaian: uraian temuan, tindak lanjut auditee, dan verifikasi auditor.', slug: 'Formulir_Ketidaksesuaian_dan_Tindak_Lanjut' },
  { id: 'viii', no: 'VIII', judul: 'Formulir Rekapitulasi Ketidaksesuaian', ket: 'Tabel rekap seluruh ketidaksesuaian beserta kategori dan batas waktu perbaikan.', slug: 'Formulir_Rekapitulasi_Ketidaksesuaian' }
];

/* ------------------------------ Format & data ------------------------------ */
function lpCmp(a, b) {
  const R = { I: 1, II: 2, III: 3, IV: 4, V: 5, VI: 6, VII: 7, VIII: 8, IX: 9, X: 10 }, pa = String(a).split('.'), pb = String(b).split('.');
  for (let i = 0; i < Math.max(pa.length, pb.length); i++) { const x = i === 0 ? (R[pa[0]] || 0) : Number(pa[i] || 0), y = i === 0 ? (R[pb[0]] || 0) : Number(pb[i] || 0); if (x !== y) return x - y; }
  return 0;
}
function lpTgl(iso) { const m = String(iso || '').match(/^(\d{4})-(\d{2})-(\d{2})/); return m ? (+m[3]) + ' ' + LP_BLN[+m[2] - 1] + ' ' + m[1] : '-'; }
function lpTglS(iso) { const m = String(iso || '').match(/^(\d{4})-(\d{2})-(\d{2})/); return m ? m[3] + '/' + m[2] + '/' + m[1] : ''; }
function lpPeriode(a, b) {
  const x = String(a || '').match(/^(\d{4})-(\d{2})-(\d{2})/), y = String(b || '').match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (!x && !y) return '-'; if (!x || !y) return lpTgl(a || b);
  if (x[1] === y[1] && x[2] === y[2]) return (x[3] === y[3] ? '' : (+x[3]) + ' – ') + (+y[3]) + ' ' + LP_BLN[+y[2] - 1] + ' ' + y[1];
  if (x[1] === y[1]) return (+x[3]) + ' ' + LP_BLN[+x[2] - 1] + ' – ' + (+y[3]) + ' ' + LP_BLN[+y[2] - 1] + ' ' + y[1];
  return lpTgl(a) + ' – ' + lpTgl(b);
}
function lpCo() { return (typeof BR !== 'undefined' && BR && BR.nama) || P('NAMA_PERUSAHAAN') || 'PT Sentosa Laju Sejahtera'; }
function lpUser(email) {
  const e = lc(email); if (!e) return '';
  const u = (S.d.users || []).find(x => lc(x.Email) === e); if (u && u.Nama) return u.Nama;
  const p = (S.d.penugasan || []).find(x => lc(x.Email) === e); return (p && p.Nama) || email;
}
function lpRingkas(s) {
  s = String(s || '').replace(/\s+/g, ' ').trim(); if (s.length <= 240) return s;
  const c = s.slice(0, 240), i = c.lastIndexOf('. '); if (i > 80) return c.slice(0, i + 1);
  const j = c.lastIndexOf(' '); return (j > 150 ? c.slice(0, j) : c.slice(0, 237)) + '…';
}
/** Lampiran VI: butir (sub / sub-sub elemen) yang nilai auditnya = nilai maksimum. */
function lpSesuai(a) {
  const nl = nilaiOf(a.ID), el = elMap(), kr = krMap(), out = []; let dinilai = 0;
  unitKr().forEach(k => {
    if (isNA(a.ID, k.Kode)) return; const v = nl[k.Kode]; if (!v || v.n === '' || v.n === null || v.n === undefined) return;
    dinilai++; const n = Number(v.n); if (!(k.NilaiMaks > 0) || n < k.NilaiMaks) return;
    const root = rootOf(k.Kode), sub = subOf(k.Kode);
    out.push({ k, nilai: n, cat: String(v.c || '').trim(), elemen: 'Elemen ' + root + (el[root] ? ' ' + el[root].Nama : ''), sublabel: (k.Level === 'subsub' ? 'Sub Sub Elemen ' : 'Sub Elemen ') + k.Kode + ' ' + k.Nama, induk: kr[sub] ? kr[sub].Nama : '' });
  });
  out.sort((x, y) => lpCmp(x.k.Kode, y.k.Kode));
  return { items: out, dinilai };
}
/** Lampiran VII dan VIII: satu nomor NC untuk tiap sub elemen pada tiap kategori (sama seperti pengelompokan di laporan dan ringkasan). */
function lpNC(a) {
  const rank = { Kritikal: 0, Mayor: 1, Minor: 2 }, m = {}, el = elMap(), kr = krMap(), c = {}, kodeOf = {};
  S.d.temuan.forEach(t => { kodeOf[t.ID] = t.Kode; if (t.AuditID !== a.ID || rank[t.Kategori] === undefined) return; const sb = subOf(t.Kode), key = sb + '|' + t.Kategori; (m[key] = m[key] || { kat: t.Kategori, sub: sb, items: [] }).items.push(t); });
  return Object.keys(m).map(k => m[k]).sort((x, y) => lpCmp(x.sub, y.sub) || rank[x.kat] - rank[y.kat]).map(g => {
    g.items.sort((x, y) => lpCmp(x.Kode, y.Kode)); c[g.kat] = (c[g.kat] || 0) + 1; const ids = {}; g.items.forEach(t => { ids[t.ID] = 1; });
    return Object.assign(g, { no: 'NC-' + LP.KODE[g.kat] + '-' + String(c[g.kat]).padStart(2, '0'), root: rootOf(g.sub),
      elLabel: 'Elemen ' + rootOf(g.sub) + (el[rootOf(g.sub)] ? ' ' + el[rootOf(g.sub)].Nama : ''), subLabel: 'Sub Elemen ' + g.sub + (kr[g.sub] ? ' ' + kr[g.sub].Nama : ''),
      tenggat: g.items.map(t => String(t.Tenggat || '').slice(0, 10)).filter(Boolean).sort()[0] || '',
      pica: S.d.pica.filter(p => ids[p.TemuanID]).sort((x, y) => lpCmp(kodeOf[x.TemuanID], kodeOf[y.TemuanID]) || String(x.TS || '').localeCompare(String(y.TS || ''))) });
  });
}
/** Kalimat uraian lengkap + penutup standar "tidak sesuai dengan penerapan SMKP …". */
function lpDesc(t) {
  const u = String(t.Uraian || '').trim(), k = krMap()[t.Kode]; if (/tidak sesuai dengan\s+pene/i.test(u)) return u;
  return u + (/[.!?]$/.test(u) ? ' ' : '. ') + 'Hal ini tidak sesuai dengan penerapan SMKP ' + (k && k.Level === 'subsub' ? 'Sub sub Elemen ' : 'Sub Elemen ') + t.Kode + '.';
}
function lpStats(a) {
  const s = lpSesuai(a), nc = lpNC(a), c = { Kritikal: 0, Mayor: 0, Minor: 0 }; nc.forEach(x => c[x.kat]++);
  return { s, nc, c, hal: nc.reduce((n, x) => n + 1 + Math.max(1, x.pica.length), 0) };
}

/* ------------------------------ Halaman ------------------------------ */
function rLampiran() {
  const el = $('#page-lampiran'), a = curAudit();
  let h = '<div class="ph"><div><div class="crumb">SMKP Minerba · <b>Lampiran</b></div><h1>Lampiran Audit</h1><p>' + (a ? esc(a.Nama) : '') + '</p></div></div>';
  if (!a) { el.innerHTML = h + emptyBox('attach_file', 'Belum ada audit', 'Pilih audit terlebih dahulu.'); return; }
  const st = lpStats(a), sem = a.Status !== 'Disetujui';
  if (sem) h += '<div class="banner" style="margin-bottom:12px"><span class="ms">info</span><div><b>Audit belum disetujui</b><span class="sm">Setiap lampiran akan diberi tanda “DATA SEMENTARA” di bagian atas dokumen.</span></div></div>';
  const chip = (cls, t) => '<span class="chip ' + cls + '">' + t + '</span> ';
  const info = {
    vi: chip('ok', st.s.items.length + ' sub elemen sesuai') + chip('info', st.s.dinilai + ' butir dinilai'),
    vii: chip('info', st.nc.length + ' ketidaksesuaian') + chip('crit', 'Kritikal ' + st.c.Kritikal) + chip('maj', 'Mayor ' + st.c.Mayor) + chip('min', 'Minor ' + st.c.Minor) + chip('ok', '≈ ' + st.hal + ' halaman'),
    viii: chip('info', st.nc.length + ' baris rekap')
  };
  h += '<div class="muted sm" style="margin-bottom:10px">Isi lampiran diambil otomatis dari hasil audit di aplikasi dan diunduh sebagai berkas Word yang mengikuti format formulir resmi.</div><div class="grid g3">';
  LP_DEF.forEach(d => {
    const kosong = (d.id === 'vi' ? !st.s.items.length : !st.nc.length);
    h += '<div class="card"><div class="sec-t">Lampiran ' + d.no + '</div><div class="b" style="font-size:15px;margin-bottom:4px">' + esc(d.judul) + '</div><div class="muted sm" style="margin-bottom:10px">' + esc(d.ket) + '</div>' +
      '<div class="flex wrap" style="gap:6px;margin-bottom:12px">' + info[d.id] + '</div>' +
      '<button class="btn primary" data-lp="' + d.id + '"><span class="ms">download</span>Unduh Word</button>' + (kosong ? '<div class="muted sm" style="margin-top:8px">Belum ada data; dokumen akan berisi keterangan kosong.</div>' : '') + '</div>';
  });
  h += '</div><div class="card" style="margin-top:12px"><div class="flex wrap" style="justify-content:space-between;gap:10px;align-items:center"><div><div class="b">Unduh semua lampiran</div><div class="muted sm">Lampiran VI, VII, dan VIII dalam satu berkas ZIP.</div></div><button class="btn ghost" id="lpAll"><span class="ms">folder_zip</span>Unduh semua (ZIP)</button></div>' +
    '<div class="muted sm" style="margin-top:10px">Catatan: satu nomor NC (NC-KRT, NC-MYR, NC-MNR) diberikan untuk tiap sub elemen pada setiap kategori, menurut urutan sub elemen, sama seperti pengelompokan di laporan. Temuan yang belum ditetapkan kategorinya dan OFI tidak ikut dimuat.</div></div>';
  el.innerHTML = h;
  $$('button[data-lp]', el).forEach(b => b.onclick = () => lpUnduh(b, [b.dataset.lp]));
  $('#lpAll').onclick = function () { lpUnduh(this, LP_DEF.map(d => d.id), true); };
}
async function lpUnduh(btn, ids, zip) {
  const a = curAudit(); if (!a) return; const old = btn.innerHTML; btn.disabled = true; btn.innerHTML = '<span class="spin" style="width:16px;height:16px;border-width:2px"></span>Menyusun…';
  try {
    if (!window.docx) await loadScript('./js/vendor/docx.iife.js');
    const slug = String(a.Nama).replace(/[^\w]+/g, '_').replace(/^_|_$/g, '').slice(0, 40), tgl = todayIso(), files = [];
    for (const id of ids) { const d = LP_DEF.find(x => x.id === id); files.push({ name: 'Lampiran_' + d.no + '_' + d.slug + '_' + slug + '_' + tgl + '.docx', blob: await lpBuat(id, a) }); }
    if (zip) {
      if (!window.JSZip) await loadScript('./js/vendor/jszip.min.js');
      const z = new window.JSZip(); files.forEach(f => z.file(f.name, f.blob)); const zb = await z.generateAsync({ type: 'blob' }), nm = 'Lampiran_VI-VIII_' + slug + '_' + tgl + '.zip';
      lpSimpan(zb, nm); toast('ZIP dibuat: ' + nm, 'ok', 5000);
    } else { lpSimpan(files[0].blob, files[0].name); toast('Word dibuat: ' + files[0].name, 'ok', 5000); }
  } catch (e) { console.error(e); toast('Gagal membuat lampiran: ' + e.message, 'err', 7000); }
  btn.disabled = false; btn.innerHTML = old;
}
function lpSimpan(blob, name) { const u = URL.createObjectURL(blob), l = document.createElement('a'); l.href = u; l.download = name; document.body.appendChild(l); l.click(); l.remove(); setTimeout(() => URL.revokeObjectURL(u), 4000); }

/* ------------------------------ Pembuat Word ------------------------------ */
function lpKit() {
  const d = window.docx, B = { style: d.BorderStyle.SINGLE, size: 4, color: '000000' }, N = { style: d.BorderStyle.NONE, size: 0, color: 'FFFFFF' };
  const ALL = { top: B, bottom: B, left: B, right: B }, NONE = { top: N, bottom: N, left: N, right: N };
  const k = { d, B, N, ALL, NONE };
  k.run = (t, o) => new d.TextRun(Object.assign({ text: String(t), font: LP.F, size: LP.SZ }, o || {}));
  k.para = (t, o) => { o = o || {}; return new d.Paragraph(Object.assign({ children: [k.run(t, o.run)], spacing: { before: 0, after: 40 } }, o.p || {})); };
  k.paras = (t, o) => String(t === null || t === undefined || String(t).trim() === '' ? '-' : t).split(/\r?\n/).map(l => k.para(l, o));
  k.bullets = (lines, o) => (lines.length ? lines : ['-']).map(l => new d.Paragraph(Object.assign({ children: [k.run(l, o && o.run)], spacing: { before: 0, after: 40 } }, lines.length ? { numbering: { reference: 'bul', level: 0 } } : {})));
  k.gap = n => new d.Paragraph({ children: [new d.TextRun({ text: '', size: 4 })], spacing: { before: 0, after: n === undefined ? 120 : n } });
  k.title = (t, first, o) => new d.Paragraph(Object.assign({ alignment: d.AlignmentType.CENTER, spacing: { before: 0, after: 60 }, pageBreakBefore: !first, children: [k.run(t, { bold: true, size: 22 })] }, o || {}));
  k.cell = (ch, w, o) => new d.TableCell(Object.assign({ children: ch, width: { size: w, type: d.WidthType.DXA }, borders: ALL, margins: { top: 50, bottom: 50, left: 100, right: 100 } }, o || {}));
  k.row = (cells, o) => new d.TableRow(Object.assign({ children: cells }, o || {}));
  k.tbl = (cols, rows, bordered) => new d.Table(Object.assign({ width: { size: cols.reduce((a, b) => a + b, 0), type: d.WidthType.DXA }, columnWidths: cols, rows, layout: d.TableLayoutType.FIXED },
    bordered === false ? { borders: { top: N, bottom: N, left: N, right: N, insideHorizontal: N, insideVertical: N } } : {}));
  /** Baris isian: label tebal di kiri, kotak bernilai di kanan (seperti formulir). */
  k.fields = (list, W) => {
    const wl = 2700, wv = W - wl, rows = [];
    list.forEach((f, i) => {
      if (i) rows.push(k.row([k.cell([k.gap(0)], wl, { borders: NONE }), k.cell([k.gap(0)], wv, { borders: NONE })], { height: { value: 110, rule: d.HeightRule.EXACT } }));
      rows.push(k.row([k.cell([k.para(f[0], { run: { bold: true } })], wl, { borders: NONE, verticalAlign: d.VerticalAlign.CENTER }), k.cell(k.paras(f[1]), wv, { verticalAlign: d.VerticalAlign.CENTER })], { cantSplit: true }));
    });
    return k.tbl([wl, wv], rows, false);
  };
  /** Kotak berlabel: baris label di atas, isi di bawah. */
  k.box = (label, content, W) => k.tbl([W], [
    k.row([k.cell([k.para(label)], W, { shading: { type: d.ShadingType.CLEAR, fill: 'F2F2F2', color: 'auto' } })], { cantSplit: true }),
    k.row([k.cell(content, W)], { height: { value: 700, rule: d.HeightRule.ATLEAST } })]);
  /** Baris tanda tangan: Nama | nama | Tanda Tangan | kosong | Tanggal | tanggal. */
  k.sign = (rows, W) => {
    const c = [1450, 2200, 1300, 1400, 1050, W - 7400];
    return k.tbl(c, rows.map(r => k.row([
      k.cell([k.para(r[0])], c[0], { verticalAlign: d.VerticalAlign.CENTER }), k.cell(r[1].length ? r[1].map(x => k.para(x)) : [k.para('')], c[1], { verticalAlign: d.VerticalAlign.CENTER }),
      k.cell([k.para('Tanda Tangan')], c[2], { verticalAlign: d.VerticalAlign.CENTER }), k.cell([k.para('')], c[3]),
      k.cell([k.para('Tanggal')], c[4], { verticalAlign: d.VerticalAlign.CENTER }), k.cell(r[2].length ? r[2].map(x => k.para(x)) : [k.para('')], c[5], { verticalAlign: d.VerticalAlign.CENTER })
    ], { cantSplit: true, height: { value: 760, rule: d.HeightRule.ATLEAST } })), true);
  };
  k.dok = (children, o) => {
    const land = !!o.land, W = land ? 15840 : 12240, H = land ? 12240 : 15840;
    return new d.Document({
      creator: (S.user && S.user.nama) || lpCo(), title: o.judul, description: 'Lampiran Audit SMKP — dibuat dari aplikasi E-IASMKP',
      styles: { default: { document: { run: { font: LP.F, size: LP.SZ } } } },
      numbering: { config: [{ reference: 'bul', levels: [{ level: 0, format: d.LevelFormat.BULLET, text: '•', alignment: d.AlignmentType.LEFT, style: { paragraph: { indent: { left: 360, hanging: 260 } } } }] }] },
      sections: [{
        properties: { page: { size: { width: 12240, height: 15840, orientation: land ? d.PageOrientation.LANDSCAPE : d.PageOrientation.PORTRAIT }, margin: { top: 1080, right: 1440, bottom: 1080, left: 1440, header: 720, footer: 600 } } },
        footers: { default: new d.Footer({ children: [new d.Paragraph({ alignment: d.AlignmentType.RIGHT, children: [k.run(o.footer + ' · ' + lpCo() + ' · Halaman ', { size: 16, color: '666666' }), new d.TextRun({ children: [d.PageNumber.CURRENT], font: LP.F, size: 16, color: '666666' })] })] }) },
        children
      }]
    });
  };
  k.sem = (a, pb) => a.Status !== 'Disetujui' ? [k.para('DATA SEMENTARA — audit belum disetujui', { run: { bold: true, color: '991B1B', size: 18 }, p: { alignment: d.AlignmentType.CENTER, spacing: { after: 80 }, pageBreakBefore: !!pb } })] : [];
  return k;
}
async function lpBuat(id, a) {
  const k = lpKit(), blob = d => window.docx.Packer.toBlob(d);
  if (id === 'vi') return blob(lpDocVI(k, a)); if (id === 'vii') return blob(lpDocVII(k, a)); return blob(lpDocVIII(k, a));
}
const lpHead = (k, a, first, W, judul2) => [].concat(k.sem(a), judul2.map((t, i) => k.title(t, i === 0 ? first : true)), [k.gap(160), k.fields([['Nama Perusahaan', lpCo()], ['Tanggal Audit', lpPeriode(a.TglMulai, a.TglSelesai)]], W)]);

/* ---------- Lampiran VI: Formulir Kesesuaian ---------- */
function lpDocVI(k, a) {
  const W = 9360, d = k.d, s = lpSesuai(a), co = lpCo(); const ch = lpHead(k, a, true, W, ['FORMULIR KESESUAIAN AUDIT', 'PENERAPAN SISTEM MANAJEMEN KESELAMATAN PERTAMBANGAN']);
  ch.push(k.gap(160), k.para('Uraian Kesesuaian', { run: { bold: true } }), k.gap(60));
  if (!s.items.length) ch.push(k.para('Belum ada sub elemen yang nilai auditnya sama dengan nilai maksimum.', { run: { italics: true, color: '666666' } }));
  s.items.forEach(x => {
    const ket = x.cat ? k.paras(x.cat) : [k.para(co + ' telah memenuhi seluruh persyaratan ' + x.k.Nama + ' sesuai ketentuan SMKP.')];
    ket.push(k.para('Nilai audit ' + x.nilai + ' dari nilai maksimum ' + x.k.NilaiMaks + '.', { run: { italics: true, size: 16, color: '666666' } }));
    const kp = { p: { keepNext: true } };
    ch.push(k.tbl([1900, W - 1900], [
      k.row([k.cell([k.para('Elemen', kp)], 1900), k.cell([k.para(x.elemen, kp)], W - 1900)], { cantSplit: true }),
      k.row([k.cell([k.para('Sub Elemen', kp)], 1900), k.cell([k.para(x.sublabel, kp)], W - 1900)], { cantSplit: true }),
      k.row([k.cell([k.para('Keterangan')], 1900), k.cell(ket, W - 1900)], { cantSplit: true })]), k.gap(160));
  });
  const ld = String(a.LeadAuditor || '').trim(); ch.push(k.gap(120), k.sign([['Lead Auditor', ld ? [ld] : [], [lpTglS(a.TglPenutupan || a.TglSelesai)].filter(Boolean)]], W));
  return k.dok(ch, { judul: 'Lampiran VI — Formulir Kesesuaian Audit', footer: 'Lampiran VI', land: false });
}

/* ---------- Lampiran VII: Formulir Ketidaksesuaian dan Tindak Lanjut ---------- */
function lpDocVII(k, a) {
  const W = 9360, d = k.d, nc = lpNC(a), ch = [], co = lpCo(), sem = a.Status !== 'Disetujui', kr = krMap(), uniq = arr => { const o = {}, r = []; arr.forEach(x => { x = String(x || '').trim(); if (x && !o[lc(x)]) { o[lc(x)] = 1; r.push(x); } }); return r; };
  const kt = (on, t) => new d.Paragraph({ spacing: { before: 0, after: 80 }, children: [new d.TextRun({ text: on ? '☒' : '☐', font: 'Segoe UI Symbol', size: LP.SZ }), k.run('  ' + t)] });
  const T1 = 'FORMULIR KETIDAKSESUAIAN DAN TINDAK LANJUT KETIDAKSESUAIAN AUDIT', T2 = 'PENERAPAN SISTEM MANAJEMEN KESELAMATAN PERTAMBANGAN';
  if (!nc.length) { ch.push.apply(ch, lpHead(k, a, true, W, [T1, T2])); ch.push(k.gap(160), k.para('Belum ada ketidaksesuaian yang ditetapkan kategorinya pada audit ini.', { run: { italics: true, color: '666666' } })); }
  nc.forEach((x, i) => {
    const kolom = [1900, 5700, 1760], multi = x.items.length > 1, bl = arr => arr.map(t => (multi ? '- ' : '') + t).join('\n'), idset = {}; x.items.forEach(t => { idset[t.ID] = 1; });
    const bukti = uniq((S.d.bukti || []).filter(b => idset[b.TemuanID] && !b.TindakID).map(b => b.Nama));
    const lokasi = uniq(x.items.map(t => [t.Lokasi, t.Departemen ? 'Departemen: ' + t.Departemen : ''].filter(Boolean).join(' — ')));
    const butir = uniq(x.items.filter(t => t.Kode !== x.sub).map(t => 'Sub sub Elemen ' + t.Kode + (kr[t.Kode] ? ' ' + kr[t.Kode].Nama : ''))), persy = uniq(x.items.map(t => t.Persyaratan)).map(t => 'Persyaratan: ' + t);
    const lead = String(a.LeadAuditor || '').trim(), auditor = uniq([lead].concat(x.items.map(t => lpUser(t.Oleh)))).slice(0, 3), tglT = lpTglS(x.items.map(t => t.TglTemuan).filter(Boolean).sort()[0] || a.TglPenutupan || '');
    const auditi = uniq(x.pica.map(p => p.PIC || lpUser(p.PICEmail)).concat(x.items.map(t => t.PICDitunjuk))).slice(0, 2);
    /* ---- Halaman 1 ---- */
    ch.push.apply(ch, [].concat(k.sem(a, i > 0), [k.title(T1, i === 0 || sem), k.title(T2, true), k.gap(140)]));
    ch.push(k.fields([['Nama Perusahaan', co], ['Tanggal Audit', lpPeriode(a.TglMulai, a.TglSelesai)], ['Nomor Ketidaksesuaian', x.no]], W), k.gap(120), k.para('Uraian Ketidaksesuaian', { run: { bold: true } }), k.gap(40));
    ch.push(k.tbl(kolom, [
      k.row([k.cell([k.para('Uraian Masalah'), k.para('(Problem)', { run: { italics: true } })], kolom[0]), k.cell(k.paras(bl(x.items.map(t => lpRingkas(t.Uraian)))), kolom[1]),
        k.cell([k.para('Kategori'), k.gap(80), kt(x.kat === 'Kritikal', 'Kritikal'), kt(x.kat === 'Mayor', 'Mayor'), kt(x.kat === 'Minor', 'Minor')], kolom[2], { rowSpan: 4 })], { cantSplit: true }),
      k.row([k.cell([k.para('Area / Lokasi & Departemen'), k.para('(Location)', { run: { italics: true } })], kolom[0]), k.cell(k.paras(lokasi.join('\n')), kolom[1])], { cantSplit: true }),
      k.row([k.cell([k.para('Bukti'), k.para('(Objective Evidence)', { run: { italics: true } })], kolom[0]), k.cell(k.paras(bukti.length ? bukti.join('\n') : '-'), kolom[1])], { cantSplit: true }),
      k.row([k.cell([k.para('Referensi (Reference)'), k.para('Elemen'), k.para('Sub Elemen')], kolom[0]), k.cell(k.paras(['SMKP', x.elLabel, x.subLabel].concat(butir, persy).join('\n')), kolom[1])], { cantSplit: true }),
      k.row([k.cell([k.para('Deskripsi:', { run: { bold: true } })].concat(k.paras(bl(x.items.map(lpDesc)), { p: { alignment: d.AlignmentType.JUSTIFIED } })), W, { columnSpan: 3 })])]), k.gap(100));
    ch.push(k.para('Batas Waktu Perbaikan', { run: { bold: true }, p: { keepNext: true } }), k.tbl([W], [k.row([k.cell([k.para(x.tenggat ? lpTgl(x.tenggat) : '-')], W)], { cantSplit: true })]), k.gap(100));
    ch.push(k.sign([['Nama Auditor', auditor, auditor.map(() => tglT)], ['Nama Auditi', auditi, []]], W));
    /* ---- Halaman 2 (satu per tindak lanjut; bila belum ada, satu lembar kosong untuk diisi) ---- */
    (x.pica.length ? x.pica : [null]).forEach((p, j) => {
      const t = p ? (x.items.find(z => z.ID === p.TemuanID) || x.items[0]) : x.items[0], pre = multi ? '[' + t.Kode + '] ' : '';
      const aks = String(t.AkarMasalah || '').trim(), whys = [t.Why1, t.Why2, t.Why3, t.Why4, t.Why5].filter(Boolean).map((w, n) => 'Mengapa ' + (n + 1) + ': ' + w);
      const tindak = []; if (p) { String(p.Koreksi || '').split(/\r?\n/).filter(z => z.trim()).forEach(z => tindak.push('Koreksi: ' + z.trim())); String(p.Korektif || '').split(/\r?\n/).filter(z => z.trim()).forEach(z => tindak.push('Tindakan korektif: ' + z.trim())); }
      const bk = p ? (S.d.bukti || []).filter(b => b.TindakID === p.ID).map(b => b.Nama) : [];
      const st = p ? p.Status : '', ver = st === 'Terverifikasi' ? 'Sesuai' + (p.CatatanVerif ? '\n' + p.CatatanVerif : '') : st === 'Ditolak' ? 'Tidak sesuai' + (p.CatatanVerif ? '\n' + p.CatatanVerif : '') : st === 'Diajukan' ? 'Menunggu verifikasi auditor.' : '';
      ch.push(new d.Paragraph({ pageBreakBefore: true, spacing: { before: 0, after: 80 }, children: [k.run('Tindak Lanjut Audit', { bold: true, size: 22 })] }));
      ch.push.apply(ch, k.sem(a));
      ch.push(k.fields([['Nomor Ketidaksesuaian', x.no]], W), k.gap(100),
        k.box('Investigasi Akar Permasalahan', k.paras(aks || whys.length ? pre + (aks || whys.join('\n')) : ''), W), k.gap(100),
        k.box('Tindakan Perbaikan', k.bullets(tindak), W), k.gap(100),
        k.box('Bukti', k.paras(bk.length ? bk.join('\n') : '-'), W), k.gap(100),
        k.fields([['Tanggal Perbaikan', p && p.Target ? lpTgl(p.Target) : '-']], W), k.gap(100),
        k.sign([['Nama Auditi', p ? [p.PIC || lpUser(p.PICEmail)].filter(Boolean) : [], p && (st === 'Diajukan' || st === 'Terverifikasi' || st === 'Ditolak') ? [lpTglS(p.TS)] : []]], W), k.gap(160),
        k.para('Ulasan Tim Auditor', { run: { bold: true }, p: { keepNext: true } }), k.fields([['Nomor Tindak Lanjut', p ? String(j + 1) : '']], W), k.gap(100),
        k.box('Verifikasi', k.paras(ver), W), k.gap(100),
        k.sign([['Nama Auditor', p && p.VerifOleh ? [lpUser(p.VerifOleh)] : [], p && p.VerifTS ? [lpTglS(p.VerifTS)] : []]], W));
    });
  });
  return k.dok(ch, { judul: 'Lampiran VII — Formulir Ketidaksesuaian dan Tindak Lanjut', footer: 'Lampiran VII', land: false });
}

/* ---------- Lampiran VIII: Formulir Rekapitulasi Ketidaksesuaian ---------- */
function lpDocVIII(k, a) {
  const W = 12960, d = k.d, nc = lpNC(a), kol = [700, 1900, 6960, 1300, 2100], ch = lpHead(k, a, true, W, ['FORMULIR REKAPITULASI KETIDAKSESUAIAN']), gr = { type: d.ShadingType.CLEAR, fill: 'D9D9D9', color: 'auto' };
  const th = (t, i) => k.cell([k.para(t, { run: { bold: true }, p: { alignment: d.AlignmentType.CENTER } })], kol[i], { shading: gr, verticalAlign: d.VerticalAlign.CENTER });
  const rows = [k.row(['No', 'Nomor Ketidaksesuaian', 'Deskripsi Ketidaksesuaian', 'Kategori', 'Batas Waktu Perbaikan'].map(th), { tableHeader: true, cantSplit: true })], c = { Kritikal: 0, Mayor: 0, Minor: 0 };
  nc.forEach((x, i) => {
    c[x.kat]++; const multi = x.items.length > 1, desk = x.items.map(t => (multi ? '- ' : '') + lpDesc(t)).join('\n');
    rows.push(k.row([k.cell([k.para(String(i + 1), { p: { alignment: d.AlignmentType.CENTER } })], kol[0]), k.cell([k.para(x.no)], kol[1]), k.cell(k.paras(desk, { p: { alignment: d.AlignmentType.JUSTIFIED } }), kol[2]), k.cell([k.para(x.kat)], kol[3]), k.cell([k.para(x.tenggat ? lpTgl(x.tenggat) : '-')], kol[4])]));
  });
  if (!nc.length) rows.push(k.row([k.cell([k.para('Belum ada ketidaksesuaian yang ditetapkan kategorinya pada audit ini.', { run: { italics: true, color: '666666' } })], W, { columnSpan: 5 })]));
  const ld = String(a.LeadAuditor || '').trim();
  ch.push(k.gap(160), k.tbl(kol, rows), k.gap(200), k.fields([['Jumlah Temuan Kritikal', String(c.Kritikal)], ['Jumlah Temuan Mayor', String(c.Mayor)], ['Jumlah Temuan Minor', String(c.Minor)]], 4200), k.gap(200),
    k.sign([['Lead Auditor', ld ? [ld] : [], [lpTglS(a.TglPenutupan || a.TglSelesai)].filter(Boolean)]], 9360));
  return k.dok(ch, { judul: 'Lampiran VIII — Formulir Rekapitulasi Ketidaksesuaian', footer: 'Lampiran VIII', land: true });
}
