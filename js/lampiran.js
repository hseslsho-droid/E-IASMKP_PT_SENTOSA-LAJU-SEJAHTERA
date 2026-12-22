/* =====================================================================
   Lampiran Audit — berkas Word (.docx) dibuat langsung di browser (docx-js)
   VI  Formulir Kesesuaian Audit
   VII Formulir Ketidaksesuaian dan Tindak Lanjut Ketidaksesuaian Audit
   VIII Formulir Rekapitulasi Ketidaksesuaian
   Tanpa server: data diambil dari state aplikasi (S) lalu diunduh sebagai .docx
   ===================================================================== */
'use strict';
const LP = { F: 'Arial', SZ: 20, KODE: { Kritikal: 'KRT', Mayor: 'MYR', Minor: 'MNR' } };
const LP_XL = {"I.1":"K9","I.2":"K10","I.3":"K11","I.4":"K12","I.5":"K13","II.1":"K16","II.2.1":"L18","II.2.2":"L19","II.2.3":"L20","II.2.4":"L21","II.2.5":"L22","II.3":"K23","II.4":"K24","II.5":"K25","III.1":"K28","III.2.1":"L30","III.2.2":"L31","III.2.3":"L32","III.3":"K33","III.4":"K34","III.5":"K35","III.6":"K36","III.7":"K37","III.8":"K38","III.9":"K39","III.10.1":"L41","III.10.2":"L42","III.11":"K43","III.12.1":"L45","III.12.2":"L46","III.12.3":"L47","III.12.4":"L48","III.12.5":"L49","III.13":"K50","IV.1.1":"L54","IV.1.2":"L55","IV.1.3":"L56","IV.2.1":"L58","IV.2.2":"L59","IV.2.3":"L60","IV.2.4":"L61","IV.2.5":"L62","IV.2.6":"L63","IV.2.7":"L64","IV.2.8":"L65","IV.2.9":"L66","IV.2.10":"L67","IV.3.1":"L69","IV.3.2":"L70","IV.3.3":"L71","IV.3.4":"L72","IV.3.5":"L73","IV.3.6":"L74","IV.3.7":"L75","IV.3.8":"L76","IV.3.9":"L77","IV.3.10":"L78","IV.4.1":"L80","IV.4.2":"L81","IV.4.3":"L82","IV.4.4":"L83","IV.4.5":"L84","IV.5.1":"L86","IV.5.2":"L87","IV.5.3":"L88","IV.5.4":"L89","IV.6.1":"L91","IV.6.2":"L92","IV.7":"K93","IV.8.1":"L95","IV.8.2":"L96","IV.8.3":"L97","IV.9":"K98","IV.10":"K99","IV.11":"K100","V.1.1":"L104","V.1.2":"L105","V.1.3":"L106","V.1.4":"L107","V.1.5":"L108","V.2":"K109","V.3":"K110","V.4":"K111","V.5.1":"L113","V.5.2":"L114","V.5.3":"L115","V.5.4":"L116","V.5.5":"L117","V.6":"K118","V.7":"K119","VI.1":"K122","VI.2":"K123","VI.3":"K124","VI.4":"K125","VII.1":"K128","VII.2":"K129","VII.3":"K130","VII.4":"K131","VII.5":"K132","VII.6":"K133"};
const LP_XLSX = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const LP_BLN = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'];
const LP_DEF = [
  { id: 'i', no: 'I', ext: 'xlsx', judul: 'Formulir Kriteria Audit SMKP Minerba', ket: 'Nilai audit setiap butir kriteria, skor per elemen, grafik radar (GAP Analysis), dan daftar tindak lanjut (PICA) dalam satu berkas Excel berumus.', slug: 'Formulir_Kriteria_SMKP' },
  { id: 'ii', no: 'II', judul: 'Formulir Rencana Tindak Lanjut Ketidaksesuaian Audit', ket: 'Tabel rencana tindak lanjut tiap ketidaksesuaian: deskripsi, akar permasalahan, tindakan koreksi, penanggung jawab, dan batas waktu perbaikan.', slug: 'Formulir_Rencana_Tindak_Lanjut' },
  { id: 'iii', no: 'III', judul: 'Daftar Hadir Pertemuan Pembukaan', ket: 'Daftar hadir peserta pertemuan pembukaan audit lengkap dengan kolom tanda tangan (gambar tanda tangan bila sudah dibubuhkan di aplikasi).', slug: 'Daftar_Hadir_Pertemuan_Pembukaan' },
  { id: 'iv', no: 'IV', judul: 'Daftar Hadir Pertemuan Penutupan', ket: 'Daftar hadir peserta pertemuan penutupan audit lengkap dengan kolom tanda tangan (gambar tanda tangan bila sudah dibubuhkan di aplikasi).', slug: 'Daftar_Hadir_Pertemuan_Penutupan' },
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
/* =====================================================================
   Catatan Kesesuaian (KS): ditulis auditor pada butir yang bernilai penuh, bentuknya seperti catatan ketidaksesuaian.
   Disimpan sebagai baris Temuan berkategori "Kesesuaian" (nomor KS-001…), berstatus Closed, tanpa PICA/tenggat,
   tidak ikut hitungan Kritikal/Mayor/Minor, dan masuk Praktik baik (5.1.1) serta Lampiran VI. Tidak diambil otomatis dari rubrik.
   ===================================================================== */
/** Butir (sub elemen / sub-sub elemen) yang kini bernilai penuh dan bukan N/A. */
function ksPenuh(aid) {
  const nl = nilaiOf(aid), out = [];
  unitKr().forEach(k => { if (isNA(aid, k.Kode)) return; const v = nl[k.Kode], mx = Number(k.NilaiMaks); if (!v || v.n === '' || v.n === null || v.n === undefined || !(mx > 0) || Number(v.n) < mx) return; out.push({ k, kode: k.Kode, nilai: Number(v.n) }); });
  return out.sort((x, y) => lpCmp(x.kode, y.kode));
}
const ksRecs = aid => (S.d.ks || []).filter(r => r.AuditID === aid).sort((x, y) => lpCmp(x.Kode, y.Kode) || String(x.Nomor).localeCompare(String(y.Nomor)));
function ksList(aid) {
  const penuh = {}; ksPenuh(aid).forEach(f => { penuh[f.kode] = f; });
  return ksRecs(aid).map(r => { const f = penuh[r.Kode], uraian = String(r.Uraian || '').trim(); return { rec: r, k: f ? f.k : (krMap()[r.Kode] || {}), kode: r.Kode, sub: subOf(r.Kode), nilai: f ? f.nilai : null, no: r.Nomor, uraian, lokasi: r.Lokasi || '', acuan: r.Persyaratan || '', catatan: true, valid: !!f && !!uraian }; });
}
/** Hanya catatan yang masih valid (butirnya masih bernilai penuh) yang masuk laporan dan lampiran. */
const ksTemuan = aid => ksList(aid).filter(x => x.valid);
/** Bentuk yang sama dengan baris Praktik_Baik, supaya langsung masuk ke Praktik baik (5.1.1) dan Ringkasan. */
const ksPraktik = aid => ksTemuan(aid).map(x => ({ ID: 'KS|' + x.rec.ID, AuditID: aid, Kode: x.kode, Uraian: x.uraian, Lokasi: x.lokasi, ks: x.no, auto: false }));
const ksItemHtml = x => '<div class="click" style="padding:8px 0;border-top:1px solid var(--line,#e3e7f0);cursor:pointer" data-id="' + esc(x.rec.ID) + '" onclick="ksModal({id:this.dataset.id})"><div class="flex wrap" style="gap:6px;align-items:center"><span class="chip ' + (x.valid ? 'ok' : 'maj') + '">' + esc(x.no) + '</span><span class="chip info">' + (x.k.Level === 'subsub' ? 'Sub-sub elemen ' : 'Sub-elemen ') + esc(x.kode) + '</span>' + (x.lokasi ? '<span class="muted sm">' + esc(x.lokasi) + '</span>' : '') + (x.valid ? '' : '<span class="chip maj">nilai tidak penuh lagi — tidak ikut laporan</span>') + '</div><div class="sm" style="margin-top:4px">' + esc(x.uraian) + '</div></div>';
/** Panel di halaman Temuan. */
function ksPanel(a) {
  const all = ksList(a.ID), penuh = ksPenuh(a.ID), belum = penuh.filter(f => !all.some(x => x.kode === f.kode && x.valid)), bisa = canTemuan() && a.Status !== 'Disetujui';
  if (!all.length && !penuh.length) return '';
  return '<details class="card mt16" style="margin-top:12px"' + (all.length ? '' : ' open') + '><summary style="cursor:pointer;display:flex;gap:10px;align-items:center;flex-wrap:wrap"><span class="chip ok"><span class="ms sm">verified</span>Kesesuaian</span><b>' + all.filter(x => x.valid).length + ' catatan kesesuaian (KS)</b><span class="muted sm">ditulis auditor pada butir bernilai penuh · tanpa PICA dan tenggat · masuk Praktik baik (5.1.1) dan Lampiran VI</span></summary>' +
    (bisa && penuh.length ? '<div style="margin-top:10px"><button class="btn sm primary" onclick="ksModal({})"><span class="ms sm">add_task</span>Catatan kesesuaian</button></div>' : '') +
    '<div style="margin-top:6px">' + (all.length ? all.map(ksItemHtml).join('') : '<div class="muted sm" style="margin-top:8px">Belum ada catatan kesesuaian.</div>') + '</div>' +
    (belum.length ? '<div class="banner mt8" style="margin-top:10px"><span class="ms">edit_note</span><div><b>' + belum.length + ' butir bernilai penuh belum punya catatan kesesuaian</b><span class="sm">' + belum.slice(0, 14).map(f => esc(f.kode)).join(', ') + (belum.length > 14 ? ' …' : '') + '</span></div></div>' : '') + '</details>';
}
/** Pada kartu butir di Checklist: daftar catatan kesesuaian milik butir yang bernilai penuh. */
function ksButirHtml(aid, kode) {
  if (!ksPenuh(aid).some(f => f.kode === kode)) return '';
  const rs = ksList(aid).filter(x => x.kode === kode);
  return '<div class="detail" style="margin-top:10px;background:var(--ok-bg,#ecfdf5)"><div class="sm b"><span class="ms sm">verified</span> Nilai penuh · ' + (rs.length ? rs.length + ' catatan kesesuaian' : 'belum ada catatan kesesuaian') + '</div>' + rs.map(ksItemHtml).join('') + (rs.length ? '' : '<div class="muted sm" style="margin-top:4px">Tuliskan catatan kesesuaian agar butir ini masuk Praktik baik (5.1.1) dan Lampiran VI.</div>') + '</div>';
}
function ksBtnHtml(a, k, val) {
  if (a.Status === 'Disetujui' || !canTemuan() || !ksPenuh(a.ID).some(f => f.kode === k.Kode)) return '';
  return '<button class="btn sm ok" data-k="' + esc(k.Kode) + '" onclick="ksModal({kode:this.dataset.k})"><span class="ms sm">verified</span>Catatan kesesuaian</button>';
}
/** Form catatan kesesuaian — susunannya mengikuti form catatan ketidaksesuaian. */
function ksModal(opt) {
  opt = opt || {}; const a = curAudit(); if (!a) { toast('Pilih audit dahulu.', 'warn'); return; }
  if (a.Status === 'Disetujui') { toast('Audit sudah disetujui.', 'warn'); return; }
  const rec = opt.id ? (S.d.ks || []).find(x => x.ID === opt.id) : null; if (opt.id && !rec) return;
  const penuh = ksPenuh(a.ID); if (!rec && !penuh.length) { toast('Belum ada butir bernilai penuh. Catatan kesesuaian hanya untuk butir dengan nilai maksimum.', 'warn', 6500); return; }
  const kr = krMap(), opsi = penuh.map(f => ({ kode: f.kode, nama: f.k.Nama })); if (rec && !opsi.some(o => o.kode === rec.Kode)) opsi.unshift({ kode: rec.Kode, nama: (kr[rec.Kode] || {}).Nama || '' });
  const sel = rec ? rec.Kode : (opt.kode && opsi.some(o => o.kode === opt.kode) ? opt.kode : opsi[0].kode), files = [];
  const ov = openModal(mHead(rec ? 'Catatan kesesuaian ' + rec.Nomor : 'Catatan kesesuaian', 'verified') + '<div class="m-body">' +
    '<div class="field"><label class="label">Butir kriteria SMKP (bernilai penuh) *</label><select class="select" id="ksK">' + opsi.map(o => '<option value="' + esc(o.kode) + '"' + (o.kode === sel ? ' selected' : '') + '>' + esc(o.kode) + ' — ' + esc(String(o.nama).slice(0, 90)) + '</option>').join('') + '</select></div>' +
    '<div class="field"><label class="label">Lokasi / area</label><input class="input" id="ksL" list="dlLokKs" placeholder="Contoh: Workshop Pit 3" value="' + esc(rec ? rec.Lokasi || '' : '') + '"><datalist id="dlLokKs">' + lokasiOptions(a.ID).map(l => '<option value="' + esc(l) + '">').join('') + '</datalist></div>' +
    '<div class="field"><label class="label">Uraian kesesuaian (fakta objektif) *</label><textarea class="textarea" id="ksU" placeholder="Kondisi yang ditemukan sudah sesuai: dokumen, rekaman, hasil wawancara, atau pengamatan lapangan…">' + esc(rec ? rec.Uraian || '' : '') + '</textarea></div>' +
    '<div class="field"><label class="label">Persyaratan / acuan yang dipenuhi</label><textarea class="textarea" id="ksP" placeholder="Pasal peraturan, prosedur, atau standar">' + esc(rec ? rec.Persyaratan || '' : '') + '</textarea></div>' +
    '<div class="banner info"><span class="ms">verified</span><div><b>Kesesuaian — bukan ketidaksesuaian</b><span class="sm">Tidak memerlukan PICA dan tenggat, tidak mengganggu status Review, serta otomatis masuk Praktik baik (5.1.1) dan Lampiran VI.</span></div></div>' +
    '<div class="field"><label class="label">Bukti foto / dokumen</label>' + (rec ? evidenceHtml({ auditId: a.ID, temuanId: rec.ID }, true) : '<div class="flex wrap"><button type="button" class="btn ghost sm" id="ksFoto"><span class="ms sm">photo_camera</span>Ambil foto</button><button type="button" class="btn ghost sm" id="ksFile"><span class="ms sm">attach_file</span>Pilih berkas</button><span class="muted sm" id="ksFl">Belum ada berkas</span></div>') + '</div></div>' +
    '<div class="m-foot">' + (rec ? '<button class="btn ghost" id="ksDel" style="margin-right:auto"><span class="ms">delete</span>Hapus</button>' : '') + '<button class="btn ghost" onclick="closeModal()">Batal</button><button class="btn primary" id="ksGo"><span class="ms">save</span>Simpan catatan</button></div>', { wide: true });
  const addF = cam => pickFile({ camera: cam }, f => { files.push(f); $('#ksFl').textContent = files.length + ' berkas dipilih'; });
  if (!rec) { $('#ksFoto', ov).onclick = () => addF(true); $('#ksFile', ov).onclick = () => addF(false); }
  if (rec) $('#ksDel', ov).onclick = async () => { const c = await confirmBox('Hapus catatan kesesuaian?', rec.Nomor + ' akan dihapus dari Praktik baik dan Lampiran VI.', 'Hapus', 'danger'); if (!c) return; save('Temuan', { ID: rec.ID, AuditID: a.ID }, true); closeModal(); touch(); toast('Catatan kesesuaian dihapus.', 'ok'); };
  $('#ksGo', ov).onclick = () => {
    const u = $('#ksU').value.trim(); if (!u) { toast('Uraian kesesuaian wajib diisi.', 'err'); return; }
    const k = $('#ksK').value, data = { Kode: k, Lokasi: $('#ksL').value.trim(), Uraian: u, Persyaratan: $('#ksP').value.trim() };
    if (rec) { save('Temuan', Object.assign({ ID: rec.ID, AuditID: a.ID, Kategori: 'Kesesuaian' }, data)); closeModal(); touch(); toast('Catatan ' + rec.Nomor + ' diperbarui.', 'ok'); return; }
    const n = (S.d.ks || []).filter(x => x.AuditID === a.ID).reduce((m, x) => { const z = /(\d+)$/.exec(String(x.Nomor || '')); return z && +z[1] > m ? +z[1] : m; }, 0) + 1, id = uid(), no = 'KS-' + String(n).padStart(3, '0');
    save('Temuan', Object.assign({ ID: id, AuditID: a.ID, Nomor: no, Departemen: '', Kategori: 'Kesesuaian', KategoriUsulan: '', Status: 'Closed', Tenggat: '', PICDitunjuk: '', Oleh: S.user.email, TS: nowIso(), TglTemuan: todayIso() }, data));
    files.forEach(f => uploadEvidence(f, { auditId: a.ID, temuanId: id, kode: k })); closeModal(); touch(); toast('Catatan kesesuaian ' + no + ' disimpan.', 'ok');
  };
}
function lpSesuai(a) {
  const el = elMap(), kr = krMap(), nl = nilaiOf(a.ID); let dinilai = 0; unitKr().forEach(k => { if (isNA(a.ID, k.Kode)) return; const v = nl[k.Kode]; if (v && v.n !== '' && v.n !== null && v.n !== undefined) dinilai++; });
  const ks = ksTemuan(a.ID), penuh = ksPenuh(a.ID);
  const items = ks.map(x => { const root = rootOf(x.kode), kk = x.k; return { no: x.no, k: kk, nilai: x.nilai, cat: x.uraian, lokasi: x.lokasi, acuan: x.acuan, elemen: 'Elemen ' + root + (el[root] ? ' ' + el[root].Nama : ''), sublabel: (kk.Level === 'subsub' ? 'Sub Sub Elemen ' : 'Sub Elemen ') + kk.Kode + ' ' + kk.Nama, induk: kr[x.sub] ? kr[x.sub].Nama : '' }; });
  return { items, dinilai, penuh: penuh.length, tanpa: penuh.filter(f => !ks.some(x => x.kode === f.kode)).length };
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
  const rencana = nc.filter(x => x.pica.some(p => String(p.Koreksi || '').trim() || String(p.Korektif || '').trim())).length;
  const hd = j => { const ls = (S.d.kehadiran || []).filter(x => x.AuditID === a.ID && x.Jenis === j); return { n: ls.length, ttd: ls.filter(x => x.TTD).length }; };
  return { s, nc, c, rencana, h: { Pembukaan: hd('Pembukaan'), Penutupan: hd('Penutupan') }, hal: nc.reduce((n, x) => n + 1 + Math.max(1, x.pica.length), 0) };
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
    vi: chip('ok', st.s.items.length + ' temuan kesesuaian (KS)') + (st.s.tanpa ? chip('maj', st.s.tanpa + ' butir penuh belum ada catatan') : '') + chip('info', st.s.dinilai + ' butir dinilai'),
    vii: chip('info', st.nc.length + ' ketidaksesuaian') + chip('crit', 'Kritikal ' + st.c.Kritikal) + chip('maj', 'Mayor ' + st.c.Mayor) + chip('min', 'Minor ' + st.c.Minor) + chip('ok', '≈ ' + st.hal + ' halaman'),
    viii: chip('info', st.nc.length + ' baris rekap'),
    iii: chip('info', st.h.Pembukaan.n + ' peserta') + (st.h.Pembukaan.n ? chip(st.h.Pembukaan.ttd === st.h.Pembukaan.n ? 'ok' : 'maj', st.h.Pembukaan.ttd + ' sudah tanda tangan') : ''),
    iv: chip('info', st.h.Penutupan.n + ' peserta') + (st.h.Penutupan.n ? chip(st.h.Penutupan.ttd === st.h.Penutupan.n ? 'ok' : 'maj', st.h.Penutupan.ttd + ' sudah tanda tangan') : ''),
    ii: chip('info', st.nc.length + ' ketidaksesuaian') + chip('ok', st.rencana + ' sudah ada rencana') + (st.nc.length - st.rencana > 0 ? chip('maj', (st.nc.length - st.rencana) + ' belum ada rencana') : '')
  };
  const sk = hitungSkor(a.ID); info.i = chip('ok', 'Pencapaian ' + Number(sk.total).toFixed(1).replace('.', ',') + '%') + chip('info', sk.terisi + ' dari ' + sk.butir + ' butir dinilai');
  h += '<div class="muted sm" style="margin-bottom:10px">Isi lampiran diambil otomatis dari hasil audit di aplikasi dan diunduh sebagai berkas Excel (Lampiran I) atau Word (Lampiran II–IV dan VI–VIII) yang mengikuti format formulir resmi.</div><div class="grid g3" style="grid-template-columns:repeat(auto-fit,minmax(260px,1fr))">';
  LP_DEF.forEach(d => {
    const kosong = (d.id === 'i' ? false : d.id === 'iii' ? !st.h.Pembukaan.n : d.id === 'iv' ? !st.h.Penutupan.n : d.id === 'vi' ? !st.s.items.length : !st.nc.length);
    h += '<div class="card"><div class="sec-t">Lampiran ' + d.no + '</div><div class="b" style="font-size:15px;margin-bottom:4px">' + esc(d.judul) + '</div><div class="muted sm" style="margin-bottom:10px">' + esc(d.ket) + '</div>' +
      '<div class="flex wrap" style="gap:6px;margin-bottom:12px">' + info[d.id] + '</div>' +
      '<button class="btn primary" data-lp="' + d.id + '"><span class="ms">download</span>' + (d.ext === 'xlsx' ? 'Unduh Excel' : 'Unduh Word') + '</button>' + (kosong ? '<div class="muted sm" style="margin-top:8px">' + (d.id === 'iii' || d.id === 'iv' ? 'Belum ada peserta yang dicatat; isi lewat Jadwal & Penugasan.' : 'Belum ada data; dokumen akan berisi keterangan kosong.') + '</div>' : '') + '</div>';
  });
  h += '</div><div class="card" style="margin-top:12px"><div class="flex wrap" style="justify-content:space-between;gap:10px;align-items:center"><div><div class="b">Unduh semua lampiran</div><div class="muted sm">Seluruh lampiran (I–IV dan VI–VIII) dalam satu berkas ZIP.</div></div><button class="btn ghost" id="lpAll"><span class="ms">folder_zip</span>Unduh semua (ZIP)</button></div>' +
    '<div class="muted sm" style="margin-top:10px">Catatan: satu nomor NC (NC-KRT, NC-MYR, NC-MNR) diberikan untuk tiap sub elemen pada setiap kategori, menurut urutan sub elemen, sama seperti pengelompokan di laporan. Temuan yang belum ditetapkan kategorinya dan OFI tidak ikut dimuat.</div></div>';
  el.innerHTML = h;
  $$('button[data-lp]', el).forEach(b => b.onclick = () => lpUnduh(b, [b.dataset.lp]));
  $('#lpAll').onclick = function () { lpUnduh(this, LP_DEF.map(d => d.id), true); };
}
async function lpUnduh(btn, ids, zip) {
  const a = curAudit(); if (!a) return; const old = btn.innerHTML; btn.disabled = true; btn.innerHTML = '<span class="spin" style="width:16px;height:16px;border-width:2px"></span>Menyusun…';
  try {
    if (ids.some(x => x !== 'i') && !window.docx) await loadScript('./js/vendor/docx.iife.js');
    const slug = String(a.Nama).replace(/[^\w]+/g, '_').replace(/^_|_$/g, '').slice(0, 40), tgl = todayIso(), files = [];
    for (const id of ids) { const d = LP_DEF.find(x => x.id === id); files.push({ name: 'Lampiran_' + d.no + '_' + d.slug + '_' + slug + '_' + tgl + '.' + (d.ext || 'docx'), blob: await lpBuat(id, a) }); }
    if (zip) {
      if (!window.JSZip) await loadScript('./js/vendor/jszip.min.js');
      const z = new window.JSZip(); files.forEach(f => z.file(f.name, f.blob)); const zb = await z.generateAsync({ type: 'blob' }), nm = 'Lampiran_Audit_' + slug + '_' + tgl + '.zip';
      lpSimpan(zb, nm); toast('ZIP dibuat: ' + nm, 'ok', 5000);
    } else { lpSimpan(files[0].blob, files[0].name); toast((files[0].name.endsWith('.xlsx') ? 'Excel' : 'Word') + ' dibuat: ' + files[0].name, 'ok', 5000); }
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
  if (id === 'i') return lpBuatXlsx(a);
  const k = lpKit(), blob = d => window.docx.Packer.toBlob(d);
  if (id === 'ii') return blob(lpDocII(k, a)); if (id === 'iii') return blob(lpDocHadir(k, a, 'Pembukaan')); if (id === 'iv') return blob(lpDocHadir(k, a, 'Penutupan')); if (id === 'vi') return blob(lpDocVI(k, a)); if (id === 'vii') return blob(lpDocVII(k, a)); return blob(lpDocVIII(k, a));
}
const lpHead = (k, a, first, W, judul2) => [].concat(k.sem(a), judul2.map((t, i) => k.title(t, i === 0 ? first : true)), [k.gap(160), k.fields([['Nama Perusahaan', lpCo()], ['Tanggal Audit', lpPeriode(a.TglMulai, a.TglSelesai)]], W)]);

/* ---------- Lampiran VI: Formulir Kesesuaian ---------- */
function lpDocVI(k, a) {
  const W = 9360, d = k.d, s = lpSesuai(a), co = lpCo(); const ch = lpHead(k, a, true, W, ['FORMULIR KESESUAIAN AUDIT', 'PENERAPAN SISTEM MANAJEMEN KESELAMATAN PERTAMBANGAN']);
  ch.push(k.gap(160), k.para('Uraian Kesesuaian', { run: { bold: true } }), k.gap(60));
  if (!s.items.length) ch.push(k.para('Belum ada catatan kesesuaian. Tuliskan lewat tombol “Catatan kesesuaian” pada butir yang bernilai penuh di Checklist.', { run: { italics: true, color: '666666' } }));
  s.items.forEach(x => {
    const ket = k.paras(x.cat); if (x.lokasi) ket.push(k.para('Lokasi: ' + x.lokasi, { run: { size: 18 } })); if (x.acuan) ket.push(k.para('Acuan: ' + x.acuan, { run: { size: 18 } })); ket.push(k.para('Nilai audit ' + x.nilai + ' dari nilai maksimum ' + x.k.NilaiMaks + '.', { run: { italics: true, size: 16, color: '666666' } }));
    const kp = { p: { keepNext: true } };
    ch.push(k.tbl([1900, W - 1900], [
      k.row([k.cell([k.para('Nomor', kp)], 1900), k.cell([k.para(x.no, Object.assign({ run: { bold: true } }, kp))], W - 1900)], { cantSplit: true }),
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

/* ---------- Lampiran III dan IV: Daftar hadir pertemuan (dengan kolom tanda tangan) ---------- */
function lpDocHadir(k, a, jenis) {
  const W = 9360, d = k.d, no = jenis === 'Pembukaan' ? 'III' : 'IV', p = (S.d.pertemuan || []).find(x => x.AuditID === a.ID && x.Jenis === jenis) || {}, ls = (S.d.kehadiran || []).filter(x => x.AuditID === a.ID && x.Jenis === jenis);
  const kol = [600, 2650, 2250, 2350, 1510];
  const ch = lpHead(k, a, true, W, ['LAMPIRAN ' + no + ' — DAFTAR HADIR PESERTA PERTEMUAN ' + jenis.toUpperCase() + ' AUDIT', 'PENERAPAN SISTEM MANAJEMEN KESELAMATAN PERTAMBANGAN']);
  ch.push(k.fields([['Tanggal Pertemuan', p.Tanggal ? lpTgl(p.Tanggal) : '-'], ['Tempat', p.Tempat || '-']], W), k.gap(140));
  const th = (t, i) => k.cell([k.para(t, { run: { bold: true }, p: { alignment: d.AlignmentType.CENTER } })], kol[i], { shading: { type: d.ShadingType.CLEAR, fill: 'D9D9D9', color: 'auto' }, verticalAlign: d.VerticalAlign.CENTER });
  const ttd = x => {
    try { const b = atob(String(x.TTD).split(',')[1] || ''), u = new Uint8Array(b.length); for (let i = 0; i < b.length; i++) u[i] = b.charCodeAt(i); return [new d.Paragraph({ alignment: d.AlignmentType.CENTER, spacing: { before: 40, after: 40 }, children: [new d.ImageRun({ type: 'png', data: u, transformation: { width: 108, height: 36 } })] })]; }
    catch (e) { return [k.para('')]; }
  };
  const rows = [k.row(['No', 'Nama', 'Jabatan', 'Perusahaan', 'Tanda Tangan'].map(th), { tableHeader: true, cantSplit: true })];
  ls.forEach((x, i) => rows.push(k.row([
    k.cell([k.para(String(i + 1), { p: { alignment: d.AlignmentType.CENTER } })], kol[0], { verticalAlign: d.VerticalAlign.CENTER }),
    k.cell([k.para(x.Nama || '')], kol[1], { verticalAlign: d.VerticalAlign.CENTER }),
    k.cell([k.para(x.Jabatan || '')], kol[2], { verticalAlign: d.VerticalAlign.CENTER }),
    k.cell([k.para(x.Perusahaan || '')], kol[3], { verticalAlign: d.VerticalAlign.CENTER }),
    k.cell(x.TTD ? ttd(x) : [k.para('', { p: { spacing: { before: 220, after: 220 } } })], kol[4], { verticalAlign: d.VerticalAlign.CENTER })], { cantSplit: true })));
  if (!ls.length) rows.push(k.row([k.cell([k.para('Belum ada peserta yang dicatat.', { run: { italics: true, color: '666666' } })], W, { columnSpan: 5 })]));
  ch.push(k.tbl(kol, rows));
  if (p.Catatan) ch.push(k.gap(160), k.para('Catatan: ' + p.Catatan, { run: { italics: true, size: 18 } }));
  return k.dok(ch, { judul: 'Lampiran ' + no + ' — Daftar Hadir Pertemuan ' + jenis, footer: 'Lampiran ' + no, land: false });
}

/* ---------- Lampiran II: Formulir Rencana Tindak Lanjut Ketidaksesuaian Audit (landscape) ---------- */
function lpDocII(k, a) {
  const W = 12960, d = k.d, nc = lpNC(a), kol = [800, 3700, 2650, 2800, 1600, 1410], J = { p: { alignment: d.AlignmentType.JUSTIFIED } };
  const uniq = arr => { const o = {}, r = []; arr.forEach(x => { x = String(x || '').trim(); if (x && !o[lc(x)]) { o[lc(x)] = 1; r.push(x); } }); return r; };
  const lines = t => String(t || '').split(/\r?\n/).map(z => z.trim()).filter(Boolean);
  const ch = lpHead(k, a, true, W, ['FORMULIR RENCANA TINDAK LANJUT KETIDAKSESUAIAN AUDIT', 'PENERAPAN SISTEM MANAJEMEN KESELAMATAN PERTAMBANGAN']);
  const th = (t, i) => k.cell([k.para(t, { run: { bold: true }, p: { alignment: d.AlignmentType.CENTER } })], kol[i], { verticalAlign: d.VerticalAlign.CENTER });
  const rows = [k.row(['No', 'Deskripsi Ketidaksesuaian', 'Akar Permasalahan', 'Tindakan Koreksi', 'Penanggung Jawab', 'Batas Waktu Perbaikan'].map(th), { tableHeader: true, cantSplit: true })];
  nc.forEach((x, i) => {
    const multi = x.items.length > 1;
    const desk = x.items.map(t => (multi ? '- ' : '') + lpDesc(t)).join('\n');
    const akar = uniq(x.items.map(t => [[t.Why1, t.Why2, t.Why3, t.Why4, t.Why5].filter(Boolean).join(' → '), t.AkarMasalah].filter(Boolean).join('. '))), tind = [];
    x.pica.forEach(p => { lines(p.Koreksi).forEach(z => tind.push(z)); lines(p.Korektif).forEach(z => tind.push(z)); });
    const pic = uniq(x.pica.map(p => p.PIC || lpUser(p.PICEmail))).concat(x.pica.length ? [] : uniq(x.items.map(t => t.PICDitunjuk)));
    const tgls = x.pica.map(p => String(p.Target || '').slice(0, 10)).filter(Boolean).sort(), bw = tgls[0] || x.tenggat;
    rows.push(k.row([
      k.cell([k.para(String(i + 1), { p: { alignment: d.AlignmentType.CENTER } })], kol[0]),
      k.cell(k.paras(desk, J), kol[1]),
      k.cell(k.paras(akar.map(t => (akar.length > 1 ? '- ' : '') + t).join('\n'), J), kol[2]),
      k.cell(tind.length ? k.bullets(tind) : [k.para('')], kol[3]),
      k.cell(k.paras(pic.join('\n')), kol[4]),
      k.cell([k.para(bw ? lpTgl(bw) : '')], kol[5])]));
  });
  if (!nc.length) rows.push(k.row([k.cell([k.para('Belum ada ketidaksesuaian yang ditetapkan kategorinya pada audit ini.', { run: { italics: true, color: '666666' } })], W, { columnSpan: 6 })]));
  const ld = String(a.LeadAuditor || '').trim(), auditor = uniq([ld].concat(nc.reduce((r, x) => r.concat(x.items.map(t => lpUser(t.Oleh))), []))).slice(0, 3);
  const auditi = uniq(nc.reduce((r, x) => r.concat(x.pica.map(p => p.PIC || lpUser(p.PICEmail))), [])).slice(0, 3), tg = lpTglS(a.TglPenutupan || a.TglSelesai);
  ch.push(k.gap(160), k.tbl(kol, rows), k.gap(240), k.sign([['Nama Auditor', auditor, auditor.map(() => tg)], ['Nama Auditi', auditi, []]], 9360));
  return k.dok(ch, { judul: 'Lampiran II — Formulir Rencana Tindak Lanjut Ketidaksesuaian Audit', footer: 'Lampiran II', land: true });
}

/* ------------------------------ Lampiran I: Excel (templat resmi diisi di browser) ------------------------------ */
const LP_XNS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const lpSerial = iso => { const m = String(iso || '').match(/^(\d{4})-(\d{2})-(\d{2})/); return m ? Math.round((Date.UTC(+m[1], +m[2] - 1, +m[3]) - Date.UTC(1899, 11, 30)) / 86400000) : null; };
async function lpBuatXlsx(a) {
  if (!window.JSZip) await loadScript('./js/vendor/jszip.min.js');
  const resp = await fetch('./tpl/Lampiran_I_Formulir_Kriteria_SMKP.xlsx'); if (!resp.ok) throw new Error('Templat Lampiran I tidak ditemukan di server.');
  const z = await window.JSZip.loadAsync(await resp.arrayBuffer()), dp = new DOMParser(), xs = new XMLSerializer();
  const load = async p => dp.parseFromString(await z.file(p).async('string'), 'application/xml');
  const save = (p, doc) => z.file(p, '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' + xs.serializeToString(doc.documentElement));
  const el = (doc, n) => doc.createElementNS(LP_XNS, n);
  const clear = c => { while (c.firstChild) c.removeChild(c.firstChild); c.removeAttribute('t'); };
  const putNum = (doc, c, v) => { clear(c); const e = el(doc, 'v'); e.textContent = String(v); c.appendChild(e); };
  const putStr = (doc, c, v) => { clear(c); c.setAttribute('t', 'inlineStr'); const is = el(doc, 'is'), t = el(doc, 't'); t.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve'); t.textContent = String(v); is.appendChild(t); c.appendChild(is); };
  const stripCache = doc => Array.from(doc.getElementsByTagName('c')).forEach(c => { if (c.getElementsByTagName('f').length) { Array.from(c.getElementsByTagName('v')).forEach(v => c.removeChild(v)); c.removeAttribute('t'); } });
  const index = doc => { const m = {}; Array.from(doc.getElementsByTagName('c')).forEach(c => { m[c.getAttribute('r')] = c; }); return m; };

  /* gaya baru untuk baris identitas audit (huruf miring abu-abu) */
  const st = await load('xl/styles.xml'), fonts = st.getElementsByTagName('fonts')[0], xfs = st.getElementsByTagName('cellXfs')[0];
  const f = el(st, 'font'); ['i', 'sz', 'color', 'name', 'family'].forEach(n => { const e = el(st, n); if (n === 'sz') e.setAttribute('val', '10'); if (n === 'color') e.setAttribute('rgb', 'FF404040'); if (n === 'name') e.setAttribute('val', 'Arial'); if (n === 'family') e.setAttribute('val', '2'); f.appendChild(e); });
  fonts.appendChild(f); fonts.setAttribute('count', fonts.getElementsByTagName('font').length);
  const xf = el(st, 'xf'); xf.setAttribute('numFmtId', '0'); xf.setAttribute('fontId', String(fonts.getElementsByTagName('font').length - 1)); xf.setAttribute('fillId', '0'); xf.setAttribute('borderId', '0'); xf.setAttribute('xfId', '0'); xf.setAttribute('applyFont', '1'); xf.setAttribute('applyAlignment', '1');
  const al = el(st, 'alignment'); al.setAttribute('horizontal', 'left'); al.setAttribute('vertical', 'center'); xf.appendChild(al); xfs.appendChild(xf);
  const sMeta = xfs.getElementsByTagName('xf').length - 1; xfs.setAttribute('count', sMeta + 1); save('xl/styles.xml', st);

  /* ---- CHECKLIST: nilai audit per butir (K = sub elemen, L = sub sub elemen) ---- */
  const d1 = await load('xl/worksheets/sheet1.xml'), c1 = index(d1), nm = nmap(a.ID);
  Object.keys(LP_XL).forEach(kode => {
    const c = c1[LP_XL[kode]]; if (!c) return;
    if (isNA(a.ID, kode)) putStr(d1, c, 'N/A'); else if (nm[kode] !== undefined && nm[kode] !== '') putNum(d1, c, Number(nm[kode])); else clear(c);
  });
  const lead = String(a.LeadAuditor || '').trim(), meta = 'Perusahaan: ' + lpCo() + '   |   Audit: ' + a.Nama + '   |   Periode: ' + lpPeriode(a.TglMulai, a.TglSelesai) + (lead ? '   |   Lead Auditor: ' + lead : '') + (a.Status !== 'Disetujui' ? '   |   DATA SEMENTARA (audit belum disetujui)' : '');
  const sd = d1.getElementsByTagName('sheetData')[0], rows = Array.from(sd.getElementsByTagName('row')), r4 = el(d1, 'row'); r4.setAttribute('r', '4'); r4.setAttribute('ht', '18'); r4.setAttribute('customHeight', '1');
  const mc = el(d1, 'c'); mc.setAttribute('r', 'B4'); mc.setAttribute('s', String(sMeta)); r4.appendChild(mc); putStr(d1, mc, meta);
  const after = rows.find(r => +r.getAttribute('r') > 4); if (after) sd.insertBefore(r4, after); else sd.appendChild(r4);
  stripCache(d1); save('xl/worksheets/sheet1.xml', d1);

  /* ---- GAP ANALYSIS: hanya rumus; cache grafik radar diperbarui agar tampil benar di penampil tanpa kalkulasi ---- */
  const d2 = await load('xl/worksheets/sheet2.xml'); stripCache(d2); save('xl/worksheets/sheet2.xml', d2);
  const sk = hitungSkor(a.ID); let ch = await z.file('xl/charts/chart1.xml').async('string');
  ch = ch.replace(/(<c:f>'GAP ANALYSIS'!\$F\$5:\$F\$11<\/c:f>\s*<c:numCache>)([\s\S]*?)(<\/c:numCache>)/, (m0, p1, mid, p3) => p1 + '<c:formatCode>0.0%</c:formatCode><c:ptCount val="' + sk.per.length + '"/>' + sk.per.map((e, i) => '<c:pt idx="' + i + '"><c:v>' + (e.persen / 100) + '</c:v></c:pt>').join('') + p3);
  z.file('xl/charts/chart1.xml', ch);

  /* ---- PICA: satu baris per nomor ketidaksesuaian (NC), sama dengan Lampiran VII/VIII ---- */
  const d3 = await load('xl/worksheets/sheet3.xml'), nc = lpNC(a), sd3 = d3.getElementsByTagName('sheetData')[0], tmpl = Array.from(sd3.getElementsByTagName('row')).find(r => r.getAttribute('r') === '7');
  const sty = {}; Array.from(tmpl.getElementsByTagName('c')).forEach(c => { sty[c.getAttribute('r').replace(/\d+/, '')] = c.getAttribute('s'); });
  const uniq = arr => { const o = {}, r = []; arr.forEach(x => { x = String(x || '').trim(); if (x && !o[lc(x)]) { o[lc(x)] = 1; r.push(x); } }); return r; };
  if (nc.length) {
    sd3.removeChild(tmpl);
    nc.forEach((x, i) => {
      const r = 7 + i, multi = x.items.length > 1, row = el(d3, 'row'); row.setAttribute('r', String(r));
      const akar = uniq(x.items.map(t => [t.Why1, t.Why2, t.Why3, t.Why4, t.Why5].filter(Boolean).join(' → ') + (t.AkarMasalah ? (t.Why1 ? '. ' : '') + t.AkarMasalah : ''))), tind = [];
      x.pica.forEach(p => { String(p.Koreksi || '').split(/\r?\n/).filter(z => z.trim()).forEach(z => tind.push(z.trim())); String(p.Korektif || '').split(/\r?\n/).filter(z => z.trim()).forEach(z => tind.push(z.trim())); });
      const pic = uniq(x.pica.map(p => p.PIC || lpUser(p.PICEmail)).concat(x.items.map(t => t.PICDitunjuk))), vals = { B: i + 1, C: x.no, D: x.items.map(t => (multi ? '- ' : '') + lpDesc(t)).join('\n'), E: akar.map(t => (akar.length > 1 ? '- ' : '') + t).join('\n'), F: tind.map(t => (tind.length > 1 ? '- ' : '') + t).join('\n'), G: pic.join(', '), H: lpSerial(x.tenggat), I: x.items.every(t => t.Status === 'Closed') ? 'Closed' : 'Open' };
      'BCDEFGHI'.split('').forEach(col => {
        const c = el(d3, 'c'); c.setAttribute('r', col + r); c.setAttribute('s', sty[col]); const v = vals[col];
        if (v === null || v === undefined || v === '') { /* kosong */ } else if (typeof v === 'number') putNum(d3, c, v); else putStr(d3, c, v);
        row.appendChild(c);
      });
      sd3.appendChild(row);
    });
    const last = 6 + nc.length, fix = s => s.replace(/I7:I7/g, 'I7:I' + last);
    Array.from(d3.getElementsByTagName('f')).forEach(f => { f.textContent = fix(f.textContent); });
    Array.from(d3.getElementsByTagName('dataValidation')).forEach(v => v.setAttribute('sqref', fix(v.getAttribute('sqref'))));
    Array.from(d3.getElementsByTagName('autoFilter')).forEach(v => v.setAttribute('ref', 'B6:I' + last));
    Array.from(d3.getElementsByTagName('dimension')).forEach(v => v.setAttribute('ref', 'B2:I' + last));
  }
  stripCache(d3); save('xl/worksheets/sheet3.xml', d3);
  return z.generateAsync({ type: 'blob', mimeType: LP_XLSX, compression: 'DEFLATE' });
}
