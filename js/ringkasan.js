/* =====================================================================
   Ringkasan Audit untuk Auditee — pembuat PPT langsung di browser (PptxGenJS)
   Tanpa server: data diambil dari state aplikasi (S.d) lalu diunduh sebagai .pptx
   ===================================================================== */
'use strict';
const RK = { opt: { minor: true, praktik: true, pica: true }, KM: 2, MIN: 5, PB: 4 };
const RK_ROM = { I: 1, II: 2, III: 3, IV: 4, V: 5, VI: 6, VII: 7, VIII: 8, IX: 9, X: 10 };
const RK_C = { MAR: '8F1D25', DEEP: '5A0F16', INK: '0A0B4A', TINT: 'F8EEF0', LINE: 'E5D9DC', GRAY: '6B7280', TXT: '1F2937', WHITE: 'FFFFFF',
  KAT: { Kritikal: ['7F1D1D', 'FEE2E2'], Mayor: ['C2410C', 'FFEDD5'], Minor: ['854D0E', 'FEF3C7'], OFI: ['1D4ED8', 'DBEAFE'], Praktik: ['166534', 'DCFCE7'] } };
const RK_F = 'Arial';

function rkCmp(a, b) { const pa = String(a).split('.'), pb = String(b).split('.'); for (let i = 0; i < Math.max(pa.length, pb.length); i++) { const x = i === 0 ? (RK_ROM[pa[0]] || 0) : Number(pa[i] || 0), y = i === 0 ? (RK_ROM[pb[0]] || 0) : Number(pb[i] || 0); if (x !== y) return x - y; } return 0; }
function rkCut(s, n) { s = String(s || '').replace(/\s+/g, ' ').trim(); if (s.length <= n) return s; const c = s.slice(0, n - 1), i = c.lastIndexOf(' '); return (i > n * 0.6 ? c.slice(0, i) : c) + '…'; }
function rkCompany() { return (typeof BR !== 'undefined' && BR && BR.nama) || P('NAMA_PERUSAHAAN') || 'PT Sentosa Laju Sejahtera'; }
function rkSubNama(s) { const k = krMap()[s]; return k ? k.Nama : ''; }
function rkPeriode(a, b) {
  const x = String(a || '').match(/^(\d{4})-(\d{2})-(\d{2})/), y = String(b || '').match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (!x && !y) return '-'; if (!x || !y) return fmtD(a || b);
  if (x[1] === y[1] && x[2] === y[2]) return (+x[3]) + ' s/d ' + fmtD(b);
  if (x[1] === y[1]) return (+x[3]) + ' ' + BLN[+x[2] - 1] + ' s/d ' + fmtD(b);
  return fmtD(a) + ' s/d ' + fmtD(b);
}

/* ---------------------------- Data ringkasan ---------------------------- */
function rkGroups(aid, kat) {
  const m = {};
  S.d.temuan.forEach(t => { if (t.AuditID !== aid || t.Kategori !== kat) return; const s = subOf(t.Kode); (m[s] = m[s] || { sub: s, kat: kat, items: [] }).items.push(t); });
  return Object.keys(m).sort(rkCmp).map(k => { m[k].items.sort((x, y) => rkCmp(x.Kode, y.Kode)); return m[k]; });
}
function rkData(a) {
  const sk = hitungSkor(a.ID), sp = persenSub(a.ID), tm = S.d.temuan.filter(t => t.AuditID === a.ID);
  const ofi = tm.filter(t => t.Kategori === 'OFI'), praktik = S.d.praktik.filter(x => x.AuditID === a.ID).concat(typeof ksPraktik === 'function' ? ksPraktik(a.ID) : []);
  const g = { Kritikal: rkGroups(a.ID, 'Kritikal'), Mayor: rkGroups(a.ID, 'Mayor'), Minor: rkGroups(a.ID, 'Minor') };
  const minorRows = tm.filter(t => t.Kategori === 'Minor').length;
  const perhatian = Object.keys(sp).filter(s => sp[s].terisi > 0 && sp[s].mx > 0).sort((x, y) => (sp[x].persen - sp[y].persen) || (sp[y].mx - sp[x].mx) || rkCmp(x, y)).slice(0, 5).map(s => ({ sub: s, persen: sp[s].persen }));
  return { a, sk, sp, tm, ofi, praktik, g, minorRows, perhatian, pica: picaStats(a.ID), na: unitKr().filter(k => isNA(a.ID, k.Kode)).length,
    km: g.Kritikal.concat(g.Mayor), pb: praktik.map(x => ({ t: 'Praktik', x })).concat(ofi.map(x => ({ t: 'OFI', x }))) };
}
/** Rencana slide: dipakai pratinjau dan pembuat PPT agar jumlahnya selalu sama. */
function rkPlan(d, o) {
  const p = [['sampul', 'Sampul', 1], ['tentang', 'Tentang audit', 1], ['hasil', 'Hasil penilaian SMKP', 1], ['skor', 'Skor per elemen & area perhatian', 1], ['rekap', 'Rekap temuan', 1],
    ['km', 'Temuan Kritikal & Mayor', Math.max(1, Math.ceil(d.km.length / RK.KM))]];
  if (o.minor && d.g.Minor.length) p.push(['minor', 'Temuan Minor', Math.ceil(d.g.Minor.length / RK.MIN)]);
  if (o.praktik && d.pb.length) p.push(['pb', 'Praktik baik & OFI', Math.ceil(d.pb.length / RK.PB)]);
  if (o.pica && d.pica.total) p.push(['pica', 'Tindak lanjut (PICA)', 1]);
  p.push(['langkah', 'Langkah berikutnya', 1]);
  return p.map(x => ({ id: x[0], nama: x[1], n: x[2] }));
}

/* ------------------------------ Halaman ------------------------------ */
function rRingkasan() {
  const el = $('#page-ringkasan'), a = curAudit();
  let h = '<div class="ph"><div><div class="crumb">SMKP Minerba · <b>Ringkasan</b></div><h1>Ringkasan Audit untuk Auditee</h1><p>' + (a ? esc(a.Nama) + (P('NAMA_SITE') && String(a.Nama).indexOf(P('NAMA_SITE')) < 0 ? ' · ' + esc(P('NAMA_SITE')) : '') : '') + '</p></div></div>';
  if (!a) { el.innerHTML = h + emptyBox('slideshow', 'Belum ada audit', 'Pilih audit terlebih dahulu.'); return; }
  const d = rkData(a), sem = a.Status !== 'Disetujui';
  if (sem) h += '<div class="banner" style="margin-bottom:12px"><span class="ms">info</span><div><b>Audit belum disetujui</b><span class="sm">Angka pada PPT masih sementara dan akan ditandai “data sementara” pada tiap slide.</span></div></div>';
  const opt = (id, t, s) => '<label class="rk-opt" style="display:flex;gap:10px;align-items:flex-start;padding:8px 0;cursor:pointer"><input type="checkbox" data-rk="' + id + '"' + (RK.opt[id] ? ' checked' : '') + ' style="margin-top:3px;width:16px;height:16px"><span><span class="b" style="display:block">' + t + '</span><span class="muted sm">' + s + '</span></span></label>';
  h += '<div class="grid g2"><div class="card"><div class="sec-t">Isi ringkasan</div><div class="muted sm" style="margin-bottom:6px">Slide inti selalu disertakan: sampul, tentang audit, hasil &amp; skor per elemen, rekap temuan, temuan Kritikal/Mayor, dan langkah berikutnya.</div>' +
    opt('minor', 'Sertakan temuan Minor', d.minorRows + ' temuan Minor') +
    opt('praktik', 'Sertakan praktik baik &amp; OFI', d.praktik.length + ' praktik baik, ' + d.ofi.length + ' OFI') +
    opt('pica', 'Sertakan status tindak lanjut (PICA)', 'Status perbaikan dan tenggat terdekat') +
    '<button class="btn primary" id="rkGo" style="margin-top:12px"><span class="ms">slideshow</span>Buat PPT</button></div>' +
    '<div class="card"><div class="sec-t">Pratinjau isi</div><div id="rkPrev"></div></div></div>';
  el.innerHTML = h; rkPreview();
  $$('input[data-rk]', el).forEach(c => c.onchange = () => { RK.opt[c.dataset.rk] = c.checked; rkPreview(); });
  $('#rkGo').onclick = function () { rkGenerate(this); };
}
function rkPreview() {
  const a = curAudit(); if (!a || !$('#rkPrev')) return;
  const d = rkData(a), pl = rkPlan(d, RK.opt), tot = pl.reduce((s, x) => s + x.n, 0), c = counts(a.ID);
  const chip = (cls, t) => '<span class="chip ' + cls + '">' + t + '</span> ';
  $('#rkPrev').innerHTML = '<div class="flex wrap" style="gap:6px;margin-bottom:10px">' + chip('info', 'Pencapaian ' + f1(d.sk.total) + '%') + chip('crit', 'Kritikal ' + c.Kritikal) + chip('maj', 'Mayor ' + c.Mayor) + chip('min', 'Minor ' + c.Minor) + chip('ok', 'OFI ' + c.OFI) + '</div>' +
    '<ol class="sm" style="margin:0;padding-left:22px;line-height:1.7">' + pl.map(x => '<li>' + esc(x.nama) + (x.n > 1 ? ' <span class="muted">(' + x.n + ' slide)</span>' : '') + '</li>').join('') + '</ol>' +
    '<div class="muted sm" style="margin-top:10px">Perkiraan ' + tot + ' slide.</div>';
}
async function rkGenerate(btn) {
  const a = curAudit(); if (!a) return; const old = btn.innerHTML; btn.disabled = true; btn.innerHTML = '<span class="spin" style="width:16px;height:16px;border-width:2px"></span>Menyusun slide…';
  try {
    if (!window.PptxGenJS) await loadScript('./js/vendor/pptxgen.bundle.js');
    const pres = await rkBuild(a, RK.opt), nm = 'Ringkasan_Audit_' + String(a.Nama).replace(/[^\w]+/g, '_').replace(/^_|_$/g, '').slice(0, 50) + '_' + todayIso() + '.pptx';
    await pres.writeFile({ fileName: nm });
    toast('PPT dibuat: ' + nm, 'ok', 5000);
  } catch (e) { console.error(e); toast('Gagal membuat PPT: ' + e.message, 'err', 7000); }
  btn.disabled = false; btn.innerHTML = old;
}
function rkImgData(src) { return fetch(src).then(r => r.blob()).then(b => new Promise(res => { const fr = new FileReader(); fr.onload = () => { const im = new Image(); im.onload = () => res({ data: fr.result, w: im.naturalWidth, h: im.naturalHeight }); im.onerror = () => res(null); im.src = fr.result; }; fr.onerror = () => res(null); fr.readAsDataURL(b); })).catch(() => null);
}

/* ------------------------------ Pembuat PPT ------------------------------ */
async function rkBuild(a, o) {
  const d = rkData(a), pl = rkPlan(d, o), sem = a.Status !== 'Disetujui', co = rkCompany(), site = P('NAMA_SITE');
  const logo = await rkImgData((typeof BR !== 'undefined' && BR && BR.logo) || './logo-full.png'), C = RK_C, F = RK_F;
  const pres = new window.PptxGenJS(); pres.layout = 'LAYOUT_WIDE';
  pres.title = 'Ringkasan Audit Internal SMKP — ' + a.Nama; pres.author = (S.user && S.user.nama) || co; pres.company = String(co).replace(/&/g, '&amp;').replace(/</g, '&lt;');
  pres.defineSlideMaster({ title: 'ISI', background: { color: C.WHITE }, slideNumber: { x: 12.1, y: 7.02, w: 0.63, h: 0.3, fontFace: F, fontSize: 10, color: C.GRAY, align: 'right' },
    objects: [{ text: { text: co + ' · Ringkasan Audit Internal SMKP ' + (a.Tahun || ''), options: { x: 0.6, y: 7.02, w: 9, h: 0.3, fontFace: F, fontSize: 10, color: C.GRAY, margin: 0 } } }] });
  pres.defineSlideMaster({ title: 'GELAP', background: { color: C.MAR } });
  const txt = (s, t, x, y, w, h, op) => s.addText(t, Object.assign({ x, y, w, h, fontFace: F, fontSize: 14, color: C.TXT, margin: 0, isTextBox: true, valign: 'top' }, op || {}));
  const rect = (s, x, y, w, h, fill, op) => s.addShape(op && op.round ? pres.ShapeType.roundRect : pres.ShapeType.rect, Object.assign({ x, y, w, h, fill: { color: fill }, line: { color: fill, width: 0 } }, op && op.round ? { rectRadius: 0.12 } : {}));
  const tagSem = s => { if (!sem) return; s.addShape(pres.ShapeType.roundRect, { x: 10.55, y: 0.5, w: 2.18, h: 0.4, rectRadius: 0.1, fill: { color: 'FEE2E2' }, line: { color: '991B1B', width: 1 } }); txt(s, 'DATA SEMENTARA', 10.55, 0.5, 2.18, 0.4, { fontSize: 11, bold: true, color: '991B1B', align: 'center', valign: 'middle' }); };
  const slide = (judul, sub) => { const s = pres.addSlide({ masterName: 'ISI' }); txt(s, judul, 0.6, 0.42, 9.8, 0.62, { fontSize: 28, bold: true, color: C.DEEP, valign: 'middle' }); if (sub) txt(s, sub, 0.6, 1.06, 9.8, 0.32, { fontSize: 13, color: C.GRAY }); tagSem(s); return s; };
  const chipK = (s, kat, x, y, w) => { const c = C.KAT[kat]; s.addShape(pres.ShapeType.roundRect, { x, y, w: w || 1.25, h: 0.34, rectRadius: 0.08, fill: { color: c[1] }, line: { color: c[1], width: 0 } }); txt(s, kat, x, y, w || 1.25, 0.34, { fontSize: 12, bold: true, color: c[0], align: 'center', valign: 'middle' }); };
  const chartTxt = { catAxisLabelFontFace: F, valAxisLabelFontFace: F, catAxisLabelColor: C.TXT, valAxisLabelColor: C.GRAY, dataLabelFontFace: F, legendFontFace: F };
  const nPeriode = rkPeriode(a.TglMulai, a.TglSelesai);

  /* 1. Sampul */
  { const s = pres.addSlide({ masterName: 'GELAP' });
    rect(s, 0.6, 0.55, 3.3, 1.3, C.WHITE, { round: true });
    if (logo) { const hh = 0.95, ww = Math.min(hh * logo.w / logo.h, 2.9); s.addImage({ data: logo.data, x: 0.6 + (3.3 - ww) / 2, y: 0.55 + (1.3 - hh) / 2, w: ww, h: hh }); }
    txt(s, 'Ringkasan Hasil Audit Internal SMKP', 0.6, 2.55, 11.5, 1.3, { fontSize: 44, bold: true, color: C.WHITE, valign: 'middle' });
    txt(s, a.Nama, 0.6, 3.95, 11.5, 0.6, { fontSize: 24, color: 'F9DDE1' });
    txt(s, 'Untuk Auditee' + (site ? ' · ' + site : '') + ' · ' + co, 0.6, 4.65, 11.5, 0.4, { fontSize: 16, color: 'F9DDE1' });
    txt(s, 'Periode audit ' + nPeriode, 0.6, 5.1, 11.5, 0.4, { fontSize: 16, color: 'F9DDE1' });
    if (sem) { s.addShape(pres.ShapeType.roundRect, { x: 0.6, y: 6.2, w: 5.6, h: 0.5, rectRadius: 0.1, fill: { color: 'FEF3C7' }, line: { color: 'FEF3C7', width: 0 } }); txt(s, 'DATA SEMENTARA — audit belum disetujui', 0.6, 6.2, 5.6, 0.5, { fontSize: 14, bold: true, color: '7C2D12', align: 'center', valign: 'middle' }); }
    else txt(s, 'Mengacu pada Kepdirjen Minerba No. 185.K/37.04/DJB/2019', 0.6, 6.3, 9, 0.35, { fontSize: 13, color: 'F2C4CB' });
  }
  /* 2. Tentang audit */
  { const s = slide('Tentang audit', 'Dasar, lingkup, dan pelaksanaan audit');
    rect(s, 0.6, 1.65, 7.6, 5.0, C.TINT, { round: true });
    const kv = [['PERUSAHAAN', co], ['SITE / KLIEN', site || '-'], ['JENIS & TAHUN', (a.Jenis || 'Internal') + ' · ' + (a.Tahun || '-')], ['PERIODE AUDIT', nPeriode],
      ['PEMBUKAAN', fmtD(a.TglPembukaan)], ['PENUTUPAN', fmtD(a.TglPenutupan)]];
    kv.forEach((r, i) => { const cx = 0.95 + (i % 2) * 3.7, cy = 1.95 + Math.floor(i / 2) * 1.02; txt(s, r[0], cx, cy, 3.4, 0.28, { fontSize: 11, bold: true, color: C.GRAY }); txt(s, rkCut(r[1], 40), cx, cy + 0.3, 3.4, 0.5, { fontSize: 16, bold: true, color: C.TXT }); });
    txt(s, 'LINGKUP LOKASI', 0.95, 5.05, 6.9, 0.28, { fontSize: 11, bold: true, color: C.GRAY });
    txt(s, rkCut(a.LingkupLokasi || '-', 150) + (Number(a.JumlahLokasi) ? ' (' + a.JumlahLokasi + ' lokasi)' : ''), 0.95, 5.35, 6.9, 1.0, { fontSize: 14, color: C.TXT });
    rect(s, 8.5, 1.65, 4.23, 5.0, C.WHITE, { round: true }); s.addShape(pres.ShapeType.roundRect, { x: 8.5, y: 1.65, w: 4.23, h: 5.0, rectRadius: 0.12, fill: { type: 'none' }, line: { color: C.LINE, width: 1.25 } });
    txt(s, 'Tim auditor', 8.85, 1.9, 3.6, 0.4, { fontSize: 18, bold: true, color: C.DEEP });
    const seen = {}, tim = []; S.d.penugasan.filter(x => x.AuditID === a.ID && (x.Peran === 'Lead Auditor' || x.Peran === 'Auditor')).sort((x, y) => (x.Peran === 'Lead Auditor' ? 0 : 1) - (y.Peran === 'Lead Auditor' ? 0 : 1)).forEach(x => { const k = lc(x.Email || x.Nama); if (!seen[k]) { seen[k] = 1; tim.push({ n: x.Nama || x.Email, p: x.Peran }); } });
    if (!tim.length && a.LeadAuditor) tim.push({ n: a.LeadAuditor, p: 'Lead Auditor' });
    tim.slice(0, 6).forEach((x, i) => { const y = 2.5 + i * 0.62; s.addShape(pres.ShapeType.ellipse, { x: 8.85, y: y + 0.04, w: 0.4, h: 0.4, fill: { color: C.MAR }, line: { color: C.MAR, width: 0 } }); txt(s, String(i + 1), 8.85, y + 0.04, 0.4, 0.4, { fontSize: 13, bold: true, color: C.WHITE, align: 'center', valign: 'middle' }); txt(s, rkCut(x.n, 26), 9.4, y, 3.1, 0.28, { fontSize: 14, bold: true }); txt(s, x.p, 9.4, y + 0.27, 3.1, 0.22, { fontSize: 11, color: C.GRAY }); });
    if (!tim.length) txt(s, 'Belum ada tim yang ditugaskan.', 8.85, 2.5, 3.6, 0.4, { fontSize: 13, color: C.GRAY });
    if (tim.length > 6) txt(s, '+' + (tim.length - 6) + ' auditor lainnya', 8.85, 6.2, 3.6, 0.3, { fontSize: 11, color: C.GRAY });
  }
  /* 3. Hasil penilaian */
  { const s = slide('Pencapaian penerapan SMKP: ' + f1(d.sk.total) + '%', 'Σ (persentase elemen × bobot elemen), mengacu Kepdirjen 185.K/37.04/DJB/2019');
    rect(s, 0.6, 1.65, 4.9, 5.0, C.TINT, { round: true });
    txt(s, f1(d.sk.total) + '%', 0.85, 2.2, 4.4, 1.5, { fontSize: 72, bold: true, color: C.MAR, align: 'center', valign: 'middle' });
    txt(s, 'Tingkat pencapaian penerapan SMKP Minerba', 0.95, 3.8, 4.2, 0.7, { fontSize: 16, color: C.TXT, align: 'center' });
    txt(s, d.sk.terisi + ' dari ' + d.sk.butir + ' butir kriteria dinilai' + (d.na ? '\n' + d.na + ' butir ditetapkan N/A' : ''), 0.95, 4.85, 4.2, 0.9, { fontSize: 14, color: C.GRAY, align: 'center' });
    const labels = d.sk.per.map(p => p.kode + '. ' + rkCut(p.nama, 17)), vals = d.sk.per.map(p => Math.round(p.persen * 10) / 10);
    s.addChart(pres.charts.RADAR, [{ name: 'Pencapaian (%)', labels, values: vals }], Object.assign({ x: 5.8, y: 1.55, w: 6.95, h: 5.2, radarStyle: 'marker', chartColors: [C.MAR], showLegend: false, catAxisLabelFontSize: 10, valAxisLabelFontSize: 9, valAxisMaxVal: 100, valAxisMinVal: 0, valAxisMajorUnit: 25, lineSize: 2, lineDataSymbolSize: 7 }, chartTxt));
  }
  /* 4. Skor per elemen & area perhatian */
  { const s = slide('Skor per elemen & area perhatian', 'Persentase pematuhan tiap elemen dan sub-elemen dengan skor terendah');
    const labels = d.sk.per.map(p => p.kode + '. ' + rkCut(p.nama, 30)), vals = d.sk.per.map(p => Math.round(p.persen * 10) / 10);
    s.addChart(pres.charts.BAR, [{ name: 'Pematuhan (%)', labels, values: vals }], Object.assign({ x: 0.5, y: 1.55, w: 7.4, h: 5.25, barDir: 'bar', barGapWidthPct: 45, chartColors: [C.MAR], showLegend: false, showValue: true, dataLabelFormatCode: '0.0"%"', dataLabelFontSize: 12, dataLabelColor: C.TXT, dataLabelPosition: 'outEnd', catAxisLabelFontSize: 12, catAxisOrientation: 'maxMin', valAxisMaxVal: 100, valAxisMinVal: 0, valAxisLabelFontSize: 11, valAxisMajorUnit: 25, valGridLine: { color: C.LINE, size: 0.75 }, catGridLine: { style: 'none' } }, chartTxt));
    rect(s, 8.2, 1.65, 4.53, 5.0, C.TINT, { round: true });
    txt(s, 'Area perhatian', 8.5, 1.85, 3.9, 0.4, { fontSize: 18, bold: true, color: C.DEEP });
    const amb = Number(P('AMBANG_MAYOR_SKOR') || 50);
    d.perhatian.forEach((x, i) => { const y = 2.35 + i * 0.72, low = x.persen < amb; txt(s, 'Sub-elemen ' + x.sub, 8.5, y, 2.7, 0.28, { fontSize: 14, bold: true }); txt(s, f1(x.persen) + '%', 11.3, y, 1.15, 0.28, { fontSize: 14, bold: true, color: low ? '991B1B' : C.TXT, align: 'right' }); txt(s, rkCut(rkSubNama(x.sub), 44), 8.5, y + 0.3, 3.95, 0.3, { fontSize: 11, color: C.GRAY }); });
    if (!d.perhatian.length) txt(s, 'Belum ada nilai yang terisi.', 8.5, 2.4, 3.9, 0.4, { fontSize: 13, color: C.GRAY });
    txt(s, 'Skor sub-elemen di bawah ' + amb + '% ditandai merah dan berpotensi menjadi temuan Mayor.', 8.5, 6.08, 3.95, 0.45, { fontSize: 11, color: C.GRAY });
  }
  /* 5. Rekap temuan */
  { const c = counts(a.ID), s = slide('Rekap temuan: ' + (c.Kritikal + c.Mayor + c.Minor) + ' ketidaksesuaian', 'Kritikal, Mayor, dan Minor dihitung per sub-elemen; OFI per catatan');
    const hasAny = c.Kritikal + c.Mayor + c.Minor + c.OFI > 0;
    if (hasAny) s.addChart(pres.charts.DOUGHNUT, [{ name: 'Temuan', labels: ['Kritikal', 'Mayor', 'Minor', 'OFI'], values: [c.Kritikal, c.Mayor, c.Minor, c.OFI] }], Object.assign({ x: 0.5, y: 1.6, w: 5.3, h: 5.2, holeSize: 55, chartColors: ['B91C1C', 'EA580C', 'EAB308', '2563EB'], showLegend: true, legendPos: 'b', legendFontSize: 13, showPercent: false, showValue: true, dataLabelColor: C.WHITE, dataLabelFontSize: 14, showTitle: false }, chartTxt));
    else txt(s, 'Belum ada temuan yang dikategorikan.', 0.6, 3.5, 5, 0.5, { fontSize: 16, color: C.GRAY });
    const hd = t => ({ text: t, options: { bold: true, color: C.WHITE, fill: { color: C.MAR }, align: 'center', valign: 'middle', fontFace: F, fontSize: 13 } });
    const rows = [[Object.assign(hd('Elemen'), { options: { bold: true, color: C.WHITE, fill: { color: C.MAR }, align: 'left', valign: 'middle', fontFace: F, fontSize: 13 } }), hd('Kritikal'), hd('Mayor'), hd('Minor'), hd('OFI')]], tot = [0, 0, 0, 0];
    S.d.elemen.forEach(e => { const n = k => d.g[k].filter(x => rootOf(x.sub) === e.Kode).length, v = [n('Kritikal'), n('Mayor'), n('Minor'), d.ofi.filter(t => rootOf(t.Kode) === e.Kode).length]; v.forEach((z, i) => tot[i] += z);
      rows.push([{ text: e.Kode + '. ' + rkCut(e.Nama, 30), options: { align: 'left', fontFace: F, fontSize: 12, valign: 'middle' } }].concat(v.map(z => ({ text: z ? String(z) : '–', options: { align: 'center', fontFace: F, fontSize: 13, bold: !!z, color: z ? C.TXT : 'A3A3A3', valign: 'middle' } })))); });
    rows.push([{ text: 'Total', options: { bold: true, fontFace: F, fontSize: 13, fill: { color: C.TINT }, valign: 'middle' } }].concat(tot.map(z => ({ text: String(z), options: { bold: true, align: 'center', fontFace: F, fontSize: 13, fill: { color: C.TINT }, valign: 'middle' } }))));
    s.addTable(rows, { x: 6.1, y: 1.65, w: 6.63, colW: [3.03, 0.9, 0.9, 0.9, 0.9], rowH: 0.57, border: { type: 'solid', pt: 0.75, color: C.LINE }, color: C.TXT, fontFace: F });
  }
  /* 6. Kritikal & Mayor */
  { const n = Math.max(1, Math.ceil(d.km.length / RK.KM));
    if (!d.km.length) { const s = slide('Temuan Kritikal & Mayor', 'Tidak ada temuan pada kategori ini'); rect(s, 0.6, 1.65, 12.13, 3.0, C.TINT, { round: true }); txt(s, 'Tidak ada temuan Kritikal maupun Mayor pada audit ini.', 0.6, 1.65, 12.13, 3.0, { fontSize: 20, bold: true, color: '166534', align: 'center', valign: 'middle' }); }
    for (let i = 0; i < d.km.length; i += RK.KM) {
      const s = slide('Temuan Kritikal & Mayor', 'Bagian ' + (i / RK.KM + 1) + ' dari ' + n + ' · dikelompokkan per sub-elemen');
      d.km.slice(i, i + RK.KM).forEach((g, j) => { const y = 1.6 + j * 2.7; rect(s, 0.6, y, 12.13, 2.5, C.TINT, { round: true }); chipK(s, g.kat, 0.85, y + 0.2); txt(s, 'HP ' + g.sub, 2.25, y + 0.17, 1.8, 0.4, { fontSize: 18, bold: true, color: C.DEEP, valign: 'middle' }); txt(s, rkCut(rkSubNama(g.sub), 78), 4.0, y + 0.17, 8.5, 0.4, { fontSize: 14, color: C.GRAY, valign: 'middle' });
        const items = g.items.slice(0, 3).map((t, k) => ({ text: rkCut(t.Uraian, 175) + (t.Lokasi ? ' (' + rkCut(nLok(t.Lokasi), 28) + ')' : ''), options: { bullet: true, breakLine: k < Math.min(3, g.items.length) - 1 || g.items.length > 3, fontFace: F, fontSize: 14, color: C.TXT, paraSpaceAfter: 4 } }));
        if (g.items.length > 3) items.push({ text: '+' + (g.items.length - 3) + ' temuan lain pada sub-elemen ini', options: { fontFace: F, fontSize: 12, color: C.GRAY, italic: true } });
        s.addText(items, { x: 0.85, y: y + 0.72, w: 11.6, h: 1.65, margin: 0, valign: 'top', isTextBox: true }); });
    }
  }
  /* 7. Minor */
  if (pl.some(x => x.id === 'minor')) { const mg = d.g.Minor, n = Math.ceil(mg.length / RK.MIN);
    for (let i = 0; i < mg.length; i += RK.MIN) {
      const s = slide('Temuan Minor', 'Bagian ' + (i / RK.MIN + 1) + ' dari ' + n + ' · ' + mg.length + ' sub-elemen');
      const hd = (t, al) => ({ text: t, options: { bold: true, color: C.WHITE, fill: { color: C.MAR }, align: al || 'left', valign: 'middle', fontFace: F, fontSize: 13 } });
      const rows = [[hd('Nomor'), hd('Sub-elemen'), hd('Uraian temuan'), hd('Lokasi / dept.')]];
      mg.slice(i, i + RK.MIN).forEach(g => { const t0 = g.items[0], cell = (t, op) => ({ text: t, options: Object.assign({ fontFace: F, fontSize: 12, valign: 'middle', color: C.TXT }, op || {}) });
        rows.push([cell('HP ' + g.sub, { bold: true, color: C.DEEP }), cell(rkCut(rkSubNama(g.sub), 50)), cell(rkCut(t0.Uraian, 150) + (g.items.length > 1 ? '  (+' + (g.items.length - 1) + ' temuan lain)' : '')), cell(rkCut(nLok(t0.Lokasi) || t0.Departemen || '-', 28))]); });
      s.addTable(rows, { x: 0.6, y: 1.65, w: 12.13, colW: [1.3, 3.3, 5.8, 1.73], rowH: [0.5].concat(mg.slice(i, i + RK.MIN).map(() => 0.9)), border: { type: 'solid', pt: 0.75, color: C.LINE }, fontFace: F });
    }
  }
  /* 8. Praktik baik & OFI */
  if (pl.some(x => x.id === 'pb')) { const n = Math.ceil(d.pb.length / RK.PB);
    for (let i = 0; i < d.pb.length; i += RK.PB) {
      const s = slide('Praktik baik & peluang perbaikan (OFI)', 'Bagian ' + (i / RK.PB + 1) + ' dari ' + n + ' · ' + d.praktik.length + ' praktik baik, ' + d.ofi.length + ' OFI');
      d.pb.slice(i, i + RK.PB).forEach((it, j) => { const x = 0.6 + (j % 2) * 6.16, y = 1.6 + Math.floor(j / 2) * 2.7, kat = it.t === 'Praktik' ? 'Praktik' : 'OFI', cc = C.KAT[kat], kd = it.x.Kode || '';
        rect(s, x, y, 5.97, 2.5, C.TINT, { round: true }); s.addShape(pres.ShapeType.roundRect, { x: x + 0.25, y: y + 0.2, w: 1.7, h: 0.34, rectRadius: 0.08, fill: { color: cc[1] }, line: { color: cc[1], width: 0 } }); txt(s, it.t === 'Praktik' ? 'Praktik baik' : 'OFI', x + 0.25, y + 0.2, 1.7, 0.34, { fontSize: 12, bold: true, color: cc[0], align: 'center', valign: 'middle' });
        txt(s, (it.x.ks ? it.x.ks + ' · ' : '') + (kd ? 'Sub-elemen ' + subOf(kd) : ''), x + 2.1, y + 0.2, 3.6, 0.34, { fontSize: 13, bold: true, color: C.DEEP, valign: 'middle' });
        txt(s, rkCut(it.x.Uraian, 230), x + 0.25, y + 0.7, 5.5, 1.35, { fontSize: 14, color: C.TXT });
        const lk = it.x.Lokasi ? 'Lokasi: ' + rkCut(nLok(it.x.Lokasi), 40) : (rkSubNama(subOf(kd)) ? rkCut(rkSubNama(subOf(kd)), 60) : ''); if (lk) txt(s, lk, x + 0.25, y + 2.1, 5.5, 0.28, { fontSize: 11, color: C.GRAY }); });
    }
  }
  /* 9. PICA */
  if (pl.some(x => x.id === 'pica')) { const p = d.pica, s = slide('Status tindak lanjut (PICA)', p.closed + ' dari ' + p.total + ' temuan sudah ditutup');
    const tiles = [['Closed', p.closed, '166534', 'DCFCE7'], ['Menunggu verifikasi', p.review, '1D4ED8', 'DBEAFE'], ['Sedang dilaksanakan', p.pelaksanaan, '854D0E', 'FEF3C7'], ['Belum ada rencana', p.rencana, '7F1D1D', 'FEE2E2']];
    tiles.forEach((t, i) => { const x = 0.6 + (i % 2) * 3.05, y = 1.65 + Math.floor(i / 2) * 1.85; rect(s, x, y, 2.85, 1.65, t[3], { round: true }); txt(s, String(t[1]), x + 0.2, y + 0.15, 2.45, 0.95, { fontSize: 48, bold: true, color: t[2], valign: 'middle' }); txt(s, t[0], x + 0.2, y + 1.12, 2.45, 0.4, { fontSize: 13, bold: true, color: t[2] }); });
    const wTot = 5.9, wC = p.total ? wTot * p.closed / p.total : 0; rect(s, 0.6, 5.5, wTot, 0.32, C.LINE, { round: true }); if (wC > 0.2) rect(s, 0.6, 5.5, wC, 0.32, '166534', { round: true });
    txt(s, Math.round(p.total ? p.closed / p.total * 100 : 0) + '% temuan sudah ditutup · ' + p.overdue + ' melewati tenggat', 0.6, 5.95, 5.9, 0.4, { fontSize: 13, color: p.overdue ? '991B1B' : C.GRAY, bold: !!p.overdue });
    rect(s, 6.85, 1.65, 5.88, 5.0, C.WHITE, { round: true }); s.addShape(pres.ShapeType.roundRect, { x: 6.85, y: 1.65, w: 5.88, h: 5.0, rectRadius: 0.12, fill: { type: 'none' }, line: { color: C.LINE, width: 1.25 } });
    txt(s, 'Tenggat terdekat', 7.15, 1.85, 5.3, 0.4, { fontSize: 18, bold: true, color: C.DEEP });
    const near = S.d.temuan.filter(t => t.AuditID === a.ID && t.Kategori && t.Kategori !== 'OFI' && t.Status !== 'Closed' && t.Tenggat).sort((x, y) => String(x.Tenggat).localeCompare(String(y.Tenggat))).slice(0, 5);
    near.forEach((t, i) => { const y = 2.45 + i * 0.82, dd = daysTo(t.Tenggat), rel = dd < 0 ? 'terlambat ' + (-dd) + ' hari' : dd === 0 ? 'hari ini' : dd + ' hari lagi', bad = dd < 0;
      txt(s, 'HP ' + subOf(t.Kode) + ' · ' + t.Kategori, 7.15, y, 3.2, 0.3, { fontSize: 14, bold: true }); txt(s, rkCut(t.Departemen || '-', 34), 7.15, y + 0.3, 3.2, 0.3, { fontSize: 11, color: C.GRAY });
      txt(s, fmtD(t.Tenggat), 10.2, y, 2.3, 0.3, { fontSize: 14, bold: true, align: 'right' }); txt(s, rel, 10.2, y + 0.3, 2.3, 0.3, { fontSize: 12, bold: bad, color: bad ? '991B1B' : C.GRAY, align: 'right' }); });
    if (!near.length) txt(s, 'Belum ada tenggat perbaikan yang ditetapkan.', 7.15, 2.45, 5.3, 0.4, { fontSize: 13, color: C.GRAY });
  }
  /* 10. Langkah berikutnya */
  { const s = pres.addSlide({ masterName: 'GELAP' }); txt(s, 'Langkah berikutnya', 0.6, 0.45, 9.5, 0.7, { fontSize: 32, bold: true, color: C.WHITE, valign: 'middle' });
    if (sem) { s.addShape(pres.ShapeType.roundRect, { x: 10.55, y: 0.5, w: 2.18, h: 0.4, rectRadius: 0.1, fill: { color: 'FEE2E2' }, line: { color: '991B1B', width: 1 } }); txt(s, 'DATA SEMENTARA', 10.55, 0.5, 2.18, 0.4, { fontSize: 11, bold: true, color: '991B1B', align: 'center', valign: 'middle' }); }
    const hari = Number(P('TENGGAT_HARI') || 30), p = d.pica, tanpa = S.d.temuan.filter(t => t.AuditID === a.ID && t.Kategori && t.Kategori !== 'OFI' && picaFase(t) === 'rencana').length;
    const steps = [
      ['Susun rencana tindak lanjut', tanpa ? tanpa + ' temuan belum memiliki rencana. Auditee mengisi koreksi, korektif, PIC, dan target.' : 'Semua temuan sudah memiliki rencana tindak lanjut.'],
      ['Laksanakan perbaikan dan unggah bukti', p.overdue ? p.overdue + ' temuan sudah melewati tenggat dan perlu diprioritaskan.' : 'Selesaikan sebelum tenggat yang ditetapkan auditor.'],
      ['Verifikasi oleh auditor', 'Temuan ditutup (Closed) setelah seluruh tindak lanjutnya terverifikasi.'],
      ['Penyampaian laporan resmi', 'Laporan audit disampaikan paling lambat ' + hari + ' hari kalender sejak penutupan audit' + (a.TglPenutupan ? ' (' + fmtD(a.TglPenutupan) + ')' : '') + '.'],
      ['Tinjauan manajemen', 'Hasil audit menjadi masukan bagi tinjauan manajemen dan peningkatan kinerja SMKP.']];
    steps.forEach((t, i) => { const y = 1.55 + i * 1.02; s.addShape(pres.ShapeType.ellipse, { x: 0.6, y: y + 0.08, w: 0.62, h: 0.62, fill: { color: C.WHITE }, line: { color: C.WHITE, width: 0 } }); txt(s, String(i + 1), 0.6, y + 0.08, 0.62, 0.62, { fontSize: 20, bold: true, color: C.MAR, align: 'center', valign: 'middle' });
      txt(s, t[0], 1.55, y, 11, 0.38, { fontSize: 18, bold: true, color: C.WHITE }); txt(s, t[1], 1.55, y + 0.4, 11, 0.5, { fontSize: 14, color: 'F9DDE1' }); });
  }
  return pres;
}
