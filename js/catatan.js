/* =====================================================================
   Catatan lapangan — draf catatan temuan yang dibagikan ke seluruh tim audit.
   Disimpan lewat antrean simpan (tahan offline). Satu catatan dapat dijadikan temuan (konversi);
   catatan yang sudah dikonversi hilang dari daftar. Ada notulen PDF serta ekspor/impor cadangan.
   ===================================================================== */
'use strict';
const clAktif = aid => (S.d.catatan || []).filter(c => c.AuditID === aid && c.Status !== 'Dikonversi').sort((x, y) => String(y.TS).localeCompare(String(x.TS)));
const clKodeArr = c => String(c.Kode || '').split(';').map(s => s.trim()).filter(Boolean);
const clWaktu = ts => { const m = String(ts || '').match(/^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2})/); return m ? m[3] + '/' + m[2] + '/' + m[1] + ' ' + m[4] + ':' + m[5] : ''; };
const clNama = email => { const u = (S.d.users || []).find(x => lc(x.Email) === lc(email)); return u && u.Nama ? u.Nama : String(email || '').split('@')[0]; };
const clBoleh = c => isR('LEAD') || lc(c.Oleh) === lc(S.user.email);
const clButir = kode => { const k = krMap()[kode]; return k ? kode + ' — ' + k.Nama : kode; };

/** Tombol "Temuan" di bilah atas: pilih catat temuan langsung atau catatan lapangan (draf). */
function ncMenu() {
  const a = curAudit(); if (!a) { toast('Pilih audit dahulu.', 'warn'); return; }
  const n = clAktif(a.ID).length, ov = openModal(mHead('Catat dari lapangan', 'add_task') + '<div class="m-body"><div class="grid g2" style="gap:12px">' +
    '<button type="button" class="card click cl-pick" id="mnT"><span class="ms" style="font-size:30px;color:var(--orange)">add_task</span><div><div class="b">Catat temuan</div><div class="muted sm">Ketidaksesuaian lengkap dengan butir, bukti, dan kategori.</div></div></button>' +
    '<button type="button" class="card click cl-pick" id="mnC"><span class="ms" style="font-size:30px;color:var(--blue)">record_voice_over</span><div><div class="b">Catatan lapangan' + (n ? ' <span class="chip info">' + n + ' draf</span>' : '') + '</div><div class="muted sm">Tulis atau dikte cepat dulu, jadikan temuan nanti.</div></div></button></div></div>');
  $('#mnT', ov).onclick = () => { closeModal(); temuanModal(); }; $('#mnC', ov).onclick = () => { closeModal(); catatanModal(); };
}

function catatanModal() {
  const a = curAudit(); if (!a) { toast('Pilih audit dahulu.', 'warn'); return; }
  if (a.Status === 'Disetujui') { toast('Audit sudah disetujui; catatan lapangan terkunci.', 'warn'); return; }
  let sel = [], edit = null;
  const ov = openModal(mHead('Catatan lapangan', 'record_voice_over') + '<div class="m-body">' +
    '<div class="banner info"><span class="ms">smartphone</span><div><b>Dibagikan ke seluruh tim audit ini</b><span class="sm">Catatan tersimpan otomatis dan tampil di akun Lead/Auditor lain. Tanpa sinyal pun tetap tersimpan di HP dan terkirim saat online. Catatan yang sudah dijadikan temuan hilang dari daftar.</span></div></div>' +
    '<div class="grid g2"><div class="field"><label class="label">Lokasi / area</label><input class="input" id="clL" list="dlLokCl" placeholder="Contoh: Gudang Kontainer II" autocomplete="off"><datalist id="dlLokCl">' + lokasiOptions(a.ID).map(l => '<option value="' + esc(l) + '">').join('') + '</datalist></div>' +
    '<div class="field"><label class="label">Sub-sub elemen terkait</label><div style="position:relative"><input class="input" id="clQ" placeholder="Ketik kata: APAR, rak, kimia…" autocomplete="off"><div class="cl-sug" id="clSug" hidden></div></div><div class="muted sm" id="clChips" style="margin-top:6px"></div></div></div>' +
    '<div class="field"><label class="label">Catatan</label><textarea class="textarea" id="clT" rows="5" placeholder="Tulis atau tekan mikrofon lalu bicara…"></textarea></div>' +
    '<div class="flex between wrap" style="gap:10px"><button type="button" class="btn ghost" id="clPdf"><span class="ms">picture_as_pdf</span>Unduh PDF notulen</button><div class="flex" style="gap:8px"><button type="button" class="btn ghost" id="clBatal" hidden>Batal ubah</button><button type="button" class="btn primary" id="clSave"><span class="ms">save</span><span id="clSaveT">Simpan catatan</span></button></div></div>' +
    '<div class="sec-t" style="margin-top:20px">Catatan tersimpan di audit ini</div><div class="flex wrap" style="gap:8px;margin:6px 0 10px"><button type="button" class="btn ghost sm" id="clExp"><span class="ms sm">upload</span>Ekspor cadangan</button><button type="button" class="btn ghost sm" id="clImp"><span class="ms sm">download</span>Impor catatan</button></div><div id="clList"></div></div>', { wide: true });
  const chips = () => { $('#clChips', ov).innerHTML = sel.length ? sel.map(k => '<span class="chip info" style="margin:0 6px 6px 0">' + esc(clButir(k).slice(0, 60)) + ' <button type="button" class="cl-x" data-k="' + esc(k) + '" aria-label="Hapus">×</button></span>').join('') : 'Belum ada sub-sub elemen dipilih (opsional)'; $$('.cl-x', ov).forEach(b => b.onclick = () => { sel = sel.filter(x => x !== b.dataset.k); chips(); }); };
  const sug = () => {
    const q = lc($('#clQ', ov).value), box = $('#clSug', ov); if (!q) { box.hidden = true; return; }
    const hit = S.d.kriteria.filter(k => k.Unit && k.Aktif && sel.indexOf(k.Kode) < 0 && lc(k.Kode + ' ' + k.Nama).indexOf(q) > -1).sort((x, y) => x.Urutan - y.Urutan).slice(0, 8);
    box.innerHTML = hit.length ? hit.map(k => '<button type="button" data-k="' + esc(k.Kode) + '"><b>' + esc(k.Kode) + '</b> ' + esc(k.Nama.slice(0, 80)) + '</button>').join('') : '<div class="muted sm" style="padding:8px">Tidak ada butir yang cocok.</div>'; box.hidden = false;
    $$('button', box).forEach(b => b.onclick = () => { sel.push(b.dataset.k); $('#clQ', ov).value = ''; box.hidden = true; chips(); });
  };
  $('#clQ', ov).oninput = sug; $('#clQ', ov).onfocus = sug;
  const reset = () => { edit = null; sel = []; $('#clL', ov).value = ''; $('#clT', ov).value = ''; $('#clQ', ov).value = ''; $('#clSaveT', ov).textContent = 'Simpan catatan'; $('#clBatal', ov).hidden = true; chips(); };
  const paint = () => {
    const ls = clAktif(a.ID), box = $('#clList', ov);
    box.innerHTML = ls.length ? ls.map(c => '<div class="cl-item" data-id="' + esc(c.ID) + '"><div class="flex wrap" style="gap:6px;align-items:center">' + (c.Lokasi ? '<span class="chip info"><span class="ms sm">location_on</span>' + esc(c.Lokasi) + '</span>' : '') + clKodeArr(c).map(k => '<span class="chip">' + esc(k) + '</span>').join('') + '<span class="muted sm" style="margin-left:auto">' + esc(clNama(c.Oleh)) + ' · ' + esc(clWaktu(c.TS)) + '</span></div><div class="sm" style="margin:6px 0;white-space:pre-wrap">' + esc(c.Catatan) + '</div><div class="flex wrap" style="gap:6px"><button type="button" class="btn sm primary" data-a="jt"><span class="ms sm">add_task</span>Jadikan temuan</button>' + (clBoleh(c) ? '<button type="button" class="btn sm ghost" data-a="ed"><span class="ms sm">edit</span>Ubah</button><button type="button" class="btn sm ghost" data-a="dl"><span class="ms sm">delete</span>Hapus</button>' : '') + '</div></div>').join('') : '<div class="muted sm">Belum ada catatan.</div>';
    $$('.cl-item', box).forEach(it => { const c = (S.d.catatan || []).find(x => x.ID === it.dataset.id);
      $('[data-a=jt]', it).onclick = () => clJadikan(c.ID);
      const ed = $('[data-a=ed]', it); if (ed) ed.onclick = () => { edit = c; sel = clKodeArr(c); $('#clL', ov).value = c.Lokasi || ''; $('#clT', ov).value = c.Catatan || ''; $('#clSaveT', ov).textContent = 'Perbarui catatan'; $('#clBatal', ov).hidden = false; chips(); $('#clT', ov).focus(); };
      const dl = $('[data-a=dl]', it); if (dl) dl.onclick = async () => { const ok = await confirmBox('Hapus catatan ini?', 'Catatan lapangan akan dihapus dari daftar tim.', 'Hapus', 'danger'); if (!ok) return; save('Catatan_Lapangan', { ID: c.ID, AuditID: a.ID }, true); if (edit && edit.ID === c.ID) reset(); paint(); toast('Catatan dihapus.', 'ok'); };
    });
  };
  $('#clBatal', ov).onclick = reset;
  $('#clSave', ov).onclick = () => {
    const t = $('#clT', ov).value.trim(); if (!t) { toast('Isi catatan wajib diisi.', 'err'); return; }
    const rec = { ID: edit ? edit.ID : uid(), AuditID: a.ID, Lokasi: $('#clL', ov).value.trim(), Kode: sel.join(';'), Catatan: t, Status: 'Draft', TemuanID: '', Oleh: edit ? edit.Oleh : S.user.email, TS: nowIso() };
    save('Catatan_Lapangan', rec); toast(edit ? 'Catatan diperbarui.' : 'Catatan disimpan.', 'ok'); reset(); paint();
  };
  $('#clPdf', ov).onclick = () => clPdf(a);
  $('#clExp', ov).onclick = () => clEksp(a);
  $('#clImp', ov).onclick = () => clImp(a, paint);
  chips(); paint();
}

/** Konversi: buka form temuan dengan isian dari catatan; setelah temuan tersimpan, catatan ditandai Dikonversi. */
function clJadikan(id) {
  const c = (S.d.catatan || []).find(x => x.ID === id); if (!c) return; const ks = clKodeArr(c);
  closeModal(); temuanModal({ kode: ks[0], kodeLain: ks.slice(1), lokasi: c.Lokasi, uraian: c.Catatan, catatanId: c.ID });
}
function clKonversi(catatanId, temuanId) {
  const c = (S.d.catatan || []).find(x => x.ID === catatanId); if (!c) return;
  save('Catatan_Lapangan', Object.assign({}, c, { Status: 'Dikonversi', TemuanID: temuanId, TS: nowIso() }));
}
/** Dari form Catat temuan: simpan isiannya sebagai catatan lapangan (draf). */
function clDariTemuan(d) {
  const a = curAudit(); if (!a) return false; const t = String(d.uraian || '').trim(); if (!t) { toast('Isi uraian terlebih dahulu untuk disimpan sebagai catatan.', 'err'); return false; }
  save('Catatan_Lapangan', { ID: uid(), AuditID: a.ID, Lokasi: String(d.lokasi || '').trim(), Kode: d.kode || '', Catatan: t, Status: 'Draft', TemuanID: '', Oleh: S.user.email, TS: nowIso() }); return true;
}

function clUnduh(blob, nama) { const u = URL.createObjectURL(blob), l = document.createElement('a'); l.href = u; l.download = nama; document.body.appendChild(l); l.click(); l.remove(); setTimeout(() => URL.revokeObjectURL(u), 4000); }
const clSlug = a => String(a.Nama || 'audit').replace(/[^\w]+/g, '_').replace(/^_|_$/g, '').slice(0, 40);
function clEksp(a) {
  const ls = (S.d.catatan || []).filter(c => c.AuditID === a.ID); if (!ls.length) { toast('Belum ada catatan untuk dicadangkan.', 'warn'); return; }
  const data = { app: 'E-IASMKP', jenis: 'catatan-lapangan', versi: 1, audit: a.Nama, auditId: a.ID, diekspor: nowIso(), catatan: ls.map(c => ({ Lokasi: c.Lokasi, Kode: c.Kode, Catatan: c.Catatan, Status: c.Status, Oleh: c.Oleh, TS: c.TS })) };
  clUnduh(new Blob([JSON.stringify(data, null, 1)], { type: 'application/json' }), 'Cadangan_Catatan_Lapangan_' + clSlug(a) + '_' + todayIso() + '.json'); toast(ls.length + ' catatan dicadangkan.', 'ok');
}
function clImp(a, done) {
  const inp = document.createElement('input'); inp.type = 'file'; inp.accept = '.json,application/json';
  inp.onchange = () => { const f = inp.files && inp.files[0]; if (!f) return; const rd = new FileReader();
    rd.onload = () => { try {
      const d = JSON.parse(rd.result); if (!d || d.jenis !== 'catatan-lapangan' || !Array.isArray(d.catatan)) throw new Error('Berkas bukan cadangan catatan lapangan.');
      const ada = {}; (S.d.catatan || []).filter(c => c.AuditID === a.ID).forEach(c => { ada[lc(c.Lokasi) + '|' + lc(c.Catatan)] = 1; }); let n = 0, lewat = 0;
      d.catatan.forEach(c => { const t = String(c.Catatan || '').trim(); if (!t || c.Status === 'Dikonversi') { lewat++; return; } const key = lc(c.Lokasi) + '|' + lc(t); if (ada[key]) { lewat++; return; } ada[key] = 1;
        save('Catatan_Lapangan', { ID: uid(), AuditID: a.ID, Lokasi: String(c.Lokasi || '').trim(), Kode: String(c.Kode || ''), Catatan: t, Status: 'Draft', TemuanID: '', Oleh: S.user.email, TS: nowIso() }); n++; });
      toast(n + ' catatan diimpor' + (lewat ? ', ' + lewat + ' dilewati (sudah ada atau sudah jadi temuan).' : '.'), n ? 'ok' : 'warn', 6000); if (done) done();
    } catch (e) { toast('Impor gagal: ' + e.message, 'err', 6000); } };
    rd.readAsText(f); };
  inp.click();
}

/** Notulen PDF seluruh catatan lapangan audit (dibuat di browser dengan pdf-lib). */
async function clPdf(a) {
  const ls = (S.d.catatan || []).filter(c => c.AuditID === a.ID).sort((x, y) => String(x.TS).localeCompare(String(y.TS)));
  if (!ls.length) { toast('Belum ada catatan untuk dibuat notulen.', 'warn'); return; }
  try {
    if (!window.PDFLib) await loadScript('./js/vendor/pdf-lib.min.js');
    const { PDFDocument, StandardFonts, rgb } = window.PDFLib, pdf = await PDFDocument.create();
    const F = await pdf.embedFont(StandardFonts.Helvetica), B = await pdf.embedFont(StandardFonts.HelveticaBold), I = await pdf.embedFont(StandardFonts.HelveticaOblique);
    const PW = 595, PH = 842, M = 50, W = PW - 2 * M, ink = rgb(0.1, 0.1, 0.12), mut = rgb(0.4, 0.4, 0.45), mar = rgb(0.56, 0.11, 0.15);
    const san = s => String(s == null ? '' : s).replace(/[\u2018\u2019]/g, "'").replace(/[\u201C\u201D]/g, '"').replace(/[\u2013\u2014]/g, '-').replace(/\u2192/g, '->').replace(/\u2026/g, '...').replace(/\t/g, ' ').replace(/[^\n\x20-\x7E\u00A0-\u00FF]/g, '?');
    const wrap = (txt, font, size, maxW) => { const out = []; san(txt).split('\n').forEach(par => { let line = ''; par.split(' ').forEach(w => { const t = line ? line + ' ' + w : w; if (font.widthOfTextAtSize(t, size) <= maxW) { line = t; return; } if (line) out.push(line); while (font.widthOfTextAtSize(w, size) > maxW) { let i = w.length; while (i > 1 && font.widthOfTextAtSize(w.slice(0, i), size) > maxW) i--; out.push(w.slice(0, i)); w = w.slice(i); } line = w; }); out.push(line); }); return out; };
    let page, y; const pages = [];
    const baru = () => { page = pdf.addPage([PW, PH]); pages.push(page); y = PH - M; };
    const perlu = h => { if (y - h < M + 24) baru(); };
    const tulis = (txt, font, size, o) => { o = o || {}; wrap(txt, font, size, W - (o.in || 0)).forEach(l => { perlu(size + 4); page.drawText(l, { x: M + (o.in || 0), y: y - size, size, font, color: o.color || ink }); y -= size + 4; }); };
    baru();
    const co = typeof lpCo === 'function' ? lpCo() : 'PT Sentosa Laju Sejahtera';
    const tengah = (t, font, size, warna) => { const w = font.widthOfTextAtSize(san(t), size); page.drawText(san(t), { x: (PW - w) / 2, y: y - size, size, font, color: warna || ink }); y -= size + 6; };
    tengah('NOTULEN CATATAN LAPANGAN', B, 15, mar); tengah(co, B, 11); tengah(a.Nama || '', F, 10);
    const per = typeof lpPeriode === 'function' ? lpPeriode(a.TglMulai, a.TglSelesai) : ''; tengah('Periode audit: ' + per + '   |   Dicetak: ' + clWaktu(nowIso()), F, 9, mut);
    y -= 8; page.drawLine({ start: { x: M, y }, end: { x: PW - M, y }, thickness: 1.2, color: mar }); y -= 14;
    ls.forEach((c, i) => {
      perlu(70);
      tulis((i + 1) + '.  ' + clWaktu(c.TS) + '  -  ' + clNama(c.Oleh) + '   [' + (c.Status === 'Dikonversi' ? 'sudah jadi temuan' : 'draf') + ']', B, 10);
      if (c.Lokasi) tulis('Lokasi: ' + c.Lokasi, F, 10, { in: 14 });
      const ks = clKodeArr(c); if (ks.length) tulis('Sub-sub elemen: ' + ks.map(clButir).join('; '), F, 9.5, { in: 14, color: mut });
      tulis(c.Catatan, F, 10.5, { in: 14 });
      y -= 4; perlu(10); page.drawLine({ start: { x: M, y }, end: { x: PW - M, y }, thickness: .4, color: rgb(.8, .8, .82) }); y -= 10;
    });
    pages.forEach((p, i) => { const t = 'Notulen catatan lapangan  -  Halaman ' + (i + 1) + ' dari ' + pages.length; p.drawText(san(t), { x: M, y: 28, size: 8, font: I, color: mut }); });
    clUnduh(new Blob([await pdf.save()], { type: 'application/pdf' }), 'Notulen_Catatan_Lapangan_' + clSlug(a) + '_' + todayIso() + '.pdf'); toast('Notulen PDF diunduh.', 'ok');
  } catch (e) { console.error(e); toast('Gagal membuat PDF: ' + e.message, 'err', 6000); }
}
