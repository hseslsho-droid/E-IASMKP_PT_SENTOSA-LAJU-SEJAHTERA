/* =====================================================================
   Dikte suara — isi kolom teks dengan berbicara (Bahasa Indonesia)
   Memakai Web Speech API bawaan browser (Chrome, Edge, Safari). Tombol mikrofon muncul di
   dalam kolom teks panjang (textarea dan input teks lebar). Tidak ada data suara yang disimpan aplikasi.
   Perintah tanda baca (ucapkan di akhir kalimat, lalu jeda): titik, koma, titik dua, titik koma,
   tanda tanya, tanda seru, baris baru, paragraf baru, buka kurung, tutup kurung, garis miring, strip.
   ===================================================================== */
(function () {
  'use strict';
  const SR = window.SpeechRecognition || window.webkitSpeechRecognition;
  if (!SR) return;                                    // browser tidak mendukung: tombol tidak ditampilkan
  let aktif = null;                                   // sesi dikte yang sedang berjalan
  const AKHIR = [[/\s*\btitik dua\b\s*$/i, ':'], [/\s*\btitik koma\b\s*$/i, ';'], [/\s*\btanda tanya\b\s*$/i, '?'], [/\s*\btanda seru\b\s*$/i, '!'], [/\s*\btitik\b\s*$/i, '.'], [/\s*\bkoma\b\s*$/i, ',']];
  const TENGAH = [[/\s*\bparagraf baru\b\s*/gi, '\n\n'], [/\s*\bbaris baru\b\s*/gi, '\n'], [/\s*\bbuka kurung\b\s*/gi, ' ('], [/\s*\btutup kurung\b\s*/gi, ') '], [/\s*\bgaris miring\b\s*/gi, '/'], [/\s+\bstrip\b\s+/gi, ' - ']];

  function perintah(t) {
    t = String(t || '').trim(); TENGAH.forEach(r => { t = t.replace(r[0], r[1]); });
    for (const r of AKHIR) { if (r[0].test(t)) { t = t.replace(r[0], r[1]); break; } }
    return t.replace(/^[ \t]+|[ \t]+$/g, '').replace(/([.!?]\s+|\n+)([a-z])/g, (m, a, b) => a + b.toUpperCase());
  }
  /** Gabungkan potongan baru ke teks sebelumnya: spasi dan huruf kapital otomatis. */
  function tambah(konteks, potong) {
    let c = perintah(potong); if (!c) return '';
    const awal = !konteks || /(^|[.!?]\s+|\n\s*)$/.test(konteks) || /[.!?]$/.test(konteks);
    if (awal) c = c.charAt(0).toUpperCase() + c.slice(1);
    const sep = !konteks || /[\s\n(\/-]$/.test(konteks) || /^[.,;:?!)\n\/]/.test(c) ? '' : ' ';
    return sep + c;
  }
  function pantas(f) {
    if (!f || f._dk === 0 || f.disabled || f.readOnly || f.hidden) return false;
    if (f.closest('[data-nodikte],#view-login,#view-verif,.sb-search')) return false;
    if (f.tagName === 'TEXTAREA') return f.offsetWidth >= 120;
    if (f.tagName !== 'INPUT') return false;
    if ((f.getAttribute('type') || 'text').toLowerCase() !== 'text') return false;
    if (/username|password|email/i.test(f.getAttribute('autocomplete') || '')) return false;
    if (/numeric|decimal|tel|email/i.test(f.getAttribute('inputmode') || '')) return false;
    return f.offsetWidth >= 170;
  }
  function pesan(m, t) { if (typeof toast === 'function') toast(m, t || 'warn', 6000); }

  /* ---------------------------- sesi dikte ---------------------------- */
  function henti(alasan) {
    const s = aktif; if (!s) return; aktif = null; s.on = false;
    try { s.rec.onend = null; s.rec.stop(); } catch (e) { /* abaikan */ }
    s.btn.classList.remove('on'); s.btn.setAttribute('aria-pressed', 'false'); s.btn.querySelector('.ms').textContent = 'mic'; s.btn.title = 'Dikte suara (Bahasa Indonesia)';
    const b = document.getElementById('dkBar'); if (b) b.hidden = true;
    if (s.sisip !== undefined) { s.f.value = s.dasar + s.akhir + s.sesudah; const p = (s.dasar + s.akhir).length; try { s.f.setSelectionRange(p, p); } catch (e) { /* abaikan */ } kirim(s.f); }
    if (alasan) pesan(alasan);
  }
  function kirim(f) { f.dispatchEvent(new Event('input', { bubbles: true })); f.dispatchEvent(new Event('change', { bubbles: true })); }
  function mulai(f, btn) {
    if (aktif) { const sama = aktif.f === f; henti(); if (sama) return; }
    const rec = new SR(); rec.lang = 'id-ID'; rec.continuous = true; rec.interimResults = true; rec.maxAlternatives = 1;
    const a = f.selectionStart == null ? f.value.length : f.selectionStart, b = f.selectionEnd == null ? a : f.selectionEnd;
    const s = aktif = { f, btn, rec, on: true, dasar: f.value.slice(0, a), sesudah: f.value.slice(b), akhir: '', sisip: 0 };
    const tampil = interim => {
      const ctx = s.dasar + s.akhir, ip = interim ? tambah(ctx, interim) : '';
      f.value = ctx + ip + s.sesudah; const p = (ctx + ip).length; try { f.setSelectionRange(p, p); } catch (e) { /* abaikan */ }
      if (f.tagName === 'TEXTAREA') f.scrollTop = f.scrollHeight; f.dispatchEvent(new Event('input', { bubbles: true }));
    };
    rec.onresult = ev => {
      let interim = '';
      for (let i = ev.resultIndex; i < ev.results.length; i++) {
        const r = ev.results[i], t = r[0] ? r[0].transcript : '';
        if (r.isFinal) s.akhir += tambah(s.dasar + s.akhir, t); else interim += t;
      }
      tampil(interim);
    };
    rec.onerror = ev => {
      const e = ev.error;
      if (e === 'no-speech' || e === 'aborted') return;
      if (e === 'not-allowed' || e === 'service-not-allowed') henti('Izin mikrofon ditolak. Izinkan mikrofon untuk situs ini pada pengaturan browser, lalu coba lagi.');
      else if (e === 'audio-capture') henti('Mikrofon tidak ditemukan atau sedang dipakai aplikasi lain.');
      else if (e === 'network') henti('Dikte suara membutuhkan koneksi internet.');
      else henti('Dikte berhenti (' + e + ').');
    };
    rec.onend = () => {                               // Chrome menghentikan sesi saat hening: lanjutkan selama belum dihentikan
      if (!s.on) return; s.dasar = s.dasar + s.akhir; s.akhir = ''; s.sesudah = s.sesudah;
      try { rec.start(); } catch (e) { henti(); }
    };
    try { rec.start(); } catch (e) { aktif = null; pesan('Dikte tidak dapat dimulai: ' + e.message); return; }
    btn.classList.add('on'); btn.setAttribute('aria-pressed', 'true'); btn.querySelector('.ms').textContent = 'stop_circle'; btn.title = 'Ketuk untuk berhenti';
    let bar = document.getElementById('dkBar');
    if (!bar) { bar = document.createElement('div'); bar.id = 'dkBar'; bar.className = 'dk-bar'; bar.setAttribute('role', 'status'); bar.innerHTML = '<i></i><span>Mendengarkan… ucapkan “titik” atau “baris baru” untuk tanda baca</span>'; document.body.appendChild(bar); }
    bar.hidden = false;
    if (!localStorage.getItem('iasmkp_dikte_info')) { try { localStorage.setItem('iasmkp_dikte_info', '1'); } catch (e) { /* abaikan */ } pesan('Dikte aktif: bicara dalam Bahasa Indonesia. Ketuk mikrofon lagi untuk berhenti.', 'ok'); }
  }

  /* ------------------------- tombol di tiap kolom ------------------------- */
  function pasang(f) {
    if (f._dk !== undefined || !pantas(f)) return;
    const p = f.parentElement; if (!p) return; f._dk = 1;
    if (getComputedStyle(p).position === 'static') p.style.position = 'relative';
    const b = document.createElement('button'); b.type = 'button'; b.className = 'dk-btn'; b.tabIndex = -1; b.setAttribute('aria-label', 'Dikte suara'); b.setAttribute('aria-pressed', 'false'); b.title = 'Dikte suara (Bahasa Indonesia)';
    b.innerHTML = '<span class="ms">mic</span>';
    b.addEventListener('pointerdown', e => e.preventDefault());
    b.addEventListener('mousedown', e => e.preventDefault());
    b.addEventListener('click', e => { e.preventDefault(); e.stopPropagation(); f.focus(); mulai(f, b); });
    f.after(b); f.classList.add('dk-pad');
    const taruh = () => { b.style.top = (f.offsetTop + 6) + 'px'; b.style.left = (f.offsetLeft + f.offsetWidth - 36) + 'px'; };
    taruh(); if (window.ResizeObserver) new ResizeObserver(taruh).observe(f); window.addEventListener('resize', taruh);
  }
  let jadwal = 0;
  function sapu() { jadwal = 0; document.querySelectorAll('textarea, input').forEach(pasang); if (aktif && !document.contains(aktif.f)) henti(); }
  new MutationObserver(() => { if (!jadwal) jadwal = requestAnimationFrame(sapu); }).observe(document.body, { childList: true, subtree: true });
  document.addEventListener('focusin', e => { if (e.target && /^(TEXTAREA|INPUT)$/.test(e.target.tagName)) pasang(e.target); });
  document.addEventListener('visibilitychange', () => { if (document.hidden) henti(); });
  window.addEventListener('pagehide', () => henti());
  sapu();
})();
