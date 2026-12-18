'use strict';
/* ============================================================
 * SIMA MATPYQ2M — JavaScript.html
 * SPA 1 URL · Optimistic UI + localStorage · antrean sinkron latar belakang
 * ============================================================ */
const $ = (s, r) => (r || document).querySelector(s);
const $$ = (s, r) => Array.from((r || document).querySelectorAll(s));
const esc = v => String(v == null ? '' : v).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const ic = n => `<svg class="ic" aria-hidden="true"><use href="#i-${n}"/></svg>`;
const store = {
  get(k) { try { return JSON.parse(localStorage.getItem(k)); } catch (e) { return null; } },
  set(k, v) { try { localStorage.setItem(k, JSON.stringify(v)); } catch (e) { } },
  del(k) { try { localStorage.removeItem(k); } catch (e) { } }
};
const S = { token: '', me: null, view: '', q: [], busy: false, ui: {}, mx: null, jd: null, ab: null };
let D = null;            // data hasil boot (sesuai peran)
let IX = {};             // indeks cepat
const HARI = ['Minggu', 'Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu'];
const BULAN = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'];
const pad = n => String(n).padStart(2, '0');
const todayStr = () => { const d = new Date(); return d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate()); };
const tglPanjang = s => { if (!s) return '-'; const d = new Date(s + 'T00:00:00'); return HARI[d.getDay()] + ', ' + d.getDate() + ' ' + BULAN[d.getMonth()] + ' ' + d.getFullYear(); };
const tglPendek = s => { if (!s) return '-'; const d = new Date(s + 'T00:00:00'); return d.getDate() + ' ' + BULAN[d.getMonth()].slice(0, 3) + ' ' + d.getFullYear(); };
const uidc = p => p + '-' + Math.random().toString(36).slice(2, 10);
const isAdmin = () => !!S.me && S.me.peran === 'Admin';
const isPgw = () => !!S.me && S.me.peran === 'Pengawas';
/** Waka Kurikulum yang juga dijadwalkan mengawasi (tanda "juga mengawasi" di Akun & PIN). */
const wakaPgw = () => !!S.me && S.me.peran === 'Waka Kurikulum' && !!S.me.juga_pengawas;
const punyaTugas = () => isPgw() || wakaPgw();
/** Nama mapel dipecah jadi token baku: HURUF BESAR, tanpa teks dalam kurung, dipisah "/" (mis. "Sosiologi/Matematika TL" → 2 mapel). */
const normMapel = s => String(s || '').replace(/\([^)]*\)/g, ' ').split('/').map(x => x.replace(/\s+/g, ' ').trim().toUpperCase()).filter(Boolean);
/** Semua mapel yang diuji pada sesi (semua jenjang), sebagai token baku. */
const mapelSesiTok = sid => { const o = new Set(); (D.mapel || []).forEach(m => { if (m.id_sesi === sid) normMapel(m.mapel).forEach(t => o.add(t)); }); return [...o]; };
/** Sesi sudah dimulai (waktu perangkat)? */
const sesiMulai = s => !!s && (s.tanggal + ' ' + s.jam_mulai) <= (todayStr() + ' ' + pad(new Date().getHours()) + ':' + pad(new Date().getMinutes()));
const laporKunci = () => !(D && D.pengaturan && D.pengaturan.lapor_kunci === 'N');
/** Ruang perlu pengawas pada sesi? Tidak, bila semua jenjang penghuninya kosong (tidak ada tes) di sesi itu. Sesi tanpa mapel sama sekali = semua ruang. */
function ruangButuh(sid, no) {
  const m = (D.mapel || []).filter(x => x.id_sesi === sid && String(x.mapel || '').trim()); if (!m.length) return true;
  const hu = (IX.penR[no] || []); if (!hu.length) return true; const jj = new Set(m.map(x => x.jenjang));
  return hu.some(x => jj.has((IX.pm[x.id_peserta] || {}).jenjang));
}
const bolehKelola = () => !!S.me && ['Admin', 'Waka Kurikulum'].includes(S.me.peran);   // jadwal, pengawas ruang, koreksi laporan, susulan
const PERAN_LIST = ['Admin', 'Pengawas', 'Kepala Sekolah', 'Waka Kurikulum'];
const ST = { H: 'Hadir', S: 'Sakit', I: 'Izin', A: 'Alfa' };
const pill = (k, t) => `<span class="pill ${k}">${esc(t || ST[k] || k)}</span>`;
const jenjangOf = kode => { const m = /^\s*(?:KELAS\s*)?(XII|XI|X|12(?!\d)|11(?!\d)|10(?!\d))/i.exec(kode || ''); if (!m) return '?'; return { '10': 'X', '11': 'XI', '12': 'XII' }[m[1]] || m[1].toUpperCase(); };
/** Jenjang sebuah kode kelas: tabel Kode Kelas lebih dulu, lalu awalan (X/XI/XII atau 10/11/12). */
function jenjangKelas(kode, tabel) { const t = (tabel || kelasTabel())[String(kode || '').trim().toUpperCase()]; return t && t.jenjang ? t.jenjang : jenjangOf(kode); }
function kelasTabel() { const o = {}; ((D && D.kelas) || []).forEach(k => o[k.kode_kelas] = k); return o; }

/* ---------- Pemuat library (lazy, versi dipin) ---------- */
const LIBS = {
  chart: [['https://cdn.jsdelivr.net/npm/chart.js@4.4.4/dist/chart.umd.min.js', 'https://cdnjs.cloudflare.com/ajax/libs/Chart.js/4.4.4/chart.umd.min.js'], () => window.Chart],
  xlsx: [['https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js', 'https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js'], () => window.XLSX],
  jspdf: [['https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js', 'https://cdn.jsdelivr.net/npm/jspdf@2.5.1/dist/jspdf.umd.min.js'], () => window.jspdf && window.jspdf.jsPDF],
  autotable: [['https://cdnjs.cloudflare.com/ajax/libs/jspdf-autotable/3.8.2/jspdf.plugin.autotable.min.js', 'https://cdn.jsdelivr.net/npm/jspdf-autotable@3.8.2/dist/jspdf.plugin.autotable.min.js'], () => window.jspdf && window.jspdf.jsPDF && window.jspdf.jsPDF.API && window.jspdf.jsPDF.API.autoTable],
  pdfjs: [['https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.min.js', 'https://cdn.jsdelivr.net/npm/pdfjs-dist@3.11.174/build/pdf.min.js'], () => window.pdfjsLib],
  qr: [['https://cdn.jsdelivr.net/npm/qrcode-generator@1.4.4/qrcode.js', 'https://cdnjs.cloudflare.com/ajax/libs/qrcode-generator/1.4.4/qrcode.min.js'], () => window.qrcode]
};
const _lp = {};
function muatScript(url) { return new Promise((res, rej) => { const s = document.createElement('script'); s.src = url; s.onload = () => res(); s.onerror = () => { s.remove(); rej(new Error('gagal ' + url)); }; document.head.appendChild(s); }); }
function lib(n) {
  const [urls, ok] = LIBS[n];
  if (ok()) return Promise.resolve();
  if (_lp[n]) return _lp[n];
  return (_lp[n] = (async () => {
    for (const u of urls) { try { await muatScript(u); if (ok()) return; } catch (e) { /* coba cadangan */ } }
    delete _lp[n]; throw new Error('Gagal memuat pustaka "' + n + '". Periksa koneksi internet lalu coba lagi.');
  })());
}
async function libPdf() { await lib('jspdf'); await lib('autotable'); }

/* ---------- Toast & Modal ---------- */
function toast(msg, tipe, ms) {
  const t = document.createElement('div'); t.className = 'toast ' + (tipe || ''); t.textContent = msg; t.setAttribute('role', tipe === 'bad' ? 'alert' : 'status');
  $('#toasts').appendChild(t); setTimeout(() => t.remove(), ms || (tipe === 'bad' ? 6000 : 2800));
}
let _lastFocus = null;
function modal(o) {
  closeModal(true); _lastFocus = document.activeElement;
  const el = document.createElement('div'); el.className = 'modal'; el.id = 'modal';
  el.innerHTML = `<div class="sheet ${o.wide ? 'wide' : ''}" role="dialog" aria-modal="true" aria-label="${esc(o.title)}">
    <div class="sheet-h"><h3>${esc(o.title)}</h3><button class="ibtn" data-act="closeModal" aria-label="Tutup">${ic('x')}</button></div>
    <div class="sheet-b">${o.body}</div>${o.foot ? `<div class="sheet-f">${o.foot}</div>` : ''}</div>`;
  el.addEventListener('mousedown', e => { if (e.target === el && !o.sticky) closeModal(); });
  $('#modalRoot').appendChild(el);
  const f = $('input,select,textarea,button.btn', el); if (f && !o.noFocus) setTimeout(() => f.focus(), 30);
  return el;
}
function closeModal(silent) { const m = $('#modal'); if (m) m.remove(); if (!silent && _lastFocus && _lastFocus.focus) try { _lastFocus.focus(); } catch (e) { } if (!silent && S.pdf) { try { S.pdf.url && URL.revokeObjectURL(S.pdf.url); } catch (e) { } S.pdf = null; } }
document.addEventListener('keydown', e => { if (e.key === 'Escape') closeModal(); });
function confirmBox(title, msg, okLabel, fn, danger) {
  modal({ title, body: `<p>${msg}</p>`, foot: `<button class="btn ghost" data-act="closeModal">Batal</button><button class="btn ${danger ? 'danger' : ''}" id="cfOk">${esc(okLabel || 'Ya')}</button>` });
  $('#cfOk').onclick = () => { closeModal(); fn(); };
}

/* ---------- Transport REST (fetch → GAS /exec) + antrean sinkron (optimistic UI) ---------- */
const CFG = window.APP_CONFIG || {};
const GAS_URL = String(CFG.GAS_URL || '').trim();
const GAS_OK = /^https:\/\/script\.google\.com\/macros\/s\/[\w-]+\/exec$/.test(GAS_URL);
const BACA_DEDUP = /^(boot|publik\.jadwal)$/;       // bacaan murni: permintaan kembar menumpang satu promise
const _inflight = {}; let _epoch = 0, _rid = 0;
const newRid = () => Date.now().toString(36) + '-' + (++_rid) + Math.random().toString(36).slice(2, 7);
S.lastNet = Date.now(); S.ms = 0;
/** Satu panggilan HTTP. POST text/plain (WAJIB: application/json memicu preflight yang ditolak GAS); token ikut di badan, bukan URL. */
async function kirim(aksi, p, rid, batas) {
  const ac = typeof AbortController !== 'undefined' ? new AbortController() : null, tm = ac ? setTimeout(() => ac.abort(), batas || 45000) : 0;
  try {
    const res = await fetch(GAS_URL, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify({ aksi, p: p || {}, token: S.token, rid }), signal: ac ? ac.signal : undefined, redirect: 'follow' });
    const r = await res.json(); S.lastNet = Date.now(); if (r && r.ms != null) S.ms = r.ms; return r;
  } finally { if (tm) clearTimeout(tm); }
}
function hasil(r) {
  if (r && r.code === 'AUTH') { forceLogout(r.message); return { ok: false, auth: true, message: r.message }; }
  return { ok: !!(r && r.success), data: r && r.data, message: r && r.message };
}
async function jalankan(aksi, p, baca, ridIn) {
  if (!GAS_OK) return { ok: false, net: true, message: 'Konfigurasi belum lengkap: isi GAS_URL di js/config.js.' };
  const rid = baca ? '' : (ridIn || newRid());                      // aksi tulis membawa rid → server tidak mengeksekusi dua kali bila dikirim ulang
  for (let k = 0; k < (baca ? 2 : 1); k++) {             // bacaan: 1x ulang otomatis (cold-start / sinyal HP putus-sambung)
    try { return hasil(await kirim(aksi, p, rid)); } catch (e) { if (k === (baca ? 1 : 0)) return { ok: false, net: true, message: (e && e.name === 'AbortError') ? 'Server lambat merespons.' : 'Koneksi bermasalah.' }; await new Promise(r => setTimeout(r, 600)); }
  }
}
function rpc(aksi, p, rid) {
  if (!BACA_DEDUP.test(aksi)) { _epoch++; return jalankan(aksi, p, false, rid); }
  const k = _epoch + '|' + aksi + '|' + JSON.stringify(p || {});
  if (_inflight[k]) return _inflight[k];
  const pr = jalankan(aksi, p, true); _inflight[k] = pr;
  const bersih = () => { delete _inflight[k]; }; pr.then(bersih, bersih);
  return pr;
}
function setSync() {
  const el = $('#sync'); if (!el) return;
  const n = S.q.length;
  el.className = 'sync hide-s' + (S.offline ? ' off' : n ? ' busy' : '');
  el.textContent = S.offline ? 'Offline · ' + n + ' antre' : n ? 'Menyinkron ' + n + '…' : 'Tersimpan';
}
function persistQ() { store.set('sadira_q_' + (S.me ? S.me.id : ''), S.q.filter(x => x.persist).map(x => ({ aksi: x.aksi, p: x.p, rid: x.rid, persist: 1, label: x.label }))); }
/** Jalankan perubahan: UI sudah diubah lebih dulu; server dikerjakan berurutan di latar belakang. */
function enqueue(aksi, p, o) {
  o = o || {}; S.q.push({ aksi, p, rid: newRid(), persist: o.persist, label: o.label, ok: o.ok, fail: o.fail }); persistQ(); setSync(); pump();
}
async function pump() {
  if (S.busy) return; S.busy = true;
  while (S.q.length) {
    const it = S.q[0], r = await rpc(it.aksi, it.p, it.rid);
    if (r.auth) { S.q = []; break; }
    if (r.net) { S.offline = true; setSync(); S.busy = false; setTimeout(pump, 8000); return; }
    S.offline = false; S.q.shift(); persistQ();
    if (r.ok) { it.ok && it.ok(r.data); }
    else { toast((it.label ? it.label + ': ' : '') + r.message, 'bad'); it.fail && it.fail(r.message); fetchBoot(true); }
    setSync();
  }
  S.busy = false; setSync();
}

/* ---------- Tema ---------- */
function setTema(t) {
  document.documentElement.setAttribute('data-theme', t); store.set('sadira_tema', t);
  const u = $('[data-act="tema"] use'); if (u) u.setAttribute('href', t === 'dark' ? '#i-sun' : '#i-sun');
  if (D && S.view) render(S.view);
}
const temaNow = () => document.documentElement.getAttribute('data-theme');

/* ---------- Navigasi ---------- */
const NAV = {
  dash: { id: 'dash', t: 'Dashboard', i: 'grid' },
  master: { g: 'master', t: 'Data Master', i: 'db', s: [['periode', 'Periode Asesmen'], ['peserta', 'Peserta'], ['kelas', 'Kode Kelas'], ['ruang', 'Ruang Tes'], ['pengguna', 'Akun & PIN']] },
  adm: { g: 'adm', t: 'Administrasi Tes', i: 'print', s: [['pembagian', 'Pembagian Peserta'], ['kursi', 'Kursi & Denah'], ['cetak', 'Cetak Dokumen'], ['ljk', 'Koreksi LJK']] },
  ljkw: { id: 'ljk', t: 'Koreksi LJK', i: 'check' },
  jadwal: { g: 'jadwal', t: 'Jadwal Tes', i: 'cal', s: [['jadwal', 'Sesi & Mapel'], ['pawas', 'Pengawas Ruang']] },
  awas: { g: 'awas', t: 'Pengawasan', i: 'clip', s: [['laporan', 'Laporan Sesi'], ['rekap', 'Rekap & Grafik'], ['susulan', 'Rekap Susulan']] },
  cbt: { g: 'cbt', t: 'CBT', i: 'list', s: [['cbtpaket', 'Paket Ujian'], ['cbtsoal', 'Bank Soal'], ['cbtnilai', 'Nilai & Laporan'], ['cbtpantau', 'Pantau & Reset']] },
  tugas: { g: 'tugas', t: 'Tugas Mengawasi', i: 'clip', s: [['pjadwal', 'Jadwal Tugas Saya'], ['plapor', 'Kirim Laporan'], ['priwayat', 'Riwayat Laporan']] },
  cbtk: { id: 'cbtnilai', t: 'Nilai CBT', i: 'list' }
};
const NAV_PERAN = { 'Admin': ['dash', 'master', 'adm', 'jadwal', 'awas', 'cbt'], 'Waka Kurikulum': ['dash', 'ljkw', 'jadwal', 'awas', 'cbt'], 'Kepala Sekolah': ['dash', 'awas', 'cbtk'] };
const VIEW_PERAN = {
  'Admin': ['dash', 'periode', 'peserta', 'kelas', 'ruang', 'pengguna', 'pembagian', 'kursi', 'cetak', 'ljk', 'jadwal', 'pawas', 'laporan', 'rekap', 'susulan', 'cbtpaket', 'cbtsoal', 'cbtnilai', 'cbtpantau', 'pengaturan', 'survei'],
  'Waka Kurikulum': ['dash', 'ljk', 'jadwal', 'pawas', 'laporan', 'rekap', 'susulan', 'cbtpaket', 'cbtsoal', 'cbtnilai', 'cbtpantau', 'pakun', 'pjadwal', 'plapor', 'priwayat'],
  'Kepala Sekolah': ['dash', 'laporan', 'rekap', 'susulan', 'cbtnilai', 'pakun'],
  'Pengawas': ['pjadwal', 'plapor', 'priwayat', 'ljk', 'cbtpaket', 'cbtsoal', 'cbtnilai', 'cbtpantau', 'pakun']
};
const JUDUL = { ljk: 'Koreksi LJK', cbtpaket: 'CBT · Paket Ujian', cbtsoal: 'CBT · Bank Soal', cbtnilai: 'CBT · Nilai & Laporan', cbtpantau: 'CBT · Pantau & Reset', dash: 'Dashboard', periode: 'Periode Asesmen', peserta: 'Data Peserta', kelas: 'Kode Kelas', ruang: 'Ruang Tes', pengguna: 'Akun & PIN', pembagian: 'Pembagian Peserta', kursi: 'Kursi & Denah', cetak: 'Cetak Dokumen', jadwal: 'Sesi & Mapel', pawas: 'Pengawas Ruang', laporan: 'Laporan Sesi', rekap: 'Rekap & Grafik', susulan: 'Rekap Susulan', pengaturan: 'Pengaturan', survei: 'Survei Kepuasan', pjadwal: 'Jadwal Saya', plapor: 'Lapor Kehadiran', priwayat: 'Riwayat Laporan', pakun: 'Akun' };
const NAV_PGW = [['pjadwal', 'Jadwal', 'cal'], ['plapor', 'Lapor', 'clip'], ['priwayat', 'Riwayat', 'list'], ['cbtpaket', 'CBT', 'edit'], ['pakun', 'Akun', 'user']];
function buildNav() {
  if (isPgw()) { const nv = NAV_PGW.slice(); if (S.me.mapel_ljk && S.me.mapel_ljk.length) nv.splice(4, 0, ['ljk', 'Koreksi', 'check']); $('#bnav').innerHTML = nv.map(n => `<button data-act="go" data-v="${n[0]}" data-nav="${n[0]}">${ic(n[2])}<span>${n[1]}</span></button>`).join(''); return; }
  const open = S.ui.navOpen || (S.ui.navOpen = {}), kepsek = S.me.peran === 'Kepala Sekolah';
  $('#nav').innerHTML = `<div class="nav-h">MENU</div>` + ((NAV_PERAN[S.me.peran] || ['dash']).concat(wakaPgw() ? ['tugas'] : [])).map(k => NAV[k]).map(n => n.id
    ? `<button class="nav" data-act="go" data-v="${n.id}" data-nav="${n.id}">${ic(n.i)}<span>${n.t}</span></button>`
    : `<div class="grp ${open[n.g] ? 'open' : ''}"><button class="nav" data-act="grp" data-g="${n.g}" aria-expanded="${!!open[n.g]}">${ic(n.i)}<span>${kepsek && n.g === 'awas' ? 'Laporan' : n.t}</span>${ic('chev').replace('class="ic"', 'class="ic chev"')}</button><div class="sub">${n.s.map(x => `<button class="nav" data-act="go" data-v="${x[0]}" data-nav="${x[0]}"><span>${x[1]}</span></button>`).join('')}</div></div>`).join('')
    + `<div class="nav-h">LAINNYA</div>` + (isAdmin() ? `<button class="nav" data-act="go" data-v="pengaturan" data-nav="pengaturan">${ic('cog')}<span>Pengaturan</span></button><button class="nav" data-act="go" data-v="survei" data-nav="survei">${ic('star')}<span>Survei Kepuasan</span></button>` : `<button class="nav" data-act="go" data-v="pakun" data-nav="pakun">${ic('user')}<span>Akun Saya</span></button>`) + `<button class="nav" data-act="logout">${ic('out')}<span>Keluar</span></button>`;
}
function ensureSections() {
  const ids = VIEW_PERAN[S.me.peran] || ['dash'];
  $('#content').innerHTML = ids.map(id => `<section class="view" id="vw-${id}" aria-labelledby="ttl"></section>`).join('');
}
function go(v, o) {
  if (!VIEWS[v] || !$('#vw-' + v)) return;   // peran tanpa akses ke view ini → abaikan
  const first = !(o && o.keep);
  document.body.classList.toggle('cbt-guru', /^cbt/.test(v));
  S.view = v; $$('.view').forEach(e => e.classList.toggle('on', e.id === 'vw-' + v));
  $$('[data-nav]').forEach(b => { const on = b.dataset.nav === v; b.classList.toggle('on', on); if (on) { const g = b.closest('.grp'); if (g) { g.classList.add('open'); S.ui.navOpen[g.querySelector('[data-g]').dataset.g] = true; } } });
  $('#ttl').textContent = JUDUL[v] || v; $('#side').classList.remove('open'); $('#scrim').classList.remove('on');
  render(v); if (first) window.scrollTo(0, 0);
}
function render(v) {
  const el = $('#vw-' + (v || S.view)); if (!el || !D) return;
  destroyCharts(); el.innerHTML = VIEWS[v || S.view](); const a = AFTER[v || S.view]; a && a();
  refreshChrome();
}
function refreshChrome() {
  if (!D) return;
  const lg = D.logoData ? `<img src="${D.logoData}" alt="Logo">` : 'S';
  ['sideLogo', 'loginLogo'].forEach(i => { const e = $('#' + i); if (e && D.logoData) e.innerHTML = lg; });
  $('#meN').textContent = S.me.nama; $('#meR').textContent = S.me.peran; $('#avatar').textContent = (S.me.nama || '?').trim()[0].toUpperCase();
  const sel = $('#perSel'); sel.innerHTML = D.periode.map(p => `<option value="${esc(p.id_periode)}" ${p.id_periode === D.id_periode ? 'selected' : ''}>${esc(p.nama)}${p.status === 'aktif' ? ' ✓' : ''}</option>`).join('');
  const n = notifs().length, b = $('#notifN'); b.textContent = n; b.classList.toggle('hidden', !n);
  const nx = sesiBerikut(); const nc = $('#nextCard');
  if (nc) nc.innerHTML = nx ? `<div class="t">SESI BERIKUTNYA</div><b>${esc(tglPendek(nx.tanggal))}</b><div>${esc(nx.jam_mulai)}–${esc(nx.jam_selesai)}</div><div>${esc(mapelSesi(nx.id_sesi))}</div>` : `<div class="t">SESI BERIKUTNYA</div><b>Belum ada jadwal</b>`;
  setSync();
}
const VIEWS = {}, AFTER = {};

/* ---------- Indeks data & turunan ---------- */
function buildIndex() {
  const pm = {}, nm = {}, rm = {}, sm = {}, pen = {}, penR = {};
  D.peserta.forEach(p => pm[p.id_peserta] = p);
  D.penempatan.forEach(x => { pen[x.id_peserta] = x; (penR[x.no_ruang] = penR[x.no_ruang] || []).push(x); });
  Object.keys(penR).forEach(k => penR[k].sort((a, b) => a.no_kursi - b.no_kursi));
  D.ruang.forEach(r => rm[r.no_ruang] = r); D.sesi.forEach(s => sm[s.id_sesi] = s);
  const lap = {}; D.laporan.forEach(l => lap[l.id_sesi + '|' + l.no_ruang] = l);
  const keh = {}; D.hadir.forEach(h => (keh[h.id_sesi + '|' + h.no_ruang] = keh[h.id_sesi + '|' + h.no_ruang] || []).push(h));
  const per = D.periode.find(p => p.id_periode === D.id_periode) || {};
  IX = { pm, rm, sm, pen, penR, lap, keh, per, dm: digitKelasMap(kelasList()) };
  S.rekap = null;
}
const sesiUrut = () => D.sesi.slice().sort((a, b) => (a.tanggal + a.jam_mulai).localeCompare(b.tanggal + b.jam_mulai));
function mapelSesi(id, jenjang) {
  const m = D.mapel.filter(x => x.id_sesi === id && (!jenjang || jenjang.includes(x.jenjang)));
  return m.length ? m.map(x => (jenjang ? '' : x.jenjang + ': ') + x.mapel).join(' · ') : '-';
}
function sesiBerikut() {
  const now = todayStr() + ' ' + pad(new Date().getHours()) + ':' + pad(new Date().getMinutes());
  const l = sesiUrut(); return l.find(s => (s.tanggal + ' ' + s.jam_selesai) >= now) || null;
}
function tugasSaya() { return D.jp.filter(x => x.id_pengawas === S.me.id && ruangButuh(x.id_sesi, x.no_ruang)).map(x => ({ ...x, sesi: IX.sm[x.id_sesi] })).filter(x => x.sesi).sort((a, b) => (a.sesi.tanggal + a.sesi.jam_mulai + a.no_ruang).localeCompare(b.sesi.tanggal + b.sesi.jam_mulai + b.no_ruang)); }
function notifs() {
  if (!D) return [];
  const t = todayStr();
  if (!isPgw()) { const o = []; D.sesi.filter(s => s.tanggal === t).forEach(s => D.jp.filter(j => j.id_sesi === s.id_sesi).forEach(j => { if (ruangButuh(s.id_sesi, j.no_ruang) && !IX.lap[s.id_sesi + '|' + j.no_ruang]) o.push({ t: `Ruang ${j.no_ruang} belum lapor — ${s.label || s.jam_mulai}` }); })); if (wakaPgw()) tugasSaya().filter(x => x.sesi.tanggal === t && !IX.lap[x.id_sesi + '|' + x.no_ruang]).forEach(x => o.push({ t: `Tugas mengawasi hari ini: ruang ${x.no_ruang}, ${x.sesi.jam_mulai}` })); return o; }
  return tugasSaya().filter(x => x.sesi.tanggal === t && !IX.lap[x.id_sesi + '|' + x.no_ruang]).map(x => ({ t: `Tugas hari ini: ruang ${x.no_ruang}, ${x.sesi.jam_mulai}` }));
}
function kelasList() {
  const m = {}, tab = kelasTabel(); D.peserta.forEach(p => { if (p.status === 'nonaktif') return; const t = tab[p.kode_kelas]; (m[p.kode_kelas] = m[p.kode_kelas] || { kode_kelas: p.kode_kelas, jenjang: p.jenjang, jumlah: 0, digit: t && t.digit_kelas ? Number(t.digit_kelas) : '' }).jumlah++; });
  const u = { X: 1, XI: 2, XII: 3 }; return Object.values(m).sort((a, b) => (u[a.jenjang] || 9) - (u[b.jenjang] || 9) || a.kode_kelas.localeCompare(b.kode_kelas));
}
const kolomInfo = r => { const kpk = Number(r.kursi_per_kolom) || 4, meja = Number(r.meja_maks) || 5; return { kpk, kap: Number(r.kapasitas), meja, k: meja * 2, last: kpk }; };

/* ---------- Aturan meja & pembagian (SALINAN PERSIS dari server; dijaga sama oleh tes paritas) ---------- */
const URUT_JENJANG = { X: 1, XI: 2, XII: 3 };
/** Denah posisi: lebar ruang tetap (default 5 meja = 10 kolom, 4 baris). Kapasitas = batas JUMLAH PESERTA, bukan jumlah posisi. */
function petaKursi(room) {
  const kpk = Number(room.kursi_per_kolom) || 4, meja = Number(room.meja_maks) || 5, kolom = meja * 2, seats = [];
  for (let no = 1; no <= kolom * kpk; no++) {
    const kol = Math.ceil(no / kpk), row = (no - 1) % kpk + 1, side = kol % 2 ? 'L' : 'R';
    seats.push({ no: no, kol: kol, row: row, side: side, partner: side === 'L' ? kol * kpk + row : (kol - 2) * kpk + row });
  }
  return seats;
}
function permutasi(a) {
  if (a.length <= 1) return [a.slice()];
  const out = [];
  a.forEach(function (x, i) { permutasi(a.slice(0, i).concat(a.slice(i + 1))).forEach(function (p) { out.push([x].concat(p)); }); });
  return out;
}
/** streams: [{jenjang, items[]}] (items sudah terurut kelas→absen). Jenjang pertama di sisi kiri (kolom ganjil), kedua di sisi kanan. */
function susunKursi(room, streams) {
  const seats = petaKursi(room), aktif = streams.filter(function (s) { return s.items.length; });
  const total = aktif.reduce(function (a, s) { return a + s.items.length; }, 0);
  if (total > Math.min(Number(room.kapasitas), seats.length)) return { ok: false, alasan: 'kapasitas' };
  const orders = permutasi(aktif);
  for (let o = 0; o < orders.length; o++) {
    const order = orders[o], occ = {}; let gagal = false;
    for (let si = 0; si < order.length && !gagal; si++) {
      const st = order[si];
      const pref = si === 0 ? seats.filter(function (s) { return s.side === 'L'; }) : si === 1 ? seats.filter(function (s) { return s.side === 'R'; }) : seats;
      for (let k = 0; k < st.items.length; k++) {
        const cocok = function (s) { return !occ[s.no] && !(s.partner && occ[s.partner] && occ[s.partner].jenjang === st.jenjang); };
        const s = pref.filter(cocok)[0] || seats.filter(cocok)[0];
        if (!s) { gagal = true; break; }
        occ[s.no] = { jenjang: st.jenjang, item: st.items[k] };
      }
    }
    if (!gagal) { const assign = {}; Object.keys(occ).forEach(function (no) { assign[no] = occ[no].item; }); return { ok: true, assign: assign }; }
  }
  return { ok: false, alasan: 'meja' };
}
function streamJenjang(list, jenjangDari) {
  const m = {};
  list.forEach(function (x) { const j = jenjangDari(x); (m[j] = m[j] || []).push(x); });
  return Object.keys(m).sort(function (a, b) { return (URUT_JENJANG[a] || 9) - (URUT_JENJANG[b] || 9); }).map(function (j) { return { jenjang: j, items: m[j] }; });
}
function urutPeserta(a, b) { return a.kode_kelas.localeCompare(b.kode_kelas) || Number(a.no_absen) - Number(b.no_absen); }
function pelanggaranMeja(room, rows) {
  const jen = {}; rows.forEach(function (r) { jen[Number(r.no_kursi)] = r.jenjang; });
  const out = [];
  petaKursi(room).forEach(function (s) { if (s.side === 'L' && s.partner && jen[s.no] && jen[s.partner] && jen[s.no] === jen[s.partner]) out.push([s.no, s.partner]); });
  return out;
}
/** Cek satu ruang dari matriks (hanya jumlah per kelas). grup: [{kode_kelas, jenjang, n}] */
function cekRuangMatrix(room, grup) {
  const total = grup.reduce(function (a, g) { return a + g.n; }, 0), kap = Number(room.kapasitas);
  if (total > kap) return { ok: false, msg: 'Ruang ' + room.no_ruang + ' melebihi kapasitas (' + total + '/' + kap + ').' };
  const streams = streamJenjang(grup, function (g) { return g.jenjang; }).map(function (s) {
    const items = []; s.items.forEach(function (g) { for (let i = 0; i < g.n; i++) items.push(g.kode_kelas); });
    return { jenjang: s.jenjang, items: items };
  });
  if (susunKursi(room, streams).ok) return { ok: true };
  const U = petaKursi(room).filter(function (s) { return s.side === 'L'; }).length;
  const over = streams.filter(function (s) { return s.items.length > U; })[0];
  return { ok: false, msg: over ? 'Ruang ' + room.no_ruang + ': jenjang ' + over.jenjang + ' (' + over.items.length + ') melebihi ' + U + ' kursi per jenjang (satu meja tidak boleh sejenjang).' : 'Ruang ' + room.no_ruang + ': susunan tidak bisa memenuhi aturan satu meja beda jenjang.' };
}

/** Hard: total baris = jumlah peserta; kapasitas; aturan satu meja. Soft (warning): >2 kelas per ruang. */
function validasiMatriks(kelas, ruang, alokasi) {
  const err = [], warn = [], jk = {}, kapR = {}, isi = {}, sumK = {}, perRuang = {};
  kelas.forEach(function (k) { jk[k.kode_kelas] = k; sumK[k.kode_kelas] = 0; });
  ruang.forEach(function (r) { kapR[r.no_ruang] = r; isi[r.no_ruang] = 0; perRuang[r.no_ruang] = []; });
  alokasi.forEach(function (a) {
    const j = Number(a.jumlah) || 0; if (j <= 0) return;
    if (!jk[a.kode_kelas]) { err.push({ kelas: a.kode_kelas, no_ruang: a.no_ruang, msg: 'Kelas ' + a.kode_kelas + ' tidak dikenal.' }); return; }
    if (!kapR[a.no_ruang]) { err.push({ kelas: a.kode_kelas, no_ruang: a.no_ruang, msg: 'Ruang ' + a.no_ruang + ' tidak aktif/tidak ada.' }); return; }
    sumK[a.kode_kelas] += j; isi[a.no_ruang] += j; perRuang[a.no_ruang].push({ kode_kelas: a.kode_kelas, jenjang: jk[a.kode_kelas].jenjang, n: j });
  });
  kelas.forEach(function (k) { if (sumK[k.kode_kelas] !== k.jumlah) err.push({ kelas: k.kode_kelas, msg: 'Kelas ' + k.kode_kelas + ': terbagi ' + sumK[k.kode_kelas] + ' dari ' + k.jumlah + ' peserta.' }); });
  const sisa = {};
  ruang.forEach(function (r) {
    const no = r.no_ruang; sisa[no] = Number(r.kapasitas) - isi[no];
    if (perRuang[no].length) { const c = cekRuangMatrix(r, perRuang[no]); if (!c.ok) err.push({ no_ruang: no, msg: c.msg }); }
    if (perRuang[no].length > 2) warn.push({ no_ruang: no, msg: 'Ruang ' + no + ' berisi ' + perRuang[no].length + ' kelas (ideal maks 2). Boleh bila pembagian memang buntu.' });
  });
  return { errors: err, warnings: warn, sisa: sisa, isi: isi };
}

/* ---------- Nomor tes 6 digit (SALINAN PERSIS dari server; dijaga sama oleh tes paritas) ---------- */
// "XI-IPA2" → {jenjang:'XI', suffix:'IPA2'}
function parseKelas(kode) {
  const m = /^\s*(?:KELAS\s*)?(XII|XI|X|12(?!\d)|11(?!\d)|10(?!\d))(?:[\s._-]+)?(.*)$/i.exec(String(kode || ''));
  if (!m) return { jenjang: '?', suffix: String(kode || '').replace(/[\s._-]+/g, '') };
  const peta = { '10': 'X', '11': 'XI', '12': 'XII' }, j = peta[m[1]] || m[1].toUpperCase();
  const suf = m[2].replace(/[\s._-]+/g, '');
  return { jenjang: j, suffix: suf || String(kode) };
}
/** NOMOR TES 6 digit angka: RR J K AA → ruang(2) + jenjang(1: X=0, XI=1, XII=2) + kelas(1) + absen(2). Contoh 010112 = ruang 01, X, kelas 1, absen 12. */
const DIGIT_JENJANG = { X: 0, XI: 1, XII: 2 };
function kodeKelasDigit(kode) {
  const suf = parseKelas(kode).suffix.toUpperCase(), m = /(\d)$/.exec(suf);
  if (m) return Number(m[1]);
  const h = /([A-I])$/.exec(suf);
  return h ? h[1].charCodeAt(0) - 64 : 0;
}
/** Digit kelas: digit eksplisit (tabel Kode Kelas, 1–9) menang; sisanya turunan nama (A→1…I→9 / angka terakhir) bila unik, jika tidak urutan 1..9 yang belum dipakai. */
function digitKelasMap(kelas) {
  const per = {}, out = {};
  kelas.forEach(function (k) { (per[k.jenjang] = per[k.jenjang] || []).push(k); });
  Object.keys(per).forEach(function (j) {
    const used = {}, tanpa = [];
    per[j].forEach(function (k) { const d = Number(k.digit); if (d >= 1 && d <= 9) { out[k.kode_kelas] = d; used[d] = 1; } else tanpa.push(k.kode_kelas); });
    const list = tanpa.slice().sort(), turun = list.map(kodeKelasDigit);
    const unik = turun.every(function (d) { return d >= 1 && d <= 9 && !used[d]; }) && Object.keys(turun.reduce(function (o, d) { o[d] = 1; return o; }, {})).length === list.length;
    let nxt = 1;
    list.forEach(function (k, i) {
      if (unik) out[k] = turun[i];
      else { while (used[nxt] && nxt < 9) nxt++; out[k] = nxt; used[nxt] = 1; }
    });
  });
  return out;
}
function noKartu(noRuang, p, dm) {
  const j = DIGIT_JENJANG[p.jenjang], k = (dm || {})[p.kode_kelas];
  const r = String(Number(noRuang)).padStart(2, '0'), a = String(Number(p.no_absen)).padStart(2, '0');
  return r + (j === undefined ? '?' : j) + (k === undefined ? '?' : k) + a;
}

/** Rekap per (sesi, ruang) yang sudah terkirim. H dihitung = penghuni ruang − yang tercatat S/I/A. */
function rekap() {
  if (S.rekap) return S.rekap;
  const out = [];
  D.laporan.forEach(l => {
    const s = IX.sm[l.id_sesi]; if (!s) return;
    const huni = IX.penR[l.no_ruang] || [], ab = IX.keh[l.id_sesi + '|' + l.no_ruang] || [], am = {}; ab.forEach(a => am[a.id_peserta] = a);
    const kelas = {}; huni.forEach(h => { const p = IX.pm[h.id_peserta]; if (!p) return; const k = kelas[p.kode_kelas] = kelas[p.kode_kelas] || { H: 0, S: 0, I: 0, A: 0 }; k[am[h.id_peserta] ? am[h.id_peserta].status : 'H']++; });
    const c = { H: 0, S: 0, I: 0, A: 0 }; Object.values(kelas).forEach(k => ['H', 'S', 'I', 'A'].forEach(x => c[x] += k[x]));
    out.push({ l, s, no_ruang: l.no_ruang, total: huni.length, c, kelas, ab });
  });
  return (S.rekap = out);
}
const sum = (a, f) => a.reduce((t, x) => t + f(x), 0);
const pct = (a, b) => b ? Math.round(a / b * 1000) / 10 : 0;

/* ---------- Boot, login, logout ---------- */
function saveSess() { store.set('sadira_sess', { token: S.token, me: S.me, exp: S.exp }); }
function decodeExp(tok) { try { let b = tok.split('.')[0].replace(/-/g, '+').replace(/_/g, '/'); while (b.length % 4) b += '='; return JSON.parse(atob(b)).x; } catch (e) { return 0; } }
function showLogin(msg) {
  S.token = ''; S.me = null; D = null; S.view = ''; $('#app').classList.add('hidden'); $('#splash').classList.add('hidden'); $('#v-login').classList.remove('hidden');
  document.body.classList.remove('pengawas'); const f = $('#force'); if (f) f.remove(); closeModal(true);
  const vmr = $('#v-murid'); if (vmr) vmr.classList.add('hidden'); if (typeof cbtStop === 'function') cbtStop();
  muatPublik(); if (msg) bukaLogin(msg);
}
function forceLogout(msg) { store.del('sadira_sess'); showLogin(msg || 'Sesi berakhir. Silakan masuk kembali.'); }
const viewAwal = () => isPgw() ? 'pjadwal' : 'dash';
function showApp() {
  $('#splash').classList.add('hidden'); $('#v-login').classList.add('hidden'); $('#app').classList.remove('hidden');
  document.body.classList.toggle('pengawas', isPgw()); if (S.me && S.me.wajib_ganti) forcePin();
}
async function fetchBoot(silent, pid) {
  const r = await rpc('boot', { id_periode: pid || (D && D.id_periode) || '' });
  if (!r.ok) { if (!r.auth && !silent) toast(r.message, 'bad'); if (!D && !r.auth) showLogin('Tidak dapat memuat data: ' + r.message); return false; }
  const first = !D; D = r.data; S.me = D.me; buildIndex(); store.set('sadira_boot_' + S.me.id, D);
  if (first || !S.view) { buildNav(); ensureSections(); showApp(); go(viewAwal()); }
  else { render(S.view); if (S.me.wajib_ganti) forcePin(); }
  if (typeof surveiCek === 'function') surveiCek();
  return true;
}
async function afterLogin(d) {
  S.token = d.token; S.me = d.me; S.exp = decodeExp(d.token); saveSess(); S.view = ''; D = null;
  if (S.me.peran === 'Murid') { muridStart(); return; }
  const cached = store.get('sadira_boot_' + S.me.id);
  if (cached && cached.me && cached.me.id === S.me.id) { D = cached; buildIndex(); buildNav(); ensureSections(); showApp(); go(viewAwal()); }
  restoreQueue(); fetchBoot(true);
}
function restoreQueue() { const q = store.get('sadira_q_' + S.me.id) || []; q.forEach(x => S.q.push(x)); if (q.length) { setSync(); pump(); } }
document.addEventListener('submit', async e => {
  if (!e.target || e.target.id !== 'loginForm') return; e.preventDefault();
  const u = $('#lgUser').value.trim(), md = $('#lgMode') && $('#lgMode').value === 'm', p = md ? u : $('#lgPin').value;
  if (!u || !p) { $('#lgErr').textContent = md ? 'Nomor tes wajib diisi.' : 'Username dan PIN wajib diisi.'; return; }
  const b = $('#lgBtn'); b.disabled = true; b.textContent = 'Memeriksa…'; $('#lgErr').textContent = '';
  const r = await rpc('login', { username: u, pin: p }); b.disabled = false; b.textContent = 'Masuk';
  if (!r.ok) { $('#lgErr').textContent = r.message; return; }
  closeModal(true); afterLogin(r.data);
});
function logout() {
  const doIt = () => { store.del('sadira_sess'); if (S.me) store.del('sadira_boot_' + S.me.id); S.q = []; S.view = ''; showLogin(); };
  if (S.q.length) confirmBox('Masih ada data menyinkron', 'Ada perubahan yang belum terkirim ke server. Keluar sekarang dapat menghilangkannya.', 'Tetap keluar', doIt, true); else doIt();
}
async function start() {
  setTema(store.get('sadira_tema') || 'light');
  const ss = store.get('sadira_sess');
  if (ss && ss.token && ss.exp > Date.now() && ss.me && ss.me.peran === 'Murid') { S.token = ss.token; S.me = ss.me; S.exp = ss.exp; muridStart(); }
  else if (ss && ss.token && ss.exp > Date.now()) { S.token = ss.token; S.me = ss.me; S.exp = ss.exp; const c = store.get('sadira_boot_' + ss.me.id); if (c) { D = c; buildIndex(); buildNav(); ensureSections(); showApp(); go(viewAwal()); } restoreQueue(); fetchBoot(true); }
  else showLogin();
  setTimeout(() => lib('chart').catch(() => { }), 1500);   // prefetch saat idle
}
window.addEventListener('online', () => { S.offline = false; pump(); });
/* Sinkron berkala adaptif: aktif ±90 dtk, diam ±5 mnt, berhenti saat tab tersembunyi; segar kembali begitu tab dibuka lagi. */
let _aktif = Date.now(), _lastBoot = Date.now();
['pointerdown', 'keydown', 'touchstart'].forEach(ev => window.addEventListener(ev, () => { _aktif = Date.now(); }, { passive: true }));
function bolehPoll() { return D && !S.busy && document.visibilityState === 'visible' && !$('#modal') && !S.ui.editing; }
function poll() {
  const gap = Date.now() - _aktif < 120000 ? 90000 : 300000;
  if (bolehPoll() && Date.now() - _lastBoot >= gap) { _lastBoot = Date.now(); fetchBoot(true); }
  setTimeout(poll, 15000);
}
setTimeout(poll, 15000);
document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'visible' && bolehPoll() && Date.now() - _lastBoot > 60000) { _lastBoot = Date.now(); fetchBoot(true); } });


/* ============ Delegasi event ============ */
const ACT = {}, INP = {};
document.addEventListener('click', e => { const el = e.target.closest('[data-act]'); if (!el) return; const f = ACT[el.dataset.act]; if (f) { if (el.tagName === 'A') e.preventDefault(); f(el, e); } });
document.addEventListener('input', e => { const el = e.target.closest('[data-in]'); if (el && INP[el.dataset.in]) INP[el.dataset.in](el, e); });
document.addEventListener('change', e => { const el = e.target.closest('[data-ch]'); if (el && INP[el.dataset.ch]) INP[el.dataset.ch](el, e); });
ACT.go = el => go(el.dataset.v);
ACT.closeModal = () => closeModal();
ACT.menu = () => { $('#side').classList.toggle('open'); $('#scrim').classList.toggle('on'); };
ACT.grp = el => { const g = el.closest('.grp'), o = g.classList.toggle('open'); S.ui.navOpen[el.dataset.g] = o; el.setAttribute('aria-expanded', o); };
ACT.logout = () => logout();
ACT.tema = () => setTema(temaNow() === 'dark' ? 'light' : 'dark');
$('#scrim').addEventListener('click', () => ACT.menu());
$('#perSel').addEventListener('change', e => { S.mx = null; S.jd = null; S.ab = null; fetchBoot(false, e.target.value); });
ACT.notif = () => { const n = notifs(); modal({ title: 'Notifikasi', body: n.length ? n.map(x => `<div class="note" style="margin-bottom:8px">${ic('bell')}<span>${esc(x.t)}</span></div>`).join('') : `<div class="empty">${ic('check')}<p>Tidak ada pemberitahuan.</p></div>` }); };
ACT.cari = () => {
  modal({ title: 'Cari peserta', body: `<input class="inp" id="cq" placeholder="Nama, nomor tes, atau kelas…" aria-label="Cari peserta"><div id="cres" style="margin-top:12px"></div>` });
  $('#cq').addEventListener('input', e => {
    const q = e.target.value.trim().toLowerCase(); if (q.length < 2) { $('#cres').innerHTML = ''; return; }
    const r = D.peserta.filter(p => { const pn = IX.pen[p.id_peserta]; return p.nama.toLowerCase().includes(q) || p.kode_kelas.toLowerCase().includes(q) || (pn && pn.no_kartu.toLowerCase().includes(q)); }).slice(0, 30);
    $('#cres').innerHTML = r.length ? r.map(p => { const pn = IX.pen[p.id_peserta]; return `<div class="prow" style="grid-template-columns:1fr auto"><div><div class="nm">${esc(p.nama)}</div><div class="kt">${esc(p.kode_kelas)} · absen ${esc(p.no_absen)}${pn ? ' · kartu ' + esc(pn.no_kartu) : ''}</div></div>${pn ? `<span class="pill">R${esc(pn.no_ruang)} · K${esc(pn.no_kursi)}</span>` : '<span class="pill mute">belum ditempatkan</span>'}</div>`; }).join('') : '<div class="empty">Tidak ditemukan.</div>';
  });
};
const kosong = (i, t) => `<div class="empty">${ic(i || 'file')}<p>${t}</p></div>`;

/* ============ Grafik (Chart.js, lazy) ============ */
S.charts = [];
function destroyCharts() { S.charts.forEach(c => { try { c.destroy(); } catch (e) { } }); S.charts = []; }
const cssv = n => getComputedStyle(document.documentElement).getPropertyValue(n).trim();
const WARNA = () => ({ H: cssv('--teal') || '#22C7B0', S: cssv('--blue') || '#4B9FE1', I: cssv('--yellow') || '#F5C320', A: cssv('--red') || '#E0453A', U: cssv('--orange') || '#F78C4D' });
async function chart(id, cfg) {
  try { await lib('chart'); } catch (e) { const c = document.getElementById(id); if (c) c.parentNode.innerHTML = `<div class="empty">Grafik tidak dapat dimuat (offline).</div>`; return; }
  const cv = document.getElementById(id); if (!cv) return;
  Chart.defaults.font.family = 'Nunito, system-ui, sans-serif'; Chart.defaults.color = cssv('--muted'); Chart.defaults.borderColor = cssv('--line');
  cfg.options = Object.assign({ responsive: true, maintainAspectRatio: false, animation: { duration: 250 } }, cfg.options || {});
  S.charts.push(new Chart(cv, cfg));
}
const cbox = (id, tall, ket) => `<div class="chart-box ${tall ? 'tall' : ''}"><canvas id="${id}" role="img" aria-label="${esc(ket)}"></canvas></div>`;
const labelSesi = s => (s.label || 'Sesi') + ' · ' + tglPendek(s.tanggal).slice(0, -5);

/* ============ DASHBOARD ============ */
VIEWS.dash = () => {
  const t = todayStr(), rk = rekap(), rt = rk.filter(r => r.s.tanggal === t);
  const hadir = sum(rt, r => r.c.H), tidak = sum(rt, r => r.c.S + r.c.I + r.c.A);
  const target = D.jp.filter(j => IX.sm[j.id_sesi] && IX.sm[j.id_sesi].tanggal === t).length;
  const pes = D.peserta.filter(p => p.status !== 'nonaktif').length, ruangPakai = Object.keys(IX.penR).length;
  const belum = []; D.jp.forEach(j => { const s = IX.sm[j.id_sesi]; if (s && s.tanggal === t && ruangButuh(j.id_sesi, j.no_ruang) && !IX.lap[j.id_sesi + '|' + j.no_ruang]) belum.push({ s, j }); });
  const sc = S.ui.dScope || 'hari', allRek = rk.length ? rk : [];
  const tot = { H: sum(rk, r => r.c.H), S: sum(rk, r => r.c.S), I: sum(rk, r => r.c.I), A: sum(rk, r => r.c.A) }, tt = tot.H + tot.S + tot.I + tot.A;
  return `<div class="grid g2">
  <div class="card"><div class="card-h"><h3>Ringkasan Hari Ini</h3><span class="help">${esc(tglPanjang(t))}</span></div>
    <div class="sum"><div class="stat t"><b>${hadir}</b><span>HADIR</span></div><div class="stat b"><b>${tidak}</b><span>TIDAK HADIR</span></div><div class="stat o"><b>${rt.length}/${target}</b><span>LAPORAN</span></div></div></div>
  <div class="card"><div class="card-h"><h3>Periode Aktif</h3><span class="pill">${esc(IX.per.nama || '-')}</span></div>
    <div class="sum"><div class="stat t"><b>${pes}</b><span>PESERTA</span></div><div class="stat b"><b>${ruangPakai}</b><span>RUANG TES</span></div><div class="stat o"><b>${D.sesi.length}</b><span>TOTAL SESI</span></div></div></div>
  </div>
  ${belum.length ? `<div class="note" style="margin-top:20px">${ic('alert')}<div><b>${belum.length} ruang belum mengirim laporan hari ini:</b> ${belum.slice(0, 12).map(b => `R${esc(b.j.no_ruang)} (${esc(b.s.jam_mulai)})`).join(', ')}${belum.length > 12 ? '…' : ''}</div></div>` : ''}
  <div class="grid g-main" style="margin-top:20px">
    <div class="card"><div class="card-h"><h3>Kehadiran per Sesi</h3><select class="inp" style="width:auto;min-height:40px" data-ch="dScope" aria-label="Rentang"><option value="hari" ${sc === 'hari' ? 'selected' : ''}>Hari Ini</option><option value="semua" ${sc === 'semua' ? 'selected' : ''}>Semua Sesi</option></select></div>
      <div class="big" id="dPct">–</div>${cbox('cSesi', 0, 'Grafik batang persentase kehadiran per sesi')}</div>
    <div class="card"><div class="card-h"><h3>Tren H/S/I/A Harian</h3></div>${cbox('cTren', 0, 'Grafik garis tren hadir, sakit, izin, alfa per hari')}</div>
  </div>
  <div class="grid g3" style="margin-top:20px">
    <div class="card"><div class="card-h"><h3>Komposisi Kehadiran</h3></div>${tt ? cbox('cDonut', 0, 'Grafik donat komposisi kehadiran') : kosong('chart', 'Belum ada laporan terkirim.')}</div>
    <div class="card"><div class="card-h"><h3>Susulan</h3><select class="inp" style="width:auto;min-height:40px" data-ch="dSus" aria-label="Kelompok"><option value="mapel" ${S.ui.dSus !== 'kelas' ? 'selected' : ''}>per Mapel</option><option value="kelas" ${S.ui.dSus === 'kelas' ? 'selected' : ''}>per Kelas</option></select></div>${D.susulan && D.susulan.length ? cbox('cSus', 0, 'Grafik batang jumlah susulan') : kosong('check', 'Belum ada peserta susulan.')}</div>
    <div class="card"><div class="card-h"><h3>Kehadiran per Kelas</h3><button class="btn ghost sm" data-act="expRekap" data-f="xlsx">${ic('down')}Export</button></div>${rk.length ? cbox('cKelas', 0, 'Grafik batang bertumpuk kehadiran per kelas') : kosong('chart', 'Belum ada laporan terkirim.')}</div>
  </div>`;
};
INP.dScope = el => { S.ui.dScope = el.value; render('dash'); };
INP.dSus = el => { S.ui.dSus = el.value; render('dash'); };
AFTER.dash = () => {
  const W = WARNA(), rk = rekap(), t = todayStr(), sc = S.ui.dScope || 'hari';
  const sl = sesiUrut().filter(s => sc === 'semua' || s.tanggal === t);
  const vals = sl.map(s => { const r = rk.filter(x => x.id_sesi === s.id_sesi || x.s.id_sesi === s.id_sesi); const h = sum(r, x => x.c.H), tt = sum(r, x => x.total); return r.length ? pct(h, tt) : null; });
  const rr = vals.filter(v => v !== null); $('#dPct') && ($('#dPct').textContent = rr.length ? (Math.round(rr.reduce((a, b) => a + b, 0) / rr.length * 10) / 10 + '%') : '–');
  const mx = Math.max(-1, ...vals.map((v, i) => v === null ? -1 : v));
  chart('cSesi', { type: 'bar', data: { labels: sl.map(s => sc === 'hari' ? (s.label || s.jam_mulai) : labelSesi(s)), datasets: [{ data: vals.map(v => v === null ? 0 : v), backgroundColor: vals.map(v => v === mx ? W.H : W.S), borderRadius: 8, maxBarThickness: 36 }] }, options: { plugins: { legend: { display: false }, tooltip: { callbacks: { label: c => vals[c.dataIndex] === null ? 'Belum ada laporan' : c.parsed.y + '%' } } }, scales: { y: { min: 0, max: 100, ticks: { callback: v => v + '%' } }, x: { grid: { display: false } } } } });
  const hari = {}; rk.forEach(r => { const h = hari[r.s.tanggal] = hari[r.s.tanggal] || { H: 0, S: 0, I: 0, A: 0 }; ['H', 'S', 'I', 'A'].forEach(k => h[k] += r.c[k]); });
  const tg = Object.keys(hari).sort(); const ln = k => ({ label: ST[k], data: tg.map(d => hari[d][k]), borderColor: W[k], backgroundColor: k === 'H' ? W.H + '33' : 'transparent', fill: k === 'H', tension: .35, pointRadius: 3 });
  chart('cTren', { type: 'line', data: { labels: tg.map(d => tglPendek(d).slice(0, -5)), datasets: ['H', 'S', 'I', 'A'].map(ln) }, options: { interaction: { mode: 'index', intersect: false }, plugins: { legend: { position: 'bottom', labels: { usePointStyle: true } } }, scales: { y: { beginAtZero: true } } } });
  const tot = ['H', 'S', 'I', 'A'].map(k => sum(rk, r => r.c[k]));
  chart('cDonut', { type: 'doughnut', data: { labels: ['Hadir', 'Sakit', 'Izin', 'Alfa'], datasets: [{ data: tot, backgroundColor: [W.H, W.S, W.I, W.A], borderWidth: 0 }] }, options: { cutout: '65%', plugins: { legend: { position: 'bottom', labels: { usePointStyle: true } } } } });
  const sus = {}; (D.susulan || []).forEach(s => { const k = S.ui.dSus === 'kelas' ? ((IX.pm[s.id_peserta] || {}).kode_kelas || '?') : s.mapel; sus[k] = (sus[k] || 0) + 1; });
  const sk = Object.keys(sus).sort((a, b) => sus[b] - sus[a]).slice(0, 8);
  chart('cSus', { type: 'bar', data: { labels: sk, datasets: [{ data: sk.map(k => sus[k]), backgroundColor: W.U, borderRadius: 6 }] }, options: { indexAxis: 'y', plugins: { legend: { display: false } }, scales: { x: { beginAtZero: true, ticks: { precision: 0 } }, y: { grid: { display: false } } } } });
  const kls = {}; rk.forEach(r => Object.keys(r.kelas).forEach(k => { const a = kls[k] = kls[k] || { H: 0, S: 0, I: 0, A: 0 }; ['H', 'S', 'I', 'A'].forEach(x => a[x] += r.kelas[k][x]); }));
  const kk = Object.keys(kls).sort();
  chart('cKelas', { type: 'bar', data: { labels: kk, datasets: ['H', 'S', 'I', 'A'].map(k => ({ label: ST[k], data: kk.map(c => kls[c][k]), backgroundColor: W[k] })) }, options: { plugins: { legend: { position: 'bottom', labels: { usePointStyle: true } } }, scales: { x: { stacked: true, grid: { display: false } }, y: { stacked: true, beginAtZero: true } } } });
};
// perbaikan kecil: rekap() menyimpan id sesi di r.s


/* ============ PERIODE ============ */
VIEWS.periode = () => `<div class="card"><div class="card-h"><h3>Periode Asesmen</h3><button class="btn" data-act="perEdit">${ic('plus')}Periode Baru</button></div>
  <p class="help" style="margin-bottom:12px">Semua data tes terikat ke periode, sehingga asesmen baru tidak menimpa yang lama. Periode lama otomatis menjadi arsip.</p>
  <div class="tw"><table><thead><tr><th>Nama</th><th>Tahun Ajaran</th><th>Jenis</th><th>Semester</th><th>Status</th><th></th></tr></thead><tbody>
  ${D.periode.map(p => `<tr><td><b>${esc(p.nama)}</b></td><td>${esc(p.tahun_ajaran)}</td><td>${esc(p.jenis)}</td><td>${esc(p.semester)}</td><td>${p.status === 'aktif' ? pill('H', 'Aktif') : pill('mute', 'Arsip')}</td>
  <td style="text-align:right"><button class="btn ghost sm" data-act="perEdit" data-id="${esc(p.id_periode)}">${ic('edit')}Ubah</button> ${p.status !== 'aktif' ? `<button class="btn sm" data-act="perAktif" data-id="${esc(p.id_periode)}">Aktifkan</button>` : ''}</td></tr>`).join('')}
  </tbody></table></div></div>`;
ACT.perEdit = el => {
  const p = D.periode.find(x => x.id_periode === el.dataset.id) || { jenis: 'ASTS', semester: 'Gasal' };
  modal({ title: p.id_periode ? 'Ubah periode' : 'Periode baru', body: `<label class="field"><span>Nama periode</span><input class="inp" id="pNama" value="${esc(p.nama || '')}" placeholder="mis. ASTS Gasal 2026"></label>
  <label class="field"><span>Tahun ajaran</span><input class="inp" id="pTa" value="${esc(p.tahun_ajaran || '')}" placeholder="2026/2027"></label>
  <div class="row"><label class="field"><span>Jenis</span><select class="inp" id="pJn"><option ${p.jenis === 'ASTS' ? 'selected' : ''}>ASTS</option><option ${p.jenis === 'ASAS' ? 'selected' : ''}>ASAS</option></select></label>
  <label class="field"><span>Semester</span><select class="inp" id="pSm"><option ${p.semester === 'Gasal' ? 'selected' : ''}>Gasal</option><option ${p.semester === 'Genap' ? 'selected' : ''}>Genap</option></select></label></div><div id="pErr" class="err"></div>`,
    foot: `<button class="btn ghost" data-act="closeModal">Batal</button><button class="btn" id="pOk">Simpan</button>` });
  $('#pOk').onclick = async () => {
    const d = { id_periode: p.id_periode, nama: $('#pNama').value, tahun_ajaran: $('#pTa').value, jenis: $('#pJn').value, semester: $('#pSm').value };
    if (!d.nama.trim()) { $('#pErr').textContent = 'Nama periode wajib diisi.'; return; }
    $('#pOk').disabled = true; const r = await rpc('periode.simpan', d); if (!r.ok) { $('#pErr').textContent = r.message; $('#pOk').disabled = false; return; }
    D.periode = r.data.periode; closeModal(); toast('Periode disimpan', 'ok'); render('periode'); refreshChrome();
  };
};
ACT.perAktif = el => confirmBox('Aktifkan periode', 'Periode ini menjadi periode aktif. Periode lain menjadi arsip (datanya tetap aman).', 'Aktifkan', async () => {
  const r = await rpc('periode.aktifkan', { id_periode: el.dataset.id }); if (!r.ok) return toast(r.message, 'bad'); S.mx = null; S.jd = null; await fetchBoot(false, el.dataset.id); toast('Periode diaktifkan', 'ok');
});

/* ============ PESERTA ============ */
function pesertaFiltered() {
  const q = (S.ui.pq || '').toLowerCase(), k = S.ui.pk || '';
  return D.peserta.filter(p => (!k || p.kode_kelas === k) && (!q || p.nama.toLowerCase().includes(q))).sort((a, b) => a.kode_kelas.localeCompare(b.kode_kelas) || a.no_absen - b.no_absen);
}
function listPeserta() {
  const f = pesertaFiltered(), pg = Math.max(0, Math.min(S.ui.pp || 0, Math.ceil(f.length / 50) - 1)), rows = f.slice(pg * 50, pg * 50 + 50);
  S.ui.pp = pg;
  return `<div class="tw"><table><thead><tr><th class="n">Absen</th><th>Nama</th><th>Kelas</th><th>Jenjang</th><th>Status</th><th></th></tr></thead><tbody>
  ${rows.map(p => `<tr><td class="n">${esc(p.no_absen)}</td><td>${esc(p.nama)}</td><td>${esc(p.kode_kelas)}</td><td>${esc(p.jenjang)}</td><td>${p.status === 'nonaktif' ? pill('mute', 'Nonaktif') : pill('H', 'Aktif')}</td><td style="text-align:right"><button class="btn ghost sm" data-act="psEdit" data-id="${esc(p.id_peserta)}" aria-label="Ubah ${esc(p.nama)}">${ic('edit')}</button></td></tr>`).join('') || `<tr><td colspan="6">${kosong('users', 'Belum ada peserta. Unggah file Excel untuk memulai.')}</td></tr>`}
  </tbody></table></div><div class="pager"><span>${f.length} peserta</span><button class="btn ghost sm" data-act="psPage" data-d="-1" ${pg <= 0 ? 'disabled' : ''}>Sebelumnya</button><span>${pg + 1}/${Math.max(1, Math.ceil(f.length / 50))}</span><button class="btn ghost sm" data-act="psPage" data-d="1" ${(pg + 1) * 50 >= f.length ? 'disabled' : ''}>Berikutnya</button></div>`;
}
VIEWS.peserta = () => `<div class="card"><div class="card-h"><h3>Data Peserta</h3>
  <button class="btn ghost" data-act="psTpl">${ic('down')}Template</button><button class="btn ghost" data-act="psFile">${ic('up')}Unggah Excel</button><button class="btn" data-act="psEdit">${ic('plus')}Tambah</button></div>
  <input type="file" id="fx" accept=".xlsx,.xls,.csv" hidden>
  <div class="toolbar"><input class="inp" data-in="pq" placeholder="Cari nama…" value="${esc(S.ui.pq || '')}" aria-label="Cari nama"><select class="inp" data-ch="pk" aria-label="Filter kelas"><option value="">Semua kelas</option>${kelasList().map(k => `<option ${S.ui.pk === k.kode_kelas ? 'selected' : ''} value="${esc(k.kode_kelas)}">${esc(k.kode_kelas)} (${k.jumlah})</option>`).join('')}</select></div>
  <div id="plist">${listPeserta()}</div></div>`;
AFTER.peserta = () => { const f = $('#fx'); if (f) f.onchange = e => { if (e.target.files[0]) bacaExcel(e.target.files[0]); e.target.value = ''; }; };
INP.pq = el => { S.ui.pq = el.value; S.ui.pp = 0; $('#plist').innerHTML = listPeserta(); };
INP.pk = el => { S.ui.pk = el.value; S.ui.pp = 0; $('#plist').innerHTML = listPeserta(); };
ACT.psPage = el => { S.ui.pp = (S.ui.pp || 0) + Number(el.dataset.d); $('#plist').innerHTML = listPeserta(); };
ACT.psFile = () => $('#fx').click();
ACT.psTpl = async () => { try { await lib('xlsx'); } catch (e) { return toast(e.message, 'bad'); } const ws = XLSX.utils.aoa_to_sheet([['nama', 'kode_kelas', 'no_absen'], ['Ahmad Fauzi', 'X-IPA1', 1], ['Siti Aisyah', 'X-IPA1', 2], ['Nur Hidayah', 'XI-IPS1', 1]]), wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, 'Peserta'); XLSX.writeFile(wb, 'template-peserta-sima.xlsx'); };
ACT.psEdit = el => {
  const p = D.peserta.find(x => x.id_peserta === el.dataset.id) || { status: 'aktif' };
  modal({ title: p.id_peserta ? 'Ubah peserta' : 'Tambah peserta', body: `<label class="field"><span>Nama lengkap</span><input class="inp" id="eNama" value="${esc(p.nama || '')}"></label>
  <div class="row"><label class="field"><span>Kode kelas</span><input class="inp" id="eKls" value="${esc(p.kode_kelas || '')}" placeholder="XI-IPA2" autocapitalize="characters"></label><label class="field"><span>No. absen</span><input class="inp" id="eAbs" type="number" min="1" value="${esc(p.no_absen || '')}"></label></div>
  <label class="field"><span>Status</span><select class="inp" id="eSt"><option value="aktif">Aktif</option><option value="nonaktif" ${p.status === 'nonaktif' ? 'selected' : ''}>Nonaktif</option></select></label><p class="help">Format kode kelas: jenjang + nama kelas, mis. <span class="kbd">XI-IPA2</span>. Jenjang diturunkan otomatis.</p><div id="eErr" class="err"></div>`,
    foot: `<button class="btn ghost" data-act="closeModal">Batal</button><button class="btn" id="eOk">Simpan</button>` });
  $('#eOk').onclick = async () => {
    const d = { id_peserta: p.id_peserta, nama: $('#eNama').value, kode_kelas: $('#eKls').value, no_absen: $('#eAbs').value, status: $('#eSt').value };
    $('#eOk').disabled = true; const r = await rpc('peserta.simpan', d); if (!r.ok) { $('#eErr').textContent = r.message; $('#eOk').disabled = false; return; }
    closeModal(); toast('Peserta disimpan', 'ok'); await fetchBoot(true);
  };
};
async function bacaExcel(file) {
  try { await lib('xlsx'); } catch (e) { return toast(e.message, 'bad'); }
  let rows; try { const wb = XLSX.read(await file.arrayBuffer(), { type: 'array' }); rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { defval: '', raw: false }); } catch (e) { return toast('File tidak bisa dibaca: ' + e.message, 'bad'); }
  if (!rows.length) return toast('File kosong.', 'bad');
  const norm = s => String(s).toLowerCase().replace(/[^a-z0-9]/g, ''), keys = Object.keys(rows[0]), pick = syn => keys.find(k => syn.includes(norm(k)));
  const kN = pick(['nama', 'namasiswa', 'namapeserta', 'namalengkap']), kK = pick(['kodekelas', 'kelas']), kA = pick(['noabsen', 'nomorabsen', 'absen', 'no', 'nomor']);
  const miss = [!kN && 'nama', !kK && 'kode kelas', !kA && 'nomor absen'].filter(Boolean);
  if (miss.length) return modal({ title: 'Kolom wajib tidak ditemukan', body: `<div class="note bad">${ic('alert')}<div>Kolom berikut tidak ada: <b>${miss.join(', ')}</b>.<br>Gunakan tombol <b>Template</b> untuk format yang benar.</div></div>` });
  const ok = [], err = [], seen = {}, tabK = kelasTabel();
  rows.forEach((r, i) => {
    const nama = String(r[kN]).trim(), kode = String(r[kK]).trim().toUpperCase(), ab = Number(String(r[kA]).trim()), n = i + 2;
    if (!nama && !kode && !r[kA]) return;
    if (!nama || !kode || !(ab > 0)) return err.push(`Baris ${n}: nama, kode kelas, dan no. absen wajib valid.`);
    if (ab > 99) return err.push(`Baris ${n}: nomor absen maksimal 99 (nomor tes 6 digit).`);
    if (jenjangKelas(kode, tabK) === '?') return err.push(`Baris ${n}: kode kelas "${kode}" belum dikenal. Awali X/XI/XII atau 10/11/12 (mis. XI-IPA2, 10-1), atau daftarkan di Data Master → Kode Kelas.`);
    const k = kode + '|' + ab; if (seen[k]) return err.push(`Baris ${n}: duplikat (${kode} absen ${ab}) dengan baris ${seen[k]}.`); seen[k] = n;
    ok.push({ nama, kode_kelas: kode, no_absen: ab });
  });
  const kls = {}; ok.forEach(r => kls[r.kode_kelas] = (kls[r.kode_kelas] || 0) + 1);
  modal({ title: 'Pratinjau impor peserta', wide: true, sticky: true, body: `<div class="sum" style="margin-bottom:14px"><div class="stat t"><b>${ok.length}</b><span>BARIS VALID</span></div><div class="stat ${err.length ? 'o' : 'b'}"><b>${err.length}</b><span>BERMASALAH</span></div><div class="stat y"><b>${Object.keys(kls).length}</b><span>KELAS</span></div></div>
  ${err.length ? `<div class="note bad" style="margin-bottom:12px">${ic('alert')}<div><b>Perbaiki file lalu unggah ulang:</b><ul style="margin:6px 0 0 18px;padding:0">${err.slice(0, 10).map(e => `<li>${esc(e)}</li>`).join('')}</ul>${err.length > 10 ? `<div>…dan ${err.length - 10} lainnya.</div>` : ''}</div></div>` : `<div class="note ok" style="margin-bottom:12px">${ic('check')}<span>Semua baris valid. Peserta yang sudah ada (kelas + absen sama) akan diperbarui, bukan digandakan.</span></div>`}
  <div class="tw"><table><thead><tr><th>Absen</th><th>Nama</th><th>Kelas</th></tr></thead><tbody>${ok.slice(0, 8).map(r => `<tr><td>${r.no_absen}</td><td>${esc(r.nama)}</td><td>${esc(r.kode_kelas)}</td></tr>`).join('')}</tbody></table></div><div id="impProg" class="hidden" style="margin-top:14px"><div class="prog"><i style="width:0"></i></div><p class="help" id="impTxt"></p></div>`,
    foot: `<button class="btn ghost" data-act="closeModal">Batal</button><button class="btn" id="impOk" ${err.length || !ok.length ? 'disabled' : ''}>${ic('check')}Simpan ${ok.length} peserta</button>` });
  $('#impOk').onclick = async () => {
    $('#impOk').disabled = true; $('#impProg').classList.remove('hidden'); let baru = 0, upd = 0;
    for (let i = 0; i < ok.length; i += 200) {
      const r = await rpc('peserta.impor', { baris: ok.slice(i, i + 200) }); if (!r.ok) { toast(r.message, 'bad'); $('#impOk').disabled = false; return; }
      baru += r.data.inserted; upd += r.data.updated; $('#impProg i').style.width = Math.min(100, Math.round((i + 200) / ok.length * 100)) + '%'; $('#impTxt').textContent = `Tersimpan ${Math.min(i + 200, ok.length)} / ${ok.length}…`;
    }
    closeModal(); toast(`Impor selesai: ${baru} baru, ${upd} diperbarui`, 'ok'); S.mx = null; await fetchBoot(true);
  };
}

/* ============ RUANG ============ */
function rvInit() { if (!S.rv) S.rv = JSON.parse(JSON.stringify(D.ruang.slice().sort((a, b) => a.no_ruang - b.no_ruang))); }
/* ---------- Kode Kelas (Data Master) ---------- */
function kkInit() {
  if (S.kk) return;
  const tab = kelasTabel(), cnt = {}, rows = [];
  D.peserta.forEach(p => { if (p.status !== 'nonaktif') cnt[p.kode_kelas] = (cnt[p.kode_kelas] || 0) + 1; });
  Object.keys(Object.assign({}, cnt, tab)).forEach(kode => { const t = tab[kode]; rows.push({ kode_kelas: kode, jenjang: t ? t.jenjang : jenjangOf(kode) === '?' ? 'X' : jenjangOf(kode), digit_kelas: t && t.digit_kelas ? String(t.digit_kelas) : '' }); });
  const u = { X: 1, XI: 2, XII: 3 }; rows.sort((a, b) => u[a.jenjang] - u[b.jenjang] || a.kode_kelas.localeCompare(b.kode_kelas));
  S.kk = rows; S.kk0 = JSON.stringify(rows); S.kkCnt = cnt;
}
function kkDigit() {   // digit akhir (eksplisit atau otomatis) per kode — sama persis dengan yang dipakai nomor tes
  return digitKelasMap(S.kk.map(r => ({ kode_kelas: r.kode_kelas, jenjang: r.jenjang, digit: r.digit_kelas })));
}
VIEWS.kelas = () => {
  kkInit(); const dirty = JSON.stringify(S.kk) !== S.kk0, dm = kkDigit(); S.ui.editing = dirty;
  const J = { X: 0, XI: 1, XII: 2 };
  return `<div class="card"><div class="card-h"><h3>Kode Kelas</h3><button class="btn ghost" data-act="kkAdd">${ic('plus')}Tambah Kelas</button></div>
  <p class="help" style="margin-bottom:12px">Daftar semua kode kelas di Excel peserta. <b>Jenjang</b> menentukan X/XI/XII (nomor tes: X=0, XI=1, XII=2). <b>Digit kelas</b> (1–9) adalah angka ke-4 nomor tes; kosongkan untuk otomatis. Awalan <b>10/11/12</b> dan <b>X/XI/XII</b> dikenali sendiri; kode di luar itu (mis. "IPA-1") tinggal ditambahkan di sini.</p>
  <div class="tw"><table><thead><tr><th>Kode Kelas</th><th>Jenjang</th><th>Digit Kelas</th><th>Contoh Nomor Tes</th><th>Peserta</th><th></th></tr></thead><tbody>
  ${S.kk.map((r, i) => `<tr><td><input class="inp" style="width:130px" data-in="kk" data-i="${i}" data-f="kode_kelas" value="${esc(r.kode_kelas)}" maxlength="20" aria-label="Kode kelas"></td>
  <td><select class="inp" style="width:90px" data-in="kk" data-i="${i}" data-f="jenjang" aria-label="Jenjang">${['X', 'XI', 'XII'].map(j => `<option ${r.jenjang === j ? 'selected' : ''}>${j}</option>`).join('')}</select></td>
  <td><select class="inp" style="width:110px" data-in="kk" data-i="${i}" data-f="digit_kelas" aria-label="Digit kelas"><option value="">Otomatis</option>${[1, 2, 3, 4, 5, 6, 7, 8, 9].map(d => `<option ${String(r.digit_kelas) === String(d) ? 'selected' : ''}>${d}</option>`).join('')}</select></td>
  <td><b id="kkx${i}">01${J[r.jenjang]}${dm[r.kode_kelas] || '?'}01</b> <span class="help">ruang 01, absen 01</span></td><td>${S.kkCnt[r.kode_kelas] || 0}</td>
  <td>${S.kkCnt[r.kode_kelas] ? '' : `<button class="btn ghost sm" data-act="kkDel" data-i="${i}" aria-label="Hapus">${ic('trash')}</button>`}</td></tr>`).join('')}
  </tbody></table></div><div id="kkErr" class="err"></div>
  <div class="savebar"><span>${dirty ? 'Ada perubahan belum disimpan' : 'Semua tersimpan'}</span><span><button class="btn ghost sm" data-act="kkReset" ${dirty ? '' : 'disabled'}>Batal</button> <button class="btn sm" data-act="kkSave" ${dirty ? '' : 'disabled'}>${ic('check')}Simpan</button></span></div></div>`;
};
INP.kk = el => { const r = S.kk[el.dataset.i]; r[el.dataset.f] = el.dataset.f === 'kode_kelas' ? el.value.toUpperCase() : el.value; if (el.dataset.f !== 'kode_kelas') render('kelas'); else { S.ui.editing = true; } };
ACT.kkAdd = () => { kkInit(); S.kk.push({ kode_kelas: '', jenjang: 'X', digit_kelas: '' }); render('kelas'); };
ACT.kkDel = el => { S.kk.splice(el.dataset.i, 1); render('kelas'); };
ACT.kkReset = () => { S.kk = null; S.ui.editing = false; render('kelas'); };
ACT.kkSave = async el => {
  const seen = {}, dg = {}, E = $('#kkErr');
  for (const r of S.kk) {
    const k = String(r.kode_kelas).trim().toUpperCase(); if (!k) return E.textContent = 'Kode kelas wajib diisi.';
    if (seen[k]) return E.textContent = 'Kode kelas "' + k + '" ganda.'; seen[k] = 1;
    if (r.digit_kelas !== '') { const key = r.jenjang + '|' + r.digit_kelas; if (dg[key]) return E.textContent = 'Digit ' + r.digit_kelas + ' dipakai ganda di jenjang ' + r.jenjang + ' (' + dg[key] + ' & ' + k + ').'; dg[key] = k; }
  }
  const before = JSON.stringify(IX.dm); el.disabled = true;
  const r = await rpc('kelas.simpan', { kelas: S.kk.map(x => ({ kode_kelas: x.kode_kelas.trim().toUpperCase(), jenjang: x.jenjang, digit_kelas: x.digit_kelas })) });
  el.disabled = false; if (!r.ok) return E.textContent = r.message || 'Gagal menyimpan.';
  S.kk = null; S.ui.editing = false; await fetchBoot(true);
  const ubah = before !== JSON.stringify(IX.dm), d = r.data || {};
  toast('Kode kelas disimpan', 'ok');
  if (d.perlu_susun || ubah) modal({ title: 'Kode kelas tersimpan', body: `<div class="note">${ic('alert')}<div>${d.perlu_susun ? `<b>${d.peserta_diubah} peserta berpindah jenjang.</b> Penempatan ruang/kursi yang sudah ada perlu disusun ulang (menu <b>Pembagian Peserta</b>). ` : ''}${ubah ? 'Digit kelas berubah — di menu <b>Kursi & Denah</b> tekan <b>Hitung Ulang Nomor Tes</b> agar kartu memakai nomor baru.' : ''}</div></div>`, foot: `<button class="btn" data-act="closeModal">Mengerti</button>` });
};

VIEWS.ruang = () => {
  rvInit(); const pakai = {}; D.penempatan.forEach(p => pakai[p.no_ruang] = 1); const dirty = JSON.stringify(S.rv) !== JSON.stringify(D.ruang.slice().sort((a, b) => a.no_ruang - b.no_ruang));
  S.ui.editing = dirty;
  return `<div class="card"><div class="card-h"><h3>Ruang Tes</h3><button class="btn ghost" data-act="rvAdd">${ic('plus')}Tambah Ruang</button></div>
  <p class="help" style="margin-bottom:12px">Nomor ruang tetap sesuai denah gedung dan tidak berubah antarperiode. <b>Kapasitas</b> = jumlah peserta maksimal (jumlah kursi yang tersedia, tidak bisa ditambah/dikurangi). <b>Jumlah meja</b> = lebar ruang (standar 5 meja = 10 kolom); kolom 1+2 satu meja. Satu jenjang maksimal sebanyak meja × baris (5 × 4 = 20).</p>
  <div class="tw"><table><thead><tr><th>No. Ruang</th><th>Kelas Asal</th><th>Kapasitas (peserta)</th><th>Jumlah Meja</th><th>Kursi/Kolom</th><th>Tata Letak</th><th>Aktif</th><th></th></tr></thead><tbody>
  ${S.rv.map((r, i) => { const k = kolomInfo(r); return `<tr><td><input class="inp" style="width:84px" data-in="rv" data-i="${i}" data-f="no_ruang" value="${esc(r.no_ruang)}" aria-label="No ruang"></td><td><input class="inp" style="min-width:140px" data-in="rv" data-i="${i}" data-f="nama_ruang" value="${esc(r.nama_ruang)}" aria-label="Kelas asal"></td>
  <td><input class="inp" style="width:90px" type="number" min="1" max="200" data-in="rv" data-i="${i}" data-f="kapasitas" value="${esc(r.kapasitas)}"></td><td><input class="inp" style="width:80px" type="number" min="1" max="8" data-in="rv" data-i="${i}" data-f="meja_maks" value="${esc(r.meja_maks || 5)}" aria-label="Jumlah meja"></td><td><input class="inp" style="width:84px" type="number" min="1" max="10" data-in="rv" data-i="${i}" data-f="kursi_per_kolom" value="${esc(r.kursi_per_kolom)}"></td>
  <td class="help" id="rvk${i}">${k.meja} meja (${k.k} kolom) · maks ${k.meja * k.kpk}/jenjang</td><td><input type="checkbox" style="width:22px;height:22px" data-ch="rvA" data-i="${i}" ${r.aktif !== 'N' ? 'checked' : ''} aria-label="Aktif"></td>
  <td>${!r.id_ruang || !pakai[r.no_ruang] ? `<button class="btn ghost sm" data-act="rvDel" data-i="${i}" aria-label="Hapus">${ic('trash')}</button>` : ''}</td></tr>`; }).join('')}
  </tbody></table></div><div id="rvErr" class="err"></div>
  <div class="savebar"><span>${dirty ? 'Ada perubahan belum disimpan' : 'Semua tersimpan'}</span><span><button class="btn ghost sm" data-act="rvReset" ${dirty ? '' : 'disabled'}>Batal</button> <button class="btn sm" data-act="rvSave" ${dirty ? '' : 'disabled'}>Simpan Ruang</button></span></div></div>`;
};
INP.rv = el => { const r = S.rv[el.dataset.i]; r[el.dataset.f] = el.value; const k = kolomInfo(r), c = $('#rvk' + el.dataset.i); if (c) c.textContent = k.meja + ' meja (' + k.k + ' kolom) · maks ' + k.meja * k.kpk + '/jenjang'; S.ui.editing = true; };
INP.rvA = el => { S.rv[el.dataset.i].aktif = el.checked ? 'Y' : 'N'; render('ruang'); };
ACT.rvAdd = () => { rvInit(); const mx = Math.max(0, ...S.rv.map(r => Number(r.no_ruang) || 0)); S.rv.push({ id_ruang: '', no_ruang: pad(mx + 1), nama_ruang: '', kapasitas: '40', kursi_per_kolom: '4', aktif: 'Y', meja_maks: '5' }); render('ruang'); };
ACT.rvDel = el => { S.rv.splice(el.dataset.i, 1); render('ruang'); };
ACT.rvReset = () => { S.rv = null; S.ui.editing = false; render('ruang'); };
ACT.rvSave = () => {
  const seen = {}; for (const r of S.rv) { const n = String(r.no_ruang).trim(); if (!n) return $('#rvErr').textContent = 'Nomor ruang wajib diisi.'; if (!/^\d{1,2}$/.test(n) || Number(n) < 1) return $('#rvErr').textContent = 'Nomor ruang harus angka 1–99 (agar nomor tes 6 digit).'; if (seen[n]) return $('#rvErr').textContent = 'Nomor ruang ' + n + ' ganda.'; seen[n] = 1; if (!(Number(r.kapasitas) >= 1)) return $('#rvErr').textContent = 'Kapasitas ruang ' + n + ' tidak valid.'; }
  const payload = S.rv.map(r => ({ ...r, no_ruang: /^\d+$/.test(String(r.no_ruang).trim()) ? pad(String(r.no_ruang).trim()) : String(r.no_ruang).trim() }));
  D.ruang = payload; S.rv = null; S.ui.editing = false; buildIndex(); render('ruang'); toast('Ruang disimpan', 'ok');
  enqueue('ruang.simpan', { ruang: payload }, { label: 'Ruang', ok: d => { D.ruang = d.ruang; buildIndex(); } });
};


/* ============ PEMBAGIAN (matriks kelas × ruang) ============ */
const ruangAktifC = () => D.ruang.filter(r => r.aktif !== 'N').sort((a, b) => a.no_ruang - b.no_ruang);
const ruangAktif = ruangAktifC;
function mxInit() { if (S.mx) return; S.mx = {}; (D.alokasi || []).forEach(a => S.mx[a.kode_kelas + '|' + a.no_ruang] = Number(a.jumlah)); S.mxBase = JSON.stringify(S.mx); }
const mxKey = (k, r) => k + '|' + r;
const unitJ = r => petaKursi(r).filter(s => s.side === 'L').length;   // kursi maksimal untuk satu jenjang di ruang
function mxAlok() { return Object.keys(S.mx).filter(k => S.mx[k] > 0).map(k => { const [a, b] = k.split('|'); return { kode_kelas: a, no_ruang: b, jumlah: S.mx[k] }; }); }
VIEWS.pembagian = () => {
  mxInit(); const kl = kelasList(), rg = ruangAktif();
  if (!kl.length) return `<div class="card">${kosong('users', 'Belum ada peserta. Unggah data peserta lebih dulu di Data Master → Peserta.')}</div>`;
  const rk = S.ui.rk || '';
  const rows = []; Object.keys(IX.penR).sort().forEach(no => { const c = {}; IX.penR[no].forEach(x => { const p = IX.pm[x.id_peserta]; if (p) c[p.kode_kelas] = (c[p.kode_kelas] || 0) + 1; }); Object.keys(c).sort().forEach(k => { if (!rk || rk === k) rows.push([no, k, c[k]]); }); });
  return `<div class="card"><div class="card-h"><h3>Matriks Pembagian Kelas × Ruang</h3>
    <button class="btn ghost" data-act="mxAuto">${ic('shuffle')}Bagi Otomatis</button><button class="btn ghost" data-act="mxReset">Reset</button><button class="btn" id="mxSave" data-act="mxSave">${ic('check')}Simpan &amp; Susun Kursi</button></div>
    <div class="note" style="margin-bottom:12px">${ic('alert')}<div><b>Aturan pembagian</b><ul style="margin:4px 0 0 18px;padding:0"><li>Peserta dibagi <b>berurutan menurut absen</b>: ruang 1 mendapat absen awal, ruang berikutnya melanjutkan (mis. 1–20 di ruang 1, 21–40 di ruang 2).</li><li><b>Kolom 1+2 = satu meja</b>, kolom 3+4 meja berikutnya, dst. Satu meja <b>tidak boleh sejenjang</b> — jadi satu jenjang maksimal setengah kapasitas ruang.</li><li>Idealnya satu ruang berisi <b>2 kelas</b>; kelas ketiga hanya bila pembagian memang buntu (peringatan kuning, tetap bisa disimpan).</li></ul></div></div>
    <div class="tw"><table class="mx"><thead><tr><th class="rh">Kelas (jumlah)</th>${rg.map(r => `<th class="n" title="${esc(r.nama_ruang)}">R${esc(r.no_ruang)}<br><span style="font-weight:600;text-transform:none">${esc(r.nama_ruang || '—')} · ${esc(r.kapasitas)}<br>maks ${unitJ(r)}/jenjang</span></th>`).join('')}<th class="n">Terbagi</th></tr></thead>
    <tbody>${kl.map(k => `<tr><td class="rh"><b>${esc(k.kode_kelas)}</b> <span class="help">(${k.jumlah})</span></td>${rg.map(r => `<td class="n"><input type="number" inputmode="numeric" min="0" data-in="mx" data-k="${esc(k.kode_kelas)}" data-r="${esc(r.no_ruang)}" value="${S.mx[mxKey(k.kode_kelas, r.no_ruang)] || ''}" aria-label="${esc(k.kode_kelas)} di ruang ${esc(r.no_ruang)}"></td>`).join('')}<td class="n" data-rt="${esc(k.kode_kelas)}">0</td></tr>`).join('')}</tbody>
    <tfoot><tr><td class="rh">Terisi / kapasitas</td>${rg.map(r => `<td class="n" data-ct="${esc(r.no_ruang)}">0</td>`).join('')}<td></td></tr><tr><td class="rh">Sisa kursi</td>${rg.map(r => `<td class="n" data-cs="${esc(r.no_ruang)}">0</td>`).join('')}<td></td></tr><tr><td class="rh">Per jenjang</td>${rg.map(r => `<td class="n" data-cj="${esc(r.no_ruang)}" style="font-size:12px;white-space:normal">-</td>`).join('')}<td></td></tr></tfoot></table></div>
    <div id="mxErr" style="margin-top:14px"></div></div>
  <div class="card" style="margin-top:20px"><div class="card-h"><h3>Rekap Pembagian Ruang</h3><select class="inp" style="width:auto" data-ch="rk" aria-label="Filter kelas"><option value="">Semua kelas</option>${kl.map(k => `<option ${rk === k.kode_kelas ? 'selected' : ''}>${esc(k.kode_kelas)}</option>`).join('')}</select></div>
    ${rows.length ? `<div class="tw"><table><thead><tr><th>Ruang</th><th>Kelas</th><th class="n">Jumlah</th><th>Absen</th></tr></thead><tbody>${rows.map(r => { const ab = IX.penR[r[0]].map(x => IX.pm[x.id_peserta]).filter(p => p && p.kode_kelas === r[1]).map(p => Number(p.no_absen)).sort((a, b) => a - b); return `<tr><td>R${esc(r[0])}</td><td>${esc(r[1])}</td><td class="n">${r[2]}</td><td>${ab[0]}–${ab[ab.length - 1]}</td></tr>`; }).join('')}</tbody></table></div>` : kosong('list', 'Belum ada penempatan. Simpan matriks di atas.')}</div>`;
};
INP.rk = el => { S.ui.rk = el.value; render('pembagian'); };
function mxUpdate() {
  const v = validasiMatriks(kelasList(), ruangAktif(), mxAlok()); S.ui.editing = JSON.stringify(S.mx) !== S.mxBase;
  const badCol = {}, badRow = {}; v.errors.forEach(e => { if (e.no_ruang) badCol[e.no_ruang] = 1; if (e.kelas) badRow[e.kelas] = 1; });
  $$('.mx input').forEach(i => i.classList.toggle('bad', !!badCol[i.dataset.r] && Number(i.value) > 0));
  const sumK = {}, jen = {}; kelasList().forEach(k => sumK[k.kode_kelas] = 0); const jk = {}; kelasList().forEach(k => jk[k.kode_kelas] = k.jenjang);
  Object.keys(S.mx).forEach(key => { const [k, r] = key.split('|'), n = S.mx[key]; if (n > 0 && jk[k]) { sumK[k] += n; (jen[r] = jen[r] || {})[jk[k]] = (jen[r][jk[k]] || 0) + n; } });
  $$('[data-rt]').forEach(c => { const k = c.dataset.rt; c.textContent = sumK[k]; c.className = 'n ' + (badRow[k] ? 'bad-r' : 'ok-r'); });
  ruangAktif().forEach(r => { const no = r.no_ruang; $(`[data-ct="${no}"]`).textContent = v.isi[no] + '/' + r.kapasitas; const s = $(`[data-cs="${no}"]`); s.textContent = v.sisa[no]; s.className = 'n ' + (v.sisa[no] < 0 ? 'bad-c' : ''); const cj = $(`[data-cj="${no}"]`), U = unitJ(r); cj.innerHTML = Object.keys(jen[no] || {}).sort((a, b) => URUT_JENJANG[a] - URUT_JENJANG[b]).map(j => `<span class="${jen[no][j] > U ? 'bad-c' : ''}">${j}: ${jen[no][j]}/${U}</span>`).join('<br>') || '-'; });
  $('#mxErr').innerHTML = (v.errors.length ? `<div class="note bad">${ic('alert')}<div><b>${v.errors.length} masalah — belum bisa disimpan:</b><ul style="margin:6px 0 0 18px;padding:0">${v.errors.slice(0, 8).map(e => `<li>${esc(e.msg)}</li>`).join('')}</ul></div></div>` : `<div class="note ok">${ic('check')}<span>Matriks valid. Siap disimpan.</span></div>`)
    + (v.warnings.length ? `<div class="note" style="margin-top:8px">${ic('alert')}<div><b>Peringatan (tidak memblokir):</b><ul style="margin:4px 0 0 18px;padding:0">${v.warnings.slice(0, 6).map(e => `<li>${esc(e.msg)}</li>`).join('')}</ul></div></div>` : '');
  $('#mxSave').disabled = !!v.errors.length;
}
AFTER.pembagian = () => { if ($('.mx')) mxUpdate(); };
INP.mx = el => { const n = Math.max(0, parseInt(el.value, 10) || 0), k = mxKey(el.dataset.k, el.dataset.r); if (n) S.mx[k] = n; else delete S.mx[k]; mxUpdate(); };
ACT.mxReset = () => { S.mx = null; render('pembagian'); };
const mxNorm = l => JSON.stringify(l.map(a => a.kode_kelas + '|' + a.no_ruang + '|' + a.jumlah).sort());
ACT.mxAuto = async el => {
  const old = el.innerHTML; el.disabled = true; el.innerHTML = '<span class="spin" style="width:18px;height:18px;border-width:3px"></span>Menghitung…';
  const sebelum = mxNorm(mxAlok()); let r = null, sama = true;
  for (let i = 0; i < 4 && sama; i++) {   // setiap klik = alternatif baru; ulangi bila kebetulan sama dengan layar sekarang
    S.ui.mxSeed = (S.ui.mxSeed || 0) + 1; r = await rpc('alokasi.otomatis', { seed: S.ui.mxSeed }); if (!r.ok) break; sama = mxNorm(r.data.alokasi) === sebelum;
  }
  el.disabled = false; el.innerHTML = old; if (!r.ok) return toast(r.message, 'bad', 7000);
  if (sama) return toast('Tidak ditemukan susunan lain yang valid selain yang sekarang.', '', 5000);
  S.mx = {}; r.data.alokasi.forEach(a => S.mx[mxKey(a.kode_kelas, a.no_ruang)] = a.jumlah); S.mxBase = JSON.stringify({}); render('pembagian'); S.ui.editing = true;
  toast('Alternatif #' + S.ui.mxSeed + ': ' + r.data.catatan + (r.data.sempurna ? ' Tekan Bagi Otomatis lagi untuk alternatif lain.' : ''), r.data.sempurna ? 'ok' : 'bad', 7000);
};
ACT.mxSave = () => {
  const go2 = async () => {
    const b = $('#mxSave'); b.disabled = true; b.innerHTML = '<span class="spin" style="width:18px;height:18px;border-width:3px"></span>Menyimpan…';
    const r = await rpc('alokasi.simpan', { id_periode: D.id_periode, alokasi: mxAlok() });
    if (!r.ok) { toast(r.message, 'bad'); render('pembagian'); return; }
    D.alokasi = r.data.alokasi; D.penempatan = r.data.penempatan; S.mx = null; S.ui.editing = false; buildIndex(); render('pembagian');
    toast(`Tersimpan. ${r.data.penempatan.length} peserta ditempatkan berurutan absen.` + (r.data.kembar.length ? ` ⚠ ${r.data.kembar.length} nomor tes kembar.` : ''), r.data.kembar.length ? '' : 'ok', 4500);
  };
  if (D.penempatan.length) confirmBox('Simpan & susun ulang kursi?', 'Penempatan periode ini dibangun ulang dari matriks. Penukaran kursi manual akan hilang.', 'Simpan', go2); else go2();
};

/* ============ KURSI & DENAH ============ */
const kartuC = (no, p) => noKartu(no, p, IX.dm);
const nomorLama = () => D.penempatan.some(x => !/^\d{6}$/.test(x.no_kartu));
const bannerNomor = () => nomorLama() ? `<div class="note" style="margin-bottom:12px;align-items:center">${ic('alert')}<span><b>Nomor tes belum berformat 6 digit angka.</b> Hitung ulang agar kartu, denah, dan daftar hadir memakai format baru.</span><button class="btn sm" data-act="nomorHitung" style="margin-left:auto">Hitung Ulang Nomor Tes</button></div>` : '';
ACT.nomorHitung = async el => { el.disabled = true; const r = await rpc('kartu.hitungUlang', { id_periode: D.id_periode }); el.disabled = false; if (!r.ok) return toast(r.message, 'bad', 7000); D.penempatan = r.data.penempatan; buildIndex(); render(S.view); toast('Nomor tes dihitung ulang (6 digit)' + (r.data.kembar.length ? ` ⚠ ${r.data.kembar.length} nomor kembar` : ''), r.data.kembar.length ? '' : 'ok', 4500); };
const kembarC = () => { const c = {}; D.penempatan.forEach(x => c[x.no_kartu] = (c[x.no_kartu] || 0) + 1); return Object.keys(c).filter(k => c[k] > 1); };
function kursiRuang() { const ada = Object.keys(IX.penR).sort(); return S.ui.kr && IX.rm[S.ui.kr] ? S.ui.kr : (ada[0] || (D.ruang[0] || {}).no_ruang || ''); }
/** Kolom → meja: (1,2) (3,4) ... ; kembalikan daftar meja berisi nomor kolom. */
const mejaList = k => Array.from({ length: Math.ceil(k.k / 2) }, (_, m) => [2 * m + 1, 2 * m + 2].filter(c => c <= k.k));
const seatsKol = (k, c) => Array.from({ length: c === k.k ? k.last : k.kpk }, (_, i) => (c - 1) * k.kpk + i + 1);
function legendaRuang(no) { const c = {}; (IX.penR[no] || []).forEach(x => { const p = IX.pm[x.id_peserta]; if (p) { const e = c[p.kode_kelas] = c[p.kode_kelas] || { n: 0, j: p.jenjang }; e.n++; } }); return Object.keys(c).sort().map(k => ({ kode: k, n: c[k].n, j: c[k].j })); }
VIEWS.kursi = () => {
  const no = kursiRuang(), r = IX.rm[no];
  if (!r || !D.penempatan.length) return `<div class="card">${kosong('shuffle', 'Belum ada penempatan. Simpan matriks pembagian terlebih dahulu.')}</div>`;
  const k = kolomInfo(r), huni = IX.penR[no] || [], byK = {}; huni.forEach(x => byK[x.no_kursi] = x);
  const kem = kembarC(), kls = kelasList(), q = (S.ui.kq || '').toLowerCase(), kf = S.ui.kf || '', lg = legendaRuang(no);
  const tbl = D.penempatan.filter(x => { const p = IX.pm[x.id_peserta]; return p && (!kf || p.kode_kelas === kf) && (!q || p.nama.toLowerCase().includes(q) || x.no_kartu.toLowerCase().includes(q)); }).sort((a, b) => a.no_ruang - b.no_ruang || a.no_kursi - b.no_kursi);
  const seat = n => { const x = byK[n], p = x && IX.pm[x.id_peserta]; return x && p ? `<button class="kursi j-${esc(p.jenjang)} ${S.ui.pick === x.id_peserta ? 'pick' : ''}" data-act="ksPick" data-id="${esc(x.id_peserta)}" aria-label="Kursi ${n}, ${esc(p.nama)}, kelas ${esc(p.kode_kelas)}"><div class="no">${n}</div><div class="nm">${esc(p.nama)}</div><div class="kk">${esc(p.kode_kelas)} · Abs ${esc(p.no_absen)}</div><div class="kt">${esc(x.no_kartu)}</div></button>` : `<button class="kursi kosong" data-act="ksEmpty" data-n="${n}" aria-label="Kursi ${n} kosong"><div class="no">${n}</div><div class="kt">kosong</div></button>`; };
  return `${bannerNomor()}<div class="card"><div class="card-h"><h3>Denah Ruang</h3><select class="inp" style="width:auto" data-ch="kr" aria-label="Pilih ruang">${Object.keys(IX.penR).sort().map(n => `<option value="${esc(n)}" ${n === no ? 'selected' : ''}>Ruang ${esc(n)}${IX.rm[n] && IX.rm[n].nama_ruang ? ' — ' + esc(IX.rm[n].nama_ruang) : ''}</option>`).join('')}</select>
    <button class="btn ghost sm" data-act="nomorHitung">Hitung Ulang Nomor Tes</button><button class="btn ghost sm" data-act="ksSusunR">${ic('refresh')}Susun Ulang Ruang Ini</button><button class="btn ghost sm" data-act="ksSusunAll">Susun Ulang Semua</button></div>
    ${kem.length ? `<div class="note bad" style="margin-bottom:12px">${ic('alert')}<span><b>${kem.length} nomor tes kembar:</b> ${esc(kem.slice(0, 5).join(', '))}. Periksa nomor absen/kode kelas.</span></div>` : ''}
    <div class="leg" aria-label="Kelas di ruang ini">${lg.map(l => `<span class="pill j-${esc(l.j)}">${esc(l.kode)} · ${l.n}</span>`).join('')}</div>
    <p class="help" style="margin:8px 0 10px">${huni.length} dari ${k.kap} kursi terisi · ${k.meja} meja (${k.k} kolom × ${k.kpk} baris). <b>Kolom 1+2 = satu meja</b>, 3+4 meja berikutnya. Kursi urut absen, mengular depan→belakang. <b>Nomor tes 6 digit</b> = ruang(2) + jenjang(1: X=0, XI=1, XII=2) + kelas(1) + absen(2). ${S.ui.pick ? '<b>Pilih kursi tujuan</b> (peserta lain untuk menukar, atau kursi kosong untuk memindah).' : 'Ketuk peserta lalu ketuk kursi lain untuk menukar (ditolak bila satu meja jadi sejenjang).'}</p>
    <div class="front">DEPAN · PAPAN TULIS / MEJA PENGAWAS</div>
    <div class="denah">${mejaList(k).map((cols, m) => `<div class="meja"><h5>MEJA ${m + 1} · KOLOM ${cols.join('–')}</h5><div class="pair">${cols.map(c => `<div class="kol"><h4>KOLOM ${c}</h4>${seatsKol(k, c).map(seat).join('')}</div>`).join('')}</div></div>`).join('')}</div></div>
  <div class="card" style="margin-top:20px"><div class="card-h"><h3>Rekap Penempatan</h3></div><div class="toolbar"><input class="inp" data-in="kq" placeholder="Cari nama / nomor tes" value="${esc(S.ui.kq || '')}" aria-label="Cari"><select class="inp" data-ch="kf" aria-label="Filter kelas"><option value="">Semua kelas</option>${kls.map(x => `<option ${kf === x.kode_kelas ? 'selected' : ''}>${esc(x.kode_kelas)}</option>`).join('')}</select></div>
  <div id="klist">${listKursi(tbl)}</div></div>`;
};
const listKursi = t => `<div class="tw"><table><thead><tr><th>Ruang</th><th class="n">Kursi</th><th>No. Tes</th><th>Nama</th><th>Kelas</th><th class="n">Absen</th></tr></thead><tbody>${t.slice(0, 120).map(x => { const p = IX.pm[x.id_peserta]; return `<tr><td>R${esc(x.no_ruang)}</td><td class="n">${esc(x.no_kursi)}</td><td><span class="kbd">${esc(x.no_kartu)}</span></td><td>${esc(p.nama)}</td><td>${esc(p.kode_kelas)}</td><td class="n">${esc(p.no_absen)}</td></tr>`; }).join('')}</tbody></table></div>${t.length > 120 ? `<p class="help" style="margin-top:8px">Menampilkan 120 dari ${t.length}. Gunakan pencarian/filter.</p>` : ''}`;
INP.kr = el => { S.ui.kr = el.value; S.ui.pick = null; render('kursi'); };
INP.kf = el => { S.ui.kf = el.value; render('kursi'); };
INP.kq = el => { S.ui.kq = el.value; const q = el.value.toLowerCase(), kf = S.ui.kf || ''; $('#klist').innerHTML = listKursi(D.penempatan.filter(x => { const p = IX.pm[x.id_peserta]; return p && (!kf || p.kode_kelas === kf) && (!q || p.nama.toLowerCase().includes(q) || x.no_kartu.toLowerCase().includes(q)); }).sort((a, b) => a.no_ruang - b.no_ruang || a.no_kursi - b.no_kursi)); };
/** Simulasikan tukar/pindah; tolak bila ada meja sejenjang. */
function simTukar(idA, idB, noR, noK) {
  const sim = D.penempatan.map(x => ({ ...x })), a = sim.find(x => x.id_peserta === idA), b = idB && sim.find(x => x.id_peserta === idB), a0 = a.no_ruang;
  if (b) { const r = a.no_ruang, k = a.no_kursi; a.no_ruang = b.no_ruang; a.no_kursi = b.no_kursi; b.no_ruang = r; b.no_kursi = k; } else { a.no_ruang = noR; a.no_kursi = String(noK); }
  for (const no of new Set([a0, a.no_ruang, b && b.no_ruang])) { if (!no || !IX.rm[no]) continue; const rows = sim.filter(x => x.no_ruang === no).map(x => ({ no_kursi: x.no_kursi, jenjang: IX.pm[x.id_peserta].jenjang })); if (pelanggaranMeja(IX.rm[no], rows).length) return { ok: false, msg: 'Ditolak: satu meja tidak boleh berisi dua peserta sejenjang (ruang ' + no + ').' }; }
  return { ok: true };
}
function swapLocal(idA, idB, noR, noK) {
  const a = IX.pen[idA], b = idB ? IX.pen[idB] : null;
  if (b) { const r = a.no_ruang, k = a.no_kursi; a.no_ruang = b.no_ruang; a.no_kursi = b.no_kursi; b.no_ruang = r; b.no_kursi = k; b.no_kartu = kartuC(b.no_ruang, IX.pm[b.id_peserta]); }
  else { a.no_ruang = noR; a.no_kursi = String(noK); }
  a.no_kartu = kartuC(a.no_ruang, IX.pm[a.id_peserta]); buildIndex();
}
ACT.ksPick = el => {
  const id = el.dataset.id;
  if (!S.ui.pick) { S.ui.pick = id; return render('kursi'); }
  if (S.ui.pick === id) { S.ui.pick = null; return render('kursi'); }
  const a = S.ui.pick; S.ui.pick = null; const t = simTukar(a, id); if (!t.ok) { toast(t.msg, 'bad'); return render('kursi'); }
  swapLocal(a, id); render('kursi');
  enqueue('kursi.tukar', { id_periode: D.id_periode, id_a: a, id_b: id }, { label: 'Tukar kursi', ok: d => { D.penempatan = d.penempatan; buildIndex(); render('kursi'); } });
};
ACT.ksEmpty = el => {
  if (!S.ui.pick) return; const a = S.ui.pick, no = kursiRuang(); S.ui.pick = null; const t = simTukar(a, null, no, el.dataset.n); if (!t.ok) { toast(t.msg, 'bad'); return render('kursi'); }
  swapLocal(a, null, no, el.dataset.n); render('kursi');
  enqueue('kursi.tukar', { id_periode: D.id_periode, id_a: a, no_ruang: no, no_kursi: el.dataset.n }, { label: 'Pindah kursi', ok: d => { D.penempatan = d.penempatan; buildIndex(); render('kursi'); } });
};
ACT.ksSusunR = async el => { el.disabled = true; const r = await rpc('kursi.susunUlang', { id_periode: D.id_periode, no_ruang: kursiRuang() }); el.disabled = false; if (!r.ok) return toast(r.message, 'bad'); D.penempatan = r.data.penempatan; buildIndex(); render('kursi'); toast('Susunan ruang dikembalikan ke aturan (urut absen)', 'ok'); };
ACT.ksSusunAll = () => confirmBox('Susun ulang semua kursi?', 'Seluruh ruang disusun ulang dari matriks (urut absen). Penukaran manual akan hilang.', 'Susun Ulang', async () => { const r = await rpc('kursi.susunUlang', { id_periode: D.id_periode }); if (!r.ok) return toast(r.message, 'bad'); D.penempatan = r.data.penempatan; buildIndex(); render('kursi'); toast('Semua kursi disusun ulang', 'ok'); });

/* ============ CETAK PDF (di browser) ============ */
const DOKS = { hadir: 'Daftar Hadir', kartu: 'Kartu Tes', meja: 'Kartu Meja', denah: 'Denah Tempat Duduk', semua: 'Paket Lengkap (semua dokumen)' };
VIEWS.cetak = () => {
  const c = S.ui.cetak = Object.assign({ dok: 'hadir', ling: 'semua', ruang: '', kelas: '', sesi: '' }, S.ui.cetak || {});
  const ru = Object.keys(IX.penR).sort(), kl = kelasList(), sl = sesiUrut();
  if (!D.penempatan.length) return `<div class="card">${kosong('print', 'Belum ada penempatan. Simpan matriks pembagian terlebih dahulu.')}</div>`;
  return `${bannerNomor()}<div class="card"><div class="card-h"><h3>Cetak Dokumen Resmi</h3></div>
  <p class="help" style="margin-bottom:6px">PDF dibuat langsung di browser (cepat, tanpa beban server), berkop madrasah sesuai Pengaturan. Hasilnya diunduh sebagai file PDF.</p>
  <div class="row"><label class="field"><span>Dokumen</span><select class="inp" data-ch="cDok">${Object.keys(DOKS).map(k => `<option value="${k}" ${c.dok === k ? 'selected' : ''}>${DOKS[k]}</option>`).join('')}</select></label>
  <label class="field"><span>Lingkup</span><select class="inp" data-ch="cLing"><option value="semua" ${c.ling === 'semua' ? 'selected' : ''}>Semua ruang (massal)</option><option value="ruang" ${c.ling === 'ruang' ? 'selected' : ''}>Per ruang</option><option value="kelas" ${c.ling === 'kelas' ? 'selected' : ''}>Per kelas</option></select></label>
  ${c.ling === 'ruang' ? `<label class="field"><span>Ruang</span><select class="inp" data-ch="cRuang">${ru.map(n => `<option value="${esc(n)}" ${c.ruang === n ? 'selected' : ''}>Ruang ${esc(n)}</option>`).join('')}</select></label>` : ''}
  ${c.ling === 'kelas' ? `<label class="field"><span>Kelas</span><select class="inp" data-ch="cKelas">${kl.map(k => `<option ${c.kelas === k.kode_kelas ? 'selected' : ''}>${esc(k.kode_kelas)}</option>`).join('')}</select></label>` : ''}
  ${c.dok === 'hadir' || c.dok === 'semua' ? `<label class="field"><span>Sesi untuk daftar hadir</span><select class="inp" data-ch="cSesi"><option value="">— kosongkan (isi manual) —</option><option value="*" ${c.sesi === '*' ? 'selected' : ''}>SEMUA sesi (satu set per sesi, ditandatangani pengawas)</option>${sl.map(s => `<option value="${esc(s.id_sesi)}" ${c.sesi === s.id_sesi ? 'selected' : ''}>${esc(labelSesi(s))}</option>`).join('')}</select></label>
  <label class="field"><span>Pembagian lembar</span><select class="inp" data-ch="cPisah"><option value="1" ${c.pisah !== '0' ? 'selected' : ''}>Per kelas (1 lembar per kelas di ruang)</option><option value="0" ${c.pisah === '0' ? 'selected' : ''}>Satu lembar per ruang</option></select></label>` : ''}</div>
  <p class="help" style="margin-top:10px">Lingkup: ${cetakRuang().length} ruang · ${cetakRuang().reduce((t, n) => t + pesertaCetak(n).length, 0)} peserta.</p>
  <button class="btn" id="btnPdf" data-act="buatPdf" style="margin-top:14px">${ic('print')}Buat PDF</button></div>${cardTempelan()}`;
};
['cDok:dok', 'cLing:ling', 'cRuang:ruang', 'cKelas:kelas', 'cSesi:sesi', 'cPisah:pisah'].forEach(x => { const [n, f] = x.split(':'); INP[n] = el => { S.ui.cetak[f] = el.value; if (n === 'cLing' || n === 'cDok') { S.ui.cetak.ruang = S.ui.cetak.kelas = ''; } render('cetak'); }; });
function cetakRuang() {
  const c = S.ui.cetak, all = Object.keys(IX.penR).sort();
  if (c.ling === 'ruang') return [c.ruang || all[0]];
  if (c.ling === 'kelas') { const k = c.kelas || (kelasList()[0] || {}).kode_kelas; return all.filter(n => IX.penR[n].some(x => (IX.pm[x.id_peserta] || {}).kode_kelas === k)); }
  return all;
}
function pesertaCetak(no) { const c = S.ui.cetak; return (IX.penR[no] || []).filter(x => { const p = IX.pm[x.id_peserta]; return p && (c.ling !== 'kelas' || p.kode_kelas === (c.kelas || (kelasList()[0] || {}).kode_kelas)); }); }
function qrDraw(doc, text, x, y, size) { const q = qrcode(0, 'M'); q.addData(text); q.make(); const n = q.getModuleCount(), cs = size / n; doc.setFillColor(0, 0, 0); for (let r = 0; r < n; r++) for (let c = 0; c < n; c++) if (q.isDark(r, c)) doc.rect(x + c * cs, y + r * cs, cs + 0.02, cs + 0.02, 'F'); }
function kopPdf(doc, W, y) {
  const P = D.pengaturan || {}; let x = 14;
  if (D.logoData) { try { doc.addImage(D.logoData, /png/i.test(D.logoData.slice(0, 30)) ? 'PNG' : 'JPEG', 14, y, 20, 20); x = 38; } catch (e) { } }
  doc.setTextColor(0); doc.setFont('helvetica', 'bold'); doc.setFontSize(15); doc.text((P.nama_madrasah || 'MA TPYQ 2 M').toUpperCase(), x + (W - x - 14) / 2, y + 8, { align: 'center' });
  doc.setFont('helvetica', 'normal'); doc.setFontSize(9); const al = doc.splitTextToSize(P.alamat_madrasah || '', W - x - 14); doc.text(al, x + (W - x - 14) / 2, y + 14, { align: 'center' });
  doc.setLineWidth(.7); doc.line(14, y + 23, W - 14, y + 23); doc.setLineWidth(.2); doc.line(14, y + 24, W - 14, y + 24); return y + 30;
}
function ttdPdf(doc, W, y, pgw) {
  const P = D.pengaturan || {}; if (y > 255) { doc.addPage('a4', 'portrait'); y = 20; }
  doc.setFontSize(10); doc.setFont('helvetica', 'normal'); const kt = (P.kota ? P.kota + ', ' : '') + tglPanjang(todayStr()).split(', ')[1];
  doc.text(kt, W - 60, y, { align: 'center' }); doc.text(P.jabatan_penandatangan || 'Kepala Madrasah', W - 60, y + 5, { align: 'center' });
  doc.setFont('helvetica', 'bold'); doc.text(P.nama_penandatangan || '(................................)', W - 60, y + 28, { align: 'center' });
  if (pgw) { doc.setFont('helvetica', 'normal'); doc.text('Pengawas Ruang', 45, y + 5, { align: 'center' }); doc.setFont('helvetica', 'bold'); doc.text(pgw.trim() || '(................................)', 45, y + 28, { align: 'center' }); }
}
function halaman(doc, orient) { if (doc.__fresh) { doc.__fresh = false; return; } doc.addPage('a4', orient); }
const TINT = { X: [214, 244, 238], XI: [214, 232, 250], XII: [255, 228, 208] };
/** Daftar hadir: per sesi × ruang × kelas (satu lembar per kelas di ruang itu), ditandatangani pengawas sesi tsb. */
function hadirHalaman(doc, no, ps, ses, kelas) {
  const per = IX.per.nama || '', r = IX.rm[no] || {};
  halaman(doc, 'portrait'); let y = kopPdf(doc, 210, 10);
  doc.setTextColor(0); doc.setFont('helvetica', 'bold'); doc.setFontSize(12); doc.text('DAFTAR HADIR PESERTA ' + per.toUpperCase(), 105, y, { align: 'center' }); y += 7;
  doc.setFont('helvetica', 'normal'); doc.setFontSize(10);
  const jj = [...new Set(ps.map(x => IX.pm[x.id_peserta].jenjang))];
  doc.text('Ruang    : ' + no + (r.nama_ruang ? ' (' + r.nama_ruang + ')' : '') + (kelas ? '        Kelas : ' + kelas : ''), 14, y);
  if (ses) {
    doc.text('Sesi       : ' + (ses.label || '') + '   Hari/Tanggal: ' + tglPanjang(ses.tanggal) + '   Pukul: ' + ses.jam_mulai + '–' + ses.jam_selesai, 14, y + 5);
    doc.text(doc.splitTextToSize('Mapel     : ' + mapelSesi(ses.id_sesi, jj), 182), 14, y + 10); y += 15;
  } else { doc.text('Hari/Tanggal: ....................   Pukul: ..........   Mapel: ....................', 14, y + 5); y += 10; }
  doc.autoTable({ startY: y + 2, head: [['Kursi', 'No. Tes', 'Absen', 'Nama', 'Kelas', 'Tanda Tangan']], body: ps.map(x => { const p = IX.pm[x.id_peserta]; return [x.no_kursi, x.no_kartu, p.no_absen, p.nama, p.kode_kelas, '']; }), styles: { fontSize: 9, cellPadding: 1.6, minCellHeight: 7.5, lineColor: [120, 120, 120], lineWidth: .2, textColor: 20 }, headStyles: { fillColor: [15, 110, 102], textColor: 255 }, columnStyles: { 0: { cellWidth: 13, halign: 'center' }, 1: { cellWidth: 24 }, 2: { cellWidth: 13, halign: 'center' }, 4: { cellWidth: 22 }, 5: { cellWidth: 38 } }, margin: { left: 14, right: 14 } });
  let fy = doc.lastAutoTable.finalY + 8; if (fy > 245) { doc.addPage('a4', 'portrait'); fy = 20; }
  doc.setTextColor(0); doc.setFont('helvetica', 'normal'); doc.setFontSize(10);
  doc.text('Jumlah peserta: ' + ps.length, 14, fy); doc.text('Hadir: ........   Sakit: ........   Izin: ........   Alfa: ........', 14, fy + 7);
  const P = D.pengaturan || {}, kt = (P.kota ? P.kota + ', ' : '') + (ses ? tglPanjang(ses.tanggal) : '..........................').replace(/^[^,]+, /, '');
  doc.text(kt, 150, fy, { align: 'center' }); doc.text('Pengawas Ruang ' + no, 150, fy + 5, { align: 'center' });
  doc.setFont('helvetica', 'bold'); doc.text('(................................)', 150, fy + 28, { align: 'center' });
  doc.setDrawColor(0); doc.setLineWidth(.2); doc.line(125, fy + 29.5, 175, fy + 29.5);
}
function bHadir(doc, ru, c) {
  const sesList = c.sesi === '*' ? sesiUrut() : c.sesi && IX.sm[c.sesi] ? [IX.sm[c.sesi]] : [null], pisah = c.pisah !== '0';
  sesList.forEach(ses => {
    const adaMapel = ses && D.mapel.some(m => m.id_sesi === ses.id_sesi);
    ru.forEach(no => {
      const ps = pesertaCetak(no).slice(); if (!ps.length) return;
      if (!pisah) { if (!adaMapel || ps.some(x => D.mapel.some(m => m.id_sesi === ses.id_sesi && m.jenjang === IX.pm[x.id_peserta].jenjang))) hadirHalaman(doc, no, ps, ses, ''); return; }
      const g = {}; ps.forEach(x => (g[IX.pm[x.id_peserta].kode_kelas] = g[IX.pm[x.id_peserta].kode_kelas] || []).push(x));
      Object.keys(g).sort().forEach(k => {
        const jn = IX.pm[g[k][0].id_peserta].jenjang; if (adaMapel && !D.mapel.some(m => m.id_sesi === ses.id_sesi && m.jenjang === jn)) return;   // sesi ini tidak untuk jenjang tsb
        hadirHalaman(doc, no, g[k].sort((a, b) => Number(IX.pm[a.id_peserta].no_absen) - Number(IX.pm[b.id_peserta].no_absen)), ses, k);
      });
    });
  });
  if (doc.__fresh) throw new Error('Tidak ada halaman daftar hadir (cek jadwal mapel per jenjang pada sesi yang dipilih).');
}
async function bKartu(doc, ru) {
  await lib('qr'); const per = IX.per.nama || '', P = D.pengaturan || {}, all = []; ru.forEach(no => pesertaCetak(no).forEach(x => all.push(x)));
  all.forEach((x, i) => {
    if (i % 8 === 0) halaman(doc, 'portrait'); const j = i % 8, cx = 10 + (j % 2) * 95, cy = 12 + Math.floor(j / 2) * 68, p = IX.pm[x.id_peserta];
    doc.setDrawColor(90); doc.setLineWidth(.3); doc.setLineDashPattern([1.5, 1.5], 0); doc.rect(cx, cy, 95, 64); doc.setLineDashPattern([], 0);
    doc.setFillColor(15, 110, 102); doc.rect(cx, cy, 95, 11, 'F'); doc.setTextColor(255); doc.setFont('helvetica', 'bold'); doc.setFontSize(9); doc.text((P.nama_madrasah || 'MA TPYQ 2 M').toUpperCase(), cx + 4, cy + 5); doc.setFont('helvetica', 'normal'); doc.setFontSize(7.5); doc.text('KARTU PESERTA ' + per.toUpperCase(), cx + 4, cy + 9);
    doc.setTextColor(0); doc.setFont('helvetica', 'bold'); doc.setFontSize(11); doc.text(doc.splitTextToSize(p.nama, 58).slice(0, 2), cx + 4, cy + 19);
    doc.setFont('helvetica', 'normal'); doc.setFontSize(9); doc.text('Kelas : ' + p.kode_kelas + '   Absen : ' + p.no_absen, cx + 4, cy + 32); doc.text('Ruang : ' + x.no_ruang + '    Kursi : ' + x.no_kursi, cx + 4, cy + 38);
    doc.setFont('helvetica', 'bold'); doc.setFontSize(28); doc.text(x.no_kartu, cx + 4, cy + 53); qrDraw(doc, 'SIMA|' + D.id_periode + '|' + x.no_kartu, cx + 68, cy + 16, 22);
    doc.setFont('helvetica', 'normal'); doc.setFontSize(6.5); doc.text('Tunjukkan kartu ini kepada pengawas', cx + 4, cy + 60);
  });
}
function bMeja(doc, ru) {
  const all = []; ru.forEach(no => pesertaCetak(no).forEach(x => all.push(x)));
  all.forEach((x, i) => {
    if (i % 21 === 0) halaman(doc, 'portrait'); const j = i % 21, cx = 10 + (j % 3) * 63.4, cy = 12 + Math.floor(j / 3) * 39, p = IX.pm[x.id_peserta], mid = cx + 31.7;
    doc.setDrawColor(90); doc.setLineWidth(.3); doc.setLineDashPattern([1.5, 1.5], 0); doc.rect(cx, cy, 63.4, 38); doc.setLineDashPattern([], 0);
    doc.setTextColor(0); doc.setFont('helvetica', 'bold'); const nm = doc.splitTextToSize(p.nama, 57).slice(0, 2); doc.setFontSize(nm.length > 1 ? 8.5 : 10); doc.text(nm, mid, cy + 6, { align: 'center' });
    doc.setTextColor(15, 110, 102); doc.setFontSize(34); doc.text(x.no_kartu, mid, cy + (nm.length > 1 ? 25 : 23), { align: 'center' });   // NOMOR TES: elemen terbesar
    doc.setTextColor(0); doc.setFontSize(9); doc.text('Ruang ' + x.no_ruang, cx + 4, cy + 34); doc.text(p.kode_kelas, mid, cy + 34, { align: 'center' }); doc.text('Kursi ' + x.no_kursi, cx + 59.4, cy + 34, { align: 'right' });
  });
}
function fitSize(doc, txt, maxW, size, min) { let s = size; doc.setFontSize(s); while (s > min && doc.getTextWidth(txt) > maxW) { s -= 0.3; doc.setFontSize(s); } return s; }
function bDenah(doc, ru) {
  const per = IX.per.nama || '';
  ru.forEach(no => {
    halaman(doc, 'landscape'); const r = IX.rm[no], k = kolomInfo(r), huni = IX.penR[no] || [], y0 = kopPdf(doc, 297, 8), byK = {}; huni.forEach(x => byK[x.no_kursi] = x);
    const maxKol = Math.max(2, ...huni.map(x => Math.ceil(x.no_kursi / k.kpk))), mj = mejaList(k).slice(0, Math.min(k.meja, Math.ceil(maxKol / 2))), nCol = mj.reduce((t, x) => t + x.length, 0), gap = 3, mg = 10;
    doc.setFont('helvetica', 'bold'); doc.setFontSize(13); doc.setTextColor(0); doc.text('DENAH TEMPAT DUDUK — RUANG ' + no + ' (' + huni.length + ' PESERTA) — ' + per.toUpperCase(), 148.5, y0, { align: 'center' });
    if (r.nama_ruang) { doc.setFont('helvetica', 'normal'); doc.setFontSize(9.5); doc.text(r.nama_ruang, 148.5, y0 + 4.6, { align: 'center' }); }
    doc.setFillColor(230, 230, 220); doc.setDrawColor(90); doc.setLineWidth(.3); doc.rect(98.5, y0 + 7, 100, 7, 'FD'); doc.setFont('helvetica', 'bold'); doc.setFontSize(9); doc.text('MEJA PENGAWAS / PAPAN TULIS', 148.5, y0 + 11.7, { align: 'center' });
    const gy = y0 + 22, ch = Math.min(32, (197 - gy) / k.kpk), cw = Math.min(30, (297 - 2 * mg - (mj.length - 1) * gap) / nCol), tot = cw * nCol + (mj.length - 1) * gap, ox = (297 - tot) / 2;
    let colIdx = 0;
    mj.forEach((cols, m) => {
      const x0 = ox + colIdx * cw + m * gap; colIdx += cols.length;
      doc.setFont('helvetica', 'bold'); doc.setFontSize(10); doc.setTextColor(0); doc.text('MEJA ' + (m + 1), x0 + cw * cols.length / 2, gy - 2, { align: 'center' });
      cols.forEach((c, ci) => seatsKol(k, c).forEach((n, rw) => {
        const x = byK[n], p = x && IX.pm[x.id_peserta], cx = x0 + ci * cw, cy = gy + rw * ch;
        if (p) { doc.setFillColor.apply(doc, TINT[p.jenjang] || [240, 240, 240]); doc.rect(cx, cy, cw, ch, 'F'); }
        doc.setDrawColor(110); doc.setLineWidth(.2); doc.rect(cx, cy, cw, ch);
        doc.setFont('helvetica', 'bold'); doc.setFontSize(11); doc.setTextColor(15, 110, 102); doc.text(String(n), cx + 1.8, cy + 5);
        doc.setTextColor(0);
        if (p) {
          doc.setFontSize(6.6); doc.text(doc.splitTextToSize(p.nama, cw - 3.2).slice(0, 3), cx + 1.8, cy + 9.4, { lineHeightFactor: 1.05 });
          fitSize(doc, p.kode_kelas, cw - 3.2, 8, 6); doc.text(p.kode_kelas, cx + 1.8, cy + ch - 10.6);
          fitSize(doc, x.no_kartu, cw - 3.2, 13, 7); doc.text(x.no_kartu, cx + 1.8, cy + ch - 3.8);
        }
      }));
      doc.setDrawColor(0); doc.setLineWidth(.8); doc.rect(x0, gy, cw * cols.length, ch * k.kpk);
    });
    const lg = legendaRuang(no); doc.setFont('helvetica', 'normal'); doc.setFontSize(7.5); doc.setTextColor(60);
    doc.text('Kelas di ruang ini: ' + lg.map(l => l.kode + ' (' + l.n + ')').join('  ·  ') + '   |   Kolom 1+2 = satu meja; kursi urut absen, mengular dari depan ke belakang.', mg, 204);
  });
}
ACT.buatPdf = async el => {
  el.disabled = true; const old = el.innerHTML; el.innerHTML = '<span class="spin" style="width:18px;height:18px;border-width:3px"></span>Membuat PDF…';
  try {
    await libPdf(); const { jsPDF } = window.jspdf, c = S.ui.cetak, ru = cetakRuang();
    if (!ru.length) throw new Error('Tidak ada ruang untuk dicetak.');
    const orient = c.dok === 'denah' ? 'landscape' : 'portrait', doc = new jsPDF({ unit: 'mm', format: 'a4', orientation: orient }); doc.__fresh = true;
    if (c.dok === 'hadir' || c.dok === 'semua') bHadir(doc, ru, c);
    if (c.dok === 'kartu' || c.dok === 'semua') await bKartu(doc, ru);
    if (c.dok === 'meja' || c.dok === 'semua') bMeja(doc, ru);
    if (c.dok === 'denah' || c.dok === 'semua') bDenah(doc, ru);
    const nama = { hadir: 'daftar-hadir', kartu: 'kartu-tes', meja: 'kartu-meja', denah: 'denah-tempat-duduk', semua: 'paket-administrasi-tes' }[c.dok] + '.pdf', n = doc.getNumberOfPages();
    let url = ''; try { url = URL.createObjectURL(doc.output('blob')); } catch (e) { }
    S.pdf = { doc, url, nama };
    modal({ title: 'PDF siap', sticky: true, body: `<div class="note ok">${ic('check')}<span><b>${esc(DOKS[c.dok])}</b> berhasil dibuat — ${n} halaman, ${ru.length} ruang.</span></div><p class="help" style="margin-top:12px">Tekan <b>Unduh PDF</b>, lalu cetak dari file tersebut. Pratinjau di dalam halaman sering diblokir browser pada aplikasi Apps Script, jadi unduh adalah cara yang paling andal.</p>`, foot: `<button class="btn ghost" data-act="closeModal">Tutup</button>${url ? `<button class="btn ghost" data-act="pdfOpen">Buka di tab baru</button>` : ''}<button class="btn" data-act="pdfDl">${ic('down')}Unduh PDF</button>` });
  } catch (e) { toast('Gagal membuat PDF: ' + (e && e.message || e), 'bad', 8000); }
  el.disabled = false; el.innerHTML = old;
};
ACT.pdfDl = () => { if (S.pdf) { try { S.pdf.doc.save(S.pdf.nama); } catch (e) { toast('Unduhan diblokir browser: ' + e.message, 'bad'); } } };
ACT.pdfOpen = () => { if (S.pdf && S.pdf.url) { const w = window.open(S.pdf.url, '_blank'); if (!w) toast('Tab baru diblokir. Gunakan Unduh PDF.', 'bad'); } };

/* ============ TEMPELAN SOAL (2 tempelan per lembar A4) ============ */
/** Susun data tempelan: per sesi (urut waktu) × ruang yang punya tes. Jenjang tanpa tes / berjumlah 0 disembunyikan. */
function tempelanData(c) {
  const sl = sesiUrut().filter(s => c.ling === 'semua' || (c.ling === 'hari' && s.tanggal === c.hari) || (c.ling === 'sesi' && s.id_sesi === c.sesi));
  const ruang = Object.keys(IX.penR).sort((a, b) => String(a).localeCompare(String(b), undefined, { numeric: true })), out = [];
  const mnt = t => { const m = /^(\d+):(\d+)/.exec(String(t || '')); return m ? (+m[1]) * 60 + (+m[2]) : null; };
  sl.forEach((s, si) => {
    const mj = {}; (D.mapel || []).forEach(m => { if (m.id_sesi === s.id_sesi && String(m.mapel || '').trim()) mj[m.jenjang] = String(m.mapel).trim(); });
    const a = mnt(s.jam_mulai), b = mnt(s.jam_selesai), dur = a != null && b != null && b > a ? b - a : null;
    const ordinal = sesiUrut().filter(x => x.tanggal === s.tanggal).findIndex(x => x.id_sesi === s.id_sesi) + 1;
    ruang.forEach(no => {
      if (!ruangButuh(s.id_sesi, no)) return;
      const cnt = {}, kls = {};
      (IX.penR[no] || []).forEach(x => { const p = IX.pm[x.id_peserta]; if (!p || !mj[p.jenjang]) return; cnt[p.jenjang] = (cnt[p.jenjang] || 0) + 1; const k = kls[p.jenjang] = kls[p.jenjang] || {}; k[p.kode_kelas] = (k[p.kode_kelas] || 0) + 1; });
      const jj = Object.keys(cnt).filter(j => cnt[j] > 0).sort((x, y) => (URUT_JENJANG[x] || 9) - (URUT_JENJANG[y] || 9));
      if (!jj.length) return;
      const pg = (D.jp.find(j => j.id_sesi === s.id_sesi && j.no_ruang === no) || {}).id_pengawas, u = pg && D.pengguna.find(x => x.id_user === pg);
      const sama = jj.every(j => mj[j] === mj[jj[0]]);
      out.push({
        no, ruang: String(no), sesi: s, total: jj.reduce((t, j) => t + cnt[j], 0),
        jenjang: jj.map(j => ({ j, n: cnt[j], mapel: mj[j], kelas: /\//.test(mj[j]) ? Object.keys(kls[j]).sort().map(k => ({ k, n: kls[j][k] })) : null })),
        mapelSama: sama ? mj[jj[0]] : '', dur, ke: ordinal, pengawas: u ? u.nama : ''
      });
    });
  });
  return out;
}
function tempelanLingkup() {
  const c = S.ui.tmp = Object.assign({ ling: 'semua', hari: '', sesi: '' }, S.ui.tmp || {}), sl = sesiUrut(), hari = [...new Set(sl.map(s => s.tanggal))];
  if (!c.hari || !hari.includes(c.hari)) c.hari = hari[0] || ''; if (!c.sesi || !sl.some(s => s.id_sesi === c.sesi)) c.sesi = (sl[0] || {}).id_sesi || '';
  return c;
}
function cardTempelan() {
  const c = tempelanLingkup(), sl = sesiUrut(), hari = [...new Set(sl.map(s => s.tanggal))];
  if (!sl.length) return `<div class="card" style="margin-top:16px"><div class="card-h"><h3>Tempelan Soal</h3></div><p class="help">Belum ada sesi. Isi dulu di menu Sesi &amp; Mapel.</p></div>`;
  const n = tempelanData(c).length;
  return `<div class="card" style="margin-top:16px"><div class="card-h"><h3>Tempelan Soal (untuk map/amplop soal)</h3></div>
  <p class="help" style="margin-bottom:6px">Satu tempelan per ruang per sesi, <b>2 tempelan per lembar A4</b>. Jumlah &amp; mapel diambil dari penempatan peserta dan isian Sesi &amp; Mapel; jenjang yang tidak ujian (jumlah 0) disembunyikan; pengawas dari plotting yang tersimpan.</p>
  <div class="row"><label class="field"><span>Cetak</span><select class="inp" data-ch="tLing"><option value="semua" ${c.ling === 'semua' ? 'selected' : ''}>Seluruhnya (semua sesi)</option><option value="hari" ${c.ling === 'hari' ? 'selected' : ''}>Per hari</option><option value="sesi" ${c.ling === 'sesi' ? 'selected' : ''}>Per sesi</option></select></label>
  ${c.ling === 'hari' ? `<label class="field"><span>Hari</span><select class="inp" data-ch="tHari">${hari.map(h => `<option value="${esc(h)}" ${c.hari === h ? 'selected' : ''}>${esc(tglPanjang(h))}</option>`).join('')}</select></label>` : ''}
  ${c.ling === 'sesi' ? `<label class="field"><span>Sesi</span><select class="inp" data-ch="tSesi">${sl.map(s => `<option value="${esc(s.id_sesi)}" ${c.sesi === s.id_sesi ? 'selected' : ''}>${esc(labelSesi(s))}</option>`).join('')}</select></label>` : ''}</div>
  <p class="help" style="margin-top:10px">${n} tempelan · ${Math.ceil(n / 2)} lembar.</p>
  <button class="btn" data-act="tempelanPdf" style="margin-top:12px" ${n ? '' : 'disabled'}>${ic('print')}Buat PDF Tempelan</button></div>`;
}
['tLing:ling', 'tHari:hari', 'tSesi:sesi'].forEach(x => { const [n, f] = x.split(':'); INP[n] = el => { S.ui.tmp = S.ui.tmp || {}; S.ui.tmp[f] = el.value; render('cetak'); }; });
function tempelanGambar(doc, y0, t) {
  const P = D.pengaturan || {}, per = IX.per || {}, W = 210, X = 12, BW = W - 24, BH = 134, LW = 40;
  doc.setDrawColor(0); doc.setLineWidth(.6); doc.rect(X, y0, BW, BH);
  let tx = W / 2;
  if (D.logoData) { try { doc.addImage(D.logoData, /png/i.test(D.logoData.slice(0, 30)) ? 'PNG' : 'JPEG', X + 4, y0 + 4, 18, 18); } catch (e) { } }
  doc.setTextColor(0); doc.setFont('helvetica', 'bold'); doc.setFontSize(17); doc.text(String(per.nama || 'ASESMEN').toUpperCase(), tx, y0 + 10, { align: 'center' });
  doc.setFontSize(11.5); doc.text(String(P.nama_madrasah || '').toUpperCase(), tx, y0 + 16.5, { align: 'center' });
  doc.setFontSize(10.5); doc.text('TAHUN AJARAN ' + (per.tahun_ajaran || ''), tx, y0 + 22.5, { align: 'center' });
  doc.setLineWidth(.5); doc.line(X, y0 + 26, X + BW, y0 + 26);
  const jmlLines = [t.jenjang.map(j => 'Kelas ' + j.j + ' = ' + j.n).join('     ')].concat(t.jenjang.filter(j => j.kelas).map(j => j.j + ':  ' + j.kelas.map(k => k.k + ' = ' + k.n).join('   ')));
  const mapelBaris = t.mapelSama ? [{ l: '', v: t.mapelSama }] : t.jenjang.map(j => ({ l: 'Kelas ' + j.j + ': ', v: j.mapel }));
  const mapelWrapped = []; doc.setFont('helvetica', 'bold'); doc.setFontSize(12.5);
  mapelBaris.forEach(b => { doc.splitTextToSize(b.l + b.v, BW - LW - 8).forEach(x => mapelWrapped.push(x)); });
  const dur = t.dur ? ' (' + t.dur + ' Menit)' : '', sesiTxt = (t.sesi.label || 'Sesi') + (t.sesi.jam_mulai ? '' : '');
  const rows = [
    { l: 'RUANG', h: 13, f: y => { doc.setFont('helvetica', 'bold'); doc.setFontSize(20); doc.text(String(t.ruang), X + LW + 4, y + 9.5); } },
    { l: 'JUMLAH', h: 11 + jmlLines.length * 5.2, f: y => { doc.setFont('helvetica', 'bold'); doc.setFontSize(16); doc.text(t.total + ' peserta', X + LW + 4, y + 8); doc.setFontSize(11); jmlLines.forEach((s, i) => { doc.setFont('helvetica', i ? 'normal' : 'bold'); doc.text(s, X + LW + 4, y + 14 + i * 5.2); }); } },
    { l: 'WAKTU', h: 11, f: y => { doc.setFont('helvetica', 'bold'); doc.setFontSize(13); doc.text((t.sesi.jam_mulai || '') + ' - ' + (t.sesi.jam_selesai || '') + dur, X + LW + 4, y + 7.5); } },
    { l: 'HARI', h: 11, f: y => { doc.setFont('helvetica', 'bold'); doc.setFontSize(13); doc.text(tglPanjang(t.sesi.tanggal), X + LW + 4, y + 7.5); } },
    { l: 'MAPEL', h: 7 + mapelWrapped.length * 5.8, f: y => { doc.setFont('helvetica', 'bold'); doc.setFontSize(12.5); mapelWrapped.forEach((s, i) => doc.text(s, X + LW + 4, y + 7 + i * 5.8)); } },
    { l: 'PENGAWAS', h: 11, f: y => { doc.setFont('helvetica', 'bold'); doc.setFontSize(12.5); doc.text(doc.splitTextToSize(t.pengawas || '-', BW - LW - 8)[0], X + LW + 4, y + 7.5); } },
    { l: 'SESI', h: 11, f: y => { doc.setFont('helvetica', 'bold'); doc.setFontSize(12.5); doc.text(sesiTxt, X + LW + 4, y + 7.5); } }
  ];
  let y = y0 + 26; const avail = y0 + BH - y, need = rows.reduce((s, r) => s + r.h, 0), k = Math.min(avail / need, 1.5);
  rows.forEach(r => {
    const h = r.h * k; doc.setLineWidth(.3); doc.line(X, y, X + BW, y); doc.line(X + LW, y, X + LW, y + h);
    doc.setFont('helvetica', 'bold'); doc.setFontSize(11); doc.text(r.l, X + 4, y + Math.min(h / 2 + 1.6, 8)); r.f(y); y += h;
  });
  doc.setLineWidth(.3); doc.line(X, y, X + BW, y);
}
ACT.tempelanPdf = async el => {
  el.disabled = true; const old = el.innerHTML; el.innerHTML = '<span class="spin" style="width:18px;height:18px;border-width:3px"></span>Membuat PDF…';
  try {
    await libPdf(); const { jsPDF } = window.jspdf, data = tempelanData(tempelanLingkup());
    if (!data.length) throw new Error('Tidak ada tempelan untuk lingkup ini.');
    const doc = new jsPDF({ unit: 'mm', format: 'a4', orientation: 'portrait' });
    data.forEach((t, i) => {
      if (i && i % 2 === 0) doc.addPage('a4', 'portrait');
      const y0 = i % 2 === 0 ? 10 : 153;
      tempelanGambar(doc, y0, t);
      if (i % 2 === 0) { doc.setLineDash([2, 2], 0); doc.setLineWidth(.2); doc.setDrawColor(120); doc.line(5, 148.5, 205, 148.5); doc.setLineDash([], 0); doc.setDrawColor(0); }
    });
    const n = doc.getNumberOfPages(); let url = ''; try { url = URL.createObjectURL(doc.output('blob')); } catch (e) { }
    S.pdf = { doc, url, nama: 'tempelan-soal.pdf' };
    modal({ title: 'PDF siap', sticky: true, body: `<div class="note ok">${ic('check')}<span><b>Tempelan Soal</b> berhasil dibuat — ${data.length} tempelan, ${n} halaman (2 per lembar).</span></div><p class="help" style="margin-top:12px">Tekan <b>Unduh PDF</b>, lalu cetak dari file tersebut dengan ukuran A4 skala 100%.</p>`, foot: `<button class="btn ghost" data-act="closeModal">Tutup</button>${url ? `<button class="btn ghost" data-act="pdfOpen">Buka di tab baru</button>` : ''}<button class="btn" data-act="pdfDl">${ic('down')}Unduh PDF</button>` });
  } catch (e) { toast('Gagal membuat PDF: ' + (e && e.message || e), 'bad', 8000); }
  el.disabled = false; el.innerHTML = old;
};


/* ============ JADWAL TES (admin) ============ */
function jdInit() { if (!S.jd) { S.jd = JSON.parse(JSON.stringify({ sesi: sesiUrut(), mapel: D.mapel, jp: D.jp })); S.jdBase = JSON.stringify({ sesi: S.jd.sesi, mapel: S.jd.mapel }); } }
const pgwList = () => (D.pengguna || []).filter(u => (u.peran === 'Pengawas' || (u.peran === 'Waka Kurikulum' && u.juga_pengawas === 'Y')) && u.aktif === 'Y');
document.addEventListener('toggle', e => { if (e.target.matches && e.target.matches('details.sesi')) (S.ui.jOpen = S.ui.jOpen || {})[e.target.dataset.id] = e.target.open; }, true);
VIEWS.jadwal = () => {
  jdInit(); const J = S.jd, dirty = JSON.stringify({ sesi: J.sesi, mapel: J.mapel }) !== S.jdBase; S.ui.editing = dirty; const op = S.ui.jOpen || {};
  return `<div class="card"><div class="card-h"><h3>Sesi & Mapel</h3><button class="btn ghost sm" data-act="jdGen">${ic('cal')}Buat dari Template</button><button class="btn ghost sm" data-act="jdTpl">${ic('down')}Template Excel</button><button class="btn ghost sm" data-act="jdFile">${ic('up')}Unggah Jadwal</button><button class="btn" data-act="jsAdd">${ic('plus')}Tambah Sesi</button></div><input type="file" id="fj" accept=".xlsx,.xls,.csv" hidden>
  <p class="help" style="margin-bottom:12px">Satu sesi bisa berisi mata pelajaran berbeda per jenjang. Jadwal ini tampil juga di halaman depan (tanpa login).</p>
  <div class="note ok" style="margin-bottom:14px">${ic('users')}<span>Plotting pengawas per ruang kini ada di menu <b>Jadwal Tes → Pengawas Ruang</b> (otomatis, tanpa bentrok, dengan pengecualian guru). <button class="btn ghost sm" data-act="go" data-v="pawas" style="margin-left:8px">Buka</button></span></div>
  ${J.sesi.length ? J.sesi.map((s, n) => { const terkirim = D.laporan.filter(l => l.id_sesi === s.id_sesi).length;
    return `<details class="sesi" data-id="${esc(s.id_sesi)}" ${op[s.id_sesi] ? 'open' : ''}><summary>${ic('cal')}<span>${esc(s.label || 'Sesi ' + (n + 1))} · ${esc(tglKK(s.tanggal))} · ${esc(s.jam_mulai)}–${esc(s.jam_selesai)}</span>${terkirim ? pill('H', terkirim + ' laporan') : ''}</summary>
    <div class="sesi-b"><div class="row"><label class="field"><span>Label</span><input class="inp" data-in="js" data-s="${esc(s.id_sesi)}" data-f="label" value="${esc(s.label)}"></label><label class="field"><span>Tanggal</span><input class="inp" type="date" data-in="js" data-s="${esc(s.id_sesi)}" data-f="tanggal" value="${esc(s.tanggal)}"></label><label class="field"><span>Mulai</span><input class="inp" type="time" data-in="js" data-s="${esc(s.id_sesi)}" data-f="jam_mulai" value="${esc(s.jam_mulai)}"></label><label class="field"><span>Selesai</span><input class="inp" type="time" data-in="js" data-s="${esc(s.id_sesi)}" data-f="jam_selesai" value="${esc(s.jam_selesai)}"></label></div>
    <h4 style="margin:18px 0 2px">Mata pelajaran per jenjang</h4><p class="help" style="margin-bottom:8px">Kosongkan kolom jenjang yang <b>tidak ada tes</b> pada sesi ini (mis. hanya kelas X yang tes). Ruang yang semua penghuninya jenjang kosong tidak memerlukan pengawas dan tidak ikut laporan.</p><div class="row">${['X', 'XI', 'XII'].map(j => { const m = J.mapel.find(x => x.id_sesi === s.id_sesi && x.jenjang === j); return `<label class="field"><span>Kelas ${j}</span><input class="inp" data-in="jm" data-s="${esc(s.id_sesi)}" data-j="${j}" value="${esc(m ? m.mapel : '')}" placeholder="Kosong = tidak ada tes">${m && m.mapel ? `<button type="button" class="btn ghost sm" data-act="jmClr" data-s="${esc(s.id_sesi)}" data-j="${j}" style="margin-top:6px">${ic('x')}Kosongkan ${j}</button>` : ''}</label>`; }).join('')}</div>
    <div style="display:flex;gap:8px;margin-top:16px;flex-wrap:wrap"><button class="btn ghost sm" data-act="jsKosong" data-s="${esc(s.id_sesi)}">${ic('x')}Kosongkan semua mapel</button><button class="btn ghost sm" data-act="jsDel" data-s="${esc(s.id_sesi)}">${ic('trash')}Hapus sesi</button></div></div></details>`; }).join('') : kosong('cal', 'Belum ada sesi. Ketuk “Tambah Sesi” atau “Buat dari Template”.')}
  <div class="savebar"><span>${dirty ? 'Ada perubahan belum disimpan' : 'Semua tersimpan'}</span><span><button class="btn ghost sm" data-act="jsReset" ${dirty ? '' : 'disabled'}>Batal</button> <button class="btn sm" data-act="jsSave" ${dirty ? '' : 'disabled'}>Simpan Jadwal</button></span></div></div>`;
};
INP.js = el => { const s = S.jd.sesi.find(x => x.id_sesi === el.dataset.s); s[el.dataset.f] = el.value; S.ui.editing = true; const sv = $('#vw-jadwal .savebar'); if (sv) { sv.firstElementChild.textContent = 'Ada perubahan belum disimpan'; $$('#vw-jadwal .savebar button').forEach(b => b.disabled = false); } };
INP.jm = el => { let m = S.jd.mapel.find(x => x.id_sesi === el.dataset.s && x.jenjang === el.dataset.j); if (!m) S.jd.mapel.push(m = { id_sesi: el.dataset.s, jenjang: el.dataset.j, mapel: '' }); m.mapel = el.value; INP.js({ dataset: { s: el.dataset.s, f: 'label' }, value: S.jd.sesi.find(x => x.id_sesi === el.dataset.s).label }); };
ACT.jsAdd = () => { jdInit(); const l = S.jd.sesi[S.jd.sesi.length - 1], d = l ? new Date(l.tanggal + 'T00:00:00') : new Date(); if (l) d.setDate(d.getDate() + 1); const id = uidc('S'); S.jd.sesi.push({ id_sesi: id, id_periode: D.id_periode, tanggal: d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate()), jam_mulai: '07:30', jam_selesai: '09:30', label: 'Sesi ' + (S.jd.sesi.length + 1) }); (S.ui.jOpen = S.ui.jOpen || {})[id] = true; render('jadwal'); };
ACT.jsDel = el => { const id = el.dataset.s; if (D.laporan.some(l => l.id_sesi === id)) return toast('Sesi yang sudah punya laporan tidak dapat dihapus.', 'bad'); confirmBox('Hapus sesi?', 'Sesi beserta mapel dan penugasannya akan dihapus saat jadwal disimpan.', 'Hapus', () => { S.jd.sesi = S.jd.sesi.filter(x => x.id_sesi !== id); S.jd.mapel = S.jd.mapel.filter(x => x.id_sesi !== id); S.jd.jp = S.jd.jp.filter(x => x.id_sesi !== id); render('jadwal'); }, true); };
ACT.jmClr = el => { jdInit(); S.jd.mapel = S.jd.mapel.filter(x => !(x.id_sesi === el.dataset.s && x.jenjang === el.dataset.j)); (S.ui.jOpen = S.ui.jOpen || {})[el.dataset.s] = true; render('jadwal'); toast('Kelas ' + el.dataset.j + ' dikosongkan pada sesi ini (belum tersimpan).', 'ok'); };
ACT.jsKosong = el => confirmBox('Kosongkan semua mapel sesi ini?', 'Sesi tetap ada (tanggal & jam), hanya mapel kelas X, XI, XII dikosongkan. Berlaku saat jadwal disimpan.', 'Kosongkan', () => { S.jd.mapel = S.jd.mapel.filter(x => x.id_sesi !== el.dataset.s); (S.ui.jOpen = S.ui.jOpen || {})[el.dataset.s] = true; render('jadwal'); }, true);
ACT.jsReset = () => { S.jd = null; S.ui.editing = false; render('jadwal'); };
ACT.jsSave = () => {
  for (const s of S.jd.sesi) { if (!s.tanggal) return toast('Tanggal sesi wajib diisi.', 'bad'); if (!s.jam_mulai || !s.jam_selesai || s.jam_selesai <= s.jam_mulai) return toast(`Jam selesai harus setelah jam mulai (${s.label || s.tanggal}).`, 'bad'); }
  const p = { id_periode: D.id_periode, sesi: S.jd.sesi, mapel: S.jd.mapel.filter(m => m.mapel.trim()), pengawas: S.jd.jp };
  D.sesi = JSON.parse(JSON.stringify(p.sesi)); D.mapel = p.mapel; D.jp = p.pengawas; S.jd = null; S.pw = null; S.ui.editing = false; buildIndex(); render('jadwal'); toast('Jadwal disimpan', 'ok');
  enqueue('jadwal.simpan', p, { label: 'Jadwal', ok: d => { if (d.warnings && d.warnings.length) toast(d.warnings[0], ''); } });
};

/* ============ EDITOR KEHADIRAN (dipakai pengawas & koreksi admin) ============ */
const drKey = ab => 'sadira_dr_' + S.me.id + '_' + D.id_periode + '_' + ab.sid + '_' + ab.no;
function abOpen(sid, no, admin) {
  const ex = IX.lap[sid + '|' + no], ab = { sid, no, admin: !!admin, map: {}, catatan: ex ? ex.catatan : '', locked: !admin && !!ex };
  (IX.keh[sid + '|' + no] || []).forEach(h => ab.map[h.id_peserta] = { st: h.status, ket: h.keterangan });
  if (!ex) { const d = store.get(drKey(ab)); if (d) { ab.map = d.map || {}; ab.catatan = d.catatan || ''; } }
  S.ab = ab; S.ui.editing = !ab.locked; return ab;
}
function abCount(ab) { const c = { H: 0, S: 0, I: 0, A: 0 }; (IX.penR[ab.no] || []).forEach(x => c[(ab.map[x.id_peserta] || {}).st || 'H']++); return c; }
function abHtml(ab) {
  const hu = IX.penR[ab.no] || [], c = abCount(ab), s = IX.sm[ab.sid], jj = [...new Set(hu.map(x => (IX.pm[x.id_peserta] || {}).jenjang))];
  return `<div class="cnt"><div class="H"><b>${c.H}</b>Hadir</div><div class="S"><b>${c.S}</b>Sakit</div><div class="I"><b>${c.I}</b>Izin</div><div class="A"><b>${c.A}</b>Alfa</div></div>
  ${ab.locked ? `<div class="note ok" style="margin-bottom:10px">${ic('lock')}<span>Laporan sudah terkirim dan terkunci. Koreksi hanya dapat dilakukan Admin.</span></div>` : `<p class="help" style="margin-bottom:6px">Semua peserta berstatus <b>Hadir</b>. Ketuk S / I / A hanya untuk yang tidak hadir. Keterangan wajib untuk Sakit &amp; Izin.</p>`}
  <div>${hu.map(x => { const p = IX.pm[x.id_peserta]; if (!p) return ''; const m = ab.map[x.id_peserta] || { st: 'H' }, need = (m.st === 'S' || m.st === 'I'); return `<div class="prow"><div class="k">${esc(x.no_kursi)}</div><div><div class="nm">${esc(p.nama)}</div><div class="kt">${esc(x.no_kartu)} · ${esc(p.kode_kelas)}</div></div>
    ${ab.locked ? pill(m.st, ST[m.st]) : `<div class="seg" role="group" aria-label="Status ${esc(p.nama)}">${['H', 'S', 'I', 'A'].map(k => `<button type="button" data-act="abSt" data-id="${esc(x.id_peserta)}" data-s="${k}" aria-pressed="${m.st === k}" aria-label="${ST[k]}">${k}</button>`).join('')}</div>`}
    ${need ? (ab.locked ? `<div class="ket help">${esc(m.ket)}</div>` : `<div class="ket"><input class="inp ${m.bad ? 'bad' : ''}" data-in="abKet" data-id="${esc(x.id_peserta)}" placeholder="Keterangan ${m.st === 'S' ? 'sakit' : 'izin'} (wajib)" value="${esc(m.ket || '')}" aria-label="Keterangan ${esc(p.nama)}"></div>`) : (m.st === 'A' && ab.locked && m.ket ? `<div class="ket help">${esc(m.ket)}</div>` : '')}</div>`; }).join('') || kosong('users', 'Belum ada peserta di ruang ini.')}</div>
  <label class="field"><span>Catatan sesi (opsional)</span><textarea class="inp" data-in="abCat" ${ab.locked ? 'disabled' : ''} placeholder="mis. gangguan listrik, soal kurang, dll.">${esc(ab.catatan)}</textarea></label>`;
}
function abRender() { const b = $('#abBox'); if (b && S.ab) b.innerHTML = abHtml(S.ab); }
function abDraft() { const ab = S.ab; if (ab && !ab.admin && !ab.locked) store.set(drKey(ab), { map: ab.map, catatan: ab.catatan }); }
ACT.abSt = el => { const ab = S.ab, id = el.dataset.id, m = ab.map[id] = ab.map[id] || { st: 'H' }; m.st = el.dataset.s; m.bad = false; if (m.st === 'H') delete ab.map[id]; abDraft(); abRender(); };
INP.abKet = el => { const m = S.ab.map[el.dataset.id]; if (m) { m.ket = el.value; m.bad = false; el.classList.remove('bad'); abDraft(); } };
INP.abCat = el => { S.ab.catatan = el.value; abDraft(); };
function abSubmit(done) {
  const ab = S.ab, hu = IX.penR[ab.no] || [], absen = [];
  for (const x of hu) { const m = ab.map[x.id_peserta]; if (!m || m.st === 'H') continue; if ((m.st === 'S' || m.st === 'I') && !String(m.ket || '').trim()) { m.bad = true; abRender(); const f = $(`[data-id="${x.id_peserta}"].inp`); if (f) { f.scrollIntoView && f.scrollIntoView({ block: 'center' }); f.focus(); } toast('Keterangan wajib diisi untuk Sakit/Izin.', 'bad'); return; } absen.push({ id_peserta: x.id_peserta, status: m.st, keterangan: String(m.ket || '').trim() }); }
  const c = abCount(ab), run = () => {
    const now = new Date().toISOString(), key = ab.sid + '|' + ab.no;
    D.laporan = D.laporan.filter(l => l.id_sesi + '|' + l.no_ruang !== key).concat([{ id_periode: D.id_periode, id_sesi: ab.sid, no_ruang: ab.no, id_pengawas: (D.jp.find(j => j.id_sesi === ab.sid && j.no_ruang === ab.no) || {}).id_pengawas || S.me.id, status: 'terkirim', waktu_kirim: now, catatan: ab.catatan }]);
    D.hadir = D.hadir.filter(h => h.id_sesi + '|' + h.no_ruang !== key).concat(absen.map(a => ({ id_periode: D.id_periode, id_sesi: ab.sid, no_ruang: ab.no, ...a, dicatat_oleh: S.me.username, waktu: now })));
    const payload = { id_periode: D.id_periode, id_sesi: ab.sid, no_ruang: ab.no, absen, catatan: ab.catatan }, admin = ab.admin; store.del(drKey(ab)); S.ab = null; S.ui.editing = false; buildIndex();
    enqueue(admin ? 'laporan.koreksi' : 'laporan.kirim', payload, { persist: !admin, label: 'Laporan', ok: () => { if (admin) fetchBoot(true); } });
    done(); toast(admin ? 'Koreksi disimpan & tercatat di log' : 'Laporan terkirim ✓', 'ok');
  };
  if (ab.admin) return run();
  modal({ title: 'Kirim laporan sesi?', body: `<p>Ruang <b>${esc(ab.no)}</b> · ${esc((IX.sm[ab.sid] || {}).label || '')}</p><div class="cnt"><div class="H"><b>${c.H}</b>Hadir</div><div class="S"><b>${c.S}</b>Sakit</div><div class="I"><b>${c.I}</b>Izin</div><div class="A"><b>${c.A}</b>Alfa</div></div><p class="help">Setelah dikirim, laporan terkunci. Hanya Admin yang dapat mengoreksi.</p>`, foot: `<button class="btn ghost" data-act="closeModal">Periksa lagi</button><button class="btn" id="kirimOk">${ic('send')}Kirim Laporan</button>` });
  $('#kirimOk').onclick = () => { closeModal(); run(); };
}

/* ============ LAPORAN SESI (admin) ============ */
VIEWS.laporan = () => {
  const f = S.ui.lt === undefined ? todayStr() : S.ui.lt, rows = [];
  sesiUrut().filter(s => !f || s.tanggal === f).forEach(s => D.jp.filter(j => j.id_sesi === s.id_sesi).sort((a, b) => a.no_ruang - b.no_ruang).forEach(j => rows.push({ s, j })));
  const tg = [...new Set(D.sesi.map(s => s.tanggal))].sort(), sent = rows.filter(r => IX.lap[r.s.id_sesi + '|' + r.j.no_ruang]).length;
  return `<div class="card"><div class="card-h"><h3>Progres Laporan Pengawas</h3><select class="inp" style="width:auto" data-ch="lt" aria-label="Tanggal"><option value="">Semua tanggal</option>${tg.map(t => `<option value="${t}" ${f === t ? 'selected' : ''}>${esc(tglKK(t))}</option>`).join('')}</select></div>
  <div class="note ${sent === rows.length && rows.length ? 'ok' : ''}" style="margin-bottom:14px">${ic(sent === rows.length && rows.length ? 'check' : 'alert')}<span><b>${sent}/${rows.length}</b> ruang sudah mengirim laporan.</span></div>
  ${rows.length ? `<div class="tw"><table><thead><tr><th>Sesi</th><th>Ruang</th><th>Pengawas</th><th>Status</th><th>Tidak hadir</th><th></th></tr></thead><tbody>${rows.map(({ s, j }) => { const l = IX.lap[s.id_sesi + '|' + j.no_ruang], ab = IX.keh[s.id_sesi + '|' + j.no_ruang] || [], u = (D.pengguna || []).find(x => x.id_user === j.id_pengawas); const c = { S: 0, I: 0, A: 0 }; ab.forEach(a => c[a.status]++);
    return `<tr><td>${esc(s.label || '')} <span class="help">${esc(tglKK(s.tanggal))} ${esc(s.jam_mulai)}</span></td><td>R${esc(j.no_ruang)}</td><td>${esc(u ? u.nama : '—')}</td><td>${l ? pill('H', 'Terkirim') : pill('mute', 'Belum')}</td><td>${l ? `${c.S ? pill('S', 'S ' + c.S) : ''} ${c.I ? pill('I', 'I ' + c.I) : ''} ${c.A ? pill('A', 'A ' + c.A) : ''}${!ab.length ? '<span class="help">semua hadir</span>' : ''}` : '—'}</td><td style="text-align:right">${(l || bolehKelola()) ? `<button class="btn ghost sm" data-act="lapKor" data-s="${esc(s.id_sesi)}" data-r="${esc(j.no_ruang)}">${l ? (bolehKelola() ? 'Koreksi' : 'Lihat') : 'Isi'}</button>` : ''}${l && bolehKelola() ? ` <button class="btn ghost sm" data-act="lapBatal" data-s="${esc(s.id_sesi)}" data-r="${esc(j.no_ruang)}">Batal kirim</button>` : ''}</td></tr>`; }).join('')}</tbody></table></div>` : kosong('clip', 'Tidak ada penugasan pada tanggal ini.')}</div>`;
};
INP.lt = el => { S.ui.lt = el.value; render('laporan'); };
ACT.lapKor = el => {
  if (!bolehKelola()) { const ab = abOpen(el.dataset.s, el.dataset.r, false); return modal({ title: 'Laporan — Ruang ' + ab.no, wide: true, sticky: true, body: `<div id="abBox">${abHtml(ab)}</div>`, foot: `<button class="btn" data-act="abBatal">Tutup</button>` }); }
  const ab = abOpen(el.dataset.s, el.dataset.r, true);
  modal({ title: `${ab.locked ? 'Lihat' : 'Koreksi'} laporan — Ruang ${ab.no}`, wide: true, sticky: true, body: `<div id="abBox">${abHtml(ab)}</div>`, foot: `<button class="btn ghost" data-act="abBatal">Batal</button><button class="btn" id="korOk">${ic('check')}Simpan Koreksi</button>` });
  $('#korOk').onclick = () => abSubmit(() => { closeModal(); render('laporan'); });
};
ACT.lapBatal = el => {
  const sid = el.dataset.s, no = el.dataset.r, s = IX.sm[sid] || {};
  confirmBox('Batalkan kirim laporan?', `Laporan ruang <b>${esc(no)}</b> · ${esc(s.label || '')} akan dibuka lagi. Data kehadiran yang sudah diisi tetap ada dan bisa diperbaiki, lalu <b>dikirim ulang</b>. Selama belum dikirim ulang, ruang ini tercatat <b>belum lapor</b>.`, 'Batalkan Kirim', async () => {
    // Menunggu konfirmasi server dulu (tanpa ubah tampilan lebih dulu) agar tidak muncul "berhasil" lalu "gagal".
    toast('Membatalkan kirim…');
    const r = await rpc('laporan.batal', { id_periode: D.id_periode, id_sesi: sid, no_ruang: no });
    if (!r.ok) { if (r.auth) return; return toast(/tidak dikenal/i.test(r.message || '') ? 'Server belum memakai versi terbaru, jadi fitur ini belum bisa. Minta Admin memasang backend terbaru (Apps Script → Deploy → Kelola deployment → Versi baru).' : (r.message || 'Gagal membatalkan. Coba lagi.'), 'bad', 9000); }
    D.laporan = D.laporan.filter(l => l.id_sesi + '|' + l.no_ruang !== sid + '|' + no); const pgw = !bolehKelola(); S.ab = null; S.ui.editing = false; closeModal(); buildIndex();
    fetchBoot(true); toast('Laporan dibatalkan. Silakan perbaiki lalu kirim ulang.', 'ok'); if (pgw) { abOpen(sid, no, false); go('plapor'); } else render('laporan');
  }, true);
};
ACT.abBatal = () => { S.ab = null; S.ui.editing = false; closeModal(); };

/* ============ REKAP & GRAFIK ============ */
function rekapRows() {
  const f = S.ui.rf || {}, out = [];
  rekap().forEach(r => {
    if (f.sesi && r.s.id_sesi !== f.sesi) return; if (f.ruang && r.no_ruang !== f.ruang) return;
    const am = {}; r.ab.forEach(a => am[a.id_peserta] = a);
    (IX.penR[r.no_ruang] || []).forEach(x => { const p = IX.pm[x.id_peserta]; if (!p) return; if (f.kelas && p.kode_kelas !== f.kelas) return; const a = am[x.id_peserta], st = a ? a.status : 'H'; if (String(f.sts === undefined ? 'SIA' : f.sts).indexOf(st) < 0) return; if (f.q && (String(x.no_kartu || '') + ' ' + p.nama).toLowerCase().indexOf(String(f.q).toLowerCase().trim()) < 0) return;
      out.push({ tanggal: r.s.tanggal, sesi: r.s.label || '', jam: r.s.jam_mulai, ruang: r.no_ruang, kursi: x.no_kursi, no_tes: x.no_kartu || '', nama: p.nama, kelas: p.kode_kelas, status: st, keterangan: a ? a.keterangan : '', oleh: a ? a.dicatat_oleh : '' }); });
  });
  return out.sort((a, b) => (a.tanggal + a.jam + a.ruang + String(a.kursi).padStart(3, '0')).localeCompare(b.tanggal + b.jam + b.ruang + String(b.kursi).padStart(3, '0')));
}
VIEWS.rekap = () => {
  const f = S.ui.rf = Object.assign({ sesi: '', ruang: '', kelas: '', sts: 'SIA', q: '' }, S.ui.rf || {}), rows = rekapRows(), c = { H: 0, S: 0, I: 0, A: 0 }; rows.forEach(r => c[r.status]++);
  const pg = Math.max(0, Math.min(S.ui.rpg || 0, Math.ceil(rows.length / 100) - 1)); S.ui.rpg = pg;
  const o = (arr, v, fn) => arr.map(a => `<option value="${esc(fn[0](a))}" ${v === fn[0](a) ? 'selected' : ''}>${esc(fn[1](a))}</option>`).join('');
  return `<div class="card"><div class="card-h"><h3>Rekap Kehadiran</h3><button class="btn ghost sm" data-act="expRekap" data-f="xlsx">${ic('down')}Excel</button><button class="btn ghost sm" data-act="expRekap" data-f="pdf">${ic('down')}PDF</button></div>
  <p class="help" style="margin-bottom:10px">Muncul otomatis setelah pengawas mengirim laporan. Peserta tanpa catatan dihitung Hadir.</p>
  <div class="toolbar"><select class="inp" data-ch="rfS"><option value="">Semua sesi</option>${o(sesiUrut(), f.sesi, [s => s.id_sesi, labelSesi])}</select><select class="inp" data-ch="rfR"><option value="">Semua ruang</option>${o(Object.keys(IX.penR).sort(), f.ruang, [n => n, n => 'Ruang ' + n])}</select><select class="inp" data-ch="rfK"><option value="">Semua kelas</option>${o(kelasList(), f.kelas, [k => k.kode_kelas, k => k.kode_kelas])}</select><input class="inp" data-ch="rfQ" value="${esc(f.q)}" placeholder="Cari no tes / nama (Enter)" aria-label="Cari no tes atau nama" style="max-width:210px"></div>
  <div class="row" style="margin:-4px 0 10px;gap:14px" role="group" aria-label="Status yang ditampilkan"><span class="help">Tampilkan:</span>${['H', 'S', 'I', 'A'].map(k => `<label class="tick" style="padding:3px 10px"><input type="checkbox" data-ch="rfTs" data-k="${k}" ${f.sts.indexOf(k) >= 0 ? 'checked' : ''}> ${ST[k]}</label>`).join('')}</div>
  <div class="cnt"><div class="H"><b>${c.H}</b>Hadir</div><div class="S"><b>${c.S}</b>Sakit</div><div class="I"><b>${c.I}</b>Izin</div><div class="A"><b>${c.A}</b>Alfa</div></div>
  ${rows.length ? `<div class="tw"><table><thead><tr><th>Tanggal</th><th>Sesi</th><th>Ruang</th><th class="n">Kursi</th><th>No Tes</th><th>Nama</th><th>Kelas</th><th>Status</th><th>Keterangan</th></tr></thead><tbody>${rows.slice(pg * 100, pg * 100 + 100).map(r => `<tr><td>${esc(tglKK(r.tanggal))}</td><td>${esc(r.sesi)}</td><td>R${esc(r.ruang)}</td><td class="n">${esc(r.kursi)}</td><td>${esc(r.no_tes)}</td><td>${esc(r.nama)}</td><td>${esc(r.kelas)}</td><td>${pill(r.status)}</td><td class="w">${esc(r.keterangan)}</td></tr>`).join('')}</tbody></table></div><div class="pager"><span>${rows.length} baris</span><button class="btn ghost sm" data-act="rkPage" data-d="-1" ${pg <= 0 ? 'disabled' : ''}>Sebelumnya</button><span>${pg + 1}/${Math.ceil(rows.length / 100)}</span><button class="btn ghost sm" data-act="rkPage" data-d="1" ${(pg + 1) * 100 >= rows.length ? 'disabled' : ''}>Berikutnya</button></div>` : kosong('chart', 'Belum ada laporan yang cocok dengan filter.')}</div>
  <div class="grid g2" style="margin-top:20px"><div class="card"><div class="card-h"><h3>Kehadiran per Kelas</h3></div>${rows.length ? cbox('rKelas', 0, 'Grafik batang bertumpuk kehadiran per kelas') : kosong('chart', 'Tidak ada data.')}</div><div class="card"><div class="card-h"><h3>Kehadiran per Sesi</h3></div>${rows.length ? cbox('rSesi', 0, 'Grafik batang bertumpuk kehadiran per sesi') : kosong('chart', 'Tidak ada data.')}</div></div>`;
};
[['rfS', 'sesi'], ['rfR', 'ruang'], ['rfK', 'kelas'], ['rfQ', 'q']].forEach(([n, k]) => INP[n] = el => { S.ui.rf[k] = el.value; S.ui.rpg = 0; render('rekap'); });
INP.rfTs = el => { const f = S.ui.rf; let v = String(f.sts === undefined ? 'SIA' : f.sts).split('').filter(x => x !== el.dataset.k).join(''); if (el.checked) v += el.dataset.k; f.sts = ['H', 'S', 'I', 'A'].filter(k => v.indexOf(k) >= 0).join(''); S.ui.rpg = 0; render('rekap'); };
ACT.rkPage = el => { S.ui.rpg = (S.ui.rpg || 0) + Number(el.dataset.d); render('rekap'); };
AFTER.rekap = () => {
  const W = WARNA(), rows = rekapRows(); const grp = fn => { const m = {}; rows.forEach(r => { const k = fn(r); (m[k] = m[k] || { H: 0, S: 0, I: 0, A: 0 })[r.status]++; }); return m; };
  const mk = (id, m) => { const ks = Object.keys(m).sort(); chart(id, { type: 'bar', data: { labels: ks, datasets: ['H', 'S', 'I', 'A'].map(k => ({ label: ST[k], data: ks.map(x => m[x][k]), backgroundColor: W[k] })) }, options: { plugins: { legend: { position: 'bottom', labels: { usePointStyle: true } } }, scales: { x: { stacked: true, grid: { display: false } }, y: { stacked: true, beginAtZero: true } } } }); };
  if (rows.length) { mk('rKelas', grp(r => r.kelas)); mk('rSesi', grp(r => tglKK(r.tanggal).slice(0, -5) + ' ' + r.jam)); }
};
/** Ringkasan per kelas (tidak terpengaruh filter tabel): total per kelas, dan per sesi × kelas lengkap dengan nama yang tidak berangkat. */
function rekapRingkas() {
  const per = {}, tot = {}, murid = {};
  Object.values(IX.pm).forEach(p => { murid[p.kode_kelas] = (murid[p.kode_kelas] || 0) + 1; });
  rekap().forEach(r => {
    const am = {}; r.ab.forEach(a => am[a.id_peserta] = a);
    (IX.penR[r.no_ruang] || []).forEach(x => {
      const p = IX.pm[x.id_peserta]; if (!p) return; const a = am[x.id_peserta], st = a ? a.status : 'H', k = r.s.id_sesi + '|' + p.kode_kelas;
      const o = per[k] = per[k] || { s: r.s, kelas: p.kode_kelas, H: 0, S: 0, I: 0, A: 0, nama: [] }; o[st]++; if (st !== 'H') o.nama.push(p.nama + ' (' + st + ')');
      const t = tot[p.kode_kelas] = tot[p.kode_kelas] || { H: 0, S: 0, I: 0, A: 0, uniq: {} }; t[st]++; if (st !== 'H') t.uniq[p.id_peserta] = 1;
    });
  });
  const pc = (a, b) => b ? Math.round(a / b * 1000) / 10 : 0;
  const kelasHead = ['Kelas', 'Jumlah murid', 'Sakit', 'Izin', 'Alfa', 'Total tidak berangkat', 'Murid pernah tidak berangkat', '% tidak berangkat'];
  const kelasBody = Object.keys(murid).sort().map(k => { const t = tot[k] || { H: 0, S: 0, I: 0, A: 0, uniq: {} }, tb = t.S + t.I + t.A; return [k, murid[k], t.S, t.I, t.A, tb, Object.keys(t.uniq).length, pc(tb, tb + t.H)]; });
  const sesiHead = ['Tanggal', 'Sesi', 'Jam', 'Kelas', 'Jumlah murid kelas', 'Hadir', 'Sakit', 'Izin', 'Alfa', 'Total tidak berangkat', '% tidak berangkat', 'Nama yang tidak berangkat'];
  const sesiBody = Object.values(per).sort((a, b) => (a.s.tanggal + a.s.jam_mulai + a.kelas).localeCompare(b.s.tanggal + b.s.jam_mulai + b.kelas)).map(o => { const tb = o.S + o.I + o.A; return [o.s.tanggal, o.s.label || '', o.s.jam_mulai, o.kelas, murid[o.kelas] || 0, o.H, o.S, o.I, o.A, tb, pc(tb, tb + o.H), o.nama.join(', ')]; });
  return { kelasHead, kelasBody, sesiHead, sesiBody };
}
ACT.expRekap = async el => {
  const rows = rekapRows(); if (!rows.length) return toast('Belum ada data untuk diekspor.', 'bad');
  const head = ['Tanggal', 'Sesi', 'Ruang', 'Kursi', 'No Tes', 'Nama', 'Kelas', 'Status', 'Keterangan', 'Dicatat oleh'], body = rows.map(r => [r.tanggal, r.sesi, r.ruang, r.kursi, r.no_tes, r.nama, r.kelas, ST[r.status], r.keterangan, r.oleh]), R = rekapRingkas();
  try {
    if (el.dataset.f === 'pdf') {
      await libPdf(); const doc = new window.jspdf.jsPDF({ unit: 'mm', format: 'a4', orientation: 'landscape' }); const y = kopPdf(doc, 297, 8); doc.setFont('helvetica', 'bold'); doc.setFontSize(12); doc.text('REKAP KEHADIRAN ' + (IX.per.nama || '').toUpperCase(), 148.5, y, { align: 'center' });
      doc.autoTable({ startY: y + 4, head: [head], body, styles: { fontSize: 8, cellPadding: 1.4 }, headStyles: { fillColor: [15, 110, 102] }, margin: { left: 14, right: 14 } });
      doc.addPage('a4', 'landscape'); doc.setFont('helvetica', 'bold'); doc.setFontSize(12); doc.text('RINGKASAN KETIDAKHADIRAN PER KELAS', 148.5, 16, { align: 'center' });
      doc.autoTable({ startY: 22, head: [R.kelasHead], body: R.kelasBody, styles: { fontSize: 9, cellPadding: 1.6 }, headStyles: { fillColor: [15, 110, 102] }, margin: { left: 14, right: 14 } }); doc.save('rekap-kehadiran.pdf');
    } else {
      await lib('xlsx'); const wb = XLSX.utils.book_new(), add = (h, b, n, w) => { const ws = XLSX.utils.aoa_to_sheet([h].concat(b)); ws['!cols'] = w.map(x => ({ wch: x })); XLSX.utils.book_append_sheet(wb, ws, n); };
      add(head, body, 'Rekap', [12, 14, 7, 7, 10, 30, 9, 9, 28, 14]); add(R.kelasHead, R.kelasBody, 'Ringkasan Kelas', [10, 14, 8, 8, 8, 18, 24, 16]); add(R.sesiHead, R.sesiBody, 'Per Sesi per Kelas', [12, 14, 8, 9, 18, 8, 8, 8, 8, 18, 16, 70]); XLSX.writeFile(wb, 'rekap-kehadiran.xlsx');
    }
  } catch (e) { toast(e.message, 'bad'); }
};

/* ============ REKAP SUSULAN ============ */
VIEWS.susulan = () => {
  const f = S.ui.sf = Object.assign({ st: '', kelas: '', mapel: '' }, S.ui.sf || {}), all = D.susulan || [];
  const rows = all.filter(s => { const p = IX.pm[s.id_peserta]; return p && (!f.st || s.status_susulan === f.st) && (!f.kelas || p.kode_kelas === f.kelas) && (!f.mapel || s.mapel === f.mapel); }).sort((a, b) => ((IX.sm[a.id_sesi] || {}).tanggal || '').localeCompare((IX.sm[b.id_sesi] || {}).tanggal || ''));
  const mp = [...new Set(all.map(s => s.mapel))].sort();
  return `<div class="card"><div class="card-h"><h3>Rekap Peserta Susulan</h3><button class="btn ghost sm" data-act="susXls">${ic('down')}Excel</button>${bolehKelola() ? `<button class="btn ghost sm" data-act="kkCatatan">${ic('edit')}Catatan Kartu</button><button class="btn sm" data-act="kkCetak">${ic('print')}Kartu Kendali</button>` : ''}</div>
  <p class="help" style="margin-bottom:10px">Peserta berstatus S/I/A otomatis masuk dari laporan pengawas, lengkap dengan mapel dan tanggal sesi.</p>
  <div class="toolbar"><select class="inp" data-ch="sfT"><option value="">Semua status</option>${['belum', 'dijadwalkan', 'selesai'].map(x => `<option ${f.st === x ? 'selected' : ''}>${x}</option>`).join('')}</select><select class="inp" data-ch="sfK"><option value="">Semua kelas</option>${kelasList().map(k => `<option ${f.kelas === k.kode_kelas ? 'selected' : ''}>${esc(k.kode_kelas)}</option>`).join('')}</select><select class="inp" data-ch="sfM"><option value="">Semua mapel</option>${mp.map(m => `<option ${f.mapel === m ? 'selected' : ''}>${esc(m)}</option>`).join('')}</select></div>
  ${rows.length ? `<div class="tw"><table><thead><tr><th>Nama</th><th>Kelas</th><th>Mapel</th><th>Tanggal Sesi</th><th>Tidak Hadir</th><th>Status Susulan</th><th>Jadwal Susulan</th></tr></thead><tbody>${rows.map((s, i) => { const p = IX.pm[s.id_peserta], se = IX.sm[s.id_sesi] || {}, k = esc(s.id_peserta + '§' + s.id_sesi + '§' + s.mapel); return `<tr><td>${esc(p.nama)}</td><td>${esc(p.kode_kelas)}</td><td>${esc(s.mapel)}</td><td>${esc(tglKK(se.tanggal))}</td><td>${pill(s.status_ketidakhadiran)}</td>
  <td><select class="inp" style="min-width:140px;min-height:40px" data-ch="susSt" data-k="${k}" aria-label="Status susulan ${esc(p.nama)}">${['belum', 'dijadwalkan', 'selesai'].map(x => `<option ${s.status_susulan === x ? 'selected' : ''}>${x}</option>`).join('')}</select></td><td><input class="inp" style="min-width:150px;min-height:40px" data-ch="susJd" data-k="${k}" value="${esc(s.jadwal_susulan)}" placeholder="mis. Sabtu 10.00"></td></tr>`; }).join('')}</tbody></table></div>` : kosong('check', 'Belum ada peserta susulan.')}</div>`;
};
[['sfT', 'st'], ['sfK', 'kelas'], ['sfM', 'mapel']].forEach(([n, k]) => INP[n] = el => { S.ui.sf[k] = el.value; render('susulan'); });
function susUbah(el, field) {
  if (!bolehKelola()) return toast('Anda hanya dapat melihat data ini.', 'bad');
  const [a, b, c] = el.dataset.k.split('§'), r = D.susulan.find(s => s.id_peserta === a && s.id_sesi === b && s.mapel === c); if (!r) return; r[field] = el.value;
  enqueue('susulan.ubah', { id_periode: D.id_periode, id_peserta: a, id_sesi: b, mapel: c, status_susulan: r.status_susulan, jadwal_susulan: r.jadwal_susulan }, { label: 'Susulan' }); toast('Tersimpan', 'ok', 1200);
}
AFTER.susulan = () => { if (!bolehKelola()) $$('#vw-susulan [data-ch^="sus"]').forEach(e => e.disabled = true); };
INP.susSt = el => susUbah(el, 'status_susulan'); INP.susJd = el => susUbah(el, 'jadwal_susulan');
ACT.susXls = async () => { try { await lib('xlsx'); } catch (e) { return toast(e.message, 'bad'); } const rows = (D.susulan || []).map(s => { const p = IX.pm[s.id_peserta] || {}, se = IX.sm[s.id_sesi] || {}; return [p.nama, p.kode_kelas, s.mapel, se.tanggal, ST[s.status_ketidakhadiran], s.status_susulan, s.jadwal_susulan]; }); const ws = XLSX.utils.aoa_to_sheet([['Nama', 'Kelas', 'Mapel', 'Tanggal Sesi', 'Tidak Hadir', 'Status Susulan', 'Jadwal Susulan']].concat(rows)), wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, 'Susulan'); XLSX.writeFile(wb, 'rekap-susulan.xlsx'); };

/* ---------- Kartu Kendali Susulan ---------- */
const KK_DEF = ['Batas maksimal susulan tanggal {batas}, jika melebihi batas tersebut silakan bertemu dengan waka kurikulum', 'Setelah selesai susulan, kartu kendali dikembalikan ke waka kurikulum'];
const tglKK = s => s ? tglPanjang(s).replace(/^[^,]+, /, '') : '..........';
function kkCatatanBaris() {
  const P = D.pengaturan || {}, t = String(P.kk_catatan || '').split(/\r?\n/).map(x => x.trim()).filter(Boolean);
  return (t.length ? t : KK_DEF).map(x => x.replace(/\{batas\}/g, tglKK(P.kk_batas)));
}
ACT.kkCatatan = () => {
  if (!bolehKelola()) return toast('Hanya Admin / Waka Kurikulum.', 'bad');
  const P = D.pengaturan || {};
  modal({ title: 'Catatan Kartu Kendali', body: `<p class="help" style="margin-bottom:10px">Satu set untuk semua kartu. Tulis satu poin per baris; kata <b>{batas}</b> diganti tanggal batas di bawah.</p>
  <label class="field"><span>Batas maksimal susulan</span><input class="inp" type="date" id="kkB" value="${esc(P.kk_batas || '')}"></label>
  <label class="field"><span>Keterangan (satu poin per baris)</span><textarea class="inp" id="kkC" rows="6" maxlength="800">${esc(P.kk_catatan || KK_DEF.join('\n'))}</textarea></label><div id="kkCe" class="err"></div>`,
    foot: `<button class="btn ghost" data-act="closeModal">Batal</button><button class="btn" data-act="kkCatSimpan">${ic('check')}Simpan</button>` });
};
ACT.kkCatSimpan = async el => {
  const b = $('#kkB').value, c = $('#kkC').value.trim(); el.disabled = true;
  const r = await rpc('kartukendali.simpan', { kk_batas: b, kk_catatan: c }); el.disabled = false;
  if (!r.ok) return $('#kkCe').textContent = r.message || 'Gagal menyimpan.';
  D.pengaturan = Object.assign(D.pengaturan || {}, { kk_batas: b, kk_catatan: c }); closeModal(true); toast('Catatan kartu tersimpan', 'ok');
};
function kkDaftar(f) {   // [{p, mapel:[...]}] per murid, urut kelas, nama
  const g = {};
  (D.susulan || []).forEach(s => {
    const p = IX.pm[s.id_peserta]; if (!p) return; if (!f.selesai && s.status_susulan === 'selesai') return;
    if (f.ling === 'kelas' && p.kode_kelas !== f.kelas) return; if (f.ling === 'murid' && p.id_peserta !== f.murid) return;
    (g[p.id_peserta] = g[p.id_peserta] || { p, m: [] }).m.push({ mapel: s.mapel, t: (IX.sm[s.id_sesi] || {}).tanggal || '' });
  });
  return Object.values(g).sort((a, b) => a.p.kode_kelas.localeCompare(b.p.kode_kelas) || Number(a.p.no_absen) - Number(b.p.no_absen)).map(x => {
    const seen = {}, mp = []; x.m.sort((a, b) => a.t.localeCompare(b.t) || a.mapel.localeCompare(b.mapel)).forEach(m => { if (!seen[m.mapel]) { seen[m.mapel] = 1; mp.push(m.mapel); } });
    return { p: x.p, mapel: mp };
  });
}
ACT.kkCetak = () => {
  if (!bolehKelola()) return toast('Hanya Admin / Waka Kurikulum.', 'bad');
  const f = S.ui.kk = Object.assign({ ling: 'semua', kelas: '', murid: '', selesai: false }, S.ui.kk || {});
  const kl = [...new Set((D.susulan || []).map(s => (IX.pm[s.id_peserta] || {}).kode_kelas).filter(Boolean))].sort();
  const ms = kkDaftar({ ling: 'semua', selesai: true }).map(x => x.p);
  modal({ title: 'Cetak Kartu Kendali Susulan', body: `<p class="help" style="margin-bottom:10px">Satu kartu per murid berisi semua mapel yang tidak diikuti (&gt;22 mapel lanjut ke kartu berikutnya). 4 kartu per lembar A4.</p>
  <label class="field"><span>Lingkup</span><select class="inp" id="kkL"><option value="semua">Semua murid yang punya susulan</option><option value="kelas">Satu kelas</option><option value="murid">Satu murid</option></select></label>
  <label class="field"><span>Kelas</span><select class="inp" id="kkK">${kl.map(k => `<option>${esc(k)}</option>`).join('')}</select></label>
  <label class="field"><span>Murid</span><select class="inp" id="kkM">${ms.map(p => `<option value="${esc(p.id_peserta)}">${esc(p.kode_kelas + ' · ' + p.nama)}</option>`).join('')}</select></label>
  <label class="field" style="flex-direction:row;gap:8px;align-items:center"><input type="checkbox" id="kkS"> <span>Sertakan mapel yang statusnya sudah selesai</span></label>`,
    foot: `<button class="btn ghost" data-act="closeModal">Batal</button><button class="btn" id="btnKk" data-act="kkPdf">${ic('print')}Buat PDF</button>` });
};
ACT.kkPdf = async el => {
  const f = { ling: $('#kkL').value, kelas: $('#kkK').value, murid: $('#kkM').value, selesai: $('#kkS').checked };
  const daftar = kkDaftar(f); if (!daftar.length) return toast('Tidak ada data susulan untuk dicetak.', 'bad');
  el.disabled = true; const old = el.innerHTML; el.innerHTML = '<span class="spin" style="width:18px;height:18px;border-width:3px"></span>Membuat…';
  try {
    await libPdf(); const { jsPDF } = window.jspdf, doc = new jsPDF({ unit: 'mm', format: 'a4', orientation: 'portrait' }), cards = [];
    daftar.forEach(x => { const n = Math.max(1, Math.ceil(x.mapel.length / 22)); for (let i = 0; i < n; i++) cards.push({ p: x.p, mp: x.mapel.slice(i * 22, i * 22 + 22), i, n }); });
    cards.forEach((c, idx) => { if (idx % 4 === 0 && idx) doc.addPage('a4', 'portrait'); kkKartu(doc, c, idx % 4); });
    const pages = doc.getNumberOfPages(); let url = ''; try { url = URL.createObjectURL(doc.output('blob')); } catch (e) { }
    S.pdf = { doc, url, nama: 'kartu-kendali-susulan.pdf' };
    modal({ title: 'PDF siap', sticky: true, body: `<div class="note ok">${ic('check')}<span><b>Kartu Kendali Susulan</b>: ${daftar.length} murid, ${cards.length} kartu, ${pages} lembar.</span></div><p class="help" style="margin-top:12px">Tekan <b>Unduh PDF</b>, lalu cetak dari file tersebut.</p>`, foot: `<button class="btn ghost" data-act="closeModal">Tutup</button>${url ? `<button class="btn ghost" data-act="pdfOpen">Buka di tab baru</button>` : ''}<button class="btn" data-act="pdfDl">${ic('down')}Unduh PDF</button>` });
  } catch (e) { toast('Gagal membuat PDF: ' + (e && e.message || e), 'bad', 8000); el.disabled = false; el.innerHTML = old; }
};
function kkKartu(doc, c, pos) {
  const W = 92, H = 134, X = 8 + (pos % 2) * (W + 10), Y = 10.5 + Math.floor(pos / 2) * (H + 8), P = D.pengaturan || {}, per = IX.per || {};
  doc.setDrawColor(60); doc.setLineWidth(.35); doc.setLineDashPattern([], 0); doc.rect(X, Y, W, H);
  let tx = X + W / 2;
  if (D.logoData) { try { doc.addImage(D.logoData, /png/i.test(D.logoData.slice(0, 30)) ? 'PNG' : 'JPEG', X + 4, Y + 4, 15, 15); tx = X + 19 + (W - 23) / 2; } catch (e) { } }
  doc.setTextColor(0); doc.setFont('helvetica', 'bold'); doc.setFontSize(11.5); doc.text('KARTU KENDALI', tx, Y + 9, { align: 'center' });
  doc.setFontSize(9); doc.text(doc.splitTextToSize('SUSULAN ' + String(per.nama || '').toUpperCase(), W - 26)[0], tx, Y + 14, { align: 'center' });
  doc.setFont('helvetica', 'normal'); doc.setFontSize(6.5); doc.text('TAHUN AJARAN ' + (per.tahun_ajaran || ''), tx, Y + 18, { align: 'center' });
  if (c.n > 1) { doc.setFontSize(6); doc.text('Kartu ' + (c.i + 1) + '/' + c.n, X + W - 3, Y + 4, { align: 'right' }); }
  doc.setLineWidth(.4); doc.setLineDashPattern([1.2, 0.8], 0); doc.line(X + 4, Y + 22, X + W - 4, Y + 22); doc.setLineDashPattern([], 0);
  doc.setFontSize(8); doc.text('Nama', X + 5, Y + 28); doc.text(':', X + 19, Y + 28); doc.text('Kelas', X + 5, Y + 34); doc.text(':', X + 19, Y + 34);
  doc.setFont('helvetica', 'bold'); doc.text(doc.splitTextToSize(c.p.nama, W - 28)[0], X + 22, Y + 27.6); doc.text(c.p.kode_kelas, X + 22, Y + 33.6);
  doc.setLineWidth(.2); doc.setLineDashPattern([.4, .7], 0); doc.line(X + 22, Y + 28.8, X + W - 5, Y + 28.8); doc.line(X + 22, Y + 34.8, X + W - 5, Y + 34.8); doc.setLineDashPattern([], 0);
  const base = c.i * 22, row = k => { const m = c.mp[k]; return m || ''; }, body = [];
  for (let r = 0; r < 11; r++) body.push([base + r + 1, row(r), '', base + r + 12, row(r + 11), '']);
  doc.autoTable({ startY: Y + 38, margin: { left: X + 4 }, tableWidth: W - 8, head: [['No', 'Mapel', 'Paraf Guru', 'No', 'Mapel', 'Paraf Guru']], body, theme: 'grid',
    styles: { fontSize: 6, cellPadding: .6, minCellHeight: 5.9, lineColor: [40, 40, 40], lineWidth: .2, textColor: 10, valign: 'middle', overflow: 'linebreak' },
    headStyles: { fillColor: [63, 177, 168], textColor: 0, halign: 'center', fontSize: 5.8, fontStyle: 'bold' }, columnStyles: { 0: { cellWidth: 6, halign: 'center' }, 1: { cellWidth: 24 }, 2: { cellWidth: 12 }, 3: { cellWidth: 6, halign: 'center' }, 4: { cellWidth: 24 }, 5: { cellWidth: 12 } } });
  const y0 = doc.lastAutoTable.finalY + 3.5, hAv = Y + H - 3 - y0, bw = 27, bx = X + W - 4 - bw, tw = bx - (X + 4) - 3;
  const lines = kkCatatanBaris(); let fs = 7, wrapped;
  for (const f of [7, 6.4, 5.8, 5.2, 4.6]) { doc.setFontSize(f); wrapped = lines.map(t => doc.splitTextToSize(t, tw - 3.5)); fs = f; if (wrapped.reduce((a, w) => a + w.length, 0) * f * 0.42 + 4.5 <= hAv) break; }
  doc.setTextColor(0); doc.setFont('helvetica', 'bold'); doc.setFontSize(fs + .6); doc.text('Keterangan:', X + 4, y0 + 2); doc.setLineWidth(.2); doc.line(X + 4, y0 + 2.6, X + 4 + doc.getTextWidth('Keterangan:'), y0 + 2.6);
  doc.setFont('helvetica', 'normal'); doc.setFontSize(fs); let yy = y0 + 2 + fs * .55;
  wrapped.forEach((w, i) => { doc.text((i + 1) + '.', X + 4.5, yy + 1.2); doc.text(w, X + 8, yy + 1.2); yy += w.length * fs * .42; });
  const bh = Math.min(hAv, 26); doc.setLineWidth(.35); doc.setDrawColor(60); doc.rect(bx, Y + H - 3 - bh, bw, bh);
  doc.setFont('helvetica', 'bold'); doc.setFontSize(5.6); doc.text('Paraf Waka Kurikulum', bx + bw / 2, Y + H - 3 - bh + 3, { align: 'center' });
  doc.setFont('helvetica', 'normal'); doc.setFontSize(4.8); doc.text('(setelah semua tuntas)', bx + bw / 2, Y + H - 3 - bh + 5.6, { align: 'center' });
}

/* ============ PENGGUNA ============ */
VIEWS.pengguna = () => `<div class="card"><div class="card-h"><h3>Akun & PIN</h3><button class="btn ghost sm" data-act="usTpl">${ic('down')}Template Excel</button><button class="btn ghost sm" data-act="usFile">${ic('up')}Impor Akun</button><button class="btn" data-act="usEdit">${ic('plus')}Akun Baru</button></div><input type="file" id="fa" accept=".xlsx,.xls,.csv" hidden>
  <div class="note ok" style="margin-bottom:12px">${ic('lock')}<span><b>PIN awal = username.</b> Setiap akun baru wajib mengganti PIN saat login pertama. <b>Reset PIN</b> mengembalikan PIN ke username (dan mewajibkan ganti lagi).</span></div>
  <div class="tw"><table><thead><tr><th>Nama</th><th>Username</th><th>Peran</th><th>Status</th><th></th></tr></thead><tbody>${(D.pengguna || []).map(u => `<tr><td>${esc(u.nama)}</td><td>${esc(u.username)}</td><td>${esc(u.peran)}${u.peran === 'Waka Kurikulum' && u.juga_pengawas === 'Y' ? ' ' + pill('I', '+ Pengawas') : ''}${(u.peran === 'Pengawas' || u.peran === 'Waka Kurikulum') && u.mapel ? ' ' + pill('H', 'LJK: ' + esc(String(u.mapel).split(';').join(', '))) : ''}</td><td>${u.aktif === 'Y' ? pill('H', 'Aktif') : pill('mute', 'Nonaktif')}${u.wajib_ganti === 'Y' ? ' ' + pill('I', 'belum ganti PIN') : ''}</td><td style="text-align:right"><button class="btn ghost sm" data-act="usEdit" data-id="${esc(u.id_user)}">${ic('edit')}Ubah</button> <button class="btn ghost sm" data-act="usPin" data-id="${esc(u.id_user)}">${ic('lock')}Reset PIN</button></td></tr>`).join('')}</tbody></table></div></div>`;
AFTER.pengguna = () => { const f = $('#fa'); if (f) f.onchange = e => { if (e.target.files[0]) bacaAkun(e.target.files[0]); e.target.value = ''; }; };
function pinInfo(nama, username) {
  modal({ title: 'PIN direset', sticky: true, body: `<div class="note ok">${ic('check')}<span>PIN <b>${esc(nama)}</b> dikembalikan ke PIN awal: <span class="kbd">${esc(username)}</span> (sama dengan username). Pengguna akan diminta menggantinya saat masuk.</span></div>`, foot: `<button class="btn" data-act="closeModal">Selesai</button>` });
}
ACT.usEdit = el => {
  const u = (D.pengguna || []).find(x => x.id_user === el.dataset.id) || { peran: 'Pengawas', aktif: 'Y' };
  modal({ title: u.id_user ? 'Ubah akun' : 'Akun baru', body: `<label class="field"><span>Nama</span><input class="inp" id="uN" value="${esc(u.nama || '')}"></label><label class="field"><span>Username</span><input class="inp" id="uU" value="${esc(u.username || '')}" autocapitalize="none"></label>
  <div class="row"><label class="field"><span>Peran</span><select class="inp" id="uP">${PERAN_LIST.map(p => `<option ${u.peran === p ? 'selected' : ''}>${p}</option>`).join('')}</select></label><label class="field"><span>Status</span><select class="inp" id="uA"><option value="Y">Aktif</option><option value="N" ${u.aktif === 'N' ? 'selected' : ''}>Nonaktif</option></select></label></div>
  <label class="tick" id="uJW" style="display:${u.peran === 'Waka Kurikulum' ? 'flex' : 'none'};gap:8px;align-items:center;margin:4px 0 10px"><input type="checkbox" id="uJ" ${u.juga_pengawas === 'Y' ? 'checked' : ''}><span><b>Juga mengawasi ruang</b> — akun ini masuk daftar pengawas (dijadwalkan di Pengawas Ruang) dan mendapat menu <i>Tugas Mengawasi</i> untuk kirim laporan.</span></label>
  <div id="uMW" style="display:${u.peran === 'Pengawas' || u.peran === 'Waka Kurikulum' ? 'block' : 'none'};margin:4px 0 10px"><span class="help" style="display:block;margin-bottom:6px"><b>Mapel yang dikoreksi lewat Koreksi LJK</b> (guru mapel). Guru: hanya mapel yang dicentang yang bisa diisi kunci, dipindai, dan dinilai. Wakil Kurikulum: tetap bisa semua mapel; yang dicentang hanya tanda mapel yang diajarnya.</span><div class="row" style="gap:6px 14px;flex-wrap:wrap">${(() => { const pil = String(u.mapel || '').split(';').filter(Boolean); return [...new Set(semuaMapelTok().concat(pil))].sort().map(m => `<label class="tick" style="display:flex;gap:6px;align-items:center"><input type="checkbox" class="uMp" value="${esc(m)}" ${pil.indexOf(m) >= 0 ? 'checked' : ''}>${esc(m)}</label>`).join('') || '<span class="help">Belum ada mapel di Jadwal Tes.</span>'; })()}</div></div>
  <p class="help"><b>Admin</b>: semua menu · <b>Kepala Sekolah</b>: dashboard &amp; seluruh laporan (hanya lihat) · <b>Waka Kurikulum</b>: laporan + Jadwal Tes (termasuk Pengawas Ruang) + Pengawasan · <b>Pengawas</b> (guru mapel): jadwal, lapor kehadiran, dan Koreksi LJK untuk mapel yang ditugaskan.</p>${u.id_user ? '' : '<p class="help"><b>PIN awal = username</b> (wajib diganti saat login pertama).</p>'}<div id="uErr" class="err"></div>`, foot: `<button class="btn ghost" data-act="closeModal">Batal</button><button class="btn" id="uOk">Simpan</button>` });
  $('#uP').onchange = () => { $('#uJW').style.display = $('#uP').value === 'Waka Kurikulum' ? 'flex' : 'none'; $('#uMW').style.display = ($('#uP').value === 'Pengawas' || $('#uP').value === 'Waka Kurikulum') ? 'block' : 'none'; };
  $('#uOk').onclick = async () => { $('#uOk').disabled = true; const r = await rpc('pengguna.simpan', { mapel: [...document.querySelectorAll('.uMp:checked')].map(x => x.value), juga_pengawas: $('#uP').value === 'Waka Kurikulum' && $('#uJ').checked ? 'Y' : '', id_user: u.id_user, nama: $('#uN').value, username: $('#uU').value, peran: $('#uP').value, aktif: $('#uA').value }); if (!r.ok) { $('#uErr').textContent = r.message; $('#uOk').disabled = false; return; } D.pengguna = r.data.pengguna; closeModal(); render('pengguna'); toast(r.data.pinAwal ? `Akun dibuat. PIN awal = ${r.data.pinAwal}` : 'Akun disimpan', 'ok', 4500); };
};
ACT.usPin = el => confirmBox('Reset PIN?', 'PIN dikembalikan ke username dan pengguna akan keluar dari semua perangkat.', 'Reset PIN', async () => { const u = D.pengguna.find(x => x.id_user === el.dataset.id), r = await rpc('pengguna.resetPin', { id_user: el.dataset.id }); if (!r.ok) return toast(r.message, 'bad'); D.pengguna = r.data.pengguna; render('pengguna'); pinInfo(u.nama, r.data.pin); });
ACT.usTpl = async () => {
  try { await lib('xlsx'); } catch (e) { return toast(e.message, 'bad'); }
  const akun = [['nama', 'username', 'peran'], ['Budi Santoso, S.Pd', 'budi.santoso', 'Pengawas'], ['Siti Aminah, S.Pd', 'siti.aminah', 'Pengawas'], ['Drs. Ahmad Fauzi', 'kepsek', 'Kepala Sekolah'], ['Rina Wulandari, M.Pd', 'waka.kurikulum', 'Waka Kurikulum']];
  const pet = [['PETUNJUK PENGISIAN TEMPLATE AKUN SIMA'], [''], ['• nama : nama lengkap pengguna.'], ['• username : 3–30 karakter huruf kecil, angka, titik (.), strip (-), atau underscore (_). Tanpa spasi.'], ['• peran : Pengawas / Kepala Sekolah / Waka Kurikulum / Admin.'], ['• PIN awal = username. Setiap pengguna WAJIB mengganti PIN saat login pertama.'], ['• Username yang sudah terdaftar dilewati (atau diperbarui bila opsi "Perbarui" dicentang).'], [''], ['Hapus baris contoh lalu isi data Anda. Unggah lewat Data Master → Akun & PIN → Impor Akun.']];
  const wb = XLSX.utils.book_new(); [['Akun', akun, [28, 22, 18]], ['Petunjuk', pet, [100]]].forEach(([nm, a, w]) => { const ws = XLSX.utils.aoa_to_sheet(a); ws['!cols'] = w.map(x => ({ wch: x })); XLSX.utils.book_append_sheet(wb, ws, nm); });
  XLSX.writeFile(wb, 'template-akun-sima.xlsx');
};
ACT.usFile = () => $('#fa').click();
async function bacaAkun(file) {
  try { await lib('xlsx'); } catch (e) { return toast(e.message, 'bad'); }
  let rows; try { const wb = XLSX.read(await file.arrayBuffer(), { type: 'array' }), sh = wb.SheetNames.find(n => nk(n) === 'akun') || wb.SheetNames[0]; rows = XLSX.utils.sheet_to_json(wb.Sheets[sh], { defval: '', raw: false }).map(r => { const o = {}; Object.keys(r).forEach(c => o[nk(c)] = String(r[c]).trim()); return o; }); } catch (e) { return toast('File tidak bisa dibaca: ' + e.message, 'bad'); }
  if (!rows.length) return toast('File kosong.', 'bad');
  if (!('nama' in rows[0]) || !('username' in rows[0])) return modal({ title: 'Kolom wajib tidak ditemukan', body: `<div class="note bad">${ic('alert')}<span>File harus memiliki kolom <b>nama</b>, <b>username</b>, dan <b>peran</b>. Gunakan tombol <b>Template Excel</b>.</span></div>` });
  const ok = [], err = [], seen = {}, ada = {}; (D.pengguna || []).forEach(u => ada[u.username.toLowerCase()] = 1);
  rows.forEach((r, i) => { const n = i + 2, un = String(r.username || '').toLowerCase().trim(); if (!r.nama && !un) return; const pr = PERAN_LIST.find(p => p.toLowerCase() === String(r.peran || 'Pengawas').toLowerCase());
    if (!r.nama) return err.push(`Baris ${n}: nama kosong.`); if (!/^[a-z0-9._-]{3,30}$/.test(un)) return err.push(`Baris ${n}: username "${un}" tidak valid (3–30 huruf kecil/angka/titik/strip/underscore).`); if (!pr) return err.push(`Baris ${n}: peran "${r.peran}" tidak dikenal.`); if (seen[un]) return err.push(`Baris ${n}: username "${un}" ganda di file.`); seen[un] = 1; ok.push({ nama: r.nama, username: un, peran: pr, baru: !ada[un] }); });
  const baru = ok.filter(x => x.baru).length;
  modal({ title: 'Pratinjau impor akun', wide: true, sticky: true, body: `<div class="sum" style="margin-bottom:14px"><div class="stat t"><b>${baru}</b><span>AKUN BARU</span></div><div class="stat b"><b>${ok.length - baru}</b><span>SUDAH ADA</span></div><div class="stat ${err.length ? 'o' : 'y'}"><b>${err.length}</b><span>BERMASALAH</span></div></div>
  ${err.length ? `<div class="note bad" style="margin-bottom:12px">${ic('alert')}<div><b>Perbaiki file lalu unggah ulang:</b><ul style="margin:6px 0 0 18px;padding:0">${err.slice(0, 10).map(e => `<li>${esc(e)}</li>`).join('')}</ul></div></div>` : `<div class="note ok" style="margin-bottom:12px">${ic('check')}<span>Semua baris valid. PIN awal tiap akun baru = username-nya (wajib diganti saat login pertama).</span></div>`}
  <div class="tw"><table><thead><tr><th>Nama</th><th>Username</th><th>Peran</th><th></th></tr></thead><tbody>${ok.slice(0, 10).map(r => `<tr><td>${esc(r.nama)}</td><td>${esc(r.username)}</td><td>${esc(r.peran)}</td><td>${r.baru ? pill('H', 'baru') : pill('mute', 'sudah ada')}</td></tr>`).join('')}</tbody></table></div>
  <label style="display:flex;gap:8px;align-items:center;min-height:44px;margin-top:10px"><input type="checkbox" id="akPer"> Perbarui nama &amp; peran akun yang sudah ada (PIN tidak berubah)</label><div id="akProg" class="hidden" style="margin-top:10px"><div class="prog"><i style="width:0"></i></div></div>`,
    foot: `<button class="btn ghost" data-act="closeModal">Batal</button><button class="btn" id="akOk" ${err.length || !ok.length ? 'disabled' : ''}>${ic('check')}Impor ${ok.length} akun</button>` });
  $('#akOk').onclick = async () => {
    $('#akOk').disabled = true; $('#akProg').classList.remove('hidden'); const per = $('#akPer').checked; let b = 0, u = 0, l = 0, last = null;
    for (let i = 0; i < ok.length; i += 25) { const r = await rpc('pengguna.impor', { baris: ok.slice(i, i + 25).map(x => ({ nama: x.nama, username: x.username, peran: x.peran })), perbarui: per }); if (!r.ok) { toast(r.message, 'bad', 7000); $('#akOk').disabled = false; return; } b += r.data.baru; u += r.data.diperbarui; l += r.data.dilewati; last = r.data.pengguna; $('#akProg i').style.width = Math.min(100, Math.round((i + 25) / ok.length * 100)) + '%'; }
    if (last) D.pengguna = last; closeModal(); render('pengguna'); toast(`Impor selesai: ${b} baru, ${u} diperbarui, ${l} dilewati. PIN awal = username.`, 'ok', 5000);
  };
}

/* ============ PENGATURAN ============ */
const IMPOR_SHEETS = ['Pengaturan', 'Ruang', 'Kelas', 'Peserta', 'Pengguna', 'Periode', 'Sesi', 'JadwalMapel', 'JadwalPengawas', 'AlokasiKelasRuang', 'Penempatan', 'LaporanSesi', 'Kehadiran', 'Susulan', 'CBT_Paket', 'CBT_Soal', 'CBT_Sesi', 'CBT_Pelanggaran'];
const pinForm = () => `<div class="row"><label class="field"><span>PIN lama</span><input class="inp" type="password" id="pnL" autocomplete="current-password"></label><label class="field"><span>PIN baru (min. 6 karakter)</span><input class="inp" type="password" id="pnB" autocomplete="new-password"></label></div><div id="pnErr" class="err"></div><button class="btn" data-act="gantiPin" style="margin-top:12px">${ic('lock')}Ganti PIN</button>`;
VIEWS.pengaturan = () => { const P = D.pengaturan || {}; return `<div class="grid g2"><div class="card"><div class="card-h"><h3>Identitas Madrasah</h3></div>
  ${[['nama_madrasah', 'Nama madrasah'], ['alamat_madrasah', 'Alamat (untuk kop)'], ['kota', 'Kota (untuk tanggal tanda tangan)'], ['nama_penandatangan', 'Nama penandatangan'], ['jabatan_penandatangan', 'Jabatan penandatangan'], ['logo_url', 'Link / ID file logo di Google Drive']].map(([k, l]) => `<label class="field"><span>${l}</span><input class="inp" id="pg_${k}" value="${esc(P[k] || '')}"></label>`).join('')}
  <p class="help">Logo: unggah gambar (PNG/JPG &lt; 400 KB) ke folder aplikasi di Drive, lalu tempel link-nya.</p><button class="btn" data-act="pgSave" style="margin-top:12px">${ic('check')}Simpan</button></div>
  <div class="card"><div class="card-h"><h3>Keamanan</h3></div>${pinForm()}<hr style="border:0;border-top:1px solid var(--line);margin:22px 0"><p class="help">Lupa PIN Admin? Jalankan fungsi <span class="kbd">resetPinAdmin</span> dari editor Apps Script.</p></div></div>
  <div class="card" style="margin-top:20px"><div class="card-h"><h3>Impor Data dari Spreadsheet SIMA/SADIRA Lain</h3></div>
  <p class="help" style="margin-bottom:12px">Pindahkan data dari versi/periode lama tanpa menyentuh sumbernya (hanya dibaca). Aman diulang: data yang sama tidak digandakan. Gunakan akun Google yang sama. Sesi login &amp; akun Admin lama tidak ikut; PIN pengawas yang diimpor dibuat baru.</p>
  <label class="field"><span>Link / ID spreadsheet sumber</span><input class="inp" id="imSrc" placeholder="https://docs.google.com/spreadsheets/d/…"></label>
  <div class="toolbar" style="margin-top:12px">${IMPOR_SHEETS.map(s => `<label style="display:flex;gap:6px;align-items:center;min-height:36px"><input type="checkbox" class="imS" value="${s}" checked> ${s}</label>`).join('')}</div>
  <label style="display:flex;gap:8px;align-items:center;min-height:40px"><input type="checkbox" id="imT"> Timpa data yang sudah ada di aplikasi ini (default mati)</label>
  <div style="display:flex;gap:10px;margin-top:12px;flex-wrap:wrap"><button class="btn ghost" data-act="imDry">Pindai (dry-run)</button><button class="btn" data-act="imRun">Jalankan Impor</button></div><div id="imRes" style="margin-top:16px"></div></div>`; };
ACT.pgSave = async el => { const p = {}; KUNCI.forEach(k => p[k] = $('#pg_' + k).value); el.disabled = true; const r = await rpc('pengaturan.simpan', p); el.disabled = false; if (!r.ok) return toast(r.message, 'bad'); D.pengaturan = r.data.pengaturan; D.logoData = r.data.logoData; refreshChrome(); toast('Pengaturan disimpan', 'ok'); if (p.logo_url && !r.data.logoData) toast('Logo belum terbaca. Pastikan file gambar < 400 KB & milik akun aplikasi.', 'bad'); };
const KUNCI = ['nama_madrasah', 'alamat_madrasah', 'kota', 'nama_penandatangan', 'jabatan_penandatangan', 'logo_url'];
ACT.gantiPin = async el => { const l = $('#pnL').value, b = $('#pnB').value; if (b.length < 6) return $('#pnErr').textContent = 'PIN baru minimal 6 karakter.'; el.disabled = true; const r = await rpc('akun.gantiPin', { lama: l, baru: b }); el.disabled = false; if (!r.ok) return $('#pnErr').textContent = r.message; S.token = r.data.token; S.exp = decodeExp(S.token); saveSess(); $('#pnErr').textContent = ''; $('#pnL').value = $('#pnB').value = ''; toast('PIN berhasil diganti', 'ok'); };
async function imporJalan(dry, el) {
  const src = $('#imSrc').value.trim(); if (!src) return toast('Isi link/ID spreadsheet sumber.', 'bad');
  const go2 = async () => { el.disabled = true; $('#imRes').innerHTML = '<div class="skel"></div>'; const r = await rpc('impor.jalankan', { source: src, dryRun: dry, timpa: $('#imT').checked, sheets: $$('.imS:checked').map(x => x.value) }); el.disabled = false; if (!r.ok) { $('#imRes').innerHTML = `<div class="note bad">${ic('alert')}<span>${esc(r.message)}</span></div>`; return; }
    const d = r.data; $('#imRes').innerHTML = `<div class="note ${dry ? '' : 'ok'}" style="margin-bottom:10px">${ic(dry ? 'search' : 'check')}<span>${dry ? 'Hasil pindai — belum ada data yang ditulis.' : 'Impor selesai.'}</span></div><div class="tw"><table><thead><tr><th>Data</th><th class="n">Di sumber</th><th class="n">Ditambah</th><th class="n">Diperbarui</th><th class="n">Dilewati</th></tr></thead><tbody>${Object.keys(d.laporan).map(k => `<tr><td>${esc(k)}</td><td class="n">${d.laporan[k].sumber}</td><td class="n">${d.laporan[k].inserted}</td><td class="n">${d.laporan[k].updated}</td><td class="n">${d.laporan[k].skipped}</td></tr>`).join('')}</tbody></table></div>${d.warnings.map(w => `<div class="note" style="margin-top:8px">${ic('alert')}<span>${esc(w)}</span></div>`).join('')}${d.pinBaru.length ? `<div class="tw" style="margin-top:10px"><table><thead><tr><th>Username</th><th>PIN baru (sekali tampil)</th></tr></thead><tbody>${d.pinBaru.map(p => `<tr><td>${esc(p.username)}</td><td><span class="kbd">${esc(p.pin)}</span></td></tr>`).join('')}</tbody></table></div>` : ''}`;
    if (!dry) { S.mx = S.jd = S.rv = null; fetchBoot(true); } };
  if (dry) go2(); else confirmBox('Jalankan impor?', 'Data dari sumber akan digabung ke aplikasi ini (tanpa menggandakan). Sumber tidak diubah.', 'Jalankan', go2);
}
ACT.imDry = el => imporJalan(true, el); ACT.imRun = el => imporJalan(false, el);

/* ============ PENGAWAS (HP-first) ============ */
function mapelRuang(sid, no) { const jj = [...new Set((IX.penR[no] || []).map(x => (IX.pm[x.id_peserta] || {}).jenjang))]; return mapelSesi(sid, jj); }
const pjSembunyi = () => { try { return localStorage.getItem('sima_pj_sembunyi') === '1'; } catch (e) { return false; } };
INP.pjSembunyi = el => { try { localStorage.setItem('sima_pj_sembunyi', el.checked ? '1' : '0'); } catch (e) { } render('pjadwal'); };
VIEWS.pjadwal = () => {
  const t = tugasSaya(), now = todayStr() + ' ' + pad(new Date().getHours()) + ':' + pad(new Date().getMinutes()), nx = t.find(x => !IX.lap[x.id_sesi + '|' + x.no_ruang] && (x.sesi.tanggal + ' ' + x.sesi.jam_selesai) >= now);
  const card = x => { const l = IX.lap[x.id_sesi + '|' + x.no_ruang]; return `<button class="tugas ${nx === x ? 'next' : ''}" data-act="pBuka" data-s="${esc(x.id_sesi)}" data-r="${esc(x.no_ruang)}"><div style="display:flex;gap:8px;align-items:center"><h4 style="flex:1">Ruang ${esc(x.no_ruang)} · ${esc(x.sesi.label || 'Sesi')}</h4>${l ? pill('H', 'Terkirim') : laporTerkunci(x.id_sesi, x.no_ruang) ? pill('mute', 'Terkunci') : (nx === x ? pill('U', 'Berikutnya') : pill('mute', 'Belum'))}</div><div class="help">${esc(tglPanjang(x.sesi.tanggal))} · ${esc(x.sesi.jam_mulai)}–${esc(x.sesi.jam_selesai)}</div><div style="margin-top:4px;font-weight:700">${esc(mapelRuang(x.id_sesi, x.no_ruang))}</div><div class="help">${(IX.penR[x.no_ruang] || []).length} peserta${laporTerkunci(x.id_sesi, x.no_ruang) ? ' · laporan ' + infoKunci(x.sesi).toLowerCase() : ''}</div></button>`; };
  if (!t.length) return `<div class="card">${kosong('cal', 'Belum ada tugas pengawasan untuk Anda pada periode ini.')}</div>`;
  const lewat = x => (x.sesi.tanggal + ' ' + x.sesi.jam_selesai) < now, sembunyi = pjSembunyi(), nLewat = t.filter(lewat).length, tt = sembunyi ? t.filter(x => !lewat(x)) : t;
  const grp = {}; tt.forEach(x => (grp[x.sesi.tanggal] = grp[x.sesi.tanggal] || []).push(x));
  const bar = nLewat ? `<div class="card" style="margin-bottom:12px;padding:10px 14px"><label style="display:flex;gap:10px;align-items:center;cursor:pointer;font-weight:600"><input type="checkbox" style="width:22px;height:22px" data-ch="pjSembunyi" ${sembunyi ? 'checked' : ''}> Sembunyikan jadwal yang sudah lewat <span class="help" style="font-weight:400">(${nLewat})</span></label></div>` : '';
  return bar + (nx ? `<div class="card" style="margin-bottom:16px;background:var(--teal);color:#10302D"><div style="font-weight:800;letter-spacing:1px;font-size:12px">TUGAS BERIKUTNYA</div><div class="big">Ruang ${esc(nx.no_ruang)}</div><div style="font-weight:700">${esc(tglPanjang(nx.sesi.tanggal))} · ${esc(nx.sesi.jam_mulai)}–${esc(nx.sesi.jam_selesai)}</div>${laporTerkunci(nx.id_sesi, nx.no_ruang) ? `<div class="help" style="margin-top:10px;color:#10302D;font-weight:700">${ic('clock')}Laporan dibuka saat sesi dimulai (${esc(nx.sesi.jam_mulai)})</div>` : `<button class="btn block" style="margin-top:12px;background:#10302D;color:#fff" data-act="pBuka" data-s="${esc(nx.id_sesi)}" data-r="${esc(nx.no_ruang)}">${ic('clip')}Mulai Lapor</button>`}</div>` : '')
    + (!tt.length ? `<div class="card">${kosong('cal', 'Semua jadwal sudah lewat dan disembunyikan.')}</div>` : '') + Object.keys(grp).sort().map(d => `<h3 style="margin:18px 4px 10px;font-size:15px;color:var(--muted)">${esc(tglPanjang(d))}</h3>${grp[d].map(card).join('')}`).join('');
};
const laporTerkunci = (sid, no) => laporKunci() && !IX.lap[sid + '|' + no] && !sesiMulai(IX.sm[sid]);
const infoKunci = s => `Dibuka ${tglKK(s.tanggal)} ${s.jam_mulai}`;
ACT.pBuka = el => { if (laporTerkunci(el.dataset.s, el.dataset.r)) { const s = IX.sm[el.dataset.s] || {}; return toast('Laporan baru dapat dibuka mulai sesi dimulai: ' + infoKunci(s) + '.', 'bad'); } abOpen(el.dataset.s, el.dataset.r, false); go('plapor'); };
VIEWS.plapor = () => {
  const ab = S.ab;
  if (!ab) { const t = tugasSaya().filter(x => !IX.lap[x.id_sesi + '|' + x.no_ruang]); return `<div class="card"><div class="card-h"><h3>Pilih ruang untuk dilaporkan</h3></div>${t.length ? t.map(x => `<button class="tugas" style="${laporTerkunci(x.id_sesi, x.no_ruang) ? 'opacity:.55' : ''}" data-act="pBuka" data-s="${esc(x.id_sesi)}" data-r="${esc(x.no_ruang)}"><h4>Ruang ${esc(x.no_ruang)} · ${esc(x.sesi.label || '')}</h4><div class="help">${esc(tglKK(x.sesi.tanggal))} ${esc(x.sesi.jam_mulai)}${laporTerkunci(x.id_sesi, x.no_ruang) ? ' · 🔒 ' + esc(infoKunci(x.sesi).toLowerCase()) : ''}</div></button>`).join('') : kosong('check', 'Semua laporan sudah terkirim. Terima kasih!')}</div>`; }
  const s = IX.sm[ab.sid] || {};
  return `<div class="card"><div style="display:flex;gap:10px;align-items:center"><div style="flex:1"><h3 style="font-size:20px">Ruang ${esc(ab.no)} · ${esc(s.label || '')}</h3><div class="help">${esc(tglPanjang(s.tanggal))} · ${esc(s.jam_mulai)}–${esc(s.jam_selesai)}</div><div style="font-weight:700">${esc(mapelRuang(ab.sid, ab.no))}</div></div><button class="ibtn" data-act="pTutup" aria-label="Kembali">${ic('x')}</button></div><div id="abBox">${abHtml(ab)}</div>
  ${ab.locked ? `<div class="savebar"><span>Laporan terkirim & terkunci</span><button class="btn danger" data-act="lapBatal" data-s="${esc(ab.sid)}" data-r="${esc(ab.no)}">Batal Kirim</button></div>` : `<div class="savebar"><span>Draf tersimpan di perangkat</span><button class="btn warn" data-act="pKirim">${ic('send')}Kirim Laporan Sesi</button></div>`}</div>`;
};
ACT.pTutup = () => { S.ab = null; S.ui.editing = false; go('pjadwal'); };
ACT.pKirim = () => { if (S.ab && laporTerkunci(S.ab.sid, S.ab.no)) return toast('Laporan baru dapat dikirim mulai sesi dimulai.', 'bad'); abSubmit(() => go('priwayat')); };
VIEWS.priwayat = () => {
  const l = D.laporan.filter(x => !wakaPgw() || D.jp.some(j => j.id_pengawas === S.me.id && j.id_sesi === x.id_sesi && j.no_ruang === x.no_ruang)).sort((a, b) => b.waktu_kirim.localeCompare(a.waktu_kirim));
  return `<div class="card"><div class="card-h"><h3>Laporan yang Sudah Terkirim</h3></div>${l.length ? l.map(x => { const s = IX.sm[x.id_sesi] || {}, ab = IX.keh[x.id_sesi + '|' + x.no_ruang] || [], c = { S: 0, I: 0, A: 0 }; ab.forEach(a => c[a.status]++); const tot = (IX.penR[x.no_ruang] || []).length;
    return `<button class="tugas" data-act="pBuka" data-s="${esc(x.id_sesi)}" data-r="${esc(x.no_ruang)}"><div style="display:flex;gap:8px;align-items:center"><h4 style="flex:1">Ruang ${esc(x.no_ruang)} · ${esc(s.label || '')}</h4>${pill('H', 'Terkirim')}</div><div class="help">${esc(tglKK(s.tanggal))} · dikirim ${esc(new Date(x.waktu_kirim).toLocaleString('id-ID', { dateStyle: 'short', timeStyle: 'short' }))}</div><div style="margin-top:6px;display:flex;gap:6px;flex-wrap:wrap">${pill('H', 'H ' + (tot - ab.length))} ${c.S ? pill('S', 'S ' + c.S) : ''} ${c.I ? pill('I', 'I ' + c.I) : ''} ${c.A ? pill('A', 'A ' + c.A) : ''}</div></button>`; }).join('') : kosong('list', 'Belum ada laporan terkirim.')}</div>`;
};
VIEWS.pakun = () => `<div class="card"><div style="display:flex;gap:14px;align-items:center;margin-bottom:18px"><div class="avatar" style="width:56px;height:56px;font-size:22px">${esc((S.me.nama || '?')[0])}</div><div><h3>${esc(S.me.nama)}</h3><div class="help">${esc(S.me.peran)} · @${esc(S.me.username)}</div></div></div>
  <h4 style="margin-bottom:6px">Ganti PIN</h4>${pinForm()}<hr style="border:0;border-top:1px solid var(--line);margin:22px 0"><div style="display:flex;gap:10px;flex-wrap:wrap"><button class="btn ghost" data-act="tema">Ganti tema</button><button class="btn danger" data-act="logout">${ic('out')}Keluar</button></div></div>`;

/* ============ TEMPLATE JADWAL ============ */
AFTER.jadwal = () => { const f = $('#fj'); if (f) f.onchange = e => { if (e.target.files[0]) bacaJadwal(e.target.files[0]); e.target.value = ''; }; };
function seninDepan() { const d = new Date(); d.setDate(d.getDate() + ((8 - d.getDay()) % 7 || 7)); return d; }
const ymd = d => d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate());
ACT.jdTpl = async () => {
  try { await lib('xlsx'); } catch (e) { return toast(e.message, 'bad'); }
  const mon = seninDepan(), hari = [0, 1, 2].map(i => { const d = new Date(mon); d.setDate(d.getDate() + i); return ymd(d); }), jam = [['07:30', '09:30'], ['10:00', '12:00']];
  const mp = [['Matematika', 'Fisika', 'Kimia'], ['Bahasa Indonesia', 'Bahasa Inggris', 'Sejarah'], ['Fikih', 'Akidah Akhlak', 'Tafsir'], ['Biologi', 'Ekonomi', 'Geografi'], ['Bahasa Arab', 'Bahasa Arab', 'Bahasa Arab'], ['PAI', 'PKn', 'Seni Budaya']];
  const jad = [['tanggal', 'jam_mulai', 'jam_selesai', 'label', 'mapel_X', 'mapel_XI', 'mapel_XII']]; let n = 0;
  hari.forEach((t, d) => jam.forEach((j, s) => { jad.push([t, j[0], j[1], 'Hari ' + (d + 1) + ' Sesi ' + (s + 1), ...mp[n % mp.length]]); n++; }));
  const pg = pgwList(), ru = ruangAktif().map(r => r.no_ruang), awas = [['tanggal', 'jam_mulai', 'no_ruang', 'username_pengawas']];
  ru.slice(0, 3).forEach((r, i) => awas.push([hari[0], jam[0][0], r, pg.length ? pg[i % pg.length].username : 'pengawas1']));
  const ref = [['no_ruang', 'kelas_asal', 'kapasitas', '', 'username_pengawas', 'nama']]; for (let i = 0; i < Math.max(ru.length, pg.length); i++) { const r = ruangAktif()[i], u = pg[i]; ref.push([r ? r.no_ruang : '', r ? r.nama_ruang : '', r ? r.kapasitas : '', '', u ? u.username : '', u ? u.nama : '']); }
  const pet = [['PETUNJUK PENGISIAN TEMPLATE JADWAL TES SIMA'], [''], ['Sheet "Jadwal"  → satu baris = satu sesi.'], ['  • tanggal : YYYY-MM-DD (mis. 2026-05-12) atau tanggal biasa Excel.'], ['  • jam_mulai / jam_selesai : HH:MM (mis. 07:30).'], ['  • label : nama sesi (opsional).'], ['  • mapel_X / mapel_XI / mapel_XII : mata pelajaran tiap jenjang (boleh dikosongkan / beda tiap jenjang).'], [''], ['Sheet "Pengawas" (opsional) → satu baris = satu ruang pada satu sesi.'], ['  • tanggal + jam_mulai HARUS sama dengan baris di sheet Jadwal.'], ['  • no_ruang : lihat sheet Referensi.  • username_pengawas : lihat sheet Referensi.'], [''], ['Setelah diisi: menu Jadwal Tes → "Unggah Jadwal" → periksa pratinjau → "Simpan Jadwal".']];
  const wb = XLSX.utils.book_new(); [['Jadwal', jad, [12, 10, 12, 18, 18, 18, 18]], ['Pengawas', awas, [12, 10, 10, 22]], ['Referensi', ref, [10, 16, 10, 3, 20, 24]], ['Petunjuk', pet, [100]]].forEach(([nm, a, w]) => { const ws = XLSX.utils.aoa_to_sheet(a); ws['!cols'] = w.map(x => ({ wch: x })); XLSX.utils.book_append_sheet(wb, ws, nm); });
  XLSX.writeFile(wb, 'template-jadwal-tes-sadira.xlsx');
};
const xlTgl = v => { if (typeof v === 'number' && v > 20000) { const d = new Date(Math.round((v - 25569) * 864e5)); return d.getUTCFullYear() + '-' + pad(d.getUTCMonth() + 1) + '-' + pad(d.getUTCDate()); } const s = String(v).trim(); let m = /^(\d{4})[-\/.](\d{1,2})[-\/.](\d{1,2})/.exec(s); if (!m) { m = /^(\d{1,2})[-\/.](\d{1,2})[-\/.](\d{4})$/.exec(s); if (m) m = [m[0], m[3], m[2], m[1]]; } if (!m || +m[2] < 1 || +m[2] > 12 || +m[3] < 1 || +m[3] > 31) return ''; return m[1] + '-' + pad(+m[2]) + '-' + pad(+m[3]); };
const xlJam = v => { if (typeof v === 'number' && v >= 0 && v < 1.0001) { const mn = Math.round(v * 1440); return pad(Math.floor(mn / 60) % 24) + ':' + pad(mn % 60); } const m = /(\d{1,2})[:.](\d{2})/.exec(String(v)); return m && +m[1] < 24 && +m[2] < 60 ? pad(+m[1]) + ':' + m[2] : ''; };
const nk = s => String(s).toLowerCase().replace(/[^a-z0-9]/g, '');
async function bacaJadwal(file) {
  try { await lib('xlsx'); } catch (e) { return toast(e.message, 'bad'); }
  let wb; try { wb = XLSX.read(await file.arrayBuffer(), { type: 'array' }); } catch (e) { return toast('File tidak bisa dibaca: ' + e.message, 'bad'); }
  const sh = n => { const k = wb.SheetNames.find(x => nk(x) === n); return k ? XLSX.utils.sheet_to_json(wb.Sheets[k], { defval: '', raw: true }).map(r => { const o = {}; Object.keys(r).forEach(c => o[nk(c)] = r[c]); return o; }) : null; };
  const J = sh('jadwal'), P = sh('pengawas') || []; if (!J) return modal({ title: 'Sheet tidak ditemukan', body: `<div class="note bad">${ic('alert')}<span>File harus memuat sheet bernama <b>Jadwal</b>. Gunakan tombol <b>Template Excel</b>.</span></div>` });
  const err = [], sesi = [], seen = {}, users = {}; pgwList().forEach(u => users[u.username.toLowerCase()] = u); const rooms = {}; D.ruang.forEach(r => rooms[r.no_ruang] = 1);
  J.forEach((r, i) => { const n = i + 2; if (!r.tanggal && !r.jammulai && !r.jamselesai) return; const t = xlTgl(r.tanggal), a = xlJam(r.jammulai), b = xlJam(r.jamselesai);
    if (!t) return err.push(`Jadwal baris ${n}: tanggal tidak valid.`); if (!a || !b) return err.push(`Jadwal baris ${n}: jam mulai/selesai tidak valid (HH:MM).`); if (b <= a) return err.push(`Jadwal baris ${n}: jam selesai harus setelah jam mulai.`);
    const key = t + '|' + a; if (seen[key]) return err.push(`Jadwal baris ${n}: sesi ${t} ${a} ganda.`); seen[key] = 1;
    sesi.push({ key, tanggal: t, jam_mulai: a, jam_selesai: b, label: String(r.label || '').trim() || ('Sesi ' + (sesi.length + 1)), mapel_X: String(r.mapelx || '').trim(), mapel_XI: String(r.mapelxi || '').trim(), mapel_XII: String(r.mapelxii || '').trim() }); });
  const jp = []; P.forEach((r, i) => { const n = i + 2; if (!r.tanggal && !r.noruang && !r.usernamepengawas) return; const t = xlTgl(r.tanggal), a = xlJam(r.jammulai), key = t + '|' + a, no = /^\d+$/.test(String(r.noruang).trim()) ? pad(String(r.noruang).trim()) : String(r.noruang).trim(), un = String(r.usernamepengawas || r.username || r.pengawas || '').trim().toLowerCase();
    if (!seen[key]) return err.push(`Pengawas baris ${n}: sesi ${t || '?'} ${a || '?'} tidak ada di sheet Jadwal.`); if (!rooms[no]) return err.push(`Pengawas baris ${n}: ruang "${no}" tidak ada.`); if (!users[un]) return err.push(`Pengawas baris ${n}: username "${un}" tidak ditemukan/nonaktif.`);
    if (jp.some(x => x.key === key && x.no_ruang === no)) return err.push(`Pengawas baris ${n}: ruang ${no} ganda pada sesi yang sama.`); jp.push({ key, no_ruang: no, id_user: users[un].id_user }); });
  modal({ title: 'Pratinjau impor jadwal', wide: true, sticky: true, body: `<div class="sum" style="margin-bottom:14px"><div class="stat t"><b>${sesi.length}</b><span>SESI</span></div><div class="stat b"><b>${jp.length}</b><span>PENUGASAN</span></div><div class="stat ${err.length ? 'o' : 'y'}"><b>${err.length}</b><span>BERMASALAH</span></div></div>
  ${err.length ? `<div class="note bad" style="margin-bottom:12px">${ic('alert')}<div><b>Perbaiki file lalu unggah ulang:</b><ul style="margin:6px 0 0 18px;padding:0">${err.slice(0, 10).map(e => `<li>${esc(e)}</li>`).join('')}</ul>${err.length > 10 ? `<div>…dan ${err.length - 10} lainnya.</div>` : ''}</div></div>` : `<div class="note ok" style="margin-bottom:12px">${ic('check')}<span>Semua baris valid. Setelah diterapkan, periksa lalu tekan <b>Simpan Jadwal</b>.</span></div>`}
  <div class="tw"><table><thead><tr><th>Tanggal</th><th>Jam</th><th>Label</th><th>X</th><th>XI</th><th>XII</th></tr></thead><tbody>${sesi.slice(0, 8).map(s => `<tr><td>${esc(tglKK(s.tanggal))}</td><td>${esc(s.jam_mulai)}–${esc(s.jam_selesai)}</td><td>${esc(s.label)}</td><td>${esc(s.mapel_X)}</td><td>${esc(s.mapel_XI)}</td><td>${esc(s.mapel_XII)}</td></tr>`).join('')}</tbody></table></div>
  <div class="row" style="margin-top:14px"><label style="display:flex;gap:8px;align-items:center;min-height:44px"><input type="radio" name="jmode" value="tambah" checked> Tambahkan ke jadwal yang ada</label><label style="display:flex;gap:8px;align-items:center;min-height:44px"><input type="radio" name="jmode" value="ganti"> Ganti jadwal (sesi yang sudah punya laporan dipertahankan)</label></div>`,
    foot: `<button class="btn ghost" data-act="closeModal">Batal</button><button class="btn" id="jdOk" ${err.length || !sesi.length ? 'disabled' : ''}>${ic('check')}Terapkan ${sesi.length} sesi</button>` });
  $('#jdOk').onclick = () => { const mode = (document.querySelector('input[name="jmode"]:checked') || {}).value; closeModal(); terapkanJadwal(sesi, jp, mode); };
}
function terapkanJadwal(sesi, jp, mode) {
  jdInit(); const J = S.jd; if (mode === 'ganti') { const keep = new Set(D.laporan.map(l => l.id_sesi)); J.sesi = J.sesi.filter(s => keep.has(s.id_sesi)); J.mapel = J.mapel.filter(m => keep.has(m.id_sesi)); J.jp = J.jp.filter(x => keep.has(x.id_sesi)); }
  const ada = new Set(J.sesi.map(s => s.tanggal + '|' + s.jam_mulai)); let n = 0, dl = 0;
  sesi.forEach(s => { if (ada.has(s.key)) { dl++; return; } n++; const id = uidc('S'); J.sesi.push({ id_sesi: id, id_periode: D.id_periode, tanggal: s.tanggal, jam_mulai: s.jam_mulai, jam_selesai: s.jam_selesai, label: s.label }); ['X', 'XI', 'XII'].forEach(j => { if (s['mapel_' + j]) J.mapel.push({ id_sesi: id, jenjang: j, mapel: s['mapel_' + j] }); }); jp.filter(p => p.key === s.key).forEach(p => J.jp.push({ id_periode: D.id_periode, id_sesi: id, no_ruang: p.no_ruang, id_pengawas: p.id_user })); });
  J.sesi.sort((a, b) => (a.tanggal + a.jam_mulai).localeCompare(b.tanggal + b.jam_mulai)); S.ui.editing = true; render('jadwal'); toast(`${n} sesi diterapkan${dl ? `, ${dl} dilewati (tanggal & jam sudah ada)` : ''}. Periksa lalu tekan Simpan Jadwal.`, 'ok', 5000);
}
ACT.jdFile = () => $('#fj').click();
ACT.jdGen = () => {
  const m = seninDepan();
  modal({ title: 'Buat jadwal dari template', body: `<p class="help" style="margin-bottom:6px">Membuat sesi per hari secara otomatis. Mapel dan pengawas diisi setelahnya.</p><div class="row"><label class="field"><span>Tanggal mulai</span><input class="inp" type="date" id="gTgl" value="${ymd(m)}"></label><label class="field"><span>Jumlah hari</span><input class="inp" type="number" id="gHari" min="1" max="14" value="3"></label></div>
  <label class="field"><span>Sesi per hari (satu baris = satu sesi, format JJ:MM-JJ:MM)</span><textarea class="inp" id="gSesi" rows="3">07:30-09:30
10:00-12:00</textarea></label>
  <label style="display:flex;gap:8px;align-items:center;min-height:44px"><input type="checkbox" id="gLib" checked> Lewati Sabtu &amp; Minggu</label><label style="display:flex;gap:8px;align-items:center;min-height:44px"><input type="checkbox" id="gKos"> Kosongkan jadwal yang ada (sesi berlaporan dipertahankan)</label><div id="gErr" class="err"></div>`, foot: `<button class="btn ghost" data-act="closeModal">Batal</button><button class="btn" id="gOk">Buat Sesi</button>` });
  $('#gOk').onclick = () => {
    const sl = $('#gSesi').value.split('\n').map(x => x.trim()).filter(Boolean).map(x => { const q = /^(\d{1,2}):(\d{2})\s*-\s*(\d{1,2}):(\d{2})$/.exec(x); return q ? [pad(+q[1]) + ':' + q[2], pad(+q[3]) + ':' + q[4]] : null; });
    if (!sl.length || sl.some(x => !x || x[1] <= x[0])) return $('#gErr').textContent = 'Format sesi: 07:30-09:30 (jam selesai harus setelah jam mulai).';
    const n = Math.max(1, Math.min(14, +$('#gHari').value || 1)), d = new Date($('#gTgl').value + 'T00:00:00'); if (isNaN(d)) return $('#gErr').textContent = 'Tanggal mulai tidak valid.';
    const hasil = []; let h = 0; while (hasil.length < n * sl.length && h < 60) { const wd = d.getDay(); if (!($('#gLib').checked && (wd === 0 || wd === 6))) { const t = ymd(d), hk = hasil.length / sl.length + 1; sl.forEach((j, i) => hasil.push({ key: t + '|' + j[0], tanggal: t, jam_mulai: j[0], jam_selesai: j[1], label: 'Hari ' + hk + ' Sesi ' + (i + 1) })); } d.setDate(d.getDate() + 1); h++; }
    const mode = $('#gKos').checked ? 'ganti' : 'tambah'; closeModal(); terapkanJadwal(hasil, [], mode);
  };
};



/* ============ HALAMAN DEPAN PUBLIK (tanpa login) ============ */
function loginHtml(msg) {
  return `<form id="loginForm" autocomplete="off" novalidate><p class="help">Masuk dengan username dan PIN Anda. Belum pernah masuk? PIN awal sama dengan username (akan diminta diganti).</p>
  <label class="field"><span>Username</span><input class="inp" id="lgUser" autocomplete="username" autocapitalize="none" required></label>
  <label class="field"><span>PIN</span><input class="inp" id="lgPin" type="password" autocomplete="current-password" required></label>
  <div id="lgErr" class="err" role="alert">${esc(msg || '')}</div>
  <button class="btn block" id="lgBtn" type="submit" style="margin-top:16px">Masuk</button></form>`;
}
function bukaLogin(msg) { modal({ title: 'Masuk', body: loginHtml(msg) }); }
ACT.masuk = () => bukaLogin();
const J_LIST = ['X', 'XI', 'XII'];
function renderPublik() {
  const P = S.pub, el = $('#pubJadwal'); if (!P || !el) return;
  $('#pubMadrasah').textContent = P.madrasah || 'MA TPYQ 2 M';
  $('#pubPeriode').textContent = P.periode ? P.periode.nama + (P.periode.tahun_ajaran ? ' · ' + P.periode.tahun_ajaran : '') : 'Belum ada periode';
  if (P.logoData) $('#loginLogo').innerHTML = `<img src="${P.logoData}" alt="Logo">`;
  const tg = [...new Set(P.sesi.map(s => s.tanggal))].sort(), t = todayStr();
  if (!tg.length) { el.innerHTML = kosong('cal', 'Jadwal tes belum dipublikasikan.'); return; }
  let sel = S.ui.pubTgl; if (!tg.includes(sel)) sel = S.ui.pubTgl = tg.includes(t) ? t : (tg.find(x => x >= t) || tg[tg.length - 1]);
  const now = pad(new Date().getHours()) + ':' + pad(new Date().getMinutes()), sl = P.sesi.filter(s => s.tanggal === sel).sort((a, b) => a.jam_mulai.localeCompare(b.jam_mulai));
  el.innerHTML = `<div class="card-h"><h3>Jadwal Tes</h3><span class="help">${esc(tglPanjang(sel))}${sel === t ? ' · hari ini' : ''}</span></div>
  <div class="chips" role="tablist" aria-label="Pilih tanggal">${tg.map(d => { const dt = new Date(d + 'T00:00:00'); return `<button class="chip ${d === sel ? 'on' : ''} ${d === t ? 'today' : ''}" role="tab" aria-selected="${d === sel}" data-act="pubTgl" data-t="${d}"><small>${HARI[dt.getDay()]}</small>${dt.getDate()} ${BULAN[dt.getMonth()].slice(0, 3)}</button>`; }).join('')}</div>
  ${sl.map(s => { const mp = {}; P.mapel.filter(m => m.id_sesi === s.id_sesi).forEach(m => mp[m.jenjang] = m.mapel); const live = sel === t && now >= s.jam_mulai && now <= s.jam_selesai, done = sel === t && now > s.jam_selesai, pgw = (P.pengawas || []).filter(x => x.id_sesi === s.id_sesi);
    return `<article class="psesi ${live ? 'now' : ''}"><div style="display:flex;gap:8px;align-items:center;flex-wrap:wrap"><h4 style="flex:1">${esc(s.label || 'Sesi')} · ${esc(s.jam_mulai)}–${esc(s.jam_selesai)}</h4>${live ? pill('H', 'Sedang berlangsung') : done ? pill('mute', 'Selesai') : ''}</div>${J_LIST.map(j => `<div class="mp"><span class="pill j-${j}">Kelas ${j}</span><b>${esc(mp[j] || '—')}</b></div>`).join('')}${pgw.length ? `<div class="pgw-h">Pengawas Ruang</div><div class="pgw">${pgw.map(x => `<div><span class="pill">R${esc(x.no_ruang)}</span><span>${esc(x.nama)}</span></div>`).join('')}</div>` : ''}</article>`; }).join('')}
  <p class="help" style="margin-top:8px">Jadwal diperbarui otomatis. Untuk melapor atau mengelola data, tekan <b>Masuk</b>.</p>`;
}
async function muatPublik() {
  const c = store.get('sima_pub'); if (c && !S.pub) { S.pub = c; renderPublik(); }
  const r = await rpc('publik.jadwal', {});
  if (r.ok) { S.pub = r.data; store.set('sima_pub', r.data); renderPublik(); }
  else if (!S.pub && $('#pubJadwal')) $('#pubJadwal').innerHTML = `<div class="empty">${ic('alert')}<p>Jadwal belum dapat dimuat. ${esc(r.message || '')}</p><button class="btn ghost" data-act="pubMuat" style="margin-top:10px">Coba lagi</button></div>`;
}
ACT.pubMuat = () => muatPublik();
ACT.pubTgl = el => { S.ui.pubTgl = el.dataset.t; renderPublik(); };
setInterval(() => { const v = $('#v-login'); if (v && !v.classList.contains('hidden') && !$('#modal')) muatPublik(); }, 300000);

/* ============ PIN AWAL WAJIB DIGANTI ============ */
function forcePin() {
  if ($('#force')) return;
  const el = document.createElement('div'); el.id = 'force'; el.className = 'modal';
  el.innerHTML = `<form class="sheet" id="forceForm" role="dialog" aria-modal="true" aria-label="Ganti PIN awal" novalidate><div class="sheet-h"><h3>Ganti PIN Anda</h3></div><div class="sheet-b"><div class="note">${ic('lock')}<span>Demi keamanan, PIN awal (sama dengan username) wajib diganti sebelum memakai aplikasi.</span></div>
  <label class="field"><span>PIN saat ini</span><input class="inp" id="fpL" type="password" autocomplete="current-password"></label>
  <label class="field"><span>PIN baru (min. 6 karakter, bukan username)</span><input class="inp" id="fpB" type="password" autocomplete="new-password"></label>
  <label class="field"><span>Ulangi PIN baru</span><input class="inp" id="fpU" type="password" autocomplete="new-password"></label><div id="fpErr" class="err" role="alert"></div></div>
  <div class="sheet-f"><button type="button" class="btn ghost" id="fpKeluar">Keluar</button><button class="btn" type="submit" id="fpOk">Simpan PIN</button></div></form>`;
  document.body.appendChild(el);
  $('#fpKeluar').onclick = () => { el.remove(); logout(); };
  $('#forceForm').onsubmit = async e => {
    e.preventDefault(); const l = $('#fpL').value, b = $('#fpB').value, u = $('#fpU').value, er = $('#fpErr');
    if (b.length < 6) return er.textContent = 'PIN baru minimal 6 karakter.'; if (b !== u) return er.textContent = 'Ulangi PIN baru dengan sama persis.'; if (b.toLowerCase() === String(S.me.username).toLowerCase()) return er.textContent = 'PIN baru tidak boleh sama dengan username.';
    $('#fpOk').disabled = true; const r = await rpc('akun.gantiPin', { lama: l, baru: b }); $('#fpOk').disabled = false; if (!r.ok) return er.textContent = r.message;
    S.token = r.data.token; S.exp = decodeExp(S.token); S.me.wajib_ganti = false; saveSess(); if (D && D.me) { D.me.wajib_ganti = false; store.set('sadira_boot_' + S.me.id, D); } el.remove(); toast('PIN berhasil diganti. Selamat datang!', 'ok');
  };
  setTimeout(() => { const f = $('#fpL'); f && f.focus(); }, 30);
}

/* ============ PENGAWAS RUANG: generator otomatis tanpa bentrok ============ */
function mulberry(seed) { let a = seed >>> 0; return () => { a = (a + 0x6D2B79F5) | 0; let t = Math.imul(a ^ (a >>> 15), 1 | a); t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t; return ((t ^ (t >>> 14)) >>> 0) / 4294967296; }; }
const mnt = s => { const x = String(s).split(':'); return +x[0] * 60 + +x[1]; };
const tumpang = (a, b) => a.tanggal === b.tanggal && mnt(a.jam_mulai) < mnt(b.jam_selesai) && mnt(b.jam_mulai) < mnt(a.jam_selesai);
/** Penugasan optimal (algoritma Hungarian), a: n×m (n ≤ m). Kembalikan kolom terpilih tiap baris. */
function hungarian(a) {
  const n = a.length, m = a[0].length, INF = 1e15, u = new Array(n + 1).fill(0), v = new Array(m + 1).fill(0), p = new Array(m + 1).fill(0), way = new Array(m + 1).fill(0);
  for (let i = 1; i <= n; i++) {
    p[0] = i; let j0 = 0; const minv = new Array(m + 1).fill(INF), used = new Array(m + 1).fill(false);
    do {
      used[j0] = true; const i0 = p[j0]; let delta = INF, j1 = 0;
      for (let j = 1; j <= m; j++) if (!used[j]) { const cur = a[i0 - 1][j - 1] - u[i0] - v[j]; if (cur < minv[j]) { minv[j] = cur; way[j] = j0; } if (minv[j] < delta) { delta = minv[j]; j1 = j; } }
      for (let j = 0; j <= m; j++) { if (used[j]) { u[p[j]] += delta; v[j] -= delta; } else minv[j] -= delta; }
      j0 = j1;
    } while (p[j0] !== 0);
    do { const j1 = way[j0]; p[j0] = p[j1]; j0 = j1; } while (j0);
  }
  const ans = new Array(n).fill(-1); for (let j = 1; j <= m; j++) if (p[j]) ans[p[j] - 1] = j - 1; return ans;
}
/**
 * cfg: {sesi, ruang[], guru:[{id}], aturan:{id:{maks,sesiOk[],libur[]}}, maksDefault, existing, pertahankan, hindari, seed}
 * Aturan KERAS: tak ada bentrok waktu; guru sama tak masuk ruang sama dalam 1 hari; maks jadwal; sesi diizinkan; tanggal tidak tersedia.
 * Aturan LUNAK: hindari ruang yang pernah dimasuki (diacak ulang), beban merata.
 */
function bangkitkanPengawas(cfg) {
  const rnd = mulberry(cfg.seed || 1), rules = cfg.aturan || {}, G = cfg.guru;
  const sesi = cfg.sesi.slice().sort((a, b) => (a.tanggal + a.jam_mulai).localeCompare(b.tanggal + b.jam_mulai)), ord = {}, cnt = {}, sm = {};
  sesi.forEach(s => { cnt[s.tanggal] = (cnt[s.tanggal] || 0) + 1; ord[s.id_sesi] = cnt[s.tanggal]; sm[s.id_sesi] = s; });
  const load = {}, visit = {}, busy = {}, hr = {}, terisi = {}, hasil = [], kosong = [];
  G.forEach(g => { load[g.id] = 0; visit[g.id] = {}; busy[g.id] = []; });
  const cap = g => { const r = rules[g.id]; if (r && r.maks != null) return r.maks; return cfg.maksDefault != null ? cfg.maksDefault : Infinity; };
  const catat = (s, no, id) => { load[id]++; visit[id][no] = (visit[id][no] || 0) + 1; busy[id].push(s); hr[id + '|' + s.tanggal + '|' + no] = 1; hasil.push({ id_sesi: s.id_sesi, no_ruang: no, id_pengawas: id }); terisi[s.id_sesi + '|' + no] = 1; };
  const ampuBentrok = (id, s) => { const r = rules[id]; if (!r || !r.ampu || !r.ampu.length || !cfg.mapelSesi) return false; return cfg.mapelSesi(s.id_sesi).some(t => r.ampu.includes(t)); };
  const aturanOk = (id, s) => { const r = rules[id] || {}; return !(r.libur && r.libur.includes(s.tanggal)) && !(r.hanya && !r.hanya.includes(s.tanggal)) && !(r.sesiOk && !r.sesiOk.includes(ord[s.id_sesi])) && !ampuBentrok(id, s); };
  let dibuang = 0;
  if (cfg.pertahankan) (cfg.existing || []).forEach(x => { const s = sm[x.id_sesi]; if (s && (!cfg.butuh || cfg.butuh(x.id_sesi, x.no_ruang)) && cfg.ruang.includes(x.no_ruang) && load[x.id_pengawas] !== undefined && !terisi[x.id_sesi + '|' + x.no_ruang]) { const g = { id: x.id_pengawas }; if (aturanOk(g.id, s) && load[g.id] < cap(g) && !busy[g.id].some(b => tumpang(b, s)) && !hr[g.id + '|' + s.tanggal + '|' + x.no_ruang]) catat(s, x.no_ruang, g.id); else dibuang++; } });
  const BIG = 1e6, DUMMY = 5e6;
  sesi.forEach(s => {
    const rooms = cfg.ruang.filter(no => !terisi[s.id_sesi + '|' + no] && (!cfg.butuh || cfg.butuh(s.id_sesi, no))); if (!rooms.length) return;
    rooms.sort(() => rnd() - .5);
    const ok = G.map(g => aturanOk(g.id, s) && load[g.id] < cap(g) && !busy[g.id].some(b => tumpang(b, s)));
    const m = Math.max(G.length, rooms.length);
    const a = rooms.map(no => Array.from({ length: m }, (_, j) => { if (j >= G.length) return DUMMY; const g = G[j]; if (!ok[j] || hr[g.id + '|' + s.tanggal + '|' + no]) return BIG; return 10 * load[g.id] + (cfg.hindari ? 40 * (visit[g.id][no] || 0) : 0) + rnd() * 3; }));
    const ans = hungarian(a);
    rooms.forEach((no, i) => { const j = ans[i]; if (j >= 0 && j < G.length && a[i][j] < BIG) catat(s, no, G[j].id); else kosong.push({ id_sesi: s.id_sesi, no_ruang: no }); });
  });
  return { jp: hasil, kosong, dibuang };
}
const pgwAktif = () => (D.pengguna || []).filter(u => (u.peran === 'Pengawas' || (u.peran === 'Waka Kurikulum' && u.juga_pengawas === 'Y')) && u.aktif === 'Y').sort((a, b) => a.nama.localeCompare(b.nama));
function pawasRuang() { const r = Object.keys(IX.penR).sort(); return r.length ? r : ruangAktifC().map(x => x.no_ruang); }
function aturanDariD() { const m = { maksDefault: '', per: {} }; (D.aturan || []).forEach(a => { if (a.id_user === '*') m.maksDefault = a.maks; else m.per[a.id_user] = { maks: a.maks, sesi_ok: a.sesi_ok, tanggal_libur: a.tanggal_libur, tanggal_ok: a.tanggal_ok || '', mapel_ampu: a.mapel_ampu || '' }; }); return m; }
function pwInit() { if (S.pw) return; S.pw = { jp: D.jp.map(x => ({ id_sesi: x.id_sesi, no_ruang: x.no_ruang, id_pengawas: x.id_pengawas })), aturan: aturanDariD(), opsi: { pertahankan: false, hindari: true }, seed: 1, kosong: [], dirty: false, dirtyAt: false }; }
function pwParse() {
  const W = S.pw, rules = {}; let md = null;
  const v = String(W.aturan.maksDefault || '').trim(); if (v !== '') { if (!/^\d{1,3}$/.test(v)) return { err: 'Maks jadwal default harus angka bulat.' }; md = +v; }
  for (const g of pgwAktif()) {
    const a = W.aturan.per[g.id_user]; if (!a) continue; const r = {};
    const m = String(a.maks || '').trim(); if (m !== '') { if (!/^\d{1,3}$/.test(m)) return { err: 'Maks jadwal ' + g.nama + ' harus angka bulat.' }; r.maks = +m; }
    const s = String(a.sesi_ok || '').replace(/\s/g, ''); if (s) { if (!/^\d+(,\d+)*$/.test(s)) return { err: 'Sesi diizinkan ' + g.nama + ': angka dipisah koma (mis. 1,2).' }; r.sesiOk = s.split(',').map(Number); }
    const t = String(a.tanggal_libur || '').replace(/\s/g, ''); if (t) { if (!/^\d{4}-\d{2}-\d{2}(,\d{4}-\d{2}-\d{2})*$/.test(t)) return { err: 'Tanggal tidak tersedia ' + g.nama + ': format YYYY-MM-DD dipisah koma.' }; r.libur = t.split(','); }
    const h = String(a.tanggal_ok || '').replace(/\s/g, ''); if (h) { if (!/^\d{4}-\d{2}-\d{2}(,\d{4}-\d{2}-\d{2})*$/.test(h)) return { err: 'Hanya tanggal ' + g.nama + ': format YYYY-MM-DD dipisah koma.' }; r.hanya = h.split(','); if (r.libur && r.hanya.some(d => r.libur.includes(d))) return { err: g.nama + ': ada tanggal yang masuk "tidak tersedia" sekaligus "hanya tanggal".' }; }
    const am = String(a.mapel_ampu || '').split('|').map(x => x.replace(/\s+/g, ' ').trim().toUpperCase()).filter(Boolean); if (am.length) r.ampu = am;
    if (Object.keys(r).length) rules[g.id_user] = r;
  }
  return { rules, maksDefault: md };
}
function pwAudit() {
  const W = S.pw, P = pwParse(), rules = P.rules || {}, md = P.maksDefault == null ? null : P.maksDefault, sm = {}, ord = {}, cnt = {}, flags = {}, msgs = [], load = {}, nm = {};
  sesiUrut().forEach(s => { sm[s.id_sesi] = s; cnt[s.tanggal] = (cnt[s.tanggal] || 0) + 1; ord[s.id_sesi] = cnt[s.tanggal]; });
  (D.pengguna || []).forEach(u => nm[u.id_user] = u.nama);
  const add = (x, f) => { const k = x.id_sesi + '|' + x.no_ruang; (flags[k] = flags[k] || new Set()).add(f); };
  const per = {}; W.jp.forEach(x => { if (sm[x.id_sesi]) (per[x.id_pengawas] = per[x.id_pengawas] || []).push(x); });
  Object.keys(per).forEach(id => {
    const l = per[id].slice().sort((a, b) => (sm[a.id_sesi].tanggal + sm[a.id_sesi].jam_mulai).localeCompare(sm[b.id_sesi].tanggal + sm[b.id_sesi].jam_mulai)), seen = {}, hs = {}, r = rules[id] || {};
    load[id] = l.length;
    l.forEach((x, i) => {
      const s = sm[x.id_sesi];
      for (let j = 0; j < i; j++) { const y = l[j]; if (tumpang(sm[y.id_sesi], s)) { add(x, 'bentrok'); add(y, 'bentrok'); msgs.push(`Bentrok: ${nm[id]} di ruang ${y.no_ruang} & ${x.no_ruang} (${tglPendek(s.tanggal)} ${s.jam_mulai}).`); } }
      const hk = s.tanggal + '|' + x.no_ruang; if (hs[hk]) { add(x, 'hariSama'); msgs.push(`${nm[id]} masuk ruang ${x.no_ruang} lebih dari sekali pada ${tglPendek(s.tanggal)}.`); } hs[hk] = 1;
      if (seen[x.no_ruang]) add(x, 'pernah'); seen[x.no_ruang] = 1;
      if (r.libur && r.libur.includes(s.tanggal)) { add(x, 'aturan'); msgs.push(`${nm[id]} tidak tersedia pada ${tglPendek(s.tanggal)}.`); }
      if (r.hanya && !r.hanya.includes(s.tanggal)) { add(x, 'aturan'); msgs.push(`${nm[id]} hanya mengawasi pada ${r.hanya.map(tglPendek).join(', ')} (ditugaskan ${tglPendek(s.tanggal)}).`); }
      if (r.ampu && mapelSesiTok(x.id_sesi).some(t => r.ampu.includes(t))) { add(x, 'aturan'); msgs.push(`${nm[id]} mengampu mapel yang diuji (${mapelSesiTok(x.id_sesi).filter(t => r.ampu.includes(t)).join(', ')}) pada ${tglPendek(s.tanggal)} ${s.jam_mulai}.`); }
      if (r.sesiOk && !r.sesiOk.includes(ord[x.id_sesi])) { add(x, 'aturan'); msgs.push(`${nm[id]} hanya boleh sesi ${r.sesiOk.join('/')} (ditugaskan sesi ${ord[x.id_sesi]}, ${tglPendek(s.tanggal)}).`); }
    });
    const cap = r.maks != null ? r.maks : (md != null ? md : Infinity); if (l.length > cap) { l.slice(cap).forEach(x => add(x, 'aturan')); msgs.push(`${nm[id]}: ${l.length} jadwal melebihi maksimal ${cap}.`); }
  });
  let pernah = 0; Object.values(flags).forEach(s => { if (s.has('pernah')) pernah++; });
  const warn = [], tglAda = new Set((D.sesi || []).map(x => x.tanggal)), mapelAda = new Set(); (D.sesi || []).forEach(x => mapelSesiTok(x.id_sesi).forEach(t => mapelAda.add(t)));
  Object.keys(rules).forEach(id => { const r = rules[id]; ['libur', 'hanya'].forEach(f => { const x = (r[f] || []).filter(d => !tglAda.has(d)); if (x.length) warn.push(`${nm[id]}: tanggal ${x.join(', ')} (${f === 'libur' ? 'tidak tersedia' : 'hanya tanggal'}) tidak ada di jadwal sesi, jadi tidak berpengaruh. Cek formatnya (YYYY-MM-DD, tahun-bulan-tanggal).`); }); const y = (r.ampu || []).filter(t => !mapelAda.has(t)); if (y.length) warn.push(`${nm[id]}: mapel ${y.join(', ')} tidak ada di jadwal sesi.`); if (r.hanya && r.libur && r.hanya.some(d => r.libur.includes(d))) warn.push(`${nm[id]}: tanggal sama di "tidak tersedia" dan "hanya tanggal".`); });
  return { flags, msgs: [...new Set(msgs)], warn, load, pernah, rules, md, err: P.err };
}
VIEWS.pawas = () => {
  pwInit(); S.ui.hp = S.ui.hp || { tgl: '', nama: '1' }; const W = S.pw, sesi = sesiUrut(), ruang = pawasRuang(), guru = pgwAktif(), nm = {}; guru.forEach(g => nm[g.id_user] = g.nama);
  const A = pwAudit(), total = sesi.reduce((n, s) => n + ruang.filter(r => ruangButuh(s.id_sesi, r)).length, 0), terisi = W.jp.filter(x => IX.sm[x.id_sesi] && ruang.includes(x.no_ruang) && ruangButuh(x.id_sesi, x.no_ruang)).length; S.ui.editing = W.dirty || W.dirtyAt;
  if (!sesi.length) return `<div class="card">${kosong('cal', 'Belum ada sesi. Buat sesi lebih dulu di menu Jadwal Tes → Sesi & Mapel.')}</div>`;
  if (!guru.length) return `<div class="card">${kosong('users', 'Belum ada akun Pengawas aktif. Tambahkan di Data Master → Akun & PIN.')}</div>`;
  // kapasitas total pengawas vs slot
  const cnt = {}, ord = {}; sesi.forEach(s => { cnt[s.tanggal] = (cnt[s.tanggal] || 0) + 1; ord[s.id_sesi] = cnt[s.tanggal]; });
  let kapMaks = 0; guru.forEach(g => { const r = A.rules[g.id_user] || {}, el = sesi.filter(s => !(r.libur && r.libur.includes(s.tanggal)) && !(r.hanya && !r.hanya.includes(s.tanggal)) && !(r.sesiOk && !r.sesiOk.includes(ord[s.id_sesi])) && !(r.ampu && mapelSesiTok(s.id_sesi).some(t => r.ampu.includes(t)))).length, cap = r.maks != null ? r.maks : (A.md != null ? A.md : Infinity); kapMaks += Math.min(cap, el); });
  const kurang = Math.max(0, total - kapMaks), cls = key => { const f = A.flags[key]; return f ? (f.has('bentrok') || f.has('hariSama') || f.has('aturan') ? 'bad' : f.has('pernah') ? 'pernah' : '') : ''; };
  const nama = id => nm[id] || '';
  return `<div class="card"><div class="card-h"><h3>Aturan & Pengecualian</h3></div>
  <p class="help" style="margin-bottom:12px">Generator otomatis menjamin: <b>tidak bentrok</b> (satu guru tidak di dua ruang pada sesi yang bertepatan), <b>guru yang sama tidak masuk ruang yang sama dalam satu hari</b>, dan <b>menghindari ruang yang pernah dimasuki</b> (diacak ulang). Beban dibagi merata.</p>
  <div class="row"><label class="field"><span>Maks jadwal per guru (default)</span><input class="inp" type="number" min="0" max="99" inputmode="numeric" data-in="pwMd" value="${esc(W.aturan.maksDefault)}" placeholder="tanpa batas"></label>
  <label class="field"><span>Penugasan yang sudah ada</span><select class="inp" data-ch="pwMode"><option value="ganti" ${!W.opsi.pertahankan ? 'selected' : ''}>Buat ulang semua</option><option value="jaga" ${W.opsi.pertahankan ? 'selected' : ''}>Pertahankan, isi yang kosong</option></select></label>
  <label class="field"><span>Ruang yang pernah dimasuki</span><select class="inp" data-ch="pwHindari"><option value="1" ${W.opsi.hindari ? 'selected' : ''}>Hindari (acak ulang)</option><option value="0" ${!W.opsi.hindari ? 'selected' : ''}>Abaikan</option></select></label></div>
  <h4 style="margin:18px 0 6px">Pengecualian per guru <span class="help" style="font-weight:600">(kosongkan bila tidak ada)</span></h4>
  <div class="tw" style="max-height:320px;overflow:auto"><table class="tbl-sm"><thead><tr><th>Guru</th><th>Maks jadwal</th><th>Sesi diizinkan</th><th>Tidak tersedia (tanggal)</th><th>Hanya tanggal</th><th>Mapel diampu</th></tr></thead><tbody>${guru.map(g => { const a = W.aturan.per[g.id_user] || {}; return `<tr><td>${esc(g.nama)}</td><td><input class="inp" style="width:84px;min-height:36px" type="number" min="0" max="99" data-in="pwAt" data-id="${esc(g.id_user)}" data-f="maks" value="${esc(a.maks || '')}" aria-label="Maks jadwal ${esc(g.nama)}" placeholder="default"></td><td><input class="inp" style="width:110px;min-height:36px" data-in="pwAt" data-id="${esc(g.id_user)}" data-f="sesi_ok" value="${esc(a.sesi_ok || '')}" placeholder="mis. 1,2" aria-label="Sesi diizinkan ${esc(g.nama)}"></td><td><input class="inp" style="width:230px;min-height:36px" data-in="pwAt" data-id="${esc(g.id_user)}" data-f="tanggal_libur" value="${esc(a.tanggal_libur || '')}" placeholder="2026-05-12,2026-05-13" aria-label="Tanggal tidak tersedia ${esc(g.nama)}"></td><td><input class="inp" style="width:230px;min-height:36px" data-in="pwAt" data-id="${esc(g.id_user)}" data-f="tanggal_ok" value="${esc(a.tanggal_ok || '')}" placeholder="mis. 2026-05-12" aria-label="Hanya tanggal ${esc(g.nama)}"></td><td><button class="btn ghost sm" data-act="pwAmpu" data-id="${esc(g.id_user)}">${(a.mapel_ampu || '').split('|').filter(Boolean).length ? esc((a.mapel_ampu || '').split('|').filter(Boolean).join(', ').slice(0, 38)) : 'Pilih mapel'}</button></td></tr>`; }).join('')}</tbody></table></div>
  <p class="help" style="margin-top:8px">“Sesi diizinkan” memakai <b>nomor urut sesi dalam hari</b> (1 = sesi pertama hari itu). Contoh: Guru B hanya sesi 1 &amp; 2 → isi <span class="kbd">1,2</span>. Guru A hanya 3 kali → isi Maks = <span class="kbd">3</span>. <b>Hanya tanggal</b>: guru hanya boleh mengawas pada tanggal yang ditulis (format <span class="kbd">YYYY-MM-DD</span>, pisah koma); hari lain otomatis tidak dijadwalkan. Kosong = bebas semua hari. <b>Mapel diampu</b>: guru tidak akan ditugaskan pada <b>sesi mana pun</b> yang menguji mapel itu (ruang apa pun).</p>
  <div class="row" style="margin-top:6px"><button class="btn ghost sm" data-act="pwTempel">${ic('plus')}Tempel mapel guru dari Excel</button></div>
  ${(A.warn || []).length ? `<div class="note" style="margin-top:12px;background:var(--amber-bg,#fff4cc);color:var(--amber,#7a4a00)">${ic('alert')}<div><b>Periksa aturan:</b><ul style="margin:6px 0 0 18px;padding:0">${A.warn.slice(0, 8).map(m => `<li>${esc(m)}</li>`).join('')}</ul>${A.warn.length > 8 ? `<div>…dan ${A.warn.length - 8} lainnya.</div>` : ''}</div></div>` : ''}
  ${kurang ? `<div class="note bad" style="margin-top:12px">${ic('alert')}<span><b>Kapasitas pengawas kurang ${kurang} slot</b> (butuh ${total}, maksimal tersedia ${kapMaks}). Naikkan maks jadwal, kurangi pembatasan, atau tambah pengawas.</span></div>` : ''}
  <div style="display:flex;gap:10px;flex-wrap:wrap;margin-top:16px"><button class="btn" data-act="pwGen">${ic('shuffle')}Generate Otomatis</button><button class="btn ghost" data-act="pwAcak">${ic('refresh')}Acak Ulang</button><button class="btn ghost" data-act="pwSimpanAt" ${W.dirtyAt ? '' : 'disabled'}>Simpan Aturan</button></div></div>
  <div class="card" style="margin-top:20px"><div class="card-h"><h3>Plotting Pengawas</h3><button class="btn ghost sm" data-act="pwXls">${ic('down')}Excel</button><button class="btn ghost sm" data-act="pwKosong">Kosongkan</button></div>
  <div class="note ${A.msgs.length || terisi < total ? '' : 'ok'}" style="margin-bottom:10px">${ic(A.msgs.length ? 'alert' : 'check')}<span><b>${terisi}/${total}</b> slot terisi · ${A.msgs.length ? `<b>${A.msgs.length} pelanggaran aturan</b>` : 'tidak ada bentrok'} · ${A.pernah} penugasan ke ruang yang pernah dimasuki.</span></div>
  <p class="help" style="margin-bottom:8px"><span class="pill A">merah</span> melanggar aturan · <span class="pill I">kuning</span> pernah masuk ruang ini · garis putus = belum terisi. Ubah manual lewat pilihan pada tiap sel.</p>
  <div class="tw" id="pwTab"><table class="tbl-sm"><thead><tr><th style="position:sticky;left:0;z-index:3">Sesi</th>${ruang.map(r => `<th>R${esc(r)}</th>`).join('')}</tr></thead><tbody>${sesi.map(s => `<tr><td style="position:sticky;left:0;background:var(--card);z-index:2;min-width:150px"><b>${esc(s.label || 'Sesi')}</b><br><span class="help">${esc(tglPendek(s.tanggal))} · ${esc(s.jam_mulai)}</span></td>${ruang.map(r => { const x = W.jp.find(y => y.id_sesi === s.id_sesi && y.no_ruang === r), key = s.id_sesi + '|' + r, c = cls(key); if (!ruangButuh(s.id_sesi, r)) return `<td class="help" style="text-align:center;min-width:92px">tanpa tes</td>`; return `<td><select class="inp pwcell ${c} ${x ? '' : 'kosong'}" data-ch="pwSel" data-s="${esc(s.id_sesi)}" data-r="${esc(r)}" aria-label="Pengawas ${esc(s.label)} ruang ${esc(r)}"><option value="">— kosong —</option>${guru.map(g => `<option value="${esc(g.id_user)}" ${x && x.id_pengawas === g.id_user ? 'selected' : ''}>${esc(g.nama)}</option>`).join('')}</select></td>`; }).join('')}</tr>`).join('')}</tbody></table></div>
  ${A.msgs.length ? `<div class="note bad" style="margin-top:12px">${ic('alert')}<div><b>Pelanggaran aturan:</b><ul style="margin:6px 0 0 18px;padding:0">${A.msgs.slice(0, 8).map(m => `<li>${esc(m)}</li>`).join('')}</ul>${A.msgs.length > 8 ? `<div>…dan ${A.msgs.length - 8} lainnya.</div>` : ''}</div></div>` : ''}
  <div class="savebar"><span>${W.dirty ? 'Plotting belum disimpan' : 'Plotting tersimpan'}</span><span><button class="btn ghost sm" data-act="pwReset" ${W.dirty ? '' : 'disabled'}>Batal</button> <button class="btn sm" data-act="pwSimpan" ${W.dirty ? '' : 'disabled'}>Simpan Plotting</button></span></div></div>
  <div class="card" style="margin-top:20px"><div class="card-h"><h3>Daftar Hadir Pengawas</h3></div>
  <p class="help" style="margin-bottom:12px">Dokumen administrasi untuk ditandatangani pengawas di tempat. Memakai plotting yang <b>sudah tersimpan</b>. Pilih <b>nama dikosongkan</b> bila ingin diisi tulis tangan (mis. ada pergantian mendadak).</p>
  <div class="row"><label class="field"><span>Hari/Tanggal</span><select class="inp" data-ch="hpTgl"><option value="">Semua hari (1 halaman+ per hari)</option>${[...new Set(sesi.map(x => x.tanggal))].map(t => `<option value="${esc(t)}" ${S.ui.hp.tgl === t ? 'selected' : ''}>${esc(tglPanjang(t))}</option>`).join('')}</select></label>
  <label class="field"><span>Nama pengawas</span><select class="inp" data-ch="hpNama"><option value="1" ${S.ui.hp.nama !== '0' ? 'selected' : ''}>Tercetak sesuai plotting</option><option value="0" ${S.ui.hp.nama === '0' ? 'selected' : ''}>Dikosongkan (isi manual)</option></select></label></div>
  <button class="btn" id="btnHp" data-act="hpPdf" style="margin-top:14px">${ic('print')}Buat PDF Daftar Hadir Pengawas</button></div>
  <div class="card" style="margin-top:20px"><div class="card-h"><h3>Beban per Guru</h3></div><div class="tw" style="max-height:340px;overflow:auto"><table class="tbl-sm"><thead><tr><th>Guru</th><th class="n">Jadwal</th><th class="n">Maks</th><th>Ruang</th></tr></thead><tbody>${guru.map(g => { const l = W.jp.filter(x => x.id_pengawas === g.id_user && IX.sm[x.id_sesi]), r = A.rules[g.id_user] || {}, cap = r.maks != null ? r.maks : (A.md != null ? A.md : null); return `<tr><td>${esc(g.nama)}</td><td class="n ${cap != null && l.length > cap ? 'bad-c' : ''}">${l.length}</td><td class="n">${cap == null ? '∞' : cap}</td><td class="w">${esc([...new Set(l.map(x => 'R' + x.no_ruang))].join(', ') || '—')}</td></tr>`; }).join('')}</tbody></table></div></div>`;
};
INP.pwMd = el => { pwInit(); S.pw.aturan.maksDefault = el.value; S.pw.dirtyAt = true; };
INP.pwAt = el => { pwInit(); const a = S.pw.aturan.per[el.dataset.id] = S.pw.aturan.per[el.dataset.id] || {}; a[el.dataset.f] = el.value; S.pw.dirtyAt = true; };
INP.pwMode = el => { S.pw.opsi.pertahankan = el.value === 'jaga'; };
INP.pwHindari = el => { S.pw.opsi.hindari = el.value === '1'; };
INP.pwSel = el => {
  const W = S.pw; W.jp = W.jp.filter(x => !(x.id_sesi === el.dataset.s && x.no_ruang === el.dataset.r)); if (el.value) W.jp.push({ id_sesi: el.dataset.s, no_ruang: el.dataset.r, id_pengawas: el.value }); W.dirty = true;
  const sc = $('#pwTab'), l = sc ? sc.scrollLeft : 0; render('pawas'); const n = $('#pwTab'); if (n) n.scrollLeft = l;
};
function pwJalankan(acak) {
  pwInit(); const P = pwParse(); if (P.err) return toast(P.err, 'bad'); const guru = pgwAktif(); if (!D.sesi.length) return toast('Belum ada sesi.', 'bad'); if (!guru.length) return toast('Belum ada akun Pengawas aktif.', 'bad');
  if (acak) S.pw.seed += 1; const ruang = pawasRuang(), total = D.sesi.reduce((n, s) => n + ruang.filter(r => ruangButuh(s.id_sesi, r)).length, 0);
  const t0 = Date.now(), r = bangkitkanPengawas({ sesi: D.sesi, ruang, guru: guru.map(g => ({ id: g.id_user })), aturan: P.rules, maksDefault: P.maksDefault, butuh: ruangButuh, mapelSesi: mapelSesiTok, existing: S.pw.jp, pertahankan: S.pw.opsi.pertahankan, hindari: S.pw.opsi.hindari, seed: S.pw.seed });
  S.pw.jp = r.jp; S.pw.kosong = r.kosong; S.pw.dirty = true; render('pawas');
  toast((r.dibuang ? `${r.dibuang} penugasan lama dibuang karena melanggar aturan baru. ` : '') + (r.kosong.length ? `Terisi ${r.jp.length}/${total} slot. ${r.kosong.length} slot kosong: tidak ada pengawas yang memenuhi aturan (naikkan maks / kurangi pembatasan).` : `Berhasil: ${r.jp.length} slot terisi tanpa bentrok (${Date.now() - t0} ms). Periksa lalu Simpan Plotting.`), r.kosong.length ? 'bad' : 'ok', 7000);
}
const semuaMapelTok = () => { const o = new Set(); (D.mapel || []).forEach(m => normMapel(m.mapel).forEach(t => o.add(t))); return [...o].sort(); };
ACT.pwAmpu = el => {
  pwInit(); const id = el.dataset.id, g = pgwAktif().find(x => x.id_user === id); if (!g) return; const cur = new Set(String((S.pw.aturan.per[id] || {}).mapel_ampu || '').split('|').filter(Boolean)), all = semuaMapelTok();
  cur.forEach(t => { if (!all.includes(t)) all.push(t); });
  if (!all.length) return toast('Belum ada mapel di Jadwal Tes → Sesi & Mapel.', 'bad');
  modal({ title: 'Mapel diampu — ' + g.nama, body: `<p class="help">Centang semua mapel yang diajar guru ini (boleh 2–3). Guru tidak akan ditugaskan mengawas pada sesi yang menguji mapel tersebut.</p><div style="display:grid;grid-template-columns:repeat(auto-fill,minmax(210px,1fr));gap:6px;margin:12px 0;max-height:50vh;overflow:auto">${all.map(t => `<label style="display:flex;gap:8px;align-items:center;min-height:40px"><input type="checkbox" class="ampuCb" value="${esc(t)}" ${cur.has(t) ? 'checked' : ''}> ${esc(t)}</label>`).join('')}</div>`, foot: `<button class="btn ghost" data-act="closeModal">Batal</button><button class="btn" id="ampuOk">${ic('check')}Simpan</button>` });
  $('#ampuOk').onclick = () => { const v = [...document.querySelectorAll('.ampuCb:checked')].map(x => x.value); const a = S.pw.aturan.per[id] = S.pw.aturan.per[id] || {}; a.mapel_ampu = v.join('|'); S.pw.dirtyAt = true; closeModal(); render('pawas'); };
};
ACT.pwTempel = () => {
  pwInit(); modal({ title: 'Tempel mapel guru dari Excel', body: `<p class="help">Satu baris per guru. Kolom 1: <b>nama guru</b> (sama seperti di aplikasi). Kolom 2: <b>mapel</b>, dipisah koma atau titik koma. Salin dari Excel lalu tempel.</p><textarea id="tmpTa" class="inp" rows="9" style="width:100%;font-family:monospace" placeholder="Nama Guru&#9;Fikih, Hadits&#10;Nama Guru 2&#9;Matematika W; Matematika TL"></textarea><div id="tmpHasil" class="help" style="margin-top:10px"></div>`, foot: `<button class="btn ghost" data-act="closeModal">Tutup</button><button class="btn" id="tmpOk">${ic('check')}Terapkan</button>` });
  $('#tmpOk').onclick = () => {
    const gn = {}; pgwAktif().forEach(g => gn[String(g.nama).replace(/\s+/g, ' ').trim().toUpperCase()] = g.id_user); const ada = new Set(semuaMapelTok()); let ok = 0; const bad = [], asing = new Set();
    $('#tmpTa').value.split(/\r?\n/).forEach(ln => { if (!ln.trim()) return; const p = ln.split(/\t|\|/); const nama = (p.shift() || '').replace(/\s+/g, ' ').trim().toUpperCase(); const mp = [...new Set(p.join(',').split(/[,;]/).flatMap(normMapel))]; const id = gn[nama]; if (!id) { bad.push(ln.split(/\t/)[0].trim()); return; } mp.forEach(t => { if (!ada.has(t)) asing.add(t); }); const a = S.pw.aturan.per[id] = S.pw.aturan.per[id] || {}; a.mapel_ampu = mp.join('|'); ok++; });
    S.pw.dirtyAt = ok > 0 || S.pw.dirtyAt; $('#tmpHasil').innerHTML = `<b>${ok} guru diperbarui.</b>${bad.length ? `<br>Nama tidak dikenali (${bad.length}): ${esc(bad.slice(0, 10).join('; '))}${bad.length > 10 ? '…' : ''}` : ''}${asing.size ? `<br>Mapel tidak ada di jadwal (tidak berpengaruh): ${esc([...asing].slice(0, 10).join('; '))}` : ''}<br>Tekan <b>Simpan Aturan</b> untuk menyimpan.`;
    render('pawas');
  };
};
ACT.pwGen = () => pwJalankan(false); ACT.pwAcak = () => pwJalankan(true);
ACT.pwKosong = () => confirmBox('Kosongkan plotting?', 'Semua penugasan pada layar dikosongkan (belum tersimpan sampai Anda menekan Simpan Plotting).', 'Kosongkan', () => { S.pw.jp = []; S.pw.dirty = true; render('pawas'); }, true);
ACT.pwReset = () => { S.pw = null; S.ui.editing = false; render('pawas'); };
ACT.pwSimpan = () => {
  const A = pwAudit(), W = S.pw, kirim = () => {
    const jp = W.jp.filter(x => ruangButuh(x.id_sesi, x.no_ruang)).map(x => ({ ...x })); W.jp = jp.map(x => ({ ...x })); D.jp = jp.map(x => ({ id_periode: D.id_periode, ...x })); if (S.jd) S.jd.jp = JSON.parse(JSON.stringify(D.jp)); W.dirty = false; S.ui.editing = W.dirtyAt; buildIndex(); render('pawas'); toast('Plotting disimpan', 'ok');
    enqueue('pengawas.simpan', { id_periode: D.id_periode, pengawas: jp }, { label: 'Plotting pengawas', ok: d => { if (d.warnings && d.warnings.length) toast(d.warnings[0], ''); } });
  };
  if (A.msgs.length) confirmBox('Masih ada pelanggaran aturan', `Terdapat ${A.msgs.length} pelanggaran (mis. bentrok atau melebihi maksimal). Tetap simpan?`, 'Tetap simpan', kirim); else kirim();
};
ACT.pwSimpanAt = () => {
  const P = pwParse(); if (P.err) return toast(P.err, 'bad'); const W = S.pw;
  const aturan = pgwAktif().map(g => ({ id_user: g.id_user, ...(W.aturan.per[g.id_user] || {}) })).filter(a => String(a.maks || '').trim() || String(a.sesi_ok || '').trim() || String(a.tanggal_libur || '').trim() || String(a.tanggal_ok || '').trim() || String(a.mapel_ampu || '').trim());
  D.aturan = [...(String(W.aturan.maksDefault || '').trim() ? [{ id_periode: D.id_periode, id_user: '*', maks: String(W.aturan.maksDefault).trim(), sesi_ok: '', tanggal_libur: '', tanggal_ok: '', mapel_ampu: '' }] : []), ...aturan.map(a => ({ id_periode: D.id_periode, id_user: a.id_user, maks: String(a.maks || '').trim(), sesi_ok: String(a.sesi_ok || '').replace(/\s/g, ''), tanggal_libur: String(a.tanggal_libur || '').replace(/\s/g, ''), tanggal_ok: String(a.tanggal_ok || '').replace(/\s/g, ''), mapel_ampu: String(a.mapel_ampu || '').trim() }))];
  W.dirtyAt = false; S.ui.editing = W.dirty; render('pawas'); toast('Aturan disimpan', 'ok');
  enqueue('aturan.simpan', { id_periode: D.id_periode, maks_default: W.aturan.maksDefault, aturan }, { label: 'Aturan pengawas' });
};
ACT.pwXls = async () => {
  try { await lib('xlsx'); } catch (e) { return toast(e.message, 'bad'); } pwInit(); const ruang = pawasRuang(), nm = {}; pgwAktif().forEach(g => nm[g.id_user] = g.nama);
  const rows = [['Tanggal', 'Jam', 'Sesi', ...ruang.map(r => 'Ruang ' + r)]]; sesiUrut().forEach(s => rows.push([s.tanggal, s.jam_mulai + '-' + s.jam_selesai, s.label, ...ruang.map(r => { const x = S.pw.jp.find(y => y.id_sesi === s.id_sesi && y.no_ruang === r); return x ? (nm[x.id_pengawas] || '') : ''; })]));
  const ws = XLSX.utils.aoa_to_sheet(rows), wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, 'Pengawas Ruang'); XLSX.writeFile(wb, 'pengawas-ruang.xlsx');
};

/* ---------- Daftar Hadir Pengawas (dokumen administrasi) ---------- */
INP.hpTgl = el => { S.ui.hp.tgl = el.value; };
INP.hpNama = el => { S.ui.hp.nama = el.value; };
ACT.hpPdf = async el => {
  el.disabled = true; const old = el.innerHTML; el.innerHTML = '<span class="spin" style="width:18px;height:18px;border-width:3px"></span>Membuat PDF…';
  try {
    await libPdf(); const { jsPDF } = window.jspdf, h = S.ui.hp || { tgl: '', nama: '1' }, per = IX.per.nama || '', ruang = pawasRuang(), nm = {};
    (D.pengguna || []).forEach(u => nm[u.id_user] = u.nama);
    const sesi = sesiUrut().filter(s => !h.tgl || s.tanggal === h.tgl), hari = [...new Set(sesi.map(s => s.tanggal))];
    if (!hari.length) throw new Error('Belum ada sesi untuk dicetak.');
    const doc = new jsPDF({ unit: 'mm', format: 'a4', orientation: 'portrait' }); doc.__fresh = true;
    hari.forEach(tgl => {
      halaman(doc, 'portrait'); let y = kopPdf(doc, 210, 10);
      doc.setTextColor(0); doc.setFont('helvetica', 'bold'); doc.setFontSize(12); doc.text('DAFTAR HADIR PENGAWAS RUANG', 105, y, { align: 'center' }); doc.text(per.toUpperCase(), 105, y + 6, { align: 'center' });
      doc.setFont('helvetica', 'normal'); doc.setFontSize(10); doc.text('Hari/Tanggal : ' + tglPanjang(tgl), 14, y + 14);
      const body = []; let no = 0;
      sesi.filter(s => s.tanggal === tgl).forEach(s => {
        body.push([{ content: (s.label || 'Sesi') + '  ·  Pukul ' + s.jam_mulai + '–' + s.jam_selesai + '\nMapel: ' + mapelSesi(s.id_sesi), colSpan: 5, styles: { fillColor: [214, 244, 238], fontStyle: 'bold', textColor: 20 } }]);
        ruang.forEach(r => { const j = D.jp.find(x => x.id_sesi === s.id_sesi && x.no_ruang === r); body.push([++no, r, h.nama === '0' ? '' : (j && nm[j.id_pengawas]) || '', '', '']); });
      });
      doc.autoTable({ startY: y + 18, head: [['No', 'Ruang', 'Nama Pengawas', 'Tanda Tangan', 'Ket.']], body, styles: { fontSize: 9, cellPadding: 1.6, minCellHeight: 8, lineColor: [120, 120, 120], lineWidth: .2, textColor: 20 }, headStyles: { fillColor: [15, 110, 102], textColor: 255 }, columnStyles: { 0: { cellWidth: 11, halign: 'center' }, 1: { cellWidth: 16, halign: 'center' }, 3: { cellWidth: 46 }, 4: { cellWidth: 24 } }, margin: { left: 14, right: 14 } });
      ttdPdf(doc, 210, doc.lastAutoTable.finalY + 10, null);
    });
    const n = doc.getNumberOfPages(); let url = ''; try { url = URL.createObjectURL(doc.output('blob')); } catch (e) { }
    S.pdf = { doc, url, nama: 'daftar-hadir-pengawas.pdf' };
    modal({ title: 'PDF siap', sticky: true, body: `<div class="note ok">${ic('check')}<span><b>Daftar Hadir Pengawas</b> berhasil dibuat — ${n} halaman, ${hari.length} hari.</span></div><p class="help" style="margin-top:12px">Tekan <b>Unduh PDF</b>, lalu cetak dari file tersebut.</p>`, foot: `<button class="btn ghost" data-act="closeModal">Tutup</button>${url ? `<button class="btn ghost" data-act="pdfOpen">Buka di tab baru</button>` : ''}<button class="btn" data-act="pdfDl">${ic('down')}Unduh PDF</button>` });
  } catch (e) { toast('Gagal membuat PDF: ' + (e && e.message || e), 'bad', 8000); }
  el.disabled = false; el.innerHTML = old;
};

/* ---------- PWA: pasang di HP + service worker (file statis saja; panggilan ke script.google.com tidak pernah di-cache) ---------- */
let _pwa = null;
const _standalone = () => (window.matchMedia && matchMedia('(display-mode: standalone)').matches) || window.navigator.standalone === true;
const _ios = () => /iphone|ipad|ipod/i.test(navigator.userAgent) && !window.MSStream;
function tampilPasang(on) { $$('.js-install').forEach(b => b.classList.toggle('hidden', !on)); }
window.addEventListener('beforeinstallprompt', e => { e.preventDefault(); _pwa = e; if (!_standalone()) tampilPasang(true); });
window.addEventListener('appinstalled', () => { _pwa = null; tampilPasang(false); toast('SIMA terpasang di perangkat', 'ok'); });
ACT.pasangApp = async () => {
  if (_pwa) { _pwa.prompt(); try { const { outcome } = await _pwa.userChoice; if (outcome === 'accepted') tampilPasang(false); } catch (e) { } _pwa = null; return; }
  if (_ios()) modal({ title: 'Pasang di iPhone / iPad', body: '<p>Buka alamat ini di <b>Safari</b>, tekan tombol <b>Bagikan</b> (kotak berpanah ke atas), pilih <b>Tambahkan ke Layar Utama</b>, lalu <b>Tambah</b>.</p>', foot: '<button class="btn" data-act="closeModal">Mengerti</button>' });
  else modal({ title: 'Pasang di HP', body: '<p>Android (Chrome): menu <b>⋮</b> → <b>Instal aplikasi</b> / <b>Tambahkan ke layar utama</b>.</p>', foot: '<button class="btn" data-act="closeModal">Mengerti</button>' });
};
if (_ios() && !_standalone()) tampilPasang(true);          // iOS tidak punya beforeinstallprompt: tombol memberi petunjuk
if ('serviceWorker' in navigator && /^https?:$/.test(location.protocol) && location.hostname !== 'script.google.com') {
  window.addEventListener('load', () => { navigator.serviceWorker.register('./sw.js').catch(() => { }); });
}

/* ============================================================
   MODUL CBT — guru/wakur/admin (paket, soal, nilai, pantau) dan murid (beranda + ruang ujian)
   ============================================================ */
const CB_BENTUK = { PG: 'Pilihan Ganda', PGK: 'PG Kompleks', BS: 'Benar-Salah' };
const CB_HURUF = ['A', 'B', 'C', 'D', 'E'];
const sleepMs = ms => new Promise(r => setTimeout(r, ms));
const teksHtml = t => esc(t).replace(/\n/g, '<br>');
const gambarUrl = v => {
  v = String(v || '').trim(); if (!v) return '';
  if (/^https:\/\//i.test(v)) { const m = /(?:\/d\/|[?&]id=)([-\w]{20,})/.exec(v); return m && /(drive|docs)\.google\.com/.test(v) ? 'https://drive.google.com/thumbnail?id=' + m[1] + '&sz=w1200' : v; }
  return /^[-\w]{20,}$/.test(v) ? 'https://drive.google.com/thumbnail?id=' + v + '&sz=w1200' : '';
};
const fmtMs = ms => ms ? new Date(ms).toLocaleString('id-ID', { day: '2-digit', month: 'short', hour: '2-digit', minute: '2-digit' }) : '-';
const cbPill = st => ({ draf: pill('mute', 'Draf'), terbit: pill('H', 'Terbit'), tutup: pill('A', 'Ditutup'), selesai: pill('H', 'Selesai'), berjalan: pill('S', 'Mengerjakan'), terkunci: pill('A', 'Terkunci'), belum: pill('mute', 'Belum mulai') }[st] || pill('mute', st));
const cbBoleh = pk => ['Admin', 'Waka Kurikulum'].includes(S.me.peran) || (S.me.peran === 'Pengawas' && pk.id_guru === S.me.id);
const cbtKepsek = () => S.me && S.me.peran === 'Kepala Sekolah';
const cbSkel = '<div class="card"><div class="skel" style="height:140px"></div></div>';
function cbtTabs(v) {
  if (cbtKepsek()) return '';
  return `<div class="chips cbt-tabs" role="tablist" aria-label="Menu CBT">${[['cbtpaket', 'Paket Ujian'], ['cbtsoal', 'Bank Soal'], ['cbtnilai', 'Nilai & Laporan'], ['cbtpantau', 'Pantau & Reset']].map(t => `<button class="chip ${t[0] === v ? 'on' : ''}" role="tab" aria-selected="${t[0] === v}" data-act="go" data-v="${t[0]}" style="min-height:44px;min-width:0;padding:6px 16px">${t[1]}</button>`).join('')}</div>`;
}

/* ---------- muat data guru ---------- */
async function cbtLoad(force) {
  if (S.cbtBusy || (S.cbt && !force)) return; S.cbtBusy = true;
  const r = await rpc('cbt.data', {}); S.cbtBusy = false;
  if (!r.ok) { if (!r.auth) toast(r.message, 'bad'); S.cbtErr = r.message || 'Gagal memuat.'; } else { S.cbt = r.data; S.cbtErr = ''; S.cbtAt = Date.now(); }
  if (/^cbt/.test(S.view || '')) render(S.view);
}
function cbtData(v) {
  if (!S.cbt) { if (S.cbtErr) return { err: `<div class="card"><div class="note bad">${ic('alert')}<span>${esc(S.cbtErr)}</span></div><p style="margin-top:12px"><button class="btn" data-act="cbtRetry">Coba lagi</button></p></div>` }; if (!S.cbtBusy) cbtLoad(); return { err: cbSkel }; }
  if (Date.now() - (S.cbtAt || 0) > 30000 && !S.cbtBusy) cbtLoad(true);
  return { d: S.cbt };
}
ACT.cbtRetry = () => { S.cbtErr = ''; cbtLoad(true); render(S.view); };
const pktById = id => ((S.cbt && S.cbt.paket) || []).find(p => p.id_paket === id);
const sasaranTeks = p => [p.kelas.length ? p.kelas.join(', ') : '', p.murid.length ? p.murid.length + ' murid khusus' : ''].filter(Boolean).join(' + ');

/* ---------- Paket Ujian ---------- */
VIEWS.cbtpaket = () => {
  const x = cbtData(); if (x.err) return cbtTabs('cbtpaket') + x.err; const L = x.d.paket, pgw = isPgw();
  return cbtTabs('cbtpaket') + `<div class="card"><div class="card-h"><h3>Paket Ujian CBT</h3>${cbtKepsek() ? '' : `<button class="btn" data-act="cbtBaru">${ic('plus')}Paket baru</button>`}</div>
  <p class="help" style="margin-bottom:12px">Nilai = (jumlah bobot soal benar ÷ jumlah bobot seluruh soal) × 100. Soal yang belum dijawab dihitung salah.</p>
  ${L.length ? `<div class="tw"><table><thead><tr><th>Judul</th><th>Mapel</th>${pgw ? '' : '<th>Guru</th>'}<th>Sasaran</th><th class="n">Soal</th><th>Status</th><th class="n">Selesai</th><th></th></tr></thead><tbody>${L.map(p => `<tr><td><b>${esc(p.judul)}</b><div class="help">${p.durasi} menit${p.mulai ? ' · buka ' + esc(p.mulai.replace('T', ' ')) : ''}</div></td><td>${esc(p.mapel)}</td>${pgw ? '' : `<td>${esc(p.nama_guru)}</td>`}<td style="white-space:normal;min-width:140px">${esc(sasaranTeks(p))}<div class="help">${p.sasaran} murid</div></td><td class="n">${p.jml_soal}</td><td>${cbPill(p.status)}</td><td class="n">${p.selesai_n}/${p.sasaran}</td>
  <td style="white-space:nowrap">${cbBoleh(p) ? `<button class="btn ghost sm" data-act="cbtSoalBuka" data-id="${p.id_paket}">Soal</button> <button class="btn ghost sm" data-act="cbtEdit" data-id="${p.id_paket}">Ubah</button> ${p.status === 'terbit' ? `<button class="btn warn sm" data-act="cbtStatus" data-id="${p.id_paket}" data-s="tutup">Tutup</button>` : `<button class="btn sm" data-act="cbtStatus" data-id="${p.id_paket}" data-s="terbit">Terbitkan</button>`} <button class="ibtn" style="width:36px;height:36px" aria-label="Hapus paket" data-act="cbtHapus" data-id="${p.id_paket}">${ic('trash')}</button>` : ''}</td></tr>`).join('')}</tbody></table></div>` : kosong('list', cbtKepsek() ? 'Belum ada paket ujian.' : 'Belum ada paket ujian. Tekan <b>Paket baru</b> untuk memulai.')}</div>`;
};
ACT.cbtSoalBuka = el => { S.cbtSel = el.dataset.id; S.cbtSoal = null; go('cbtsoal'); };
ACT.cbtStatus = async el => {
  const id = el.dataset.id, st = el.dataset.s; el.disabled = true;
  const r = await rpc('cbt.paketStatus', { id_paket: id, status: st }); el.disabled = false;
  if (!r.ok) return toast(r.message, 'bad'); toast(st === 'terbit' ? 'Paket diterbitkan — murid sasaran dapat mengerjakan.' : 'Paket ditutup.', 'ok'); await cbtLoad(true);
};
ACT.cbtHapus = el => { const p = pktById(el.dataset.id); if (!p) return; confirmBox('Hapus paket ujian?', `Paket <b>${esc(p.judul)}</b> beserta soalnya akan dihapus permanen. Paket yang sudah dikerjakan murid tidak dapat dihapus.`, 'Hapus', async () => { const r = await rpc('cbt.paketHapus', { id_paket: p.id_paket }); if (!r.ok) return toast(r.message, 'bad'); toast('Paket dihapus', 'ok'); await cbtLoad(true); }, true); };
ACT.cbtBaru = () => cbtForm(null);
ACT.cbtEdit = el => cbtForm(pktById(el.dataset.id));
function cbtForm(p) {
  const d = S.cbt; if (!d) return;
  S.cbtF = { kelas: new Set(p ? p.kelas : []), murid: new Map() };
  if (p) p.murid.forEach(id => { const x = d.peserta.find(q => q.id_peserta === id); if (x) S.cbtF.murid.set(id, x); });
  const v = (k, df) => esc(p ? p[k] : df), yn = (k, df) => (p ? p[k] : df) === 'Y' ? 'checked' : '';
  modal({ title: p ? 'Ubah paket ujian' : 'Paket ujian baru', wide: true, sticky: true, body: `
  <div class="grid g2" style="gap:0 18px"><label class="field"><span>Judul paket</span><input class="inp" id="cf_judul" value="${v('judul', '')}" maxlength="120" placeholder="mis. Penilaian Harian 1 — Bab 3"></label>
  <label class="field"><span>Mata pelajaran</span><input class="inp" id="cf_mapel" list="cf_mapelL" value="${v('mapel', '')}" maxlength="80"><datalist id="cf_mapelL">${d.mapel.map(m => `<option value="${esc(m)}">`).join('')}</datalist></label>
  <label class="field"><span>Durasi (menit)</span><input class="inp" id="cf_durasi" type="number" min="1" max="600" value="${v('durasi', 60)}"></label>
  <div class="field"><span>Bobot per bentuk soal</span><div style="display:flex;gap:8px"><label style="flex:1"><small class="help">PG</small><input class="inp" id="cf_bpg" type="number" step="0.5" min="0.5" value="${v('bobot_pg', 1)}"></label><label style="flex:1"><small class="help">PG Kompleks</small><input class="inp" id="cf_bpgk" type="number" step="0.5" min="0.5" value="${v('bobot_pgk', 2)}"></label><label style="flex:1"><small class="help">Benar-Salah</small><input class="inp" id="cf_bbs" type="number" step="0.5" min="0.5" value="${v('bobot_bs', 1)}"></label></div></div></div>
  <p class="help">Setiap soal bernilai sesuai bobot bentuknya; nilai akhir dihitung otomatis: bobot soal benar ÷ bobot semua soal × 100. PG kompleks benar bila semua kunci terpilih tepat (semua-atau-tidak).</p>
  <div class="field"><span>Kelas sasaran</span><div class="toolbar" id="cf_kelas" style="flex-wrap:wrap">${d.kelas.map(k => `<label class="pill ${S.cbtF.kelas.has(k) ? '' : 'mute'}" style="cursor:pointer;min-height:36px"><input type="checkbox" class="cfK" value="${esc(k)}" ${S.cbtF.kelas.has(k) ? 'checked' : ''} data-ch="cfK" style="margin-right:6px">${esc(k)}</label>`).join('') || '<span class="help">Belum ada kelas. Impor data peserta dulu.</span>'}</div></div>
  <div class="field"><span>Murid khusus (berdasarkan nama) — opsional</span><input class="inp" id="cf_mq" data-in="cfMq" placeholder="Ketik nama atau kelas untuk mencari…" autocomplete="off"><div id="cf_ml" class="pgw" style="max-height:170px;overflow:auto"></div><div id="cf_ms" class="toolbar" style="flex-wrap:wrap;margin-top:8px"></div></div>
  <div class="grid g2" style="gap:0 18px;margin-top:6px"><label class="field"><span>Buka mulai (opsional, WIB)</span><input class="inp" id="cf_mulai" type="datetime-local" value="${v('mulai', '')}"></label><label class="field"><span>Tutup sampai (opsional, WIB)</span><input class="inp" id="cf_selesai" type="datetime-local" value="${v('selesai', '')}"></label></div>
  <div class="toolbar" style="flex-direction:column;align-items:flex-start;margin-top:10px"><label><input type="checkbox" id="cf_as" ${yn('acak_soal', 'Y')}> Acak urutan soal tiap murid</label><label><input type="checkbox" id="cf_ao" ${yn('acak_opsi', 'Y')}> Acak urutan pilihan jawaban</label><label><input type="checkbox" id="cf_tn" ${yn('tampil_nilai', 'Y')}> Tampilkan nilai ke murid setelah selesai</label><label><input type="checkbox" id="cf_sk" ${yn('sekali', 'Y')}> Sekali kerja (murid tidak dapat mengulang tanpa izin guru)</label></div>
  <div id="cf_err" class="err" role="alert"></div>`,
    foot: `<button class="btn ghost" data-act="closeModal">Batal</button><button class="btn" id="cf_ok">${ic('check')}Simpan</button>` });
  cbtMuridRender();
  $('#cf_ok').onclick = async () => {
    const q = { id_paket: p ? p.id_paket : '', judul: $('#cf_judul').value, mapel: $('#cf_mapel').value, durasi: $('#cf_durasi').value, bobot_pg: $('#cf_bpg').value, bobot_pgk: $('#cf_bpgk').value, bobot_bs: $('#cf_bbs').value, kelas: [...S.cbtF.kelas], murid: [...S.cbtF.murid.keys()], mulai: $('#cf_mulai').value, selesai: $('#cf_selesai').value, acak_soal: $('#cf_as').checked ? 'Y' : 'N', acak_opsi: $('#cf_ao').checked ? 'Y' : 'N', tampil_nilai: $('#cf_tn').checked ? 'Y' : 'N', sekali: $('#cf_sk').checked ? 'Y' : 'N' };
    const b = $('#cf_ok'); b.disabled = true; const r = await rpc('cbt.paketSimpan', q); b.disabled = false;
    if (!r.ok) { $('#cf_err').textContent = r.message; return; }
    closeModal(); toast('Paket disimpan', 'ok'); if (!p) S.cbtSel = r.data.paket.id_paket; await cbtLoad(true);
  };
}
INP.cfK = el => { const k = el.value; el.checked ? S.cbtF.kelas.add(k) : S.cbtF.kelas.delete(k); el.parentElement.classList.toggle('mute', !el.checked); };
INP.cfMq = () => cbtMuridRender();
function cbtMuridRender() {
  const q = ($('#cf_mq') ? $('#cf_mq').value : '').trim().toLowerCase(), F = S.cbtF; if (!F) return;
  const hit = q ? S.cbt.peserta.filter(x => !F.murid.has(x.id_peserta) && (x.nama.toLowerCase().includes(q) || x.kode_kelas.toLowerCase().includes(q))).slice(0, 40) : [];
  $('#cf_ml').innerHTML = hit.map(x => `<div style="cursor:pointer" data-act="cfMAdd" data-id="${esc(x.id_peserta)}" tabindex="0" role="button"><b style="flex:1">${esc(x.nama)}</b><span class="pill mute">${esc(x.kode_kelas)}</span></div>`).join('') || (q ? '<span class="help">Tidak ada murid yang cocok.</span>' : '');
  $('#cf_ms').innerHTML = [...F.murid.values()].map(x => `<span class="pill">${esc(x.nama)} · ${esc(x.kode_kelas)} <button class="ibtn" style="width:22px;height:22px;border:0" aria-label="Hapus ${esc(x.nama)}" data-act="cfMDel" data-id="${esc(x.id_peserta)}">×</button></span>`).join('');
}
ACT.cfMAdd = el => { const x = S.cbt.peserta.find(q => q.id_peserta === el.dataset.id); if (x) S.cbtF.murid.set(x.id_peserta, x); cbtMuridRender(); };
ACT.cfMDel = el => { S.cbtF.murid.delete(el.dataset.id); cbtMuridRender(); };

/* ---------- Bank Soal ---------- */
async function cbtLoadSoal() {
  const id = S.cbtSel; if (S.cbtSoalBusy || !id) return; S.cbtSoalBusy = true;
  const r = await rpc('cbt.soalData', { id_paket: id }); S.cbtSoalBusy = false;
  S.cbtSoal = r.ok ? { id, ...r.data } : { id, err: r.message };
  if (S.view === 'cbtsoal') render('cbtsoal');
}
VIEWS.cbtsoal = () => {
  const x = cbtData(); if (x.err) return cbtTabs('cbtsoal') + x.err; const L = x.d.paket;
  if (!L.length) return cbtTabs('cbtsoal') + `<div class="card">${kosong('list', 'Buat paket ujian dulu di menu <b>Paket Ujian</b>.')}</div>`;
  if (!S.cbtSel || !pktById(S.cbtSel)) { S.cbtSel = L[0].id_paket; S.cbtSoal = null; }
  const pk = pktById(S.cbtSel), head = `<div class="card"><div class="card-h"><h3>Bank Soal</h3><select class="inp" style="width:auto;max-width:100%" data-ch="cbtSel" aria-label="Pilih paket">${L.map(p => `<option value="${p.id_paket}" ${p.id_paket === S.cbtSel ? 'selected' : ''}>${esc(p.judul)} — ${esc(p.mapel)}</option>`).join('')}</select></div>`;
  const sd = S.cbtSoal;
  if (!sd || sd.id !== S.cbtSel) { if (!S.cbtSoalBusy) cbtLoadSoal(); return cbtTabs('cbtsoal') + head + '<div class="skel" style="height:120px"></div></div>'; }
  if (sd.err) return cbtTabs('cbtsoal') + head + `<div class="note bad">${ic('alert')}<span>${esc(sd.err)}</span></div></div>`;
  const edit = cbBoleh(pk) && !sd.terkunci, bw = { PG: pk.bobot_pg, PGK: pk.bobot_pgk, BS: pk.bobot_bs }, tot = sd.soal.reduce((t, q) => t + bw[q.bentuk], 0);
  return cbtTabs('cbtsoal') + head + `<div class="toolbar" style="margin-bottom:12px">${edit ? `<button class="btn" data-act="cbtSoalBaru">${ic('plus')}Tambah soal</button><button class="btn ghost" data-act="cbtTpl">${ic('file')}Template Excel</button><label class="btn ghost" style="cursor:pointer">${ic('send')}Unggah Excel<input type="file" id="cbtFile" accept=".xlsx,.xls,.csv" hidden></label>` : ''}<span class="help">${sd.soal.length} soal · total bobot ${tot} · bobot PG ${bw.PG}, PGK ${bw.PGK}, BS ${bw.BS}</span></div>
  ${sd.terkunci ? `<div class="note" style="margin-bottom:12px">${ic('lock')}<span>Sudah ada murid yang mengerjakan paket ini, sehingga soal dikunci agar nilai tetap adil.</span></div>` : ''}
  ${sd.soal.length ? sd.soal.map((q, i) => `<article class="psesi" style="margin-bottom:10px"><div style="display:flex;gap:8px;align-items:center;flex-wrap:wrap"><b>${q.no}.</b>${pill('mute', CB_BENTUK[q.bentuk])}${q.gambar ? pill('I', 'Gambar') : ''}<span style="flex:1"></span>${edit ? `<button class="ibtn" style="width:36px;height:36px" aria-label="Naik" data-act="cbtGeser" data-id="${q.id_soal}" data-a="naik" ${i === 0 ? 'disabled' : ''}>${ic('up')}</button><button class="ibtn" style="width:36px;height:36px" aria-label="Turun" data-act="cbtGeser" data-id="${q.id_soal}" data-a="turun" ${i === sd.soal.length - 1 ? 'disabled' : ''}>${ic('down')}</button><button class="btn ghost sm" data-act="cbtSoalEdit" data-id="${q.id_soal}">${ic('edit')}Ubah</button><button class="ibtn" style="width:36px;height:36px" aria-label="Hapus soal" data-act="cbtSoalDel" data-id="${q.id_soal}">${ic('trash')}</button>` : `<button class="btn ghost sm" data-act="cbtSoalEdit" data-id="${q.id_soal}">Lihat</button>`}</div>
  <div style="margin:8px 0;white-space:normal">${teksHtml(q.teks)}</div>
  ${q.bentuk === 'BS' ? `<div class="help">Kunci: <b>${q.kunci === 'B' ? 'Benar' : 'Salah'}</b></div>` : `<div class="pgw" style="grid-template-columns:repeat(auto-fill,minmax(200px,1fr))">${Object.keys(q.opsi).map(h => `<div style="${q.kunci.split(',').includes(h) ? 'outline:2px solid var(--accent)' : ''}"><b>${h}.</b> <span style="white-space:normal">${esc(q.opsi[h])}</span>${q.kunci.split(',').includes(h) ? ' ✓' : ''}</div>`).join('')}</div>`}</article>`).join('') : kosong('list', 'Belum ada soal. Tambah soal satu per satu, atau unggah dari Excel.')}</div>`;
};
AFTER.cbtsoal = () => { const f = $('#cbtFile'); if (f) f.onchange = e => { if (e.target.files[0]) cbtBacaXls(e.target.files[0]); e.target.value = ''; }; };
INP.cbtSel = el => { S.cbtSel = el.value; S.cbtSoal = null; render('cbtsoal'); };
ACT.cbtGeser = async el => { const r = await rpc('cbt.soalGeser', { id_paket: S.cbtSel, id_soal: el.dataset.id, arah: el.dataset.a }); if (!r.ok) return toast(r.message, 'bad'); S.cbtSoal.soal = r.data.soal; render('cbtsoal'); };
ACT.cbtSoalDel = el => confirmBox('Hapus soal?', 'Soal ini dihapus dan nomor soal disusun ulang.', 'Hapus', async () => { const r = await rpc('cbt.soalHapus', { id_paket: S.cbtSel, id_soal: el.dataset.id }); if (!r.ok) return toast(r.message, 'bad'); S.cbtSoal.soal = r.data.soal; S.cbtAt = 0; render('cbtsoal'); toast('Soal dihapus', 'ok'); }, true);
ACT.cbtSoalBaru = () => cbtSoalForm(null);
ACT.cbtSoalEdit = el => cbtSoalForm(S.cbtSoal.soal.find(q => q.id_soal === el.dataset.id));
function cbtSoalBody(q) {
  const b = q.bentuk, ks = String(q.kunci || '').split(',').filter(Boolean);
  const opsi = b === 'BS' ? `<div class="field"><span>Kunci jawaban</span><div class="toolbar"><label><input type="radio" name="sq_k" value="B" ${q.kunci === 'B' ? 'checked' : ''}> Benar</label><label><input type="radio" name="sq_k" value="S" ${q.kunci === 'S' ? 'checked' : ''}> Salah</label></div><p class="help">Benar-Salah: satu pernyataan per soal.</p></div>`
    : `<div class="field"><span>Pilihan jawaban &amp; kunci ${b === 'PGK' ? '(centang semua yang benar)' : '(pilih satu yang benar)'}</span>${CB_HURUF.map(h => `<div style="display:flex;gap:10px;align-items:center;margin-bottom:8px"><input type="${b === 'PGK' ? 'checkbox' : 'radio'}" name="sq_k" value="${h}" ${ks.includes(h) ? 'checked' : ''} aria-label="Kunci ${h}" style="width:22px;height:22px"><b style="width:18px">${h}</b><input class="inp sq-o" data-h="${h}" value="${esc((q.opsi || {})[h] || '')}" placeholder="Pilihan ${h}${h > 'B' ? ' (boleh kosong)' : ''}"></div>`).join('')}</div>`;
  return `<label class="field"><span>Teks soal</span><textarea class="inp" id="sq_teks" rows="4" maxlength="4000">${esc(q.teks || '')}</textarea></label>
  <label class="field"><span>Gambar (opsional) — link Google Drive / ID file / link https</span><input class="inp" id="sq_gambar" value="${esc(q.gambar || '')}" placeholder="https://drive.google.com/file/d/…"></label><p class="help">File gambar di Drive harus dibagikan "Siapa saja yang memiliki link" agar tampil di layar murid.</p>${opsi}<div id="sq_err" class="err" role="alert"></div>`;
}
function cbtSoalAmbil() {
  const b = $('#sq_bentuk').value, q = { bentuk: b, teks: $('#sq_teks') ? $('#sq_teks').value : '', gambar: $('#sq_gambar') ? $('#sq_gambar').value : '', opsi: {}, kunci: '' };
  $$('.sq-o').forEach(i => { q.opsi[i.dataset.h] = i.value; }); q.kunci = $$('input[name="sq_k"]:checked').map(i => i.value).join(','); return q;
}
function cbtSoalForm(q0) {
  const ro = !q0 ? false : !cbBoleh(pktById(S.cbtSel)) || S.cbtSoal.terkunci, q = q0 || { bentuk: 'PG', teks: '', gambar: '', opsi: {}, kunci: '' };
  modal({ title: q0 ? (ro ? 'Soal ' + q0.no : 'Ubah soal ' + q0.no) : 'Soal baru', wide: true, sticky: true, body: `<label class="field"><span>Bentuk soal</span><select class="inp" id="sq_bentuk" data-ch="sqBentuk" ${ro ? 'disabled' : ''}>${Object.keys(CB_BENTUK).map(k => `<option value="${k}" ${q.bentuk === k ? 'selected' : ''}>${CB_BENTUK[k]}</option>`).join('')}</select></label><div id="sq_body">${cbtSoalBody(q)}</div>`,
    foot: `<button class="btn ghost" data-act="closeModal">${ro ? 'Tutup' : 'Batal'}</button>${ro ? '' : `<button class="btn" id="sq_ok">${ic('check')}Simpan soal</button>`}` });
  if (ro) { $$('#modal input,#modal textarea').forEach(e => e.disabled = true); return; }
  $('#sq_ok').onclick = async () => {
    const d = cbtSoalAmbil(); if (q0) d.id_soal = q0.id_soal; const b = $('#sq_ok'); b.disabled = true;
    const r = await rpc('cbt.soalSimpan', { id_paket: S.cbtSel, soal: d }); b.disabled = false;
    if (!r.ok) { $('#sq_err').textContent = r.message; return; }
    closeModal(); S.cbtSoal.soal = r.data.soal; S.cbtAt = 0; render('cbtsoal'); toast('Soal disimpan', 'ok');
  };
}
INP.sqBentuk = el => { const cur = cbtSoalAmbil(); if (el.value === 'BS') cur.kunci = ''; else if (el.value === 'PG') cur.kunci = cur.kunci.split(',')[0] || ''; cur.bentuk = el.value; $('#sq_body').innerHTML = cbtSoalBody(cur); };
const CB_ALIAS = { bentuk: 'bentuk', bentuksoal: 'bentuk', jenis: 'bentuk', soal: 'soal', pertanyaan: 'soal', teks: 'soal', teksoal: 'soal', gambar: 'gambar', img: 'gambar', a: 'A', opsia: 'A', pilihana: 'A', b: 'B', opsib: 'B', pilihanb: 'B', c: 'C', opsic: 'C', pilihanc: 'C', d: 'D', opsid: 'D', pilihand: 'D', e: 'E', opsie: 'E', pilihane: 'E', kunci: 'kunci', kuncijawaban: 'kunci', jawaban: 'kunci' };
ACT.cbtTpl = async () => {
  try { await lib('xlsx'); } catch (e) { return toast(e.message, 'bad'); }
  const head = ['bentuk', 'soal', 'gambar', 'A', 'B', 'C', 'D', 'E', 'kunci'];
  const rows = [head,
    ['PG', 'Ibu kota Indonesia adalah …', '', 'Bandung', 'Jakarta', 'Surabaya', 'Medan', '', 'B'],
    ['PG', 'Perhatikan gambar berikut. Bangun apakah ini?', 'https://drive.google.com/file/d/ID_FILE_GAMBAR/view', 'Persegi', 'Segitiga', 'Lingkaran', '', '', 'B'],
    ['PGK', 'Pilih semua bilangan prima.', '', '2', '4', '5', '9', '11', 'A,C,E'],
    ['BS', 'Matahari terbit dari arah barat.', '', '', '', '', '', '', 'S'],
    ['BS', 'Air mendidih pada suhu 100 °C (tekanan 1 atm).', '', '', '', '', '', '', 'B']];
  const pet = [['PETUNJUK PENGISIAN'], [''], ['bentuk', 'PG = pilihan ganda (1 kunci) · PGK = pilihan ganda kompleks (≥ 2 kunci, nilai semua-atau-tidak) · BS = benar-salah (1 pernyataan per baris)'], ['soal', 'Isi teks soal/pernyataan. Rumus ditulis sebagai teks biasa.'], ['gambar', 'Opsional. Tempel link Google Drive atau ID file (bagikan "Siapa saja yang memiliki link"), atau link https gambar.'], ['A–E', 'Pilihan jawaban (minimal 2 untuk PG/PGK). Kosongkan untuk BS.'], ['kunci', 'PG: satu huruf, mis. B · PGK: huruf dipisah koma, mis. A,C,E · BS: B (Benar) atau S (Salah)'], [''], ['Jangan ubah judul kolom pada baris pertama. Hapus baris contoh sebelum mengunggah.']];
  const wb = XLSX.utils.book_new(), ws = XLSX.utils.aoa_to_sheet(rows); ws['!cols'] = [10, 52, 34, 18, 18, 18, 18, 18, 10].map(w => ({ wch: w })); XLSX.utils.book_append_sheet(wb, ws, 'Soal');
  const w2 = XLSX.utils.aoa_to_sheet(pet); w2['!cols'] = [{ wch: 12 }, { wch: 110 }]; XLSX.utils.book_append_sheet(wb, w2, 'Petunjuk'); XLSX.writeFile(wb, 'template-soal-cbt-sima.xlsx');
};
async function cbtBacaXls(file) {
  try { await lib('xlsx'); } catch (e) { return toast(e.message, 'bad'); }
  let baris; try {
    const wb = XLSX.read(await file.arrayBuffer(), { type: 'array' }), sh = wb.SheetNames.find(n => nk(n) === 'soal') || wb.SheetNames[0];
    baris = XLSX.utils.sheet_to_json(wb.Sheets[sh], { defval: '', raw: false }).map(r => { const o = {}; Object.keys(r).forEach(c => { const a = CB_ALIAS[nk(c)]; if (a) o[a] = String(r[c]).trim(); }); return o; }).filter(o => Object.values(o).some(v => v !== ''));
  } catch (e) { return toast('File tidak bisa dibaca: ' + e.message, 'bad'); }
  if (!baris.length) return toast('Tidak ada baris soal. Pastikan judul kolom sesuai template.', 'bad');
  const r = await rpc('cbt.soalImpor', { id_paket: S.cbtSel, baris, dryRun: true }); if (!r.ok) return toast(r.message, 'bad');
  const d = r.data;
  if (d.galat.length) return modal({ title: 'Ada soal yang perlu diperbaiki', wide: true, body: `<div class="note bad">${ic('alert')}<span>Tidak ada soal yang diimpor. Perbaiki baris berikut di Excel lalu unggah ulang.</span></div><div class="tw" style="margin-top:12px"><table><thead><tr><th class="n">Baris Excel</th><th>Masalah</th></tr></thead><tbody>${d.galat.map(g => `<tr><td class="n">${g.baris}</td><td style="white-space:normal">${esc(g.pesan)}</td></tr>`).join('')}</tbody></table></div>`, foot: '<button class="btn" data-act="closeModal">Tutup</button>' });
  const ada = (S.cbtSoal && S.cbtSoal.soal.length) || 0;
  modal({ title: 'Impor soal dari Excel', body: `<div class="note ok">${ic('check')}<span>${d.diterima} soal valid dan siap diimpor.</span></div>${ada ? `<div class="field"><span>Paket ini sudah punya ${ada} soal</span><label style="display:flex;gap:8px;min-height:40px;align-items:center"><input type="radio" name="imM" value="ganti" checked> Ganti semua soal lama</label><label style="display:flex;gap:8px;min-height:40px;align-items:center"><input type="radio" name="imM" value="tambah"> Tambahkan di akhir</label></div>` : ''}`, foot: '<button class="btn ghost" data-act="closeModal">Batal</button><button class="btn" id="imGo">Impor sekarang</button>' });
  $('#imGo').onclick = async () => {
    const mode = ($('input[name="imM"]:checked') || {}).value || 'ganti', b = $('#imGo'); b.disabled = true;
    const r2 = await rpc('cbt.soalImpor', { id_paket: S.cbtSel, baris, mode }); b.disabled = false;
    if (!r2.ok) return toast(r2.message, 'bad'); closeModal(); S.cbtSoal.soal = r2.data.soal; S.cbtAt = 0; render('cbtsoal'); toast(r2.data.diterima + ' soal diimpor', 'ok');
  };
}

/* ---------- Nilai & Laporan ---------- */
async function cbtLoadN(force) {
  if (S.cbtNBusy || (S.cbtN && !force)) return; S.cbtNBusy = true;
  const r = await rpc('cbt.nilai', { id_paket: '*' }); S.cbtNBusy = false;
  if (!r.ok) { if (!r.auth) toast(r.message, 'bad'); S.cbtNErr = r.message; } else { S.cbtN = r.data.hasil; S.cbtNErr = ''; S.cbtNAt = Date.now(); }
  if (/^cbt(nilai|pantau)$/.test(S.view || '')) render(S.view);
}
function cbtNData() {
  if (!S.cbtN) { if (S.cbtNErr) return { err: `<div class="card"><div class="note bad">${ic('alert')}<span>${esc(S.cbtNErr)}</span></div><p style="margin-top:12px"><button class="btn" data-act="cbtNRetry">Coba lagi</button></p></div>` }; if (!S.cbtNBusy) cbtLoadN(); return { err: cbSkel }; }
  if (Date.now() - (S.cbtNAt || 0) > 30000 && !S.cbtNBusy && S.view === 'cbtnilai') cbtLoadN(true);
  return { d: S.cbtN };
}
ACT.cbtNRetry = () => { S.cbtNErr = ''; cbtLoadN(true); render(S.view); };
const fmtSkor = v => v == null ? '-' : (Math.round(v * 100) / 100).toString().replace('.', ',');
VIEWS.cbtnilai = () => {
  const x = cbtNData(), tabs = cbtTabs('cbtnilai'); if (x.err) return tabs + x.err; const H = x.d;
  if (!H.length) return tabs + `<div class="card">${kosong('list', 'Belum ada paket ujian.')}</div>`;
  const sel = S.cbtNSel && (S.cbtNSel === '*' || H.find(h => h.paket.id_paket === S.cbtNSel)) ? S.cbtNSel : H[0].paket.id_paket; S.cbtNSel = sel;
  const opt = `<select class="inp" style="width:auto;max-width:100%" data-ch="cbtNSel" aria-label="Pilih paket">${H.map(h => `<option value="${h.paket.id_paket}" ${sel === h.paket.id_paket ? 'selected' : ''}>${esc(h.paket.judul)} — ${esc(h.paket.mapel)}</option>`).join('')}<option value="*" ${sel === '*' ? 'selected' : ''}>Semua paket (rekap)</option></select>`;
  const head = `<div class="card-h"><h3>Nilai &amp; Laporan</h3>${opt}<button class="btn" data-act="cbtXls">${ic('file')}Unduh Excel</button></div>`;
  if (sel === '*') {
    const peta = {}; H.forEach(h => h.baris.forEach(b => { (peta[b.id_peserta] = peta[b.id_peserta] || { nama: b.nama, kelas: b.kode_kelas, n: {} }).n[h.paket.id_paket] = b; }));
    const rows = Object.values(peta).sort((a, b) => a.kelas.localeCompare(b.kelas) || a.nama.localeCompare(b.nama));
    return tabs + `<div class="card">${head}<div class="tw"><table><thead><tr><th>Nama</th><th>Kelas</th>${H.map(h => `<th class="n" title="${esc(h.paket.judul)}">${esc(h.paket.mapel)}</th>`).join('')}<th class="n">Rata-rata</th></tr></thead><tbody>${rows.map(r => { const v = H.map(h => r.n[h.paket.id_paket]), ok = v.filter(b => b && b.status === 'selesai' && b.skor != null).map(b => b.skor); return `<tr><td>${esc(r.nama)}</td><td>${esc(r.kelas)}</td>${v.map(b => `<td class="n">${b && b.status === 'selesai' ? fmtSkor(b.skor) : '<span class="help">—</span>'}</td>`).join('')}<td class="n"><b>${ok.length ? fmtSkor(ok.reduce((a, c) => a + c, 0) / ok.length) : '-'}</b></td></tr>`; }).join('')}</tbody></table></div></div>`;
  }
  const h = H.find(z => z.paket.id_paket === sel), kls = [...new Set(h.baris.map(b => b.kode_kelas))].sort(), kf = S.cbtKF && kls.includes(S.cbtKF) ? S.cbtKF : '', rs = h.ringkas, bar = h.baris.filter(b => !kf || b.kode_kelas === kf);
  return tabs + `<div class="card">${head}
  <div class="grid g3" style="margin-bottom:16px"><div class="stat t"><b>${rs.selesai}/${rs.sasaran}</b><span>Sudah selesai</span></div><div class="stat b"><b>${fmtSkor(rs.rata)}</b><span>Rata-rata</span></div><div class="stat o"><b>${fmtSkor(rs.tertinggi)} / ${fmtSkor(rs.terendah)}</b><span>Tertinggi / terendah</span></div></div>
  <div class="toolbar" style="margin-bottom:10px"><select class="inp" style="width:auto" data-ch="cbtKF" aria-label="Filter kelas"><option value="">Semua kelas</option>${kls.map(k => `<option ${k === kf ? 'selected' : ''}>${esc(k)}</option>`).join('')}</select><span class="help">Nilai = bobot benar ÷ total bobot × 100 · soal kosong dihitung salah</span></div>
  <div class="tw"><table><thead><tr><th class="n">No</th><th>Nama</th><th>Kelas</th><th>Status</th><th class="n">Nilai</th><th class="n">Benar</th><th class="n">Pelanggaran</th><th>Selesai</th></tr></thead><tbody>${bar.map((b, i) => `<tr><td class="n">${i + 1}</td><td>${esc(b.nama)}</td><td>${esc(b.kode_kelas)}</td><td>${cbPill(b.status)}</td><td class="n"><b>${b.status === 'selesai' ? fmtSkor(b.skor) : '-'}</b></td><td class="n">${b.status === 'selesai' ? b.benar + '/' + b.total : '-'}</td><td class="n">${b.pelanggaran || 0}</td><td>${b.status === 'selesai' ? fmtMs(b.selesai_ms) : ''}${b.alasan && b.status === 'selesai' ? ` <span class="help">(${esc(b.alasan)})</span>` : ''}</td></tr>`).join('') || '<tr><td colspan="8" class="help">Tidak ada data.</td></tr>'}</tbody></table></div></div>`;
};
INP.cbtNSel = el => { S.cbtNSel = el.value; S.cbtKF = ''; render('cbtnilai'); };
INP.cbtKF = el => { S.cbtKF = el.value; render('cbtnilai'); };
const rataArr = a => a.length ? Math.round(a.reduce((x, y) => x + y, 0) / a.length * 100) / 100 : '';
ACT.cbtXls = async () => {
  try { await lib('xlsx'); } catch (e) { return toast(e.message, 'bad'); }
  const H = S.cbtN || [], sel = S.cbtNSel, wb = XLSX.utils.book_new(), add = (nm, a, w) => { const ws = XLSX.utils.aoa_to_sheet(a); ws['!cols'] = (w || []).map(x => ({ wch: x })); XLSX.utils.book_append_sheet(wb, ws, nm); };
  const tgl = new Date().toLocaleString('id-ID'), mad = (D && D.pengaturan && D.pengaturan.nama_madrasah) || 'MA TPYQ 2 M', st = { selesai: 'Selesai', berjalan: 'Mengerjakan', terkunci: 'Terkunci', belum: 'Belum mulai' };
  let nama = 'rekap';
  if (sel === '*') {
    const peta = {}; H.forEach(h => h.baris.forEach(b => { (peta[b.id_peserta] = peta[b.id_peserta] || { nama: b.nama, kelas: b.kode_kelas, n: {} }).n[h.paket.id_paket] = b; }));
    const rows = Object.values(peta).sort((a, b) => a.kelas.localeCompare(b.kelas) || a.nama.localeCompare(b.nama)).map((r, i) => { const v = H.map(h => r.n[h.paket.id_paket]), ok = v.filter(b => b && b.status === 'selesai' && b.skor != null).map(b => b.skor); return [i + 1, r.nama, r.kelas, ...v.map(b => b && b.status === 'selesai' ? b.skor : ''), rataArr(ok)]; });
    add('Rekap Nilai', [[mad + ' — Rekap Nilai CBT'], ['Dicetak: ' + tgl], [], ['No', 'Nama', 'Kelas', ...H.map(h => h.paket.judul + ' (' + h.paket.mapel + ')'), 'Rata-rata'], ...rows], [5, 30, 12, ...H.map(() => 18), 12]);
    add('Ringkasan Paket', [['Paket', 'Mapel', 'Guru', 'Sasaran', 'Selesai', 'Rata-rata', 'Tertinggi', 'Terendah'], ...H.map(h => [h.paket.judul, h.paket.mapel, h.paket.nama_guru, h.ringkas.sasaran, h.ringkas.selesai, h.ringkas.rata == null ? '' : h.ringkas.rata, h.ringkas.tertinggi == null ? '' : h.ringkas.tertinggi, h.ringkas.terendah == null ? '' : h.ringkas.terendah])], [34, 20, 22, 9, 9, 10, 10, 10]);
  } else {
    const h = H.find(z => z.paket.id_paket === sel); if (!h) return toast('Pilih paket dulu.', 'bad'); nama = h.paket.judul.replace(/[^\w]+/g, '-').toLowerCase().slice(0, 40) || 'paket';
    add('Nilai', [[mad + ' — Nilai CBT'], ['Paket: ' + h.paket.judul], ['Mapel: ' + h.paket.mapel + ' · Guru: ' + h.paket.nama_guru + ' · Durasi: ' + h.paket.durasi + ' menit'], ['Dicetak: ' + tgl], [], ['No', 'Nama', 'Kelas', 'Status', 'Nilai', 'Benar', 'Jumlah Soal', 'Pelanggaran', 'Selesai', 'Keterangan'], ...h.baris.map((b, i) => [i + 1, b.nama, b.kode_kelas, st[b.status] || b.status, b.status === 'selesai' ? b.skor : '', b.status === 'selesai' ? b.benar : '', b.status === 'selesai' ? b.total : '', b.pelanggaran || 0, b.status === 'selesai' ? fmtMs(b.selesai_ms) : '', b.alasan || ''])], [5, 30, 12, 14, 8, 8, 12, 12, 18, 26]);
    const per = {}; h.baris.forEach(b => { (per[b.kode_kelas] = per[b.kode_kelas] || []).push(b); });
    add('Ringkasan', [['Ringkasan Nilai'], ['Sasaran', h.ringkas.sasaran], ['Sudah selesai', h.ringkas.selesai], ['Belum selesai', h.ringkas.sasaran - h.ringkas.selesai], ['Rata-rata', h.ringkas.rata == null ? '' : h.ringkas.rata], ['Tertinggi', h.ringkas.tertinggi == null ? '' : h.ringkas.tertinggi], ['Terendah', h.ringkas.terendah == null ? '' : h.ringkas.terendah], [], ['Kelas', 'Sasaran', 'Selesai', 'Rata-rata'], ...Object.keys(per).sort().map(k => { const ok = per[k].filter(b => b.status === 'selesai').map(b => b.skor); return [k, per[k].length, ok.length, rataArr(ok)]; })], [20, 12, 12, 12]);
    const pm = {}; h.baris.forEach(b => { pm[b.id_sesi] = b; });
    add('Pelanggaran', [['Nama', 'Kelas', 'Pelanggaran ke-', 'Waktu', 'Keterangan'], ...h.log.map(l => { const b = pm[l.id_sesi] || {}; return [b.nama || '', b.kode_kelas || '', Number(l.ke), new Date(l.waktu).toLocaleString('id-ID'), l.ket]; })], [30, 12, 14, 22, 24]);
  }
  XLSX.writeFile(wb, 'nilai-cbt-' + nama + '.xlsx'); toast('Excel diunduh', 'ok');
};

/* ---------- Pantau & Reset ---------- */
VIEWS.cbtpantau = () => {
  const x = cbtNData(), tabs = cbtTabs('cbtpantau'); if (x.err) return tabs + x.err; const H = x.d;
  if (!H.length) return tabs + `<div class="card">${kosong('list', 'Belum ada paket ujian.')}</div>`;
  const sel = S.cbtPSel && H.find(h => h.paket.id_paket === S.cbtPSel) ? S.cbtPSel : (H.find(h => h.paket.status === 'terbit') || H[0]).paket.id_paket; S.cbtPSel = sel;
  const h = H.find(z => z.paket.id_paket === sel), urut = { terkunci: 0, berjalan: 1, belum: 2, selesai: 3 }, bar = h.baris.slice().sort((a, b) => urut[a.status] - urut[b.status] || a.nama.localeCompare(b.nama)), boleh = cbBoleh(h.paket);
  const n = k => h.baris.filter(b => b.status === k).length;
  return tabs + `<div class="card"><div class="card-h"><h3>Pantau &amp; Reset</h3><select class="inp" style="width:auto;max-width:100%" data-ch="cbtPSel" aria-label="Pilih paket">${H.map(z => `<option value="${z.paket.id_paket}" ${sel === z.paket.id_paket ? 'selected' : ''}>${esc(z.paket.judul)} — ${esc(z.paket.mapel)}</option>`).join('')}</select><button class="btn ghost" data-act="cbtNRetry">Segarkan</button></div>
  <div class="toolbar" style="margin-bottom:12px">${pill('A', 'Terkunci ' + n('terkunci'))}${pill('S', 'Mengerjakan ' + n('berjalan'))}${pill('mute', 'Belum mulai ' + n('belum'))}${pill('H', 'Selesai ' + n('selesai'))}<span class="help">Diperbarui otomatis tiap 15 detik</span></div>
  <div class="tw"><table><thead><tr><th>Nama</th><th>Kelas</th><th>Status</th><th class="n">Pelanggaran</th><th></th></tr></thead><tbody>${bar.map(b => `<tr><td>${esc(b.nama)}</td><td>${esc(b.kode_kelas)}</td><td>${cbPill(b.status)}</td><td class="n">${b.pelanggaran || 0}</td><td style="white-space:nowrap">${boleh && b.id_sesi ? `${b.status === 'terkunci' ? `<button class="btn sm" data-act="cbtReset" data-id="${b.id_sesi}">${ic('lock')}Buka kunci</button> ` : ''}${b.status === 'berjalan' || b.status === 'terkunci' ? `<button class="btn ghost sm" data-act="cbtSelesaikan" data-id="${b.id_sesi}">Selesaikan</button> ` : ''}${b.status !== 'belum' ? `<button class="btn ghost sm" data-act="cbtUlang" data-id="${b.id_sesi}">Izinkan ulang</button>` : ''}` : ''}</td></tr>`).join('')}</tbody></table></div></div>`;
};
AFTER.cbtpantau = () => { if (S.cbtPoll) return; S.cbtPoll = setInterval(() => { if (S.view !== 'cbtpantau') { clearInterval(S.cbtPoll); S.cbtPoll = 0; return; } if (document.visibilityState === 'visible' && !$('#modal')) cbtLoadN(true); }, 15000); };
INP.cbtPSel = el => { S.cbtPSel = el.value; render('cbtpantau'); };
const cbtAksi = async (aksi, id, ok) => { const r = await rpc(aksi, { id_sesi: id }); if (!r.ok) toast(r.message, 'bad'); else toast(ok, 'ok'); await cbtLoadN(true); };
ACT.cbtReset = el => confirmBox('Buka kunci layar murid?', 'Murid dapat melanjutkan ujian (otomatis dalam beberapa detik). Satu pelanggaran lagi akan mengunci layarnya kembali.', 'Buka kunci', () => cbtAksi('cbt.reset', el.dataset.id, 'Layar murid dibuka'));
ACT.cbtSelesaikan = el => confirmBox('Selesaikan ujian murid ini?', 'Nilai dihitung dari jawaban yang sudah tersimpan.', 'Selesaikan', () => cbtAksi('cbt.selesaikan', el.dataset.id, 'Ujian diselesaikan'), true);
ACT.cbtUlang = el => confirmBox('Izinkan murid mengulang?', 'Hasil sebelumnya dibatalkan dan murid dapat memulai ujian dari awal.', 'Izinkan', () => cbtAksi('cbt.izinUlang', el.dataset.id, 'Murid dapat mengulang'), true);

/* ---------- Pengaturan CBT (Admin) ---------- */
const _vpeng = VIEWS.pengaturan;
VIEWS.pengaturan = () => { const P = (D && D.pengaturan) || {}; return _vpeng() + `<div class="card" style="margin-top:20px"><div class="card-h"><h3>Pengaturan CBT</h3></div>
  <label style="display:flex;gap:10px;align-items:center;min-height:44px"><input type="checkbox" id="pg_cbtBel" ${P.cbt_bel !== 'N' ? 'checked' : ''}> Bunyi bel sekali (±1,5 detik) saat murid melanggar untuk kedua kalinya</label>
  <label style="display:flex;gap:10px;align-items:center;min-height:44px"><input type="checkbox" id="pg_cbtDet" ${P.cbt_deteksi !== 'N' ? 'checked' : ''}> Deteksi murid keluar dari halaman ujian (peringatan &amp; kunci layar)</label>
  <button class="btn" data-act="cbtPgSave" style="margin-top:10px">${ic('check')}Simpan pengaturan CBT</button></div>`; };
ACT.cbtPgSave = async el => { el.disabled = true; const r = await rpc('pengaturan.simpan', { cbt_bel: $('#pg_cbtBel').checked ? 'Y' : 'N', cbt_deteksi: $('#pg_cbtDet').checked ? 'Y' : 'N' }); el.disabled = false; if (!r.ok) return toast(r.message, 'bad'); D.pengaturan = r.data.pengaturan; toast('Pengaturan CBT disimpan', 'ok'); };

/* ---------- Pengaturan laporan pengawas (Admin) ---------- */
const _vpeng2 = VIEWS.pengaturan;
VIEWS.pengaturan = () => { const P = (D && D.pengaturan) || {}; return _vpeng2() + `<div class="card" style="margin-top:20px"><div class="card-h"><h3>Laporan Kehadiran Pengawas</h3></div>
  <label style="display:flex;gap:10px;align-items:center;min-height:44px"><input type="checkbox" id="pg_lpKunci" ${P.lapor_kunci !== 'N' ? 'checked' : ''}> Laporan hanya dapat dibuka dan dikirim <b>mulai jam sesi dimulai</b> (mencegah salah isi sebelum waktunya)</label>
  <p class="help">Berlaku untuk pengawas. Admin dan Waka tetap dapat mengisi atau mengoreksi kapan saja.</p>
  <button class="btn" data-act="lpKunciSave" style="margin-top:10px">${ic('check')}Simpan</button></div>`; };
ACT.lpKunciSave = async el => { el.disabled = true; const r = await rpc('pengaturan.simpan', { lapor_kunci: $('#pg_lpKunci').checked ? 'Y' : 'N' }); el.disabled = false; if (!r.ok) return toast(r.message, 'bad'); D.pengaturan = r.data.pengaturan; toast('Pengaturan laporan disimpan', 'ok'); };

/* ============================================================
   MURID — masuk dengan nomor tes, beranda ujian, ruang ujian
   ============================================================ */
function loginHtml(msg) {
  const m = S.ui.lgMurid ? 'm' : 'g';
  return `<form id="loginForm" autocomplete="off" novalidate><input type="hidden" id="lgMode" value="${m}">
  <div class="toolbar" role="tablist" style="margin-bottom:6px"><button type="button" class="btn sm ${m === 'g' ? '' : 'ghost'}" role="tab" aria-selected="${m === 'g'}" data-act="lgTab" data-m="g">Guru / Staf</button><button type="button" class="btn sm ${m === 'm' ? '' : 'ghost'}" role="tab" aria-selected="${m === 'm'}" data-act="lgTab" data-m="m">Murid</button></div>
  ${m === 'm' ? `<p class="help">Murid: masukkan <b>nomor tes 6 digit</b> pada kartu peserta Anda. Tidak perlu PIN.</p>
  <label class="field"><span>Nomor Tes</span><input class="inp" id="lgUser" inputmode="numeric" pattern="[0-9]*" maxlength="6" autocomplete="off" required></label>`
      : `<p class="help">Masuk dengan username dan PIN Anda. Belum pernah masuk? PIN awal sama dengan username (akan diminta diganti).</p>
  <label class="field"><span>Username</span><input class="inp" id="lgUser" autocomplete="username" autocapitalize="none" required></label>
  <label class="field"><span>PIN</span><input class="inp" id="lgPin" type="password" autocomplete="current-password" required></label>`}
  <div id="lgErr" class="err" role="alert">${esc(msg || '')}</div>
  <button class="btn block" id="lgBtn" type="submit" style="margin-top:16px">Masuk</button></form>`;
}
ACT.lgTab = el => { S.ui.lgMurid = el.dataset.m === 'm'; modal({ title: 'Masuk', body: loginHtml() }); };
ACT.masuk = () => { S.ui.lgMurid = false; bukaLogin(); };
ACT.masukMurid = () => { S.ui.lgMurid = true; bukaLogin(); };

let R = null;            // keadaan ruang ujian
function cbtStop() {
  if (R) { clearInterval(R.tm); clearInterval(R.sv); }
  R = null; if (S.cbtPoll) { clearInterval(S.cbtPoll); S.cbtPoll = 0; }
  const rn = $('#cbtRun'); if (rn) { rn.classList.add('hidden'); rn.innerHTML = ''; }
  document.body.classList.remove('murid-mode', 'cbt-on'); S.mb = null; S.cbt = S.cbtN = S.cbtSoal = null;
}
function muridStart() {
  S.view = 'murid'; D = null; $('#splash').classList.add('hidden'); $('#v-login').classList.add('hidden'); $('#app').classList.add('hidden'); $('#v-murid').classList.remove('hidden');
  document.body.classList.add('murid-mode'); $('#v-murid').innerHTML = `<div class="m-wrap"><div class="skel" style="height:120px"></div></div>`; muridMuat();
}
async function muridMuat() {
  const r = await rpc('cbt.beranda', {});
  if (!r.ok) { if (r.auth) return; if (!S.mb) $('#v-murid').innerHTML = `<div class="m-wrap"><div class="card"><div class="note bad">${ic('alert')}<span>${esc(r.message || 'Gagal memuat.')}</span></div><p style="margin-top:12px;display:flex;gap:8px"><button class="btn" data-act="mdMuat">Coba lagi</button><button class="btn ghost" data-act="logout">Keluar</button></p></div></div>`; else toast(r.message, 'bad'); return; }
  S.mb = r.data; S.me = Object.assign({}, S.me, { nama: r.data.me.nama }); muridRender();
}
ACT.mdMuat = () => muridMuat();
function muridRender() {
  const d = S.mb, logo = d.logoData ? `<img src="${d.logoData}" alt="Logo">` : 'S';
  const kartu = p => {
    const s = p.sesi, ada = s && (s.status === 'berjalan' || s.status === 'terkunci'), sel = s && s.status === 'selesai';
    let aksi = '', info = '';
    if (ada) aksi = `<button class="btn" data-act="mdMulai" data-id="${p.id_paket}">Lanjutkan ujian</button>`;
    else if (sel) { aksi = `<button class="btn ghost" data-act="mdMulai" data-id="${p.id_paket}">Lihat hasil</button>${p.sekali === 'N' && p.buka ? ` <button class="btn" data-act="mdMulai" data-id="${p.id_paket}" data-ulang="1">Kerjakan lagi</button>` : ''}`; info = s.nilai ? `<div class="m-skor">${fmtSkor(s.nilai.skor)}<small>Benar ${s.nilai.benar}/${s.nilai.total}</small></div>` : '<div class="help">Selesai. Nilai diumumkan oleh guru.</div>'; }
    else if (p.buka) aksi = `<button class="btn" data-act="mdMulai" data-id="${p.id_paket}">Mulai ujian</button>`;
    else aksi = `<button class="btn ghost" disabled>${p.status === 'tutup' ? 'Ujian ditutup' : p.mulai ? 'Dibuka ' + esc(p.mulai.replace('T', ' ')) : 'Belum dibuka'}</button>`;
    return `<article class="card m-paket"><div class="card-h" style="margin-bottom:8px"><h3>${esc(p.judul)}</h3>${ada ? cbPill(s.status) : sel ? cbPill('selesai') : ''}</div><div class="help">${esc(p.mapel)} · ${esc(p.guru || '')}</div><div class="toolbar" style="margin:10px 0">${pill('mute', p.jml_soal + ' soal')}${pill('mute', p.durasi + ' menit')}</div>${info}<div style="margin-top:12px">${aksi}</div></article>`;
  };
  $('#v-murid').innerHTML = `<header class="m-top"><div class="logo" id="mLogo">${logo}</div><div style="flex:1;min-width:0"><b>${esc(d.me.nama)}</b><small>${esc(d.me.kode_kelas)} · No. tes ${esc(d.me.no_kartu)}</small></div><button class="ibtn" data-act="tema" aria-label="Ganti tema">${ic('sun')}</button><button class="btn ghost sm" data-act="logout">${ic('out')}Keluar</button></header>
  <div class="m-wrap"><div class="card-h" style="margin-top:8px"><h3>Ujian Saya</h3><button class="btn ghost sm" data-act="mdMuat">Segarkan</button></div>${d.paket.length ? `<div class="grid g2">${d.paket.map(kartu).join('')}</div>` : `<div class="card">${kosong('list', 'Belum ada ujian untuk Anda saat ini.')}</div>`}<p class="help" style="margin-top:14px">Selama ujian berlangsung, jangan membuka aplikasi atau tab lain. Keluar dari halaman ujian akan diperingatkan, lalu layar dikunci.</p></div>`;
}
ACT.mdMulai = el => {
  cbtAudio(); const id = el.dataset.id, ulang = !!el.dataset.ulang, p = S.mb.paket.find(x => x.id_paket === id), lanjut = p && p.sesi && p.sesi.status !== 'selesai';
  if (lanjut || (p && p.sesi && p.sesi.status === 'selesai' && !ulang)) return cbtBuka(id, false);
  confirmBox('Mulai ujian?', `<b>${esc(p.judul)}</b> — ${p.jml_soal} soal, ${p.durasi} menit. Waktu berjalan sejak Anda menekan <b>Mulai</b> dan tidak berhenti walau layar ditutup.<br><br>Aturan: <b>peringatan</b> bila keluar dari halaman ujian; <b>keluar kedua kali</b> membuat layar terkunci hingga guru membukanya, atau Anda menekan <b>Selesai Tes</b> dengan nilai seadanya.`, 'Mulai sekarang', () => { cbtAudio(); cbtBuka(id, ulang); });
};
async function cbtBuka(id, ulang) {
  const r = await rpc('cbt.mulai', { id_paket: id, ulang: ulang ? 1 : 0 }); if (!r.ok) { if (!r.auth) toast(r.message, 'bad'); return muridMuat(); }
  const d = r.data;
  if (d.sesi.status === 'selesai') return cbtHasilLayar(d.sesi, d.paket);
  cbtInit(d);
}
function cbtAudio() { try { if (!S.ac) { const C = window.AudioContext || window.webkitAudioContext; if (C) S.ac = new C(); } if (S.ac && S.ac.state === 'suspended') S.ac.resume(); } catch (e) { } }
/** Bel ±1,5 detik: dua nada dengan peluruhan; dibunyikan tepat saat pelanggaran ke-2. */
function cbtBel() {
  if (!R || !R.cfg.bel) return; S.belN = (S.belN || 0) + 1;
  try { cbtAudio(); const ac = S.ac; if (!ac) return; const t = ac.currentTime; [880, 1318].forEach((f, i) => { const o = ac.createOscillator(), g = ac.createGain(); o.type = 'sine'; o.frequency.value = f; g.gain.setValueAtTime(0.0001, t); g.gain.exponentialRampToValueAtTime(0.4 / (i + 1), t + 0.02); g.gain.exponentialRampToValueAtTime(0.0001, t + 1.5); o.connect(g); g.connect(ac.destination); o.start(t); o.stop(t + 1.5); }); } catch (e) { }
}
function cbtInit(d) {
  let jw = Object.assign({}, d.sesi.jawaban || {}); const lok = store.get('cbt_jw_' + d.sesi.id_sesi); if (lok) jw = Object.assign(jw, lok);
  R = { id: d.sesi.id_sesi, judul: d.paket.judul, mapel: d.paket.mapel, soal: d.soal, jw, idx: 0, pel: d.sesi.pelanggaran || 0, status: d.sesi.status, batas: d.sesi.batas_ms, off: d.sesi.serverTime - Date.now(), cfg: d.cfg, dirty: true, away: false, t0: Date.now(), akhir: false, pend: null, tick: 0 };
  const rn = $('#cbtRun'); rn.classList.remove('hidden'); document.body.classList.add('cbt-on');
  rn.innerHTML = `<div class="rn-top"><div style="min-width:0"><b class="rn-judul">${esc(R.judul)}</b><small>${esc(R.mapel)}</small></div><div class="rn-zoom" role="group" aria-label="Ukuran huruf"><button type="button" class="btn ghost" data-act="cbtZoom" data-d="-1" aria-label="Perkecil huruf">A−</button><button type="button" class="btn ghost" data-act="cbtZoom" data-d="1" aria-label="Perbesar huruf">A+</button></div><div class="rn-tm" id="rnTm" role="timer" aria-live="off">--:--</div></div>
  <div class="rn-body"><section class="rn-q card" id="rnQ" aria-live="polite"></section><aside class="rn-nav card"><div class="rn-nv-h">Navigasi soal</div><div class="rn-nv" id="rnNv"></div><button class="btn block" data-act="cbtKirim" style="margin-top:14px">Selesai Tes</button><div class="help" id="rnInfo" style="margin-top:8px"></div></aside></div>
  <div class="rn-foot"><button class="btn ghost" data-act="cbtPrev" id="rnPrev">‹ Sebelumnya</button><span class="help" id="rnPos"></span><button class="btn" data-act="cbtNext" id="rnNext">Berikutnya ›</button></div><div id="cbtPop"></div>`;
  cbtTerapZoom(); cbtTampil(); cbtTik(); R.tm = setInterval(cbtTik, 1000); R.sv = setInterval(cbtBerkala, 5000);
  try { const el = document.documentElement; if (el.requestFullscreen && !document.fullscreenElement) el.requestFullscreen().catch(() => { }); } catch (e) { }
  if (R.status === 'terkunci') cbtKunciLayar();
}
const cbtZ = () => Number(store.get('cbt_zoom')) || 1;
function cbtTerapZoom() { document.documentElement.style.setProperty('--cbt-z', cbtZ()); }
ACT.cbtZoom = el => { const z = Math.min(1.8, Math.max(0.8, Math.round((cbtZ() + Number(el.dataset.d) * 0.15) * 100) / 100)); store.set('cbt_zoom', z); cbtTerapZoom(); };
const cbtJawab = q => String(R.jw[q.id] || '').split(',').filter(Boolean);
function cbtTampil() {
  const q = R.soal[R.idx], sel = new Set(cbtJawab(q)), n = R.soal.length, img = gambarUrl(q.gambar);
  const hint = q.bentuk === 'PGK' ? 'Pilih semua jawaban yang benar (boleh lebih dari satu).' : q.bentuk === 'BS' ? 'Tentukan apakah pernyataan di atas Benar atau Salah.' : 'Pilih satu jawaban yang paling tepat.';
  $('#rnQ').innerHTML = `<div class="toolbar" style="margin-bottom:8px"><span class="pill">Soal ${q.no} dari ${n}</span><span class="pill mute">${CB_BENTUK[q.bentuk]}</span></div><div class="q-teks">${teksHtml(q.teks)}</div>${img ? `<img class="q-img" src="${esc(img)}" alt="Gambar soal ${q.no}" referrerpolicy="no-referrer">` : ''}<div class="help" style="margin:10px 0">${hint}</div>
  <div class="q-opsi" role="${q.bentuk === 'PGK' ? 'group' : 'radiogroup'}">${q.opsi.map((o, i) => `<button type="button" class="opt ${sel.has(o.k) ? 'on' : ''}" role="${q.bentuk === 'PGK' ? 'checkbox' : 'radio'}" aria-checked="${sel.has(o.k)}" data-act="cbtPil" data-k="${o.k}"><span class="ob">${q.bentuk === 'BS' ? (o.k === 'B' ? '✓' : '✗') : String.fromCharCode(65 + i)}</span><span class="ot">${esc(o.t)}</span></button>`).join('')}</div>`;
  $('#rnNv').innerHTML = R.soal.map((x, i) => `<button type="button" class="nv ${R.jw[x.id] ? 'ans' : ''} ${i === R.idx ? 'cur' : ''}" data-act="cbtGo" data-i="${i}" aria-label="Soal ${x.no}${R.jw[x.id] ? ' (terjawab)' : ''}">${x.no}</button>`).join('');
  const jml = R.soal.filter(x => R.jw[x.id]).length; $('#rnPos').textContent = jml + ' dari ' + n + ' terjawab'; $('#rnPrev').disabled = R.idx === 0; $('#rnNext').disabled = R.idx === n - 1;
}
ACT.cbtPil = el => {
  if (!R || R.status !== 'berjalan') return; const q = R.soal[R.idx], k = el.dataset.k, cur = cbtJawab(q);
  if (q.bentuk === 'PGK') { const s = new Set(cur); s.has(k) ? s.delete(k) : s.add(k); R.jw[q.id] = [...s].sort().join(','); }
  else R.jw[q.id] = cur[0] === k ? '' : k;
  if (!R.jw[q.id]) delete R.jw[q.id]; R.dirty = true; store.set('cbt_jw_' + R.id, R.jw); cbtTampil();
};
ACT.cbtGo = el => { if (R && R.status === 'berjalan') { R.idx = Number(el.dataset.i); cbtTampil(); window.scrollTo(0, 0); } };
ACT.cbtPrev = () => { if (R && R.idx > 0 && R.status === 'berjalan') { R.idx--; cbtTampil(); window.scrollTo(0, 0); } };
ACT.cbtNext = () => { if (R && R.idx < R.soal.length - 1 && R.status === 'berjalan') { R.idx++; cbtTampil(); window.scrollTo(0, 0); } };
const wm = s => { s = Math.max(0, Math.floor(s)); return pad(Math.floor(s / 3600)) + ':' + pad(Math.floor(s % 3600 / 60)) + ':' + pad(s % 60); };
function cbtTik() {
  if (!R || R.akhir) return; const sisa = (R.batas - (Date.now() + R.off)) / 1000, t = $('#rnTm');
  if (t) { t.textContent = wm(sisa); t.classList.toggle('warn', sisa < 300); }
  if (sisa <= 0 && !R.otomatis) { R.otomatis = true; cbtKirimAkhir('waktu habis'); }
}
/** Simpan berkala (±20 dtk). Saat terkunci, cek tiap 5 dtk agar layar terbuka otomatis begitu guru mereset. */
async function cbtBerkala() {
  if (!R || R.akhir || R.sedangSimpan) return; R.tick++;
  const tunggu = R.status === 'terkunci' ? 1 : 4; if (R.tick % tunggu !== 0) return;
  R.sedangSimpan = true; const p = { id_sesi: R.id }; if (R.status === 'berjalan' && R.dirty) p.jawaban = R.jw; const salin = R.dirty;
  const r = await rpc('cbt.simpan', p); if (!R) return; R.sedangSimpan = false;
  if (r.ok) { if (p.jawaban && salin) R.dirty = false; cbtTerapkan(r.data); const i = $('#rnInfo'); if (i) i.textContent = 'Tersimpan ' + new Date().toLocaleTimeString('id-ID', { hour: '2-digit', minute: '2-digit', second: '2-digit' }); }
  else { const i = $('#rnInfo'); if (i && r.net) i.textContent = 'Koneksi bermasalah — jawaban tersimpan di perangkat, mencoba lagi…'; }
}
function cbtTerapkan(d) {
  if (!R || R.akhir) return; R.off = d.serverTime - Date.now(); R.batas = d.batas_ms;
  if (d.status === 'selesai') return cbtHasilLayar(d, { judul: R.judul });
  if (d.status === 'terkunci' && R.status !== 'terkunci') { R.status = 'terkunci'; R.pel = Math.max(R.pel, d.pelanggaran); cbtKunciLayar(); }
  else if (d.status === 'berjalan' && R.status === 'terkunci' && !R.pend) { R.status = 'berjalan'; R.pel = d.pelanggaran; R.away = false; const p = $('#cbtPop'); if (p) p.innerHTML = ''; toast('Layar dibuka kembali oleh guru. Silakan lanjutkan.', 'ok'); }
  else if (!R.pend) R.pel = Math.max(R.pel, d.pelanggaran);
}
function cbtPop(h) { const p = $('#cbtPop'); if (p) p.innerHTML = h ? `<div class="cbt-pop"><div class="cbt-box" role="alertdialog" aria-modal="true">${h}</div></div>` : ''; }
function cbtKunciLayar() {
  cbtPop(`<div class="cbt-ic">🔒</div><h2>Layar Dikunci</h2><p>Anda keluar dari halaman ujian untuk kedua kalinya, sehingga layar dikunci.</p><p><b>Mintalah izin kepada guru/pengawas</b> untuk membuka kembali, atau klik <b>Selesai Tes</b> — nilai dihitung dari jawaban yang sudah terisi.</p><button class="btn danger block" data-act="cbtSelesaiKunci">Selesai Tes</button><p class="help" style="margin-top:10px">Layar akan terbuka otomatis bila guru membukanya.</p>`);
}
ACT.cbtSelesaiKunci = () => cbtPop(`<h2>Selesai Tes?</h2><p>Ujian diakhiri sekarang dan nilai dihitung dari jawaban yang sudah terisi. Tindakan ini tidak dapat dibatalkan.</p><div class="toolbar" style="justify-content:center"><button class="btn ghost" data-act="cbtKunciLagi">Kembali</button><button class="btn danger" data-act="cbtKirimYa">Ya, selesai tes</button></div>`);
ACT.cbtKunciLagi = () => cbtKunciLayar();
ACT.cbtKirim = () => {
  if (!R || R.status !== 'berjalan') return; const kosongN = R.soal.filter(x => !R.jw[x.id]).length;
  cbtPop(`<h2>Selesai Tes?</h2><p>${kosongN ? `Masih ada <b>${kosongN} soal belum dijawab</b> (dihitung salah).` : 'Semua soal sudah dijawab.'} Setelah dikirim, jawaban tidak dapat diubah.</p><div class="toolbar" style="justify-content:center"><button class="btn ghost" data-act="cbtBatal">Periksa lagi</button><button class="btn" data-act="cbtKirimYa">Ya, kirim jawaban</button></div>`);
};
ACT.cbtBatal = () => cbtPop('');
ACT.cbtLanjut = () => { cbtPop(''); };
ACT.cbtKirimYa = () => cbtKirimAkhir('');
async function cbtKirimAkhir(alasan) {
  if (!R || R.akhir) return; R.akhir = true; clearInterval(R.tm); clearInterval(R.sv); cbtPop(`<div class="spin" style="margin:0 auto 12px"></div><p>Mengirim jawaban…</p>`);
  for (let k = 0; k < 40; k++) {
    const r = await rpc('cbt.selesai', { id_sesi: R.id, jawaban: R.status === 'terkunci' ? undefined : R.jw }); if (r.auth) return;
    if (r.ok) { const rr = R; R.akhir = false; cbtHasilLayar(r.data, { judul: rr.judul }); return; }
    if (!r.net) { R.akhir = false; cbtPop(`<h2>Gagal mengirim</h2><p>${esc(r.message)}</p><button class="btn block" data-act="cbtKirimYa">Coba lagi</button>`); return; }
    cbtPop(`<div class="spin" style="margin:0 auto 12px"></div><p>Koneksi bermasalah. Mencoba lagi… (${k + 1})</p><p class="help">Jawaban Anda aman di perangkat ini. Jangan tutup halaman.</p>`); await sleepMs(3000);
  }
  R.akhir = false; cbtPop(`<h2>Belum terkirim</h2><p>Periksa koneksi internet Anda lalu coba lagi.</p><button class="btn block" data-act="cbtKirimYa">Kirim ulang</button>`);
}
function cbtHasilLayar(d, pk) {
  const id = (R && R.id) || d.id_sesi; if (R) { clearInterval(R.tm); clearInterval(R.sv); R.akhir = true; } if (id) store.del('cbt_jw_' + id);
  const rn = $('#cbtRun'); rn.classList.remove('hidden'); document.body.classList.add('cbt-on');
  try { if (document.fullscreenElement) document.exitFullscreen(); } catch (e) { }
  rn.innerHTML = `<div class="rn-hasil"><div class="card" style="max-width:460px;margin:8vh auto;text-align:center"><div class="cbt-ic">${d.nilai ? '🎉' : '✅'}</div><h2>${esc(pk && pk.judul || 'Ujian')}</h2><p class="help">Ujian selesai${d.alasan ? ' (' + esc(d.alasan) + ')' : ''}. Jawaban Anda sudah tersimpan.</p>${d.nilai ? `<div class="m-skor" style="font-size:56px">${fmtSkor(d.nilai.skor)}<small>Benar ${d.nilai.benar} dari ${d.nilai.total} soal</small></div>` : '<p><b>Nilai akan diumumkan oleh guru.</b></p>'}<button class="btn block" data-act="cbtTutup" style="margin-top:16px">Kembali ke beranda</button></div></div>`;
  R = null;
}
ACT.cbtTutup = () => { const rn = $('#cbtRun'); rn.classList.add('hidden'); rn.innerHTML = ''; document.body.classList.remove('cbt-on'); muridMuat(); };

/* ---------- Deteksi keluar halaman ---------- */
function cbtAktif() { return R && !R.akhir && R.status === 'berjalan' && R.cfg.deteksi && Date.now() - R.t0 > 1500; }
function cbtKeluarHalaman(why) {
  if (!cbtAktif() || R.away) return; R.away = true; R.pel += 1; R.pend = { ev: uidc('ev'), ket: why };
  if (R.pel >= 2) { R.status = 'terkunci'; cbtBel(); cbtKunciLayar(); }
  cbtKirimLanggar();
}
async function cbtKirimLanggar() {
  const e = R && R.pend; if (!e || R.kirimL) return; R.kirimL = true;
  for (let k = 0; k < 8 && R && R.pend === e; k++) {
    const r = await rpc('cbt.langgar', { id_sesi: R.id, ev: e.ev, ket: e.ket, jawaban: R.jw }); if (!R) return; if (r.auth) return;
    if (r.ok) { R.pend = null; R.pel = Math.max(R.pel, r.data.pelanggaran); if (r.data.status === 'selesai') { cbtTerapkan(r.data); return; } if (r.data.status === 'terkunci' && R.status !== 'terkunci') { R.status = 'terkunci'; cbtBel(); cbtKunciLayar(); } break; }
    await sleepMs(2000);
  }
  if (R) R.kirimL = false;
}
function cbtKembali() {
  if (!R || R.akhir) return; cbtAudio(); if (!R.away) return; R.away = false;
  if (R.status === 'terkunci') return cbtKunciLayar();
  if (R.pel >= 1) cbtPop(`<div class="cbt-ic">⚠️</div><h2>Peringatan</h2><p>Anda terdeteksi <b>meninggalkan halaman ujian</b>.</p><p><b>Jika mencoba keluar sekali lagi, layar akan terkunci</b> dan harus direset oleh guru/admin.</p><button class="btn block" data-act="cbtLanjut">Saya mengerti, lanjutkan</button>`);
}
document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'hidden') cbtKeluarHalaman('tab disembunyikan'); else cbtKembali(); });
window.addEventListener('blur', () => cbtKeluarHalaman('jendela tidak aktif'));
window.addEventListener('focus', () => { if (document.visibilityState === 'visible') cbtKembali(); });
window.addEventListener('beforeunload', e => { if (R && !R.akhir) { e.preventDefault(); e.returnValue = ''; } });
['contextmenu', 'copy', 'cut', 'paste'].forEach(ev => document.addEventListener(ev, e => { if (R && !R.akhir) e.preventDefault(); }));

start();

/* =====================================================================
   KOREKSI LJK — pemindai foto lembar jawab (JS murni, tanpa pustaka berat)
   Alur: foto → abu-abu → normalisasi latar → kotak penanda hitam → cocokkan dengan
   templat (RANSAC kemiripan) → homografi → ukur kegelapan tiap bulatan → tafsir jawaban.
   ===================================================================== */
const LJK_TPL = {"w":19,"sq":[[793.5,1155.5],[568.5,1155.5],[344.0,1155.5],[91.5,1155.5],[793.5,1015.5],[568.5,1015.5],[344.0,1015.5],[91.5,1015.5],[793.5,874.5],[568.5,874.5],[344.0,874.5],[91.5,874.5],[793.5,734.5],[568.5,734.5],[344.0,734.5],[91.5,734.5],[793.5,594.0],[568.5,594.0],[344.0,594.0],[91.5,594.0],[793.5,453.5],[568.5,453.5],[344.0,453.5],[91.5,453.5]],"tes":[[[161.5,566.0],[161.5,594.0],[161.5,622.0],[161.5,650.0],[161.5,678.5],[161.5,706.5],[161.5,734.5],[161.5,762.5],[161.5,790.5],[161.5,818.5]],[[189.5,566.0],[189.5,594.0],[189.5,622.0],[189.5,650.5],[189.5,678.5],[189.5,706.5],[189.5,734.5],[189.5,762.5],[189.5,790.5],[189.5,818.5]],[[217.5,566.0],[217.5,594.0],[217.5,622.0],[217.5,650.5],[217.5,678.5],[217.5,706.5],[217.5,734.5],[217.5,762.5],[217.5,790.5],[217.5,818.5]],[[246.0,566.0],[245.5,594.0],[246.0,622.0],[246.0,650.5],[246.0,678.5],[245.5,706.5],[246.0,734.5],[246.0,762.5],[246.0,790.5],[245.5,818.5]],[[274.0,566.0],[274.0,594.0],[274.0,622.0],[274.0,650.0],[274.0,678.5],[274.0,706.5],[274.0,734.5],[274.0,762.5],[274.0,790.5],[274.0,818.5]],[[302.0,566.0],[302.0,594.0],[302.0,622.0],[302.0,650.5],[302.0,678.5],[302.0,706.5],[302.0,734.5],[302.0,762.5],[302.0,790.5],[302.0,818.5]]],"pg":[[[161.5,1015.5],[189.5,1015.5],[217.5,1015.5],[246.0,1015.5],[274.0,1015.5]],[[161.5,1043.5],[189.5,1043.5],[217.5,1043.5],[245.5,1043.5],[274.0,1043.5]],[[161.5,1071.5],[189.5,1071.5],[217.5,1071.5],[246.0,1071.5],[274.0,1071.5]],[[161.5,1099.5],[189.5,1099.5],[217.5,1099.5],[246.0,1099.5],[274.0,1099.5]],[[161.5,1127.5],[189.5,1127.5],[217.5,1127.5],[246.0,1127.5],[274.0,1127.5]],[[414.0,510.0],[442.5,510.0],[470.5,510.0],[498.5,510.0],[526.5,510.0]],[[414.0,538.0],[442.5,538.0],[470.5,538.0],[498.5,538.0],[526.5,538.0]],[[414.5,566.0],[442.5,566.0],[470.5,566.0],[498.5,566.0],[526.5,566.0]],[[414.0,594.0],[442.5,594.0],[470.5,594.0],[498.5,594.0],[526.5,594.0]],[[414.0,622.0],[442.5,622.0],[470.5,622.0],[498.5,622.0],[526.5,622.0]],[[414.5,678.5],[442.5,678.5],[470.5,678.5],[498.5,678.5],[526.5,678.5]],[[414.0,706.5],[442.5,706.5],[470.5,706.5],[498.5,706.5],[526.5,706.5]],[[414.0,734.5],[442.5,734.5],[470.5,734.5],[498.5,734.5],[526.5,734.5]],[[414.0,762.5],[442.5,762.5],[470.5,762.5],[498.5,762.5],[526.5,762.5]],[[414.0,790.5],[442.5,790.5],[470.5,790.5],[498.5,790.5],[526.5,790.5]],[[414.0,846.5],[442.5,846.5],[470.5,846.5],[498.5,846.5],[526.5,846.5]],[[414.0,875.0],[442.5,875.0],[470.5,875.0],[498.5,875.0],[526.5,875.0]],[[414.5,903.0],[442.5,903.0],[470.5,903.0],[498.5,903.0],[526.5,903.0]],[[414.0,931.0],[442.5,931.0],[470.5,931.0],[498.5,931.0],[526.5,931.0]],[[414.0,959.0],[442.5,959.0],[470.5,959.0],[498.5,959.0],[526.5,959.0]],[[414.5,1015.5],[442.5,1015.5],[470.5,1015.5],[498.5,1015.5],[526.5,1015.5]],[[414.0,1043.5],[442.5,1043.5],[470.5,1043.5],[498.5,1043.5],[526.5,1043.5]],[[414.0,1071.5],[442.5,1071.5],[470.5,1071.5],[498.5,1071.5],[526.5,1071.5]],[[414.0,1099.5],[442.5,1099.5],[470.5,1099.5],[498.5,1099.5],[526.5,1099.5]],[[414.0,1127.5],[442.5,1127.5],[470.5,1127.5],[498.5,1127.5],[526.5,1127.5]],[[638.5,510.0],[667.0,510.0],[695.0,510.0],[723.0,510.0],[751.0,510.0]],[[639.0,538.0],[667.0,538.0],[695.0,538.0],[723.0,538.0],[751.0,538.0]],[[638.5,566.0],[667.0,566.0],[695.0,566.0],[723.0,566.0],[751.0,566.0]],[[638.5,594.0],[667.0,594.0],[695.0,594.0],[723.0,594.0],[751.0,594.0]],[[638.5,622.0],[667.0,622.0],[695.0,622.0],[723.0,622.0],[751.0,622.0]]],"pgk":[[[639.0,762.5],[667.0,762.5],[695.0,762.5],[723.0,762.5],[751.0,762.5]],[[639.0,790.5],[667.0,790.5],[695.0,790.5],[723.0,790.5],[751.0,790.5]],[[638.5,818.5],[667.0,818.5],[695.0,818.5],[723.0,818.5],[751.0,818.5]],[[638.5,846.5],[667.0,846.5],[695.0,846.5],[723.0,846.5],[751.0,846.5]],[[639.0,875.0],[667.0,875.0],[695.0,875.0],[723.0,875.0],[751.0,875.0]]],"st":[[[667.0,1015.5],[723.0,1015.5]],[[667.0,1043.5],[723.0,1043.5]],[[667.0,1071.5],[723.0,1071.5]],[[667.0,1099.5],[723.0,1099.5]],[[667.0,1127.5],[723.0,1127.5]]]};
/** Templat LJK Eksak (35 soal: PG 1–25, PG komplek 26–30, S/TS 31–35) — dari PDF LJK_EKSAK, 150 dpi. */
const LJK_TPL_E = {"w":19,"sq":[[88.0,453.0],[343.0,453.0],[570.0,453.0],[797.0,453.0],[88.0,595.0],[343.0,595.0],[570.0,595.0],[797.0,595.0],[88.0,737.0],[343.0,737.0],[570.0,737.0],[797.0,737.0],[88.0,879.0],[343.0,879.0],[570.0,879.0],[797.0,879.0],[88.0,1021.0],[343.0,1021.0],[570.0,1021.0],[797.0,1021.0],[88.0,1162.5],[343.0,1162.5],[570.0,1162.5],[797.0,1162.5]],"tes":[[[159.0,567.0],[159.0,595.0],[159.0,623.5],[159.0,652.0],[159.0,680.0],[159.0,709.0],[159.0,737.0],[159.0,765.5],[159.0,794.0],[159.0,822.0]],[[187.5,567.0],[187.5,595.0],[187.5,623.5],[187.5,652.0],[187.5,680.0],[187.5,709.0],[187.5,737.0],[187.5,765.5],[187.5,794.0],[187.5,822.0]],[[216.0,567.0],[216.0,595.0],[216.0,623.5],[216.0,652.0],[216.0,680.0],[216.0,709.0],[216.0,737.0],[216.0,765.5],[216.0,794.0],[216.0,822.0]],[[244.0,567.0],[244.0,595.0],[244.0,623.5],[244.0,652.0],[244.0,680.0],[244.0,709.0],[244.0,737.0],[244.0,765.5],[244.0,794.0],[244.0,822.0]],[[272.5,567.0],[272.5,595.0],[272.5,623.5],[272.5,652.0],[272.5,680.0],[272.5,709.0],[272.5,737.0],[272.5,765.5],[272.5,794.0],[272.5,822.0]],[[301.0,567.0],[301.0,595.0],[301.0,623.5],[301.0,652.0],[301.0,680.0],[301.0,709.0],[301.0,737.0],[301.0,765.5],[301.0,794.0],[301.0,822.0]]],"pg":[[[159.0,992.0],[187.5,992.0],[216.0,992.0],[244.0,992.0],[272.5,992.0]],[[159.0,1021.0],[187.5,1021.0],[216.0,1021.0],[244.0,1021.0],[272.5,1021.0]],[[159.0,1049.0],[187.5,1049.0],[216.0,1049.0],[244.0,1049.0],[272.5,1049.0]],[[159.0,1077.5],[187.5,1077.5],[216.0,1077.5],[244.0,1077.5],[272.5,1077.5]],[[159.0,1106.0],[187.5,1106.0],[216.0,1106.0],[244.0,1106.0],[272.5,1106.0]],[[414.0,510.4],[442.5,510.4],[471.0,510.4],[499.0,510.4],[527.5,510.4]],[[414.0,538.3],[442.5,538.3],[471.0,538.3],[499.0,538.3],[527.5,538.3]],[[414.0,567.0],[442.5,567.0],[471.0,567.0],[499.0,567.0],[527.5,567.0]],[[414.0,595.0],[442.5,595.0],[471.0,595.0],[499.0,595.0],[527.5,595.0]],[[414.0,623.5],[442.5,623.5],[471.0,623.5],[499.0,623.5],[527.5,623.5]],[[414.0,737.0],[442.5,737.0],[471.0,737.0],[499.0,737.0],[527.5,737.0]],[[414.0,765.5],[442.5,765.5],[471.0,765.5],[499.0,765.5],[527.5,765.5]],[[414.0,794.0],[442.5,794.0],[471.0,794.0],[499.0,794.0],[527.5,794.0]],[[414.0,822.0],[442.5,822.0],[471.0,822.0],[499.0,822.0],[527.5,822.0]],[[414.0,850.5],[442.5,850.5],[471.0,850.5],[499.0,850.5],[527.5,850.5]],[[414.0,964.0],[442.5,964.0],[471.0,964.0],[499.0,964.0],[527.5,964.0]],[[414.0,992.0],[442.5,992.0],[471.0,992.0],[499.0,992.0],[527.5,992.0]],[[414.0,1021.0],[442.5,1021.0],[471.0,1021.0],[499.0,1021.0],[527.5,1021.0]],[[414.0,1049.0],[442.5,1049.0],[471.0,1049.0],[499.0,1049.0],[527.5,1049.0]],[[414.0,1077.5],[442.5,1077.5],[471.0,1077.5],[499.0,1077.5],[527.5,1077.5]],[[641.0,510.4],[669.0,510.4],[697.4,510.4],[726.0,510.4],[754.0,510.4]],[[641.0,538.4],[669.0,538.4],[697.4,538.4],[726.0,538.4],[754.0,538.4]],[[641.0,567.0],[669.0,567.0],[697.4,567.0],[726.0,567.0],[754.0,567.0]],[[641.0,595.0],[669.0,595.0],[697.4,595.0],[726.0,595.0],[754.0,595.0]],[[641.0,623.5],[669.0,623.5],[697.4,623.5],[726.0,623.5],[754.0,623.5]]],"pgk":[[[641.0,765.5],[669.0,765.5],[697.4,765.5],[726.0,765.5],[754.0,765.5]],[[641.0,794.0],[669.0,794.0],[697.4,794.0],[726.0,794.0],[754.0,794.0]],[[641.0,822.0],[669.0,822.0],[697.4,822.0],[726.0,822.0],[754.0,822.0]],[[641.0,850.5],[669.0,850.5],[697.4,850.5],[726.0,850.5],[754.0,850.5]],[[641.0,879.0],[669.0,879.0],[697.4,879.0],[726.0,879.0],[754.0,879.0]]],"st":[[[669.0,992.0],[726.0,992.0]],[[669.0,1021.0],[726.0,1021.0]],[[669.0,1049.0],[726.0,1049.0]],[[669.0,1077.5],[726.0,1077.5]],[[669.0,1106.0],[726.0,1106.0]]]};
const LJK_TPLS = { NE: LJK_TPL, E: LJK_TPL_E }; let LJK_HINT = 'NE';
/** Bulatan yang hanya ada di satu templat (jarak >6 px dari bulatan templat lain) — pembeda Eksak vs Non-Eksak. */
const LJK_EKS = (() => { const all = T => [T.tes, T.pg, T.pgk, T.st].reduce((a, g) => a.concat(g.reduce((b, c) => b.concat(c), [])), []), A = all(LJK_TPL), B = all(LJK_TPL_E), uniq = (X, Y) => X.filter(p => !Y.some(q => Math.hypot(p[0] - q[0], p[1] - q[1]) < 6)); return { NE: uniq(A, B), E: uniq(B, A) }; })();
const LJK_THR = 0.30, LJK_RAGU = 0.15, LJK_MAXW = 1500, LJK_N = 40, LJK_BOBOT = 50, LJK_JENIS_MARGIN = 0.08;

function ljkGray(rgba, w, h) { const g = new Uint8Array(w * h); for (let i = 0, j = 0; i < g.length; i++, j += 4) g[i] = (rgba[j] * 77 + rgba[j + 1] * 150 + rgba[j + 2] * 29) >> 8; return g; }

/** Normalisasi pencahayaan: bagi dengan latar (maks per blok → filter maks → haluskan), lalu skala agar kertas ≈ 255. */
function ljkNorm(g, w, h) {
  const B = 8, gw = Math.ceil(w / B), gh = Math.ceil(h / B); let mx = new Float32Array(gw * gh);
  for (let y = 0; y < h; y++) { const gy = (y / B) | 0; for (let x = 0; x < w; x++) { const k = gy * gw + ((x / B) | 0), v = g[y * w + x]; if (v > mx[k]) mx[k] = v; } }
  const filt = (src, r, avg) => {                 // filter separabel (maks atau rata-rata) jendela (2r+1)
    const t = new Float32Array(gw * gh), o = new Float32Array(gw * gh);
    for (let y = 0; y < gh; y++) for (let x = 0; x < gw; x++) { let m = avg ? 0 : -1, c = 0; for (let d = -r; d <= r; d++) { const xx = Math.min(gw - 1, Math.max(0, x + d)), v = src[y * gw + xx]; if (avg) m += v; else if (v > m) m = v; c++; } t[y * gw + x] = avg ? m / c : m; }
    for (let y = 0; y < gh; y++) for (let x = 0; x < gw; x++) { let m = avg ? 0 : -1, c = 0; for (let d = -r; d <= r; d++) { const yy = Math.min(gh - 1, Math.max(0, y + d)), v = t[yy * gw + x]; if (avg) m += v; else if (v > m) m = v; c++; } o[y * gw + x] = avg ? m / c : m; }
    return o;
  };
  mx = filt(filt(mx, 4, false), 2, true);
  const n = new Uint8Array(w * h), hist = new Uint32Array(256), tmp = new Float32Array(w * h);
  for (let y = 0; y < h; y++) {
    const fy = Math.min(gh - 1, Math.max(0, (y + .5) / B - .5)), y0 = fy | 0, y1 = Math.min(gh - 1, y0 + 1), ty = fy - y0;
    for (let x = 0; x < w; x++) {
      const fx = Math.min(gw - 1, Math.max(0, (x + .5) / B - .5)), x0 = fx | 0, x1 = Math.min(gw - 1, x0 + 1), tx = fx - x0;
      const bg = (mx[y0 * gw + x0] * (1 - tx) + mx[y0 * gw + x1] * tx) * (1 - ty) + (mx[y1 * gw + x0] * (1 - tx) + mx[y1 * gw + x1] * tx) * ty;
      const v = Math.min(255, g[y * w + x] / (bg + 1) * 255); tmp[y * w + x] = v; hist[v | 0]++;
    }
  }
  let mode = 255, best = 0; for (let i = 100; i < 256; i++) { const s = hist[i - 1] + hist[i] + (hist[i + 1] || 0); if (s > best) { best = s; mode = i; } }
  const sk = 255 / Math.max(180, mode); for (let i = 0; i < n.length; i++) n[i] = Math.min(255, tmp[i] * sk);
  return n;
}

/** Cari kotak hitam penanda: komponen terhubung (gelap <150) berbentuk persegi padat. */
function ljkKotak(n, w, h, sc) {
  sc = sc || 1; const mn = 15 * sc, mxx = 70 * sc;
  const lab = new Uint8Array(w * h), out = [], st = new Int32Array(w * h);
  for (let s0 = 0; s0 < w * h; s0++) {
    if (lab[s0] || n[s0] >= 150) continue;
    let sp = 0, area = 0, x0 = w, y0 = h, x1 = 0, y1 = 0; st[sp++] = s0; lab[s0] = 1;
    while (sp) {
      const p = st[--sp], x = p % w, y = (p / w) | 0; area++;
      if (x < x0) x0 = x; if (x > x1) x1 = x; if (y < y0) y0 = y; if (y > y1) y1 = y;
      if (x > 0 && !lab[p - 1] && n[p - 1] < 150) { lab[p - 1] = 1; st[sp++] = p - 1; }
      if (x < w - 1 && !lab[p + 1] && n[p + 1] < 150) { lab[p + 1] = 1; st[sp++] = p + 1; }
      if (y > 0 && !lab[p - w] && n[p - w] < 150) { lab[p - w] = 1; st[sp++] = p - w; }
      if (y < h - 1 && !lab[p + w] && n[p + w] < 150) { lab[p + w] = 1; st[sp++] = p + w; }
    }
    const bw = x1 - x0 + 1, bh = y1 - y0 + 1;
    if (bw >= mn && bw <= mxx && bh >= mn && bh <= mxx && bw / bh > .8 && bw / bh < 1.25 && area / (bw * bh) > .85) out.push([(x0 + x1) / 2, (y0 + y1) / 2, (bw + bh) / 2]);
  }
  return out;
}

/** Cocokkan kotak foto ↔ kotak templat: RANSAC kemiripan (skala dibatasi oleh ukuran kotak). */
function ljkDaftar(PS, TS, T) {
  let best = null;
  for (let i = 0; i < PS.length; i++) for (let j = 0; j < PS.length; j++) {
    if (i === j) continue;
    const dpx = PS[j][0] - PS[i][0], dpy = PS[j][1] - PS[i][1], dpl = Math.hypot(dpx, dpy), si = (PS[i][2] + PS[j][2]) / 2 / T, ap = Math.atan2(dpy, dpx);
    for (let a = 0; a < TS.length; a++) for (let b = 0; b < TS.length; b++) {
      if (a === b) continue;
      const dtx = TS[b][0] - TS[a][0], dty = TS[b][1] - TS[a][1], s = dpl / Math.hypot(dtx, dty);
      if (s < si * .7 || s > si * 1.4 || s < .5 || s > 3.2) continue;
      let ang = ap - Math.atan2(dty, dtx); while (ang > Math.PI) ang -= 2 * Math.PI; while (ang < -Math.PI) ang += 2 * Math.PI;
      if (Math.abs(ang) > .5) continue;
      const c = Math.cos(ang) * s, sn = Math.sin(ang) * s, tx = PS[i][0] - (c * TS[a][0] - sn * TS[a][1]), ty = PS[i][1] - (sn * TS[a][0] + c * TS[a][1]), tol = s * 10;
      let inl = 0, res = 0;
      for (let k = 0; k < TS.length; k++) {
        const px = c * TS[k][0] - sn * TS[k][1] + tx, py = sn * TS[k][0] + c * TS[k][1] + ty; let d2 = 1e9;
        for (let m = 0; m < PS.length; m++) { const dx = PS[m][0] - px, dy = PS[m][1] - py, d = dx * dx + dy * dy; if (d < d2) d2 = d; }
        if (d2 < tol * tol) { inl++; res += d2; }
      }
      if (!best || inl > best.inl || (inl === best.inl && res < best.res)) best = { inl, res, c, sn, tx, ty, s };
    }
  }
  return best;
}

/** Homografi (DLT ternormalisasi, kuadrat terkecil) dari pasangan titik templat→foto. */
function ljkHomografi(A, B) {
  const norm = P => { let cx = 0, cy = 0; P.forEach(p => { cx += p[0]; cy += p[1]; }); cx /= P.length; cy /= P.length; let d = 0; P.forEach(p => d += Math.hypot(p[0] - cx, p[1] - cy)); d /= P.length; const s = Math.SQRT2 / (d || 1); return { cx, cy, s }; };
  const na = norm(A), nb = norm(B), M = Array.from({ length: 8 }, () => new Float64Array(9));
  for (let k = 0; k < A.length; k++) {
    const x = (A[k][0] - na.cx) * na.s, y = (A[k][1] - na.cy) * na.s, u = (B[k][0] - nb.cx) * nb.s, v = (B[k][1] - nb.cy) * nb.s;
    const r1 = [x, y, 1, 0, 0, 0, -u * x, -u * y, u], r2 = [0, 0, 0, x, y, 1, -v * x, -v * y, v];
    for (const r of [r1, r2]) for (let i = 0; i < 8; i++) { for (let j = 0; j < 8; j++) M[i][j] += r[i] * r[j]; M[i][8] += r[i] * r[8]; }
  }
  for (let i = 0; i < 8; i++) {                       // eliminasi Gauss + pivot sebagian
    let p = i; for (let r = i + 1; r < 8; r++) if (Math.abs(M[r][i]) > Math.abs(M[p][i])) p = r;
    if (Math.abs(M[p][i]) < 1e-12) return null; [M[i], M[p]] = [M[p], M[i]];
    for (let r = 0; r < 8; r++) if (r !== i) { const f = M[r][i] / M[i][i]; for (let c = i; c < 9; c++) M[r][c] -= f * M[i][c]; }
  }
  const h = [0, 1, 2, 3, 4, 5, 6, 7].map(i => M[i][8] / M[i][i]).concat([1]);
  // denormalisasi: H = Tb^-1 · Hn · Ta
  const Ta = [na.s, 0, -na.s * na.cx, 0, na.s, -na.s * na.cy, 0, 0, 1], Tbi = [1 / nb.s, 0, nb.cx, 0, 1 / nb.s, nb.cy, 0, 0, 1];
  const mul = (P, Q) => { const o = new Array(9).fill(0); for (let i = 0; i < 3; i++) for (let j = 0; j < 3; j++) for (let k = 0; k < 3; k++) o[i * 3 + j] += P[i * 3 + k] * Q[k * 3 + j]; return o; };
  const H = mul(Tbi, mul(h, Ta)); return H.map(v => v / H[8]);
}
const ljkProy = (H, x, y) => { const z = H[6] * x + H[7] * y + H[8]; return [(H[0] * x + H[1] * y + H[2]) / z, (H[3] * x + H[4] * y + H[5]) / z]; };

/** Petakan templat→foto dari hasil RANSAC kemiripan lalu sempurnakan jadi homografi. Mengembalikan {H, pairs} atau null. */
function ljkPetakan(PS, TS, b) {
  const proj0 = k => [b.c * TS[k][0] - b.sn * TS[k][1] + b.tx, b.sn * TS[k][0] + b.c * TS[k][1] + b.ty];
  let pairs = [];
  for (let k = 0; k < TS.length; k++) { const p = proj0(k); let bi = -1, bd = 1e9; PS.forEach((q, m) => { const d = Math.hypot(q[0] - p[0], q[1] - p[1]); if (d < bd) { bd = d; bi = m; } }); if (bd < b.s * 10) pairs.push([k, bi]); }
  let H = ljkHomografi(pairs.map(p => TS[p[0]]), pairs.map(p => PS[p[1]])); if (!H) return null;
  for (const tolF of [6, 4]) {                          // dua putaran penyempurnaan
    const np = []; for (let k = 0; k < TS.length; k++) { const p = ljkProy(H, TS[k][0], TS[k][1]); let bi = -1, bd = 1e9; PS.forEach((q, m) => { const d = Math.hypot(q[0] - p[0], q[1] - p[1]); if (d < bd) { bd = d; bi = m; } }); if (bd < b.s * tolF) np.push([k, bi]); }
    if (np.length >= 8) { const H2 = ljkHomografi(np.map(p => TS[p[0]]), np.map(p => PS[p[1]])); if (H2) { H = H2; pairs = np; } }
  }
  return { H, pairs };
}
/** Skala (piksel foto per piksel templat) dari homografi di tengah lembar. */
function ljkSkalaH(H) { const o = ljkProy(H, 600, 900), ox = ljkProy(H, 610, 900), oy = ljkProy(H, 600, 910); return Math.sqrt(Math.abs((ox[0] - o[0]) * (oy[1] - o[1]) - (ox[1] - o[1]) * (oy[0] - o[0]))) / 10; }
/** Kontras cincin cetak pada posisi bulatan templat T (tinggi bila templat cocok dengan lembar; ≈0 bila salah templat). */
function ljkSkorCincin(n, w, h, pts, H) {
  const s = ljkSkalaH(H), NA = 16, cs = [], sn = []; for (let a = 0; a < NA; a++) { cs.push(Math.cos(a * 2 * Math.PI / NA)); sn.push(Math.sin(a * 2 * Math.PI / NA)); }
  const gel = (px, py, a, r0) => { let m = 255; for (const dr of [-.8, 0, .8]) { const x = Math.round(px + cs[a] * (r0 + dr * s)), y = Math.round(py + sn[a] * (r0 + dr * s)); if (x >= 0 && y >= 0 && x < w && y < h) { const v = n[y * w + x]; if (v < m) m = v; } } return 1 - m / 255; };
  let tot = 0, cnt = 0;
  pts.forEach(pt => { { const p = ljkProy(H, pt[0], pt[1]); let bg = 0; const rd = []; for (let a = 0; a < NA; a++) { rd.push(gel(p[0], p[1], a, 9.7 * s)); bg += gel(p[0], p[1], a, 14.5 * s); } bg /= NA; let ok = 0; rd.forEach(v => { if (v - bg > 0.12) ok++; }); tot += ok / NA; cnt++; } });
  return cnt ? tot / cnt : 0;
}
/** Pindai satu gambar abu-abu ternormalisasi. Mengenali templat (Non-Eksak 40 soal / Eksak 35 soal) otomatis. */
function ljkPindaiNorm(n, w, h) {
  const PS = ljkKotak(n, w, h), TS = LJK_TPL.sq;
  if (PS.length < 8) return { ok: false, pesan: 'Penanda hitam di tepi lembar kurang terlihat. Foto seluruh lembar, tegak lurus, cahaya merata.' };
  const b = ljkDaftar(PS, TS, LJK_TPL.w); if (!b || b.inl < 10) return { ok: false, pesan: 'Lembar tidak dikenali (hanya ' + (b ? b.inl : 0) + ' penanda cocok). Pastikan seluruh 4 sisi lembar masuk foto.' };
  const pt = ljkPetakan(PS, TS, b); if (!pt) return { ok: false, pesan: 'Penanda sejajar — foto tidak bisa dipetakan.' };
  if (pt.pairs.length < 12) return { ok: false, pesan: 'Hanya ' + pt.pairs.length + ' dari 24 penanda terbaca. Foto ulang dengan seluruh lembar terlihat.' };
  const cand = { NE: { pt, sk: ljkSkorCincin(n, w, h, LJK_EKS.NE, pt.H) } }, ptE = ljkPetakan(PS, LJK_TPL_E.sq, b);
  if (ptE && ptE.pairs.length >= 12) cand.E = { pt: ptE, sk: ljkSkorCincin(n, w, h, LJK_EKS.E, ptE.H) };
  let jn = 'NE', ragu = false;
  if (cand.E) { const a = cand.NE.sk, e = cand.E.sk, m = Math.max(a, e); if (m < 0.35 || Math.abs(a - e) < LJK_JENIS_MARGIN) { jn = LJK_HINT === 'E' ? 'E' : 'NE'; ragu = true; } else jn = e > a ? 'E' : 'NE'; }
  const T = LJK_TPLS[jn], H = cand[jn] ? cand[jn].pt.H : pt.H, pairs = cand[jn] ? cand[jn].pt.pairs : pt.pairs, TSj = T.sq;
  const s = ljkSkalaH(H), rr = Math.max(4, Math.floor(5.5 * s));
  const off = []; for (let dy = -rr; dy <= rr; dy++) for (let dx = -rr; dx <= rr; dx++) if (dx * dx + dy * dy <= rr * rr) off.push(dx, dy);
  const ukur = q => { const p = ljkProy(H, q[0], q[1]), cx = Math.round(p[0]), cy = Math.round(p[1]); let sum = 0, c = 0; for (let i = 0; i < off.length; i += 2) { const x = cx + off[i], y = cy + off[i + 1]; if (x >= 0 && y >= 0 && x < w && y < h) { sum += n[y * w + x]; c++; } } return { v: c ? 1 - sum / c / 255 : 0, x: p[0], y: p[1] }; };
  const R = { tes: T.tes.map(c => c.map(ukur)), pg: T.pg.map(c => c.map(ukur)), pgk: T.pgk.map(c => c.map(ukur)), st: T.st.map(c => c.map(ukur)) };
  let rs = 0; pairs.forEach(p => { const q = ljkProy(H, TSj[p[0]][0], TSj[p[0]][1]); rs += Math.hypot(q[0] - PS[p[1]][0], q[1] - PS[p[1]][1]); }); rs = rs / pairs.length / (T.w * s);
  const hs = ljkTafsir(R); const out = Object.assign({ ok: true, skala: s, kotak: pairs.length, res: rs, R, jenis: jn, jenisRagu: ragu, sk: { NE: cand.NE.sk, E: cand.E ? cand.E.sk : null } }, hs); out.mutu = ljkMutu(out); return out;
}

/** Tafsirkan ukuran kegelapan → nomor tes + 40 jawaban (+ daftar yang perlu dicek). */
function ljkTafsir(R, thr) {
  thr = thr || LJK_THR; const np = R.pg.length, nk = R.pgk.length, N = np + nk + R.st.length, jwb = new Array(N).fill(''), cek = {}, hv = c => c.v >= thr, hr = c => c.v >= LJK_RAGU && c.v < thr;
  const grp = (cells, huruf) => huruf.filter((_, i) => hv(cells[i])).join('');
  R.pg.forEach((c, i) => { const no = i + 1; jwb[i] = grp(c, ['A', 'B', 'C', 'D', 'E']); if (jwb[i].length > 1) cek[no] = 'ganda'; else if (c.some(hr)) cek[no] = cek[no] || 'ragu'; });
  R.pgk.forEach((c, i) => { jwb[np + i] = grp(c, ['A', 'B', 'C', 'D', 'E']); if (c.some(hr)) cek[np + 1 + i] = 'ragu'; });
  R.st.forEach((c, i) => { const s = ['S', 'TS'].filter((_, k) => hv(c[k])); jwb[np + nk + i] = s.length > 1 ? 'S+TS' : s.join(''); if (s.length > 1) cek[np + nk + 1 + i] = 'ganda'; else if (c.some(hr)) cek[np + nk + 1 + i] = 'ragu'; });
  let tes = ''; R.tes.forEach(col => { const d = col.map((c, k) => hv(c) ? k : -1).filter(k => k >= 0); tes += d.length === 1 ? String(d[0]) : d.length ? '?' : '_'; });
  return { tes, jwb, cek };
}

/** Penilaian mutu hasil pindai → daftar peringatan (kosong = meyakinkan). */
function ljkMutu(r) {
  const w = [];
  if (r.jenisRagu) w.push('Jenis lembar (Eksak / Non-Eksak) tidak bisa dipastikan dari foto — dianggap ' + (r.jenis === 'E' ? 'Eksak' : 'Non-Eksak') + '. Pastikan benar.');
  if (!/^\d{6}$/.test(r.tes)) w.push('Nomor tes tidak terbaca penuh — ketik manual.');
  if (r.kotak < 14) w.push('Hanya ' + r.kotak + ' dari 24 penanda terbaca (foto miring, gelap, atau terpotong).');
  const npg = r.jenis === 'E' ? 25 : 30, kos = r.jwb.slice(0, npg).filter(x => !x).length; if (kos >= 8) w.push(kos + ' dari ' + npg + ' pilihan ganda kosong — pastikan bukan salah baca (kertas melengkung/bayangan).');
  const gd = Object.values(r.cek).filter(x => x === 'ganda').length; if (gd >= 4) w.push(gd + ' nomor terbaca ganda — kemungkinan bayangan atau posisi bulatan meleset.');
  const rg = Object.keys(r.cek).length; if (rg >= 15) w.push(rg + ' nomor bertanda samar (pensil tipis?) — periksa satu per satu.');
  return w;
}
/** Kanvas → nomor tes & jawaban (dipakai foto, PDF, dan kamera langsung). */
async function ljkPindaiCanvas(cv) {
  await new Promise(r => setTimeout(r, 0));
  const baca = c => { const w = c.width, h = c.height, rgba = c.getContext('2d', { willReadFrequently: true }).getImageData(0, 0, w, h).data; return ljkPindaiNorm(ljkNorm(ljkGray(rgba, w, h), w, h), w, h); };
  let r = baca(cv), pakai = cv;
  if (!r.ok && cv.width > cv.height) {            // lembar potret yang terfoto/terpindai mendatar: coba putar ±90°
    for (const deg of [90, -90]) { const c2 = document.createElement('canvas'); c2.width = cv.height; c2.height = cv.width; const x = c2.getContext('2d', { willReadFrequently: true }); x.translate(c2.width / 2, c2.height / 2); x.rotate(deg * Math.PI / 180); x.drawImage(cv, -cv.width / 2, -cv.height / 2); const r2 = baca(c2); if (r2.ok) { r = r2; pakai = c2; break; } c2.width = c2.height = 0; }
  }
  r.thumb = ljkThumb(pakai, r); if (pakai !== cv) pakai.width = pakai.height = 0; return r;
}
/** Gambar → nomor tes & jawaban. Mengembalikan juga kanvas kerja (untuk pratinjau). */
async function ljkPindaiFile(file) {
  let bmp; try { bmp = await createImageBitmap(file, { imageOrientation: 'from-image' }); } catch (e) { bmp = await new Promise((ok, no) => { const im = new Image(), u = URL.createObjectURL(file); im.onload = () => { URL.revokeObjectURL(u); ok(im); }; im.onerror = () => no(new Error('Gambar tidak bisa dibuka.')); im.src = u; }); }
  const W0 = bmp.width || bmp.naturalWidth, H0 = bmp.height || bmp.naturalHeight, f = Math.min(1, LJK_MAXW / Math.max(1, Math.min(W0, H0))), w = Math.round(W0 * f), h = Math.round(H0 * f);
  const cv = document.createElement('canvas'); cv.width = w; cv.height = h; const cx = cv.getContext('2d', { willReadFrequently: true }); cx.drawImage(bmp, 0, 0, w, h);
  if (bmp.close) bmp.close();
  const r = await ljkPindaiCanvas(cv); cv.width = cv.height = 0; return r;
}
/** Pratinjau kecil: foto + lingkaran hijau (terisi) pada bulatan terbaca. */
function ljkThumb(cv, r) {
  const W = 420, k = W / cv.width, c = document.createElement('canvas'); c.width = W; c.height = Math.round(cv.height * k); const x = c.getContext('2d'); x.drawImage(cv, 0, 0, c.width, c.height);
  if (r.ok) { x.lineWidth = 1.5; [r.R.tes, r.R.pg, r.R.pgk, r.R.st].forEach(g => g.forEach(col => col.forEach(p => { if (p.v >= LJK_THR) { x.strokeStyle = '#0F8F7D'; x.beginPath(); x.arc(p.x * k, p.y * k, 5, 0, 7); x.stroke(); } }))); }
  return c.toDataURL('image/jpeg', .6);
}

/* ---------- skor (cermin persis ljkSkor_ di server) ---------- */
const LJK_DEF = { NE: { n: 40, pg: 30, pgk: 5, nama: 'Non-Eksak' }, E: { n: 35, pg: 25, pgk: 5, nama: 'Eksak' } };
const ljkJ = j => j === 'E' ? 'E' : 'NE';
const ljkJenisRow = row => { if (!row) return null; const j = String(row.jenis || '').toUpperCase(); if (j === 'E' || j === 'NE') return j; return String(row.kunci || '').split('|').length === 35 ? 'E' : 'NE'; };
function ljkSkor(jwb, kunci, jn) {
  const d = LJK_DEF[ljkJ(jn || (kunci.length === 35 ? 'E' : 'NE'))]; let pg = 0, pgk = 0, st = 0, maks = 0;
  for (let i = 0; i < d.n; i++) {
    const no = i + 1, j = jwb[i] || '', k = kunci[i] || '';
    if (no <= d.pg) { maks += 1; if (j && j === k) pg++; }
    else if (no <= d.pg + d.pgk) { maks += k.length; let b = 0, s = 0; j.split('').forEach(c => { if (k.indexOf(c) >= 0) b++; else s++; }); pgk += Math.max(0, b - s); }
    else { maks += 1; if (j && j === k) st++; }
  }
  const skor = pg + pgk + st; return { pg, pgk, st, skor, maks, pilihan: maks ? Math.round(skor / maks * 10000) / 100 : 0 };
}
const ljkAkhir = (p, e) => (e === '' || e == null) ? '' : Math.round(((S.ljk && S.ljk.bobot || LJK_BOBOT) / 100 * Number(p) + (1 - (S.ljk && S.ljk.bobot || LJK_BOBOT) / 100) * Number(e)) * 100) / 100;

/* ---------- parsing kunci (ketik / tempel dari Excel) ---------- */
function ljkNilaiKunci(no, v, jn) {
  const d = LJK_DEF[ljkJ(jn)]; v = String(v == null ? '' : v).trim().toUpperCase();
  if (no > d.pg + d.pgk) { if (/^(S|SETUJU|B|BENAR)$/.test(v)) return 'S'; if (/^(TS|TIDAK|TIDAK SETUJU|SALAH)$/.test(v)) return 'TS'; return ''; }
  const hs = [...new Set(v.replace(/[^A-E]/g, '').split(''))].sort().join('');
  return no <= d.pg ? (hs.length === 1 ? hs : '') : hs;
}
function ljkParseKunci(txt, jn) {
  const d = LJK_DEF[ljkJ(jn)], LJK_N = d.n;
  const lines = String(txt || '').split(/\r?\n/).map(s => s.trim()).filter(Boolean); let items = [];
  if (lines.length === 1) items = lines[0].split(/[\t;]+/).map(s => s.trim()).filter(Boolean).map(v => ({ v })); if (lines.length === 1 && items.length < 5) items = lines[0].split(/\s*[,\s]\s*/).filter(Boolean).map(v => ({ v }));
  else if (lines.length > 1) items = lines.map(l => { const m = /^(\d{1,2})\s*[.):,;\t\-\s]+\s*(.+)$/.exec(l); return m ? { no: +m[1], v: m[2] } : { v: l }; });
  const arr = new Array(LJK_N).fill(null), err = [];
  if (items.some(x => x.no)) items.forEach(x => { if (x.no >= 1 && x.no <= LJK_N) arr[x.no - 1] = x.v; });
  else if (items.length === LJK_N) items.forEach((x, i) => arr[i] = x.v);
  else err.push('Terbaca ' + items.length + ' isian, seharusnya ' + LJK_N + ' (atau tulis dengan nomor: "1 A").');
  const out = arr.map((v, i) => v == null ? '' : ljkNilaiKunci(i + 1, v, jn));
  out.forEach((v, i) => { if (!v) err.push('No ' + (i + 1) + ': ' + (i < d.pg ? 'satu huruf A–E' : i < d.pg + d.pgk ? 'huruf A–E (boleh lebih dari satu)' : 'S atau TS') + ' belum valid'); });
  return { kunci: out, err };
}

/* =====================================================================
   TAMPILAN: Koreksi LJK  (tab: Kunci Jawaban · Pindai & Koreksi · Nilai)
   ===================================================================== */
const LJK_J = ['X', 'XI', 'XII'];
const ljkBagian = (no, jn) => { const d = LJK_DEF[ljkJ(jn)]; return no <= d.pg ? 'PG' : no <= d.pg + d.pgk ? 'PGK' : 'S/TS'; };
const ljkHintMapel = mp => { const r = ((S.ljk && S.ljk.kunci) || []).filter(k => String(k.mapel).toUpperCase() === mp); return r.length ? ljkJenisRow(r[0]) : 'NE'; };
function ljkState() { return S.ui.ljk = Object.assign({ tab: 'kunci', mapel: '', jenjang: 'XII', kelas: '', txt: '', parsed: null, jenis: null }, S.ui.ljk || {}); }
function ljkInit() { if (!S.ljk) S.ljk = { sheets: [], kunci: [], nilai: [], roster: [], bobot: LJK_BOBOT, pid: null, loaded: false, busy: '' }; return S.ljk; }
async function ljkMuat(paksa) {
  const L = ljkInit(), mp = ljkState().mapel || ''; if (!D || (L.pid === D.id_periode && L.loaded && L.mapelMuat === mp && !paksa)) return; if (L.memuat) { L.ulang = true; return; } L.memuat = true;
  const r = await rpc('ljk.data', { id_periode: D.id_periode, mapel: mp }); L.memuat = false;
  if (r.ok) { L.kunci = r.data.kunci || []; L.nilai = r.data.nilai || []; L.bobot = r.data.bobot || LJK_BOBOT; L.roster = r.data.roster || []; L._rn = -1; L.pid = D.id_periode; L.mapelMuat = mp; L.loaded = true; }
  if (L.ulang) { L.ulang = false; if ((ljkState().mapel || '') !== mp) return ljkMuat(true); }
  else if (!r.auth) toast(r.message || 'Gagal memuat data LJK.', 'bad');
  if (S.view === 'ljk') render('ljk');
}
const ljkMapelList = () => isPgw() ? (S.me.mapel_ljk || []).slice().sort() : [...new Set(semuaMapelTok().concat((S.ljk ? S.ljk.kunci : []).map(k => String(k.mapel).toUpperCase())))].sort();
const ljkKunciRow = (mapel, jj) => ((S.ljk && S.ljk.kunci) || []).find(k => String(k.mapel).toUpperCase() === mapel && k.jenjang === jj);
const ljkKunciArr = row => String(row.kunci || '').split('|');
/** Daftar peserta bernomor tes (dari server — guru mapel tidak memuat seluruh data peserta di boot). */
function ljkRoster() { const L = ljkInit(); if (!L._rm || L._rn !== L.roster.length) { L._rm = {}; L._ri = {}; L.roster.forEach(r => { L._rm[r.no_tes] = r; L._ri[r.id_peserta] = r; }); L._rn = L.roster.length; } return L; }
const ljkByTes = () => ljkRoster()._rm;
const ljkPsId = id => ljkRoster()._ri[id] || {};
const ljkJenjangPs = ps => ps ? (ps.jenjang || jenjangKelas(ps.kode_kelas)) : '';

VIEWS.ljk = () => {
  const u = ljkState(), L = ljkInit(); const ml = ljkMapelList(); if (!u.mapel || ml.indexOf(u.mapel) < 0) u.mapel = ml[0] || '';
  if (!L.loaded || L.pid !== D.id_periode || L.mapelMuat !== (u.mapel || '')) ljkMuat();
  const tab = (t, n, i) => `<button class="btn ${u.tab === t ? '' : 'ghost'}" data-act="ljkTab" data-t="${t}" aria-pressed="${u.tab === t}">${ic(i)}${n}</button>`;
  const sel = `<label class="field"><span>Mata pelajaran</span><select class="inp" data-ch="ljkMapel">${ml.map(m => `<option ${m === u.mapel ? 'selected' : ''}>${esc(m)}</option>`).join('')}</select></label>`;
  if (!ml.length) return `<div class="card">${kosong('edit', isPgw() ? 'Belum ada mapel yang ditugaskan kepada akun Anda. Hubungi Admin (menu Akun &amp; PIN).' : 'Belum ada mata pelajaran. Isi dulu menu Jadwal Tes → Sesi & Mapel.')}</div>`;
  return `<div class="card"><div class="card-h"><h3>Koreksi LJK</h3></div>
    <p class="help" style="margin-bottom:10px">Foto / PDF lembar jawab → jawaban dibaca otomatis → dinilai dengan kunci. <b>Non-Eksak</b> (40 soal): 1–30 PG, 31–35 PG komplek, 36–40 Setuju/Tidak. <b>Eksak</b> (35 soal): 1–25 PG, 26–30 PG komplek, 31–35 Setuju/Tidak. Jenis lembar dikenali otomatis dari foto. Essay dinilai manual lalu diisi di tab Nilai.</p>
    <div class="row" style="gap:8px;flex-wrap:wrap">${tab('kunci', 'Kunci Jawaban', 'edit')}${tab('pindai', 'Pindai & Koreksi', 'print')}${tab('nilai', 'Nilai', 'list')}</div>
    <div class="row" style="margin-top:12px">${sel}</div></div>
    ${u.tab === 'kunci' ? ljkTabKunci(u) : u.tab === 'pindai' ? ljkTabPindai(u) : ljkTabNilai(u)}`;
};
ACT.ljkTab = el => { ljkState().tab = el.dataset.t; render('ljk'); };
INP.ljkMapel = el => { const u = ljkState(); u.mapel = el.value; u.parsed = null; u.txt = ''; u.jenis = null; ljkInit().nilai = []; ljkInit().loaded = false; render('ljk'); };

/* ----- Tab 1: Kunci ----- */
function ljkGridKunci(arr, err) {
  return `<div class="ljk-grid">${arr.map((v, i) => `<div class="ljk-c ${v ? 'ok' : 'bad'}"><small>${i + 1}</small><b>${esc(v || '–')}</b></div>`).join('')}</div>`;
}
const ljkJenisKunci = u => u.jenis || ljkJenisRow(ljkKunciRow(u.mapel, u.jenjang)) || 'NE';
function ljkTabKunci(u) {
  const row = ljkKunciRowSafe(u), p = u.parsed, jn = ljkJenisKunci(u), d = LJK_DEF[jn];
  return `<div class="card"><div class="card-h"><h3>Kunci Jawaban · ${esc(u.mapel)}</h3></div>
    <div class="row" style="gap:10px;flex-wrap:wrap"><label class="field"><span>Jenjang</span><select class="inp" data-ch="ljkJenj">${LJK_J.map(j => `<option ${j === u.jenjang ? 'selected' : ''}>${j}</option>`).join('')}</select></label></div>
    <div class="field" style="margin-top:10px"><span>Pilih jenis LJK untuk mapel ini</span><div class="ljk-jenis" role="group" aria-label="Jenis LJK">${[['NE','Non-Eksak',40],['E','Eksak',35]].map(x => `<button type="button" class="${jn === x[0] ? 'on' : ''}" aria-pressed="${jn === x[0]}" data-act="ljkJenisPilih" data-v="${x[0]}"><b>${jn === x[0] ? '✓ ' : ''}${x[1]}</b><small>${x[2]} soal</small></button>`).join('')}</div></div>
    <p class="help" style="margin:8px 0">${row ? `Sudah tersimpan (${esc(row.oleh)}). ` : 'Belum ada kunci untuk jenjang ini. '}Tempel dari Excel/Word atau ketik: boleh satu kolom ${d.n} baris (berurutan), atau tiap baris bernomor, mis. <code>1 A</code>, <code>${d.pg + 1} ACD</code>, <code>${d.pg + d.pgk + 1} S</code>. Nomor 1–${d.pg} PG (satu huruf), ${d.pg + 1}–${d.pg + d.pgk} PG komplek, ${d.pg + d.pgk + 1}–${d.n} Setuju/Tidak.</p>
    <textarea class="inp" id="ljkTxt" data-in="ljkTxt" rows="8" style="width:100%;font-family:monospace" placeholder="1 A&#10;2 C&#10;...&#10;31 ACD&#10;...&#10;36 S&#10;37 TS">${esc(u.txt)}</textarea>
    <div class="row" style="margin-top:10px;gap:8px;flex-wrap:wrap"><button class="btn ghost" data-act="ljkCekKunci">${ic('check')}Periksa</button>${row ? `<button class="btn ghost" data-act="ljkMuatKunci">${ic('list')}Muat kunci tersimpan</button>` : ''}<button class="btn" data-act="ljkSimpanKunci">${ic('check')}Simpan kunci</button></div>
    ${p ? `<div style="margin-top:12px">${p.err.length ? `<div class="note bad"><b>${p.err.length} masalah</b><br>${p.err.slice(0, 8).map(esc).join('<br>')}${p.err.length > 8 ? '<br>…' : ''}</div>` : '<div class="note ok">Kunci lengkap dan valid.</div>'}${ljkGridKunci(p.kunci)}</div>` : ''}</div>`;
}
const ljkKunciRowSafe = u => ljkKunciRow(u.mapel, u.jenjang);
INP.ljkJenj = el => { const u = ljkState(); u.jenjang = el.value; u.parsed = null; u.txt = ''; u.jenis = null; render('ljk'); };
ACT.ljkKeKunci = el => { const u = ljkState(); u.tab = 'kunci'; u.jenjang = el.dataset.j || u.jenjang; u.jenis = ljkJ(el.dataset.v); u.txt = ''; u.parsed = null; render('ljk'); toast('Tempel kunci ' + LJK_DEF[u.jenis].n + ' soal untuk ' + u.mapel + ' ' + u.jenjang + ', lalu Simpan kunci.'); };
ACT.ljkJenisPilih = el => { const u = ljkState(); u.txt = ($('#ljkTxt') || {}).value || u.txt; u.jenis = ljkJ(el.dataset.v); u.parsed = null; render('ljk'); };
INP.ljkJenis = el => { const u = ljkState(); u.txt = ($('#ljkTxt') || {}).value || u.txt; u.jenis = ljkJ(el.value); u.parsed = null; render('ljk'); };
INP.ljkTxt = el => { ljkState().txt = el.value; };
ACT.ljkCekKunci = () => { const u = ljkState(); u.txt = ($('#ljkTxt') || {}).value || u.txt; u.parsed = ljkParseKunci(u.txt, ljkJenisKunci(u)); render('ljk'); };
ACT.ljkMuatKunci = () => { const u = ljkState(), row = ljkKunciRowSafe(u); if (!row) return; const a = ljkKunciArr(row); u.jenis = ljkJenisRow(row); u.txt = a.map((v, i) => (i + 1) + ' ' + v).join('\n'); u.parsed = ljkParseKunci(u.txt, u.jenis); render('ljk'); };
ACT.ljkSimpanKunci = async el => {
  const u = ljkState(), jn = ljkJenisKunci(u); u.txt = ($('#ljkTxt') || {}).value || u.txt; u.parsed = ljkParseKunci(u.txt, jn);
  if (u.parsed.err.length) { render('ljk'); return toast('Kunci belum lengkap/valid — periksa daftar masalah.', 'bad'); }
  el.disabled = true; const r = await rpc('ljk.kunciSimpan', { id_periode: D.id_periode, mapel: u.mapel, jenjang: u.jenjang, jenis: jn, kunci: u.parsed.kunci }); el.disabled = false;
  if (!r.ok) return r.auth ? 0 : toast(r.message || 'Gagal menyimpan kunci.', 'bad');
  toast('Kunci ' + u.mapel + ' ' + u.jenjang + ' tersimpan' + (r.data && r.data.dihitung_ulang ? ' · ' + r.data.dihitung_ulang + ' nilai dihitung ulang' : '') + '.');
  await ljkMuat(true);
};

/* ----- Tab 2: Pindai ----- */
const ljkSiap = s => s.ok && !s.saved && /^\d{6}$/.test(s.tes) && !ljkInfo(s).beda && (!(s.mutu && s.mutu.length) || s.dicek);
function ljkInfo(sh) {
  const u = ljkState(), ps = ljkByTes()[sh.tes] || null, jj = ljkJenjangPs(ps), kr = ps ? ljkKunciRow(u.mapel, jj) : null;
  const kunci = kr ? ljkKunciArr(kr) : null, jk = kr ? ljkJenisRow(kr) : null, beda = !!(kr && jk !== ljkJ(sh.jenis));
  return { ps, jj, kunci, jk, beda, skor: kunci && !beda ? ljkSkor(sh.jwb, kunci, sh.jenis) : null };
}
function ljkGridJwb(sh, kunci) {
  const dj = LJK_DEF[ljkJ(sh.jenis)];
  return `<div class="ljk-grid">${sh.jwb.map((v, i) => {
    const no = i + 1, k = kunci ? kunci[i] : null; let c = '';
    if (!v) c = 'kos'; else if (k == null) c = ''; else if (no > dj.pg && no <= dj.pg + dj.pgk) { const bn = v.split('').filter(x => k.indexOf(x) >= 0).length, sl = v.length - bn; c = (bn === k.length && !sl) ? 'ok' : bn > sl ? 'part' : 'bad'; } else c = v === k ? 'ok' : 'bad';
    if (sh.cek[no] === 'ganda') c += ' dbl'; else if (sh.cek[no] === 'ragu') c += ' rg';
    return `<button class="ljk-c ${c}" data-act="ljkEdit" data-s="${sh.id}" data-n="${no}" aria-label="Nomor ${no}: ${esc(v || 'kosong')}"><small>${no}</small><b>${esc(v || '–')}</b></button>`;
  }).join('')}</div>`;
}
function ljkCard(sh) {
  if (!sh.ok) return `<div class="card ljk-sh err"><div class="row" style="justify-content:space-between"><b>${esc(sh.file)}</b><button class="btn ghost" data-act="ljkBuang" data-s="${sh.id}">${ic('x')}Buang</button></div><div class="note bad">${esc(sh.pesan)}</div></div>`;
  const I = ljkInfo(sh), perlu = sh.mutu && sh.mutu.length && !sh.dicek, tesOk = /^\d{6}$/.test(sh.tes), cekN = Object.keys(sh.cek).length, dup = S.ljk.sheets.filter(x => x.ok && x.tes === sh.tes && x.id !== sh.id && tesOk).length;
  const st = sh.saved ? `<span class="pill H">${ic('check')}Tersimpan${sh.timpa ? ' (menimpa)' : ''}</span>` : sh.gagal ? `<span class="pill A">${esc(sh.gagal)}</span>` : '';
  return `<div class="card ljk-sh ${sh.saved ? 'saved' : ''} ${perlu ? 'warn' : ''}">${perlu ? `<div class="ljk-warn"><b>${ic('alert')}Periksa dulu sebelum disimpan</b><ul>${sh.mutu.map(m => `<li>${esc(m)}</li>`).join('')}</ul><button class="btn ghost" data-act="ljkPeriksa" data-s="${sh.id}">${ic('check')}Sudah saya periksa</button></div>` : ''}<div class="ljk-top"><img class="ljk-th" src="${sh.thumb}" alt="Pratinjau ${esc(sh.file)}">
    <div class="ljk-meta"><label class="field"><span>Nomor Tes</span><input class="inp" inputmode="numeric" maxlength="6" value="${esc(sh.tes.replace(/[_]/g, ''))}" data-ch="ljkTes" data-s="${sh.id}" style="max-width:150px;font-family:monospace;font-size:18px"></label>
      <div><span class="pill">LJK ${LJK_DEF[ljkJ(sh.jenis)].nama}</span> ${I.ps ? `<b>${esc(I.ps.nama)}</b> · ${esc(I.ps.kode_kelas)}` : `<span class="pill A">${tesOk ? 'Nomor tes tidak terdaftar' : 'Nomor tes belum terbaca — ketik manual'}</span>`}</div>
      ${I.ps ? '' : ljkPerbaikiNo(sh)}
      <div>${I.beda ? `<span class="pill A">Lembar ${LJK_DEF[ljkJ(sh.jenis)].nama}, tetapi kunci ${esc(ljkState().mapel)} ${esc(I.jj)} berjenis ${LJK_DEF[I.jk].nama} — tidak bisa disimpan. Ubah jenis kunci atau pilih mapel yang benar.</span> <button class="btn ghost" data-act="ljkKeKunci" data-j="${esc(I.jj)}" data-v="${ljkJ(sh.jenis)}">Ubah kunci ke ${LJK_DEF[ljkJ(sh.jenis)].nama}</button>` : I.skor ? `Pilihan: <b>${I.skor.pilihan}</b> (${I.skor.skor}/${I.skor.maks})` : I.ps ? `<span class="pill A">Kunci ${esc(ljkState().mapel)} ${esc(I.jj)} belum diisi</span>` : ''} ${cekN ? `<span class="pill A">${cekN} nomor perlu dicek</span>` : ''} ${dup ? '<span class="pill A">Nomor tes ganda di antrean</span>' : ''} ${st}</div></div>
    <button class="ibtn" data-act="ljkBuang" data-s="${sh.id}" aria-label="Buang lembar ini">${ic('x')}</button></div>
    ${ljkGridJwb(sh, I.kunci)}<p class="help" style="margin-top:6px">Hijau benar · merah salah · abu kosong · bingkai oranye = ganda/ragu (periksa). Ketuk nomor untuk mengoreksi.</p></div>`;
}
function ljkTabPindai(u) {
  const L = ljkInit(), ada = LJK_J.map(j => `<span class="pill ${ljkKunciRow(u.mapel, j) ? 'H' : 'A'}">${j} ${ljkKunciRow(u.mapel, j) ? '✓ ' + (ljkJenisRow(ljkKunciRow(u.mapel, j)) === 'E' ? 'Eksak' : 'Non-Eksak') : 'belum ada kunci'}</span>`).join(' ');
  const siap = L.sheets.filter(ljkSiap).length, tunda = L.sheets.filter(s => s.ok && !s.saved && s.mutu && s.mutu.length && !s.dicek).length;
  return `<div class="card"><div class="card-h"><h3>Pindai · ${esc(u.mapel)}</h3></div><p class="help" style="margin-bottom:8px">Kunci: ${ada}</p>
    <p class="help" style="margin-bottom:10px">Tips foto: seluruh lembar masuk bingkai (24 kotak hitam di tepi terlihat), kertas rata, cahaya merata tanpa bayangan tangan, HP tegak lurus di atas lembar.</p>
    <div class="row" style="gap:8px;flex-wrap:wrap"><button class="btn" data-act="ljkKamera">${ic('print')}Kamera langsung</button><label class="btn ghost"><input type="file" accept="image/*" capture="environment" hidden data-ch="ljkFile">${ic('print')}Ambil foto</label><label class="btn ghost"><input type="file" accept="image/*,application/pdf,.pdf" multiple hidden data-ch="ljkFile">${ic('list')}Foto / PDF dari berkas</label>
    ${L.sheets.length ? `<button class="btn ghost" data-act="ljkKosongkan">${ic('x')}Kosongkan antrean</button>` : ''}</div>
    ${L.busy ? `<p class="help" style="margin-top:10px"><b>${esc(L.busy)}</b></p>` : ''}</div>
    ${L.sheets.map(ljkCard).join('')}
    ${L.sheets.length ? `<div class="card" style="position:sticky;bottom:8px"><button class="btn" data-act="ljkSimpanHasil" ${siap ? '' : 'disabled'}>${ic('check')}Simpan ${siap} lembar ke Nilai</button>${tunda ? ` <span class="pill A">${tunda} lembar menunggu diperiksa (oranye)</span>` : ''}</div>` : ''}`;
}
/* ---------- PDF multi-halaman (pdf.js dimuat hanya saat dipakai) ---------- */
const LJK_PDFW = ['https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js', 'https://cdn.jsdelivr.net/npm/pdfjs-dist@3.11.174/build/pdf.worker.min.js'];
async function ljkPdfSiap() {
  await lib('pdfjs'); const P = window.pdfjsLib;
  if (!P._simaW) { P._simaW = 1; let ok = false; for (const u of LJK_PDFW) { try { const t = await (await fetch(u)).text(); P.GlobalWorkerOptions.workerSrc = URL.createObjectURL(new Blob([t], { type: 'text/javascript' })); ok = true; break; } catch (e) { /* coba cadangan */ } } if (!ok) P.GlobalWorkerOptions.workerSrc = LJK_PDFW[0]; }
  return P;
}
/** Pindai tiap halaman PDF satu per satu (hemat memori); tiapHal(i, total, hasil) dipanggil per halaman. */
async function ljkPindaiPdf(file, tiapHal) {
  const P = await ljkPdfSiap(), doc = await P.getDocument({ data: new Uint8Array(await file.arrayBuffer()) }).promise, N = Math.min(doc.numPages, 150);
  try {
    for (let i = 1; i <= N; i++) {
      let r; try {
        const pg = await doc.getPage(i), v0 = pg.getViewport({ scale: 1 }), sc = Math.min(4, LJK_MAXW / Math.min(v0.width, v0.height)), v = pg.getViewport({ scale: sc });
        const cv = document.createElement('canvas'); cv.width = Math.round(v.width); cv.height = Math.round(v.height); const cx = cv.getContext('2d', { willReadFrequently: true }); cx.fillStyle = '#fff'; cx.fillRect(0, 0, cv.width, cv.height);
        await pg.render({ canvasContext: cx, viewport: v }).promise; r = await ljkPindaiCanvas(cv); cv.width = cv.height = 0; pg.cleanup();
      } catch (e) { r = { ok: false, pesan: 'Halaman ' + i + ' gagal dibaca: ' + (e.message || e) }; }
      await tiapHal(i, N, r);
    }
    return doc.numPages > N ? doc.numPages - N : 0;
  } finally { try { doc.destroy(); } catch (e) { /* abaikan */ } }
}
function ljkTambah(nama, r) { const L = ljkInit(); L.sheets.push({ id: uidc('L'), file: nama, ok: r.ok, pesan: r.pesan, jenis: r.jenis || 'NE', tes: r.tes || '', jwb: r.jwb || [], cek: r.cek || {}, thumb: r.thumb, mutu: r.mutu || [], dicek: false, saved: false }); }
const ljkEsPdf = f => /pdf$/i.test(f.type || '') || /\.pdf$/i.test(f.name || '');
INP.ljkFile = async el => {
  const files = [...el.files]; el.value = ''; if (!files.length) return; const L = ljkInit(); LJK_HINT = ljkHintMapel(ljkState().mapel);
  for (let i = 0; i < files.length; i++) {
    const f = files[i], lbl = files.length > 1 ? ' (berkas ' + (i + 1) + '/' + files.length + ')' : '';
    if (ljkEsPdf(f)) {
      L.busy = 'Memuat pembaca PDF…'; render('ljk');
      try { const sisa = await ljkPindaiPdf(f, async (h, n, r) => { ljkTambah((f.name || 'PDF') + ' · hal ' + h, r); L.busy = 'Memindai PDF hal ' + h + '/' + n + lbl + '…'; render('ljk'); await new Promise(z => setTimeout(z, 0)); }); if (sisa) toast('PDF terlalu panjang: ' + sisa + ' halaman terakhir dilewati (maks 150 per berkas).', 'bad'); }
      catch (e) { ljkTambah(f.name || 'PDF', { ok: false, pesan: 'PDF tidak bisa dibuka: ' + (e.message || 'berkas rusak / pustaka PDF gagal dimuat (cek internet).') }); }
      continue;
    }
    L.busy = 'Memindai ' + (i + 1) + '/' + files.length + '…'; render('ljk');
    let r; try { r = await ljkPindaiFile(f); } catch (e) { r = { ok: false, pesan: e.message || 'Gagal membaca gambar.' }; }
    ljkTambah(f.name || 'foto', r);
  }
  L.busy = ''; render('ljk');
};
ACT.ljkPeriksa = el => { const sh = ljkInit().sheets.find(x => x.id === el.dataset.s); if (sh) { sh.dicek = true; render('ljk'); } };

/* ---------- Kamera langsung: kotak panduan pada penanda + ambil otomatis ---------- */
const LJK_CAM = 1100;
/** Deteksi cepat (tanpa membaca bulatan): posisi 24 penanda → {cocok, hit, miss, s}. */
function ljkDeteksi(cv) {
  const w = cv.width, h = cv.height, rgba = cv.getContext('2d', { willReadFrequently: true }).getImageData(0, 0, w, h).data, n = ljkNorm(ljkGray(rgba, w, h), w, h), PS = ljkKotak(n, w, h, Math.min(w, h) / LJK_MAXW);
  if (PS.length < 6) return { n: PS.length, cocok: 0, hit: [], miss: [] };
  const TS = LJK_TPL.sq, b = ljkDaftar(PS, TS, LJK_TPL.w); if (!b || b.inl < 6) return { n: PS.length, cocok: 0, hit: [], miss: [] };
  const pt = ljkPetakan(PS, TS, b); if (!pt) return { n: PS.length, cocok: 0, hit: [], miss: [] };
  const used = {}, hit = [], miss = []; pt.pairs.forEach(p => { used[p[0]] = 1; hit.push(PS[p[1]]); });
  TS.forEach((t, k) => { if (!used[k]) miss.push(ljkProy(pt.H, t[0], t[1])); });
  return { n: PS.length, cocok: hit.length, hit, miss, s: Math.sqrt(Math.abs((ljkProy(pt.H, 610, 900)[0] - ljkProy(pt.H, 600, 900)[0]) * (ljkProy(pt.H, 600, 910)[1] - ljkProy(pt.H, 600, 900)[1]))) / 10 };
}
ACT.ljkKamera = async () => {
  if (!(navigator.mediaDevices && navigator.mediaDevices.getUserMedia)) return toast('Kamera langsung tidak tersedia di peramban ini. Pakai "Ambil foto".', 'bad');
  if (document.getElementById('ljkCam')) return;
  const L = ljkInit(), root = document.createElement('div'); root.id = 'ljkCam'; LJK_HINT = ljkHintMapel(ljkState().mapel); root.className = 'ljk-cam';
  root.innerHTML = '<video playsinline muted autoplay></video><canvas class="ljk-ov"></canvas><div class="ljk-cam-top"><b id="ljkCamN">0 lembar</b><button class="btn" id="ljkCamX">Selesai</button></div><div class="ljk-cam-msg" id="ljkCamMsg">Membuka kamera…</div><button class="ljk-shutter" id="ljkCamBtn" aria-label="Ambil sekarang"></button>';
  document.body.appendChild(root);
  let stream; try { stream = await navigator.mediaDevices.getUserMedia({ video: { facingMode: { ideal: 'environment' }, width: { ideal: 2560 }, height: { ideal: 1440 } }, audio: false }); } catch (e) { root.remove(); return toast('Kamera tidak bisa dibuka. Izinkan akses kamera untuk situs ini, atau pakai "Ambil foto".', 'bad'); }
  const vd = root.querySelector('video'), ov = root.querySelector('.ljk-ov'), cv = document.createElement('canvas'), msgEl = $('#ljkCamMsg'); vd.srcObject = stream; try { await vd.play(); } catch (e) { /* autoplay */ }
  let hidup = true, stabil = 0, tunggu = false, kosong = 0, sibuk = false, jml = 0, prev = null;
  const msg = (t, k) => { msgEl.textContent = t; msgEl.className = 'ljk-cam-msg ' + (k || ''); };
  const tutup = () => { hidup = false; try { stream.getTracks().forEach(t => t.stop()); } catch (e) { /* abaikan */ } document.removeEventListener('visibilitychange', vis); root.remove(); render('ljk'); };
  const vis = () => { if (document.hidden) tutup(); }; document.addEventListener('visibilitychange', vis);
  $('#ljkCamX').onclick = tutup;
  const frame = () => { const W = vd.videoWidth, H = vd.videoHeight, f = Math.min(1, LJK_CAM / Math.min(W, H)); cv.width = Math.round(W * f); cv.height = Math.round(H * f); cv.getContext('2d', { willReadFrequently: true }).drawImage(vd, 0, 0, cv.width, cv.height); return cv; };
  const gambar = d => {
    ov.width = cv.width; ov.height = cv.height; const x = ov.getContext('2d'), w = ov.width, h = ov.height, k = w / 600;
    const gw = Math.min(w * .94, h * .94 * 1276 / 1950), gh = gw * 1950 / 1276; x.lineWidth = 3 * k; x.setLineDash([14 * k, 10 * k]); x.strokeStyle = 'rgba(255,255,255,.55)'; x.strokeRect((w - gw) / 2, (h - gh) / 2, gw, gh); x.setLineDash([]);
    const sz = d.s ? Math.max(d.s * LJK_TPL.w * 2.8, 26 * k) : 0; x.lineWidth = 5 * k;
    d.hit.forEach(p => { x.strokeStyle = d.cocok >= 22 ? '#2EE59D' : '#F5C320'; x.strokeRect(p[0] - sz / 2, p[1] - sz / 2, sz, sz); });
    x.strokeStyle = '#F78C4D'; x.setLineDash([6 * k, 5 * k]); d.miss.forEach(p => { x.strokeRect(p[0] - sz / 2, p[1] - sz / 2, sz, sz); }); x.setLineDash([]);
  };
  const ambil = async paksa => {
    if (sibuk) return; sibuk = true; msg('Memindai…', 'ok');
    try {
      const W = vd.videoWidth, H = vd.videoHeight, f = Math.min(1, LJK_MAXW / Math.min(W, H)), c = document.createElement('canvas'); c.width = Math.round(W * f); c.height = Math.round(H * f); c.getContext('2d', { willReadFrequently: true }).drawImage(vd, 0, 0, c.width, c.height);
      const r = await ljkPindaiCanvas(c); c.width = c.height = 0; r.hasil = true; const dup = r.ok && /^\d{6}$/.test(r.tes) && L.sheets.some(s => s.ok && s.tes === r.tes);
      jml++; ljkTambah('kamera ' + jml, r); $('#ljkCamN').textContent = jml + ' lembar'; try { navigator.vibrate && navigator.vibrate(70); } catch (e) { /* abaikan */ }
      root.classList.add('flash'); setTimeout(() => root.classList.remove('flash'), 180);
      if (!r.ok) msg('✗ ' + r.pesan + ' Coba lagi.', 'bad'); else if (r.mutu.length) msg('⚠ Tes ' + (r.tes.replace(/_/g, '?')) + ' — ' + r.mutu[0] + ' (cek di daftar). Angkat lembar.', 'warn'); else msg('✓ Tes ' + r.tes + (r.jenis === 'E' ? ' · Eksak' : '') + (dup ? ' (sudah ada di antrean!)' : '') + ' — angkat lembar, ganti lembar berikutnya.', dup ? 'warn' : 'ok');
      tunggu = !paksa; kosong = 0; stabil = 0;
    } catch (e) { msg('Gagal memindai: ' + (e.message || e), 'bad'); }
    sibuk = false;
  };
  $('#ljkCamBtn').onclick = () => ambil(true);
  msg('Arahkan kamera ke seluruh lembar LJK (24 kotak hitam di tepi).');
  const loop = async () => {
    if (!hidup) return; if (sibuk || vd.readyState < 2 || !vd.videoWidth) return setTimeout(loop, 150);
    const d = ljkDeteksi(frame()); gambar(d);
    const cx = d.hit.length ? d.hit.reduce((a, p) => a + p[0], 0) / d.hit.length : 0, cy = d.hit.length ? d.hit.reduce((a, p) => a + p[1], 0) / d.hit.length : 0, geser = prev && d.hit.length ? Math.hypot(cx - prev[0], cy - prev[1]) : 1e9; prev = d.hit.length ? [cx, cy] : null;
    if (tunggu) { if (d.cocok < 12) { if (++kosong >= 2) { tunggu = false; stabil = 0; msg('Siap — arahkan lembar berikutnya.'); } } else kosong = 0; }
    else if (d.cocok >= 22) { if (geser < cv.width * .015) stabil++; else stabil = 0; msg(stabil >= 2 ? 'Tahan sebentar…' : 'Terbaca ' + d.cocok + '/24 — jangan bergerak', 'ok'); if (stabil >= 3) { await ambil(false); } }
    else { stabil = 0; msg(d.cocok >= 14 ? 'Terbaca ' + d.cocok + '/24 — masukkan seluruh lembar, kertas rata (kotak oranye = belum terbaca)' : d.n >= 6 ? 'Dekatkan / tegakkan HP di atas lembar (terbaca ' + d.cocok + '/24)' : 'Arahkan kamera ke seluruh lembar LJK (24 kotak hitam di tepi).', d.cocok >= 14 ? 'warn' : ''); }
    setTimeout(loop, 40);
  };
  loop();
};
/* ---------- perbaiki nomor tes: saran terdekat + cari murid ---------- */
function ljkSaran(tes) {
  const t = String(tes || ''), R = ljkRoster().roster || [], out = [];
  if (t.replace(/_/g, '').length < 3) return out;
  R.forEach(r => {
    const n = String(r.no_tes); if (n.length !== 6 || t.length > 6) return;
    let d = 0, p = 0; for (let i = 0; i < 6; i++) { const c = t[i]; if (c === undefined) { d++; continue; } if (c === '_') continue; if (c !== n[i]) d++; }
    if (d <= 2) out.push({ r, d });
  });
  out.sort((a, b) => a.d - b.d || String(a.r.nama).localeCompare(String(b.r.nama)));
  const dekat = out.filter(x => x.d <= 1);
  return (dekat.length ? dekat : out).slice(0, 4).map(x => x.r);
}
function ljkCari(q) {
  q = String(q || '').trim().toLowerCase(); if (q.length < 2) return [];
  return (ljkRoster().roster || []).filter(r => String(r.nama).toLowerCase().includes(q) || String(r.no_tes).includes(q)).slice(0, 6);
}
const ljkChipNo = (sh, r) => `<button type="button" class="btn ghost" style="font-size:14px;padding:6px 12px;margin:3px 6px 3px 0;text-align:left" data-act="ljkPakaiTes" data-s="${sh.id}" data-t="${esc(r.no_tes)}"><b class="mono" style="font-family:monospace">${esc(r.no_tes)}</b> · ${esc(r.nama)} <span style="opacity:.7">${esc(r.kode_kelas || '')}</span></button>`;
function ljkPerbaikiNo(sh) {
  const sa = ljkSaran(sh.tes);
  return `<div class="ljk-fix" style="margin-top:8px">${sa.length ? `<div style="font-size:13px;font-weight:700;margin-bottom:4px">Mungkin maksudnya:</div><div>${sa.map(r => ljkChipNo(sh, r)).join('')}</div>` : ''}
    <label class="field" style="margin-top:6px"><span>Cari murid (nama atau angka nomor tes)</span><input class="inp" type="search" autocomplete="off" placeholder="Contoh: Aisyah" value="${esc(sh.cari || '')}" data-in="ljkCari" data-s="${sh.id}"></label><div id="ljkCr-${sh.id}">${ljkCariHtml(sh)}</div></div>`;
}
const ljkCariHtml = sh => { const h = ljkCari(sh.cari); return h.length ? h.map(r => ljkChipNo(sh, r)).join('') : (String(sh.cari || '').trim().length >= 2 ? '<div style="font-size:13px;opacity:.75">Tidak ada murid yang cocok.</div>' : ''); };
ACT.ljkPakaiTes = el => { const sh = ljkInit().sheets.find(x => x.id === el.dataset.s); if (sh) { sh.tes = el.dataset.t; sh.cari = ''; sh.saved = false; sh.gagal = ''; render('ljk'); } };
INP.ljkCari = el => { const sh = ljkInit().sheets.find(x => x.id === el.dataset.s); if (sh) { sh.cari = el.value; const box = document.getElementById('ljkCr-' + sh.id); if (box) box.innerHTML = ljkCariHtml(sh); } };
INP.ljkTes = el => { const sh = ljkInit().sheets.find(x => x.id === el.dataset.s); if (sh) { sh.tes = el.value.replace(/\D/g, '').slice(0, 6); sh.saved = false; sh.gagal = ''; render('ljk'); } };
ACT.ljkBuang = el => { const L = ljkInit(); L.sheets = L.sheets.filter(x => x.id !== el.dataset.s); render('ljk'); };
ACT.ljkKosongkan = () => { const L = ljkInit(); if (L.sheets.some(s => s.ok && !s.saved)) confirmBox('Kosongkan antrean?', 'Lembar yang belum disimpan akan dibuang.', 'Kosongkan', () => { L.sheets = []; render('ljk'); }, true); else { L.sheets = []; render('ljk'); } };
ACT.ljkEdit = el => {
  const sh = ljkInit().sheets.find(x => x.id === el.dataset.s), no = +el.dataset.n; if (!sh) return; const cur = sh.jwb[no - 1] || '';
  const dj = LJK_DEF[ljkJ(sh.jenis)], isSt = no > dj.pg + dj.pgk, opts = isSt ? ['S', 'TS'] : ['A', 'B', 'C', 'D', 'E'], multi = !isSt && no > dj.pg, pil = isSt ? (cur === 'S+TS' ? [] : [cur]) : cur.split('');
  modal({ title: 'Nomor ' + no + ' (' + ljkBagian(no, sh.jenis) + ')', body: `<p class="help">${multi ? 'Pilih semua huruf yang dihitamkan.' : 'Pilih satu jawaban, atau kosongkan.'}</p><div class="row" id="ljkOpts" style="gap:8px;flex-wrap:wrap">${opts.map(o => `<label class="btn ghost" style="gap:8px"><input type="${multi ? 'checkbox' : 'radio'}" name="ljkv" value="${o}" ${pil.indexOf(o) >= 0 ? 'checked' : ''}>${o}</label>`).join('')}</div>`, foot: `<button class="btn ghost" id="ljkKos">Kosongkan</button><button class="btn" id="ljkOk">Terapkan</button>` });
  const tutup = v => { sh.jwb[no - 1] = v; delete sh.cek[no]; sh.saved = false; sh.gagal = ''; closeModal(); render('ljk'); };
  $('#ljkKos').onclick = () => tutup(''); $('#ljkOk').onclick = () => tutup([...document.querySelectorAll('#ljkOpts input:checked')].map(x => x.value).join(''));
};
ACT.ljkSimpanHasil = async el => {
  const u = ljkState(), L = ljkInit(), tes = ljkByTes(), pilih = L.sheets.filter(ljkSiap);
  if (!pilih.length) return; el.disabled = true; L.busy = 'Menyimpan…'; render('ljk');
  for (let i = 0; i < pilih.length; i += 40) {
    const bagian = pilih.slice(i, i + 40), r = await rpc('ljk.simpanHasil', { id_periode: D.id_periode, mapel: u.mapel, hasil: bagian.map(s => ({ no_tes: s.tes, jawaban: s.jwb })) });
    if (!r.ok) { if (!r.auth) toast(r.message || 'Gagal menyimpan. Lembar tetap di antrean — coba lagi.', 'bad'); break; }
    (r.data.hasil || []).forEach((h, k) => { const s = bagian[k]; if (!s) return; if (h.ok) { s.saved = true; s.timpa = h.timpa; s.gagal = ''; } else s.gagal = h.pesan; });
  }
  L.busy = ''; const ok = L.sheets.filter(s => s.saved).length, gagal = pilih.filter(s => !s.saved).length;
  toast(ok + ' lembar tersimpan' + (gagal ? ', ' + gagal + ' gagal (lihat keterangan merah)' : '') + '.', gagal ? 'bad' : '');
  await ljkMuat(true);
};

/* ----- Tab 3: Nilai ----- */
function ljkNilaiRows(u) {
  const L = ljkInit(); return L.nilai.filter(o => String(o.mapel).toUpperCase() === u.mapel).map(o => { const ps = ljkPsId(o.id_peserta); return Object.assign({ nama: ps.nama || o.id_peserta, kelas: ps.kode_kelas || '' }, o); })
    .filter(o => !u.kelas || o.kelas === u.kelas).sort((a, b) => String(a.kelas).localeCompare(String(b.kelas)) || String(a.nama).localeCompare(String(b.nama)));
}
function ljkTabNilai(u) {
  const rows = ljkNilaiRows(u), L = ljkInit(), kl = [...new Set(L.nilai.filter(o => String(o.mapel).toUpperCase() === u.mapel).map(o => ljkPsId(o.id_peserta).kode_kelas).filter(Boolean))].sort();
  const rata = rows.length ? Math.round(rows.reduce((t, r) => t + Number(r.pilihan || 0), 0) / rows.length * 100) / 100 : 0;
  return `<div class="card"><div class="card-h"><h3>Nilai · ${esc(u.mapel)}</h3><div class="row" style="gap:8px"><button class="btn ghost" data-act="ljkRefresh">${ic('shuffle')}Muat ulang</button><button class="btn" data-act="ljkExcel">${ic('list')}Excel</button></div></div>
    <div class="row"><label class="field"><span>Kelas</span><select class="inp" data-ch="ljkKelas"><option value="">Semua</option>${kl.map(k => `<option ${k === u.kelas ? 'selected' : ''}>${esc(k)}</option>`).join('')}</select></label></div>
    <p class="help" style="margin:8px 0">${rows.length} murid · rata-rata nilai pilihan ${rata}. Nilai akhir = ${L.bobot}% pilihan + ${100 - L.bobot}% essay (isi nilai essay 0–100 di kolom Essay).</p>
    ${!rows.length ? kosong('list', L.loaded ? 'Belum ada lembar yang dipindai untuk mapel ini.' : 'Memuat…') : `<div class="tblwrap"><table><thead><tr><th>No Tes</th><th>Nama</th><th>Kelas</th><th>PG</th><th>PGK</th><th>S/TS</th><th>Pilihan</th><th>Essay</th><th>Akhir</th><th></th></tr></thead><tbody>${rows.map(r => `<tr><td>${esc(r.no_tes)}</td><td>${esc(r.nama)}</td><td>${esc(r.kelas)}</td><td>${r.skor_pg}</td><td>${r.skor_pgk}</td><td>${r.skor_st}</td><td><b>${r.pilihan}</b> <small>(${r.skor}/${r.maks})</small></td>
      <td><input class="inp" inputmode="decimal" style="width:76px;min-height:36px" value="${esc(r.essay)}" data-ch="ljkEssay" data-id="${esc(r.id_peserta)}" aria-label="Nilai essay ${esc(r.nama)}"></td><td id="ak-${esc(r.id_peserta)}"><b>${r.akhir === '' ? '–' : r.akhir}</b></td>
      <td><button class="ibtn" data-act="ljkHapus" data-id="${esc(r.id_peserta)}" aria-label="Hapus nilai ${esc(r.nama)}">${ic('trash')}</button></td></tr>`).join('')}</tbody></table></div>`}</div>`;
}
INP.ljkKelas = el => { ljkState().kelas = el.value; render('ljk'); };
ACT.ljkRefresh = () => ljkMuat(true);
/** Essay: tampil langsung (optimistik), disimpan berurutan satu-satu di latar belakang; gagal → dikembalikan + pesan jelas. */
function ljkAkhirCell(id, o) { const c = document.getElementById('ak-' + id); if (c) c.innerHTML = '<b>' + (o.akhir === '' ? '–' : o.akhir) + '</b>' + (o._wait ? ' <small class="help">menyimpan…</small>' : ''); }
INP.ljkEssay = el => {
  const u = ljkState(), L = ljkInit(), id = el.dataset.id, v = el.value.trim().replace(',', '.'), o = L.nilai.find(x => x.id_peserta === id && String(x.mapel).toUpperCase() === u.mapel); if (!o) return;
  if (v !== '' && (isNaN(Number(v)) || Number(v) < 0 || Number(v) > 100)) { toast('Nilai essay harus 0–100.', 'bad'); el.value = o.essay; return; }
  const mapel = u.mapel, lamaE = o.essay, lamaA = o.akhir;
  o.essay = v === '' ? '' : Number(v); o.akhir = ljkAkhir(o.pilihan, o.essay); o._wait = (o._wait || 0) + 1; ljkAkhirCell(id, o);
  L.eq = (L.eq || Promise.resolve()).then(async () => {
    const r = await rpc('ljk.essay', { id_periode: D.id_periode, mapel, id_peserta: id, essay: v });
    o._wait--;
    if (r.ok) { if (!o._wait) o.akhir = r.data.akhir; }
    else {
      o.essay = lamaE; o.akhir = lamaA;
      if (!r.auth) { toast(r.message || 'Gagal menyimpan essay.', 'bad'); if (/belum dipindai/.test(r.message || '')) await ljkMuat(true); }
      if (S.view === 'ljk') render('ljk');
      return;
    }
    ljkAkhirCell(id, o);
  });
};
ACT.ljkHapus = el => { const u = ljkState(), id = el.dataset.id, o = ljkInit().nilai.find(x => x.id_peserta === id && String(x.mapel).toUpperCase() === u.mapel); if (!o) return; const ps = ljkPsId(id);
  confirmBox('Hapus nilai?', 'Nilai LJK ' + esc(ps.nama || id) + ' (' + esc(u.mapel) + ') akan dihapus. Lembar bisa dipindai ulang.', 'Hapus', async () => { const r = await rpc('ljk.hapus', { id_periode: D.id_periode, mapel: u.mapel, id_peserta: id }); if (!r.ok) return r.auth ? 0 : toast(r.message || 'Gagal menghapus.', 'bad'); await ljkMuat(true); toast('Nilai dihapus.'); }, true); };
ACT.ljkExcel = async () => {
  const u = ljkState(), L = ljkInit(), ada = ljkNilaiRows(u);
  // Satu kelas utuh: semua murid jenjang yang mapelnya punya kunci (atau sudah ada nilainya), yang belum dikoreksi dibiarkan kosong.
  const jj = new Set(L.kunci.filter(k => String(k.mapel).toUpperCase() === u.mapel).map(k => k.jenjang)); ada.forEach(o => jj.add(ljkJenjangPs(ljkPsId(o.id_peserta)) || o.jenjang));
  const nl = {}; ada.forEach(o => { nl[o.id_peserta] = o; });
  const rows = ljkRoster().roster.filter(r => jj.has(ljkJenjangPs(r)) && (!u.kelas || r.kode_kelas === u.kelas)).map(r => ({ no_tes: r.no_tes, nama: r.nama, kelas: r.kode_kelas || '', o: nl[r.id_peserta] }))
    .sort((a, b) => String(a.kelas).localeCompare(String(b.kelas)) || String(a.nama).localeCompare(String(b.nama)));
  if (!rows.length) return toast('Belum ada murid untuk diekspor.', 'bad');
  try { await lib('xlsx'); const head = ['No Tes', 'Nama', 'Kelas', 'Nilai Pilihan', 'Nilai Essay', 'Nilai Akhir'], v = x => x == null ? '' : x, body = rows.map(r => [r.no_tes, r.nama, r.kelas, v(r.o && r.o.pilihan), v(r.o && r.o.essay), v(r.o && r.o.akhir)]);
    const ws = XLSX.utils.aoa_to_sheet([head].concat(body)); ws['!cols'] = [10, 32, 9, 13, 12, 12].map(x => ({ wch: x })); const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, 'Nilai LJK'); XLSX.writeFile(wb, 'nilai-ljk-' + u.mapel.replace(/[^A-Z0-9]+/g, '-') + '.xlsx'); } catch (e) { toast(e.message, 'bad'); }
};

/* ============================================================
   Survei kepuasan aplikasi (v2.10.0)
   - Popup bintang + deskripsi + saran untuk staf (bukan Murid) saat survei diaktifkan Admin.
   - Admin: aktif/nonaktif kapan saja, "ronde baru", lihat hasil, ekspor Excel.
   ============================================================ */
const SV_LABEL = ['', 'Sangat kurang', 'Kurang', 'Cukup', 'Baik', 'Sangat baik'];
function svSnoozeKey() { return 'sima_sv_snooze_' + (S.me ? S.me.id : ''); }
function surveiCek() {
  try {
    if (!S.me || S.me.peran === 'Murid' || !D || S.me.wajib_ganti) return;
    const P = D.pengaturan || {};
    if (P.survei_aktif !== 'Y' || D.survei_sudah || $('#modal') || S.svShown === P.survei_ronde) return;
    const z = store.get(svSnoozeKey());
    if (z && z.ronde === P.survei_ronde && z.sampai > Date.now()) return;
    setTimeout(() => { if (!$('#modal') && !D.survei_sudah) surveiBuka(); }, 800);
  } catch (e) { }
}
function svBintang(n) {
  return [1, 2, 3, 4, 5].map(i => `<button type="button" class="sv-star ${i <= n ? 'on' : ''}" data-act="svBintang" data-v="${i}" aria-label="${i} bintang, ${SV_LABEL[i]}" aria-pressed="${i === n}">${ic('star')}</button>`).join('');
}
function surveiBuka() {
  S.sv = { n: 0 }; S.svShown = ((D && D.pengaturan) || {}).survei_ronde;
  modal({
    title: 'Survei Kepuasan SIMA', sticky: true, noFocus: true,
    body: `<p class="help" style="margin-top:0">Bagaimana pengalaman Ustadz/Ustadzah memakai aplikasi ini? Jawaban Anda membantu kami memperbaikinya.</p>
      <div class="sv-stars" id="svStars" role="group" aria-label="Penilaian bintang">${svBintang(0)}</div>
      <div class="sv-lbl" id="svLbl" aria-live="polite">Ketuk bintang untuk menilai</div>
      <div class="field"><label for="svDesk">Ceritakan pengalaman Anda (opsional)</label><textarea id="svDesk" rows="3" maxlength="600" placeholder="Apa yang terasa mudah atau sulit?"></textarea></div>
      <div class="field"><label for="svSaran">Saran perbaikan (opsional)</label><textarea id="svSaran" rows="3" maxlength="600" placeholder="Fitur atau perubahan yang Anda harapkan"></textarea></div>`,
    foot: `<button class="btn ghost" data-act="svNanti">Nanti saja</button><button class="btn" id="svKirim" data-act="svKirim" disabled>${ic('send')}Kirim</button>`
  });
}
ACT.svBintang = el => {
  const n = parseInt(el.dataset.v, 10); if (!S.sv) S.sv = {}; S.sv.n = n;
  $('#svStars').innerHTML = svBintang(n); $('#svLbl').textContent = n + ' dari 5 · ' + SV_LABEL[n];
  const b = $('#svKirim'); if (b) b.disabled = false;
};
ACT.svNanti = () => {
  const P = (D && D.pengaturan) || {};
  store.set(svSnoozeKey(), { ronde: P.survei_ronde, sampai: Date.now() + 12 * 3600e3 }); closeModal();
};
ACT.svKirim = async el => {
  const n = S.sv && S.sv.n; if (!n) return toast('Pilih bintang dulu.', 'bad');
  el.disabled = true;
  const r = await rpc('survei.kirim', { bintang: n, deskripsi: $('#svDesk').value, saran: $('#svSaran').value });
  if (!r.ok) { el.disabled = false; return toast(r.message, 'bad'); }
  D.survei_sudah = true; closeModal(); toast('Terima kasih atas penilaian Anda 🙏', 'ok');
};

/* ---- Admin: kelola & hasil ---- */
VIEWS.survei = () => {
  const P = (D && D.pengaturan) || {}, aktif = P.survei_aktif === 'Y', H = S.svh;
  let hasil = '<p class="help">Memuat hasil…</p>';
  if (H) {
    const n = H.rows.length, rata = n ? H.rows.reduce((a, r) => a + r.bintang, 0) / n : 0;
    const dist = [5, 4, 3, 2, 1].map(b => { const c = H.rows.filter(r => r.bintang === b).length; return `<div class="sv-bar"><span>${b} ${ic('star')}</span><i><u style="width:${n ? Math.round(c * 100 / n) : 0}%"></u></i><b>${c}</b></div>`; }).join('');
    hasil = `<div class="sum"><div class="stat" style="background:var(--soft)"><b>${n ? rata.toFixed(1) : '-'}</b><span>RATA-RATA ★</span></div><div class="stat" style="background:var(--soft)"><b>${n}</b><span>RESPONDEN</span></div><div class="stat" style="background:var(--soft)"><b>${H.total ? Math.round(n * 100 / H.total) : 0}%</b><span>DARI ${H.total} STAF</span></div></div>
      <div class="sv-dist">${dist}</div>
      ${n ? `<div class="tblwrap"><table class="tbl tbl-sm"><thead><tr><th>Nama</th><th>★</th><th>Pengalaman</th><th>Saran</th></tr></thead><tbody>${H.rows.map(r => `<tr><td><b>${esc(r.nama)}</b><br><small>${esc(r.peran)}</small></td><td>${r.bintang}</td><td>${esc(r.deskripsi) || '-'}</td><td>${esc(r.saran) || '-'}</td></tr>`).join('')}</tbody></table></div>
      <button class="btn ghost" data-act="svXls" style="margin-top:10px">${ic('file')}Unduh Excel</button>` : '<p class="help">Belum ada jawaban pada ronde ini.</p>'}`;
  }
  return `<div class="card"><div class="card-h"><h3>Survei Kepuasan Aplikasi</h3><span class="pill ${aktif ? 'H' : 'A'}">${aktif ? 'Aktif' : 'Nonaktif'}</span></div>
    <p class="help" style="margin-top:0">Saat aktif, Admin, Waka, Kepala Sekolah, dan guru akan melihat popup penilaian bintang satu kali per ronde (bisa ditunda dengan “Nanti saja”). Murid tidak ikut.</p>
    <div class="row" style="gap:8px;flex-wrap:wrap"><button class="btn" data-act="svToggle" data-v="${aktif ? 'N' : 'Y'}">${aktif ? 'Matikan survei' : 'Aktifkan survei'}</button>
    <button class="btn ghost" data-act="svBaru">${ic('plus')}Mulai ronde baru</button></div></div>
    <div class="card" style="margin-top:16px"><div class="card-h"><h3>Hasil ronde ini</h3><button class="btn ghost" data-act="svMuat">Muat ulang</button></div>${hasil}</div>`;
};
AFTER.survei = () => { if (!S.svh && !S.svBusy) ACT.svMuat(); };
ACT.svMuat = async () => {
  S.svBusy = true; const r = await rpc('survei.hasil', {}); S.svBusy = false;
  if (!r.ok) return toast(r.message, 'bad'); S.svh = r.data; if (S.view === 'survei') render('survei');
};
async function svAtur(p, msg) {
  const r = await rpc('survei.atur', p); if (!r.ok) return toast(r.message, 'bad');
  D.pengaturan = Object.assign({}, D.pengaturan, r.data); if (p.baru) D.survei_sudah = false;
  S.svh = null; toast(msg, 'ok'); render('survei');
}
ACT.svToggle = el => svAtur({ aktif: el.dataset.v }, el.dataset.v === 'Y' ? 'Survei diaktifkan' : 'Survei dimatikan');
ACT.svBaru = () => confirmBox('Mulai ronde baru?', 'Semua orang akan diminta mengisi lagi. Jawaban ronde sebelumnya tetap tersimpan di sheet Survei.', 'Mulai', () => svAtur({ aktif: 'Y', baru: true }, 'Ronde baru dimulai'));
ACT.svXls = async () => {
  try { await lib('xlsx'); } catch (e) { return toast(e.message, 'bad'); }
  const rows = [['Nama', 'Peran', 'Bintang', 'Pengalaman', 'Saran', 'Waktu']].concat(S.svh.rows.map(r => [r.nama, r.peran, r.bintang, r.deskripsi, r.saran, r.waktu]));
  const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows), 'Survei'); XLSX.writeFile(wb, 'Survei-Kepuasan-SIMA.xlsx');
};

