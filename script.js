/* =====================================================================
   DASHBOARD KEHADIRAN SK TAMAN BUKIT MALURI (SKTBM)
   Skop: peratusan kehadiran bulanan mengikut kelas, mengikut tahun.

   SUSUNAN FAIL
   01. SYSTEM CONFIGURATION      09. MONTHLY ANALYTICS
   02. GLOBAL VARIABLES          10. YEARLY ANALYTICS
   03. DATA MANAGEMENT           11. YEAR COMPARISON
   04. DATABASE MANAGEMENT       12. IMPORT EXCEL
   05. DASHBOARD MODULE          13. EXPORT REPORT
   06. ATTENDANCE MODULE         14. BACKUP AND RESTORE
   07. STUDENT MODULE            15. SETTINGS MODULE
   08. CLASS ANALYTICS           16. INITIALIZATION
   ===================================================================== */

(function () {
'use strict';
// Elak skrip dimuat dua kali (contoh editor dalam talian yang menyuntik script.js secara automatik)
if (window.__SKTBM_DIMUAT__) return;
window.__SKTBM_DIMUAT__ = true;

/* =====================================================================
   01. SYSTEM CONFIGURATION
   Ubah bahagian ini sahaja untuk menukar pautan data atau menambah tahun.
   ===================================================================== */
const CONFIG = {
    namaSekolah: 'Sekolah Kebangsaan Taman Bukit Maluri',
    namaRingkas: 'SKTBM',
    sasaranLalai: 95,          // digunakan jika tab TETAPAN tiada nilai sasaran
    julatAmaran: 5,            // kuning jika (sasaran - 5) <= peratus < sasaran

    // ID Google Sheet sekolah (bahagian antara /d/ dan /edit dalam pautan).
    // Sheet mesti dikongsi "Anyone with the link – Viewer".
    sheetId: '1m2MzRK9BFk1SXlkz4AUJMy4EDHcB0We-IX_AXmojpN4',

    // Tab TETAPAN ialah senarai tahun. Lajur: TAHUN, ENROLMEN, TARIKH KEMASKINI, SASARAN, (pilihan) NAMA TAB
    // TAHUN BAHARU: tambah tab bernama tahun itu (contoh 2028) + satu baris dalam TETAPAN. Kod tidak perlu diubah.
    // Tahun terbesar dalam TETAPAN = tahun semasa; tahun lain = arkib.
    tabTetapan: 'TETAPAN',

    // Tahun arkib yang disimpan sebagai fail dalam GitHub (dibaca dahulu)
    arkibFail: {
        2026: { url: 'kehadiran-2026.json' }
    },

    // Pautan "Publish to web" (ikut gid) – KEKAL walaupun nama tab ditukar. Dibaca sebelum carian nama tab.
    // Tahun baharu TIDAK perlu pautan di sini: cukup tab bernama tahun itu (contoh 2028)
    // atau tulis nama tab dalam lajur "NAMA TAB" di tab TETAPAN.
    pautanSandaran: {
        TETAPAN: 'https://docs.google.com/spreadsheets/d/e/2PACX-1vRT2Au5zqD_D8GvsP0Ouq4_rU6fUw6O8TdvV4JyAEsig9m2-yA_R0t7a2icbcRRpULn8LtgrJEC8XVX/pub?gid=1015588282&single=true&output=csv',
        2026: 'https://docs.google.com/spreadsheets/d/e/2PACX-1vRT2Au5zqD_D8GvsP0Ouq4_rU6fUw6O8TdvV4JyAEsig9m2-yA_R0t7a2icbcRRpULn8LtgrJEC8XVX/pub?gid=1851852666&single=true&output=csv',
        2027: 'https://docs.google.com/spreadsheets/d/e/2PACX-1vRT2Au5zqD_D8GvsP0Ouq4_rU6fUw6O8TdvV4JyAEsig9m2-yA_R0t7a2icbcRRpULn8LtgrJEC8XVX/pub?gid=449455668&single=true&output=csv'
    },

    // SHA-256 bagi kata laluan pentadbir (lalai: cikgu123).
    // Untuk tukar: buka https://emn178.github.io/online-tools/sha256.html, taip kata laluan baharu, salin hash ke sini.
    adminHash: '571cdaa7e9faaf8cdabf65976555feb488799088f455d1e88f3a0e1beaf5435d',

    versiSkemaBackup: 1,
    kunciStoran: 'sktbm_'
};

/* =====================================================================
   02. GLOBAL VARIABLES
   ===================================================================== */
const SENARAI_BULAN = ['Januari', 'Februari', 'Mac', 'April', 'Mei', 'Jun',
    'Julai', 'Ogos', 'September', 'Oktober', 'November', 'Disember'];

const ALIAS_BULAN = {
    Januari: ['jan', 'januari', 'january'],
    Februari: ['feb', 'februari', 'february'],
    Mac: ['mac', 'mar', 'march'],
    April: ['apr', 'april'],
    Mei: ['mei', 'may'],
    Jun: ['jun', 'june'],
    Julai: ['jul', 'julai', 'july'],
    Ogos: ['ogs', 'ogos', 'aug', 'august'],
    September: ['sep', 'sept', 'september'],
    Oktober: ['okt', 'oktober', 'oct', 'october'],
    November: ['nov', 'november'],
    Disember: ['dis', 'disember', 'dec', 'december']
};
const ALIAS_KELAS = ['kelas', 'class', 'namakelas'];

const STATE = {
    tahun: {},              // { 2026: { data:[], muat:'ok'|'kosong'|'ralat', mesej:'' } }
    senaraiTahun: [],       // dikesan daripada tab TETAPAN
    tetapan: {},            // { 2027: { enrolmen, tarikh, sasaran } }
    tahunDipilih: null,
    bulanDipilih: null,
    seksyen: 'dashboard',
    admin: false,
    sort: { col: null, asc: true },
    importSedia: null,
    dimuatPada: null,
    tv: { aktif: false, timer: null, refresh: null, indeks: 0 }
};

const CARTA = {};           // carta Chart.js yang sedang dipaparkan
const $ = (id) => document.getElementById(id);

/* =====================================================================
   03. DATA MANAGEMENT
   Penghuraian dan pembersihan data (dikongsi oleh Google Sheets, Excel, JSON, backup)
   ===================================================================== */

/** Elak kod HTML daripada nama kelas / fail import */
function esc(s) {
    return String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
}

function normalKepala(h) {
    return h == null ? '' : String(h).replace(/[^a-zA-Z0-9]/g, '').toLowerCase();
}

function normalKelas(k) {
    return String(k ?? '').trim().replace(/\s+/g, ' ').toUpperCase();
}

/** Tahun murid ditentukan oleh digit pertama nama kelas (sama seperti sistem asal) */
function tahunDariKelas(kelas) {
    const c = String(kelas).trim().charAt(0);
    return ['1', '2', '3', '4', '5', '6'].includes(c) ? 'Tahun ' + c : null;
}

function tahapDari(tahunStr) {
    if (['Tahun 1', 'Tahun 2', 'Tahun 3'].includes(tahunStr)) return 1;
    if (['Tahun 4', 'Tahun 5', 'Tahun 6'].includes(tahunStr)) return 2;
    return null;
}

/**
 * Tukar satu nilai sel kepada peratus 0–100.
 * - 0.952 (format peratus Excel) → 95.2
 * - "95,5" → 95.5 ; "95.5%" → 95.5
 * Pulangan: { nilai: number|null, sah: boolean }
 */
function parsePeratus(v) {
    if (v === null || v === undefined) return { nilai: null, sah: true };
    let n;
    let adaSimbolPeratus = false;
    if (typeof v === 'number') {
        n = v;
    } else {
        let s = String(v).trim();
        if (s === '' || s === '-' || s === '—') return { nilai: null, sah: true };
        adaSimbolPeratus = s.includes('%');
        s = s.replace(/%/g, '').replace(/\s/g, '').replace(',', '.');
        if (!/^-?\d+(\.\d+)?$/.test(s)) return { nilai: null, sah: false };
        n = parseFloat(s);
    }
    if (!isFinite(n)) return { nilai: null, sah: false };
    if (!adaSimbolPeratus && n > 0 && n <= 1) n = n * 100;
    n = Math.round(n * 100) / 100;
    if (n < 0 || n > 100) return { nilai: null, sah: false };
    return { nilai: n, sah: true };
}

/**
 * Huraikan jadual (array baris) daripada CSV / Excel kepada rekod kelas.
 * Baris yang bukan kelas (contoh PURATA, JUMLAH) diabaikan dan dilaporkan.
 */
function huraiJadual(rows) {
    const laporan = { bulanDikesan: [], diabaikan: [], berganda: [], tidakSah: [], ralat: null };
    if (!rows || rows.length < 2) { laporan.ralat = 'Fail kosong atau tiada baris data.'; return { data: [], laporan }; }

    // Cari baris kepala (dalam 10 baris pertama) yang mengandungi lajur KELAS
    let idxKepala = -1, idxKelas = -1;
    for (let r = 0; r < Math.min(10, rows.length); r++) {
        const h = (rows[r] || []).map(normalKepala);
        const i = h.findIndex(x => ALIAS_KELAS.includes(x));
        if (i !== -1) { idxKepala = r; idxKelas = i; break; }
    }
    if (idxKepala === -1) { laporan.ralat = "Lajur 'KELAS' tidak dijumpai."; return { data: [], laporan }; }

    const kepala = rows[idxKepala].map(normalKepala);
    const idxBulan = {};
    SENARAI_BULAN.forEach(b => {
        const i = kepala.findIndex(h => ALIAS_BULAN[b].includes(h));
        if (i !== -1) { idxBulan[b] = i; laporan.bulanDikesan.push(b); }
    });
    if (laporan.bulanDikesan.length === 0) { laporan.ralat = 'Tiada lajur bulan (Januari–Disember) dikesan.'; return { data: [], laporan }; }

    const data = [];
    const dilihat = new Set();
    for (let r = idxKepala + 1; r < rows.length; r++) {
        const row = rows[r];
        if (!row || row.length === 0) continue;
        const kelas = String(row[idxKelas] ?? '').trim().replace(/\s+/g, ' ');
        if (!kelas) continue;
        const tahun = tahunDariKelas(kelas);
        if (!tahun) { laporan.diabaikan.push(kelas); continue; }
        const kunci = normalKelas(kelas);
        if (dilihat.has(kunci)) { laporan.berganda.push(kelas); continue; }
        dilihat.add(kunci);

        const rec = { kelas, tahun };
        SENARAI_BULAN.forEach(b => {
            if (idxBulan[b] === undefined) return;
            const p = parsePeratus(row[idxBulan[b]]);
            if (!p.sah) laporan.tidakSah.push({ kelas, bulan: b, nilai: row[idxBulan[b]] });
            else if (p.nilai !== null) rec[b] = p.nilai;
        });
        data.push(rec);
    }
    return { data, laporan };
}

/** Bersihkan rekod daripada JSON (arkib / backup / format data-kehadiran.json asal) */
function bersihRekodJSON(arr) {
    if (!Array.isArray(arr)) return [];
    const out = [];
    const dilihat = new Set();
    arr.forEach(d => {
        if (!d || !d.kelas) return;
        const kelas = String(d.kelas).trim().replace(/\s+/g, ' ');
        const tahun = tahunDariKelas(kelas);
        if (!tahun || dilihat.has(normalKelas(kelas))) return;
        dilihat.add(normalKelas(kelas));
        const rec = { kelas, tahun };
        SENARAI_BULAN.forEach(b => {
            const p = parsePeratus(d[b]);
            if (p.sah && p.nilai !== null) rec[b] = p.nilai;
        });
        out.push(rec);
    });
    return out;
}

function susunKelas(data) {
    return [...data].sort((a, b) => a.kelas.localeCompare(b.kelas, 'ms', { numeric: true }));
}

/* =====================================================================
   04. DATABASE MANAGEMENT
   Data rasmi dibaca daripada sumber dalam CONFIG (JSON / Google Sheets).
   Tiada data kehadiran disimpan dalam pelayar (localStorage hanya untuk
   tarikh backup terakhir).
   ===================================================================== */
const STORAN = {
    get(k) { try { return JSON.parse(localStorage.getItem(CONFIG.kunciStoran + k)); } catch (e) { return null; } },
    set(k, v) { try { localStorage.setItem(CONFIG.kunciStoran + k, JSON.stringify(v)); return true; } catch (e) { return false; } }
};

/** Senarai tahun dikesan daripada tab TETAPAN (+ tahun arkib dalam fail) */
function senaraiTahun() {
    return STATE.senaraiTahun || [];
}

/** Tahun dibuka secara lalai: tahun terkini yang sudah ada sekurang-kurangnya satu bulan data */
function tahunLalai() {
    const ada = senaraiTahun().filter(t => bilBulanBerdata(dataTahun(t)) > 0);
    return ada.length ? ada[ada.length - 1] : tahunSemasa();
}

/** Tahun semasa = tahun terbesar; tahun lain dianggap arkib */
function tahunSemasa() {
    const ts = senaraiTahun();
    return ts.length ? ts[ts.length - 1] : new Date().getFullYear();
}

function isArkib(tahun) {
    return Number(tahun) !== tahunSemasa();
}

async function ambilTeks(url) {
    const res = await fetch(url, { cache: 'no-store' });
    if (!res.ok) throw new Error('HTTP ' + res.status);
    return res.text();
}

/** Pautan baca terus tab Google Sheet mengikut nama tab */
function pautanTab(namaTab) {
    return `https://docs.google.com/spreadsheets/d/${CONFIG.sheetId}/gviz/tq?tqx=out:csv&headers=1&sheet=${encodeURIComponent(namaTab)}`;
}

/** Baca satu sumber data. Pulangan: { data, label } */
async function bacaSumber(sumber) {
    if (sumber.jenis === 'inline') {
        const el = document.getElementById(sumber.url);
        if (!el) throw new Error('Data terbenam tidak dijumpai');
        const json = JSON.parse(el.textContent);
        return { data: bersihRekodJSON(Array.isArray(json) ? json : json.data), label: 'Data terbenam' };
    }
    if (sumber.jenis === 'json') {
        const json = JSON.parse(await ambilTeks(sumber.url));
        return { data: bersihRekodJSON(Array.isArray(json) ? json : json.data), label: 'Fail ' + sumber.url };
    }
    const rows = Papa.parse(await ambilTeks(sumber.url), { skipEmptyLines: true }).data;
    const h = huraiJadual(rows);
    if (h.laporan.ralat) {
        const kepala = (rows[0] || []).map(normalKepala);
        if (kepala.includes('enrolmen') || kepala.includes('sasaran')) throw new Error('sumber ini ialah tab TETAPAN, bukan tab data kelas');
        throw new Error(h.laporan.ralat);
    }
    return { data: h.data, label: sumber.label || 'Google Sheets' };
}

/** Senarai sumber bagi satu tahun, mengikut keutamaan */
function sumberTahun(tahun) {
    const senarai = [];
    const arkib = CONFIG.arkibFail[tahun];
    if (arkib && arkib.data) senarai.push({ jenis: 'inline', url: arkib.data });
    if (arkib && arkib.url) senarai.push({ jenis: 'json', url: arkib.url });
    // Tahun arkib lain: baca fail kehadiran-TAHUN.json jika telah dimuat naik ke GitHub
    else if (isArkib(tahun)) senarai.push({ jenis: 'json', url: `kehadiran-${tahun}.json`, senyap: true });
    if (CONFIG.pautanSandaran[tahun]) senarai.push({ jenis: 'csv', url: CONFIG.pautanSandaran[tahun], label: 'Google Sheets' });
    const tab = (STATE.tetapan[tahun] && STATE.tetapan[tahun].tab) || String(tahun);
    senarai.push({ jenis: 'csv', url: pautanTab(tab), label: 'Google Sheets (tab ' + tab + ')' });
    return senarai;
}

async function muatTahun(tahun) {
    const rekod = { data: [], muat: 'kosong', mesej: '', sumberLabel: '' };
    STATE.tahun[tahun] = rekod;
    let ralatTerakhir = null;
    for (const sumber of sumberTahun(tahun)) {
        try {
            const h = await bacaSumber(sumber);
            rekod.data = susunKelas(h.data);
            rekod.muat = rekod.data.length ? 'ok' : 'kosong';
            rekod.sumberLabel = h.label;
            return;
        } catch (err) {
            if (!sumber.senyap) { console.warn(`Sumber ${tahun} gagal (${sumber.jenis}):`, err); ralatTerakhir = err; }
        }
    }
    rekod.muat = 'ralat';
    rekod.mesej = `Data ${tahun} gagal dimuatkan (${ralatTerakhir ? ralatTerakhir.message : 'tiada sumber'}). Pastikan ada tab bernama "${tahun}" dalam Google Sheet.`;
}

/** Baca tab TETAPAN: senarai tahun, enrolmen, tarikh kemas kini, sasaran, nama tab */
async function muatTetapan() {
    const sumber = [CONFIG.pautanSandaran.TETAPAN, pautanTab(CONFIG.tabTetapan)].filter(Boolean);
    let rows = null, ralat = null;
    for (const url of sumber) {
        try {
            rows = Papa.parse(await ambilTeks(url), { skipEmptyLines: true }).data;
            const kepala = (rows[0] || []).map(normalKepala);
            if (!kepala.some(h => h === 'tahun' || h === 'year')) throw new Error(kepala.includes('kelas') ? 'tab ini ialah data kelas, bukan TETAPAN' : 'lajur TAHUN tiada');
            break;
        } catch (err) { ralat = err; rows = null; }
    }
    STATE.tetapan = {};
    if (rows) {
        const kepala = rows[0].map(normalKepala);
        const iT = kepala.findIndex(h => h === 'tahun' || h === 'year');
        const iE = kepala.findIndex(h => h.startsWith('enrolmen') || h.startsWith('enrollment'));
        const iD = kepala.findIndex(h => h.startsWith('tarikh'));
        const iS = kepala.findIndex(h => h.startsWith('sasaran'));
        const iN = kepala.findIndex(h => h === 'namatab' || h === 'tab');
        rows.slice(1).forEach(r => {
            const t = parseInt(r[iT], 10);
            if (!t || t < 2000 || t > 2100) return;
            const rek = { enrolmen: null, tarikh: null, sasaran: null, tab: null };
            if (iE !== -1 && String(r[iE] ?? '').trim() !== '') {
                const e = parseInt(String(r[iE]).replace(/[^0-9]/g, ''), 10);
                if (!isNaN(e)) rek.enrolmen = e;
            }
            if (iD !== -1 && r[iD]) rek.tarikh = String(r[iD]).trim();
            if (iS !== -1 && String(r[iS] ?? '').trim() !== '') {
                const p = parsePeratus(r[iS]);
                if (p.sah && p.nilai !== null) rek.sasaran = p.nilai;
            }
            if (iN !== -1 && String(r[iN] ?? '').trim() !== '') rek.tab = String(r[iN]).trim();
            STATE.tetapan[t] = rek;
        });
    } else {
        console.error('Ralat memuat tab TETAPAN', ralat);
        showToast(`Tab TETAPAN gagal dibaca (${ralat ? ralat.message : ''}). Hanya tahun yang diketahui dipaparkan.`, 'warning');
    }
    // Senarai tahun = tahun dalam TETAPAN + tahun arkib dalam fail (+ pautan sandaran jika TETAPAN gagal)
    const tahun = new Set([...Object.keys(STATE.tetapan), ...Object.keys(CONFIG.arkibFail)].map(Number));
    if (!rows) Object.keys(CONFIG.pautanSandaran).filter(k => /^\d{4}$/.test(k)).forEach(k => tahun.add(Number(k)));
    STATE.senaraiTahun = [...tahun].sort((a, b) => a - b);
}

async function muatSemuaData() {
    await muatTetapan();
    await Promise.all(senaraiTahun().map(muatTahun));
    // Google memaparkan tab pertama jika nama tab tidak wujud – kesan data yang sama dengan tahun lain
    const tanda = {};
    senaraiTahun().forEach(t => {
        const r = STATE.tahun[t];
        if (!bilBulanBerdata(r.data) || CONFIG.arkibFail[t] || CONFIG.pautanSandaran[t] || r.sumberLabel.startsWith('Fail')) return;
        const k = JSON.stringify(r.data);
        const sama = senaraiTahun().find(x => x !== t && bilBulanBerdata(STATE.tahun[x].data) && JSON.stringify(STATE.tahun[x].data) === k);
        if (sama) {
            r.data = []; r.muat = 'ralat';
            r.mesej = `Tab "${(STATE.tetapan[t] && STATE.tetapan[t].tab) || t}" tidak dijumpai dalam Google Sheet. Namakan tab tepat "${t}", atau tulis nama tab dalam lajur NAMA TAB di tab TETAPAN.`;
        }
        tanda[t] = k;
    });
    STATE.dimuatPada = new Date();
}

function dataTahun(tahun) {
    return (STATE.tahun[tahun] && STATE.tahun[tahun].data) || [];
}

function sasaranTahun(tahun) {
    const s = STATE.tetapan[tahun] && STATE.tetapan[tahun].sasaran;
    return s ?? CONFIG.sasaranLalai;
}

/** Butang "Muat Semula Data": ambil data terkini tanpa refresh halaman */
async function muatSemulaData() {
    const btn = $('btnMuatSemula');
    btn.disabled = true;
    btn.textContent = '⏳ Memuat...';
    await muatSemuaData();
    isiPilihanTahun();
    if (!senaraiTahun().includes(STATE.tahunDipilih)) { STATE.tahunDipilih = tahunLalai(); tetapkanBulanLalai(); }
    $('yearSelect').value = STATE.tahunDipilih;
    renderSemula();
    btn.disabled = false;
    btn.textContent = '🔄 Muat Semula Data';
    const gagal = senaraiTahun().filter(t => STATE.tahun[t].muat === 'ralat');
    showToast(gagal.length ? `Data ${gagal.join(', ')} gagal dimuatkan.` : 'Data terkini telah dimuatkan.', gagal.length ? 'danger' : 'success');
}

/* =====================================================================
   05. DASHBOARD MODULE
   ===================================================================== */
function showToast(mesej, jenis = 'success') {
    const t = document.createElement('div');
    t.className = 'toast toast-' + jenis;
    t.textContent = mesej;
    $('toast-container').appendChild(t);
    requestAnimationFrame(() => t.classList.add('show'));
    setTimeout(() => { t.classList.remove('show'); setTimeout(() => t.remove(), 300); }, 4500);
}

/** Modal pengesahan. Pulangan Promise<boolean> */
function sahkan(tajuk, htmlBadan, labelYa = 'Teruskan') {
    return new Promise(resolve => {
        $('confirmTitle').textContent = tajuk;
        $('confirmBody').innerHTML = htmlBadan;
        $('btnConfirmYa').textContent = labelYa;
        $('confirmModal').hidden = false;
        const tutup = (hasil) => {
            $('confirmModal').hidden = true;
            $('btnConfirmYa').onclick = null;
            $('btnConfirmTidak').onclick = null;
            resolve(hasil);
        };
        $('btnConfirmYa').onclick = () => tutup(true);
        $('btnConfirmTidak').onclick = () => tutup(false);
    });
}

function updateTime() {
    const now = new Date();
    $('currentDate').textContent = now.toLocaleDateString('ms-MY', { weekday: 'long', year: 'numeric', month: 'long', day: 'numeric' });
}

function fmt(n) { return n === null || n === undefined ? '-' : n.toFixed(2) + '%'; }
function fmtBeza(n) {
    if (n === null || n === undefined) return '-';
    const tanda = n > 0 ? '▲ +' : n < 0 ? '▼ ' : '';
    return `<span class="${n > 0 ? 'up' : n < 0 ? 'down' : ''}">${tanda}${n.toFixed(2)}</span>`;
}

/** Kelas warna mengikut sasaran tahun (asal: >=95 hijau, >=90 oren, <90 merah) */
function kelasStatus(peratus, tahun) {
    if (peratus === null || peratus === undefined) return 'badge-null';
    const s = sasaranTahun(tahun);
    if (peratus >= s) return 'badge-success';
    if (peratus >= s - CONFIG.julatAmaran) return 'badge-warning';
    return 'badge-danger';
}
function lencana(peratus, tahun, kecil = false) {
    if (peratus === null || peratus === undefined) return `<span class="badge badge-null${kecil ? ' cell-sm' : ''}">${kecil ? '—' : 'BELUM ADA DATA'}</span>`;
    return `<span class="badge ${kelasStatus(peratus, tahun)}${kecil ? ' cell-sm' : ''}">${peratus.toFixed(2)}%</span>`;
}

/**
 * Plugin Chart.js: garis menegak (graf bar mendatar) untuk purata & sasaran.
 * Guna: options.plugins.garisRujukan = [{ nilai, label, warna, putus }]
 */
const PLUGIN_GARIS = {
    id: 'garisRujukan',
    afterDatasetsDraw(chart, args, opts) {
        const garis = Array.isArray(opts) ? opts : (opts && opts.garis) || [];
        const x = chart.scales.x, area = chart.chartArea, ctx = chart.ctx;
        garis.forEach((g, i) => {
            if (g.nilai === null || g.nilai === undefined || g.nilai < x.min || g.nilai > x.max) return;
            const px = x.getPixelForValue(g.nilai);
            ctx.save();
            ctx.strokeStyle = g.warna; ctx.lineWidth = 2; ctx.setLineDash(g.putus || [6, 4]);
            ctx.beginPath(); ctx.moveTo(px, area.top); ctx.lineTo(px, area.bottom); ctx.stroke();
            ctx.setLineDash([]);
            ctx.font = 'bold 11px Inter, Segoe UI, Arial'; ctx.fillStyle = g.warna;
            ctx.textAlign = px > area.right - 90 ? 'right' : 'left';
            ctx.fillText(g.label, px + (ctx.textAlign === 'right' ? -5 : 5), area.top - 8 - i * 14);
            ctx.restore();
        });
    }
};

const WARNA_BAR = { 'badge-success': '#22c55e', 'badge-warning': '#fbbf24', 'badge-danger': '#f87171' };

function garisBar(purataNilai, tahun) {
    return { garis: [
        { nilai: purataNilai, label: purataNilai === null ? '' : `Purata ${purataNilai.toFixed(2)}%`, warna: '#f97316', putus: [3, 4] },
        { nilai: sasaranTahun(tahun), label: `Sasaran ${sasaranTahun(tahun)}%`, warna: '#16a34a' }
    ] };
}

function binaCarta(id, config) {
    if (typeof Chart === 'undefined') return;
    if (CARTA[id]) CARTA[id].destroy();
    const el = $(id);
    if (!el) return;
    CARTA[id] = new Chart(el.getContext('2d'), config);
}

/** Paksi-Y yang memaparkan perbezaan 85–100% dengan jelas, tetapi tidak memotong nilai rendah */
function skalaY(nilai) {
    const sah = nilai.filter(v => v !== null && v !== undefined);
    const min = sah.length ? Math.min(...sah) : 80;
    return { min: Math.max(0, Math.floor((Math.min(min, 85) - 5) / 5) * 5), max: 100, title: { display: true, text: 'Peratus (%)' } };
}

/** Garis mendatar purata tahun (nilai sama seperti kad purata – formula asal) */
function datasetPurata(p, label, warna = '#f97316') {
    return {
        label: p === null ? label : `${label}: ${p.toFixed(2)}%`,
        data: SENARAI_BULAN.map(() => p),
        borderColor: warna, borderDash: [2, 4], borderWidth: 2, pointRadius: 0, fill: false
    };
}

function datasetSasaran(tahun, panjang) {
    return {
        label: `Sasaran ${sasaranTahun(tahun)}%`,
        data: Array(panjang).fill(sasaranTahun(tahun)),
        borderColor: '#16a34a', borderDash: [6, 6], borderWidth: 2, pointRadius: 0, fill: false
    };
}

function renderBanner() {
    const b = $('statusBanner');
    const t = STATE.tahunDipilih;
    const rek = STATE.tahun[t] || {};
    let html = '', kelas = '';
    if (rek.muat === 'ralat') {
        kelas = 'danger'; html = '❌ ' + esc(rek.mesej);
    } else if (!bilBulanBerdata(dataTahun(t))) {
        const lain = tahunLalai();
        kelas = 'warn';
        html = `ℹ️ Data kehadiran belum wujud.` +
            (lain !== t ? ` <button type="button" class="btn btn-sm btn-secondary" data-act="tukar-tahun" data-tahun="${lain}">Lihat ${lain}</button>` : '');
    }
    b.className = 'status-banner ' + kelas;
    b.innerHTML = html;
    b.hidden = !html;
    $('footerSumber').textContent = STATE.dimuatPada ? STATE.dimuatPada.toLocaleString('ms-MY', { day: 'numeric', month: 'short', year: 'numeric', hour: '2-digit', minute: '2-digit' }) : '-';
}

function renderDashboard() {
    const t = STATE.tahunDipilih, b = STATE.bulanDipilih;
    const data = dataTahun(t);

    // Enrolmen terkini (maklumat sahaja, tidak digunakan dalam pengiraan)
    const tet = STATE.tetapan[t] || {};
    $('kpiEnrolmen').textContent = tet.enrolmen != null ? tet.enrolmen.toLocaleString('ms-MY') + ' murid' : 'Belum diisi';
    $('kpiEnrolmenTarikh').textContent = tet.tarikh ? 'Dikemas kini: ' + tet.tarikh : 'Isi dalam tab TETAPAN Google Sheet';

    // KPI bulan (formula asal)
    const sah = kelasSahBulan(data, b);
    const pur = purata(sah.map(x => x.peratus));
    $('kpiPurata').textContent = pur === null ? 'BELUM ADA DATA' : fmt(pur);
    $('kpiPurataSub').textContent = sah.length ? `${sah.length} kelas direkodkan` : 'Tiada rekod bagi bulan ini';
    const { tertinggi, terendah } = tertinggiTerendah(sah);
    $('kpiTertinggi').textContent = tertinggi ? `${tertinggi.kelas} (${tertinggi.peratus.toFixed(2)}%)` : 'Tiada Rekod';
    $('kpiTerendah').textContent = terendah ? `${terendah.kelas} (${terendah.peratus.toFixed(2)}%)` : 'Tiada Rekod';

    renderSasaranYTD();
    renderTrendChart();
    renderRanking(sah);
    renderPerubahan();
    renderJadualKelas();
}

/** Kelas paling meningkat / menurun berbanding bulan sebelumnya (mata peratusan) */
function renderPerubahan() {
    const t = STATE.tahunDipilih, b = STATE.bulanDipilih;
    const i = SENARAI_BULAN.indexOf(b);
    const lepas = i > 0 ? SENARAI_BULAN[i - 1] : null;
    $('perubahanLabel').textContent = lepas ? `${lepas} → ${b}` : b;
    const data = dataTahun(t);
    const beza = lepas ? data.map(d => ({ kelas: d.kelas, kini: nilai(d, b), dulu: nilai(d, lepas) }))
        .filter(x => x.kini !== null && x.dulu !== null).map(x => ({ ...x, beza: x.kini - x.dulu })) : [];
    const kosong = (m) => `<div class="ranking-empty">${m}</div>`;
    if (!lepas) { $('senaraiNaik').innerHTML = kosong('Tiada bulan sebelum Januari.'); $('senaraiTurun').innerHTML = ''; return; }
    if (!beza.length) { $('senaraiNaik').innerHTML = kosong(`Perlu data ${lepas} dan ${b}.`); $('senaraiTurun').innerHTML = ''; return; }
    const item = (x) => `<div class="ranking-item"><span class="rank-info">${esc(x.kelas)} <span class="muted small">${x.dulu.toFixed(2)}% → ${x.kini.toFixed(2)}%</span></span><span>${fmtBeza(x.beza)}</span></div>`;
    const naik = beza.filter(x => x.beza > 0).sort((p, q) => q.beza - p.beza).slice(0, 3);
    const turun = beza.filter(x => x.beza < 0).sort((p, q) => p.beza - q.beza).slice(0, 3);
    $('senaraiNaik').innerHTML = naik.length ? naik.map(item).join('') : kosong('Tiada kelas meningkat.');
    $('senaraiTurun').innerHTML = turun.length ? turun.map(item).join('') : kosong('Tiada kelas menurun.');
}

/* ---------- Paparan Penuh: skrin penuh tanpa sidebar (sesuai untuk TV / projektor) ---------- */
const PENUH_SEKSYEN = ['dashboard', 'kelas', 'bulanan', 'tahunan', 'banding'];
const PENUH_REFRESH_MS = 10 * 60 * 1000;  // muat semula data setiap 10 minit

function mulaModTV() {
    STATE.tv.aktif = true;
    document.body.classList.add('tv-mode');
    if (document.documentElement.requestFullscreen) document.documentElement.requestFullscreen().catch(() => {});
    STATE.tv.refresh = setInterval(async () => { await muatSemuaData(); isiPilihanTahun(); renderSemula(); }, PENUH_REFRESH_MS);
    renderSeksyen();   // lukis semula carta mengikut saiz skrin penuh
    showToast('Paparan Penuh aktif. Anak panah ← → untuk tukar halaman, Esc untuk keluar.', 'success');
}

function hentiModTV() {
    if (!STATE.tv.aktif) return;
    STATE.tv.aktif = false;
    clearInterval(STATE.tv.refresh);
    document.body.classList.remove('tv-mode');
    if (document.fullscreenElement && document.exitFullscreen) document.exitFullscreen().catch(() => {});
    renderSeksyen();
}

function tukarHalamanPenuh(arah) {
    const i = Math.max(0, PENUH_SEKSYEN.indexOf(STATE.seksyen));
    tukarSeksyen(PENUH_SEKSYEN[(i + arah + PENUH_SEKSYEN.length) % PENUH_SEKSYEN.length]);
}

function renderSasaranYTD() {
    const t = STATE.tahunDipilih;
    const data = dataTahun(t);
    const idx = bulanTerkiniIndex(data);
    const sasaran = sasaranTahun(t);
    $('ytdYearLabel').textContent = t;
    const st = $('statusSasaran');

    if (idx === -1) {
        $('labelBulanTerkini').textContent = '-';
        $('ytdCenter').textContent = '-';
        $('ytdMonthsInfo').textContent = 'Belum ada data bagi tahun ini';
        st.className = 'target-status st-null';
        st.innerHTML = `<div class="ts-label">Sasaran ${t}</div><div class="ts-value">🎯 ${sasaran}%</div><div class="ts-note">Belum ada data</div>`;
        if (CARTA.ytdChart) { CARTA.ytdChart.destroy(); delete CARTA.ytdChart; }
        return;
    }
    const ytd = purataYTD(data, idx);
    $('labelBulanTerkini').textContent = SENARAI_BULAN[idx];
    $('ytdCenter').textContent = ytd.toFixed(2) + '%';
    $('ytdMonthsInfo').textContent = `${bilBulanBerdata(data)} daripada 12 bulan direkodkan`;

    let cls, nota, warna;
    if (ytd >= sasaran) { cls = 'st-success'; nota = 'Sasaran tercapai'; warna = '#16a34a'; }
    else if (ytd >= sasaran - CONFIG.julatAmaran) { cls = 'st-warning'; nota = `Kurang ${(sasaran - ytd).toFixed(2)} mata daripada sasaran`; warna = '#d97706'; }
    else { cls = 'st-danger'; nota = `Kurang ${(sasaran - ytd).toFixed(2)} mata daripada sasaran`; warna = '#dc2626'; }
    st.className = 'target-status ' + cls;
    st.innerHTML = `<div class="ts-label">Sasaran ${t}</div><div class="ts-value">🎯 ${sasaran}%</div><div class="ts-note">${nota}</div>`;

    binaCarta('ytdChart', {
        type: 'doughnut',
        data: { labels: ['Purata', 'Baki'], datasets: [{ data: [ytd, Math.max(0, 100 - ytd)], backgroundColor: [warna, '#e2e8f0'], borderWidth: 0 }] },
        options: { responsive: true, maintainAspectRatio: false, cutout: '78%', plugins: { legend: { display: false }, tooltip: { enabled: false } } }
    });
}

function renderTrendChart() {
    const t = STATE.tahunDipilih;
    const data = dataTahun(t);
    const pilih = $('classTrendSelect').value || 'Semua';
    let siri, label;
    if (pilih === 'Semua') {
        siri = SENARAI_BULAN.map(b => purataBulan(data, b));
        label = 'Purata sekolah (%)';
    } else {
        const rec = data.find(d => d.kelas === pilih);
        siri = SENARAI_BULAN.map(b => rec ? nilai(rec, b) : null);
        label = `Kelas ${pilih} (%)`;
    }
    $('trendYearLabel').textContent = '· ' + t;
    binaCarta('trendChart', {
        type: 'line',
        data: {
            labels: SENARAI_BULAN,
            datasets: [{
                label, data: siri, borderColor: '#2563eb', backgroundColor: 'rgba(37,99,235,0.1)', borderWidth: 3,
                pointBackgroundColor: '#1e40af', pointBorderColor: '#fff', pointBorderWidth: 2, pointRadius: 5,
                fill: true, tension: 0.3, spanGaps: false
            }, pilih === 'Semua' ? datasetPurata(purataYTD(data), `Purata ${t}`) : datasetPurata(purataTahunKelas(data.find(d => d.kelas === pilih)), `Purata ${pilih}`), datasetSasaran(t, 12)]
        },
        options: {
            responsive: true, maintainAspectRatio: false,
            scales: { y: skalaY(siri) },
            plugins: { legend: { position: 'bottom' }, tooltip: { callbacks: { label: c => `${c.dataset.label}: ${c.parsed.y.toFixed(2)}%` } } }
        }
    });
}

function renderRanking(sah) {
    const pingat = ['🥇', '🥈', '🥉'];
    [[1, 'rankingTahap1'], [2, 'rankingTahap2']].forEach(([tahap, id]) => {
        const el = $(id);
        if (!sah.length) { el.innerHTML = '<div class="ranking-empty">Belum ada data bagi bulan ini.</div>'; return; }
        const top = sah.filter(d => tahapDari(d.tahun) === tahap).sort((a, b) => b.peratus - a.peratus).slice(0, 3);
        el.innerHTML = top.length ? top.map((d, i) => `
            <div class="ranking-item rank-${i + 1}">
                <div class="rank-info"><span class="rank-badge">${pingat[i]}</span><span>${esc(d.kelas)}</span></div>
                <span class="rank-percentage">${d.peratus.toFixed(2)}%</span>
            </div>`).join('') : `<div class="ranking-empty">Tiada rekod bagi Tahap ${tahap}.</div>`;
    });
}

function renderJadualKelas() {
    const t = STATE.tahunDipilih;
    const cari = $('searchInput').value.trim().toLowerCase();
    let rows = kelasSahBulan(dataTahun(t), STATE.bulanDipilih).filter(d => d.kelas.toLowerCase().includes(cari));
    const { col, asc } = STATE.sort;
    if (col) {
        rows.sort((a, b) => {
            const va = a[col], vb = b[col];
            const r = typeof va === 'number' ? va - vb : String(va).localeCompare(String(vb), 'ms', { numeric: true });
            return asc ? r : -r;
        });
    }
    $('tableBody').innerHTML = rows.length ? rows.map(r => `
        <tr><td><strong>${esc(r.kelas)}</strong></td><td>${r.tahun}</td><td>${lencana(r.peratus, t)}</td></tr>`).join('')
        : `<tr class="row-empty"><td colspan="3" style="text-align:center">${cari ? 'Tiada kelas sepadan dengan carian.' : 'BELUM ADA DATA bagi bulan ini.'}</td></tr>`;
    document.querySelectorAll('#kelasTable th').forEach(th => {
        th.classList.remove('sort-asc', 'sort-desc');
        if (th.dataset.col === col) th.classList.add(asc ? 'sort-asc' : 'sort-desc');
    });
}

/* =====================================================================
   06. ATTENDANCE MODULE
   Formula pengiraan – dikekalkan sama seperti sistem asal.
   ===================================================================== */
function nilai(rec, bulan) {
    const v = rec ? rec[bulan] : null;
    return v === undefined || v === null || v === '' || isNaN(v) ? null : Number(v);
}

function purata(arr) {
    const sah = arr.filter(v => v !== null && v !== undefined && !isNaN(v));
    return sah.length ? sah.reduce((a, b) => a + b, 0) / sah.length : null;
}

/** Kelas yang ada nilai bagi bulan tertentu */
function kelasSahBulan(data, bulan) {
    return data.filter(d => nilai(d, bulan) !== null).map(d => ({ kelas: d.kelas, tahun: d.tahun, peratus: nilai(d, bulan) }));
}

/** Purata biasa kelas bagi satu bulan (tidak berwajaran – formula asal) */
function purataBulan(data, bulan, tapis = null) {
    return purata(data.filter(d => !tapis || tapis(d)).map(d => nilai(d, bulan)));
}

/** Tertinggi/terendah: jika seri, kelas pertama dikekalkan (formula asal) */
function tertinggiTerendah(sah) {
    let tertinggi = null, terendah = null;
    sah.forEach(d => {
        if (!tertinggi || d.peratus > tertinggi.peratus) tertinggi = d;
        if (!terendah || d.peratus < terendah.peratus) terendah = d;
    });
    return { tertinggi, terendah };
}

function bulanTerkiniIndex(data) {
    let idx = -1;
    SENARAI_BULAN.forEach((b, i) => { if (data.some(d => nilai(d, b) !== null)) idx = i; });
    return idx;
}

function bilBulanBerdata(data) {
    return SENARAI_BULAN.filter(b => data.some(d => nilai(d, b) !== null)).length;
}

/** YTD: purata semua nilai kelas-bulan dari Januari hingga bulan terkini (formula asal) */
function purataYTD(data, hinggaIndex = null) {
    const idx = hinggaIndex === null ? bulanTerkiniIndex(data) : hinggaIndex;
    if (idx < 0) return null;
    const semua = [];
    data.forEach(d => { for (let i = 0; i <= idx; i++) { const v = nilai(d, SENARAI_BULAN[i]); if (v !== null) semua.push(v); } });
    return purata(semua);
}

/** Purata YTD bagi bulan tertentu sahaja (untuk perbandingan bulan sepadan) */
function purataBulanTertentu(data, bulanList, tapis = null) {
    const semua = [];
    data.filter(d => !tapis || tapis(d)).forEach(d => bulanList.forEach(b => { const v = nilai(d, b); if (v !== null) semua.push(v); }));
    return purata(semua);
}

function purataTahunKelas(rec) {
    return purata(SENARAI_BULAN.map(b => nilai(rec, b)));
}

function purataTahap(data, tahap, bulanList = SENARAI_BULAN) {
    return purataBulanTertentu(data, bulanList, d => tahapDari(d.tahun) === tahap);
}

/* =====================================================================
   07. STUDENT MODULE
   Di luar skop (keputusan sekolah): dashboard ini menganalisis peratusan
   kehadiran bulanan mengikut kelas sahaja. Enrolmen terkini dipaparkan
   sebagai maklumat dalam DASHBOARD MODULE.
   ===================================================================== */

/* =====================================================================
   08. CLASS ANALYTICS
   ===================================================================== */
function renderAnalisisKelas() {
    const t = STATE.tahunDipilih, b = STATE.bulanDipilih;
    const data = dataTahun(t);
    const sah = kelasSahBulan(data, b).sort((x, y) => y.peratus - x.peratus);
    const sasaran = sasaranTahun(t);
    const p1 = purataBulan(data, b, d => tahapDari(d.tahun) === 1);
    const p2 = purataBulan(data, b, d => tahapDari(d.tahun) === 2);
    const capai = sah.filter(d => d.peratus >= sasaran).length;
    const perhatian = sah.filter(d => d.peratus < sasaran - CONFIG.julatAmaran);

    $('kelasKpi').innerHTML = [
        ['blue', 'Purata Tahap 1', fmt(p1), '1️⃣'],
        ['blue', 'Purata Tahap 2', fmt(p2), '2️⃣'],
        ['green', `Kelas ≥ ${sasaran}%`, sah.length ? `${capai} / ${sah.length}` : '-', '✅'],
        ['red', 'Perlu Perhatian', sah.length ? String(perhatian.length) : '-', '⚠️']
    ].map(([c, h, v, i]) => `<div class="kpi-card ${c}"><div class="kpi-info"><h3>${h}</h3><div class="value">${v}</div></div><div class="kpi-icon">${i}</div></div>`).join('');

    binaCarta('kelasBarChart', {
        type: 'bar',
        data: {
            labels: sah.map(d => d.kelas),
            datasets: [{ label: `Peratus ${b} ${t}`, data: sah.map(d => d.peratus), backgroundColor: sah.map(d => WARNA_BAR[kelasStatus(d.peratus, t)]), borderRadius: 4 }]
        },
        options: {
            indexAxis: 'y', responsive: true, maintainAspectRatio: false, layout: { padding: { top: 34 } },
            scales: { x: { ...skalaY(sah.map(d => d.peratus)) } },
            plugins: { legend: { display: false }, tooltip: { callbacks: { label: c => c.parsed.x.toFixed(2) + '%' } }, garisRujukan: garisBar(purata(sah.map(d => d.peratus)), t) }
        },
        plugins: [PLUGIN_GARIS]
    });

    $('kelasRankTable').innerHTML = `<thead><tr><th>#</th><th>Kelas</th><th>Tahap</th><th>${b}</th><th>Purata Tahun</th></tr></thead><tbody>` +
        (sah.length ? sah.map((d, i) => {
            const rec = data.find(x => x.kelas === d.kelas);
            return `<tr><td>${i + 1}</td><td><strong>${esc(d.kelas)}</strong></td><td>Tahap ${tahapDari(d.tahun)}</td><td>${lencana(d.peratus, t)}</td><td class="num">${fmt(purataTahunKelas(rec))}</td></tr>`;
        }).join('') : '<tr class="row-empty"><td colspan="5">BELUM ADA DATA bagi bulan ini.</td></tr>') + '</tbody>';

    $('perhatianNota').textContent = `Kelas di bawah ${sasaran - CONFIG.julatAmaran}% bagi ${b} ${t}.`;
    $('kelasPerhatian').innerHTML = !sah.length ? '<p class="muted">BELUM ADA DATA.</p>' :
        perhatian.length ? perhatian.map(d => `<div class="ranking-item"><span class="rank-info">⚠️ ${esc(d.kelas)}</span><span>${lencana(d.peratus, t)}</span></div>`).join('')
            : '<p class="muted">Tiada kelas dalam kategori ini. 👍</p>';
    $('kelasPerhatian').classList.add('ranking-list');

    const yb = SENARAI_BULAN.filter(x => data.some(d => nilai(d, x) !== null));
    $('tahapTable').innerHTML = `<thead><tr><th></th><th>${b}</th><th>Purata Tahun</th></tr></thead><tbody>
        <tr><td>Tahap 1 (Tahun 1–3)</td><td>${lencana(p1, t)}</td><td class="num">${fmt(purataTahap(data, 1, yb))}</td></tr>
        <tr><td>Tahap 2 (Tahun 4–6)</td><td>${lencana(p2, t)}</td><td class="num">${fmt(purataTahap(data, 2, yb))}</td></tr>
        <tr class="row-total"><td>Beza (T1 − T2)</td><td>${p1 !== null && p2 !== null ? fmtBeza(p1 - p2) : '-'}</td><td>${(() => { const a = purataTahap(data, 1, yb), c = purataTahap(data, 2, yb); return a !== null && c !== null ? fmtBeza(a - c) : '-'; })()}</td></tr>
    </tbody>`;

    renderKelasTrend();
}

function renderKelasTrend() {
    const t = STATE.tahunDipilih;
    const data = dataTahun(t);
    const k = $('kelasTrendSelect').value;
    const rec = data.find(d => d.kelas === k);
    const siri = SENARAI_BULAN.map(b => rec ? nilai(rec, b) : null);
    const sekolah = SENARAI_BULAN.map(b => purataBulan(data, b));
    binaCarta('kelasTrendChart', {
        type: 'line',
        data: {
            labels: SENARAI_BULAN, datasets: [
                { label: rec ? `Kelas ${k}` : 'Tiada kelas', data: siri, borderColor: '#2563eb', backgroundColor: '#2563eb', borderWidth: 3, tension: 0.3, pointRadius: 4 },
                { label: 'Purata sekolah', data: sekolah, borderColor: '#94a3b8', backgroundColor: '#94a3b8', borderWidth: 2, tension: 0.3, pointRadius: 2 },
                datasetPurata(rec ? purataTahunKelas(rec) : null, rec ? `Purata ${k}` : 'Purata'),
                datasetSasaran(t, 12)
            ]
        },
        options: { responsive: true, maintainAspectRatio: false, scales: { y: skalaY([...siri, ...sekolah]) }, plugins: { legend: { position: 'bottom' } } }
    });
}

/* =====================================================================
   09. MONTHLY ANALYTICS
   ===================================================================== */
function ringkasanBulanan(data) {
    return SENARAI_BULAN.map(b => {
        const sah = kelasSahBulan(data, b);
        const { tertinggi, terendah } = tertinggiTerendah(sah);
        return {
            bulan: b, bil: sah.length,
            sekolah: purata(sah.map(d => d.peratus)),
            t1: purataBulan(data, b, d => tahapDari(d.tahun) === 1),
            t2: purataBulan(data, b, d => tahapDari(d.tahun) === 2),
            tertinggi, terendah
        };
    });
}

function renderAnalisisBulanan() {
    const t = STATE.tahunDipilih;
    const data = dataTahun(t);
    const rs = ringkasanBulanan(data);

    binaCarta('bulananChart', {
        type: 'line',
        data: {
            labels: SENARAI_BULAN, datasets: [
                { label: 'Sekolah', data: rs.map(r => r.sekolah), borderColor: '#2563eb', backgroundColor: '#2563eb', borderWidth: 3, tension: 0.3 },
                { label: 'Tahap 1', data: rs.map(r => r.t1), borderColor: '#f59e0b', backgroundColor: '#f59e0b', borderWidth: 2, tension: 0.3 },
                { label: 'Tahap 2', data: rs.map(r => r.t2), borderColor: '#7c3aed', backgroundColor: '#7c3aed', borderWidth: 2, tension: 0.3 },
                datasetPurata(purataYTD(data), `Purata ${t}`),
                datasetSasaran(t, 12)
            ]
        },
        options: { responsive: true, maintainAspectRatio: false, scales: { y: skalaY(rs.flatMap(r => [r.sekolah, r.t1, r.t2])) }, plugins: { legend: { position: 'bottom' } } }
    });

    const sebelum = [];
    $('bulananTable').innerHTML = `<thead><tr><th>Bulan</th><th>Purata Sekolah</th><th>Berbanding Bulan Lepas</th><th>Tahap 1</th><th>Tahap 2</th><th>Kelas Tertinggi</th><th>Kelas Terendah</th><th>Kelas Direkod</th></tr></thead><tbody>` +
        rs.map(r => {
            if (r.sekolah === null) return `<tr class="row-empty"><td>${r.bulan}</td><td colspan="7">BELUM ADA DATA</td></tr>`;
            const lepas = sebelum.length ? sebelum[sebelum.length - 1] : null;
            sebelum.push(r.sekolah);
            return `<tr><td><strong>${r.bulan}</strong></td><td>${lencana(r.sekolah, t)}</td><td>${lepas !== null ? fmtBeza(r.sekolah - lepas) : '-'}</td>
                <td class="num">${fmt(r.t1)}</td><td class="num">${fmt(r.t2)}</td>
                <td>${esc(r.tertinggi.kelas)} (${r.tertinggi.peratus.toFixed(2)}%)</td><td>${esc(r.terendah.kelas)} (${r.terendah.peratus.toFixed(2)}%)</td>
                <td class="num">${r.bil} / ${data.length}</td></tr>`;
        }).join('') + '</tbody>';

    const singkat = SENARAI_BULAN.map(b => b.substring(0, 3));
    $('matrixTable').innerHTML = `<thead><tr><th>Kelas</th>${singkat.map(s => `<th>${s}</th>`).join('')}<th>Purata</th></tr></thead><tbody>` +
        (data.length ? data.map(d => `<tr><td>${esc(d.kelas)}</td>${SENARAI_BULAN.map(b => `<td>${lencana(nilai(d, b), t, true)}</td>`).join('')}<td class="num"><strong>${fmt(purataTahunKelas(d))}</strong></td></tr>`).join('')
            + `<tr class="row-total"><td>SEKOLAH</td>${rs.map(r => `<td>${r.sekolah === null ? '—' : r.sekolah.toFixed(2)}</td>`).join('')}<td>${fmt(purataYTD(data))}</td></tr>`
            : `<tr class="row-empty"><td colspan="14">BELUM ADA DATA bagi tahun ${t}.</td></tr>`) + '</tbody>';
}

/* =====================================================================
   10. YEARLY ANALYTICS
   ===================================================================== */
function analisisTahunan(t) {
    const data = dataTahun(t);
    const rs = ringkasanBulanan(data);
    const berdata = rs.filter(r => r.sekolah !== null);
    const bulanList = berdata.map(r => r.bulan);
    const kelas = data.map(d => ({ kelas: d.kelas, tahun: d.tahun, purata: purataTahunKelas(d), bil: SENARAI_BULAN.filter(b => nilai(d, b) !== null).length }))
        .filter(k => k.purata !== null).sort((a, b) => b.purata - a.purata);
    const terbaik = berdata.length ? berdata.reduce((a, b) => (b.sekolah > a.sekolah ? b : a)) : null;
    const terendah = berdata.length ? berdata.reduce((a, b) => (b.sekolah < a.sekolah ? b : a)) : null;
    return {
        data, rs, berdata, kelas, terbaik, terendah,
        ytd: purataYTD(data),
        t1: purataTahap(data, 1, bulanList), t2: purataTahap(data, 2, bulanList),
        sasaran: sasaranTahun(t)
    };
}

function renderAnalisisTahunan() {
    const t = STATE.tahunDipilih;
    const a = analisisTahunan(t);
    $('tahunanNota').textContent = `${a.berdata.length} daripada 12 bulan mempunyai data. Purata tahunan = purata semua nilai kelas bagi bulan yang direkod (formula asal sistem).`;

    const status = a.ytd === null ? 'Belum ada data' : a.ytd >= a.sasaran ? 'Tercapai' : `Belum tercapai (−${(a.sasaran - a.ytd).toFixed(2)})`;
    $('tahunanKpi').innerHTML = [
        ['orange', `Purata Sekolah ${t}`, fmt(a.ytd), '📈'],
        [a.ytd !== null && a.ytd >= a.sasaran ? 'green' : 'red', `Sasaran ${a.sasaran}%`, status, '🎯'],
        ['blue', 'Purata Tahap 1', fmt(a.t1), '1️⃣'],
        ['blue', 'Purata Tahap 2', fmt(a.t2), '2️⃣'],
        ['green', 'Bulan Terbaik', a.terbaik ? `${a.terbaik.bulan} (${a.terbaik.sekolah.toFixed(2)}%)` : '-', '⬆️'],
        ['red', 'Bulan Terendah', a.terendah ? `${a.terendah.bulan} (${a.terendah.sekolah.toFixed(2)}%)` : '-', '⬇️']
    ].map(([c, h, v, i]) => `<div class="kpi-card ${c}"><div class="kpi-info"><h3>${h}</h3><div class="value">${v}</div></div><div class="kpi-icon">${i}</div></div>`).join('');

    if (a.ytd === null) {
        $('tahunanRingkasan').innerHTML = `<p class="muted">BELUM ADA DATA bagi tahun ${t}.</p>`;
    } else {
        const capai = a.kelas.filter(k => k.purata >= a.sasaran);
        const lebihTahap = a.t1 !== null && a.t2 !== null ? (a.t1 > a.t2 ? 'Tahap 1' : 'Tahap 2') : null;
        $('tahunanRingkasan').innerHTML = `
            <p>Purata kehadiran ${esc(CONFIG.namaSekolah)} bagi tahun ${t} (${a.berdata.length} bulan direkod) ialah <strong>${fmt(a.ytd)}</strong>,
            ${a.ytd >= a.sasaran ? 'mencapai' : `<strong>${(a.sasaran - a.ytd).toFixed(2)} mata peratusan di bawah</strong>`} sasaran ${a.sasaran}%.</p>
            <p>${capai.length} daripada ${a.kelas.length} kelas mencapai sasaran. Kelas terbaik ialah <strong>${esc(a.kelas[0].kelas)}</strong> (${fmt(a.kelas[0].purata)})
            dan kelas terendah ialah <strong>${esc(a.kelas[a.kelas.length - 1].kelas)}</strong> (${fmt(a.kelas[a.kelas.length - 1].purata)}).</p>
            <p>Kehadiran tertinggi pada bulan ${a.terbaik.bulan} (${fmt(a.terbaik.sekolah)}) dan terendah pada bulan ${a.terendah.bulan} (${fmt(a.terendah.sekolah)}).
            ${lebihTahap ? `${lebihTahap} mencatat purata lebih tinggi (Tahap 1: ${fmt(a.t1)}, Tahap 2: ${fmt(a.t2)}).` : ''}</p>`;
    }

    binaCarta('tahunanBarChart', {
        type: 'bar',
        data: { labels: a.kelas.map(k => k.kelas), datasets: [{ label: 'Purata tahunan', data: a.kelas.map(k => k.purata), backgroundColor: a.kelas.map(k => WARNA_BAR[kelasStatus(k.purata, t)]), borderRadius: 4 }] },
        options: { indexAxis: 'y', responsive: true, maintainAspectRatio: false, layout: { padding: { top: 34 } }, scales: { x: skalaY(a.kelas.map(k => k.purata)) }, plugins: { legend: { display: false }, tooltip: { callbacks: { label: c => c.parsed.x.toFixed(2) + '%' } }, garisRujukan: garisBar(a.ytd, t) } },
        plugins: [PLUGIN_GARIS]
    });

    $('tahunanRankTable').innerHTML = `<thead><tr><th>#</th><th>Kelas</th><th>Tahap</th><th>Purata</th><th>Bulan</th></tr></thead><tbody>` +
        (a.kelas.length ? a.kelas.map((k, i) => `<tr><td>${i + 1}</td><td><strong>${esc(k.kelas)}</strong></td><td>Tahap ${tahapDari(k.tahun)}</td><td>${lencana(k.purata, t)}</td><td class="num">${k.bil}</td></tr>`).join('')
            : '<tr class="row-empty"><td colspan="5">BELUM ADA DATA</td></tr>') + '</tbody>';
}

/* =====================================================================
   11. YEAR COMPARISON
   ===================================================================== */
function analisisBanding(ta, tb) {
    const da = dataTahun(ta), db = dataTahun(tb);
    const bulanSepadan = SENARAI_BULAN.filter(b => da.some(d => nilai(d, b) !== null) && db.some(d => nilai(d, b) !== null));
    const bulan = SENARAI_BULAN.map(b => {
        const a = purataBulan(da, b), c = purataBulan(db, b);
        return { bulan: b, a, b: c, beza: a !== null && c !== null ? c - a : null };
    });
    const peta = new Map();
    da.forEach(d => peta.set(normalKelas(d.kelas), { kelas: d.kelas, ra: d, rb: null }));
    db.forEach(d => {
        const k = normalKelas(d.kelas);
        if (peta.has(k)) peta.get(k).rb = d; else peta.set(k, { kelas: d.kelas, ra: null, rb: d });
    });
    const kelas = [...peta.values()].map(x => {
        const a = x.ra ? purataBulanTertentu([x.ra], bulanSepadan) : null;
        const b = x.rb ? purataBulanTertentu([x.rb], bulanSepadan) : null;
        return { kelas: x.kelas, a, b, beza: a !== null && b !== null ? b - a : null, catatan: !x.ra ? `Kelas baharu ${tb}` : !x.rb ? `Tiada dalam ${tb}` : '' };
    }).sort((p, q) => p.kelas.localeCompare(q.kelas, 'ms', { numeric: true }));
    const sA = purataBulanTertentu(da, bulanSepadan), sB = purataBulanTertentu(db, bulanSepadan);
    return {
        bulanSepadan, bulan, kelas,
        penuhA: purataYTD(da), penuhB: purataYTD(db), bilA: bilBulanBerdata(da), bilB: bilBulanBerdata(db),
        sA, sB, beza: sA !== null && sB !== null ? sB - sA : null,
        tahap: [1, 2].map(tp => { const a = purataTahap(da, tp, bulanSepadan), b = purataTahap(db, tp, bulanSepadan); return { tahap: tp, a, b, beza: a !== null && b !== null ? b - a : null }; })
    };
}

function renderPerbandingan() {
    const ta = Number($('bandingA').value), tb = Number($('bandingB').value);
    const kosong = $('bandingKosong'), isi = $('bandingKandungan');
    if (ta === tb) { kosong.textContent = 'Pilih dua tahun yang berbeza.'; kosong.hidden = false; isi.hidden = true; return; }
    const x = analisisBanding(ta, tb);
    if (!x.bulanSepadan.length) {
        const tiada = [ta, tb].filter(t => !bilBulanBerdata(dataTahun(t)));
        kosong.textContent = tiada.length ? `Perbandingan belum boleh dibuat: tahun ${tiada.join(' dan ')} belum ada data.` : 'Tiada bulan yang mempunyai data dalam kedua-dua tahun.';
        kosong.hidden = false; isi.hidden = true; return;
    }
    kosong.hidden = true; isi.hidden = false;

    $('bandingKpi').innerHTML = [
        ['blue', `Purata ${ta}`, fmt(x.penuhA), `${x.bilA} bulan direkod`, '🗄️'],
        ['orange', `Purata ${tb}`, fmt(x.penuhB), `${x.bilB} bulan direkod`, '📅'],
        [x.beza >= 0 ? 'green' : 'red', `Beza (bulan sepadan)`, fmtBeza(x.beza) + ' mata', `${x.bulanSepadan.length} bulan: ${x.sA.toFixed(2)}% → ${x.sB.toFixed(2)}%`, x.beza >= 0 ? '⬆️' : '⬇️']
    ].map(([c, h, v, s, i]) => `<div class="kpi-card ${c}"><div class="kpi-info"><h3>${h}</h3><div class="value">${v}</div><div class="kpi-sub">${s}</div></div><div class="kpi-icon">${i}</div></div>`).join('');

    binaCarta('bandingChart', {
        type: 'line',
        data: {
            labels: SENARAI_BULAN, datasets: [
                { label: String(ta), data: x.bulan.map(r => r.a), borderColor: '#94a3b8', backgroundColor: '#94a3b8', borderWidth: 3, tension: 0.3 },
                { label: String(tb), data: x.bulan.map(r => r.b), borderColor: '#2563eb', backgroundColor: '#2563eb', borderWidth: 3, tension: 0.3 },
                datasetPurata(x.penuhA, `Purata ${ta}`, '#94a3b8'),
                datasetPurata(x.penuhB, `Purata ${tb}`, '#f97316')
            ]
        },
        options: { responsive: true, maintainAspectRatio: false, scales: { y: skalaY(x.bulan.flatMap(r => [r.a, r.b])) }, plugins: { legend: { position: 'bottom' } } }
    });

    $('bandingBulanTable').innerHTML = `<thead><tr><th>Bulan</th><th>${ta}</th><th>${tb}</th><th>Beza</th></tr></thead><tbody>` +
        x.bulan.map(r => `<tr${r.a === null && r.b === null ? ' class="row-empty"' : ''}><td>${r.bulan}</td><td class="num">${r.a === null ? 'Belum ada data' : fmt(r.a)}</td><td class="num">${r.b === null ? 'Belum ada data' : fmt(r.b)}</td><td>${fmtBeza(r.beza)}</td></tr>`).join('') + '</tbody>';

    $('bandingTahapTable').innerHTML = `<thead><tr><th>Tahap</th><th>${ta}</th><th>${tb}</th><th>Beza</th></tr></thead><tbody>` +
        x.tahap.map(r => `<tr><td>Tahap ${r.tahap}</td><td class="num">${fmt(r.a)}</td><td class="num">${fmt(r.b)}</td><td>${fmtBeza(r.beza)}</td></tr>`).join('') +
        `<tr class="row-total"><td>Sekolah</td><td class="num">${fmt(x.sA)}</td><td class="num">${fmt(x.sB)}</td><td>${fmtBeza(x.beza)}</td></tr></tbody>`;

    $('bandingKelasTable').innerHTML = `<thead><tr><th>Kelas</th><th>${ta}</th><th>${tb}</th><th>Beza (mata)</th><th>Catatan</th></tr></thead><tbody>` +
        x.kelas.map(r => `<tr><td><strong>${esc(r.kelas)}</strong></td><td class="num">${fmt(r.a)}</td><td class="num">${fmt(r.b)}</td><td>${fmtBeza(r.beza)}</td><td>${r.catatan ? `<span class="badge badge-info">${esc(r.catatan)}</span>` : ''}</td></tr>`).join('') + '</tbody>';
}

/* =====================================================================
   12. IMPORT EXCEL
   ===================================================================== */
function bacaFailExcel(file) {
    return new Promise((resolve, reject) => {
        const reader = new FileReader();
        reader.onload = (e) => {
            try {
                const wb = XLSX.read(new Uint8Array(e.target.result), { type: 'array' });
                const ws = wb.Sheets[wb.SheetNames[0]];
                resolve(XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: '' }));
            } catch (err) { reject(err); }
        };
        reader.onerror = reject;
        reader.readAsArrayBuffer(file);
    });
}

/**
 * Semak fail Excel sebelum data ditampal ke Google Sheet.
 * Fail disemak (format, julat 0–100, kelas berganda, baris PURATA) dan digabung
 * dengan data semasa. Hasil dimuat turun sebagai Excel yang bersih – data rasmi
 * kekal di Google Sheet supaya semua guru melihat data yang sama.
 */
async function prosesImport(file) {
    const tahun = Number($('importYearSelect').value);
    const box = $('importPreview');
    if (isArkib(tahun)) { showToast(`Tahun ${tahun} ialah arkib (baca sahaja).`, 'danger'); return; }
    let rows;
    try { rows = await bacaFailExcel(file); } catch (e) { console.error(e); showToast('Ralat semasa membaca fail Excel.', 'danger'); return; }
    const { data, laporan } = huraiJadual(rows);
    box.hidden = false;
    if (laporan.ralat) {
        box.innerHTML = `<h4>❌ Fail tidak sah</h4><p>${esc(laporan.ralat)}</p><p class="muted small">Gunakan Template Excel supaya format lajur betul.</p>`;
        STATE.importSedia = null;
        return;
    }

    // Kira nilai sedia ada yang berubah
    const semasa = dataTahun(tahun);
    let tindih = 0, baharu = 0;
    data.forEach(d => {
        const lama = semasa.find(x => normalKelas(x.kelas) === normalKelas(d.kelas));
        SENARAI_BULAN.forEach(b => {
            if (nilai(d, b) === null) return;
            if (lama && nilai(lama, b) !== null && nilai(lama, b) !== nilai(d, b)) tindih++;
            else if (!lama || nilai(lama, b) === null) baharu++;
        });
    });
    const kelasHilang = semasa.filter(x => !data.some(d => normalKelas(d.kelas) === normalKelas(x.kelas))).map(x => x.kelas);

    // Gabung: nilai dalam fail menggantikan nilai bulan yang sama; kelas & bulan lain dikekalkan
    const gabung = semasa.map(x => ({ ...x }));
    data.forEach(d => {
        const sedia = gabung.find(x => normalKelas(x.kelas) === normalKelas(d.kelas));
        if (sedia) SENARAI_BULAN.forEach(b => { if (nilai(d, b) !== null) sedia[b] = d[b]; });
        else gabung.push({ ...d });
    });

    STATE.importSedia = { tahun, data: susunKelas(gabung), dataFail: susunKelas(data), namaFail: file.name };
    const senarai = (arr) => arr.length ? `<ul>${arr.slice(0, 15).map(x => `<li>${esc(typeof x === 'string' ? x : `${x.kelas} – ${x.bulan}: "${x.nilai}"`)}</li>`).join('')}${arr.length > 15 ? `<li>… dan ${arr.length - 15} lagi</li>` : ''}</ul>` : ' tiada';
    const adaMasalah = laporan.tidakSah.length || laporan.berganda.length;
    box.innerHTML = `
        <h4>${adaMasalah ? '⚠️' : '✅'} Hasil semakan – ${esc(file.name)} → tahun ${tahun}</h4>
        <p>✅ <strong>${data.length}</strong> kelas sah · bulan dikesan: ${laporan.bulanDikesan.join(', ')}</p>
        <p>🆕 ${baharu} nilai baharu · ✏️ <strong>${tindih}</strong> nilai berbeza daripada data Google Sheet semasa</p>
        <p>⚠️ Baris bukan kelas diabaikan (contoh PURATA):${senarai(laporan.diabaikan)}</p>
        <p>⚠️ Kelas berganda (hanya baris pertama diambil):${senarai(laporan.berganda)}</p>
        <p>❌ Nilai tidak sah (bukan nombor atau di luar 0–100, dibuang):${senarai(laporan.tidakSah)}</p>
        ${kelasHilang.length ? `<p>ℹ️ Kelas tiada dalam fail ini (data sedia ada dikekalkan): ${kelasHilang.map(esc).join(', ')}</p>` : ''}
        <p class="muted small">Langkah seterusnya: muat turun fail bersih, kemudian salin semua sel dan tampal ke tab ${tahun} dalam Google Sheet. Tekan "Muat Semula Data" selepas itu.</p>
        <div class="btn-row">
            <button type="button" class="btn btn-success" data-act="muat-hasil-import">⬇️ Muat Turun Fail Bersih (${gabung.length} kelas)</button>
            <button type="button" class="btn btn-secondary" data-act="batal-import">Tutup</button>
        </div>`;
}

function muatTurunHasilImport() {
    const s = STATE.importSedia;
    if (!s) return;
    const aoa = [['KELAS', ...SENARAI_BULAN], ...s.data.map(d => [d.kelas, ...SENARAI_BULAN.map(b => nilai(d, b) ?? '')])];
    tulisExcel([{ nama: String(s.tahun), aoa, tanpaKepala: true }], `Data_Disemak_${s.tahun}.xlsx`);
}

function muatTurunTemplate() {
    const tahun = Number($('importYearSelect').value);
    let kelas = dataTahun(tahun).map(d => d.kelas);
    if (!kelas.length) {
        const ada = senaraiTahun().filter(t => dataTahun(t).length);
        kelas = ada.length ? dataTahun(ada[ada.length - 1]).map(d => d.kelas) : ['1A', '2A', '3A', '4A', '5A', '6A'];
    }
    const aoa = [['KELAS', ...SENARAI_BULAN], ...kelas.map(k => [k, ...SENARAI_BULAN.map(() => '')])];
    tulisExcel([{ nama: 'Template_' + tahun, aoa, tanpaKepala: true }], `Template_Kehadiran_${tahun}.xlsx`);
    showToast('Template dimuat turun. Isi peratus (contoh 95.25) dan import semula.', 'success');
}

/* =====================================================================
   13. EXPORT REPORT
   ===================================================================== */
function tarikhHariIni() {
    return new Date().toLocaleDateString('ms-MY', { day: '2-digit', month: 'long', year: 'numeric' });
}

function kepalaLaporan(tajuk, tahunLabel) {
    return [[CONFIG.namaSekolah.toUpperCase()], [tajuk], ['Tahun: ' + tahunLabel], ['Tarikh laporan: ' + tarikhHariIni()], []];
}

/** helaian: [{ nama, aoa, tajuk?, tahunLabel?, tanpaKepala? }] */
function tulisExcel(helaian, namaFail) {
    if (typeof XLSX === 'undefined') { showToast('Library Excel belum dimuatkan.', 'danger'); return; }
    const wb = XLSX.utils.book_new();
    helaian.forEach(h => {
        const aoa = h.tanpaKepala ? h.aoa : [...kepalaLaporan(h.tajuk, h.tahunLabel), ...h.aoa];
        const ws = XLSX.utils.aoa_to_sheet(aoa);
        const lebar = Math.max(...aoa.map(r => r.length));
        ws['!cols'] = Array.from({ length: lebar }, (_, i) => ({ wch: i === 0 ? 16 : 13 }));
        XLSX.utils.book_append_sheet(wb, ws, h.nama.substring(0, 31));
    });
    XLSX.writeFile(wb, namaFail);
}

const r2 = (n) => (n === null || n === undefined ? '' : Math.round(n * 100) / 100);

function aoaDataTahun(t) {
    const data = dataTahun(t);
    return [['KELAS', 'TAHUN', ...SENARAI_BULAN, 'PURATA KELAS'],
        ...data.map(d => [d.kelas, d.tahun, ...SENARAI_BULAN.map(b => r2(nilai(d, b))), r2(purataTahunKelas(d))]),
        ['PURATA SEKOLAH', '', ...SENARAI_BULAN.map(b => r2(purataBulan(data, b))), r2(purataYTD(data))]];
}

function eksport(jenis) {
    const t = STATE.tahunDipilih, b = STATE.bulanDipilih;
    const tag = CONFIG.namaRingkas;
    if (jenis === 'tahun') {
        tulisExcel([{ nama: 'Data ' + t, tajuk: 'Peratus Kehadiran Bulanan Mengikut Kelas', tahunLabel: t, aoa: aoaDataTahun(t) }], `${tag}_Kehadiran_${t}.xlsx`);
    } else if (jenis === 'bulan') {
        const sah = kelasSahBulan(dataTahun(t), b).sort((x, y) => y.peratus - x.peratus);
        if (!sah.length) { showToast(`BELUM ADA DATA bagi ${b} ${t}.`, 'warning'); return; }
        const aoa = [['KEDUDUKAN', 'KELAS', 'TAHUN', 'PERATUS', 'STATUS'], ...sah.map((d, i) => [i + 1, d.kelas, d.tahun, r2(d.peratus), statusTeks(d.peratus, t)]),
            [], ['PURATA SEKOLAH', '', '', r2(purata(sah.map(d => d.peratus)))]];
        tulisExcel([{ nama: b, tajuk: `Peratus Kehadiran Kelas – ${b}`, tahunLabel: t, aoa }], `${tag}_Kehadiran_${b}_${t}.xlsx`);
    } else if (jenis === 'kelas') {
        const k = $('eksportKelasSelect').value;
        const rec = dataTahun(t).find(d => d.kelas === k);
        if (!rec) { showToast('Pilih kelas.', 'warning'); return; }
        const aoa = [['BULAN', 'PERATUS', 'STATUS', 'PURATA SEKOLAH'], ...SENARAI_BULAN.map(bl => { const v = nilai(rec, bl); return [bl, v === null ? 'Belum ada data' : r2(v), v === null ? '' : statusTeks(v, t), r2(purataBulan(dataTahun(t), bl))]; }),
            [], ['PURATA TAHUN', r2(purataTahunKelas(rec))]];
        tulisExcel([{ nama: 'Kelas ' + k, tajuk: `Analisis Kehadiran Kelas ${k}`, tahunLabel: t, aoa }], `${tag}_Kelas_${k.replace(/\s/g, '_')}_${t}.xlsx`);
    } else if (jenis === 'sekolah') {
        const a = analisisTahunan(t);
        const ringkas = [['PERKARA', 'NILAI'], ['Purata kehadiran sekolah', r2(a.ytd)], ['Sasaran', a.sasaran], ['Status', a.ytd === null ? 'Belum ada data' : a.ytd >= a.sasaran ? 'Tercapai' : 'Belum tercapai'],
            ['Bulan direkod', a.berdata.length], ['Purata Tahap 1', r2(a.t1)], ['Purata Tahap 2', r2(a.t2)],
            ['Bulan terbaik', a.terbaik ? `${a.terbaik.bulan} (${a.terbaik.sekolah.toFixed(2)}%)` : '-'], ['Bulan terendah', a.terendah ? `${a.terendah.bulan} (${a.terendah.sekolah.toFixed(2)}%)` : '-'],
            ['Enrolmen terkini', STATE.tetapan[t] && STATE.tetapan[t].enrolmen != null ? STATE.tetapan[t].enrolmen : '-']];
        const bulanan = [['BULAN', 'PURATA SEKOLAH', 'TAHAP 1', 'TAHAP 2', 'KELAS TERTINGGI', 'KELAS TERENDAH', 'KELAS DIREKOD'],
            ...a.rs.map(r => r.sekolah === null ? [r.bulan, 'BELUM ADA DATA'] : [r.bulan, r2(r.sekolah), r2(r.t1), r2(r.t2), `${r.tertinggi.kelas} (${r.tertinggi.peratus.toFixed(2)}%)`, `${r.terendah.kelas} (${r.terendah.peratus.toFixed(2)}%)`, r.bil])];
        const ranking = [['KEDUDUKAN', 'KELAS', 'TAHAP', 'PURATA TAHUNAN', 'BULAN DIREKOD'], ...a.kelas.map((k, i) => [i + 1, k.kelas, 'Tahap ' + tahapDari(k.tahun), r2(k.purata), k.bil])];
        tulisExcel([
            { nama: 'Ringkasan', tajuk: 'Analisis Kehadiran Keseluruhan Sekolah', tahunLabel: t, aoa: ringkas },
            { nama: 'Bulanan', tajuk: 'Analisis Bulanan', tahunLabel: t, aoa: bulanan },
            { nama: 'Ranking Kelas', tajuk: 'Ranking Kelas (Purata Tahunan)', tahunLabel: t, aoa: ranking }
        ], `${tag}_Analisis_Sekolah_${t}.xlsx`);
    } else if (jenis === 'banding') {
        const ta = Number($('bandingA').value), tb = Number($('bandingB').value);
        if (ta === tb) { showToast('Pilih dua tahun berbeza dalam seksyen Perbandingan.', 'warning'); return; }
        const x = analisisBanding(ta, tb);
        if (!x.bulanSepadan.length) { showToast('Perbandingan belum boleh dibuat (tiada bulan sepadan).', 'warning'); return; }
        const label = `${ta} berbanding ${tb}`;
        tulisExcel([
            { nama: 'Bulanan', tajuk: 'Perbandingan Bulanan', tahunLabel: label, aoa: [['BULAN', String(ta), String(tb), 'BEZA'], ...x.bulan.map(r => [r.bulan, r.a === null ? 'Belum ada data' : r2(r.a), r.b === null ? 'Belum ada data' : r2(r.b), r2(r.beza)])] },
            { nama: 'Kelas', tajuk: `Perbandingan Kelas (bulan sepadan: ${x.bulanSepadan.join(', ')})`, tahunLabel: label, aoa: [['KELAS', String(ta), String(tb), 'BEZA', 'CATATAN'], ...x.kelas.map(r => [r.kelas, r2(r.a), r2(r.b), r2(r.beza), r.catatan])] },
            { nama: 'Tahap', tajuk: 'Perbandingan Tahap 1 dan Tahap 2', tahunLabel: label, aoa: [['TAHAP', String(ta), String(tb), 'BEZA'], ...x.tahap.map(r => ['Tahap ' + r.tahap, r2(r.a), r2(r.b), r2(r.beza)]), ['Sekolah', r2(x.sA), r2(x.sB), r2(x.beza)]] }
        ], `${tag}_Perbandingan_${ta}_${tb}.xlsx`);
    } else if (jenis === 'semua') {
        const ada = senaraiTahun().filter(tt => dataTahun(tt).length);
        if (!ada.length) { showToast('Tiada data untuk dieksport.', 'warning'); return; }
        tulisExcel(ada.map(tt => ({ nama: String(tt), tajuk: 'Peratus Kehadiran Bulanan Mengikut Kelas', tahunLabel: tt, aoa: aoaDataTahun(tt) })), `${tag}_Kehadiran_Semua_Tahun.xlsx`);
    }
    showToast('Fail Excel sedang dimuat turun.', 'success');
}

function statusTeks(p, t) {
    const s = sasaranTahun(t);
    return p >= s ? 'Capai sasaran' : p >= s - CONFIG.julatAmaran ? 'Hampir sasaran' : 'Perlu perhatian';
}

function cetakSeksyen(seksyen) {
    tukarSeksyen(seksyen);
    const tajuk = document.querySelector('#sec-' + seksyen).dataset.title;
    $('printHeader').innerHTML = `<h1>${esc(CONFIG.namaSekolah.toUpperCase())}</h1><p>${esc(tajuk)} · Tahun ${STATE.tahunDipilih}${['dashboard', 'kelas'].includes(seksyen) ? ' · Bulan ' + STATE.bulanDipilih : ''} · Tarikh laporan: ${tarikhHariIni()}</p>`;
    setTimeout(() => window.print(), 600);   // beri masa carta dilukis
}

/* =====================================================================
   14. BACKUP AND RESTORE
   ===================================================================== */
function binaBackup(tahunList) {
    const tahun = {};
    tahunList.forEach(t => {
        tahun[t] = { status: isArkib(t) ? 'arkib' : 'semasa', data: dataTahun(t), tetapan: STATE.tetapan[t] || null };
    });
    return { aplikasi: 'DASHBOARD_KEHADIRAN_SKTBM', versiSkema: CONFIG.versiSkemaBackup, sekolah: CONFIG.namaSekolah, dibuat: new Date().toISOString(), tahun };
}

function muatTurunBackup(tahunList) {
    const ada = tahunList.filter(t => dataTahun(t).length);
    if (!ada.length) { showToast('Tiada data untuk dibackup.', 'warning'); return; }
    const isi = binaBackup(ada);
    const blob = new Blob([JSON.stringify(isi, null, 2)], { type: 'application/json' });
    const a = document.createElement('a');
    const cap = new Date().toISOString().slice(0, 10);
    a.href = URL.createObjectURL(blob);
    a.download = `Backup_${CONFIG.namaRingkas}_${ada.length === 1 ? ada[0] : 'SemuaTahun'}_${cap}.json`;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 1000);
    STORAN.set('backup_terakhir', { tarikh: new Date().toISOString(), tahun: ada });
    renderBackupInfo();
    showToast(`Backup ${ada.join(', ')} dimuat turun.`, 'success');
}

/** Fail arkib setahun (format sama seperti kehadiran-2026.json) untuk dimuat naik ke GitHub */
function muatTurunFailArkib(tahun) {
    const data = dataTahun(tahun);
    if (!bilBulanBerdata(data)) { showToast(`Tahun ${tahun} belum ada data.`, 'warning'); return; }
    const isi = { sekolah: CONFIG.namaSekolah, tahunKalendar: tahun, status: 'arkib', sumber: 'Dijana daripada dashboard pada ' + new Date().toLocaleDateString('ms-MY'), bilanganKelas: data.length, data };
    const blob = new Blob([JSON.stringify(isi, null, 2)], { type: 'application/json' });
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = `kehadiran-${tahun}.json`;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 1000);
    showToast(`kehadiran-${tahun}.json dimuat turun. Naikkan ke GitHub (folder sama dengan index.html).`, 'success');
}

function renderBackupInfo() {
    const b = STORAN.get('backup_terakhir');
    $('backupTerakhir').textContent = b ? `Backup terakhir dalam pelayar ini: ${new Date(b.tarikh).toLocaleString('ms-MY')} (tahun ${b.tahun.join(', ')}).` : 'Belum ada rekod backup dalam pelayar ini.';
}

/* =====================================================================
   15. SETTINGS MODULE
   Akses pentadbir (kawalan paparan sahaja – bukan keselamatan pelayan)
   ===================================================================== */
let kiraKlik = 0, masaKlik = 0;
function klikRahsia() {
    const kini = Date.now();
    if (kini - masaKlik > 3000) kiraKlik = 0;
    masaKlik = kini;
    kiraKlik++;
    if (kiraKlik === 3 && !STATE.admin) showToast('Lagi 2 klik untuk ruang Pentadbir...', 'warning');
    if (kiraKlik >= 5) { kiraKlik = 0; if (!STATE.admin) bukaAdminModal(); }
}

function bukaAdminModal() {
    $('adminModal').hidden = false;
    $('adminPasswordInput').focus();
}
function tutupAdminModal() {
    $('adminModal').hidden = true;
    $('adminPasswordInput').value = '';
    const url = new URL(window.location);
    if (url.searchParams.has('admin')) { url.searchParams.delete('admin'); window.history.replaceState({}, '', url); }
}

async function sha256(teks) {
    const buf = await crypto.subtle.digest('SHA-256', new TextEncoder().encode(teks));
    return [...new Uint8Array(buf)].map(b => b.toString(16).padStart(2, '0')).join('');
}

async function semakKataLaluan() {
    const input = $('adminPasswordInput').value;
    let hash;
    try { hash = await sha256(input); } catch (e) { showToast('Pelayar tidak menyokong pengesahan (perlu https).', 'danger'); return; }
    if (hash === CONFIG.adminHash) {
        tutupAdminModal();
        aktifkanAdmin(true);
    } else {
        showToast('Kata laluan salah! Akses dinafikan.', 'danger');
        $('adminPasswordInput').value = '';
        $('adminPasswordInput').focus();
    }
}

function aktifkanAdmin(notis) {
    STATE.admin = true;
    try { sessionStorage.setItem('sktbm_admin', '1'); } catch (e) { /* abaikan */ }
    document.body.classList.add('is-admin');
    if (notis) showToast('🔑 Mod Pentadbir diaktifkan.', 'success');
    renderSemula();
}

function logKeluarAdmin() {
    STATE.admin = false;
    try { sessionStorage.removeItem('sktbm_admin'); } catch (e) { /* abaikan */ }
    document.body.classList.remove('is-admin');
    if (SEKSYEN_ADMIN.includes(STATE.seksyen)) tukarSeksyen('dashboard');
    showToast('Mod pentadbir ditutup.', 'warning');
    renderSemula();
}

function renderTetapan() {
    $('tetapanTahunTable').innerHTML = `<thead><tr><th>Tahun</th><th>Status</th><th>Sumber</th><th>Keadaan</th><th>Kelas</th><th>Bulan</th><th>Enrolmen</th><th>Sasaran</th></tr></thead><tbody>` +
        senaraiTahun().map(t => {
            const r = STATE.tahun[t] || {}, tt = STATE.tetapan[t] || {};
            const keadaan = r.muat === 'ok' ? '<span class="badge badge-success">OK</span>'
                : r.muat === 'ralat' ? `<span class="badge badge-danger" title="${esc(r.mesej)}">Ralat</span>` : '<span class="badge badge-null">Belum ada data</span>';
            return `<tr><td><strong>${t}</strong></td><td>${isArkib(t) ? '🗄️ Arkib' : '📌 Tahun semasa'}</td><td>${esc(r.sumberLabel || '-')}</td><td>${keadaan}</td>
                <td class="num">${dataTahun(t).length}</td><td class="num">${bilBulanBerdata(dataTahun(t))}</td><td class="num">${tt.enrolmen ?? '-'}</td><td class="num">${sasaranTahun(t)}%</td></tr>`;
        }).join('') + '</tbody>';
}

/* =====================================================================
   16. INITIALIZATION
   ===================================================================== */
function isiPilihanTahun() {
    const ts = senaraiTahun();
    const isi = (id, label) => {
        const sel = $(id), lama = sel.value;
        sel.innerHTML = ts.map(t => `<option value="${t}">${label(t)}</option>`).join('');
        if (lama && ts.includes(Number(lama))) sel.value = lama;
        return !lama || !ts.includes(Number(lama));
    };
    isi('yearSelect', t => t + (isArkib(t) ? ' (Arkib)' : ''));
    isi('backupYearSelect', t => String(t));
    const baruA = isi('bandingA', t => String(t)), baruB = isi('bandingB', t => String(t));
    if ((baruA || baruB) && ts.length >= 2) { $('bandingA').value = ts[ts.length - 2]; $('bandingB').value = ts[ts.length - 1]; }
    if (!$('monthSelect').options.length) $('monthSelect').innerHTML = SENARAI_BULAN.map(b => `<option value="${b}">${b}</option>`).join('');
    isiPilihanTahunImport();
}

function isiPilihanTahunImport() {
    const sel = $('importYearSelect');
    const lama = sel.value;
    sel.innerHTML = senaraiTahun().filter(t => !isArkib(t)).map(t => `<option value="${t}">${t}</option>`).join('');
    if (lama && [...sel.options].some(o => o.value === lama)) sel.value = lama;
}

function isiPilihanKelas() {
    const kelas = dataTahun(STATE.tahunDipilih).map(d => d.kelas);
    [['classTrendSelect', true], ['kelasTrendSelect', false], ['eksportKelasSelect', false]].forEach(([id, semua]) => {
        const sel = $(id);
        const lama = sel.value;
        sel.innerHTML = (semua ? '<option value="Semua">Keseluruhan Sekolah</option>' : '') + kelas.map(k => `<option value="${esc(k)}">Kelas ${esc(k)}</option>`).join('');
        if (lama && [...sel.options].some(o => o.value === lama)) sel.value = lama;
        else if (!semua && !kelas.length) sel.innerHTML = '<option value="">Tiada kelas</option>';
    });
}

/** Bulan lalai: bulan terkini yang ada data bagi tahun dipilih */
function tetapkanBulanLalai() {
    const idx = bulanTerkiniIndex(dataTahun(STATE.tahunDipilih));
    STATE.bulanDipilih = SENARAI_BULAN[idx === -1 ? 0 : idx];
    $('monthSelect').value = STATE.bulanDipilih;
}

const SEKSYEN_ADMIN = ['laporan', 'data', 'tetapan'];

function tukarSeksyen(s) {
    if (SEKSYEN_ADMIN.includes(s) && !STATE.admin) s = 'dashboard';
    STATE.seksyen = s;
    document.querySelectorAll('.section').forEach(el => el.classList.toggle('active', el.id === 'sec-' + s));
    document.querySelectorAll('.nav-item').forEach(el => el.classList.toggle('active', el.dataset.section === s));
    $('sidebar').classList.remove('open');
    $('sidebarBackdrop').classList.remove('show');
    renderSeksyen();
    window.scrollTo({ top: 0, behavior: 'smooth' });
}

function renderSeksyen() {
    const s = STATE.seksyen;
    try {
        if (s === 'dashboard') renderDashboard();
        else if (s === 'kelas') renderAnalisisKelas();
        else if (s === 'bulanan') renderAnalisisBulanan();
        else if (s === 'tahunan') renderAnalisisTahunan();
        else if (s === 'banding') renderPerbandingan();
        else if (s === 'data') renderBackupInfo();
        else if (s === 'tetapan') renderTetapan();
    } catch (err) {
        console.error('Ralat paparan', err);
        showToast('Ralat semasa memaparkan seksyen ini.', 'danger');
    }
}

function renderSemula() {
    document.querySelectorAll('.kpi-month-label').forEach(el => { el.textContent = STATE.bulanDipilih; });
    document.querySelectorAll('.year-label').forEach(el => { el.textContent = STATE.tahunDipilih; });
    renderBanner();
    isiPilihanKelas();
    isiPilihanTahunImport();
    renderSeksyen();
}

function pasangEvent() {
    $('schoolTitle').addEventListener('click', klikRahsia);
    const logo = $('schoolLogo');
    const logoGanti = () => { if (!logo.src.endsWith('images.png')) logo.src = 'images.png'; };
    logo.addEventListener('error', logoGanti, { once: true });
    if (logo.complete && logo.naturalWidth === 0) logoGanti();
    $('btnBatalAdmin').addEventListener('click', tutupAdminModal);
    $('btnSahkanAdmin').addEventListener('click', semakKataLaluan);
    $('adminPasswordInput').addEventListener('keydown', e => { if (e.key === 'Enter') semakKataLaluan(); if (e.key === 'Escape') tutupAdminModal(); });
    $('btnLogKeluar').addEventListener('click', logKeluarAdmin);

    document.querySelectorAll('.nav-item').forEach(el => el.addEventListener('click', () => tukarSeksyen(el.dataset.section)));
    $('btnMenu').addEventListener('click', () => { $('sidebar').classList.add('open'); $('sidebarBackdrop').classList.add('show'); });
    $('sidebarBackdrop').addEventListener('click', () => { $('sidebar').classList.remove('open'); $('sidebarBackdrop').classList.remove('show'); });

    $('yearSelect').addEventListener('change', e => {
        STATE.tahunDipilih = Number(e.target.value);
        STATE.sort = { col: null, asc: true };
        tetapkanBulanLalai();
        renderSemula();
    });
    $('monthSelect').addEventListener('change', e => { STATE.bulanDipilih = e.target.value; renderSemula(); });
    $('classTrendSelect').addEventListener('change', renderTrendChart);
    $('kelasTrendSelect').addEventListener('change', renderKelasTrend);
    $('searchInput').addEventListener('input', renderJadualKelas);
    document.querySelectorAll('#kelasTable th').forEach(th => th.addEventListener('click', () => {
        const col = th.dataset.col;
        STATE.sort = { col, asc: STATE.sort.col === col ? !STATE.sort.asc : true };
        renderJadualKelas();
    }));
    $('bandingA').addEventListener('change', renderPerbandingan);
    $('bandingB').addEventListener('change', renderPerbandingan);

    document.querySelectorAll('[data-export]').forEach(b => b.addEventListener('click', () => eksport(b.dataset.export)));
    document.querySelectorAll('[data-print]').forEach(b => b.addEventListener('click', () => cetakSeksyen(b.dataset.print)));

    $('btnTemplate').addEventListener('click', muatTurunTemplate);
    $('btnPilihExcel').addEventListener('click', () => $('excelFile').click());
    $('excelFile').addEventListener('change', e => { const f = e.target.files[0]; if (f) prosesImport(f); e.target.value = ''; });
    $('btnBackupSemua').addEventListener('click', () => muatTurunBackup(senaraiTahun()));
    $('btnBackupTahun').addEventListener('click', () => muatTurunBackup([Number($('backupYearSelect').value)]));
    $('btnFailArkib').addEventListener('click', () => muatTurunFailArkib(Number($('backupYearSelect').value)));
    $('btnMuatSemula').addEventListener('click', muatSemulaData);
    $('btnModTV').addEventListener('click', mulaModTV);
    $('btnKeluarTV').addEventListener('click', hentiModTV);
    document.addEventListener('keydown', e => {
        if (!STATE.tv.aktif) return;
        if (e.key === 'Escape') hentiModTV();
        else if (e.key === 'ArrowRight') tukarHalamanPenuh(1);
        else if (e.key === 'ArrowLeft') tukarHalamanPenuh(-1);
    });
    document.addEventListener('fullscreenchange', () => { if (!document.fullscreenElement && STATE.tv.aktif) hentiModTV(); });

    // Butang yang dijana secara dinamik
    document.addEventListener('click', async (e) => {
        const btn = e.target.closest('[data-act]');
        if (!btn) return;
        const act = btn.dataset.act;
        if (act === 'tukar-tahun') { STATE.tahunDipilih = Number(btn.dataset.tahun); $('yearSelect').value = STATE.tahunDipilih; tetapkanBulanLalai(); renderSemula(); }
        else if (act === 'batal-import') { STATE.importSedia = null; $('importPreview').hidden = true; }
        else if (act === 'muat-hasil-import') muatTurunHasilImport();
    });
}

async function init() {
    updateTime();
    setInterval(updateTime, 60000);
    if (typeof Chart !== 'undefined') {
        Chart.defaults.font.family = "'Inter', 'Segoe UI', Arial, sans-serif";
        Chart.defaults.color = '#475569';
    }
    pasangEvent();
    showToast('Memuatkan data...', 'warning');
    await muatSemuaData();
    isiPilihanTahun();

    // Tahun lalai: tahun semasa (tahun terbesar dalam tab TETAPAN)
    STATE.tahunDipilih = tahunSemasa();

    // Jika tahun semasa belum ada nilai bulan, paparkan tahun terkini yang sudah ada data
    STATE.tahunDipilih = tahunLalai();
    $('yearSelect').value = STATE.tahunDipilih;
    tetapkanBulanLalai();

    const params = new URLSearchParams(window.location.search);
    let adaSesi = false;
    try { adaSesi = sessionStorage.getItem('sktbm_admin') === '1'; } catch (e) { /* abaikan */ }
    if (adaSesi) aktifkanAdmin(false); else renderSemula();
    if (params.get('admin') === 'true' && !STATE.admin) bukaAdminModal();

    const gagal = senaraiTahun().filter(t => STATE.tahun[t].muat === 'ralat');
    if (gagal.length) showToast(`Data ${gagal.join(', ')} gagal dimuatkan.`, 'danger');
    else showToast('Data berjaya dimuatkan.', 'success');
}

if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init);
else init();

})();
