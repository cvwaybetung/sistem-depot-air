/**
 * =========================================================================
 * SISTEM PEMBUKUAN & AUDIT METERAN DEPOT AIR MINUM
 * Frontend PWA (Vanilla JS ES6) — GitHub Pages
 * =========================================================================
 */

const API_URL = 'https://script.google.com/macros/s/AKfycbxvkgEibyJsN8luHlj1DeDTTyQiv5GkPnhHrvNtvGueMQ6Y6O4zPFRR3Sf4QR0UEyDk/exec';
const STORAGE_KEY = 'depot_air_session_v1';

const state = {
  token: null,
  user: null,
  spreadsheetUrl: 'https://docs.google.com/spreadsheets/d/1KB1xM07rOKL0bI09eRXFKKvXm3V_all5VcTnPI8MRGQ/edit',
  dashboard: null,
  fotoTutupBase64: '',
  currentRekapPdf: null,
  bosFilter: {
    cabang: 'SEMUA',
    bulan: '',
    tanggal: ''
  },
  laporanCabang: 'SEMUA',
  deferredInstallPrompt: null
};

// =========================================================================
// 1. UTILITAS FORMAT, PARSING & KEAMANAN DOM
// =========================================================================

function $(id) {
  return document.getElementById(id);
}

function escapeHtml(str) {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function formatRupiah(num) {
  const n = Math.round(Number(num) || 0);
  const abs = Math.abs(n).toLocaleString('id-ID');
  return (n < 0 ? '-Rp' : 'Rp') + abs;
}

function formatNumber(num) {
  return (Number(num) || 0).toLocaleString('id-ID');
}

function formatDecimal(num) {
  const n = Number(num);
  if (isNaN(n)) return '0,00';
  return n.toLocaleString('id-ID', { minimumFractionDigits: 2, maximumFractionDigits: 3 });
}

function formatMeteran(num) {
  return Math.round(Number(num) || 0).toLocaleString('id-ID');
}

function parseMeteranInt(val) {
  const n = parseMeteran(val);
  return isNaN(n) ? NaN : Math.round(n);
}

function parseMeteran(val) {
  if (typeof val === 'number') return val;
  if (val === null || val === undefined) return NaN;
  let s = String(val).trim().replace(/\s+/g, '');
  if (!s) return NaN;
  if (s.includes('.') && s.includes(',')) {
    s = s.replace(/\./g, '').replace(',', '.');
  } else if (s.includes(',')) {
    s = s.replace(',', '.');
  }
  return parseFloat(s);
}

function getLocalDateStr(d = new Date()) {
  const y = d.getFullYear();
  const m = String(d.getMonth() + 1).padStart(2, '0');
  const da = String(d.getDate()).padStart(2, '0');
  return `${y}-${m}-${da}`;
}

function getLocalTimestampStr(d = new Date()) {
  const hh = String(d.getHours()).padStart(2, '0');
  const mm = String(d.getMinutes()).padStart(2, '0');
  return `${getLocalDateStr(d)} ${hh}:${mm}`;
}

function getDriveThumbUrl(fileId) {
  return `https://drive.google.com/thumbnail?id=${encodeURIComponent(fileId)}&sz=w1000`;
}

function getDriveFallbackUrl(fileId) {
  return `https://lh3.googleusercontent.com/d/${encodeURIComponent(fileId)}`;
}

function getDriveViewUrl(fileId) {
  return `https://drive.google.com/file/d/${encodeURIComponent(fileId)}/view`;
}

// =========================================================================
// 2. LOADING, SESSION & API CLIENT (BEBAS CORS)
// =========================================================================

function showLoading(text = 'Memproses data...') {
  $('loading-text').textContent = text;
  $('loading-overlay').classList.remove('hidden');
}

function hideLoading() {
  $('loading-overlay').classList.add('hidden');
}

function saveSession() {
  localStorage.setItem(STORAGE_KEY, JSON.stringify({
    token: state.token,
    user: state.user,
    spreadsheetUrl: state.spreadsheetUrl
  }));
}

function loadSession() {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    if (!raw) return false;
    const parsed = JSON.parse(raw);
    if (parsed && parsed.token && parsed.user) {
      state.token = parsed.token;
      state.user = parsed.user;
      if (parsed.spreadsheetUrl) state.spreadsheetUrl = parsed.spreadsheetUrl;
      return true;
    }
  } catch (e) {
    // Abaikan error localStorage
  }
  return false;
}

function clearSession() {
  state.token = null;
  state.user = null;
  state.dashboard = null;
  state.fotoTutupBase64 = '';
  localStorage.removeItem(STORAGE_KEY);
}

async function apiCall(action, payload = {}) {
  const bodyPayload = { ...payload };
  if (state.token && action !== 'login' && action !== 'ping') {
    bodyPayload.token = state.token;
  }

  let response;
  try {
    response = await fetch(API_URL, {
      method: 'POST',
      headers: {
        'Content-Type': 'text/plain;charset=utf-8'
      },
      body: JSON.stringify({ action, payload: bodyPayload })
    });
  } catch (err) {
    throw new Error('Gagal terhubung ke server Google Apps Script. Periksa koneksi internet Anda.');
  }

  const text = await response.text();
  let json;
  try {
    json = JSON.parse(text);
  } catch (err) {
    throw new Error('Respon server tidak valid. Pastikan Web App di-deploy dengan akses Anyone.');
  }

  if (json.authError) {
    clearSession();
    showView('login');
    await Swal.fire({
      icon: 'warning',
      title: 'Sesi Berakhir',
      text: json.error || 'Silakan login kembali.'
    });
    throw new Error(json.error || 'Sesi berakhir');
  }

  if (!json.ok) {
    throw new Error(json.error || 'Terjadi kesalahan pada server.');
  }

  return json;
}

// =========================================================================
// 3. NAVIGASI VIEW & TAB
// =========================================================================

function showView(name) {
  $('view-login').classList.add('hidden');
  $('view-karyawan').classList.add('hidden');
  $('view-bos').classList.add('hidden');
  document.body.classList.remove('mode-bos');

  if (name === 'login') {
    $('view-login').classList.remove('hidden');
  } else if (name === 'karyawan') {
    $('view-karyawan').classList.remove('hidden');
  } else if (name === 'bos') {
    document.body.classList.add('mode-bos');
    $('view-bos').classList.remove('hidden');
  }
}

function switchKaryawanTab(tabName) {
  document.querySelectorAll('[data-ktab]').forEach((btn) => {
    const active = btn.dataset.ktab === tabName;
    btn.classList.toggle('active', active);
    btn.setAttribute('aria-selected', String(active));
  });
  $('k-tab-kasir').classList.toggle('hidden', tabName !== 'kasir');
  $('k-tab-tutup').classList.toggle('hidden', tabName !== 'tutup');
  $('k-tab-kas').classList.toggle('hidden', tabName !== 'kas');
}

function switchBosTab(tabName) {
  document.querySelectorAll('[data-btab]').forEach((btn) => {
    const active = btn.dataset.btab === tabName;
    btn.classList.toggle('active', active);
    btn.setAttribute('aria-selected', String(active));
  });
  $('b-tab-audit').classList.toggle('hidden', tabName !== 'audit');
  $('b-tab-laporan').classList.toggle('hidden', tabName !== 'laporan');
  $('b-tab-input').classList.toggle('hidden', tabName !== 'input');
}

function openModal(id) {
  $(id).classList.remove('hidden');
}

function closeModal(id) {
  $(id).classList.add('hidden');
}

// =========================================================================
// 4. KOMPRESI FOTO KAMERA + WATERMARK TIMESTAMP (HTML5 CANVAS)
// =========================================================================

function compressAndWatermarkImage(file, depotName, jenis) {
  return new Promise((resolve, reject) => {
    if (!file) {
      reject(new Error('File foto tidak ditemukan.'));
      return;
    }
    const reader = new FileReader();
    reader.onerror = () => reject(new Error('Gagal membaca file foto.'));
    reader.onload = () => {
      const img = new Image();
      img.onerror = () => reject(new Error('Format gambar tidak didukung.'));
      img.onload = () => {
        const MAX_W = 1000;
        let w = img.naturalWidth || img.width;
        let h = img.naturalHeight || img.height;
        if (w > MAX_W) {
          h = Math.round((h * MAX_W) / w);
          w = MAX_W;
        }

        const canvas = document.createElement('canvas');
        canvas.width = w;
        canvas.height = h;
        const ctx = canvas.getContext('2d');
        ctx.drawImage(img, 0, 0, w, h);

        // Bar watermark timestamp di sudut bawah
        const wmText = `${depotName} | ${getLocalTimestampStr()} | ${jenis}`;
        const fontSize = Math.max(16, Math.round(w * 0.028));
        const barHeight = Math.round(fontSize * 2.1);

        ctx.fillStyle = 'rgba(17, 24, 39, 0.78)';
        ctx.fillRect(0, h - barHeight, w, barHeight);

        ctx.font = `bold ${fontSize}px sans-serif`;
        ctx.fillStyle = '#FFFFFF';
        ctx.textBaseline = 'middle';
        ctx.textAlign = 'left';
        ctx.fillText(wmText, Math.round(fontSize * 0.7), h - barHeight / 2);

        const dataUrl = canvas.toDataURL('image/jpeg', 0.65);
        resolve(dataUrl);
      };
      img.src = reader.result;
    };
    reader.readAsDataURL(file);
  });
}

// =========================================================================
// 5. MODAL PREVIEW FOTO METERAN (GOOGLE DRIVE + FALLBACK + ZOOM)
// =========================================================================

function buildDriveImgHtml(fileId, caption) {
  if (!fileId) {
    return `<p class="empty-state" style="width:100%;">Tidak ada foto tersimpan.</p>`;
  }
  const thumb = getDriveThumbUrl(fileId);
  const fallback = getDriveFallbackUrl(fileId);
  const viewUrl = getDriveViewUrl(fileId);
  const safeCaption = escapeHtml(caption);
  return `
    <img
      src="${thumb}"
      alt="${safeCaption}"
      data-fallback="${fallback}"
      data-zoom-caption="${safeCaption}"
      loading="lazy"
    />
    <a href="${viewUrl}" target="_blank" rel="noopener" class="btn btn-outline btn-sm">
      <i class="fa-solid fa-up-right-from-square"></i> Buka di Drive
    </a>
  `;
}

function showPhotoModal({ title, sub, meteranAwal, meteranAkhir, idFotoAwal, idFotoAkhir }) {
  $('modal-foto-title').innerHTML = `<i class="fa-solid fa-camera"></i> ${escapeHtml(title)}`;
  $('modal-foto-sub').textContent = sub || 'Klik foto untuk memperbesar ukuran penuh.';
  $('foto-awal-meteran').textContent = meteranAwal !== undefined ? `${formatMeteran(meteranAwal)} L` : '-';
  $('foto-akhir-meteran').textContent = meteranAkhir !== undefined ? `${formatMeteran(meteranAkhir)} L` : '-';

  $('foto-awal-content').innerHTML = buildDriveImgHtml(idFotoAwal, `${title} — Foto Awal`);
  $('foto-akhir-content').innerHTML = buildDriveImgHtml(idFotoAkhir, `${title} — Foto Akhir`);

  // Pasang error fallback & zoom click handler
  document.querySelectorAll('#modal-foto .foto-frame img').forEach((imgEl) => {
    imgEl.addEventListener('error', () => {
      if (!imgEl.dataset.retried) {
        imgEl.dataset.retried = '1';
        imgEl.src = imgEl.dataset.fallback;
      } else {
        const parent = imgEl.parentElement;
        if (parent) {
          const msg = document.createElement('p');
          msg.className = 'helper-text center-text';
          msg.textContent = 'Preview tertahan. Gunakan tombol "Buka di Drive" di bawah.';
          imgEl.replaceWith(msg);
        }
      }
    });

    imgEl.addEventListener('click', () => {
      $('modal-zoom-img').src = imgEl.src;
      $('modal-zoom-caption').textContent = imgEl.dataset.zoomCaption || '';
      openModal('modal-zoom');
    });
  });

  openModal('modal-foto');
}

// =========================================================================
// 6. GENERATOR PDF FISIK REKAP TUTUP BUKU (jsPDF + SHARE WA)
// =========================================================================

function getRekapFilename(rekap) {
  const safeBranch = String(rekap.namaDepot || 'Depot').replace(/\s+/g, '_');
  const safeDate = String(rekap.tanggal || getLocalDateStr()).replace(/[^\d-]/g, '');
  return `Rekap_${safeBranch}_${safeDate}.pdf`;
}

function buildRekapPdfDoc(rekap) {
  const { jsPDF } = window.jspdf;
  const doc = new jsPDF({ orientation: 'portrait', unit: 'mm', format: 'a4' });

  const margin = 16;
  const pageW = 210;
  const contentW = pageW - margin * 2;
  let y = 18;

  // Header biru kontras
  doc.setFillColor(0, 90, 181);
  doc.rect(0, 0, pageW, 34, 'F');
  doc.setTextColor(255, 255, 255);
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(18);
  doc.text('REKAP TUTUP BUKU DEPOT AIR MINUM', margin, 15);
  doc.setFontSize(11);
  doc.setFont('helvetica', 'normal');
  doc.text(`Cabang: ${rekap.namaDepot}   |   Tanggal Sesi: ${rekap.tanggal}   |   PJ: ${rekap.pj || '-'}`, margin, 25);

  y = 46;
  doc.setTextColor(17, 24, 39);

  // Blok 1: Data Meteran
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(12);
  doc.text('1. RINGKASAN METERAN & GALON', margin, y);
  y += 3;
  doc.setDrawColor(0, 90, 181);
  doc.setLineWidth(0.7);
  doc.line(margin, y, margin + contentW, y);
  y += 7;

  const drawRow = (label, value, boldVal = false) => {
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(11);
    doc.setTextColor(55, 65, 81);
    doc.text(label, margin, y);
    doc.setFont('helvetica', boldVal ? 'bold' : 'normal');
    doc.setTextColor(17, 24, 39);
    doc.text(String(value), margin + contentW, y, { align: 'right' });
    y += 7;
  };

  drawRow('Meteran Awal (Liter)', `${formatMeteran(rekap.meteranAwal)} L`);
  drawRow('Meteran Akhir (Liter)', `${formatMeteran(rekap.meteranAkhir)} L`);
  drawRow('Total Liter Keluar', `${formatNumber(rekap.literKeluar)} Liter`, true);
  drawRow('Pembagi Liter per Galon', `${formatNumber(rekap.pembagiLiter)} Liter/galon`);
  drawRow('QTY Input Kasir', `${formatNumber(rekap.qtyInput)} galon`);
  drawRow('QTY Meteran (Acuan Setoran)', `${formatNumber(rekap.qtyMeteran)} galon`, true);
  drawRow('Selisih (Input - Meteran)', `${rekap.selisih > 0 ? '+' : ''}${rekap.selisih} galon`, true);

  // Status Box
  y += 2;
  const isSinkron = Number(rekap.selisih) === 0;
  if (isSinkron) {
    doc.setFillColor(232, 241, 250);
    doc.setDrawColor(0, 90, 181);
    doc.setTextColor(0, 90, 181);
  } else {
    doc.setFillColor(255, 240, 230);
    doc.setDrawColor(213, 94, 0);
    doc.setTextColor(166, 72, 0);
  }
  doc.setLineWidth(0.8);
  doc.rect(margin, y, contentW, 11, 'FD');
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(11);
  const statusLabel = isSinkron ? '[OK] STATUS: SINKRON' : `[PERINGATAN] STATUS: ${rekap.status}`;
  doc.text(statusLabel, margin + 4, y + 7.2);
  y += 16;

  if (!isSinkron && rekap.alasan) {
    doc.setTextColor(166, 72, 0);
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(10.5);
    const wrapped = doc.splitTextToSize(`Alasan / Catatan: ${rekap.alasan}`, contentW);
    doc.text(wrapped, margin, y);
    y += wrapped.length * 6 + 4;
  }

  // Blok 2: Rincian Setoran Bos
  doc.setTextColor(17, 24, 39);
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(12);
  doc.text('2. RINCIAN HAK SETORAN BOS (ACUAN QTY METERAN)', margin, y);
  y += 3;
  doc.setDrawColor(0, 90, 181);
  doc.line(margin, y, margin + contentW, y);
  y += 7;

  drawRow('Rumus Kotor Setoran', `${formatNumber(rekap.qtyMeteran)} galon x ${formatRupiah(rekap.hargaBos)}`);
  drawRow('Jumlah Setoran Kotor', formatRupiah(rekap.jumlah), true);
  drawRow('Potongan Uang Makan', `- ${formatRupiah(rekap.uangMakan)}`);
  drawRow('Setoran Sebelum Pengeluaran', formatRupiah(rekap.total), true);

  const pengListForCalc = Array.isArray(rekap.pengeluaranHariIni) ? rekap.pengeluaranHariIni : [];
  const pengTotalPdf = rekap.pengeluaranHariIniTotal !== undefined
    ? Number(rekap.pengeluaranHariIniTotal)
    : pengListForCalc.reduce((acc, p) => acc + (Number(p.nominal) || 0), 0);
  const setoranFisikPdf = rekap.setoranFisik !== undefined
    ? Number(rekap.setoranFisik)
    : (Number(rekap.total) - pengTotalPdf);

  drawRow('Pengeluaran Cabang Hari Ini', `- ${formatRupiah(pengTotalPdf)}`);

  doc.setFillColor(232, 241, 250);
  doc.setDrawColor(0, 90, 181);
  doc.rect(margin, y - 1, contentW, 13, 'FD');
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(12.5);
  doc.setTextColor(0, 90, 181);
  doc.text('UANG FISIK DISETOR KE BOS', margin + 4, y + 7.5);
  doc.text(formatRupiah(setoranFisikPdf), margin + contentW - 4, y + 7.5, { align: 'right' });
  y += 20;

  // Blok 3: Pengeluaran Hari Itu
  const pengList = Array.isArray(rekap.pengeluaranHariIni) ? rekap.pengeluaranHariIni : [];
  doc.setTextColor(17, 24, 39);
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(12);
  doc.text('3. DAFTAR PENGELUARAN CABANG HARI INI', margin, y);
  y += 3;
  doc.setDrawColor(213, 94, 0);
  doc.line(margin, y, margin + contentW, y);
  y += 7;

  if (pengList.length === 0) {
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(10.5);
    doc.setTextColor(75, 85, 99);
    doc.text('Tidak ada pengeluaran tercatat pada tanggal sesi ini.', margin, y);
    y += 8;
  } else {
    let totalPeng = 0;
    pengList.forEach((p, idx) => {
      if (y > 268) {
        doc.addPage();
        y = 20;
      }
      const nom = Number(p.nominal) || 0;
      totalPeng += nom;
      doc.setFont('helvetica', 'normal');
      doc.setFontSize(10.5);
      doc.setTextColor(17, 24, 39);
      doc.text(`${idx + 1}. ${p.keterangan} (${p.diinputOleh || '-'})`, margin, y);
      doc.text(formatRupiah(nom), margin + contentW, y, { align: 'right' });
      y += 6.5;
    });
    doc.setFont('helvetica', 'bold');
    doc.setTextColor(166, 72, 0);
    doc.text('Total Pengeluaran Hari Ini', margin, y + 1);
    doc.text(formatRupiah(totalPeng), margin + contentW, y + 1, { align: 'right' });
    y += 10;
  }

  // Footer
  doc.setDrawColor(209, 213, 219);
  doc.line(margin, 278, margin + contentW, 278);
  doc.setFont('helvetica', 'normal');
  doc.setFontSize(9);
  doc.setTextColor(107, 114, 128);
  doc.text(`Dicetak otomatis dari Sistem Pembukuan Depot Air • ${getLocalTimestampStr()} WIB`, margin, 284);

  return doc;
}

function getRekapPengAndFisik_(rekap) {
  const pengList = Array.isArray(rekap.pengeluaranHariIni) ? rekap.pengeluaranHariIni : [];
  const pengTotal = rekap.pengeluaranHariIniTotal !== undefined
    ? Number(rekap.pengeluaranHariIniTotal)
    : pengList.reduce((acc, p) => acc + (Number(p.nominal) || 0), 0);
  const setoranFisik = rekap.setoranFisik !== undefined
    ? Number(rekap.setoranFisik)
    : (Number(rekap.total) - pengTotal);
  return { pengTotal, setoranFisik };
}

function buildWaSummaryText(rekap) {
  const { pengTotal, setoranFisik } = getRekapPengAndFisik_(rekap);
  const lines = [
    `*REKAP TUTUP BUKU DEPOT AIR*`,
    `Cabang: *${rekap.namaDepot}*`,
    `Tanggal: ${rekap.tanggal}`,
    `Meteran: ${formatMeteran(rekap.meteranAwal)} -> ${formatMeteran(rekap.meteranAkhir)} L (Keluar ${formatNumber(rekap.literKeluar)} L)`,
    `QTY Input: ${rekap.qtyInput} | QTY Meteran: *${rekap.qtyMeteran}*`,
    `Status: *${rekap.status}*${rekap.alasan ? ` (${rekap.alasan})` : ''}`,
    `Setoran Sebelum Pengeluaran: ${formatRupiah(rekap.total)} (${rekap.qtyMeteran} x ${formatRupiah(rekap.hargaBos)} - ${formatRupiah(rekap.uangMakan)})`
  ];
  if (pengTotal > 0) {
    lines.push(`Pengeluaran Cabang Hari Ini: - ${formatRupiah(pengTotal)}`);
  }
  lines.push(`*UANG FISIK DISETOR KE BOS: ${formatRupiah(setoranFisik)}*`);
  return lines.join('\n');
}

function openRekapPdfModal(rekap, isFromClose = false) {
  state.currentRekapPdf = rekap;
  const isSinkron = Number(rekap.selisih) === 0;
  const { pengTotal, setoranFisik } = getRekapPengAndFisik_(rekap);
  $('modal-rekap-title').innerHTML = isFromClose
    ? `<i class="fa-solid fa-circle-check"></i> Tutup Buku Berhasil!`
    : `<i class="fa-solid fa-file-pdf"></i> Rekap PDF Tutup Buku`;

  $('rekap-summary-box').innerHTML = `
    <div class="rekap-summary-row"><span>Cabang / Tanggal</span><strong>${escapeHtml(rekap.namaDepot)} &bull; ${escapeHtml(rekap.tanggal)}</strong></div>
    <div class="rekap-summary-row"><span>Meteran</span><strong>${formatMeteran(rekap.meteranAwal)} &rarr; ${formatMeteran(rekap.meteranAkhir)} L</strong></div>
    <div class="rekap-summary-row"><span>Liter Keluar / Pembagi</span><strong>${formatNumber(rekap.literKeluar)} L / ${rekap.pembagiLiter}</strong></div>
    <div class="rekap-summary-row"><span>QTY Input / QTY Meteran</span><strong>${rekap.qtyInput} / ${rekap.qtyMeteran} galon</strong></div>
    <div class="rekap-summary-row"><span>Status</span><strong class="${isSinkron ? 'text-blue' : 'text-orange'}">${isSinkron ? '[✓] SINKRON' : '[⚠] ' + escapeHtml(rekap.status)}</strong></div>
    <div class="rekap-summary-row"><span>Setoran Sebelum Pengeluaran</span><strong>${formatRupiah(rekap.total)}</strong></div>
    <div class="rekap-summary-row"><span>Pengeluaran Cabang Hari Ini</span><strong class="text-orange">- ${formatRupiah(pengTotal)}</strong></div>
    <div class="rekap-summary-row" style="border-top:2px solid var(--blue);padding-top:8px;margin-top:4px;font-size:1.1rem;">
      <span>UANG FISIK DISETOR KE BOS</span><strong class="text-blue">${formatRupiah(setoranFisik)}</strong>
    </div>
  `;

  const canShareFiles = Boolean(navigator.share && navigator.canShare);
  $('btn-share-wa-text').classList.toggle('hidden', !rekap.noWaBos || rekap.noWaBos === '628000000000');
  $('share-pdf-note').textContent = canShareFiles
    ? 'Di HP, tombol utama akan langsung melampirkan file PDF fisik ke WhatsApp.'
    : 'Browser desktop/lama: jika share file tidak tersedia, PDF otomatis terunduh untuk dilampirkan ke WA.';

  openModal('modal-rekap-pdf');
}

function downloadRekapPdf(rekap) {
  if (!rekap) return;
  const doc = buildRekapPdfDoc(rekap);
  doc.save(getRekapFilename(rekap));
}

async function shareRekapPdfWA(rekap) {
  if (!rekap) return;
  const doc = buildRekapPdfDoc(rekap);
  const fileName = getRekapFilename(rekap);
  const blob = doc.output('blob');
  const pdfFile = new File([blob], fileName, { type: 'application/pdf' });
  const text = buildWaSummaryText(rekap);

  if (navigator.canShare && navigator.canShare({ files: [pdfFile] })) {
    try {
      await navigator.share({
        title: `Rekap ${rekap.namaDepot} ${rekap.tanggal}`,
        text,
        files: [pdfFile]
      });
      return;
    } catch (err) {
      if (err && err.name === 'AbortError') return;
      // Lanjut fallback unduh jika gagal share
    }
  }

  // Fallback: unduh file PDF + beri info kirim lewat WA
  doc.save(fileName);
  const cleanWa = String(rekap.noWaBos || '').replace(/[^\d]/g, '');
  if (cleanWa && cleanWa !== '628000000000') {
    const res = await Swal.fire({
      icon: 'info',
      title: 'PDF Sudah Diunduh',
      text: `Browser ini belum mendukung kirim file otomatis. File "${fileName}" sudah diunduh. Buka WhatsApp Bos sekarang untuk melampirkan PDF?`,
      showCancelButton: true,
      confirmButtonText: 'Buka WhatsApp',
      cancelButtonText: 'Tutup'
    });
    if (res.isConfirmed) {
      window.open(`https://wa.me/${cleanWa}?text=${encodeURIComponent(text)}`, '_blank', 'noopener');
    }
  } else {
    Swal.fire({
      icon: 'success',
      title: 'PDF Sudah Diunduh',
      text: `File "${fileName}" berhasil diunduh. Silakan lampirkan ke WhatsApp Bos.`
    });
  }
}

// =========================================================================
// 7. MUAT & RENDER DASHBOARD
// =========================================================================

async function loadDashboard(showLoader = true) {
  if (!state.user) return;
  if (showLoader) showLoading('Memuat data pembukuan...');
  try {
    const payload = state.user.role === 'OWNER'
      ? {
          cabang: state.bosFilter.cabang,
          bulan: state.bosFilter.bulan,
          tanggal: state.bosFilter.tanggal
        }
      : {};

    const res = await apiCall('getDashboard', payload);
    state.dashboard = res;
    if (res.spreadsheetUrl) {
      state.spreadsheetUrl = res.spreadsheetUrl;
      saveSession();
    }

    if (res.role === 'OWNER') {
      showView('bos');
      renderBosDashboard(res);
    } else {
      showView('karyawan');
      renderKaryawanDashboard(res);
    }
  } catch (err) {
    if (!err.message.includes('Sesi berakhir')) {
      Swal.fire({ icon: 'error', title: 'Gagal Memuat Data', text: err.message });
    }
  } finally {
    if (showLoader) hideLoading();
  }
}

// -------------------- RENDER KARYAWAN --------------------

function renderKaryawanDashboard(data) {
  const { user, cabang, setting, sesiAktif, toren, transaksiSesi, ringkasanSesi, riwayatOmset, pengeluaran, stokTangki } = data;

  $('k-header-cabang').textContent = `Depot ${cabang}`;
  $('k-header-pj').innerHTML = `<i class="fa-solid fa-id-badge"></i> ${escapeHtml(user.namaPj)}`;
  $('k-header-tanggal').innerHTML = `<i class="fa-regular fa-calendar"></i> Sesi: ${escapeHtml(sesiAktif.tanggalSesi)}`;

  // Kartu Status Toren
  const isRendah = toren.statusRendah;
  $('k-toren-card').className = `card toren-card ${isRendah ? 'status-minus' : 'status-sinkron'}`;
  $('k-toren-text').textContent = `Sisa: ${formatNumber(toren.sisaLiter)} L / ${formatNumber(toren.kapasitasLiter)} L`;
  $('k-toren-badge').className = `badge ${isRendah ? 'badge-orange' : 'badge-blue'}`;
  $('k-toren-badge').textContent = isRendah ? '[⚠] SEGERA ISI' : '[✓] AMAN';
  $('k-toren-bar').className = `progress-fill ${isRendah ? 'fill-orange' : 'fill-blue'}`;
  $('k-toren-bar').style.width = `${toren.persen}%`;
  $('k-toren-persen').textContent = `${toren.persen}% terisi`;
  $('k-toren-detail').textContent = `Awal ${formatNumber(toren.stokAwalLiter)} L • Masuk ${formatNumber(toren.totalMasukLiter)} L • Keluar ${formatNumber(toren.totalKeluarLiter)} L`;

  // Banner Buka Toko
  const sudahBuka = sesiAktif.statusBuka === 'SUDAH' && Boolean(sesiAktif.idFotoAwal);
  const banner = $('k-buka-banner');
  banner.className = `card banner-buka ${sudahBuka ? 'status-sinkron' : 'status-minus'}`;
  $('k-buka-badge').className = `badge ${sudahBuka ? 'badge-blue' : 'badge-orange'}`;
  $('k-buka-badge').textContent = sudahBuka ? '[✓] SUDAH BUKA TOKO' : '[⚠] BELUM FOTO BUKA TOKO';
  $('k-buka-heading').textContent = sudahBuka
    ? `Foto Meteran Pagi Tersimpan`
    : 'Ambil Foto Meteran Awal';
  $('k-buka-desc').innerHTML = sudahBuka
    ? `Waktu buka: <strong>${escapeHtml(sesiAktif.waktuBuka)}</strong> &bull; Meteran awal terkunci: <strong>${formatMeteran(sesiAktif.meteranAwal)} L</strong>.`
    : `Meteran awal sesi terkunci: <strong>${formatMeteran(sesiAktif.meteranAwal)} L</strong>. Wajib foto langsung dari kamera.`;
  $('k-btn-foto-buka').innerHTML = sudahBuka
    ? '<i class="fa-solid fa-camera"></i> GANTI FOTO BUKA TOKO'
    : '<i class="fa-solid fa-camera"></i> FOTO METERAN BUKA TOKO';
  $('k-btn-foto-buka').className = `btn btn-block ${sudahBuka ? 'btn-outline' : 'btn-orange'}`;
  $('k-btn-lihat-foto-buka').classList.toggle('hidden', !sudahBuka);

  // Ringkasan Sesi Berjalan (tanpa uang kotor untuk karyawan)
  const pengSesi = Number(ringkasanSesi.pengeluaranSesi) || 0;
  const estFisik = ringkasanSesi.estimasiSetoranFisik !== undefined
    ? ringkasanSesi.estimasiSetoranFisik
    : (ringkasanSesi.estimasiSetoranByInput - pengSesi);
  $('k-sum-qty').textContent = `${formatNumber(ringkasanSesi.qtyInput)} gln`;
  $('k-sum-setoran').textContent = formatRupiah(estFisik);
  $('k-sum-setoran-note').textContent = pengSesi > 0
    ? `Tarif ${formatRupiah(setting.tarifBos)} - Makan ${formatRupiah(setting.uangMakan)} - Pengeluaran ${formatRupiah(pengSesi)}`
    : `Tarif ${formatRupiah(setting.tarifBos)} - Makan ${formatRupiah(setting.uangMakan)}`;

  // Daftar Transaksi Sesi (tanpa nominal uang kotor)
  $('k-trx-count').textContent = `${transaksiSesi.length} trx`;
  if (transaksiSesi.length === 0) {
    $('k-trx-list').innerHTML = `<p class="empty-state">Belum ada penjualan pada sesi ${escapeHtml(sesiAktif.tanggalSesi)}.</p>`;
  } else {
    $('k-trx-list').innerHTML = transaksiSesi.map((t) => `
      <div class="list-item">
        <div class="list-item-main">
          <div class="list-item-title">${formatNumber(t.qtyGalon)} Galon</div>
          <div class="list-item-sub">Harga @ ${formatRupiah(t.hargaJual)} &bull; ${escapeHtml(t.waktuInput)} &bull; ${escapeHtml(t.pj)}</div>
        </div>
        <div class="list-item-right">
          <button type="button" class="btn btn-orange-outline btn-sm" data-del-trx="${escapeHtml(t.idTrx)}" title="Hapus transaksi">
            <i class="fa-solid fa-trash"></i>
          </button>
        </div>
      </div>
    `).join('');

    $('k-trx-list').querySelectorAll('[data-del-trx]').forEach((btn) => {
      btn.addEventListener('click', () => handleDeleteTransaksi(btn.dataset.delTrx));
    });
  }

  // Form Tutup Buku Meteran Awal Terkunci + Live Calc
  $('k-tutup-awal').value = formatMeteran(sesiAktif.meteranAwal);
  updateTutupBukuCalc();

  // Riwayat Tutup Buku Cabang
  if (!riwayatOmset || riwayatOmset.length === 0) {
    $('k-riwayat-list').innerHTML = `<p class="empty-state">Belum ada riwayat tutup buku cabang ${escapeHtml(cabang)}.</p>`;
  } else {
    $('k-riwayat-list').innerHTML = riwayatOmset.map((o, idx) => renderAuditCardHtml(o, idx, 'k')).join('');
    attachAuditCardHandlers($('k-riwayat-list'), riwayatOmset, pengeluaran, setting, user.namaPj);
  }

  // Riwayat Pengeluaran Cabang
  if (!pengeluaran || pengeluaran.length === 0) {
    $('k-peng-list').innerHTML = `<p class="empty-state">Belum ada pengeluaran tercatat.</p>`;
  } else {
    $('k-peng-list').innerHTML = pengeluaran.map((p) => `
      <div class="list-item">
        <div class="list-item-main">
          <div class="list-item-title">[▼] ${escapeHtml(p.keterangan)}</div>
          <div class="list-item-sub">${escapeHtml(p.tanggal)} &bull; Oleh: ${escapeHtml(p.diinputOleh)}</div>
        </div>
        <div class="list-item-right">
          <strong class="text-orange">${formatRupiah(p.nominal)}</strong>
        </div>
      </div>
    `).join('');
  }

  // Riwayat Pengisian Tangki Cabang
  if (!stokTangki || stokTangki.length === 0) {
    $('k-stok-list').innerHTML = `<p class="empty-state">Belum ada pengisian air tangki tercatat.</p>`;
  } else {
    $('k-stok-list').innerHTML = stokTangki.map((s) => `
      <div class="list-item">
        <div class="list-item-main">
          <div class="list-item-title">[▲] +${formatNumber(s.volumeLiter)} Liter</div>
          <div class="list-item-sub">${escapeHtml(s.tanggal)} &bull; ${escapeHtml(s.catatan)} (${escapeHtml(s.diinputOleh)})</div>
        </div>
      </div>
    `).join('');
  }
}

// -------------------- RENDER BOS / OWNER --------------------

function renderBosDashboard(data) {
  $('b-link-sheet-top').href = state.spreadsheetUrl;
  $('b-link-sheet-card').href = state.spreadsheetUrl;
  $('b-header-meta').textContent = `Login: ${data.user.namaPj} • Update: ${data.serverTime}`;

  // 4 KPI Utama (Uang Kotor khusus Bos)
  $('b-kpi-kas').textContent = formatRupiah(data.summaryAll.kas);
  $('b-kpi-pemasukan').textContent = formatRupiah(data.summaryAll.pemasukan);
  $('b-kpi-kotor').textContent = formatRupiah(data.summaryAll.uangKotor || 0);
  $('b-kpi-pengeluaran').textContent = formatRupiah(data.summaryAll.pengeluaran);

  // Panel Monitoring Toren 3 Cabang
  $('b-toren-grid').innerHTML = data.torenAll.map((t) => {
    const sesi = data.sesiAll.find((s) => s.namaDepot === t.namaDepot) || {};
    const isRendah = t.statusRendah;
    const sudahBuka = sesi.statusBuka === 'SUDAH' && Boolean(sesi.idFotoAwal);
    return `
      <div class="toren-branch-card ${isRendah ? 'status-minus' : 'status-sinkron'}">
        <div class="toren-branch-head">
          <h3>Depot ${escapeHtml(t.namaDepot)}</h3>
          <span class="badge ${isRendah ? 'badge-orange' : 'badge-blue'}">
            ${isRendah ? '[⚠] SEGERA ISI' : '[✓] AMAN'}
          </span>
        </div>
        <div class="toren-value">Sisa: ${formatNumber(t.sisaLiter)} L / ${formatNumber(t.kapasitasLiter)} L</div>
        <div class="progress-track">
          <div class="progress-fill ${isRendah ? 'fill-orange' : 'fill-blue'}" style="width:${t.persen}%"></div>
        </div>
        <div class="toren-foot">
          <span>${t.persen}% terisi</span>
          <span>Masuk ${formatNumber(t.totalMasukLiter)} L &bull; Keluar ${formatNumber(t.totalKeluarLiter)} L</span>
        </div>
        <div class="sesi-mini-info">
          <div><strong>Sesi Aktif:</strong> ${escapeHtml(sesi.tanggalSesi || '-')} | <strong>Meteran Awal:</strong> ${formatMeteran(sesi.meteranAwal || 0)} L</div>
          <div><strong>Kasir Berjalan:</strong> ${formatNumber(sesi.qtyInput || 0)} galon (${formatRupiah(sesi.uangKotor || 0)})</div>
          <div><strong>Buka Toko:</strong> ${sudahBuka ? `[✓] ${escapeHtml(sesi.waktuBuka)}` : '[⚠] Belum foto pagi'}</div>
          ${sudahBuka ? `
            <button type="button" class="btn btn-outline btn-sm" data-open-buka-foto="${escapeHtml(t.namaDepot)}">
              <i class="fa-solid fa-image"></i> Lihat Foto Buka Toko
            </button>` : ''}
        </div>
      </div>
    `;
  }).join('');

  $('b-toren-grid').querySelectorAll('[data-open-buka-foto]').forEach((btn) => {
    btn.addEventListener('click', () => {
      const sesi = data.sesiAll.find((s) => s.namaDepot === btn.dataset.openBukaFoto);
      if (!sesi) return;
      showPhotoModal({
        title: `Foto Buka Toko — ${sesi.namaDepot} (${sesi.tanggalSesi})`,
        sub: `Waktu buka: ${sesi.waktuBuka}. Foto akhir belum tersedia karena sesi masih berjalan.`,
        meteranAwal: sesi.meteranAwal,
        meteranAkhir: undefined,
        idFotoAwal: sesi.idFotoAwal,
        idFotoAkhir: ''
      });
    });
  });

  // Filtered Summary Strip
  $('b-f-pemasukan').textContent = formatRupiah(data.summaryFiltered.pemasukan);
  $('b-f-kotor').textContent = formatRupiah(data.summaryFiltered.uangKotor || 0);
  $('b-f-qty').textContent = `${formatNumber(data.summaryFiltered.qtyMeteran)} galon`;
  $('b-f-pengeluaran').textContent = formatRupiah(data.summaryFiltered.pengeluaran);
  $('b-f-minus').textContent = `${formatNumber(data.summaryFiltered.minusCount)} kali`;

  // Audit Tutup Buku List
  if (!data.riwayatOmset || data.riwayatOmset.length === 0) {
    $('b-audit-list').innerHTML = `<p class="empty-state">Belum ada data tutup buku sesuai filter yang dipilih.</p>`;
  } else {
    $('b-audit-list').innerHTML = data.riwayatOmset.map((o, idx) => renderAuditCardHtml(o, idx, 'b')).join('');
    attachAuditCardHandlers(
      $('b-audit-list'),
      data.riwayatOmset,
      data.pengeluaranAllForPdf || data.pengeluaran,
      data.settings,
      data.user.namaPj
    );
  }

  // Pengeluaran List
  if (!data.pengeluaran || data.pengeluaran.length === 0) {
    $('b-peng-list').innerHTML = `<p class="empty-state">Belum ada data pengeluaran sesuai filter.</p>`;
  } else {
    $('b-peng-list').innerHTML = data.pengeluaran.map((p) => `
      <div class="list-item card-white-minus">
        <div class="list-item-main">
          <div class="list-item-title">[▼] ${escapeHtml(p.keterangan)}</div>
          <div class="list-item-sub">${escapeHtml(p.tanggal)} &bull; <strong>${escapeHtml(p.namaDepot)}</strong> &bull; Input: ${escapeHtml(p.diinputOleh)}</div>
        </div>
        <div class="list-item-right">
          <strong class="text-orange" style="font-size:1.2rem;">${formatRupiah(p.nominal)}</strong>
        </div>
      </div>
    `).join('');
  }

  // Stok Tangki List
  if (!data.stokTangki || data.stokTangki.length === 0) {
    $('b-stok-list').innerHTML = `<p class="empty-state">Belum ada data pengisian tangki sesuai filter.</p>`;
  } else {
    $('b-stok-list').innerHTML = data.stokTangki.map((s) => `
      <div class="list-item card-white-sinkron">
        <div class="list-item-main">
          <div class="list-item-title">[▲] +${formatNumber(s.volumeLiter)} Liter &mdash; ${escapeHtml(s.namaDepot)}</div>
          <div class="list-item-sub">${escapeHtml(s.tanggal)} &bull; ${escapeHtml(s.catatan)} (Input: ${escapeHtml(s.diinputOleh)})</div>
        </div>
      </div>
    `).join('');
  }

  // Ringkasan Setting Cabang
  $('b-settings-grid').innerHTML = (data.settings || []).map((cfg) => `
    <div class="setting-mini-card">
      <h4>${escapeHtml(cfg.namaDepot)}</h4>
      <div><span>Tarif Bos</span><strong>${formatRupiah(cfg.tarifBos)}</strong></div>
      <div><span>Pembagi Liter</span><strong>${cfg.pembagiLiter} L/gln</strong></div>
      <div><span>Uang Makan</span><strong>${formatRupiah(cfg.uangMakan)}</strong></div>
      <div><span>Kapasitas Toren</span><strong>${formatNumber(cfg.kapasitasTorenL)} L</strong></div>
      <div><span>Stok Awal Toren</span><strong>${formatNumber(cfg.stokAwalTorenL)} L</strong></div>
      <div><span>Meteran Mulai</span><strong>${formatMeteran(cfg.meteranAwalMulai)} L</strong></div>
    </div>
  `).join('');

  // Render Tab Laporan Bulanan & Keseluruhan
  renderBosLaporan(data);
}

const NAMA_BULAN_ID = [
  'Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni',
  'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'
];

function formatBulanID(ym) {
  const m = String(ym || '').match(/^(\d{4})-(\d{2})$/);
  if (!m) return ym || '-';
  const idx = parseInt(m[2], 10) - 1;
  return `${NAMA_BULAN_ID[idx] || m[2]} ${m[1]}`;
}

function renderStatsMetricBoxes(st) {
  return `
    <div class="metric-box metric-highlight">
      <span>Saldo Kas Bersih</span>
      <strong class="text-blue">${formatRupiah(st.kasBersih)}</strong>
    </div>
    <div class="metric-box metric-highlight">
      <span>[▲] Setoran Bos</span>
      <strong class="text-blue">${formatRupiah(st.setoranBos)}</strong>
    </div>
    <div class="metric-box metric-highlight">
      <span>[▲] Uang Kotor Kasir</span>
      <strong class="text-blue">${formatRupiah(st.uangKotor)}</strong>
    </div>
    <div class="metric-box metric-highlight-orange">
      <span>[▼] Total Pengeluaran</span>
      <strong class="text-orange">${formatRupiah(st.pengeluaran)}</strong>
    </div>
    <div class="metric-box">
      <span>QTY Meteran / Input</span>
      <strong>${formatNumber(st.qtyMeteran)} / ${formatNumber(st.qtyInput)} gln</strong>
    </div>
    <div class="metric-box ${st.minusCount > 0 ? 'metric-highlight-orange' : ''}">
      <span>Tutup Buku / Minus / Stok Masuk</span>
      <strong>${st.jumlahTutupBuku}x &bull; ${st.minusCount} minus &bull; ${formatNumber(st.stokMasukLiter)} L</strong>
    </div>
  `;
}

function renderBranchStatsCard(cb) {
  return `
    <div class="laporan-cabang-card">
      <h4>
        <span>Depot ${escapeHtml(cb.namaDepot)}</span>
        <span class="badge ${cb.minusCount > 0 ? 'badge-orange' : 'badge-blue'}">${cb.minusCount > 0 ? `[⚠] ${cb.minusCount} Minus` : '[✓] Aman'}</span>
      </h4>
      <div class="laporan-kv"><span>Kas Bersih</span><strong class="text-blue">${formatRupiah(cb.kasBersih)}</strong></div>
      <div class="laporan-kv"><span>Setoran Bos</span><strong>${formatRupiah(cb.setoranBos)}</strong></div>
      <div class="laporan-kv"><span>Uang Kotor Kasir</span><strong class="text-blue">${formatRupiah(cb.uangKotor)}</strong></div>
      <div class="laporan-kv"><span>Pengeluaran</span><strong class="text-orange">${formatRupiah(cb.pengeluaran)}</strong></div>
      <div class="laporan-kv"><span>QTY Meteran / Input</span><strong>${formatNumber(cb.qtyMeteran)} / ${formatNumber(cb.qtyInput)} gln</strong></div>
      <div class="laporan-kv"><span>Liter Keluar</span><strong>${formatNumber(cb.literKeluar)} L</strong></div>
      <div class="laporan-kv"><span>Stok Air Masuk</span><strong>${formatNumber(cb.stokMasukLiter)} L</strong></div>
      <div class="laporan-kv"><span>Jumlah Tutup Buku</span><strong>${cb.jumlahTutupBuku} hari</strong></div>
    </div>
  `;
}

function renderBosLaporan(data) {
  const lapAll = data.laporanKeseluruhan;
  const lapBulan = data.laporanBulanan || [];
  if (!lapAll) return;

  // Laporan Keseluruhan
  $('b-lap-keseluruhan-summary').innerHTML = renderStatsMetricBoxes(lapAll.overall) + (
    lapAll.pengeluaranPusat > 0
      ? `<div class="laporan-pusat-note" style="grid-column:1/-1;">[▼] Termasuk Pengeluaran PUSAT (Semua Waktu): ${formatRupiah(lapAll.pengeluaranPusat)}</div>`
      : ''
  );
  $('b-lap-keseluruhan-cabang').innerHTML = (lapAll.perCabang || []).map(renderBranchStatsCard).join('');

  // Laporan Bulanan (difilter state.laporanCabang)
  const filterCab = state.laporanCabang || 'SEMUA';
  if (lapBulan.length === 0) {
    $('b-lap-bulanan-list').innerHTML = `<p class="empty-state">Belum ada data transaksi atau tutup buku untuk dirangkum per bulan.</p>`;
    return;
  }

  $('b-lap-bulanan-list').innerHTML = lapBulan.map((mo, idx) => {
    const viewStats = filterCab === 'SEMUA'
      ? mo
      : ((mo.perCabang || []).find((c) => c.namaDepot === filterCab) || {
          namaDepot: filterCab, jumlahTutupBuku: 0, qtyInput: 0, qtyMeteran: 0,
          literKeluar: 0, stokMasukLiter: 0, uangKotor: 0, setoranBos: 0,
          pengeluaran: 0, kasBersih: 0, minusCount: 0
        });
    const isMinus = viewStats.minusCount > 0;
    const cardCls = isMinus ? 'card-white-minus' : 'card-white-sinkron';
    const showBranches = filterCab === 'SEMUA';
    return `
      <article class="${cardCls}">
        <div class="audit-card-head">
          <div>
            <div class="audit-title">${escapeHtml(formatBulanID(mo.bulan))} &bull; ${escapeHtml(filterCab === 'SEMUA' ? 'Semua Cabang' : 'Depot ' + filterCab)}</div>
            <div class="list-item-sub">Tutup Buku: ${viewStats.jumlahTutupBuku} hari &bull; Air Keluar: ${formatNumber(viewStats.literKeluar)} L &bull; Stok Masuk: ${formatNumber(viewStats.stokMasukLiter)} L</div>
          </div>
          <div style="display:flex;gap:8px;flex-wrap:wrap;align-items:center;">
            <span class="badge ${isMinus ? 'badge-orange' : 'badge-blue'}">${isMinus ? `[⚠] ${viewStats.minusCount} Minus` : '[✓] Tanpa Minus'}</span>
            <button type="button" class="btn btn-primary" data-pdf-bulan="${idx}">
              <i class="fa-solid fa-file-pdf"></i> UNDUH PDF BULAN INI
            </button>
          </div>
        </div>
        <div class="laporan-metrics-grid" style="margin-bottom:${showBranches ? '14px' : '0'};">
          ${renderStatsMetricBoxes(viewStats)}
        </div>
        ${(showBranches && mo.pengeluaranPusat > 0) ? `
          <div class="laporan-pusat-note" style="margin-bottom:14px;">[▼] Pengeluaran PUSAT Bulan Ini: ${formatRupiah(mo.pengeluaranPusat)}</div>
        ` : ''}
        ${showBranches ? `
          <div class="laporan-cabang-grid">
            ${(mo.perCabang || []).map(renderBranchStatsCard).join('')}
          </div>
        ` : ''}
      </article>
    `;
  }).join('');

  $('b-lap-bulanan-list').querySelectorAll('[data-pdf-bulan]').forEach((btn) => {
    btn.addEventListener('click', () => {
      const idx = Number(btn.dataset.pdfBulan);
      const mo = lapBulan[idx];
      if (mo) downloadLaporanBulananPdf(mo, filterCab);
    });
  });
}

function drawSummaryPdfPage_(doc, title, subtitle, stats, perCabang, pengPusat) {
  const margin = 16;
  const pageW = 210;
  const contentW = pageW - margin * 2;
  let y = 18;

  doc.setFillColor(0, 90, 181);
  doc.rect(0, 0, pageW, 34, 'F');
  doc.setTextColor(255, 255, 255);
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(17);
  doc.text(title, margin, 15);
  doc.setFontSize(10.5);
  doc.setFont('helvetica', 'normal');
  doc.text(subtitle, margin, 25);

  y = 46;
  doc.setTextColor(17, 24, 39);
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(12);
  doc.text('1. RINGKASAN KEUANGAN & PRODUKSI', margin, y);
  y += 3;
  doc.setDrawColor(0, 90, 181);
  doc.setLineWidth(0.7);
  doc.line(margin, y, margin + contentW, y);
  y += 8;

  const drawRow = (label, value, boldVal = false) => {
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(11);
    doc.setTextColor(55, 65, 81);
    doc.text(label, margin, y);
    doc.setFont('helvetica', boldVal ? 'bold' : 'normal');
    doc.setTextColor(17, 24, 39);
    doc.text(String(value), margin + contentW, y, { align: 'right' });
    y += 7;
  };

  drawRow('Total Tutup Buku', `${stats.jumlahTutupBuku} hari`);
  drawRow('Total QTY Input Kasir', `${formatNumber(stats.qtyInput)} galon`);
  drawRow('Total QTY Meteran (Acuan)', `${formatNumber(stats.qtyMeteran)} galon`, true);
  drawRow('Total Air Keluar', `${formatNumber(stats.literKeluar)} Liter`);
  drawRow('Total Stok Air Tangki Masuk', `${formatNumber(stats.stokMasukLiter)} Liter`);
  drawRow('Total Kejadian Minus', `${stats.minusCount} kali`, stats.minusCount > 0);
  drawRow('Total Uang Kotor Kasir', formatRupiah(stats.uangKotor), true);
  drawRow('Total Setoran Bos (Pemasukan)', formatRupiah(stats.setoranBos), true);
  drawRow('Total Pengeluaran', formatRupiah(stats.pengeluaran), true);
  if (pengPusat > 0) {
    drawRow('  (Termasuk Pengeluaran PUSAT)', formatRupiah(pengPusat));
  }

  doc.setFillColor(232, 241, 250);
  doc.setDrawColor(0, 90, 181);
  doc.rect(margin, y, contentW, 12, 'FD');
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(12.5);
  doc.setTextColor(0, 90, 181);
  doc.text('SALDO KAS BERSIH', margin + 4, y + 8);
  doc.text(formatRupiah(stats.kasBersih), margin + contentW - 4, y + 8, { align: 'right' });
  y += 22;

  if (Array.isArray(perCabang) && perCabang.length > 0) {
    doc.setTextColor(17, 24, 39);
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(12);
    doc.text('2. RINCIAN PER CABANG', margin, y);
    y += 3;
    doc.setDrawColor(0, 90, 181);
    doc.line(margin, y, margin + contentW, y);
    y += 8;

    perCabang.forEach((cb) => {
      if (y > 245) {
        doc.addPage();
        y = 20;
      }
      doc.setFillColor(249, 250, 251);
      doc.setDrawColor(209, 213, 219);
      doc.rect(margin, y - 2, contentW, 28, 'FD');
      doc.setFont('helvetica', 'bold');
      doc.setFontSize(11.5);
      doc.setTextColor(0, 90, 181);
      doc.text(`Depot ${cb.namaDepot} (${cb.jumlahTutupBuku} hari, ${cb.minusCount} minus)`, margin + 3, y + 4);
      doc.setFont('helvetica', 'normal');
      doc.setFontSize(9.8);
      doc.setTextColor(17, 24, 39);
      doc.text(`Uang Kotor: ${formatRupiah(cb.uangKotor)}   |   Setoran Bos: ${formatRupiah(cb.setoranBos)}`, margin + 3, y + 11);
      doc.text(`Pengeluaran: ${formatRupiah(cb.pengeluaran)}   |   Kas Bersih: ${formatRupiah(cb.kasBersih)}`, margin + 3, y + 17);
      doc.text(`QTY Meteran/Input: ${formatNumber(cb.qtyMeteran)}/${formatNumber(cb.qtyInput)} gln   |   Keluar: ${formatNumber(cb.literKeluar)} L   |   Stok Masuk: ${formatNumber(cb.stokMasukLiter)} L`, margin + 3, y + 23);
      y += 34;
    });
  }

  doc.setDrawColor(209, 213, 219);
  doc.line(margin, 278, margin + contentW, 278);
  doc.setFont('helvetica', 'normal');
  doc.setFontSize(9);
  doc.setTextColor(107, 114, 128);
  doc.text(`Dicetak otomatis dari Sistem Pembukuan Depot Air • ${getLocalTimestampStr()} WIB`, margin, 284);
}

function downloadLaporanKeseluruhanPdf(lap) {
  if (!lap) return;
  const { jsPDF } = window.jspdf;
  const doc = new jsPDF({ orientation: 'portrait', unit: 'mm', format: 'a4' });
  drawSummaryPdfPage_(
    doc,
    'LAPORAN KESELURUHAN DEPOT AIR',
    `Semua Waktu • Cabang Bacan, Kaliawi & Gedong Air • Cetak: ${getLocalTimestampStr()}`,
    lap.overall,
    lap.perCabang,
    lap.pengeluaranPusat
  );
  doc.save(`Laporan_Keseluruhan_Depot_${getLocalDateStr()}.pdf`);
}

function downloadLaporanBulananPdf(monthObj, cabangFilter) {
  if (!monthObj) return;
  const { jsPDF } = window.jspdf;
  const doc = new jsPDF({ orientation: 'portrait', unit: 'mm', format: 'a4' });
  const isAll = cabangFilter === 'SEMUA';
  const stats = isAll
    ? monthObj
    : ((monthObj.perCabang || []).find((c) => c.namaDepot === cabangFilter) || monthObj);
  drawSummaryPdfPage_(
    doc,
    `LAPORAN BULANAN DEPOT AIR`,
    `Periode: ${formatBulanID(monthObj.bulan)} • ${isAll ? 'Semua Cabang' : 'Depot ' + cabangFilter}`,
    stats,
    isAll ? monthObj.perCabang : [],
    isAll ? monthObj.pengeluaranPusat : 0
  );
  const safeCab = isAll ? 'Semua' : cabangFilter.replace(/\s+/g, '_');
  doc.save(`Laporan_Bulanan_${monthObj.bulan}_${safeCab}.pdf`);
}

function renderAuditCardHtml(o, idx, prefix) {
  const isSinkron = Number(o.selisih) === 0;
  const isMinus = Number(o.selisih) < 0;
  const badgeText = isSinkron
    ? '[✓] SINKRON'
    : (isMinus ? `[⚠] MINUS ${o.selisih} GALON` : `[⚠] LEBIH +${o.selisih} GALON`);
  const cardCls = isSinkron ? 'card-white-sinkron' : 'card-white-minus';
  const badgeCls = isSinkron ? 'badge-blue' : 'badge-orange';
  const selisihHighlight = isSinkron ? '' : 'metric-highlight-orange';

  const pengTotal = Number(o.pengeluaranHariIniTotal) || 0;
  const setoranFisik = o.setoranFisik !== undefined ? Number(o.setoranFisik) : (o.total - pengTotal);

  return `
    <article class="${cardCls}">
      <div class="audit-card-head">
        <div>
          <div class="audit-title">Depot ${escapeHtml(o.namaDepot)} &bull; ${escapeHtml(o.tanggal)}</div>
          <div class="list-item-sub">Meteran: ${formatMeteran(o.meteranAwal)} &rarr; ${formatMeteran(o.meteranAkhir)} L (Keluar ${formatNumber(o.literKeluar)} L)</div>
        </div>
        <span class="badge ${badgeCls}">${badgeText}</span>
      </div>

      <div class="audit-metrics">
        <div class="metric-box">
          <span>QTY Input</span>
          <strong>${formatNumber(o.qtyInput)} gln</strong>
        </div>
        <div class="metric-box metric-highlight">
          <span>QTY Meteran</span>
          <strong class="text-blue">${formatNumber(o.qtyMeteran)} gln</strong>
        </div>
        <div class="metric-box ${selisihHighlight}">
          <span>Selisih</span>
          <strong class="${isSinkron ? 'text-blue' : 'text-orange'}">${o.selisih > 0 ? '+' : ''}${o.selisih} gln</strong>
        </div>
        <div class="metric-box metric-highlight">
          <span>UANG FISIK DISETOR</span>
          <strong class="text-blue">${formatRupiah(setoranFisik)}</strong>
        </div>
      </div>

      <div class="list-item-sub" style="margin-bottom:10px;">
        Rincian: ${formatNumber(o.qtyMeteran)} &times; ${formatRupiah(o.hargaBos)} (${formatRupiah(o.jumlah)}) &minus; Makan ${formatRupiah(o.uangMakan)} = Setoran <strong>${formatRupiah(o.total)}</strong>${pengTotal > 0 ? ` &minus; Pengeluaran Cabang <strong class="text-orange">${formatRupiah(pengTotal)}</strong> = <strong>Disetor ${formatRupiah(setoranFisik)}</strong>` : ''}
        ${prefix === 'b' ? `<br/><strong>Uang Kotor Kasir (Khusus Bos):</strong> <span class="text-blue">${formatRupiah(o.uangKotor || 0)}</span>` : ''}
      </div>

      ${(!isSinkron && o.alasan) ? `
        <div class="audit-reason">[⚠] Alasan / Catatan: ${escapeHtml(o.alasan)}</div>
      ` : ''}

      <div class="audit-actions">
        <button type="button" class="btn btn-primary" data-${prefix}-foto="${idx}">
          <i class="fa-solid fa-camera"></i> LIHAT FOTO METERAN
        </button>
        <button type="button" class="btn btn-outline" data-${prefix}-pdf="${idx}">
          <i class="fa-solid fa-file-pdf"></i> PDF / KIRIM WA
        </button>
      </div>
    </article>
  `;
}

function attachAuditCardHandlers(container, omsetList, pengAll, settingOrList, defaultPj) {
  container.querySelectorAll('[data-k-foto], [data-b-foto]').forEach((btn) => {
    btn.addEventListener('click', () => {
      const idx = Number(btn.dataset.kFoto ?? btn.dataset.bFoto);
      const o = omsetList[idx];
      if (!o) return;
      showPhotoModal({
        title: `Foto Meteran — ${o.namaDepot} (${o.tanggal})`,
        sub: `Klik foto untuk memperbesar. Liter keluar: ${formatNumber(o.literKeluar)} L.`,
        meteranAwal: o.meteranAwal,
        meteranAkhir: o.meteranAkhir,
        idFotoAwal: o.idFotoAwal,
        idFotoAkhir: o.idFotoAkhir
      });
    });
  });

  container.querySelectorAll('[data-k-pdf], [data-b-pdf]').forEach((btn) => {
    btn.addEventListener('click', () => {
      const idx = Number(btn.dataset.kPdf ?? btn.dataset.bPdf);
      const o = omsetList[idx];
      if (!o) return;
      let cfg = Array.isArray(settingOrList)
        ? settingOrList.find((s) => s.namaDepot === o.namaDepot)
        : settingOrList;
      cfg = cfg || { pembagiLiter: 20, noWaBos: '628000000000' };
      const pengHariIni = (pengAll || []).filter((p) => p.namaDepot === o.namaDepot && p.tanggal === o.tanggal);
      const pengTotal = pengHariIni.reduce((acc, p) => acc + (Number(p.nominal) || 0), 0);
      const rekap = {
        ...o,
        pj: defaultPj || '-',
        pembagiLiter: o.qtyMeteran > 0 ? Math.round(o.literKeluar / o.qtyMeteran) : (cfg.pembagiLiter || 20),
        noWaBos: cfg.noWaBos || '628000000000',
        pengeluaranHariIni: pengHariIni,
        pengeluaranHariIniTotal: pengTotal,
        setoranFisik: Number(o.total) - pengTotal
      };
      openRekapPdfModal(rekap, false);
    });
  });
}

// =========================================================================
// 8. KALKULASI LIVE KASIR, TUTUP BUKU & STOK TANGKI
// =========================================================================

function updateKasirSubtotal() {
  const qty = Math.max(0, parseInt($('k-trx-qty').value, 10) || 0);
  const harga = Math.max(0, parseInt($('k-trx-harga').value, 10) || 0);
  $('k-trx-subtotal').textContent = formatRupiah(qty * harga);
}

function updateTutupBukuCalc() {
  const data = state.dashboard;
  if (!data || data.role !== 'KARYAWAN') return;

  const meteranAwal = Math.round(Number(data.sesiAktif.meteranAwal) || 0);
  const pembagiLiter = Number(data.setting.pembagiLiter) || 20;
  const tarifBos = Number(data.setting.tarifBos) || 3000;
  const uangMakan = Number(data.setting.uangMakan) || 0;
  const pengeluaranSesi = Number(data.ringkasanSesi.pengeluaranSesi) || 0;
  const qtyInput = Number(data.ringkasanSesi.qtyInput) || 0;

  const rawAkhir = $('k-tutup-akhir').value.trim();
  const meteranAkhir = parseMeteranInt(rawAkhir);

  $('k-calc-pembagi').textContent = `${pembagiLiter} L/gln`;
  $('k-calc-qty-input').textContent = `${qtyInput} galon`;
  $('k-calc-makan').textContent = `- ${formatRupiah(uangMakan)}`;
  $('k-calc-pengeluaran-sesi').textContent = `- ${formatRupiah(pengeluaranSesi)}`;

  if (!rawAkhir || isNaN(meteranAkhir)) {
    $('k-calc-box').className = 'calc-card status-sinkron';
    $('k-calc-status-badge').className = 'badge badge-blue';
    $('k-calc-status-badge').textContent = '[✓] MENUNGGU INPUT';
    $('k-calc-liter').textContent = '0 L';
    $('k-calc-qty-meteran').textContent = '0 galon';
    $('k-calc-selisih').textContent = '0 galon';
    $('k-calc-formula-label').textContent = `0 galon × ${formatRupiah(tarifBos)}`;
    $('k-calc-jumlah').textContent = 'Rp0';
    $('k-calc-setoran-sebelum').textContent = formatRupiah(-uangMakan);
    $('k-calc-total').textContent = formatRupiah(-uangMakan - pengeluaranSesi);
    $('k-calc-warning').classList.add('hidden');
    $('k-alasan-group').classList.add('hidden');
    return;
  }

  if (meteranAkhir < meteranAwal) {
    $('k-calc-box').className = 'calc-card status-minus';
    $('k-calc-status-badge').className = 'badge badge-orange';
    $('k-calc-status-badge').textContent = '[⚠] ANGKA TIDAK VALID';
    $('k-calc-liter').textContent = '-';
    $('k-calc-qty-meteran').textContent = '-';
    $('k-calc-selisih').textContent = '-';
    $('k-calc-warning').classList.remove('hidden');
    $('k-calc-warning-text').textContent = `Meteran Akhir (${formatMeteran(meteranAkhir)} L) tidak boleh lebih kecil dari Meteran Awal (${formatMeteran(meteranAwal)} L).`;
    $('k-alasan-group').classList.add('hidden');
    return;
  }

  const literKeluar = Math.round(meteranAkhir - meteranAwal);
  const qtyMeteran = Math.round(literKeluar / pembagiLiter);
  const selisih = qtyInput - qtyMeteran;
  const jumlah = qtyMeteran * tarifBos;
  const total = jumlah - uangMakan;
  const setoranFisik = total - pengeluaranSesi;

  $('k-calc-liter').textContent = `${formatNumber(literKeluar)} L`;
  $('k-calc-qty-meteran').textContent = `${formatNumber(qtyMeteran)} galon`;
  $('k-calc-selisih').textContent = `${selisih > 0 ? '+' : ''}${selisih} galon`;
  $('k-calc-formula-label').textContent = `${formatNumber(qtyMeteran)} galon × ${formatRupiah(tarifBos)}`;
  $('k-calc-jumlah').textContent = formatRupiah(jumlah);
  $('k-calc-setoran-sebelum').textContent = formatRupiah(total);
  $('k-calc-total').textContent = formatRupiah(setoranFisik);

  if (selisih === 0) {
    $('k-calc-box').className = 'calc-card status-sinkron';
    $('k-calc-status-badge').className = 'badge badge-blue';
    $('k-calc-status-badge').textContent = '[✓] SINKRON';
    $('k-calc-warning').classList.add('hidden');
    $('k-alasan-group').classList.add('hidden');
  } else {
    $('k-calc-box').className = 'calc-card status-minus';
    $('k-calc-status-badge').className = 'badge badge-orange';
    $('k-calc-status-badge').textContent = selisih < 0 ? `[⚠] MINUS ${selisih} GALON` : `[⚠] LEBIH +${selisih} GALON`;
    $('k-calc-warning').classList.remove('hidden');
    $('k-calc-warning-text').textContent = selisih < 0
      ? `Terdeteksi MINUS ${selisih} galon. Anda tetap bisa klik Simpan Tutup Buku — pilih alasan di bawah agar tercatat rapi untuk Bos.`
      : `Terdeteksi selisih lebih +${selisih} galon dari meteran. Anda tetap bisa lanjut Tutup Buku, silakan pilih/tulis alasannya.`;
    $('k-alasan-group').classList.remove('hidden');
  }
}

function updateStokConvert(inputId, outId) {
  const val = parseMeteran($(inputId).value);
  if (isNaN(val) || val <= 0) {
    $(outId).innerHTML = `<i class="fa-solid fa-arrows-left-right"></i> Konversi Otomatis: 0 Liter`;
    return;
  }
  const liters = Math.round(val * 1000);
  $(outId).innerHTML = `<i class="fa-solid fa-arrows-left-right"></i> Konversi Otomatis: <strong>${formatNumber(liters)} Liter</strong> (${val.toLocaleString('id-ID')} m³)`;
}

// =========================================================================
// 9. AKSI PENGGUNA (LOGIN, KASIR, BUKA TOKO, TUTUP BUKU, KAS, STOK)
// =========================================================================

async function handleLoginSubmit(e) {
  e.preventDefault();
  const username = $('login-username').value.trim();
  const password = $('login-password').value;
  if (!username || !password) {
    Swal.fire({ icon: 'warning', title: 'Lengkapi Data', text: 'Username dan password wajib diisi.' });
    return;
  }
  showLoading('Memverifikasi akun...');
  try {
    const res = await apiCall('login', { username, password });
    state.token = res.token;
    state.user = res.user;
    if (res.spreadsheetUrl) state.spreadsheetUrl = res.spreadsheetUrl;
    saveSession();
    $('login-password').value = '';
    await loadDashboard(false);
  } catch (err) {
    Swal.fire({ icon: 'error', title: 'Login Gagal', text: err.message });
  } finally {
    hideLoading();
  }
}

async function handleLogout() {
  const res = await Swal.fire({
    icon: 'question',
    title: 'Keluar dari Aplikasi?',
    showCancelButton: true,
    confirmButtonText: 'Ya, Keluar',
    cancelButtonText: 'Batal'
  });
  if (!res.isConfirmed) return;
  clearSession();
  showView('login');
}

async function handleFotoBukaSelected(e) {
  const file = e.target.files && e.target.files[0];
  e.target.value = '';
  if (!file || !state.dashboard) return;

  showLoading('Mengompres & mengunggah foto buka toko...');
  try {
    const compressed = await compressAndWatermarkImage(file, state.dashboard.cabang, 'BUKA');
    const res = await apiCall('bukaToko', {
      cabang: state.dashboard.cabang,
      fotoBase64: compressed,
      mimeType: 'image/jpeg'
    });
    await loadDashboard(false);
    Swal.fire({
      icon: 'success',
      title: 'Foto Buka Toko Tersimpan!',
      text: res.message
    });
  } catch (err) {
    Swal.fire({ icon: 'error', title: 'Gagal Upload Foto', text: err.message });
  } finally {
    hideLoading();
  }
}

async function handleSimpanTransaksi(e) {
  e.preventDefault();
  const qtyGalon = parseInt($('k-trx-qty').value, 10);
  const hargaJual = parseInt($('k-trx-harga').value, 10);
  if (!qtyGalon || qtyGalon <= 0) {
    Swal.fire({ icon: 'warning', title: 'Jumlah Tidak Valid', text: 'Masukkan jumlah galon minimal 1.' });
    return;
  }
  if (isNaN(hargaJual) || hargaJual < 0) {
    Swal.fire({ icon: 'warning', title: 'Harga Tidak Valid', text: 'Masukkan harga jual per galon yang valid.' });
    return;
  }

  const btn = $('k-btn-simpan-trx');
  btn.disabled = true;
  showLoading('Menyimpan transaksi...');
  try {
    const res = await apiCall('simpanTransaksi', {
      cabang: state.dashboard.cabang,
      qtyGalon,
      hargaJual
    });
    $('k-trx-qty').value = '1';
    updateKasirSubtotal();
    await loadDashboard(false);
    Swal.fire({
      toast: true,
      position: 'top-end',
      icon: 'success',
      title: res.message,
      showConfirmButton: false,
      timer: 2200
    });
  } catch (err) {
    Swal.fire({ icon: 'error', title: 'Gagal Simpan', text: err.message });
  } finally {
    btn.disabled = false;
    hideLoading();
  }
}

async function handleDeleteTransaksi(idTrx) {
  const conf = await Swal.fire({
    icon: 'warning',
    title: 'Hapus Transaksi Ini?',
    text: 'Data penjualan yang salah ketik akan dihapus dari sesi berjalan.',
    showCancelButton: true,
    confirmButtonText: 'Ya, Hapus',
    cancelButtonText: 'Batal'
  });
  if (!conf.isConfirmed) return;

  showLoading('Menghapus transaksi...');
  try {
    await apiCall('hapusTransaksi', { idTrx });
    await loadDashboard(false);
    Swal.fire({
      toast: true,
      position: 'top-end',
      icon: 'success',
      title: 'Transaksi dihapus',
      showConfirmButton: false,
      timer: 1800
    });
  } catch (err) {
    Swal.fire({ icon: 'error', title: 'Gagal Hapus', text: err.message });
  } finally {
    hideLoading();
  }
}

async function handleFotoTutupSelected(e) {
  const file = e.target.files && e.target.files[0];
  e.target.value = '';
  if (!file || !state.dashboard) return;

  showLoading('Mengompres & memberi watermark foto...');
  try {
    const compressed = await compressAndWatermarkImage(file, state.dashboard.cabang, 'TUTUP');
    state.fotoTutupBase64 = compressed;
    $('k-tutup-preview-img').src = compressed;
    $('k-tutup-preview-wrap').classList.remove('hidden');
    $('k-btn-foto-tutup').innerHTML = '<i class="fa-solid fa-check"></i> FOTO AKHIR SIAP (KLIK UNTUK ULANGI)';
    const kb = Math.round((compressed.length * 3) / 4 / 1024);
    $('k-tutup-preview-info').innerHTML = `<i class="fa-solid fa-circle-check"></i> Siap dikirim (~${kb} KB, ber-watermark)`;
  } catch (err) {
    Swal.fire({ icon: 'error', title: 'Gagal Proses Foto', text: err.message });
  } finally {
    hideLoading();
  }
}

async function handleSimpanTutupBuku(e) {
  e.preventDefault();
  if (!state.dashboard) return;

  const meteranAwal = Math.round(Number(state.dashboard.sesiAktif.meteranAwal) || 0);
  const meteranAkhirRaw = $('k-tutup-akhir').value.trim();
  const meteranAkhir = parseMeteranInt(meteranAkhirRaw);

  if (!meteranAkhirRaw || isNaN(meteranAkhir)) {
    Swal.fire({ icon: 'warning', title: 'Meteran Akhir Kosong', text: 'Isi angka meteran akhir (Liter) terlebih dahulu.' });
    return;
  }
  if (meteranAkhir < meteranAwal) {
    Swal.fire({
      icon: 'error',
      title: 'Angka Meteran Ditolak',
      text: `Meteran Akhir (${formatMeteran(meteranAkhir)} L) tidak boleh lebih kecil dari Meteran Awal (${formatMeteran(meteranAwal)} L).`
    });
    return;
  }
  if (!state.fotoTutupBase64) {
    Swal.fire({
      icon: 'warning',
      title: 'Foto Meteran Akhir Wajib',
      text: 'Ambil foto meteran tutup buku langsung dari kamera terlebih dahulu.'
    });
    return;
  }

  const alasan = $('k-tutup-alasan').value.trim();
  const conf = await Swal.fire({
    icon: 'question',
    title: 'Konfirmasi Tutup Buku?',
    html: `Meteran: <strong>${formatMeteran(meteranAwal)} &rarr; ${formatMeteran(meteranAkhir)} L</strong><br/>Setelah disimpan, sesi aktif otomatis pindah ke hari besok.`,
    showCancelButton: true,
    confirmButtonText: 'Ya, Tutup Buku',
    cancelButtonText: 'Cek Lagi'
  });
  if (!conf.isConfirmed) return;

  const btn = $('k-btn-simpan-tutup');
  btn.disabled = true;
  showLoading('Menyimpan tutup buku & foto ke Google Drive...');
  try {
    const res = await apiCall('tutupBuku', {
      cabang: state.dashboard.cabang,
      meteranAkhir: meteranAkhirRaw,
      alasan,
      fotoBase64: state.fotoTutupBase64,
      mimeType: 'image/jpeg'
    });

    // Reset form tutup buku
    $('k-tutup-akhir').value = '';
    $('k-tutup-alasan').value = '';
    state.fotoTutupBase64 = '';
    $('k-tutup-preview-wrap').classList.add('hidden');
    $('k-btn-foto-tutup').innerHTML = '<i class="fa-solid fa-camera"></i> AMBIL FOTO METERAN AKHIR';
    document.querySelectorAll('.reason-chips .chip-btn').forEach((c) => c.classList.remove('active'));

    await loadDashboard(false);
    openRekapPdfModal(res.rekap, true);
  } catch (err) {
    Swal.fire({ icon: 'error', title: 'Gagal Tutup Buku', text: err.message });
  } finally {
    btn.disabled = false;
    hideLoading();
  }
}

async function handleSimpanPengeluaranKaryawan(e) {
  e.preventDefault();
  const nominal = parseInt($('k-peng-nominal').value, 10);
  const keterangan = $('k-peng-ket').value.trim();
  if (!nominal || nominal <= 0 || !keterangan) {
    Swal.fire({ icon: 'warning', title: 'Lengkapi Data', text: 'Nominal dan keterangan wajib diisi.' });
    return;
  }
  showLoading('Menyimpan pengeluaran...');
  try {
    const res = await apiCall('simpanPengeluaran', {
      cabang: state.dashboard.cabang,
      nominal,
      keterangan
    });
    $('k-form-pengeluaran').reset();
    await loadDashboard(false);
    Swal.fire({ icon: 'success', title: 'Berhasil', text: res.message });
  } catch (err) {
    Swal.fire({ icon: 'error', title: 'Gagal Simpan', text: err.message });
  } finally {
    hideLoading();
  }
}

async function handleSimpanStokKaryawan(e) {
  e.preventDefault();
  const volume = $('k-stok-vol').value.trim();
  const catatan = $('k-stok-catatan').value.trim();
  if (!volume || isNaN(parseMeteran(volume)) || parseMeteran(volume) <= 0) {
    Swal.fire({ icon: 'warning', title: 'Volume Tidak Valid', text: 'Masukkan volume air dalam satuan kubik (m³), lebih dari 0.' });
    return;
  }
  showLoading('Menyimpan stok air tangki...');
  try {
    const res = await apiCall('simpanStokTangki', {
      cabang: state.dashboard.cabang,
      volume,
      satuan: 'M3',
      catatan
    });
    $('k-form-stok').reset();
    updateStokConvert('k-stok-vol', 'k-stok-convert');
    await loadDashboard(false);
    Swal.fire({ icon: 'success', title: 'Stok Tangki Bertambah', text: res.message });
  } catch (err) {
    Swal.fire({ icon: 'error', title: 'Gagal Simpan', text: err.message });
  } finally {
    hideLoading();
  }
}

async function handleSimpanStokBos(e) {
  e.preventDefault();
  const cabang = $('b-stok-cabang').value;
  const volume = $('b-stok-vol').value.trim();
  const tanggal = $('b-stok-tanggal').value;
  const catatan = $('b-stok-catatan').value.trim();
  if (!volume || isNaN(parseMeteran(volume)) || parseMeteran(volume) <= 0) {
    Swal.fire({ icon: 'warning', title: 'Volume Tidak Valid', text: 'Masukkan volume air dalam satuan kubik (m³), lebih dari 0.' });
    return;
  }
  showLoading('Menyimpan kiriman air tangki...');
  try {
    const res = await apiCall('simpanStokTangki', {
      cabang,
      volume,
      satuan: 'M3',
      tanggal,
      catatan
    });
    $('b-stok-vol').value = '';
    $('b-stok-catatan').value = '';
    updateStokConvert('b-stok-vol', 'b-stok-convert');
    await loadDashboard(false);
    Swal.fire({ icon: 'success', title: 'Berhasil Dicatat', text: res.message });
  } catch (err) {
    Swal.fire({ icon: 'error', title: 'Gagal Simpan', text: err.message });
  } finally {
    hideLoading();
  }
}

async function handleSimpanPengeluaranBos(e) {
  e.preventDefault();
  const cabang = $('b-peng-cabang').value;
  const nominal = parseInt($('b-peng-nominal').value, 10);
  const tanggal = $('b-peng-tanggal').value;
  const keterangan = $('b-peng-ket').value.trim();
  if (!nominal || nominal <= 0 || !keterangan) {
    Swal.fire({ icon: 'warning', title: 'Lengkapi Data', text: 'Nominal dan keterangan wajib diisi.' });
    return;
  }
  showLoading('Menyimpan pengeluaran...');
  try {
    const res = await apiCall('simpanPengeluaran', {
      cabang,
      nominal,
      tanggal,
      keterangan
    });
    $('b-peng-nominal').value = '';
    $('b-peng-ket').value = '';
    await loadDashboard(false);
    Swal.fire({ icon: 'success', title: 'Berhasil Dicatat', text: res.message });
  } catch (err) {
    Swal.fire({ icon: 'error', title: 'Gagal Simpan', text: err.message });
  } finally {
    hideLoading();
  }
}

// =========================================================================
// 10. INISIALISASI EVENT LISTENER
// =========================================================================

function initEvents() {
  // Login
  $('form-login').addEventListener('submit', handleLoginSubmit);
  $('btn-toggle-pw').addEventListener('click', () => {
    const inp = $('login-password');
    const isPw = inp.type === 'password';
    inp.type = isPw ? 'text' : 'password';
    $('btn-toggle-pw').innerHTML = isPw
      ? '<i class="fa-solid fa-eye-slash"></i>'
      : '<i class="fa-solid fa-eye"></i>';
  });

  // Topbar actions
  $('k-btn-refresh').addEventListener('click', () => loadDashboard(true));
  $('k-btn-logout').addEventListener('click', handleLogout);
  $('b-btn-refresh').addEventListener('click', () => loadDashboard(true));
  $('b-btn-logout').addEventListener('click', handleLogout);

  // Tabs
  document.querySelectorAll('[data-ktab]').forEach((btn) => {
    btn.addEventListener('click', () => switchKaryawanTab(btn.dataset.ktab));
  });
  document.querySelectorAll('[data-btab]').forEach((btn) => {
    btn.addEventListener('click', () => switchBosTab(btn.dataset.btab));
  });

  // Buka Toko Kamera
  $('k-btn-foto-buka').addEventListener('click', () => $('k-input-foto-buka').click());
  $('k-input-foto-buka').addEventListener('change', handleFotoBukaSelected);
  $('k-btn-lihat-foto-buka').addEventListener('click', () => {
    const s = state.dashboard?.sesiAktif;
    if (!s) return;
    showPhotoModal({
      title: `Foto Buka Toko — ${s.namaDepot} (${s.tanggalSesi})`,
      sub: `Waktu buka: ${s.waktuBuka}`,
      meteranAwal: s.meteranAwal,
      meteranAkhir: undefined,
      idFotoAwal: s.idFotoAwal,
      idFotoAkhir: ''
    });
  });

  // Kasir quick qty buttons & preset harga
  document.querySelectorAll('.quick-btn[data-qty]').forEach((btn) => {
    btn.addEventListener('click', () => {
      $('k-trx-qty').value = btn.dataset.qty;
      document.querySelectorAll('.quick-btn').forEach((b) => b.classList.remove('active'));
      btn.classList.add('active');
      updateKasirSubtotal();
    });
  });
  $('k-btn-qty-custom').addEventListener('click', () => {
    document.querySelectorAll('.quick-btn').forEach((b) => b.classList.remove('active'));
    $('k-btn-qty-custom').classList.add('active');
    $('k-trx-qty').focus();
    $('k-trx-qty').select();
  });
  document.querySelectorAll('.price-presets .chip-btn').forEach((btn) => {
    btn.addEventListener('click', () => {
      $('k-trx-harga').value = btn.dataset.harga;
      document.querySelectorAll('.price-presets .chip-btn').forEach((b) => b.classList.remove('active'));
      btn.classList.add('active');
      updateKasirSubtotal();
    });
  });
  $('k-trx-qty').addEventListener('input', updateKasirSubtotal);
  $('k-trx-harga').addEventListener('input', updateKasirSubtotal);
  $('k-form-trx').addEventListener('submit', handleSimpanTransaksi);

  // Tutup Buku Kamera & Live Calc
  $('k-btn-foto-tutup').addEventListener('click', () => $('k-input-foto-tutup').click());
  $('k-btn-retake-tutup').addEventListener('click', () => $('k-input-foto-tutup').click());
  $('k-input-foto-tutup').addEventListener('change', handleFotoTutupSelected);
  $('k-tutup-akhir').addEventListener('input', updateTutupBukuCalc);
  document.querySelectorAll('.reason-chips .chip-btn').forEach((btn) => {
    btn.addEventListener('click', () => {
      document.querySelectorAll('.reason-chips .chip-btn').forEach((b) => b.classList.remove('active'));
      btn.classList.add('active');
      const reason = btn.dataset.alasan;
      if (reason === 'Lainnya') {
        $('k-tutup-alasan').value = '';
        $('k-tutup-alasan').focus();
      } else {
        $('k-tutup-alasan').value = reason;
      }
    });
  });
  $('k-form-tutup').addEventListener('submit', handleSimpanTutupBuku);

  // Pengeluaran & Air Tangki Karyawan
  $('k-form-pengeluaran').addEventListener('submit', handleSimpanPengeluaranKaryawan);
  $('k-form-stok').addEventListener('submit', handleSimpanStokKaryawan);
  $('k-stok-vol').addEventListener('input', () => updateStokConvert('k-stok-vol', 'k-stok-convert'));

  // Filter Bos
  document.querySelectorAll('#b-branch-pills .pill-btn').forEach((btn) => {
    btn.addEventListener('click', () => {
      document.querySelectorAll('#b-branch-pills .pill-btn').forEach((b) => b.classList.remove('active'));
      btn.classList.add('active');
      state.bosFilter.cabang = btn.dataset.cabang;
      loadDashboard(true);
    });
  });
  $('b-filter-bulan').addEventListener('change', () => {
    state.bosFilter.bulan = $('b-filter-bulan').value;
    if (state.bosFilter.bulan) {
      state.bosFilter.tanggal = '';
      $('b-filter-tanggal').value = '';
    }
    loadDashboard(true);
  });
  $('b-filter-tanggal').addEventListener('change', () => {
    state.bosFilter.tanggal = $('b-filter-tanggal').value;
    if (state.bosFilter.tanggal) {
      state.bosFilter.bulan = '';
      $('b-filter-bulan').value = '';
    }
    loadDashboard(true);
  });
  $('b-btn-reset-filter').addEventListener('click', () => {
    state.bosFilter = { cabang: 'SEMUA', bulan: '', tanggal: '' };
    $('b-filter-bulan').value = '';
    $('b-filter-tanggal').value = '';
    document.querySelectorAll('#b-branch-pills .pill-btn').forEach((b) => {
      b.classList.toggle('active', b.dataset.cabang === 'SEMUA');
    });
    loadDashboard(true);
  });

  // Input Cepat Bos
  const today = getLocalDateStr();
  $('b-stok-tanggal').value = today;
  $('b-peng-tanggal').value = today;
  $('b-stok-vol').addEventListener('input', () => updateStokConvert('b-stok-vol', 'b-stok-convert'));
  $('b-form-stok').addEventListener('submit', handleSimpanStokBos);
  $('b-form-peng').addEventListener('submit', handleSimpanPengeluaranBos);

  // Laporan Bulanan & Keseluruhan Bos
  $('b-btn-pdf-keseluruhan').addEventListener('click', () => {
    downloadLaporanKeseluruhanPdf(state.dashboard?.laporanKeseluruhan);
  });
  document.querySelectorAll('#b-laporan-branch-pills .pill-btn').forEach((btn) => {
    btn.addEventListener('click', () => {
      document.querySelectorAll('#b-laporan-branch-pills .pill-btn').forEach((b) => b.classList.remove('active'));
      btn.classList.add('active');
      state.laporanCabang = btn.dataset.lcabang;
      if (state.dashboard && state.dashboard.role === 'OWNER') {
        renderBosLaporan(state.dashboard);
      }
    });
  });

  // Modal close handlers
  document.querySelectorAll('[data-close-modal]').forEach((btn) => {
    btn.addEventListener('click', () => closeModal(btn.dataset.closeModal));
  });
  document.querySelectorAll('.modal-backdrop').forEach((backdrop) => {
    backdrop.addEventListener('click', (e) => {
      if (e.target === backdrop) closeModal(backdrop.id);
    });
  });

  // Modal PDF actions
  $('btn-share-pdf-wa').addEventListener('click', () => shareRekapPdfWA(state.currentRekapPdf));
  $('btn-download-pdf').addEventListener('click', () => downloadRekapPdf(state.currentRekapPdf));
  $('btn-share-wa-text').addEventListener('click', () => {
    const r = state.currentRekapPdf;
    if (!r) return;
    const cleanWa = String(r.noWaBos || '').replace(/[^\d]/g, '');
    window.open(`https://wa.me/${cleanWa}?text=${encodeURIComponent(buildWaSummaryText(r))}`, '_blank', 'noopener');
  });

  // Tombol Install Aplikasi PWA (Android & iPhone)
  document.querySelectorAll('[data-install-app]').forEach((btn) => {
    btn.addEventListener('click', handleInstallAppClick);
  });
}

// =========================================================================
// 10B. INSTALL APLIKASI PWA (ANDROID, IPHONE & DESKTOP)
// =========================================================================

function isStandaloneApp() {
  return window.matchMedia('(display-mode: standalone)').matches || window.navigator.standalone === true;
}

function detectInstallPlatform() {
  const ua = navigator.userAgent || '';
  const isIOS = /iPad|iPhone|iPod/.test(ua) || (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1);
  const isAndroid = /Android/i.test(ua);
  const isInApp = /FBAN|FBAV|Instagram|Line\/|MicroMessenger|Twitter|WhatsApp|wv\)/i.test(ua);
  const isIOSNonSafari = isIOS && /CriOS|FxiOS|EdgiOS|OPiOS|DuckDuckGo|FBAN|FBAV|Instagram|WhatsApp/i.test(ua);
  return { isIOS, isAndroid, isInApp, isIOSNonSafari };
}

function updateInstallButtonsVisibility() {
  const installed = isStandaloneApp();
  document.querySelectorAll('[data-install-app]').forEach((btn) => {
    btn.classList.toggle('hidden', installed);
  });
}

async function copyAppLinkToClipboard() {
  const url = `${window.location.origin}${window.location.pathname}`;
  try {
    await navigator.clipboard.writeText(url);
    Swal.fire({
      toast: true,
      position: 'top-end',
      icon: 'success',
      title: 'Link aplikasi disalin!',
      showConfirmButton: false,
      timer: 2000
    });
  } catch {
    Swal.fire({ icon: 'info', title: 'Salin Link Ini', input: 'text', inputValue: url, confirmButtonText: 'Tutup' });
  }
}

async function handleInstallAppClick() {
  if (isStandaloneApp()) {
    Swal.fire({ icon: 'success', title: 'Sudah Terinstall', text: 'Aplikasi Depot Air sudah berjalan dalam mode terinstall.' });
    return;
  }

  // Jalur 1: Native 1-klik Install Prompt (Chrome Android, Samsung Internet, Edge, Desktop)
  if (state.deferredInstallPrompt) {
    try {
      state.deferredInstallPrompt.prompt();
      const choice = await state.deferredInstallPrompt.userChoice;
      if (choice && choice.outcome === 'accepted') {
        state.deferredInstallPrompt = null;
        updateInstallButtonsVisibility();
      }
      return;
    } catch {
      // Lanjut ke panduan manual
    }
  }

  const { isIOS, isIOSNonSafari, isInApp } = detectInstallPlatform();

  // Jalur 2: iPhone / iPad (iOS)
  if (isIOS) {
    const warnHtml = (isIOSNonSafari || isInApp)
      ? `<div class="install-hint-warn">[⚠] Anda sedang membuka lewat browser dalam aplikasi / bukan Safari. <strong>Salin link lalu buka di Safari</strong> agar tombol Tambah ke Layar Utama muncul.</div>`
      : '';
    const res = await Swal.fire({
      title: 'Install di iPhone / iPad',
      html: `
        ${warnHtml}
        <ol class="install-steps-list">
          <li><span class="install-step-num">1</span><span>Tekan tombol <strong>Share</strong> (<i class="fa-solid fa-arrow-up-from-bracket"></i> kotak panah ke atas) di bagian bawah layar <strong>Safari</strong>.</span></li>
          <li><span class="install-step-num">2</span><span>Geser menu ke bawah lalu pilih <strong>"Tambahkan ke Layar Utama"</strong> (<em>Add to Home Screen</em>).</span></li>
          <li><span class="install-step-num">3</span><span>Tekan <strong>"Tambah"</strong> (<em>Add</em>) di pojok kanan atas. Ikon <strong>Depot Air</strong> langsung muncul di layar utama!</span></li>
        </ol>
      `,
      showCancelButton: true,
      confirmButtonText: 'Mengerti',
      cancelButtonText: 'Salin Link'
    });
    if (res.dismiss === Swal.DismissReason.cancel) {
      copyAppLinkToClipboard();
    }
    return;
  }

  // Jalur 3: Android tanpa popup otomatis (Browser bawaan Xiaomi/Oppo/Vivo, Firefox, atau dari WhatsApp)
  const warnHtml = isInApp
    ? `<div class="install-hint-warn">[⚠] Terdeteksi dibuka dari dalam aplikasi (misal WhatsApp). <strong>Salin link lalu buka di Google Chrome</strong> agar bisa di-install.</div>`
    : '';
  const res = await Swal.fire({
    title: 'Install di HP Android / Laptop',
    html: `
      ${warnHtml}
      <ol class="install-steps-list">
        <li><span class="install-step-num">1</span><span>Pastikan halaman ini dibuka di <strong>Google Chrome</strong>, <strong>Samsung Internet</strong>, atau <strong>Edge</strong>.</span></li>
        <li><span class="install-step-num">2</span><span>Tekan ikon menu <strong>titik tiga (⋮)</strong> atau ikon menu garis tiga di pojok browser.</span></li>
        <li><span class="install-step-num">3</span><span>Pilih <strong>"Install aplikasi"</strong> atau <strong>"Tambahkan ke layar utama"</strong>, lalu tekan <strong>Install</strong>.</span></li>
      </ol>
    `,
    showCancelButton: true,
    confirmButtonText: 'Mengerti',
    cancelButtonText: 'Salin Link'
  });
  if (res.dismiss === Swal.DismissReason.cancel) {
    copyAppLinkToClipboard();
  }
}

window.addEventListener('beforeinstallprompt', (e) => {
  e.preventDefault();
  state.deferredInstallPrompt = e;
  updateInstallButtonsVisibility();
});

window.addEventListener('appinstalled', () => {
  state.deferredInstallPrompt = null;
  updateInstallButtonsVisibility();
  Swal.fire({
    toast: true,
    position: 'top-end',
    icon: 'success',
    title: 'Aplikasi Depot Air berhasil di-install!',
    showConfirmButton: false,
    timer: 3000
  });
});

if ('serviceWorker' in navigator) {
  window.addEventListener('load', () => {
    navigator.serviceWorker.register('./sw.js').catch(() => {
      // Abaikan jika browser membatasi SW
    });
  });
}

// =========================================================================
// 11. BOOTSTRAP
// =========================================================================

document.addEventListener('DOMContentLoaded', () => {
  initEvents();
  updateInstallButtonsVisibility();
  updateKasirSubtotal();
  if (loadSession()) {
    loadDashboard(true);
  } else {
    showView('login');
  }
});
