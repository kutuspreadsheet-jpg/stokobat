/**
 * E-Kartu Stok Farmasi - Core Backend (Code.gs)
 * Brand System: Kutuspreadsheet
 * Design: Flat Modern / Clean SaaS Dashboard (Tosca Palette)
 * Architecture: Optimized On-The-Fly Calculations for Real-Time Multi-Period Filtering
 *
 * =========================================================================
 * REVISI LOG:
 * - Kolom "No. Batch" di Stok_Masuk diganti fungsinya jadi "Sumber Dana"
 * - Tambah kolom baru "Nomor Dokumen" di Stok_Masuk
 * - Tambah kolom baru "Sumber Dana" di Stok_Keluar
 * - Sheet baru "Sumber_Dana" sebagai master list dropdown (bisa nambah manual)
 * - Menu baru "Laporan": recap dinamis by periode + sumber dana + KPI
 * - Fitur cetak PDF laporan (generate asli via Google Docs -> PDF export)
 * =========================================================================
 */

function doGet(e) {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('E-Kartu Stok Farmasi')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * Core Database Config - Auto Match with User Sheet Names
 */
const CONFIG = {
  spreadsheetId: SpreadsheetApp.getActiveSpreadsheet().getId(),
  sheets: {
    dataObat: "Data_Obat",
    stokMasuk: "Stok_Masuk",
    stokKeluar: "Stok_Keluar",
    sumberDana: "Sumber_Dana"
  }
};

function getSpreadsheet() {
  if (CONFIG.spreadsheetId) {
    return SpreadsheetApp.openById(CONFIG.spreadsheetId);
  }
  return SpreadsheetApp.getActiveSpreadsheet();
}

/**
 * Helper to generate cache keys based on filters
 */
function getCacheKey(filter) {
  return "dash_data_" + filter.type + "_" + (filter.year || "all") + "_" + (filter.month || "all");
}

/**
 * Clear cached dashboard components when mutation occurs
 */
function clearDashboardCache() {
  try {
    const cache = CacheService.getScriptCache();
    cache.remove("initial_metadata");
    cache.remove("dash_data_all_time_all_all");
    cache.remove("dash_data_year_" + new Date().getFullYear() + "_all");
    cache.remove("dash_data_month_" + new Date().getFullYear() + "_" + (new Date().getMonth() + 1));
  } catch(e) {
    Logger.log("Cache clear error: " + e.toString());
  }
}

/**
 * =========================================================================
 * SUMBER DANA MANAGEMENT
 * =========================================================================
 */

/**
 * Ambil daftar Sumber Dana mentah dari sheet. Auto-create sheet jika belum ada.
 */
function getSumberDanaListRaw() {
  const ss = getSpreadsheet();
  let sheet = ss.getSheetByName(CONFIG.sheets.sumberDana);
  if (!sheet) {
    sheet = ss.insertSheet(CONFIG.sheets.sumberDana);
    sheet.appendRow(["Sumber Dana"]);
    return [];
  }
  if (sheet.getLastRow() <= 1) return [];
  return sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues().flat().filter(String);
}

/**
 * Tambah opsi Sumber Dana baru (dipanggil dari dropdown "+ Tambah Baru" di form)
 */
function addSumberDana(nama) {
  try {
    nama = (nama || '').toString().trim();
    if (!nama) return { success: false, error: "Nama sumber dana tidak boleh kosong." };

    const ss = getSpreadsheet();
    let sheet = ss.getSheetByName(CONFIG.sheets.sumberDana);
    if (!sheet) {
      sheet = ss.insertSheet(CONFIG.sheets.sumberDana);
      sheet.appendRow(["Sumber Dana"]);
    }

    const existing = getSumberDanaListRaw();
    const dup = existing.find(x => x.toLowerCase() === nama.toLowerCase());
    if (dup) {
      return { success: true, msg: "Sumber dana '" + dup + "' sudah ada, langsung dipakai.", sumberDanaList: existing, selected: dup };
    }

    sheet.appendRow([nama]);
    clearDashboardCache();

    return { success: true, msg: "Sumber Dana '" + nama + "' berhasil ditambahkan!", sumberDanaList: getSumberDanaListRaw(), selected: nama };
  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

/**
 * Hitung sisa stok per Sumber Dana untuk 1 kode obat tertentu (real-time, tidak di-cache).
 * Dipakai supaya dropdown Sumber Dana di form Stok Keluar cuma nampilin opsi yang
 * masih ada sisa stoknya untuk obat yang dipilih.
 * @param {string} kodeObat
 * @returns {Object} { success, data: [{ sumberDana, sisa }, ...] } diurutkan dari sisa terbanyak
 */
function getSumberDanaStokByObat(kodeObat) {
  try {
    const ss = getSpreadsheet();
    const masukSheet = ss.getSheetByName(CONFIG.sheets.stokMasuk);
    const keluarSheet = ss.getSheetByName(CONFIG.sheets.stokKeluar);

    const masukData = masukSheet && masukSheet.getLastRow() > 1 ?
      masukSheet.getRange(2, 1, masukSheet.getLastRow() - 1, 7).getValues() : [];
    const keluarData = keluarSheet && keluarSheet.getLastRow() > 1 ?
      keluarSheet.getRange(2, 1, keluarSheet.getLastRow() - 1, 6).getValues() : [];

    let stokPerSumberDana = {};

    masukData.forEach(r => {
      const kode = r[2];
      const qty = Number(r[3]) || 0;
      const sd = r[4] || '-';
      if (kode !== kodeObat) return;
      stokPerSumberDana[sd] = (stokPerSumberDana[sd] || 0) + qty;
    });

    keluarData.forEach(r => {
      const kode = r[2];
      const qty = Number(r[3]) || 0;
      const sd = r[5] || '-';
      if (kode !== kodeObat) return;
      stokPerSumberDana[sd] = (stokPerSumberDana[sd] || 0) - qty;
    });

    const result = Object.keys(stokPerSumberDana)
      .map(sd => ({ sumberDana: sd, sisa: stokPerSumberDana[sd] }))
      .filter(x => x.sisa > 0)
      .sort((a, b) => b.sisa - a.sisa);

    return { success: true, data: result };
  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

/**
 * =========================================================================
 * ONE-TIME MIGRATION HELPER
 * Jalankan fungsi ini SEKALI SAJA lewat editor Apps Script (Run > migrateSheetHeaders)
 * setelah deploy versi baru, supaya header kolom di sheet ke-update otomatis.
 * =========================================================================
 */
function migrateSheetHeaders() {
  const ss = getSpreadsheet();

  const masuk = ss.getSheetByName(CONFIG.sheets.stokMasuk);
  if (masuk) {
    masuk.getRange(1, 1, 1, 7).setValues([[
      "No", "Tanggal", "Kode Obat", "Kuantitas", "Sumber Dana", "Tanggal Kedaluwarsa", "Nomor Dokumen"
    ]]);
  }

  const keluar = ss.getSheetByName(CONFIG.sheets.stokKeluar);
  if (keluar) {
    keluar.getRange(1, 1, 1, 6).setValues([[
      "No", "Tanggal", "Kode Obat", "Kuantitas", "Keterangan", "Sumber Dana"
    ]]);
  }

  let sd = ss.getSheetByName(CONFIG.sheets.sumberDana);
  if (!sd) {
    sd = ss.insertSheet(CONFIG.sheets.sumberDana);
    sd.appendRow(["Sumber Dana"]);
  }

  clearDashboardCache();
  return "Migrasi header selesai. Sheet Sumber_Dana siap dipakai.";
}

/**
 * Fetch Initial Metadata for Filters (Available Years, Drug List, Sumber Dana List)
 */
function getInitialMetadata() {
  try {
    const cache = CacheService.getScriptCache();
    const cachedData = cache.get("initial_metadata");
    if (cachedData) {
      return JSON.parse(cachedData);
    }

    const ss = getSpreadsheet();
    const masukSheet = ss.getSheetByName(CONFIG.sheets.stokMasuk);
    const keluarSheet = ss.getSheetByName(CONFIG.sheets.stokKeluar);
    const obatSheet = ss.getSheetByName(CONFIG.sheets.dataObat);

    let years = new Set();
    const currentYear = new Date().getFullYear();
    years.add(currentYear);

    if (masukSheet && masukSheet.getLastRow() > 1) {
      const dates = masukSheet.getRange(2, 2, masukSheet.getLastRow() - 1, 1).getValues();
      dates.forEach(r => {
        if (r[0] instanceof Date) years.add(r[0].getFullYear());
      });
    }

    if (keluarSheet && keluarSheet.getLastRow() > 1) {
      const dates = keluarSheet.getRange(2, 2, keluarSheet.getLastRow() - 1, 1).getValues();
      dates.forEach(r => {
        if (r[0] instanceof Date) years.add(r[0].getFullYear());
      });
    }

    let drugList = [];
    if (obatSheet && obatSheet.getLastRow() > 1) {
      const data = obatSheet.getRange(2, 1, obatSheet.getLastRow() - 1, 4).getValues();
      drugList = data.map(r => ({ id: r[0], nama: r[1], satuan: r[2], minStok: Number(r[3]) || 0 }));
    }

    const result = {
      success: true,
      years: Array.from(years).sort((a, b) => b - a),
      drugList: drugList,
      sumberDanaList: getSumberDanaListRaw()
    };

    cache.put("initial_metadata", JSON.stringify(result), 1800);
    return result;

  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

/**
 * Main Calculation Engine: Process Dashboard KPIs & Data Tables dynamically based on period filters
 * @param {Object} filter { type: 'all_time'|'year'|'month', year: 2026, month: 7 }
 */
function getDashboardData(filter) {
  try {
    const cache = CacheService.getScriptCache();
    const cacheKey = getCacheKey(filter);
    const cachedData = cache.get(cacheKey);

    if (cachedData) {
      return JSON.parse(cachedData);
    }

    const ss = getSpreadsheet();
    const obatSheet = ss.getSheetByName(CONFIG.sheets.dataObat);
    const masukSheet = ss.getSheetByName(CONFIG.sheets.stokMasuk);
    const keluarSheet = ss.getSheetByName(CONFIG.sheets.stokKeluar);

    const obatData = obatSheet && obatSheet.getLastRow() > 1 ?
      obatSheet.getRange(2, 1, obatSheet.getLastRow() - 1, 4).getValues() : [];
    const masukData = masukSheet && masukSheet.getLastRow() > 1 ?
      masukSheet.getRange(2, 1, masukSheet.getLastRow() - 1, 7).getValues() : [];
    const keluarData = keluarSheet && keluarSheet.getLastRow() > 1 ?
      keluarSheet.getRange(2, 1, keluarSheet.getLastRow() - 1, 6).getValues() : [];

    let filterAllTime = filter.type === 'all_time';
    let filterYear = filter.year;
    let filterMonth = filter.month;

    let startDate = null;
    let endDate = null;

    if (!filterAllTime) {
      if (filterMonth === 'all') {
        startDate = new Date(filterYear, 0, 1);
        endDate = new Date(filterYear, 11, 31, 23, 59, 59);
      } else {
        startDate = new Date(filterYear, filterMonth - 1, 1);
        endDate = new Date(filterYear, filterMonth, 0, 23, 59, 59);
      }
    }

    let masterObat = {};
    obatData.forEach(r => {
      if (!r[0]) return;
      masterObat[r[0]] = {
        id: r[0],
        nama: r[1],
        satuan: r[2],
        minStok: Number(r[3]) || 0,
        stokAwalKumulatif: 0,
        masukPeriode: 0,
        keluarPeriode: 0,
        expTerdekat: null
      };
    });

    masukData.forEach(r => {
      const kode = r[2];
      const tgl = r[1];
      const qty = Number(r[3]) || 0;
      const exp = r[5];

      if (!masterObat[kode] || !(tgl instanceof Date)) return;

      if (exp instanceof Date) {
        let currentExp = masterObat[kode].expTerdekat;
        if (!currentExp || exp < currentExp) {
          masterObat[kode].expTerdekat = exp;
        }
      }

      if (filterAllTime) {
        masterObat[kode].masukPeriode += qty;
      } else {
        if (tgl < startDate) {
          masterObat[kode].stokAwalKumulatif += qty;
        } else if (tgl >= startDate && tgl <= endDate) {
          masterObat[kode].masukPeriode += qty;
        }
      }
    });

    keluarData.forEach(r => {
      const kode = r[2];
      const tgl = r[1];
      const qty = Number(r[3]) || 0;

      if (!masterObat[kode] || !(tgl instanceof Date)) return;

      if (filterAllTime) {
        masterObat[kode].keluarPeriode += qty;
      } else {
        if (tgl < startDate) {
          masterObat[kode].stokAwalKumulatif -= qty;
        } else if (tgl >= startDate && tgl <= endDate) {
          masterObat[kode].keluarPeriode += qty;
        }
      }
    });

    let totalObat = 0;
    let stokAman = 0;
    let hampirHabis = 0;
    let kosong = 0;

    let daftarObatHarusDipesan = [];
    let warningSedikit = [];
    let warningHabis = [];
    let fullStockCards = [];

    for (let kode in masterObat) {
      totalObat++;
      let item = masterObat[kode];
      item.stokAkhir = item.stokAwalKumulatif + item.masukPeriode - item.keluarPeriode;

      if (item.stokAkhir <= 0) {
        item.status = "Kosong";
        kosong++;
        warningHabis.push(item);
        daftarObatHarusDipesan.push(item);
      } else if (item.stokAkhir <= item.minStok) {
        item.status = "Hampir Habis";
        hampirHabis++;
        warningSedikit.push(item);
        daftarObatHarusDipesan.push(item);
      } else {
        item.status = "Aman";
        stokAman++;
      }

      fullStockCards.push(item);
    }

    let sortedByUsage = [...fullStockCards].filter(a => a.keluarPeriode > 0).sort((a, b) => b.keluarPeriode - a.keluarPeriode);
    let top3 = sortedByUsage.slice(0, 3).map(i => ({ nama: i.nama, qty: i.keluarPeriode, satuan: i.satuan }));
    let bottom3 = [...fullStockCards]
      .sort((a, b) => a.keluarPeriode - b.keluarPeriode)
      .slice(0, 3)
      .map(i => ({ nama: i.nama, qty: i.keluarPeriode, satuan: i.satuan }));

    const formatDate = (dateObj) => {
      if (!dateObj || !(dateObj instanceof Date)) return '-';
      return Utilities.formatDate(dateObj, Session.getScriptTimeZone(), "yyyy-MM-dd");
    };

    const cleanList = (arr) => arr.map(i => ({
      id: i.id,
      nama: i.nama,
      satuan: i.satuan,
      stokAkhir: i.stokAkhir,
      minStok: i.minStok,
      status: i.status,
      exp: formatDate(i.expTerdekat)
    }));

    const result = {
      success: true,
      kpis: {
        totalObat: totalObat,
        stokAman: stokAman,
        hampirHabis: hampirHabis,
        kosong: kosong,
        pctStokTerpakai: totalObat > 0 ? Math.round(((hampirHabis + kosong) / totalObat) * 100) : 0
      },
      top3: top3,
      bottom3: bottom3,
      daftarObatHarusDipesan: cleanList(daftarObatHarusDipesan),
      warningSedikit: cleanList(warningSedikit),
      warningHabis: cleanList(warningHabis),
      allStock: cleanList(fullStockCards)
    };

    cache.put(cacheKey, JSON.stringify(result), 600);
    return result;

  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

/**
 * Mutation Engine: Securely Log Stock In / Stock Out transactions
 */
function logTransaction(type, data) {
  try {
    const ss = getSpreadsheet();
    const sheetName = type === 'MASUK' ? CONFIG.sheets.stokMasuk : CONFIG.sheets.stokKeluar;
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) throw new Error("Sheet database tidak ditemukan: " + sheetName);

    const nextId = sheet.getLastRow() + 1;
    const transId = (type === 'MASUK' ? 'IN-' : 'OUT-') + Utilities.formatDate(new Date(), "GMT+7", "yyyyMMdd") + '-' + String(nextId).padStart(4, '0');
    const inputDate = new Date(data.tanggal);

    if (type === 'MASUK') {
      // Struktur: No, Tanggal, Kode_Obat, Kuantitas, Sumber_Dana, Tanggal_Kedaluwarsa, Nomor_Dokumen
      const expDate = data.exp ? new Date(data.exp) : '-';
      sheet.appendRow([transId, inputDate, data.kodeObat, Number(data.qty), data.sumberDana || '-', expDate, data.noDokumen || '-']);
    } else {
      // Struktur: No, Tanggal, Kode_Obat, Kuantitas, Keterangan, Sumber_Dana
      sheet.appendRow([transId, inputDate, data.kodeObat, Number(data.qty), data.keterangan || '-', data.sumberDana || '-']);
    }

    clearDashboardCache();

    return { success: true, msg: "Transaksi " + transId + " berhasil dicatat!" };
  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

/**
 * Add New Product Master Data
 */
function addNewMedicine(data) {
  try {
    const ss = getSpreadsheet();
    const sheet = ss.getSheetByName(CONFIG.sheets.dataObat);
    if (!sheet) throw new Error("Sheet Data_Obat tidak ditemukan.");

    if (sheet.getLastRow() > 1) {
      const existingIds = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues().flat();
      if (existingIds.includes(data.id)) {
        return { success: false, error: "Kode Obat '" + data.id + "' sudah ada di database!" };
      }
    }

    sheet.appendRow([data.id, data.nama, data.satuan, Number(data.minStok) || 0]);
    clearDashboardCache();

    return { success: true, msg: "Obat baru '" + data.nama + "' berhasil ditambahkan!" };
  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

/**
 * =========================================================================
 * LAPORAN MODULE
 * =========================================================================
 */

/**
 * Ambil data laporan berdasarkan filter periode (sama seperti dashboard) + Sumber Dana
 * @param {Object} filter { type, year, month, sumberDana }
 */
function getLaporanData(filter) {
  try {
    const ss = getSpreadsheet();
    const obatSheet = ss.getSheetByName(CONFIG.sheets.dataObat);
    const masukSheet = ss.getSheetByName(CONFIG.sheets.stokMasuk);
    const keluarSheet = ss.getSheetByName(CONFIG.sheets.stokKeluar);

    const obatData = obatSheet && obatSheet.getLastRow() > 1 ?
      obatSheet.getRange(2, 1, obatSheet.getLastRow() - 1, 4).getValues() : [];
    const masukData = masukSheet && masukSheet.getLastRow() > 1 ?
      masukSheet.getRange(2, 1, masukSheet.getLastRow() - 1, 7).getValues() : [];
    const keluarData = keluarSheet && keluarSheet.getLastRow() > 1 ?
      keluarSheet.getRange(2, 1, keluarSheet.getLastRow() - 1, 6).getValues() : [];

    let filterAllTime = filter.type === 'all_time';
    let filterYear = filter.year;
    let filterMonth = filter.month;
    let sumberDanaFilter = (filter.sumberDana && filter.sumberDana !== 'ALL') ? filter.sumberDana : null;

    let startDate = null, endDate = null;
    if (!filterAllTime) {
      if (filterMonth === 'all') {
        startDate = new Date(filterYear, 0, 1);
        endDate = new Date(filterYear, 11, 31, 23, 59, 59);
      } else {
        startDate = new Date(filterYear, filterMonth - 1, 1);
        endDate = new Date(filterYear, filterMonth, 0, 23, 59, 59);
      }
    }

    let masterObat = {};
    obatData.forEach(r => {
      if (!r[0]) return;
      masterObat[r[0]] = {
        id: r[0], nama: r[1], satuan: r[2], minStok: Number(r[3]) || 0,
        masukQty: 0, keluarQty: 0, masukTrx: 0, keluarTrx: 0, stokAkhirSaatIni: 0
      };
    });

    // Stok akhir aktual (kondisi terkini sesungguhnya, independen dari filter Sumber Dana/periode)
    masukData.forEach(r => {
      const kode = r[2], qty = Number(r[3]) || 0;
      if (masterObat[kode]) masterObat[kode].stokAkhirSaatIni += qty;
    });
    keluarData.forEach(r => {
      const kode = r[2], qty = Number(r[3]) || 0;
      if (masterObat[kode]) masterObat[kode].stokAkhirSaatIni -= qty;
    });

    let totalTrxMasuk = 0, totalTrxKeluar = 0, totalQtyMasuk = 0, totalQtyKeluar = 0;
    let sumberDanaBreakdown = {};

    masukData.forEach(r => {
      const kode = r[2], tgl = r[1], qty = Number(r[3]) || 0, sd = r[4] || '-';
      if (!masterObat[kode] || !(tgl instanceof Date)) return;
      if (!filterAllTime && (tgl < startDate || tgl > endDate)) return;
      if (sumberDanaFilter && sd !== sumberDanaFilter) return;

      masterObat[kode].masukQty += qty;
      masterObat[kode].masukTrx += 1;
      totalTrxMasuk++;
      totalQtyMasuk += qty;

      sumberDanaBreakdown[sd] = sumberDanaBreakdown[sd] || { sumberDana: sd, masuk: 0, keluar: 0 };
      sumberDanaBreakdown[sd].masuk += qty;
    });

    keluarData.forEach(r => {
      const kode = r[2], tgl = r[1], qty = Number(r[3]) || 0, sd = r[5] || '-';
      if (!masterObat[kode] || !(tgl instanceof Date)) return;
      if (!filterAllTime && (tgl < startDate || tgl > endDate)) return;
      if (sumberDanaFilter && sd !== sumberDanaFilter) return;

      masterObat[kode].keluarQty += qty;
      masterObat[kode].keluarTrx += 1;
      totalTrxKeluar++;
      totalQtyKeluar += qty;

      sumberDanaBreakdown[sd] = sumberDanaBreakdown[sd] || { sumberDana: sd, masuk: 0, keluar: 0 };
      sumberDanaBreakdown[sd].keluar += qty;
    });

    let totalObat = 0, stokAman = 0, hampirHabis = 0, kosong = 0;
    let detailRows = [];

    for (let kode in masterObat) {
      totalObat++;
      let item = masterObat[kode];
      let status = item.stokAkhirSaatIni <= 0 ? 'Kosong' : (item.stokAkhirSaatIni <= item.minStok ? 'Hampir Habis' : 'Aman');
      if (status === 'Aman') stokAman++; else if (status === 'Hampir Habis') hampirHabis++; else kosong++;

      if (item.masukTrx > 0 || item.keluarTrx > 0) {
        detailRows.push({
          id: item.id, nama: item.nama, satuan: item.satuan,
          masukQty: item.masukQty, keluarQty: item.keluarQty,
          stokAkhirSaatIni: item.stokAkhirSaatIni, status: status
        });
      }
    }

    return {
      success: true,
      periode: filterAllTime ? "Semua Waktu" : (filterMonth === 'all' ? ("Tahun " + filterYear) : (filterYear + "-" + String(filterMonth).padStart(2, '0'))),
      sumberDana: sumberDanaFilter || "Semua Sumber Dana",
      kpis: { totalObat, stokAman, hampirHabis, kosong },
      ringkasanTransaksi: { totalTrxMasuk, totalTrxKeluar, totalQtyMasuk, totalQtyKeluar },
      sumberDanaBreakdown: Object.values(sumberDanaBreakdown),
      detailRows: detailRows
    };
  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

/**
 * Generate PDF laporan asli (via Google Docs sementara -> export PDF -> hapus draft).
 * Membutuhkan izin tambahan (DocumentApp & DriveApp) saat pertama kali dijalankan.
 */
function generateLaporanPdf(filter) {
  let tempDocId = null;
  try {
    const data = getLaporanData(filter);
    if (!data.success) return data;

    const doc = DocumentApp.create('TempLaporanStokFarmasi_' + new Date().getTime());
    tempDocId = doc.getId();
    const body = doc.getBody();
    body.setMarginTop(40).setMarginBottom(40).setMarginLeft(40).setMarginRight(40);

    body.appendParagraph('LAPORAN E-KARTU STOK FARMASI').setHeading(DocumentApp.ParagraphHeading.HEADING1);
    body.appendParagraph('Puskesmas Tanjung Pasir');
    body.appendParagraph('Periode: ' + data.periode + '   |   Sumber Dana: ' + data.sumberDana);
    body.appendParagraph('Dicetak: ' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm'));
    body.appendParagraph('');

    body.appendParagraph('Ringkasan KPI').setHeading(DocumentApp.ParagraphHeading.HEADING2);
    body.appendTable([
      ['Total Jenis Obat', String(data.kpis.totalObat)],
      ['Stok Aman', String(data.kpis.stokAman)],
      ['Hampir Habis', String(data.kpis.hampirHabis)],
      ['Stok Kosong', String(data.kpis.kosong)]
    ]);
    body.appendParagraph('');

    body.appendParagraph('Ringkasan Transaksi (sesuai filter periode & sumber dana)').setHeading(DocumentApp.ParagraphHeading.HEADING2);
    body.appendTable([
      ['Total Transaksi Masuk', String(data.ringkasanTransaksi.totalTrxMasuk)],
      ['Total Transaksi Keluar', String(data.ringkasanTransaksi.totalTrxKeluar)],
      ['Total Qty Masuk', String(data.ringkasanTransaksi.totalQtyMasuk)],
      ['Total Qty Keluar', String(data.ringkasanTransaksi.totalQtyKeluar)]
    ]);
    body.appendParagraph('');

    if (data.sumberDanaBreakdown.length > 0) {
      body.appendParagraph('Breakdown per Sumber Dana').setHeading(DocumentApp.ParagraphHeading.HEADING2);
      let bdRows = [['Sumber Dana', 'Qty Masuk', 'Qty Keluar']];
      data.sumberDanaBreakdown.forEach(b => bdRows.push([b.sumberDana, String(b.masuk), String(b.keluar)]));
      body.appendTable(bdRows);
      body.appendParagraph('');
    }

    body.appendParagraph('Detail Pergerakan Obat').setHeading(DocumentApp.ParagraphHeading.HEADING2);
    let rows = [['Kode', 'Nama Obat', 'Satuan', 'Masuk', 'Keluar', 'Stok Akhir', 'Status']];
    data.detailRows.forEach(r => {
      rows.push([r.id, r.nama, r.satuan, String(r.masukQty), String(r.keluarQty), String(r.stokAkhirSaatIni), r.status]);
    });
    if (rows.length === 1) rows.push(['-', 'Tidak ada pergerakan pada filter ini', '-', '-', '-', '-', '-']);
    body.appendTable(rows);

    doc.saveAndClose();

    const docFile = DriveApp.getFileById(tempDocId);
    const pdfBlob = docFile.getAs('application/pdf');
    const base64 = Utilities.base64Encode(pdfBlob.getBytes());
    const fileName = 'Laporan_Stok_Farmasi_' + data.periode.replace(/\s/g, '_') + '.pdf';

    docFile.setTrashed(true);

    return { success: true, base64: base64, fileName: fileName };
  } catch (error) {
    if (tempDocId) {
      try { DriveApp.getFileById(tempDocId).setTrashed(true); } catch (e2) { /* ignore cleanup error */ }
    }
    return { success: false, error: error.toString() };
  }
}
