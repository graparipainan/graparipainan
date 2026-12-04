const KKM_ID = "1x1LXocBBhYBl6Urk1xyBm_TnkJ8Q05w1nOVHAjEU39I";
const INDIHOME_SHEET_ID = "1zYuYpnO1UcYXiSzv7_c8VV-ZPv0LDJWUIgJ2lUkY_hQ";
const DB_KASIR_ID = "1_tRiz7l0k15knE4bVxM4hqw0yh_14VYqCQLYBPqFORY";
const CACHE_DURATION = 600;
const HEADER_CACHE_DURATION = 3600;

function formatTanggal(val) {
  if (!val) return '-';
  if (val instanceof Date) {
    return Utilities.formatDate(val, 'Asia/Jakarta', 'dd-MM-yyyy');
  }
  var s = val.toString().trim();
  if (/^\d{4}-\d{2}-\d{2}/.test(s)) {
    var parts = s.substring(0, 10).split('-');
    return parts[2] + '-' + parts[1] + '-' + parts[0];
  }
  return s;
}

function tanggalToTimestamp(val) {
  if (!val) return 0;
  if (val instanceof Date) return isNaN(val.getTime()) ? 0 : val.getTime();
  if (typeof val === 'number') return (val - 25569) * 86400000;
  var s = val.toString().trim();
  if (!s) return 0;
  var m = s.match(/^(\d{1,2})[-\/](\d{1,2})[-\/](\d{4})/);
  if (m) return new Date(parseInt(m[3]), parseInt(m[2]) - 1, parseInt(m[1])).getTime();
  var m2 = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (m2) return new Date(parseInt(m2[1]), parseInt(m2[2]) - 1, parseInt(m2[3])).getTime();
  var t = new Date(s).getTime();
  return isNaN(t) ? 0 : t;
}

function ekstrakTahun(tahunVal, rawTgl) {
  if (tahunVal !== undefined && tahunVal !== null && tahunVal !== '') {
    var tStr = tahunVal.toString().trim();
    var mYear = tStr.match(/(20\d{2})/);
    if (mYear) return mYear[1];
  }
  if (rawTgl instanceof Date && !isNaN(rawTgl.getTime())) {
    return Utilities.formatDate(rawTgl, 'Asia/Jakarta', 'yyyy');
  }
  if (rawTgl) {
    var s = rawTgl.toString().trim();
    var mTgl = s.match(/(20\d{2})/);
    if (mTgl) return mTgl[1];
  }
  return '';
}

function getColumnMap(sheet) {
  var cache = CacheService.getScriptCache();
  var cacheKey = 'header_map_' + KKM_ID;
  var cached = cache.get(cacheKey);
  if (cached) return JSON.parse(cached);

  var lastCol = sheet.getLastColumn();
  if (lastCol === 0) return {};

  var headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  var map = {};
  for (var i = 0; i < headers.length; i++) {
    var h = headers[i] ? headers[i].toString().trim().toUpperCase() : '';
    if (h) map[h] = i + 1;
  }
  cache.put(cacheKey, JSON.stringify(map), HEADER_CACHE_DURATION);
  return map;
}

function doGet(e) {
  try {
    // 1. Jika ada panggilan API (?action=...)
    if (e && e.parameter && e.parameter.action) {
      var result = handleApi(e.parameter);
      return ContentService.createTextOutput(JSON.stringify(result))
        .setMimeType(ContentService.MimeType.JSON);
    }

    // 2. Routing halaman HTML
    var page = (e && e.parameter && e.parameter.page) ? e.parameter.page.toLowerCase() : 'sidebar';

    if (page === 'order' || page === 'index') {
      return HtmlService.createHtmlOutputFromFile('Index')
        .setTitle('GraPARI Painan — Order Manager')
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
    }

    if (page === 'tnpsmobile' || page === 'tnps') {
      return HtmlService.createHtmlOutputFromFile('tnpsmobile')
        .setTitle('GraPARI Painan — tNPS Monitor')
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
    }

    if (page === 'tnpsfix' || page === 'tnpsfixed') {
      return HtmlService.createHtmlOutputFromFile('tnpsfix')
        .setTitle('GraPARI Painan — tNPS Fixed')
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
    }

    if (page === 'indihome') {
      return HtmlService.createHtmlOutputFromFile('indihome')
        .setTitle('GraPARI Painan — Indihome Order')
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
    }

    if (page === 'halo' || page === 'psbhalo') {
      return HtmlService.createHtmlOutputFromFile('halo')
        .setTitle('GraPARI Painan — PSB Halo')
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
    }

    if (page === 'fcr' || page === 'fcrmobile') {
      return HtmlService.createHtmlOutputFromFile('fcrmobile')
        .setTitle('GraPARI Painan — FCR Mobile')
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
    }

    if (page === 'visit') {
      return HtmlService.createHtmlOutputFromFile('visit')
        .setTitle('GraPARI Painan — Visit Monitor')
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
    }

    if (page === 'shifting') {
      return HtmlService.createHtmlOutputFromFile('shifting')
        .setTitle('GraPARI Painan — Shift to Self-Care')
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
    }

    if (page === 'settings' || page === 'pengaturan') {
      return HtmlService.createHtmlOutputFromFile('settings')
        .setTitle('GraPARI — Pengaturan Unit & CS')
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
    }

    if (page === 'dailyreport' || page === 'daily') {
      return HtmlService.createHtmlOutputFromFile('dailyreport')
        .setTitle('GraPARI — Daily Report')
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
    }

    if (page === 'setoran') {
      return HtmlService.createHtmlOutputFromFile('setoran')
        .setTitle('GraPARI Painan — Laporan Setoran Harian')
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
    }

    if (page === 'insla_mobile') {
      return HtmlService.createHtmlOutputFromFile('insla_mobile')
        .setTitle('GraPARI Painan — InSLA Mobile')
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
    }

    // Default saat membuka link /exec utama: Tampilkan Wrapper Sidebar
    return HtmlService.createHtmlOutputFromFile('Sidebar')
      .setTitle('GraPARI Painan — Portal Aplikasi')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);

  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({
      success: false,
      error: 'Server crash: ' + err.toString()
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

function apiCall(data) {
  return handleApi(data);
}

function handleApi(param) {
  var action = param.action;
  var result = { success: false };

  try {
    switch (action) {

      case 'ping': {
        result = { success: true, pong: true, ts: Date.now() };
        break;
      }

      /* ---- CARI DATA FLEKSIBEL ---- */
      case 'cekDataLengkap': {
        var kategori = (param.kategori || '').toString().trim();
        var query = (param.query || '').toString().trim().toLowerCase();
        if (!query) throw new Error('Kata kunci pencarian wajib diisi');

        var sheet = SpreadsheetApp.openById(KKM_ID).getSheetByName('DATA PAINAN');
        var allData = sheet.getDataRange().getValues();
        if (allData.length <= 1) {
          result = { success: true, total: 0, data: [] };
          break;
        }

        var headers = allData[0];
        var colMap = {};
        for (var h = 0; h < headers.length; h++) {
          var headerName = headers[h] ? headers[h].toString().trim().toUpperCase() : '';
          if (headerName) colMap[headerName] = h;
        }

        var idxTanggal = colMap['TANGGAL'];
        var idxNIKCS = colMap['NIK CS'] !== undefined ? colMap['NIK CS'] : (colMap['NAMA CS'] !== undefined ? colMap['NAMA CS'] : colMap['NAMA PETUGAS']);
        var idxAntrian = colMap['NOMOR ANTRIAN'] !== undefined ? colMap['NOMOR ANTRIAN'] : colMap['NO ANTRIAN'];
        var idxAntreAja = colMap['NOMOR ANTRE AJA'] !== undefined ? colMap['NOMOR ANTRE AJA'] : colMap['ANTRE AJA'];
        var idxIndihome = colMap['NO INDIHOME'] !== undefined ? colMap['NO INDIHOME'] : (colMap['NO. INDIHOME'] !== undefined ? colMap['NO. INDIHOME'] : colMap['INDIHOME']);
        var idxNomorKIP = colMap['NOMOR UNTUK KIP'] !== undefined ? colMap['NOMOR UNTUK KIP'] : (colMap['NOMOR KIP'] !== undefined ? colMap['NOMOR KIP'] : colMap['NO KIP']);
        var idxNama = colMap['NAMA PELANGGAN'];
        var idxPelaporan = colMap['NOMOR PELAPORAN'] !== undefined ? colMap['NOMOR PELAPORAN'] : colMap['ID CASE'];
        var idxEvidence = colMap['EVIDENCE'];

        var targetIdx = idxAntreAja;
        if (kategori === 'indihome') targetIdx = idxIndihome;
        if (kategori === 'kip') targetIdx = idxNomorKIP;

        if (targetIdx === undefined) {
          throw new Error('Kolom target untuk kategori ' + kategori + ' tidak ditemukan di sheet');
        }

        var hasil = [];
        for (var r = 1; r < allData.length; r++) {
          var row = allData[r];
          var cellVal = (row[targetIdx] || '').toString().toLowerCase();

          if (cellVal.indexOf(query) !== -1) {
            var rawTgl = idxTanggal !== undefined ? row[idxTanggal] : '';
            var nikCsVal = idxNIKCS !== undefined ? (row[idxNIKCS] || '').toString().trim() : '-';
            var antrianVal = idxAntrian !== undefined ? (row[idxAntrian] || '').toString().trim() : '-';
            var antreAjaVal = idxAntreAja !== undefined ? (row[idxAntreAja] || '').toString().trim() : '';
            var indihomeVal = idxIndihome !== undefined ? (row[idxIndihome] || '').toString().trim() : '';
            var nomorKipVal = idxNomorKIP !== undefined ? (row[idxNomorKIP] || '').toString().trim() : '';
            var namaVal = idxNama !== undefined ? (row[idxNama] || '').toString().trim() : '-';
            var pelaporanVal = idxPelaporan !== undefined ? (row[idxPelaporan] || '').toString().trim() : '';
            var evidenceVal = idxEvidence !== undefined ? (row[idxEvidence] || '').toString().trim() : '';

            hasil.push({
              _sortKey: tanggalToTimestamp(rawTgl),
              rowIndex: r + 1,
              tanggal: formatTanggal(rawTgl),
              nikCS: nikCsVal,
              nomorAntrian: antrianVal,
              nomorAntreAja: antreAjaVal,
              indihome: indihomeVal,
              nomorUntukKIP: nomorKipVal,
              namaPelanggan: namaVal,
              nomorPelaporan: pelaporanVal,
              evidence: evidenceVal
            });
          }
        }

        hasil.sort(function(a, b) { return b._sortKey - a._sortKey; });
        hasil.forEach(function(item) { delete item._sortKey; });

        result = { success: true, total: hasil.length, data: hasil };
        break;
      }

      /* ---- UPDATE DATA BARIS ---- */
      case 'updateRowData': {
        var rowIndex = parseInt(param.rowIndex || '0');
        if (!rowIndex || rowIndex < 2) throw new Error('Row index tidak valid');

        var sheet = SpreadsheetApp.openById(KKM_ID).getSheetByName('DATA PAINAN');
        var colMap = getColumnMap(sheet);
        var updatedFields = [];

        if (param.namaPelanggan !== undefined && colMap['NAMA PELANGGAN']) {
          sheet.getRange(rowIndex, colMap['NAMA PELANGGAN']).setValue(param.namaPelanggan.toString().trim());
          updatedFields.push('Nama Pelanggan');
        }
        var cAntre = colMap['NOMOR ANTRE AJA'] || colMap['ANTRE AJA'];
        if (param.nomorAntreAja !== undefined && cAntre) {
          sheet.getRange(rowIndex, cAntre).setValue(param.nomorAntreAja.toString().trim());
          updatedFields.push('Nomor Antre Aja');
        }
        var cIndi = colMap['NO INDIHOME'] || colMap['NO. INDIHOME'] || colMap['INDIHOME'];
        if (param.indihome !== undefined && cIndi) {
          sheet.getRange(rowIndex, cIndi).setValue(param.indihome.toString().trim());
          updatedFields.push('No Indihome');
        }
        var cNomorKIP = colMap['NOMOR UNTUK KIP'] || colMap['NOMOR KIP'] || colMap['NO KIP'];
        if (param.nomorUntukKIP !== undefined && cNomorKIP) {
          sheet.getRange(rowIndex, cNomorKIP).setValue(param.nomorUntukKIP.toString().trim());
          updatedFields.push('Nomor Untuk KIP');
        }
        var cPela = colMap['NOMOR PELAPORAN'] || colMap['ID CASE'];
        if (param.nomorPelaporan !== undefined && cPela) {
          sheet.getRange(rowIndex, cPela).setValue(param.nomorPelaporan.toString().trim());
          updatedFields.push('Nomor Pelaporan');
        }
        var cEvi = colMap['EVIDENCE'];
        if (param.evidence !== undefined && cEvi) {
          sheet.getRange(rowIndex, cEvi).setValue(param.evidence.toString().trim());
          updatedFields.push('EVIDENCE');
        }

        CacheService.getScriptCache().removeAll(['header_map_' + KKM_ID]);

        result = {
          success: true,
          message: 'Berhasil mengupdate: ' + updatedFields.join(', '),
          updatedFields: updatedFields
        };
        break;
      }

      /* ---- CARI NAMA ---- */
      case 'cekNama': {
        var nama = (param.nama || '').toString().trim();
        if (!nama) throw new Error('Nama Pelanggan wajib diisi');
        if (nama.length < 3) throw new Error('Minimal 3 karakter untuk pencarian nama');

        var sheet = SpreadsheetApp.openById(KKM_ID).getSheetByName('DATA PAINAN');
        var colMap = getColumnMap(sheet);
        var idxNama = colMap['NAMA PELANGGAN'];
        if (!idxNama) throw new Error('Kolom Nama Pelanggan tidak ditemukan');

        var finder = sheet.createTextFinder(nama).matchCase(false).matchEntireCell(false);
        var matches = finder.findAll();

        var hasil = [];
        var seen = {};
        var neededCols = ['NAMA PELANGGAN', 'NOMOR ANTRE AJA', 'NO INDIHOME'];

        for (var i = 0; i < matches.length; i++) {
          if (matches[i].getColumn() !== idxNama || matches[i].getRow() === 1) continue;

          var row = matches[i].getRow();
          var rowData = readRowColumns(sheet, row, neededCols, colMap);
          var antreAja = (rowData['NOMOR ANTRE AJA'] || '').toString().trim();
          var indihome = (rowData['NO INDIHOME'] || '').toString().trim();

          var uniqueKey = antreAja + '||' + indihome;
          if (seen[uniqueKey]) continue;
          seen[uniqueKey] = true;

          hasil.push({
            namaPelanggan: rowData['NAMA PELANGGAN'] || '',
            nomorAntreAja: antreAja,
            indihome: indihome
          });
        }

        result = { success: true, total: hasil.length, data: hasil };
        break;
      }

      /* ---- CEK ORDER BY NOMOR ---- */
      case 'cekOrderByNomor': {
        var nomor = (param.nomor || '').toString().trim();
        if (!nomor) throw new Error('Nomor Pelaporan wajib diisi');

        var sheet = SpreadsheetApp.openById(KKM_ID).getSheetByName('DATA PAINAN');
        var colMap = getColumnMap(sheet);
        var idxNomor = colMap['NOMOR PELAPORAN'] || colMap['ID CASE'];
        if (!idxNomor) throw new Error('Kolom Nomor Pelaporan tidak ditemukan');

        var finder = sheet.createTextFinder(nomor).matchEntireCell(true);
        var matches = finder.findAll();

        var hasil = [];
        var neededCols = ['NOMOR PELAPORAN', 'NAMA PELANGGAN', 'STATUS PELAPORAN', 'NIK CS', 'JENIS LAYANAN', 'KETERANGAN :'];

        for (var i = 0; i < matches.length; i++) {
          if (matches[i].getColumn() !== idxNomor) continue;
          var row = matches[i].getRow();
          var rowData = readRowColumns(sheet, row, neededCols, colMap);

          hasil.push({
            rowIndex: row,
            nomorPelaporan: rowData['NOMOR PELAPORAN'] || '',
            namaPelanggan: rowData['NAMA PELANGGAN'] || '',
            statusPelaporan: rowData['STATUS PELAPORAN'] || '',
            nikCS: rowData['NIK CS'] || '',
            jenisLayanan: rowData['JENIS LAYANAN'] || '',
            keterangan: rowData['KETERANGAN :'] || ''
          });
        }

        result = { success: true, total: hasil.length, data: hasil };
        break;
      }

      /* ---- UPDATE STATUS ---- */
      case 'updateStatus': {
        var nomorPelaporan = (param.nomorPelaporan || '').toString().trim();
        var statusBaru = (param.statusBaru || '').toString().trim().toUpperCase();

        if (!nomorPelaporan || !statusBaru) throw new Error('Nomor dan Status wajib diisi');
        if (!['CLOSED', 'CANCELLED', 'ESKALATED'].includes(statusBaru)) throw new Error('Status tidak valid');

        var sheet = SpreadsheetApp.openById(KKM_ID).getSheetByName('DATA PAINAN');
        var colMap = getColumnMap(sheet);
        var idxNomor = colMap['NOMOR PELAPORAN'] || colMap['ID CASE'];
        var idxStatus = colMap['STATUS PELAPORAN'];

        if (!idxNomor || !idxStatus) throw new Error('Kolom tidak ditemukan');

        var finder = sheet.createTextFinder(nomorPelaporan).matchEntireCell(true);
        var matches = finder.findAll();
        var updated = false;

        for (var i = 0; i < matches.length; i++) {
          if (matches[i].getColumn() === idxNomor) {
            sheet.getRange(matches[i].getRow(), idxStatus).setValue(statusBaru);
            updated = true;
            break;
          }
        }

        if (!updated) throw new Error('Nomor Pelaporan tidak ditemukan');
        result = { success: true, message: 'Status berhasil diupdate', statusBaru: statusBaru };
        break;
      }

      /* ---- CEK KIP ---- */
      case 'cekKIP': {
        var id = (param.id || '').toString().trim();
        if (!id) throw new Error('ID wajib diisi');

        var sheet = SpreadsheetApp.openById(KKM_ID).getSheetByName('DATA PAINAN');
        var colMap = getColumnMap(sheet);
        var idxAntre = colMap['NOMOR ANTRE AJA'];
        if (!idxAntre) throw new Error('Kolom Nomor Antre Aja tidak ditemukan');

        var finder = sheet.createTextFinder(id).matchEntireCell(true);
        var matches = finder.findAll();

        var hasil = [];
        var neededCols = ['NOMOR ANTRE AJA', 'TANGGAL', 'NOMOR ANTRIAN', 'NIK CS', 'NO INDIHOME', 'EVIDENCE', 'NOMOR PELAPORAN'];

        for (var i = 0; i < matches.length; i++) {
          if (matches[i].getColumn() !== idxAntre) continue;
          var row = matches[i].getRow();
          var rowData = readRowColumns(sheet, row, neededCols, colMap);
          var rawTanggal = rowData['TANGGAL'];

          hasil.push({
            _sortKey: tanggalToTimestamp(rawTanggal),
            rowIndex: row,
            tanggal: formatTanggal(rawTanggal),
            nomorAntrian: rowData['NOMOR ANTRIAN'] || '',
            nomorAntreAja: rowData['NOMOR ANTRE AJA'] || '',
            nomorPelaporan: rowData['NOMOR PELAPORAN'] || '',
            nikCS: rowData['NIK CS'] || '',
            indihome: rowData['NO INDIHOME'] || '',
            evidence: rowData['EVIDENCE'] || ''
          });
        }

        hasil.sort(function(a, b) { return b._sortKey - a._sortKey; });
        hasil.forEach(function(item) { delete item._sortKey; });

        result = { success: true, total: hasil.length, data: hasil };
        break;
      }

      /* ---- SIMPAN DATA TNPS KE SHEET DATA_TNPS ---- */
      case 'simpanDataTNPS': {
        var ss = SpreadsheetApp.openById(KKM_ID);
        var sheetName = 'DATA_TNPS';
        var sheet = ss.getSheetByName(sheetName);

        if (!sheet) {
          sheet = ss.insertSheet(sheetName);
          sheet.appendRow([
            'TIMESTAMP_UPLOAD', 'ID_TRX', 'MSISDN', 'SURVEY_DATE', 'UNIT_NAME',
            'UNIT_TYPE', 'AREA_LACCI', 'SERVICE', 'CATEGORY', 'SUB_CATEGORY',
            'Q1_ANS', 'Q2_ANS', 'Q3_ANS', 'Q4_ANS', 'Q5_ANS',
            'SKOR_HITUNG', 'SUMBER_NILAI', 'KATEGORI_TNPS', 'Q6_ANS'
          ]);
        }

        var lastRow = sheet.getLastRow();
        var existingIds = {};
        if (lastRow > 1) {
          var idValues = sheet.getRange(2, 2, lastRow - 1, 1).getValues();
          for (var i = 0; i < idValues.length; i++) {
            existingIds[String(idValues[i][0]).trim()] = true;
          }
        }

        var rows = param.rows || [];
        var toInsert = [];
        var skipped = 0;
        var now = new Date();

        for (var j = 0; j < rows.length; j++) {
          var r = rows[j];
          var trxId = String(r.id_trx || '').trim();
          if (trxId && existingIds[trxId]) {
            skipped++;
            continue;
          }
          if (trxId) existingIds[trxId] = true;

          toInsert.push([
            now, trxId, r.msisdn, r.survey_date, r.unit_name,
            r.unit_type, r.area_lacci || 'TANPA_LACCI', r.service, r.category, r.sub_category,
            r.q1_ans, r.q2_ans, r.q3_ans, r.q4_ans, r.q5_ans,
            r.skor_hitung, r.sumber_nilai, r.kategori_tnps, r.q6_ans
          ]);
        }

        if (toInsert.length > 0) {
          sheet.getRange(sheet.getLastRow() + 1, 1, toInsert.length, toInsert[0].length).setValues(toInsert);
        }

        result = { success: true, inserted: toInsert.length, skipped: skipped };
        break;
      }

      /* ---- AMBIL RIWAYAT DATA TNPS DARI SHEET ---- */
      case 'ambilDataTNPS': {
        var ss = SpreadsheetApp.openById(KKM_ID);
        var sheet = ss.getSheetByName('DATA_TNPS');
        if (!sheet || sheet.getLastRow() <= 1) {
          result = { success: true, data: [] };
          break;
        }
        var vals = sheet.getDataRange().getValues();
        var out = [];
        for (var r = 1; r < vals.length; r++) {
          out.push({
            id_trx: String(vals[r][1] || '').trim(),
            msisdn: String(vals[r][2] || '').trim(),
            survey_date: String(vals[r][3] || '').trim(),
            unit_name: String(vals[r][4] || '').trim(),
            unit_type: String(vals[r][5] || '').trim(),
            area_lacci: String(vals[r][6] || '').trim() || 'TANPA_LACCI',
            service: String(vals[r][7] || '').trim(),
            category: String(vals[r][8] || '').trim(),
            sub_category: String(vals[r][9] || '').trim(),
            q1_ans: vals[r][10],
            q2_ans: vals[r][11],
            q3_ans: vals[r][12],
            q4_ans: vals[r][13],
            q5_ans: vals[r][14],
            q6_ans: String(vals[r][18] || '').trim()
          });
        }
        result = { success: true, data: out };
        break;
      }

      /* ---- AMBIL REKAP PSB INDIHOME (P2) ---- */
      case 'getIndihomePSB': {
        var cacheI = CacheService.getScriptCache();
        var cacheKeyI = 'cache_indihome_psb_v3';
        if (!param.forceRefresh) {
          var cachedI = cacheI.get(cacheKeyI);
          if (cachedI) {
            result = JSON.parse(cachedI);
            result.fromCache = true;
            break;
          }
        }

        var ssIndi = SpreadsheetApp.openById(INDIHOME_SHEET_ID);
        var sheetIndi = ssIndi.getSheetByName('PSB Indihome (P2)');
        if (!sheetIndi) throw new Error('Tab "PSB Indihome (P2)" tidak ditemukan di spreadsheet');

        var lastRowIndi = sheetIndi.getLastRow();
        if (lastRowIndi <= 1) {
          result = { success: true, total: 0, data: [] };
          break;
        }

        var headSampleI = sheetIndi.getRange(1, 1, Math.min(3, lastRowIndi), Math.min(30, sheetIndi.getLastColumn())).getValues();
        var headerRowIdx = 0;
        var mapIndi = {};
        for (var rHead = 0; rHead < headSampleI.length; rHead++) {
          var tempMap = {};
          for (var c = 0; c < headSampleI[rHead].length; c++) {
            var hTxt = headSampleI[rHead][c] ? headSampleI[rHead][c].toString().trim().toUpperCase().replace(/\s+/g, ' ') : '';
            if (hTxt) tempMap[hTxt] = c;
          }
          if (tempMap['AGENT CSR'] !== undefined || tempMap['NAMA CS'] !== undefined || tempMap['ORDER ID'] !== undefined) {
            mapIndi = tempMap;
            headerRowIdx = rHead;
            break;
          }
        }

        var idxTahunI    = mapIndi['TAHUN'];
        var idxBulan     = mapIndi['BULAN'];
        var idxTanggal   = mapIndi['TANGGAL'];
        var idxNik       = mapIndi['NIK'];
        var idxCS        = mapIndi['AGENT CSR'] !== undefined ? mapIndi['AGENT CSR'] : (mapIndi['NAMA CS'] !== undefined ? mapIndi['NAMA CS'] : mapIndi['NAMA AGENT']);
        var idxPelanggan = mapIndi['NAMA PELANGGAN'];
        var idxOrderId   = mapIndi['ORDER ID'] !== undefined ? mapIndi['ORDER ID'] : (mapIndi['ID ORDER'] !== undefined ? mapIndi['ID ORDER'] : mapIndi['NO ORDER']);
        var idxPaket     = mapIndi['PAKET'] !== undefined ? mapIndi['PAKET'] : (mapIndi['JENIS PAKET'] !== undefined ? mapIndi['JENIS PAKET'] : mapIndi['NAMA PAKET']);
        var idxStatus    = mapIndi['STATUS ORDER ID'] !== undefined ? mapIndi['STATUS ORDER ID'] : (mapIndi['STATUS ORDER'] !== undefined ? mapIndi['STATUS ORDER'] : mapIndi['STATUS']);

        if (idxOrderId === undefined) {
          throw new Error('Kolom ORDER ID tidak ditemukan di tab PSB Indihome (P2)');
        }

        var usedColsI = [idxTahunI, idxBulan, idxTanggal, idxNik, idxCS, idxPelanggan, idxOrderId, idxPaket, idxStatus].filter(function(x) { return x !== undefined; });
        var maxColI = Math.max.apply(null, usedColsI) + 1;

        var startRowI = headerRowIdx + 2;
        var numRowsI = lastRowIndi - startRowI + 1;
        var allIndi = numRowsI > 0 ? sheetIndi.getRange(startRowI, 1, numRowsI, maxColI).getValues() : [];

        var orders = [];
        for (var r = 0; r < allIndi.length; r++) {
          var row = allIndi[r];
          var orderIdVal = row[idxOrderId] ? row[idxOrderId].toString().trim() : '';
          if (!orderIdVal || orderIdVal === '-') continue;

          var rawTgl = (idxTanggal !== undefined) ? row[idxTanggal] : '';
          var rawThn = (idxTahunI !== undefined) ? row[idxTahunI] : '';

          orders.push({
            _sortKey: tanggalToTimestamp(rawTgl),
            tahun: ekstrakTahun(rawThn, rawTgl),
            tanggal: formatTanggal(rawTgl),
            bulan: (idxBulan !== undefined && row[idxBulan]) ? row[idxBulan].toString().trim() : '',
            nik: (idxNik !== undefined && row[idxNik]) ? row[idxNik].toString().trim() : '-',
            namaCS: (idxCS !== undefined && row[idxCS]) ? row[idxCS].toString().trim() : 'TANPA NAMA CS',
            namaPelanggan: (idxPelanggan !== undefined && row[idxPelanggan]) ? row[idxPelanggan].toString().trim() : '',
            orderId: orderIdVal,
            paket: (idxPaket !== undefined && row[idxPaket]) ? row[idxPaket].toString().trim() : '-',
            statusOrder: (idxStatus !== undefined && row[idxStatus]) ? row[idxStatus].toString().trim() : 'OPEN'
          });
        }

        orders.sort(function(a, b) { return b._sortKey - a._sortKey; });
        orders.forEach(function(item) { delete item._sortKey; });

        result = { success: true, total: orders.length, data: orders };
        try { cacheI.put(cacheKeyI, JSON.stringify(result), 300); } catch (e) {}
        break;
      }

      /* ---- AMBIL REKAP GABUNGAN PSB HALO (P2) + REAKTIVASI HALO (P2) ---- */
      case 'getHaloPSB': {
        var cacheH = CacheService.getScriptCache();
        var cacheKeyH = 'cache_halo_gabungan_v3';
        if (!param.forceRefresh) {
          var cachedHalo = cacheH.get(cacheKeyH);
          if (cachedHalo) {
            result = JSON.parse(cachedHalo);
            result.fromCache = true;
            break;
          }
        }

        var ssHalo = SpreadsheetApp.openById(INDIHOME_SHEET_ID);
        var targetSheets = [
          { sheetName: 'PSB Halo (P2)', label: 'PSB Halo' },
          { sheetName: 'Reaktivasi Halo (P2)', label: 'Reaktivasi Halo' }
        ];

        var haloList = [];

        for (var sIdx = 0; sIdx < targetSheets.length; sIdx++) {
          var cfg = targetSheets[sIdx];
          var sh = ssHalo.getSheetByName(cfg.sheetName);
          if (!sh) continue;

          var lastRow = sh.getLastRow();
          if (lastRow <= 1) continue;

          var lastCol = sh.getLastColumn();
          var headSample = sh.getRange(1, 1, Math.min(3, lastRow), Math.min(45, lastCol)).getValues();
          var headerRow = 0;
          var colMap = {};

          for (var rHead = 0; rHead < headSample.length; rHead++) {
            var tempMap = {};
            for (var c = 0; c < headSample[rHead].length; c++) {
              var hTxt = headSample[rHead][c] ? headSample[rHead][c].toString().trim().toUpperCase().replace(/\s+/g, ' ') : '';
              if (hTxt) tempMap[hTxt] = c;
            }
            if (tempMap['AGENT CSR'] !== undefined || tempMap['NAMA CS'] !== undefined || tempMap['MSISDN'] !== undefined) {
              colMap = tempMap;
              headerRow = rHead;
              break;
            }
          }

          var idxTahunH    = colMap['TAHUN'];
          var idxBulan     = colMap['BULAN'];
          var idxTanggal   = colMap['TANGGAL'];
          var idxNik       = colMap['NIK'];
          var idxCS        = colMap['AGENT CSR'] !== undefined ? colMap['AGENT CSR'] : (colMap['NAMA CS'] !== undefined ? colMap['NAMA CS'] : colMap['NAMA AGENT']);
          var idxMsisdn    = colMap['MSISDN'] !== undefined ? colMap['MSISDN'] : (colMap['NO MSISDN'] !== undefined ? colMap['NO MSISDN'] : colMap['NOMOR HALO']);
          var idxPelanggan = colMap['NAMA PELANGGAN'];
          var idxOrderId   = colMap['ORDER ID'] !== undefined ? colMap['ORDER ID'] : (colMap['ID ORDER'] !== undefined ? colMap['ID ORDER'] : colMap['NO ORDER']);
          var idxPaket     = colMap['PAKET'] !== undefined ? colMap['PAKET'] : (colMap['PAKET DATA'] !== undefined ? colMap['PAKET DATA'] : (colMap['JENIS PAKET'] !== undefined ? colMap['JENIS PAKET'] : (colMap['NAMA PAKET'] !== undefined ? colMap['NAMA PAKET'] : colMap['PAKET AKTIF SAAT INI'])));
          var idxStatus    = colMap['STATUS ORDER ID'] !== undefined ? colMap['STATUS ORDER ID'] : (colMap['STATUS ORDER'] !== undefined ? colMap['STATUS ORDER'] : colMap['STATUS']);

          if (idxMsisdn === undefined) continue;

          var usedCols = [idxTahunH, idxBulan, idxTanggal, idxNik, idxCS, idxMsisdn, idxPelanggan, idxOrderId, idxPaket, idxStatus].filter(function(x) { return x !== undefined; });
          var maxColNeeded = Math.max.apply(null, usedCols) + 1;

          var startRow = headerRow + 2;
          var numRows = lastRow - startRow + 1;
          if (numRows <= 0) continue;

          var rowsData = sh.getRange(startRow, 1, numRows, maxColNeeded).getValues();
          for (var r = 0; r < rowsData.length; r++) {
            var row = rowsData[r];
            var msisdnVal = row[idxMsisdn] ? row[idxMsisdn].toString().trim() : '';
            if (!msisdnVal || msisdnVal === '-') continue;

            var rawTgl = (idxTanggal !== undefined) ? row[idxTanggal] : '';
            var rawThn = (idxTahunH !== undefined) ? row[idxTahunH] : '';

            haloList.push({
              _sortKey: tanggalToTimestamp(rawTgl),
              jenis: cfg.label,
              tahun: ekstrakTahun(rawThn, rawTgl),
              tanggal: formatTanggal(rawTgl),
              bulan: (idxBulan !== undefined && row[idxBulan]) ? row[idxBulan].toString().trim() : '',
              nik: (idxNik !== undefined && row[idxNik]) ? row[idxNik].toString().trim() : '-',
              namaCS: (idxCS !== undefined && row[idxCS]) ? row[idxCS].toString().trim() : 'TANPA NAMA CS',
              msisdn: msisdnVal,
              namaPelanggan: (idxPelanggan !== undefined && row[idxPelanggan]) ? row[idxPelanggan].toString().trim() : '',
              orderId: (idxOrderId !== undefined && row[idxOrderId]) ? row[idxOrderId].toString().trim() : '',
              paket: (idxPaket !== undefined && row[idxPaket]) ? row[idxPaket].toString().trim() : 'TANPA PAKET',
              statusOrder: (idxStatus !== undefined && row[idxStatus]) ? row[idxStatus].toString().trim() : 'OPEN'
            });
          }
        }

        haloList.sort(function(a, b) { return b._sortKey - a._sortKey; });
        haloList.forEach(function(item) { delete item._sortKey; });

        result = { success: true, total: haloList.length, data: haloList };
        try { cacheH.put(cacheKeyH, JSON.stringify(result), 300); } catch (e) {}
        break;
      }

      /* ---- SIMPAN REKAP FCR MOBILE KE DATA_FCR & ARSIP RINGKAS KE JSON_FCR ---- */
      case 'simpanDataFCR': {
        var ssFcr = SpreadsheetApp.openById(KKM_ID);
        var sheetFcrName = 'DATA_FCR';
        var sheetFcr = ssFcr.getSheetByName(sheetFcrName);

        if (!sheetFcr) {
          sheetFcr = ssFcr.insertSheet(sheetFcrName);
          sheetFcr.appendRow([
            'TIMESTAMP_SIMPAN', 'UNIT', 'TOTAL_INTERAKSI', 'TOTAL_CASE',
            'SKOR_FCR_PERSEN', 'TIKET_INFORMASI_PENALTI', 'STATUS_TARGET_97'
          ]);
        }

        var sum = param.summary || {};
        var fcrVal = parseFloat(sum.fcrPercent || 0);
        var statusTarget = fcrVal >= 97 ? 'ACHIEVE (>= 97%)' : 'NOT ACHIEVE (< 97%)';

        sheetFcr.appendRow([
          new Date(),
          sum.unit || 'GraPARI Painan',
          sum.interaksi || 0,
          sum.totalCase || 0,
          fcrVal + '%',
          sum.infoTickets || 0,
          statusTarget
        ]);

        var shFcrDb = ssFcr.getSheetByName('JSON_FCR');
        if (!shFcrDb) {
          shFcrDb = ssFcr.insertSheet('JSON_FCR');
        }

        var existingInt = {};
        var existingCase = {};
        if (shFcrDb.getLastRow() > 0) {
          try {
            var oldChunks = shFcrDb.getRange(1, 1, shFcrDb.getLastRow(), 1).getValues();
            var oldStr = oldChunks.map(function(r) { return r[0]; }).join('');
            if (oldStr) {
              var oldObj = JSON.parse(oldStr);
              (oldObj.interaksiRows || []).forEach(function(it) {
                if (it.id) existingInt[it.id] = it;
              });
              (oldObj.caseRows || []).forEach(function(cs) {
                if (cs.idCase) existingCase[cs.idCase.toUpperCase()] = cs;
              });
            }
          } catch (e) {}
        }

        (param.interaksiRows || []).forEach(function(it) {
          if (it.id) existingInt[it.id] = it;
        });
        (param.caseRows || []).forEach(function(cs) {
          if (cs.idCase) existingCase[cs.idCase.toUpperCase()] = cs;
        });

        var mergedInt = Object.keys(existingInt).map(function(k) { return existingInt[k]; });
        var mergedCase = Object.keys(existingCase).map(function(k) { return existingCase[k]; });

        var jsonFcrStr = JSON.stringify({
          updatedAt: new Date().toISOString(),
          interaksiRows: mergedInt,
          caseRows: mergedCase
        });

        shFcrDb.clearContents();
        var chunkSize = 45000;
        var rIdx = 1;
        for (var pos = 0; pos < jsonFcrStr.length; pos += chunkSize) {
          shFcrDb.getRange(rIdx, 1).setValue(jsonFcrStr.substring(pos, pos + chunkSize));
          rIdx++;
        }

        result = {
          success: true,
          totalInteraksi: mergedInt.length,
          totalCase: mergedCase.length
        };
        break;
      }

      /* ---- AMBIL ARSIP DATA FCR DARI SHEET JSON_FCR ---- */
      case 'ambilDataFCR': {
        var ssFcrGet = SpreadsheetApp.openById(KKM_ID);
        var shFcrGet = ssFcrGet.getSheetByName('JSON_FCR');
        if (!shFcrGet || shFcrGet.getLastRow() === 0) {
          result = { success: false, error: 'Database FCR belum tersimpan di Sheet' };
          break;
        }
        var chunksFcr = shFcrGet.getRange(1, 1, shFcrGet.getLastRow(), 1).getValues();
        var fullFcrStr = chunksFcr.map(function(r) { return r[0]; }).join('');
        var parsedFcr = JSON.parse(fullFcrStr);
        result = {
          success: true,
          interaksiRows: parsedFcr.interaksiRows || [],
          caseRows: parsedFcr.caseRows || []
        };
        break;
      }

      /* ---- SIMPAN DATA VISIT KE SHEET DATA_VISIT ---- */
      case 'simpanDataVisit': {
        var ssVis = SpreadsheetApp.openById(KKM_ID);
        var sheetVisName = 'DATA_VISIT';
        var sheetVis = ssVis.getSheetByName(sheetVisName);

        if (!sheetVis) {
          sheetVis = ssVis.insertSheet(sheetVisName);
          sheetVis.appendRow([
            'TIMESTAMP_UPLOAD', 'UNIQUE_KEY', 'TRX_DATE', 'VISIT_NUM', 'MSISDN',
            'NO_INDIHOME', 'CUSTOMER_NAME', 'SERVICE_GROUP', 'BRAND', 'SERVICE_RAW',
            'CS_NIK', 'CS_NAME', 'ISSUED_TIME', 'START_SERVE', 'END_SERVE',
            'WAIT_SEC', 'WAIT_DISPLAY', 'SERVE_SEC', 'SERVE_DISPLAY', 'WITHIN_10_MIN'
          ]);
        }

        var lastRowV = sheetVis.getLastRow();
        var existingKeysV = {};
        if (lastRowV > 1) {
          var keyVals = sheetVis.getRange(2, 2, lastRowV - 1, 1).getValues();
          for (var i = 0; i < keyVals.length; i++) {
            existingKeysV[String(keyVals[i][0]).trim()] = true;
          }
        }

        var vRows = param.rows || [];
        var toInsertV = [];
        var skippedV = 0;
        var nowV = new Date();

        for (var j = 0; j < vRows.length; j++) {
          var v = vRows[j];
          var uKey = String(v._key || '').trim();
          if (uKey && existingKeysV[uKey]) {
            skippedV++;
            continue;
          }
          if (uKey) existingKeysV[uKey] = true;

          toInsertV.push([
            nowV, uKey, v.trxDate, v.visitNum, v.msisdn,
            v.noIndihome, v.custName, v.serviceGroup, v.brand, v.serviceRaw,
            v.csNik, v.csName, v.issuedTime, v.startServe, v.endServe,
            v.waitSec, v.waitDisplay, v.serveSec, v.serveDisplay, v.within10Min ? 'YA' : 'TIDAK'
          ]);
        }

        if (toInsertV.length > 0) {
          sheetVis.getRange(sheetVis.getLastRow() + 1, 1, toInsertV.length, toInsertV[0].length).setValues(toInsertV);
        }

        result = { success: true, inserted: toInsertV.length, skipped: skippedV };
        break;
      }

      /* ---- AMBIL RIWAYAT DATA VISIT DARI SHEET ---- */
      case 'ambilDataVisit': {
        var ssVisGet = SpreadsheetApp.openById(KKM_ID);
        var sheetVisGet = ssVisGet.getSheetByName('DATA_VISIT');
        if (!sheetVisGet || sheetVisGet.getLastRow() <= 1) {
          result = { success: true, data: [] };
          break;
        }
        var valsV = sheetVisGet.getDataRange().getValues();
        var outV = [];
        for (var r = 1; r < valsV.length; r++) {
          var tglStr = formatTanggal(valsV[r][2]);
          var parts = tglStr.split('-');
          var yr = parts.length === 3 ? (parts[0].length === 4 ? parts[0] : parts[2]) : '';
          var mo = parts.length === 3 ? parseInt(parts[1], 10) : 0;

          outV.push({
            _key: String(valsV[r][1] || '').trim(),
            trxDate: tglStr,
            year: yr,
            monthNum: mo,
            visitNum: String(valsV[r][3] || '').trim(),
            msisdn: String(valsV[r][4] || '').trim(),
            noIndihome: String(valsV[r][5] || '').trim(),
            custName: String(valsV[r][6] || '').trim(),
            serviceGroup: String(valsV[r][7] || '').trim(),
            brand: String(valsV[r][8] || '').trim(),
            serviceRaw: String(valsV[r][9] || '').trim(),
            csNik: String(valsV[r][10] || '').trim(),
            csName: String(valsV[r][11] || '').trim(),
            issuedTime: String(valsV[r][12] || '').trim(),
            startServe: String(valsV[r][13] || '').trim(),
            endServe: String(valsV[r][14] || '').trim(),
            waitSec: Number(valsV[r][15] || 0),
            waitDisplay: String(valsV[r][16] || '00:00').trim(),
            serveSec: Number(valsV[r][17] || 0),
            serveDisplay: String(valsV[r][18] || '00:00').trim(),
            within10Min: String(valsV[r][19] || '').trim().toUpperCase() === 'YA'
          });
        }
        result = { success: true, data: outV };
        break;
      }

      /* ---- SIMPAN DATABASE SHIFTING KE SHEET JSON_SHIFTING & REKAP KE DATA_SHIFTING ---- */
      case 'simpanDatabaseShifting': {
        var ssShift = SpreadsheetApp.openById(KKM_ID);
        var shDb = ssShift.getSheetByName('JSON_SHIFTING');
        if (!shDb) {
          shDb = ssShift.insertSheet('JSON_SHIFTING');
        }

        var existingExpress = {};
        var existingInteraksi = {};
        if (shDb.getLastRow() > 0) {
          try {
            var oldChunks = shDb.getRange(1, 1, shDb.getLastRow(), 1).getValues();
            var oldRaw = oldChunks.map(function(r) { return r[0]; }).join('');
            if (oldRaw) {
              var oldJson = JSON.parse(oldRaw);
              (oldJson.expressRows || []).forEach(function(item) {
                if (item.transaction_id) existingExpress[item.transaction_id] = item;
              });
              (oldJson.interaksiRows || []).forEach(function(item) {
                if (item.id) existingInteraksi[item.id] = item;
              });
            }
          } catch (e) {}
        }

        (param.expressRows || []).forEach(function(item) {
          if (item.transaction_id) existingExpress[item.transaction_id] = item;
        });
        (param.interaksiRows || []).forEach(function(item) {
          if (item.id) existingInteraksi[item.id] = item;
        });

        var mergedExpress = Object.keys(existingExpress).map(function(k) { return existingExpress[k]; });
        var mergedInteraksi = Object.keys(existingInteraksi).map(function(k) { return existingInteraksi[k]; });

        var jsonStr = JSON.stringify({
          updatedAt: new Date().toISOString(),
          expressRows: mergedExpress,
          interaksiRows: mergedInteraksi
        });

        shDb.clearContents();
        var chunkSize = 45000;
        var rowIdx = 1;
        for (var pos = 0; pos < jsonStr.length; pos += chunkSize) {
          shDb.getRange(rowIdx, 1).setValue(jsonStr.substring(pos, pos + chunkSize));
          rowIdx++;
        }

        var sheetShift = ssShift.getSheetByName('DATA_SHIFTING');
        if (!sheetShift) {
          sheetShift = ssShift.insertSheet('DATA_SHIFTING');
          sheetShift.appendRow([
            'TIMESTAMP_SIMPAN', 'PERIODE', 'MYGRAPARI_SUKSES_A', 'VISIT_CS_KIP_B',
            'TOTAL_A_PLUS_B', 'SKOR_SHIFT_PERSEN', 'GANTI_KARTU_A', 'GANTI_KARTU_B',
            'HALO_A', 'HALO_B', 'INDIHOME_A', 'INDIHOME_B'
          ]);
        }

        var sumS = param.summary || {};
        sheetShift.appendRow([
          new Date(),
          sumS.periode || '-',
          sumS.totalA || 0,
          sumS.totalB || 0,
          sumS.totalAB || 0,
          (sumS.shiftPercent || 0) + '%',
          sumS.gantiKartuA || 0,
          sumS.gantiKartuB || 0,
          sumS.haloA || 0,
          sumS.haloB || 0,
          sumS.indihomeA || 0,
          sumS.indihomeB || 0
        ]);

        result = {
          success: true,
          totalExpress: mergedExpress.length,
          totalInteraksi: mergedInteraksi.length
        };
        break;
      }

      /* ---- AMBIL DATABASE SHIFTING DARI SHEET JSON_SHIFTING ---- */
      case 'ambilDatabaseShifting': {
        var ssDbGet = SpreadsheetApp.openById(KKM_ID);
        var shDbGet = ssDbGet.getSheetByName('JSON_SHIFTING');
        if (!shDbGet || shDbGet.getLastRow() === 0) {
          result = { success: false, error: 'Database Shifting belum tersimpan' };
          break;
        }
        var chunks = shDbGet.getRange(1, 1, shDbGet.getLastRow(), 1).getValues();
        var fullJsonStr = chunks.map(function(r) { return r[0]; }).join('');
        var parsedDb = JSON.parse(fullJsonStr);
        result = {
          success: true,
          expressRows: parsedDb.expressRows || [],
          interaksiRows: parsedDb.interaksiRows || []
        };
        break;
      }

      /* ---- SIMPAN DATA TNPS FIXED KE SHEET DATA_TNPS_FIX ---- */
      case 'simpanDataTNPSFix': {
        var ssFix = SpreadsheetApp.openById(KKM_ID);
        var sheetFixName = 'DATA_TNPS_FIX';
        var sheetFix = ssFix.getSheetByName(sheetFixName);

        if (!sheetFix) {
          sheetFix = ssFix.insertSheet(sheetFixName);
          sheetFix.appendRow([
            'TIMESTAMP_UPLOAD', 'ID_TRX', 'MSISDN', 'SURVEY_DATE', 'WEEK_LABEL',
            'UNIT_NAME', 'CITY_NAME', 'CHANNEL', 'SERVICE', 'SUB_CATEGORY',
            'NAMA_PELANGGAN', 'Q1_ANS', 'Q2_ANS', 'Q3_ANS', 'Q4_ANS', 'Q5_ANS',
            'SKOR_HITUNG', 'KATEGORI_TNPS', 'KATEGORI_UTAMA', 'Q6_ANS'
          ]);
        }

        var lastRowFix = sheetFix.getLastRow();
        var existingFixIds = {};
        if (lastRowFix > 1) {
          var fixIdVals = sheetFix.getRange(2, 2, lastRowFix - 1, 1).getValues();
          for (var i = 0; i < fixIdVals.length; i++) {
            existingFixIds[String(fixIdVals[i][0]).trim()] = true;
          }
        }

        var fRows = param.rows || [];
        var toInsertFix = [];
        var skippedFix = 0;
        var nowFix = new Date();

        for (var j = 0; j < fRows.length; j++) {
          var r = fRows[j];
          var trxId = String(r.id_trx || '').trim();
          if (trxId && existingFixIds[trxId]) {
            skippedFix++;
            continue;
          }
          if (trxId) existingFixIds[trxId] = true;

          toInsertFix.push([
            nowFix, trxId, r.msisdn, r.survey_date, r.week_label,
            r.unit_name, r.city_name, r.channel, r.service, r.sub_category,
            r.nama_pelanggan, r.q1_ans, r.q2_ans, r.q3_ans, r.q4_ans, r.q5_ans,
            r.skor_hitung, r.kategori_tnps, r.kategori_utama, r.q6_ans
          ]);
        }

        if (toInsertFix.length > 0) {
          sheetFix.getRange(sheetFix.getLastRow() + 1, 1, toInsertFix.length, toInsertFix[0].length).setValues(toInsertFix);
        }

        result = { success: true, inserted: toInsertFix.length, skipped: skippedFix };
        break;
      }

      /* ---- AMBIL RIWAYAT DATA TNPS FIXED DARI SHEET ---- */
      case 'ambilDataTNPSFix': {
        var ssFixGet = SpreadsheetApp.openById(KKM_ID);
        var sheetFixGet = ssFixGet.getSheetByName('DATA_TNPS_FIX');
        if (!sheetFixGet || sheetFixGet.getLastRow() <= 1) {
          result = { success: true, data: [] };
          break;
        }
        var valsF = sheetFixGet.getDataRange().getValues();
        var outF = [];
        for (var r = 1; r < valsF.length; r++) {
          var tglStr = formatTanggal(valsF[r][3]);
          var parts = tglStr.split('-');
          var yr = parts.length === 3 ? (parts[0].length === 4 ? parts[0] : parts[2]) : '';
          var mo = parts.length === 3 ? parseInt(parts[1], 10) : 0;

          outF.push({
            id_trx: String(valsF[r][1] || '').trim(),
            msisdn: String(valsF[r][2] || '').trim(),
            survey_date: tglStr,
            year: yr,
            monthNum: mo,
            week_label: String(valsF[r][4] || '').trim(),
            unit_name: String(valsF[r][5] || '').trim(),
            city_name: String(valsF[r][6] || '').trim(),
            channel: String(valsF[r][7] || '').trim(),
            service: String(valsF[r][8] || '').trim(),
            sub_category: String(valsF[r][9] || '').trim(),
            nama_pelanggan: String(valsF[r][10] || '').trim(),
            q1_ans: valsF[r][11],
            q2_ans: valsF[r][12],
            q3_ans: valsF[r][13],
            q4_ans: valsF[r][14],
            q5_ans: valsF[r][15],
            q6_ans: String(valsF[r][19] || '').trim()
          });
        }
        result = { success: true, data: outF };
        break;
      }

      /* ---- SIMPAN KONFIGURASI UNIT, MASTER CS, API KEY OCR & GLOBAL PICKUP ---- */
      case 'simpanMasterConfig': {
        var ssCfg = SpreadsheetApp.openById(KKM_ID);
        var shCfg = ssCfg.getSheetByName('MASTER_CONFIG');
        if (!shCfg) {
          shCfg = ssCfg.insertSheet('MASTER_CONFIG');
        }

        var existingUnit = 'Painan';
        var existingTerm = 'T0000284';
        var existingCs = [];
        var existingApiKey = '';
        var existingPickup = null;

        if (shCfg.getLastRow() >= 2) {
          var oldRows = shCfg.getDataRange().getValues();
          if (oldRows[0] && oldRows[0][1]) existingUnit = String(oldRows[0][1]).trim() || 'Painan';
          if (oldRows[0] && oldRows[0][3]) existingTerm = String(oldRows[0][3]).trim() || 'T0000284';
          for (var rOld = 2; rOld < oldRows.length; rOld++) {
            var c0 = String(oldRows[rOld][0] || '').trim();
            var c1 = String(oldRows[rOld][1] || '').trim();
            var c2 = String(oldRows[rOld][2] || '').trim();
            var c3 = oldRows[rOld][3];
            if (c0 === '__META_SHARED__') {
              try {
                var metaParsed = JSON.parse(c1 || '{}');
                if (metaParsed.geminiApiKey) existingApiKey = String(metaParsed.geminiApiKey).trim();
                if (metaParsed.globalPickup) existingPickup = metaParsed.globalPickup;
              } catch (e) {}
            } else if (c0 && c1) {
              existingCs.push({
                nik: c0,
                name: c1,
                role: c2 || 'CS_ACTIVE',
                updatedAt: c3 || new Date()
              });
            }
          }
        }

        var cfg = param.config || {};
        var finalUnit = (cfg.unitName !== undefined && String(cfg.unitName).trim() !== '') ? String(cfg.unitName).trim() : existingUnit;
        var finalTerm = (cfg.terminalId !== undefined && String(cfg.terminalId).trim() !== '') ? String(cfg.terminalId).trim() : existingTerm;
        var finalCs = Array.isArray(cfg.csList) ? cfg.csList : existingCs;
        var finalApiKey = (cfg.geminiApiKey !== undefined)
          ? String(cfg.geminiApiKey || '').trim()
          : (param.geminiApiKey !== undefined ? String(param.geminiApiKey || '').trim() : existingApiKey);
        var finalPickup = (cfg.globalPickup !== undefined)
          ? cfg.globalPickup
          : (param.globalPickup !== undefined ? param.globalPickup : existingPickup);

        shCfg.clearContents();
        shCfg.appendRow(['UNIT_NAME', finalUnit, 'TERMINAL_ID', finalTerm]);
        shCfg.appendRow(['NIK_CS', 'NAMA_CS', 'ROLE_STATUS', 'UPDATED_AT']);

        var nowCfg = new Date();
        for (var i = 0; i < finalCs.length; i++) {
          shCfg.appendRow([
            finalCs[i].nik,
            finalCs[i].name,
            finalCs[i].role || 'CS_ACTIVE',
            finalCs[i].updatedAt || nowCfg
          ]);
        }

        shCfg.appendRow([
          '__META_SHARED__',
          JSON.stringify({
            geminiApiKey: finalApiKey,
            globalPickup: finalPickup
          }),
          'SHARED_SYNC',
          nowCfg
        ]);

        result = { success: true, total: finalCs.length };
        break;
      }

      /* ---- AMBIL KONFIGURASI UNIT, MASTER CS, API KEY OCR & GLOBAL PICKUP ---- */
      case 'ambilMasterConfig': {
        var ssCfgGet = SpreadsheetApp.openById(KKM_ID);
        var shCfgGet = ssCfgGet.getSheetByName('MASTER_CONFIG');
        if (!shCfgGet || shCfgGet.getLastRow() < 2) {
          result = { success: false, error: 'Tab MASTER_CONFIG belum diisi', geminiApiKey: '', globalPickup: null };
          break;
        }
        var rowsCfg = shCfgGet.getDataRange().getValues();
        var unitN = String(rowsCfg[0][1] || 'Painan').trim();
        var termId = String(rowsCfg[0][3] || 'T0000284').trim();
        var csArr = [];
        var apiKeyShared = '';
        var pickupShared = null;

        for (var r = 2; r < rowsCfg.length; r++) {
          var nikVal = String(rowsCfg[r][0] || '').trim();
          var namVal = String(rowsCfg[r][1] || '').trim();
          var rolVal = String(rowsCfg[r][2] || 'CS_ACTIVE').trim();
          if (nikVal === '__META_SHARED__') {
            try {
              var mObj = JSON.parse(namVal || '{}');
              apiKeyShared = String(mObj.geminiApiKey || '').trim();
              pickupShared = mObj.globalPickup || null;
            } catch (e) {}
          } else if (nikVal && namVal) {
            csArr.push({ nik: nikVal, name: namVal, role: rolVal });
          }
        }

        result = {
          success: true,
          config: {
            unitName: unitN,
            terminalId: termId,
            csList: csArr,
            geminiApiKey: apiKeyShared,
            globalPickup: pickupShared
          },
          geminiApiKey: apiKeyShared,
          globalPickup: pickupShared
        };
        break;
      }

      /* ---- SIMPAN BARIS DATA DAILY REPORT (ANTI-DUPLIKAT PER TANGGAL) ---- */
      case 'simpanDailyReport': {
        var ssDr = SpreadsheetApp.openById(KKM_ID);
        var shDr = ssDr.getSheetByName('DAILY_REPORT');
        if (!shDr) {
          shDr = ssDr.insertSheet('DAILY_REPORT');
          shDr.appendRow([
            'TANGGAL', 'NIK_CS', 'NAMA_CS',
            'HALO_TODAY_TRX', 'HALO_TODAY_REV', 'HALO_MONTH_TRX', 'HALO_MONTH_REV',
            'CHURN_MONTH', 'INDI_TODAY', 'EZNET_TODAY', 'INDI_MONTH', 'EZNET_MONTH',
            'REV_INDI_TODAY', 'REV_INDI_MONTH', 'RETENTION_MONTH', 'MESH_WIFI', 'SMARTCAM',
            'MYTSEL_TODAY_TRX', 'MYTSEL_TODAY_REV', 'DSC_TODAY_TRX', 'DSC_TODAY_REV', 'ORBIT_TODAY',
            'MYTSEL_MONTH_TRX', 'MYTSEL_MONTH_REV', 'DSC_MONTH_TRX', 'DSC_MONTH_REV', 'ORBIT_MONTH'
          ]);
        }

        var dStr = String(param.dateStr || '').trim();
        if (!dStr) throw new Error('Tanggal wajib diisi');

        var lastR = shDr.getLastRow();
        if (lastR > 1) {
          var existingDates = shDr.getRange(2, 1, lastR - 1, 1).getValues();
          for (var r = existingDates.length - 1; r >= 0; r--) {
            var cellDt = (existingDates[r][0] instanceof Date)
              ? Utilities.formatDate(existingDates[r][0], 'Asia/Jakarta', 'yyyy-MM-dd')
              : String(existingDates[r][0]).trim();
            if (cellDt === dStr) {
              shDr.deleteRow(r + 2);
            }
          }
        }

        var dRows = param.rows || [];
        var toAppend = [];
        for (var i = 0; i < dRows.length; i++) {
          var row = dRows[i];
          toAppend.push([
            dStr, row.nik || '', row.name || '',
            Number(row.haloTodayTrx || 0), Number(row.haloTodayRev || 0), Number(row.haloMonthTrx || 0), Number(row.haloMonthRev || 0),
            Number(row.churnMonth || 0), Number(row.indiTodayTrx || 0), Number(row.eznetTodayTrx || 0), Number(row.indiMonthTrx || 0), Number(row.eznetMonthTrx || 0),
            Number(row.revIndiToday || 0), Number(row.revIndiMonth || 0), Number(row.retentionMonth || 0), Number(row.meshWifiMonth || 0), Number(row.smartcamMonth || 0),
            Number(row.mytselTodayTrx || 0), Number(row.mytselTodayRev || 0), Number(row.dscTodayTrx || 0), Number(row.dscTodayRev || 0), Number(row.orbitTodayTrx || 0),
            Number(row.mytselMonthTrx || 0), Number(row.mytselMonthRev || 0), Number(row.dscMonthTrx || 0), Number(row.dscMonthRev || 0), Number(row.orbitMonthTrx || 0)
          ]);
        }

        if (toAppend.length > 0) {
          shDr.getRange(shDr.getLastRow() + 1, 1, toAppend.length, toAppend[0].length).setValues(toAppend);
        }

        result = { success: true };
        break;
      }

      /* ---- AMBIL SEMUA DATA DAILY REPORT DARI SHEET ---- */
      case 'ambilDailyReport': {
        var ssDrGet = SpreadsheetApp.openById(KKM_ID);
        var shDrGet = ssDrGet.getSheetByName('DAILY_REPORT');
        if (!shDrGet || shDrGet.getLastRow() <= 1) {
          result = { success: true, records: [] };
          break;
        }
        var vals = shDrGet.getDataRange().getValues();
        var records = [];
        for (var r = 1; r < vals.length; r++) {
          var dtCell = (vals[r][0] instanceof Date)
            ? Utilities.formatDate(vals[r][0], 'Asia/Jakarta', 'yyyy-MM-dd')
            : String(vals[r][0] || '').trim();
          if (!dtCell) continue;
          records.push({
            dateStr: dtCell,
            nik: String(vals[r][1] || '').trim(),
            name: String(vals[r][2] || '').trim(),
            haloTodayTrx: Number(vals[r][3] || 0),
            haloTodayRev: Number(vals[r][4] || 0),
            haloMonthTrx: Number(vals[r][5] || 0),
            haloMonthRev: Number(vals[r][6] || 0),
            churnMonth: Number(vals[r][7] || 0),
            indiTodayTrx: Number(vals[r][8] || 0),
            eznetTodayTrx: Number(vals[r][9] || 0),
            indiMonthTrx: Number(vals[r][10] || 0),
            eznetMonthTrx: Number(vals[r][11] || 0),
            revIndiToday: Number(vals[r][12] || 0),
            revIndiMonth: Number(vals[r][13] || 0),
            retentionMonth: Number(vals[r][14] || 0),
            meshWifiMonth: Number(vals[r][15] || 0),
            smartcamMonth: Number(vals[r][16] || 0),
            mytselTodayTrx: Number(vals[r][17] || 0),
            mytselTodayRev: Number(vals[r][18] || 0),
            dscTodayTrx: Number(vals[r][19] || 0),
            dscTodayRev: Number(vals[r][20] || 0),
            orbitTodayTrx: Number(vals[r][21] || 0),
            mytselMonthTrx: Number(vals[r][22] || 0),
            mytselMonthRev: Number(vals[r][23] || 0),
            dscMonthTrx: Number(vals[r][24] || 0),
            dscMonthRev: Number(vals[r][25] || 0),
            orbitMonthTrx: Number(vals[r][26] || 0)
          });
        }
        result = { success: true, records: records };
        break;
      }

      /* ---- AMBIL DAFTAR TANGGAL GAMBAR YANG TERSIMPAN ---- */
      case 'ambilDaftarGambarDaily': {
        var ssImgList = SpreadsheetApp.openById(KKM_ID);
        var shImgList = ssImgList.getSheetByName('ARSIP_GAMBAR_DAILY');
        if (!shImgList || shImgList.getLastRow() <= 1) {
          result = { success: true, items: [] };
          break;
        }
        var metaVals = shImgList.getRange(2, 1, shImgList.getLastRow() - 1, 3).getValues();
        var items = [];
        for (var i = 0; i < metaVals.length; i++) {
          var dtVal = (metaVals[i][0] instanceof Date)
            ? Utilities.formatDate(metaVals[i][0], 'Asia/Jakarta', 'yyyy-MM-dd')
            : String(metaVals[i][0] || '').trim();
          if (dtVal) {
            items.push({
              dateStr: dtVal,
              note: String(metaVals[i][1] || '').trim()
            });
          }
        }
        items.sort(function(a, b) { return a.dateStr.localeCompare(b.dateStr); });
        result = { success: true, items: items };
        break;
      }

      /* ---- AMBIL 1 GAMBAR FULL BERDASARKAN TANGGAL ---- */
      case 'ambilSatuGambarDaily': {
        var targetD = String(param.dateStr || '').trim();
        var ssOne = SpreadsheetApp.openById(KKM_ID);
        var shOne = ssOne.getSheetByName('ARSIP_GAMBAR_DAILY');
        if (!shOne || shOne.getLastRow() <= 1) {
          result = { success: false, error: 'Arsip kosong' };
          break;
        }
        var allR = shOne.getDataRange().getValues();
        var foundB64 = '';
        for (var r = 1; r < allR.length; r++) {
          var dtCell = (allR[r][0] instanceof Date)
            ? Utilities.formatDate(allR[r][0], 'Asia/Jakarta', 'yyyy-MM-dd')
            : String(allR[r][0] || '').trim();
          if (dtCell === targetD) {
            foundB64 = [allR[r][4], allR[r][5], allR[r][6], allR[r][7], allR[r][8], allR[r][9]].join('');
            break;
          }
        }
        result = foundB64 ? { success: true, imageBase64: foundB64 } : { success: false, error: 'Gambar tidak ditemukan' };
        break;
      }

      /* ---- HAPUS GAMBAR DAILY REPORT ---- */
      case 'hapusGambarDaily': {
        var delD = String(param.dateStr || '').trim();
        var ssDel = SpreadsheetApp.openById(KKM_ID);
        var shDel = ssDel.getSheetByName('ARSIP_GAMBAR_DAILY');
        if (shDel && shDel.getLastRow() > 1) {
          var dVals = shDel.getRange(2, 1, shDel.getLastRow() - 1, 1).getValues();
          for (var r = 0; r < dVals.length; r++) {
            var cellStr = (dVals[r][0] instanceof Date)
              ? Utilities.formatDate(dVals[r][0], 'Asia/Jakarta', 'yyyy-MM-dd')
              : String(dVals[r][0]).trim();
            if (cellStr === delD) {
              shDel.deleteRow(r + 2);
              break;
            }
          }
        }
        result = { success: true };
        break;
      }

      /* ---- SIMPAN SETORAN HARIAN KE DATABASE KASIR (DB_KASIR_ID) ---- */
      case 'simpanSetoranHarian': {
        var lockSet = LockService.getScriptLock();
        lockSet.waitLock(10000);
        try {
          var ssSet = SpreadsheetApp.openById(DB_KASIR_ID);
          var shSet = ssSet.getSheetByName('SETORAN_HARIAN');
          if (!shSet) {
            shSet = ssSet.insertSheet('SETORAN_HARIAN');
            shSet.appendRow([
              'TANGGAL', 'ID_ITEM', 'KELOMPOK', 'PENERIMAAN',
              'CASH', 'KARTU', 'QRIS', 'PENGIRIM', 'REKENING_PENYETORAN', 'PENERIMA'
            ]);
          }

          var dtSet = String(param.dateStr || '').trim();
          if (!dtSet) throw new Error('Tanggal setoran wajib diisi');

          var lastRowSet = shSet.getLastRow();
          if (lastRowSet > 1) {
            var datesCol = shSet.getRange(2, 1, lastRowSet - 1, 1).getValues();
            for (var r = datesCol.length - 1; r >= 0; r--) {
              var cDt = (datesCol[r][0] instanceof Date)
                ? Utilities.formatDate(datesCol[r][0], 'Asia/Jakarta', 'yyyy-MM-dd')
                : String(datesCol[r][0] || '').replace(/^'/, '').trim();
              if (cDt === dtSet) {
                shSet.deleteRow(r + 2);
              }
            }
          }

          var sRows = param.rows || [];
          var appendSet = [];
          for (var i = 0; i < sRows.length; i++) {
            var sr = sRows[i];
            appendSet.push([
              "'" + dtSet, sr.id || '', sr.group || '', sr.item || '',
              Number(sr.cash || 0),
              (sr.kartu !== null && sr.kartu !== undefined && sr.kartu !== '') ? Number(sr.kartu || 0) : '',
              (sr.qris !== null && sr.qris !== undefined && sr.qris !== '') ? Number(sr.qris || 0) : '',
              sr.pengirim || '', sr.rekening || '', sr.penerima || ''
            ]);
          }

          if (appendSet.length > 0) {
            shSet.getRange(shSet.getLastRow() + 1, 1, appendSet.length, appendSet[0].length).setValues(appendSet);
          }

          SpreadsheetApp.flush();
          result = { success: true };
        } finally {
          lockSet.releaseLock();
        }
        break;
      }

      /* ---- AMBIL RIWAYAT SETORAN HARIAN DARI DATABASE KASIR (DB_KASIR_ID) ---- */
      case 'ambilSetoranHarian': {
        var ssSetGet = SpreadsheetApp.openById(DB_KASIR_ID);
        var shSetGet = ssSetGet.getSheetByName('SETORAN_HARIAN');
        if (!shSetGet || shSetGet.getLastRow() <= 1) {
          result = { success: true, archive: {} };
          break;
        }
        var valsSet = shSetGet.getDataRange().getValues();
        var arch = {};
        for (var r = 1; r < valsSet.length; r++) {
          var dCell = (valsSet[r][0] instanceof Date)
            ? Utilities.formatDate(valsSet[r][0], 'Asia/Jakarta', 'yyyy-MM-dd')
            : String(valsSet[r][0] || '').replace(/^'/, '').trim();
          if (!dCell) continue;
          if (!arch[dCell]) arch[dCell] = [];
          arch[dCell].push({
            id: String(valsSet[r][1] || ''),
            group: String(valsSet[r][2] || ''),
            item: String(valsSet[r][3] || ''),
            cash: Number(valsSet[r][4] || 0),
            kartu: (valsSet[r][5] === '' || valsSet[r][5] === null) ? null : Number(valsSet[r][5] || 0),
            qris: (valsSet[r][6] === '' || valsSet[r][6] === null) ? null : Number(valsSet[r][6] || 0),
            pengirim: String(valsSet[r][7] || ''),
            rekening: String(valsSet[r][8] || ''),
            penerima: String(valsSet[r][9] || '')
          });
        }
        result = { success: true, archive: arch };
        break;
      }

      /* ---- SIMPAN MODAL AWAL & PENGAMBILAN UANG SIANG HARI KE DATABASE KASIR ---- */
      case 'simpanKalkulatorKasir': {
        var lock = LockService.getScriptLock();
        lock.waitLock(10000);
        try {
          var ssKk = SpreadsheetApp.openById(DB_KASIR_ID);
          var shKk = ssKk.getSheetByName('KALKULATOR_KASIR');
          if (!shKk) {
            shKk = ssKk.insertSheet('KALKULATOR_KASIR');
            shKk.appendRow(['TANGGAL', 'MODAL_AWAL', 'PICKUPS_JSON', 'TOTAL_PICKUP', 'UPDATED_AT']);
          }

          var dtKk = String(param.dateStr || '').trim();
          if (!dtKk) throw new Error('Tanggal wajib diisi');

          var modalVal = Number(param.modalAwal || 0);
          var pickupsArr = Array.isArray(param.pickups) ? param.pickups : [];
          var pickupsJson = JSON.stringify(pickupsArr);
          var totalPick = pickupsArr.reduce(function(acc, item) {
            return acc + (Number(item.amount) || 0);
          }, 0);
          var nowKk = new Date();

          var diffDaysIso = function(aStr, bStr) {
            if (!/^\d{4}-\d{2}-\d{2}$/.test(aStr) || !/^\d{4}-\d{2}-\d{2}$/.test(bStr)) return 9999;
            var a = aStr.split('-');
            var b = bStr.split('-');
            var tA = Date.UTC(Number(a[0]), Number(a[1]) - 1, Number(a[2]));
            var tB = Date.UTC(Number(b[0]), Number(b[1]) - 1, Number(b[2]));
            return Math.round((tA - tB) / 86400000);
          };

          var lastKk = shKk.getLastRow();
          var matchedRows = [];
          if (lastKk > 1) {
            var datesKk = shKk.getRange(2, 1, lastKk - 1, 1).getValues();
            for (var r = 0; r < datesKk.length; r++) {
              var cDt = (datesKk[r][0] instanceof Date)
                ? Utilities.formatDate(datesKk[r][0], 'Asia/Jakarta', 'yyyy-MM-dd')
                : String(datesKk[r][0] || '').replace(/^'/, '').trim();
              if (cDt === dtKk) {
                matchedRows.push(r + 2);
              }
            }
          }

          var rowPayload = ["'" + dtKk, modalVal, pickupsJson, totalPick, nowKk];
          if (matchedRows.length > 0) {
            for (var d = matchedRows.length - 1; d >= 1; d--) {
              shKk.deleteRow(matchedRows[d]);
            }
            shKk.getRange(matchedRows[0], 1, 1, 5).setValues([rowPayload]);
          } else {
            shKk.appendRow(rowPayload);
          }

          // Samakan PICKUPS (uang yang ditarik) untuk baris lain yang berada dalam rentang ±2 hari
          // tanpa mengubah MODAL_AWAL milik tanggal lain
          var cleanLast = shKk.getLastRow();
          if (cleanLast > 1) {
            var allDates = shKk.getRange(2, 1, cleanLast - 1, 1).getValues();
            for (var k = 0; k < allDates.length; k++) {
              var otherDt = (allDates[k][0] instanceof Date)
                ? Utilities.formatDate(allDates[k][0], 'Asia/Jakarta', 'yyyy-MM-dd')
                : String(allDates[k][0] || '').replace(/^'/, '').trim();
              if (otherDt && otherDt !== dtKk && Math.abs(diffDaysIso(dtKk, otherDt)) <= 2) {
                shKk.getRange(k + 2, 3, 1, 3).setValues([[pickupsJson, totalPick, nowKk]]);
              }
            }
          }

          SpreadsheetApp.flush();
          result = { success: true };
        } finally {
          lock.releaseLock();
        }
        break;
      }

      /* ---- AMBIL MODAL AWAL & PENGAMBILAN UANG SIANG HARI DARI DATABASE KASIR ---- */
      case 'ambilKalkulatorKasir': {
        var ssKkGet = SpreadsheetApp.openById(DB_KASIR_ID);
        var shKkGet = ssKkGet.getSheetByName('KALKULATOR_KASIR');
        if (!shKkGet || shKkGet.getLastRow() <= 1) {
          result = { success: true, dataByDate: {} };
          break;
        }

        var valsKk = shKkGet.getRange(2, 1, shKkGet.getLastRow() - 1, 5).getValues();
        var mapKk = {};
        for (var r = 0; r < valsKk.length; r++) {
          var dStr = (valsKk[r][0] instanceof Date)
            ? Utilities.formatDate(valsKk[r][0], 'Asia/Jakarta', 'yyyy-MM-dd')
            : String(valsKk[r][0] || '').replace(/^'/, '').trim();
          if (!dStr) continue;
          var pList = [];
          try { pList = JSON.parse(String(valsKk[r][2] || '[]')); } catch (e) {}
          var updTs = (valsKk[r][4] instanceof Date) ? valsKk[r][4].getTime() : 0;
          mapKk[dStr] = {
            modalAwal: Number(valsKk[r][1] || 0),
            pickups: Array.isArray(pList) ? pList : [],
            updatedAt: updTs
          };
        }

        result = { success: true, dataByDate: mapKk };
        break;
      }

      /* ---- SIMPAN JUMLAH PLG & KET REKAPITULASI KKM KE DATABASE KASIR ---- */
      case 'simpanRekapKkmMeta': {
        var ssRk = SpreadsheetApp.openById(DB_KASIR_ID);
        var shRk = ssRk.getSheetByName('REKAP_KKM_META');
        if (!shRk) {
          shRk = ssRk.insertSheet('REKAP_KKM_META');
          shRk.appendRow(['META_KEY', 'KANAL', 'TANGGAL', 'JUMLAH_PLG', 'KET', 'UPDATED_AT']);
        }

        var mKey = String(param.metaKey || '').trim();
        if (!mKey) throw new Error('metaKey wajib diisi');

        var kName = String(param.kanal || '').trim();
        var tglRk = String(param.dateStr || '').trim();
        var plgVal = String(param.plg !== undefined ? param.plg : '');
        var ketVal = String(param.ket !== undefined ? param.ket : '');
        var nowRk = new Date();

        var lastRk = shRk.getLastRow();
        var foundRow = -1;
        if (lastRk > 1) {
          var keysRk = shRk.getRange(2, 1, lastRk - 1, 1).getValues();
          for (var r = 0; r < keysRk.length; r++) {
            if (String(keysRk[r][0] || '').trim() === mKey) {
              foundRow = r + 2;
              break;
            }
          }
        }

        var payloadRk = [mKey, kName, tglRk, plgVal, ketVal, nowRk];
        if (foundRow > 0) {
          shRk.getRange(foundRow, 1, 1, 6).setValues([payloadRk]);
        } else {
          shRk.appendRow(payloadRk);
        }

        result = { success: true };
        break;
      }

      /* ---- AMBIL JUMLAH PLG & KET REKAPITULASI KKM DARI DATABASE KASIR ---- */
      case 'ambilRekapKkmMeta': {
        var ssRkGet = SpreadsheetApp.openById(DB_KASIR_ID);
        var shRkGet = ssRkGet.getSheetByName('REKAP_KKM_META');
        if (!shRkGet || shRkGet.getLastRow() <= 1) {
          result = { success: true, metaMap: {} };
          break;
        }

        var valsRk = shRkGet.getRange(2, 1, shRkGet.getLastRow() - 1, 5).getValues();
        var mapRk = {};
        for (var r = 0; r < valsRk.length; r++) {
          var kStr = String(valsRk[r][0] || '').trim();
          if (!kStr) continue;
          mapRk[kStr] = {
            plg: String(valsRk[r][3] !== undefined ? valsRk[r][3] : ''),
            ket: String(valsRk[r][4] !== undefined ? valsRk[r][4] : '')
          };
        }

        result = { success: true, metaMap: mapRk };
        break;
      }

      /* ---- SIMPAN MASTER REKENING SETORAN PERMANEN KE DATABASE KASIR ---- */
      case 'simpanMasterRekening': {
        var ssMr = SpreadsheetApp.openById(DB_KASIR_ID);
        var shMr = ssMr.getSheetByName('MASTER_REKENING');
        if (!shMr) {
          shMr = ssMr.insertSheet('MASTER_REKENING');
        }
        shMr.clearContents();
        shMr.appendRow(['ID_ITEM', 'KELOMPOK', 'PENERIMAAN', 'PENGIRIM', 'REKENING_PENYETORAN', 'PENERIMA', 'UPDATED_AT']);

        var mRows = param.rows || [];
        var nowMr = new Date();
        var toWrite = [];
        for (var i = 0; i < mRows.length; i++) {
          var mr = mRows[i];
          toWrite.push([
            mr.id || '', mr.group || '', mr.item || '',
            mr.pengirim || '', mr.rekening || '', mr.penerima || '', nowMr
          ]);
        }
        if (toWrite.length > 0) {
          shMr.getRange(2, 1, toWrite.length, toWrite[0].length).setValues(toWrite);
        }
        result = { success: true };
        break;
      }

      /* ---- AMBIL MASTER REKENING SETORAN DARI DATABASE KASIR ---- */
      case 'ambilMasterRekening': {
        var ssMrGet = SpreadsheetApp.openById(DB_KASIR_ID);
        var shMrGet = ssMrGet.getSheetByName('MASTER_REKENING');
        if (!shMrGet || shMrGet.getLastRow() <= 1) {
          result = { success: true, master: [] };
          break;
        }
        var mVals = shMrGet.getDataRange().getValues();
        var masterList = [];
        for (var r = 1; r < mVals.length; r++) {
          var mId = String(mVals[r][0] || '').trim();
          if (!mId) continue;
          masterList.push({
            id: mId,
            pengirim: String(mVals[r][3] || '').trim(),
            rekening: String(mVals[r][4] || '').trim(),
            penerima: String(mVals[r][5] || '').trim()
          });
        }
        result = { success: true, master: masterList };
        break;
      }

      /* ---- SIMPAN REKAP INSLA MOBILE KE TAB INSLA_MOBILE ---- */
      case 'simpanInSlaMobile': {
        var ssSla = SpreadsheetApp.openById(KKM_ID);
        var shSla = ssSla.getSheetByName('INSLA_MOBILE');
        if (!shSla) {
          shSla = ssSla.insertSheet('INSLA_MOBILE');
          shSla.appendRow(['PERIODE', 'CREATOR_ID', 'NAMA_CS', 'TOTAL_CASE', 'IN_SLA', 'OUT_OF_SLA', 'PCT_INSLA', 'UPDATED_AT', 'RAW_JSON']);
        }

        var periodeKey = String(param.periode || '').trim();
        var csRows = param.csSummary || [];
        var nowSla = new Date();

        // Hapus baris lama untuk periode yang sama agar tidak duplikat
        if (shSla.getLastRow() > 1) {
          var existingSla = shSla.getDataRange().getValues();
          for (var i = existingSla.length - 1; i >= 1; i--) {
            if (String(existingSla[i][0] || '').trim() === periodeKey) {
              shSla.deleteRow(i + 1);
            }
          }
        }

        var toAppendSla = [];
        for (var j = 0; j < csRows.length; j++) {
          var c = csRows[j];
          toAppendSla.push([
            periodeKey,
            c.creatorId || '',
            c.csName || '',
            Number(c.total || 0),
            Number(c.inSla || 0),
            Number(c.outOfSla || 0),
            Number(c.pct || 0),
            nowSla,
            JSON.stringify(c)
          ]);
        }
        if (toAppendSla.length > 0) {
          shSla.getRange(shSla.getLastRow() + 1, 1, toAppendSla.length, toAppendSla[0].length).setValues(toAppendSla);
        }
        result = { success: true };
        break;
      }

      /* ---- AMBIL ARSIP INSLA MOBILE ---- */
      case 'ambilInSlaMobile': {
        var ssSlaGet = SpreadsheetApp.openById(KKM_ID);
        var shSlaGet = ssSlaGet.getSheetByName('INSLA_MOBILE');
        if (!shSlaGet || shSlaGet.getLastRow() <= 1) {
          result = { success: true, archive: {} };
          break;
        }
        var valsSla = shSlaGet.getDataRange().getValues();
        var archSla = {};
        for (var r = 1; r < valsSla.length; r++) {
          var pKey = String(valsSla[r][0] || '').trim();
          var rawJ = String(valsSla[r][8] || '').trim();
          if (!pKey || !rawJ) continue;
          if (!archSla[pKey]) archSla[pKey] = [];
          try { archSla[pKey].push(JSON.parse(rawJ)); } catch (e) {}
        }
        result = { success: true, archive: archSla };
        break;
      }

      default:
        result = {
          success: false,
          error: 'Action tidak valid: ' + action,
          validActions: ['ping','cekDataLengkap','updateRowData','cekNama','cekOrderByNomor','updateStatus','cekKIP','simpanDataTNPS','ambilDataTNPS','getIndihomePSB','getHaloPSB','simpanDailyReport','ambilDailyReport','simpanSetoranHarian','ambilSetoranHarian','simpanKalkulatorKasir','ambilKalkulatorKasir','simpanRekapKkmMeta','ambilRekapKkmMeta']
        };
    }

  } catch (error) {
    console.error('GAS Error:', error);
    result = { success: false, error: error.toString(), message: error.message };
  }

  return result;
}

function readRowColumns(sheet, row, colNames, colMap) {
  if (colNames.length === 0) return {};
  var minCol = Infinity;
  var maxCol = -Infinity;
  for (var i = 0; i < colNames.length; i++) {
    var c = colMap[colNames[i]];
    if (c) {
      if (c < minCol) minCol = c;
      if (c > maxCol) maxCol = c;
    }
  }
  if (maxCol === -Infinity) return {};

  var values = sheet.getRange(row, minCol, 1, maxCol - minCol + 1).getValues()[0];
  var result = {};
  for (var i = 0; i < colNames.length; i++) {
    var name = colNames[i];
    var colIdx = colMap[name];
    result[name] = colIdx ? (values[colIdx - minCol] || '') : '';
  }
  return result;
}
