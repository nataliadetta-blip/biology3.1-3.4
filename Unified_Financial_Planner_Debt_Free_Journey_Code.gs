/**
 * The Ultimate Financial Planner 2027
 * Backend Google Apps Script
 */

function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('The Ultimate Financial Planner 2027')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .addMetaTag('mobile-web-app-capable', 'yes')
    .addMetaTag('apple-mobile-web-app-capable', 'yes')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getDatabase_() {
  var prop = PropertiesService.getScriptProperties();
  var active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) {
    return active;
  }
  var id = prop.getProperty('SPREADSHEET_ID');
  if (id) {
    try {
      return SpreadsheetApp.openById(id);
    } catch (e) {}
  }
  var ss = SpreadsheetApp.create('The Ultimate Financial Planner 2027 - Database');
  prop.setProperty('SPREADSHEET_ID', ss.getId());
  return ss;
}

function getAppSecret_() {
  var prop = PropertiesService.getScriptProperties();
  var secret = prop.getProperty('APP_SECRET');
  if (!secret) {
    secret = Utilities.getUuid();
    prop.setProperty('APP_SECRET', secret);
  }
  return secret;
}

function hashPassword_(salt, password) {
  var raw = salt + password;
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, raw, Utilities.Charset.UTF_8);
  return bytes.map(function(b) {
    var v = (b < 0 ? b + 256 : b).toString(16);
    return v.length === 1 ? '0' + v : v;
  }).join('');
}

function createToken_(username, role) {
  var secret = getAppSecret_();
  var exp = new Date().getTime() + (12 * 60 * 60 * 1000); // 12 jam
  var payloadObj = { u: username, r: role, exp: exp };
  var payloadStr = Utilities.base64EncodeWebSafe(JSON.stringify(payloadObj));
  var sigBytes = Utilities.computeHmacSha256Signature(payloadStr, secret);
  var signature = Utilities.base64EncodeWebSafe(sigBytes);
  return payloadStr + '.' + signature;
}

function verifyToken_(token) {
  if (!token || typeof token !== 'string') return null;
  var parts = token.split('.');
  if (parts.length !== 2) return null;
  var payloadStr = parts[0];
  var signature = parts[1];
  var secret = getAppSecret_();
  var expSigBytes = Utilities.computeHmacSha256Signature(payloadStr, secret);
  var expectedSig = Utilities.base64EncodeWebSafe(expSigBytes);
  if (signature !== expectedSig) return null;
  
  try {
    var jsonText = Utilities.newBlob(Utilities.base64DecodeWebSafe(payloadStr)).getDataAsString();
    var data = JSON.parse(jsonText);
    if (!data.exp || new Date().getTime() > data.exp) return null;
    return data;
  } catch (err) {
    return null;
  }
}

function checkAuth_(token, allowedRoles) {
  var auth = verifyToken_(token);
  if (!auth) {
    return { ok: false, error: 'Sesi berakhir atau tidak sah. Silakan masuk kembali.', expired: true };
  }
  if (allowedRoles && allowedRoles.indexOf(auth.r) === -1) {
    return { ok: false, error: 'Akses ditolak: peran Anda tidak memiliki otorisasi.' };
  }
  return { ok: true, user: auth };
}

function logActivity_(username, action, details) {
  try {
    var ss = getDatabase_();
    var sheet = ss.getSheetByName('Activity');
    if (sheet) {
      sheet.appendRow([
        Utilities.getUuid(),
        username || 'system',
        action,
        details || '',
        Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss')
      ]);
    }
  } catch (e) {}
}

function setupDatabase() {
  var ss = getDatabase_();
  getAppSecret_();
  
  var sheetsDef = [
    {
      name: 'Transaksi',
      headers: ['id', 'tanggal', 'jenisTransaksi', 'kategori', 'nominal', 'metodeBayar', 'keterangan', 'statusTagihan', 'createdAt'],
      formats: ['@', 'yyyy-MM-dd', '@', '@', '#,##0', '@', '@', '@', 'yyyy-MM-dd HH:mm:ss']
    },
    {
      name: 'AnggaranBulanan',
      headers: ['id', 'bulanTahun', 'kategori', 'alokasiNominal', 'catatan', 'createdAt'],
      formats: ['@', '@', '@', '#,##0', '@', 'yyyy-MM-dd HH:mm:ss']
    },
    {
      name: 'TabunganTujuan',
      headers: ['id', 'namaTarget', 'targetNominal', 'terkumpul', 'tenggatTanggal', 'prioritas', 'status', 'createdAt'],
      formats: ['@', '@', '#,##0', '#,##0', 'yyyy-MM-dd', '@', '@', 'yyyy-MM-dd HH:mm:ss']
    },
    {
      name: 'CatatanHutang',
      headers: ['id', 'namaHutang', 'pemberiPinjaman', 'totalPinjaman', 'sisaPokok', 'bungaPersen', 'cicilanPerBulan', 'jatuhTempo', 'createdAt'],
      formats: ['@', '@', '@', '#,##0', '#,##0', '0.00', '#,##0', 'yyyy-MM-dd', 'yyyy-MM-dd HH:mm:ss']
    },
    {
      name: 'AsetBersih',
      headers: ['id', 'namaAset', 'kategoriAset', 'nilaiAset', 'jenisNilai', 'keterangan', 'createdAt'],
      formats: ['@', '@', '@', '#,##0', '@', '@', 'yyyy-MM-dd HH:mm:ss']
    },
    {
      name: 'LanggananRutin',
      headers: ['id', 'namaLangganan', 'biayaBulanan', 'tanggalDebet', 'siklus', 'status', 'createdAt'],
      formats: ['@', '@', '#,##0', '0', '@', '@', 'yyyy-MM-dd HH:mm:ss']
    },
    {
      name: 'Pengaturan',
      headers: ['id', 'namaPengguna', 'saldoAwal', 'formatTanggal', 'mataUang', 'createdAt'],
      formats: ['@', '@', '#,##0', '@', '@', 'yyyy-MM-dd HH:mm:ss']
    },
    {
      name: 'Users',
      headers: ['username', 'nama', 'role', 'passwordHash', 'salt', 'passwordAwal', 'aktif', 'dibuatPada'],
      formats: ['@', '@', '@', '@', '@', '@', '@', 'yyyy-MM-dd HH:mm:ss']
    },
    {
      name: 'Activity',
      headers: ['id', 'username', 'action', 'details', 'timestamp'],
      formats: ['@', '@', '@', '@', 'yyyy-MM-dd HH:mm:ss']
    },
    {
      name: 'DebtAppState',
      headers: ['username', 'jsonValue', 'updatedAt'],
      formats: ['@', '@', 'yyyy-MM-dd HH:mm:ss']
    },
    {
      name: 'DebtJourneyDebts',
      headers: ['username', 'id', 'name', 'category', 'originalBalance', 'currentBalance', 'apr', 'minPayment', 'dueDay', 'lender', 'startDate', 'promo0Pct', 'notes'],
      formats: ['@', '@', '@', '@', '#,##0.00', '#,##0.00', '0.00', '#,##0.00', '0', '@', '@', '@', '@']
    },
    {
      name: 'DebtJourneyBudget',
      headers: ['username', 'type', 'category', 'amount'],
      formats: ['@', '@', '@', '#,##0.00']
    },
    {
      name: 'DebtPayments',
      headers: ['username', 'monthKey', 'debtId', 'paid'],
      formats: ['@', '@', '@', '@']
    }
  ];

  var sampleIds = { Transaksi: [], AnggaranBulanan: [], TabunganTujuan: [], CatatanHutang: [], AsetBersih: [], LanggananRutin: [] };
  var now = new Date();
  var tz = Session.getScriptTimeZone();
  var nowStr = Utilities.formatDate(now, tz, 'yyyy-MM-dd HH:mm:ss');
  var currentMonth = Utilities.formatDate(now, tz, 'yyyy-MM');

  sheetsDef.forEach(function(item) {
    var sh = ss.getSheetByName(item.name);
    var isNew = false;
    if (!sh) {
      sh = ss.insertSheet(item.name);
      sh.appendRow(item.headers);
      sh.setFrozenRows(1);
      isNew = true;
    }
    
    // Set column format
    for (var c = 0; c < item.formats.length; c++) {
      sh.getRange(1, c + 1, Math.max(sh.getMaxRows(), 2), 1).setNumberFormat(item.formats[c]);
    }

    if (isNew || sh.getLastRow() <= 1) {
      if (item.name === 'Pengaturan') {
        sh.appendRow(['CFG-1', 'Budi Santoso', 15000000, 'DD/MM/YYYY', 'IDR', nowStr]);
      } else if (item.name === 'Users') {
        var salt1 = Utilities.getUuid();
        var pass1 = 'Anggota2027!';
        var hash1 = hashPassword_(salt1, pass1);
        sh.appendRow(['anggota@planner.id', 'Anggota Tim Finansial', 'anggota', hash1, salt1, pass1, 'true', nowStr]);
      } else if (item.name === 'Transaksi') {
        var sampleTrx = [
          ['TRX-101', Utilities.formatDate(new Date(now.getTime() - 25*86400000), tz, 'yyyy-MM-dd'), 'Pemasukan', 'Gaji Pokok', 22500000, 'Transfer Bank', 'Gaji Bulanan Utama', 'Lunas', nowStr],
          ['TRX-102', Utilities.formatDate(new Date(now.getTime() - 20*86400000), tz, 'yyyy-MM-dd'), 'Pemasukan', 'Dividen & Investasi', 3200000, 'Rekening RDN', 'Dividen Saham BBCA', 'Lunas', nowStr],
          ['TRX-103', Utilities.formatDate(new Date(now.getTime() - 18*86400000), tz, 'yyyy-MM-dd'), 'Pengeluaran', 'Makanan & Minuman', 1250000, 'Kartu Debit', 'Belanja Mingguan Supermarket', 'Lunas', nowStr],
          ['TRX-104', Utilities.formatDate(new Date(now.getTime() - 15*86400000), tz, 'yyyy-MM-dd'), 'Pengeluaran', 'Tagihan & Utilitas', 850000, 'Virtual Account', 'Listrik PLN & PDAM', 'Lunas', nowStr],
          ['TRX-105', Utilities.formatDate(new Date(now.getTime() - 10*86400000), tz, 'yyyy-MM-dd'), 'Pengeluaran', 'Transportasi', 650000, 'E-Wallet', 'Bensin Pertamax & Tol', 'Lunas', nowStr],
          ['TRX-106', Utilities.formatDate(new Date(now.getTime() - 8*86400000), tz, 'yyyy-MM-dd'), 'Pengeluaran', 'Kesehatan', 450000, 'Kartu Debit', 'Vitamin & Periksa Dokter', 'Lunas', nowStr],
          ['TRX-107', Utilities.formatDate(new Date(now.getTime() - 4*86400000), tz, 'yyyy-MM-dd'), 'Pengeluaran', 'Pendidikan & Kursus', 950000, 'Transfer Bank', 'Kursus Desain UI/UX', 'Lunas', nowStr],
          ['TRX-108', Utilities.formatDate(new Date(now.getTime() - 2*86400000), tz, 'yyyy-MM-dd'), 'Pemasukan', 'Proyek Lepas', 4500000, 'Transfer Bank', 'Pembuatan Website UMKM', 'Lunas', nowStr],
          ['TRX-109', Utilities.formatDate(now, tz, 'yyyy-MM-dd'), 'Pengeluaran', 'Hiburan & Santai', 320000, 'E-Wallet', 'Makan Malam Akhir Pekan', 'Lunas', nowStr]
        ];
        sampleTrx.forEach(function(row) {
          sh.appendRow(row);
          sampleIds.Transaksi.push(row[0]);
        });
      } else if (item.name === 'AnggaranBulanan') {
        var sampleBudgets = [
          ['BUD-1', currentMonth, 'Makanan & Minuman', 4000000, 'Batas belanja konsumsi bulanan', nowStr],
          ['BUD-2', currentMonth, 'Tagihan & Utilitas', 1800000, 'Listrik, wifi, air dan iuran lingkungan', nowStr],
          ['BUD-3', currentMonth, 'Transportasi', 1500000, 'Bahan bakar dan perawatan rutin', nowStr],
          ['BUD-4', currentMonth, 'Kesehatan', 1000000, 'Kebutuhan obat rutin & vitamin', nowStr],
          ['BUD-5', currentMonth, 'Pendidikan & Kursus', 1200000, 'Buku dan materi peningkatan keahlian', nowStr],
          ['BUD-6', currentMonth, 'Hiburan & Santai', 1500000, 'Nongkrong akhir pekan & nonton', nowStr]
        ];
        sampleBudgets.forEach(function(row) {
          sh.appendRow(row);
          sampleIds.AnggaranBulanan.push(row[0]);
        });
      } else if (item.name === 'TabunganTujuan') {
        var sampleSavings = [
          ['GOAL-1', 'Dana Darurat 6 Bulan', 60000000, 42000000, '2027-12-31', 'Tinggi', 'Aktif', nowStr],
          ['GOAL-2', 'Uang Muka Rumah Impian', 120000000, 68000000, '2027-08-31', 'Tinggi', 'Aktif', nowStr],
          ['GOAL-3', 'Liburan Jepang Musim Semi', 25000000, 18500000, '2027-04-15', 'Sedang', 'Aktif', nowStr],
          ['GOAL-4', 'Upgrade Laptop Developer', 28000000, 24000000, '2027-06-30', 'Sedang', 'Aktif', nowStr],
          ['GOAL-5', 'Dana Servis Besar Kendaraan', 7500000, 7500000, '2026-11-20', 'Rendah', 'Tercapai', nowStr]
        ];
        sampleSavings.forEach(function(row) {
          sh.appendRow(row);
          sampleIds.TabunganTujuan.push(row[0]);
        });
      } else if (item.name === 'CatatanHutang') {
        var sampleDebts = [
          ['DEBT-1', 'KPR Rumah Pertama', 'Bank Mandiri', 420000000, 310000000, 6.75, 4150000, '2027-01-10', nowStr],
          ['DEBT-2', 'Cicilan Kendaraan Roda Empat', 'BCA Finance', 185000000, 54000000, 5.20, 3650000, '2027-01-15', nowStr],
          ['DEBT-3', 'Cicilan Peralatan Kerja', 'Kartu Kredit CIMB', 15000000, 4500000, 0.00, 1500000, '2027-01-20', nowStr]
        ];
        sampleDebts.forEach(function(row) {
          sh.appendRow(row);
          sampleIds.CatatanHutang.push(row[0]);
        });
      } else if (item.name === 'AsetBersih') {
        var sampleAssets = [
          ['AST-1', 'Tabungan Utama Payroll', 'Kas & Setara Kas', 35500000, 'Likuid', 'Rekening Bank BCA Prioritas', nowStr],
          ['AST-2', 'Portofolio Saham IHSG Blue Chip', 'Investasi Saham', 142000000, 'Investasi', 'RDN Sinarmas Sekuritas', nowStr],
          ['AST-3', 'Reksa Dana Pasar Uang', 'Investasi Reksadana', 48000000, 'Likuid', 'Bibit Reksadana Sucorinvest', nowStr],
          ['AST-4', 'Logam Mulia Antam (50gr)', 'Komoditas Emas', 68500000, 'Investasi', 'Brankas Pribadi', nowStr],
          ['AST-5', 'Properti Apartemen Serpong', 'Aset Tetap', 450000000, 'Aset Nyata', 'Disewakan berkala', nowStr]
        ];
        sampleAssets.forEach(function(row) {
          sh.appendRow(row);
          sampleIds.AsetBersih.push(row[0]);
        });
      } else if (item.name === 'LanggananRutin') {
        var sampleSubs = [
          ['SUB-1', 'Netflix 4K Family', 186000, 5, 'Bulanan', 'Aktif', nowStr],
          ['SUB-2', 'Spotify Duo Premium', 86000, 12, 'Bulanan', 'Aktif', nowStr],
          ['SUB-3', 'Google Workspace Pro', 145000, 18, 'Bulanan', 'Aktif', nowStr],
          ['SUB-4', 'Langganan Cloud Backup', 45000, 22, 'Bulanan', 'Aktif', nowStr],
          ['SUB-5', 'Gym Membership Gold', 550000, 1, 'Bulanan', 'Aktif', nowStr]
        ];
        sampleSubs.forEach(function(row) {
          sh.appendRow(row);
          sampleIds.LanggananRutin.push(row[0]);
        });
      }
    }
  });

  var prop = PropertiesService.getScriptProperties();
  if (!prop.getProperty('SAMPLE_IDS')) {
    prop.setProperty('SAMPLE_IDS', JSON.stringify(sampleIds));
  }
}

function handleLogin(email, password) {
  try {
    setupDatabase();
    var prop = PropertiesService.getScriptProperties();
    var adminEmail = (prop.getProperty('ADMIN_EMAIL') || 'admin@app.local');
    var adminPass = (prop.getProperty('ADMIN_PASSWORD') || 'abjbf2w83u');

    var cleanEmail = (email || '').trim().toLowerCase();
    var cleanPass = (password || '').trim();

    if (!cleanEmail || !cleanPass) {
      return { ok: false, error: 'Email dan kata sandi wajib diisi.' };
    }

    // Cek akun Admin
    if (adminEmail && cleanEmail === adminEmail.toLowerCase()) {
      if (cleanPass === adminPass) {
        var token = createToken_(adminEmail, 'admin');
        logActivity_(adminEmail, 'Masuk', 'Admin berhasil masuk ke sistem');
        return {
          ok: true,
          token: token,
          user: { username: adminEmail, nama: 'Administrator Finansial', role: 'admin' }
        };
      } else {
        return { ok: false, error: 'Kata sandi administrator salah.' };
      }
    }

    // Cek di Sheet Users
    var ss = getDatabase_();
    var userSheet = ss.getSheetByName('Users');
    if (userSheet && userSheet.getLastRow() > 1) {
      var rows = userSheet.getDataRange().getValues();
      for (var i = 1; i < rows.length; i++) {
        var uEmail = String(rows[i][0]).trim().toLowerCase();
        var uNama = String(rows[i][1]);
        var uRole = String(rows[i][2]);
        var uHash = String(rows[i][3]);
        var uSalt = String(rows[i][4]);
        var uAktif = String(rows[i][6]).toLowerCase() === 'true';

        if (cleanEmail === uEmail) {
          if (!uAktif) {
            return { ok: false, error: 'Akun Anda sedang dinonaktifkan. Hubungi admin.' };
          }
          var computed = hashPassword_(uSalt, cleanPass);
          if (computed === uHash) {
            var tok = createToken_(uEmail, uRole);
            logActivity_(uEmail, 'Masuk', 'Pengguna role ' + uRole + ' masuk ke sistem');
            return {
              ok: true,
              token: tok,
              user: { username: uEmail, nama: uNama, role: uRole }
            };
          } else {
            return { ok: false, error: 'Kata sandi akun salah.' };
          }
        }
      }
    }

    return { ok: false, error: 'Pengguna dengan email tersebut tidak terdaftar.' };
  } catch (err) {
    return { ok: false, error: 'Gagal memproses autentikasi: ' + err.message };
  }
}

function getAppInitialData(token) {
  var auth = checkAuth_(token, ['admin', 'anggota']);
  if (!auth.ok) return auth;

  try {
    setupDatabase();
    var ss = getDatabase_();
    var tz = Session.getScriptTimeZone();

    function readSheetClean(sheetName, dateCols) {
      var sh = ss.getSheetByName(sheetName);
      if (!sh || sh.getLastRow() <= 1) return [];
      var values = sh.getDataRange().getValues();
      var headers = values[0];
      var results = [];
      for (var r = 1; r < values.length; r++) {
        var row = values[r];
        if (row.every(function(cell) { return cell === '' || cell === null; })) continue;
        var obj = {};
        for (var c = 0; c < headers.length; c++) {
          var val = row[c];
          if (val instanceof Date) {
            var isDateTime = headers[c] === 'createdAt' || headers[c] === 'timestamp';
            val = Utilities.formatDate(val, tz, isDateTime ? 'yyyy-MM-dd HH:mm:ss' : 'yyyy-MM-dd');
          }
          obj[headers[c]] = val;
        }
        results.push(obj);
      }
      return results;
    }

    var data = {
      transaksi: readSheetClean('Transaksi'),
      anggaran: readSheetClean('AnggaranBulanan'),
      tabungan: readSheetClean('TabunganTujuan'),
      hutang: readSheetClean('CatatanHutang'),
      aset: readSheetClean('AsetBersih'),
      langganan: readSheetClean('LanggananRutin'),
      pengaturan: readSheetClean('Pengaturan')
    };

    return { ok: true, data: data, currentUser: auth.user };
  } catch (err) {
    return { ok: false, error: 'Gagal memuat basis data: ' + err.message };
  }
}

function saveTransaction(token, form) {
  var auth = checkAuth_(token, ['admin', 'anggota']);
  if (!auth.ok) return auth;

  try {
    var ss = getDatabase_();
    var sh = ss.getSheetByName('Transaksi');
    var lock = LockService.getScriptLock();
    lock.waitLock(10000);

    var tz = Session.getScriptTimeZone();
    var nowStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');
    var nominal = Number(form.nominal) || 0;
    if (nominal <= 0) {
      lock.releaseLock();
      return { ok: false, error: 'Nominal transaksi harus lebih besar dari 0.' };
    }

    var id = form.id;
    var rows = sh.getDataRange().getValues();

    if (id) {
      var rowIndex = -1;
      for (var i = 1; i < rows.length; i++) {
        if (String(rows[i][0]) === String(id)) {
          rowIndex = i + 1;
          break;
        }
      }
      if (rowIndex > 1) {
        var updatedRow = [
          id,
          form.tanggal,
          form.jenisTransaksi,
          form.kategori,
          nominal,
          form.metodeBayar,
          form.keterangan || '',
          form.statusTagihan || 'Lunas',
          rows[rowIndex - 1][8] || nowStr
        ];
        sh.getRange(rowIndex, 1, 1, updatedRow.length).setValues([updatedRow]);
        logActivity_(auth.user.u, 'Ubah Transaksi', 'ID: ' + id + ', Jenis: ' + form.jenisTransaksi + ', Rp' + nominal);
      }
    } else {
      id = 'TRX-' + Utilities.formatDate(new Date(), tz, 'yyMMdd') + '-' + Math.floor(1000 + Math.random() * 9000);
      var newRow = [
        id,
        form.tanggal || Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd'),
        form.jenisTransaksi || 'Pengeluaran',
        form.kategori || 'Umum',
        nominal,
        form.metodeBayar || 'Tunai',
        form.keterangan || '',
        form.statusTagihan || 'Lunas',
        nowStr
      ];
      sh.appendRow(newRow);
      logActivity_(auth.user.u, 'Tambah Transaksi', 'ID: ' + id + ', ' + form.jenisTransaksi + ' Rp' + nominal);
    }

    SpreadsheetApp.flush();
    lock.releaseLock();
    return { ok: true, id: id };
  } catch (err) {
    return { ok: false, error: 'Gagal menyimpan transaksi: ' + err.message };
  }
}

function deleteTransaction(token, id) {
  var auth = checkAuth_(token, ['admin']);
  if (!auth.ok) return auth;

  try {
    var ss = getDatabase_();
    var sh = ss.getSheetByName('Transaksi');
    var rows = sh.getDataRange().getValues();
    for (var i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === String(id)) {
        sh.deleteRow(i + 1);
        logActivity_(auth.user.u, 'Hapus Transaksi', 'Menghapus ID transaksi: ' + id);
        return { ok: true };
      }
    }
    return { ok: false, error: 'Data transaksi tidak ditemukan.' };
  } catch (err) {
    return { ok: false, error: 'Gagal menghapus transaksi: ' + err.message };
  }
}

function saveBudget(token, form) {
  var auth = checkAuth_(token, ['admin', 'anggota']);
  if (!auth.ok) return auth;

  try {
    var ss = getDatabase_();
    var sh = ss.getSheetByName('AnggaranBulanan');
    var tz = Session.getScriptTimeZone();
    var nowStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');
    var alokasi = Number(form.alokasiNominal) || 0;
    if (alokasi <= 0) return { ok: false, error: 'Alokasi anggaran bulanan harus di atas 0.' };

    var id = form.id;
    var rows = sh.getDataRange().getValues();

    if (id) {
      for (var i = 1; i < rows.length; i++) {
        if (String(rows[i][0]) === String(id)) {
          sh.getRange(i + 1, 1, 1, 6).setValues([[
            id,
            form.bulanTahun,
            form.kategori,
            alokasi,
            form.catatan || '',
            rows[i][5] || nowStr
          ]]);
          logActivity_(auth.user.u, 'Ubah Anggaran', 'Kategori: ' + form.kategori + ' Rp' + alokasi);
          return { ok: true, id: id };
        }
      }
    } else {
      id = 'BUD-' + Utilities.formatDate(new Date(), tz, 'yyMM') + '-' + Math.floor(100 + Math.random() * 900);
      sh.appendRow([
        id,
        form.bulanTahun,
        form.kategori,
        alokasi,
        form.catatan || '',
        nowStr
      ]);
      logActivity_(auth.user.u, 'Tambah Anggaran', 'Kategori: ' + form.kategori + ' Rp' + alokasi);
      return { ok: true, id: id };
    }
    return { ok: false, error: 'Data anggaran tidak ditemukan.' };
  } catch (err) {
    return { ok: false, error: 'Gagal menyimpan anggaran: ' + err.message };
  }
}

function deleteBudget(token, id) {
  var auth = checkAuth_(token, ['admin']);
  if (!auth.ok) return auth;
  try {
    var ss = getDatabase_();
    var sh = ss.getSheetByName('AnggaranBulanan');
    var rows = sh.getDataRange().getValues();
    for (var i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === String(id)) {
        sh.deleteRow(i + 1);
        logActivity_(auth.user.u, 'Hapus Anggaran', 'ID: ' + id);
        return { ok: true };
      }
    }
    return { ok: false, error: 'Anggaran tidak ditemukan.' };
  } catch (err) {
    return { ok: false, error: err.message };
  }
}

function saveGoal(token, form) {
  var auth = checkAuth_(token, ['admin', 'anggota']);
  if (!auth.ok) return auth;

  try {
    var ss = getDatabase_();
    var sh = ss.getSheetByName('TabunganTujuan');
    var tz = Session.getScriptTimeZone();
    var nowStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');
    var target = Number(form.targetNominal) || 0;
    var terkumpul = Number(form.terkumpul) || 0;

    var id = form.id;
    var rows = sh.getDataRange().getValues();

    if (id) {
      for (var i = 1; i < rows.length; i++) {
        if (String(rows[i][0]) === String(id)) {
          sh.getRange(i + 1, 1, 1, 8).setValues([[
            id,
            form.namaTarget,
            target,
            terkumpul,
            form.tenggatTanggal || '',
            form.prioritas || 'Sedang',
            form.status || (terkumpul >= target ? 'Tercapai' : 'Aktif'),
            rows[i][7] || nowStr
          ]]);
          logActivity_(auth.user.u, 'Ubah Target Tabungan', form.namaTarget);
          return { ok: true, id: id };
        }
      }
    } else {
      id = 'GOAL-' + Utilities.formatDate(new Date(), tz, 'yyMM') + '-' + Math.floor(100 + Math.random() * 900);
      sh.appendRow([
        id,
        form.namaTarget,
        target,
        terkumpul,
        form.tenggatTanggal || '',
        form.prioritas || 'Sedang',
        form.status || (terkumpul >= target ? 'Tercapai' : 'Aktif'),
        nowStr
      ]);
      logActivity_(auth.user.u, 'Tambah Target Tabungan', form.namaTarget);
      return { ok: true, id: id };
    }
    return { ok: false, error: 'Target tidak ditemukan.' };
  } catch (err) {
    return { ok: false, error: err.message };
  }
}

function deleteGoal(token, id) {
  var auth = checkAuth_(token, ['admin']);
  if (!auth.ok) return auth;
  try {
    var ss = getDatabase_();
    var sh = ss.getSheetByName('TabunganTujuan');
    var rows = sh.getDataRange().getValues();
    for (var i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === String(id)) {
        sh.deleteRow(i + 1);
        logActivity_(auth.user.u, 'Hapus Target Tabungan', 'ID: ' + id);
        return { ok: true };
      }
    }
    return { ok: false, error: 'Target tidak ditemukan.' };
  } catch (err) {
    return { ok: false, error: err.message };
  }
}

function saveDebt(token, form) {
  var auth = checkAuth_(token, ['admin', 'anggota']);
  if (!auth.ok) return auth;

  try {
    var ss = getDatabase_();
    var sh = ss.getSheetByName('CatatanHutang');
    var tz = Session.getScriptTimeZone();
    var nowStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');

    var total = Number(form.totalPinjaman) || 0;
    var sisa = Number(form.sisaPokok) || 0;
    var bunga = Number(form.bungaPersen) || 0;
    var cicilan = Number(form.cicilanPerBulan) || 0;

    var id = form.id;
    var rows = sh.getDataRange().getValues();

    if (id) {
      for (var i = 1; i < rows.length; i++) {
        if (String(rows[i][0]) === String(id)) {
          sh.getRange(i + 1, 1, 1, 9).setValues([[
            id,
            form.namaHutang,
            form.pemberiPinjaman || '',
            total,
            sisa,
            bunga,
            cicilan,
            form.jatuhTempo || '',
            rows[i][8] || nowStr
          ]]);
          logActivity_(auth.user.u, 'Ubah Hutang', form.namaHutang);
          return { ok: true, id: id };
        }
      }
    } else {
      id = 'DEBT-' + Utilities.formatDate(new Date(), tz, 'yyMM') + '-' + Math.floor(100 + Math.random() * 900);
      sh.appendRow([
        id,
        form.namaHutang,
        form.pemberiPinjaman || '',
        total,
        sisa,
        bunga,
        cicilan,
        form.jatuhTempo || '',
        nowStr
      ]);
      logActivity_(auth.user.u, 'Tambah Hutang', form.namaHutang);
      return { ok: true, id: id };
    }
    return { ok: false, error: 'Data hutang tidak ditemukan.' };
  } catch (err) {
    return { ok: false, error: err.message };
  }
}

function deleteDebt(token, id) {
  var auth = checkAuth_(token, ['admin']);
  if (!auth.ok) return auth;
  try {
    var ss = getDatabase_();
    var sh = ss.getSheetByName('CatatanHutang');
    var rows = sh.getDataRange().getValues();
    for (var i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === String(id)) {
        sh.deleteRow(i + 1);
        logActivity_(auth.user.u, 'Hapus Hutang', 'ID: ' + id);
        return { ok: true };
      }
    }
    return { ok: false, error: 'Hutang tidak ditemukan.' };
  } catch (err) {
    return { ok: false, error: err.message };
  }
}

function saveAsset(token, form) {
  var auth = checkAuth_(token, ['admin', 'anggota']);
  if (!auth.ok) return auth;

  try {
    var ss = getDatabase_();
    var sh = ss.getSheetByName('AsetBersih');
    var tz = Session.getScriptTimeZone();
    var nowStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');
    var nilai = Number(form.nilaiAset) || 0;

    var id = form.id;
    var rows = sh.getDataRange().getValues();

    if (id) {
      for (var i = 1; i < rows.length; i++) {
        if (String(rows[i][0]) === String(id)) {
          sh.getRange(i + 1, 1, 1, 7).setValues([[
            id,
            form.namaAset,
            form.kategoriAset,
            nilai,
            form.jenisNilai || 'Likuid',
            form.keterangan || '',
            rows[i][6] || nowStr
          ]]);
          logActivity_(auth.user.u, 'Ubah Aset', form.namaAset + ' Rp' + nilai);
          return { ok: true, id: id };
        }
      }
    } else {
      id = 'AST-' + Utilities.formatDate(new Date(), tz, 'yyMM') + '-' + Math.floor(100 + Math.random() * 900);
      sh.appendRow([
        id,
        form.namaAset,
        form.kategoriAset,
        nilai,
        form.jenisNilai || 'Likuid',
        form.keterangan || '',
        nowStr
      ]);
      logActivity_(auth.user.u, 'Tambah Aset', form.namaAset + ' Rp' + nilai);
      return { ok: true, id: id };
    }
    return { ok: false, error: 'Aset tidak ditemukan.' };
  } catch (err) {
    return { ok: false, error: err.message };
  }
}

function deleteAsset(token, id) {
  var auth = checkAuth_(token, ['admin']);
  if (!auth.ok) return auth;
  try {
    var ss = getDatabase_();
    var sh = ss.getSheetByName('AsetBersih');
    var rows = sh.getDataRange().getValues();
    for (var i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === String(id)) {
        sh.deleteRow(i + 1);
        logActivity_(auth.user.u, 'Hapus Aset', 'ID: ' + id);
        return { ok: true };
      }
    }
    return { ok: false, error: 'Aset tidak ditemukan.' };
  } catch (err) {
    return { ok: false, error: err.message };
  }
}

function saveSubscription(token, form) {
  var auth = checkAuth_(token, ['admin', 'anggota']);
  if (!auth.ok) return auth;

  try {
    var ss = getDatabase_();
    var sh = ss.getSheetByName('LanggananRutin');
    var tz = Session.getScriptTimeZone();
    var nowStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');
    var biaya = Number(form.biayaBulanan) || 0;
    var tgl = Number(form.tanggalDebet) || 1;

    var id = form.id;
    var rows = sh.getDataRange().getValues();

    if (id) {
      for (var i = 1; i < rows.length; i++) {
        if (String(rows[i][0]) === String(id)) {
          sh.getRange(i + 1, 1, 1, 7).setValues([[
            id,
            form.namaLangganan,
            biaya,
            tgl,
            form.siklus || 'Bulanan',
            form.status || 'Aktif',
            rows[i][6] || nowStr
          ]]);
          logActivity_(auth.user.u, 'Ubah Langganan', form.namaLangganan);
          return { ok: true, id: id };
        }
      }
    } else {
      id = 'SUB-' + Utilities.formatDate(new Date(), tz, 'yyMM') + '-' + Math.floor(100 + Math.random() * 900);
      sh.appendRow([
        id,
        form.namaLangganan,
        biaya,
        tgl,
        form.siklus || 'Bulanan',
        form.status || 'Aktif',
        nowStr
      ]);
      logActivity_(auth.user.u, 'Tambah Langganan', form.namaLangganan);
      return { ok: true, id: id };
    }
    return { ok: false, error: 'Langganan tidak ditemukan.' };
  } catch (err) {
    return { ok: false, error: err.message };
  }
}

function deleteSubscription(token, id) {
  var auth = checkAuth_(token, ['admin']);
  if (!auth.ok) return auth;
  try {
    var ss = getDatabase_();
    var sh = ss.getSheetByName('LanggananRutin');
    var rows = sh.getDataRange().getValues();
    for (var i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === String(id)) {
        sh.deleteRow(i + 1);
        logActivity_(auth.user.u, 'Hapus Langganan', 'ID: ' + id);
        return { ok: true };
      }
    }
    return { ok: false, error: 'Langganan tidak ditemukan.' };
  } catch (err) {
    return { ok: false, error: err.message };
  }
}

function saveSettings(token, form) {
  var auth = checkAuth_(token, ['admin']);
  if (!auth.ok) return auth;

  try {
    var ss = getDatabase_();
    var sh = ss.getSheetByName('Pengaturan');
    var tz = Session.getScriptTimeZone();
    var nowStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');
    var saldoAwal = Number(form.saldoAwal) || 0;

    if (sh.getLastRow() > 1) {
      sh.getRange(2, 1, 1, 6).setValues([[
        'CFG-1',
        form.namaPengguna || 'Pemilik Akun',
        saldoAwal,
        form.formatTanggal || 'DD/MM/YYYY',
        form.mataUang || 'IDR',
        nowStr
      ]]);
    } else {
      sh.appendRow([
        'CFG-1',
        form.namaPengguna || 'Pemilik Akun',
        saldoAwal,
        form.formatTanggal || 'DD/MM/YYYY',
        form.mataUang || 'IDR',
        nowStr
      ]);
    }
    logActivity_(auth.user.u, 'Perbarui Pengaturan', 'Mata uang: ' + (form.mataUang || 'IDR'));
    return { ok: true };
  } catch (err) {
    return { ok: false, error: 'Gagal menyimpan pengaturan: ' + err.message };
  }
}

function deleteSampleData(token) {
  var auth = checkAuth_(token, ['admin']);
  if (!auth.ok) return auth;

  try {
    var prop = PropertiesService.getScriptProperties();
    var sampleStr = prop.getProperty('SAMPLE_IDS');
    if (!sampleStr) {
      return { ok: false, error: 'Data contoh sudah pernah dihapus atau tidak ditemukan.' };
    }

    var sampleIds = JSON.parse(sampleStr);
    var ss = getDatabase_();

    Object.keys(sampleIds).forEach(function(sheetName) {
      var idsToDelete = sampleIds[sheetName];
      if (!idsToDelete || !idsToDelete.length) return;
      var sh = ss.getSheetByName(sheetName);
      if (!sh || sh.getLastRow() <= 1) return;

      var rows = sh.getDataRange().getValues();
      for (var r = rows.length - 1; r >= 1; r--) {
        var rowId = String(rows[r][0]);
        if (idsToDelete.indexOf(rowId) !== -1) {
          sh.deleteRow(r + 1);
        }
      }
    });

    prop.deleteProperty('SAMPLE_IDS');
    logActivity_(auth.user.u, 'Hapus Data Contoh', 'Seluruh data bawaan demo telah dibersihkan');
    return { ok: true, message: 'Data contoh berhasil dibersihkan.' };
  } catch (err) {
    return { ok: false, error: 'Gagal menghapus data contoh: ' + err.message };
  }
}


/* ============================================================================
 * DEBT-FREE JOURNEY MODULE
 * Uses Financial Planner authentication and stores one state snapshot per user.
 * Frontend-compatible method names: loadAppState(token), saveAppState(token, state).
 * ========================================================================== */

function loadAppState(token) {
  var auth = checkAuth_(token, ['admin', 'anggota']);
  if (!auth.ok) return auth;

  try {
    var ss = getDatabase_();
    var sh = ss.getSheetByName('DebtAppState');
    if (!sh || sh.getLastRow() <= 1) return null;

    var rows = sh.getDataRange().getValues();
    for (var i = 1; i < rows.length; i++) {
      if (String(rows[i][0]).toLowerCase() === String(auth.user.u).toLowerCase() && rows[i][1]) {
        var state = JSON.parse(rows[i][1]);
        return { ok: true, data: state, updatedAt: rows[i][2] || '' };
      }
    }
    return null;
  } catch (err) {
    return { ok: false, error: 'Gagal memuat Debt-Free Journey: ' + err.message };
  }
}

function saveAppState(token, stateObj) {
  var auth = checkAuth_(token, ['admin', 'anggota']);
  if (!auth.ok) return auth;

  if (!stateObj || typeof stateObj !== 'object' || Array.isArray(stateObj)) {
    return { ok: false, error: 'Format state aplikasi tidak valid.' };
  }

  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var ss = getDatabase_();
    var username = String(auth.user.u);
    var now = new Date();
    var nowStr = Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
    var jsonStr = JSON.stringify(stateObj);

    // Full JSON snapshot, isolated by authenticated username.
    var stateSheet = ss.getSheetByName('DebtAppState');
    var stateRows = stateSheet.getDataRange().getValues();
    var rowIndex = -1;
    for (var i = 1; i < stateRows.length; i++) {
      if (String(stateRows[i][0]).toLowerCase() === username.toLowerCase()) {
        rowIndex = i + 1;
        break;
      }
    }
    if (rowIndex > 1) {
      stateSheet.getRange(rowIndex, 2, 1, 2).setValues([[jsonStr, nowStr]]);
    } else {
      stateSheet.appendRow([username, jsonStr, nowStr]);
    }

    // Refresh readable debt mirror for this user only.
    var debtSheet = ss.getSheetByName('DebtJourneyDebts');
    deleteRowsForUser_(debtSheet, username);
    var debts = Array.isArray(stateObj.debts) ? stateObj.debts : [];
    if (debts.length) {
      var debtRows = debts.map(function(d) {
        return [
          username, d.id || '', d.name || '', d.category || '',
          Number(d.original) || 0, Number(d.balance) || 0,
          Number(d.apr) || 0, Number(d.minPayment) || 0,
          Number(d.dueDay) || 1, d.lender || '', d.startDate || '',
          d.promo ? 'YES' : 'NO', d.notes || ''
        ];
      });
      debtSheet.getRange(debtSheet.getLastRow() + 1, 1, debtRows.length, 13).setValues(debtRows);
    }

    // Refresh readable budget mirror for this user only.
    var budgetSheet = ss.getSheetByName('DebtJourneyBudget');
    deleteRowsForUser_(budgetSheet, username);
    var budgetRows = [];
    if (stateObj.budget) {
      Object.keys(stateObj.budget.income || {}).forEach(function(k) {
        budgetRows.push([username, 'Income', k, Number(stateObj.budget.income[k]) || 0]);
      });
      Object.keys(stateObj.budget.expenses || {}).forEach(function(k) {
        budgetRows.push([username, 'Expense', k, Number(stateObj.budget.expenses[k]) || 0]);
      });
    }
    if (budgetRows.length) {
      budgetSheet.getRange(budgetSheet.getLastRow() + 1, 1, budgetRows.length, 4).setValues(budgetRows);
    }

    // Refresh monthly payment-status mirror for this user only.
    var paySheet = ss.getSheetByName('DebtPayments');
    deleteRowsForUser_(paySheet, username);
    var paidRows = Object.keys(stateObj.paidThisMonth || {}).map(function(key) {
      var parts = key.split('_');
      return [username, parts.shift() || '', parts.join('_'), stateObj.paidThisMonth[key] ? 'PAID' : 'UNPAID'];
    });
    if (paidRows.length) {
      paySheet.getRange(paySheet.getLastRow() + 1, 1, paidRows.length, 4).setValues(paidRows);
    }

    SpreadsheetApp.flush();
    logActivity_(username, 'Simpan Debt-Free Journey', 'State dan mirror data berhasil diperbarui');
    return { ok: true, updatedAt: nowStr };
  } catch (err) {
    return { ok: false, error: 'Gagal menyimpan Debt-Free Journey: ' + err.message };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

function deleteRowsForUser_(sheet, username) {
  if (!sheet || sheet.getLastRow() <= 1) return;
  var rows = sheet.getDataRange().getValues();
  for (var i = rows.length - 1; i >= 1; i--) {
    if (String(rows[i][0]).toLowerCase() === String(username).toLowerCase()) {
      sheet.deleteRow(i + 1);
    }
  }
}

/**
 * Authenticated REST API for external integrations.
 * POST JSON: { token, action: "load" } or { token, action: "save", state: {...} }
 */
function doPost(e) {
  try {
    var payload = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (payload.action === 'load') {
      var loaded = loadAppState(payload.token);
      if (loaded === null) return jsonResponse({ ok: true, data: null });
      if (loaded.ok === false) return jsonResponse(loaded);
      return jsonResponse({ ok: true, data: loaded.data, updatedAt: loaded.updatedAt });
    }
    if (payload.action === 'save' && payload.state) {
      return jsonResponse(saveAppState(payload.token, payload.state));
    }
    return jsonResponse({ ok: false, error: 'Action atau payload tidak valid.' });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message });
  }
}

function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/* ===== CodeStudio: backup harian — dibuat otomatis, jangan diubah ===== */
/**
 * Backup harian: setiap malam semua sheet disalin ke spreadsheet "<nama> — Backup",
 * satu salinan per hari (Senin…Minggu), jadi 7 hari terakhir selalu tersimpan.
 * Aktifkan sekali: pilih aktifkanBackupHarian di editor Apps Script, lalu Jalankan.
 */
function csHanyaPemilik_() {
  var me = Session.getActiveUser().getEmail();
  if (!me || me !== Session.getEffectiveUser().getEmail()) {
    throw new Error('Hanya pemilik skrip yang boleh menjalankan backup.');
  }
}

function backupSekarang() {
  csHanyaPemilik_();
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('SPREADSHEET_ID');
  var source = id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
  if (!source) throw new Error('Spreadsheet aplikasi belum ada. Jalankan setupDatabase dulu.');
  var backup = null;
  var backupId = props.getProperty('CS_BACKUP_ID');
  if (backupId) {
    try { backup = SpreadsheetApp.openById(backupId); } catch (e) { backup = null; }
  }
  var created = false;
  if (!backup) {
    backup = SpreadsheetApp.create(source.getName() + ' — Backup');
    props.setProperty('CS_BACKUP_ID', backup.getId());
    created = true;
  }
  var blank = created ? backup.getSheets()[0] : null;
  var day = ['Minggu', 'Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu'][new Date().getDay()];
  source.getSheets().forEach(function (sheet) {
    var name = (sheet.getName() + ' · ' + day).slice(0, 99);
    var old = backup.getSheetByName(name);
    var copy = sheet.copyTo(backup);
    if (old) backup.deleteSheet(old);
    copy.setName(name);
  });
  if (blank && backup.getSheets().length > 1) backup.deleteSheet(blank);
  return { ok: true, url: backup.getUrl(), day: day };
}

function aktifkanBackupHarian() {
  csHanyaPemilik_();
  ScriptApp.getProjectTriggers().forEach(function (trigger) {
    if (trigger.getHandlerFunction() === 'backupSekarang') ScriptApp.deleteTrigger(trigger);
  });
  ScriptApp.newTrigger('backupSekarang').timeBased().everyDays(1).atHour(1).create();
  return backupSekarang();
}
/* ===== /CodeStudio backup ===== */
