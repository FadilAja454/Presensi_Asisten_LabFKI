// ============================================================
// Config.gs
// ============================================================

var SPREADSHEET_ID = '1XXeV-7PpZXYFlTkYYcD-ofjNqQDgJt87yKCJ2hFkCnM'

var SHEET = {
  USERS       : 'Users',
  MATAKULIAH  : 'MataKuliah',
  MASTER_JAM  : 'MasterJam',
  PENUGASAN   : 'Penugasan',
  SEMESTER    : 'Semester',
  PRESENSI    : 'Presensi',
  APPROVAL    : 'Approval',
  KONFIGURASI  : 'Konfigurasi',
  PENGGANTIAN  : 'Penggantian',
  MAINTENANCE  : 'Maintenance',
}

var ROLE = { ASLAB: 'aslab', DOSEN: 'dosen', ADMIN: 'admin' }

var STATUS_APPROVAL = {
  PENDING        : 'pending',
  APPROVED_DOSEN : 'approved_dosen',
  APPROVED_ADMIN : 'approved_admin',
  REJECTED       : 'rejected',
}

function getSpreadsheet() {
  return SpreadsheetApp.openById(SPREADSHEET_ID)
}

function getSheet(name) {
  var sheet = getSpreadsheet().getSheetByName(name)
  if (!sheet) throw new Error('Sheet "' + name + '" tidak ditemukan.')
  return sheet
}

function getKonfigurasi() {
  var cache  = CacheService.getScriptCache()
  var cached = cache.get('konfigurasi')
  if (cached) return JSON.parse(cached)
  var data   = getSheet(SHEET.KONFIGURASI).getDataRange().getValues()
  var config = {}
  for (var i = 1; i < data.length; i++) {
    if (data[i][0]) config[data[i][0]] = data[i][1]
  }
  cache.put('konfigurasi', JSON.stringify(config), 600)
  return config
}

function getMasterJam() {
  var cache  = CacheService.getScriptCache()
  var cached = cache.get('masterJam')
  if (cached) return JSON.parse(cached)
  var data  = getSheet(SHEET.MASTER_JAM).getDataRange().getValues()
  var slots = {}
  for (var i = 1; i < data.length; i++) {
    var jam_id       = data[i][0]
    var label        = data[i][1]
    var rawMulai     = data[i][2]
    var rawSelesai   = data[i][3]
    var durasi_menit = data[i][4]
    // Fix: Google Sheets kadang simpan waktu sebagai Date object
    var jam_mulai   = rawMulai instanceof Date
      ? Utilities.formatDate(rawMulai, 'Asia/Jakarta', 'HH:mm')
      : String(rawMulai || '')
    var jam_selesai = rawSelesai instanceof Date
      ? Utilities.formatDate(rawSelesai, 'Asia/Jakarta', 'HH:mm')
      : String(rawSelesai || '')
    if (jam_id) {
      slots[jam_id] = {
        jam_id       : jam_id,
        label        : label,
        jam_mulai    : jam_mulai,
        jam_selesai  : jam_selesai,
        durasi_menit : durasi_menit,
      }
    }
  }
  cache.put('masterJam', JSON.stringify(slots), 3600)
  return slots
}

function generateId(prefix) {
  return prefix + new Date().getTime() + Math.floor(Math.random() * 100)
}

function formatDate(date) {
  return Utilities.formatDate(date || new Date(), 'Asia/Jakarta', 'yyyy-MM-dd')
}

function formatTime(date) {
  return Utilities.formatDate(date || new Date(), 'Asia/Jakarta', 'HH:mm')
}

function parseTime(timeStr, baseDate) {
  var base = baseDate || new Date()
  var result = new Date(base)
  // Fix: handle Date object dari Google Sheets
  if (timeStr instanceof Date) {
    result.setHours(timeStr.getHours(), timeStr.getMinutes(), 0, 0)
    return result
  }
  var parts = String(timeStr).split(':')
  var h = parseInt(parts[0])
  var m = parseInt(parts[1])
  result.setHours(h, m, 0, 0)
  return result
}

function invalidateCache() {
  var cache = CacheService.getScriptCache()
  cache.remove('konfigurasi')
  cache.remove('masterJam')
}

// ============================================================
// SETUP FUNCTIONS
// Jalankan sekali dari Apps Script Editor:
//   setupMaintenanceSheet()  → buat hanya sheet Maintenance
//   setupAllSheets()         → cek & buat SEMUA sheet yang belum ada
// ============================================================

/**
 * Buat sheet "Maintenance" beserta header dan formatting.
 * Aman dipanggil berkali-kali — tidak akan duplikat jika sudah ada.
 */
function setupMaintenanceSheet() {
  var ss    = getSpreadsheet()
  var name  = SHEET.MAINTENANCE   // 'Maintenance'
  var sheet = ss.getSheetByName(name)

  if (sheet) {
    Logger.log('Sheet "' + name + '" sudah ada — tidak ada yang dibuat.')
    return
  }

  // Buat sheet baru di akhir
  sheet = ss.insertSheet(name)

  // Tulis header
  var headers = [
    'mnt_id',
    'aslab_id',
    'nama_aslab',
    'tanggal',
    'keterangan',
    'status',
    'created_by',
    'created_at',
    'progress'
  ]
  var headerRange = sheet.getRange(1, 1, 1, headers.length)
  headerRange.setValues([headers])

  // Styling header: background biru tua, teks putih, bold
  headerRange
    .setBackground('#1E2D7D')
    .setFontColor('#FFFFFF')
    .setFontWeight('bold')
    .setFontSize(11)
    .setHorizontalAlignment('center')

  // Lebar kolom
  sheet.setColumnWidth(1, 160)   // mnt_id
  sheet.setColumnWidth(2, 140)   // aslab_id
  sheet.setColumnWidth(3, 180)   // nama_aslab
  sheet.setColumnWidth(4, 110)   // tanggal
  sheet.setColumnWidth(5, 280)   // keterangan
  sheet.setColumnWidth(6, 100)   // status
  sheet.setColumnWidth(7, 140)   // created_by
  sheet.setColumnWidth(8, 150)   // created_at
  sheet.setColumnWidth(9, 200)   // progress

  // Freeze baris header
  sheet.setFrozenRows(1)

  Logger.log('✅ Sheet "' + name + '" berhasil dibuat dengan ' + headers.length + ' kolom.')
  SpreadsheetApp.flush()
}

/**
 * Cek dan buat semua sheet yang diperlukan sistem jika belum ada.
 * Untuk sheet yang sudah ada, hanya log info — tidak diubah.
 */
function setupAllSheets() {
  var ss = getSpreadsheet()

  // Definisi: { name, headers, widths }
  var sheetDefs = [
    // Sheet Maintenance (baru)
    {
      name    : SHEET.MAINTENANCE,
      headers : ['mnt_id','aslab_id','nama_aslab','tanggal','keterangan','status','created_by','created_at','progress'],
      widths  : [160, 140, 180, 110, 280, 100, 140, 150, 200],
    },
  ]

  var created = 0
  var skipped = 0

  sheetDefs.forEach(function(def) {
    var existing = ss.getSheetByName(def.name)
    if (existing) {
      Logger.log('⏭ Sheet "' + def.name + '" sudah ada — dilewati.')
      skipped++
      return
    }

    var s = ss.insertSheet(def.name)
    var hRange = s.getRange(1, 1, 1, def.headers.length)
    hRange.setValues([def.headers])
    hRange
      .setBackground('#1E2D7D')
      .setFontColor('#FFFFFF')
      .setFontWeight('bold')
      .setFontSize(11)
      .setHorizontalAlignment('center')

    def.widths.forEach(function(w, i) {
      s.setColumnWidth(i + 1, w)
    })
    s.setFrozenRows(1)

    Logger.log('✅ Sheet "' + def.name + '" berhasil dibuat.')
    created++
  })

  SpreadsheetApp.flush()
  Logger.log('--- Selesai: ' + created + ' dibuat, ' + skipped + ' dilewati ---')
}