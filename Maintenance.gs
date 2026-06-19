// ============================================================
// Maintenance.gs
// Mengelola daftar asisten lab yang bertugas maintenance
// dalam satu semester — tanpa nomor komputer
// ============================================================

/**
 * Ambil semua data maintenance.
 * Filter opsional: { status, aslab_id }
 */
function getMaintenance(token, filter) {
  try {
    var session = getSessionByToken(token)
    if (!session.success) return session
    if (session.data.user.role !== 'admin') return { success: false, error: 'Akses ditolak.' }

    var sheet = getSheet(SHEET.MAINTENANCE)
    var data  = sheet.getDataRange().getValues()
    if (data.length <= 1) return { success: true, data: [] }

    filter = filter || {}
    var rows = []

    for (var i = 1; i < data.length; i++) {
      var r = data[i]
      var obj = {
        mnt_id     : r[0],
        aslab_id   : r[1],
        nama_aslab : r[2],
        tanggal    : r[3] instanceof Date
          ? Utilities.formatDate(r[3], 'Asia/Jakarta', 'yyyy-MM-dd')
          : String(r[3] || ''),
        keterangan : r[4],
        status     : r[5],
        created_by : r[6],
        created_at : r[7] instanceof Date
          ? Utilities.formatDate(r[7], 'Asia/Jakarta', 'yyyy-MM-dd HH:mm')
          : String(r[7] || ''),
        progress   : r[8] || '0,0,0,0,0,0,0,0,0,0,0,0,0,0',
      }

      if (!obj.mnt_id) continue
      if (filter.status   && obj.status   !== filter.status)   continue
      if (filter.aslab_id && obj.aslab_id !== filter.aslab_id) continue

      rows.push(obj)
    }

    // Urutkan: berlangsung (aktif) dulu, lalu selesai;
    // dalam tiap grup terbaru di atas
    rows.sort(function(a, b) {
      if (a.status === b.status) return b.tanggal.localeCompare(a.tanggal)
      return a.status === 'aktif' ? -1 : 1
    })

    return { success: true, data: rows }
  } catch (e) {
    Logger.log('getMaintenance error: ' + e.message)
    return { success: false, error: e.message }
  }
}

/**
 * Tambah asisten maintenance baru.
 * data: { aslab_id, nama_aslab, tanggal, keterangan, status }
 */
function addMaintenance(token, data) {
  try {
    var session = getSessionByToken(token)
    if (!session.success) return session
    if (session.data.user.role !== 'admin') return { success: false, error: 'Akses ditolak.' }

    if (!data.aslab_id) return { success: false, error: 'Pilih asisten lab.' }
    if (!data.tanggal)  return { success: false, error: 'Tanggal wajib diisi.' }

    var mntId = generateId('MNT')
    var now   = new Date()
    var sheet = getSheet(SHEET.MAINTENANCE)

    sheet.appendRow([
      mntId,
      data.aslab_id,
      data.nama_aslab  || '',
      data.tanggal,
      data.keterangan  || '',
      data.status      || 'aktif',
      session.data.user.user_id,
      now,
      '0,0,0,0,0,0,0,0,0,0,0,0,0,0'
    ])

    return { success: true, data: { mnt_id: mntId } }
  } catch (e) {
    Logger.log('addMaintenance error: ' + e.message)
    return { success: false, error: e.message }
  }
}

/**
 * Update status maintenance (aktif → selesai).
 */
function updateMaintenanceStatus(token, mntId, status) {
  try {
    var session = getSessionByToken(token)
    if (!session.success) return session
    if (session.data.user.role !== 'admin') return { success: false, error: 'Akses ditolak.' }

    var sheet = getSheet(SHEET.MAINTENANCE)
    var data  = sheet.getDataRange().getValues()

    for (var i = 1; i < data.length; i++) {
      if (data[i][0] === mntId) {
        sheet.getRange(i + 1, 6).setValue(status)  // kolom F = status
        return { success: true }
      }
    }

    return { success: false, error: 'Data maintenance tidak ditemukan.' }
  } catch (e) {
    Logger.log('updateMaintenanceStatus error: ' + e.message)
    return { success: false, error: e.message }
  }
}

/**
 * Hapus catatan maintenance.
 */
function deleteMaintenance(token, mntId) {
  try {
    var session = getSessionByToken(token)
    if (!session.success) return session
    if (session.data.user.role !== 'admin') return { success: false, error: 'Akses ditolak.' }

    var sheet = getSheet(SHEET.MAINTENANCE)
    var data  = sheet.getDataRange().getValues()

    for (var i = 1; i < data.length; i++) {
      if (data[i][0] === mntId) {
        sheet.deleteRow(i + 1)
        return { success: true }
      }
    }

    return { success: false, error: 'Data maintenance tidak ditemukan.' }
  } catch (e) {
    Logger.log('deleteMaintenance error: ' + e.message)
    return { success: false, error: e.message }
  }
}

/**
 * Update progress maintenance (14 checkbox).
 */
function updateMaintenanceProgress(token, mntId, progress) {
  try {
    var session = getSessionByToken(token)
    if (!session.success) return session
    if (session.data.user.role !== 'admin') return { success: false, error: 'Akses ditolak.' }

    var sheet = getSheet(SHEET.MAINTENANCE)
    var data  = sheet.getDataRange().getValues()

    for (var i = 1; i < data.length; i++) {
      if (data[i][0] === mntId) {
        sheet.getRange(i + 1, 9).setValue(progress)  // kolom I = progress
        return { success: true }
      }
    }

    return { success: false, error: 'Data maintenance tidak ditemukan.' }
  } catch (e) {
    Logger.log('updateMaintenanceProgress error: ' + e.message)
    return { success: false, error: e.message }
  }
}

