// ============================================================
// Approval.gs — Workflow approval dosen → admin
// ============================================================

function getPresensiUntukDosen(token, filter) {
  try {
    var user         = requireRole(token, [ROLE.DOSEN])
    // Filter berdasarkan penugasan_id (bukan aslab_id) supaya presensi
    // dari asisten PENGGANTI juga muncul di antrian approval dosen.
    var penugasanIds = getPenugasanIdsByDosen(user.user_id)
    if (!penugasanIds.length) return { success: true, data: [] }

    var data        = getSheet(SHEET.PRESENSI).getDataRange().getValues()
    var masterJam   = getMasterJam()
    var penugasanMk = buildPenugasanMkMap()
    var result      = []

    for (var i = 1; i < data.length; i++) {
      var presensi_id     = data[i][0]
      var aslab_id        = data[i][1]
      var penugasan_id    = data[i][2]
      var tanggal         = data[i][3]
      var jam_id          = data[i][4]
      var kelas           = data[i][5]
      var materi          = data[i][6]
      var keterangan      = data[i][7]
      var jam_checkin     = data[i][8]
      var jam_checkout    = data[i][9]
      var url_foto        = data[i][10]
      var status_approval = data[i][11]

      if (!presensi_id) continue
      // ← Ubah dari aslab_id ke penugasan_id agar pengganti juga muncul
      if (penugasanIds.indexOf(penugasan_id) === -1) continue
      if (filter && filter.status && status_approval !== filter.status) continue

      var pInfo = penugasanMk[penugasan_id] || {}
      if (filter && filter.mk_id && pInfo.mk_id !== filter.mk_id) continue
      if (filter && filter.kelas && kelas !== filter.kelas) continue

      var aslabUser = getUserById(aslab_id)
      var jam       = masterJam[jam_id] || {}

      var tanggalStr  = tanggal     ? formatDate(new Date(tanggal))           : ''
      var checkinStr  = jam_checkin  ? formatTime(new Date(jam_checkin))      : ''
      var checkoutStr = jam_checkout ? formatTime(new Date(jam_checkout))     : ''

      result.push({
        presensi_id     : presensi_id,
        aslab_id        : aslab_id,
        nama_aslab      : aslabUser ? aslabUser.nama : aslab_id,
        nama_mk         : pInfo.nama_mk || '',
        mk_id           : pInfo.mk_id || '',
        kelas           : kelas,
        tanggal         : tanggalStr,
        jam_id          : jam_id,
        jam_label       : jam.label || jam_id,
        materi          : materi,
        keterangan      : keterangan,
        jam_checkin     : checkinStr,
        jam_checkout    : checkoutStr,
        url_foto        : url_foto,
        status_approval : status_approval,
      })
    }

    result.sort(function(a, b) { return new Date(b.tanggal) - new Date(a.tanggal) })
    return { success: true, data: result }
  } catch(e) { return { success: false, error: e.message } }
}


function approveOlehDosen(token, presensiId, catatan) {
  try {
    var user = requireRole(token, [ROLE.DOSEN])
    return prosesApproval({
      presensi_id   : presensiId,
      approver_id   : user.user_id,
      role_approver : ROLE.DOSEN,
      aksi          : 'approved',
      catatan       : catatan || '',
      status_baru   : STATUS_APPROVAL.APPROVED_DOSEN,
      status_syarat : STATUS_APPROVAL.PENDING,
    })
  } catch(e) { return { success: false, error: e.message } }
}

function rejectOlehDosen(token, presensiId, catatan) {
  try {
    var user = requireRole(token, [ROLE.DOSEN])
    if (!catatan || !catatan.trim()) throw new Error('Catatan wajib diisi saat menolak.')
    return prosesApproval({
      presensi_id   : presensiId,
      approver_id   : user.user_id,
      role_approver : ROLE.DOSEN,
      aksi          : 'rejected',
      catatan       : catatan,
      status_baru   : STATUS_APPROVAL.REJECTED,
      status_syarat : STATUS_APPROVAL.PENDING,
    })
  } catch(e) { return { success: false, error: e.message } }
}

function getPresensiUntukAdmin(token, filter) {
  try {
    requireRole(token, [ROLE.ADMIN])
    var data         = getSheet(SHEET.PRESENSI).getDataRange().getValues()
    var masterJam    = getMasterJam()
    var penugasanMk  = buildPenugasanMkMap()
    var result       = []
    var targetStatus = (filter && filter.status) || STATUS_APPROVAL.APPROVED_DOSEN

    for (var i = 1; i < data.length; i++) {
      var presensi_id     = data[i][0]
      var aslab_id        = data[i][1]
      var penugasan_id    = data[i][2]
      var tanggal         = data[i][3]
      var jam_id          = data[i][4]
      var kelas           = data[i][5]
      var materi          = data[i][6]
      var keterangan      = data[i][7]
      var jam_checkin     = data[i][8]
      var jam_checkout    = data[i][9]
      var url_foto        = data[i][10]
      var status_approval = data[i][11]

      if (!presensi_id || status_approval !== targetStatus) continue

      var pInfo    = penugasanMk[penugasan_id] || {}
      var aslab    = getUserById(aslab_id)
      var jam      = masterJam[jam_id] || {}
      var dosenLog = getApprovalLog(presensi_id, ROLE.DOSEN)

      var tanggalStr  = tanggal     ? formatDate(new Date(tanggal))         : ''
      var checkinStr  = jam_checkin  ? formatTime(new Date(jam_checkin))    : ''
      var checkoutStr = jam_checkout ? formatTime(new Date(jam_checkout))   : ''

      result.push({
        presensi_id     : presensi_id,
        aslab_id        : aslab_id,
        nama_aslab      : aslab ? aslab.nama : aslab_id,
        nama_mk         : pInfo.nama_mk || '',
        kelas           : kelas,
        tanggal         : tanggalStr,
        jam_label       : jam.label || jam_id,
        materi          : materi,
        keterangan      : keterangan,
        jam_checkin     : checkinStr,
        jam_checkout    : checkoutStr,
        url_foto        : url_foto,
        status_approval : status_approval,
        disetujui_dosen : dosenLog ? dosenLog.approver_nama : '—',
      })
    }

    result.sort(function(a, b) { return new Date(b.tanggal) - new Date(a.tanggal) })
    return { success: true, data: result }
  } catch(e) { return { success: false, error: e.message } }
}

function approveOlehAdmin(token, presensiId, catatan) {
  try {
    var user = requireRole(token, [ROLE.ADMIN])
    return prosesApproval({
      presensi_id   : presensiId,
      approver_id   : user.user_id,
      role_approver : ROLE.ADMIN,
      aksi          : 'approved',
      catatan       : catatan || '',
      status_baru   : STATUS_APPROVAL.APPROVED_ADMIN,
      status_syarat : STATUS_APPROVAL.APPROVED_DOSEN,
    })
  } catch(e) { return { success: false, error: e.message } }
}

function rejectOlehAdmin(token, presensiId, catatan) {
  try {
    var user = requireRole(token, [ROLE.ADMIN])
    return prosesApproval({
      presensi_id   : presensiId,
      approver_id   : user.user_id,
      role_approver : ROLE.ADMIN,
      aksi          : 'rejected',
      catatan       : catatan || '',
      status_baru   : STATUS_APPROVAL.REJECTED,
      status_syarat : STATUS_APPROVAL.APPROVED_DOSEN,
    })
  } catch(e) { return { success: false, error: e.message } }
}

function editPresensiOlehAdmin(token, payload) {
  try {
    requireRole(token, [ROLE.ADMIN])
    var presensi_id  = payload.presensi_id
    var jam_checkin  = payload.jam_checkin
    var jam_checkout = payload.jam_checkout
    var materi       = payload.materi
    var keterangan   = payload.keterangan
    var sheet = getSheet(SHEET.PRESENSI)
    var data  = sheet.getDataRange().getValues()
    for (var i = 1; i < data.length; i++) {
      if (data[i][0] !== presensi_id) continue
      if (jam_checkin)              sheet.getRange(i+1, 9).setValue(jam_checkin)
      if (jam_checkout)             sheet.getRange(i+1, 10).setValue(jam_checkout)
      if (materi)                   sheet.getRange(i+1, 7).setValue(materi)
      if (keterangan !== undefined) sheet.getRange(i+1, 8).setValue(keterangan)
      return { success: true }
    }
    throw new Error('Presensi tidak ditemukan.')
  } catch(e) { return { success: false, error: e.message } }
}

function prosesApproval(params) {
  try {
    var presensi_id   = params.presensi_id
    var approver_id   = params.approver_id
    var role_approver = params.role_approver
    var aksi          = params.aksi
    var catatan       = params.catatan
    var status_baru   = params.status_baru
    var status_syarat = params.status_syarat

    var presensiSheet = getSheet(SHEET.PRESENSI)
    var approvalSheet = getSheet(SHEET.APPROVAL)
    var data          = presensiSheet.getDataRange().getValues()

    for (var i = 1; i < data.length; i++) {
      if (data[i][0] !== presensi_id) continue
      var statusSaatIni = data[i][11]
      if (statusSaatIni !== status_syarat) {
        throw new Error('Status presensi tidak sesuai. Mungkin sudah diproses.')
      }
      presensiSheet.getRange(i+1, 12).setValue(status_baru)
      approvalSheet.appendRow([
        generateId('APR'), presensi_id, approver_id,
        role_approver, aksi, catatan, new Date()
      ])
      kirimNotifKeAslab(presensi_id, aksi, catatan, role_approver)
      return { success: true, data: { status_baru: status_baru } }
    }
    throw new Error('Presensi tidak ditemukan.')
  } catch(e) { return { success: false, error: e.message } }
}

function getApprovalLog(presensiId, role) {
  var data = getSheet(SHEET.APPROVAL).getDataRange().getValues()
  for (var i = 1; i < data.length; i++) {
    var p_id          = data[i][1]
    var approver_id   = data[i][2]
    var role_approver = data[i][3]
    var aksi          = data[i][4]
    var catatan       = data[i][5]
    var timestamp     = data[i][6]
    if (p_id === presensiId && role_approver === role) {
      var approver = getUserById(approver_id)
      return {
        approval_id    : data[i][0],
        approver_id    : approver_id,
        approver_nama  : approver ? approver.nama : approver_id,
        aksi           : aksi,
        catatan        : catatan,
        timestamp      : timestamp,
      }
    }
  }
  return null
}