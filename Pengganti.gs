// ============================================================
// Penggantian.gs — Penggantian Asisten Lab antar kelas
// ============================================================
//
// Alur:
//  1. Asisten pengganti mengajukan penggantian
//  2. Status: MENUNGGU_PERSETUJUAN (Admin/Kepala Lab)
//  3. Admin approve → status: DISETUJUI  |  reject → DITOLAK
//  4. Saat submit presensi, sistem cek apakah ada penggantian DISETUJUI
//     → hanya pengganti yang bisa presensi, asisten asli diblok
//     → presensi tercatat atas nama pengganti + keterangan 'Menggantikan: [nama asli]'
//
// Sheet: Penggantian
// Kolom: penggantian_id | pengaju_id | tipe_pengaju | aslab_diganti_id |
//        aslab_pengganti_id | penugasan_id | jam_id | tanggal_kelas |
//        alasan | status | catatan_admin | waktu_pengajuan | waktu_update
// ============================================================

var STATUS_PENGGANTIAN = {
  MENUNGGU_PERSETUJUAN : 'menunggu_persetujuan',
  DISETUJUI            : 'disetujui',
  DITOLAK              : 'ditolak',
  DIBATALKAN           : 'dibatalkan',
}

// ─── HELPER ────────────────────────────────────────────────

function getSheetPenggantian() {
  return getSheet(SHEET.PENGGANTIAN)
}

function getAllAslabAktif() {
  var data   = getSheet(SHEET.USERS).getDataRange().getValues()
  var result = []
  for (var i = 1; i < data.length; i++) {
    if (data[i][3] === ROLE.ASLAB && data[i][6] === true) {
      result.push({
        user_id : data[i][0],
        nama    : data[i][1],
        email   : data[i][2],
      })
    }
  }
  return result
}

function getPenggantianById(penggantianId) {
  var data = getSheetPenggantian().getDataRange().getValues()
  for (var i = 1; i < data.length; i++) {
    if (data[i][0] === penggantianId) return _rowToPenggantian(data[i])
  }
  return null
}

function _rowToPenggantian(row) {
  return {
    penggantian_id     : row[0],
    pengaju_id         : row[1],
    tipe_pengaju       : row[2],  // 'digantikan' | 'pengganti'
    aslab_diganti_id   : row[3],
    aslab_pengganti_id : row[4],
    penugasan_id       : row[5],
    jam_id             : row[6],
    tanggal_kelas      : row[7] ? formatDate(new Date(row[7])) : '',
    alasan             : row[8],
    status             : row[9],
    catatan_admin      : row[10],
    waktu_pengajuan    : row[11] ? formatDate(new Date(row[11])) : '',
    waktu_update       : row[12] ? formatDate(new Date(row[12])) : '',
  }
}

// Cek apakah ada penggantian DISETUJUI untuk penugasan+jam+tanggal tertentu
// Return: { ada: bool, penggantian_id, aslab_pengganti_id, aslab_diganti_id }
function cekPenggantianAktif(penugasanId, jamId, tanggal) {
  var data = getSheetPenggantian().getDataRange().getValues()
  for (var i = 1; i < data.length; i++) {
    var row = data[i]
    if (!row[0]) continue
    if (row[5] !== penugasanId) continue
    if (row[6] !== jamId) continue
    if (row[9] !== STATUS_PENGGANTIAN.DISETUJUI) continue
    var tglKelas = row[7] ? formatDate(new Date(row[7])) : ''
    if (tglKelas !== tanggal) continue
    return {
      ada                : true,
      penggantian_id     : row[0],
      aslab_pengganti_id : row[4],
      aslab_diganti_id   : row[3],
    }
  }
  return { ada: false }
}

// ─── ASLAB: GET DATA UNTUK FORM PENGAJUAN ──────────────────

// Ambil daftar semua aslab lain + penugasan mereka (untuk dipilih sebagai partner)
function getDataUntukPengajuanPenggantian(token) {
  try {
    var user = requireRole(token, [ROLE.ASLAB])

    // Penugasan milik user (kelas yang bisa ia tinggalkan / ia gantikan)
    var penugasanku = getPenugasanByAslab(user.user_id)

    // Semua penugasan semester aktif (untuk dipilih kelas yang ingin digantikan)
    var semesterAktif = getKonfigurasi()['SEMESTER_AKTIF']
    var dataPngs   = getSheet(SHEET.PENUGASAN).getDataRange().getValues()
    var mkData     = getAllMataKuliah()
    var masterJam  = getMasterJam()
    var semuaPenugasan = []

    for (var i = 1; i < dataPngs.length; i++) {
      var p_id        = dataPngs[i][0]
      var aslab_id    = dataPngs[i][4]
      var semester_id = dataPngs[i][5]
      if (!p_id || aslab_id === user.user_id) continue
      if (semester_id !== semesterAktif) continue
      var aslabInfo = getUserById(aslab_id)
      var mk = null
      for (var j = 0; j < mkData.length; j++) {
        if (mkData[j].mk_id === dataPngs[i][2]) { mk = mkData[j]; break }
      }
      semuaPenugasan.push({
        penugasan_id : p_id,
        aslab_id     : aslab_id,
        nama_aslab   : aslabInfo ? aslabInfo.nama : aslab_id,
        mk_id        : dataPngs[i][2],
        nama_mk      : mk ? mk.nama_mk : dataPngs[i][2],
        kelas        : dataPngs[i][3],
      })
    }

    // Slot jam
    var jamList = []
    for (var k in masterJam) {
      if (masterJam.hasOwnProperty(k)) jamList.push(masterJam[k])
    }

    return {
      success: true,
      data: {
        penugasanku    : penugasanku,
        semuaPenugasan : semuaPenugasan,
        masterJam      : jamList,
      }
    }
  } catch(e) { return { success: false, error: e.message } }
}

// ─── ASLAB: AJUKAN PENGGANTIAN ──────────────────────────────

function ajukanPenggantian(token, payload) {
  try {
    var user = requireRole(token, [ROLE.ASLAB])

    var tipe_pengaju       = 'pengganti'  // hanya pengganti yang bisa mengajukan
    var aslab_diganti_id   = payload.aslab_diganti_id
    var aslab_pengganti_id = payload.aslab_pengganti_id
    var penugasan_id       = payload.penugasan_id        // penugasan kelas yang digantikan
    var jam_id             = payload.jam_id
    var tanggal_kelas      = payload.tanggal_kelas       // format yyyy-MM-dd
    var alasan             = payload.alasan || ''

    if (!tipe_pengaju || !penugasan_id || !jam_id || !tanggal_kelas) {
      throw new Error('Data pengajuan tidak lengkap.')
    }
    if (!aslab_diganti_id || !aslab_pengganti_id) {
      throw new Error('Data asisten tidak lengkap.')
    }

    // Validasi: pengaju harus asisten pengganti
    if (user.user_id !== aslab_pengganti_id) {
      throw new Error('Hanya asisten pengganti yang dapat mengajukan penggantian.')
    }

    // Validasi: tanggal_kelas harus di masa mendatang (belum mulai)
    var config      = getKonfigurasi()
    var masterJam   = getMasterJam()
    var slot        = masterJam[jam_id]
    if (!slot) throw new Error('Slot jam tidak valid.')

    var now         = new Date()
    var tglDate     = new Date(tanggal_kelas)
    var jamMulai    = parseTime(slot.jam_mulai, tglDate)
    if (now >= jamMulai) {
      throw new Error('Penggantian hanya bisa diajukan sebelum kelas dimulai.')
    }

    // Validasi: penugasan_id harus milik aslab_diganti_id
    var penugasanInfo = getPenugasanById(penugasan_id)
    if (!penugasanInfo) throw new Error('Penugasan tidak ditemukan.')
    if (penugasanInfo.aslab_id !== aslab_diganti_id) {
      throw new Error('Penugasan bukan milik asisten yang akan digantikan.')
    }

    // Cegah duplikat aktif
    var dataExist = getSheetPenggantian().getDataRange().getValues()
    for (var i = 1; i < dataExist.length; i++) {
      var row = dataExist[i]
      if (!row[0]) continue
      if (row[5] !== penugasan_id || row[6] !== jam_id) continue
      var tglExist = row[7] ? formatDate(new Date(row[7])) : ''
      if (tglExist !== tanggal_kelas) continue
      var st = row[9]
      if (st === STATUS_PENGGANTIAN.DISETUJUI ||
          st === STATUS_PENGGANTIAN.MENUNGGU_PERSETUJUAN) {
        throw new Error('Sudah ada pengajuan penggantian aktif untuk kelas ini.')
      }
    }

    var penggantian_id = generateId('PGT')
    getSheetPenggantian().appendRow([
      penggantian_id,
      user.user_id,
      tipe_pengaju,
      aslab_diganti_id,
      aslab_pengganti_id,
      penugasan_id,
      jam_id,
      tanggal_kelas,
      alasan,
      STATUS_PENGGANTIAN.MENUNGGU_PERSETUJUAN,
      '',          // catatan_admin
      new Date(),  // waktu_pengajuan
      new Date(),  // waktu_update
    ])

    // Notifikasi ke pihak lain (aslab partner)
    var partnerId = (user.user_id === aslab_diganti_id) ? aslab_pengganti_id : aslab_diganti_id
    _notifPenggantian(penggantian_id, partnerId, 'konfirmasi', penugasanInfo, slot, tanggal_kelas)

    return { success: true, data: { penggantian_id: penggantian_id } }
  } catch(e) { return { success: false, error: e.message } }
}

// ─── ASLAB: BATALKAN PENGAJUAN SENDIRI ─────────────────────

function batalkanPenggantian(token, penggantianId) {
  try {
    var user = requireRole(token, [ROLE.ASLAB])
    var pg   = getPenggantianById(penggantianId)
    if (!pg) throw new Error('Pengajuan tidak ditemukan.')
    if (user.user_id !== pg.aslab_diganti_id && user.user_id !== pg.aslab_pengganti_id) {
      throw new Error('Anda tidak terlibat dalam penggantian ini.')
    }
    var bolehBatal = [
      STATUS_PENGGANTIAN.MENUNGGU_PERSETUJUAN
    ]
    if (bolehBatal.indexOf(pg.status) === -1) {
      throw new Error('Pengajuan sudah tidak bisa dibatalkan.')
    }
    _updateStatusPenggantian(penggantianId, STATUS_PENGGANTIAN.DIBATALKAN, '')
    return { success: true }
  } catch(e) { return { success: false, error: e.message } }
}

// ─── ASLAB: RIWAYAT PENGGANTIAN MILIK SENDIRI ──────────────

function getRiwayatPenggantianAslab(token) {
  try {
    var user   = requireRole(token, [ROLE.ASLAB])
    var data   = getSheetPenggantian().getDataRange().getValues()
    var result = []
    var penugasanMk = buildPenugasanMkMap()
    var masterJam   = getMasterJam()

    for (var i = 1; i < data.length; i++) {
      var row = data[i]
      if (!row[0]) continue
      if (row[3] !== user.user_id && row[4] !== user.user_id) continue

      var pg       = _rowToPenggantian(row)
      var pInfo    = penugasanMk[pg.penugasan_id] || {}
      var jam      = masterJam[pg.jam_id] || {}
      var diganti  = getUserById(pg.aslab_diganti_id)
      var pengganti= getUserById(pg.aslab_pengganti_id)

      result.push({
        penggantian_id     : pg.penggantian_id,
        tanggal_kelas      : pg.tanggal_kelas,
        nama_mk            : pInfo.nama_mk || '',
        kelas              : pInfo.kelas || '',
        jam_label          : jam.label || pg.jam_id,
        nama_diganti       : diganti ? diganti.nama : pg.aslab_diganti_id,
        nama_pengganti     : pengganti ? pengganti.nama : pg.aslab_pengganti_id,
        alasan             : pg.alasan,
        status             : pg.status,
        catatan_admin      : pg.catatan_admin,
        waktu_pengajuan    : pg.waktu_pengajuan,
        is_pengaju         : pg.pengaju_id === user.user_id,
      })
    }

    result.sort(function(a, b) { return new Date(b.waktu_pengajuan) - new Date(a.waktu_pengajuan) })
    return { success: true, data: result }
  } catch(e) { return { success: false, error: e.message } }
}

// ─── ADMIN: LIHAT SEMUA PENGAJUAN ──────────────────────────

function getPenggantianUntukAdmin(token, filter) {
  try {
    requireRole(token, [ROLE.ADMIN])
    var data        = getSheetPenggantian().getDataRange().getValues()
    var penugasanMk = buildPenugasanMkMap()
    var masterJam   = getMasterJam()
    var result      = []

    for (var i = 1; i < data.length; i++) {
      var row = data[i]
      if (!row[0]) continue

      var pg = _rowToPenggantian(row)
      if (filter && filter.status && pg.status !== filter.status) continue

      var pInfo     = penugasanMk[pg.penugasan_id] || {}
      var jam       = masterJam[pg.jam_id] || {}
      var diganti   = getUserById(pg.aslab_diganti_id)
      var pengganti = getUserById(pg.aslab_pengganti_id)

      result.push({
        penggantian_id  : pg.penggantian_id,
        tanggal_kelas   : pg.tanggal_kelas,
        nama_mk         : pInfo.nama_mk || '',
        kelas           : pInfo.kelas || '',
        jam_label       : jam.label || pg.jam_id,
        nama_diganti    : diganti ? diganti.nama : pg.aslab_diganti_id,
        nama_pengganti  : pengganti ? pengganti.nama : pg.aslab_pengganti_id,
        alasan          : pg.alasan,
        status          : pg.status,
        catatan_admin   : pg.catatan_admin,
        waktu_pengajuan : pg.waktu_pengajuan,
      })
    }

    result.sort(function(a, b) { return new Date(b.waktu_pengajuan) - new Date(a.waktu_pengajuan) })
    return { success: true, data: result }
  } catch(e) { return { success: false, error: e.message } }
}

// ─── ADMIN: SETUJUI / TOLAK ─────────────────────────────────

function setujuiPenggantian(token, penggantianId, catatan) {
  try {
    requireRole(token, [ROLE.ADMIN])
    var pg = getPenggantianById(penggantianId)
    if (!pg) throw new Error('Pengajuan tidak ditemukan.')
    if (pg.status !== STATUS_PENGGANTIAN.MENUNGGU_PERSETUJUAN) {
      throw new Error('Pengajuan belum dikonfirmasi kedua pihak atau sudah diproses.')
    }

    // Validasi waktu masih sebelum kelas
    var masterJam = getMasterJam()
    var slot      = masterJam[pg.jam_id]
    if (slot) {
      var tglDate  = new Date(pg.tanggal_kelas)
      var jamMulai = parseTime(slot.jam_mulai, tglDate)
      if (new Date() >= jamMulai) {
        throw new Error('Kelas sudah dimulai, tidak bisa menyetujui penggantian.')
      }
    }

    _updateStatusPenggantian(penggantianId, STATUS_PENGGANTIAN.DISETUJUI, catatan || '')

    // Notif ke kedua asisten
    var diganti   = getUserById(pg.aslab_diganti_id)
    var pengganti = getUserById(pg.aslab_pengganti_id)
    _notifPenggantianHasil(pg, 'disetujui', catatan, diganti, pengganti)

    return { success: true }
  } catch(e) { return { success: false, error: e.message } }
}

function tolakPenggantian(token, penggantianId, catatan) {
  try {
    requireRole(token, [ROLE.ADMIN])
    if (!catatan || !catatan.trim()) throw new Error('Catatan wajib diisi saat menolak.')
    var pg = getPenggantianById(penggantianId)
    if (!pg) throw new Error('Pengajuan tidak ditemukan.')
    if (pg.status !== STATUS_PENGGANTIAN.MENUNGGU_PERSETUJUAN) {
      throw new Error('Status pengajuan tidak sesuai.')
    }
    _updateStatusPenggantian(penggantianId, STATUS_PENGGANTIAN.DITOLAK, catatan)

    var diganti   = getUserById(pg.aslab_diganti_id)
    var pengganti = getUserById(pg.aslab_pengganti_id)
    _notifPenggantianHasil(pg, 'ditolak', catatan, diganti, pengganti)

    return { success: true }
  } catch(e) { return { success: false, error: e.message } }
}

// ─── INTERNAL: UPDATE STATUS ────────────────────────────────

function _updateStatusPenggantian(penggantianId, statusBaru, catatan) {
  var sheet = getSheetPenggantian()
  var data  = sheet.getDataRange().getValues()
  for (var i = 1; i < data.length; i++) {
    if (data[i][0] !== penggantianId) continue
    sheet.getRange(i + 1, 10).setValue(statusBaru)
    sheet.getRange(i + 1, 11).setValue(catatan || '')
    sheet.getRange(i + 1, 13).setValue(new Date())
    return
  }
}

// ─── INTERNAL: NOTIFIKASI ───────────────────────────────────

function _notifPenggantian(penggantianId, targetUserId, tipe, penugasanInfo, slot, tanggalKelas) {
  try {
    var target = getUserById(targetUserId)
    if (!target || !target.email) return
    var subj = '[FKI Lab] Permintaan Konfirmasi Penggantian Asisten'
    var body = 'Halo ' + target.nama + ',\n\n' +
      'Ada pengajuan penggantian asisten yang memerlukan konfirmasi Anda.\n\n' +
      'Detail:\n' +
      '• Mata Kuliah : ' + (penugasanInfo.nama_mk || penugasanInfo.mk_id) + '\n' +
      '• Kelas       : ' + penugasanInfo.kelas + '\n' +
      '• Tanggal     : ' + tanggalKelas + '\n' +
      '• Jam         : ' + (slot ? slot.label : '') + '\n\n' +
      'Silakan buka aplikasi FKI Lab dan masuk ke menu Penggantian untuk mengkonfirmasi.\n\n' +
      'ID Pengajuan: ' + penggantianId + '\n\n' +
      'Salam,\nSistem FKI Lab UMS'
    GmailApp.sendEmail(target.email, subj, body)
  } catch(e) { Logger.log('Notif penggantian gagal: ' + e.message) }
}

function _notifAdminPenggantian(penggantianId, pg) {
  try {
    // Kirim notif ke semua admin aktif
    var data = getSheet(SHEET.USERS).getDataRange().getValues()
    var penugasanMk = buildPenugasanMkMap()
    var pInfo = penugasanMk[pg.penugasan_id] || {}
    for (var i = 1; i < data.length; i++) {
      if (data[i][3] !== ROLE.ADMIN || !data[i][6]) continue
      var email = data[i][2]
      var nama  = data[i][1]
      if (!email) continue
      var subj = '[FKI Lab] Penggantian Asisten Menunggu Persetujuan'
      var body = 'Halo ' + nama + ',\n\n' +
        'Pengajuan penggantian asisten telah dikonfirmasi kedua pihak dan menunggu persetujuan Anda.\n\n' +
        'Detail:\n' +
        '• Kelas       : ' + (pInfo.nama_mk || '') + ' - ' + (pInfo.kelas || '') + '\n' +
        '• Tanggal     : ' + pg.tanggal_kelas + '\n' +
        '• ID Pengajuan: ' + penggantianId + '\n\n' +
        'Silakan buka menu Penggantian di panel Admin.\n\nSalam,\nSistem FKI Lab UMS'
      GmailApp.sendEmail(email, subj, body)
    }
  } catch(e) { Logger.log('Notif admin penggantian gagal: ' + e.message) }
}

function _notifPenggantianHasil(pg, hasil, catatan, diganti, pengganti) {
  try {
    var penugasanMk = buildPenugasanMkMap()
    var pInfo = penugasanMk[pg.penugasan_id] || {}
    var labelHasil = hasil === 'disetujui' ? 'DISETUJUI ✓' : 'DITOLAK ✗'
    var targets = []
    if (diganti && diganti.email) targets.push({ nama: diganti.nama, email: diganti.email })
    if (pengganti && pengganti.email) targets.push({ nama: pengganti.nama, email: pengganti.email })
    targets.forEach(function(t) {
      var subj = '[FKI Lab] Pengajuan Penggantian ' + labelHasil
      var body = 'Halo ' + t.nama + ',\n\n' +
        'Pengajuan penggantian asisten telah ' + hasil + ' oleh Admin.\n\n' +
        'Detail:\n' +
        '• Mata Kuliah : ' + (pInfo.nama_mk || '') + '\n' +
        '• Kelas       : ' + (pInfo.kelas || '') + '\n' +
        '• Tanggal     : ' + pg.tanggal_kelas + '\n' +
        (catatan ? '• Catatan     : ' + catatan + '\n' : '') + '\n' +
        'Salam,\nSistem FKI Lab UMS'
      GmailApp.sendEmail(t.email, subj, body)
    })
  } catch(e) { Logger.log('Notif hasil penggantian gagal: ' + e.message) }
}