// ============================================================
// Presensi.gs — Submit, validasi lokasi & waktu, riwayat
// ============================================================

function submitPresensi(token, payload) {
  try {
    var user = requireRole(token, [ROLE.ASLAB])

    var penugasan_id = payload.penugasan_id || null
    var jam_id       = payload.jam_id       || null
    var materi       = payload.materi       || null
    var keterangan   = payload.keterangan   || ''
    var latitude     = payload.latitude
    var longitude    = payload.longitude
    var url_foto     = payload.url_foto     || null

    if (!penugasan_id) throw new Error('Pilih mata kuliah dan kelas.')
    if (!jam_id)       throw new Error('Pilih slot jam praktikum.')
    if (!materi)       throw new Error('Materi praktikum wajib diisi.')
    if (!url_foto)     throw new Error('Foto belum diupload.')

    var lokasi = validateLokasi(latitude, longitude)
    if (!lokasi.valid) throw new Error(lokasi.reason)

    var tanggal     = formatDate(new Date())
    var jam_checkin = formatTime(new Date())

    // ── Cek penggantian: apakah user ini menggantikan orang lain? ──
    var penggantiUntuk = null  // jika user adalah pengganti untuk penugasan ini
    var aslabYangPresensi = user.user_id
    var keteranganTambahan = keterangan

    // Cek apakah user ini adalah pengganti pada kelas ini hari ini
    var pgCek = cekPenggantianAktif(penugasan_id, jam_id, tanggal)
    if (pgCek.ada) {
      if (pgCek.aslab_pengganti_id === user.user_id) {
        // User ini adalah pengganti — presensi atas nama pengganti, ada keterangan
        var aslabAsli = getUserById(pgCek.aslab_diganti_id)
        var namaAsli  = aslabAsli ? aslabAsli.nama : pgCek.aslab_diganti_id
        keteranganTambahan = '[Menggantikan: ' + namaAsli + '] ' + (keterangan || '')
        penggantiUntuk = pgCek.aslab_diganti_id
      } else if (pgCek.aslab_diganti_id === user.user_id) {
        // User ini harusnya digantikan — blok presensinya
        throw new Error('Kelas ini sudah ada asisten pengganti yang disetujui. Anda tidak perlu presensi.')
      }
    } else {
      // Tidak ada penggantian — validasi normal: harus punya penugasan di kelas ini
      var penugasanku = getPenugasanByAslab(user.user_id)
      var punyaKelas  = false
      for (var pi = 0; pi < penugasanku.length; pi++) {
        if (penugasanku[pi].penugasan_id === penugasan_id) { punyaKelas = true; break }
      }
      if (!punyaKelas) throw new Error('Anda tidak memiliki penugasan di kelas ini.')
    }

    var duplikat = cekDuplikatPresensi(aslabYangPresensi, penugasan_id, jam_id)
    if (duplikat) throw new Error('Kamu sudah mengisi presensi untuk jadwal ini hari ini.')

    var penugasanInfo = getPenugasanById(penugasan_id)
    if (!penugasanInfo) throw new Error('Data penugasan tidak ditemukan.')

    var presensi_id = generateId('PRE')

    getSheet(SHEET.PRESENSI).appendRow([
      presensi_id, aslabYangPresensi, penugasan_id, tanggal, jam_id,
      penugasanInfo.kelas, materi, keteranganTambahan,
      jam_checkin, '', url_foto,
      STATUS_APPROVAL.PENDING,
    ])

    kirimNotifKeDosenBaru(presensi_id, user, penugasanInfo)
    return { success: true, data: { presensi_id: presensi_id, jam_checkin: jam_checkin } }
  } catch(e) {
    return { success: false, error: e.message }
  }
}

function checkoutPresensi(token, presensiId) {
  try {
    const user  = requireRole(token, [ROLE.ASLAB])
    const sheet = getSheet(SHEET.PRESENSI)
    const data  = sheet.getDataRange().getValues()
    for (let i = 1; i < data.length; i++) {
      const [pid, aslab_id] = data[i]
      if (pid !== presensiId) continue
      if (aslab_id !== user.user_id) throw new Error('Bukan presensi milikmu.')
      const jam_checkout = formatTime(new Date())
      sheet.getRange(i + 1, 10).setValue(jam_checkout)
      return { success: true, data: { jam_checkout } }
    }
    throw new Error('Presensi tidak ditemukan.')
  } catch (e) { return { success: false, error: e.message } }
}

function getRiwayatPresensi(token, filter) {
  try {
    var user        = requireRole(token, [ROLE.ASLAB])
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

      if (!presensi_id || aslab_id !== user.user_id) continue

      // Filter
      if (filter) {
        var tgl = new Date(tanggal)
        if (filter.bulan && tgl.getMonth() + 1 !== Number(filter.bulan)) continue
        if (filter.tahun && tgl.getFullYear()  !== Number(filter.tahun))  continue
        if (filter.mk_id) {
          var info = penugasanMk[penugasan_id]
          if (!info || info.mk_id !== filter.mk_id) continue
        }
      }

      var pInfo = penugasanMk[penugasan_id] || {}
      var jam   = masterJam[jam_id] || {}

      // Konversi Date/Time ke string
      var tanggalStr  = tanggal     ? formatDate(new Date(tanggal))        : ''
      var checkinStr  = jam_checkin  ? formatTime(new Date(jam_checkin))   : ''
      var checkoutStr = jam_checkout ? formatTime(new Date(jam_checkout))  : ''

      result.push({
        presensi_id     : presensi_id,
        tanggal         : tanggalStr,
        nama_mk         : pInfo.nama_mk || '',
        kelas           : kelas,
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

// --- Validasi ---
function validateLokasi(lat, lng) {
  if (lat === undefined || lat === null) return { valid: false, reason: 'GPS tidak terdeteksi. Aktifkan lokasi di browser.' }
  const config   = getKonfigurasi()
  const LAB_LAT  = parseFloat(config['LAB_LAT'])
  const LAB_LNG  = parseFloat(config['LAB_LNG'])
  const RADIUS   = parseFloat(config['RADIUS_METER']) || 100
  const R        = 6371000
  const dLat     = (lat - LAB_LAT) * Math.PI / 180
  const dLng     = (lng - LAB_LNG) * Math.PI / 180
  const a        = Math.sin(dLat/2)**2 + Math.cos(LAB_LAT*Math.PI/180)*Math.cos(lat*Math.PI/180)*Math.sin(dLng/2)**2
  const distance = Math.round(R * 2 * Math.atan2(Math.sqrt(a), Math.sqrt(1-a)))
  if (distance > RADIUS) return { valid: false, reason: `Kamu berada ${distance} m dari lab. Presensi hanya bisa dilakukan dalam radius ${RADIUS} m.` }
  return { valid: true, distance }
}

function validateWaktu(jamId) {
  const slot  = getMasterJam()[jamId]
  if (!slot)  return { valid: false, reason: 'Slot jam tidak valid.' }
  const config    = getKonfigurasi()
  const tolAwal   = parseInt(config['TOLERANSI_AWAL_MENIT'])  || 5
  const tolAkhir  = parseInt(config['TOLERANSI_AKHIR_MENIT']) || 0
  const now       = new Date()
  const batasAwal = parseTime(slot.jam_mulai)
  const batasAkhir= parseTime(slot.jam_selesai)
  batasAwal.setMinutes(batasAwal.getMinutes() - tolAwal)
  batasAkhir.setMinutes(batasAkhir.getMinutes() + tolAkhir)
  if (now < batasAwal)  return { valid: false, reason: `Jadwal belum dimulai. Presensi bisa dibuka mulai pukul ${slot.jam_mulai}.` }
  if (now > batasAkhir) return { valid: false, reason: `Jadwal sudah selesai pukul ${slot.jam_selesai}.` }
  return { valid: true }
}

function cekDuplikatPresensi(aslabId, penugasanId, jamId) {
  const data  = getSheet(SHEET.PRESENSI).getDataRange().getValues()
  const today = formatDate(new Date())
  for (let i = 1; i < data.length; i++) {
    const [, aslab_id, p_id, tanggal, j_id] = data[i]
    if (aslab_id === aslabId && p_id === penugasanId && j_id === jamId && tanggal.toString().startsWith(today)) return true
  }
  return false
}

function uploadFotoSelfie(base64, userId) {
  const config   = getKonfigurasi()
  const folderId = config['FOLDER_FOTO_ID']
  if (!folderId) throw new Error('FOLDER_FOTO_ID belum diatur di Konfigurasi.')
  const folder   = DriveApp.getFolderById(folderId)
  const filename = 'selfie_' + userId + '_' + Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyyMMdd_HHmmss') + '.jpg'
  const blob     = Utilities.newBlob(Utilities.base64Decode(base64), 'image/jpeg', filename)
  const file     = folder.createFile(blob)
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW)
  return file.getUrl()
}