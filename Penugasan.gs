// ============================================================
// Penugasan.gs
// ============================================================

function getPenugasanByAslab(aslabId) {
  var data          = getSheet(SHEET.PENUGASAN).getDataRange().getValues()
  var mkData        = getAllMataKuliah()
  var semesterAktif = getKonfigurasi()['SEMESTER_AKTIF']
  var result        = []
  for (var i = 1; i < data.length; i++) {
    var penugasan_id = data[i][0]
    var dosen_id     = data[i][1]
    var mk_id        = data[i][2]
    var kelas        = data[i][3]
    var aslab_id     = data[i][4]
    var semester_id  = data[i][5]
    if (aslab_id !== aslabId || semester_id !== semesterAktif) continue
    var mk = null
    for (var j = 0; j < mkData.length; j++) {
      if (mkData[j].mk_id === mk_id) { mk = mkData[j]; break }
    }
    if (!mk) mk = {}
    result.push({
      penugasan_id : penugasan_id,
      dosen_id     : dosen_id,
      mk_id        : mk_id,
      nama_mk      : mk.nama_mk || mk_id,
      kelas        : kelas,
      semester_id  : semester_id,
    })
  }

  // Tambahkan penugasan pengganti yang sudah disetujui
  var pgSheet = getSheet(SHEET.PENGGANTIAN)
  if (pgSheet) {
    var pgData = pgSheet.getDataRange().getValues()
    for (var p = 1; p < pgData.length; p++) {
      var status = pgData[p][9]
      var penggantiId = pgData[p][4]
      var penugasan_id_pg = pgData[p][5]
      if (status === 'disetujui' && penggantiId === aslabId) {
        // Cek original penugasan
        for (var i = 1; i < data.length; i++) {
          if (data[i][0] === penugasan_id_pg && data[i][5] === semesterAktif) {
            var mk_id_pg = data[i][2]
            var kelas_pg = data[i][3]
            var mk_pg = null
            for (var j = 0; j < mkData.length; j++) {
              if (mkData[j].mk_id === mk_id_pg) { mk_pg = mkData[j]; break }
            }
            if (!mk_pg) mk_pg = {}
            
            // Periksa apakah sudah ada di result (hindari ganda)
            var ada = false
            for (var k = 0; k < result.length; k++) {
              if (result[k].penugasan_id === penugasan_id_pg) { ada = true; break }
            }
            if (!ada) {
              result.push({
                penugasan_id : penugasan_id_pg,
                dosen_id     : data[i][1],
                mk_id        : mk_id_pg,
                nama_mk      : (mk_pg.nama_mk || mk_id_pg) + ' (Pengganti)',
                kelas        : kelas_pg,
                semester_id  : data[i][5],
              })
            }
            break
          }
        }
      }
    }
  }

  return result
}

function getPenugasanByDosen(dosenId) {
  var data          = getSheet(SHEET.PENUGASAN).getDataRange().getValues()
  var mkData        = getAllMataKuliah()
  var semesterAktif = getKonfigurasi()['SEMESTER_AKTIF']
  var grouped       = {}
  for (var i = 1; i < data.length; i++) {
    var penugasan_id = data[i][0]
    var dosen_id     = data[i][1]
    var mk_id        = data[i][2]
    var kelas        = data[i][3]
    var aslab_id     = data[i][4]
    var semester_id  = data[i][5]
    if (dosen_id !== dosenId || semester_id !== semesterAktif) continue
    var key = mk_id + '_' + kelas
    if (!grouped[key]) {
      var mk = null
      for (var j = 0; j < mkData.length; j++) {
        if (mkData[j].mk_id === mk_id) { mk = mkData[j]; break }
      }
      if (!mk) mk = {}
      grouped[key] = { mk_id: mk_id, nama_mk: mk.nama_mk || mk_id, kelas: kelas, aslab: [] }
    }
    var aslabUser = getUserById(aslab_id)
    if (aslabUser) {
      grouped[key].aslab.push({
        user_id      : aslabUser.user_id,
        nama         : aslabUser.nama,
        penugasan_id : penugasan_id,
      })
    }
  }
  var result = []
  for (var key in grouped) {
    if (grouped.hasOwnProperty(key)) result.push(grouped[key])
  }
  return result
}

function getAslabIdsByDosen(dosenId) {
  var data          = getSheet(SHEET.PENUGASAN).getDataRange().getValues()
  var semesterAktif = getKonfigurasi()['SEMESTER_AKTIF']
  var ids           = []
  for (var i = 1; i < data.length; i++) {
    var dosen_id    = data[i][1]
    var aslab_id    = data[i][4]
    var semester_id = data[i][5]
    if (dosen_id === dosenId && semester_id === semesterAktif) {
      if (ids.indexOf(aslab_id) === -1) ids.push(aslab_id)
    }
  }
  return ids
}

/**
 * Kembalikan semua penugasan_id milik dosen di semester aktif.
 * Dipakai untuk memfilter presensi di approval — termasuk presensi pengganti
 * yang aslab_id-nya berbeda dari aslab asli tapi penugasan_id-nya sama.
 */
function getPenugasanIdsByDosen(dosenId) {
  var data          = getSheet(SHEET.PENUGASAN).getDataRange().getValues()
  var semesterAktif = getKonfigurasi()['SEMESTER_AKTIF']
  var ids           = []
  for (var i = 1; i < data.length; i++) {
    var penugasan_id = data[i][0]
    var dosen_id     = data[i][1]
    var semester_id  = data[i][5]
    if (penugasan_id && dosen_id === dosenId && semester_id === semesterAktif) {
      ids.push(penugasan_id)
    }
  }
  return ids
}


function getAllPenugasan(token) {
  try {
    requireRole(token, [ROLE.ADMIN])
    var data          = getSheet(SHEET.PENUGASAN).getDataRange().getValues()
    var mkData        = getAllMataKuliah()
    var semesterAktif = getKonfigurasi()['SEMESTER_AKTIF']
    var result        = []
    for (var i = 1; i < data.length; i++) {
      var penugasan_id = data[i][0]
      var dosen_id     = data[i][1]
      var mk_id        = data[i][2]
      var kelas        = data[i][3]
      var aslab_id     = data[i][4]
      var semester_id  = data[i][5]
      if (!penugasan_id || semester_id !== semesterAktif) continue
      var dosen = getUserById(dosen_id)
      var aslab = getUserById(aslab_id)
      var mk    = null
      for (var j = 0; j < mkData.length; j++) {
        if (mkData[j].mk_id === mk_id) { mk = mkData[j]; break }
      }
      if (!mk) mk = {}
      result.push({
        penugasan_id : penugasan_id,
        nama_dosen   : dosen ? dosen.nama : dosen_id,
        mk_id        : mk_id,
        nama_mk      : mk.nama_mk || mk_id,
        kelas        : kelas,
        nama_aslab   : aslab ? aslab.nama : aslab_id,
      })
    }
    return { success: true, data: result }
  } catch(e) { return { success: false, error: e.message } }
}

function addPenugasan(token, payload) {
  try {
    requireRole(token, [ROLE.ADMIN])
    var dosen_id = payload.dosen_id
    var mk_id    = payload.mk_id
    var kelas    = payload.kelas
    var aslab_id = payload.aslab_id
    if (!dosen_id || !mk_id || !kelas || !aslab_id) throw new Error('Semua field wajib diisi.')
    var semesterAktif = getKonfigurasi()['SEMESTER_AKTIF']
    var penugasan_id  = generateId('PNS')
    getSheet(SHEET.PENUGASAN).appendRow([penugasan_id, dosen_id, mk_id, kelas, aslab_id, semesterAktif])
    return { success: true, data: { penugasan_id: penugasan_id } }
  } catch(e) { return { success: false, error: e.message } }
}

function deletePenugasan(token, penugasanId) {
  try {
    requireRole(token, [ROLE.ADMIN])
    var sheet = getSheet(SHEET.PENUGASAN)
    var data  = sheet.getDataRange().getValues()
    for (var i = 1; i < data.length; i++) {
      if (data[i][0] === penugasanId) { sheet.deleteRow(i + 1); return { success: true } }
    }
    throw new Error('Penugasan tidak ditemukan.')
  } catch(e) { return { success: false, error: e.message } }
}

function buildPenugasanMkMap() {
  var data   = getSheet(SHEET.PENUGASAN).getDataRange().getValues()
  var mkData = getAllMataKuliah()
  var map    = {}
  for (var i = 1; i < data.length; i++) {
    var penugasan_id = data[i][0]
    var mk_id        = data[i][2]
    var kelas        = data[i][3]
    if (!penugasan_id) continue
    var mk = null
    for (var j = 0; j < mkData.length; j++) {
      if (mkData[j].mk_id === mk_id) { mk = mkData[j]; break }
    }
    if (!mk) mk = {}
    map[penugasan_id] = { mk_id: mk_id, nama_mk: mk.nama_mk || mk_id, kelas: kelas }
  }
  return map
}

function getPenugasanById(penugasanId) {
  var data = getSheet(SHEET.PENUGASAN).getDataRange().getValues()
  for (var i = 1; i < data.length; i++) {
    if (data[i][0] === penugasanId) {
      return {
        penugasan_id : data[i][0],
        dosen_id     : data[i][1],
        mk_id        : data[i][2],
        kelas        : data[i][3],
        aslab_id     : data[i][4],
        semester_id  : data[i][5],
      }
    }
  }
  return null
}

function getAllMataKuliah() {
  var data   = getSheet(SHEET.MATAKULIAH).getDataRange().getValues()
  var result = []
  for (var i = 1; i < data.length; i++) {
    var mk_id       = data[i][0]
    var nama_mk     = data[i][1]
    var sks         = data[i][2]
    var status_aktif = data[i][3]
    if (mk_id && status_aktif) result.push({ mk_id: mk_id, nama_mk: nama_mk, sks: sks })
  }
  return result
}

function getMataKuliahForAdmin(token) {
  try {
    requireRole(token, [ROLE.ADMIN])
    return { success: true, data: getAllMataKuliah() }
  } catch(e) { return { success: false, error: e.message } }
}

function addMataKuliah(token, payload) {
  try {
    requireRole(token, [ROLE.ADMIN])
    var nama_mk = payload.nama_mk
    var sks     = payload.sks
    if (!nama_mk) throw new Error('Nama mata kuliah wajib diisi.')
    var mk_id = generateId('MK')
    getSheet(SHEET.MATAKULIAH).appendRow([mk_id, nama_mk, sks || 3, true])
    return { success: true, data: { mk_id: mk_id, nama_mk: nama_mk } }
  } catch(e) { return { success: false, error: e.message } }
}