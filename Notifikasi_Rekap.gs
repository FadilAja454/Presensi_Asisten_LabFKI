// ============================================================
// Notifikasi_Rekap.gs
// ============================================================

function kirimNotifKeDosenBaru(presensiId, aslabUser, penugasanInfo) {
  try {
    var dosen = getUserById(penugasanInfo.dosen_id)
    if (!dosen || !dosen.email) return
    var mkData = getAllMataKuliah()
    var mk     = null
    for (var j = 0; j < mkData.length; j++) {
      if (mkData[j].mk_id === penugasanInfo.mk_id) { mk = mkData[j]; break }
    }
    if (!mk) mk = {}
    var appUrl  = ScriptApp.getService().getUrl()
    var subject = '[LabPresence] Presensi baru — ' + aslabUser.nama + ' · ' + (mk.nama_mk || '') + ' Kelas ' + penugasanInfo.kelas
    var body    = 'Yth. ' + dosen.nama + ',\n\n' +
                  aslabUser.nama + ' baru saja mengisi presensi dan menunggu persetujuan Anda.\n\n' +
                  'Mata kuliah : ' + (mk.nama_mk || '') + '\n' +
                  'Kelas       : ' + penugasanInfo.kelas + '\n' +
                  'Tanggal     : ' + formatDate(new Date()) + '\n\n' +
                  'Login di: ' + appUrl + '\n\nSalam,\nLabPresence'
    MailApp.sendEmail({ to: dosen.email, subject: subject, body: body })
  } catch(e) { Logger.log('Notif dosen gagal: ' + e.message) }
}

function kirimNotifKeAslab(presensiId, aksi, catatan, roleApprover) {
  try {
    var presensiData = getSheet(SHEET.PRESENSI).getDataRange().getValues()
    var aslabId = null
    var tanggal = null
    for (var i = 1; i < presensiData.length; i++) {
      if (presensiData[i][0] === presensiId) {
        aslabId = presensiData[i][1]
        tanggal = presensiData[i][3]
        break
      }
    }
    if (!aslabId) return
    var aslab = getUserById(aslabId)
    if (!aslab || !aslab.email) return
    var status  = aksi === 'approved' ? 'DISETUJUI' : 'DITOLAK'
    var oleh    = roleApprover === ROLE.DOSEN ? 'Dosen Pengampu' : 'Admin Lab'
    var subject = '[LabPresence] Presensi kamu ' + status + ' oleh ' + oleh
    var body    = 'Halo ' + aslab.nama + ',\n\n' +
                  'Presensi kamu pada ' + tanggal + ' telah ' + status + ' oleh ' + oleh + '.\n' +
                  (catatan ? '\nCatatan: ' + catatan : '') +
                  '\n\nSalam,\nLabPresence'
    MailApp.sendEmail({ to: aslab.email, subject: subject, body: body })
  } catch(e) { Logger.log('Notif aslab gagal: ' + e.message) }
}

function getRekapUntukDosen(token, filter) {
  try {
    var user    = requireRole(token, [ROLE.DOSEN])
    var tugasku = getPenugasanByDosen(user.user_id)

    var penugasanIds = []
    var aslabMap     = {}

    for (var g = 0; g < tugasku.length; g++) {
      var grup = tugasku[g]
      if (filter && filter.mk_id  && grup.mk_id  !== filter.mk_id)  continue
      if (filter && filter.kelas  && grup.kelas   !== filter.kelas)  continue
      for (var a = 0; a < grup.aslab.length; a++) {
        var aslab = grup.aslab[a]
        if (penugasanIds.indexOf(aslab.penugasan_id) === -1) {
          penugasanIds.push(aslab.penugasan_id)
        }
        if (!aslabMap[aslab.user_id]) {
          aslabMap[aslab.user_id] = { nama: aslab.nama, detail: [] }
        }
      }
    }

    var presensiData = getSheet(SHEET.PRESENSI).getDataRange().getValues()
    for (var i = 1; i < presensiData.length; i++) {
      var presensi_id     = presensiData[i][0]
      var aslab_id        = presensiData[i][1]
      var penugasan_id    = presensiData[i][2]
      var tanggal         = presensiData[i][3]
      var kelas           = presensiData[i][5]
      var materi          = presensiData[i][6]
      var jam_checkin     = presensiData[i][8]
      var jam_checkout    = presensiData[i][9]
      var status_approval = presensiData[i][11]
      if (!presensi_id) continue
      if (penugasanIds.indexOf(penugasan_id) === -1) continue
      if (!aslabMap[aslab_id]) continue
      aslabMap[aslab_id].detail.push({
        presensi_id     : presensi_id,
        tanggal         : tanggal,
        kelas           : kelas,
        materi          : materi,
        jam_checkin     : jam_checkin,
        jam_checkout    : jam_checkout,
        status_approval : status_approval,
      })
    }

    var result = []
    for (var uid in aslabMap) {
      if (!aslabMap.hasOwnProperty(uid)) continue
      var info    = aslabMap[uid]
      var disetujui = 0
      for (var d = 0; d < info.detail.length; d++) {
        if (info.detail[d].status_approval === STATUS_APPROVAL.APPROVED_ADMIN) disetujui++
      }
      result.push({
        aslab_id        : uid,
        nama            : info.nama,
        total_presensi  : info.detail.length,
        total_disetujui : disetujui,
      })
    }

    return { success: true, data: result }
  } catch(e) { return { success: false, error: e.message } }
}

function getRekapUntukAdmin(token, filter) {
  try {
    requireRole(token, [ROLE.ADMIN])
    var config        = getKonfigurasi()
    var semesterAktif = (filter && filter.semester_id) || config['SEMESTER_AKTIF']
    var penugasanData = getSheet(SHEET.PENUGASAN).getDataRange().getValues()
    var mkData        = getAllMataKuliah()
    var penugasanMap  = {}

    for (var i = 1; i < penugasanData.length; i++) {
      var penugasan_id = penugasanData[i][0]
      var dosen_id     = penugasanData[i][1]
      var mk_id        = penugasanData[i][2]
      var kelas        = penugasanData[i][3]
      var aslab_id     = penugasanData[i][4]
      var semester_id  = penugasanData[i][5]
      if (!penugasan_id || semester_id !== semesterAktif) continue
      if (filter && filter.mk_id    && mk_id    !== filter.mk_id)    continue
      if (filter && filter.kelas    && kelas    !== filter.kelas)    continue
      if (filter && filter.aslab_id && aslab_id !== filter.aslab_id) continue
      var mk = null
      for (var j = 0; j < mkData.length; j++) {
        if (mkData[j].mk_id === mk_id) { mk = mkData[j]; break }
      }
      if (!mk) mk = {}
      penugasanMap[penugasan_id] = {
        aslab_id : aslab_id,
        mk_id    : mk_id,
        nama_mk  : mk.nama_mk || mk_id,
        kelas    : kelas,
        dosen_id : dosen_id,
      }
    }

    // ── 1. Baca PENGGANTIAN sheet → tentukan sesi yang digantikan ──
    // key: penugasan_id + '|' + tanggal_kelas
    var replacementMap = {}
    try {
      var pgSheet = getSheet(SHEET.PENGGANTIAN)
      var pgData  = pgSheet.getDataRange().getValues()
      for (var r = 1; r < pgData.length; r++) {
        var pg_id          = pgData[r][0]
        var aslab_diganti  = pgData[r][3]
        var aslab_pengganti = pgData[r][4]
        var pg_pngs_id     = pgData[r][5]
        var pg_tgl_raw     = pgData[r][7]
        var pg_status      = pgData[r][9]
        if (!pg_id || pg_status !== STATUS_PENGGANTIAN.DISETUJUI) continue
        if (!penugasanMap[pg_pngs_id]) continue
        var pg_tgl = pg_tgl_raw
          ? (pg_tgl_raw instanceof Date ? formatDate(pg_tgl_raw) : formatDate(new Date(pg_tgl_raw)))
          : ''
        if (!pg_tgl) continue
        var rKey = pg_pngs_id + '|' + pg_tgl
        replacementMap[rKey] = {
          pngs_id            : pg_pngs_id,
          aslab_pengganti_id : aslab_pengganti,
          aslab_diganti_id   : aslab_diganti,
          tanggal            : pg_tgl,
          counted            : false,
        }
      }
    } catch(e) { Logger.log('Baca PENGGANTIAN gagal: ' + e.message) }

    // ── 2. Baca PRESENSI ────────────────────────────────────────────
    var presensiData = getSheet(SHEET.PRESENSI).getDataRange().getValues()
    var counter      = {}

    for (var p = 1; p < presensiData.length; p++) {
      var pid             = presensiData[p][0]
      var pre_aslab_id    = presensiData[p][1]
      var pngs_id         = presensiData[p][2]
      var pre_tgl_raw     = presensiData[p][3]
      var keterangan_p    = presensiData[p][7] || ''
      var status_approval = presensiData[p][11]
      if (!pid || !penugasanMap[pngs_id]) continue
      if (!counter[pngs_id]) counter[pngs_id] = { hadir: 0, total: 0, pengganti: [] }

      var pre_tgl = pre_tgl_raw
        ? (pre_tgl_raw instanceof Date ? formatDate(pre_tgl_raw) : formatDate(new Date(pre_tgl_raw)))
        : ''
      var rKey        = pngs_id + '|' + pre_tgl
      var rmEntry     = replacementMap[rKey]
      var isTagged    = !!keterangan_p.match(/\[Menggantikan: (.+?)\]/)

      if (rmEntry && pre_aslab_id === rmEntry.aslab_pengganti_id) {
        // ─ Presensi dari pengganti yang disetujui ─
        var vKey = pngs_id + '_PGT_' + pre_aslab_id
        if (!counter[vKey]) {
          penugasanMap[vKey] = {
            aslab_id : pre_aslab_id,
            mk_id    : penugasanMap[pngs_id].mk_id,
            nama_mk  : penugasanMap[pngs_id].nama_mk + ' (Pengganti)',
            kelas    : penugasanMap[pngs_id].kelas,
            dosen_id : penugasanMap[pngs_id].dosen_id,
          }
          counter[vKey] = { hadir: 0, total: 0, pengganti: [] }
        }
        counter[vKey].total++
        if (status_approval === STATUS_APPROVAL.APPROVED_ADMIN) counter[vKey].hadir++

        if (!rmEntry.counted) {
          rmEntry.counted = true
          counter[pngs_id].total++   // aslab asli → 1 sesi absen
          var pgU = getUserById(pre_aslab_id)
          var pgN = pgU ? pgU.nama : pre_aslab_id
          if (counter[pngs_id].pengganti.indexOf(pgN) === -1)
            counter[pngs_id].pengganti.push(pgN)
        }

      } else if (isTagged) {
        // ─ Presensi berlabel [Menggantikan] tapi tidak ada di replacementMap ─
        var vKey2 = pngs_id + '_PGT_' + pre_aslab_id
        if (!counter[vKey2]) {
          penugasanMap[vKey2] = {
            aslab_id : pre_aslab_id,
            mk_id    : penugasanMap[pngs_id].mk_id,
            nama_mk  : penugasanMap[pngs_id].nama_mk + ' (Pengganti)',
            kelas    : penugasanMap[pngs_id].kelas,
            dosen_id : penugasanMap[pngs_id].dosen_id,
          }
          counter[vKey2] = { hadir: 0, total: 0, pengganti: [] }
        }
        counter[pngs_id].total++
        counter[vKey2].total++
        if (status_approval === STATUS_APPROVAL.APPROVED_ADMIN) counter[vKey2].hadir++
        var pgU2 = getUserById(pre_aslab_id)
        var pgN2 = pgU2 ? pgU2.nama : pre_aslab_id
        if (counter[pngs_id].pengganti.indexOf(pgN2) === -1)
          counter[pngs_id].pengganti.push(pgN2)

      } else {
        // ─ Presensi normal ─
        counter[pngs_id].total++
        if (status_approval === STATUS_APPROVAL.APPROVED_ADMIN) counter[pngs_id].hadir++
      }
    }

    // ── 3. Sesi penggantian yang pengganti TIDAK submit presensi ───
    for (var rk in replacementMap) {
      if (!replacementMap.hasOwnProperty(rk)) continue
      var rm = replacementMap[rk]
      if (rm.counted) continue

      var rm_pngs    = rm.pngs_id
      var rm_pengganti = rm.aslab_pengganti_id
      if (!counter[rm_pngs]) counter[rm_pngs] = { hadir: 0, total: 0, pengganti: [] }
      counter[rm_pngs].total++    // aslab asli tetap dapat hitungan sesi

      var rm_vKey = rm_pngs + '_PGT_' + rm_pengganti
      if (!counter[rm_vKey]) {
        penugasanMap[rm_vKey] = {
          aslab_id : rm_pengganti,
          mk_id    : penugasanMap[rm_pngs].mk_id,
          nama_mk  : penugasanMap[rm_pngs].nama_mk + ' (Pengganti)',
          kelas    : penugasanMap[rm_pngs].kelas,
          dosen_id : penugasanMap[rm_pngs].dosen_id,
        }
        counter[rm_vKey] = { hadir: 0, total: 0, pengganti: [] }
      }
      counter[rm_vKey].total++   // masuk hitungan tapi hadir=0

      var pgU3 = getUserById(rm_pengganti)
      var pgN3 = pgU3 ? pgU3.nama : rm_pengganti
      if (counter[rm_pngs].pengganti.indexOf(pgN3) === -1)
        counter[rm_pngs].pengganti.push(pgN3)
    }

    // ── 4. Bangun hitungan berapa kali tiap aslab JADI pengganti ───
    var penggantiCountByAslab = {}
    for (var rk2 in replacementMap) {
      if (!replacementMap.hasOwnProperty(rk2)) continue
      var rmx = replacementMap[rk2]
      var pgId = rmx.aslab_pengganti_id
      penggantiCountByAslab[pgId] = (penggantiCountByAslab[pgId] || 0) + 1
    }

    // ── 5. Bangun baris hasil ───────────────────────────────────────
    var rows          = []
    var totalAslab    = 0
    var aslabSet      = {}
    var totalPresensi = 0
    var totalHadir    = 0

    for (var pid in penugasanMap) {
      if (!penugasanMap.hasOwnProperty(pid)) continue
      // Lewati virtual row (Pengganti) — sudah terwakili di kolom jadi_pengganti
      if (pid.indexOf('_PGT_') !== -1) continue
      var info       = penugasanMap[pid]
      var c          = counter[pid] || { hadir: 0, total: 0, pengganti: [] }
      var aslabInfo  = getUserById(info.aslab_id)
      var nama_aslab = aslabInfo ? aslabInfo.nama : info.aslab_id
      rows.push({
        penugasan_id   : pid,
        nama_aslab     : nama_aslab,
        nama_mk        : info.nama_mk,
        kelas          : info.kelas,
        total          : c.total,
        hadir          : c.hadir,
        tidak_hadir    : c.total - c.hadir,
        persen         : c.total > 0 ? Math.round((c.hadir / c.total) * 100) : 0,
        pengganti      : c.pengganti || [],
        jadi_pengganti : penggantiCountByAslab[info.aslab_id] || 0,
      })
      if (!aslabSet[nama_aslab]) { aslabSet[nama_aslab] = true; totalAslab++ }
      totalPresensi += c.total
      totalHadir    += c.hadir
    }

    var rataRata = totalPresensi > 0 ? Math.round((totalHadir / totalPresensi) * 100) : 0
    return {
      success : true,
      data    : {
        rows    : rows,
        summary : {
          totalAslab    : totalAslab,
          totalPresensi : totalPresensi,
          totalHadir    : totalHadir,
          rataRata      : rataRata,
        },
      }
    }
  } catch(e) { return { success: false, error: e.message } }
}



function getSemesterList(token) {
  try {
    requireRole(token, [ROLE.ADMIN])
    var data   = getSheet(SHEET.SEMESTER).getDataRange().getValues()
    var result = []
    for (var i = 1; i < data.length; i++) {
      var semester_id  = data[i][0]
      var tahun_ajaran = data[i][1]
      var semester     = data[i][2]
      if (semester_id) {
        result.push({
          semester_id  : semester_id,
          tahun_ajaran : tahun_ajaran,
          semester     : semester,
        })
      }
    }
    return { success: true, data: result }
  } catch(e) { return { success: false, error: e.message } }
}

function updateKonfigurasi(token, payload) {
  try {
    requireRole(token, [ROLE.ADMIN])
    var sheet = getSheet(SHEET.KONFIGURASI)
    var data  = sheet.getDataRange().getValues()
    for (var key in payload) {
      if (!payload.hasOwnProperty(key)) continue
      var value = payload[key]
      var found = false
      for (var i = 1; i < data.length; i++) {
        if (data[i][0] === key) {
          sheet.getRange(i+1, 2).setValue(value)
          found = true
          break
        }
      }
      if (!found) sheet.appendRow([key, value, ''])
    }
    invalidateCache()
    return { success: true }
  } catch(e) { return { success: false, error: e.message } }
}