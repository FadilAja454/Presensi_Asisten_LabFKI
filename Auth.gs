// ============================================================
// Auth.gs
// ============================================================

var SHEET_SESSIONS = 'Sessions'

function login(username, password) {
  try {
    if (!username || !password) throw new Error('Username dan password wajib diisi.')
    var sheet = getSheet(SHEET.USERS)
    var data  = sheet.getDataRange().getValues()
    for (var i = 1; i < data.length; i++) {
      var user_id      = data[i][0]
      var nama         = data[i][1]
      var email        = data[i][2]
      var role         = data[i][3]
      var uname        = data[i][4]
      var pwd          = data[i][5]
      var status_aktif = data[i][6]
      if (!user_id) continue
      if (uname.toString().trim() !== username.trim()) continue
      if (!status_aktif) throw new Error('Akun ini sedang nonaktif. Hubungi admin lab.')
      if (pwd.toString().trim() !== password.trim()) throw new Error('Password salah.')

      // Buat token dan simpan ke sheet Sessions
      var token      = Utilities.base64Encode(user_id + ':' + new Date().getTime())
      var expiredAt  = new Date(new Date().getTime() + 6 * 60 * 60 * 1000) // 6 jam
      var sessionObj = { user_id: user_id, nama: nama, email: email, role: role, status_aktif: status_aktif }

      // Hapus session lama milik user ini dulu
      deleteSessionByUserId(user_id)

      // Simpan session baru
      getSheet(SHEET_SESSIONS).appendRow([token, JSON.stringify(sessionObj), expiredAt])

      var userObj = { user_id: user_id, nama: nama, email: email, role: role, status_aktif: status_aktif }
      var resData = { user: userObj, token: token }

      if (role === ROLE.ASLAB) resData.penugasanku = getPenugasanByAslab(user_id)
      if (role === ROLE.DOSEN) resData.tugasku     = getPenugasanByDosen(user_id)

      return { success: true, data: resData }
    }
    throw new Error('Username tidak ditemukan.')
  } catch(e) {
    return { success: false, error: e.message }
  }
}

function validateToken(token) {
  if (!token) throw new Error('Sesi tidak valid. Silakan login ulang.')
  var sheet = getSheet(SHEET_SESSIONS)
  var data  = sheet.getDataRange().getValues()
  for (var i = 1; i < data.length; i++) {
    if (data[i][0] !== token) continue
    var expiredAt = new Date(data[i][2])
    if (new Date() > expiredAt) {
      sheet.deleteRow(i + 1)
      throw new Error('Sesi telah berakhir. Silakan login ulang.')
    }
    return JSON.parse(data[i][1])
  }
  throw new Error('Sesi tidak ditemukan. Silakan login ulang.')
}

function logout(token) {
  try {
    if (!token) return { success: true }
    var sheet = getSheet(SHEET_SESSIONS)
    var data  = sheet.getDataRange().getValues()
    for (var i = 1; i < data.length; i++) {
      if (data[i][0] === token) { sheet.deleteRow(i + 1); break }
    }
    return { success: true }
  } catch(e) {
    return { success: false, error: e.message }
  }
}

function requireRole(token, allowedRoles) {
  var user  = validateToken(token)
  var found = false
  for (var i = 0; i < allowedRoles.length; i++) {
    if (allowedRoles[i] === user.role) { found = true; break }
  }
  if (!found) throw new Error('Akses ditolak. Halaman ini hanya untuk: ' + allowedRoles.join(', '))
  return user
}

function getSessionByToken(token) {
  try {
    var user   = validateToken(token)
    var result = { user: user }
    if (user.role === ROLE.ASLAB) result.penugasanku = getPenugasanByAslab(user.user_id)
    if (user.role === ROLE.DOSEN) result.tugasku     = getPenugasanByDosen(user.user_id)
    return { success: true, data: result }
  } catch(e) {
    return { success: false, error: e.message }
  }
}

function deleteSessionByUserId(userId) {
  try {
    var sheet = getSheet(SHEET_SESSIONS)
    var data  = sheet.getDataRange().getValues()
    for (var i = data.length - 1; i >= 1; i--) {
      try {
        var sessionObj = JSON.parse(data[i][1])
        if (sessionObj.user_id === userId) sheet.deleteRow(i + 1)
      } catch(e) {}
    }
  } catch(e) {}
}

// Bersihkan session expired (bisa dijalankan manual oleh admin)
function cleanExpiredSessions() {
  try {
    var sheet = getSheet(SHEET_SESSIONS)
    var data  = sheet.getDataRange().getValues()
    var now   = new Date()
    for (var i = data.length - 1; i >= 1; i--) {
      if (new Date(data[i][2]) < now) sheet.deleteRow(i + 1)
    }
    return { success: true }
  } catch(e) {
    return { success: false, error: e.message }
  }
}

function getAllUsers(token) {
  try {
    requireRole(token, [ROLE.ADMIN])
    var data  = getSheet(SHEET.USERS).getDataRange().getValues()
    var users = []
    for (var i = 1; i < data.length; i++) {
      var user_id      = data[i][0]
      var nama         = data[i][1]
      var email        = data[i][2]
      var role         = data[i][3]
      var username     = data[i][4]
      var status_aktif = data[i][6]
      if (user_id) {
        users.push({
          user_id     : user_id,
          nama        : nama,
          email       : email,
          role        : role,
          username    : username,
          status_aktif: status_aktif,
        })
      }
    }
    return { success: true, data: users }
  } catch(e) {
    return { success: false, error: e.message }
  }
}

function addUser(token, payload) {
  try {
    requireRole(token, [ROLE.ADMIN])
    var nama     = payload.nama
    var email    = payload.email
    var role     = payload.role
    var username = payload.username
    var password = payload.password
    if (!nama || !role || !username || !password) throw new Error('Semua field wajib diisi (kecuali email untuk dosen/admin).')
    if (role === ROLE.ASLAB && !email) throw new Error('Email wajib diisi untuk asisten lab.')
    var data = getSheet(SHEET.USERS).getDataRange().getValues()
    for (var i = 1; i < data.length; i++) {
      if (data[i][4] && data[i][4].toString().trim() === username.trim()) {
        throw new Error('Username "' + username + '" sudah dipakai.')
      }
    }
    var user_id    = generateId('USR')
    var created_at = formatDate(new Date())
    getSheet(SHEET.USERS).appendRow([user_id, nama, email, role, username, password, true, created_at])
    return { success: true, data: { user_id: user_id, nama: nama, email: email, role: role, username: username } }
  } catch(e) {
    return { success: false, error: e.message }
  }
}

function updateUser(token, payload) {
  try {
    requireRole(token, [ROLE.ADMIN])
    var user_id      = payload.user_id
    var nama         = payload.nama
    var role         = payload.role
    var username     = payload.username
    var password     = payload.password
    var status_aktif = payload.status_aktif
    var sheet = getSheet(SHEET.USERS)
    var data  = sheet.getDataRange().getValues()
    for (var i = 1; i < data.length; i++) {
      if (data[i][0] !== user_id) continue
      if (nama         !== undefined) sheet.getRange(i+1, 2).setValue(nama)
      if (role         !== undefined) sheet.getRange(i+1, 4).setValue(role)
      if (username     !== undefined) sheet.getRange(i+1, 5).setValue(username)
      if (password     !== undefined) sheet.getRange(i+1, 6).setValue(password)
      if (status_aktif !== undefined) sheet.getRange(i+1, 7).setValue(status_aktif)
      return { success: true }
    }
    throw new Error('User tidak ditemukan.')
  } catch(e) {
    return { success: false, error: e.message }
  }
}

function deleteUser(token, userId) {
  return updateUser(token, { user_id: userId, status_aktif: false })
}

function getUserById(userId) {
  var data = getSheet(SHEET.USERS).getDataRange().getValues()
  for (var i = 1; i < data.length; i++) {
    if (data[i][0] === userId) {
      return {
        user_id     : data[i][0],
        nama        : data[i][1],
        email       : data[i][2],
        role        : data[i][3],
        username    : data[i][4],
        status_aktif: data[i][6],
      }
    }
  }
  return null
}