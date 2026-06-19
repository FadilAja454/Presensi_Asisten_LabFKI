// ============================================================
// Code.gs — Entry point GAS Web App
// ============================================================

function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('LabPresence — Sistem Presensi Aslab')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent()
}

function uploadFotoFromFrontend(base64OrChunks, userId) {
  try {
    var base64 = Array.isArray(base64OrChunks)
      ? base64OrChunks.join('')
      : base64OrChunks

    if (!base64 || base64.length === 0) throw new Error('Data foto kosong.')

    var config   = getKonfigurasi()
    var folderId = config['FOLDER_FOTO_ID']
    if (!folderId) throw new Error('FOLDER_FOTO_ID belum diatur.')

    var folder    = DriveApp.getFolderById(folderId)
    var timestamp = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyyMMdd_HHmmss')
    var filename  = 'selfie_' + userId + '_' + timestamp + '.jpg'
    var decoded   = Utilities.base64Decode(base64)
    var blob      = Utilities.newBlob(decoded, 'image/jpeg', filename)
    var file      = folder.createFile(blob)

    // Ganti setSharing dengan cara lebih aman
    try {
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW)
    } catch(shareErr) {
      Logger.log('setSharing gagal (diabaikan): ' + shareErr.message)
      // Tetap lanjut meski sharing gagal
    }

    // Pakai ID file untuk URL yang lebih stabil
    var fileUrl = 'https://drive.google.com/file/d/' + file.getId() + '/view'
    return { success: true, url: fileUrl }

  } catch(e) {
    Logger.log('Error uploadFoto: ' + e.message)
    return { success: false, error: e.message }
  }
}

function testUpload() {
  Logger.log('Fungsi dipanggil')
  
  try {
    var config = getKonfigurasi()
    Logger.log('Config FOLDER_FOTO_ID: ' + config['FOLDER_FOTO_ID'])
    
    var folder = DriveApp.getFolderById('1qLTJ7nL0YtYPJ-taVDbz081Vj5xdyeco')
    Logger.log('Folder name: ' + folder.getName())
    
    Logger.log('Test berhasil!')
  } catch(e) {
    Logger.log('ERROR: ' + e.message)
  }
}

function testApprovalDosen() {
  // Ganti TOKEN_DOSEN dengan token yang didapat saat login dosen
  // Cara dapat token: login sebagai dosen di app, buka Console browser,
  // ketik: TOKEN  lalu Enter — copy nilainya
  var token  = 'VVNSMTAzOjE3ODAxNDY1MTUwNDk='
  var result = getPresensiUntukDosen(token, {})
  Logger.log(JSON.stringify(result))
}

function testApprovalDosen2() {
  var sheet = getSheet('Sessions')
  var data  = sheet.getDataRange().getValues()
  // Ambil token dosen dari sheet
  var tokenDosen = null
  for (var i = 1; i < data.length; i++) {
    var session = JSON.parse(data[i][1])
    if (session.role === 'dosen') { tokenDosen = data[i][0]; break }
  }
  Logger.log('Token dosen: ' + tokenDosen)
  if (!tokenDosen) { Logger.log('Tidak ada session dosen'); return }
  var result = getPresensiUntukDosen(tokenDosen, {})
  Logger.log('Result: ' + JSON.stringify(result))
}