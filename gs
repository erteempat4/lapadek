// ID Folder Google Drive Khusus Aplikasi RT 44
const DRIVE_FOLDER_ID = '16VY4qefYR8sah4lC2xIG-kHbK_XoMrSt';

// ==================================================
// FUNGSI INTI SERVER
// ==================================================

function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('index')
      .setTitle('Sistem Informasi Warga RT.44')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function getSheet(sheetName) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(sheetName);
    
    if (!sheet) {
      sheet = ss.insertSheet(sheetName);
      
      let headers = [];
      if (sheetName === 'Data_Warga') {
        headers = ['ID', 'Waktu', 'NIK', 'Nama', 'NIK_KK', 'Alamat', 'Blok_No', 'No_HP', 'Pendidikan', 'Tempat_Lahir', 'Tgl_Lahir', 'Umur', 'Status_Hubungan', 'Jenis_Kelamin', 'Agama', 'Ket_Tinggal', 'GPS', 'Link_KK', 'Password', 'Role', 'Foto_Profil'];
      } else if (sheetName === 'Data_Surat') {
        headers = ['ID_Surat', 'Waktu', 'NIK_Pemohon', 'Nama_Pemohon', 'Jenis_Surat', 'Keterangan', 'Status', 'Link_PDF'];
      } else if (sheetName === 'Chat_Group') {
        headers = ['ID_Pesan', 'Waktu', 'NIK_Pengirim', 'Nama_Pengirim', 'Pesan'];
      } else if (sheetName === 'Chat_Personal') {
        headers = ['ID_Pesan', 'Waktu', 'NIK_Pengirim', 'NIK_Penerima', 'Pesan'];
      } else if (sheetName === 'Data_Informasi') {
        headers = ['ID_Info', 'Waktu', 'Judul', 'Isi', 'Penulis'];
      } else if (sheetName === 'Data_Iklan') {
        headers = ['Slot', 'URL_Foto'];
      } else if (sheetName === 'Data_Kegiatan') {
        headers = ['Slot', 'URL_Foto', 'Keterangan'];
      } else if (sheetName === 'Data_Berita') {
        headers = ['ID_Berita', 'Waktu', 'Judul', 'Isi', 'URL_Foto', 'Penulis', 'Likes_JSON', 'Comments_JSON'];
      }

      // Pastikan array header tidak kosong sebelum di-format
      if (headers.length > 0) {
        sheet.appendRow(headers);
        // Menggunakan headers.length (pasti > 0) alih-alih sheet.getLastColumn() untuk menghindari error
        sheet.getRange(1, 1, 1, headers.length).setFontWeight("bold").setBackground("#f3f3f3");
        sheet.autoResizeColumns(1, headers.length);
      }

      // Tambahkan baris default khusus untuk media beranda
      if (sheetName === 'Data_Iklan') {
        sheet.appendRow(['Slot 1', '']);
        sheet.appendRow(['Slot 2', '']);
      } else if (sheetName === 'Data_Kegiatan') {
        sheet.appendRow(['Slot 1', '', '']);
        sheet.appendRow(['Slot 2', '', '']);
        sheet.appendRow(['Slot 3', '', '']);
        sheet.appendRow(['Slot 4', '', '']);
      }
    }
    
    return sheet;
  } catch (e) {
    Logger.log("Error getSheet: " + e.toString());
    throw new Error("Gagal mengakses Spreadsheet: " + e.toString());
  }
}

function getSpreadsheetUrl() { return SpreadsheetApp.getActiveSpreadsheet().getUrl(); }


// ==================================================
// FUNGSI FITUR BARU: BERANDA (IKLAN, KEGIATAN, BERITA)
// ==================================================

function getBerandaData() {
  const sIklan = getSheet('Data_Iklan').getDataRange().getValues();
  const sKeg = getSheet('Data_Kegiatan').getDataRange().getValues();
  const sBerita = getSheet('Data_Berita').getDataRange().getValues();
  
  let iklan = [];
  for(let i=1; i<sIklan.length; i++) { iklan.push({ slot: sIklan[i][0], url: sIklan[i][1] }); }
  
  let kegiatan = [];
  for(let i=1; i<sKeg.length; i++) { kegiatan.push({ slot: sKeg[i][0], url: sKeg[i][1], ket: sKeg[i][2] }); }
  
  let berita = [];
  for(let i=1; i<sBerita.length; i++) {
    berita.push({
      id: sBerita[i][0], waktu: sBerita[i][1], judul: sBerita[i][2], isi: sBerita[i][3], 
      url: sBerita[i][4], penulis: sBerita[i][5],
      likes: sBerita[i][6] ? JSON.parse(sBerita[i][6]) : [],
      comments: sBerita[i][7] ? JSON.parse(sBerita[i][7]) : []
    });
  }
  
  return { iklan: iklan, kegiatan: kegiatan, berita: berita.reverse() };
}

function saveIklan(slot, url) {
  if (!slot) return false;
  const sheet = getSheet('Data_Iklan');
  const data = sheet.getDataRange().getValues();
  for(let i=1; i<data.length; i++) {
    if(data[i][0] === slot) { sheet.getRange(i+1, 2).setValue(url); break; }
  }
  return true;
}

function saveKegiatan(slot, url, ket) {
  if (!slot) return false;
  const sheet = getSheet('Data_Kegiatan');
  const data = sheet.getDataRange().getValues();
  for(let i=1; i<data.length; i++) {
    if(data[i][0] === slot) {
      sheet.getRange(i+1, 2).setValue(url);
      sheet.getRange(i+1, 3).setValue(ket);
      break;
    }
  }
  return true;
}

function saveBerita(d) {
  // Guard check: menghindari error jika fungsi ini di-klik "Run" manual dari editor Apps Script
  if (!d) return { success: false, message: 'Data tidak ditemukan.' }; 
  
  const sheet = getSheet('Data_Berita');
  const id = "BRT-" + new Date().getTime();
  const tgl = Utilities.formatDate(new Date(), "Asia/Jakarta", "dd/MM/yyyy HH:mm");
  sheet.appendRow([id, tgl, d.judul || '', d.isi || '', d.url || '', d.penulis || '', "[]", "[]"]);
  return true;
}

function deleteBerita(id) {
  if (!id) return false;
  const sheet = getSheet('Data_Berita');
  const data = sheet.getDataRange().getValues();
  for(let i=1; i<data.length; i++) {
    if(data[i][0] === id) { sheet.deleteRow(i+1); break; }
  }
  return true;
}

function likeBerita(id, nik) {
  if (!id || !nik) return false;
  const sheet = getSheet('Data_Berita');
  const data = sheet.getDataRange().getValues();
  for(let i=1; i<data.length; i++) {
    if(data[i][0] === id) {
      let likes = data[i][6] ? JSON.parse(data[i][6]) : [];
      let index = likes.indexOf(nik);
      if(index > -1) { likes.splice(index, 1); } // Unlike
      else { likes.push(nik); } // Like
      sheet.getRange(i+1, 7).setValue(JSON.stringify(likes));
      break;
    }
  }
  return true;
}

function commentBerita(id, nik, nama, text) {
  if (!id || !nik || !text) return false;
  const sheet = getSheet('Data_Berita');
  const data = sheet.getDataRange().getValues();
  for(let i=1; i<data.length; i++) {
    if(data[i][0] === id) {
      let comments = data[i][7] ? JSON.parse(data[i][7]) : [];
      let waktu = Utilities.formatDate(new Date(), "Asia/Jakarta", "dd/MM/yy HH:mm");
      comments.push({ nik: nik, nama: nama, text: text, waktu: waktu });
      sheet.getRange(i+1, 8).setValue(JSON.stringify(comments));
      break;
    }
  }
  return true;
}


// ==================================================
// FUNGSI AUTENTIKASI (LOGIN & REGISTER)
// ==================================================

function login(nik, password) {
  if (!nik || !password) return { success: false, message: 'NIK dan Password wajib diisi!' };
  
  const sheet = getSheet('Data_Warga');
  const data = sheet.getDataRange().getValues();
  
  for (let i = 1; i < data.length; i++) {
    if (data[i][2].toString() === nik.toString() && data[i][18].toString() === password.toString()) {
      return { success: true, user: { nik: data[i][2], nama: data[i][3], nikKk: data[i][4], alamat: data[i][5], blok: data[i][6], hp: data[i][7], agama: data[i][14], status: data[i][12], role: data[i][19], foto: data[i][20] || '', linkKk: data[i][17] } };
    }
  }
  if(data.length === 1 && nik === "1234567890123456") return { success: false, message: "Aplikasi baru diinstall. Registrasi NIK Anda, lalu set Role menjadi Admin di Spreadsheet." };
  return { success: false, message: 'NIK atau Password salah!' };
}

function register(form, fileBase64, mimeType, filename) {
  if(!form) return { success: false, message: 'Data formulir kosong.' };
  
  const sheet = getSheet('Data_Warga');
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) { if (data[i][2].toString() === form.nik.toString()) return { success: false, message: 'NIK sudah terdaftar!' }; }
  
  try {
    let linkKk = form.existingLinkKk || '';
    if (fileBase64 && fileBase64.trim() !== '') {
      const file = DriveApp.getFolderById(DRIVE_FOLDER_ID).createFile(Utilities.newBlob(Utilities.base64Decode(fileBase64), mimeType, "KK_" + form.nik + "_" + filename));
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      linkKk = file.getUrl();
    }
    const role = data.length === 1 ? 'Admin' : 'Warga';
    sheet.appendRow(["W-" + new Date().getTime(), new Date(), form.nik, form.nama, form.nikKk, form.alamat, form.blok, form.hp, form.pendidikan, form.tempatLahir, form.tglLahir, form.umur, form.status, form.jk, form.agama, form.ketTinggal, form.map, linkKk, form.nik.toString().slice(-6), role, '']);
    return { success: true };
  } catch (e) { return { success: false, message: 'Gagal memproses: ' + e.toString() }; }
}

function getDashboardStats() {
  const data = getSheet('Data_Warga').getDataRange().getValues();
  let stats = { total: 0, kk: 0, tetap: 0, domisili: 0, pria: 0, wanita: 0, lansia: 0, anak: 0 };
  let kkSet = new Set();
  for (let i = 1; i < data.length; i++) {
    stats.total++; kkSet.add(data[i][4]);
    if (data[i][15] === 'Tetap') stats.tetap++; if (data[i][15] === 'Domisili / Kontrak') stats.domisili++;
    if (data[i][13] === 'Laki-laki') stats.pria++; if (data[i][13] === 'Perempuan') stats.wanita++;
    if (parseInt(data[i][11]) >= 60) stats.lansia++; if (parseInt(data[i][11]) <= 12) stats.anak++;
  }
  stats.kk = kkSet.size; return stats;
}

function getAllWarga() {
  const data = getSheet('Data_Warga').getDataRange().getDisplayValues();
  let result = [];
  for (let i = 1; i < data.length; i++) result.push({ nik: data[i][2], nama: data[i][3], nikKk: data[i][4], alamat: data[i][5], blok: data[i][6], hp: data[i][7], pendidikan: data[i][8], tempatLahir: data[i][9], tglLahir: data[i][10], umur: data[i][11], status: data[i][12], jk: data[i][13], agama: data[i][14], ketTinggal: data[i][15], map: data[i][16], linkKk: data[i][17] });
  return result;
}

function uploadProfilePic(b64, mime, nik) {
  if(!b64 || !nik) return null;
  const file = DriveApp.getFolderById(DRIVE_FOLDER_ID).createFile(Utilities.newBlob(Utilities.base64Decode(b64), mime, "Profil_" + nik));
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  const url = file.getUrl();
  const sheet = getSheet('Data_Warga'); const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) { if (data[i][2].toString() === nik.toString()) { sheet.getRange(i + 1, 21).setValue(url); break; } }
  return url;
}

function getChatData(type, n1, n2) {
  if(!type) return [];
  const data = getSheet(type === 'group' ? 'Chat_Group' : 'Chat_Personal').getDataRange().getDisplayValues();
  let r = [];
  for (let i = 1; i < data.length; i++) {
    if(type === 'group') r.push({ id: data[i][0], waktu: data[i][1], nik: data[i][2], nama: data[i][3], pesan: data[i][4] });
    else {
      let p1 = data[i][2].toString(), p2 = data[i][3].toString(), t1 = n1.toString(), t2 = n2.toString();
      if ((p1===t1 && p2===t2) || (p1===t2 && p2===t1)) r.push({ id: data[i][0], waktu: data[i][1], nikPengirim: p1, nikPenerima: p2, pesan: data[i][4] });
    }
  }
  return r;
}

function sendChat(d) {
  if(!d) return false;
  getSheet(d.type === 'group' ? 'Chat_Group' : 'Chat_Personal').appendRow(["MSG-" + new Date().getTime(), Utilities.formatDate(new Date(), "Asia/Jakarta", "dd/MM/yy HH:mm"), d.nikPengirim, d.type==='group'?d.namaPengirim:d.nikPenerima, d.pesan]);
  return true;
}

function deleteChatData(id, type) {
  if(!id || !type) return false;
  const s = getSheet(type === 'group' ? 'Chat_Group' : 'Chat_Personal'); const d = s.getDataRange().getValues();
  for (let i = 1; i < d.length; i++) if (d[i][0] === id) { s.deleteRow(i + 1); break; }
  return true;
}

function getInformasi() {
  const data = getSheet('Data_Informasi').getDataRange().getDisplayValues(); let r = [];
  for (let i = 1; i < data.length; i++) r.push({ id: data[i][0], waktu: data[i][1], judul: data[i][2], isi: data[i][3], penulis: data[i][4] });
  return r.reverse();
}

function tambahInformasi(d) { 
  if(!d) return false;
  getSheet('Data_Informasi').appendRow(["INF-" + new Date().getTime(), Utilities.formatDate(new Date(), "Asia/Jakarta", "dd/MM/yyyy HH:mm"), d.judul, d.isi, d.penulis]); 
  return true; 
}

function hapusInformasi(id) { 
  if(!id) return false;
  const s = getSheet('Data_Informasi'); const d = s.getDataRange().getValues(); 
  for (let i = 1; i < d.length; i++) if (d[i][0] === id) { s.deleteRow(i + 1); break; } return true; 
}

function ajukanSurat(f) { 
  if(!f) return false;
  getSheet('Data_Surat').appendRow(["SRT-" + new Date().getTime(), new Date(), f.nik, f.nama, f.jenis, f.ket, 'Pending', '']); 
  return true; 
}

function getRiwayatSurat() {
  const data = getSheet('Data_Surat').getDataRange().getDisplayValues(); let r = [];
  for (let i = 1; i < data.length; i++) r.push({ id: data[i][0], tgl: data[i][1], nik: data[i][2], nama: data[i][3], jenis: data[i][4], status: data[i][6], link: data[i][7] });
  return r.reverse(); 
}

function updateStatusSurat(id, st) {
  if(!id || !st) return false;
  const sheet = getSheet('Data_Surat'); const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === id) {
      sheet.getRange(i + 1, 7).setValue(st);
      if(st === 'Diterima') {
        const dW = getSheet('Data_Warga').getDataRange().getValues(); let det = {};
        for(let j = 1; j < dW.length; j++) {
            if(dW[j][2].toString() === data[i][2].toString()) {
                det = { tLahir: dW[j][9], tglL: dW[j][10] instanceof Date ? Utilities.formatDate(dW[j][10], "Asia/Jakarta", "dd MMMM yyyy") : dW[j][10], jk: dW[j][13], agm: dW[j][14], almt: dW[j][5] + " Blok " + dW[j][6] }; break;
            }
        }
        const bln = ["I", "II", "III", "IV", "V", "VI", "VII", "VIII", "IX", "X", "XI", "XII"][new Date().getMonth()];
        const url = generateSuratPDF({ noF: `${id.slice(-3)} / RT.44 / ${bln} / ${Utilities.formatDate(new Date(), "Asia/Jakarta", "yyyy")}`, tglP: Utilities.formatDate(new Date(), "Asia/Jakarta", "dd MMMM yyyy"), nik: data[i][2], nama: data[i][3], jns: data[i][4].toUpperCase(), ket: data[i][5], ...det });
        sheet.getRange(i + 1, 8).setValue(url);
      }
      break;
    }
  } return true;
}

function generateSuratPDF(d) {
  if(!d) return null;
  const html = `<html><head><style>@page{size:A4;margin:2.5cm;}body{font-family:'Times New Roman',Times,serif;font-size:12pt;line-height:1.5;}.kop{text-align:center;border-bottom:3px solid black;padding-bottom:5px;margin-bottom:30px;}.kop h4{margin:0;font-size:14pt;font-weight:normal;}.kop h2{margin:5px 0 0 0;font-size:16pt;font-weight:bold;}.jud{text-align:center;margin-bottom:30px;}.jud h3{margin:0;font-size:14pt;text-decoration:underline;font-weight:bold;}.jud p{margin:2px 0 0 0;}.tb{width:100%;margin-left:30px;margin-bottom:20px;}.tb td{padding:4px 0;vertical-align:top;}.cl{width:200px;}.cc{width:10px;}.ttd{float:right;width:250px;text-align:center;margin-top:50px;}.ttdn{font-weight:bold;text-decoration:underline;margin-top:80px;}</style></head><body><div class="kop"><h4>PEMERINTAH KOTA BENGKULU</h4><h4>KECAMATAN SELEBAR</h4><h4>KELURAHAN SUKARAMI</h4><h2>RUKUN TETANGGA (RT) 44 / RUKUN WARGA (RW) 09</h2></div><div class="jud"><h3>${d.jns}</h3><p>Nomor : ${d.noF}</p></div><p style="text-indent:40px;text-align:justify;">Yang bertanda tangan di bawah ini Ketua RT. 44 RW. 09 Kelurahan Sukarami, Kecamatan Selebar, Kota Bengkulu, menerangkan dengan sesungguhnya bahwa:</p><table class="tb"><tr><td class="cl">Nama Lengkap</td><td class="cc">:</td><td><strong>${d.nama}</strong></td></tr><tr><td class="cl">NIK</td><td class="cc">:</td><td>${d.nik}</td></tr><tr><td class="cl">Tempat, Tanggal Lahir</td><td class="cc">:</td><td>${d.tLahir}, ${d.tglL}</td></tr><tr><td class="cl">Jenis Kelamin</td><td class="cc">:</td><td>${d.jk}</td></tr><tr><td class="cl">Agama</td><td class="cc">:</td><td>${d.agm}</td></tr><tr><td class="cl">Alamat Lengkap</td><td class="cc">:</td><td>${d.almt}</td></tr><tr><td class="cl">Keperluan / Keterangan</td><td class="cc">:</td><td style="text-align:justify;">${d.ket}</td></tr></table><p style="text-indent:40px;text-align:justify;">Orang tersebut di atas adalah benar-benar warga RT. 44 RW. 09 Kelurahan Sukarami. Surat pengantar / keterangan ini diberikan kepada yang bersangkutan untuk dipergunakan sebagai mana mestinya.</p><p style="text-indent:40px;text-align:justify;">Demikian surat keterangan ini dibuat dengan sebenarnya agar dapat dipergunakan dengan penuh tanggung jawab.</p><div class="ttd"><p style="margin:0;">Bengkulu, ${d.tglP}</p><p style="margin:0;">Ketua RT. 44 RW. 09</p><div class="ttdn">SAFARI, M.Pd</div></div></body></html>`;
  const file = DriveApp.getFolderById(DRIVE_FOLDER_ID).createFile(Utilities.newBlob(html, MimeType.HTML).getAs(MimeType.PDF));
  file.setName("Surat_" + d.nama.replace(/\s+/g, '_') + ".pdf");
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return file.getUrl();
}