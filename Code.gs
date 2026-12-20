/**
 * WANDASARI - Dance Studio Management System
 * Backend Google Apps Script + Google Spreadsheet
 * Jalankan setupWandasari() satu kali dari editor Apps Script.
 */

const SHEETS = {
  SISWA: ["ID","Nama","TempatLahir","TanggalLahir","JenisKelamin","Tingkat","NoHPOrtu","TanggalGabung","Status","CreatedAt","UpdatedAt","KelasMahir"],
  TINGKAT: ["ID","Nama","SPP","Status"],
  ABSENSI: ["ID","Tanggal","SiswaID","Nama","Tingkat","Status","Waktu","Catatan"],
  PEMBAYARAN: ["ID","NoTransaksi","SiswaID","Nama","Tingkat","Bulan","Tahun","Nominal","TanggalBayar","Metode","Keterangan","CreatedAt"],
  PENILAIAN: ["ID","Tanggal","SiswaID","Nama","Tingkat","Aspek","Nilai","Predikat","Catatan","Periode"],
  PENGATURAN: ["Key","Value"],
  KEGIATAN: ["ID","NamaKegiatan","Tanggal","Tempat","Pemasukan","Pengeluaran","Anggaran","Saldo","Catatan","CreatedAt","UpdatedAt"],
  LOG_AKTIVITAS: ["Waktu","Aksi","Detail"]
};

const DEFAULT_SETTINGS = {
  NAMA_SANGGAR: "Sanggar Tari Wandasari",
  PENGELOLA: "Febrianti",
  SPP_DEFAULT: "150000",
  ADMIN_PIN: "123456",
  ADMIN2_PIN: "654321",
  ADMIN2_NAMA: "Admin 2"
};

function doGet() {
  return HtmlService.createHtmlOutputFromFile("index")
    .setTitle("WANDASARI | Dance Studio Management")
    .addMetaTag("viewport", "width=device-width, initial-scale=1");
}

function setupWandasari() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error("Buka Apps Script dari Google Spreadsheet terlebih dahulu.");
  PropertiesService.getScriptProperties().setProperty("SPREADSHEET_ID", ss.getId());

  Object.keys(SHEETS).forEach(name => {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    if (sh.getLastRow() === 0) {
      sh.getRange(1,1,1,SHEETS[name].length).setValues([SHEETS[name]]);
      sh.setFrozenRows(1);
      sh.getRange(1,1,1,SHEETS[name].length)
        .setBackground("#54243a").setFontColor("#ffffff").setFontWeight("bold");
      sh.autoResizeColumns(1, SHEETS[name].length);
    }
  });

  const settings = ss.getSheetByName("PENGATURAN");
  const existing = settings.getLastRow() > 1
    ? settings.getRange(2,1,settings.getLastRow()-1,2).getValues() : [];
  const keys = existing.map(r => String(r[0]));
  Object.keys(DEFAULT_SETTINGS).forEach(k => {
    if (!keys.includes(k)) settings.appendRow([k, DEFAULT_SETTINGS[k]]);
  });

  const levels = ss.getSheetByName("TINGKAT");
  if (levels.getLastRow() < 2) {
    levels.getRange(2,1,3,4).setValues([
      [uid_(),"Pemula",150000,"Aktif"],
      [uid_(),"Menengah",150000,"Aktif"],
      [uid_(),"Lanjutan",150000,"Aktif"]
    ]);
  }
  SpreadsheetApp.flush();
  return "Setup selesai. Spreadsheet siap digunakan.";
}

function getSS_() {
  const id = PropertiesService.getScriptProperties().getProperty("SPREADSHEET_ID");
  if (!id) throw new Error("Database belum disiapkan. Jalankan setupWandasari().");
  return SpreadsheetApp.openById(id);
}

// Mengambil sheet dengan aman. Jika sheet belum ada, buat beserta header-nya.
function ensureSheet_(sheetName) {
  const ss = getSS_();
  let sh = ss.getSheetByName(sheetName);
  if (!sh) sh = ss.insertSheet(sheetName);
  const headers = SHEETS[sheetName];
  if (headers && sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, headers.length)
      .setBackground("#54243a").setFontColor("#ffffff").setFontWeight("bold");
    sh.autoResizeColumns(1, headers.length);
  } else if (headers && sh.getLastRow() > 0) {
    // Tambahkan kolom baru di bagian paling kanan; data/kolom lama tidak dipindahkan.
    const existingHeaders = sh.getRange(1, 1, 1, Math.max(1, sh.getLastColumn())).getValues()[0].map(String);
    headers.forEach(header => {
      if (!existingHeaders.includes(header)) {
        const newCol = sh.getLastColumn() + 1;
        sh.getRange(1, newCol).setValue(header)
          .setBackground("#54243a").setFontColor("#ffffff").setFontWeight("bold");
      }
    });
  }
  return sh;
}
function uid_(){ return Utilities.getUuid(); }
function now_(){ return new Date(); }
function dateStr_(v) {
  if (!v) return "";
  const d = v instanceof Date ? v : new Date(v);
  return isNaN(d) ? String(v) : Utilities.formatDate(d, Session.getScriptTimeZone() || "Asia/Jakarta", "yyyy-MM-dd");
}
function rows_(sheetName) {
  const sh = ensureSheet_(sheetName);
  if (sh.getLastRow() < 2) return [];
  const vals = sh.getRange(2,1,sh.getLastRow()-1,sh.getLastColumn()).getValues();
  const headers = SHEETS[sheetName];
  return vals.filter(r => r.some(v => v !== "")).map(r => {
    const o = {};
    headers.forEach((h,i) => o[h] = r[i] instanceof Date ? dateStr_(r[i]) : r[i]);
    return o;
  });
}
function append_(name, obj) {
  const sh = ensureSheet_(name);
  sh.appendRow(SHEETS[name].map(h => obj[h] !== undefined ? obj[h] : ""));
}
function updateById_(name, id, obj) {
  const sh = ensureSheet_(name);
  if (sh.getLastRow() < 2) throw new Error("Data tidak ditemukan.");
  const data = sh.getRange(2,1,sh.getLastRow()-1,1).getValues();
  const idx = data.findIndex(r => String(r[0]) === String(id));
  if (idx < 0) throw new Error("Data tidak ditemukan.");
  const row = idx + 2;
  const old = sh.getRange(row,1,1,SHEETS[name].length).getValues()[0];
  const merged = {};
  SHEETS[name].forEach((h,i) => merged[h] = obj[h] !== undefined ? obj[h] : old[i]);
  sh.getRange(row,1,1,SHEETS[name].length).setValues([SHEETS[name].map(h => merged[h])]);
}
function deleteById_(name,id) {
  const sh = ensureSheet_(name);
  if (sh.getLastRow() < 2) return;
  const ids = sh.getRange(2,1,sh.getLastRow()-1,1).getValues();
  const idx = ids.findIndex(r => String(r[0]) === String(id));
  if (idx >= 0) sh.deleteRow(idx+2);
}
function setting_(key) {
  ensureSheet_("PENGATURAN");
  const s = rows_("PENGATURAN").find(r => r.Key === key);
  return s ? s.Value : "";
}
function log_(action,detail) { append_("LOG_AKTIVITAS",{Waktu:now_(),Aksi:action,Detail:detail}); }
function predikat_(n) { return n >= 90 ? "Sangat Baik" : n >= 80 ? "Baik" : n >= 70 ? "Cukup" : "Perlu Bimbingan"; }

function login(pin) {
  const p = String(pin || "");
  const p1 = String(setting_("ADMIN_PIN") || DEFAULT_SETTINGS.ADMIN_PIN);
  const p2 = String(setting_("ADMIN2_PIN") || DEFAULT_SETTINGS.ADMIN2_PIN);
  let role = "", nama = "";
  if (p === p1) { role = "admin1"; nama = setting_("PENGELOLA") || "Febrianti"; }
  else if (p === p2) { role = "admin2"; nama = setting_("ADMIN2_NAMA") || "Admin 2"; }
  else return {ok:false,message:"PIN tidak sesuai."};
  const token = Utilities.getUuid() + Utilities.getUuid();
  CacheService.getScriptCache().put("auth_"+token,JSON.stringify({role:role,nama:nama}),21600);
  return {ok:true,token:token,profile:{nama:setting_("NAMA_SANGGAR"),pengelola:nama,role:role}};
}
function auth_(token) {
  const raw = token && CacheService.getScriptCache().get("auth_"+token);
  if (!raw) throw new Error("Sesi berakhir. Silakan login kembali.");
  try { return JSON.parse(raw); } catch(e) { throw new Error("Sesi tidak valid. Silakan login kembali."); }
}
function requireAdmin1_(session, action) {
  const allowed = ["dashboard","getAll","saveAbsensi","savePembayaran","monthlyReport"];
  if (session.role !== "admin1" && !allowed.includes(action)) throw new Error("Akses ditolak. Menu ini hanya dapat dikelola Febrianti.");
}
function api(action, payload, token) {
  const session = auth_(token);
  requireAdmin1_(session, action);
  payload = payload || {};
  switch(action) {
    case "dashboard": return dashboard_();
    case "getAll": return {
      siswa: rows_("SISWA"), tingkat: rows_("TINGKAT"), absensi: rows_("ABSENSI"),
      pembayaran: rows_("PEMBAYARAN"), penilaian: session.role === "admin1" ? rows_("PENILAIAN") : [],
      kegiatan: session.role === "admin1" ? rows_("KEGIATAN") : [],
      settings: {nama:setting_("NAMA_SANGGAR"),pengelola:setting_("PENGELOLA"),spp:Number(setting_("SPP_DEFAULT")||150000),admin2Nama:setting_("ADMIN2_NAMA")}
    };
    case "saveSiswa": return saveSiswa_(payload);
    case "deleteSiswa": deleteById_("SISWA",payload.id); log_("Hapus siswa",payload.id); return true;
    case "saveTingkat": return saveTingkat_(payload);
    case "deleteTingkat": deleteById_("TINGKAT",payload.id); return true;
    case "saveAbsensi": return saveAbsensi_(payload);
    case "savePembayaran": return savePembayaran_(payload);
    case "savePenilaian": return savePenilaian_(payload);
    case "saveKegiatan": return saveKegiatan_(payload);
    case "deleteKegiatan": deleteById_("KEGIATAN",payload.id); log_("Hapus kegiatan",payload.id); return true;
    case "saveSettings": return saveSettings_(payload);
    case "monthlyReport": return monthlyReport_(payload);
    case "changePin": return changePin_(payload);
    default: throw new Error("Perintah tidak dikenal: "+action);
  }
}
function saveSiswa_(p) {
  if (!p.Nama || !p.Tingkat) throw new Error("Nama dan tingkat wajib diisi.");
  const obj = {
    ID:p.ID||uid_(),Nama:String(p.Nama).trim(),TempatLahir:p.TempatLahir||"",
    TanggalLahir:p.TanggalLahir||"",JenisKelamin:p.JenisKelamin||"",
    Tingkat:p.Tingkat,KelasMahir:p.KelasMahir||"",NoHPOrtu:p.NoHPOrtu||"",TanggalGabung:p.TanggalGabung||dateStr_(now_()),
    Status:p.Status||"Aktif",CreatedAt:p.CreatedAt||now_(),UpdatedAt:now_()
  };
  if (p.ID) updateById_("SISWA",p.ID,obj); else append_("SISWA",obj);
  log_(p.ID?"Ubah siswa":"Tambah siswa",obj.Nama); return obj;
}
function saveTingkat_(p) {
  if (!p.Nama) throw new Error("Nama tingkat wajib diisi.");
  const obj={ID:p.ID||uid_(),Nama:p.Nama,SPP:Number(p.SPP||setting_("SPP_DEFAULT")||150000),Status:p.Status||"Aktif"};
  if (p.ID) updateById_("TINGKAT",p.ID,obj); else append_("TINGKAT",obj);
  return obj;
}
function saveAbsensi_(p) {
  if (!p.Tanggal || !p.SiswaID || !p.Status) throw new Error("Tanggal, siswa, dan status wajib diisi.");
  const all=rows_("ABSENSI");
  const existing=all.find(x=>String(x.SiswaID)===String(p.SiswaID)&&dateStr_(x.Tanggal)===p.Tanggal);
  const obj={ID:existing?existing.ID:uid_(),Tanggal:p.Tanggal,SiswaID:p.SiswaID,Nama:p.Nama,Tingkat:p.Tingkat,Status:p.Status,Waktu:now_(),Catatan:p.Catatan||""};
  if(existing) updateById_("ABSENSI",existing.ID,obj); else append_("ABSENSI",obj);
  log_("Absensi",obj.Nama+" - "+obj.Status); return obj;
}
function savePembayaran_(p) {
  if(!p.SiswaID||!p.Bulan||!p.Tahun||!Number(p.Nominal)) throw new Error("Siswa, bulan, tahun, dan nominal wajib diisi.");
  const all=rows_("PEMBAYARAN");
  const duplicate=all.find(x=>String(x.SiswaID)===String(p.SiswaID)&&String(x.Bulan)===String(p.Bulan)&&String(x.Tahun)===String(p.Tahun));
  if(duplicate && duplicate.ID!==p.ID) throw new Error("SPP siswa untuk bulan tersebut sudah tercatat. Periksa riwayat pembayaran.");
  const obj={ID:p.ID||uid_(),NoTransaksi:p.NoTransaksi||("WD-"+Utilities.formatDate(now_(),"Asia/Jakarta","yyyyMMdd-HHmmss")),SiswaID:p.SiswaID,Nama:p.Nama,Tingkat:p.Tingkat,Bulan:p.Bulan,Tahun:Number(p.Tahun),Nominal:Number(p.Nominal),TanggalBayar:p.TanggalBayar||dateStr_(now_()),Metode:p.Metode||"Tunai",Keterangan:p.Keterangan||"",CreatedAt:now_()};
  if(p.ID) updateById_("PEMBAYARAN",p.ID,obj); else append_("PEMBAYARAN",obj);
  log_("Pembayaran SPP",obj.Nama+" - "+obj.Bulan+" "+obj.Tahun); return obj;
}
function saveKegiatan_(p) {
  if (!p.NamaKegiatan || !p.Tanggal) throw new Error("Nama kegiatan dan tanggal wajib diisi.");
  const pemasukan = Number(p.Pemasukan || 0), pengeluaran = Number(p.Pengeluaran || 0);
  const obj = {ID:p.ID||uid_(),NamaKegiatan:String(p.NamaKegiatan).trim(),Tanggal:p.Tanggal,Tempat:p.Tempat||"",Pemasukan:pemasukan,Pengeluaran:pengeluaran,Anggaran:Number(p.Anggaran||0),Saldo:pemasukan-pengeluaran,Catatan:p.Catatan||"",CreatedAt:p.CreatedAt||now_(),UpdatedAt:now_()};
  if (p.ID) updateById_("KEGIATAN",p.ID,obj); else append_("KEGIATAN",obj);
  log_(p.ID?"Ubah kegiatan":"Tambah kegiatan",obj.NamaKegiatan); return obj;
}
function savePenilaian_(p) {
  if(!p.SiswaID||!p.Aspek||p.Nilai==="") throw new Error("Siswa, aspek, dan nilai wajib diisi.");
  const nilai=Math.max(0,Math.min(100,Number(p.Nilai)));
  const obj={ID:p.ID||uid_(),Tanggal:p.Tanggal||dateStr_(now_()),SiswaID:p.SiswaID,Nama:p.Nama,Tingkat:p.Tingkat,Aspek:p.Aspek,Nilai:nilai,Predikat:predikat_(nilai),Catatan:p.Catatan||"",Periode:p.Periode||""};
  if(p.ID) updateById_("PENILAIAN",p.ID,obj); else append_("PENILAIAN",obj);
  log_("Penilaian",obj.Nama+" - "+obj.Aspek); return obj;
}
function saveSettings_(p) {
  if (p.ADMIN2_PIN !== undefined && String(p.ADMIN2_PIN).length < 6) throw new Error("PIN Admin 2 minimal 6 karakter.");
  const sh=ensureSheet_("PENGATURAN");
  Object.keys(p).forEach(k=>{
    const vals=sh.getLastRow()>1?sh.getRange(2,1,sh.getLastRow()-1,2).getValues():[];
    const i=vals.findIndex(r=>String(r[0])===k);
    if(i>=0) sh.getRange(i+2,2).setValue(p[k]); else sh.appendRow([k,p[k]]);
  });
  return true;
}
function changePin_(p) {
  if(String(p.oldPin)!==String(setting_("ADMIN_PIN"))) throw new Error("PIN lama salah.");
  if(String(p.newPin).length<6) throw new Error("PIN baru minimal 6 digit.");
  saveSettings_({ADMIN_PIN:String(p.newPin)}); return true;
}
function dashboard_() {
  const siswa=rows_("SISWA").filter(x=>x.Status==="Aktif");
  const abs=rows_("ABSENSI"), pay=rows_("PEMBAYARAN");
  const today=dateStr_(now_()), month=Utilities.formatDate(now_(),"Asia/Jakarta","M"), year=Utilities.formatDate(now_(),"Asia/Jakarta","yyyy");
  const hadir=abs.filter(x=>dateStr_(x.Tanggal)===today);
  const paid=pay.filter(x=>String(x.Bulan)===month&&String(x.Tahun)===year);
  return {
    totalSiswa:siswa.length,totalTingkat:rows_("TINGKAT").filter(x=>x.Status==="Aktif").length,
    hadirHariIni:hadir.filter(x=>x.Status==="Hadir").length,
    absensiHariIni:hadir.length, sppMasuk:paid.reduce((s,x)=>s+Number(x.Nominal||0),0),
    sppLunas:paid.length, sppBelum:Math.max(0,siswa.length-paid.length),
    siswaPerTingkat:rows_("TINGKAT").map(t=>({nama:t.Nama,jumlah:siswa.filter(s=>s.Tingkat===t.Nama).length}))
  };
}
function monthlyReport_(p) {
  const month=String(p.Bulan), year=String(p.Tahun), siswa=rows_("SISWA");
  const payments=rows_("PEMBAYARAN").filter(x=>String(x.Bulan)===month&&String(x.Tahun)===year);
  const attendance=rows_("ABSENSI").filter(x=>String(dateStr_(x.Tanggal)).slice(0,7)===year+"-"+month.padStart(2,"0"));
  const studentId=String(p.SiswaID||"");
  return {payments:studentId?payments.filter(x=>String(x.SiswaID)===studentId):payments,attendance:studentId?attendance.filter(x=>String(x.SiswaID)===studentId):attendance,students:studentId?siswa.filter(x=>String(x.ID)===studentId):siswa,month:month,year:year};
}


/** HTTP JSON endpoint for the GitHub Pages frontend via Cloudflare Worker. */
function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || "{}");
    const action = String(body.action || "");
    let result;
    if (action === "login") {
      result = login(body.payload && body.payload.pin);
    } else {
      result = api(action, body.payload || {}, body.token || "");
    }
    return ContentService.createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({__error: String(err && err.message || err)}))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
