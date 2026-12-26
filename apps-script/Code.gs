function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) || "";
  if (action === "getApplicationStatus") {
    return jsonResponse(getApplicationStatus(e.parameter.no_registrasi, e.parameter.kontak));
  }
  return jsonResponse({ success: true, message: "SIPETRA LANGKA API aktif." });
}

function doPost(e) {
  const payload = JSON.parse(e.postData.contents || "{}");
  if (payload.action === "submitApplication") {
    return jsonResponse(submitApplication(payload.data, payload.docs));
  }
  return jsonResponse({ success: false, message: "Action tidak dikenali." });
}

function submitApplication(data, docs) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("DATA_PERMOHONAN");
  const year = new Date().getFullYear();
  const seq = String(Math.max(sheet.getLastRow(), 1)).padStart(4, "0");
  const noReg = "RKL-DIY-" + year + "-" + seq;
  const now = new Date();

  sheet.appendRow([
    "PERM-" + Date.now(), noReg, data.tanggal_pengajuan || now,
    data.nama_lengkap, data.nik || "", data.instansi, data.status_pemohon,
    data.no_telepon, data.email, data.alamat, data.judul_koleksi,
    data.pengarang || "", data.tahun_terbit || "", data.no_panggil || "",
    data.jenis_koleksi, data.bagian_halaman, data.jumlah_halaman,
    data.tujuan_permohonan, data.deskripsi_kebutuhan, data.alasan_permohonan,
    data.rencana_penggunaan, "Menunggu Verifikasi",
    "Permohonan masuk melalui portal web.", now
  ]);

  return { success: true, no_registrasi: noReg };
}

function getApplicationStatus(noReg, kontak) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("DATA_PERMOHONAN");
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (String(r[1]).toUpperCase() === String(noReg || "").toUpperCase()) {
      const email = String(r[8]).toLowerCase();
      const telp = String(r[7]);
      const k = String(kontak || "").toLowerCase();
      if (email === k || telp === k) {
        return {
          success: true,
          data: {
            no_registrasi: r[1],
            tanggal_pengajuan: r[2],
            nama_lengkap: r[3],
            judul_koleksi: r[10],
            status_terkini: r[21],
            catatan_petugas: r[22]
          }
        };
      }
    }
  }
  return { success: false, message: "Data tidak ditemukan." };
}

function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
