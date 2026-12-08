function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Express Clean Laundry')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// Fungsi untuk menyisipkan file Style.html ke dalam Index.html
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

// Mengambil daftar layanan dari sheet 'Layanan'
function getDaftarLayanan() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('Layanan');
    if (!sheet) return [];
    
    const data = sheet.getDataRange().getValues();
    const layanan = [];
    
    for (let i = 1; i < data.length; i++) {
      const namaPaket = data[i];
      const hargaPaket = data[i];
      if (namaPaket) {
        layanan.push({
          nama: String(namaPaket),
          harga: hargaPaket ? String(hargaPaket) : ''
        });
      }
    }
    return layanan;
  } catch (err) {
    return [];
  }
}

// Menyimpan pesanan baru ke sheet 'Pesanan'
function buatPesananLaundry(form) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName('Pesanan');
    
    if (!sheet) {
      sheet = ss.insertSheet('Pesanan');
      sheet.appendRow([
        'Kode Order', 'Waktu Order', 'Nama Pelanggan', 'No WhatsApp',
        'Alamat Jemput', 'Jadwal Jemput', 'Jenis Layanan',
        'Berat / Jumlah', 'Total Tagihan', 'Status Cucian', 'Catatan'
      ]);
    }
    
    const randomNum = Math.floor(1000 + Math.random() * 9000);
    const kodeOrder = 'LND-' + randomNum;
    const waktu = Utilities.formatDate(new Date(), "Asia/Jakarta", "dd/MM/yyyy HH:mm");
    const jadwalGabung = form.tanggal + ' (' + form.sesi + ')';
    const cleanWA = String(form.wa).replace(/[^0-9]/g, '');
    
    sheet.appendRow([
      kodeOrder,
      waktu,
      form.nama,
      "'" + cleanWA,
      form.alamat,
      jadwalGabung,
      form.layanan,
      'Menunggu Timbang',
      'Menunggu Timbang',
      'Menunggu Jemput',
      form.catatan || '-'
    ]);
    
    return {
      status: 'sukses',
      kode: kodeOrder,
      pesan: 'Booking berhasil! Kode Order Anda: ' + kodeOrder
    };
  } catch (err) {
    return { status: 'gagal', pesan: 'Error: ' + err.message };
  }
}

// Melacak status pesanan berdasarkan Kode Order atau No WhatsApp
function lacakPesanan(keyword) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('Pesanan');
    if (!sheet) return [];
    
    const data = sheet.getDataRange().getValues();
    const hasil = [];
    const kataKunci = String(keyword).trim().toUpperCase().replace(/[^A-Z0-9-]/g, '');
    
    for (let i = data.length - 1; i >= 1; i--) {
      const kodeStr = String(data[i] || '').toUpperCase();
      const waStr = String(data[i] || '').replace(/[^0-9]/g, '');
      
      if (kodeStr === kataKunci || (kataKunci.length >= 8 && waStr.includes(kataKunci))) {
        hasil.push({
          kode: String(data[i] || '-'),
          waktu: String(data[i] || '-'),
          nama: String(data[i] || '-'),
          layanan: String(data[i] || '-'),
          berat: String(data[i] || '-'),
          tagihan: String(data[i] || '-'),
          status: String(data[i] || '-')
        });
      }
    }
    return hasil;
  } catch (err) {
    return [];
  }
}
