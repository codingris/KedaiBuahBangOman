/**
 * ENGINE OTOMATISASI LAPORAN KEUANGAN KEDAI BUAH BANG OMAN
 * Otomatisasi Perapian Layout, Pewarnaan, dan Konfigurasi Kolom (Excel & PDF)
 */

// Fungsi Helper untuk format mata uang di dalam dokumen
function formatUangDokumen(angka) {
    return 'Rp ' + parseInt(angka).toLocaleString('id-ID');
}

// Fungsi Helper untuk mendapatkan cap waktu cetak
function getTimestampCetak() {
    return new Date().toLocaleDateString('id-ID', { 
        weekday: 'long', year: 'numeric', month: 'long', day: 'numeric' 
    }) + " - " + new Date().toLocaleTimeString('id-ID') + " WIB";
}

/**
 * 1. OTOMATISASI EKSPOR EXCEL (Auto-Layout & Structure)
 */
function eksporKeExcel() {
    let dataTerfilter = dapatkanDataTerfilter();
    if (dataTerfilter.length === 0) return alert("Tidak ada data transaksi untuk diekspor!");
    
    const stat = hitungStatistik(dataTerfilter);
    const akumItem = hitungAkumulasiItemTerjual(dataTerfilter);

    // Menyusun struktur data baris demi baris secara hierarkis
    let barisExcel = [
        ["LAPORAN KEUANGAN KEDAI BUAH BANG OMAN"],
        [`Periode Filter: ${filterWaktuAktif.toUpperCase()} | Dicetak Pada: ${getTimestampCetak()}`], 
        [],
        ["[BAGIAN 1: JURNAL TRANSAKSI KASIR HARI INI / BULAN INI]"],
        ["Tanggal Nota", "Hari", "Rincian Produk / Keterangan Beban", "Qty Keluar", "Satuan", "Vol Netto (Kg)", "Metode Pembayaran", "Omset Pemasukan (Rp)", "Harga Modal (Rp)", "Profit Bersih (Rp)"]
    ];

    // Otomatisasi penguraian item belanja
    dataTerfilter.forEach(t => {
        if (t.jenis === 'pemasukan' && t.itemsMeta && t.itemsMeta.length > 0) {
            t.itemsMeta.forEach(item => {
                let volKg = item.satuan === 'kg' ? item.qty : item.satuan === 'gram' ? (item.qty / 1000) : 0;
                barisExcel.push([
                    t.tanggalRaw, dapatkanNamaHari(t.tanggalRaw), item.nama, item.qty, item.satuan, volKg || "-", t.metode, item.subtotal, item.modalCalculated || 0, item.profitCalculated || 0
                ]);
            });
        } else {
            barisExcel.push([
                t.tanggalRaw, dapatkanNamaHari(t.tanggalRaw), `[Biaya Lainnya] ${t.keterangan}`, 1, "ops", "-", t.metode, 0, t.jumlah, -t.jumlah
            ]);
        }
    });

    barisExcel.push([], []);
    barisExcel.push(["[BAGIAN 2: AKUMULASI TOTAL KUANTITAS PRODUK TERJUAL]"]);
    barisExcel.push(["Nama Produk", "Total Volume Terjual (Nett)", "Satuan Ukur", "Total Perputaran Uang (Rp)"]);
    Object.keys(akumItem).forEach(nama => {
        let x = akumItem[nama];
        barisExcel.push([nama, x.qty, x.satuan, x.totalUang]);
    });

    barisExcel.push([], []);
    barisExcel.push(["[BAGIAN 3: RINGKASAN REKAPITULASI FINANSIAL MAKRO]"]);
    barisExcel.push(["Komponen Laporan Finansial", "Nilai Akumulasi Bersih (Rupiah)"]);
    barisExcel.push(["TOTAL PEMASUKAN KOTOR (OMSET)", stat.masuk]);
    barisExcel.push(["TOTAL PENGELUARAN (BIAYA LAINNYA)", stat.keluar]);
    barisExcel.push(["SALDO ARUS KAS (NETTO CASHFLOW)", stat.bersih]);
    barisExcel.push(["ESTIMASI UNTUNG BERSIH (PROFIT MURNI)", stat.untung]);

    barisExcel.push([], []);
    barisExcel.push(["[BAGIAN 4: RINCIAN ALOKASI SALDO PER METODE PEMBAYARAN]"]);
    barisExcel.push(["Nama Kantong / Metode Pembayaran", "Total Dana Masuk (Rp)", "Total Dana Keluar (Rp)", "Saldo Netto Sekarang (Rp)"]);
    
    METODE_LIST.forEach(m => {
        let mMasuk = stat.rekapMetode[m].masuk;
        let mKeluar = stat.rekapMetode[m].keluar;
        barisExcel.push([m, mMasuk, mKeluar, (mMasuk - mKeluar)]);
    });

    // Membuat Workbook dan Worksheet
    let wb = XLSX.utils.book_new();
    let ws = XLSX.utils.aoa_to_sheet(barisExcel);

    // OTOMATISASI PENYESUAIAN LEBAR KOLOM EXCEL (Auto-Fit Column Width)
    const lebarKolom = barisExcel.reduce((acc, row) => {
        row.forEach((cell, i) => {
            const cellLength = cell ? cell.toString().length : 10;
            acc[i] = Math.max(acc[i] || 10, cellLength + 3); // Beri padding 3 karakter agar tidak mepet
        });
        return acc;
    }, []);
    ws['!cols'] = lebarKolom.map(w => ({ wch: w }));

    XLSX.utils.book_append_sheet(wb, ws, "Rekap Laporan Terpadu");
    XLSX.writeFile(wb, `Laporan_Keuangan_Kedai_Bang_Oman_${filterWaktuAktif}.xlsx`);
}

/**
 * 2. OTOMATISASI EKSPOR PDF (Polished Table Layout & Typography)
 */
function eksporKePDF() {
    const { jsPDF } = window.jspdf;
    let doc = new jsPDF({ orientation: 'p', unit: 'mm', format: 'a4' });
    let dataTerfilter = dapatkanDataTerfilter();
    
    if (dataTerfilter.length === 0) return alert("Tidak ada data transaksi untuk diekspor!");
    
    const stat = hitungStatistik(dataTerfilter);
    const akumItem = hitungAkumulasiItemTerjual(dataTerfilter);

    // Desain Header Utama Dokumen
    doc.setFont("Helvetica", "bold"); 
    doc.setFontSize(16);
    doc.setTextColor(22, 163, 74); // Hijau Segar Identitas Kedai
    doc.text("KEDAI BUAH BANG OMAN", 14, 15);
    
    doc.setFontSize(11);
    doc.setTextColor(55, 65, 81); // Abu-abu gelap teks formal
    doc.text("Sistem POS Laporan Keuangan & Akumulasi Kuantitas Barang", 14, 21);
    
    doc.setFont("Helvetica", "normal"); 
    doc.setFontSize(8.5);
    doc.setTextColor(107, 114, 128);
    doc.text(`Filter Waktu: ${filterWaktuAktif.toUpperCase()} | Waktu Cetak Dokumen: ${getTimestampCetak()}`, 14, 26);
    
    // Garis Pembatas Header Dinamis
    doc.setDrawColor(229, 231, 235);
    doc.line(14, 29, 196, 29);

    // --- TABEL 1: JURNAL TRANSAKSI KASIR DETAIL ---
    doc.setFont("Helvetica", "bold"); doc.setFontSize(10); doc.setTextColor(31, 41, 55);
    doc.text("1. RINCIAN JURNAL ITEM TRANSAKSI KASIR", 14, 35);
    
    let bodyTabel1 = [];
    dataTerfilter.forEach(t => {
        if (t.jenis === 'pemasukan' && t.itemsMeta && t.itemsMeta.length > 0) {
            t.itemsMeta.forEach(item => {
                let kgVolume = item.satuan === 'kg' ? `${item.qty} kg` : item.satuan === 'gram' ? `${item.qty / 1000} kg` : "-";
                bodyTabel1.push([
                    t.tanggalRaw, item.nama, `${item.qty} ${item.satuan}`, kgVolume, t.metode, formatUangDokumen(item.subtotal), formatUangDokumen(item.profitCalculated || 0)
                ]);
            });
        } else {
            bodyTabel1.push([
                t.tanggalRaw, `[Biaya Lainnya] ${t.keterangan}`, "1 ops", "-", t.metode, `-${formatUangDokumen(t.jumlah)}`, `-${formatUangDokumen(t.jumlah)}`
            ]);
        }
    });

    doc.autoTable({
        head: [["Tanggal", "Nama Barang / Deskripsi", "Vol Transaksi", "Rincian (Kg)", "Metode POS", "Total Nominal", "Untung Bersih"]], 
        body: bodyTabel1, 
        startY: 38, 
        headStyles: { fillColor: [22, 163, 74], fontSize: 8.5, fontStyle: 'bold' }, 
        theme: 'striped', 
        styles: { fontSize: 8, cellPadding: 2 }
    });

    let targetY = doc.lastAutoTable.finalY + 10;

    // --- TABEL 2: AKUMULASI PRODUK TERJUAL ---
    doc.setFont("Helvetica", "bold"); doc.setFontSize(10);
    doc.text("2. AKUMULASI QUANTITY BARANG TERJUAL (PRODUKTIVITAS STOK)", 14, targetY);
    
    let bodyTabelAkumItem = [];
    Object.keys(akumItem).forEach(nama => {
        let x = akumItem[nama];
        bodyTabelAkumItem.push([nama, `${x.qty} ${x.satuan}`, formatUangDokumen(x.totalUang)]);
    });

    doc.autoTable({
        head: [["Nama Produk", "Total Volume Terjual (Akumulasi)", "Total Omset Putaran Uang"]],
        body: bodyTabelAkumItem, 
        startY: targetY + 3, 
        headStyles: { fillColor: [79, 70, 229], fontSize: 8.5 }, // Ungu formal
        theme: 'grid', 
        styles: { fontSize: 8, cellPadding: 2 }
    });

    targetY = doc.lastAutoTable.finalY + 10;

    // --- TABEL 3 & 4: RINGKASAN FINANSIAL & METODE METODE PEMBAYARAN PARALEL ---
    doc.setFont("Helvetica", "bold"); doc.setFontSize(10);
    doc.text("3. REKAPITULASI KEUANGAN MAKRO & KANTONG DANA", 14, targetY);
    
    let bodyTabel2 = [
        ["TOTAL PEMASUKAN KOTOR (OMSET KASIR)", formatUangDokumen(stat.masuk)],
        ["TOTAL PENGELUARAN (BIAYA LAINNYA)", formatUangDokumen(stat.keluar)],
        ["KAS BERSIH NETTO KEDAI (CASHFLOW)", formatUangDokumen(stat.bersih)],
        ["ESTIMASI UNTUNG BERSIH BERJALAN", formatUangDokumen(stat.untung)]
    ];

    doc.autoTable({
        head: [["Komponen Utama Keuangan", "Nominal Akhir Jurnal"]], 
        body: bodyTabel2, 
        startY: targetY + 3, 
        headStyles: { fillColor: [29, 78, 216], fontSize: 8.5 }, // Biru Navy
        theme: 'grid', 
        styles: { fontSize: 8, cellPadding: 2.5 }
    });

    targetY = doc.lastAutoTable.finalY + 6;

    let bodyTabel3 = [];
    METODE_LIST.forEach(m => {
        let mMasuk = stat.rekapMetode[m].masuk;
        let mKeluar = stat.rekapMetode[m].keluar;
        bodyTabel3.push([m, formatUangDokumen(mMasuk), formatUangDokumen(mKeluar), formatUangDokumen(mMasuk - mKeluar)]);
    });

    doc.autoTable({
        head: [["Metode Pembayaran", "Total Uang Masuk", "Total Uang Keluar", "Saldo Netto"]],
        body: bodyTabel3, 
        startY: targetY, 
        headStyles: { fillColor: [217, 119, 6], fontSize: 8.5 }, // Amber / Orange
        theme: 'striped', 
        styles: { fontSize: 8, cellPadding: 2 }
    });

    // Menghasilkan File PDF rapi untuk diunduh langsung
    doc.save(`Laporan_Keuangan_Kedai_Bang_Oman_${filterWaktuAktif}.pdf`);
}