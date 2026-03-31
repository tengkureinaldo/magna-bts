const express = require('express');
const cors = require('cors');
const mysql = require('mysql2');
const fs = require('fs'); // Modul untuk membaca file JSON
const multer = require('multer');

const app = express();
app.use(cors()); 
app.use(express.json());

// Konfigurasi Multer untuk menyimpan file sementara di memori RAM
const upload = multer({ storage: multer.memoryStorage() });

// Sambungan ke Database
const db = mysql.createConnection({
    host: 'bs8ofe1kpna0opso7ury-mysql.services.clever-cloud.com',
    port: 3306, // Sesuaikan jika XAMPP Anda menggunakan 3308
    user: 'uksjol2hl2axxv7i',
    password: 'fSmzl6Yeapxlzo11bck9',
    database: 'bs8ofe1kpna0opso7ury'
});

db.connect(err => {
    if (err) throw err;
    console.log('Berhasil terkoneksi ke MySQL Database!');
});

// Di bagian paling atas file, tambahkan pemanggilan library xlsx
const xlsx = require('xlsx'); 

// ==========================================
// 1. ENDPOINT UPLOAD EXCEL: TENDER BERJALAN
// ==========================================
app.post('/api/sync/ongoing', upload.single('fileExcel'), async (req, res) => {
    if (!req.file) return res.status(400).json({ error: "File tidak ditemukan!" });

    try {
        const promiseDb = db.promise();
        let totalInserted = 0, totalUpdated = 0;

        const workbook = xlsx.read(req.file.buffer, { type: 'buffer' });
        // Otomatis membaca Sheet pertama, tidak peduli apa namanya
        const sheet = workbook.Sheets[workbook.SheetNames[0]];
        const dataOngoing = xlsx.utils.sheet_to_json(sheet);

        for (const item of dataOngoing) {
            // Pastikan kolom nama_paket ada di excel
            if (!item.nama_paket) continue; 
            
            // --- TAMBAHAN BARU: Menangkap Satuan Kerja ---
            // Sistem akan mencari kolom bernama 'satuan_kerja', 'satker', atau 'SATKER'. 
            // Jika kosong/tidak ada, otomatis diisi tanda strip (-)
            const satkerExcel = item.satuan_kerja;

            const [rows] = await promiseDb.query('SELECT id FROM ongoing_tenders WHERE nama_tender = ?', [item.nama_paket]);
            
            if (rows.length > 0) {
                // UPDATE: Tambahkan satker=? ke query
                const [updateResult] = await promiseDb.query(
                    'UPDATE ongoing_tenders SET status = ?, tanggal_penawaran = ?, satker = ? WHERE id = ?',
                    [item.tahapan_saat_ini, item.jadwal_pelaksanaan, satkerExcel, rows[0].id]
                );
                totalUpdated += updateResult.changedRows;
            } else {
                // INSERT: Tambahkan satker ke dalam urutan kolom dan values
                await promiseDb.query(
                    'INSERT INTO ongoing_tenders (nama_tender, jenis_pengadaan, tanggal_penawaran, status, satker) VALUES (?, ?, ?, ?, ?)',
                    [item.nama_paket, item.kategori_pengadaan, item.jadwal_pelaksanaan, item.tahapan_saat_ini, satkerExcel]
                );
                totalInserted++;
            }
        }
        res.json({ message: `Upload Tender Berjalan Selesai!\n➕ ${totalInserted} Data Baru\n🔄 ${totalUpdated} Data Diperbarui` });
    } catch (error) {
        console.error(error);
        res.status(500).json({ error: "Gagal memproses file Excel Tender Berjalan." });
    }
});

// ==========================================
// 2. ENDPOINT UPLOAD EXCEL: TENDER SELESAI
// ==========================================
app.post('/api/sync/completed', upload.single('fileExcel'), async (req, res) => {
    if (!req.file) return res.status(400).json({ error: "File tidak ditemukan!" });

    try {
        const promiseDb = db.promise();
        let totalInserted = 0, totalUpdated = 0;

        const workbook = xlsx.read(req.file.buffer, { type: 'buffer' });
        const sheet = workbook.Sheets[workbook.SheetNames[0]];
        const dataCompleted = xlsx.utils.sheet_to_json(sheet);

        for (const item of dataCompleted) {
            // 1. KODE KEBAL PELURU: Bersihkan spasi dan ubah HANYA KUNCI-nya jadi huruf besar semua
            // Ini memastikan "Pagu ", "pagu", atau "PAGU" semuanya terbaca sebagai "PAGU"
            const cleanItem = {};
            for (let key in item) {
                cleanItem[key.trim().toUpperCase()] = item[key];
            }

            // 2. Pemetaan Data (Sekarang mencari dengan huruf besar semua)
            const npwp = cleanItem['NPWP'];
            const nama_tender = cleanItem['NAMA TENDER'];
            if (!nama_tender || !npwp) continue;

            const nama_vendor = cleanItem['NAMA VENDOR KEMENTAN'] || '-';
            const jenis_pengadaan = cleanItem['JENIS PENGADAAN'] || '-';
            
            // Logika Pemenang Tender
            let rawPemenang = cleanItem['PEMENANG TENDER'];
            let pemenang_tender = 'Kalah Tender'; 
            if (rawPemenang === true || String(rawPemenang).toUpperCase() === 'TRUE') {
                pemenang_tender = 'Menang Tender';
            }

            // Membaca Finansial
            // --- FUNGSI PEMBERSIH ANGKA (Hapus Rp, titik, koma, spasi) ---
            function parseRupiah(value) {
                if (!value || value === '-') return 0;
                // Buang semua karakter yang BUKAN angka 0-9
                const cleaned = String(value).replace(/[^0-9]/g, '');
                return cleaned ? parseInt(cleaned, 10) : 0;
            }

            // Membaca Finansial dengan Pembersih Angka (BIGINT Ready)
            const pagu = parseRupiah(cleanItem['PAGU']);
            const hps = parseRupiah(cleanItem['HPS']);
            const saldo = parseRupiah(cleanItem['SALDO']);
            const harga_kontrak = parseRupiah(cleanItem['HARGA KONTRAK']);
            const satker = cleanItem['SATKER'] || '-';
            const alamat = cleanItem['ALAMAT'] || '-';
            const kota = cleanItem['KOTA'] || cleanItem['Kota'] || cleanItem['kota'] || cleanItem['KOTA '] || cleanItem['Kota '] || '-';
            let cabang_pengelola = cleanItem['CABANG PENGELOLA'] || '-';

            // ==============================================================
            // 2. LOGIKA ANTI-BOCOR (DATA CLEANSING)
            // Jika saldo <= 0 (Belum Rekening), paksa nama cabang menjadi "-"
            // Ini akan menganulir kesalahan "drag-down" dari pembuat Excel
            // ==============================================================
            if (saldo <= 0) {
                cabang_pengelola = '-';
            }
            // --- LOGIKA BARU: BACA TRUE/FALSE DARI KOLOM "VENDOR KEMENTAN" ---
            let rawKementan = cleanItem['VENDOR KEMENTAN'];
            let kategori_vendor = 'Non Kementan'; // Nilai default jika FALSE atau kosong
            
            // Cek apakah nilainya boolean murni (true) ATAU teks ('TRUE')
            if (rawKementan === true || String(rawKementan).toUpperCase() === 'TRUE') {
                kategori_vendor = 'Kementan';
            }
            const tahun = cleanItem['TAHUN'] || new Date().getFullYear();
            // --- LOGIKA OTOMATIS: TIER, STATUS PAYROLL, & PROGRESS AKUISISI ---
            let status_payroll = (saldo > 0) ? 1 : 0;
            
            // LOGIKA BARU: Jika saldo > 0 otomatis "sudah diakuisisi", jika tidak maka "belum di akuisisi"
            // let progress_akuisisi = (saldo > 0) ? 'sudah diakuisisi' : 'belum di akuisisi';
            
            let tier = 'A'; // Default awal

            if (saldo <= 0) {
                tier = 'A';
            } else if (saldo <= 500000000) { 
                tier = 'B';
            } else {
                tier = 'C'; 
            }

            // 3. Cek & Update Master Tender (DENGAN KUNCI KOMBINASI TAHUN)
            let tenderId;
            // PERUBAHAN: Sekarang kita mengecek nama_tender DAN tahun sekaligus
            const [tenderRows] = await promiseDb.query(
                'SELECT id FROM tenders WHERE nama_tender = ? AND tahun = ?', 
                [nama_tender, tahun]
            );

            if (tenderRows.length > 0) {
                tenderId = tenderRows[0].id;
                
                // Jika sudah ada, cukup update nilai finansialnya saja (jika tidak kosong)
                if (pagu !== 0 || hps !== 0) {
                    await promiseDb.query(
                        'UPDATE tenders SET pagu=?, hps=?, satker=? WHERE id=?', 
                        [pagu, hps, satker, tenderId]
                    );
                }
            } else {
                // Jika namanya sama tapi TAHUNNYA BERBEDA, buat sebagai Tender Baru!
                const [insertTender] = await promiseDb.query(
                    'INSERT INTO tenders (nama_tender, jenis_pengadaan, tahun, pagu, hps, satker) VALUES (?, ?, ?, ?, ?, ?)',
                    [nama_tender, jenis_pengadaan, tahun, pagu, hps, satker]
                );
                tenderId = insertTender.insertId;
            }

            // 4. Cek & Update Data Vendor
            // PERUBAHAN 1: Tambahkan progress_akuisisi pada query SELECT
            const [vendorRows] = await promiseDb.query(
                'SELECT id, progress_akuisisi FROM vendors WHERE npwp = ? AND tender_id = ?', 
                [npwp, tenderId]
            );

            if (vendorRows.length > 0) {
                // PERUBAHAN 2: Logika Penurunan Bersyarat untuk Data Lama (Update)
                let current_progress = vendorRows[0].progress_akuisisi;
                let final_progress = current_progress;

                if (saldo > 0) {
                    final_progress = 'sudah diakuisisi';
                } else if (saldo <= 0 && current_progress === 'sudah diakuisisi') {
                    // Dana ditarik habis, turunkan status
                    final_progress = 'belum di akuisisi';
                }
                // Jika saldo 0 dan statusnya 'on progress', ia akan aman bertahan sebagai 'on progress'!

                const [updateResultVendor] = await promiseDb.query(
                    'UPDATE vendors SET nama_perusahaan=?, status_tender=?, alamat=?, kota=?, kategori_vendor=?, saldo=?, harga_kontrak=?, tier=?, status_payroll=?, progress_akuisisi=?, cabang_pengelola=? WHERE id=?',
                    [nama_vendor, pemenang_tender, alamat, kota, kategori_vendor, saldo, harga_kontrak, tier, status_payroll, final_progress, cabang_pengelola, vendorRows[0].id]
                );
                totalUpdated += updateResultVendor.changedRows;
            } else {
                // PERUBAHAN 3: Logika untuk Data Baru (Insert)
                let initial_progress = (saldo > 0) ? 'sudah diakuisisi' : 'belum di akuisisi';

                await promiseDb.query(
                    `INSERT INTO vendors 
                    (tender_id, nama_perusahaan, npwp, tier, status_payroll, status_tender, progress_akuisisi, cabang_pengelola, telepon, email, alamat, kota, kategori_vendor, saldo, harga_kontrak) 
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, '-', '-', ?, ?, ?, ?, ?)`,
                    [tenderId, nama_vendor, npwp, tier, status_payroll, pemenang_tender, initial_progress, cabang_pengelola, alamat, kota, kategori_vendor, saldo, harga_kontrak]
                );
                totalInserted++;
            }
        }
        res.json({ message: `Upload Data Selesai!\n➕ ${totalInserted} Data Baru\n🔄 ${totalUpdated} Data Diperbarui` });
    } catch (error) {
        console.error(error);
        res.status(500).json({ error: "Gagal memproses file Excel." });
    }
});

// ==========================================
// ENDPOINT GET: MENGAMBIL DATA VENDOR
// ==========================================
app.get('/api/vendors', (req, res) => {
    // HAPUS t.kota karena kota ada di tabel vendors (v.* sudah otomatis mengambilnya)
    const query = `
        SELECT v.*, 
               t.nama_tender, t.jenis_pengadaan, t.tahun, 
               t.pagu, t.hps, t.satker
        FROM vendors v 
        JOIN tenders t ON v.tender_id = t.id
    `;
    db.query(query, (err, results) => {
        if (err) return res.status(500).json({ error: err.message });
        res.json(results);
    });
});

// ==========================================
// ENDPOINT POST: TAMBAH DATA VENDOR MANUAL (TOLAK DUPLIKASI KETAT)
// ==========================================
app.post('/api/vendors', (req, res) => {
    // 1. Tangkap seluruh data dari form (KOTA ditambahkan)
    // Tangkap data dari form (KATEGORI ditambahkan)
    const { nama_tender, jenis_pengadaan, tahun, nama_perusahaan, npwp, status_payroll, progress_akuisisi, cabang_pengelola, telepon, email, alamat, kota, kategori_vendor, saldo, satker, harga_kontrak, pagu, hps } = req.body;
    
    // Bersihkan data
    const final_kategori = kategori_vendor ? kategori_vendor : 'Kementan';    
    // 2. Bersihkan Data Kosong & Ubah ke Angka (KOTA ditambahkan)
    const final_telepon = telepon ? telepon : '-';
    const final_email = email ? email : '-';
    const final_alamat = alamat ? alamat : '-';
    const final_kota = kota ? kota : '-'; 
    const final_satker = satker ? satker : '-';
    const final_cabang = cabang_pengelola ? cabang_pengelola : '-';
    
    const isPayroll = (status_payroll === "true" || status_payroll === true);
    const final_status_payroll = isPayroll ? 1 : 0;
    const saldoInt = isPayroll ? (parseInt(saldo) || 0) : 0; 
    const final_progress = isPayroll ? 'sudah diakuisisi' : (progress_akuisisi || 'belum di akuisisi');
    
    const kontrakInt = parseInt(harga_kontrak) || 0;
    const paguInt = parseInt(pagu) || 0;
    const hpsInt = parseInt(hps) || 0;

    let tier = 'A';
    if (saldoInt <= 0) tier = 'A';
    else if (saldoInt <= 1000000000) tier = 'B';
    else tier = 'C'; 

    // 3. Proses Database
    db.query('SELECT id FROM tenders WHERE nama_tender = ? AND tahun = ?', [nama_tender, tahun], (err, rows) => {
        if (err) return res.status(500).json({ error: err.message });

        if (rows.length > 0) {
            db.query('UPDATE tenders SET pagu=?, hps=?, satker=? WHERE id=?', [paguInt, hpsInt, final_satker, rows[0].id], () => {
                insertVendorManual(rows[0].id);
            });
        } else {
            db.query('INSERT INTO tenders (nama_tender, jenis_pengadaan, tahun, pagu, hps, satker) VALUES (?, ?, ?, ?, ?, ?)', 
            [nama_tender, jenis_pengadaan, tahun || 2026, paguInt, hpsInt, final_satker], (err2, result) => {
                if (err2) return res.status(500).json({ error: err2.message });
                insertVendorManual(result.insertId);
            });
        }
    });

    function insertVendorManual(tenderId) {
        db.query('SELECT id FROM vendors WHERE npwp = ? AND tender_id = ?', [npwp, tenderId], (errCheck, rowsCheck) => {
            if (errCheck) return res.status(500).json({ error: errCheck.message });

            if (rowsCheck.length > 0) {
                return res.status(409).json({ error: `\n\n⚠️ DATA GAGAL DITAMBAHKAN!\nPerusahaan dengan NPWP ${npwp} sudah terdaftar pada tender tersebut.\n\nSilakan gunakan fitur "Edit Data".` });
            } else {
                // KOTA & KATEGORI ditambahkan ke dalam Query INSERT
                db.query(
                    `INSERT INTO vendors 
                    (tender_id, nama_perusahaan, npwp, tier, status_payroll, status_tender, progress_akuisisi, cabang_pengelola, telepon, email, alamat, kota, kategori_vendor, saldo, harga_kontrak) 
                    VALUES (?, ?, ?, ?, ?, 'Pemenang Tender', ?, ?, ?, ?, ?, ?, ?, ?, ?)`,
                    [tenderId, nama_perusahaan, npwp, tier, final_status_payroll, final_progress, final_cabang, final_telepon, final_email, final_alamat, final_kota, final_kategori, saldoInt, kontrakInt],
                    (errInsert) => {
                        if (errInsert) return res.status(500).json({ error: errInsert.message });
                        res.json({ message: "Data vendor berhasil ditambahkan" });
                    }
                );
            }
        });
    }
});

// ==========================================
// ENDPOINT PUT: EDIT DATA VENDOR MANUAL
// ==========================================
app.put('/api/vendors/:id', (req, res) => {
    // 1. Tangkap data (cabang_pengelola sudah ada di sini)
    const { nama_tender, jenis_pengadaan, tahun, nama_perusahaan, npwp, status_payroll, progress_akuisisi, cabang_pengelola, telepon, email, alamat, kota, kategori_vendor, saldo, satker, harga_kontrak, pagu, hps } = req.body;
    
    // 2. Bersihkan Data 
    const final_kategori = kategori_vendor ? kategori_vendor : 'Kementan';    
    const final_telepon = telepon ? telepon : '-';
    const final_email = email ? email : '-';
    const final_alamat = alamat ? alamat : '-';
    const final_kota = kota ? kota : '-';
    const final_satker = satker ? satker : '-';
    
    // --- TAMBAHAN BARU: Pembersih data cabang ---
    const final_cabang = cabang_pengelola ? cabang_pengelola : '-';

    const isPayroll = (status_payroll === "true" || status_payroll === true);
    const final_status_payroll = isPayroll ? 1 : 0;
    const saldoInt = isPayroll ? (parseInt(saldo) || 0) : 0; 
    const final_progress = isPayroll ? 'sudah diakuisisi' : (progress_akuisisi || 'belum di akuisisi');
    
    const kontrakInt = parseInt(harga_kontrak) || 0;
    const paguInt = parseInt(pagu) || 0;
    const hpsInt = parseInt(hps) || 0;

    let tier = 'A';
    if (saldoInt <= 0) tier = 'A';
    else if (saldoInt <= 1000000000) tier = 'B';
    else tier = 'C'; 

    // 3. Update tabel Vendors (TAMBAHKAN cabang_pengelola=? dan final_cabang ke dalam array)
    db.query(
        `UPDATE vendors 
         SET nama_perusahaan=?, npwp=?, tier=?, status_payroll=?, progress_akuisisi=?, cabang_pengelola=?, telepon=?, email=?, alamat=?, kota=?, kategori_vendor=?, saldo=?, harga_kontrak=? 
         WHERE id=?`, 
        // PASTIKAN URUTAN ARRAY INI SAMA PERSIS DENGAN TANDA '?' DI ATAS
        [nama_perusahaan, npwp, tier, final_status_payroll, final_progress, final_cabang, final_telepon, final_email, final_alamat, final_kota, final_kategori, saldoInt, kontrakInt, req.params.id], 
        (err) => {
            if (err) return res.status(500).json({ error: err.message });
            
            // Update tabel Tenders dengan mencari tender_id yang terkait
            db.query(
                `UPDATE tenders SET pagu=?, hps=?, satker=? WHERE id=(SELECT tender_id FROM vendors WHERE id=?)`,
                [paguInt, hpsInt, final_satker, req.params.id], 
                (err2) => {
                    if (err2) return res.status(500).json({ error: err2.message });
                    res.json({ message: "Data perusahaan berhasil diperbarui!" });
                }
            );
        }
    );
});

app.delete('/api/vendors/:id', (req, res) => {
    db.query('DELETE FROM vendors WHERE id = ?', [req.params.id], (err) => {
        if (err) return res.status(500).json({ error: err.message });
        res.json({ message: "Berhasil dihapus" });
    });
});

// ==========================================
// ENDPOINT CRUD TENDER BERJALAN
// ==========================================
app.get('/api/ongoing-tenders', (req, res) => {
    db.query('SELECT * FROM ongoing_tenders ORDER BY id DESC', (err, results) => {
        if (err) return res.status(500).json({ error: err.message });
        res.json(results);
    });
});

app.post('/api/ongoing-tenders', (req, res) => {
    // Tambahkan satker di sini
    const { nama_tender, jenis_pengadaan, tanggal_penawaran, status, satker } = req.body;
    
    // Update query INSERT
    db.query('INSERT INTO ongoing_tenders (nama_tender, jenis_pengadaan, tanggal_penawaran, status, satker) VALUES (?, ?, ?, ?, ?)',
    [nama_tender, jenis_pengadaan, tanggal_penawaran, status, satker || '-'], (err, result) => {
        if (err) return res.status(500).json({ error: err.message });
        res.status(201).json({ message: "Berhasil", id: result.insertId });
    });
});

app.put('/api/ongoing-tenders/:id', (req, res) => {
    // Tambahkan satker di sini
    const { nama_tender, jenis_pengadaan, tanggal_penawaran, status, satker } = req.body;
    
    // Update query UPDATE
    db.query('UPDATE ongoing_tenders SET nama_tender=?, jenis_pengadaan=?, tanggal_penawaran=?, status=?, satker=? WHERE id=?',
    [nama_tender, jenis_pengadaan, tanggal_penawaran, status, satker || '-', req.params.id], (err) => {
        if (err) return res.status(500).json({ error: err.message });
        res.json({ message: "Berhasil diupdate" });
    });
});

app.delete('/api/ongoing-tenders/:id', (req, res) => {
    db.query('DELETE FROM ongoing_tenders WHERE id=?', [req.params.id], (err) => {
        if (err) return res.status(500).json({ error: err.message });
        res.json({ message: "Berhasil dihapus" });
    });
});

// ==========================================
// ENDPOINT: BUAT AKUN BARU (REGISTER)
// ==========================================
app.post('/api/register', (req, res) => {
    const { username, password, nama_cabang } = req.body;
    
    db.query('INSERT INTO users (username, password, nama_cabang) VALUES (?, ?, ?)', 
    [username, password, nama_cabang], (err, result) => {
        if (err) {
            // Jika username sudah ada di database
            if (err.code === 'ER_DUP_ENTRY') {
                return res.status(400).json({ success: false, message: "Username tersebut sudah dipakai!" });
            }
            return res.status(500).json({ success: false, message: "Gagal membuat akun: " + err.message });
        }
        res.json({ success: true, message: "Akun Cabang berhasil dibuat! Silakan Login." });
    });
});

// ==========================================
// ENDPOINT: MASUK (LOGIN)
// ==========================================
app.post('/api/login', (req, res) => {
    const { username, password } = req.body;
    
    // Cari user yang username dan password-nya cocok
    db.query('SELECT * FROM users WHERE username = ? AND password = ?', [username, password], (err, results) => {
        if (err) return res.status(500).json({ success: false, message: "Terjadi kesalahan server." });
        
        if (results.length > 0) {
            // Jika cocok, kirim data nama cabang ke frontend
            res.json({ 
                success: true, 
                user: { username: results[0].username, nama_cabang: results[0].nama_cabang } 
            });
        } else {
            // Jika tidak cocok
            res.status(401).json({ success: false, message: "Username atau Password salah!" });
        }
    });
});

// ==========================================
// ENDPOINT: RESET PASSWORD (LUPA PASSWORD)
// ==========================================
app.put('/api/reset-password', (req, res) => {
    const { username, newPassword } = req.body;
    
    // 1. Cek dulu apakah username-nya benar-benar ada di database
    db.query('SELECT * FROM users WHERE username = ?', [username], (err, results) => {
        if (err) return res.status(500).json({ success: false, message: "Terjadi kesalahan server." });
        
        if (results.length > 0) {
            // 2. Jika ada, timpa password lamanya dengan yang baru
            db.query('UPDATE users SET password = ? WHERE username = ?', [newPassword, username], (updateErr) => {
                if (updateErr) return res.status(500).json({ success: false, message: "Gagal mereset password." });
                res.json({ success: true, message: "Password berhasil diubah! Silakan login dengan password baru Anda." });
            });
        } else {
            // 3. Jika username tidak ditemukan
            res.status(404).json({ success: false, message: "Username tersebut tidak terdaftar di sistem!" });
        }
    });
});

// Konfigurasi Port Dinamis untuk Cloud
const PORT = process.env.PORT || 3000;
app.listen(PORT, () => {
    console.log(`API Server berjalan di port ${PORT}`);
});