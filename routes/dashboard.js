// ===================================================================
// ROUTER FINAL - DITATA ULANG & DIPERBAIKI (LENGKAP)
// FILE: routes/dashboard.js
// FITUR: LowDB, Multer, Target MP, Absensi Real-Time (JSON), Status Worker, CRUD Worker, Upload PDF
// ===================================================================

// ===================================================================
// DOMMatrix POLYFILL UNTUK PDF-PARSE (Jika diperlukan)
// ===================================================================
try {
    // Memastikan polyfill DOMMatrix dimuat untuk pdf-parse
    const DOMMatrixModule = require('dommatrix');
    let DOMMatrixConstructor = DOMMatrixModule.DOMMatrix || DOMMatrixModule;
    if (typeof DOMMatrixConstructor === 'function' && typeof global.DOMMatrix === 'undefined') {
        global.DOMMatrix = DOMMatrixConstructor;
    }
} catch (e) {
    // Ini hanya peringatan, aplikasi masih bisa berjalan
    console.warn("⚠️ Gagal memuat DOMMatrix polyfill. Ekstraksi PDF mungkin terpengaruh:", e.message);
}
// ===================================================================

const express = require('express');
const router = express.Router();
const path = require('path');
const fs = require('fs');
const multer = require('multer');
const xlsx = require('xlsx');
const pdf = require('pdf-parse'); // Diperlukan untuk ekstraksi PDF (meskipun tidak diimplementasikan penuh di sini)

// === LOWDB SETUP =========================================================
const { Low } = require('lowdb');
const { JSONFile } = require('lowdb/node');

// Memastikan database.json ada di root proyek
const defaultData = { workers: [], attendance: [], pdf_files: [], settings: { targetMp: 0 } };

const file = path.join(__dirname, '..', 'database.json');
const adapter = new JSONFile(file);
const db = new Low(adapter, defaultData);

async function initDB() {
    try {
        await db.read();
        // Memastikan struktur dasar ada jika database baru/kosong
        if (!db.data || !db.data.workers || !db.data.attendance || !db.data.pdf_files || !db.data.settings) {
            db.data = { ...defaultData, ...db.data };
        }
        db.data.settings.targetMp = db.data.settings.targetMp || 0;
        await db.write();
        console.log("✅ LowDB Database siap.");
    } catch (e) {
        console.error("❌ Gagal inisialisasi database (LowDB):", e.message);
    }
}
initDB();

// ===================================================================
// MULTER SETUP
// ===================================================================
const uploadDir = path.join(__dirname, '..', 'uploads');
if (!fs.existsSync(uploadDir)) fs.mkdirSync(uploadDir, { recursive: true });

// 1. Upload untuk Excel
const upload = multer({ dest: uploadDir });

// 2. Upload untuk PDF
const pdfDir = path.join(uploadDir, 'pdf');
if (!fs.existsSync(pdfDir)) fs.mkdirSync(pdfDir, { recursive: true });

const storagePDF = multer.diskStorage({
    destination: (req, file, cb) => cb(null, pdfDir),
    filename: (req, file, cb) => {
        const unique = Date.now() + "-" + Math.round(Math.random() * 1e9);
        // Menyimpan nama file asli untuk tampilan
        req.file.originalFilename = file.originalname; 
        cb(null, unique + path.extname(file.originalname));
    }
});

const uploadPDF = multer({
    storage: storagePDF,
    fileFilter: (req, file, cb) =>
        file.mimetype !== "application/pdf"
            ? cb(new Error("File harus PDF"), false)
            : cb(null, true),
    limits: { fileSize: 5 * 1024 * 1024 }
}).single('pdf_file');

// ===================================================================
// UTILITY FUNCTIONS
// ===================================================================
const getLocalDateString = (date = new Date()) => {
    const y = date.getFullYear();
    const m = String(date.getMonth() + 1).padStart(2, '0');
    const d = String(date.getDate()).padStart(2, '0');
    return `${y}-${m}-${d}`;
};

const getLocalTimeString = (date = new Date()) => {
    return date.toLocaleTimeString('id-ID', { hour: '2-digit', minute: '2-digit', second: '2-digit', hour12: false });
};

const sanitizeIdWFM = (id) => String(id || "").trim();
const sanitizeName = (name) => String(name || "").trim();
const sanitizePhone = (phone) => String(phone || "").trim().replace(/[^0-9]/g, '');

const safeUnlink = (filePath) => {
    if (fs.existsSync(filePath)) {
        try {
            fs.unlinkSync(filePath);
            return true;
        } catch (e) {
            console.error(`❌ Gagal menghapus file ${filePath}:`, e.message);
            return false;
        }
    }
    return false;
}

function getDaysInMonth(year, month) {
    return new Date(year, month + 1, 0).getDate();
}

function getFormattedDate(year, month, day) {
    const d = new Date(year, month, day);
    return getLocalDateString(d); 
}

/**
 * Menghitung metrik ringkasan kehadiran dan Target MP.
 */
const calculateSummaryMetrics = (dbData) => {
    const workers = dbData.workers;
    // Worker yang dihitung untuk absensi harian HANYA status Aktif
    const activeWorkers = workers.filter(w => (w.status || 'Aktif') === 'Aktif');
    
    const totalWorkers = workers.length;
    const totalActive = activeWorkers.length;
    const targetMp = dbData.settings?.targetMp || 0; 
    
    const statusCounts = {
        Aktif: totalActive,
        Freez: workers.filter(w => w.status === 'Freez').length,
        Takeout: workers.filter(w => w.status === 'Takeout').length,
    };

    const today = getLocalDateString(); 
    const absenHariIni = dbData.attendance.filter(a => {
        const worker = workers.find(w => w.id_wfm === a.workerId);
        return a.date === today && (worker && (worker.status || 'Aktif') === 'Aktif');
    }).length;

    const uniqueDates = new Set(dbData.attendance.map(a => a.date));
    const totalHariKerja = uniqueDates.size;
    
    let fulfillmentRate = 0;
    if (targetMp > 0) {
        fulfillmentRate = ((absenHariIni / targetMp) * 100).toFixed(1);
    } else if (absenHariIni > 0 && targetMp === 0) {
        // Jika tidak ada target tapi ada absen, asumsikan 100% dari target (utk display)
        fulfillmentRate = 100.0;
    } else {
        fulfillmentRate = 0;
    }
    
    // Cakupan worker aktif (berapa % dari total worker aktif yang dibutuhkan untuk memenuhi target)
    // Jika target > totalActive, maks 100%
    const coveragePercentage = totalActive > 0 && targetMp > 0
        ? Math.min(100, (totalActive / targetMp) * 100).toFixed(1)
        : (totalActive > 0 ? 100 : 0);
    
    return {
        absenHariIni,
        totalActive,
        totalWorkers,
        totalHariKerja,
        statusCounts,
        fulfillmentRate,
        targetMp,
        coveragePercentage
    };
};

/**
 * Mengambil dan memformat daftar absensi hari ini.
 */
const getTodayAttendanceList = (dbData) => {
    const today = getLocalDateString(); 
    const workers = dbData.workers;

    return dbData.attendance
        .filter(a => a.date === today)
        .map(a => {
            const w = workers.find(worker => a.workerId && worker.id_wfm === a.workerId);
            
            return {
                id_wfm: w ? w.id_wfm : a.workerId,
                name: w ? w.name : `(Worker ${a.workerId} Dihapus)`,
                phone_number: w ? w.phone_number : 'N/A', 
                status: w ? (w.status || 'Aktif') : 'N/A',
                timestamp: a.timestamp,
                time: a.timestamp
                    ? new Date(a.timestamp).toLocaleTimeString('id-ID', { hour: '2-digit', minute: '2-digit' })
                    : 'N/A'
            };
        })
        .sort((a, b) => new Date(a.timestamp) - new Date(b.timestamp)); // Urutkan berdasarkan waktu absen
};


// ===================================================================
// 1. ROUTE: DASHBOARD (GET /)
// ===================================================================
// (Kode route / sama, tidak perlu diulang)
router.get('/', async (req, res) => {
    const session = req.session || {};
    const notification_success = session.notification_success || null;
    const notification_error = session.notification_error || null;
    
    delete session.notification_success;
    delete session.notification_error;
    
    try {
        await db.read();

        const metrics = calculateSummaryMetrics(db.data);
        
        res.render('dashboard', {
            title: 'Dashboard Daily Worker',
            notification_success,
            notification_error,
            totalDailyWorker: metrics.totalWorkers,
            totalActive: metrics.totalActive,
            statusCounts: metrics.statusCounts,
            totalHariKerja: metrics.totalHariKerja,
            absenHariIni: metrics.absenHariIni,
            fulfillmentRate: metrics.fulfillmentRate,
            targetMp: metrics.targetMp,
            coveragePercentage: metrics.coveragePercentage
        });
    } catch (e) {
        console.error("Error di /:", e);
        res.status(500).send("Terjadi kesalahan server saat memuat Dashboard.");
    }
});

// ===================================================================
// 2. ROUTE: SETTINGS (TARGET MAN POWER)
// ===================================================================
// (Kode route settings sama, tidak perlu diulang)
router.post('/settings/target-mp', async (req, res) => {
    const session = req.session || {};
    const targetMp = parseInt(req.body.target_mp, 10);

    if (isNaN(targetMp) || targetMp < 0) {
        session.notification_error = "Target Man Power harus berupa angka positif.";
        return res.redirect("/dashboard");
    }

    try {
        await db.read();
        db.data.settings = db.data.settings || {};
        db.data.settings.targetMp = targetMp;
        await db.write();

        session.notification_success = `Target Man Power berhasil diatur menjadi ${targetMp} Worker.`;
        res.redirect("/dashboard");

    } catch (e) {
        console.error("Error saat set Target MP:", e);
        session.notification_error = "Terjadi kesalahan server saat menyimpan Target Man Power.";
        res.redirect("/dashboard");
    }
});

// ===================================================================
// 3. ROUTE: ABSEN (LIST EJS)
// ===================================================================
// (Kode route /absen sama, tidak perlu diulang)
router.get('/absen', async (req, res) => {
    const session = req.session || {};
    const notification_success = session.notification_success || '';
    const notification_error = session.notification_error || '';
    
    delete session.notification_success;
    delete session.notification_error;

    try {
        await db.read();
        const listAbsen = getTodayAttendanceList(db.data);

        res.render('absen', {
            title: "Detail Absensi",
            todayDate: new Date().toLocaleDateString('id-ID'),
            attendance: listAbsen,
            notification_success, 
            notification_error 
        });
    } catch (e) {
        console.error("Error di /absen:", e);
        res.status(500).send("Terjadi kesalahan server saat memuat Data Absensi.");
    }
});


// ===================================================================
// 4. ROUTE: ABSEN (LIST JSON) - Untuk Polling Realtime
// ===================================================================
// (Kode route /absen/list-json sama, tidak perlu diulang)
router.get('/absen/list-json', async (req, res) => {
    try {
        await db.read();
        const listAbsen = getTodayAttendanceList(db.data);
        res.json(listAbsen);
    } catch (e) {
        console.error("Error di /absen/list-json:", e);
        res.status(500).json({ success: false, message: "Gagal mengambil data absensi harian." });
    }
});


// ===================================================================
// 5. ROUTE: ABSENSI (POST) - AJAX POST
// ===================================================================
// (Kode route POST /absen sama, tidak perlu diulang)
router.post('/absen', async (req, res) => {
    const id = sanitizeIdWFM(req.body.worker_id);

    if (!id) {
        return res.status(400).json({ success: false, message: "ID Worker tidak boleh kosong." });
    }

    try {
        await db.read();

        const worker = db.data.workers.find(w => w.id_wfm === id);
        
        if (!worker) {
            return res.status(404).json({ success: false, message: `Worker dengan ID ${id} tidak terdaftar.` });
        }

        const workerStatus = worker.status || 'Aktif';
        if (workerStatus !== 'Aktif') {
             return res.status(403).json({ success: false, message: `Worker ${worker.name} (ID: ${id}) tidak dapat absen karena berstatus: ${workerStatus}.` });
        }

        const today = getLocalDateString();
        const existingAbsence = db.data.attendance.find(a => 
            a.workerId === id && a.date === today
        );

        if (existingAbsence) {
            return res.status(409).json({ success: false, message: `Worker ${worker.name} (ID: ${id}) sudah absen hari ini.` });
        }
        
        const now = new Date();
        db.data.attendance.push({
            workerId: id,
            date: today,
            timestamp: now.toISOString(),
            time: getLocalTimeString(now)
        });

        await db.write();

        return res.status(200).json({ 
            success: true, 
            message: `Absensi sukses! Worker ${worker.name} hadir pada pukul ${getLocalTimeString(now)}.` 
        });

    } catch (e) {
        console.error("Error saat Absensi:", e);
        return res.status(500).json({ success: false, message: "Terjadi kesalahan server saat mencatat absensi." });
    }
});


// ===================================================================
// 6. ROUTE: ABSENSI (DELETE) - AJAX DELETE
// ===================================================================
// (Kode route DELETE /absen/:workerId sama, tidak perlu diulang)
router.delete('/absen/:workerId', async (req, res) => {
    const workerId = sanitizeIdWFM(req.params.workerId);
    const today = getLocalDateString();

    if (!workerId) {
        return res.status(400).json({ success: false, message: "ID Worker tidak valid." });
    }

    try {
        await db.read();

        const initialLength = db.data.attendance.length;

        db.data.attendance = db.data.attendance.filter(a => 
            !(a.workerId === workerId && a.date === today)
        );

        const finalLength = db.data.attendance.length;

        if (initialLength === finalLength) {
             return res.status(404).json({ success: false, message: `Absensi Worker ID ${workerId} hari ini tidak ditemukan.` });
        }

        await db.write();
        
        return res.status(200).json({ success: true, message: `Absensi Worker ID ${workerId} berhasil dihapus.` });

    } catch (e) {
        console.error("Error saat menghapus Absensi:", e);
        return res.status(500).json({ success: false, message: "Terjadi kesalahan server saat menghapus absensi." });
    }
});


// ===================================================================
// 7. ROUTE: HARI KERJA (DETAIL)
// ===================================================================
// (Kode route /hari-kerja sama, tidak perlu diulang)
router.get('/hari-kerja', async (req, res) => {
    try {
        await db.read();
        
        const workers = db.data.workers.filter(w => (w.status || 'Aktif') === 'Aktif');
        const allAttendance = db.data.attendance;
        
        const now = new Date();
        const currentYear = now.getFullYear();
        const currentMonth = now.getMonth();
        const todayDay = now.getDate();
        const daysInMonth = getDaysInMonth(currentYear, currentMonth);

        const monthlyAttendance = allAttendance.filter(a => {
            const date = new Date(a.date);
            return date.getFullYear() === currentYear && date.getMonth() === currentMonth;
        });

        const attendanceData = workers.map(worker => {
            let totalPresent = 0;
            const dailyStatus = {};

            for (let day = 1; day <= daysInMonth; day++) {
                const dateStr = getFormattedDate(currentYear, currentMonth, day);
                
                if (day > todayDay) {
                    dailyStatus[dateStr] = 'N/A';
                    continue;
                }

                const isPresent = monthlyAttendance.some(a => a.workerId === worker.id_wfm && a.date === dateStr);
                
                dailyStatus[dateStr] = isPresent ? 'Hadir' : 'Absen';
                if (isPresent) {
                    totalPresent++;
                }
            }

            return {
                id_wfm: worker.id_wfm,
                name: worker.name,
                totalPresent,
                dailyStatus
            };
        });

        res.render('hari-kerja', {
            title: `Detail Hari Kerja Bulan ${now.toLocaleDateString('id-ID', { month: 'long', year: 'numeric' })}`,
            attendanceData,
            daysInMonth,
            todayDay,
            currentYear,
            currentMonth
        });

    } catch (e) {
        console.error("Error di /hari-kerja:", e);
        res.status(500).send("Terjadi kesalahan server saat memuat Detail Hari Kerja.");
    }
});

// ===================================================================
// 8. ROUTE: DATA WORKER (GET)
// ===================================================================
// (Kode route /data-worker sama, tidak perlu diulang)
router.get('/data-worker', async (req, res) => {
    const session = req.session || {};
    
    try {
        await db.read();
        
        const metrics = calculateSummaryMetrics(db.data);
        
        const data = {
            title: "Data Master Daily Worker",
            notification_error: session.notification_error || null,
            notification_success: session.notification_success || null,
            upload_results: session.upload_results || null,
            workers: db.data.workers,
            pdf_files: db.data.pdf_files,
            
            absenHariIni: metrics.absenHariIni,
            totalActive: metrics.totalActive,
            totalHariKerja: metrics.totalHariKerja,
            totalDailyWorker: metrics.totalWorkers,
            statusCounts: metrics.statusCounts,
            fulfillmentRate: metrics.fulfillmentRate,
            targetMp: metrics.targetMp,
            coveragePercentage: metrics.coveragePercentage
        };

        delete session.notification_error;
        delete session.notification_success;
        delete session.upload_results;

        res.render('data_worker', data);
    } catch (e) {
        console.error("Error di /data-worker:", e);
        res.status(500).send("Terjadi kesalahan server saat memuat Data Worker.");
    }
});

// ===================================================================
// 9. ROUTE: UPLOAD EXCEL (PERBAIKAN & PENYELESAIAN)
// ===================================================================
router.post('/data-worker/upload-excel', upload.single('excel_file'), async (req, res) => {
    const session = req.session || {};

    if (!req.file) {
        session.notification_error = "Tidak ada file Excel yang diupload.";
        return res.redirect("/dashboard/data-worker");
    }

    let uploadResults = { total: 0, added: 0, updated: 0, failed: 0 };
    let tempFilePath = req.file.path;
    let uploadDetails = [];

    try {
        const workbook = xlsx.readFile(tempFilePath);
        const sheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[sheetName];
        // Opsi raw: false untuk memastikan nilai tanggal/angka dikonversi (meski kita masih butuh sanitasi)
        const json = xlsx.utils.sheet_to_json(worksheet, { header: 1, raw: false });

        const headers = json[0] || [];
        const dataRows = json.slice(1);

        const idWfmIndex = headers.findIndex(h => /id\s?wfm/i.test(h));
        const nameIndex = headers.findIndex(h => /nama/i.test(h));
        const phoneIndex = headers.findIndex(h => /no\.?\s?hp/i.test(h));
        const statusIndex = headers.findIndex(h => /status/i.test(h));

        if (idWfmIndex === -1 || nameIndex === -1) {
            safeUnlink(tempFilePath);
            session.notification_error = "Format file Excel tidak valid. Pastikan kolom 'ID WFM' dan 'NAMA' ada.";
            return res.redirect("/dashboard/data-worker");
        }

        await db.read();
        let workers = db.data.workers;
        
        dataRows.forEach((row, index) => {
            uploadResults.total++;
            
            let id_wfm = sanitizeIdWFM(row[idWfmIndex]);
            let name = sanitizeName(row[nameIndex]);
            let phone_number = sanitizePhone(row[phoneIndex]);
            // Pastikan status hanya 'Aktif', 'Freez', atau 'Takeout'
            let status = sanitizeName(row[statusIndex] || 'Aktif');
            if (!['Aktif', 'Freez', 'Takeout'].includes(status)) {
                status = 'Aktif'; 
            }

            if (!id_wfm || !name) {
                uploadResults.failed++;
                uploadDetails.push(`Baris ${index + 2}: Gagal (ID atau Nama kosong).`);
                return;
            }

            const existingIndex = workers.findIndex(w => w.id_wfm === id_wfm);
            
            const newWorkerData = { id_wfm, name, phone_number, status };

            if (existingIndex !== -1) {
                // Update
                workers[existingIndex] = { ...workers[existingIndex], ...newWorkerData };
                uploadResults.updated++;
                uploadDetails.push(`Baris ${index + 2} (${id_wfm}): Diperbarui.`);
            } else {
                // Tambah baru
                workers.push(newWorkerData);
                uploadResults.added++;
                uploadDetails.push(`Baris ${index + 2} (${id_wfm}): Ditambahkan.`);
            }
        });

        db.data.workers = workers;
        await db.write();

        // Siapkan hasil untuk ditampilkan di EJS
        let summaryText = `Total Baris Diproses: **${uploadResults.total}**<br>`;
        summaryText += `Worker Baru Ditambahkan: **${uploadResults.added}**<br>`;
        summaryText += `Worker Diperbarui: **${uploadResults.updated}**<br>`;
        summaryText += `Baris Gagal: **${uploadResults.failed}**`;

        session.notification_success = `Import data Excel berhasil!`;
        session.upload_results = `${summaryText}<br><hr class="my-2">${uploadDetails.join('<br>')}`;

    } catch (e) {
        console.error("❌ Error saat memproses Excel:", e);
        session.notification_error = "Terjadi kesalahan saat memproses file Excel.";
        session.upload_results = `Kesalahan Teknis: ${e.message}`;
    } finally {
        safeUnlink(tempFilePath); // Selalu hapus file temporer
        res.redirect("/dashboard/data-worker");
    }
});

// ===================================================================
// 10. ROUTE: TAMBAH WORKER MANUAL (AJAX)
// ===================================================================
router.post('/data-worker/add', async (req, res) => {
    const id = sanitizeIdWFM(req.body.worker_id);
    const name = sanitizeName(req.body.worker_name);
    const status = sanitizeName(req.body.worker_status || 'Aktif');

    if (!id || !name) {
        return res.status(400).json({ success: false, message: "ID WFM dan Nama Worker wajib diisi." });
    }

    try {
        await db.read();
        
        if (db.data.workers.some(w => w.id_wfm === id)) {
            return res.status(409).json({ success: false, message: `Worker dengan ID WFM ${id} sudah terdaftar.` });
        }

        db.data.workers.push({
            id_wfm: id,
            name: name,
            phone_number: '', 
            status: ['Aktif', 'Freez', 'Takeout'].includes(status) ? status : 'Aktif',
            created_at: new Date().toISOString()
        });

        await db.write();
        
        return res.json({ success: true, message: `Worker ${name} (${id}) berhasil ditambahkan.` });

    } catch (e) {
        console.error("Error saat tambah worker:", e);
        return res.status(500).json({ success: false, message: "Terjadi kesalahan server saat menambah worker." });
    }
});

// ===================================================================
// 11. ROUTE: UPDATE WORKER DETAIL (AJAX)
// ===================================================================
router.post('/data-worker/update-detail', async (req, res) => {
    const { worker_id, name, phone_number, status } = req.body;
    const id = sanitizeIdWFM(worker_id);
    const newName = sanitizeName(name);
    const newPhone = sanitizePhone(phone_number);
    const newStatus = sanitizeName(status);

    if (!id || !newName) {
        return res.status(400).json({ success: false, message: "ID WFM dan Nama Worker wajib diisi." });
    }

    try {
        await db.read();
        
        const workerIndex = db.data.workers.findIndex(w => w.id_wfm === id);

        if (workerIndex === -1) {
            return res.status(404).json({ success: false, message: `Worker dengan ID WFM ${id} tidak ditemukan.` });
        }
        
        db.data.workers[workerIndex].name = newName;
        db.data.workers[workerIndex].phone_number = newPhone;
        db.data.workers[workerIndex].status = ['Aktif', 'Freez', 'Takeout'].includes(newStatus) ? newStatus : 'Aktif';

        await db.write();

        return res.json({ success: true, message: `Detail Worker ${newName} (${id}) berhasil diperbarui.` });

    } catch (e) {
        console.error("Error saat update worker:", e);
        return res.status(500).json({ success: false, message: "Terjadi kesalahan server saat update worker." });
    }
});

// ===================================================================
// 12. ROUTE: HAPUS WORKER (AJAX)
// ===================================================================
router.post('/data-worker/delete/:workerId', async (req, res) => {
    const id = sanitizeIdWFM(req.params.workerId);

    if (!id) {
        return res.status(400).json({ success: false, message: "ID WFM tidak valid." });
    }

    try {
        await db.read();
        
        const initialWorkerCount = db.data.workers.length;
        
        // 1. Hapus Worker
        db.data.workers = db.data.workers.filter(w => w.id_wfm !== id);
        
        // 2. Hapus data absensi terkait
        db.data.attendance = db.data.attendance.filter(a => a.workerId !== id);

        // 3. Hapus data PDF terkait (jika ada)
        const pdfsToDelete = db.data.pdf_files.filter(f => f.workerId === id);
        pdfsToDelete.forEach(pdfFile => {
            const filePath = path.join(pdfDir, pdfFile.filename);
            safeUnlink(filePath);
        });
        db.data.pdf_files = db.data.pdf_files.filter(f => f.workerId !== id);
        
        await db.write();

        if (db.data.workers.length === initialWorkerCount) {
             return res.status(404).json({ success: false, message: `Worker dengan ID WFM ${id} tidak ditemukan.` });
        }

        return res.json({ success: true, message: `Worker (${id}) dan semua data terkait berhasil dihapus.` });

    } catch (e) {
        console.error("Error saat hapus worker:", e);
        return res.status(500).json({ success: false, message: "Terjadi kesalahan server saat menghapus worker." });
    }
});


// ===================================================================
// 13. ROUTE: UPLOAD PDF BUKTI (CUTI/SAKIT/IZIN)
// ===================================================================
router.post('/data-worker/upload-pdf', (req, res) => {
    uploadPDF(req, res, async (err) => {
        const session = req.session || {};

        if (err instanceof multer.MulterError) {
            session.notification_error = `Gagal upload PDF: ${err.message}.`;
            return res.redirect("/dashboard/data-worker");
        } else if (err) {
            session.notification_error = `Gagal upload PDF: ${err.message}`;
            return res.redirect("/dashboard/data-worker");
        }

        if (!req.file) {
            session.notification_error = "Tidak ada file PDF yang diupload.";
            return res.redirect("/dashboard/data-worker");
        }
        
        const workerId = sanitizeIdWFM(req.body.worker_id_pdf);
        const reason = sanitizeName(req.body.reason || 'Lainnya');
        const tempFilePath = req.file.path;
        
        try {
            await db.read();
            const worker = db.data.workers.find(w => w.id_wfm === workerId);
            
            if (!worker) {
                safeUnlink(tempFilePath);
                session.notification_error = `Worker ID ${workerId} tidak terdaftar. Upload dibatalkan.`;
                return res.redirect("/dashboard/data-worker");
            }

            // Simpan metadata PDF
            db.data.pdf_files.push({
                id: Date.now().toString(), // ID unik untuk metadata
                workerId: workerId,
                workerName: worker.name,
                reason: reason,
                filename: req.file.filename,
                originalName: req.file.originalFilename,
                uploadDate: getLocalDateString(),
            });

            await db.write();
            
            session.notification_success = `File bukti (${reason}) untuk ${worker.name} (${workerId}) berhasil diupload.`;
            res.redirect("/dashboard/data-worker");

        } catch (e) {
            console.error("❌ Error saat menyimpan metadata PDF:", e);
            safeUnlink(tempFilePath);
            session.notification_error = "Terjadi kesalahan server saat menyimpan bukti PDF.";
            res.redirect("/dashboard/data-worker");
        }
    });
});

// ===================================================================
// 14. ROUTE: HAPUS PDF BUKTI
// ===================================================================
router.post('/data-worker/delete-pdf/:fileId', async (req, res) => {
    const fileId = req.params.fileId;
    const session = req.session || {};

    try {
        await db.read();
        
        const fileIndex = db.data.pdf_files.findIndex(f => f.id === fileId);

        if (fileIndex === -1) {
            session.notification_error = `Metadata file ID ${fileId} tidak ditemukan.`;
            return res.redirect("/dashboard/data-worker");
        }
        
        const fileMetadata = db.data.pdf_files[fileIndex];
        const filePath = path.join(pdfDir, fileMetadata.filename);
        
        // 1. Hapus file fisik
        const fileDeleted = safeUnlink(filePath);

        // 2. Hapus metadata dari database
        db.data.pdf_files.splice(fileIndex, 1);
        await db.write();

        session.notification_success = `File ${fileMetadata.originalName} berhasil dihapus.`;
        if (!fileDeleted) {
            session.notification_error = `Metadata dihapus, tetapi file fisik tidak ditemukan di server.`;
        }

        return res.redirect("/dashboard/data-worker");

    } catch (e) {
        console.error("Error saat hapus PDF:", e);
        session.notification_error = "Terjadi kesalahan server saat menghapus file PDF.";
        res.redirect("/dashboard/data-worker");
    }
});


// ===================================================================
// 15. ROUTE: STATIC FILE UPLOADS (Akses File PDF)
// ===================================================================
// Perlu di setup di index.js utama, tapi didefinisikan di sini sebagai pengingat.
// Di index.js: app.use('/uploads', express.static(path.join(__dirname, 'uploads')));
// Worker PDF bisa diakses melalui /uploads/pdf/:filename

// ===================================================================
// EXPORT ROUTER
// ===================================================================
module.exports = router;
