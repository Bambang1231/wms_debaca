// ===================================================================
// ROUTER FINAL LENGKAP - FIX NAMA VARIABEL NOTIFIKASI & SANITASI
// FILE: routes/dashboard.js
// ===================================================================
const express = require('express');
const router = express.Router();
const path = require('path');
const fs = require('fs');
const multer = require('multer');
const xlsx = require('xlsx');

// === LOWDB SETUP ===================================================
const { Low } = require('lowdb');
const { JSONFile } = require('lowdb/node');

const defaultData = {
    workers: [],
    attendance: [],
    pdf_files: []
};

// Menentukan lokasi database
const file = path.join(__dirname, '..', 'database.json');
const adapter = new JSONFile(file);
const db = new Low(adapter, defaultData);

// INITIALISASI DATABASE
async function initDB() {
    await db.read();
    if (!db.data) db.data = defaultData;

    // Memastikan array ada dan sudah terisi default jika kosong
    if (!Array.isArray(db.data.pdf_files)) db.data.pdf_files = [];
    if (!Array.isArray(db.data.workers)) db.data.workers = [];
    if (!Array.isArray(db.data.attendance)) db.data.attendance = [];

    await db.write();
}
initDB();

// === UTILITY FUNGSI SANITASI =======================================
const getToday = () => new Date().toISOString().split("T")[0];
// Fungsi Sanitasi
const sanitizeIdWFM = (id) => String(id || "").trim();
const sanitizeName = (name) => String(name || "").trim();
const sanitizePhone = (phone) => String(phone || "").trim().replace(/[^0-9]/g, '');

// === MULTER SETUP (EXCEL/TEMP) =====================================
const uploadDir = path.join(__dirname, '..', 'uploads');
if (!fs.existsSync(uploadDir)) fs.mkdirSync(uploadDir);

// Multer untuk file Excel
const upload = multer({ dest: uploadDir });

// === MULTER PDF SETUP ==============================================
const pdfDir = path.join(uploadDir, 'pdf');
if (!fs.existsSync(pdfDir)) fs.mkdirSync(pdfDir);

const storagePDF = multer.diskStorage({
    destination: (req, file, cb) => cb(null, pdfDir),
    filename: (req, file, cb) => {
        const unique = Date.now() + "-" + Math.round(Math.random() * 1e9);
        cb(null, unique + path.extname(file.originalname));
    }
});
const uploadPDF = multer({
    storage: storagePDF,
    fileFilter: (req, file, cb) => {
        if (file.mimetype !== "application/pdf") {
            // Memberi tahu Multer bahwa ada error dan menghentikan upload
            cb(new Error("File harus PDF"), false); 
        } else {
            cb(null, true);
        }
    },
    limits: { fileSize: 5 * 1024 * 1024 } // Batasan ukuran file 5MB (opsional)
});

// ===================================================================
// ROUTE: DASHBOARD
// ===================================================================
router.get('/', async (req, res) => {
    await db.read();

    const totalWorkers = db.data.workers.length; 
    const today = getToday(); 
    const absenHariIni = db.data.attendance.filter(a => a.date === today).length; 
    
    res.render('dashboard', { 
        title: 'Dashboard Daily Worker', 
        totalDailyWorker: totalWorkers, 
        totalHariKerja: 18, 
        absenHariIni, 
        persenHadir: totalWorkers > 0 ? ((absenHariIni / totalWorkers) * 100).toFixed(1) : 0 
    }); 
});

// ===================================================================
// ROUTE: ABSEN
// ===================================================================
router.get('/absen', async (req, res) => {
    await db.read();

    const today = getToday(); 
    const session = req.session || {}; 
    const message = session.absen_message || ''; 
    const type = session.absen_type || ''; 
    
    delete session.absen_message; 
    delete session.absen_type; 
    
    const listAbsen = db.data.attendance
        .filter(a => a.date === today)
        .map(a => { 
            const w = db.data.workers.find(w => w.id_wfm === a.workerId); 
            return { 
                id_wfm: a.workerId, 
                // Menggunakan nama Worker jika ditemukan, jika tidak, tampilkan ID dengan label
                name: w ? w.name : `(ID: ${a.workerId})`, 
                time: a.timestamp ? new Date(a.timestamp).toLocaleTimeString('id-ID', { hour: '2-digit', minute: '2-digit' }) : 'N/A'
            }; 
        }); 
        
    res.render('absen', { 
        title: "Detail Absensi", 
        todayDate: today, 
        attendance: listAbsen, 
        message, 
        type 
    }); 
});

// ===================================================================
// ROUTE: DATA WORKER (GET) - FIX NAMA VARIABEL
// ===================================================================
router.get('/data-worker', async (req, res) => {
    await db.read();
    const session = req.session || {};

    res.render('data_worker', { 
        title: "Data Master Daily Worker", 
        workers: db.data.workers, 
        // FIX: Menggunakan nama variabel yang SINKRON dengan EJS
        notification_error: session.notification_error || null, 
        notification_success: session.notification_success || null, 
        upload_results: session.upload_results || null 
    }); 
    
    // RESET SESSION SETELAH RENDER
    delete session.notification_error; 
    delete session.notification_success; 
    delete session.upload_results; 
});

// ===================================================================
// ROUTE: UPLOAD EXCEL
// ===================================================================
router.post('/data-worker/upload-excel', upload.single('excel_file'), async (req, res) => {
    const session = req.session || {};

    if (!req.file) { 
        session.notification_error = "Tidak ada file Excel yang diupload."; 
        return res.redirect("/dashboard/data-worker"); 
    } 
    
    const filePath = req.file.path; 
    
    try { 
        const workbook = xlsx.readFile(filePath); 
        const sheet = workbook.SheetNames[0]; 
        const rows = xlsx.utils.sheet_to_json(workbook.Sheets[sheet]); 
        
        await db.read(); 
        let added = 0, duplicate = 0, failed = []; 
        
        rows.forEach((row, i) => { 
            // Menggunakan Sanitasi
            const id_wfm = sanitizeIdWFM(row["ID WFM.1"]); 
            const nama = sanitizeName(row["Nama Lengkap Karyawan"]);
            const hp = sanitizePhone(row["NOMOR HP"]); 

            if (!id_wfm || !nama) { 
                failed.push(`Baris ${i + 2}: ID WFM / Nama kosong`); 
                return; 
            } 
            
            const exists = db.data.workers.some(w => w.id_wfm === id_wfm); 
            
            if (exists) { 
                duplicate++; 
            } else { 
                db.data.workers.push({ 
                    id_wfm, 
                    name: nama, 
                    phone_number: hp 
                }); 
                added++; 
            } 
        }); 
        
        await db.write(); 
        fs.unlinkSync(filePath); 
        
        session.upload_results = `
            Import selesai!<br>
            Worker baru: <b>${added}</b><br>
            Duplikat: <b>${duplicate}</b>
            ${failed.length ? "<br>Gagal diproses (" + failed.length + " baris):<ul><li>" + failed.join("</li><li>") + "</li></ul>" : ""}
        `;

        return res.redirect("/dashboard/data-worker"); 

    } catch (err) { 
        console.error("Excel Upload Error:", err);
        session.notification_error = `Gagal memproses file Excel. Pastikan format kolom (ID WFM.1, Nama Lengkap Karyawan, NOMOR HP) benar. Error: ${err.message}`; 
        if (fs.existsSync(filePath)) fs.unlinkSync(filePath); 
        return res.redirect("/dashboard/data-worker"); 
    } 
});

// ===================================================================
// ROUTE: ABSENSI
// ===================================================================
router.post('/absen', async (req, res) => {
    // Menggunakan Sanitasi
    const id = sanitizeIdWFM(req.body.worker_id);
    const session = req.session || {};

    if (!id) { 
        session.absen_message = "ID Worker tidak boleh kosong."; 
        session.absen_type = "error"; 
        return res.redirect("/dashboard/absen"); 
    } 
    
    await db.read(); 
    
    const worker = db.data.workers.find(w => w.id_wfm === id);
    if (!worker) { 
        session.absen_message = `ID WFM '${id}' tidak terdaftar.`; 
        session.absen_type = "error"; 
        return res.redirect("/dashboard/absen"); 
    } 
    
    const today = getToday(); 
    const already = db.data.attendance.some(a => a.workerId === id && a.date === today); 
    
    if (already) { 
        const lastAbsen = db.data.attendance.find(a => a.workerId === id && a.date === today);
        const absenTime = new Date(lastAbsen.timestamp).toLocaleTimeString('id-ID', { hour: '2-digit', minute: '2-digit' });
        
        session.absen_message = `Worker ${worker.name} (${id}) sudah absen hari ini pada pukul ${absenTime}.`;
        session.absen_type = "error"; 
        return res.redirect("/dashboard/absen"); 
    } 
    
    db.data.attendance.push({ 
        workerId: id, 
        date: today, 
        timestamp: new Date().toISOString() 
    }); 
    
    await db.write(); 
    
    session.absen_message = `Absen Sukses! Selamat datang, ${worker.name}.`;
    session.absen_type = "success"; 
    
    return res.redirect("/dashboard/absen"); 
});

// ===================================================================
// ROUTE: CREATE WORKER
// ===================================================================
router.post('/data-worker', async (req, res) => {
    // Menggunakan Sanitasi
    const id_wfm = sanitizeIdWFM(req.body.worker_id);
    const name = sanitizeName(req.body.worker_name);
    const phone = sanitizePhone(req.body.worker_phone);
    const session = req.session || {};

    if (!id_wfm || !name) { 
        session.notification_error = "ID WFM dan Nama tidak boleh kosong."; 
        return res.redirect("/dashboard/data-worker"); 
    } 
    
    await db.read(); 
    
    if (db.data.workers.some(w => w.id_wfm === id_wfm)) { 
        session.notification_error = `ID WFM '${id_wfm}' sudah ada.`; 
        return res.redirect("/dashboard/data-worker"); 
    } 
    
    db.data.workers.push({ id_wfm, name, phone_number: phone }); 
    await db.write(); 
    
    session.notification_success = `Worker '${name}' berhasil ditambahkan.`; 
    return res.redirect("/dashboard/data-worker"); 
});

// ===================================================================
// ROUTE: UPDATE WORKER
// ===================================================================
router.post('/data-worker/update', async (req, res) => {
    // Menggunakan Sanitasi
    const id = sanitizeIdWFM(req.body.edit_id);
    const name = sanitizeName(req.body.edit_name);
    const phone = sanitizePhone(req.body.edit_phone);
    const session = req.session || {};

    await db.read(); 
    
    const worker = db.data.workers.find(w => w.id_wfm === id); 
    
    if (!worker) { 
        session.notification_error = `Worker ID '${id}' tidak ditemukan.`; 
        return res.redirect("/dashboard/data-worker"); 
    } 
    if (!name) {
        session.notification_error = "Nama Worker tidak boleh kosong.";
        return res.redirect("/dashboard/data-worker");
    }

    worker.name = name; 
    worker.phone_number = phone; 
    
    await db.write(); 
    
    session.notification_success = `Worker '${name}' berhasil diperbarui.`; 
    return res.redirect("/dashboard/data-worker"); 
});

// ===================================================================
// ROUTE: DELETE WORKER
// ===================================================================
router.post('/data-worker/delete/:id', async (req, res) => {
    const id = sanitizeIdWFM(req.params.id);
    const session = req.session || {};

    await db.read(); 

    const workerToDelete = db.data.workers.find(w => w.id_wfm === id);
    const workerName = workerToDelete ? workerToDelete.name : id;
    
    db.data.workers = db.data.workers.filter(w => w.id_wfm !== id); 
    await db.write(); 
    
    session.notification_success = `Worker '${workerName}' (ID ${id}) berhasil dihapus.`; 
    return res.redirect("/dashboard/data-worker"); 
});

// ===================================================================
// ROUTE: UPLOAD PDF + ERROR HANDLING
// ===================================================================
router.post('/data-worker/upload-pdf', uploadPDF.single("pdf_file"), async (req, res) => {
    const session = req.session || {};

    // Jika Multer tidak menemukan error, req.file akan terisi
    if (req.file) { 
        await db.read(); 

        db.data.pdf_files.push({ 
            id: Date.now(), 
            original_name: req.file.originalname, 
            filename: req.file.filename, 
            path: "/uploads/pdf/" + req.file.filename, 
            uploaded_at: new Date().toISOString() 
        }); 
        
        await db.write(); 
        
        session.notification_success = `File PDF '${req.file.originalname}' berhasil diupload.`; 
        return res.redirect("/dashboard/data-worker"); 
    } 
    
    // Jika sampai di sini tanpa req.file, berarti terjadi error dari fileFilter yang tidak ditangkap oleh Multer Error Handler
    session.notification_error = "Terjadi kesalahan saat upload. Pastikan file berformat PDF dan tidak terlalu besar."; 
    return res.redirect("/dashboard/data-worker"); 

}, (err, req, res, next) => {
    // Ini adalah Middleware Error Handling Multer
    const session = req.session || {};
    
    // Hapus file yang mungkin setengah terunggah
    if (req.file && fs.existsSync(req.file.path)) {
        fs.unlinkSync(req.file.path);
    }

    let errorMessage = "Terjadi kesalahan server saat upload.";

    if (err instanceof multer.MulterError) {
        // Handle Multer limits error (e.g., file size)
        errorMessage = `Gagal upload PDF: ${err.message}. Maksimal 5MB.`;
    } else if (err) {
        // Handle custom fileFilter error
        errorMessage = `Gagal upload PDF: ${err.message}.`;
    }
    
    session.notification_error = errorMessage;
    return res.redirect("/dashboard/data-worker");
});


// ===================================================================
module.exports = router;
