// server.js (atau app.js)

const express = require('express');
const session = require('express-session');
const path = require('path');
const fs = require('fs');

// Impor Router Anda
const dashboardRouter = require('./routes/dashboard'); 

const app = express();
// Menggunakan variabel lingkungan (environment variable) untuk port
const PORT = process.env.PORT || 3000; 
// Konfigurasi Session Secret
const SESSION_SECRET = process.env.SESSION_SECRET || 'SUPER_SECRET_KEY_FOR_DAILY_WORKER_APP_12345';

// ===================================================================
// ⚙️ INITIAL SETUP & MIDDLEWARE
// ===================================================================

// Set view engine ke EJS dan lokasi views
app.set('view engine', 'ejs');
app.set('views', path.join(__dirname, 'views')); 

// Middleware untuk membaca data dari form dan JSON
app.use(express.urlencoded({ extended: true })); 
app.use(express.json());

// Konfigurasi Session
app.use(session({
    // Secret diambil dari variabel lingkungan atau fallback ke default
    secret: SESSION_SECRET, 
    // Mencegah session disimpan ulang jika tidak ada perubahan (praktik terbaik)
    resave: false,
    // Mencegah session baru disimpan jika belum dimodifikasi
    saveUninitialized: false, 
    cookie: { 
        // Menggunakan secure: true di production untuk memaksa HTTPS
        secure: process.env.NODE_ENV === 'production', 
        // Menggunakan httpOnly: true untuk keamanan XSS (Cross-Site Scripting)
        httpOnly: true, 
        maxAge: 1000 * 60 * 60 * 24 // 1 hari (24 jam)
    }
}));


// Middleware untuk Static Files
app.use(express.static(path.join(__dirname, 'public')));
// Membuat rute eksplisit untuk file yang diunggah
app.use('/uploads', express.static(path.join(__dirname, 'uploads')));


// ===================================================================
// 🛣️ ROUTE APPLICATION
// ===================================================================

// Gunakan router
app.use('/dashboard', dashboardRouter);

// Root route (Redirect ke Dashboard)
app.get('/', (req, res) => {
    res.redirect('/dashboard');
});

// Error Handling 404 (Harus diletakkan setelah semua route)
app.use((req, res) => {
    // Memberikan informasi URL yang tidak ditemukan di halaman 404
    res.status(404).render('404', { 
        title: 'Halaman Tidak Ditemukan',
        url: req.originalUrl
    }); 
});


// ===================================================================
// 🚀 START SERVER
// ===================================================================

// Fungsi untuk memastikan folder 'uploads' ada sebelum server dimulai
function setupUploadsFolder() {
    const uploadDir = path.join(__dirname, 'uploads');
    if (!fs.existsSync(uploadDir)) {
        fs.mkdirSync(uploadDir, { recursive: true }); 
        console.log(`Folder 'uploads' berhasil dibuat.`);
    }
}
setupUploadsFolder(); // Panggil fungsi setup

app.listen(PORT, () => {
    console.log(`✅ Server berjalan di http://localhost:${PORT}`);
    console.log(`Mode Lingkungan: ${process.env.NODE_ENV || 'development'}`);
});
