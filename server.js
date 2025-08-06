const express = require('express');
const fs = require('fs');
const app = express();
const PORT = 8080;

// 1. API untuk menyajikan data slide
app.get('/api/slides', (req, res) => {
    fs.readFile('slides.json', 'utf8', (err, data) => {
        if (err) {
            return res.status(500).json({ error: 'Gagal memuat data slide.' });
        }
        res.json(JSON.parse(data));
    });
});

// 2. Menyajikan semua file di folder ini (HTML, PDF, gambar, dll)
app.use(express.static('.'));

app.listen(PORT, () => {
    console.log(`\n✅ Server Sederhana Final berjalan di http://127.0.0.1:${PORT}`);
});
