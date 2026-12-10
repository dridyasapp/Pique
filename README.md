# Investor Q&A Tracker & Dashboard · PT Pertamina (Persero)

Aplikasi web berbasis browser (*100% client-side*, tanpa server/backend) untuk memonitor pertanyaan investor dan *Credit Rating Agencies* (CRA) di bidang **Environmental & Social (E&S)** maupun **Governance**.

## Fitur Utama
1. **Multi-Year & Period Dynamic Filter:** Tidak terkunci pada tahun 2026 saja—mendukung filter lintas tahun (2026, 2027, dst.), per kuartal (Q1–Q4), status jawaban, dan pencarian instan.
2. **Executive Dashboard & Topik Terpopuler:** Menampilkan KPI Response Rate, tren pertanyaan per bulan, peringkat tema yang paling banyak ditanyakan, serta daftar pertanyaan yang mendekati/melewati *deadline*.
3. **3 Jalur Input Data:**
   - **Import Excel (`.xlsx` / `.xls` / `.csv`)**: Otomatis mendeteksi kolom tanggal, investor/CRA, tema, pertanyaan, PIC, dan status.
   - **Import Word (`.docx`)**: Ekstraksi poin pertanyaan dari notulensi rapat dengan *auto-tagging* tema & saran PIC.
   - **Input Manual & Quick Paste**: Tambah satuan atau salin-tempel beberapa baris pertanyaan sekaligus.
4. **1-Click Email Reminder Generator:** Menyusun draf email pengingat resmi (Bahasa Indonesia & Inggris) untuk PIC penjawab, siap salin atau langsung dibuka di aplikasi email (`mailto:`).
5. **Export Excel (`.xlsx`) & PowerPoint (`.pptx`):** Menghasilkan laporan Excel multi-sheet dan presentasi PPT berformat korporat Pertamina sesuai periode yang sedang difilter.

## Cara Deploy ke GitHub Pages
1. Ekstrak seluruh isi file ZIP ini (`index.html`, folder `css/`, folder `js/`, dan `README.md`).
2. Buat repositori baru di GitHub (atau unggah ke repositori yang sudah ada) melalui **Add file → Upload files**, lalu klik **Commit changes**.
3. Masuk ke **Settings → Pages**, pilih branch `main` dan folder `/ (root)`, lalu klik **Save**.
