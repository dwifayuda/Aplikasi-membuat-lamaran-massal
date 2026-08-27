# Generator Surat Lamaran Massal

Aplikasi desktop berbasis Python untuk membuat surat lamaran kerja secara massal dalam format `.docx`, dengan opsi konversi otomatis ke `.pdf` menggunakan Microsoft Word melalui `docx2pdf`.

Aplikasi ini cocok untuk membuat banyak surat lamaran sekaligus ke beberapa perusahaan tanpa harus mengetik ulang satu per satu.

---

## Fitur Utama

- Membuat surat lamaran kerja secara otomatis dari template
- Mengisi data diri sekali, lalu digunakan untuk semua surat
- Mendukung banyak perusahaan sekaligus
- Menghasilkan file `.docx`
- Opsional konversi otomatis ke `.pdf`
- Dapat memilih folder penyimpanan hasil
- Nama file dibuat otomatis berdasarkan nama pelamar dan nama perusahaan
- Status proses untuk setiap perusahaan
- Data diri dapat disimpan dan dimuat ulang dari file `data_diri.json`

---

## Kebutuhan Sistem

Untuk menjalankan aplikasi ini, pastikan komputer kamu sudah memiliki:

1. Python
2. Microsoft Word
3. Koneksi internet saat instalasi pertama kali

Microsoft Word diperlukan untuk fitur konversi `.docx` ke `.pdf`.

---

## Instalasi

### 1. Siapkan folder proyek

Buat folder khusus untuk aplikasi ini, lalu buka terminal/CMD di folder tersebut.

Contoh:

```bash
cd C:\Users\NamaKamu\Desktop\Aplikasi-membuat-lamaran-massal