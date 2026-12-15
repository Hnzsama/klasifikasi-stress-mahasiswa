# StressCheck AI — Sistem Prediksi Tingkat Stres Mahasiswa

Proyek riset dan aplikasi *Machine Learning* untuk mendeteksi tingkat stres mahasiswa berdasarkan pola gaya hidup dan beban akademik.  
Dikembangkan untuk Program Studi D-4 Manajemen Informatika, Fakultas Vokasi, Universitas Negeri Surabaya (UNESA).

---

## 📁 Struktur Direktori

```text
├── app.py                      # Server Web Interaktif (Flask)
├── requirements.txt            # Daftar dependensi Python
├── templates/                  # Tampilan UI Web (HTML + Tailwind CSS + FontAwesome)
│   └── index.html
├── documents/                  # Dokumen naskah akademik final (.docx)
│   ├── Jurnal_Arcitech_Klasifikasi_Stres_Mahasiswa.docx
│   └── Skripsi_Klasifikasi_Stres_Mahasiswa_Machine_Learning.docx
├── scripts/                    # Skrip pengolahan data, pelatihan, dan pembuatan dokumen
│   ├── dataset_generator.py    # Generator dataset terkalibrasi (N=1.200 + 300 UAS)
│   ├── train_and_evaluate.py   # Pelatihan model (LR, SVM RBF, RF) & tuning
│   ├── inference.py            # CLI inference tester untuk data mahasiswa baru
│   ├── build_arcitech_journal.py # Generator dokumen jurnal Arcitech (SINTA)
│   └── build_skripsi_docx.py   # Generator dokumen draf skripsi lengkap
├── data/                       # Dataset penelitian (.csv)
│   ├── mahasiswa_stress_dataset.csv
│   └── mahasiswa_stress_uas_unseen.csv
├── model/                      # Model biner machine learning terkompresi
│   └── best_stress_classifier.joblib (Pipeline StandardScaler + SVM RBF)
├── figures/                    # Grafik dan visualisasi riset resolusi tinggi (300 DPI)
├── references/                 # Template jurnal & dokumen referensi
│   ├── templates/              # Final Template Jurnal Arcitech [English Version].docx
│   └── images/                 # Logo UNESA & aset referensi
├── materi/                     # Modul praktikum perkuliahan Kecerdasan Buatan
└── archive/                    # Arsip pengujian dan file sementara
    └── tests/                  # File docx pengujian tata letak
```

---

## ⚙️ Instalasi & Setup Virtual Environment (`venv`)

Pastikan **Python 3.9+** sudah terpasang di perangkat Anda.

### 1. Clone Repository
```bash
git clone https://github.com/Hnzsama/klasifikasi-stress-mahasiswa.git
cd klasifikasi-stress-mahasiswa
```

### 2. Buat Virtual Environment (`venv`)
- **Linux / macOS / WSL:**
  ```bash
  python3 -m venv venv
  ```
- **Windows (CMD / PowerShell):**
  ```powershell
  python -m venv venv
  ```

### 3. Aktifkan Virtual Environment
- **Linux / macOS / WSL:**
  ```bash
  source venv/bin/activate
  ```
- **Windows (PowerShell):**
  ```powershell
  .\venv\Scripts\Activate.ps1
  ```
- **Windows (Command Prompt / CMD):**
  ```cmd
  venv\Scripts\activate.bat
  ```
  *(Jika berhasil aktif, akan muncul prefix `(venv)` di awal baris terminal.)*

### 4. Install Dependensi
```bash
pip install --upgrade pip
pip install -r requirements.txt
```

Untuk keluar dari virtual environment setelah selesai, jalankan:
```bash
deactivate
```

---

## 🚀 Menjalankan Web Aplikasi Interaktif

Pastikan `venv` sudah aktif, lalu jalankan:

```bash
python app.py
```

Atau langsung tanpa mengaktifkan `venv` (Linux/WSL):
```bash
./venv/bin/python3 app.py
```

Setelah server aktif, buka browser dan akses:
**http://localhost:5000**

### Fitur Web:
- **Kuesioner Interaktif 9 Parameter:** Meliputi durasi tidur, kualitas tidur, olahraga, kafein, screen time, beban tugas, waktu belajar, SKS, dan IPK.
- **Prediksi Cepat (Presets 1-Click):** Tersedia contoh profil mahasiswa sehat, normal, dan krisis deadline UAS.
- **Hasil Komprehensif:** 
  - Kategori stres (Stres Rendah / Sedang / Tinggi).
  - Distribusi probabilitas model AI.
  - Analisis faktor kunci (durasi tidur & beban tugas).
  - Rekomendasi solusi yang dipersonalisasi.

---

## 🔬 Menjalankan Skrip & Model AI

1. **Uji Inferensi CLI:**
   ```bash
   ./venv/bin/python3 scripts/inference.py
   ```

2. **Pelatihan Ulang Model:**
   ```bash
   ./venv/bin/python3 scripts/train_and_evaluate.py
   ```

3. **Membuat Ulang Naskah Jurnal Arcitech:**
   ```bash
   ./venv/bin/python3 scripts/build_arcitech_journal.py
   ```
