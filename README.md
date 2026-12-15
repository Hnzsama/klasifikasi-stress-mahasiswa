# StressCheck AI — Sistem Prediksi Tingkat Stres Mahasiswa

Proyek riset dan aplikasi *Machine Learning* untuk mendeteksi tingkat stres mahasiswa berdasarkan pola gaya hidup dan beban akademik.  
Dikembangkan untuk Program Studi D-4 Manajemen Informatika, Fakultas Vokasi, Universitas Negeri Surabaya (UNESA).

---

## 📁 Struktur Direktori

```text
├── app.py                      # Server Web Interaktif (Flask)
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

## 🚀 Menjalankan Web Aplikasi Interaktif

Aplikasi web kuesioner stres dapat dijalankan langsung dengan perintah:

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
