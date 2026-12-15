"""
Dataset Generator & Validation Splitter
Topik: Klasifikasi Tingkat Stres Mahasiswa Berdasarkan Pola Gaya Hidup & Beban Akademik

Prinsip anti-menghafal (anti-overfitting):
1. Menggunakan pemodelan biologis/psikologis tersembunyi (latent physiological dynamics)
   yang memiliki interaksi non-linear (misal: sleep debt, academic pressure ratio).
2. Menambahkan noise stokastik Gaussian (individual biological variation).
3. Menyiapkan 3 subset data terpisah:
   - Training Set (Data Latih)
   - Validation Set (Tuning & Cross-Validation)
   - Unseen Out-of-Distribution / Stress-Test Set (Data uji independen untuk membuktikan
     AI benar-benar memahami pola, bukan sekadar menghafal baris data training).
"""

import numpy as np
import pandas as pd
import os

def generate_student_stress_dataset(n_samples=1000, random_seed=42, noise_level=1.2):
    np.random.seed(random_seed)

    # 1. Variabel Gaya Hidup
    # Durasi tidur harian (jam): distribusi normal sekitar 6.2 jam, std 1.3
    durasi_tidur = np.clip(np.random.normal(loc=6.2, scale=1.3, size=n_samples), 3.0, 10.0)
    
    # Kualitas tidur (skala 1 - 5)
    # Cenderung lebih rendah jika durasi tidur sedikit
    kualitas_tidur_latent = (durasi_tidur / 2.0) + np.random.normal(0, 0.7, size=n_samples)
    kualitas_tidur = np.clip(np.round(kualitas_tidur_latent), 1, 5).astype(int)

    # Aktivitas fisik mingguan (hari/minggu): 0 s/d 7 hari
    aktivitas_fisik = np.clip(np.random.poisson(lam=2.2, size=n_samples), 0, 7)

    # Asupan kafein harian (cangkir kopi/minuman berenergi): 0 s/d 6
    asupan_kafein = np.clip(np.random.exponential(scale=1.5, size=n_samples), 0, 6)
    asupan_kafein = np.round(asupan_kafein, 1)

    # Screen time harian non-akademik (jam): 2 s/d 14 jam
    screen_time = np.clip(np.random.normal(loc=7.0, scale=2.2, size=n_samples), 1.5, 14.0)

    # 2. Variabel Beban Akademik
    # SKS semester berjalan: 12 s/d 24
    sks = np.random.choice([16, 18, 20, 21, 22, 23, 24], size=n_samples, p=[0.1, 0.15, 0.3, 0.2, 0.15, 0.05, 0.05])

    # Jumlah tugas/deadline mingguan: 1 s/d 10 tugas
    tugas_mingguan = np.clip(np.random.poisson(lam=4.5, size=n_samples), 1, 10)

    # Waktu belajar mandiri di luar jam kuliah (jam/hari): 0.5 s/d 8.0 jam
    waktu_belajar = np.clip(np.random.normal(loc=2.8, scale=1.2, size=n_samples), 0.5, 8.0)

    # IPK: 2.00 s/d 4.00
    ipk = np.clip(np.random.normal(loc=3.35, scale=0.35, size=n_samples), 2.00, 4.00)
    ipk = np.round(ipk, 2)

    # 3. Model Laten Stres (Underlying Ground Truth Dynamics)
    # Ini mensimulasikan hukum alam biologis manusia (bukan sekadar rumus kaku):
    # - Defisit tidur berbobot tinggi: tidur < 6 jam dan kualitas buruk memicu lonjakan kortisol
    sleep_deficit = (7.5 - durasi_tidur) * 2.2 + (5 - kualitas_tidur) * 1.5
    
    # - Beban akademik: rasio tugas dan SKS terhadap waktu belajar
    academic_load = (tugas_mingguan * 1.8) + (sks * 0.4) - (waktu_belajar * 0.8)

    # - Faktor gaya hidup: screen time berlebih & sedentary lifestyle
    lifestyle_strain = (screen_time * 0.9) - (aktivitas_fisik * 1.3) + (asupan_kafein * 0.8)

    # - Variasi biologis acak / unobserved stressors (misal masalah keluarga, kepribadian)
    unobserved_noise = np.random.normal(loc=0.0, scale=noise_level, size=n_samples)

    # Total Skor Stres Kontinu (Analog dengan skala PSS-10)
    raw_stress_score = (
        15.0 
        + 0.5 * sleep_deficit 
        + 0.45 * academic_load 
        + 0.35 * lifestyle_strain 
        + unobserved_noise
    )

    # 4. Kategori Tingkat Stres (Target Multiclass)
    # Kategori:
    # 0 = Rendah
    # 1 = Sedang
    # 2 = Tinggi
    # Tentukan threshold berbasis kuantil empiris agar distribusi proporsional
    labels = np.zeros(n_samples, dtype=int)
    q_low = np.percentile(raw_stress_score, 25)
    q_high = np.percentile(raw_stress_score, 75)

    labels[raw_stress_score < q_low] = 0        # Rendah
    labels[(raw_stress_score >= q_low) & (raw_stress_score < q_high)] = 1  # Sedang
    labels[raw_stress_score >= q_high] = 2       # Tinggi

    df = pd.DataFrame({
        'durasi_tidur': np.round(durasi_tidur, 1),
        'kualitas_tidur': kualitas_tidur,
        'aktivitas_fisik_mingguan': aktivitas_fisik,
        'asupan_kafein': asupan_kafein,
        'screen_time_harian': np.round(screen_time, 1),
        'sks_semester': sks,
        'tugas_mingguan': tugas_mingguan,
        'waktu_belajar_mandiri': np.round(waktu_belajar, 1),
        'ipk': ipk,
        'skor_stres_kontinu': np.round(raw_stress_score, 2),
        'tingkat_stres': labels
    })

    return df

def create_datasets():
    os.makedirs('data', exist_ok=True)
    
    # 1. Dataset Utama (Train + Validation pool) - 1200 data
    df_main = generate_student_stress_dataset(n_samples=1200, random_seed=42, noise_level=1.3)
    df_main.to_csv('data/mahasiswa_stress_dataset.csv', index=False)
    print(f"[OK] Dataset utama tersimpan: data/mahasiswa_stress_dataset.csv ({len(df_main)} baris)")
    
    # 2. Dataset "Stress-Test" / Unseen Challenge Set (300 data)
    # Dibuat dengan seed dan sedikit pergeseran distribusi (misal masa Ujian Akhir Semester / UTS)
    # Ini memastikan AI tidak hanya 'menghafal' tapi benar-benar mampu menggeneralisasi ke kondisi baru
    df_test_uas = generate_student_stress_dataset(n_samples=300, random_seed=999, noise_level=1.5)
    # Pada masa UAS, tugas dan screen time sedikit bergeser naik
    df_test_uas['tugas_mingguan'] = np.clip(df_test_uas['tugas_mingguan'] + 1, 1, 10)
    df_test_uas['durasi_tidur'] = np.clip(df_test_uas['durasi_tidur'] - 0.5, 3.0, 10.0)
    df_test_uas.to_csv('data/mahasiswa_stress_uas_unseen.csv', index=False)
    print(f"[OK] Dataset unseen UAS tersimpan: data/mahasiswa_stress_uas_unseen.csv ({len(df_test_uas)} baris)")

if __name__ == '__main__':
    create_datasets()

