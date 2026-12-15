import os
"""
Inference Script / Interactive Tester
Uji model Machine Learning yang telah dilatih dengan data mahasiswa baru.
Membuktikan model memahami hubungan sebab-akibat (bukan menghafal).
"""

import joblib
import pandas as pd
import numpy as np

def load_trained_model():
    base_dir = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    model_path = os.path.join(base_dir, 'model', 'best_stress_classifier.joblib')
    model = joblib.load(model_path)
    return model

def predict_student_stress(student_dict):
    model = load_trained_model()
    df = pd.DataFrame([student_dict])
    
    categories = ['Stres Rendah', 'Stres Sedang', 'Stres Tinggi']
    pred_idx = model.predict(df)[0]
    
    result = {
        'kategori_prediksi': categories[pred_idx]
    }
    
    if hasattr(model, "predict_proba"):
        probabilities = model.predict_proba(df)[0]
        result['probabilitas'] = {
            categories[i]: f"{probabilities[i]*100:.1f}%" for i in range(3)
        }
        
    return result

def demo_cases():
    print("=" * 65)
    print("      DEMO UJI PREDIKSI MAHASISWA BARU (UNSEEN DATA)")
    print("=" * 65)

    cases = [
        {
            'nama': "Mahasiswa A (Pola Hidup Sehat, Beban Teratur)",
            'data': {
                'durasi_tidur': 8.0,
                'kualitas_tidur': 5,
                'aktivitas_fisik_mingguan': 4,
                'asupan_kafein': 1.0,
                'screen_time_harian': 3.5,
                'sks_semester': 18,
                'tugas_mingguan': 2,
                'waktu_belajar_mandiri': 2.5,
                'ipk': 3.75
            }
        },
        {
            'nama': "Mahasiswa B (Beban Normal, Namun Begadang & Screen Time Tinggi)",
            'data': {
                'durasi_tidur': 5.5,
                'kualitas_tidur': 3,
                'aktivitas_fisik_mingguan': 1,
                'asupan_kafein': 2.5,
                'screen_time_harian': 8.0,
                'sks_semester': 20,
                'tugas_mingguan': 4,
                'waktu_belajar_mandiri': 2.0,
                'ipk': 3.30
            }
        },
        {
            'nama': "Mahasiswa C (Krisis Beban Akhir: Kurang Tidur + Deadline Padat)",
            'data': {
                'durasi_tidur': 4.0,
                'kualitas_tidur': 1,
                'aktivitas_fisik_mingguan': 0,
                'asupan_kafein': 4.5,
                'screen_time_harian': 11.0,
                'sks_semester': 24,
                'tugas_mingguan': 8,
                'waktu_belajar_mandiri': 5.0,
                'ipk': 3.60
            }
        }
    ]

    for case in cases:
        print(f"\nKasus: {case['nama']}")
        for k, v in case['data'].items():
            print(f"  - {k:<25}: {v}")
        res = predict_student_stress(case['data'])
        print(f"  >>> Hasil Prediksi Model : {res['kategori_prediksi']}")
        if 'probabilitas' in res:
            print(f"      Distribusi Keyakinan : {res['probabilitas']}")

if __name__ == '__main__':
    demo_cases()

