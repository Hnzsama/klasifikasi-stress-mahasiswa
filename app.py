import os
import joblib
import pandas as pd
import numpy as np
from flask import Flask, render_template, request, jsonify

app = Flask(__name__)

# Load Model Pipeline (StandardScaler + SVM RBF)
MODEL_PATH = os.path.join(os.path.dirname(__file__), 'model', 'best_stress_classifier.joblib')
model = None

try:
    model = joblib.load(MODEL_PATH)
    print(f"[OK] Model loaded successfully from {MODEL_PATH}")
except Exception as e:
    print(f"[ERROR] Failed to load model: {e}")

CATEGORIES = ['Stres Rendah', 'Stres Sedang', 'Stres Tinggi']

PRESETS = {
    'sehat': {
        'nama': 'Mahasiswa Sehat & Seimbang',
        'desc': 'Tidur cukup 8 jam, tugas teratur, rajin olahraga, screen time terkontrol',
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
    'sedang': {
        'nama': 'Mahasiswa Normal (Beban Sedang)',
        'desc': 'Tidur 6 jam, tugas 4 per minggu, sesekali begadang & konsumsi kopi',
        'data': {
            'durasi_tidur': 6.0,
            'kualitas_tidur': 3,
            'aktivitas_fisik_mingguan': 2,
            'asupan_kafein': 2.0,
            'screen_time_harian': 7.0,
            'sks_semester': 20,
            'tugas_mingguan': 4,
            'waktu_belajar_mandiri': 2.0,
            'ipk': 3.40
        }
    },
    'krisis': {
        'nama': 'Mahasiswa Krisis Deadline UAS',
        'desc': 'Kurang tidur (4 jam), 8 tugas menumpuk, kafein tinggi, fisik pasif',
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
}

def generate_insights(data, kategori, probas):
    rekomendasi = []
    faktor_kunci = []

    # 1. Analisis Durasi Tidur (Kontribusi 27.58%)
    tidur = float(data.get('durasi_tidur', 6))
    if tidur < 6.0:
        faktor_kunci.append({
            'faktor': 'Durasi Tidur Harian',
            'nilai': f"{tidur:.1f} Jam",
            'status': 'Bahaya',
            'pesan': 'Defisit tidur berat (< 6 jam) merusak pemulihan saraf dan melipatgandakan hormon kortisol.'
        })
        rekomendasi.append('Tingkatkan durasi tidur minimal 7-8 jam per malam untuk menjaga fungsi korteks prefrontal.')
    elif tidur >= 7.0:
        faktor_kunci.append({
            'faktor': 'Durasi Tidur Harian',
            'nilai': f"{tidur:.1f} Jam",
            'status': 'Optimal',
            'pesan': 'Durasi tidur berada dalam rentang pemulihan fisiologis ideal (7-8 jam).'
        })
    else:
        faktor_kunci.append({
            'faktor': 'Durasi Tidur Harian',
            'nilai': f"{tidur:.1f} Jam",
            'status': 'Perhatian',
            'pesan': 'Durasi tidur 6-7 jam masih cukup, namun rentan drop jika tugas bertambah.'
        })

    # 2. Analisis Beban Tugas Mingguan (Kontribusi 27.86%)
    tugas = float(data.get('tugas_mingguan', 4))
    if tugas >= 6:
        faktor_kunci.append({
            'faktor': 'Beban Tugas Mingguan',
            'nilai': f"{int(tugas)} Tugas/Minggu",
            'status': 'Bahaya',
            'pesan': 'Akumulasi deadline tinggi memicu kelelahan kognitif dan persepsi keterdesakan waktu.'
        })
        rekomendasi.append('Gunakan teknik time-blocking atau Pomodoro untuk mengurai penugasan bertahap agar tidak menumpuk di akhir pekan.')
    elif tugas <= 3:
        faktor_kunci.append({
            'faktor': 'Beban Tugas Mingguan',
            'nilai': f"{int(tugas)} Tugas/Minggu",
            'status': 'Optimal',
            'pesan': 'Beban penugasan terdistribusi secara seimbang dan terkendali.'
        })
    else:
        faktor_kunci.append({
            'faktor': 'Beban Tugas Mingguan',
            'nilai': f"{int(tugas)} Tugas/Minggu",
            'status': 'Perhatian',
            'pesan': 'Beban tugas sedang, prioritaskan tugas dengan bobot penilaian terbesar terlebih dahulu.'
        })

    # 3. Analisis Screen Time & Kafein
    screen = float(data.get('screen_time_harian', 5))
    kafein = float(data.get('asupan_kafein', 1))
    olahraga = float(data.get('aktivitas_fisik_mingguan', 2))

    if screen >= 8.0:
        rekomendasi.append(f'Screen time non-akademik Anda ({screen:.1f} jam) cukup tinggi. Kurangi paparan gawai 1 jam sebelum tidur untuk memperbaiki kualitas istirahat.')
    if kafein >= 3.0:
        rekomendasi.append(f'Asupan kafein ({kafein:.1f} cangkir/hari) berlebih dapat memicu palpitasi dan kecemasan semu. Batasi konsumsi kopi maksimal 1-2 cangkir di pagi/siang hari.')
    if olahraga <= 1:
        rekomendasi.append('Jadwalkan aktivitas fisik ringan (jalan santai, bersepeda, senam) 2-3 kali seminggu untuk memicu pelepasan hormon endorfin.')

    if not rekomendasi:
        rekomendasi.append('Pertahankan gaya hidup sehat dan manajemen waktu yang sudah sangat seimbang!')
        rekomendasi.append('Lakukan evaluasi mandiri berkala jika semester mendekati pekan ujian akhir.')

    # Visual badge metadata
    badge_meta = {
        'Stres Rendah': {
            'warna': 'emerald',
            'bg': 'bg-emerald-500',
            'text': 'text-emerald-700',
            'border': 'border-emerald-300',
            'badge_bg': 'bg-emerald-100',
            'icon': 'fa-face-smile-beam',
            'penjelasan': 'Pola gaya hidup dan beban belajar Anda saat ini berada dalam kondisi seimbang dan adaptif. Risiko stres kronis sangat minimal.'
        },
        'Stres Sedang': {
            'warna': 'amber',
            'bg': 'bg-amber-500',
            'text': 'text-amber-800',
            'border': 'border-amber-300',
            'badge_bg': 'bg-amber-100',
            'icon': 'fa-face-meh',
            'penjelasan': 'Anda berada pada zona transisi distres psikologis. Gejala kelelahan mulai muncul akibat akumulasi tugas atau berkurangnya jam tidur. Perlu langkah preventif agar tidak meningkat ke level berat.'
        },
        'Stres Tinggi': {
            'warna': 'rose',
            'bg': 'bg-rose-500',
            'text': 'text-rose-800',
            'border': 'border-rose-300',
            'badge_bg': 'bg-rose-100',
            'icon': 'fa-triangle-exclamation',
            'penjelasan': 'Tingkat stres Anda tergolong kritis. Kombinasi beban tugas tinggi, defisit tidur berat, atau tekanan akademik menguras kapasitas adaptasi mental. Segera lakukan penyesuaian jadwal dan konsultasikan dengan konselor kampus jika perlu.'
        }
    }

    return {
        'kategori': kategori,
        'badge': badge_meta[kategori],
        'probabilitas': probas,
        'faktor_kunci': faktor_kunci,
        'rekomendasi': rekomendasi
    }

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/api/presets')
def get_presets():
    return jsonify(PRESETS)

@app.route('/api/predict', methods=['POST'])
def predict():
    if model is None:
        return jsonify({'error': 'Model belum dimuat di server'}), 500

    try:
        data = request.json
        if not data:
            return jsonify({'error': 'Data JSON tidak ditemukan'}), 400

        features = [
            'durasi_tidur',
            'kualitas_tidur',
            'aktivitas_fisik_mingguan',
            'asupan_kafein',
            'screen_time_harian',
            'sks_semester',
            'tugas_mingguan',
            'waktu_belajar_mandiri',
            'ipk'
        ]

        # Sanitasi dan konversi nilai numerik
        input_dict = {}
        for f in features:
            if f not in data:
                return jsonify({'error': f'Fitur wajib tidak lengkap: {f}'}), 400
            input_dict[f] = float(data[f])

        df_input = pd.DataFrame([input_dict])

        # Prediksi dengan model pipeline (StandardScaler + SVM RBF)
        pred_idx = int(model.predict(df_input)[0])
        kategori_pred = CATEGORIES[pred_idx]

        probas_dict = {}
        if hasattr(model, 'predict_proba'):
            raw_probas = model.predict_proba(df_input)[0]
            for i, cat in enumerate(CATEGORIES):
                probas_dict[cat] = round(float(raw_probas[i]) * 100, 1)
        else:
            probas_dict = {cat: (100.0 if cat == kategori_pred else 0.0) for cat in CATEGORIES}

        result = generate_insights(input_dict, kategori_pred, probas_dict)
        return jsonify({'success': True, 'result': result})

    except Exception as e:
        return jsonify({'error': f'Terjadi kesalahan inferensi: {str(e)}'}), 500

if __name__ == '__main__':
    port = int(os.environ.get('PORT', 8000))
    app.run(host='0.0.0.0', port=port, debug=False)
