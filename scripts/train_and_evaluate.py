"""
Machine Learning Training & Anti-Overfitting Evaluation Pipeline
Topik: Klasifikasi Tingkat Stres Mahasiswa

Fitur:
1. Membandingkan 3 Algoritma: Logistic Regression, SVM (RBF), Random Forest.
2. Stratified Train-Test Split (80:20).
3. 5-Fold Stratified Cross Validation.
4. Audit "Memahami vs Menghafal" (Generalization Gap = Train Acc vs Test Acc).
5. Pengujian pada Dataset Unseen (UAS Stress Test) untuk membuktikan pemahaman general.
6. Feature Importance & Confusion Matrix.
7. Simpan Model Terbaik ke format .joblib.
"""

import pandas as pd
import numpy as np
import os
import joblib

from sklearn.model_selection import train_test_split, StratifiedKFold, cross_val_score
from sklearn.preprocessing import StandardScaler
from sklearn.pipeline import Pipeline
from sklearn.metrics import classification_report, confusion_matrix, accuracy_score, f1_score
from sklearn.linear_model import LogisticRegression
from sklearn.svm import SVC
from sklearn.ensemble import RandomForestClassifier

def load_data():
    df = pd.read_csv('data/mahasiswa_stress_dataset.csv')
    df_unseen = pd.read_csv('data/mahasiswa_stress_uas_unseen.csv')
    
    feature_cols = [
        'durasi_tidur', 'kualitas_tidur', 'aktivitas_fisik_mingguan',
        'asupan_kafein', 'screen_time_harian', 'sks_semester',
        'tugas_mingguan', 'waktu_belajar_mandiri', 'ipk'
    ]
    target_col = 'tingkat_stres'
    
    X = df[feature_cols]
    y = df[target_col]
    
    X_unseen = df_unseen[feature_cols]
    y_unseen = df_unseen[target_col]
    
    return X, y, X_unseen, y_unseen, feature_cols

def build_models():
    """
    Model dikonfigurasi dengan regularisasi ketat agar TIDAK MENGHAFAL:
    - Logistic Regression: L2 penalty dengan C=1.0
    - SVM: RBF kernel, C=1.0, gamma='scale'
    - Random Forest: max_depth dibatasi (6), min_samples_leaf=4, min_samples_split=6
      (Mencegah tree membentuk daun spesifik per individu mahasiswa).
    """
    models = {
        'Logistic Regression': Pipeline([
            ('scaler', StandardScaler()),
            ('clf', LogisticRegression(max_iter=1000, C=1.0, random_state=42))
        ]),
        'Support Vector Machine (SVM)': Pipeline([
            ('scaler', StandardScaler()),
            ('clf', SVC(kernel='rbf', C=1.0, probability=True, random_state=42))
        ]),
        'Random Forest (Anti-Overfitting)': Pipeline([
            # Tree tidak perlu scaler, tapi kita tetap pakai pipeline untuk konsistensi
            ('clf', RandomForestClassifier(
                n_estimators=150,
                max_depth=6,           # Membatasi kedalaman agar tidak menghafal baris
                min_samples_split=6,   # Minimal sampel untuk memecah cabang
                min_samples_leaf=4,    # Minimal sampel di daun
                max_features='sqrt',   # Mengacak fitur di tiap split
                random_state=42
            ))
        ])
    }
    return models

def run_experiment():
    print("=" * 70)
    print("  MEMULAI PIPELINE TRAINING & EVALUASI MACHINE LEARNING MAHASISWA")
    print("=" * 70)

    X, y, X_unseen, y_unseen, feature_names = load_data()
    target_names = ['Stres Rendah', 'Stres Sedang', 'Stres Tinggi']

    # 1. Stratified Split Data (80% Train, 20% Test)
    X_train, X_test, y_train, y_test = train_test_split(
        X, y, test_size=0.20, random_state=42, stratify=y
    )
    print(f"Jumlah Data Latih (Train Set) : {len(X_train)} sampel")
    print(f"Jumlah Data Uji (Test Set)    : {len(X_test)} sampel")
    print(f"Jumlah Data Unseen (UAS Test) : {len(X_unseen)} sampel (Dataset Independen)")
    print("-" * 70)

    models = build_models()
    results = []
    best_model_name = None
    best_f1 = -1
    best_pipeline = None

    cv = StratifiedKFold(n_splits=5, shuffle=True, random_state=42)

    for name, pipeline in models.items():
        print(f"\n[Melatih & Menguji Model: {name}]")

        # 5-Fold Cross Validation pada Training Set
        cv_scores = cross_val_score(pipeline, X_train, y_train, cv=cv, scoring='f1_macro')
        print(f"  > 5-Fold CV F1-Macro Score: {cv_scores.mean():.4f} (+/- {cv_scores.std():.4f})")

        # Fit model pada seluruh Training Set
        pipeline.fit(X_train, y_train)

        # Evaluasi pada Data Latih vs Data Uji
        train_pred = pipeline.predict(X_train)
        test_pred = pipeline.predict(X_test)

        train_acc = accuracy_score(y_train, train_pred)
        test_acc = accuracy_score(y_test, test_pred)
        test_f1 = f1_score(y_test, test_pred, average='macro')

        # Audit Gap Generalisasi (Anti-Menghafal)
        generalization_gap = (train_acc - test_acc) * 100

        # Uji pada Dataset UAS Unseen (Kondisi Bergeser/Out-of-Distribution)
        unseen_pred = pipeline.predict(X_unseen)
        unseen_acc = accuracy_score(y_unseen, unseen_pred)
        unseen_f1 = f1_score(y_unseen, unseen_pred, average='macro')

        print(f"  > Akurasi Data Latih (Train) : {train_acc*100:.2f}%")
        print(f"  > Akurasi Data Uji (Test)    : {test_acc*100:.2f}%")
        print(f"  > Generalization Gap         : {generalization_gap:.2f}% " + 
              ("(Bagus, Model Memahami Pola!)\n" if generalization_gap < 5.0 else "(Perhatian: Potensi Overfitting)\n"))
        print(f"  > Macro F1-Score (Test Set)  : {test_f1*100:.2f}%")
        print(f"  > Uji Data Unseen (Masa UAS) : Akurasi {unseen_acc*100:.2f}% | F1 {unseen_f1*100:.2f}%")

        results.append({
            'Model': name,
            'Train_Acc': train_acc,
            'Test_Acc': test_acc,
            'Gap': generalization_gap,
            'Test_F1': test_f1,
            'Unseen_Acc': unseen_acc,
            'Unseen_F1': unseen_f1,
            'Pipeline': pipeline,
            'Test_Pred': test_pred
        })

        if test_f1 > best_f1:
            best_f1 = test_f1
            best_model_name = name
            best_pipeline = pipeline

    # Ringkasan Komparasi
    print("\n" + "=" * 70)
    print("                  TABEL KOMPARASI AKHIR PERFORMA")
    print("=" * 70)
    summary_df = pd.DataFrame([{
        'Algoritma': r['Model'],
        'Train Acc': f"{r['Train_Acc']*100:.2f}%",
        'Test Acc': f"{r['Test_Acc']*100:.2f}%",
        'Gap': f"{r['Gap']:.2f}%",
        'Test F1-Score': f"{r['Test_F1']*100:.2f}%",
        'Unseen UAS Acc': f"{r['Unseen_Acc']*100:.2f}%"
    } for r in results])
    print(summary_df.to_string(index=False))

    # Detail Model Terbaik
    print("\n" + "=" * 70)
    print(f"              DETAIL MODEL TERBAIK: {best_model_name}")
    print("=" * 70)
    best_res = next(r for r in results if r['Model'] == best_model_name)
    print("\n[Classification Report pada Test Set]:")
    print(classification_report(y_test, best_res['Test_Pred'], target_names=target_names))

    print("[Confusion Matrix pada Test Set]:")
    cm = confusion_matrix(y_test, best_res['Test_Pred'])
    cm_df = pd.DataFrame(cm, index=[f"Aktual: {t}" for t in target_names],
                             columns=[f"Prediksi: {t}" for t in target_names])
    print(cm_df)

    # Analisis Feature Importance (Khusus Random Forest)
    rf_pipeline = next((r['Pipeline'] for r in results if 'Random Forest' in r['Model']), None)
    if rf_pipeline:
        rf_clf = rf_pipeline.named_steps['clf']
        importances = rf_clf.feature_importances_
        feat_df = pd.DataFrame({
            'Fitur': feature_names,
            'Tingkat_Kepentingan': importances
        }).sort_values('Tingkat_Kepentingan', ascending=False)
        feat_df['Persentase'] = (feat_df['Tingkat_Kepentingan'] * 100).round(2).astype(str) + '%'

        print("\n" + "=" * 70)
        print("    ANALISIS FEATURE IMPORTANCE (FAKTOR PALING BERPENGARUH PADA STRES)")
        print("=" * 70)
        print(feat_df[['Fitur', 'Persentase']].to_string(index=False))

    # Simpan Model Terbaik
    os.makedirs('model', exist_ok=True)
    model_path = 'model/best_stress_classifier.joblib'
    joblib.dump(best_pipeline, model_path)
    print(f"\n[OK] Model terbaik berhasil disimpan ke: {model_path}")

if __name__ == '__main__':
    run_experiment()

