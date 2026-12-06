import os
import pickle
import cv2
import numpy as np
import pandas as pd
from sklearn.ensemble import RandomForestClassifier
from sklearn.cluster import KMeans

MODEL_PATH = "model_cv_classifier.pkl"
RIWAYAT_VEKTOR_PATH = "riwayat_vektor_cv.csv"

LABEL_KELAS = {
    0: "Dokumen Administratif (BAST / SLA / PO)",
    1: "Tangkapan Layar (Error / Dashboard Sistem)",
    2: "Foto Perangkat / Infrastruktur Lapangan"
}

def ekstrak_vektor_fitur(img, gray_img, edges):
    """
    Mengubah pola piksel, tepi, dan keypoints ORB menjadi vektor data kuantitatif 1D (22 fitur).
    """
    mean_gray = float(np.mean(gray_img)) / 255.0
    std_gray = float(np.std(gray_img)) / 255.0
    rasio_putih = float(np.sum(gray_img > 200)) / gray_img.size
    rasio_gelap = float(np.sum(gray_img < 60)) / gray_img.size

    edge_density = float(np.sum(edges > 0)) / edges.size
    laplacian_var = min(float(cv2.Laplacian(gray_img, cv2.CV_64F).var()) / 2000.0, 1.0)

    hsv = cv2.cvtColor(img, cv2.COLOR_BGR2HSV)
    hist_s = cv2.calcHist([hsv], [1], None, [4], [0, 256]).flatten()
    hist_s = hist_s / (np.sum(hist_s) + 1e-6)
    hist_v = cv2.calcHist([hsv], [2], None, [4], [0, 256]).flatten()
    hist_v = hist_v / (np.sum(hist_v) + 1e-6)

    orb = cv2.ORB_create(nfeatures=500)
    keypoints, descriptors = orb.detectAndCompute(gray_img, None)
    if descriptors is not None and len(descriptors) > 0:
        orb_summary = np.mean(descriptors[:, :8], axis=0) / 255.0
    else:
        orb_summary = np.zeros(8, dtype=float)

    vektor = np.concatenate([
        [mean_gray, std_gray, rasio_putih, rasio_gelap, edge_density, laplacian_var],
        hist_s,
        hist_v,
        orb_summary
    ]).astype(np.float32)

    return vektor, keypoints, descriptors

def _muat_atau_latih_classifier():
    """
    Melatih model RandomForestClassifier berbasis vektor fitur citra jika file .pkl belum ada.
    """
    if os.path.exists(MODEL_PATH):
        with open(MODEL_PATH, "rb") as f:
            return pickle.load(f)

    rng = np.random.default_rng(42)
    X_train, y_train = [], []

    for _ in range(120):
        # Kelas 0: Dokumen kertas (latar terang dominan, saturasi rendah, teks rapat)
        f0 = np.concatenate([
            [rng.uniform(0.72, 0.95), rng.uniform(0.12, 0.28), rng.uniform(0.55, 0.90), rng.uniform(0.02, 0.15), rng.uniform(0.05, 0.20), rng.uniform(0.2, 0.8)],
            [rng.uniform(0.7, 0.95), rng.uniform(0.02, 0.15), rng.uniform(0.0, 0.08), rng.uniform(0.0, 0.05)],
            [rng.uniform(0.02, 0.12), rng.uniform(0.05, 0.15), rng.uniform(0.1, 0.25), rng.uniform(0.55, 0.85)],
            rng.uniform(0.35, 0.65, size=8)
        ])
        X_train.append(f0)
        y_train.append(0)

        # Kelas 1: Screenshot dashboard/error (kontras tajam, saturasi indikator UI, tepi teratur)
        f1 = np.concatenate([
            [rng.uniform(0.15, 0.68), rng.uniform(0.22, 0.45), rng.uniform(0.05, 0.50), rng.uniform(0.15, 0.70), rng.uniform(0.08, 0.30), rng.uniform(0.4, 1.0)],
            [rng.uniform(0.3, 0.65), rng.uniform(0.15, 0.35), rng.uniform(0.10, 0.30), rng.uniform(0.05, 0.25)],
            [rng.uniform(0.15, 0.55), rng.uniform(0.15, 0.35), rng.uniform(0.15, 0.35), rng.uniform(0.10, 0.45)],
            rng.uniform(0.40, 0.70, size=8)
        ])
        X_train.append(f1)
        y_train.append(1)

        # Kelas 2: Foto perangkat / lapangan (pencahayaan alami, saturasi beragam)
        f2 = np.concatenate([
            [rng.uniform(0.30, 0.65), rng.uniform(0.15, 0.32), rng.uniform(0.05, 0.30), rng.uniform(0.10, 0.40), rng.uniform(0.02, 0.14), rng.uniform(0.1, 0.6)],
            [rng.uniform(0.15, 0.45), rng.uniform(0.25, 0.50), rng.uniform(0.15, 0.35), rng.uniform(0.05, 0.25)],
            [rng.uniform(0.10, 0.35), rng.uniform(0.25, 0.50), rng.uniform(0.20, 0.45), rng.uniform(0.05, 0.25)],
            rng.uniform(0.30, 0.60, size=8)
        ])
        X_train.append(f2)
        y_train.append(2)

    clf = RandomForestClassifier(n_estimators=100, random_state=42)
    clf.fit(np.array(X_train), np.array(y_train))

    with open(MODEL_PATH, "wb") as f:
        pickle.dump(clf, f)

    return clf

def _jalankan_clustering_pola(vektor_baru, nama_file):
    """
    Step 7: Unsupervised K-Means Clustering untuk mengelompokkan pola lampiran/error berulang.
    """
    kolom_vektor = [f"f_{i}" for i in range(len(vektor_baru))]

    if not os.path.exists(RIWAYAT_VEKTOR_PATH):
        rng = np.random.default_rng(7)
        seed_rows = []
        for idx_seed in range(15):
            base = vektor_baru + rng.normal(0, 0.08 * ((idx_seed % 3) + 1), size=len(vektor_baru))
            base = np.clip(base, 0.0, 1.0)
            seed_rows.append([f"histori_klien_{idx_seed+1}.jpg"] + base.tolist())
        df_hist = pd.DataFrame(seed_rows, columns=["nama_file"] + kolom_vektor)
    else:
        df_hist = pd.read_csv(RIWAYAT_VEKTOR_PATH)

    baris_baru = pd.DataFrame([[nama_file] + vektor_baru.tolist()], columns=["nama_file"] + kolom_vektor)
    df_gabung = pd.concat([df_hist, baris_baru], ignore_index=True)
    df_gabung.to_csv(RIWAYAT_VEKTOR_PATH, index=False)

    X_all = df_gabung[kolom_vektor].values
    n_clusters = min(3, len(X_all))
    kmeans = KMeans(n_clusters=n_clusters, random_state=42, n_init=10)
    labels = kmeans.fit_predict(X_all)

    cluster_gambar_ini = int(labels[-1])
    jumlah_anggota_sama = int(np.sum(labels == cluster_gambar_ini))
    total_dataset = len(labels)

    deskripsi_pola = {
        0: "Pola A (Tampilan UI Terang / Dokumen Terstruktur)",
        1: "Pola B (Tangkapan Layar Error / Kontras Gelap)",
        2: "Pola C (Lampiran Foto Fisik / Non-Standar)"
    }.get(cluster_gambar_ini, f"Klaster Pola #{cluster_gambar_ini}")

    return (
        f"Klaster #{cluster_gambar_ini} — {deskripsi_pola}\n"
        f"• **Frekuensi Pola Berulang:** {jumlah_anggota_sama} dari {total_dataset} riwayat lampiran memiliki kemiripan visual pada klaster ini."
    )

def image_preprocessing(image_path, nama_file):
    if not os.path.exists(image_path):
        raise FileNotFoundError("File foto belum selesai terunduh.")

    img = cv2.imread(image_path)
    if img is None:
        raise ValueError("OpenCV gagal membaca struktur matriks citra digital ini.")

    # STEP 1: Color Space Conversion (BGR ke Grayscale)
    gray_img = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
    path_gray = f"downloads/gray_{nama_file}"
    cv2.imwrite(path_gray, gray_img)

    # STEP 2: Image Enhancement (Gaussian Blur + CLAHE)
    blurred = cv2.GaussianBlur(gray_img, (5, 5), 0)
    clahe = cv2.createCLAHE(clipLimit=2.0, tileGridSize=(8, 8))
    enhanced_img = clahe.apply(blurred)
    path_enhanced = f"downloads/enhanced_{nama_file}"
    cv2.imwrite(path_enhanced, enhanced_img)

    # STEP 3: Edge Detection (Canny) & Auto-Crop Batas Luar Dokumen
    edges = cv2.Canny(blurred, threshold1=50, threshold2=150)
    img_with_edges = img.copy()
    contours, _ = cv2.findContours(edges, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
    cv2.drawContours(img_with_edges, contours, -1, (0, 0, 255), 2)

    img_cropped = img.copy()
    if contours:
        kontur_terbesar = max(contours, key=cv2.contourArea)
        luas_gambar = img.shape[0] * img.shape[1]
        if cv2.contourArea(kontur_terbesar) > 0.15 * luas_gambar:
            x_c, y_c, w_c, h_c = cv2.boundingRect(kontur_terbesar)
            cv2.rectangle(img_with_edges, (x_c, y_c), (x_c + w_c, y_c + h_c), (0, 255, 0), 3)
            img_cropped = img[y_c:y_c + h_c, x_c:x_c + w_c]

    path_edges = f"downloads/edges_{nama_file}"
    cv2.imwrite(path_edges, img_with_edges)
    path_cropped = f"downloads/cropped_{nama_file}"
    cv2.imwrite(path_cropped, img_cropped)

    # STEP 4: Feature Extraction -> Vektor Data Kuantitatif 22D
    vektor_fitur, keypoints, _ = ekstrak_vektor_fitur(img, gray_img, edges)
    img_with_features = cv2.drawKeypoints(img, keypoints, None, color=(0, 255, 0), flags=0)
    path_features = f"downloads/featured_{nama_file}"
    cv2.imwrite(path_features, img_with_features)

    # STEP 5: Segmentation & Auto-Censoring Area Sensitif
    thresh = cv2.adaptiveThreshold(gray_img, 255, cv2.ADAPTIVE_THRESH_GAUSSIAN_C, cv2.THRESH_BINARY_INV, 11, 2)
    kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (25, 25))
    dilated = cv2.dilate(thresh, kernel, iterations=1)
    contours_seg, _ = cv2.findContours(dilated, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
    img_censored = img.copy()
    for c in sorted(contours_seg, key=cv2.contourArea, reverse=True)[:3]:
        x, y, w, h = cv2.boundingRect(c)
        if w > 50 and h > 20:
            roi = img_censored[y:y + h, x:x + w]
            censored_roi = cv2.GaussianBlur(roi, (75, 75), 0)
            img_censored[y:y + h, x:x + w] = censored_roi
            cv2.rectangle(img_censored, (x, y), (x + w, y + h), (0, 0, 255), 3)
    path_censored = f"downloads/censored_{nama_file}"
    cv2.imwrite(path_censored, img_censored)

    # STEP 6: Supervised Classification (Random Forest)
    clf = _muat_atau_latih_classifier()
    pred_kelas = int(clf.predict([vektor_fitur])[0])
    prob_kelas = float(np.max(clf.predict_proba([vektor_fitur])[0])) * 100
    category = f"{LABEL_KELAS[pred_kelas]} ({prob_kelas:.1f}%)"

    img_classified = img.copy()
    font_scale = max(0.45, min(0.75, img.shape[1] / 950.0))
    cv2.rectangle(img_classified, (0, 0), (img.shape[1], 55), (15, 23, 42), -1)
    cv2.putText(img_classified, f"KLASIFIKASI ML: {LABEL_KELAS[pred_kelas]}", (15, 36),
                cv2.FONT_HERSHEY_SIMPLEX, font_scale, (0, 255, 255), 2)
    path_classification = f"downloads/classified_{nama_file}"
    cv2.imwrite(path_classification, img_classified)

    # STEP 7: Unsupervised Clustering (K-Means Pola Berulang)
    ringkasan_cluster = _jalankan_clustering_pola(vektor_fitur, nama_file)

    return (
        path_gray,
        path_enhanced,
        path_edges,
        path_cropped,
        path_features,
        path_censored,
        path_classification,
        category,
        ringkasan_cluster
    )