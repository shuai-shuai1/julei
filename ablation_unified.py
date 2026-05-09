"""统一口径消融实验：完整自适应流程，只替换降维方式，d_emb=3统一"""
import time, numpy as np, pandas as pd
from sklearn.decomposition import PCA
from sklearn.preprocessing import RobustScaler
from sklearn.metrics import accuracy_score, adjusted_rand_score
from sklearn.neighbors import KNeighborsClassifier, LocalOutlierFactor
from sklearn.cluster import KMeans
import umap, hdbscan
from data_generation import RadarSignalGenerator
from umap_adaptive_hdbscan import _physics_transform

def map_labels(y_true, y_pred):
    labels = np.unique(y_pred)
    new_preds = np.zeros_like(y_pred)
    for label in labels:
        if label == -1:
            new_preds[y_pred == label] = -1
            continue
        mask = y_pred == label
        tv = y_true[mask]
        vt = tv[tv != -1]
        if len(vt) > 0:
            new_preds[mask] = np.argmax(np.bincount(vt.astype(int)))
        else:
            new_preds[mask] = -1
    return new_preds

def run_with_reducer(X, hint_noise, hint_loss, hint_inter, reducer_type='umap'):
    est_noise = 0.0 if hint_noise is None else float(hint_noise)
    est_inter = 0.2 if hint_inter is None else float(hint_inter)
    contamination = np.clip(est_noise + 0.25 * est_inter, 0.05, 0.35)
    if 0.15 <= est_noise < 0.35:
        contamination = float(np.clip(contamination * 0.9, 0.05, 0.28))
    if est_noise >= 0.35:
        contamination = min(contamination, 0.25)
    lof_n = 26 if est_noise >= 0.35 else 25
    lof = LocalOutlierFactor(n_neighbors=lof_n, contamination=contamination)
    is_inlier = lof.fit_predict(X) == 1
    X_clean = X[is_inlier]
    indices_clean = np.where(is_inlier)[0]
    indices_outlier = np.where(~is_inlier)[0]
    scaler = RobustScaler()
    X_clean_scaled = scaler.fit_transform(X_clean)

    nn = max(15, 50 - int(30 * contamination))
    md = 0.0 if est_noise < 0.35 else 0.02
    nc = 3  # 统一3维
    is_complex = est_noise >= 0.35
    target_clusters = 5

    def make_reducer():
        if reducer_type == 'umap':
            return umap.UMAP(n_neighbors=nn, min_dist=md, n_components=nc, random_state=42, metric='euclidean')
        elif reducer_type == 'pca':
            return PCA(n_components=nc, random_state=42)
        return None

    def cluster_search(X_emb, mcs_list, ms_list):
        best_l = None
        best_s = -float('inf')
        best_c = None
        for mcs in mcs_list:
            for ms in ms_list:
                c = hdbscan.HDBSCAN(min_cluster_size=mcs, min_samples=ms, prediction_data=True)
                l = c.fit_predict(X_emb)
                n = len(np.unique(l[l != -1]))
                if n < 2:
                    continue
                s = (-abs(n - target_clusters) * 50) + (1000 if n == target_clusters else 0)
                try:
                    s += c.relative_validity_ * 20
                except:
                    pass
                if s > best_s:
                    best_s = s
                    best_l = l
                    best_c = c
        if best_l is None:
            best_c = hdbscan.HDBSCAN(min_cluster_size=20, min_samples=5, prediction_data=True)
            best_l = best_c.fit_predict(X_emb)
        return best_l, best_c

    if is_complex:
        r0 = make_reducer()
        if r0 is not None:
            X_emb0 = r0.fit_transform(X_clean_scaled)
        else:
            X_emb0 = X_clean_scaled
        best_l, _ = cluster_search(X_emb0, [20, 30, 40, 50], [10, 15, 20])

        if reducer_type == 'umap':
            r1 = umap.UMAP(n_neighbors=nn, min_dist=md, n_components=nc, random_state=42,
                           metric='euclidean', target_metric='categorical', target_weight=0.15)
            X_emb = r1.fit_transform(X_clean_scaled, y=best_l)
        else:
            X_emb = X_emb0

        best_l, clusterer = cluster_search(X_emb, [20, 30, 40, 50], [10, 15, 20])
    else:
        r0 = make_reducer()
        if r0 is not None:
            X_emb = r0.fit_transform(X_clean_scaled)
        else:
            X_emb = X_clean_scaled
        best_l, clusterer = cluster_search(X_emb, [15, 20, 30, 40], [5, 10])

    unique_signal = np.unique(best_l[best_l != -1])
    use_kmeans = (len(unique_signal) != target_clusters)
    if use_kmeans:
        mask_signal = best_l != -1
        if int(np.sum(mask_signal)) >= target_clusters:
            X_km = X_emb[mask_signal]
        else:
            X_km = X_emb
            mask_signal = np.ones(len(X_emb), dtype=bool)
        km = KMeans(n_clusters=target_clusters, random_state=42, n_init=10)
        km_labels = km.fit_predict(X_km)
        best_l_km = np.full(len(best_l), -1)
        best_l_km[np.where(mask_signal)[0]] = km_labels
        best_l = best_l_km
        kmeans_centers = km.cluster_centers_
    else:
        kmeans_centers = None

    final_labels = np.full(len(X), -1)
    final_labels[indices_clean] = best_l

    X_all_scaled = scaler.transform(X)
    if reducer_type == 'umap':
        X_emb_all = r1.transform(X_all_scaled) if is_complex else r0.transform(X_all_scaled)
    elif reducer_type == 'pca':
        X_emb_all = r0.transform(X_all_scaled)
    else:
        X_emb_all = X_all_scaled
        X_emb = X_clean_scaled  # for centers computation

    if not use_kmeans:
        try:
            ap_labels, ap_str = hdbscan.approximate_predict(clusterer, X_emb_all)
        except:
            ap_labels = np.full(len(X), -1)
            ap_str = np.zeros(len(X))
    else:
        ap_labels = np.full(len(X), -1)
        ap_str = np.zeros(len(X))

    assign_thr = float(np.clip(0.58 + 0.20 * contamination, 0.50, 0.80))
    knn_ratio_thr = float(np.clip(0.78 + 0.20 * contamination, 0.75, 0.93))
    if 0.2 <= est_noise < 0.35:
        assign_thr = float(np.clip(assign_thr + 0.02, 0.55, 0.82))
        knn_ratio_thr = float(np.clip(knn_ratio_thr + 0.02, 0.78, 0.95))
    if est_noise >= 0.35:
        assign_thr = float(np.clip(assign_thr + 0.03, 0.55, 0.85))
        knn_ratio_thr = float(np.clip(knn_ratio_thr + 0.03, 0.78, 0.95))

    centers = {}
    radii = {}
    valid = best_l != -1
    for lab in np.unique(best_l[valid]):
        pts = X_emb[best_l == lab]
        if pts.shape[0] > 0:
            c_center = np.median(pts, axis=0)
            d = np.linalg.norm(pts - c_center, axis=1)
            r_val = np.percentile(d, 95.0 if is_complex else 88.0)
            centers[int(lab)] = c_center
            radii[int(lab)] = r_val

    if len(indices_outlier) > 0 and len(np.unique(best_l[best_l != -1])) > 0:
        mask_valid = best_l != -1
        X_train = X_emb[mask_valid] if is_complex else X_clean[mask_valid]
        y_train = best_l[mask_valid]
        if len(X_train) > 0:
            k = max(5, int(15 * (1.0 - contamination)))
            if est_noise >= 0.35:
                k = max(5, int(12 * (1.0 - contamination)))
            knn = KNeighborsClassifier(n_neighbors=k)
            knn.fit(X_train, y_train)
            X_outliers = X_emb_all[indices_outlier] if is_complex else X[indices_outlier]
            alpha = 1.0
            for idx_pos, idx in enumerate(indices_outlier):
                if not use_kmeans:
                    pl = int(ap_labels[idx])
                    ps = float(ap_str[idx])
                    if pl != -1 and ps >= assign_thr:
                        ept = X_emb_all[idx]
                        if pl in centers:
                            if ps >= 0.80:
                                final_labels[idx] = pl
                            else:
                                d_pl = np.linalg.norm(ept - centers[pl])
                                if d_pl <= alpha * radii[pl]:
                                    final_labels[idx] = pl
                        else:
                            final_labels[idx] = pl
                        continue
                    neighbors_idx = knn.kneighbors(X_outliers[idx_pos].reshape(1, -1), return_distance=False)[0]
                    neighbors_labels = y_train[neighbors_idx]
                    if neighbors_labels.size > 0:
                        vals, counts = np.unique(neighbors_labels, return_counts=True)
                        j = int(np.argmax(counts))
                        maj_label = int(vals[j])
                        maj_ratio = float(counts[j]) / float(neighbors_labels.size)
                        if maj_ratio >= knn_ratio_thr:
                            ept = X_emb_all[idx]
                            if maj_label in centers:
                                d_ml = np.linalg.norm(ept - centers[maj_label])
                                if d_ml <= alpha * radii[maj_label]:
                                    final_labels[idx] = maj_label
                            else:
                                final_labels[idx] = maj_label
                if use_kmeans and kmeans_centers is not None:
                    ept = X_emb_all[idx]
                    dists = np.linalg.norm(kmeans_centers - ept, axis=1)
                    nearest = int(np.argmin(dists))
                    radius_mult = 1.35 if is_complex else 1.15
                    if nearest in radii and float(dists[nearest]) <= float(radii[nearest]) * radius_mult:
                        final_labels[idx] = nearest

    if est_noise >= 0.2:
        mask_nn = final_labels != -1
        labs_nn = final_labels[mask_nn]
        if labs_nn.size > 0:
            counts = np.bincount(labs_nn.astype(int))
            total_n = len(final_labels)
            min_size = max(10, int(0.01 * total_n)) if est_noise >= 0.35 else max(15, int(0.015 * total_n))
            for cid, cnt in enumerate(counts):
                if cnt < min_size:
                    final_labels[final_labels == cid] = -1

    return final_labels

if __name__ == '__main__':
    scenarios = [(0.0, '0%', 0.00, 0.00), (0.2, '20%', 0.10, 0.20), (0.5, 'Complex', 0.20, 0.20)]
    gen = RadarSignalGenerator()
    results = {'noise': [], 'method': [], 'accuracy': [], 'ari': [], 'time': []}

    for noise, label, lr, ir in scenarios:
        print(f'--- {label} ---')
        X, y = gen.generate(noise_level=noise, loss_rate=lr, interleaving_rate=ir)
        for method in ['none', 'pca', 'umap']:
            name = {'none': '无降维', 'pca': 'PCA', 'umap': 'UMAP'}[method]
            print(f'  {name}...', end=' ')
            t0 = time.time()
            lab = run_with_reducer(X, noise, lr, ir, reducer_type=method)
            t0 = time.time() - t0
            mapped = map_labels(y, lab)
            acc = accuracy_score(y, mapped)
            ari = adjusted_rand_score(y, mapped)
            print(f'Acc={acc:.4f}, ARI={ari:.4f}, Time={t0:.2f}s')
            results['noise'].append(label)
            results['method'].append(name)
            results['accuracy'].append(acc)
            results['ari'].append(ari)
            results['time'].append(t0)

    df = pd.DataFrame(results)
    df.to_csv('result/ablation/pca_ablation_unified.csv', index=False)
    print()
    print(df.to_string(index=False))
