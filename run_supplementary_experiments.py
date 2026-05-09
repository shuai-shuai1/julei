"""
补充实验脚本：
1. PCA消融实验
2. 降维有效性对比（Silhouette Score）
3. 参数敏感性：n_nb, d_emb, k_knn
"""
import os
import time
import numpy as np
import pandas as pd
from sklearn.decomposition import PCA
from sklearn.manifold import TSNE
from sklearn.metrics import silhouette_score, adjusted_rand_score, accuracy_score
from sklearn.preprocessing import RobustScaler
from sklearn.neighbors import KNeighborsClassifier
import umap
import hdbscan

from data_generation import RadarSignalGenerator
from umap_adaptive_hdbscan import UMAP_AdaptiveHDBSCAN, _physics_transform

RESULT_DIR = os.path.join(os.path.dirname(__file__), "result")
os.makedirs(RESULT_DIR, exist_ok=True)


def _map_labels(y_true, y_pred):
    labels = np.unique(y_pred)
    new_preds = np.zeros_like(y_pred)
    for label in labels:
        if label == -1:
            new_preds[y_pred == label] = -1
            continue
        mask = y_pred == label
        true_labels_in_cluster = y_true[mask]
        valid_true = true_labels_in_cluster[true_labels_in_cluster != -1]
        if len(valid_true) > 0:
            counts = np.bincount(valid_true.astype(int))
            most_common = np.argmax(counts)
            new_preds[mask] = most_common
        else:
            new_preds[mask] = -1
    return new_preds


def run_pca_ablation():
    """PCA消融实验：无降维 / PCA / UMAP，配合优化HDBSCAN"""
    print("=" * 60)
    print("PCA消融实验")
    print("=" * 60)

    scenarios = [
        (0.0, "0%", 0.00, 0.00),
        (0.2, "20%", 0.10, 0.20),
        (0.5, "Complex", 0.20, 0.20),
    ]
    gen = RadarSignalGenerator()
    results = {"noise": [], "method": [], "accuracy": [], "ari": [], "time": []}

    for noise, label, loss_rate, interleaving_rate in scenarios:
        print(f"\n--- 场景: {label} ---")
        X, y_true = gen.generate(
            noise_level=noise, loss_rate=loss_rate, interleaving_rate=interleaving_rate
        )

        # 物理变换
        X_feat = _physics_transform(X, include_toa=True)
        X_scaled = RobustScaler().fit_transform(X_feat)

        # 1. 无降维 + 优化HDBSCAN
        print("  运行: 无降维+优化HDBSCAN...")
        t0 = time.time()
        clusterer0 = hdbscan.HDBSCAN(min_cluster_size=20, min_samples=5)
        labels0 = clusterer0.fit_predict(X_scaled)
        t0 = time.time() - t0
        mapped0 = _map_labels(y_true, labels0)
        acc0 = accuracy_score(y_true, mapped0)
        ari0 = adjusted_rand_score(y_true, mapped0)
        print(f"    Acc={acc0:.4f}, ARI={ari0:.4f}, Time={t0:.2f}s")
        results["noise"].append(label)
        results["method"].append("无降维+优化HDBSCAN")
        results["accuracy"].append(acc0)
        results["ari"].append(ari0)
        results["time"].append(t0)

        # 2. PCA降维 + 优化HDBSCAN
        print("  运行: PCA+优化HDBSCAN...")
        t1 = time.time()
        pca = PCA(n_components=3, random_state=42)
        X_pca = pca.fit_transform(X_scaled)
        clusterer1 = hdbscan.HDBSCAN(min_cluster_size=10, min_samples=1)
        labels1 = clusterer1.fit_predict(X_pca)
        t1 = time.time() - t1
        mapped1 = _map_labels(y_true, labels1)
        acc1 = accuracy_score(y_true, mapped1)
        ari1 = adjusted_rand_score(y_true, mapped1)
        print(f"    Acc={acc1:.4f}, ARI={ari1:.4f}, Time={t1:.2f}s")
        results["noise"].append(label)
        results["method"].append("PCA+优化HDBSCAN")
        results["accuracy"].append(acc1)
        results["ari"].append(ari1)
        results["time"].append(t1)

        # 3. UMAP+优化HDBSCAN（本文方法）
        print("  运行: UMAP+优化HDBSCAN（本文方法）...")
        t2 = time.time()
        alg = UMAP_AdaptiveHDBSCAN()
        labels2, _ = alg.run(
            X,
            hint_noise_level=noise,
            hint_loss_rate=loss_rate,
            hint_interleaving_rate=interleaving_rate,
        )
        t2 = time.time() - t2
        mapped2 = _map_labels(y_true, labels2)
        acc2 = accuracy_score(y_true, mapped2)
        ari2 = adjusted_rand_score(y_true, mapped2)
        print(f"    Acc={acc2:.4f}, ARI={ari2:.4f}, Time={t2:.2f}s")
        results["noise"].append(label)
        results["method"].append("UMAP+优化HDBSCAN")
        results["accuracy"].append(acc2)
        results["ari"].append(ari2)
        results["time"].append(t2)

    df = pd.DataFrame(results)
    out_path = os.path.join(RESULT_DIR, "ablation", "pca_ablation_results.csv")
    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    df.to_csv(out_path, index=False)
    print(f"\nPCA消融实验完成，结果保存至: {out_path}")
    return df


def run_dim_reduction_effectiveness():
    """降维有效性对比：Silhouette Score"""
    print("\n" + "=" * 60)
    print("降维有效性对比（Silhouette Score）")
    print("=" * 60)

    scenarios = [
        (0.0, "0%", 0.00, 0.00),
        (0.5, "Complex", 0.20, 0.20),
    ]
    gen = RadarSignalGenerator()
    results = {"noise": [], "method": [], "silhouette": [], "accuracy": [], "ari": []}

    for noise, label, loss_rate, interleaving_rate in scenarios:
        print(f"\n--- 场景: {label} ---")
        X, y_true = gen.generate(
            noise_level=noise, loss_rate=loss_rate, interleaving_rate=interleaving_rate
        )
        X_feat = _physics_transform(X, include_toa=True)
        X_scaled = RobustScaler().fit_transform(X_feat)

        # PCA
        print("  PCA...")
        pca = PCA(n_components=3, random_state=42)
        X_pca = pca.fit_transform(X_scaled)
        sil_pca = silhouette_score(X_pca, y_true)
        cl_pca = hdbscan.HDBSCAN(min_cluster_size=10, min_samples=1)
        lab_pca = cl_pca.fit_predict(X_pca)
        mapped_pca = _map_labels(y_true, lab_pca)
        acc_pca = accuracy_score(y_true, mapped_pca)
        ari_pca = adjusted_rand_score(y_true, mapped_pca)
        print(f"    Silhouette={sil_pca:.4f}, Acc={acc_pca:.4f}, ARI={ari_pca:.4f}")
        results["noise"].append(label)
        results["method"].append("PCA")
        results["silhouette"].append(sil_pca)
        results["accuracy"].append(acc_pca)
        results["ari"].append(ari_pca)

        # t-SNE
        print("  t-SNE...")
        tsne = TSNE(n_components=2, random_state=42, perplexity=30, init="pca", learning_rate="auto")
        X_tsne = tsne.fit_transform(X_scaled)
        sil_tsne = silhouette_score(X_tsne, y_true)
        cl_tsne = hdbscan.HDBSCAN(min_cluster_size=10, min_samples=1)
        lab_tsne = cl_tsne.fit_predict(X_tsne)
        mapped_tsne = _map_labels(y_true, lab_tsne)
        acc_tsne = accuracy_score(y_true, mapped_tsne)
        ari_tsne = adjusted_rand_score(y_true, mapped_tsne)
        print(f"    Silhouette={sil_tsne:.4f}, Acc={acc_tsne:.4f}, ARI={ari_tsne:.4f}")
        results["noise"].append(label)
        results["method"].append("t-SNE")
        results["silhouette"].append(sil_tsne)
        results["accuracy"].append(acc_tsne)
        results["ari"].append(ari_tsne)

        # UMAP
        print("  UMAP...")
        reducer = umap.UMAP(n_neighbors=20, min_dist=0.05, n_components=3, metric="cosine", random_state=42)
        X_umap = reducer.fit_transform(X_scaled)
        sil_umap = silhouette_score(X_umap, y_true)
        cl_umap = hdbscan.HDBSCAN(min_cluster_size=10, min_samples=1)
        lab_umap = cl_umap.fit_predict(X_umap)
        mapped_umap = _map_labels(y_true, lab_umap)
        acc_umap = accuracy_score(y_true, mapped_umap)
        ari_umap = adjusted_rand_score(y_true, mapped_umap)
        print(f"    Silhouette={sil_umap:.4f}, Acc={acc_umap:.4f}, ARI={ari_umap:.4f}")
        results["noise"].append(label)
        results["method"].append("UMAP")
        results["silhouette"].append(sil_umap)
        results["accuracy"].append(acc_umap)
        results["ari"].append(ari_umap)

    df = pd.DataFrame(results)
    out_path = os.path.join(RESULT_DIR, "ablation", "dim_reduction_effectiveness.csv")
    df.to_csv(out_path, index=False)
    print(f"\n降维有效性实验完成，结果保存至: {out_path}")
    return df


def run_sensitivity_n_nb():
    """UMAP邻域大小 n_nb 敏感性"""
    print("\n" + "=" * 60)
    print("参数敏感性: UMAP邻域大小 n_nb")
    print("=" * 60)

    scenarios = [
        (0.0, "0%", 0.00, 0.00),
        (0.5, "Complex", 0.20, 0.20),
    ]
    n_nb_values = [10, 15, 20, 30, 40]
    gen = RadarSignalGenerator()
    results = {"noise": [], "n_nb": [], "accuracy": [], "ari": []}

    for noise, label, loss_rate, interleaving_rate in scenarios:
        print(f"\n--- 场景: {label} ---")
        X, y_true = gen.generate(
            noise_level=noise, loss_rate=loss_rate, interleaving_rate=interleaving_rate
        )
        X_feat = _physics_transform(X, include_toa=True)
        X_scaled = RobustScaler().fit_transform(X_feat)

        for n_nb in n_nb_values:
            reducer = umap.UMAP(
                n_neighbors=n_nb, min_dist=0.05, n_components=3,
                metric="cosine", random_state=42
            )
            X_emb = reducer.fit_transform(X_scaled)
            clusterer = hdbscan.HDBSCAN(min_cluster_size=10, min_samples=1)
            labels = clusterer.fit_predict(X_emb)
            mapped = _map_labels(y_true, labels)
            acc = accuracy_score(y_true, mapped)
            ari = adjusted_rand_score(y_true, mapped)
            print(f"    n_nb={n_nb}: Acc={acc:.4f}, ARI={ari:.4f}")
            results["noise"].append(label)
            results["n_nb"].append(n_nb)
            results["accuracy"].append(acc)
            results["ari"].append(ari)

    df = pd.DataFrame(results)
    out_path = os.path.join(RESULT_DIR, "ablation", "sensitivity_n_nb.csv")
    df.to_csv(out_path, index=False)
    print(f"\nn_nb敏感性实验完成，结果保存至: {out_path}")
    return df


def run_sensitivity_d_emb():
    """UMAP嵌入维数 d_emb 敏感性"""
    print("\n" + "=" * 60)
    print("参数敏感性: UMAP嵌入维数 d_emb")
    print("=" * 60)

    scenarios = [
        (0.0, "0%", 0.00, 0.00),
        (0.5, "Complex", 0.20, 0.20),
    ]
    d_emb_values = [2, 3, 5, 8]
    gen = RadarSignalGenerator()
    results = {"noise": [], "d_emb": [], "accuracy": [], "ari": []}

    for noise, label, loss_rate, interleaving_rate in scenarios:
        print(f"\n--- 场景: {label} ---")
        X, y_true = gen.generate(
            noise_level=noise, loss_rate=loss_rate, interleaving_rate=interleaving_rate
        )
        X_feat = _physics_transform(X, include_toa=True)
        X_scaled = RobustScaler().fit_transform(X_feat)

        for d_emb in d_emb_values:
            reducer = umap.UMAP(
                n_neighbors=20, min_dist=0.05, n_components=d_emb,
                metric="cosine", random_state=42
            )
            X_emb = reducer.fit_transform(X_scaled)
            clusterer = hdbscan.HDBSCAN(min_cluster_size=10, min_samples=1)
            labels = clusterer.fit_predict(X_emb)
            mapped = _map_labels(y_true, labels)
            acc = accuracy_score(y_true, mapped)
            ari = adjusted_rand_score(y_true, mapped)
            print(f"    d_emb={d_emb}: Acc={acc:.4f}, ARI={ari:.4f}")
            results["noise"].append(label)
            results["d_emb"].append(d_emb)
            results["accuracy"].append(acc)
            results["ari"].append(ari)

    df = pd.DataFrame(results)
    out_path = os.path.join(RESULT_DIR, "ablation", "sensitivity_d_emb.csv")
    df.to_csv(out_path, index=False)
    print(f"\nd_emb敏感性实验完成，结果保存至: {out_path}")
    return df


def run_sensitivity_k_knn():
    """KNN近邻数 k_knn 敏感性"""
    print("\n" + "=" * 60)
    print("参数敏感性: KNN近邻数 k_knn")
    print("=" * 60)

    scenarios = [
        (0.0, "0%", 0.00, 0.00),
        (0.5, "Complex", 0.20, 0.20),
    ]
    k_knn_values = [3, 5, 7, 10, 15]
    gen = RadarSignalGenerator()
    results = {"noise": [], "k_knn": [], "accuracy": [], "ari": []}

    for noise, label, loss_rate, interleaving_rate in scenarios:
        print(f"\n--- 场景: {label} ---")
        X, y_true = gen.generate(
            noise_level=noise, loss_rate=loss_rate, interleaving_rate=interleaving_rate
        )

        # 先用UMAP+HDBSCAN得到基础聚类结果
        alg = UMAP_AdaptiveHDBSCAN()
        base_labels, X_emb = alg.run(
            X, hint_noise_level=noise, hint_loss_rate=loss_rate,
            hint_interleaving_rate=interleaving_rate
        )

        # 获取内点和噪声点
        noise_mask = base_labels == -1
        clean_mask = ~noise_mask

        if np.sum(noise_mask) == 0 or np.sum(clean_mask) == 0:
            print(f"    跳过：无噪声点或无内点")
            continue

        X_feat = _physics_transform(X, include_toa=True)
        X_scaled = RobustScaler().fit_transform(X_feat)

        for k_knn in k_knn_values:
            # 模拟不同k值的KNN召回
            labels_copy = base_labels.copy()
            X_train = X_emb[clean_mask]
            y_train = base_labels[clean_mask]
            X_outliers = X_emb[noise_mask]

            if len(X_train) > k_knn:
                knn = KNeighborsClassifier(n_neighbors=k_knn)
                knn.fit(X_train, y_train)
                outlier_indices = np.where(noise_mask)[0]
                for idx_pos, idx in enumerate(outlier_indices):
                    neighbors_idx = knn.kneighbors(
                        X_outliers[idx_pos].reshape(1, -1), return_distance=False
                    )[0]
                    neighbors_labels = y_train[neighbors_idx]
                    if neighbors_labels.size == 0:
                        continue
                    valid_neighbors = neighbors_labels[neighbors_labels != -1]
                    if valid_neighbors.size == 0:
                        continue
                    vals, counts = np.unique(valid_neighbors, return_counts=True)
                    j = int(np.argmax(counts))
                    maj_label = int(vals[j])
                    maj_ratio = float(counts[j]) / float(neighbors_labels.size)
                    if maj_label != -1 and maj_ratio >= 0.65:
                        labels_copy[idx] = maj_label

            mapped = _map_labels(y_true, labels_copy)
            acc = accuracy_score(y_true, mapped)
            ari = adjusted_rand_score(y_true, mapped)
            print(f"    k_knn={k_knn}: Acc={acc:.4f}, ARI={ari:.4f}")
            results["noise"].append(label)
            results["k_knn"].append(k_knn)
            results["accuracy"].append(acc)
            results["ari"].append(ari)

    df = pd.DataFrame(results)
    out_path = os.path.join(RESULT_DIR, "ablation", "sensitivity_k_knn.csv")
    df.to_csv(out_path, index=False)
    print(f"\nk_knn敏感性实验完成，结果保存至: {out_path}")
    return df


if __name__ == "__main__":
    print("开始补充实验...")
    print()

    # 1. PCA消融
    df_pca = run_pca_ablation()

    # 2. 降维有效性
    df_dim = run_dim_reduction_effectiveness()

    # 3. 参数敏感性
    df_nn = run_sensitivity_n_nb()
    df_de = run_sensitivity_d_emb()
    df_kk = run_sensitivity_k_knn()

    print("\n" + "=" * 60)
    print("所有补充实验完成！")
    print("=" * 60)
    print(f"\n结果文件:")
    print(f"  - result/ablation/pca_ablation_results.csv")
    print(f"  - result/ablation/dim_reduction_effectiveness.csv")
    print(f"  - result/ablation/sensitivity_n_nb.csv")
    print(f"  - result/ablation/sensitivity_d_emb.csv")
    print(f"  - result/ablation/sensitivity_k_knn.csv")
