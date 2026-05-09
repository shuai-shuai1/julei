"""统一口径消融实验：使用主实验同源算法类，只替换降维方式"""
import time, numpy as np, pandas as pd
from data_generation import RadarSignalGenerator
from umap_adaptive_hdbscan import UMAP_AdaptiveHDBSCAN, PCA_AdaptiveHDBSCAN, NoReduction_AdaptiveHDBSCAN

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

from sklearn.metrics import accuracy_score, adjusted_rand_score

scenarios = [(0.0, '0%', 0.00, 0.00), (0.2, '20%', 0.10, 0.20), (0.5, 'Complex', 0.20, 0.20)]
gen = RadarSignalGenerator()
algs = {
    'UMAP+优化HDBSCAN': UMAP_AdaptiveHDBSCAN(),
    'PCA+优化HDBSCAN': PCA_AdaptiveHDBSCAN(),
    '无降维+优化HDBSCAN': NoReduction_AdaptiveHDBSCAN(),
}
results = {'noise': [], 'method': [], 'accuracy': [], 'ari': [], 'time': []}

for noise, label, lr, ir in scenarios:
    print(f'--- {label} ---')
    X, y = gen.generate(noise_level=noise, loss_rate=lr, interleaving_rate=ir)
    for name, alg in algs.items():
        print(f'  {name}...', end=' ')
        t0 = time.time()
        out = alg.run(X, hint_noise_level=noise, hint_loss_rate=lr, hint_interleaving_rate=ir)
        lab = out[0] if isinstance(out, tuple) else out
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
