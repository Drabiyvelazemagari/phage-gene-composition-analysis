import pandas as pd
import numpy as np
from math import sqrt

print("Starting CGD analysis...")

file = "prophage_matrix.xlsx"

try:
    df = pd.read_excel(file, sheet_name=0, header=None)
except Exception as e:
    print("Error reading file:", e)
    exit()

print("Matrix loaded")
print("Matrix shape:", df.shape)

n_genomes = df.shape[0] // 2
print("Detected genomes:", n_genomes)

pairs = []
nss_pairs = 0

for i in range(n_genomes):
    for j in range(i+1, n_genomes):

        id_val = df.iloc[2*i, j]
        cov_val = df.iloc[2*i+1, j]

        if str(id_val).strip() == "NSS" or str(cov_val).strip() == "NSS":
            pairs.append(sqrt(2))
            nss_pairs += 1
            continue

        if str(id_val).strip() == "-" or str(cov_val).strip() == "-":
            continue

        try:
            id_val = float(str(id_val).replace("≤","").replace("<",""))
            cov_val = float(str(cov_val).replace("≤","").replace("<",""))
        except:
            continue

        d_id = 1 - id_val/100
        d_cov = 1 - cov_val/100

        cgd = sqrt(d_id**2 + d_cov**2)

        pairs.append(cgd)

pairs = np.array(pairs)

total_pairs = n_genomes*(n_genomes-1)//2

print("\nRESULTS")
print("Total genomes:", n_genomes)
print("Total comparisons:", total_pairs)
print("NSS pairs:", nss_pairs)
print("Valid pairs:", total_pairs - nss_pairs)
print("NSS proportion:", nss_pairs/total_pairs)

print("\nCGD statistics")
print("Mean:", np.mean(pairs))
print("Median:", np.median(pairs))
print("SD:", np.std(pairs, ddof=1))
print("Q1:", np.percentile(pairs,25))
print("Q3:", np.percentile(pairs,75))
print("Max:", np.max(pairs))