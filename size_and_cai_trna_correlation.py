import pandas as pd
from scipy.stats import spearmanr

# === Load file ===
file_path = "tRNAs_virulent_phages.xlsx"
df = pd.read_excel(file_path)

# === Clean column names (optional but safe) ===
df.columns = df.columns.str.strip()

# === Trim whitespace in accession column (important) ===
# change column name if yours is different
df['Accession'] = df['Accession'].astype(str).str.strip()

# === Ensure numeric columns ===
df['tRNA_count'] = pd.to_numeric(df['tRNA_count'], errors='coerce')
df['Genome_size'] = pd.to_numeric(df['Genome_size'], errors='coerce')
df['CAI'] = pd.to_numeric(df['CAI'], errors='coerce')

# === Create binary tRNA presence ===
df['tRNA_presence'] = (df['tRNA_count'] > 0).astype(int)

# === Drop missing values for each test ===
df_size = df[['Genome_size', 'tRNA_count']].dropna()
df_cai = df[['CAI', 'tRNA_presence']].dropna()

# === 1. Genome size vs tRNA count ===
rho_size, p_size = spearmanr(df_size['Genome_size'], df_size['tRNA_count'])

# === 2. CAI vs tRNA presence ===
rho_cai, p_cai = spearmanr(df_cai['CAI'], df_cai['tRNA_presence'])

# === Print results ===
print("Genome size vs tRNA count:")
print(f"Spearman rho = {rho_size:.3f}, p = {p_size:.4f}\n")

print("CAI vs tRNA presence:")
print(f"Spearman rho = {rho_cai:.3f}, p = {p_cai:.4f}")
