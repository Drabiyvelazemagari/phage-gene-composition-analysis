# PERMANOVA analysis of gene-level compositional metrics
# Phage lifestyle comparison: virulent vs temperate vs prophage

# Load libraries
library(readxl)
library(vegan)

# Set working directory
setwd("C:/Users/User/Desktop/phage_permanova")

# Read datasets
virulent  <- read_excel("gene_all_virulent.xlsx")
temperate <- read_excel("gene_all_temperate.xlsx")
prophage  <- read_excel("gene_all_prophage.xlsx")

# Add lifestyle labels
virulent$lifestyle  <- "virulent"
temperate$lifestyle <- "temperate"
prophage$lifestyle  <- "prophage"

# Check dataset sizes
nrow(virulent)
nrow(temperate)
nrow(prophage)

# Balance datasets by sampling
set.seed(123)

virulent_sample  <- virulent[sample(nrow(virulent),1953),]
prophage_sample  <- prophage[sample(nrow(prophage),1953),]
temperate_sample <- temperate

# Combine datasets
all_genes <- rbind(
  virulent_sample,
  temperate_sample,
  prophage_sample
)

# Select metrics
metrics <- all_genes[,c(
  "Gene length (nt)",
  "CAI",
  "Nc",
  "%GC",
  "%GC1",
  "%GC2",
  "%GC3"
)]

# Standardize variables
metrics_scaled <- scale(metrics)

# Distance matrix
dist_matrix <- dist(metrics_scaled, method="euclidean")

# Global PERMANOVA
adonis2(
  dist_matrix ~ lifestyle,
  data = all_genes,
  permutations = 999
)

# Test dispersion differences (PERMDISP)
bd <- betadisper(dist_matrix, all_genes$lifestyle)
anova(bd)

# -------------------------------
# Pairwise PERMANOVA comparisons
# -------------------------------

# Virulent vs Temperate
vt <- all_genes[all_genes$lifestyle %in% c("virulent","temperate"),]

metrics_vt <- vt[,c(
  "Gene length (nt)",
  "CAI",
  "Nc",
  "%GC",
  "%GC1",
  "%GC2",
  "%GC3"
)]

metrics_vt_scaled <- scale(metrics_vt)
dist_vt <- dist(metrics_vt_scaled, method="euclidean")

adonis2(
  dist_vt ~ lifestyle,
  data = vt,
  permutations = 999
)

# Virulent vs Prophage
vp <- all_genes[all_genes$lifestyle %in% c("virulent","prophage"),]

metrics_vp <- vp[,c(
  "Gene length (nt)",
  "CAI",
  "Nc",
  "%GC",
  "%GC1",
  "%GC2",
  "%GC3"
)]

metrics_vp_scaled <- scale(metrics_vp)
dist_vp <- dist(metrics_vp_scaled, method="euclidean")

adonis2(
  dist_vp ~ lifestyle,
  data = vp,
  permutations = 999
)

# Temperate vs Prophage
tp <- all_genes[all_genes$lifestyle %in% c("temperate","prophage"),]

metrics_tp <- tp[,c(
  "Gene length (nt)",
  "CAI",
  "Nc",
  "%GC",
  "%GC1",
  "%GC2",
  "%GC3"
)]

metrics_tp_scaled <- scale(metrics_tp)
dist_tp <- dist(metrics_tp_scaled, method="euclidean")

adonis2(
  dist_tp ~ lifestyle,
  data = tp,
  permutations = 999
)