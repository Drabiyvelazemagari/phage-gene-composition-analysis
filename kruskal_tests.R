# ==========================================
# Kruskal–Wallis + Wilcoxon + Cliff's delta
# Phage lifestyle codon usage analysis
# ==========================================

library(readxl)
library(dplyr)
library(effsize)

# ------------------------------------------
# Working directory
# ------------------------------------------

setwd("C:/Users/User/Desktop/phage_permanova")

# ------------------------------------------
# Load datasets
# ------------------------------------------

virulent  <- read_excel("gene_all_virulent.xlsx")
temperate <- read_excel("gene_all_temperate.xlsx")
prophage  <- read_excel("gene_all_prophage.xlsx")

# ------------------------------------------
# Add lifestyle column
# ------------------------------------------

virulent$lifestyle  <- "virulent"
temperate$lifestyle <- "temperate"
prophage$lifestyle  <- "prophage"

# ------------------------------------------
# Merge datasets
# ------------------------------------------

all_genes <- bind_rows(virulent, temperate, prophage)

# ------------------------------------------
# Rename columns (important)
# ------------------------------------------

all_genes <- all_genes %>%
  rename(
    nt  = `Gene length (nt)`,
    GC  = `%GC`,
    GC1 = `%GC1`,
    GC2 = `%GC2`,
    GC3 = `%GC3`
  )

# ------------------------------------------
# Variables to analyze
# ------------------------------------------

variables <- c("nt","CAI","Nc","GC","GC1","GC2","GC3")

# ------------------------------------------
# Main analysis loop
# ------------------------------------------

for(v in variables){

  cat("\n====================================\n")
  cat("Variable:", v, "\n")

  formula <- as.formula(paste(v, "~ lifestyle"))

  # Kruskal–Wallis test
  kw <- kruskal.test(formula, data = all_genes)
  print(kw)

  # epsilon-squared effect size
  H <- as.numeric(kw$statistic)
  k <- length(unique(all_genes$lifestyle))
  N <- nrow(all_genes)

  epsilon_sq <- (H - k + 1)/(N - k)

  cat("epsilon² =", epsilon_sq, "\n")

  # Pairwise tests
  if(kw$p.value < 0.05){

    cat("\nPairwise Wilcoxon tests (Holm correction):\n")

    pw <- pairwise.wilcox.test(
      all_genes[[v]],
      all_genes$lifestyle,
      p.adjust.method = "holm"
    )

    print(pw)

    cat("\nCliff's delta effect sizes:\n")

    subset_vt <- all_genes[all_genes$lifestyle %in% c("virulent","temperate"),]
    print(cliff.delta(subset_vt[[v]] ~ subset_vt$lifestyle))

    subset_vp <- all_genes[all_genes$lifestyle %in% c("virulent","prophage"),]
    print(cliff.delta(subset_vp[[v]] ~ subset_vp$lifestyle))

    subset_tp <- all_genes[all_genes$lifestyle %in% c("temperate","prophage"),]
    print(cliff.delta(subset_tp[[v]] ~ subset_tp$lifestyle))

  }

}