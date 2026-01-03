# Allergy MultiModal Discovery 🌍🔬

**Machine Learning-Driven Biomarker Discovery and Drug Repurposing for Allergic Diseases**

This repository contains the complete computational pipeline for the study: **"Machine Learning Analysis of Real Transcriptomic Data Identifies Periostin as a Universal Biomarker Across Allergic Diseases"**. We leverage real-world transcriptomic data from NCBI GEO to identify cross-phenotype biomarkers and prioritize drug repurposing candidates.

## 📌 Project Overview

*   **Objective**: To identify universal biomarkers shared across asthma, allergic rhinitis, and atopic dermatitis and translate them into therapeutic opportunities.
*   **Methodology**: Supervised machine learning (XGBoost, Random Forest, Logistic Regression) on transcriptomic data.
*   **Key Findings**:
    *   **Periostin (POSTN)** identified as the top discriminator (35.5% importance).
    *   **JAK2** and **FCER1A** validated as secondary targets.
    *   **Zileuton** and **Thrombomodulin** identified as novel repurposing candidates.
*   **Validation**: Confirmed cross-tissue generalizability (Bronchial → Nasal Epithelium) with AUC 0.76.

## 📂 Data Sources

This study relies on publicly available data from the **NCBI Gene Expression Omnibus (GEO)**:

| Dataset | Phenotype | Tissue | Sample Size | Role |
| :--- | :--- | :--- | :--- | :--- |
| **GSE4302** | Asthma vs. Healthy | Bronchial Epithelium | n=102 | Discovery / Training |
| **GSE19187** | Allergic Rhinitis | Nasal Epithelium | n=38 | External Validation |
| **GSE48000** | Thrombosis (Bee Sting) | Blood | n=132 | Drug Discovery Validation |

## 🚀 Getting Started

### Prerequisites
*   Python 3.8+
*   Git

### Installation

1.  **Clone the repository**:
    ```bash
    git clone https://github.com/hssling/Allergy_MultiModal_Discovery.git
    cd Allergy_MultiModal_Discovery
    ```

2.  **Install dependencies**:
    ```bash
    pip install -r requirements.txt
    ```

## 🛠️ Pipeline Usage

### 1. Data Analysis & ML Training
Run the core biomarker discovery pipeline using real GEO data:
```bash
python run_real_geo_ml.py
```
*   **Input**: Downloads GSE4302/GSE19187 directly from GEO.
*   **Output**: Generates `outputs/tables/ml_validation_metrics.json` and feature importance plots.

### 2. Drug Repurposing
Execute the drug discovery module to map biomarkers to therapeutic targets:
```bash
python run_drug_discovery_pipeline.py
```
*   **Output**: Ranks drug candidates (e.g., Zileuton, Natalizumab) and generates `outputs/figures/DrugDiscovery_*.png`.

### 3. Manuscript Generation
Generate the fully formatted manuscripts with results embedded:
```bash
# Biomarker Manuscript (Asia Pacific Allergy format)
python generate_real_geo_manuscript.py

# Drug Discovery Manuscript (ADMET/Frontiers format)
python generate_drug_discovery_enhanced.py
```
*   **Output**: DOCX files in `manuscripts/`.

## 📊 Directory Structure
```
Allergy_MultiModal_Discovery/
├── data/                   # Raw GEO data (downloaded automatically)
├── manuscripts/            # Generated DOCX manuscripts & figures
├── modules/                # Helper Python modules (ML, plotting)
├── outputs/
│   ├── figures/            # Generated high-res plots (PNG)
│   └── tables/             # CSV/JSON results
├── run_real_geo_ml.py      # Main ML pipeline
├── run_drug_discovery_pipeline.py # Drug repurposing pipeline
└── requirements.txt        # Python dependencies
```

## 📜 Reproducibility
The pipeline uses fixed random seeds and standardized preprocessing to ensure reproducibility.
*   **CI/CD**: A GitHub Actions workflow (`.github/workflows/reproduction.yml`) is included to verify environmental setup and dependency installation.

## 🤝 Citation
If you use this code or data, please cite the original GEO submitters and our manuscript (in press).

## 📄 License
MIT License. See `LICENSE` for details.

---
*Maintained by Dr. Siddalingaiah H S*
