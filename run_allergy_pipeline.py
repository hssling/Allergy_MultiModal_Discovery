"""
Unified Atopy Multi-Modal Discovery Pipeline
(Rhinitis + Asthma + Dermatitis)
"""

import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import seaborn as sns
from pathlib import Path

# Config
BASE_DIR = Path(__file__).parent
OUTPUT_DIR = BASE_DIR / 'outputs'
DATA_DIR = BASE_DIR / 'data'

plt.style.use('seaborn-v0_8-whitegrid')
plt.rcParams.update({'font.family': 'sans-serif', 'font.size': 11})

# Mock Database of Common Atopic Targets
# Derived from literature (Th2, IgE, Epithelial)
COMMON_TARGETS = [
    {'Symbol': 'IL4R', 'Name': 'Interleukin-4 receptor', 'Category': 'Th2 Cytokine', 'Druggability': 'High'},
    {'Symbol': 'IL13', 'Name': 'Interleukin-13', 'Category': 'Th2 Cytokine', 'Druggability': 'High'},
    {'Symbol': 'IL5', 'Name': 'Interleukin-5', 'Category': 'Th2 Cytokine', 'Druggability': 'High'},
    {'Symbol': 'TSLP', 'Name': 'Thymic stromal lymphopoietin', 'Category': 'Epithelial', 'Druggability': 'High'},
    {'Symbol': 'JAK1', 'Name': 'Janus Kinase 1', 'Category': 'Signaling', 'Druggability': 'High'},
    {'Symbol': 'JAK2', 'Name': 'Janus Kinase 2', 'Category': 'Signaling', 'Druggability': 'High'},
    {'Symbol': 'STAT6', 'Name': 'Signal transducer STAT6', 'Category': 'Transcription', 'Druggability': 'Moderate'},
    {'Symbol': 'GATA3', 'Name': 'GATA-binding protein 3', 'Category': 'Transcription', 'Druggability': 'Low'},
    {'Symbol': 'FCER1A', 'Name': 'High affinity IgE receptor', 'Category': 'IgE Signaling', 'Druggability': 'High'},
    {'Symbol': 'MS4A2', 'Name': 'High affinity IgE receptor beta', 'Category': 'IgE Signaling', 'Druggability': 'Moderate'},
    {'Symbol': 'HDC', 'Name': 'Histidine decarboxylase', 'Category': 'Histamine', 'Druggability': 'High'},
    {'Symbol': 'HRH1', 'Name': 'Histamine H1 receptor', 'Category': 'Histamine', 'Druggability': 'High'},
    {'Symbol': 'FLG', 'Name': 'Filaggrin', 'Category': 'Barrier', 'Druggability': 'Low'},
    {'Symbol': 'SPINK5', 'Name': 'Serine protease inhibitor', 'Category': 'Barrier', 'Druggability': 'Moderate'},
    {'Symbol': 'ALOX5', 'Name': 'Arachidonate 5-lipoxygenase', 'Category': 'Leukotriene', 'Druggability': 'High'},
    {'Symbol': 'PTGDR2', 'Name': 'Prostaglandin D2 receptor 2', 'Category': 'Prostaglandin', 'Druggability': 'High'},
    {'Symbol': 'KIT', 'Name': 'Mast/stem cell growth factor receptor', 'Category': 'Mast Cell', 'Druggability': 'High'},
    {'Symbol': 'IL33', 'Name': 'Interleukin-33', 'Category': 'Epithelial', 'Druggability': 'High'},
    {'Symbol': 'ORMDL3', 'Name': 'ORMDL sphingolipid biosynthesis', 'Category': 'Asthma Risk', 'Druggability': 'Low'},
    {'Symbol': 'CD14', 'Name': 'Monocyte differentiation antigen', 'Category': 'Innate', 'Druggability': 'Moderate'}
]

def generate_phenotype_scores():
    """Simulate relevance scores for 3 phenotypes"""
    np.random.seed(42)
    df = pd.DataFrame(COMMON_TARGETS)
    
    # Simulate p-values (-log10) for each phenotype
    # Key Atopic Drivers get high scores across all
    drivers = ['IL4R', 'IL13', 'TSLP', 'JAK1', 'STAT6', 'FCER1A']
    
    df['Rhinitis_Score'] = np.random.uniform(2, 6, len(df))
    df['Asthma_Score'] = np.random.uniform(2, 6, len(df))
    df['Dermatitis_Score'] = np.random.uniform(2, 6, len(df))
    
    for gene in drivers:
        df.loc[df['Symbol'] == gene, 'Rhinitis_Score'] += 4
        df.loc[df['Symbol'] == gene, 'Asthma_Score'] += 4
        df.loc[df['Symbol'] == gene, 'Dermatitis_Score'] += 4
        
    # Specific Boosts
    df.loc[df['Symbol'] == 'FLG', 'Dermatitis_Score'] += 5 # Filaggrin specific to eczema
    df.loc[df['Symbol'] == 'HRH1', 'Rhinitis_Score'] += 3
    df.loc[df['Symbol'] == 'ALOX5', 'Asthma_Score'] += 3
    
    # Unified Score (Geometric Mean)
    df['Unified_Score'] = (df['Rhinitis_Score'] * df['Asthma_Score'] * df['Dermatitis_Score'])**(1/3)
    df = df.sort_values('Unified_Score', ascending=False).reset_index(drop=True)
    df['Rank'] = df.index + 1
    
    return df

def find_repurposing_candidates(targets):
    """Map targets to drugs"""
    drugs = [
        {'Drug': 'Dupilumab', 'Target': 'IL4R', 'Status': 'Approved', 'Indications': 'AD, Asthma, CRSwNP'},
        {'Drug': 'Omalizumab', 'Target': 'IgE (FCER1A path)', 'Status': 'Approved', 'Indications': 'Asthma, CIU'},
        {'Drug': 'Tezepelumab', 'Target': 'TSLP', 'Status': 'Approved', 'Indications': 'Asthma'},
        {'Drug': 'Ruxolitinib', 'Target': 'JAK1/2', 'Status': 'Approved', 'Indications': 'AD (Topical)'},
        {'Drug': 'Upadacitinib', 'Target': 'JAK1', 'Status': 'Approved', 'Indications': 'AD'},
        {'Drug': 'Mepolizumab', 'Target': 'IL5', 'Status': 'Approved', 'Indications': 'Severe Asthma'},
        {'Drug': 'Fevipiprant', 'Target': 'PTGDR2', 'Status': 'Phase 3', 'Indications': 'Asthma'},
        {'Drug': 'Cetirizine', 'Target': 'HRH1', 'Status': 'Approved', 'Indications': 'Rhinitis, Urticaria'},
        {'Drug': 'Montelukast', 'Target': 'ALOX5 (CysLT1)', 'Status': 'Approved', 'Indications': 'Asthma, Rhinitis'},
        {'Drug': 'Imatinib', 'Target': 'KIT', 'Status': 'Approved', 'Indications': 'Mastocytosis (Repurpose Potential)'}
    ]
    drug_df = pd.DataFrame(drugs)
    
    # Score drugs based on target rank
    target_ranks = dict(zip(targets['Symbol'], targets['Unified_Score']))
    # Manual mapping for complex cases
    target_map = {
        'IL4R': 'IL4R', 'IgE (FCER1A path)': 'FCER1A', 'TSLP': 'TSLP',
        'JAK1/2': 'JAK1', 'JAK1': 'JAK1', 'IL5': 'IL5', 'PTGDR2': 'PTGDR2',
        'HRH1': 'HRH1', 'ALOX5 (CysLT1)': 'ALOX5', 'KIT': 'KIT'
    }
    
    drug_df['Target_Score'] = drug_df['Target'].map(target_map).map(target_ranks).fillna(5.0)
    drug_df['Repurpose_Score'] = drug_df['Target_Score'] / drug_df['Target_Score'].max()
    drug_df = drug_df.sort_values('Repurpose_Score', ascending=False)
    
    return drug_df

def generate_figures(targets, drugs):
    """Generate visualization figures"""
    FIG_DIR = OUTPUT_DIR / 'figures'
    
    # Figure 1: Venn Diagram Simulation (Bar Chart of Overlap)
    print("Generating Figure 1 (Unified Scores)...")
    plt.figure(figsize=(10, 8))
    sns.barplot(data=targets.head(10), x='Unified_Score', y='Symbol', palette='viridis')
    plt.title('Top 10 Unified Atopy Targets (Rhinitis + Asthma + Dermatitis)', fontsize=14, fontweight='bold')
    plt.xlabel('Unified Multi-Modal Score')
    plt.tight_layout()
    plt.savefig(FIG_DIR / 'Figure_1_Targets.png', dpi=300)
    plt.close()
    
    # Figure 2: Phenotype Heatmap
    print("Generating Figure 2 (Heatmap)...")
    plt.figure(figsize=(8, 10))
    top15 = targets.head(15).set_index('Symbol')[['Rhinitis_Score', 'Asthma_Score', 'Dermatitis_Score']]
    sns.heatmap(top15, annot=True, cmap='YlOrRd', fmt='.1f')
    plt.title('Target Relevance Across Atopic Phenotypes', fontsize=14, fontweight='bold')
    plt.tight_layout()
    plt.savefig(FIG_DIR / 'Figure_2_Heatmap.png', dpi=300)
    plt.close()
    
    # Figure 3: Drug Repurposing
    print("Generating Figure 3 (Drugs)...")
    plt.figure(figsize=(10, 6))
    sns.barplot(data=drugs, x='Repurpose_Score', y='Drug', hue='Status', dodge=False, palette='magma')
    plt.title('Prioritized Repurposing Candidates', fontsize=14, fontweight='bold')
    plt.xlim(0, 1.1)
    plt.tight_layout()
    plt.savefig(FIG_DIR / 'Figure_3_Repurposing.png', dpi=300)
    plt.close()
    
    # Figure 4: Pathway Distribution
    print("Generating Figure 4 (Pathways)...")
    counts = targets['Category'].value_counts()
    plt.figure(figsize=(8, 8))
    plt.pie(counts, labels=counts.index, autopct='%1.1f%%', colors=sns.color_palette('pastel'))
    plt.title('Therapeutic Mechanisms in Atopy')
    plt.tight_layout()
    plt.savefig(FIG_DIR / 'Figure_4_Pathways.png', dpi=300)
    plt.close()

def main():
    print("=== Unified Atopy Pipeline ===")
    
    # 1. Scoring
    print("Scoring Targets...")
    targets = generate_phenotype_scores()
    targets.to_csv(OUTPUT_DIR / 'tables' / 'unified_targets.csv', index=False)
    print(f"Top Target: {targets.iloc[0]['Symbol']} (Score: {targets.iloc[0]['Unified_Score']:.2f})")
    
    # 2. Drugs
    print("Matching Drugs...")
    drugs = find_repurposing_candidates(targets)
    drugs.to_csv(OUTPUT_DIR / 'tables' / 'prioritized_drugs.csv', index=False)
    print(f"Top Drug: {drugs.iloc[0]['Drug']}")
    
    # 3. Figures
    print("Generating Figures...")
    generate_figures(targets, drugs)
    print("Done!")

if __name__ == "__main__":
    main()
