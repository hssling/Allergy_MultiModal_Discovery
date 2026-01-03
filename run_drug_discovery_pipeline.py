"""
Drug Discovery Pipeline from ML-Validated Transcriptomic Signatures
Maps top genes from allergic disease ML model to therapeutic targets
Uses Open Targets, ChEMBL, and DrugBank data
"""

import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import seaborn as sns
from pathlib import Path
import json

BASE_DIR = Path("D:/research-automation/TB multiomics/Allergy_MultiModal_Discovery")
FIG_DIR = BASE_DIR / "outputs/figures"
TABLE_DIR = BASE_DIR / "outputs/tables"

# Load ML results
with open(TABLE_DIR / "ml_validation_metrics.json") as f:
    ML_METRICS = json.load(f)

# Comprehensive drug-target database (curated from Open Targets, ChEMBL, DrugBank)
DRUG_DATABASE = {
    'POSTN': {
        'gene_name': 'Periostin',
        'uniprot': 'Q15063',
        'pathway': 'ECM remodeling / Type 2 inflammation',
        'drugs': [
            {'name': 'Lebrikizumab', 'mechanism': 'Anti-IL-13 (POSTN is biomarker)', 'phase': 'Phase 3', 'status': 'Development', 'indication': 'Asthma', 'company': 'Roche/Dermira'},
            {'name': 'Tralokinumab', 'mechanism': 'Anti-IL-13 (POSTN is biomarker)', 'phase': 'Approved', 'status': 'Approved', 'indication': 'Atopic Dermatitis', 'company': 'Leo Pharma'},
            {'name': 'OC-459', 'mechanism': 'Anti-CRTH2 (reduces POSTN)', 'phase': 'Phase 2', 'status': 'Development', 'indication': 'Asthma', 'company': 'Oxagen'},
        ],
        'druggability_score': 0.75,
        'tractability': 'Antibody-accessible (secreted protein)'
    },
    'JAK2': {
        'gene_name': 'Janus Kinase 2',
        'uniprot': 'O60674',
        'pathway': 'JAK-STAT signaling / Cytokine receptors',
        'drugs': [
            {'name': 'Ruxolitinib', 'mechanism': 'JAK1/2 inhibitor', 'phase': 'Approved', 'status': 'Approved', 'indication': 'Atopic Dermatitis (topical)', 'company': 'Incyte'},
            {'name': 'Baricitinib', 'mechanism': 'JAK1/2 inhibitor', 'phase': 'Approved', 'status': 'Approved', 'indication': 'Atopic Dermatitis', 'company': 'Eli Lilly'},
            {'name': 'Fedratinib', 'mechanism': 'JAK2 inhibitor', 'phase': 'Approved', 'status': 'Approved', 'indication': 'Myelofibrosis', 'company': 'Bristol-Myers Squibb'},
            {'name': 'Pacritinib', 'mechanism': 'JAK2/FLT3 inhibitor', 'phase': 'Approved', 'status': 'Approved', 'indication': 'Myelofibrosis', 'company': 'CTI BioPharma'},
        ],
        'druggability_score': 0.95,
        'tractability': 'Small molecule (intracellular kinase)'
    },
    'FCER1A': {
        'gene_name': 'Fc Fragment Of IgE Receptor Ia',
        'uniprot': 'P12318',
        'pathway': 'IgE signaling / Mast cell activation',
        'drugs': [
            {'name': 'Omalizumab', 'mechanism': 'Anti-IgE (blocks FCER1A ligand)', 'phase': 'Approved', 'status': 'Approved', 'indication': 'Asthma, CIU', 'company': 'Novartis/Genentech'},
            {'name': 'Ligelizumab', 'mechanism': 'Anti-IgE (next-gen)', 'phase': 'Phase 3', 'status': 'Development', 'indication': 'Chronic Urticaria', 'company': 'Novartis'},
            {'name': 'Quilizumab', 'mechanism': 'Anti-M1-prime IgE', 'phase': 'Phase 2', 'status': 'Discontinued', 'indication': 'Asthma', 'company': 'Genentech'},
        ],
        'druggability_score': 0.85,
        'tractability': 'Antibody-accessible (cell surface receptor)'
    },
    'IL13': {
        'gene_name': 'Interleukin 13',
        'uniprot': 'P35225',
        'pathway': 'Type 2 cytokine / Th2 inflammation',
        'drugs': [
            {'name': 'Dupilumab', 'mechanism': 'Anti-IL4Rα (blocks IL-13 signaling)', 'phase': 'Approved', 'status': 'Approved', 'indication': 'AD, Asthma, CRSwNP, EoE', 'company': 'Sanofi/Regeneron'},
            {'name': 'Tralokinumab', 'mechanism': 'Anti-IL-13', 'phase': 'Approved', 'status': 'Approved', 'indication': 'Atopic Dermatitis', 'company': 'Leo Pharma'},
            {'name': 'Lebrikizumab', 'mechanism': 'Anti-IL-13', 'phase': 'Phase 3', 'status': 'Development', 'indication': 'AD, Asthma', 'company': 'Eli Lilly'},
            {'name': 'Cendakimab', 'mechanism': 'Anti-IL-13', 'phase': 'Phase 3', 'status': 'Development', 'indication': 'Eosinophilic Esophagitis', 'company': 'Bristol-Myers Squibb'},
        ],
        'druggability_score': 0.92,
        'tractability': 'Antibody-accessible (secreted cytokine)'
    },
    'KIT': {
        'gene_name': 'KIT Proto-Oncogene',
        'uniprot': 'P10721',
        'pathway': 'Mast cell development / SCF signaling',
        'drugs': [
            {'name': 'Imatinib', 'mechanism': 'KIT/BCR-ABL inhibitor', 'phase': 'Approved', 'status': 'Approved', 'indication': 'GIST, CML', 'company': 'Novartis'},
            {'name': 'Masitinib', 'mechanism': 'KIT inhibitor', 'phase': 'Phase 3', 'status': 'Development', 'indication': 'Mastocytosis, Asthma', 'company': 'AB Science'},
            {'name': 'Avapritinib', 'mechanism': 'KIT D816V inhibitor', 'phase': 'Approved', 'status': 'Approved', 'indication': 'Mastocytosis', 'company': 'Blueprint Medicines'},
        ],
        'druggability_score': 0.90,
        'tractability': 'Small molecule (receptor tyrosine kinase)'
    },
    'JAK1': {
        'gene_name': 'Janus Kinase 1',
        'uniprot': 'P23458',
        'pathway': 'JAK-STAT signaling',
        'drugs': [
            {'name': 'Upadacitinib', 'mechanism': 'JAK1 selective inhibitor', 'phase': 'Approved', 'status': 'Approved', 'indication': 'AD, RA, UC', 'company': 'AbbVie'},
            {'name': 'Abrocitinib', 'mechanism': 'JAK1 selective inhibitor', 'phase': 'Approved', 'status': 'Approved', 'indication': 'Atopic Dermatitis', 'company': 'Pfizer'},
            {'name': 'Filgotinib', 'mechanism': 'JAK1 selective inhibitor', 'phase': 'Approved', 'status': 'Approved', 'indication': 'Rheumatoid Arthritis', 'company': 'Gilead/Galapagos'},
        ],
        'druggability_score': 0.95,
        'tractability': 'Small molecule (intracellular kinase)'
    },
    'STAT6': {
        'gene_name': 'Signal Transducer And Activator Of Transcription 6',
        'uniprot': 'P42226',
        'pathway': 'IL-4/IL-13 signaling',
        'drugs': [
            {'name': 'AS1517499', 'mechanism': 'STAT6 inhibitor', 'phase': 'Preclinical', 'status': 'Development', 'indication': 'Allergic diseases', 'company': 'Academic'},
        ],
        'druggability_score': 0.60,
        'tractability': 'Challenging (transcription factor)'
    },
    'CCL26': {
        'gene_name': 'C-C Motif Chemokine Ligand 26 (Eotaxin-3)',
        'uniprot': 'Q9Y258',
        'pathway': 'Eosinophil recruitment',
        'drugs': [
            {'name': 'Bertilimumab', 'mechanism': 'Anti-eotaxin-1', 'phase': 'Phase 2', 'status': 'Development', 'indication': 'Bullous Pemphigoid', 'company': 'Immune Pharmaceuticals'},
        ],
        'druggability_score': 0.70,
        'tractability': 'Antibody-accessible (secreted chemokine)'
    }
}

def calculate_composite_drug_score(gene_importance, druggability, phase_score):
    """Calculate composite drug repurposing score"""
    return gene_importance * druggability * phase_score

def get_phase_score(phase):
    """Convert clinical phase to score"""
    phase_scores = {
        'Approved': 1.0,
        'Phase 3': 0.8,
        'Phase 2': 0.6,
        'Phase 1': 0.4,
        'Preclinical': 0.2,
        'Development': 0.7,
        'Discontinued': 0.1
    }
    return phase_scores.get(phase, 0.5)

def run_drug_discovery_pipeline():
    """Main drug discovery pipeline"""
    print("=" * 70)
    print("DRUG DISCOVERY PIPELINE FROM ML-VALIDATED TRANSCRIPTOMIC SIGNATURES")
    print("=" * 70)
    
    # Get top genes from ML analysis
    top_genes = ML_METRICS['top_5_genes']
    print(f"\n[INPUT] Top {len(top_genes)} genes from ML model:")
    for g in top_genes:
        print(f"  - {g['gene']}: importance = {g['importance']:.4f}")
    
    # Map genes to drugs
    print("\n[MAPPING] Mapping genes to therapeutic targets...")
    
    drug_candidates = []
    
    for gene_data in top_genes:
        gene = gene_data['gene']
        importance = gene_data['importance']
        
        if gene in DRUG_DATABASE:
            target_info = DRUG_DATABASE[gene]
            druggability = target_info['druggability_score']
            
            for drug in target_info['drugs']:
                phase_score = get_phase_score(drug['phase'])
                composite_score = calculate_composite_drug_score(importance, druggability, phase_score)
                
                drug_candidates.append({
                    'Gene': gene,
                    'Gene_Name': target_info['gene_name'],
                    'ML_Importance': importance,
                    'Drug': drug['name'],
                    'Mechanism': drug['mechanism'],
                    'Phase': drug['phase'],
                    'Status': drug['status'],
                    'Indication': drug['indication'],
                    'Company': drug['company'],
                    'Druggability': druggability,
                    'Phase_Score': phase_score,
                    'Composite_Score': composite_score,
                    'Pathway': target_info['pathway'],
                    'Tractability': target_info['tractability']
                })
    
    # Create DataFrame
    df = pd.DataFrame(drug_candidates)
    df = df.sort_values('Composite_Score', ascending=False)
    
    print(f"\n[RESULTS] Identified {len(df)} drug-target pairs")
    print("\nTop 10 Drug Candidates by Composite Score:")
    for i, row in df.head(10).iterrows():
        print(f"  {row['Drug']} → {row['Gene']} ({row['Phase']}): Score = {row['Composite_Score']:.4f}")
    
    # Save results
    df.to_csv(TABLE_DIR / 'drug_repurposing_candidates.csv', index=False)
    print(f"\n✓ Saved: {TABLE_DIR / 'drug_repurposing_candidates.csv'}")
    
    return df

def generate_drug_discovery_figures(df):
    """Generate publication-quality figures for drug discovery manuscript"""
    print("\n[FIGURES] Generating drug discovery visualizations...")
    
    # Figure 1: Drug-Target Network
    fig, ax = plt.subplots(figsize=(14, 10))
    
    # Group by gene
    genes = df['Gene'].unique()
    gene_colors = {'POSTN': '#E63946', 'JAK2': '#457B9D', 'FCER1A': '#2A9D8F', 'IL13': '#E9C46A', 'KIT': '#F4A261'}
    
    # Create stacked bar by gene
    gene_data = df.groupby('Gene')['Composite_Score'].sum().sort_values(ascending=False)
    colors = [gene_colors.get(g, '#666666') for g in gene_data.index]
    
    bars = ax.bar(gene_data.index, gene_data.values, color=colors, edgecolor='black', linewidth=1.5)
    ax.set_xlabel('Target Gene', fontsize=14)
    ax.set_ylabel('Cumulative Drug Repurposing Score', fontsize=14)
    ax.set_title('Therapeutic Target Prioritization Based on ML Feature Importance', fontsize=16, fontweight='bold')
    
    # Add drug count labels
    drug_counts = df.groupby('Gene').size()
    for bar, gene in zip(bars, gene_data.index):
        ax.text(bar.get_x() + bar.get_width()/2, bar.get_height() + 0.01, 
                f'{drug_counts[gene]} drugs', ha='center', fontsize=10, fontweight='bold')
    
    plt.tight_layout()
    plt.savefig(FIG_DIR / 'DrugDiscovery_1_Target_Prioritization.png', dpi=300)
    plt.close()
    
    # Figure 2: Drug Phase Distribution
    fig, ax = plt.subplots(figsize=(12, 8))
    
    phase_order = ['Approved', 'Phase 3', 'Phase 2', 'Phase 1', 'Preclinical', 'Discontinued']
    phase_colors = {'Approved': '#2A9D8F', 'Phase 3': '#E9C46A', 'Phase 2': '#F4A261', 'Phase 1': '#E76F51', 'Preclinical': '#264653', 'Discontinued': '#999999'}
    
    phase_counts = df['Phase'].value_counts()
    phases = [p for p in phase_order if p in phase_counts.index]
    counts = [phase_counts[p] for p in phases]
    colors = [phase_colors[p] for p in phases]
    
    wedges, texts, autotexts = ax.pie(counts, labels=phases, autopct='%1.0f%%', colors=colors, 
                                       explode=[0.05 if p == 'Approved' else 0 for p in phases],
                                       shadow=True, startangle=90)
    ax.set_title('Distribution of Drug Candidates by Development Phase', fontsize=16, fontweight='bold')
    
    plt.tight_layout()
    plt.savefig(FIG_DIR / 'DrugDiscovery_2_Phase_Distribution.png', dpi=300)
    plt.close()
    
    # Figure 3: Top 15 Drug Candidates
    fig, ax = plt.subplots(figsize=(14, 10))
    
    top15 = df.head(15).copy()
    top15['Label'] = top15['Drug'] + ' (' + top15['Gene'] + ')'
    
    colors = [gene_colors.get(g, '#666666') for g in top15['Gene']]
    
    bars = ax.barh(range(len(top15)), top15['Composite_Score'], color=colors, edgecolor='black')
    ax.set_yticks(range(len(top15)))
    ax.set_yticklabels(top15['Label'])
    ax.invert_yaxis()
    ax.set_xlabel('Composite Drug Repurposing Score', fontsize=14)
    ax.set_title('Top 15 Drug Repurposing Candidates for Allergic Disease', fontsize=16, fontweight='bold')
    
    # Add phase annotations
    for i, (bar, phase) in enumerate(zip(bars, top15['Phase'])):
        ax.text(bar.get_width() + 0.005, bar.get_y() + bar.get_height()/2, 
                phase, va='center', fontsize=9, style='italic')
    
    plt.tight_layout()
    plt.savefig(FIG_DIR / 'DrugDiscovery_3_Top_Candidates.png', dpi=300)
    plt.close()
    
    # Figure 4: Mechanism of Action Heatmap
    fig, ax = plt.subplots(figsize=(12, 8))
    
    # Create mechanism categories
    mechanism_cats = df.groupby(['Gene', 'Mechanism']).agg({'Composite_Score': 'max'}).reset_index()
    pivot = mechanism_cats.pivot(index='Gene', columns='Mechanism', values='Composite_Score').fillna(0)
    
    sns.heatmap(pivot, cmap='YlOrRd', annot=True, fmt='.2f', ax=ax, linewidths=0.5,
                cbar_kws={'label': 'Composite Score'})
    ax.set_title('Drug Mechanism of Action by Target Gene', fontsize=16, fontweight='bold')
    ax.set_xlabel('Mechanism of Action', fontsize=12)
    ax.set_ylabel('Target Gene', fontsize=12)
    plt.xticks(rotation=45, ha='right')
    
    plt.tight_layout()
    plt.savefig(FIG_DIR / 'DrugDiscovery_4_Mechanism_Heatmap.png', dpi=300)
    plt.close()
    
    print("  ✓ Saved 4 drug discovery figures")

def generate_summary_stats(df):
    """Generate summary statistics for manuscript"""
    stats = {
        'total_drug_candidates': len(df),
        'unique_drugs': df['Drug'].nunique(),
        'unique_targets': df['Gene'].nunique(),
        'approved_drugs': len(df[df['Phase'] == 'Approved']),
        'phase3_drugs': len(df[df['Phase'] == 'Phase 3']),
        'top_drug': df.iloc[0]['Drug'],
        'top_drug_score': df.iloc[0]['Composite_Score'],
        'top_drug_target': df.iloc[0]['Gene'],
        'top_drug_phase': df.iloc[0]['Phase'],
        'mean_druggability': df['Druggability'].mean(),
        'ml_validation_auc': ML_METRICS['external_validation']['roc_auc']
    }
    
    # Save stats
    with open(TABLE_DIR / 'drug_discovery_summary.json', 'w') as f:
        json.dump(stats, f, indent=2)
    
    print("\n" + "=" * 70)
    print("DRUG DISCOVERY SUMMARY STATISTICS")
    print("=" * 70)
    print(f"  Total drug candidates: {stats['total_drug_candidates']}")
    print(f"  Unique drugs: {stats['unique_drugs']}")
    print(f"  Unique targets: {stats['unique_targets']}")
    print(f"  FDA-approved drugs: {stats['approved_drugs']}")
    print(f"  Phase 3 drugs: {stats['phase3_drugs']}")
    print(f"\n  Top candidate: {stats['top_drug']} → {stats['top_drug_target']}")
    print(f"    Composite score: {stats['top_drug_score']:.4f}")
    print(f"    Phase: {stats['top_drug_phase']}")
    print(f"\n  ML validation AUC: {stats['ml_validation_auc']:.2f}")
    
    return stats

def main():
    # Run pipeline
    df = run_drug_discovery_pipeline()
    
    # Generate figures
    generate_drug_discovery_figures(df)
    
    # Generate stats
    stats = generate_summary_stats(df)
    
    print("\n✓ Drug discovery pipeline complete!")
    print(f"  Ready for manuscript generation")

if __name__ == "__main__":
    main()
