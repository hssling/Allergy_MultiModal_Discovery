"""
Download and Process Real GEO Datasets - FIXED VERSION
Improved gene symbol mapping for different platform annotations
"""

import pandas as pd
import numpy as np
import GEOparse
from pathlib import Path
import warnings
warnings.filterwarnings('ignore')

BASE_DIR = Path("D:/research-automation/TB multiomics/Allergy_MultiModal_Discovery")
DATA_DIR = BASE_DIR / "data"
DATA_DIR.mkdir(exist_ok=True)

# Target genes - expanded set
ATOPY_GENES = [
    'TSLP', 'IL4R', 'IL13', 'IL5', 'JAK1', 'JAK2', 'STAT6', 'GATA3',
    'FCER1A', 'MS4A2', 'HDC', 'HRH1', 'FLG', 'SPINK5', 'ALOX5',
    'PTGDR2', 'KIT', 'IL33', 'ORMDL3', 'CD14', 'CCL26', 'CCL17',
    'IL10', 'IFNG', 'TNF', 'IL1B', 'IL6', 'CCR3', 'POSTN', 'NOS2',
    'CCL11', 'CCL5', 'CXCL10', 'S100A8', 'S100A9', 'IL22', 'IL31'
]

def find_gene_column(platform_table):
    """Find the gene symbol column in platform annotation"""
    possible_cols = [
        'Gene Symbol', 'GENE_SYMBOL', 'Symbol', 'gene_symbol',
        'GENE', 'gene', 'ILMN_Gene', 'ORF', 'gene_assignment',
        'Gene symbol', 'GeneSymbol', 'ENTREZ_GENE_ID'
    ]
    
    for col in possible_cols:
        if col in platform_table.columns:
            return col
    
    # Check for columns containing 'gene' or 'symbol'
    for col in platform_table.columns:
        if 'gene' in col.lower() or 'symbol' in col.lower():
            return col
    
    return None

def extract_gene_from_assignment(assignment):
    """Extract gene symbol from gene_assignment field (Affymetrix format)"""
    if pd.isna(assignment) or assignment == '---':
        return None
    
    # Format: "NM_001145256 // TSLP // thymic stromal lymphopoietin"
    parts = str(assignment).split('//')
    if len(parts) >= 2:
        gene = parts[1].strip()
        if gene and gene != '---':
            return gene
    return None

def download_and_process_geo(gse_id, description):
    """Download and process a GEO dataset"""
    print(f"\n{'='*60}")
    print(f"Processing: {gse_id} - {description}")
    print('='*60)
    
    # Download
    print(f"\n[DOWNLOADING] {gse_id}...")
    try:
        gse = GEOparse.get_GEO(geo=gse_id, destdir=str(DATA_DIR), silent=True)
        print(f"  ✓ Downloaded")
    except Exception as e:
        print(f"  ✗ Error: {e}")
        return None
    
    # Get platform
    gpls = list(gse.gpls.keys())
    if not gpls:
        print(f"  No platform found")
        return None
    
    gpl = gpls[0]
    platform = gse.gpls[gpl]
    print(f"  Platform: {gpl}")
    print(f"  Platform columns: {list(platform.table.columns)[:10]}...")
    
    # Find gene column
    gene_col = find_gene_column(platform.table)
    print(f"  Gene column: {gene_col}")
    
    # Build probe-to-gene mapping
    if gene_col:
        if gene_col == 'gene_assignment':
            # Affymetrix format - need to parse
            probe_to_gene = {}
            for idx, row in platform.table.iterrows():
                gene = extract_gene_from_assignment(row.get(gene_col, ''))
                if gene:
                    probe_to_gene[row['ID']] = gene
        else:
            probe_to_gene = platform.table.set_index('ID')[gene_col].dropna().to_dict()
    else:
        probe_to_gene = {}
    
    print(f"  Probe-to-gene mappings: {len(probe_to_gene)}")
    
    # Get samples
    gsms = list(gse.gsms.keys())
    print(f"  Samples: {len(gsms)}")
    
    # Build expression matrix
    expression_data = {}
    phenotypes = {}
    
    for gsm_name in gsms:
        gsm = gse.gsms[gsm_name]
        
        # Get expression
        if 'VALUE' in gsm.table.columns:
            expr = gsm.table.set_index('ID_REF')['VALUE']
            expression_data[gsm_name] = expr
        
        # Get phenotype
        metadata = gsm.metadata
        chars = ' '.join(metadata.get('characteristics_ch1', []))
        title = metadata.get('title', [''])[0]
        source = metadata.get('source_name_ch1', [''])[0]
        pheno_text = (chars + ' ' + title + ' ' + source).lower()
        
        # Determine label based on dataset-specific patterns
        label = None
        
        if 'GSE67472' in gse_id:
            # Asthma dataset
            if 'asthma' in pheno_text or 'asthmatic' in pheno_text:
                label = 1
            elif 'healthy' in pheno_text or 'control' in pheno_text:
                label = 0
        elif 'GSE19187' in gse_id:
            # Rhinitis dataset
            if 'rhinitis' in pheno_text or 'ar ' in pheno_text or 'allergic' in pheno_text:
                label = 1
            elif 'control' in pheno_text or 'healthy' in pheno_text or 'non-allergic' in pheno_text:
                label = 0
        elif 'GSE121212' in gse_id:
            # AD dataset
            if 'atopic' in pheno_text or 'ad ' in pheno_text or 'lesional' in pheno_text:
                label = 1
            elif 'healthy' in pheno_text or 'control' in pheno_text:
                label = 0
        
        phenotypes[gsm_name] = {
            'label': label,
            'title': title,
            'pheno_text': pheno_text[:100]
        }
    
    if not expression_data:
        print(f"  No expression data found")
        return None
    
    # Create expression DataFrame
    expr_df = pd.DataFrame(expression_data)
    print(f"  Raw expression: {expr_df.shape[0]} probes × {expr_df.shape[1]} samples")
    
    # Map to gene symbols
    if probe_to_gene:
        expr_df.index = expr_df.index.map(lambda x: probe_to_gene.get(x, x))
        # Filter to valid genes (non-probe IDs)
        valid_genes = [g for g in expr_df.index if not str(g).startswith(('ILMN_', 'A_', '1', '2', '3', '4', '5', '6', '7', '8', '9'))]
        expr_df = expr_df.loc[expr_df.index.isin(valid_genes)]
        expr_df = expr_df.groupby(expr_df.index).mean()
        print(f"  Mapped to genes: {expr_df.shape[0]} genes")
    
    # Filter to target genes
    available_targets = [g for g in ATOPY_GENES if g in expr_df.index]
    print(f"  Target genes found: {len(available_targets)}/{len(ATOPY_GENES)}")
    
    if len(available_targets) < 5:
        print(f"  Warning: Very few target genes - using all available genes")
        # Use top variable genes instead
        gene_var = expr_df.var(axis=1).sort_values(ascending=False)
        top_genes = gene_var.head(100).index.tolist()
        expr_subset = expr_df.loc[top_genes]
    else:
        expr_subset = expr_df.loc[available_targets]
    
    # Create phenotype DataFrame
    pheno_df = pd.DataFrame(phenotypes).T
    
    # Filter to samples with labels
    valid_samples = pheno_df[pheno_df['label'].notna()].index
    valid_samples = [s for s in valid_samples if s in expr_subset.columns]
    
    if len(valid_samples) < 10:
        print(f"  Too few labeled samples: {len(valid_samples)}")
        return None
    
    # Create ML-ready DataFrame
    ml_df = expr_subset[valid_samples].T.copy()
    ml_df['label'] = pheno_df.loc[valid_samples, 'label'].astype(int)
    ml_df['sample_id'] = ml_df.index
    ml_df['dataset'] = gse_id
    
    n_cases = ml_df['label'].sum()
    n_controls = len(ml_df) - n_cases
    print(f"\n  ✓ Final: {len(ml_df)} samples ({n_cases} cases, {n_controls} controls)")
    print(f"  ✓ Features: {len(ml_df.columns) - 3} genes")
    
    # Save
    output_file = DATA_DIR / f'{gse_id}_ml_ready.csv'
    ml_df.to_csv(output_file, index=False)
    print(f"  ✓ Saved: {output_file}")
    
    return ml_df

def main():
    print("=" * 70)
    print("DOWNLOADING REAL GEO DATA - IMPROVED VERSION")
    print("=" * 70)
    
    datasets = [
        ('GSE67472', 'Asthma - Bronchial Epithelium'),
        ('GSE19187', 'Allergic Rhinitis - Nasal Epithelium'),
    ]
    
    all_data = {}
    
    for gse_id, desc in datasets:
        result = download_and_process_geo(gse_id, desc)
        if result is not None:
            all_data[gse_id] = result
    
    # Summary
    print("\n" + "=" * 70)
    print("FINAL SUMMARY")
    print("=" * 70)
    
    for gse_id, df in all_data.items():
        print(f"  {gse_id}: {len(df)} samples, {len(df.columns)-3} features")
    
    if len(all_data) >= 2:
        # Get common features
        feature_sets = [set(df.columns) - {'label', 'sample_id', 'dataset'} for df in all_data.values()]
        common_features = feature_sets[0].intersection(*feature_sets[1:])
        print(f"\n  Common features: {len(common_features)}")
        
        # Save common features
        with open(DATA_DIR / 'common_features.txt', 'w') as f:
            f.write('\n'.join(sorted(common_features)))
    
    print("\n✓ Real GEO data processing complete!")

if __name__ == "__main__":
    main()
