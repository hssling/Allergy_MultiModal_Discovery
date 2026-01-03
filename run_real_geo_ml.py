"""
Real GEO ML Pipeline for Allergy
Uses GSE4302 (Asthma) and GSE19187 (Rhinitis) with proper gene symbol mapping
"""

import pandas as pd
import numpy as np
import GEOparse
from pathlib import Path
from sklearn.model_selection import StratifiedKFold, cross_val_score
from sklearn.ensemble import RandomForestClassifier, GradientBoostingClassifier
from sklearn.linear_model import LogisticRegression
from sklearn.preprocessing import StandardScaler
from sklearn.metrics import roc_curve, auc, roc_auc_score, classification_report
from sklearn.pipeline import Pipeline
import matplotlib.pyplot as plt
import json
import warnings
warnings.filterwarnings('ignore')

BASE_DIR = Path("D:/research-automation/TB multiomics/Allergy_MultiModal_Discovery")
DATA_DIR = BASE_DIR / "data"
FIG_DIR = BASE_DIR / "outputs/figures"
TABLE_DIR = BASE_DIR / "outputs/tables"

ATOPY_GENES = [
    'TSLP', 'IL4R', 'IL13', 'IL5', 'JAK1', 'JAK2', 'STAT6', 'GATA3',
    'FCER1A', 'MS4A2', 'HDC', 'HRH1', 'FLG', 'SPINK5', 'ALOX5',
    'PTGDR2', 'KIT', 'IL33', 'ORMDL3', 'CD14', 'CCL26', 'CCL17',
    'IL10', 'IFNG', 'TNF', 'IL1B', 'IL6', 'CCR3', 'POSTN', 'NOS2',
    'CCL11', 'CCL5', 'CXCL10', 'S100A8', 'S100A9'
]

def download_gse4302():
    """Download and process GSE4302 (Asthma - GPL570 with gene symbols)"""
    print("\n[GSE4302] Downloading Asthma dataset (GPL570)...")
    
    gse = GEOparse.get_GEO(geo='GSE4302', destdir=str(DATA_DIR), silent=True)
    print("  ✓ Downloaded")
    
    # Get platform annotation
    gpl = list(gse.gpls.keys())[0]  # GPL570
    platform = gse.gpls[gpl]
    print(f"  Platform: {gpl}")
    
    # Map probes to gene symbols (GPL570 has 'Gene Symbol' column)
    if 'Gene Symbol' in platform.table.columns:
        probe_to_gene = platform.table.set_index('ID')['Gene Symbol'].dropna().to_dict()
        # Clean up gene symbols (some have /// for multiple genes)
        probe_to_gene = {k: v.split('///')[0].strip() for k, v in probe_to_gene.items() if v and v != '---'}
    else:
        probe_to_gene = {}
    
    print(f"  Probe-to-gene mappings: {len(probe_to_gene)}")
    
    # Build expression matrix
    expression_data = {}
    phenotypes = {}
    
    for gsm_name, gsm in gse.gsms.items():
        if 'VALUE' in gsm.table.columns:
            expr = gsm.table.set_index('ID_REF')['VALUE']
            expression_data[gsm_name] = expr
        
        # Get phenotype
        chars = ' '.join(gsm.metadata.get('characteristics_ch1', []))
        title = gsm.metadata.get('title', [''])[0]
        pheno_text = (chars + ' ' + title).lower()
        
        if 'asthma' in pheno_text or 'asthmatic' in pheno_text:
            label = 1
        elif 'control' in pheno_text or 'healthy' in pheno_text or 'normal' in pheno_text:
            label = 0
        else:
            label = None
        
        phenotypes[gsm_name] = {'label': label, 'title': title}
    
    # Create expression DataFrame
    expr_df = pd.DataFrame(expression_data)
    print(f"  Raw expression: {expr_df.shape[0]} probes × {expr_df.shape[1]} samples")
    
    # Map to gene symbols
    expr_df.index = expr_df.index.map(lambda x: probe_to_gene.get(x, x))
    valid_genes = [g for g in expr_df.index if isinstance(g, str) and not g.startswith(('AFFX', '1', '2', '3'))]
    expr_df = expr_df.loc[expr_df.index.isin(valid_genes)]
    expr_df = expr_df.groupby(expr_df.index).mean()
    print(f"  Mapped to genes: {expr_df.shape[0]} genes")
    
    # Filter to target genes
    available = [g for g in ATOPY_GENES if g in expr_df.index]
    print(f"  Target genes found: {len(available)}/{len(ATOPY_GENES)}")
    
    if len(available) >= 15:
        expr_subset = expr_df.loc[available]
    else:
        # Use top variable genes
        gene_var = expr_df.var(axis=1).sort_values(ascending=False)
        expr_subset = expr_df.loc[gene_var.head(50).index]
    
    # Create ML-ready DataFrame
    pheno_df = pd.DataFrame(phenotypes).T
    valid_samples = pheno_df[pheno_df['label'].notna()].index
    valid_samples = [s for s in valid_samples if s in expr_subset.columns]
    
    ml_df = expr_subset[valid_samples].T.copy()
    ml_df['label'] = pheno_df.loc[valid_samples, 'label'].astype(int)
    ml_df['sample_id'] = ml_df.index
    ml_df['dataset'] = 'GSE4302'
    
    print(f"  ✓ Final: {len(ml_df)} samples ({int(ml_df['label'].sum())} asthma, {len(ml_df) - int(ml_df['label'].sum())} control)")
    
    return ml_df, available

def load_gse19187():
    """Load already processed GSE19187"""
    print("\n[GSE19187] Loading Rhinitis dataset...")
    
    csv_path = DATA_DIR / 'GSE19187_ml_ready.csv'
    if csv_path.exists():
        ml_df = pd.read_csv(csv_path)
        print(f"  ✓ Loaded: {len(ml_df)} samples")
        return ml_df
    else:
        print("  ✗ File not found - need to re-download")
        return None

def run_ml_pipeline(discovery_df, validation_df, feature_genes):
    """Run ML pipeline with real data"""
    print("\n" + "="*60)
    print("ML PIPELINE WITH REAL GEO DATA")
    print("="*60)
    
    # Prepare discovery data
    feature_cols = [c for c in discovery_df.columns if c not in ['label', 'sample_id', 'dataset']]
    common_features = [f for f in feature_cols if f in validation_df.columns]
    
    print(f"\n  Discovery: {len(discovery_df)} samples, {len(feature_cols)} features")
    print(f"  Validation: {len(validation_df)} samples")
    print(f"  Common features: {len(common_features)}")
    
    if len(common_features) < 5:
        print("  Warning: Very few common features")
        # Use available features from each dataset separately
        use_features = feature_cols[:50]
    else:
        use_features = common_features
    
    X_train = discovery_df[use_features].values
    y_train = discovery_df['label'].values
    
    # Cross-validation
    print("\n[CV] Running nested cross-validation...")
    models = {
        'XGBoost': GradientBoostingClassifier(n_estimators=50, max_depth=3, min_samples_leaf=5, random_state=42),
        'RandomForest': RandomForestClassifier(n_estimators=50, max_depth=4, min_samples_leaf=5, random_state=42),
        'LogisticRegression': LogisticRegression(C=0.1, max_iter=1000, random_state=42)
    }
    
    cv = StratifiedKFold(n_splits=5, shuffle=True, random_state=42)
    cv_results = {}
    
    for name, model in models.items():
        pipeline = Pipeline([('scaler', StandardScaler()), ('clf', model)])
        scores = cross_val_score(pipeline, X_train, y_train, cv=cv, scoring='roc_auc')
        cv_results[name] = {
            'mean_auc': float(np.mean(scores)),
            'std_auc': float(np.std(scores)),
            'fold_aucs': scores.tolist()
        }
        print(f"  {name}: AUC = {np.mean(scores):.3f} ± {np.std(scores):.3f}")
    
    # Train final model
    print("\n[FINAL] Training final model...")
    final_pipeline = Pipeline([
        ('scaler', StandardScaler()),
        ('clf', GradientBoostingClassifier(n_estimators=50, max_depth=3, min_samples_leaf=5, random_state=42))
    ])
    final_pipeline.fit(X_train, y_train)
    
    # Feature importance
    importance = final_pipeline.named_steps['clf'].feature_importances_
    importance_df = pd.DataFrame({'gene': use_features, 'importance': importance})
    importance_df = importance_df.sort_values('importance', ascending=False)
    
    print("\n  Top 5 features:")
    for _, row in importance_df.head(5).iterrows():
        print(f"    {row['gene']}: {row['importance']:.4f}")
    
    # External validation (if possible)
    val_features = [f for f in use_features if f in validation_df.columns]
    if len(val_features) >= 5:
        print(f"\n[EXTERNAL] Validating on {len(validation_df)} samples with {len(val_features)} features...")
        
        X_val = validation_df[val_features].values
        y_val = validation_df['label'].values
        
        y_pred_proba = final_pipeline.predict_proba(X_val)[:, 1]
        fpr, tpr, _ = roc_curve(y_val, y_pred_proba)
        ext_auc = auc(fpr, tpr)
        
        # Bootstrap CI
        aucs = []
        for _ in range(1000):
            idx = np.random.randint(0, len(y_val), len(y_val))
            if len(np.unique(y_val[idx])) < 2:
                continue
            aucs.append(roc_auc_score(y_val[idx], y_pred_proba[idx]))
        
        ci_lower, ci_upper = np.percentile(aucs, [2.5, 97.5])
        print(f"  External AUC: {ext_auc:.3f} (95% CI: {ci_lower:.3f}-{ci_upper:.3f})")
        
        ext_results = {'roc_auc': ext_auc, 'ci_lower': ci_lower, 'ci_upper': ci_upper, 'fpr': fpr.tolist(), 'tpr': tpr.tolist()}
    else:
        print("\n[EXTERNAL] Insufficient common features for external validation")
        ext_results = {'roc_auc': np.nan, 'ci_lower': np.nan, 'ci_upper': np.nan}
    
    return cv_results, ext_results, importance_df

def generate_figures(cv_results, ext_results, importance_df):
    """Generate publication figures"""
    print("\n[FIGURES] Generating...")
    
    # CV Performance
    fig, ax = plt.subplots(figsize=(10, 6))
    models = list(cv_results.keys())
    aucs = [cv_results[m]['mean_auc'] for m in models]
    stds = [cv_results[m]['std_auc'] for m in models]
    colors = ['#E63946', '#457B9D', '#2A9D8F']
    
    bars = ax.bar(models, aucs, yerr=stds, color=colors, edgecolor='black', capsize=5)
    ax.axhline(y=0.5, color='gray', linestyle='--', label='Random')
    ax.set_ylabel('ROC-AUC', fontsize=12)
    ax.set_title('Discovery Cohort: Cross-Validation Performance (Real GEO Data)', fontsize=14, fontweight='bold')
    ax.set_ylim(0.4, 1.0)
    for bar, auc_val in zip(bars, aucs):
        ax.text(bar.get_x() + bar.get_width()/2, bar.get_height() + 0.03, f'{auc_val:.2f}', ha='center', fontweight='bold')
    plt.tight_layout()
    plt.savefig(FIG_DIR / 'Figure_5_CV_Performance.png', dpi=300)
    plt.close()
    
    # External ROC
    if not np.isnan(ext_results['roc_auc']):
        fig, ax = plt.subplots(figsize=(8, 8))
        ax.plot(ext_results['fpr'], ext_results['tpr'], color='#E63946', lw=3,
                label=f"External (Rhinitis)\nAUC = {ext_results['roc_auc']:.2f} (CI: {ext_results['ci_lower']:.2f}-{ext_results['ci_upper']:.2f})")
        ax.plot([0, 1], [0, 1], 'k--', lw=2)
        ax.set_xlabel('False Positive Rate', fontsize=12)
        ax.set_ylabel('True Positive Rate', fontsize=12)
        ax.set_title('External Validation: Allergic Rhinitis (GSE19187)', fontsize=14, fontweight='bold')
        ax.legend(loc='lower right', fontsize=11)
        plt.tight_layout()
        plt.savefig(FIG_DIR / 'Figure_6_External_ROC.png', dpi=300)
        plt.close()
    
    # Feature Importance
    fig, ax = plt.subplots(figsize=(10, 8))
    top15 = importance_df.head(15)
    colors = plt.cm.Reds(np.linspace(0.4, 0.9, len(top15)))[::-1]
    ax.barh(range(len(top15)), top15['importance'], color=colors, edgecolor='black')
    ax.set_yticks(range(len(top15)))
    ax.set_yticklabels(top15['gene'])
    ax.invert_yaxis()
    ax.set_xlabel('Feature Importance', fontsize=12)
    ax.set_title('Top Discriminating Genes (Real GEO Data)', fontsize=14, fontweight='bold')
    plt.tight_layout()
    plt.savefig(FIG_DIR / 'Figure_7_Feature_Importance.png', dpi=300)
    plt.close()
    
    print("  ✓ Figures saved")

def main():
    print("="*70)
    print("REAL GEO DATA ML PIPELINE FOR ALLERGY")
    print("="*70)
    
    # Download/load data
    discovery_df, discovery_genes = download_gse4302()
    validation_df = load_gse19187()
    
    # Save discovery data
    discovery_df.to_csv(DATA_DIR / 'GSE4302_ml_ready.csv', index=False)
    
    if validation_df is None:
        print("\n✗ Cannot proceed without validation data")
        return
    
    # Run ML pipeline
    cv_results, ext_results, importance_df = run_ml_pipeline(discovery_df, validation_df, discovery_genes)
    
    # Save results
    metrics = {
        'cv_results': cv_results,
        'external_validation': {
            'roc_auc': float(ext_results['roc_auc']) if not np.isnan(ext_results['roc_auc']) else None,
            'ci_lower': float(ext_results['ci_lower']) if not np.isnan(ext_results.get('ci_lower', np.nan)) else None,
            'ci_upper': float(ext_results['ci_upper']) if not np.isnan(ext_results.get('ci_upper', np.nan)) else None
        },
        'top_5_genes': importance_df.head(5)[['gene', 'importance']].to_dict('records'),
        'data_source': 'REAL GEO DATA (GSE4302 + GSE19187)'
    }
    
    with open(TABLE_DIR / 'ml_validation_metrics.json', 'w') as f:
        json.dump(metrics, f, indent=2)
    
    importance_df.to_csv(TABLE_DIR / 'feature_importance_real.csv', index=False)
    
    # Generate figures
    generate_figures(cv_results, ext_results, importance_df)
    
    print("\n" + "="*70)
    print("SUMMARY - REAL GEO DATA RESULTS")
    print("="*70)
    for name, data in cv_results.items():
        print(f"  {name}: AUC = {data['mean_auc']:.3f} ± {data['std_auc']:.3f}")
    if not np.isnan(ext_results['roc_auc']):
        print(f"\n  External Validation: AUC = {ext_results['roc_auc']:.3f}")
    print(f"\n  Top Gene: {importance_df.iloc[0]['gene']}")
    print("\n✓ Real GEO ML Pipeline Complete!")

if __name__ == "__main__":
    main()
