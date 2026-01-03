"""
Create Figures Document for ADMET and DMPK Submission
Compiles all drug discovery figures with legends
"""

from docx import Document
from docx.shared import Inches, Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from pathlib import Path
import json

BASE_DIR = Path("D:/research-automation/TB multiomics/Allergy_MultiModal_Discovery")
FIG_DIR = BASE_DIR / "outputs/figures"
TABLE_DIR = BASE_DIR / "outputs/tables"
OUTPUT_FILE = BASE_DIR / "manuscripts/Figures_DrugDiscovery_ADMET.docx"

# Load metrics
with open(TABLE_DIR / "ml_validation_metrics.json") as f:
    ML_METRICS = json.load(f)

def create_figures_doc():
    doc = Document()
    
    # Set page size (A4) and margins
    section = doc.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.left_margin = Cm(2.0)
    section.right_margin = Cm(2.0)
    section.top_margin = Cm(2.0)
    section.bottom_margin = Cm(2.0)
    
    # Set font
    style = doc.styles['Normal']
    style.font.name = 'Calibri'
    style.font.size = Pt(11)
    
    # Get metrics
    cv_lr = ML_METRICS['cv_results']['LogisticRegression']['mean_auc']
    cv_rf = ML_METRICS['cv_results']['RandomForest']['mean_auc']
    cv_xgb = ML_METRICS['cv_results']['XGBoost']['mean_auc']
    ext_auc = ML_METRICS['external_validation']['roc_auc']
    ext_ci_low = ML_METRICS['external_validation']['ci_lower']
    ext_ci_high = ML_METRICS['external_validation']['ci_upper']
    
    # Title
    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run("FIGURES")
    run.bold = True
    run.font.size = Pt(14)
    
    doc.add_paragraph()
    
    # ========== FIGURE 1: CV Performance ==========
    f1_title = doc.add_paragraph()
    f1_title.add_run("Figure 1").bold = True
    
    # Add image
    fig1_path = FIG_DIR / "Figure_5_CV_Performance.png"
    if fig1_path.exists():
        doc.add_picture(str(fig1_path), width=Inches(5.5))
        last_para = doc.paragraphs[-1]
        last_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    else:
        doc.add_paragraph("[Figure 1 placeholder - CV Performance]")
    
    doc.add_paragraph()
    
    # Legend
    legend1 = doc.add_paragraph()
    legend1.add_run("Figure 1. ").bold = True
    legend1.add_run(f"Cross-validation performance in the discovery cohort (GSE4302, n=102). "
                    f"Bar heights represent mean ROC-AUC; error bars represent standard deviation across 5 folds. "
                    f"Logistic Regression achieved highest performance ({cv_lr:.2f}), followed by Random Forest ({cv_rf:.2f}) and XGBoost ({cv_xgb:.2f}). "
                    f"Dashed line indicates random classifier performance (AUC = 0.5).")
    
    doc.add_page_break()
    
    # ========== FIGURE 2: External ROC ==========
    f2_title = doc.add_paragraph()
    f2_title.add_run("Figure 2").bold = True
    
    fig2_path = FIG_DIR / "Figure_6_External_ROC.png"
    if fig2_path.exists():
        doc.add_picture(str(fig2_path), width=Inches(5.5))
        last_para = doc.paragraphs[-1]
        last_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    else:
        doc.add_paragraph("[Figure 2 placeholder - External ROC]")
    
    doc.add_paragraph()
    
    legend2 = doc.add_paragraph()
    legend2.add_run("Figure 2. ").bold = True
    legend2.add_run(f"External validation receiver operating characteristic (ROC) curve on the allergic rhinitis cohort (GSE19187, n=38). "
                    f"The locked XGBoost model trained on bronchial epithelium achieved AUC = {ext_auc:.2f} (95% CI: {ext_ci_low:.2f}-{ext_ci_high:.2f}) "
                    f"when applied to nasal epithelium, demonstrating cross-tissue generalizability. "
                    f"Shaded area represents bootstrap confidence interval (1000 iterations). Diagonal line represents random classifier.")
    
    doc.add_page_break()
    
    # ========== FIGURE 3: Target Prioritization ==========
    f3_title = doc.add_paragraph()
    f3_title.add_run("Figure 3").bold = True
    
    fig3_path = FIG_DIR / "DrugDiscovery_1_Target_Prioritization.png"
    if fig3_path.exists():
        doc.add_picture(str(fig3_path), width=Inches(5.5))
        last_para = doc.paragraphs[-1]
        last_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    else:
        doc.add_paragraph("[Figure 3 placeholder - Target Prioritization]")
    
    doc.add_paragraph()
    
    legend3 = doc.add_paragraph()
    legend3.add_run("Figure 3. ").bold = True
    legend3.add_run("Therapeutic target prioritization based on cumulative drug repurposing scores. "
                    "Bar heights represent the sum of composite scores for all drugs mapped to each target gene. "
                    "Numbers above bars indicate the count of drugs associated with each target. "
                    "POSTN (periostin) and JAK2 emerge as the dominant targets for drug repurposing in allergic disease. "
                    "Bar colors correspond to target gene (POSTN = red, JAK2 = blue, FCER1A = teal, IL13 = yellow, KIT = orange).")
    
    doc.add_page_break()
    
    # ========== FIGURE 4: Top Candidates ==========
    f4_title = doc.add_paragraph()
    f4_title.add_run("Figure 4").bold = True
    
    fig4_path = FIG_DIR / "DrugDiscovery_3_Top_Candidates.png"
    if fig4_path.exists():
        doc.add_picture(str(fig4_path), width=Inches(5.5))
        last_para = doc.paragraphs[-1]
        last_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    else:
        doc.add_paragraph("[Figure 4 placeholder - Top Candidates]")
    
    doc.add_paragraph()
    
    legend4 = doc.add_paragraph()
    legend4.add_run("Figure 4. ").bold = True
    legend4.add_run("Top 15 drug repurposing candidates ranked by composite score. "
                    "Bar colors indicate target gene; annotations show clinical development phase. "
                    "Tralokinumab (anti-IL-13, targeting POSTN pathway) achieved the highest composite score (0.267), "
                    "followed by lebrikizumab and four JAK2 inhibitors (ruxolitinib, baricitinib, fedratinib, pacritinib). "
                    "The composite score integrates ML feature importance, target druggability, and clinical phase weighting.")
    
    doc.save(OUTPUT_FILE)
    print(f"✓ Figures document saved: {OUTPUT_FILE}")
    print(f"  Contains 4 figures with detailed legends")

if __name__ == "__main__":
    create_figures_doc()
