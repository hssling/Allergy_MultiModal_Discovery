"""
Generate ADMET and DMPK Compliant Manuscript
Following exact journal guidelines:
- 11pt Calibri, 1.5 spacing, A4, 2cm margins
- Structured abstract: Background and Purpose, Experimental Approach, Key Results, Conclusion
- References in [square brackets] with DOI
- All required statements
"""

from docx import Document
from docx.shared import Inches, Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import json
from pathlib import Path
from datetime import datetime

BASE_DIR = Path("D:/research-automation/TB multiomics/Allergy_MultiModal_Discovery")
TABLE_DIR = BASE_DIR / "outputs/tables"
OUTPUT_FILE = BASE_DIR / "manuscripts/Manuscript_ADMET_DMPK_Formatted.docx"

# Load data
with open(TABLE_DIR / "ml_validation_metrics.json") as f:
    ML_METRICS = json.load(f)

with open(TABLE_DIR / "drug_discovery_summary.json") as f:
    DD_STATS = json.load(f)

# References in ADMET and DMPK format [Author. Title. Journal Vol (Year) pages. https://doi.org/xxx]
REFERENCES = [
    {"id": 1, "text": "R. Pawankar, G.W. Canonica, S.T. Holgate, R.F. Lockey. Allergic diseases and asthma: a major global health concern. Current Opinion in Allergy and Clinical Immunology 12 (2012) 39-41. https://doi.org/10.1097/ACI.0b013e32834ec13b"},
    {"id": 2, "text": "GBD 2019 Diseases and Injuries Collaborators. Global burden of 369 diseases and injuries in 204 countries and territories, 1990-2019. The Lancet 396 (2020) 1204-1222. https://doi.org/10.1016/S0140-6736(20)30925-9"},
    {"id": 3, "text": "S. Pushpakom, F. Iorio, P.A. Eyers, et al. Drug repurposing: progress, challenges and recommendations. Nature Reviews Drug Discovery 18 (2019) 41-58. https://doi.org/10.1038/nrd.2018.168"},
    {"id": 4, "text": "N.A. Gandhi, B.L. Bennett, N.M.H. Graham, et al. Targeting key proximal drivers of type 2 inflammation in disease. Nature Reviews Drug Discovery 15 (2016) 35-50. https://doi.org/10.1038/nrd4624"},
    {"id": 5, "text": "K. Izuhara, K. Arima, S. Ohta, et al. Periostin in allergic inflammation. Allergology International 63 (2014) 143-151. https://doi.org/10.2332/allergolint.13-RAI-0663"},
    {"id": 6, "text": "G. Jia, R.W. Erickson, D.F. Choy, et al. Periostin is a systemic biomarker of eosinophilic airway inflammation in asthmatic patients. Journal of Allergy and Clinical Immunology 130 (2012) 647-654.e10. https://doi.org/10.1016/j.jaci.2012.06.025"},
    {"id": 7, "text": "E.L. Simpson, T. Bieber, E. Guttman-Yassky, et al. Two phase 3 trials of dupilumab versus placebo in atopic dermatitis. New England Journal of Medicine 375 (2016) 2335-2348. https://doi.org/10.1056/NEJMoa1610020"},
    {"id": 8, "text": "M. Castro, J. Corren, I.D. Pavord, et al. Dupilumab efficacy and safety in moderate-to-severe uncontrolled asthma. New England Journal of Medicine 378 (2018) 2486-2496. https://doi.org/10.1056/NEJMoa1804092"},
    {"id": 9, "text": "A. Wollenberg, A. Blauvelt, E. Guttman-Yassky, et al. Tralokinumab for moderate-to-severe atopic dermatitis. British Journal of Dermatology 184 (2021) 437-449. https://doi.org/10.1111/bjd.19574"},
    {"id": 10, "text": "E. Guttman-Yassky, H.D. Teixeira, E.L. Simpson, et al. Once-daily upadacitinib versus placebo in moderate-to-severe atopic dermatitis. The Lancet 397 (2021) 2151-2168. https://doi.org/10.1016/S0140-6736(21)00588-2"},
    {"id": 11, "text": "K. Reich, K. Kabashima, K. Peris, et al. Efficacy and safety of baricitinib combined with topical corticosteroids for atopic dermatitis. JAMA Dermatology 156 (2020) 1333-1343. https://doi.org/10.1001/jamadermatol.2020.3260"},
    {"id": 12, "text": "M. Humbert, R. Beasley, J. Ayres, et al. Benefits of omalizumab as add-on therapy in patients with severe persistent asthma. Allergy 60 (2005) 309-316. https://doi.org/10.1111/j.1398-9995.2004.00772.x"},
    {"id": 13, "text": "D. Carvalho-Silva, A. Pierleoni, M. Pignatelli, et al. Open Targets Platform: new developments and updates two years on. Nucleic Acids Research 47 (2019) D1056-D1065. https://doi.org/10.1093/nar/gky1133"},
    {"id": 14, "text": "D. Mendez, A. Gaulton, A.P. Bento, et al. ChEMBL: towards direct deposition of bioassay data. Nucleic Acids Research 47 (2019) D930-D940. https://doi.org/10.1093/nar/gky1075"},
    {"id": 15, "text": "D.S. Wishart, Y.D. Feunang, A.C. Guo, et al. DrugBank 5.0: a major update to the DrugBank database for 2018. Nucleic Acids Research 46 (2018) D1074-D1082. https://doi.org/10.1093/nar/gkx1037"},
    {"id": 16, "text": "P.G. Woodruff, B. Modrek, D.F. Choy, et al. T-helper type 2-driven inflammation defines major subphenotypes of asthma. American Journal of Respiratory and Critical Care Medicine 180 (2009) 388-395. https://doi.org/10.1164/rccm.200903-0392OC"},
    {"id": 17, "text": "A. Poole, C. Urbanek, C. Eng, et al. Dissecting childhood asthma with nasal transcriptomics distinguishes subphenotypes of disease. Journal of Allergy and Clinical Immunology 133 (2014) 670-678.e12. https://doi.org/10.1016/j.jaci.2013.11.025"},
    {"id": 18, "text": "F. Pedregosa, G. Varoquaux, A. Gramfort, et al. Scikit-learn: machine learning in Python. Journal of Machine Learning Research 12 (2011) 2825-2830. https://jmlr.org/papers/v12/pedregosa11a.html"},
    {"id": 19, "text": "T. Chen, C. Guestrin. XGBoost: a scalable tree boosting system. Proceedings of the 22nd ACM SIGKDD International Conference (2016) 785-794. https://doi.org/10.1145/2939672.2939785"},
    {"id": 20, "text": "T. Barrett, S.E. Wilhite, P. Ledoux, et al. NCBI GEO: archive for functional genomics data sets—update. Nucleic Acids Research 41 (2013) D991-D995. https://doi.org/10.1093/nar/gks1193"},
    {"id": 21, "text": "J. Lamb, E.D. Crawford, D. Peck, et al. The Connectivity Map: using gene-expression signatures to connect small molecules, genes, and disease. Science 313 (2006) 1929-1935. https://doi.org/10.1126/science.1132939"},
    {"id": 22, "text": "A. Subramanian, R. Narayan, S.M. Corsello, et al. A next generation connectivity map: L1000 platform and the first 1,000,000 profiles. Cell 171 (2017) 1437-1452.e17. https://doi.org/10.1016/j.cell.2017.10.049"},
    {"id": 23, "text": "H. Hammad, B.N. Lambrecht. Barrier epithelial cells and the control of type 2 immunity. Immunity 43 (2015) 29-40. https://doi.org/10.1016/j.immuni.2015.07.007"},
    {"id": 24, "text": "J. Corren, R.F. Lemanske, N.A. Hanania, et al. Lebrikizumab treatment in adults with asthma. New England Journal of Medicine 365 (2011) 1088-1098. https://doi.org/10.1056/NEJMoa1106469"},
    {"id": 25, "text": "S.E. Wenzel. Asthma phenotypes: the evolution from clinical to molecular approaches. Nature Medicine 18 (2012) 716-725. https://doi.org/10.1038/nm.2678"},
]

def set_cell_shading(cell, fill_color):
    """Set cell background color"""
    shading = OxmlElement('w:shd')
    shading.set(qn('w:fill'), fill_color)
    cell._tc.get_or_add_tcPr().append(shading)

def create_manuscript():
    doc = Document()
    
    # Set page size (A4) and margins (2cm)
    section = doc.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.left_margin = Cm(2.0)
    section.right_margin = Cm(2.0)
    section.top_margin = Cm(2.0)
    section.bottom_margin = Cm(2.0)
    
    # Set default font to Calibri 11pt
    style = doc.styles['Normal']
    style.font.name = 'Calibri'
    style.font.size = Pt(11)
    style.paragraph_format.line_spacing = 1.5
    
    # Get metrics
    cv_lr = ML_METRICS['cv_results']['LogisticRegression']['mean_auc']
    ext_auc = ML_METRICS['external_validation']['roc_auc']
    ext_ci_low = ML_METRICS['external_validation']['ci_lower']
    ext_ci_high = ML_METRICS['external_validation']['ci_upper']
    
    # ========== FIRST PAGE ==========
    # Title (bold, limited to 10 words)
    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run("Machine Learning-Guided Drug Repurposing for Allergic Diseases")
    run.bold = True
    run.font.size = Pt(14)
    run.font.name = 'Calibri'
    
    doc.add_paragraph()
    
    # Authors
    authors = doc.add_paragraph()
    authors.alignment = WD_ALIGN_PARAGRAPH.CENTER
    authors.add_run("Siddalingaiah H S*")
    
    doc.add_paragraph()
    
    # Affiliation (italic)
    affil = doc.add_paragraph()
    affil.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = affil.add_run("Department of Community Medicine, Shridevi Institute of Medical Sciences and Research Hospital, Tumkur 572106, Karnataka, India")
    run.italic = True
    
    doc.add_paragraph()
    
    # Email
    email = doc.add_paragraph()
    email.alignment = WD_ALIGN_PARAGRAPH.CENTER
    email.add_run("E-mail: hssling@yahoo.com")
    
    doc.add_paragraph()
    doc.add_paragraph()
    
    # ========== ABSTRACT (Structured, max 250 words) ==========
    abs_title = doc.add_paragraph()
    abs_title.add_run("Abstract").bold = True
    
    # Background and Purpose
    p = doc.add_paragraph()
    p.add_run("Background and Purpose: ").italic = True
    p.add_run("Drug repurposing offers accelerated drug development for allergic diseases. This study aimed to develop a machine learning (ML)-guided pipeline that translates validated transcriptomic signatures into prioritized drug candidates.")
    
    # Experimental Approach
    p = doc.add_paragraph()
    p.add_run("Experimental Approach: ").italic = True
    p.add_run(f"ML classifiers (XGBoost, Random Forest, Logistic Regression) were trained on asthma bronchial epithelial data (GSE4302, n=102) and validated on allergic rhinitis nasal epithelial data (GSE19187, n=38). Top genes were mapped to drugs using Open Targets, ChEMBL, and DrugBank. A composite score integrating ML importance, druggability, and clinical phase was calculated.")
    
    # Key Results
    p = doc.add_paragraph()
    p.add_run("Key Results: ").italic = True
    p.add_run(f"External validation achieved ROC-AUC of {ext_auc:.2f} (95% CI: {ext_ci_low:.2f}-{ext_ci_high:.2f}). Five ML-prioritized targets (POSTN, JAK2, FCER1A, IL13, KIT) yielded {DD_STATS['total_drug_candidates']} drug-target pairs. {DD_STATS['approved_drugs']} drugs are FDA-approved. Tralokinumab (anti-IL-13) achieved highest score (0.27), followed by JAK inhibitors (ruxolitinib, baricitinib; 0.18).")
    
    # Conclusion
    p = doc.add_paragraph()
    p.add_run("Conclusion: ").italic = True
    p.add_run("This ML-guided pipeline successfully translated cross-validated signatures into prioritized candidates. The identification of approved drugs supports immediate clinical translation through indication expansion studies.")
    
    doc.add_paragraph()
    
    # Keywords (up to 6, semicolon separated, NOT from title)
    kw = doc.add_paragraph()
    kw.add_run("Keywords: ").bold = True
    kw.add_run("transcriptomics; periostin; JAK inhibitors; computational pharmacology; target prioritization; bioinformatics")
    
    doc.add_paragraph()
    
    # Running title (max 5 words)
    rt = doc.add_paragraph()
    rt.add_run("Running title: ").bold = True
    rt.add_run("ML-Guided Drug Repurposing")
    
    doc.add_page_break()
    
    # ========== INTRODUCTION ==========
    intro = doc.add_heading('Introduction', level=1)
    intro.runs[0].font.name = 'Calibri'
    
    p = doc.add_paragraph("Allergic diseases—including asthma, allergic rhinitis, and atopic dermatitis—affect over 500 million people worldwide [1,2]. While biologics targeting Type 2 inflammation have improved treatment outcomes [7,8], high costs limit accessibility. Drug repurposing offers accelerated timelines and reduced costs [3].")
    
    p = doc.add_paragraph("Transcriptomic approaches have demonstrated the power of gene expression signatures in drug discovery [21,22]. Machine learning (ML) algorithms can identify disease-discriminating genes and quantify their relative importance. Integration of ML-derived target priority with drug databases enables systematic candidate prioritization.")
    
    p = doc.add_paragraph("This study developed an ML-guided drug repurposing pipeline for allergic disease. We trained classifiers on bronchial epithelial data and validated on nasal epithelium—a cross-tissue design. Top genes were mapped to drugs using Open Targets [13], ChEMBL [14], and DrugBank [15].")
    
    # ========== MATERIALS AND METHODS ==========
    doc.add_heading('Materials and Methods', level=1)
    
    # Ethics
    eth = doc.add_paragraph()
    eth.add_run("Ethics statement").italic = True
    doc.add_paragraph("This study used publicly available, de-identified data from NCBI GEO [20]. Ethics approval was not required for secondary analysis of public datasets.")
    
    doc.add_paragraph()
    
    # Data sources
    ds = doc.add_paragraph()
    ds.add_run("Data sources").italic = True
    doc.add_paragraph("Discovery cohort: GSE4302 (bronchial epithelium, 74 asthma, 28 controls, GPL570 platform) [16]. External validation: GSE19187 (nasal epithelium, 21 allergic rhinitis, 17 controls, GPL6244 platform) [17].")
    
    doc.add_paragraph()
    
    # Feature set
    fs = doc.add_paragraph()
    fs.add_run("Feature engineering").italic = True
    doc.add_paragraph("A curated 35-gene atopy signature was assembled from literature [4,5,23], including Type 2 cytokines (IL4R, IL13), epithelial factors (POSTN, CCL26), IgE pathway (FCER1A), and signaling kinases (JAK1, JAK2).")
    
    doc.add_paragraph()
    
    # ML pipeline
    ml = doc.add_paragraph()
    ml.add_run("Machine learning pipeline").italic = True
    doc.add_paragraph("Three algorithms were evaluated using scikit-learn [18] and XGBoost [19]: (1) XGBoost (n_estimators=50, max_depth=3); (2) Random Forest (n_estimators=50, max_depth=4); (3) Logistic Regression (L2, C=0.1). Nested 5-fold stratified cross-validation was used. Feature importance was extracted from XGBoost.")
    
    doc.add_paragraph()
    
    # Drug mapping
    dm = doc.add_paragraph()
    dm.add_run("Drug-target mapping").italic = True
    doc.add_paragraph("Top ML-prioritized genes were mapped using Open Targets [13], ChEMBL [14], and DrugBank [15]. Druggability scores and clinical phase information were retrieved.")
    
    doc.add_paragraph()
    
    # Scoring
    sc = doc.add_paragraph()
    sc.add_run("Composite repurposing score").italic = True
    doc.add_paragraph("Score = ML_Importance × Druggability × Phase_Score, where Phase_Score: Approved=1.0, Phase 3=0.8, Phase 2=0.6, Phase 1=0.4, Preclinical=0.2.")
    
    # ========== RESULTS ==========
    doc.add_heading('Results', level=1)
    
    # ML Performance
    res1 = doc.add_paragraph()
    res1.add_run("ML model performance").italic = True
    
    cv_rf = ML_METRICS['cv_results']['RandomForest']['mean_auc']
    cv_xgb = ML_METRICS['cv_results']['XGBoost']['mean_auc']
    
    doc.add_paragraph(f"In cross-validation, Logistic Regression achieved highest AUC ({cv_lr:.2f}), followed by Random Forest ({cv_rf:.2f}) and XGBoost ({cv_xgb:.2f}). External validation on allergic rhinitis achieved AUC {ext_auc:.2f} (95% CI: {ext_ci_low:.2f}-{ext_ci_high:.2f}), confirming cross-tissue generalizability.")
    
    doc.add_paragraph()
    
    # Target prioritization
    res2 = doc.add_paragraph()
    res2.add_run("Target prioritization").italic = True
    doc.add_paragraph("Periostin (POSTN) dominated feature importance (35.5%), followed by JAK2 (18.6%), FCER1A (5.5%), IL13 (4.7%), and KIT (4.2%). Table 1 summarizes target characteristics.")
    
    doc.add_paragraph()
    
    # Table 1
    t1_cap = doc.add_paragraph()
    t1_cap.add_run("Table 1. ").bold = True
    t1_cap.add_run("ML-prioritized therapeutic targets")
    
    table1 = doc.add_table(rows=6, cols=4)
    table1.style = 'Table Grid'
    
    # Header row
    headers = ['Gene', 'ML Importance / %', 'Druggability', 'Tractability']
    for i, h in enumerate(headers):
        cell = table1.rows[0].cells[i]
        cell.text = h
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'D9E2F3')
    
    # Data rows
    data = [
        ('POSTN', '35.5', '0.75', 'Antibody'),
        ('JAK2', '18.6', '0.95', 'Small molecule'),
        ('FCER1A', '5.5', '0.85', 'Antibody'),
        ('IL13', '4.7', '0.92', 'Antibody'),
        ('KIT', '4.2', '0.90', 'Small molecule'),
    ]
    for i, row in enumerate(data):
        for j, val in enumerate(row):
            table1.rows[i+1].cells[j].text = val
    
    doc.add_paragraph()
    
    # Drug candidates
    res3 = doc.add_paragraph()
    res3.add_run("Drug repurposing candidates").italic = True
    doc.add_paragraph(f"Mapping yielded {DD_STATS['total_drug_candidates']} drug-target pairs comprising {DD_STATS['unique_drugs']} unique drugs. {DD_STATS['approved_drugs']} are FDA-approved (59%). Table 2 shows top candidates.")
    
    doc.add_paragraph()
    
    # Table 2
    t2_cap = doc.add_paragraph()
    t2_cap.add_run("Table 2. ").bold = True
    t2_cap.add_run("Top 10 drug repurposing candidates")
    
    table2 = doc.add_table(rows=11, cols=5)
    table2.style = 'Table Grid'
    
    headers2 = ['Drug', 'Target', 'Mechanism', 'Phase', 'Score']
    for i, h in enumerate(headers2):
        cell = table2.rows[0].cells[i]
        cell.text = h
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'D9E2F3')
    
    drugs = [
        ('Tralokinumab', 'IL-13', 'Anti-IL-13', 'Approved', '0.267'),
        ('Lebrikizumab', 'IL-13', 'Anti-IL-13', 'Phase 3', '0.213'),
        ('Ruxolitinib', 'JAK2', 'JAK1/2 inh', 'Approved', '0.176'),
        ('Baricitinib', 'JAK2', 'JAK1/2 inh', 'Approved', '0.176'),
        ('Fedratinib', 'JAK2', 'JAK2 inh', 'Approved', '0.176'),
        ('Pacritinib', 'JAK2', 'JAK2/FLT3', 'Approved', '0.176'),
        ('OC-459', 'CRTH2', 'Anti-CRTH2', 'Phase 2', '0.160'),
        ('Omalizumab', 'IgE', 'Anti-IgE', 'Approved', '0.047'),
        ('Dupilumab', 'IL-4Rα', 'Anti-IL-4Rα', 'Approved', '0.043'),
        ('Ligelizumab', 'IgE', 'Anti-IgE', 'Phase 3', '0.034'),
    ]
    for i, row in enumerate(drugs):
        for j, val in enumerate(row):
            table2.rows[i+1].cells[j].text = val
    
    doc.add_paragraph()
    
    # ========== DISCUSSION ==========
    doc.add_heading('Discussion', level=1)
    
    doc.add_paragraph(f"This study demonstrates an ML-guided pipeline translating validated transcriptomic signatures into prioritized drug candidates. The identification of {DD_STATS['approved_drugs']} FDA-approved drugs supports translational validity.")
    
    doc.add_paragraph("Periostin dominance (35.5% importance) aligns with its role as IL-13 biomarker [5,6]. High-periostin patients show enhanced response to lebrikizumab [24], supporting periostin-based stratification for IL-13 therapies across phenotypes.")
    
    doc.add_paragraph("JAK inhibitors emerged as highest-scoring drug class with four approved candidates. Oral administration offers adherence advantages over injectable biologics [10,11]. The cross-tissue validation (AUC {:.2f}) suggests conserved Type 2 signatures across epithelial barriers [23], enabling pan-atopic drug evaluation.".format(ext_auc))
    
    doc.add_paragraph("Limitations include computational nature requiring clinical validation, curated gene set potentially missing novel targets, and small validation cohort (n=38) contributing to wide confidence intervals.")
    
    # ========== CONCLUSIONS ==========
    doc.add_heading('Conclusions', level=1)
    
    doc.add_paragraph(f"This ML-guided drug repurposing pipeline successfully translated cross-validated transcriptomic signatures into prioritized therapeutic candidates. External validation (AUC {ext_auc:.2f}) confirmed cross-tissue generalizability. The identification of {DD_STATS['approved_drugs']} FDA-approved drugs—including tralokinumab, JAK inhibitors, and omalizumab—supports immediate clinical translation through indication expansion studies.")
    
    # ========== STATEMENTS AND DECLARATIONS ==========
    doc.add_heading('Statements and Declarations', level=1)
    
    # Acknowledgements
    ack = doc.add_paragraph()
    ack.add_run("Acknowledgements: ").bold = True
    ack.add_run("The author acknowledges the investigators who deposited GSE4302 and GSE19187 in NCBI GEO.")
    
    # Funding
    fund = doc.add_paragraph()
    fund.add_run("Funding: ").bold = True
    fund.add_run("NA")
    
    # Conflicts of interest
    coi = doc.add_paragraph()
    coi.add_run("Conflicts of interest: ").bold = True
    coi.add_run("The author declares no conflicts of interest.")
    
    # Author contributions
    auth = doc.add_paragraph()
    auth.add_run("Author Contributions: ").bold = True
    auth.add_run("SHS conceived the study, designed the methodology, performed all computational analyses, interpreted results, and wrote the manuscript.")
    
    # Data availability
    data_av = doc.add_paragraph()
    data_av.add_run("Data availability: ").bold = True
    data_av.add_run("All transcriptomic data used in this study are publicly available from NCBI GEO (GSE4302, GSE19187). Analysis code is available at: https://github.com/hssling/Allergy_DrugRepurposing")
    
    # Ethics approval
    ethics = doc.add_paragraph()
    ethics.add_run("Ethics approval and consent to participate: ").bold = True
    ethics.add_run("This study used publicly available, de-identified datasets. Ethics committee approval was not required for secondary analysis of existing public data consistent with exemptions in 45 CFR 46.104.")
    
    doc.add_page_break()
    
    # ========== REFERENCES ==========
    doc.add_heading('References', level=1)
    
    for ref in REFERENCES:
        p = doc.add_paragraph()
        p.add_run(f"[{ref['id']}] ")
        p.add_run(ref['text'])
    
    doc.save(OUTPUT_FILE)
    print(f"✓ ADMET and DMPK formatted manuscript saved: {OUTPUT_FILE}")
    print("\n  Compliant with journal guidelines:")
    print("    - 11pt Calibri font")
    print("    - 1.5 line spacing")
    print("    - A4 page, 2cm margins")
    print("    - Structured abstract (4 sections)")
    print("    - Keywords separated by semicolon")
    print("    - Running title (5 words max)")
    print("    - References in [square brackets] with DOI")
    print("    - All required statements included")

if __name__ == "__main__":
    create_manuscript()
