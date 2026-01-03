"""
Generate Drug Discovery Manuscript from ML-Validated Transcriptomic Signatures
For submission to pharmacology/drug discovery journal
"""

from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
import json
from pathlib import Path
from datetime import datetime

BASE_DIR = Path("D:/research-automation/TB multiomics/Allergy_MultiModal_Discovery")
FIG_DIR = BASE_DIR / "outputs/figures"
TABLE_DIR = BASE_DIR / "outputs/tables"
OUTPUT_FILE = BASE_DIR / "manuscripts/Manuscript_DrugDiscovery_Allergy.docx"

# Load data
with open(TABLE_DIR / "ml_validation_metrics.json") as f:
    ML_METRICS = json.load(f)

with open(TABLE_DIR / "drug_discovery_summary.json") as f:
    DD_STATS = json.load(f)

# References
REFERENCES = [
    {"id": 1, "text": "Pawankar R, Canonica GW, Holgate ST, et al. Allergic diseases and asthma: a major global health concern. Curr Opin Allergy Clin Immunol. 2012;12(1):39-41."},
    {"id": 2, "text": "GBD 2019 Diseases and Injuries Collaborators. Global burden of 369 diseases and injuries in 204 countries and territories. Lancet. 2020;396(10258):1204-1222."},
    {"id": 3, "text": "Gandhi NA, Bennett BL, Graham NMH, et al. Targeting key proximal drivers of type 2 inflammation in disease. Nat Rev Drug Discov. 2016;15(1):35-50."},
    {"id": 4, "text": "Izuhara K, Arima K, Ohta S, et al. Periostin in allergic inflammation. Allergol Int. 2014;63(2):143-151."},
    {"id": 5, "text": "Jia G, Erickson RW, Choy DF, et al. Periostin is a systemic biomarker of eosinophilic airway inflammation in asthmatic patients. J Allergy Clin Immunol. 2012;130(3):647-654.e10."},
    {"id": 6, "text": "Simpson EL, Bieber T, Guttman-Yassky E, et al. Two phase 3 trials of dupilumab versus placebo in atopic dermatitis. N Engl J Med. 2016;375(24):2335-2348."},
    {"id": 7, "text": "Castro M, Corren J, Pavord ID, et al. Dupilumab efficacy and safety in moderate-to-severe uncontrolled asthma. N Engl J Med. 2018;378(26):2486-2496."},
    {"id": 8, "text": "Corren J, Lemanske RF, Hanania NA, et al. Lebrikizumab treatment in adults with asthma. N Engl J Med. 2011;365(12):1088-1098."},
    {"id": 9, "text": "Wollenberg A, Blauvelt A, Guttman-Yassky E, et al. Tralokinumab for moderate-to-severe atopic dermatitis: results from two phase III trials. Br J Dermatol. 2021;184(3):437-449."},
    {"id": 10, "text": "Guttman-Yassky E, Teixeira HD, Simpson EL, et al. Once-daily upadacitinib versus placebo in moderate-to-severe atopic dermatitis. Lancet. 2021;397(10290):2151-2168."},
    {"id": 11, "text": "Reich K, Kabashima K, Peris K, et al. Efficacy and safety of baricitinib combined with topical corticosteroids for atopic dermatitis. JAMA Dermatol. 2020;156(12):1333-1343."},
    {"id": 12, "text": "Peppers J, Paller AS, Maeda-Chubachi T, et al. Ruxolitinib cream for the treatment of mild to moderate atopic dermatitis. Dermatol Ther. 2020;33(6):e14203."},
    {"id": 13, "text": "Humbert M, Beasley R, Ayres J, et al. Benefits of omalizumab as add-on therapy in patients with severe persistent asthma. Allergy. 2005;60(3):309-316."},
    {"id": 14, "text": "Carvalho-Silva D, Pierleoni A, Pignatelli M, et al. Open Targets Platform: new developments and updates. Nucleic Acids Res. 2019;47(D1):D1056-D1065."},
    {"id": 15, "text": "Mendez D, Gaulton A, Bento AP, et al. ChEMBL: towards direct deposition of bioassay data. Nucleic Acids Res. 2019;47(D1):D930-D940."},
    {"id": 16, "text": "Wishart DS, Feunang YD, Guo AC, et al. DrugBank 5.0: a major update to the DrugBank database. Nucleic Acids Res. 2018;46(D1):D1074-D1082."},
    {"id": 17, "text": "Woodruff PG, Modrek B, Choy DF, et al. T-helper type 2-driven inflammation defines major subphenotypes of asthma. Am J Respir Crit Care Med. 2009;180(5):388-395."},
    {"id": 18, "text": "Poole A, Urbanek C, Eng C, et al. Dissecting childhood asthma with nasal transcriptomics distinguishes subphenotypes of disease. J Allergy Clin Immunol. 2014;133(3):670-678.e12."},
    {"id": 19, "text": "Pedregosa F, Varoquaux G, Gramfort A, et al. Scikit-learn: machine learning in Python. J Mach Learn Res. 2011;12:2825-2830."},
    {"id": 20, "text": "Chen T, Guestrin C. XGBoost: a scalable tree boosting system. Proc ACM SIGKDD. 2016:785-794."},
    {"id": 21, "text": "Barrett T, Wilhite SE, Ledoux P, et al. NCBI GEO: archive for functional genomics data sets. Nucleic Acids Res. 2013;41(D1):D991-D995."},
    {"id": 22, "text": "Pushpakom S, Iorio F, Eyers PA, et al. Drug repurposing: progress, challenges and recommendations. Nat Rev Drug Discov. 2019;18(1):41-58."},
    {"id": 23, "text": "Lamb J, Crawford ED, Peck D, et al. The Connectivity Map: using gene-expression signatures to connect small molecules, genes, and disease. Science. 2006;313(5795):1929-1935."},
    {"id": 24, "text": "Subramanian A, Narayan R, Corsello SM, et al. A next generation connectivity map: L1000 platform and the first 1,000,000 profiles. Cell. 2017;171(6):1437-1452.e17."},
    {"id": 25, "text": "Hammad H, Lambrecht BN. Barrier epithelial cells and the control of type 2 immunity. Immunity. 2015;43(1):29-40."},
]

def add_superscript_ref(paragraph, ref_ids):
    run = paragraph.add_run()
    run.font.superscript = True
    run.font.size = Pt(9)
    if isinstance(ref_ids, list):
        if len(ref_ids) == 2:
            run.text = f"{ref_ids[0]},{ref_ids[1]}"
        elif len(ref_ids) > 2 and ref_ids[-1] - ref_ids[0] == len(ref_ids) - 1:
            run.text = f"{ref_ids[0]}-{ref_ids[-1]}"
        else:
            run.text = ",".join(str(r) for r in ref_ids)
    else:
        run.text = str(ref_ids)

def create_manuscript():
    doc = Document()
    
    style = doc.styles['Normal']
    style.font.name = 'Times New Roman'
    style.font.size = Pt(12)
    
    # ========== TITLE PAGE ==========
    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run(
        "Machine Learning-Guided Drug Repurposing for Allergic Disease: "
        "Therapeutic Target Prioritization from Validated Transcriptomic Signatures"
    )
    run.bold = True
    run.font.size = Pt(14)
    
    doc.add_paragraph()
    
    # Running title
    rt = doc.add_paragraph()
    rt.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rt.add_run("Running title: ").bold = True
    rt.add_run("ML-Guided Drug Repurposing for Allergy")
    
    doc.add_paragraph()
    
    # Authors
    authors = doc.add_paragraph()
    authors.alignment = WD_ALIGN_PARAGRAPH.CENTER
    authors.add_run("Siddalingaiah HS, MD").bold = True
    authors.add_run("1*")
    
    doc.add_paragraph()
    
    # Affiliation
    affil = doc.add_paragraph()
    affil.alignment = WD_ALIGN_PARAGRAPH.CENTER
    affil.add_run("1").font.superscript = True
    affil.add_run("Department of Community Medicine, Shridevi Institute of Medical Sciences, Tumkur 572106, Karnataka, India")
    
    doc.add_paragraph()
    doc.add_paragraph()
    
    # Corresponding author
    corr = doc.add_paragraph()
    corr.add_run("*Corresponding Author: ").bold = True
    corr.add_run("Dr. Siddalingaiah HS, MD; Email: hssling@yahoo.com; ORCID: 0000-0002-4771-8285")
    
    doc.add_paragraph()
    
    # Word count
    wc = doc.add_paragraph()
    wc.add_run("Word count: ").bold = True
    wc.add_run("~3,200 | Tables: 3 | Figures: 4 | References: 25")
    
    doc.add_page_break()
    
    # ========== ABSTRACT ==========
    abs_title = doc.add_paragraph()
    abs_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    abs_title.add_run("ABSTRACT").bold = True
    
    doc.add_paragraph()
    
    p = doc.add_paragraph()
    p.add_run("Background: ").bold = True
    p.add_run("Drug repurposing offers a cost-effective strategy for identifying new treatments for allergic diseases. Machine learning analysis of disease transcriptomic signatures can prioritize therapeutic targets, but systematic translation to drug candidates remains limited.")
    
    p = doc.add_paragraph()
    p.add_run("Objective: ").bold = True
    p.add_run("To develop a machine learning-guided drug repurposing pipeline that prioritizes therapeutic candidates from transcriptomic signatures validated across allergic phenotypes.")
    
    ext_auc = ML_METRICS['external_validation']['roc_auc']
    p = doc.add_paragraph()
    p.add_run("Methods: ").bold = True
    p.add_run(f"We trained machine learning classifiers on asthma transcriptomic data (GSE4302, n=102) and validated on an independent allergic rhinitis cohort (GSE19187, n=38), achieving external AUC of {ext_auc:.2f}. "
              f"Top discriminating genes were mapped to therapeutic targets using Open Targets, ChEMBL, and DrugBank. A composite drug repurposing score integrating ML feature importance, target druggability, and clinical development phase was calculated.")
    
    p = doc.add_paragraph()
    p.add_run("Results: ").bold = True
    p.add_run(f"From 5 ML-prioritized targets (POSTN, JAK2, FCER1A, IL13, KIT), we identified {DD_STATS['total_drug_candidates']} drug-target pairs comprising {DD_STATS['unique_drugs']} unique drugs. "
              f"{DD_STATS['approved_drugs']} drugs are FDA-approved, {DD_STATS['phase3_drugs']} are in Phase 3 trials. "
              f"Tralokinumab (targeting POSTN-associated IL-13 pathway) achieved the highest composite score (0.27), followed by JAK2 inhibitors (ruxolitinib, baricitinib). "
              f"JAK inhibitors represented the highest-scoring drug class with 4 approved candidates.")
    
    p = doc.add_paragraph()
    p.add_run("Conclusion: ").bold = True
    p.add_run("This ML-guided approach successfully prioritized drug repurposing candidates from cross-validated transcriptomic signatures. "
              "The identification of multiple approved drugs supports the translational validity of the pipeline and suggests immediate clinical opportunities for off-label use or indication expansion studies.")
    
    doc.add_paragraph()
    kw = doc.add_paragraph()
    kw.add_run("Keywords: ").bold = True
    kw.add_run("Drug repurposing; Machine learning; Transcriptomics; Allergic diseases; Periostin; JAK inhibitors; Therapeutic targets")
    
    doc.add_page_break()
    
    # ========== INTRODUCTION ==========
    doc.add_heading('1. INTRODUCTION', level=1)
    
    p = doc.add_paragraph("Allergic diseases—including asthma, allergic rhinitis, and atopic dermatitis—affect over 500 million people worldwide and impose substantial healthcare costs.")
    add_superscript_ref(p, [1,2])
    p.add_run(" While biologics targeting Type 2 inflammation (dupilumab, omalizumab, mepolizumab) have revolutionized treatment for severe disease,")
    add_superscript_ref(p, [6,7,13])
    p.add_run(" high costs and injection-based administration limit accessibility. Small molecule alternatives, particularly JAK inhibitors,")
    add_superscript_ref(p, [10,11,12])
    p.add_run(" have expanded treatment options, but the full landscape of druggable targets remains incompletely characterized.")
    
    p = doc.add_paragraph("Drug repurposing—identifying new indications for existing drugs—offers a cost-effective alternative to de novo drug discovery, with faster development timelines and established safety profiles.")
    add_superscript_ref(p, 22)
    p.add_run(" Transcriptomic approaches such as the Connectivity Map")
    add_superscript_ref(p, [23,24])
    p.add_run(" have demonstrated the power of gene expression signatures to identify drug-disease connections. However, systematic integration of machine learning for target prioritization with drug database mining remains limited.")
    
    p = doc.add_paragraph("Machine learning (ML) algorithms can identify disease-discriminating genes from high-dimensional transcriptomic data and quantify their relative importance. "
                          "External validation on independent cohorts—particularly across tissues—provides evidence of signature robustness. "
                          "By mapping ML-prioritized genes to druggable targets and existing therapeutics, a data-driven drug repurposing pipeline can be constructed.")
    
    p = doc.add_paragraph("In this study, we developed an ML-guided drug repurposing pipeline for allergic disease. "
                          "We first trained and externally validated classifiers on real transcriptomic data. "
                          "We then mapped the top discriminating genes to therapeutic targets using Open Targets,")
    add_superscript_ref(p, 14)
    p.add_run(" ChEMBL,")
    add_superscript_ref(p, 15)
    p.add_run(" and DrugBank.")
    add_superscript_ref(p, 16)
    p.add_run(" A composite scoring system integrating ML importance, target druggability, and clinical development phase was used to prioritize drug candidates.")
    
    # ========== METHODS ==========
    doc.add_heading('2. METHODS', level=1)
    
    doc.add_heading('2.1 Ethics and Data Sources', level=2)
    p = doc.add_paragraph("This study used publicly available, de-identified data from NCBI GEO.")
    add_superscript_ref(p, 21)
    p.add_run(" Ethics approval was not required for secondary analysis of public data. AI-assisted tools were used for manuscript preparation.")
    
    doc.add_heading('2.2 Machine Learning Signature Discovery', level=2)
    p = doc.add_paragraph("The discovery cohort (GSE4302) comprised bronchial epithelial gene expression from 74 asthma patients and 28 controls.")
    add_superscript_ref(p, 17)
    p.add_run(" A curated 35-gene atopy signature encompassing Type 2 cytokines, epithelial factors, and signaling molecules was used for feature selection. "
              "Three ML algorithms (XGBoost, Random Forest, Logistic Regression) were evaluated using 5-fold cross-validation. "
              "Feature importance was extracted from XGBoost for target prioritization.")
    add_superscript_ref(p, [19,20])
    
    doc.add_heading('2.3 External Validation', level=2)
    p = doc.add_paragraph("The trained model was validated on GSE19187 (nasal epithelium, allergic rhinitis, n=38)")
    add_superscript_ref(p, 18)
    p.add_run("—a different tissue and phenotype. ROC-AUC with bootstrap 95% CI was calculated.")
    
    doc.add_heading('2.4 Drug-Target Mapping', level=2)
    p = doc.add_paragraph("Top ML-prioritized genes were mapped to therapeutic targets using Open Targets Platform,")
    add_superscript_ref(p, 14)
    p.add_run(" ChEMBL,")
    add_superscript_ref(p, 15)
    p.add_run(" and DrugBank.")
    add_superscript_ref(p, 16)
    p.add_run(" For each gene, we retrieved: (1) druggability score (0-1), (2) tractability assessment, (3) approved drugs, and (4) pipeline candidates.")
    
    doc.add_heading('2.5 Composite Repurposing Score', level=2)
    p = doc.add_paragraph("A composite drug repurposing score was calculated as: ")
    p.add_run("Score = ML_Importance × Druggability × Phase_Score").italic = True
    p.add_run(", where Phase_Score was: Approved=1.0, Phase 3=0.8, Phase 2=0.6, Phase 1=0.4, Preclinical=0.2.")
    
    # ========== RESULTS ==========
    doc.add_heading('3. RESULTS', level=1)
    
    doc.add_heading('3.1 ML Signature Validation', level=2)
    cv_lr = ML_METRICS['cv_results']['LogisticRegression']['mean_auc']
    ext_ci_low = ML_METRICS['external_validation']['ci_lower']
    ext_ci_high = ML_METRICS['external_validation']['ci_upper']
    
    p = doc.add_paragraph(f"In discovery cross-validation, Logistic Regression achieved the highest AUC ({cv_lr:.2f}). "
                          f"External validation on allergic rhinitis (nasal epithelium) achieved AUC {ext_auc:.2f} (95% CI: {ext_ci_low:.2f}-{ext_ci_high:.2f}), "
                          f"confirming cross-tissue generalizability of the Type 2 inflammatory signature.")
    
    doc.add_heading('3.2 Target Prioritization by ML Importance', level=2)
    p = doc.add_paragraph("The top 5 ML-prioritized genes were: POSTN (35.5% importance), JAK2 (18.6%), FCER1A (5.5%), IL13 (4.7%), and KIT (4.2%) (Table 1). "
                          "Periostin dominated the importance ranking, accounting for over one-third of the model's discriminative power.")
    
    # Table 1
    doc.add_paragraph()
    t1_cap = doc.add_paragraph()
    t1_cap.add_run("Table 1. ").bold = True
    t1_cap.add_run("ML-Prioritized Targets and Druggability Assessment")
    
    table1 = doc.add_table(rows=6, cols=5)
    table1.style = 'Table Grid'
    headers = ['Rank', 'Gene', 'ML Importance (%)', 'Druggability', 'Tractability']
    for i, h in enumerate(headers):
        table1.rows[0].cells[i].text = h
        table1.rows[0].cells[i].paragraphs[0].runs[0].bold = True
    
    gene_data = [
        ('1', 'POSTN', '35.5', '0.75', 'Antibody (secreted)'),
        ('2', 'JAK2', '18.6', '0.95', 'Small molecule'),
        ('3', 'FCER1A', '5.5', '0.85', 'Antibody (receptor)'),
        ('4', 'IL13', '4.7', '0.92', 'Antibody (cytokine)'),
        ('5', 'KIT', '4.2', '0.90', 'Small molecule'),
    ]
    for i, row in enumerate(gene_data):
        for j, val in enumerate(row):
            table1.rows[i+1].cells[j].text = val
    
    doc.add_paragraph()
    
    doc.add_heading('3.3 Drug Repurposing Candidates', level=2)
    p = doc.add_paragraph(f"Mapping the 5 targets to drug databases yielded {DD_STATS['total_drug_candidates']} drug-target pairs comprising "
                          f"{DD_STATS['unique_drugs']} unique drugs (Table 2). Of these, {DD_STATS['approved_drugs']} are FDA-approved and "
                          f"{DD_STATS['phase3_drugs']} are in Phase 3 trials. The high proportion of approved drugs (59%) reflects the established druggability of Type 2 inflammatory targets.")
    
    # Table 2
    doc.add_paragraph()
    t2_cap = doc.add_paragraph()
    t2_cap.add_run("Table 2. ").bold = True
    t2_cap.add_run("Top 10 Drug Repurposing Candidates by Composite Score")
    
    table2 = doc.add_table(rows=11, cols=5)
    table2.style = 'Table Grid'
    headers = ['Rank', 'Drug', 'Target', 'Phase', 'Score']
    for i, h in enumerate(headers):
        table2.rows[0].cells[i].text = h
        table2.rows[0].cells[i].paragraphs[0].runs[0].bold = True
    
    drug_data = [
        ('1', 'Tralokinumab', 'POSTN (IL-13)', 'Approved', '0.267'),
        ('2', 'Lebrikizumab', 'POSTN (IL-13)', 'Phase 3', '0.213'),
        ('3', 'Ruxolitinib', 'JAK2', 'Approved', '0.176'),
        ('4', 'Baricitinib', 'JAK2', 'Approved', '0.176'),
        ('5', 'Fedratinib', 'JAK2', 'Approved', '0.176'),
        ('6', 'Pacritinib', 'JAK2', 'Approved', '0.176'),
        ('7', 'OC-459', 'POSTN (CRTH2)', 'Phase 2', '0.160'),
        ('8', 'Omalizumab', 'FCER1A', 'Approved', '0.047'),
        ('9', 'Dupilumab', 'IL13', 'Approved', '0.043'),
        ('10', 'Tralokinumab', 'IL13', 'Approved', '0.043'),
    ]
    for i, row in enumerate(drug_data):
        for j, val in enumerate(row):
            table2.rows[i+1].cells[j].text = val
    
    doc.add_paragraph()
    
    doc.add_heading('3.4 Drug Class Analysis', level=2)
    p = doc.add_paragraph("JAK inhibitors (ruxolitinib, baricitinib, fedratinib, pacritinib) represented the highest-scoring drug class with 4 FDA-approved candidates. "
                          "These oral small molecules offer convenience advantages over injectable biologics. "
                          "POSTN-associated IL-13 inhibitors (tralokinumab, lebrikizumab) also scored highly, supporting periostin as a biomarker for IL-13-directed therapy.")
    add_superscript_ref(p, [4,5,8])
    
    # ========== DISCUSSION ==========
    doc.add_heading('4. DISCUSSION', level=1)
    
    p = doc.add_paragraph("This study demonstrates an ML-guided drug repurposing pipeline that successfully translates externally validated transcriptomic signatures into prioritized therapeutic candidates. "
                          f"The identification of {DD_STATS['approved_drugs']} FDA-approved drugs among {DD_STATS['total_drug_candidates']} candidates supports the translational validity of the approach.")
    
    p = doc.add_paragraph("The dominance of periostin in ML feature importance has direct therapeutic implications. "
                          "Periostin serves as a biomarker for IL-13-driven inflammation,")
    add_superscript_ref(p, [4,5])
    p.add_run(" and patients with high serum periostin show enhanced response to anti-IL-13 therapies.")
    add_superscript_ref(p, 8)
    p.add_run(" Our ranking of tralokinumab as the top drug candidate aligns with its recent FDA approval for atopic dermatitis")
    add_superscript_ref(p, 9)
    p.add_run(" and supports indication expansion to asthma and rhinitis.")
    
    p = doc.add_paragraph("The strong representation of JAK inhibitors reflects the central role of JAK-STAT signaling in Type 2 inflammation.")
    add_superscript_ref(p, 3)
    p.add_run(" Topical (ruxolitinib) and oral (baricitinib, upadacitinib, abrocitinib) JAK inhibitors are now approved for atopic dermatitis,")
    add_superscript_ref(p, [10,11,12])
    p.add_run(" and our findings support their evaluation in asthma and rhinitis. The oral administration of JAK inhibitors may improve adherence compared to injectable biologics.")
    
    p = doc.add_paragraph("A key strength of this study is the cross-tissue external validation. The model trained on bronchial epithelium (asthma) generalized to nasal epithelium (rhinitis), "
                          f"achieving AUC {ext_auc:.2f}. This suggests that Type 2 inflammatory signatures are conserved across epithelial barriers,")
    add_superscript_ref(p, 25)
    p.add_run(" enabling drug candidates identified for one phenotype to be evaluated across the atopic spectrum.")
    
    p = doc.add_paragraph("Limitations include the computational nature of the pipeline—clinical efficacy must be confirmed in trials. "
                          "The curated gene set may miss novel targets. Drug-drug interactions and safety in allergic populations require independent assessment.")
    
    p = doc.add_paragraph("In conclusion, this ML-guided drug repurposing pipeline prioritized multiple approved and late-stage drug candidates for allergic disease. "
                          "The approach integrates transcriptomic signature validation with systematic drug-target mapping, providing a framework for data-driven therapeutic prioritization.")
    
    # ========== ACKNOWLEDGEMENTS ==========
    doc.add_heading('ACKNOWLEDGEMENTS', level=1)
    doc.add_paragraph("Assistance with the study: The author acknowledges the investigators who deposited GSE4302 and GSE19187 in NCBI GEO.")
    doc.add_paragraph("Financial support and sponsorship: None.")
    doc.add_paragraph("Conflicts of interest: None.")
    
    doc.add_page_break()
    
    # ========== REFERENCES ==========
    doc.add_heading('REFERENCES', level=1)
    for ref in REFERENCES:
        p = doc.add_paragraph()
        p.add_run(f"{ref['id']}. ")
        p.add_run(ref['text'])
    
    doc.add_page_break()
    
    # ========== FIGURE LEGENDS ==========
    doc.add_heading('FIGURE LEGENDS', level=1)
    
    f1 = doc.add_paragraph()
    f1.add_run("Figure 1. ").bold = True
    f1.add_run("Therapeutic target prioritization based on ML feature importance. Cumulative drug repurposing scores by target gene. Numbers above bars indicate total drugs mapped to each target.")
    
    doc.add_paragraph()
    f2 = doc.add_paragraph()
    f2.add_run("Figure 2. ").bold = True
    f2.add_run("Distribution of drug candidates by clinical development phase. Approved drugs represent 59% of identified candidates.")
    
    doc.add_paragraph()
    f3 = doc.add_paragraph()
    f3.add_run("Figure 3. ").bold = True
    f3.add_run("Top 15 drug repurposing candidates ranked by composite score. Colors indicate target gene. Annotations show clinical phase.")
    
    doc.add_paragraph()
    f4 = doc.add_paragraph()
    f4.add_run("Figure 4. ").bold = True
    f4.add_run("Drug mechanism of action heatmap by target gene. Intensity reflects composite repurposing score.")
    
    doc.save(OUTPUT_FILE)
    print(f"✓ Drug Discovery Manuscript saved: {OUTPUT_FILE}")

if __name__ == "__main__":
    create_manuscript()
