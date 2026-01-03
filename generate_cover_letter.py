"""
Generate Cover Letter for Asia Pacific Allergy
Required for all submissions per journal guidelines
"""

from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from datetime import datetime
from pathlib import Path

BASE_DIR = Path("D:/research-automation/TB multiomics/Allergy_MultiModal_Discovery")
OUTPUT_FILE = BASE_DIR / "manuscripts/Cover_Letter_APA_Final.docx"

def create_cover_letter():
    doc = Document()
    
    # Set font
    style = doc.styles['Normal']
    style.font.name = 'Times New Roman'
    style.font.size = Pt(12)
    
    # Date
    date = doc.add_paragraph(datetime.now().strftime("%B %d, %Y"))
    
    doc.add_paragraph()
    
    # Addressee
    doc.add_paragraph("Editor-in-Chief")
    doc.add_paragraph("Asia Pacific Allergy")
    doc.add_paragraph("Asia Pacific Association of Allergy, Asthma and Clinical Immunology (APAAACI)")
    
    doc.add_paragraph()
    
    # Subject
    subj = doc.add_paragraph()
    subj.add_run("Subject: ").bold = True
    subj.add_run("Submission of Original Article for Consideration")
    
    doc.add_paragraph()
    
    # Salutation
    doc.add_paragraph("Dear Editor,")
    
    doc.add_paragraph()
    
    # Body paragraph 1 - Manuscript introduction
    p1 = doc.add_paragraph(
        "I am pleased to submit our manuscript entitled \"Machine Learning Analysis of Transcriptomic Data Identifies Periostin as a Cross-Phenotype Biomarker for Allergic Disease\" "
        "for consideration as an Original Article in Asia Pacific Allergy."
    )
    
    doc.add_paragraph()
    
    # Body paragraph 2 - Significance
    p2 = doc.add_paragraph(
        "Allergic diseases including asthma and allergic rhinitis affect over 500 million people worldwide, with rapidly increasing prevalence in the Asia-Pacific region. "
        "While Type 2 inflammatory biomarkers have been proposed, systematic quantification of their discriminative power across phenotypes using machine learning has been limited. "
        "Our study addresses this gap by analyzing real transcriptomic data from the Gene Expression Omnibus (GSE4302 and GSE19187)."
    )
    
    doc.add_paragraph()
    
    # Body paragraph 3 - Key findings
    p3 = doc.add_paragraph(
        "Our key findings include: (1) Periostin (POSTN) emerged as the dominant discriminating gene, accounting for 35.5% of feature importance—the first machine learning-based quantification of its cross-phenotype discriminative power; "
        "(2) External validation on an independent allergic rhinitis cohort achieved AUC of 0.76 (95% CI: 0.59-0.89), demonstrating cross-tissue generalizability from bronchial to nasal epithelium; "
        "(3) JAK2 ranked second in importance, supporting the therapeutic potential of JAK inhibitors across allergic phenotypes."
    )
    
    doc.add_paragraph()
    
    # Body paragraph 4 - Relevance to journal
    p4 = doc.add_paragraph(
        "We believe this work is well-suited for Asia Pacific Allergy as it addresses the growing burden of allergic diseases in the Asia-Pacific region "
        "and provides a novel computational framework for biomarker discovery that can be applied to local patient populations. "
        "The identification of periostin as a universal biomarker has implications for patient stratification in emerging biologic therapies."
    )
    
    doc.add_paragraph()
    
    # Confirmations
    conf = doc.add_paragraph()
    conf.add_run("Confirmations:").bold = True
    
    doc.add_paragraph("• This manuscript has not been published elsewhere and is not under consideration by another journal.", style='List Bullet')
    doc.add_paragraph("• All authors have read and approved the manuscript.", style='List Bullet')
    doc.add_paragraph("• The author meets ICMJE criteria for authorship.", style='List Bullet')
    doc.add_paragraph("• No conflicts of interest exist.", style='List Bullet')
    doc.add_paragraph("• Ethics committee approval was not required as this study used publicly available, de-identified data.", style='List Bullet')
    doc.add_paragraph("• AI-assisted tools were used for manuscript preparation as disclosed in the Methods section.", style='List Bullet')
    
    doc.add_paragraph()
    
    # Closing
    doc.add_paragraph("Thank you for considering our manuscript. We look forward to your response.")
    
    doc.add_paragraph()
    doc.add_paragraph("Sincerely,")
    doc.add_paragraph()
    doc.add_paragraph()
    
    # Signature
    sig = doc.add_paragraph()
    sig.add_run("Dr. Siddalingaiah HS, MD").bold = True
    
    doc.add_paragraph("Associate Professor")
    doc.add_paragraph("Department of Community Medicine")
    doc.add_paragraph("Shridevi Institute of Medical Sciences and Research Hospital")
    doc.add_paragraph("Tumkur 572106, Karnataka, India")
    doc.add_paragraph("Email: hssling@yahoo.com")
    doc.add_paragraph("Tel: +91-9448080808")
    doc.add_paragraph("ORCID: 0000-0002-4771-8285")
    
    doc.save(OUTPUT_FILE)
    print(f"✓ Cover letter saved: {OUTPUT_FILE}")

if __name__ == "__main__":
    create_cover_letter()
