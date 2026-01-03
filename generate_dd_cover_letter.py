"""
Generate Cover Letter for Frontiers in Pharmacology
Drug Discovery Manuscript Submission
"""

from docx import Document
from docx.shared import Pt
from datetime import datetime
from pathlib import Path

OUTPUT_FILE = Path("D:/research-automation/TB multiomics/Allergy_MultiModal_Discovery/manuscripts/Cover_Letter_DrugDiscovery.docx")

def create_cover_letter():
    doc = Document()
    
    style = doc.styles['Normal']
    style.font.name = 'Times New Roman'
    style.font.size = Pt(12)
    
    # Date
    doc.add_paragraph(datetime.now().strftime("%B %d, %Y"))
    doc.add_paragraph()
    
    # Addressee
    doc.add_paragraph("Editor-in-Chief")
    doc.add_paragraph("Frontiers in Pharmacology")
    doc.add_paragraph("Experimental Pharmacology and Drug Discovery Section")
    
    doc.add_paragraph()
    
    # Subject
    subj = doc.add_paragraph()
    subj.add_run("Subject: ").bold = True
    subj.add_run("Manuscript Submission - Original Research Article")
    
    doc.add_paragraph()
    
    # Salutation
    doc.add_paragraph("Dear Editor,")
    doc.add_paragraph()
    
    # Paragraph 1: Manuscript introduction
    doc.add_paragraph(
        "I am pleased to submit our manuscript entitled \"Machine Learning-Guided Drug Repurposing for Allergic Diseases: "
        "Translating Cross-Validated Transcriptomic Signatures into Therapeutic Candidates\" for consideration as an Original Research Article "
        "in the Experimental Pharmacology and Drug Discovery section of Frontiers in Pharmacology."
    )
    
    doc.add_paragraph()
    
    # Paragraph 2: Significance
    doc.add_paragraph(
        "Allergic diseases affect over 500 million people worldwide, yet systematic approaches for identifying drug repurposing candidates "
        "from disease transcriptomic signatures remain limited. Our study addresses this gap by developing a machine learning (ML)-guided pipeline "
        "that integrates externally validated transcriptomic signatures with comprehensive drug databases (Open Targets, ChEMBL, DrugBank) "
        "to prioritize therapeutic candidates."
    )
    
    doc.add_paragraph()
    
    # Paragraph 3: Key findings
    doc.add_paragraph(
        "Key findings include: (1) External validation on an independent allergic rhinitis cohort achieved AUC of 0.76, confirming cross-tissue "
        "generalizability of the Type 2 inflammatory signature; (2) From 5 ML-prioritized targets (POSTN, JAK2, FCER1A, IL13, KIT), we identified "
        "17 drug-target pairs comprising 15 unique drugs, of which 10 are FDA-approved; (3) Tralokinumab (anti-IL-13) and JAK inhibitors "
        "(ruxolitinib, baricitinib) emerged as top candidates, supporting their evaluation for indication expansion to asthma and rhinitis."
    )
    
    doc.add_paragraph()
    
    # Paragraph 4: Relevance
    doc.add_paragraph(
        "This work is well-suited for Frontiers in Pharmacology as it presents a reproducible computational framework for data-driven drug repurposing "
        "applicable beyond allergic diseases. The identification of multiple FDA-approved drugs supports immediate clinical translation opportunities, "
        "aligning with the journal's focus on translational pharmacology."
    )
    
    doc.add_paragraph()
    
    # Confirmations
    conf = doc.add_paragraph()
    conf.add_run("Author Confirmations:").bold = True
    
    doc.add_paragraph("• This manuscript has not been published elsewhere and is not under consideration by another journal.", style='List Bullet')
    doc.add_paragraph("• All authors (single author) have read and approved the manuscript.", style='List Bullet')
    doc.add_paragraph("• The author meets ICMJE criteria for authorship.", style='List Bullet')
    doc.add_paragraph("• No conflicts of interest exist.", style='List Bullet')
    doc.add_paragraph("• Ethics approval was not required (public data analysis).", style='List Bullet')
    doc.add_paragraph("• AI-assisted tools were used and disclosed in the Methods section.", style='List Bullet')
    doc.add_paragraph("• All data are publicly available (NCBI GEO).", style='List Bullet')
    
    doc.add_paragraph()
    
    # APC waiver request
    apc = doc.add_paragraph()
    apc.add_run("APC Waiver Request: ").bold = True
    apc.add_run("As a researcher from a lower-middle-income country (India), I respectfully request an APC fee waiver or reduction "
                "in accordance with Frontiers' fee support policy.")
    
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
    doc.add_paragraph("ORCID: 0000-0002-4771-8285")
    
    doc.save(OUTPUT_FILE)
    print(f"✓ Cover letter saved: {OUTPUT_FILE}")

if __name__ == "__main__":
    create_cover_letter()
