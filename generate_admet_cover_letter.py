"""
Generate Cover Letter for ADMET and DMPK (FREE APC Journal)
Drug Discovery Manuscript Submission
"""

from docx import Document
from docx.shared import Pt
from datetime import datetime
from pathlib import Path

OUTPUT_FILE = Path("D:/research-automation/TB multiomics/Allergy_MultiModal_Discovery/manuscripts/Cover_Letter_ADMET_DMPK.docx")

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
    doc.add_paragraph("ADMET and DMPK")
    doc.add_paragraph("International Association of Physical Chemists (IAPC)")
    
    doc.add_paragraph()
    
    # Subject
    subj = doc.add_paragraph()
    subj.add_run("Subject: ").bold = True
    subj.add_run("Submission of Original Research Article")
    
    doc.add_paragraph()
    
    # Salutation
    doc.add_paragraph("Dear Editor,")
    doc.add_paragraph()
    
    # Paragraph 1: Manuscript introduction
    doc.add_paragraph(
        "I am pleased to submit our manuscript entitled \"Machine Learning-Guided Drug Repurposing for Allergic Diseases: "
        "Translating Cross-Validated Transcriptomic Signatures into Therapeutic Candidates\" for consideration as an Original Research Article "
        "in ADMET and DMPK."
    )
    
    doc.add_paragraph()
    
    # Paragraph 2: Relevance to journal scope
    doc.add_paragraph(
        "This manuscript is well-aligned with the scope of ADMET and DMPK, as it presents a computational framework for drug repurposing "
        "that integrates machine learning analysis of transcriptomic data with comprehensive drug-target databases (Open Targets, ChEMBL, DrugBank). "
        "The study systematically evaluates druggability scores and clinical development phases—key ADMET and DMPK-relevant parameters—to "
        "prioritize therapeutic candidates for allergic diseases."
    )
    
    doc.add_paragraph()
    
    # Paragraph 3: Key findings
    doc.add_paragraph(
        "Key findings include: (1) External validation on an independent cohort (nasal epithelium, allergic rhinitis) achieved AUC of 0.76, "
        "confirming cross-tissue generalizability; (2) From 5 ML-prioritized targets, we identified 17 drug-target pairs comprising 15 unique drugs, "
        "of which 10 are FDA-approved; (3) JAK inhibitors and IL-13 biologics emerged as top candidates with established ADMET profiles, "
        "supporting their evaluation for indication expansion."
    )
    
    doc.add_paragraph()
    
    # Paragraph 4: Computational DMPK relevance
    doc.add_paragraph(
        "The composite drug repurposing score integrates ML feature importance with Open Targets druggability scores—which incorporate "
        "tractability assessments relevant to ADMET considerations (small molecule accessibility vs. antibody targets). "
        "This approach provides a systematic framework applicable to other therapeutic areas, aligning with the journal's focus on "
        "computational methods in drug metabolism and pharmacokinetics."
    )
    
    doc.add_paragraph()
    
    # Confirmations
    conf = doc.add_paragraph()
    conf.add_run("Author Confirmations:").bold = True
    
    doc.add_paragraph("• This manuscript has not been published elsewhere and is not under consideration by another journal.", style='List Bullet')
    doc.add_paragraph("• All authors have read and approved the manuscript.", style='List Bullet')
    doc.add_paragraph("• The author meets authorship criteria.", style='List Bullet')
    doc.add_paragraph("• No conflicts of interest exist.", style='List Bullet')
    doc.add_paragraph("• Ethics approval was not required (public data analysis).", style='List Bullet')
    doc.add_paragraph("• AI-assisted tools were used and disclosed in Methods.", style='List Bullet')
    doc.add_paragraph("• All data are publicly available (NCBI GEO).", style='List Bullet')
    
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
