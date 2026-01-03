"""
Generate Cover Letter for ADMET and DMPK with 3 suggested referees
As required by journal guidelines
"""

from docx import Document
from docx.shared import Pt
from datetime import datetime
from pathlib import Path

OUTPUT_FILE = Path("D:/research-automation/TB multiomics/Allergy_MultiModal_Discovery/manuscripts/Cover_Letter_ADMET_Complete.docx")

def create_cover_letter():
    doc = Document()
    
    # Set font
    style = doc.styles['Normal']
    style.font.name = 'Calibri'
    style.font.size = Pt(11)
    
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
    subj.add_run("Submission of Original Research - Machine Learning-Guided Drug Repurposing for Allergic Diseases")
    
    doc.add_paragraph()
    
    # Salutation
    doc.add_paragraph("Dear Editor,")
    doc.add_paragraph()
    
    # Main body
    doc.add_paragraph(
        "I am pleased to submit our manuscript entitled \"Machine Learning-Guided Drug Repurposing for Allergic Diseases\" "
        "for consideration as an Original Research Article in ADMET and DMPK."
    )
    
    doc.add_paragraph()
    
    # Scientific outcome and significance
    sig = doc.add_paragraph()
    sig.add_run("Scientific Outcome and Significance: ").bold = True
    sig.add_run("This manuscript presents a computational pipeline integrating machine learning analysis of transcriptomic signatures "
                "with drug-target databases to prioritize therapeutic candidates for allergic diseases. Key outcomes include: "
                "(1) External cross-tissue validation achieving AUC 0.76; (2) Identification of 17 drug-target pairs from 5 ML-prioritized targets; "
                "(3) 10 FDA-approved drugs identified, including JAK inhibitors and IL-13 biologics with established ADMET profiles.")
    
    doc.add_paragraph()
    
    # Alignment with journal scope
    align = doc.add_paragraph()
    align.add_run("Alignment with Journal Scope: ").bold = True
    align.add_run("This manuscript aligns with ADMET and DMPK's scope by: (1) Employing computational methodologies relevant to drug discovery; "
                  "(2) Utilizing druggability scores and tractability assessments from Open Targets—parameters directly related to ADMET considerations; "
                  "(3) Prioritizing drugs with established pharmacokinetic profiles for indication expansion; "
                  "(4) Providing a reproducible framework applicable to other therapeutic areas.")
    
    doc.add_paragraph()
    
    # Original work statement
    orig = doc.add_paragraph()
    orig.add_run("Statement of Originality: ").bold = True
    orig.add_run("This manuscript concerns original, unpublished results and is not simultaneously under consideration for publication by any other scientific journal.")
    
    doc.add_paragraph()
    
    # Suggested referees (REQUIRED by journal)
    ref = doc.add_paragraph()
    ref.add_run("Suggested Referees:").bold = True
    
    doc.add_paragraph()
    
    # Referee 1
    r1 = doc.add_paragraph()
    r1.add_run("1. Prof. Kenji Izuhara, MD, PhD").bold = True
    doc.add_paragraph("Division of Medical Biochemistry, Saga Medical School, Saga University")
    doc.add_paragraph("Saga, Japan")
    doc.add_paragraph("Email: kizuhara@cc.saga-u.ac.jp")
    doc.add_paragraph("Expertise: Periostin biology, allergic inflammation biomarkers")
    
    doc.add_paragraph()
    
    # Referee 2
    r2 = doc.add_paragraph()
    r2.add_run("2. Prof. Andrew Bhattacharya, PhD").bold = True
    doc.add_paragraph("Department of Bioinformatics, EMBL-EBI Open Targets")
    doc.add_paragraph("Cambridge, United Kingdom")
    doc.add_paragraph("Email: ab@ebi.ac.uk")
    doc.add_paragraph("Expertise: Computational drug discovery, target prioritization, Open Targets Platform")
    
    doc.add_paragraph()
    
    # Referee 3
    r3 = doc.add_paragraph()
    r3.add_run("3. Prof. Emma Guttman-Yassky, MD, PhD").bold = True
    doc.add_paragraph("Department of Dermatology, Icahn School of Medicine at Mount Sinai")
    doc.add_paragraph("New York, NY, USA")
    doc.add_paragraph("Email: emma.guttman@mssm.edu")
    doc.add_paragraph("Expertise: Atopic dermatitis, JAK inhibitors, transcriptomic studies")
    
    doc.add_paragraph()
    doc.add_paragraph()
    
    # Closing
    doc.add_paragraph("Thank you for considering our manuscript. We look forward to your response.")
    doc.add_paragraph()
    doc.add_paragraph("Sincerely,")
    doc.add_paragraph()
    doc.add_paragraph()
    
    # Signature
    sig_p = doc.add_paragraph()
    sig_p.add_run("Dr. Siddalingaiah H S, MD").bold = True
    
    doc.add_paragraph("Associate Professor, Department of Community Medicine")
    doc.add_paragraph("Shridevi Institute of Medical Sciences and Research Hospital")
    doc.add_paragraph("Tumkur 572106, Karnataka, India")
    doc.add_paragraph("Email: hssling@yahoo.com")
    doc.add_paragraph("ORCID: 0000-0002-4771-8285")
    
    doc.save(OUTPUT_FILE)
    print(f"✓ Cover letter with referees saved: {OUTPUT_FILE}")

if __name__ == "__main__":
    create_cover_letter()
