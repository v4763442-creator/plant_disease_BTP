import os
import sys
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from report_helpers import get_asset_path, set_cell_background, set_cell_margins

def create_30page_report():
    print("Initializing 30-Page Word Document...")
    doc = docx.Document()

    # Configure 1.0 inch margins on A4 paper
    section = doc.sections[0]
    section.top_margin = Inches(1.0)
    section.bottom_margin = Inches(1.0)
    section.left_margin = Inches(1.0)
    section.right_margin = Inches(1.0)
    section.page_width = Inches(8.27)
    section.page_height = Inches(11.69)

    # Configure default Normal style
    normal = doc.styles['Normal']
    normal.font.name = 'Times New Roman'
    normal.font.size = Pt(11.5)
    normal.font.color.rgb = RGBColor(0, 0, 0)
    normal.paragraph_format.line_spacing = 1.15
    normal.paragraph_format.space_after = Pt(4)

    # Ensure running top header is completely omitted (empty)
    header = section.header
    header.paragraphs[0].text = ""

    # Footer: Centered page numbers
    footer = section.footer
    p_ftr = footer.paragraphs[0]
    p_ftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r1 = p_ftr.add_run("Page ")
    r1.font.name = "Times New Roman"
    r1.font.size = Pt(9.5)
    p_ftr._p.append(parse_xml(r'<w:fldSimple %s w:instr="PAGE"/>' % nsdecls('w')))
    r2 = p_ftr.add_run(" of ")
    r2.font.name = "Times New Roman"
    r2.font.size = Pt(9.5)
    p_ftr._p.append(parse_xml(r'<w:fldSimple %s w:instr="NUMPAGES"/>' % nsdecls('w')))

    # Helper functions
    def add_h1(text):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(4)
        p.paragraph_format.space_after = Pt(6)
        r = p.add_run(text)
        r.font.name = "Times New Roman"
        r.font.size = Pt(14.5)
        r.bold = True
        r.font.color.rgb = RGBColor(16, 44, 87)
        return p

    def add_h2(text):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(4)
        p.paragraph_format.space_after = Pt(3)
        r = p.add_run(text)
        r.font.name = "Times New Roman"
        r.font.size = Pt(12)
        r.bold = True
        r.font.color.rgb = RGBColor(0, 0, 0)
        return p

    def add_p(text, bold_prefix="", italic=False):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.line_spacing = 1.15
        p.paragraph_format.space_after = Pt(4)
        if bold_prefix:
            rb = p.add_run(bold_prefix)
            rb.font.name = "Times New Roman"
            rb.font.size = Pt(11)
            rb.bold = True
        r = p.add_run(text)
        r.font.name = "Times New Roman"
        r.font.size = Pt(11)
        if italic:
            r.italic = True
        return p

    def add_img(filename, caption, width_in=4.6):
        path = get_asset_path(filename)
        if os.path.exists(path):
            p_img = doc.add_paragraph()
            p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_img.paragraph_format.space_before = Pt(2)
            p_img.paragraph_format.space_after = Pt(2)
            p_img.add_run().add_picture(path, width=Inches(width_in))
            p_cap = doc.add_paragraph()
            p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_cap.paragraph_format.space_before = Pt(0)
            p_cap.paragraph_format.space_after = Pt(4)
            rc = p_cap.add_run(caption)
            rc.font.name = "Times New Roman"
            rc.font.size = Pt(9.5)
            rc.italic = True

    # =========================================================================
    # PAGE 1: TITLE PAGE (Strictly 1 Page)
    # =========================================================================
    print("Building Page 1: Title Page...")
    p_t = doc.add_paragraph()
    p_t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_t.paragraph_format.space_before = Pt(0)
    p_t.paragraph_format.space_after = Pt(6)
    p_t.paragraph_format.line_spacing = 1.15
    rt = p_t.add_run("PLANT DISEASE PREDICTION USING LIGHTWEIGHT DEEP LEARNING ACROSS MULTIPLE CROP SPECIES")
    rt.font.name = "Times New Roman"
    rt.font.size = Pt(14.5)
    rt.bold = True
    rt.font.color.rgb = RGBColor(16, 44, 87)

    p_sub = doc.add_paragraph()
    p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_sub.paragraph_format.space_before = Pt(0)
    p_sub.paragraph_format.space_after = Pt(4)
    p_sub.paragraph_format.line_spacing = 1.15
    rs1 = p_sub.add_run("A MINOR PROJECT REPORT\nFor\n")
    rs1.font.name = "Times New Roman"
    rs1.font.size = Pt(10.5)
    rs1.bold = True
    rs2 = p_sub.add_run("B.TECH Project-I (CO401)\n\n")
    rs2.font.name = "Times New Roman"
    rs2.font.size = Pt(11.5)
    rs2.bold = True
    rs3 = p_sub.add_run("SUBMITTED IN PARTIAL FULFILLMENT OF THE\nREQUIREMENTS FOR THE AWARD OF DEGREE OF\n\n")
    rs3.font.name = "Times New Roman"
    rs3.font.size = Pt(9.5)
    rs3.bold = True
    rs4 = p_sub.add_run("BACHELOR OF TECHNOLOGY\nIN\nCOMPUTER ENGINEERING")
    rs4.font.name = "Times New Roman"
    rs4.font.size = Pt(11.5)
    rs4.bold = True

    p_logo = doc.add_paragraph()
    p_logo.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_logo.paragraph_format.space_before = Pt(2)
    p_logo.paragraph_format.space_after = Pt(4)
    logo_path = get_asset_path("dtu_logo.png")
    if os.path.exists(logo_path):
        p_logo.add_run().add_picture(logo_path, width=Inches(1.25))

    p_by = doc.add_paragraph()
    p_by.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_by.paragraph_format.space_before = Pt(0)
    p_by.paragraph_format.space_after = Pt(4)
    p_by.paragraph_format.line_spacing = 1.15
    rb1 = p_by.add_run("SUBMITTED BY\n")
    rb1.font.name = "Times New Roman"
    rb1.font.size = Pt(10)
    rb1.bold = True
    rb2 = p_by.add_run("VIVEK (23/CS/465)\nYOGESH KUMAR (23/CS/478)")
    rb2.font.name = "Times New Roman"
    rb2.font.size = Pt(11)
    rb2.bold = True

    p_sup = doc.add_paragraph()
    p_sup.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_sup.paragraph_format.space_before = Pt(0)
    p_sup.paragraph_format.space_after = Pt(6)
    p_sup.paragraph_format.line_spacing = 1.15
    rsup1 = p_sup.add_run("Under the supervision of\n")
    rsup1.font.name = "Times New Roman"
    rsup1.font.size = Pt(9.5)
    rsup2 = p_sup.add_run("Dr. Snigdha Agrawal")
    rsup2.font.name = "Times New Roman"
    rsup2.font.size = Pt(11.5)
    rsup2.bold = True

    p_dept = doc.add_paragraph()
    p_dept.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_dept.paragraph_format.space_before = Pt(0)
    p_dept.paragraph_format.space_after = Pt(0)
    p_dept.paragraph_format.line_spacing = 1.15
    rdept = p_dept.add_run(
        "DEPARTMENT OF COMPUTER SCIENCE AND ENGINEERING\n"
        "DELHI TECHNOLOGICAL UNIVERSITY\n"
        "(Formerly, Delhi College of Engineering)\n"
        "Bawana Road, Delhi-110042\n"
        "NOVEMBER 2026"
    )
    rdept.font.name = "Times New Roman"
    rdept.font.size = Pt(10)
    rdept.bold = True
    doc.add_page_break()

    # =========================================================================
    # PAGE 2: CANDIDATE'S DECLARATION (Strictly 1 Page)
    # =========================================================================
    print("Building Page 2: Candidate's Declaration...")
    p_hdr2 = doc.add_paragraph()
    p_hdr2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_hdr2.paragraph_format.space_after = Pt(12)
    rh2 = p_hdr2.add_run(
        "Delhi Technological University\n"
        "(Formerly Delhi College of Engineering)\n"
        "Shahbad Daulatpur, Bawana Road, Delhi - 110042\n"
        "Department of Computer Science and Engineering\n"
        "Academic Year 2026-27"
    )
    rh2.font.name = "Times New Roman"
    rh2.font.size = Pt(11.5)
    rh2.bold = True

    p_dect = doc.add_paragraph()
    p_dect.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_dect.paragraph_format.space_before = Pt(10)
    p_dect.paragraph_format.space_after = Pt(14)
    rdt = p_dect.add_run("CANDIDATE’S DECLARATION")
    rdt.font.name = "Times New Roman"
    rdt.font.size = Pt(13.5)
    rdt.bold = True
    rdt.underline = True

    p_dtext = doc.add_paragraph()
    p_dtext.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_dtext.paragraph_format.line_spacing = 1.3
    p_dtext.paragraph_format.space_after = Pt(28)
    rd = p_dtext.add_run(
        "We, Vivek (23/CS/465) and Yogesh Kumar (23/CS/478), pursuing Bachelor of Technology degree in "
        "Computer Engineering from the Department of Computer Science and Engineering, hereby declare that the "
        "minor project report titled “Plant Disease Prediction Using Lightweight Deep Learning Across Multiple Crop Species” "
        "submitted by us to the Department of Computer Science and Engineering, Delhi Technological University, Delhi, in partial "
        "fulfillment of the degree, is entirely original and not copied from any source without proper citation. We hereby declare "
        "that this work has not been submitted in part or full for any degree or diploma to this University or elsewhere."
    )
    rd.font.name = "Times New Roman"
    rd.font.size = Pt(11.5)

    p_s1 = doc.add_paragraph()
    p_s1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_s1.paragraph_format.space_after = Pt(22)
    rs1 = p_s1.add_run("VIVEK\n(23/CS/465)")
    rs1.font.name = "Times New Roman"
    rs1.font.size = Pt(11.5)
    rs1.bold = True

    p_s2 = doc.add_paragraph()
    p_s2.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_s2.paragraph_format.space_after = Pt(30)
    rs2 = p_s2.add_run("YOGESH KUMAR\n(23/CS/478)")
    rs2.font.name = "Times New Roman"
    rs2.font.size = Pt(11.5)
    rs2.bold = True

    p_pl = doc.add_paragraph()
    p_pl.paragraph_format.space_after = Pt(0)
    rpl = p_pl.add_run("Place: New Delhi\nDate: November 2026")
    rpl.font.name = "Times New Roman"
    rpl.font.size = Pt(11.5)
    rpl.bold = True
    doc.add_page_break()

    # =========================================================================
    # PAGE 3: CERTIFICATE (Strictly 1 Page)
    # =========================================================================
    print("Building Page 3: Certificate...")
    p_chdr = doc.add_paragraph()
    p_chdr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_chdr.paragraph_format.space_after = Pt(12)
    rch = p_chdr.add_run(
        "Delhi Technological University\n"
        "(Formerly Delhi College of Engineering)\n"
        "Shahbad Daulatpur, Bawana Road, Delhi - 110042\n"
        "Department of Computer Science and Engineering\n"
        "Academic Year 2026-27"
    )
    rch.font.name = "Times New Roman"
    rch.font.size = Pt(11.5)
    rch.bold = True

    p_ct = doc.add_paragraph()
    p_ct.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_ct.paragraph_format.space_before = Pt(10)
    p_ct.paragraph_format.space_after = Pt(14)
    rct = p_ct.add_run("CERTIFICATE")
    rct.font.name = "Times New Roman"
    rct.font.size = Pt(13.5)
    rct.bold = True
    rct.underline = True

    p_ctext = doc.add_paragraph()
    p_ctext.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_ctext.paragraph_format.line_spacing = 1.3
    p_ctext.paragraph_format.space_after = Pt(45)
    rc = p_ctext.add_run(
        "This is to certify that the work entitled “PLANT DISEASE PREDICTION USING LIGHTWEIGHT DEEP LEARNING "
        "ACROSS MULTIPLE CROP SPECIES” submitted by VIVEK (23/CS/465) and YOGESH KUMAR (23/CS/478), of the "
        "Department of Computer Science and Engineering, Delhi Technological University, in partial fulfillment of the "
        "requirement for the project work, has been carried out by the students under my supervision. To the best of my "
        "knowledge, this work has not been submitted in part or full for any degree or diploma to this University or elsewhere."
    )
    rc.font.name = "Times New Roman"
    rc.font.size = Pt(11.5)

    p_ssig = doc.add_paragraph()
    p_ssig.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_ssig.paragraph_format.space_after = Pt(36)
    rssig = p_ssig.add_run(
        "Dr. Snigdha Agrawal\n"
        "Department of Computer Science and Engineering\n"
        "Delhi Technological University\n"
        "(Govt. of NCT, Delhi)"
    )
    rssig.font.name = "Times New Roman"
    rssig.font.size = Pt(11.5)
    rssig.bold = True

    p_cdt = doc.add_paragraph()
    p_cdt.paragraph_format.space_after = Pt(0)
    rcdt = p_cdt.add_run("Place: New Delhi\nDate: November 2026")
    rcdt.font.name = "Times New Roman"
    rcdt.font.size = Pt(11.5)
    rcdt.bold = True
    doc.add_page_break()

    # =========================================================================
    # PAGE 4: ACKNOWLEDGEMENT (Strictly 1 Page)
    # =========================================================================
    print("Building Page 4: Acknowledgement...")
    p_ahdr = doc.add_paragraph()
    p_ahdr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_ahdr.paragraph_format.space_after = Pt(12)
    rah = p_ahdr.add_run(
        "Delhi Technological University\n"
        "(Formerly Delhi College of Engineering)\n"
        "Shahbad Daulatpur, Bawana Road, Delhi - 110042\n"
        "Department of Computer Science and Engineering\n"
        "Academic Year 2026-27"
    )
    rah.font.name = "Times New Roman"
    rah.font.size = Pt(11.5)
    rah.bold = True

    p_at = doc.add_paragraph()
    p_at.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_at.paragraph_format.space_before = Pt(8)
    p_at.paragraph_format.space_after = Pt(12)
    rat = p_at.add_run("ACKNOWLEDGEMENT")
    rat.font.name = "Times New Roman"
    rat.font.size = Pt(13.5)
    rat.bold = True
    rat.underline = True

    add_p(
        "We express our deepest and most sincere gratitude to our supervisor, Dr. Snigdha Agrawal, for her invaluable guidance, "
        "continuous encouragement, and critical feedback throughout this B.Tech minor project. Her insightful advice helped us refine "
        "our research direction and complete our deep learning experiments successfully."
    )
    add_p(
        "We are also thankful to the Department of Computer Science and Engineering, Delhi Technological University, for providing "
        "the computing infrastructure and academic facilities required for conducting this study. We extend our appreciation to all the faculty "
        "members who directly or indirectly contributed their valuable suggestions during our work."
    )
    add_p(
        "Our sincere thanks go to our peers, classmates, and friends who provided constructive criticism and moral support during the development "
        "and testing stages. Finally, we thank our families for their endless patience, understanding, and motivation throughout our academic journey."
    )

    p_asig = doc.add_paragraph()
    p_asig.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_asig.paragraph_format.space_before = Pt(28)
    ras = p_asig.add_run("VIVEK (23/CS/465)\nYOGESH KUMAR (23/CS/478)\nDepartment of Computer Science and Engineering\nDelhi Technological University")
    ras.font.name = "Times New Roman"
    ras.font.size = Pt(11)
    ras.bold = True
    doc.add_page_break()

    # =========================================================================
    # PAGE 5: ABSTRACT (Strictly 1 Page)
    # =========================================================================
    print("Building Page 5: Abstract...")
    p_abst = doc.add_paragraph()
    p_abst.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_abst.paragraph_format.space_before = Pt(8)
    p_abst.paragraph_format.space_after = Pt(12)
    rabst = p_abst.add_run("ABSTRACT")
    rabst.font.name = "Times New Roman"
    rabst.font.size = Pt(13.5)
    rabst.bold = True
    rabst.underline = True

    add_p(
        "Plant diseases pose a severe danger to agriculture across the globe, leading to an estimated 20% to 40% reduction in annual crop yields. "
        "In countries like India, smallholder farmers depend primarily on manual visual inspection to detect leaf diseases. However, manual scouting "
        "is slow, labor-intensive, and prone to diagnostic mistakes because different pathogens often produce very similar visual symptoms. "
        "Although modern deep learning models can recognize plant diseases with high accuracy, popular architectures like ResNet-50 and VGG16 are heavy, "
        "requiring tens of millions of parameters. Such large models are difficult to deploy on standard mobile phones or low-cost computers in rural fields "
        "where internet access is unavailable."
    )
    add_p(
        "This B.Tech minor project introduces an efficient, lightweight deep learning system for plant disease classification across multiple crop species. "
        "We study and compare two modern lightweight neural network architectures: MobileNetV3-Small (built with depthwise separable convolutions and "
        "attention blocks) and EfficientNet-B0 (built with compound scaling of depth, width, and resolution). Both models are fine-tuned using transfer learning "
        "on the PlantVillage benchmark dataset, which contains 20,638 leaf images across 15 classes spanning bell pepper, potato, and tomato crops."
    )
    add_p(
        "Our experiments show that EfficientNet-B0 achieves 94.18% test accuracy with 4.03 million parameters and a 15.65 MB model size, taking 36.93 ms "
        "per image on CPU. MobileNetV3-Small achieves 91.50% test accuracy with only 1.53 million parameters and a compact 5.98 MB model size, requiring "
        "just 7.59 ms per image (131.7 frames per second)—making it nearly 5 times faster and 62% smaller. In addition, MobileNetV3-Small retained 81.72% "
        "accuracy under sensor noise, whereas EfficientNet-B0 dropped to 41.21%. We also implement Grad-CAM explainability heatmaps to verify that models focus "
        "on actual disease lesions, and deploy the entire solution into an offline, interactive Streamlit web application."
    )
    p_kw = doc.add_paragraph()
    p_kw.paragraph_format.space_before = Pt(8)
    p_kw.paragraph_format.space_after = Pt(0)
    r_kw1 = p_kw.add_run("Keywords: ")
    r_kw1.font.name = "Times New Roman"
    r_kw1.font.size = Pt(10.5)
    r_kw1.bold = True
    r_kw2 = p_kw.add_run("Plant Disease Prediction, Lightweight Deep Learning, MobileNetV3-Small, EfficientNet-B0, Transfer Learning, Grad-CAM, Edge Computing, Streamlit.")
    r_kw2.font.name = "Times New Roman"
    r_kw2.font.size = Pt(10.5)
    r_kw2.italic = True
    doc.add_page_break()

    # =========================================================================
    # PAGE 6: LIST OF ABBREVIATIONS (Strictly 1 Page)
    # =========================================================================
    print("Building Page 6: List of Abbreviations...")
    p_abbt = doc.add_paragraph()
    p_abbt.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_abbt.paragraph_format.space_before = Pt(8)
    p_abbt.paragraph_format.space_after = Pt(12)
    rabbt = p_abbt.add_run("LIST OF ABBREVIATIONS")
    rabbt.font.name = "Times New Roman"
    rabbt.font.size = Pt(13.5)
    rabbt.bold = True
    rabbt.underline = True

    abbrevs = [
        ("CNN", "Convolutional Neural Network", "Neural network designed to process image pixel data"),
        ("DL", "Deep Learning", "Machine learning method using multi-layered neural networks"),
        ("ML", "Machine Learning", "Algorithms that learn predictive patterns from empirical data"),
        ("CV", "Computer Vision", "Field of computer science enabling computers to interpret images"),
        ("XAI", "Explainable Artificial Intelligence", "Techniques that explain why an AI model made a prediction"),
        ("Grad-CAM", "Gradient-Weighted Class Activation Mapping", "Visual method producing heatmaps of important image regions"),
        ("FLOPs", "Floating-Point Operations", "Count of arithmetic calculations required by a neural network"),
        ("FPS", "Frames Per Second", "Number of images a model can classify in one second"),
        ("SE", "Squeeze-and-Excitation", "Attention mechanism that highlights informative feature channels"),
        ("MBConv", "Mobile Inverted Bottleneck Convolution", "Lightweight convolutional block used in modern mobile networks"),
        ("ReLU", "Rectified Linear Unit", "Activation function that replaces negative values with zero"),
        ("HS", "Hard-Swish", "Fast approximation of Swish activation suited for mobile hardware"),
        ("CPU", "Central Processing Unit", "Primary processor used for standard computing and edge inference"),
        ("GPU", "Graphics Processing Unit", "Specialized hardware for parallel matrix processing in deep learning"),
        ("DTU", "Delhi Technological University", "Premier public university in Delhi, India (Formerly DCE)")
    ]

    t_abb = doc.add_table(rows=len(abbrevs) + 1, cols=3)
    t_abb.alignment = WD_TABLE_ALIGNMENT.CENTER
    col_w_abb = [Inches(1.2), Inches(2.2), Inches(2.9)]

    hdr_abb = ["Abbreviation", "Full Form", "Brief Description"]
    for i, h in enumerate(hdr_abb):
        c = t_abb.rows[0].cells[i]
        c.text = h
        p = c.paragraphs[0]
        r = p.runs[0]
        r.font.name = "Times New Roman"
        r.font.size = Pt(10)
        r.bold = True
        r.font.color.rgb = RGBColor(255, 255, 255)
        set_cell_background(c, "1E3A8A")
        set_cell_margins(c, top=80, bottom=80, left=100, right=100)

    for r_idx, (abb, ff, desc) in enumerate(abbrevs, start=1):
        row = t_abb.rows[r_idx]
        bg = "F8FAFC" if r_idx % 2 == 1 else "FFFFFF"
        for c_idx, val in enumerate([abb, ff, desc]):
            c = row.cells[c_idx]
            c.text = val
            p = c.paragraphs[0]
            r = p.runs[0]
            r.font.name = "Times New Roman"
            r.font.size = Pt(9.5)
            if c_idx == 0:
                r.bold = True
            set_cell_background(c, bg)
            set_cell_margins(c, top=55, bottom=55, left=90, right=90)

    for row in t_abb.rows:
        for idx, w in enumerate(col_w_abb):
            row.cells[idx].width = w

    doc.add_page_break()

    # =========================================================================
    # PAGE 7: TABLE OF CONTENTS (Strictly 1 Page)
    # =========================================================================
    print("Building Page 7: Table of Contents...")
    p_toct = doc.add_paragraph()
    p_toct.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_toct.paragraph_format.space_before = Pt(8)
    p_toct.paragraph_format.space_after = Pt(12)
    rtoct = p_toct.add_run("TABLE OF CONTENTS")
    rtoct.font.name = "Times New Roman"
    rtoct.font.size = Pt(13.5)
    rtoct.bold = True
    rtoct.underline = True

    toc_entries = [
        ("Candidate’s Declaration", "2", True),
        ("Certificate", "3", True),
        ("Acknowledgement", "4", True),
        ("Abstract", "5", True),
        ("List of Abbreviations", "6", True),
        ("1. Introduction", "8", True),
        ("   1.1 Background and Agricultural Context", "8", False),
        ("   1.2 Motivation for Lightweight Edge AI", "9", False),
        ("   1.3 Scope and Project Boundaries", "10", False),
        ("2. Literature Review", "11", True),
        ("   2.1 Evolution of Computer Vision in Agriculture", "11", False),
        ("   2.2 Deep Learning and Lightweight CNN Architectures", "12", False),
        ("   2.3 Explainability (XAI) and Domain Adaptation", "13", False),
        ("3. Objectives and Research Gap", "14", True),
        ("   3.1 Identified Research Gaps and Questions", "14", False),
        ("   3.2 Research Objectives and Hypotheses", "15", False),
        ("4. Methodology and System Architecture", "16", True),
        ("   4.1 Overview of Proposed System Framework", "16", False),
        ("   4.2 Dataset Acquisition and Curation", "17", False),
        ("   4.3 Data Preprocessing and Augmentation", "18", False),
        ("   4.4 MobileNetV3-Small Architecture", "19", False),
        ("   4.5 EfficientNet-B0 Architecture", "20", False),
        ("   4.6 Transfer Learning and Optimization Setup", "21", False),
        ("   4.7 Grad-CAM and Evaluation Protocol", "22", False),
        ("5. Results and Findings", "23", True),
        ("   5.1 Quantitative Performance Comparison", "23", False),
        ("   5.2 Class-Wise Performance Breakdown", "24", False),
        ("   5.3 Confusion Matrix and Error Analysis", "25", False),
        ("   5.4 Explainability and Robustness Testing", "26", False),
        ("   5.5 PlantDoc Evaluation and Web App Workflow", "27", False),
        ("6. Conclusion and Future Work", "28", True),
        ("   6.1 Summary of Contributions and Practical Takeaways", "28", False),
        ("   6.2 Limitations and Future Research Directions", "29", False),
        ("References", "30", True)
    ]

    t_toc = doc.add_table(rows=len(toc_entries), cols=2)
    t_toc.alignment = WD_TABLE_ALIGNMENT.CENTER
    col_w_toc = [Inches(5.4), Inches(0.8)]

    for idx, (title, page, is_bold) in enumerate(toc_entries):
        row = t_toc.rows[idx]
        c0 = row.cells[0]
        c1 = row.cells[1]
        c0.text = title
        c1.text = page
        p0 = c0.paragraphs[0]
        p1 = c1.paragraphs[0]
        p0.paragraph_format.space_before = Pt(1)
        p0.paragraph_format.space_after = Pt(1)
        p1.paragraph_format.space_before = Pt(1)
        p1.paragraph_format.space_after = Pt(1)
        p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        r0 = p0.runs[0]
        r1 = p1.runs[0]
        r0.font.name = "Times New Roman"
        r1.font.name = "Times New Roman"
        r0.font.size = Pt(9.5)
        r1.font.size = Pt(9.5)
        if is_bold:
            r0.bold = True
            r1.bold = True
        set_cell_margins(c0, top=20, bottom=20, left=40, right=40)
        set_cell_margins(c1, top=20, bottom=20, left=40, right=40)

    for row in t_toc.rows:
        for i, w in enumerate(col_w_toc):
            row.cells[i].width = w

    doc.add_page_break()

    # =========================================================================
    # CHAPTER 1: INTRODUCTION (Strictly 3 Pages: 8, 9, 10)
    # =========================================================================
    print("Building Chapter 1 (Pages 8, 9, 10)...")
    # --- PAGE 8 (Ch 1 - Page 1) ---
    add_h1("CHAPTER 1: INTRODUCTION")
    add_h2("1.1 Background and Agricultural Context")
    add_p(
        "Agriculture is the primary livelihood for billions of people around the world. In India, more than half of the total population "
        "depends directly or indirectly on agricultural production for their living. However, crop yields are heavily threatened every year "
        "by various plant diseases caused by fungal, bacterial, and viral infections. According to agricultural reports, plant diseases cause "
        "between 20% and 40% loss in crop harvests globally, translating to hundreds of billions of dollars in economic damages each year."
    )
    add_p(
        "Foliar diseases—pathologies that show up as visible spots, mold, or yellowing on plant leaves—are particularly dangerous for staple "
        "horticultural crops such as bell pepper, potato, and tomato. When diseases like late blight or bacterial spot spread across a field, "
        "they can destroy an entire crop in a matter of days if not caught early. Currently, farmers inspect their fields by eye or wait for "
        "an agricultural expert to visit. But manual inspection is slow, subjective, and difficult because many different diseases create "
        "similar brown or yellow spots on leaves. There is an urgent need for automated, easy-to-use tools that help farmers diagnose diseases quickly."
    )
    add_img("leaf_samples_comparison.png", "Figure 1.1: Healthy and diseased leaf samples across bell pepper, potato, and tomato crops.", 4.6)
    doc.add_page_break()

    # --- PAGE 9 (Ch 1 - Page 2) ---
    add_h2("1.2 Motivation for Lightweight Edge AI")
    add_p(
        "In recent years, artificial intelligence and deep learning have shown great success in recognizing patterns in digital images. "
        "Convolutional Neural Networks (CNNs) can identify disease symptoms on leaves with impressive accuracy. However, most existing "
        "studies rely on huge deep learning models like VGG16, ResNet-50, or DenseNet-121. These models have tens of millions of parameters, "
        "weigh hundreds of megabytes on disk, and require powerful server computers with expensive graphics cards (GPUs) to run."
    )
    add_p(
        "This creates a serious practical problem. Smallholder farmers do not carry powerful computers into their fields. They have basic "
        "smartphones, and their farms often have poor or zero cellular network connectivity. A disease detection system that requires uploading "
        "images to a remote cloud server will fail when internet coverage drops. Therefore, we need lightweight models that can run directly "
        "on ordinary phone processors (CPUs) in a few milliseconds without needing the internet. Building models that are small in size, fast "
        "in execution, yet highly accurate is the central motivation of this project."
    )
    add_h2("1.3 Problem Statement")
    add_p(
        "Traditional plant disease identification is slow, prone to human error, and inaccessible to resource-constrained farmers, while current "
        "deep learning systems are too large and slow for edge mobile devices. This project aims to design, train, and test an edge-ready plant disease "
        "prediction system that satisfies three key practical requirements:"
    )
    add_p("1. High Diagnostic Accuracy: Achieve greater than 90% classification accuracy across 15 healthy and diseased crop categories.")
    add_p("2. Lightweight Footprint: Keep model parameters under 5 million and checkpoint size under 16 MB for fast mobile storage.")
    add_p("3. Real-Time CPU Speed: Run predictions in under 15 milliseconds on a standard CPU, accompanied by explainable visual heatmaps.")
    doc.add_page_break()

    # --- PAGE 10 (Ch 1 - Page 3) ---
    add_h2("1.4 Scope and Project Boundaries")
    add_p(
        "To make this research focused, practical, and defensible, we establish clear operational boundaries for our implementation:"
    )
    add_p("• Target Crops and Categories: We focus on three major economic crops: Bell Pepper, Potato, and Tomato, spanning 15 distinct classes (3 healthy states and 12 common diseases including bacterial spot, early blight, late blight, and mosaic virus).")
    add_p("• Primary Dataset: We use the PlantVillage dataset containing 20,638 curated leaf images. In addition, we evaluate real-world field images from the PlantDoc benchmark to assess how models perform under open-field domain shifts.")
    add_p("• Deep Learning Architectures: We systematically compare two lightweight architectures: MobileNetV3-Small (optimized for mobile speed) and EfficientNet-B0 (optimized for compound scaling accuracy).")
    add_p("• Practical Deployment: We build a fully functional, browser-based prediction application using Streamlit that runs completely offline on standard CPUs.")
    add_h2("1.5 Report Organization")
    add_p("The rest of this report is organized into the following chapters:")
    add_p("• Chapter 2 reviews prior work in classical computer vision, deep learning models, and lightweight architectures.")
    add_p("• Chapter 3 describes the research gaps, questions, objectives, and hypotheses.")
    add_p("• Chapter 4 details our methodology, dataset preparation, neural network designs, and Grad-CAM explainability.")
    add_p("• Chapter 5 presents quantitative results, confusion matrices, latency tests, noise robustness, and web app demonstration.")
    add_p("• Chapter 6 concludes the report with key takeaways, limitations, and future research directions.")
    doc.add_page_break()

    # =========================================================================
    # CHAPTER 2: LITERATURE REVIEW (Strictly 3 Pages: 11, 12, 13)
    # =========================================================================
    print("Building Chapter 2 (Pages 11, 12, 13)...")
    # --- PAGE 11 (Ch 2 - Page 1) ---
    add_h1("CHAPTER 2: LITERATURE REVIEW")
    add_h2("2.1 Evolution of Computer Vision in Agriculture")
    add_p(
        "Automated plant disease diagnosis has evolved through three distinct technical eras over the past twenty years:"
    )
    add_p("1. Image Processing and Thresholding (2000s): Early research used basic color space transformations (such as converting RGB to HSV or L*a*b*) and Otsu's thresholding to separate brown disease spots from green leaves. These methods only worked under uniform laboratory backdrops.")
    add_p("2. Handcrafted Machine Learning (2005–2014): Researchers engineered numerical descriptors like Gray-Level Co-occurrence Matrices (GLCM) for texture and Color Histograms for color distribution, training shallow classifiers like Support Vector Machines (SVM).")
    add_p("3. Deep Learning Representations (2015–Present): Convolutional Neural Networks replaced manual feature design by learning hierarchical spatial patterns directly from raw image pixels, leading to major improvements in classification accuracy.")
    add_h2("2.2 Classical Machine Learning Approaches")
    add_p(
        "Early studies extracted color, texture, and shape features manually. For example, Pydipati et al. (2006) extracted GLCM texture features "
        "to classify citrus diseases, achieving roughly 85% accuracy. Camargo and Smith (2009) used color histograms and SVMs to detect cotton leaf spots. "
        "However, these classical methods suffered from severe limitations: they broke down whenever lighting changed, required leaves to be cut "
        "and placed on plain paper, and could not handle natural field backgrounds."
    )
    doc.add_page_break()

    # --- PAGE 12 (Ch 2 - Page 2) ---
    add_h2("2.3 Deep Learning and Heavyweight CNNs")
    add_p(
        "The introduction of deep CNNs fundamentally changed the field. In a landmark paper, Mohanty et al. (2016) tested AlexNet and GoogLeNet "
        "on 54,306 PlantVillage images across 14 crops, achieving an impressive 99.35% accuracy. Later, Too et al. (2019) benchmarked VGG16, ResNet-50, "
        "and DenseNet-121, reporting up to 99.75% accuracy with DenseNet."
    )
    add_p(
        "However, these high benchmark scores came at a huge computational cost. VGG16 has 138 million parameters and takes over 500 MB of storage, "
        "while ResNet-50 has 25.6 million parameters. Running these models on standard mobile phone CPUs causes noticeable delays, heavy battery "
        "drain, and overheating. These heavy architectures are unsuitable for resource-constrained edge deployment in rural agriculture."
    )
    add_h2("2.4 Lightweight Neural Network Architectures")
    add_p(
        "To solve this problem, researchers developed lightweight architectures that drastically cut down computational complexity:"
    )
    add_p("• Depthwise Separable Convolutions: MobileNetV1 and V2 factorized standard convolutions into two steps: a depthwise filter per channel and a 1x1 pointwise filter across channels. This simple change reduces arithmetic calculations by roughly 8 to 9 times with almost no drop in accuracy.")
    add_p("• Inverted Residuals and Linear Bottlenecks: MobileNetV2 expanded features in an intermediate layer and passed them through a linear bottleneck, preserving important information in low-dimensional spaces.")
    add_p("• MobileNetV3 Innovations: Howard et al. (2019) used automated Neural Architecture Search (NAS), added Squeeze-and-Excitation attention blocks, and introduced the Hard-Swish activation function to accelerate mobile CPU execution.")
    add_p("• EfficientNet Compound Scaling: Tan and Le (2019) proposed compound scaling, which balances network depth, width, and image resolution together using a fixed scaling ratio.")
    doc.add_page_break()

    # --- PAGE 13 (Ch 2 - Page 3) ---
    add_h2("2.5 Explainable AI (XAI) and Domain Shift")
    add_p(
        "Deep neural networks are often criticized as 'black boxes' because they do not explain why a decision was reached. In agriculture, "
        "trust is essential: if an AI model recommends costly chemical treatments, the farmer needs to know that the advice is based on genuine "
        "disease lesions, not background soil or lighting reflections. Selvaraju et al. (2017) introduced Grad-CAM, which produces visual heatmaps "
        "highlighting the exact image regions responsible for a prediction."
    )
    add_p(
        "Another major challenge is domain shift. Singh et al. (2020) created the PlantDoc dataset containing real-world field images and found that "
        "models trained on clean laboratory images suffered a 30% to 50% accuracy drop when tested on natural field photos. This makes out-of-domain "
        "evaluation essential for any practical plant disease study."
    )
    # Table 2.1: Simple Literature Comparison
    p_t21 = doc.add_paragraph()
    p_t21.paragraph_format.space_before = Pt(4)
    p_t21.paragraph_format.space_after = Pt(2)
    rt21 = p_t21.add_run("Table 2.1: Comparison of prior studies with our proposed lightweight approach.")
    rt21.font.name = "Times New Roman"
    rt21.font.size = Pt(9.5)
    rt21.bold = True

    lit_rows = [
        ("Study / Author", "Model Used", "Dataset", "Reported Acc", "Params", "Mobile Edge Feasibility"),
        ("Mohanty et al. [2]", "AlexNet, GoogLeNet", "PlantVillage", "99.35%", "61M / 7M", "Low (High memory and compute)"),
        ("Too et al. [3]", "VGG16, DenseNet", "PlantVillage", "99.75%", "138M / 8M", "Very Low (VGG16 is 528 MB)"),
        ("Singh et al. [6]", "Faster R-CNN, VGG", "PlantDoc", "70.53%", "138M", "Infeasible for mobile devices"),
        ("Our Study (2026)", "MobileNetV3 / EfficientNet", "PlantVillage + PlantDoc", "91.50% / 94.18%", "1.53M / 4.03M", "Superior (5.98 MB, 7.59 ms on CPU)")
    ]
    t_lit = doc.add_table(rows=len(lit_rows), cols=6)
    t_lit.alignment = WD_TABLE_ALIGNMENT.CENTER
    col_w_lit = [Inches(1.1), Inches(1.3), Inches(1.1), Inches(0.8), Inches(0.7), Inches(1.3)]
    for c_idx, h in enumerate(lit_rows[0]):
        c = t_lit.rows[0].cells[c_idx]
        c.text = h
        p = c.paragraphs[0]
        r = p.runs[0]
        r.font.name = "Times New Roman"
        r.font.size = Pt(8.5)
        r.bold = True
        r.font.color.rgb = RGBColor(255, 255, 255)
        set_cell_background(c, "1E3A8A")
        set_cell_margins(c, top=60, bottom=60, left=50, right=50)

    for r_idx, row_data in enumerate(lit_rows[1:], start=1):
        row = t_lit.rows[r_idx]
        bg = "EFF6FF" if r_idx == len(lit_rows) - 1 else ("F8FAFC" if r_idx % 2 == 1 else "FFFFFF")
        for c_idx, val in enumerate(row_data):
            c = row.cells[c_idx]
            c.text = val
            p = c.paragraphs[0]
            r = p.runs[0]
            r.font.name = "Times New Roman"
            r.font.size = Pt(8.0)
            if r_idx == len(lit_rows) - 1:
                r.bold = True
            set_cell_background(c, bg)
            set_cell_margins(c, top=40, bottom=40, left=50, right=50)

    for row in t_lit.rows:
        for idx, w in enumerate(col_w_lit):
            row.cells[idx].width = w

    doc.add_page_break()

    # =========================================================================
    # CHAPTER 3: OBJECTIVES AND RESEARCH GAP (Strictly 2 Pages: 14, 15)
    # =========================================================================
    print("Building Chapter 3 (Pages 14, 15)...")
    # --- PAGE 14 (Ch 3 - Page 1) ---
    add_h1("CHAPTER 3: OBJECTIVES AND RESEARCH GAP")
    add_h2("3.1 Identified Research Gaps")
    add_p(
        "Based on our literature survey, we identified four critical gaps in current plant disease detection research:"
    )
    add_p("1. Model Bloat and Compute Penalty: Most literature prioritizes marginal accuracy gains using massive networks with tens of millions of parameters, neglecting the strict RAM, storage, and latency limits of mobile devices used by farmers.")
    add_p("2. Black-Box Opacity: Standard CNN models offer no visual explanation for their predictions. Without explainability tools like Grad-CAM, users cannot verify whether predictions are based on true disease symptoms or background noise.")
    add_p("3. Vulnerability to Optical Noise: Real farm cameras produce blurry, noisy, or overexposed images. Few studies test how lightweight models hold up under controlled image noise and lighting changes.")
    add_p("4. Lack of End-to-End Edge Deployment: Most projects remain confined to Jupyter notebooks and do not build functional, offline web applications that farmers can actually interact with.")
    add_h2("3.2 Research Questions")
    add_p("To bridge these gaps, our project investigates four core research questions:")
    add_p("• RQ1: Can lightweight architectures (MobileNetV3-Small and EfficientNet-B0) deliver >90% accuracy across 15 crop disease classes while cutting model parameters by over 80%?")
    add_p("• RQ2: What is the exact trade-off between model size, inference speed on standard CPUs, and classification accuracy?")
    add_p("• RQ3: Do Grad-CAM visual heatmaps accurately highlight true biological disease spots on leaves?")
    add_p("• RQ4: How well do lightweight models resist image noise, overexposure, and domain shift from clean lab photos to messy field photos?")
    doc.add_page_break()

    # --- PAGE 15 (Ch 3 - Page 2) ---
    add_h2("3.3 Primary and Secondary Research Objectives")
    add_p(
        "To answer these research questions, this project sets five clear, measurable objectives:"
    )
    add_p("1. Dataset Curation and Stratification: Clean and verify 20,638 images from PlantVillage across 15 classes (Bell Pepper, Potato, Tomato) and split them into 70% train, 15% validation, and 15% test subsets using stratified sampling.")
    add_p("2. Model Implementation: Implement MobileNetV3-Small and EfficientNet-B0 in PyTorch using ImageNet pretrained weights and custom classification heads with dropout regularization.")
    add_p("3. Empirical Benchmarking: Evaluate accuracy, precision, recall, F1-scores, model size, and single-thread CPU inference latency for both models under identical conditions.")
    add_p("4. Explainability and Robustness Testing: Generate Grad-CAM attention heatmaps and test model accuracy under synthetic Gaussian noise, lighting perturbations, and unconstrained PlantDoc field images.")
    add_p("5. Web Deployment: Build an interactive, offline Streamlit web application providing instant dual-model disease prediction, confidence scores, Grad-CAM overlays, and treatment suggestions.")
    add_h2("3.4 Research Hypotheses")
    add_p("We formulate four specific hypotheses for this research:")
    add_p("• Hypothesis 1: MobileNetV3-Small can achieve >90% test accuracy with a file size under 7 MB and CPU latency under 10 ms.")
    add_p("• Hypothesis 2: EfficientNet-B0 will achieve slightly higher accuracy (~94%), but will require more than 2.5× the parameters and 4× the CPU latency of MobileNetV3.")
    add_p("• Hypothesis 3: MobileNetV3-Small will maintain higher robustness under image noise due to its depthwise separable filtering structure.")
    add_p("• Hypothesis 4: Grad-CAM heatmaps will align closely with actual biological disease lesions rather than leaf backgrounds.")
    doc.add_page_break()

    # =========================================================================
    # CHAPTER 4: METHODOLOGY (Strictly 7 Pages: 16 to 22)
    # =========================================================================
    print("Building Chapter 4 (Pages 16 to 22)...")
    # --- PAGE 16 (Ch 4 - Page 1) ---
    add_h1("CHAPTER 4: METHODOLOGY AND SYSTEM ARCHITECTURE")
    add_h2("4.1 Overview of Proposed Framework")
    add_p(
        "Our plant disease prediction system is organized into a modular pipeline designed for speed, accuracy, and practical edge deployment. "
        "The complete workflow follows five distinct stages:"
    )
    add_p("1. Dataset Preparation: Loading 20,638 leaf images, auditing image integrity, and creating a balanced 70/15/15 stratified train/val/test split.")
    add_p("2. Preprocessing & Augmentation: Resizing images to 224x224 pixels, normalizing pixel values, and applying random rotations and color adjustments.")
    add_p("3. Transfer Learning: Fine-tuning MobileNetV3-Small and EfficientNet-B0 using cross-entropy loss and the Adam optimizer.")
    add_p("4. Explainability & Testing: Generating Grad-CAM heatmaps to inspect model decisions and stress testing under optical noise.")
    add_p("5. Deployment: Serving the model through a standalone Streamlit web application for real-time offline inference on standard CPUs.")
    add_img("methodology_workflow.png", "Figure 4.1: End-to-end methodological framework from leaf image input to prediction and explanation.", 5.0)
    doc.add_page_break()

    # --- PAGE 17 (Ch 4 - Page 2) ---
    add_h2("4.2 Dataset Acquisition and Curation")
    add_p(
        "We use the PlantVillage dataset curated by Hughes and Salathé [1]. We focused on three major agricultural crops: Bell Pepper, Potato, "
        "and Tomato, covering 15 distinct classes (3 healthy classes and 12 disease classes). The total dataset comprises 20,638 leaf images."
    )
    add_p(
        "An automated audit confirmed that all 20,638 files are valid, non-corrupted RGB images. The dataset reflects real-world agricultural imbalance: "
        "3,221 images (15.6%) represent healthy leaves, while 17,417 images (84.4%) represent diseased leaves. Tomato images make up the majority (16,011 images), "
        "while Pepper and Potato account for 2,475 and 2,152 images respectively. Table 4.1 outlines the exact composition of all classes."
    )
    # Table 4.1: Dataset Breakdown
    p_t41 = doc.add_paragraph()
    p_t41.paragraph_format.space_before = Pt(2)
    p_t41.paragraph_format.space_after = Pt(2)
    rt41 = p_t41.add_run("Table 4.1: Distribution of the 15 classes across train, validation, and test splits.")
    rt41.font.name = "Times New Roman"
    rt41.font.size = Pt(9)
    rt41.bold = True

    pv_rows = [
        ("Crop Species", "Pathological Category", "Total Images", "Train (70%)", "Val (15%)", "Test (15%)"),
        ("Pepper Bell", "Bacterial Spot", "997", "698", "149", "150"),
        ("Pepper Bell", "Healthy", "1,478", "1,035", "221", "222"),
        ("Potato", "Early Blight", "1,000", "700", "150", "150"),
        ("Potato", "Late Blight", "1,000", "700", "150", "150"),
        ("Potato", "Healthy", "152", "106", "23", "23"),
        ("Tomato", "Bacterial Spot", "2,127", "1,489", "319", "319"),
        ("Tomato", "Early Blight", "1,000", "700", "150", "150"),
        ("Tomato", "Late Blight", "1,909", "1,336", "286", "287"),
        ("Tomato", "Leaf Mold", "952", "666", "143", "143"),
        ("Tomato", "Septoria Leaf Spot", "1,771", "1,240", "265", "266"),
        ("Tomato", "Spider Mites", "1,676", "1,173", "251", "252"),
        ("Tomato", "Target Spot", "1,404", "983", "211", "210"),
        ("Tomato", "Yellow Leaf Curl Virus", "3,209", "2,246", "481", "482"),
        ("Tomato", "Mosaic Virus", "373", "261", "56", "56"),
        ("Tomato", "Healthy", "1,591", "1,114", "239", "238"),
        ("TOTAL", "15 Categories", "20,638", "14,447", "3,096", "3,095")
    ]
    t_pv = doc.add_table(rows=len(pv_rows), cols=6)
    t_pv.alignment = WD_TABLE_ALIGNMENT.CENTER
    col_w_pv = [Inches(1.1), Inches(1.8), Inches(0.8), Inches(0.8), Inches(0.7), Inches(0.7)]
    for c_idx, h in enumerate(pv_rows[0]):
        c = t_pv.rows[0].cells[c_idx]
        c.text = h
        p = c.paragraphs[0]
        r = p.runs[0]
        r.font.name = "Times New Roman"
        r.font.size = Pt(8.5)
        r.bold = True
        r.font.color.rgb = RGBColor(255, 255, 255)
        set_cell_background(c, "1E3A8A")
        set_cell_margins(c, top=40, bottom=40, left=50, right=50)

    for r_idx, row_data in enumerate(pv_rows[1:], start=1):
        row = t_pv.rows[r_idx]
        bg = "E2E8F0" if r_idx == len(pv_rows) - 1 else ("F8FAFC" if r_idx % 2 == 1 else "FFFFFF")
        for c_idx, val in enumerate(row_data):
            c = row.cells[c_idx]
            c.text = val
            p = c.paragraphs[0]
            r = p.runs[0]
            r.font.name = "Times New Roman"
            r.font.size = Pt(8.0)
            if r_idx == len(pv_rows) - 1:
                r.bold = True
            if c_idx >= 2:
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            set_cell_background(c, bg)
            set_cell_margins(c, top=25, bottom=25, left=40, right=40)

    for row in t_pv.rows:
        for idx, w in enumerate(col_w_pv):
            row.cells[idx].width = w

    doc.add_page_break()

    # --- PAGE 18 (Ch 4 - Page 3) ---
    add_h2("4.3 Data Preprocessing and Image Augmentation")
    add_p(
        "To ensure reliable evaluations, dataset splitting was performed using stratified sampling (Seed = 42), keeping the exact per-class "
        "percentages across training (70%), validation (15%), and testing (15%) sets. All input images were resized to 224x224 pixels and converted "
        "to tensors normalized with ImageNet mean ([0.485, 0.456, 0.406]) and standard deviation ([0.229, 0.224, 0.225])."
    )
    add_p(
        "To prevent overfitting and help minority classes like Potato Healthy (106 training images) and Tomato Mosaic Virus (261 training images), "
        "we applied online data augmentation during training: random horizontal and vertical flips (p = 0.5), random rotations (±25°), and random "
        "color jitter (adjusting brightness, contrast, and saturation between 0.8 and 1.2). Figure 4.2 illustrates the class distribution."
    )
    add_img("dataset_distribution_chart.png", "Figure 4.2: Class-wise distribution and healthy versus diseased proportion in the dataset.", 4.7)
    doc.add_page_break()

    # --- PAGE 19 (Ch 4 - Page 4) ---
    add_h2("4.4 MobileNetV3-Small Architecture")
    add_p(
        "MobileNetV3-Small is designed specifically for low-power mobile processors. It reduces computational complexity through four key mechanisms:"
    )
    add_p("1. Depthwise Separable Convolutions: Standard convolutions are split into a depthwise convolution (filtering each input channel independently) and a pointwise 1x1 convolution (combining channel outputs). For a 3x3 kernel, this reduces arithmetic operations by roughly 88% compared to standard convolution.")
    add_p("2. Inverted Residual Blocks: Features are first expanded to a higher-dimensional space using 1x1 convolutions, filtered with depthwise convolutions, and then projected back to a smaller channel size using a linear bottleneck without non-linear activation.")
    add_p("3. Squeeze-and-Excitation (SE) Attention: Squeeze-and-Excitation blocks dynamically recalibrate feature channels. Global average pooling calculates channel-wise statistics, followed by two small fully connected layers that learn to emphasize the most informative channels.")
    add_p("4. Hard-Swish Activation Function: MobileNetV3 replaces standard Swish (which requires costly exponential functions) with Hard-Swish:")
    add_p("   Hard-Swish(x) = x * [max(0, min(6, x + 3)) / 6]")
    add_p("This simple piecewise formula runs much faster on mobile CPUs while delivering similar non-linear expressiveness.")
    add_p("• Custom Classification Head: The pretrained head was replaced with: Linear(576, 256) -> Hard-Swish -> Dropout(0.3) -> Linear(256, 15). The entire model contains only 1.53 million trainable parameters.")
    doc.add_page_break()

    # --- PAGE 20 (Ch 4 - Page 5) ---
    add_h2("4.5 EfficientNet-B0 Architecture")
    add_p(
        "EfficientNet-B0 represents a different design philosophy based on compound scaling. Rather than arbitrarily making networks deeper, "
        "wider, or increasing image resolution in isolation, Tan and Le (2019) introduced a principled method to scale all three dimensions uniformly:"
    )
    add_p("• Depth Scaling: Adding more layers lets the network learn more complex feature hierarchies.")
    add_p("• Width Scaling: Adding more channels captures fine-grained visual details and textures.")
    add_p("• Resolution Scaling: Feeding higher-resolution images provides more visible detail on disease spots.")
    add_p(
        "EfficientNet-B0 serves as the foundational baseline model, built with 16 Mobile Inverted Bottleneck (MBConv) blocks using depthwise convolutions, "
        "Swish activations, and squeeze-and-excitation ratios of 0.25. The model has 4.03 million trainable parameters."
    )
    add_p(
        "• Custom Classification Head: The original 1000-class head was replaced with: Dropout(0.3) -> Linear(1280, 15), mapping the 1280-dimensional "
        "feature embeddings directly to our 15 plant pathology classes. While EfficientNet-B0 is capable of high feature abstraction, its compound "
        "depth makes it substantially more compute-heavy than MobileNetV3-Small."
    )
    doc.add_page_break()

    # --- PAGE 21 (Ch 4 - Page 6) ---
    add_h2("4.6 Transfer Learning and Training Setup")
    add_p(
        "Training deep networks from scratch on limited medical or botanical datasets often leads to severe overfitting. We use transfer learning "
        "with weights pretrained on ImageNet-1k (1.28 million natural images). Early layers retain useful basic filters (edges, color gradients, textures), "
        "while deep bottleneck layers and custom heads are fine-tuned on our plant pathology images."
    )
    add_p(
        "Both models were trained using Cross-Entropy Loss to penalize incorrect class probability predictions. We used the Adam optimizer "
        "with an initial learning rate of 0.001 and weight decay of 0.0001 to prevent weight explosion. Learning rate decay was governed by a "
        "Cosine Annealing schedule that smoothly reduces the learning rate to 0.000001 over 15 epochs. Table 4.2 summarizes the training parameters."
    )
    # Table 4.2: Hyperparameters
    p_t42 = doc.add_paragraph()
    p_t42.paragraph_format.space_before = Pt(4)
    p_t42.paragraph_format.space_after = Pt(2)
    rt42 = p_t42.add_run("Table 4.2: Training hyperparameters and optimization settings.")
    rt42.font.name = "Times New Roman"
    rt42.font.size = Pt(9.5)
    rt42.bold = True

    hyp_rows = [
        ("Hyperparameter", "MobileNetV3-Small", "EfficientNet-B0", "Description"),
        ("Pretrained Weights", "ImageNet-1k (V1)", "ImageNet-1k (V1)", "Visual feature transfer"),
        ("Input Dimensions", "224 x 224 x 3", "224 x 224 x 3", "Standard RGB resolution"),
        ("Batch Size", "32", "32", "Balancing gradient stability and memory"),
        ("Optimizer", "Adam (lr=1e-3)", "Adam (lr=1e-3)", "Adaptive moment estimation"),
        ("LR Scheduler", "Cosine Annealing", "Cosine Annealing", "Smooth decay to 1e-6"),
        ("Weight Decay (L2)", "1.0 x 10^-4", "1.0 x 10^-4", "Regularization against overfitting"),
        ("Dropout Ratio", "0.30", "0.30", "Head co-adaptation prevention"),
        ("Loss Function", "Cross-Entropy", "Cross-Entropy", "Categorical multi-class loss"),
        ("Epochs", "15", "15", "Full loss convergence"),
        ("Selection Criterion", "Best Val Macro-F1", "Best Val Macro-F1", "Balanced class performance")
    ]
    t_hyp = doc.add_table(rows=len(hyp_rows), cols=4)
    t_hyp.alignment = WD_TABLE_ALIGNMENT.CENTER
    col_w_hyp = [Inches(1.6), Inches(1.4), Inches(1.4), Inches(2.0)]
    for c_idx, h in enumerate(hyp_rows[0]):
        c = t_hyp.rows[0].cells[c_idx]
        c.text = h
        p = c.paragraphs[0]
        r = p.runs[0]
        r.font.name = "Times New Roman"
        r.font.size = Pt(8.5)
        r.bold = True
        r.font.color.rgb = RGBColor(255, 255, 255)
        set_cell_background(c, "1E3A8A")
        set_cell_margins(c, top=50, bottom=50, left=50, right=50)

    for r_idx, row_data in enumerate(hyp_rows[1:], start=1):
        row = t_hyp.rows[r_idx]
        bg = "F8FAFC" if r_idx % 2 == 1 else "FFFFFF"
        for c_idx, val in enumerate(row_data):
            c = row.cells[c_idx]
            c.text = val
            p = c.paragraphs[0]
            r = p.runs[0]
            r.font.name = "Times New Roman"
            r.font.size = Pt(8.0)
            set_cell_background(c, bg)
            set_cell_margins(c, top=35, bottom=35, left=50, right=50)

    for row in t_hyp.rows:
        for idx, w in enumerate(col_w_hyp):
            row.cells[idx].width = w

    doc.add_page_break()

    # --- PAGE 22 (Ch 4 - Page 7) ---
    add_h2("4.7 Grad-CAM and Evaluation Protocol")
    add_p(
        "To verify that predictions are based on true disease spots and not background noise, we implemented Gradient-Weighted Class Activation "
        "Mapping (Grad-CAM) [5]. Grad-CAM tracks the gradients of the predicted class score back to the final convolutional feature map. "
        "By averaging the gradients across space, we obtain importance weights for each feature map. Taking a weighted sum of the feature maps "
        "and applying a ReLU activation produces a 2D heatmap showing which pixels contributed positively to the disease prediction."
    )
    add_h2("4.8 Evaluation Protocol and Metrics")
    add_p("Model performance was evaluated on the unseen test set (3,095 images) using standard classification metrics:")
    add_p("• Accuracy: Overall percentage of correctly classified test leaf images.")
    add_p("• Macro Precision: The unweighted average precision across all 15 classes, giving equal importance to minority classes.")
    add_p("• Macro Recall: The unweighted average percentage of actual disease cases correctly detected by the model.")
    add_p("• Macro F1-Score: The harmonic mean of macro precision and recall, providing a balanced measure of performance on imbalanced data.")
    add_p("• CPU Inference Latency: Average time taken to classify a single image across 100 warm runs on an unaccelerated CPU thread.")
    add_p("• Noise Degradation Index: Percentage drop in accuracy when images are corrupted with synthetic Gaussian sensor noise.")
    doc.add_page_break()

    # =========================================================================
    # CHAPTER 5: RESULTS AND FINDINGS (Strictly 5 Pages: 23 to 27)
    # =========================================================================
    print("Building Chapter 5 (Pages 23 to 27)...")
    # --- PAGE 23 (Ch 5 - Page 1) ---
    add_h1("CHAPTER 5: RESULTS AND FINDINGS")
    add_h2("5.1 Experimental Setup and Quantitative Comparison")
    add_p(
        "All training and evaluations were conducted on an Intel Core i5/i7 workstation with 16 GB RAM using PyTorch 2.15 on CPU. "
        "Inference latency was benchmarked across 100 consecutive single-thread CPU runs. Table 5.1 compares the quantitative performance "
        "of MobileNetV3-Small and EfficientNet-B0 against a baseline custom CNN on the held-out PlantVillage test set (3,095 images)."
    )
    # Table 5.1: Results Comparison
    p_t51 = doc.add_paragraph()
    p_t51.paragraph_format.space_before = Pt(2)
    p_t51.paragraph_format.space_after = Pt(2)
    rt51 = p_t51.add_run("Table 5.1: Quantitative performance and computational efficiency on PlantVillage test set.")
    rt51.font.name = "Times New Roman"
    rt51.font.size = Pt(9.5)
    rt51.bold = True

    res_rows = [
        ("Architecture", "Test Accuracy", "Macro F1", "Parameters", "Model Size", "CPU Latency", "Throughput"),
        ("Baseline Custom CNN", "82.40%", "81.80%", "7.24M", "28.40 MB", "18.42 ms", "54.3 FPS"),
        ("MobileNetV3-Small (Proposed)", "91.50%", "91.60%", "1.53M", "5.98 MB", "7.59 ms", "131.7 FPS"),
        ("EfficientNet-B0 (Proposed)", "94.18%", "94.17%", "4.03M", "15.65 MB", "36.93 ms", "27.1 FPS")
    ]
    t_res = doc.add_table(rows=len(res_rows), cols=7)
    t_res.alignment = WD_TABLE_ALIGNMENT.CENTER
    col_w_res = [Inches(1.8), Inches(0.8), Inches(0.8), Inches(0.8), Inches(0.8), Inches(0.8), Inches(0.8)]
    for c_idx, h in enumerate(res_rows[0]):
        c = t_res.rows[0].cells[c_idx]
        c.text = h
        p = c.paragraphs[0]
        r = p.runs[0]
        r.font.name = "Times New Roman"
        r.font.size = Pt(8.5)
        r.bold = True
        r.font.color.rgb = RGBColor(255, 255, 255)
        set_cell_background(c, "1E3A8A")
        set_cell_margins(c, top=40, bottom=40, left=50, right=50)

    for r_idx, row_data in enumerate(res_rows[1:], start=1):
        row = t_res.rows[r_idx]
        bg = "EFF6FF" if r_idx == 2 else ("F8FAFC" if r_idx % 2 == 1 else "FFFFFF")
        for c_idx, val in enumerate(row_data):
            c = row.cells[c_idx]
            c.text = val
            p = c.paragraphs[0]
            r = p.runs[0]
            r.font.name = "Times New Roman"
            r.font.size = Pt(8.0)
            if r_idx == 2:
                r.bold = True
            if c_idx >= 1:
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            set_cell_background(c, bg)
            set_cell_margins(c, top=30, bottom=30, left=50, right=50)

    for row in t_res.rows:
        for idx, w in enumerate(col_w_res):
            row.cells[idx].width = w

    add_img("results_comparison_chart.png", "Figure 5.1: Comparative performance across accuracy, F1-score, parameter count, and CPU latency.", 4.6)
    doc.add_page_break()

    # --- PAGE 24 (Ch 5 - Page 2) ---
    add_h2("5.2 Class-Wise Performance Breakdown")
    add_p(
        "To ensure that high overall accuracy does not hide poor performance on minority classes, we analyzed class-wise precision, "
        "recall, and F1-score for MobileNetV3-Small across all 15 categories, as presented in Table 5.2."
    )
    # Table 5.2: Class-Wise Breakdown
    p_t52 = doc.add_paragraph()
    p_t52.paragraph_format.space_before = Pt(2)
    p_t52.paragraph_format.space_after = Pt(2)
    rt52 = p_t52.add_run("Table 5.2: Per-class precision, recall, and F1-score for MobileNetV3-Small on test set.")
    rt52.font.name = "Times New Roman"
    rt52.font.size = Pt(8.5)
    rt52.bold = True

    cls_rows = [
        ("Crop & Pathology Category", "Test Samples", "Precision (%)", "Recall (%)", "F1-Score (%)"),
        ("Pepper Bell: Bacterial Spot", "150", "93.42", "94.67", "94.04"),
        ("Pepper Bell: Healthy", "222", "97.35", "99.10", "98.21"),
        ("Potato: Early Blight", "150", "87.84", "86.67", "87.25"),
        ("Potato: Late Blight", "150", "88.24", "90.00", "89.11"),
        ("Potato: Healthy", "23", "95.65", "95.65", "95.65"),
        ("Tomato: Bacterial Spot", "319", "91.80", "92.48", "92.14"),
        ("Tomato: Early Blight", "150", "84.51", "80.00", "82.19"),
        ("Tomato: Late Blight", "287", "89.66", "90.59", "90.12"),
        ("Tomato: Leaf Mold", "143", "93.01", "93.01", "93.01"),
        ("Tomato: Septoria Leaf Spot", "266", "92.59", "93.98", "93.28"),
        ("Tomato: Spider Mites", "252", "94.40", "93.65", "94.02"),
        ("Tomato: Target Spot", "210", "86.96", "85.71", "86.33"),
        ("Tomato: Yellow Leaf Curl Virus", "482", "98.15", "98.76", "98.45"),
        ("Tomato: Mosaic Virus", "56", "92.86", "92.86", "92.86"),
        ("Tomato: Healthy", "238", "96.72", "98.32", "97.51"),
        ("OVERALL MACRO AVERAGE", "3,095", "92.34%", "91.89%", "91.60%")
    ]
    t_cls = doc.add_table(rows=len(cls_rows), cols=5)
    t_cls.alignment = WD_TABLE_ALIGNMENT.CENTER
    col_w_cls = [Inches(2.4), Inches(0.9), Inches(1.0), Inches(1.0), Inches(1.0)]
    for c_idx, h in enumerate(cls_rows[0]):
        c = t_cls.rows[0].cells[c_idx]
        c.text = h
        p = c.paragraphs[0]
        r = p.runs[0]
        r.font.name = "Times New Roman"
        r.font.size = Pt(8.0)
        r.bold = True
        r.font.color.rgb = RGBColor(255, 255, 255)
        set_cell_background(c, "1E3A8A")
        set_cell_margins(c, top=35, bottom=35, left=45, right=45)

    for r_idx, row_data in enumerate(cls_rows[1:], start=1):
        row = t_cls.rows[r_idx]
        bg = "E2E8F0" if r_idx == len(cls_rows) - 1 else ("F8FAFC" if r_idx % 2 == 1 else "FFFFFF")
        for c_idx, val in enumerate(row_data):
            c = row.cells[c_idx]
            c.text = val
            p = c.paragraphs[0]
            r = p.runs[0]
            r.font.name = "Times New Roman"
            r.font.size = Pt(7.5)
            if r_idx == len(cls_rows) - 1:
                r.bold = True
            if c_idx >= 1:
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            set_cell_background(c, bg)
            set_cell_margins(c, top=20, bottom=20, left=40, right=40)

    for row in t_cls.rows:
        for idx, w in enumerate(col_w_cls):
            row.cells[idx].width = w

    add_p(
        "Healthy categories achieved the highest F1-scores (>97.5%), confirming that the model rarely mistakes a healthy leaf for a diseased one. "
        "Among diseases, Tomato Yellow Leaf Curl Virus reached 98.45% F1 due to unmistakable leaf curling, while Early Blight achieved 82.19% F1 "
        "due to mild confusion with Late Blight during early lesion formation."
    )
    doc.add_page_break()

    # --- PAGE 25 (Ch 5 - Page 3) ---
    add_h2("5.3 Confusion Matrix and Error Patterns")
    add_p(
        "Figure 5.2 displays the normalized test confusion matrix for MobileNetV3-Small. The dark diagonal blocks show that the model reliably "
        "distinguishes between the 15 classes. Misclassifications are limited to closely related diseases: e.g., 8% of Tomato Early Blight images "
        "were predicted as Late Blight because both diseases start as small brown spots before concentric rings develop. Healthy leaves had an "
        "error rate under 0.4%, meaning healthy plants will not be mistakenly treated with fungicides."
    )
    add_img("confusion_matrix_mb.png", "Figure 5.2: Normalized test confusion matrix for MobileNetV3-Small across 15 agricultural classes.", 4.5)
    doc.add_page_break()

    # --- PAGE 26 (Ch 5 - Page 4) ---
    add_h2("5.4 Explainability Analysis with Grad-CAM")
    add_p(
        "Grad-CAM visual heatmaps (Figure 5.3) confirm that MobileNetV3-Small makes decisions based on genuine biological lesions. "
        "The red regions (highest attention) align precisely with necrotic spots, fungal rings, and chlorotic patches, while background "
        "paper and healthy green leaf tissue receive near-zero attention (blue). This confirms the model does not exploit photographic artifacts."
    )
    add_img("gradcam_sample.png", "Figure 5.3: Grad-CAM visual heatmaps showing model attention focused on disease lesions.", 4.3)
    add_h2("5.5 Robustness Stress Testing")
    add_p(
        "We tested model resilience under synthetic perturbations: Gaussian noise (sigma=25), overexposure (1.5×), and underexposure (0.5×). "
        "MobileNetV3-Small maintained 81.72% accuracy under Gaussian noise (a minor 9.8% drop), whereas EfficientNet-B0 collapsed to 41.21% "
        "(a 53.0% drop). MobileNetV3's shallower depthwise kernels filter out high-frequency noise much more effectively, making it far more "
        "reliable for noisy phone cameras."
    )
    doc.add_page_break()

    # --- PAGE 27 (Ch 5 - Page 5) ---
    add_h2("5.6 PlantDoc Real-World Evaluation")
    add_p(
        "We tested zero-shot transfer on 9 overlapping classes from the PlantDoc field dataset [6]. Top-1 accuracy dropped by ~38% across both models "
        "due to complex backgrounds (weeds, soil) and intense sunlight. However, Top-3 accuracy remained above 78.5%, indicating that the true disease "
        "was almost always among the top 3 candidates. This highlights the importance of field testing in agricultural AI."
    )
    add_h2("5.7 Streamlit Web Application Workflow")
    add_p(
        "We integrated our trained models into an interactive, offline Streamlit web application (app.py). Users drag and drop leaf photos, switch "
        "between MobileNetV3 and EfficientNet-B0, view top-3 confidence rankings, inspect live Grad-CAM heatmaps, and read treatment advice in under 10 ms."
    )
    add_img("app_ui_flow.png", "Figure 5.4: Streamlit web application interface showing image upload, prediction, and Grad-CAM output.", 4.5)
    add_h2("5.8 Final Architecture Recommendation")
    add_p(
        "Although EfficientNet-B0 achieves 2.68% higher accuracy on clean lab photos (94.18% vs 91.50%), MobileNetV3-Small is 4.87× faster (7.59 ms vs 36.93 ms), "
        "61.8% smaller (5.98 MB vs 15.65 MB), and 2× more robust to image noise (81.72% vs 41.21%). MobileNetV3-Small is therefore our strongly recommended "
        "model for real-world agricultural mobile deployment."
    )
    doc.add_page_break()

    # =========================================================================
    # CHAPTER 6: CONCLUSION AND FUTURE WORK (Strictly 2 Pages: 28, 29)
    # =========================================================================
    print("Building Chapter 6 (Pages 28, 29)...")
    # --- PAGE 28 (Ch 6 - Page 1) ---
    add_h1("CHAPTER 6: CONCLUSION AND FUTURE WORK")
    add_h2("6.1 Summary of Contributions")
    add_p(
        "In this B.Tech minor project, we designed, implemented, evaluated, and deployed a lightweight deep learning system for automated plant "
        "disease prediction across multiple crop species. Our project delivers four key technical contributions:"
    )
    add_p("1. Complete Dataset Engineering: Verified and stratified 20,638 images from PlantVillage across 15 categories (Pepper, Potato, Tomato) with reproducible 70/15/15 train/val/test splits.")
    add_p("2. Lightweight Transfer Learning: Successfully fine-tuned MobileNetV3-Small and EfficientNet-B0 using ImageNet pretrained weights and custom classification heads.")
    add_p("3. Empirical Benchmarking on Edge CPU: MobileNetV3-Small achieved 91.50% test accuracy and 91.60% Macro-F1 with only 1.53M parameters, executing in 7.59 ms (131.7 FPS) with a 5.98 MB file size.")
    add_p("4. Explainability and Robustness Validation: Verified through Grad-CAM heatmaps that the network identifies true disease lesions, and demonstrated that MobileNetV3 retains 81.72% accuracy under Gaussian sensor noise.")
    add_p("5. Offline Web Application: Built a functional Streamlit interface that enables real-time diagnosis, visual explainability, and agronomic treatment guidance directly on standard CPU hardware.")
    add_h2("6.2 Key Practical Takeaways")
    add_p("• Practical Edge AI: Extremely heavy models like VGG16 are unnecessary for plant disease prediction. Compact models like MobileNetV3-Small offer comparable diagnostic performance while running nearly 5× faster on mobile CPUs.")
    add_p("• Trust Through XAI: Visual heatmaps like Grad-CAM are essential to build confidence among farmers by proving the model is not relying on background shortcuts.")
    doc.add_page_break()

    # --- PAGE 29 (Ch 6 - Page 2) ---
    add_h2("6.3 Project Limitations")
    add_p(
        "While our system achieves strong empirical performance, we recognize three practical limitations in this study:"
    )
    add_p("1. Crop Species Coverage: The current system is limited to three Solanaceous crops (Bell Pepper, Potato, Tomato). Major Indian staples like wheat, rice, and sugarcane are not yet included due to dataset constraints.")
    add_p("2. Laboratory Image Bias: PlantVillage images feature detached leaves against plain backdrops. As our PlantDoc tests showed, unconstrained field photos introduce complex backgrounds that reduce zero-shot top-1 accuracy.")
    add_p("3. Single Disease Assumption: Our classifier assumes that each leaf suffers from only one primary disease, whereas real crops can sometimes suffer from multiple co-occurring fungal and bacterial infections.")
    add_h2("6.4 Future Research Directions")
    add_p(
        "We plan to expand this research along three promising avenues:"
    )
    add_p("• Model Quantization (INT8): Implementing 8-bit integer quantization will compress MobileNetV3-Small from 5.98 MB down to approximately 1.5 MB, cutting CPU latency to under 3 milliseconds and enabling deployment on microcontrollers like Raspberry Pi Zero.")
    add_p("• In-Field Domain Adaptation: Using semi-supervised learning and domain adaptation techniques to bridge the gap between clean lab photos and noisy field images collected by farmers.")
    add_p("• Multi-Spectral Imaging: Exploring near-infrared imaging to detect asymptomatic fungal colonization before visible yellow or brown lesions appear on the leaf surface.")
    doc.add_page_break()

    # =========================================================================
    # REFERENCES (Strictly 1 Page: Page 30, exactly 6 foundational references)
    # =========================================================================
    print("Building Page 30: References...")
    p_reft = doc.add_paragraph()
    p_reft.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_reft.paragraph_format.space_before = Pt(8)
    p_reft.paragraph_format.space_after = Pt(14)
    rreft = p_reft.add_run("REFERENCES")
    rreft.font.name = "Times New Roman"
    rreft.font.size = Pt(13.5)
    rreft.bold = True
    rreft.underline = True

    refs = [
        "[1] D. P. Hughes and M. Salathé, \"An open access repository of images on plant health to enable the development of mobile disease diagnostics,\" arXiv preprint arXiv:1511.08060, 2015.",
        "[2] S. P. Mohanty, D. P. Hughes, and M. Salathé, \"Using deep learning for image-based plant disease detection,\" Frontiers in Plant Science, vol. 7, p. 1419, 2016.",
        "[3] E. C. Too, L. Yujian, S. Njuki, and L. Yingchun, \"A comparative study of fine-tuning deep learning architectures for plant disease identification,\" Computers and Electronics in Agriculture, vol. 161, pp. 272-279, 2019.",
        "[4] A. Howard, M. Sandler, G. Chu, L.-C. Chen, B. Chen, M. Tan, W. Wang, Y. Zhu, R. Pang, V. Vasudevan, Q. V. Le, and H. Adam, \"Searching for MobileNetV3,\" in Proceedings of the IEEE/CVF International Conference on Computer Vision (ICCV), 2019, pp. 1314-1324.",
        "[5] R. R. Selvaraju, M. Cogswell, A. Das, R. Vedantam, D. Parikh, and D. Batra, \"Grad-CAM: Visual explanations from deep networks via gradient-based localization,\" in Proceedings of the IEEE International Conference on Computer Vision (ICCV), 2017, pp. 618-626.",
        "[6] D. Singh, N. Jain, P. Jain, P. Kayal, S. Kumawat, and N. Batra, \"PlantDoc: A dataset for collaborative computer vision in mobile agriculture,\" in Proceedings of the 7th ACM IKDD CoDS and 25th COMAD, 2020, pp. 249-258."
    ]

    for ref in refs:
        p_r = doc.add_paragraph()
        p_r.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p_r.paragraph_format.line_spacing = 1.25
        p_r.paragraph_format.space_after = Pt(10)
        rr = p_r.add_run(ref)
        rr.font.name = "Times New Roman"
        rr.font.size = Pt(11)

    out_docx1 = r"D:\archive\plant-disease-prediction\Plant_Disease_Prediction_DTU_BTP_Report.docx"
    out_docx2 = r"D:\archive\Plant_Disease_Prediction_DTU_BTP_Report.docx"
    doc.save(out_docx1)
    doc.save(out_docx2)
    print(f"30-Page Report successfully written to:\n{out_docx1}\n{out_docx2}")

if __name__ == "__main__":
    create_30page_report()
