import os
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from report_helpers import set_cell_background, set_cell_margins, set_cell_border, get_asset_path

def create_front_matter(doc):
    # -------------------------------------------------------------
    # PAGE 1: TITLE PAGE
    # -------------------------------------------------------------
    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_before = Pt(0)
    p_title.paragraph_format.space_after = Pt(6)
    p_title.paragraph_format.line_spacing = 1.15
    run_t = p_title.add_run("PLANT DISEASE PREDICTION USING LIGHTWEIGHT DEEP LEARNING ACROSS MULTIPLE CROP SPECIES")
    run_t.font.name = "Times New Roman"
    run_t.font.size = Pt(15)
    run_t.bold = True
    run_t.font.color.rgb = RGBColor(16, 44, 87) # Deep academic navy

    p_sub = doc.add_paragraph()
    p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_sub.paragraph_format.space_before = Pt(0)
    p_sub.paragraph_format.space_after = Pt(4)
    p_sub.paragraph_format.line_spacing = 1.15
    run_s1 = p_sub.add_run("A MINOR PROJECT REPORT\nFor\n")
    run_s1.font.name = "Times New Roman"
    run_s1.font.size = Pt(11)
    run_s1.bold = True
    run_s2 = p_sub.add_run("B.TECH Project-I (CO401)\n\n")
    run_s2.font.name = "Times New Roman"
    run_s2.font.size = Pt(12)
    run_s2.bold = True
    run_s3 = p_sub.add_run("SUBMITTED IN PARTIAL FULFILLMENT OF THE\nREQUIREMENTS FOR THE AWARD OF DEGREE OF\n\n")
    run_s3.font.name = "Times New Roman"
    run_s3.font.size = Pt(9.5)
    run_s3.bold = True
    run_s4 = p_sub.add_run("BACHELOR OF TECHNOLOGY\nIN\nCOMPUTER ENGINEERING")
    run_s4.font.name = "Times New Roman"
    run_s4.font.size = Pt(12)
    run_s4.bold = True

    # DTU Logo
    p_logo = doc.add_paragraph()
    p_logo.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_logo.paragraph_format.space_before = Pt(2)
    p_logo.paragraph_format.space_after = Pt(4)
    logo_path = get_asset_path("dtu_logo.png")
    if os.path.exists(logo_path):
        p_logo.add_run().add_picture(logo_path, width=Inches(1.3))

    p_by = doc.add_paragraph()
    p_by.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_by.paragraph_format.space_before = Pt(0)
    p_by.paragraph_format.space_after = Pt(4)
    p_by.paragraph_format.line_spacing = 1.15
    run_by1 = p_by.add_run("SUBMITTED BY\n")
    run_by1.font.name = "Times New Roman"
    run_by1.font.size = Pt(10.5)
    run_by1.bold = True
    run_by2 = p_by.add_run("VIVEK (23/CS/465)\nYOGESH KUMAR (23/CS/478)")
    run_by2.font.name = "Times New Roman"
    run_by2.font.size = Pt(11.5)
    run_by2.bold = True

    p_sup = doc.add_paragraph()
    p_sup.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_sup.paragraph_format.space_before = Pt(0)
    p_sup.paragraph_format.space_after = Pt(6)
    p_sup.paragraph_format.line_spacing = 1.15
    run_sup1 = p_sup.add_run("Under the supervision of\n")
    run_sup1.font.name = "Times New Roman"
    run_sup1.font.size = Pt(10)
    run_sup2 = p_sup.add_run("Dr. Snigdha Agrawal")
    run_sup2.font.name = "Times New Roman"
    run_sup2.font.size = Pt(12)
    run_sup2.bold = True

    p_dept = doc.add_paragraph()
    p_dept.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_dept.paragraph_format.space_before = Pt(0)
    p_dept.paragraph_format.space_after = Pt(0)
    p_dept.paragraph_format.line_spacing = 1.15
    run_dept = p_dept.add_run(
        "DEPARTMENT OF COMPUTER SCIENCE AND ENGINEERING\n"
        "DELHI TECHNOLOGICAL UNIVERSITY\n"
        "(Formerly, Delhi College of Engineering)\n"
        "Bawana Road, Delhi-110042\n"
        "NOVEMBER 2026"
    )
    run_dept.font.name = "Times New Roman"
    run_dept.font.size = Pt(10.5)
    run_dept.bold = True

    doc.add_page_break()

    # -------------------------------------------------------------
    # PAGE 2: CANDIDATE'S DECLARATION
    # -------------------------------------------------------------
    p_dtu_hdr = doc.add_paragraph()
    p_dtu_hdr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_dtu_hdr.paragraph_format.space_after = Pt(18)
    run_hdr = p_dtu_hdr.add_run(
        "Delhi Technological University\n"
        "(Formerly Delhi College of Engineering)\n"
        "Shahbad Daulatpur, Bawana Road, Delhi - 110042\n"
        "Department of Computer Science and Engineering\n"
        "Academic Year 2026-27"
    )
    run_hdr.font.name = "Times New Roman"
    run_hdr.font.size = Pt(12)
    run_hdr.bold = True

    p_dec_title = doc.add_paragraph()
    p_dec_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_dec_title.paragraph_format.space_before = Pt(10)
    p_dec_title.paragraph_format.space_after = Pt(18)
    run_dec_t = p_dec_title.add_run("CANDIDATE’S DECLARATION")
    run_dec_t.font.name = "Times New Roman"
    run_dec_t.font.size = Pt(14)
    run_dec_t.bold = True
    run_dec_t.underline = True

    p_dec_text = doc.add_paragraph()
    p_dec_text.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_dec_text.paragraph_format.line_spacing = 1.5
    p_dec_text.paragraph_format.space_after = Pt(28)
    run_dec = p_dec_text.add_run(
        "We, Vivek (23/CS/465) and Yogesh Kumar (23/CS/478), pursuing Bachelor of Technology degree in "
        "Computer Engineering from the Department of Computer Science and Engineering, hereby declare that the "
        "minor project report titled “Plant Disease Prediction Using Lightweight Deep Learning Across Multiple Crop Species” "
        "submitted by us to the Department of Computer Science and Engineering, Delhi Technological University, Delhi, in partial "
        "fulfillment of the degree, is entirely original and not copied from any source without proper citation. We hereby declare "
        "that this work has not been submitted in part or full for any degree or diploma to this University or elsewhere."
    )
    run_dec.font.name = "Times New Roman"
    run_dec.font.size = Pt(12)

    # Signature blocks
    p_sig1 = doc.add_paragraph()
    p_sig1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_sig1.paragraph_format.space_after = Pt(24)
    r_sig1 = p_sig1.add_run("VIVEK\n(23/CS/465)")
    r_sig1.font.name = "Times New Roman"
    r_sig1.font.size = Pt(12)
    r_sig1.bold = True

    p_sig2 = doc.add_paragraph()
    p_sig2.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_sig2.paragraph_format.space_after = Pt(36)
    r_sig2 = p_sig2.add_run("YOGESH KUMAR\n(23/CS/478)")
    r_sig2.font.name = "Times New Roman"
    r_sig2.font.size = Pt(12)
    r_sig2.bold = True

    p_place = doc.add_paragraph()
    p_place.paragraph_format.space_after = Pt(4)
    r_place = p_place.add_run("Place: New Delhi\nDate: November 2026")
    r_place.font.name = "Times New Roman"
    r_place.font.size = Pt(12)
    r_place.bold = True

    doc.add_page_break()

    # -------------------------------------------------------------
    # PAGE 3: CERTIFICATE
    # -------------------------------------------------------------
    p_cert_hdr = doc.add_paragraph()
    p_cert_hdr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cert_hdr.paragraph_format.space_after = Pt(18)
    run_chdr = p_cert_hdr.add_run(
        "Delhi Technological University\n"
        "(Formerly Delhi College of Engineering)\n"
        "Shahbad Daulatpur, Bawana Road, Delhi - 110042\n"
        "Department of Computer Science and Engineering\n"
        "Academic Year 2026-27"
    )
    run_chdr.font.name = "Times New Roman"
    run_chdr.font.size = Pt(12)
    run_chdr.bold = True

    p_cert_title = doc.add_paragraph()
    p_cert_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cert_title.paragraph_format.space_before = Pt(10)
    p_cert_title.paragraph_format.space_after = Pt(18)
    run_cert_t = p_cert_title.add_run("CERTIFICATE")
    run_cert_t.font.name = "Times New Roman"
    run_cert_t.font.size = Pt(14)
    run_cert_t.bold = True
    run_cert_t.underline = True

    p_cert_text = doc.add_paragraph()
    p_cert_text.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_cert_text.paragraph_format.line_spacing = 1.5
    p_cert_text.paragraph_format.space_after = Pt(48)
    run_cert = p_cert_text.add_run(
        "This is to certify that the work entitled “PLANT DISEASE PREDICTION USING LIGHTWEIGHT DEEP LEARNING "
        "ACROSS MULTIPLE CROP SPECIES” submitted by VIVEK (23/CS/465) and YOGESH KUMAR (23/CS/478), of the "
        "Department of Computer Science and Engineering, Delhi Technological University, in partial fulfillment of the "
        "requirement for the project work, has been carried out by the students under my supervision. To the best of my "
        "knowledge, this work has not been submitted in part or full for any degree or diploma to this University or elsewhere."
    )
    run_cert.font.name = "Times New Roman"
    run_cert.font.size = Pt(12)

    p_sup_sig = doc.add_paragraph()
    p_sup_sig.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_sup_sig.paragraph_format.space_after = Pt(40)
    r_sup_sig = p_sup_sig.add_run(
        "Dr. Snigdha Agrawal\n"
        "Department of Computer Science and Engineering\n"
        "Delhi Technological University\n"
        "(Govt. of NCT, Delhi)"
    )
    r_sup_sig.font.name = "Times New Roman"
    r_sup_sig.font.size = Pt(12)
    r_sup_sig.bold = True

    p_cert_dt = doc.add_paragraph()
    p_cert_dt.paragraph_format.space_after = Pt(0)
    r_cert_dt = p_cert_dt.add_run("Place: New Delhi\nDate: November 2026")
    r_cert_dt.font.name = "Times New Roman"
    r_cert_dt.font.size = Pt(12)
    r_cert_dt.bold = True

    doc.add_page_break()

    # -------------------------------------------------------------
    # PAGE 4: ACKNOWLEDGEMENT
    # -------------------------------------------------------------
    p_ack_hdr = doc.add_paragraph()
    p_ack_hdr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_ack_hdr.paragraph_format.space_after = Pt(18)
    run_ahdr = p_ack_hdr.add_run(
        "Delhi Technological University\n"
        "(Formerly Delhi College of Engineering)\n"
        "Shahbad Daulatpur, Bawana Road, Delhi - 110042\n"
        "Department of Computer Science and Engineering\n"
        "Academic Year 2026-27"
    )
    run_ahdr.font.name = "Times New Roman"
    run_ahdr.font.size = Pt(12)
    run_ahdr.bold = True

    p_ack_title = doc.add_paragraph()
    p_ack_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_ack_title.paragraph_format.space_before = Pt(10)
    p_ack_title.paragraph_format.space_after = Pt(18)
    run_ack_t = p_ack_title.add_run("ACKNOWLEDGEMENT")
    run_ack_t.font.name = "Times New Roman"
    run_ack_t.font.size = Pt(14)
    run_ack_t.bold = True
    run_ack_t.underline = True

    p_ack_text = doc.add_paragraph()
    p_ack_text.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_ack_text.paragraph_format.line_spacing = 1.5
    p_ack_text.paragraph_format.space_after = Pt(14)
    run_ack = p_ack_text.add_run(
        "In the execution of our minor project, we sought help and guidance from esteemed individuals to whom we owe "
        "our utmost gratitude. Successfully completing this research task brings us immense joy and academic fulfillment. "
        "We express our sincere thanks to Dr. Snigdha Agrawal for providing invaluable guidance, profound technical insights, "
        "and consistent mentorship throughout numerous consultations, reviews, and brainstorming sessions.\n\n"
        "Additionally, we extend our deepest appreciation to the faculty members and staff of the Department of Computer "
        "Science and Engineering at Delhi Technological University for granting us the opportunity, computational facilities, "
        "and conducive research environment to undertake and complete this project. Their constructive feedback at every milestone "
        "substantially improved our methodological rigour.\n\n"
        "We are also grateful to our classmates and peers who offered valuable comments, critical reviews, and practical suggestions "
        "during the experimentation and benchmarking phases. Their continuous engagement served as a vital source of inspiration.\n\n"
        "Finally, we extend our heartfelt gratitude to our parents and families for their unwavering encouragement, moral support, "
        "and patience throughout our academic pursuits."
    )
    run_ack.font.name = "Times New Roman"
    run_ack.font.size = Pt(12)

    p_ack_sig = doc.add_paragraph()
    p_ack_sig.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_ack_sig.paragraph_format.space_before = Pt(24)
    r_asig = p_ack_sig.add_run("VIVEK (23/CS/465)\nYOGESH KUMAR (23/CS/478)\nDepartment of Computer Science and Engineering\nDelhi Technological University")
    r_asig.font.name = "Times New Roman"
    r_asig.font.size = Pt(12)
    r_asig.bold = True

    doc.add_page_break()

    # -------------------------------------------------------------
    # PAGE 5: ABSTRACT
    # -------------------------------------------------------------
    p_abs_title = doc.add_paragraph()
    p_abs_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_abs_title.paragraph_format.space_before = Pt(10)
    p_abs_title.paragraph_format.space_after = Pt(18)
    run_abs_t = p_abs_title.add_run("ABSTRACT")
    run_abs_t.font.name = "Times New Roman"
    run_abs_t.font.size = Pt(14)
    run_abs_t.bold = True
    run_abs_t.underline = True

    p_abs_text = doc.add_paragraph()
    p_abs_text.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_abs_text.paragraph_format.line_spacing = 1.5
    p_abs_text.paragraph_format.space_after = Pt(12)
    run_abs = p_abs_text.add_run(
        "Plant diseases represent one of the most critical threats to global agricultural security, causing an estimated "
        "20% to 40% loss in worldwide crop yield annually. In agrarian nations like India, smallholder farmers depend heavily "
        "on visual inspection to identify foliar pathologies. However, traditional manual scouting is highly subjective, labor-intensive, "
        "and frequently inaccurate due to ambiguous symptom manifestations. While contemporary deep convolutional neural networks "
        "(CNNs) have shown exceptional accuracy in laboratory settings, prevailing state-of-the-art architectures (such as ResNet-50 "
        "or DenseNet-121) impose prohibitive computational footprints—demanding tens of millions of parameters and significant memory "
        "bandwidth that prevent deployment on low-cost edge smartphones or microcontroller devices operating without Internet access.\n\n"
        "To bridge this critical capability gap, this B.Tech Minor Project develops an optimized, lightweight deep learning framework "
        "for automated plant disease classification across multiple crop species. We systematically investigate and benchmark two "
        "distinct lightweight architectural paradigms: MobileNetV3-Small (leveraging depthwise separable convolutions, inverted residuals, "
        "and hardware-aware neural architecture search) and EfficientNet-B0 (leveraging principled compound scaling across network depth, "
        "width, and input resolution). Transfer learning from ImageNet-1k is utilized with custom dense classification heads tailored "
        "for foliar pathology.\n\n"
        "Rigorous empirical experimentation is conducted on the PlantVillage benchmark dataset, comprising 20,638 curated leaf images "
        "spanning 15 distinct classes across three major economic crops: bell pepper (Capsicum annuum), potato (Solanum tuberosum), and "
        "tomato (Solanum lycopersicum). The dataset exhibits an 84.4% to 15.6% diseased-to-healthy class distribution, addressed through "
        "stratified 70/15/15 train/validation/test partitioning and stochastic augmentation (affine transformations, color jittering, "
        "and Gaussian perturbations).\n\n"
        "Experimental evaluations demonstrate that EfficientNet-B0 attains an overall test classification accuracy of 94.18% (Macro-F1: 94.17%) "
        "with 4.03 million parameters and a 15.65 MB checkpoint size, requiring 36.93 ms per image on standard CPU hardware. Conversely, "
        "MobileNetV3-Small achieves 91.50% test accuracy (Macro-F1: 91.60%) with only 1.53 million parameters and a compact 5.98 MB footprint, "
        "delivering ultra-low latency of 7.59 ms per image (131.7 FPS throughput)—representing a 4.9× inference acceleration and a 62% memory "
        "saving over EfficientNet-B0. Furthermore, noise perturbation stress tests reveal that MobileNetV3-Small retains 81.72% accuracy under "
        "additive Gaussian sensor noise (a minor 9.8% degradation), whereas EfficientNet-B0 collapses to 41.21% (a catastrophic 53.0% drop). "
        "Explainable AI (XAI) is incorporated via Gradient-Weighted Class Activation Mapping (Grad-CAM), confirming that the models base "
        "predictions on localized chlorotic lesions and necrotic margins rather than background artifacts. Cross-domain generalization is "
        "evaluated against the unconstrained PlantDoc dataset, revealing a notable domain shift that highlights the imperative for in-field "
        "adaptation. Finally, the complete pipeline is integrated into an interactive Streamlit web dashboard providing real-time dual-model "
        "switching, confidence rankings, Grad-CAM overlays, and actionable agronomic remediation guidance."
    )
    run_abs.font.name = "Times New Roman"
    run_abs.font.size = Pt(12)

    p_kw = doc.add_paragraph()
    p_kw.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_kw.paragraph_format.space_before = Pt(8)
    p_kw.paragraph_format.space_after = Pt(0)
    run_kw_lbl = p_kw.add_run("Keywords: ")
    run_kw_lbl.font.name = "Times New Roman"
    run_kw_lbl.font.size = Pt(11.5)
    run_kw_lbl.bold = True
    run_kw_txt = p_kw.add_run(
        "Plant Disease Classification, Lightweight Deep Learning, MobileNetV3-Small, EfficientNet-B0, "
        "Transfer Learning, Explainable Artificial Intelligence, Grad-CAM, Edge Computing, Precision Agriculture, PlantVillage."
    )
    run_kw_txt.font.name = "Times New Roman"
    run_kw_txt.font.size = Pt(11.5)
    run_kw_txt.italic = True

    doc.add_page_break()

    # -------------------------------------------------------------
    # PAGE 6: LIST OF ABBREVIATIONS
    # -------------------------------------------------------------
    p_abb_title = doc.add_paragraph()
    p_abb_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_abb_title.paragraph_format.space_before = Pt(10)
    p_abb_title.paragraph_format.space_after = Pt(18)
    run_abb_t = p_abb_title.add_run("LIST OF ABBREVIATIONS")
    run_abb_t.font.name = "Times New Roman"
    run_abb_t.font.size = Pt(14)
    run_abb_t.bold = True
    run_abb_t.underline = True

    abbreviations = [
        ("CNN", "Convolutional Neural Network", "Class of deep neural networks specialized for visual feature extraction"),
        ("DL", "Deep Learning", "Subfield of machine learning based on multi-layered artificial neural representations"),
        ("ML", "Machine Learning", "Computational methods enabling systems to learn patterns from empirical training data"),
        ("CV", "Computer Vision", "Interdisciplinary field focusing on algorithmic understanding of digital imagery"),
        ("XAI", "Explainable Artificial Intelligence", "Techniques that provide human-interpretable explanations of model decisions"),
        ("Grad-CAM", "Gradient-Weighted Class Activation Mapping", "Visual attribution method utilizing gradients of target concepts flowing into convolutional layers"),
        ("FLOPs", "Floating-Point Operations", "Standard metric quantifying the computational arithmetic workload of a neural network"),
        ("MACs", "Multiply-Accumulate Operations", "Hardware operation computing the product of two numbers and adding it to an accumulator"),
        ("FPS", "Frames Per Second", "Throughput metric denoting the number of complete images processed per second"),
        ("NAS", "Neural Architecture Search", "Automated algorithmic technique for designing optimal neural network topologies"),
        ("SE", "Squeeze-and-Excitation", "Channel-wise attention block that recalibrates feature map importances dynamically"),
        ("MBConv", "Mobile Inverted Bottleneck Convolution", "Lightweight convolutional block featuring inverted residuals and linear bottlenecks"),
        ("HS", "Hard-Swish", "Piecewise linear approximation of the swish activation function tailored for mobile hardware"),
        ("ReLU", "Rectified Linear Unit", "Standard piecewise linear activation function defined as f(x) = max(0, x)"),
        ("SGD", "Stochastic Gradient Descent", "First-order iterative optimization algorithm for minimizing objective functions"),
        ("Adam", "Adaptive Moment Estimation", "Optimization algorithm combining adaptive learning rates with momentum estimation"),
        ("OOD", "Out-of-Distribution", "Evaluation data possessing statistical characteristics differing from training distributions"),
        ("TP", "True Positive", "Correctly identified instances of a target pathological class"),
        ("TN", "True Negative", "Correctly identified instances of non-target or healthy conditions"),
        ("FP", "False Positive", "Incorrectly flagged healthy or non-target instances as diseased"),
        ("FN", "False Negative", "Missed pathological instances erroneously categorized as healthy or alternative diseases"),
        ("IoU", "Intersection over Union", "Evaluation metric measuring the overlap ratio between ground truth and predicted regions"),
        ("CPU", "Central Processing Unit", "Primary computing unit responsible for sequential task processing and standard edge inference"),
        ("GPU", "Graphics Processing Unit", "Massively parallel computing processor optimized for matrix operations in deep learning"),
        ("DTU", "Delhi Technological University", "Premier public technical institution located in Delhi, India (Formerly DCE)")
    ]

    t_abb = doc.add_table(rows=len(abbreviations) + 1, cols=3)
    t_abb.alignment = WD_TABLE_ALIGNMENT.CENTER
    col_widths = [Inches(1.2), Inches(2.2), Inches(3.1)]

    # Header row
    hdr_titles = ["Abbreviation", "Full Form", "Description"]
    for i, h in enumerate(hdr_titles):
        c = t_abb.rows[0].cells[i]
        c.text = h
        c.paragraphs[0].runs[0].font.name = "Times New Roman"
        c.paragraphs[0].runs[0].font.size = Pt(11)
        c.paragraphs[0].runs[0].bold = True
        c.paragraphs[0].runs[0].font.color.rgb = RGBColor(255, 255, 255)
        set_cell_background(c, "1E3A8A")
        set_cell_margins(c, top=120, bottom=120, left=140, right=140)

    for row_idx, (abb, ff, desc) in enumerate(abbreviations, start=1):
        row = t_abb.rows[row_idx]
        bg = "F8FAFC" if row_idx % 2 == 1 else "FFFFFF"
        for col_idx, text in enumerate([abb, ff, desc]):
            c = row.cells[col_idx]
            c.text = text
            p = c.paragraphs[0]
            r = p.runs[0]
            r.font.name = "Times New Roman"
            r.font.size = Pt(10)
            if col_idx == 0:
                r.bold = True
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            else:
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            set_cell_background(c, bg)
            set_cell_margins(c, top=80, bottom=80, left=120, right=120)

    # Set widths across all rows
    for row in t_abb.rows:
        for idx, width in enumerate(col_widths):
            row.cells[idx].width = width

    doc.add_page_break()

    # -------------------------------------------------------------
    # PAGE 7: TABLE OF CONTENTS (Placeholder / Field)
    # -------------------------------------------------------------
    p_toc_t = doc.add_paragraph()
    p_toc_t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_toc_t.paragraph_format.space_before = Pt(10)
    p_toc_t.paragraph_format.space_after = Pt(18)
    run_toc_t = p_toc_t.add_run("TABLE OF CONTENTS")
    run_toc_t.font.name = "Times New Roman"
    run_toc_t.font.size = Pt(14)
    run_toc_t.bold = True
    run_toc_t.underline = True

    p_toc_fld = doc.add_paragraph()
    fld_toc = parse_xml(r'<w:fldSimple %s w:instr="TOC \o &quot;1-3&quot; \h \z \u"/>' % nsdecls('w'))
    p_toc_fld._p.append(fld_toc)

    doc.add_page_break()

    # -------------------------------------------------------------
    # PAGE 8: LIST OF FIGURES & LIST OF TABLES
    # -------------------------------------------------------------
    p_lof_t = doc.add_paragraph()
    p_lof_t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_lof_t.paragraph_format.space_before = Pt(10)
    p_lof_t.paragraph_format.space_after = Pt(16)
    run_lof_t = p_lof_t.add_run("LIST OF FIGURES")
    run_lof_t.font.name = "Times New Roman"
    run_lof_t.font.size = Pt(14)
    run_lof_t.bold = True
    run_lof_t.underline = True

    figures_list = [
        ("Figure 1.1", "Sample foliar pathology comparison across healthy and diseased leaves", "14"),
        ("Figure 4.1", "Complete end-to-end methodological framework for lightweight plant disease prediction", "20"),
        ("Figure 4.2", "Class-wise distribution of the PlantVillage benchmark dataset (15 categories)", "22"),
        ("Figure 4.3", "Architectural block design of MobileNetV3-Small featuring depthwise separable convolutions", "24"),
        ("Figure 4.4", "Compound scaling paradigm of EfficientNet-B0 balancing network depth, width, and resolution", "25"),
        ("Figure 4.5", "Grad-CAM visual explainability pipeline generating class-specific localization heatmaps", "28"),
        ("Figure 5.1", "Training loss convergence and validation accuracy trajectories over fine-tuning epochs", "30"),
        ("Figure 5.2", "Comprehensive performance comparison between MobileNetV3-Small and EfficientNet-B0", "32"),
        ("Figure 5.3", "Normalized confusion matrix of MobileNetV3-Small across 15 agricultural categories", "34"),
        ("Figure 5.4", "Grad-CAM visual attention overlays comparing diagnostic saliency on foliar lesions", "36"),
        ("Figure 5.5", "Streamlit edge deployment application interface demonstrating real-time inference", "39")
    ]

    t_lof = doc.add_table(rows=len(figures_list) + 1, cols=3)
    t_lof.alignment = WD_TABLE_ALIGNMENT.CENTER
    col_w_lof = [Inches(1.3), Inches(4.5), Inches(0.7)]
    for i, h in enumerate(["Figure No.", "Title / Description", "Page"]):
        c = t_lof.rows[0].cells[i]
        c.text = h
        c.paragraphs[0].runs[0].font.name = "Times New Roman"
        c.paragraphs[0].runs[0].font.size = Pt(11)
        c.paragraphs[0].runs[0].bold = True
        c.paragraphs[0].runs[0].font.color.rgb = RGBColor(255, 255, 255)
        set_cell_background(c, "1E3A8A")
        set_cell_margins(c, top=100, bottom=100, left=120, right=120)

    for r_idx, (fnum, fdesc, fpg) in enumerate(figures_list, start=1):
        row = t_lof.rows[r_idx]
        bg = "F8FAFC" if r_idx % 2 == 1 else "FFFFFF"
        for c_idx, val in enumerate([fnum, fdesc, fpg]):
            c = row.cells[c_idx]
            c.text = val
            p = c.paragraphs[0]
            r = p.runs[0]
            r.font.name = "Times New Roman"
            r.font.size = Pt(10)
            if c_idx == 0:
                r.bold = True
            elif c_idx == 2:
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            set_cell_background(c, bg)
            set_cell_margins(c, top=70, bottom=70, left=100, right=100)

    for row in t_lof.rows:
        for idx, w in enumerate(col_w_lof):
            row.cells[idx].width = w

    # LIST OF TABLES
    p_lot_t = doc.add_paragraph()
    p_lot_t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_lot_t.paragraph_format.space_before = Pt(24)
    p_lot_t.paragraph_format.space_after = Pt(16)
    run_lot_t = p_lot_t.add_run("LIST OF TABLES")
    run_lot_t.font.name = "Times New Roman"
    run_lot_t.font.size = Pt(14)
    run_lot_t.bold = True
    run_lot_t.underline = True

    tables_list = [
        ("Table 2.1", "Comparative summary of prior plant disease detection studies and architectural trade-offs", "17"),
        ("Table 4.1", "PlantVillage dataset composition and class breakdown across three crop species", "21"),
        ("Table 4.2", "Stochastic data augmentation pipeline and hyperparameter specifications", "23"),
        ("Table 4.3", "Deep learning training hyperparameters and optimization configurations", "27"),
        ("Table 5.1", "Quantitative classification benchmark on the held-out PlantVillage test set", "31"),
        ("Table 5.2", "Class-wise precision, recall, and F1-score evaluation across all 15 categories", "33"),
        ("Table 5.3", "Computational efficiency, memory footprint, and CPU latency profiling", "35"),
        ("Table 5.4", "Robustness stress testing under environmental perturbations and synthetic sensor noise", "37"),
        ("Table 5.5", "Out-of-distribution evaluation results on the unconstrained PlantDoc benchmark", "38")
    ]

    t_lot = doc.add_table(rows=len(tables_list) + 1, cols=3)
    t_lot.alignment = WD_TABLE_ALIGNMENT.CENTER
    col_w_lot = [Inches(1.3), Inches(4.5), Inches(0.7)]
    for i, h in enumerate(["Table No.", "Title / Description", "Page"]):
        c = t_lot.rows[0].cells[i]
        c.text = h
        c.paragraphs[0].runs[0].font.name = "Times New Roman"
        c.paragraphs[0].runs[0].font.size = Pt(11)
        c.paragraphs[0].runs[0].bold = True
        c.paragraphs[0].runs[0].font.color.rgb = RGBColor(255, 255, 255)
        set_cell_background(c, "1E3A8A")
        set_cell_margins(c, top=100, bottom=100, left=120, right=120)

    for r_idx, (tnum, tdesc, tpg) in enumerate(tables_list, start=1):
        row = t_lot.rows[r_idx]
        bg = "F8FAFC" if r_idx % 2 == 1 else "FFFFFF"
        for c_idx, val in enumerate([tnum, tdesc, tpg]):
            c = row.cells[c_idx]
            c.text = val
            p = c.paragraphs[0]
            r = p.runs[0]
            r.font.name = "Times New Roman"
            r.font.size = Pt(10)
            if c_idx == 0:
                r.bold = True
            elif c_idx == 2:
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            set_cell_background(c, bg)
            set_cell_margins(c, top=70, bottom=70, left=100, right=100)

    for row in t_lot.rows:
        for idx, w in enumerate(col_w_lot):
            row.cells[idx].width = w

    doc.add_page_break()
    print("Front matter successfully created.")
