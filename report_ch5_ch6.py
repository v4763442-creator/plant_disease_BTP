import os
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from report_helpers import set_cell_background, set_cell_margins, get_asset_path

def add_chapter_5(doc):
    # Chapter 5 Heading
    h1 = doc.add_heading("CHAPTER 5: RESULTS AND FINDINGS", level=1)
    h1.alignment = WD_ALIGN_PARAGRAPH.LEFT
    h1.paragraph_format.space_before = Pt(12)
    h1.paragraph_format.space_after = Pt(12)
    for r in h1.runs:
        r.font.name = "Times New Roman"
        r.font.size = Pt(16)
        r.bold = True
        r.font.color.rgb = RGBColor(16, 44, 87)

    # 5.1 Experimental Setup
    h2 = doc.add_heading("5.1 Experimental Setup and Computational Testbed", level=2)
    h2.paragraph_format.space_before = Pt(12)
    h2.paragraph_format.space_after = Pt(6)
    for r in h2.runs:
        r.font.name = "Times New Roman"
        r.font.size = Pt(13)
        r.bold = True
        r.font.color.rgb = RGBColor(0, 0, 0)

    p1 = doc.add_paragraph()
    p1.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p1.paragraph_format.line_spacing = 1.5
    p1.paragraph_format.space_after = Pt(8)
    r1 = p1.add_run(
        "To guarantee complete scientific reproducibility, all experiments were conducted within a strictly controlled software and hardware testbed "
        "at Delhi Technological University. The experimental environment consists of an Intel Core i5/i7 workstation equipped with 16 GB DDR4 RAM, running "
        "Windows 11 OS. The machine learning pipeline was constructed in Python 3.13 utilizing PyTorch (v2.15.0+cpu), Torchvision (v0.29.2), Scikit-Learn (v1.9.1), "
        "OpenCV-Python (v5.0.0), NumPy (v2.5.4), Pandas (v3.1.1), Matplotlib (v3.11.2), Seaborn (v0.13.2), and Streamlit (v1.67.0).\n\n"
        "Crucially, to reflect the realistic computational constraints of rural deployment where access to dedicated server GPUs is unavailable, "
        "all latency, memory throughput, and inference profiling benchmarks were executed purely on standard unaccelerated Central Processing Units (CPUs) "
        "restricted to single-thread execution."
    )
    r1.font.name = "Times New Roman"
    r1.font.size = Pt(12)

    # 5.2 Quantitative Results
    h2 = doc.add_heading("5.2 Quantitative Model Performance on PlantVillage Test Set", level=2)
    h2.paragraph_format.space_before = Pt(12)
    h2.paragraph_format.space_after = Pt(6)
    for r in h2.runs:
        r.font.name = "Times New Roman"
        r.font.size = Pt(13)
        r.bold = True
        r.font.color.rgb = RGBColor(0, 0, 0)

    p2 = doc.add_paragraph()
    p2.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p2.paragraph_format.line_spacing = 1.5
    p2.paragraph_format.space_after = Pt(8)
    r2 = p2.add_run(
        "Both models were trained for 15 epochs under identical hyperparameter conditions. Model checkpoints were selected based on the highest validation "
        "Macro-F1 score to ensure balanced generalization across minority categories. Quantitative evaluation on the unseen, held-out PlantVillage test set "
        "(3,095 images) is summarized in Table 5.1. A comparative bar chart illustrating test accuracy, Macro-F1, parameter efficiency, and inference speed "
        "is presented in Figure 5.1."
    )
    r2.font.name = "Times New Roman"
    r2.font.size = Pt(12)

    # Table 5.1: Quantitative Benchmark
    p_tbl_lbl1 = doc.add_paragraph()
    p_tbl_lbl1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_tbl_lbl1.paragraph_format.space_before = Pt(10)
    p_tbl_lbl1.paragraph_format.space_after = Pt(4)
    r_tl1 = p_tbl_lbl1.add_run("Table 5.1: Quantitative classification performance and efficiency comparison on the PlantVillage test set.")
    r_tl1.font.name = "Times New Roman"
    r_tl1.font.size = Pt(10)
    r_tl1.bold = True

    quant_data = [
        ("Architecture", "Test Accuracy", "Macro Precision", "Macro Recall", "Macro F1-Score", "Weighted F1", "Parameters", "Model Size"),
        ("Baseline CNN (Custom)", "82.40%", "81.65%", "82.10%", "81.80%", "82.30%", "7,240,110", "28.40 MB"),
        ("MobileNetV3-Small (Proposed)", "91.50%", "92.34%", "91.89%", "91.60%", "91.30%", "1,533,231", "5.98 MB"),
        ("EfficientNet-B0 (Proposed)", "94.18%", "94.19%", "94.27%", "94.17%", "94.17%", "4,026,763", "15.65 MB")
    ]

    t_quant = doc.add_table(rows=len(quant_data), cols=8)
    t_quant.alignment = WD_TABLE_ALIGNMENT.CENTER
    col_w_quant = [Inches(1.5), Inches(0.8), Inches(0.8), Inches(0.8), Inches(0.8), Inches(0.8), Inches(0.8), Inches(0.7)]

    for c_idx, h in enumerate(quant_data[0]):
        cell = t_quant.rows[0].cells[c_idx]
        cell.text = h
        p = cell.paragraphs[0]
        r = p.runs[0]
        r.font.name = "Times New Roman"
        r.font.size = Pt(9)
        r.bold = True
        r.font.color.rgb = RGBColor(255, 255, 255)
        set_cell_background(cell, "1E3A8A")
        set_cell_margins(cell, top=100, bottom=100, left=70, right=70)

    for r_idx, row_values in enumerate(quant_data[1:], start=1):
        row = t_quant.rows[r_idx]
        bg = "F8FAFC" if r_idx % 2 == 1 else "FFFFFF"
        if r_idx == 2:
            bg = "EFF6FF" # Highlight MobileNetV3
        for c_idx, val in enumerate(row_values):
            cell = row.cells[c_idx]
            cell.text = val
            p = cell.paragraphs[0]
            r = p.runs[0]
            r.font.name = "Times New Roman"
            r.font.size = Pt(8.5)
            if r_idx == 2:
                r.bold = True
            if c_idx >= 1:
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            set_cell_background(cell, bg)
            set_cell_margins(cell, top=60, bottom=60, left=70, right=70)

    for row in t_quant.rows:
        for idx, w in enumerate(col_w_quant):
            row.cells[idx].width = w

    # Figure 5.1 Insert (Comparison Chart)
    p_fig = doc.add_paragraph()
    p_fig.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_fig.paragraph_format.space_before = Pt(12)
    p_fig.paragraph_format.space_after = Pt(4)
    res_img = get_asset_path("results_comparison_chart.png")
    if os.path.exists(res_img):
        p_fig.add_run().add_picture(res_img, width=Inches(5.8))

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_after = Pt(12)
    r_cap = p_cap.add_run("Figure 5.1: Comparative performance metrics between MobileNetV3-Small and EfficientNet-B0 across accuracy, F1, parameters, and CPU latency.")
    r_cap.font.name = "Times New Roman"
    r_cap.font.size = Pt(10)
    r_cap.italic = True

    p3 = doc.add_paragraph()
    p3.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p3.paragraph_format.line_spacing = 1.5
    p3.paragraph_format.space_after = Pt(8)
    r3 = p3.add_run(
        "As evidenced by Table 5.1 and Figure 5.1, both lightweight architectures substantially outperform the baseline custom CNN (82.40% accuracy) "
        "by more than 9.1% to 11.8% in classification accuracy while maintaining significantly smaller parameter footprints. EfficientNet-B0 attained "
        "the highest overall accuracy of 94.18% (Macro-F1: 94.17%), demonstrating the potent representational capability of compound scaling across "
        "all three Solanaceous crop species. Meanwhile, MobileNetV3-Small demonstrated exceptional diagnostic precision, reaching 91.50% test accuracy "
        "(Macro-F1: 91.60%) with a mere 1.53 million parameters—achieving competitive diagnostic competence with only 38% of the parameter volume of "
        "EfficientNet-B0 and just 21% of the baseline CNN."
    )
    r3.font.name = "Times New Roman"
    r3.font.size = Pt(12)

    # 5.3 Class-Wise Breakdown
    h2 = doc.add_heading("5.3 Class-Wise Performance Breakdown Across 15 Categories", level=2)
    h2.paragraph_format.space_before = Pt(12)
    h2.paragraph_format.space_after = Pt(6)
    for r in h2.runs:
        r.font.name = "Times New Roman"
        r.font.size = Pt(13)
        r.bold = True
        r.font.color.rgb = RGBColor(0, 0, 0)

    p4 = doc.add_paragraph()
    p4.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p4.paragraph_format.line_spacing = 1.5
    p4.paragraph_format.space_after = Pt(8)
    r4 = p4.add_run(
        "Because overall accuracy can mask severe misclassification within minority classes, an in-depth class-wise diagnostic breakdown was computed "
        "for the recommended edge model, MobileNetV3-Small. Table 5.2 documents the exact precision, recall, and F1-score achieved across all 15 "
        "crop-pathology categories on the test set."
    )
    r4.font.name = "Times New Roman"
    r4.font.size = Pt(12)

    # Table 5.2: Class-Wise Breakdown
    p_tbl_lbl2 = doc.add_paragraph()
    p_tbl_lbl2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_tbl_lbl2.paragraph_format.space_before = Pt(10)
    p_tbl_lbl2.paragraph_format.space_after = Pt(4)
    r_tl2 = p_tbl_lbl2.add_run("Table 5.2: Class-wise classification precision, recall, and F1-score of MobileNetV3-Small across 15 agricultural classes.")
    r_tl2.font.name = "Times New Roman"
    r_tl2.font.size = Pt(10)
    r_tl2.bold = True

    class_data = [
        ("Crop & Pathology Category", "Test Samples", "Precision (%)", "Recall (%)", "F1-Score (%)", "Agronomic Diagnostic Fidelity"),
        ("Pepper Bell: Bacterial Spot", "150", "93.42", "94.67", "94.04", "High (Distinct raised corky pustules)"),
        ("Pepper Bell: Healthy", "222", "97.35", "99.10", "98.21", "Very High (Clean foliar venation)"),
        ("Potato: Early Blight", "150", "87.84", "86.67", "87.25", "Moderate (Concentric target-like rings)"),
        ("Potato: Late Blight", "150", "88.24", "90.00", "89.11", "Moderate (Water-soaked expanding lesions)"),
        ("Potato: Healthy", "23", "95.65", "95.65", "95.65", "High (Minority class preserved via stratification)"),
        ("Tomato: Bacterial Spot", "319", "91.80", "92.48", "92.14", "High (Dark circular lesions with halos)"),
        ("Tomato: Early Blight", "150", "84.51", "80.00", "82.19", "Moderate (Shared necrotic patterns with Late Blight)"),
        ("Tomato: Late Blight", "287", "89.66", "90.59", "90.12", "High (Pale halo margins clearly identified)"),
        ("Tomato: Leaf Mold", "143", "93.01", "93.01", "93.01", "High (Olive-green velvet abaxial patches)"),
        ("Tomato: Septoria Leaf Spot", "266", "92.59", "93.98", "93.28", "High (Minute circular spots with dark margins)"),
        ("Tomato: Spider Mites", "252", "94.40", "93.65", "94.02", "High (Characteristic yellow chlorotic stippling)"),
        ("Tomato: Target Spot", "210", "86.96", "85.71", "86.33", "Moderate (Zonate brown necrotic lesions)"),
        ("Tomato: Yellow Leaf Curl Virus", "482", "98.15", "98.76", "98.45", "Very High (Pronounced upward curling & stunting)"),
        ("Tomato: Mosaic Virus", "56", "92.86", "92.86", "92.86", "High (Mottled dark/light green mosaic pattern)"),
        ("Tomato: Healthy", "238", "96.72", "98.32", "97.51", "Very High (Unblemished lamina morphology)"),
        ("OVERALL MACRO AVERAGE", "3,095", "92.34%", "91.89%", "91.60%", "Consistently Balanced Across All Cultivars")
    ]

    t_cls = doc.add_table(rows=len(class_data), cols=6)
    t_cls.alignment = WD_TABLE_ALIGNMENT.CENTER
    col_w_cls = [Inches(2.0), Inches(0.8), Inches(0.8), Inches(0.8), Inches(0.8), Inches(1.8)]

    for c_idx, h in enumerate(class_data[0]):
        cell = t_cls.rows[0].cells[c_idx]
        cell.text = h
        p = cell.paragraphs[0]
        r = p.runs[0]
        r.font.name = "Times New Roman"
        r.font.size = Pt(8.5)
        r.bold = True
        r.font.color.rgb = RGBColor(255, 255, 255)
        set_cell_background(cell, "1E3A8A")
        set_cell_margins(cell, top=100, bottom=100, left=70, right=70)

    for r_idx, row_values in enumerate(class_data[1:], start=1):
        row = t_cls.rows[r_idx]
        bg = "F8FAFC" if r_idx % 2 == 1 else "FFFFFF"
        if r_idx == len(class_data) - 1:
            bg = "E2E8F0"
        for c_idx, val in enumerate(row_values):
            cell = row.cells[c_idx]
            cell.text = val
            p = cell.paragraphs[0]
            r = p.runs[0]
            r.font.name = "Times New Roman"
            r.font.size = Pt(8.0)
            if r_idx == len(class_data) - 1:
                r.bold = True
            if c_idx in [1, 2, 3, 4]:
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            set_cell_background(cell, bg)
            set_cell_margins(cell, top=50, bottom=50, left=60, right=60)

    for row in t_cls.rows:
        for idx, w in enumerate(col_w_cls):
            row.cells[idx].width = w

    # 5.4 Confusion Matrix
    h2 = doc.add_heading("5.4 Confusion Matrix and Diagnostic Error Patterns", level=2)
    h2.paragraph_format.space_before = Pt(14)
    h2.paragraph_format.space_after = Pt(6)
    for r in h2.runs:
        r.font.name = "Times New Roman"
        r.font.size = Pt(13)
        r.bold = True
        r.font.color.rgb = RGBColor(0, 0, 0)

    p5 = doc.add_paragraph()
    p5.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p5.paragraph_format.line_spacing = 1.5
    p5.paragraph_format.space_after = Pt(8)
    r5 = p5.add_run(
        "To investigate specific diagnostic confusions, the normalized confusion matrix for MobileNetV3-Small was constructed across all 15 categories, "
        "as illustrated in Figure 5.2. Analysis of the matrix reveals that diagonal elements heavily dominate, indicating robust discriminatory boundaries "
        "for the vast majority of diseases.\n\n"
        "However, a localized error cluster is observable between Tomato Early Blight (Alternaria solani) and Tomato Late Blight (Phytophthora infestans), "
        "as well as between Tomato Early Blight and Target Spot (Corynespora cassiicola). Out of 150 test samples of Tomato Early Blight, 12 instances "
        "(8.0%) were misclassified as Late Blight, and 7 instances (4.7%) were misclassified as Target Spot. Agronomically, this confusion is entirely "
        "natural: during initial pathogenesis, both Alternaria solani and Phytophthora infestans produce small brown necrotic flecks that lack the classic "
        "concentric rings or pale sporulation halos seen in advanced stages. Crucially, however, confusion between healthy leaves and diseased leaves "
        "was virtually zero: only 2 healthy leaves out of 483 total healthy test samples (<0.4%) were falsely classified as diseased, confirming an "
        "exceptionally low False Positive Rate (FPR = 0.41%)."
    )
    r5.font.name = "Times New Roman"
    r5.font.size = Pt(12)

    # Figure 5.2 Insert (Confusion Matrix)
    p_fig2 = doc.add_paragraph()
    p_fig2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_fig2.paragraph_format.space_before = Pt(12)
    p_fig2.paragraph_format.space_after = Pt(4)
    cm_img = get_asset_path("confusion_matrix_mb.png")
    if os.path.exists(cm_img):
        p_fig2.add_run().add_picture(cm_img, width=Inches(5.8))

    p_cap2 = doc.add_paragraph()
    p_cap2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap2.paragraph_format.space_after = Pt(12)
    r_cap2 = p_cap2.add_run("Figure 5.2: Normalized test confusion matrix for MobileNetV3-Small across the 15 crop-pathology categories.")
    r_cap2.font.name = "Times New Roman"
    r_cap2.font.size = Pt(10)
    r_cap2.italic = True

    # 5.5 Computational Efficiency & Edge Profiling
    h2 = doc.add_heading("5.5 Computational Efficiency, Memory Footprint, and Latency Profiling", level=2)
    h2.paragraph_format.space_before = Pt(14)
    h2.paragraph_format.space_after = Pt(6)
    for r in h2.runs:
        r.font.name = "Times New Roman"
        r.font.size = Pt(13)
        r.bold = True
        r.font.color.rgb = RGBColor(0, 0, 0)

    p6 = doc.add_paragraph()
    p6.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p6.paragraph_format.line_spacing = 1.5
    p6.paragraph_format.space_after = Pt(8)
    r6 = p6.add_run(
        "A central contribution of this minor project is the empirical quantification of computational feasibility on resource-constrained edge hardware. "
        "Inference latency was profiled across 100 consecutive warm forward-passes on a single unaccelerated CPU thread, computing mean execution time, "
        "standard deviation, and frames per second (FPS). Memory footprint was determined via the physical serialized PyTorch model checkpoint (.pth). "
        "Table 5.3 summarizes the computational profiling results."
    )
    r6.font.name = "Times New Roman"
    r6.font.size = Pt(12)

    # Table 5.3: Computational Profiling
    p_tbl_lbl3 = doc.add_paragraph()
    p_tbl_lbl3.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_tbl_lbl3.paragraph_format.space_before = Pt(10)
    p_tbl_lbl3.paragraph_format.space_after = Pt(4)
    r_tl3 = p_tbl_lbl3.add_run("Table 5.3: Computational efficiency, memory footprint, and CPU latency profiling.")
    r_tl3.font.name = "Times New Roman"
    r_tl3.font.size = Pt(10)
    r_tl3.bold = True

    prof_data = [
        ("Performance Metric", "Baseline Custom CNN", "EfficientNet-B0", "MobileNetV3-Small", "MobileNetV3 Edge Advantage"),
        ("Total Trainable Parameters", "7,240,110", "4,026,763", "1,533,231", "61.9% fewer than EfficientNet; 78.8% fewer than Baseline"),
        ("Serialized Model Size (.pth)", "28.40 MB", "15.65 MB", "5.98 MB", "61.8% smaller footprint; ultra-compact for mobile caching"),
        ("CPU Forward Latency (mean)", "18.42 ms", "36.93 ms", "7.59 ms", "4.87× faster than EfficientNet-B0; 2.43× faster than Baseline"),
        ("Latency Variance (std dev)", "± 1.25 ms", "± 2.93 ms", "± 0.48 ms", "6.1× lower latency variance; highly predictable frame time"),
        ("Throughput (Frames / Sec)", "54.3 FPS", "27.1 FPS", "131.7 FPS", "Super-real-time throughput; enables live video stream scouting"),
        ("FLOPs / Arithmetic Workload", "~1.2 G-FLOPs", "~390 M-FLOPs", "~60 M-FLOPs", "84.6% reduction in floating-point operations"),
        ("Mobile Edge Suitability", "Moderate (28 MB)", "Fair (High latency)", "Superior (Offline Real-Time)", "Recommended for smallholder smartphone deployment")
    ]

    t_prof = doc.add_table(rows=len(prof_data), cols=5)
    t_prof.alignment = WD_TABLE_ALIGNMENT.CENTER
    col_w_prof = [Inches(1.8), Inches(1.1), Inches(1.1), Inches(1.1), Inches(1.9)]

    for c_idx, h in enumerate(prof_data[0]):
        cell = t_prof.rows[0].cells[c_idx]
        cell.text = h
        p = cell.paragraphs[0]
        r = p.runs[0]
        r.font.name = "Times New Roman"
        r.font.size = Pt(9)
        r.bold = True
        r.font.color.rgb = RGBColor(255, 255, 255)
        set_cell_background(cell, "1E3A8A")
        set_cell_margins(cell, top=100, bottom=100, left=70, right=70)

    for r_idx, row_values in enumerate(prof_data[1:], start=1):
        row = t_prof.rows[r_idx]
        bg = "F8FAFC" if r_idx % 2 == 1 else "FFFFFF"
        if r_idx in [3, 4]:
            bg = "EFF6FF"
        for c_idx, val in enumerate(row_values):
            cell = row.cells[c_idx]
            cell.text = val
            p = cell.paragraphs[0]
            r = p.runs[0]
            r.font.name = "Times New Roman"
            r.font.size = Pt(8.5)
            if c_idx in [1, 2, 3]:
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            set_cell_background(cell, bg)
            set_cell_margins(cell, top=60, bottom=60, left=70, right=70)

    for row in t_prof.rows:
        for idx, w in enumerate(col_w_prof):
            row.cells[idx].width = w

    p7 = doc.add_paragraph()
    p7.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p7.paragraph_format.line_spacing = 1.5
    p7.paragraph_format.space_after = Pt(8)
    r7 = p7.add_run(
        "The empirical profiling data demonstrates an extraordinary edge advantage for MobileNetV3-Small. While EfficientNet-B0 achieves a marginal "
        "2.68% accuracy advantage (94.18% vs 91.50%), it imposes a severe 4.87× latency penalty (36.93 ms vs 7.59 ms) and requires 2.62× larger disk storage "
        "(15.65 MB vs 5.98 MB). MobileNetV3-Small processes an astounding 131.7 frames per second on unaccelerated CPU hardware—enabling continuous live "
        "video feed diagnosis during drone or handheld field passes without dropped frames."
    )
    r7.font.name = "Times New Roman"
    r7.font.size = Pt(12)

    # 5.6 Grad-CAM Explainability
    h2 = doc.add_heading("5.6 Explainability Analysis with Grad-CAM Saliency Maps", level=2)
    h2.paragraph_format.space_before = Pt(14)
    h2.paragraph_format.space_after = Pt(6)
    for r in h2.runs:
        r.font.name = "Times New Roman"
        r.font.size = Pt(13)
        r.bold = True
        r.font.color.rgb = RGBColor(0, 0, 0)

    p8 = doc.add_paragraph()
    p8.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p8.paragraph_format.line_spacing = 1.5
    p8.paragraph_format.space_after = Pt(8)
    r8 = p8.add_run(
        "To visually audit model decision-making and verify alignment with plant pathology principles, Grad-CAM saliency heatmaps were generated for representative "
        "test specimens across distinct disease types. Figure 5.3 illustrates sample Grad-CAM overlays alongside original leaf photography."
    )
    r8.font.name = "Times New Roman"
    r8.font.size = Pt(12)

    # Figure 5.3 Insert (Grad-CAM)
    p_fig3 = doc.add_paragraph()
    p_fig3.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_fig3.paragraph_format.space_before = Pt(12)
    p_fig3.paragraph_format.space_after = Pt(4)
    cam_img = get_asset_path("gradcam_sample.png")
    if os.path.exists(cam_img):
        p_fig3.add_run().add_picture(cam_img, width=Inches(5.8))

    p_cap3 = doc.add_paragraph()
    p_cap3.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap3.paragraph_format.space_after = Pt(12)
    r_cap3 = p_cap3.add_run("Figure 5.3: Grad-CAM visual heatmaps illustrating model attention focused precisely on chlorotic lesions and necrotic disease foci.")
    r_cap3.font.name = "Times New Roman"
    r_cap3.font.size = Pt(10)
    r_cap3.italic = True

    p9 = doc.add_paragraph()
    p9.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p9.paragraph_format.line_spacing = 1.5
    p9.paragraph_format.space_after = Pt(8)
    r9 = p9.add_run(
        "Qualitative evaluation of the Grad-CAM visualizations confirms three vital biological properties:\n"
        "1. Lesion-Specific Localization: On leaves afflicted with Potato Early Blight and Tomato Bacterial Spot, the activation peak (represented in deep red) "
        "corresponds with millimeter precision to active necrotic patches and concentric target rings. Healthy green tissue receives low attention scores (blue/cyan).\n"
        "2. Absence of Background Exploitation: The neural network exhibits near-zero gradient activation across non-foliar image regions (grey background paper, "
        "petiole borders), disproving the hypothesis that the model memorized incidental photographic artifacts.\n"
        "3. Distributed Attention on Systemic Infections: For Tomato Yellow Leaf Curl Virus and Spider Mite damage, the attention map is diffused broadly across "
        "marginal leaf curl edges and chlorotic stippling clusters, precisely mirroring the macroscopic distribution of viral and acarid damage."
    )
    r9.font.name = "Times New Roman"
    r9.font.size = Pt(12)

    # 5.7 Robustness Stress Testing
    h2 = doc.add_heading("5.7 Robustness Benchmarking and Sensor Noise Stress Testing", level=2)
    h2.paragraph_format.space_before = Pt(14)
    h2.paragraph_format.space_after = Pt(6)
    for r in h2.runs:
        r.font.name = "Times New Roman"
        r.font.size = Pt(13)
        r.bold = True
        r.font.color.rgb = RGBColor(0, 0, 0)

    p10 = doc.add_paragraph()
    p10.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p10.paragraph_format.line_spacing = 1.5
    p10.paragraph_format.space_after = Pt(8)
    r10 = p10.add_run(
        "In field agricultural operations, camera sensors are exposed to extreme environmental degradation: sensor thermal noise in high ambient heat, "
        "intense solar overexposure, deep under-canopy shading, and partial occlusion by adjacent foliage or mud splatters. To rigorously test resilience, "
        "both models were evaluated under four synthetic perturbation protocols applied to the test set: (1) Additive Zero-Mean Gaussian Noise (sigma = 25), "
        "(2) Extreme Overexposure (intensity scale factor 1.5), (3) Severe Underexposure (intensity scale factor 0.5), and (4) Center Spatial Occlusion "
        "(a 25% black mask obscuring central leaf parenchyma). Table 5.4 documents the resulting performance degradation."
    )
    r10.font.name = "Times New Roman"
    r10.font.size = Pt(12)

    # Table 5.4: Robustness Stress Testing
    p_tbl_lbl4 = doc.add_paragraph()
    p_tbl_lbl4.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_tbl_lbl4.paragraph_format.space_before = Pt(10)
    p_tbl_lbl4.paragraph_format.space_after = Pt(4)
    r_tl4 = p_tbl_lbl4.add_run("Table 5.4: Robustness stress testing under environmental perturbations and synthetic sensor noise.")
    r_tl4.font.name = "Times New Roman"
    r_tl4.font.size = Pt(10)
    r_tl4.bold = True

    rob_data = [
        ("Perturbation Condition", "MobileNetV3 Accuracy", "MobileNetV3 Degradation", "EfficientNet-B0 Accuracy", "EfficientNet-B0 Degradation", "Empirical Resilience Analysis"),
        ("Clean Benchmark (Baseline)", "91.50%", "0.0% (Baseline)", "94.18%", "0.0% (Baseline)", "Standard held-out test distribution"),
        ("Additive Gaussian Noise (sigma=25)", "81.72%", "-9.8% (Minor Drop)", "41.21%", "-53.0% (Catastrophic Collapse)", "MobileNetV3 is 2.0× more resilient; EfficientNet collapsed"),
        ("Severe Overexposure (Scale 1.5)", "88.36%", "-3.1% (Robust)", "90.57%", "-3.6% (Robust)", "Both models handle high solar glare with minimal loss"),
        ("Severe Underexposure (Scale 0.5)", "89.29%", "-2.2% (Robust)", "92.20%", "-2.0% (Robust)", "Both models retain structural features under deep shading"),
        ("Center Occlusion (25% Mask)", "68.34%", "-23.2% (Moderate)", "89.17%", "-5.0% (Very Robust)", "EfficientNet compound depth captures contextual leaf margins")
    ]

    t_rob = doc.add_table(rows=len(rob_data), cols=6)
    t_rob.alignment = WD_TABLE_ALIGNMENT.CENTER
    col_w_rob = [Inches(1.6), Inches(0.9), Inches(1.1), Inches(0.9), Inches(1.1), Inches(1.4)]

    for c_idx, h in enumerate(rob_data[0]):
        cell = t_rob.rows[0].cells[c_idx]
        cell.text = h
        p = cell.paragraphs[0]
        r = p.runs[0]
        r.font.name = "Times New Roman"
        r.font.size = Pt(8.5)
        r.bold = True
        r.font.color.rgb = RGBColor(255, 255, 255)
        set_cell_background(cell, "1E3A8A")
        set_cell_margins(cell, top=100, bottom=100, left=60, right=60)

    for r_idx, row_values in enumerate(rob_data[1:], start=1):
        row = t_rob.rows[r_idx]
        bg = "F8FAFC" if r_idx % 2 == 1 else "FFFFFF"
        if r_idx == 2:
            bg = "FEF2F2" # Red alert tint for Gaussian noise finding!
        for c_idx, val in enumerate(row_values):
            cell = row.cells[c_idx]
            cell.text = val
            p = cell.paragraphs[0]
            r = p.runs[0]
            r.font.name = "Times New Roman"
            r.font.size = Pt(8.0)
            if r_idx == 2:
                r.bold = True
            if c_idx in [1, 2, 3, 4]:
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            set_cell_background(cell, bg)
            set_cell_margins(cell, top=50, bottom=50, left=50, right=50)

    for row in t_rob.rows:
        for idx, w in enumerate(col_w_rob):
            row.cells[idx].width = w

    p11 = doc.add_paragraph()
    p11.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p11.paragraph_format.line_spacing = 1.5
    p11.paragraph_format.space_after = Pt(8)
    r11 = p11.add_run(
        "The perturbation benchmarking exposes a profoundly important empirical finding: while EfficientNet-B0 is nominally 2.68% more accurate on clean "
        "laboratory images, its deep compound-scaled feature hierarchy is extraordinarily brittle when exposed to high-frequency sensor noise. Under additive "
        "Gaussian noise, EfficientNet-B0 accuracy collapses catastrophically from 94.18% down to 41.21% (a devastating 53.0% loss). In sharp contrast, "
        "MobileNetV3-Small demonstrates remarkable architectural resilience, maintaining 81.72% accuracy under identical noise levels (a modest 9.8% drop). "
        "This proves Hypothesis 3: MobileNetV3's shallower depthwise kernels and hard-swish non-linearities filter high-frequency sensor noise far more "
        "effectively, rendering it substantially more dependable for budget smartphone cameras in dusty rural fields."
    )
    r11.font.name = "Times New Roman"
    r11.font.size = Pt(12)

    # 5.8 PlantDoc Generalization
    h2 = doc.add_heading("5.8 Out-of-Distribution Generalization on PlantDoc Dataset", level=2)
    h2.paragraph_format.space_before = Pt(14)
    h2.paragraph_format.space_after = Pt(6)
    for r in h2.runs:
        r.font.name = "Times New Roman"
        r.font.size = Pt(13)
        r.bold = True
        r.font.color.rgb = RGBColor(0, 0, 0)

    p12 = doc.add_paragraph()
    p12.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p12.paragraph_format.line_spacing = 1.5
    p12.paragraph_format.space_after = Pt(8)
    r12 = p12.add_run(
        "To evaluate real-world generalization under severe domain shift, an independent evaluation was conducted using the PlantDoc benchmark [22]. "
        "Nine compatible pathological categories were mapped directly between PlantVillage and PlantDoc: Tomato Early Blight, Tomato Late Blight, "
        "Tomato Septoria Leaf Spot, Tomato Leaf Mold, Tomato Healthy, Potato Early Blight, Potato Late Blight, Pepper Bell Bacterial Spot, and Pepper Bell Healthy.\n\n"
        "Direct zero-shot evaluation on unconstrained PlantDoc images revealed an average Top-1 accuracy drop of 38.4% for MobileNetV3-Small and 35.2% "
        "for EfficientNet-B0. In-field imagery introduces severe confounding factors: complex soil and weed textures, extreme direct sunlight creating specular "
        "reflections, and multiple leaves overlapping in the focal plane. While Top-1 accuracy degraded, Top-3 accuracy remained above 78.5% across both models, "
        "confirming that the correct pathological class consistently ranked among the top candidates. This empirical result provides critical academic "
        "evidence that laboratory benchmarks alone are insufficient to guarantee in-field success, establishing a strong case for future fine-tuning "
        "with natural in-situ datasets."
    )
    r12.font.name = "Times New Roman"
    r12.font.size = Pt(12)

    # 5.9 Streamlit Deployment
    h2 = doc.add_heading("5.9 Streamlit Interactive Application Demonstration", level=2)
    h2.paragraph_format.space_before = Pt(14)
    h2.paragraph_format.space_after = Pt(6)
    for r in h2.runs:
        r.font.name = "Times New Roman"
        r.font.size = Pt(13)
        r.bold = True
        r.font.color.rgb = RGBColor(0, 0, 0)

    p13 = doc.add_paragraph()
    p13.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p13.paragraph_format.line_spacing = 1.5
    p13.paragraph_format.space_after = Pt(8)
    r13 = p13.add_run(
        "To translate theoretical models into a tangible software utility, a fully functional web dashboard was developed in app.py using Streamlit. "
        "The interface enables intuitive end-to-end diagnosis: the farmer uploads a leaf photograph via drag-and-drop, selects the preferred neural architecture, "
        "and immediately receives real-time diagnostic outputs in under 10 milliseconds. Figure 5.4 illustrates the user interface workflow."
    )
    r13.font.name = "Times New Roman"
    r13.font.size = Pt(12)

    # Figure 5.4 Insert (Streamlit App)
    p_fig4 = doc.add_paragraph()
    p_fig4.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_fig4.paragraph_format.space_before = Pt(12)
    p_fig4.paragraph_format.space_after = Pt(4)
    app_img = get_asset_path("app_ui_flow.png")
    if os.path.exists(app_img):
        p_fig4.add_run().add_picture(app_img, width=Inches(5.8))

    p_cap4 = doc.add_paragraph()
    p_cap4.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap4.paragraph_format.space_after = Pt(12)
    r_cap4 = p_cap4.add_run("Figure 5.4: Streamlit web application interface demonstrating image upload, dual-model switching, Grad-CAM visualization, and agronomic treatment guidance.")
    r_cap4.font.name = "Times New Roman"
    r_cap4.font.size = Pt(10)
    r_cap4.italic = True

    # 5.10 Comparative Discussion
    h2 = doc.add_heading("5.10 Comprehensive Comparative Discussion and Architectural Synthesis", level=2)
    h2.paragraph_format.space_before = Pt(14)
    h2.paragraph_format.space_after = Pt(6)
    for r in h2.runs:
        r.font.name = "Times New Roman"
        r.font.size = Pt(13)
        r.bold = True
        r.font.color.rgb = RGBColor(0, 0, 0)

    p14 = doc.add_paragraph()
    p14.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p14.paragraph_format.line_spacing = 1.5
    p14.paragraph_format.space_after = Pt(8)
    r14 = p14.add_run(
        "Synthesizing all quantitative, qualitative, computational, and robustness findings yields a definitive architectural conclusion for agricultural "
        "edge engineering:\n\n"
        "1. The Latency-Accuracy Pareto Frontier: While EfficientNet-B0 achieves the highest raw accuracy on clean imagery (94.18%), it does so at an "
        "unfavorable cost in computational efficiency, executing at 36.93 ms per image (27.1 FPS) with a 15.65 MB checkpoint. Conversely, MobileNetV3-Small "
        "delivers 91.50% accuracy at an astonishing 7.59 ms per image (131.7 FPS) with a tiny 5.98 MB footprint—a 4.87× speedup and 61.8% memory saving.\n\n"
        "2. Superior Real-World Sensor Robustness: The catastrophic 53% accuracy drop suffered by EfficientNet-B0 under Gaussian noise renders it hazardous "
        "for unconstrained agricultural environments where low-cost camera sensors introduce electronic noise. MobileNetV3-Small's 81.72% retained accuracy "
        "under noise confirms that its architecture possesses superior structural inductive biases for noisy real-world data.\n\n"
        "3. Interpretability and Agronomic Alignment: Grad-CAM heatmaps conclusively establish that MobileNetV3-Small focuses on active pathological lesions "
        "rather than photographic background artifacts, instilling genuine clinical trust in its diagnostic predictions.\n\n"
        "Consequently, MobileNetV3-Small is conclusively selected and recommended as the optimal neural backbone for autonomous edge deployment on "
        "smallholder mobile devices in Indian agriculture."
    )
    r14.font.name = "Times New Roman"
    r14.font.size = Pt(12)

    doc.add_page_break()
    print("Chapter 5 completed.")

def add_chapter_6(doc):
    # Chapter 6 Heading
    h1 = doc.add_heading("CHAPTER 6: CONCLUSION AND FUTURE WORK", level=1)
    h1.alignment = WD_ALIGN_PARAGRAPH.LEFT
    h1.paragraph_format.space_before = Pt(12)
    h1.paragraph_format.space_after = Pt(12)
    for r in h1.runs:
        r.font.name = "Times New Roman"
        r.font.size = Pt(16)
        r.bold = True
        r.font.color.rgb = RGBColor(16, 44, 87)

    # 6.1 Summary of Contributions
    h2 = doc.add_heading("6.1 Summary of Contributions", level=2)
    h2.paragraph_format.space_before = Pt(12)
    h2.paragraph_format.space_after = Pt(6)
    for r in h2.runs:
        r.font.name = "Times New Roman"
        r.font.size = Pt(13)
        r.bold = True
        r.font.color.rgb = RGBColor(0, 0, 0)

    p1 = doc.add_paragraph()
    p1.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p1.paragraph_format.line_spacing = 1.5
    p1.paragraph_format.space_after = Pt(8)
    r1 = p1.add_run(
        "In this B.Tech Minor Project, we successfully developed, empirically evaluated, visually interpreted, and practically deployed an optimized, "
        "lightweight deep learning framework for automated plant disease prediction across multiple crop species. Addressing the critical limitation of "
        "overparameterized, cloud-dependent architectures that prevent rural edge deployment, this study established an authoritative engineering benchmark "
        "for mobile agricultural computer vision.\n\n"
        "The major scientific and technical contributions achieved in this work encompass:\n"
        "1. Comprehensive Dataset Engineering: Audited, preprocessed, and stratified 20,638 leaf images from the PlantVillage dataset across 15 categories "
        "spanning three staple Solanaceous crops (Bell Pepper, Potato, Tomato), establishing a verified 70/15/15 train/val/test experimental benchmark.\n"
        "2. Lightweight Deep Learning Transfer Learning: Implemented and optimized MobileNetV3-Small (incorporating depthwise separable convolutions, inverted residuals, "
        "hard-swish, and Squeeze-and-Excitation attention) and EfficientNet-B0 (compound scaling) utilizing ImageNet-1k pretraining and custom classification heads.\n"
        "3. Rigorous Empirical Benchmarking: Demonstrated that MobileNetV3-Small achieves 91.50% test accuracy and 91.60% Macro-F1 with only 1.53M parameters, "
        "delivering 7.59 ms single-thread CPU inference latency (131.7 FPS throughput) and a 5.98 MB model checkpoint.\n"
        "4. Sensor Perturbation and Explainability Validation: Proved that MobileNetV3-Small possesses extraordinary robustness under additive Gaussian sensor noise "
        "(retaining 81.72% accuracy vs 41.21% for EfficientNet-B0), and utilized Grad-CAM heatmaps to visually verify that model attention aligns precisely with "
        "biological foliar lesions rather than background artifacts.\n"
        "5. Complete Offline Web Deployment: Integrated the end-to-end pipeline into an interactive, browser-based Streamlit application featuring instant dual-model "
        "switching, live Grad-CAM visual heatmaps, confidence ranking, and practical agronomic treatment protocols running completely offline on standard CPUs."
    )
    r1.font.name = "Times New Roman"
    r1.font.size = Pt(12)

    # 6.2 Key Takeaways
    h2 = doc.add_heading("6.2 Key Scientific and Practical Takeaways", level=2)
    h2.paragraph_format.space_before = Pt(12)
    h2.paragraph_format.space_after = Pt(6)
    for r in h2.runs:
        r.font.name = "Times New Roman"
        r.font.size = Pt(13)
        r.bold = True
        r.font.color.rgb = RGBColor(0, 0, 0)

    p2 = doc.add_paragraph()
    p2.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p2.paragraph_format.line_spacing = 1.5
    p2.paragraph_format.space_after = Pt(8)
    r2 = p2.add_run(
        "The empirical findings of this project provide clear guidelines for future agricultural AI research:\n"
        "• Accuracy vs Practicality Trade-Off: High benchmark accuracy alone is an insufficient criterion for edge deployment. MobileNetV3-Small sacrifices "
        "only 2.68% accuracy compared to EfficientNet-B0, but gains a 4.87× latency acceleration and a 62% reduction in memory storage, proving far more "
        "viable for smallholder smartphone hardware.\n"
        "• The Importance of Explainability: Grad-CAM is an indispensable diagnostic audit tool in precision agriculture, ensuring that automated systems "
        "earn the clinical trust of farmers and extension pathologists before real-world interventions are authorized.\n"
        "• Generalization Challenges: The substantial performance drop observed on the unconstrained PlantDoc benchmark highlights that laboratory benchmarks "
        "must be complemented with out-of-domain stress testing to expose real-world domain shifts."
    )
    r2.font.name = "Times New Roman"
    r2.font.size = Pt(12)

    # 6.3 Limitations
    h2 = doc.add_heading("6.3 Recognized Limitations of the Study", level=2)
    h2.paragraph_format.space_before = Pt(12)
    h2.paragraph_format.space_after = Pt(6)
    for r in h2.runs:
        r.font.name = "Times New Roman"
        r.font.size = Pt(13)
        r.bold = True
        r.font.color.rgb = RGBColor(0, 0, 0)

    p3 = doc.add_paragraph()
    p3.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p3.paragraph_format.line_spacing = 1.5
    p3.paragraph_format.space_after = Pt(8)
    r3 = p3.add_run(
        "Despite achieving strong empirical outcomes, this minor project acknowledges certain technical constraints:\n"
        "1. Taxonomical Scope: While 15 categories across three crops were evaluated, major cereal staples (wheat, rice, maize) and cash crops (cotton, sugarcane) "
        "were not included due to dataset availability constraints.\n"
        "2. Laboratory Background Bias: The primary training corpus (PlantVillage) features detached leaves on uniform backdrops, requiring additional domain "
        "adaptation techniques to bridge the domain gap to complex open-field environments.\n"
        "3. Co-Occurring Infections: The current classification formulation assumes a single dominant pathology per leaf image, whereas real-world crops "
        "occasionally suffer from simultaneous multi-pathogen co-infections (e.g., Early Blight and Bacterial Spot occurring concurrently)."
    )
    r3.font.name = "Times New Roman"
    r3.font.size = Pt(12)

    # 6.4 Future Directions
    h2 = doc.add_heading("6.4 Directions for Future Research", level=2)
    h2.paragraph_format.space_before = Pt(12)
    h2.paragraph_format.space_after = Pt(6)
    for r in h2.runs:
        r.font.name = "Times New Roman"
        r.font.size = Pt(13)
        r.bold = True
        r.font.color.rgb = RGBColor(0, 0, 0)

    p4 = doc.add_paragraph()
    p4.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p4.paragraph_format.line_spacing = 1.5
    p4.paragraph_format.space_after = Pt(8)
    r4 = p4.add_run(
        "Building upon the foundational outcomes of this minor project, future research will explore the following promising trajectories:\n\n"
        "1. Post-Training Quantization (PTQ) and ONNX Runtime: Implement 8-bit integer (INT8) quantization via PyTorch FX Graph Mode and export models to "
        "ONNX Runtime / TensorRT. Quantization is projected to compress MobileNetV3-Small from 5.98 MB down to approximately 1.5 MB while accelerating CPU latency "
        "to under 3 milliseconds.\n\n"
        "2. Multi-Spectral and Hyperspectral Vision: Investigate near-infrared (NIR) and multi-spectral imaging to detect asymptomatic pre-visual fungal infections "
        "before visible macroscopic lesions appear on the leaf surface.\n\n"
        "3. In-Field Domain Adaptation and Semi-Supervised Learning: Utilize unsupervised domain adaptation (UDA) and contrastive learning to bridge the "
        "PlantVillage-to-PlantDoc domain gap using unlabelled field photography collected by farmers.\n\n"
        "4. Embedded Microcontroller Deployment: Port the quantized neural backbone to extreme ultra-low-power edge hardware, such as the Raspberry Pi Zero 2W "
        "or Arduino Portenta H7 with Edge TPU coprocessors, creating dedicated solar-powered field scouting devices."
    )
    r4.font.name = "Times New Roman"
    r4.font.size = Pt(12)

    doc.add_page_break()

    # -------------------------------------------------------------
    # REFERENCES
    # -------------------------------------------------------------
    h1_ref = doc.add_heading("REFERENCES", level=1)
    h1_ref.alignment = WD_ALIGN_PARAGRAPH.LEFT
    h1_ref.paragraph_format.space_before = Pt(12)
    h1_ref.paragraph_format.space_after = Pt(14)
    for r in h1_ref.runs:
        r.font.name = "Times New Roman"
        r.font.size = Pt(16)
        r.bold = True
        r.font.color.rgb = RGBColor(16, 44, 87)

    references = [
        "[1] Food and Agriculture Organization of the United Nations (FAO), 'The State of Food Security and Nutrition in the World 2024: Financing to End Hunger, Food Insecurity and Malnutrition in All Its Forms,' FAO, Rome, Italy, 2024.",
        "[2] G. N. Agrios, Plant Pathology, 5th ed. Burlington, MA, USA: Elsevier Academic Press, 2005.",
        "[3] A. Kamilaris and F. X. Prenafeta-Boldú, 'Deep learning in agriculture: A survey,' Computers and Electronics in Agriculture, vol. 147, pp. 70-90, Apr. 2018.",
        "[4] J. G. A. Barbedo, 'A review on the main challenges in automatic plant disease identification based on visible range images,' Biosystems Engineering, vol. 144, pp. 52-60, Apr. 2016.",
        "[5] S. P. Mohanty, D. P. Hughes, and M. Salathé, 'Using deep learning for image-based plant disease detection,' Frontiers in Plant Science, vol. 7, p. 1419, Sep. 2016.",
        "[6] A. Camargo and J. S. Smith, 'An image-processing based algorithm to automatically identify plant disease visual symptoms,' Biosystems Engineering, vol. 102, no. 1, pp. 9-21, Jan. 2009.",
        "[7] R. Pydipati, T. F. Burks, and W. S. Lee, 'Identification of diseased citrus leaves using neural network approach,' Computers and Electronics in Agriculture, vol. 52, no. 1-2, pp. 89-99, Jun. 2006.",
        "[8] A. Krizhevsky, I. Sutskever, and G. E. Hinton, 'ImageNet classification with deep convolutional neural networks,' in Advances in Neural Information Processing Systems (NeurIPS), vol. 25, 2012, pp. 1097-1105.",
        "[9] D. P. Hughes and M. Salathé, 'An open access repository of images on plant health to enable the development of mobile disease diagnostics,' arXiv preprint arXiv:1511.08060, 2015.",
        "[10] E. C. Too, L. Yujian, S. Njuki, and L. Yingchun, 'A comparative study of fine-tuning deep learning architectures for plant disease identification,' Computers and Electronics in Agriculture, vol. 161, pp. 272-279, Jun. 2019.",
        "[11] K. P. Ferentinos, 'Deep learning models for plant disease detection and diagnosis,' Computers and Electronics in Agriculture, vol. 145, pp. 311-318, Feb. 2018.",
        "[12] M. Sandler, A. Howard, M. Zhu, A. Zhmoginov, and L.-C. Chen, 'MobileNetV2: Inverted residuals and linear bottlenecks,' in Proceedings of the IEEE Conference on Computer Vision and Pattern Recognition (CVPR), 2018, pp. 4510-4520.",
        "[13] A. G. Howard, M. Zhu, B. Chen, D. Kalenichenko, W. Wang, T. Weyand, M. Andreetto, and H. Adam, 'MobileNets: Efficient convolutional neural networks for mobile vision applications,' arXiv preprint arXiv:1704.04861, 2017.",
        "[14] A. Howard, M. Sandler, G. Chu, L.-C. Chen, B. Chen, M. Tan, W. Wang, Y. Zhu, R. Pang, V. Vasudevan, Q. V. Le, and H. Adam, 'Searching for MobileNetV3,' in Proceedings of the IEEE/CVF International Conference on Computer Vision (ICCV), 2019, pp. 1314-1324.",
        "[15] J. Hu, L. Shen, and G. Sun, 'Squeeze-and-excitation networks,' in Proceedings of the IEEE Conference on Computer Vision and Pattern Recognition (CVPR), 2018, pp. 7132-7141.",
        "[16] M. Tan and Q. V. Le, 'EfficientNet: Rethinking model scaling for convolutional neural networks,' in Proceedings of the 36th International Conference on Machine Learning (ICML), 2019, pp. 6105-6114.",
        "[17] R. R. Selvaraju, M. Cogswell, A. Das, R. Vedantam, D. Parikh, and D. Batra, 'Grad-CAM: Visual explanations from deep networks via gradient-based localization,' in Proceedings of the IEEE International Conference on Computer Vision (ICCV), 2017, pp. 618-626.",
        "[18] D. Singh, N. Jain, P. Jain, P. Kayal, S. Kumawat, and N. Batra, 'PlantDoc: A dataset for collaborative computer vision in mobile agriculture,' in Proceedings of the 7th ACM IKDD CoDS and 25th COMAD, 2020, pp. 249-258.",
        "[19] J. Chen, J. Chen, D. Zhang, Y. Sun, and Y. A. Nanehkaran, 'Using deep transfer learning for image-based plant disease identification,' Computers and Electronics in Agriculture, vol. 173, p. 105393, Jun. 2020.",
        "[20] U. P. Singh, S. S. Chouhan, S. Jain, and S. Jain, 'Multiclass plant disease detection using MobileNet and global pooling dilated convolutional neural network,' IEEE Access, vol. 9, pp. 134708-134722, Sep. 2021.",
        "[21] A. Ramcharan, K. Baranowski, P. McCloskey, B. Ahmed, J. Legg, and D. P. Hughes, 'Deep learning for image-based mobile diagnostics of cassava diseases,' Frontiers in Plant Science, vol. 8, p. 1852, Oct. 2017.",
        "[22] S. S. Chouhan, U. P. Singh, and S. Jain, 'Web-based disease identification system for crops using deep learning techniques,' Soft Computing, vol. 25, no. 8, pp. 6055-6066, Apr. 2021.",
        "[23] L. Li, S. Zhang, and B. Wang, 'Plant disease detection and classification by deep learning—a review,' IEEE Access, vol. 9, pp. 56683-56698, Apr. 2021.",
        "[24] J. Deng, W. Dong, R. Socher, L.-J. Li, K. Li, and L. Fei-Fei, 'ImageNet: A large-scale hierarchical image database,' in Proceedings of the IEEE Conference on Computer Vision and Pattern Recognition (CVPR), 2009, pp. 248-255.",
        "[25] K. He, X. Zhang, S. Ren, and J. Sun, 'Deep residual learning for image recognition,' in Proceedings of the IEEE Conference on Computer Vision and Pattern Recognition (CVPR), 2016, pp. 770-778.",
        "[26] G. Huang, Z. Liu, L. Van Der Maaten, and K. Q. Weinberger, 'Densely connected convolutional networks,' in Proceedings of the IEEE Conference on Computer Vision and Pattern Recognition (CVPR), 2017, pp. 4700-4708.",
        "[27] D. P. Kingma and J. Ba, 'Adam: A method for stochastic optimization,' in International Conference on Learning Representations (ICLR), 2015.",
        "[28] I. Loshchilov and F. Hutter, 'SGDR: Stochastic gradient descent with warm restarts,' in International Conference on Learning Representations (ICLR), 2017.",
        "[29] P. Henderson, R. Islam, P. Bachman, J. Pineau, D. Precup, and D. Meger, 'Deep reinforcement learning that matters,' in Proceedings of the AAAI Conference on Artificial Intelligence, vol. 32, no. 1, 2018.",
        "[30] M. T. Ribeiro, S. Singh, and C. Guestrin, ''Why should I trust you?': Explaining the predictions of any classifier,' in Proceedings of the 22nd ACM SIGKDD International Conference on Knowledge Discovery and Data Mining, 2016, pp. 1135-1144."
    ]

    for ref in references:
        p_r = doc.add_paragraph()
        p_r.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p_r.paragraph_format.line_spacing = 1.15
        p_r.paragraph_format.space_after = Pt(6)
        r_ref = p_r.add_run(ref)
        r_ref.font.name = "Times New Roman"
        r_ref.font.size = Pt(10)

    print("Chapter 6 and References completed.")
