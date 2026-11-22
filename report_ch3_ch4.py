import os
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from report_helpers import set_cell_background, set_cell_margins, get_asset_path

def add_chapter_3(doc):
    # Chapter 3 Heading
    h1 = doc.add_heading("CHAPTER 3: OBJECTIVES AND RESEARCH GAP", level=1)
    h1.alignment = WD_ALIGN_PARAGRAPH.LEFT
    h1.paragraph_format.space_before = Pt(12)
    h1.paragraph_format.space_after = Pt(12)
    for r in h1.runs:
        r.font.name = "Times New Roman"
        r.font.size = Pt(16)
        r.bold = True
        r.font.color.rgb = RGBColor(16, 44, 87)

    # 3.1 Research Gap
    h2 = doc.add_heading("3.1 Identification of Critical Research Gaps", level=2)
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
        "A rigorous critical analysis of the current state of computer vision in agricultural pathology reveals four significant, "
        "unresolved research gaps that inhibit the practical transition of deep learning from academic research into field deployment:\n\n"
        "1. The Edge Deployment Bottleneck (Model Parameter and Compute Bloat): Prevailing literature remains disproportionately focused on "
        "maximizing marginal classification accuracy using monolithic architectures (such as VGG16, ResNet-50, and DenseNet-121) that exceed "
        "25 to 138 million parameters and demand billions of arithmetic operations. These overparameterized networks require high-end desktop GPUs "
        "and extensive memory buffers, rendering them utterly unusable on low-power mobile devices or edge microcontrollers commonly possessed by "
        "smallholder farmers in developing nations. Few studies systematically evaluate lightweight, mobile-optimized neural architectures on standard "
        "commodity CPU hardware under strict latency and memory constraints.\n\n"
        "2. The Black-Box Opacity and Agronomic Trust Deficit: Deep neural networks are notoriously opaque, learning high-dimensional non-linear "
        "decision boundaries without providing explicit visual justifications. In agricultural pathology, an unexplainable model cannot foster "
        "trust among farmers, agronomists, or regulatory extension agencies. Without visual attribution mechanisms (such as Grad-CAM), it is impossible "
        "to ascertain whether a model is diagnosing diseases based on authentic biological lesion pathology or exploiting confounding contextual cues "
        "(such as leaf margins, laboratory illumination, or background artifacts).\n\n"
        "3. Fragility Under Sensor Noise and Optical Perturbations: Standard laboratory datasets present leaves captured under pristine indoor conditions "
        "with stable lighting and clean camera optics. In practical agricultural scouting, smartphone cameras operate under harsh field conditions: "
        "intense solar glare, deep shadows, underexposure, optical blur, dust on lenses, and sensor electronic thermal noise. Existing agricultural "
        "vision benchmarks rarely assess the degradation curve of lightweight models under controlled synthetic perturbations.\n\n"
        "4. The Laboratory-to-Field Generalization Void (Domain Shift): Models trained exclusively on curated, detached-leaf datasets (such as PlantVillage) "
        "often suffer severe performance degradation when exposed to in-situ field imagery (such as PlantDoc), where leaves appear attached to living plants "
        "against complex, cluttered backgrounds. There is a marked lack of empirical research quantifying this cross-domain performance drop for lightweight "
        "architectures and investigating strategies to establish realistic operational expectations."
    )
    r1.font.name = "Times New Roman"
    r1.font.size = Pt(12)

    # 3.2 Formal Research Questions
    h2 = doc.add_heading("3.2 Formal Research Questions", level=2)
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
        "To systematically address these research gaps, this minor project is structured around four primary research questions (RQs):\n\n"
        "• RQ1: Can modern lightweight convolutional neural network architectures—specifically MobileNetV3-Small and EfficientNet-B0—achieve "
        "competitive multi-class plant disease classification accuracy (>90%) across multiple crop species while reducing model parameter counts by "
        "over 80% compared to traditional heavyweight baselines?\n\n"
        "• RQ2: What is the exact empirical trade-off between architectural complexity, disk storage footprint, CPU forward-pass latency, and "
        "diagnostic accuracy when deploying lightweight models on standard consumer CPU hardware?\n\n"
        "• RQ3: Does Gradient-Weighted Class Activation Mapping (Grad-CAM) provide faithful, biologically coherent visual attribution that verifies "
        "the model's reliance on genuine phytopathological lesions across distinct fungal, bacterial, and viral pathologies?\n\n"
        "• RQ4: How robust are lightweight neural architectures when subjected to common real-world optical degradations (additive Gaussian sensor noise, "
        "severe overexposure, underexposure, and partial occlusion), and how severely does out-of-distribution domain shift (PlantVillage to PlantDoc) "
        "impact diagnostic reliability?"
    )
    r2.font.name = "Times New Roman"
    r2.font.size = Pt(12)

    # 3.3 Research Objectives
    h2 = doc.add_heading("3.3 Primary and Secondary Research Objectives", level=2)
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
        "The overarching aim of this research is to engineer, evaluate, interpret, and deploy a lightweight, edge-deployable deep learning "
        "system capable of high-accuracy plant disease diagnosis across multiple economic crops. This aim is realized through five concrete objectives:\n\n"
        "1. Dataset Engineering and Stratification: Clean, audit, and stratify 20,638 leaf images from the PlantVillage dataset across 15 distinct classes "
        "(spanning Bell Pepper, Potato, and Tomato), implementing stochastic geometric and chromatic augmentation to prevent overfitting and address class imbalance.\n\n"
        "2. Transfer Learning Architecture Implementation: Implement MobileNetV3-Small and EfficientNet-B0 utilizing PyTorch, leveraging ImageNet-1k "
        "pretrained representations and custom multi-layer classification heads with dropout regularization tailored for multi-class plant pathology.\n\n"
        "3. Rigorous Empirical Benchmarking: Conduct comprehensive quantitative evaluations comparing accuracy, macro/weighted precision, recall, F1-scores, "
        "confusion matrices, parameter efficiency, disk checkpoint sizes, and single-thread CPU inference latency.\n\n"
        "4. Explainability and Robustness Auditing: Integrate Grad-CAM visual heatmaps to inspect model attention on necrotic and chlorotic tissues, and "
        "systematically benchmark model resilience against synthetic Gaussian noise, lighting perturbations, and natural out-of-domain PlantDoc photography.\n\n"
        "5. Interactive Edge Web Deployment: Develop a production-ready, fully responsive Streamlit web application capable of running completely offline "
        "on CPU devices, featuring real-time image upload, dual-model switching, top-3 prediction confidence rankings, live Grad-CAM visualizations, and "
        "practical agronomic remediation advice."
    )
    r3.font.name = "Times New Roman"
    r3.font.size = Pt(12)

    # 3.4 Hypotheses
    h2 = doc.add_heading("3.4 Research Hypotheses", level=2)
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
        "Based on theoretical principles of convolutional neural networks and mobile architecture design, we formulate the following hypotheses:\n\n"
        "• Hypothesis 1 (H1): MobileNetV3-Small can achieve greater than 90% test classification accuracy on the 15-class PlantVillage benchmark "
        "while maintaining a model checkpoint footprint below 7.0 MB and requiring fewer than 10 ms CPU inference latency per image.\n\n"
        "• Hypothesis 2 (H2): EfficientNet-B0, through compound scaling, will achieve slightly superior raw classification accuracy compared to "
        "MobileNetV3-Small (approaching 94%), but will incur a substantially higher computational penalty in parameter count (>2.5×) and CPU latency (>4×).\n\n"
        "• Hypothesis 3 (H3): MobileNetV3-Small's architectural inductive biases (such as hard-swish and depthwise separable filtering) will confer "
        "superior empirical resilience under high-frequency additive Gaussian sensor noise compared to deeper compound-scaled networks.\n\n"
        "• Hypothesis 4 (H4): Visual explainability heatmaps generated via Grad-CAM will exhibit statistically significant spatial overlap with genuine "
        "pathological leaf lesions, proving that model predictions are biologically sound rather than artifact-driven."
    )
    r4.font.name = "Times New Roman"
    r4.font.size = Pt(12)

    doc.add_page_break()
    print("Chapter 3 completed.")

def add_chapter_4(doc):
    # Chapter 4 Heading
    h1 = doc.add_heading("CHAPTER 4: METHODOLOGY AND SYSTEM ARCHITECTURE", level=1)
    h1.alignment = WD_ALIGN_PARAGRAPH.LEFT
    h1.paragraph_format.space_before = Pt(12)
    h1.paragraph_format.space_after = Pt(12)
    for r in h1.runs:
        r.font.name = "Times New Roman"
        r.font.size = Pt(16)
        r.bold = True
        r.font.color.rgb = RGBColor(16, 44, 87)

    # 4.1 Overview of Proposed Framework
    h2 = doc.add_heading("4.1 Overview of the Proposed Framework", level=2)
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
        "The proposed plant disease prediction framework is designed as a modular, end-to-end deep learning system optimized for edge execution. "
        "The complete architectural workflow is structured into five cohesive operational stages: (1) Dataset Acquisition and Auditing, "
        "(2) Preprocessing and Stochastic Augmentation, (3) Lightweight Neural Network Architecture and Transfer Learning, (4) Visual Explainability "
        "and Robustness Auditing, and (5) Interactive Edge Deployment via Streamlit. Figure 4.1 depicts the high-level system architecture."
    )
    r1.font.name = "Times New Roman"
    r1.font.size = Pt(12)

    # Figure 4.1 Insert
    p_fig = doc.add_paragraph()
    p_fig.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_fig.paragraph_format.space_before = Pt(10)
    p_fig.paragraph_format.space_after = Pt(4)
    workflow_img = get_asset_path("methodology_workflow.png")
    if os.path.exists(workflow_img):
        p_fig.add_run().add_picture(workflow_img, width=Inches(6.0))

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_after = Pt(12)
    r_cap = p_cap.add_run("Figure 4.1: Complete end-to-end methodological framework for lightweight plant disease prediction and explainability.")
    r_cap.font.name = "Times New Roman"
    r_cap.font.size = Pt(10)
    r_cap.italic = True

    # 4.2 Dataset Acquisition & Curation
    h2 = doc.add_heading("4.2 Dataset Acquisition and Class-Wise Stratification", level=2)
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
        "The primary experimental dataset is sourced from the widely recognized PlantVillage corpus, curated by Hughes and Salathé [21]. "
        "To ensure high agricultural impact and focused botanical diversity, we selected all available categories spanning three economically vital "
        "horticultural crops: Bell Pepper (Capsicum annuum), Potato (Solanum tuberosum), and Tomato (Solanum lycopersicum). The extracted corpus "
        "comprises 20,638 high-resolution digital leaf images across 15 distinct pathological and physiological classes.\n\n"
        "A rigorous automated integrity audit was performed across all 20,638 files, verifying file headers, color channel integrity (all confirmed RGB, "
        "no corrupt truncated files or grayscale anomalies), and dimensions. The class distribution reflects genuine real-world agricultural conditions, "
        "manifesting an inherent imbalance: 3,221 images (15.6%) represent healthy leaf states, while 17,417 images (84.4%) represent diseased conditions. "
        "Tomato categories predominate with 16,011 images (77.6%), while Bell Pepper and Potato comprise 2,475 (12.0%) and 2,152 images (10.4%) respectively. "
        "Table 4.1 details the class-wise composition, and Figure 4.2 illustrates the class distribution."
    )
    r2.font.name = "Times New Roman"
    r2.font.size = Pt(12)

    # Table 4.1: Dataset Breakdown
    p_tbl_lbl = doc.add_paragraph()
    p_tbl_lbl.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_tbl_lbl.paragraph_format.space_before = Pt(10)
    p_tbl_lbl.paragraph_format.space_after = Pt(4)
    r_tl = p_tbl_lbl.add_run("Table 4.1: Detailed distribution and split composition of the 15-class PlantVillage dataset.")
    r_tl.font.name = "Times New Roman"
    r_tl.font.size = Pt(10)
    r_tl.bold = True

    pv_data = [
        ("Crop Species", "Pathological Category", "Total Images", "Train (70%)", "Val (15%)", "Test (15%)", "Pathogen Type"),
        ("Pepper Bell", "Bacterial Spot", "997", "698", "149", "150", "Bacterial (Xanthomonas campestris)"),
        ("Pepper Bell", "Healthy", "1,478", "1,035", "221", "222", "Healthy Physiological State"),
        ("Potato", "Early Blight", "1,000", "700", "150", "150", "Fungal (Alternaria solani)"),
        ("Potato", "Late Blight", "1,000", "700", "150", "150", "Oomycete (Phytophthora infestans)"),
        ("Potato", "Healthy", "152", "106", "23", "23", "Healthy Physiological State"),
        ("Tomato", "Bacterial Spot", "2,127", "1,489", "319", "319", "Bacterial (Xanthomonas spp.)"),
        ("Tomato", "Early Blight", "1,000", "700", "150", "150", "Fungal (Alternaria solani)"),
        ("Tomato", "Late Blight", "1,909", "1,336", "286", "287", "Oomycete (Phytophthora infestans)"),
        ("Tomato", "Leaf Mold", "952", "666", "143", "143", "Fungal (Passalora fulva)"),
        ("Tomato", "Septoria Leaf Spot", "1,771", "1,240", "265", "266", "Fungal (Septoria lycopersici)"),
        ("Tomato", "Spider Mites (Two-spotted)", "1,676", "1,173", "251", "252", "Pest / Acarid (Tetranychus urticae)"),
        ("Tomato", "Target Spot", "1,404", "983", "211", "210", "Fungal (Corynespora cassiicola)"),
        ("Tomato", "Yellow Leaf Curl Virus", "3,209", "2,246", "481", "482", "Viral (Begomovirus / Whitefly vector)"),
        ("Tomato", "Mosaic Virus", "373", "261", "56", "56", "Viral (Tobamovirus)"),
        ("Tomato", "Healthy", "1,591", "1,114", "239", "238", "Healthy Physiological State"),
        ("TOTAL", "15 Distinct Classes", "20,638", "14,447", "3,096", "3,095", "Complete Benchmark Corpus")
    ]

    t_pv = doc.add_table(rows=len(pv_data), cols=7)
    t_pv.alignment = WD_TABLE_ALIGNMENT.CENTER
    col_w_pv = [Inches(0.9), Inches(1.4), Inches(0.8), Inches(0.8), Inches(0.7), Inches(0.7), Inches(1.4)]

    for c_idx, h in enumerate(pv_data[0]):
        cell = t_pv.rows[0].cells[c_idx]
        cell.text = h
        p = cell.paragraphs[0]
        r = p.runs[0]
        r.font.name = "Times New Roman"
        r.font.size = Pt(9)
        r.bold = True
        r.font.color.rgb = RGBColor(255, 255, 255)
        set_cell_background(cell, "1E3A8A")
        set_cell_margins(cell, top=100, bottom=100, left=80, right=80)

    for r_idx, row_values in enumerate(pv_data[1:], start=1):
        row = t_pv.rows[r_idx]
        bg = "F8FAFC" if r_idx % 2 == 1 else "FFFFFF"
        if r_idx == len(pv_data) - 1:
            bg = "E2E8F0" # Darker header for total row
        for c_idx, val in enumerate(row_values):
            cell = row.cells[c_idx]
            cell.text = val
            p = cell.paragraphs[0]
            r = p.runs[0]
            r.font.name = "Times New Roman"
            r.font.size = Pt(8.5)
            if r_idx == len(pv_data) - 1:
                r.bold = True
            if c_idx in [2, 3, 4, 5]:
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            set_cell_background(cell, bg)
            set_cell_margins(cell, top=60, bottom=60, left=70, right=70)

    for row in t_pv.rows:
        for idx, w in enumerate(col_w_pv):
            row.cells[idx].width = w

    # Figure 4.2 Insert
    p_fig2 = doc.add_paragraph()
    p_fig2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_fig2.paragraph_format.space_before = Pt(12)
    p_fig2.paragraph_format.space_after = Pt(4)
    dist_img = get_asset_path("dataset_distribution_chart.png")
    if os.path.exists(dist_img):
        p_fig2.add_run().add_picture(dist_img, width=Inches(5.8))

    p_cap2 = doc.add_paragraph()
    p_cap2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap2.paragraph_format.space_after = Pt(12)
    r_cap2 = p_cap2.add_run("Figure 4.2: Class-wise distribution and healthy versus diseased proportion across the 15 categories.")
    r_cap2.font.name = "Times New Roman"
    r_cap2.font.size = Pt(10)
    r_cap2.italic = True

    # 4.3 Preprocessing and Augmentation
    h2 = doc.add_heading("4.3 Data Preprocessing and Stochastic Augmentation Pipeline", level=2)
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
        "To ensure statistical independence and completely eliminate data leakage, dataset partitioning was executed prior to any feature transformation. "
        "A stratified sampling strategy with a fixed random seed (Seed = 42) was utilized to partition the 20,638 images into 70% training (14,447 images), "
        "15% validation (3,096 images), and 15% testing (3,095 images). Stratification strictly preserved the exact per-class relative proportions "
        "across all three subsets.\n\n"
        "Input imagery was standardized to a canonical spatial resolution of 224 x 224 x 3 pixels, matching the inductive receptive field of pretrained ImageNet "
        "backbones. Pixel intensities were converted to floating-point tensors normalized to the range [0, 1] and subsequently standardized using ImageNet "
        "channel statistics:\n\n"
        "   mu = [0.485, 0.456, 0.406],   sigma = [0.229, 0.224, 0.225]\n"
        "   x_norm = (x - mu) / sigma\n\n"
        "To prevent overfitting and artificially expand the effective support of underrepresented classes (such as Potato Healthy with 106 training images "
        "and Tomato Mosaic Virus with 261 training images), a stochastic online augmentation pipeline was applied exclusively to training batches. "
        "Table 4.2 lists the augmentation operations and hyperparameter parameters."
    )
    r3.font.name = "Times New Roman"
    r3.font.size = Pt(12)

    # Table 4.2: Augmentation Specifications
    p_tbl_lbl2 = doc.add_paragraph()
    p_tbl_lbl2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_tbl_lbl2.paragraph_format.space_before = Pt(10)
    p_tbl_lbl2.paragraph_format.space_after = Pt(4)
    r_tl2 = p_tbl_lbl2.add_run("Table 4.2: Stochastic training augmentation operators and hyperparameter configurations.")
    r_tl2.font.name = "Times New Roman"
    r_tl2.font.size = Pt(10)
    r_tl2.bold = True

    aug_data = [
        ("Augmentation Operator", "Probability (p)", "Parameter Range", "Agricultural Motivation / Justification"),
        ("Random Resized Crop", "1.0", "Scale: [0.8, 1.0], Ratio: [0.75, 1.33]", "Simulates variable camera distance and partial leaf framing"),
        ("Random Horizontal Flip", "0.5", "Flip angle: 180°", "Accounts for leaf bilateral symmetry in field capture"),
        ("Random Vertical Flip", "0.5", "Flip angle: 180°", "Simulates inverted leaf orientation on pendulous branches"),
        ("Random Rotation", "0.7", "Angle theta in [-25°, +25°]", "Accommodates arbitrary smartphone capture angles by farmers"),
        ("Color Jitter (Brightness)", "0.5", "Factor in [0.8, 1.2]", "Simulates ambient solar illumination fluctuations"),
        ("Color Jitter (Contrast)", "0.5", "Factor in [0.8, 1.2]", "Mimics direct sunlight versus overcast cloud diffusion"),
        ("Color Jitter (Saturation)", "0.5", "Factor in [0.8, 1.2]", "Accounts for sensor chromatic sensitivity differences"),
        ("Channel Normalization", "1.0", "Mean: [0.485, 0.456, 0.406], Std: [0.229, 0.224, 0.225]", "Zero-centers inputs for gradient stability during backpropagation")
    ]

    t_aug = doc.add_table(rows=len(aug_data), cols=4)
    t_aug.alignment = WD_TABLE_ALIGNMENT.CENTER
    col_w_aug = [Inches(1.5), Inches(0.9), Inches(1.8), Inches(2.5)]

    for c_idx, h in enumerate(aug_data[0]):
        cell = t_aug.rows[0].cells[c_idx]
        cell.text = h
        p = cell.paragraphs[0]
        r = p.runs[0]
        r.font.name = "Times New Roman"
        r.font.size = Pt(9.5)
        r.bold = True
        r.font.color.rgb = RGBColor(255, 255, 255)
        set_cell_background(cell, "1E3A8A")
        set_cell_margins(cell, top=100, bottom=100, left=90, right=90)

    for r_idx, row_values in enumerate(aug_data[1:], start=1):
        row = t_aug.rows[r_idx]
        bg = "F8FAFC" if r_idx % 2 == 1 else "FFFFFF"
        for c_idx, val in enumerate(row_values):
            cell = row.cells[c_idx]
            cell.text = val
            p = cell.paragraphs[0]
            r = p.runs[0]
            r.font.name = "Times New Roman"
            r.font.size = Pt(9)
            set_cell_background(cell, bg)
            set_cell_margins(cell, top=60, bottom=60, left=80, right=80)

    for row in t_aug.rows:
        for idx, w in enumerate(col_w_aug):
            row.cells[idx].width = w

    # 4.4 Neural Network Architectures
    h2 = doc.add_heading("4.4 Deep Learning Model Architectures and Mathematical Formulations", level=2)
    h2.paragraph_format.space_before = Pt(14)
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
        "To establish an authoritative comparative benchmark, two state-of-the-art lightweight architectures representing distinct philosophical paradigms "
        "were implemented and trained under identical data conditions: MobileNetV3-Small (hardware-aware neural architecture search) and EfficientNet-B0 "
        "(principled compound scaling).\n\n"
        "4.4.1 MobileNetV3-Small Architecture Formulation\n"
        "MobileNetV3-Small is specifically engineered for resource-constrained mobile and embedded processors. Its backbone comprises a sequence of inverted "
        "residual bottleneck blocks enhanced with Squeeze-and-Excitation (SE) attention and hard-swish activation functions. Formally, each inverted residual "
        "block operates as follows:\n\n"
        "1. Channel Expansion (Pointwise Convolution): Expands the low-dimensional input tensor X in R^{H x W x C_in} to a higher-dimensional feature space "
        "X_exp in R^{H x W x (e * C_in)}, where e is the expansion ratio (typically 3 to 6):\n"
        "   X_exp = sigma(BatchNorm(Conv_1x1(X)))\n\n"
        "2. Spatial Filtering (Depthwise Convolution): Applies lightweight 3x3 or 5x5 depthwise convolutions to filter spatial channels independently:\n"
        "   X_dw = sigma(BatchNorm(Conv_depthwise(X_exp)))\n\n"
        "3. Channel Attention (Squeeze-and-Excitation Block): Recalibrates channel-wise feature dependencies. A global average pooling operation squeezes "
        "spatial dimensions into a 1 x 1 x C channel descriptor z, followed by two fully connected layers with reduction ratio r = 4 and hard-sigmoid activation:\n"
        "   s = sigma_hs(W_2 * ReLU(W_1 * z))\n"
        "   X_se = s (elementwise product) X_dw\n\n"
        "4. Linear Bottleneck Projection (Pointwise Convolution): Projects features back to low-dimensional output space without non-linear activation:\n"
        "   Y = BatchNorm(Conv_1x1(X_se))\n"
        "   If C_in == C_out and stride == 1, add residual shortcut: Output = X + Y; else Output = Y.\n\n"
        "5. Hard-Swish Activation: MobileNetV3 replaces standard Swish (x * sigmoid(beta * x)) with the computationally inexpensive Hard-Swish:\n"
        "   h-swish(x) = x * [max(0, min(6, x + 3)) / 6]\n"
        "This formulation completely eliminates floating-point transcendental exponential operations, reducing CPU instruction cycles significantly.\n\n"
        "4.4.2 EfficientNet-B0 Architecture Formulation\n"
        "EfficientNet-B0 utilizes the Mobile Inverted Bottleneck (MBConv) block as its core building unit, derived through multi-objective neural architecture "
        "search that optimizes the Pareto frontier between Top-1 ImageNet accuracy and floating-point operations (FLOPs). Rather than scaling layers arbitrarily, "
        "EfficientNet scales all three dimensions simultaneously according to the compound scaling rule:\n\n"
        "   Depth: d = 1.2^phi,   Width: w = 1.1^phi,   Resolution: r = 1.15^phi\n"
        "For EfficientNet-B0 (the baseline with phi = 0), the network consists of 16 MBConv blocks with swish activations, depthwise separable kernels "
        "(3x3 and 5x5), and squeeze-and-excitation ratios of 0.25, totaling 4.03 million trainable parameters.\n\n"
        "4.4.3 Custom Classification Heads\n"
        "To adapt these backbones for our 15-class plant pathology task, the default 1000-class ImageNet classification heads were severed and replaced with "
        "custom task-specific multi-layer perceptron (MLP) heads. For MobileNetV3-Small, the feature extractor yields a 576-dimensional pooled embedding, "
        "routed through: Linear(576, 256) -> Hard-Swish -> Dropout(p = 0.3) -> Linear(256, 15). For EfficientNet-B0, the 1280-dimensional pooled embedding "
        "is routed through: Dropout(p = 0.3) -> Linear(1280, 15). Dropout regularization effectively mitigates co-adaptation of features on minority classes."
    )
    r4.font.name = "Times New Roman"
    r4.font.size = Pt(12)

    # 4.5 Transfer Learning & Optimization
    h2 = doc.add_heading("4.5 Transfer Learning and Optimization Mechanics", level=2)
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
        "Training deep convolutional networks from random initialization requires millions of annotated images to avoid catastrophic overfitting. "
        "We employ transfer learning from ImageNet-1k, utilizing weights pre-trained on 1.28 million natural images. Initial layers retain generic low-level "
        "visual primitives (edges, chromatic gradients, textures), while deep bottleneck layers and custom heads are fine-tuned on plant pathology data.\n\n"
        "The objective function minimized during training is the multi-class Cross-Entropy Loss over N training samples and C = 15 classes:\n\n"
        "   L_CE = - (1 / N) * sum_{i=1}^N sum_{c=1}^C y_{i,c} * log(p_{i,c})\n\n"
        "where y_{i,c} in {0, 1} denotes ground-truth binary class membership, and p_{i,c} represents predicted softmax probability for class c:\n\n"
        "   p_{i,c} = exp(z_{i,c}) / sum_{k=1}^C exp(z_{i,k})\n\n"
        "Optimization is performed using the Adam optimizer with decoupled L2 weight decay (wd = 1e-4) to prevent weight explosion. To ensure smooth "
        "convergence into flat, generalizable loss minima, we implement a Cosine Annealing learning rate schedule:\n\n"
        "   eta_t = eta_min + 0.5 * (eta_max - eta_min) * (1 + cos(pi * t / T_max))\n\n"
        "with initial learning rate eta_max = 1e-3, eta_min = 1e-6, and total epochs T_max = 15. Table 4.3 outlines the hyperparameter configuration."
    )
    r5.font.name = "Times New Roman"
    r5.font.size = Pt(12)

    # Table 4.3: Training Hyperparameters
    p_tbl_lbl3 = doc.add_paragraph()
    p_tbl_lbl3.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_tbl_lbl3.paragraph_format.space_before = Pt(10)
    p_tbl_lbl3.paragraph_format.space_after = Pt(4)
    r_tl3 = p_tbl_lbl3.add_run("Table 4.3: Deep learning training hyperparameters and optimization configurations.")
    r_tl3.font.name = "Times New Roman"
    r_tl3.font.size = Pt(10)
    r_tl3.bold = True

    hyp_data = [
        ("Hyperparameter / Setting", "MobileNetV3-Small Value", "EfficientNet-B0 Value", "Description / Purpose"),
        ("Pretrained Source", "ImageNet-1k (V1 Weights)", "ImageNet-1k (V1 Weights)", "Provides inductive visual feature transfer"),
        ("Input Dimensions", "224 x 224 x 3", "224 x 224 x 3", "Standard canonical RGB input resolution"),
        ("Batch Size", "32", "32", "Balances stochastic gradient variance and memory residency"),
        ("Optimizer", "Adam (beta_1=0.9, beta_2=0.999)", "Adam (beta_1=0.9, beta_2=0.999)", "Adaptive first and second moment estimation"),
        ("Initial Learning Rate", "1.0 x 10^-3", "1.0 x 10^-3", "Peak learning rate for head fine-tuning"),
        ("Learning Rate Schedule", "Cosine Annealing", "Cosine Annealing", "Smooth monotonic decay to eta_min = 1e-6"),
        ("Weight Decay (L2 Reg)", "1.0 x 10^-4", "1.0 x 10^-4", "Prevents weight magnitude growth and overfitting"),
        ("Dropout Probability", "0.30", "0.30", "Feature co-adaptation prevention in classification head"),
        ("Loss Function", "Cross-Entropy Loss", "Cross-Entropy Loss", "Standard multi-class categorical cross-entropy"),
        ("Total Training Epochs", "15", "15", "Sufficient for asymptotic validation loss convergence"),
        ("Checkpoint Selection", "Highest Validation Macro-F1", "Highest Validation Macro-F1", "Ensures balanced minority-class preservation")
    ]

    t_hyp = doc.add_table(rows=len(hyp_data), cols=4)
    t_hyp.alignment = WD_TABLE_ALIGNMENT.CENTER
    col_w_hyp = [Inches(1.8), Inches(1.5), Inches(1.5), Inches(1.8)]

    for c_idx, h in enumerate(hyp_data[0]):
        cell = t_hyp.rows[0].cells[c_idx]
        cell.text = h
        p = cell.paragraphs[0]
        r = p.runs[0]
        r.font.name = "Times New Roman"
        r.font.size = Pt(9.5)
        r.bold = True
        r.font.color.rgb = RGBColor(255, 255, 255)
        set_cell_background(cell, "1E3A8A")
        set_cell_margins(cell, top=100, bottom=100, left=90, right=90)

    for r_idx, row_values in enumerate(hyp_data[1:], start=1):
        row = t_hyp.rows[r_idx]
        bg = "F8FAFC" if r_idx % 2 == 1 else "FFFFFF"
        for c_idx, val in enumerate(row_values):
            cell = row.cells[c_idx]
            cell.text = val
            p = cell.paragraphs[0]
            r = p.runs[0]
            r.font.name = "Times New Roman"
            r.font.size = Pt(9)
            set_cell_background(cell, bg)
            set_cell_margins(cell, top=60, bottom=60, left=80, right=80)

    for row in t_hyp.rows:
        for idx, w in enumerate(col_w_hyp):
            row.cells[idx].width = w

    # 4.6 Grad-CAM Explainability
    h2 = doc.add_heading("4.6 Visual Explainability Framework (Grad-CAM)", level=2)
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
        "To demystify internal model representations and verify that predictions are rooted in genuine phytopathological markers, "
        "we integrate Gradient-Weighted Class Activation Mapping (Grad-CAM) [19]. Grad-CAM computes visual heatmaps by flowing gradients of the predicted "
        "class score back to the final convolutional feature maps, which retain the richest combination of high-level semantic abstractions and spatial information.\n\n"
        "Formally, let A^k in R^{u x v} represent the k-th feature activation map of the final convolutional layer (for MobileNetV3-Small, the final layer in "
        "features[12]; for EfficientNet-B0, features[8]). Let y^c denote the unnormalized logit score for target pathology class c. The importance weight "
        "alpha_k^c capturing the relative contribution of feature map k to class c is calculated via global average pooling of gradients:\n\n"
        "   alpha_k^c = (1 / Z) * sum_{i=1}^u sum_{j=1}^v (partial y^c / partial A_{i,j}^k)\n\n"
        "where Z = u * v represents the spatial area of the feature map. Next, a weighted linear combination of all forward activation maps is computed, "
        "followed by a Rectified Linear Unit (ReLU) to isolate features with a strictly positive correlation to the target pathology:\n\n"
        "   L_{Grad-CAM}^c = ReLU( sum_k alpha_k^c * A^k )\n\n"
        "The resulting 2D saliency heatmap is normalized to [0, 1], bilinearly upsampled to match the original input image resolution (224 x 224), "
        "and overlaid using a Jet colormap (where red denotes intense diagnostic focus, yellow/green indicates moderate relevance, and blue denotes neutral background)."
    )
    r6.font.name = "Times New Roman"
    r6.font.size = Pt(12)

    # 4.7 Edge Deployment Architecture
    h2 = doc.add_heading("4.7 Edge Deployment Architecture (Streamlit and CPU Inference Engine)", level=2)
    h2.paragraph_format.space_before = Pt(14)
    h2.paragraph_format.space_after = Pt(6)
    for r in h2.runs:
        r.font.name = "Times New Roman"
        r.font.size = Pt(13)
        r.bold = True
        r.font.color.rgb = RGBColor(0, 0, 0)

    p7 = doc.add_paragraph()
    p7.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p7.paragraph_format.line_spacing = 1.5
    p7.paragraph_format.space_after = Pt(8)
    r7 = p7.add_run(
        "To validate real-world operational feasibility, the entire inference pipeline was consolidated into a single lightweight, browser-based "
        "web application developed using Streamlit (Python). The application is engineered for zero-dependency local CPU deployment:\n\n"
        "1. Dynamic Model Switching: The user can select between MobileNetV3-Small (recommended for ultra-fast edge inference) and EfficientNet-B0 "
        "(for high-precision cloud verification) via a responsive sidebar selector.\n"
        "2. PyTorch TorchScript/State-Dict Caching: Trained weights (mobilenetv3_best.pth and efficientnet_b0_best.pth) are loaded with `@st.cache_resource`, "
        "ensuring instant warm-start execution without redundant memory reallocation.\n"
        "3. Live Diagnostic Dashboard: Displays top-1 predicted condition, confidence percentage bar, and top-3 candidate rankings with probability distributions.\n"
        "4. Real-Time Explainability Engine: Dynamically computes and displays the Grad-CAM heatmap alongside the original leaf image, enabling immediate "
        "visual inspection of the identified lesion sites.\n"
        "5. Agronomic Treatment Guidance: Automatically matches predicted pathologies against a curated agronomic knowledge base, rendering biological "
        "pathogen descriptions, early symptoms, and actionable chemical and cultural remediation protocols for the farmer."
    )
    r7.font.name = "Times New Roman"
    r7.font.size = Pt(12)

    # 4.8 Evaluation Protocol
    h2 = doc.add_heading("4.8 Evaluation Protocol and Formal Performance Metrics", level=2)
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
        "To conduct an exhaustive, academically rigorous evaluation, multiple complementary quantitative metrics are calculated on the unseen held-out "
        "test set (3,095 images). Let TP_c, FP_c, FN_c, and TN_c denote True Positives, False Positives, False Negatives, and True Negatives for class c in {1, ..., C}:\n\n"
        "1. Multi-Class Overall Accuracy: Measures total correct predictions across all classes:\n"
        "   Accuracy = (sum_{c=1}^C TP_c) / N_test\n\n"
        "2. Macro-Averaged Precision: Unweighted mean of per-class precision, treating all classes with equal importance:\n"
        "   Precision_c = TP_c / (TP_c + FP_c),   Macro-Precision = (1 / C) * sum_{c=1}^C Precision_c\n\n"
        "3. Macro-Averaged Recall (Sensitivity): Unweighted mean of per-class recall, measuring disease detection completeness:\n"
        "   Recall_c = TP_c / (TP_c + FN_c),   Macro-Recall = (1 / C) * sum_{c=1}^C Recall_c\n\n"
        "4. Macro-Averaged F1-Score: Harmonic mean of Macro-Precision and Macro-Recall, crucial for imbalanced evaluations:\n"
        "   Macro-F1 = 2 * (Macro-Precision * Macro-Recall) / (Macro-Precision + Macro-Recall)\n\n"
        "5. Edge Latency and Memory Profiling: Evaluated on an unaccelerated single-core CPU over 100 consecutive warm forward-passes, reporting mean latency "
        "(ms), standard deviation, and throughput in Frames Per Second (FPS = 1000 / Latency_ms).\n\n"
        "6. Perturbation Robustness Index: Evaluates relative accuracy retention under synthetic additive Gaussian noise, overexposure, and occlusion:\n"
        "   Degradation (%) = [(Accuracy_perturbed - Accuracy_clean) / Accuracy_clean] * 100"
    )
    r8.font.name = "Times New Roman"
    r8.font.size = Pt(12)

    doc.add_page_break()
    print("Chapter 4 completed.")
