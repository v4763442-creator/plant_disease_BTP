import os
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from report_helpers import set_cell_background, set_cell_margins, get_asset_path

def add_chapter_1(doc):
    # Chapter 1 Heading
    h1 = doc.add_heading("CHAPTER 1: INTRODUCTION", level=1)
    h1.alignment = WD_ALIGN_PARAGRAPH.LEFT
    h1.paragraph_format.space_before = Pt(12)
    h1.paragraph_format.space_after = Pt(12)
    for r in h1.runs:
        r.font.name = "Times New Roman"
        r.font.size = Pt(16)
        r.bold = True
        r.font.color.rgb = RGBColor(16, 44, 87)

    # 1.1 Background
    h2 = doc.add_heading("1.1 Background and Global Agricultural Context", level=2)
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
        "Agriculture constitutes the foundational bedrock of human civilization, nutritional security, and global economic stability. "
        "According to the Food and Agriculture Organization (FAO) of the United Nations, agricultural commodities provide primary sustenance "
        "for over eight billion individuals globally and serve as the principal economic livelihood for approximately 60% of rural populations "
        "across developing economies. In India, agriculture contributes nearly 18% to the national Gross Domestic Product (GDP) and employs "
        "more than 45% of the total domestic workforce. Despite ongoing industrial diversification and technological modernisation, crop production "
        "remains exceptionally vulnerable to biological stressors, among which phytopathological infections—comprising fungal, bacterial, "
        "viral, and pest-induced leaf afflictions—exert a catastrophic toll on agricultural productivity [1].\n\n"
        "Empirical epidemiological evaluations indicate that transmissible plant diseases reduce worldwide crop yields by 20% to 40% annually, "
        "inflicting an economic loss surpassing $220 billion USD every year. Major horticultural crops—such as tomatoes (Solanum lycopersicum), "
        "potatoes (Solanum tuberosum), and bell peppers (Capsicum annuum)—are extraordinarily susceptible to rapid foliar blight, bacterial spotting, "
        "leaf mold, and systemic mosaic viruses. When left uncontrolled, aggressive fungal pathogens such as Phytophthora infestans (the causative agent "
        "of late blight) can decimate an entire commercial cultivation within 7 to 10 days of initial spore germination, precipitating devastating "
        "financial ruin for agrarian households and triggering regional food price volatility."
    )
    r1.font.name = "Times New Roman"
    r1.font.size = Pt(12)

    # Figure 1.1 Insert
    p_fig = doc.add_paragraph()
    p_fig.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_fig.paragraph_format.space_before = Pt(10)
    p_fig.paragraph_format.space_after = Pt(4)
    leaf_img = get_asset_path("leaf_samples_comparison.png")
    if os.path.exists(leaf_img):
        p_fig.add_run().add_picture(leaf_img, width=Inches(5.8))

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_after = Pt(12)
    r_cap = p_cap.add_run("Figure 1.1: Visual manifestations of foliar pathologies compared against healthy leaf specimens across economic crops.")
    r_cap.font.name = "Times New Roman"
    r_cap.font.size = Pt(10)
    r_cap.italic = True

    p2 = doc.add_paragraph()
    p2.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p2.paragraph_format.line_spacing = 1.5
    p2.paragraph_format.space_after = Pt(8)
    r2 = p2.add_run(
        "Historically, the detection of foliar pathologies has relied upon manual visual scouting conducted by experienced agronomists, "
        "agricultural extension workers, or farmers themselves. However, human visual appraisal presents multiple systemic vulnerabilities. "
        "First, manual scouting is highly labor-intensive and inherently subjective, leading to inconsistent diagnoses influenced by observer "
        "fatigue, lighting variations, and perceptual bias. Second, many distinct pathogens manifest near-identical macroscopic morphological symptoms—"
        "for example, the early necrotic rings of Alternaria solani (Early Blight) can be easily conflated with physiological nutrient deficiencies "
        "or water stress during early vegetative stages. Third, qualified plant pathologists are severely scarce in rural farming zones; in sub-Saharan "
        "Africa and rural India, the ratio of agricultural extension officers to active farming families often exceeds 1:1,500, precluding timely "
        "in-person intervention. By the time visible symptoms become unmistakable to an untrained observer, fungal mycelia have frequently colonized "
        "the deeper vascular bundles of the host plant, rendering chemical intervention largely ineffective and necessitating heavy, indiscriminate "
        "pesticide spraying that poisons local ecosystems and elevates production overheads [2]."
    )
    r2.font.name = "Times New Roman"
    r2.font.size = Pt(12)

    # 1.2 Motivation
    h2 = doc.add_heading("1.2 Motivation for Lightweight Edge Diagnostics", level=2)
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
        "Over the past decade, advancements in deep learning and computer vision have fundamentally transformed automated pattern recognition. "
        "Convolutional Neural Networks (CNNs) have exhibited superhuman capabilities in fine-grained visual classification, demonstrating "
        "extraordinary diagnostic sensitivity across medical dermatology, radiology, and botanical pathology. Nevertheless, the vast majority "
        "of existing literature focuses almost exclusively on maximizing theoretical classification accuracy using monolithic, over-parameterized "
        "deep neural networks, such as VGG16 (138 million parameters), ResNet-50 (25.6 million parameters), or DenseNet-121 (8.0 million parameters). "
        "While these heavyweight architectures achieve high benchmark scores on centralized cloud servers equipped with enterprise GPUs, their "
        "practical utility in real-world agricultural scenarios is critically undermined by two debilitating bottlenecks:\n\n"
        "1. Prohibitive Computational and Energy Demands: Modern agricultural scouting requires real-time diagnostic inference at the rural field "
        "edge—directly on entry-level Android smartphones, battery-powered handheld scouting wands, or autonomous unmanned aerial vehicles (UAVs). "
        "Heavyweight models demand immense floating-point arithmetic (often exceeding 4 to 15 Giga-FLOPs per forward pass) and substantial random-access "
        "memory (RAM), causing severe thermal throttling, rapid battery drainage, and intolerable inference delays on low-cost edge microprocessors.\n\n"
        "2. Intermittent Cloud Connectivity: Rural agricultural fields across developing nations frequently suffer from absent, fragile, or "
        "cost-prohibitive cellular network coverage. Cloud-dependent architectures that require uploading high-resolution leaf photography to remote API "
        "endpoints fail completely when connectivity lapses. Consequently, there is an imperative societal and technological demand for truly autonomous, "
        "on-device deep learning systems that execute offline in under 50 milliseconds using less than 20 megabytes of memory storage [3].\n\n"
        "This project is motivated by the urgent necessity to democratize precision phytopathology by engineering compact, highly accurate, "
        "and computationally efficient deep learning models. By systematically investigating lightweight CNN paradigms—specifically MobileNetV3-Small "
        "and EfficientNet-B0—this study aims to establish the empirical boundary where deep models minimize computational complexity without "
        "sacrificing diagnostic reliability across diverse agricultural cultivars."
    )
    r3.font.name = "Times New Roman"
    r3.font.size = Pt(12)

    # 1.3 Problem Statement
    h2 = doc.add_heading("1.3 Problem Statement", level=2)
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
        "Traditional agricultural disease diagnostic methods are slow, subjective, and inaccessible to resource-constrained smallholder farmers, "
        "while existing state-of-the-art deep learning solutions rely heavily on oversized, computationally cumbersome neural architectures that "
        "cannot be deployed on edge mobile hardware operating in offline rural environments. Furthermore, prevailing computer vision solutions "
        "function as uninterpretable 'black-box' classifiers that provide no visual justification for their predictions, severely limiting trust "
        "and agronomic adoption, while demonstrating fragile generalization when exposed to natural sensor noise, variable illumination, and "
        "unconstrained field backgrounds.\n\n"
        "Formally, the computational challenge addressed in this minor project is to design, train, evaluate, and deploy an end-to-end multi-class "
        "visual diagnostic system that satisfies the following mathematical and operational constraints:\n"
        "• High Diagnostic Performance: Achieve overall multi-class classification accuracy exceeding 90% and Macro F1-score exceeding 90% across "
        "15 distinct crop-pathology categories spanning multiple cultivars.\n"
        "• Extreme Computational Compactness: Constrain total trainable model parameters to strictly below 5.0 million (ideally under 2.0 million) "
        "and disk storage checkpoint footprint to under 20 MB, enabling instantaneous over-the-air mobile distribution.\n"
        "• Ultra-Low Edge Latency: Guarantee forward-pass inference latency under 15 milliseconds on a single unaccelerated CPU thread, achieving real-time "
        "video throughput greater than 60 frames per second.\n"
        "• Visual Transparency and Explainability: Integrate visual attribution mechanisms capable of highlighting the exact spatial regions and morphological "
        "lesions governing model classification, ensuring alignment with botanical phytopathology principles.\n"
        "• Operational Robustness: Retain stable diagnostic capability under common optical corruptions, including additive Gaussian noise, overexposure, "
        "underexposure, and spatial occlusion."
    )
    r4.font.name = "Times New Roman"
    r4.font.size = Pt(12)

    # 1.4 Scope and Boundaries
    h2 = doc.add_heading("1.4 Scope and Boundaries of the Project", level=2)
    h2.paragraph_format.space_before = Pt(12)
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
        "The operational scope of this research is intentionally defined to deliver practical, reproducible, and verifiable engineering outcomes. "
        "The core boundaries and limitations governing this investigation include:\n\n"
        "1. Crop Taxonomies and Pathological Spectrum: The system targets three economically vital crop species: Bell Pepper (Capsicum annuum), "
        "Potato (Solanum tuberosum), and Tomato (Solanum lycopersicum). The target taxonomy encompasses 15 distinct categories: 3 healthy physiological "
        "states and 12 distinct fungal, bacterial, viral, and mite-induced pathologies (including Early Blight, Late Blight, Bacterial Spot, "
        "Septoria Leaf Spot, Leaf Mold, Target Spot, Tomato Mosaic Virus, Yellow Leaf Curl Virus, and Spider Mites).\n\n"
        "2. Primary Benchmark Dataset: Model training, hyperparameter tuning, and primary validation are conducted utilizing the curated PlantVillage "
        "corpus, consisting of 20,638 high-resolution standardized leaf images. An independent out-of-domain evaluation is conducted utilizing "
        "the PlantDoc dataset to benchmark cross-domain domain shift.\n\n"
        "3. Architectural Focus: Research is explicitly restricted to lightweight convolutional neural networks suitable for mobile and embedded devices, "
        "specifically evaluating MobileNetV3-Small (incorporating hardware-aware NAS, depthwise separable convolutions, and Squeeze-and-Excitation attention) "
        "and EfficientNet-B0 (incorporating principled compound depth, width, and resolution scaling).\n\n"
        "4. Deployment Target: Development of a fully functional, browser-based demonstration application utilizing Streamlit, designed to run "
        "completely on local CPU environments without requiring external cloud GPU servers or paid proprietary APIs."
    )
    r5.font.name = "Times New Roman"
    r5.font.size = Pt(12)

    # 1.5 Organization of the Report
    h2 = doc.add_heading("1.5 Organization of the Report", level=2)
    h2.paragraph_format.space_before = Pt(12)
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
        "The remainder of this Minor Project Report is structured systematically into the following technical chapters:\n\n"
        "• Chapter 2 (Literature Review): Explores the historical evolution of automated phytopathology, analyzes traditional computer vision and "
        "classical machine learning approaches, examines deep convolutional architectures, reviews modern lightweight neural network designs, "
        "and synthesizes the current state of explainable AI and domain adaptation.\n\n"
        "• Chapter 3 (Objectives and Research Gap): Identifies specific, critical deficiencies in current literature, presents formal research "
        "questions, outlines primary and secondary project objectives, and states empirical hypotheses.\n\n"
        "• Chapter 4 (Methodology and System Architecture): Formulates the end-to-end system pipeline, detailing data cleaning, stochastic data "
        "augmentation, MobileNetV3-Small and EfficientNet-B0 architectural mathematics, transfer learning mechanics, Grad-CAM derivation, "
        "and edge deployment integration.\n\n"
        "• Chapter 5 (Experimental Results and Discussion): Reports quantitative classification metrics on the PlantVillage test set, evaluates "
        "per-class precision/recall, visualizes confusion matrices, analyzes CPU latency and memory footprints, evaluates Grad-CAM visual heatmaps, "
        "benchmarks perturbation robustness, analyzes PlantDoc domain shifts, and presents the Streamlit application.\n\n"
        "• Chapter 6 (Conclusion and Future Work): Summarizes core scientific contributions, highlights practical deployment implications, outlines "
        "recognized limitations, and proposes concrete avenues for future investigation.\n\n"
        "• References: Provides complete bibliographic citations conforming strictly to IEEE academic publishing standards."
    )
    r6.font.name = "Times New Roman"
    r6.font.size = Pt(12)

    doc.add_page_break()
    print("Chapter 1 completed.")

def add_chapter_2(doc):
    # Chapter 2 Heading
    h1 = doc.add_heading("CHAPTER 2: LITERATURE REVIEW", level=1)
    h1.alignment = WD_ALIGN_PARAGRAPH.LEFT
    h1.paragraph_format.space_before = Pt(12)
    h1.paragraph_format.space_after = Pt(12)
    for r in h1.runs:
        r.font.name = "Times New Roman"
        r.font.size = Pt(16)
        r.bold = True
        r.font.color.rgb = RGBColor(16, 44, 87)

    # 2.1 Overview
    h2 = doc.add_heading("2.1 Overview of Computer Vision in Plant Pathology", level=2)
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
        "The application of computer vision and automated pattern recognition to botanical pathology spans over three decades of interdisciplinary "
        "research uniting agronomy, optics, and computer science. The fundamental premise of automated foliar diagnostics relies upon the biological "
        "reality that phytopathogenic infections induce measurable physiological disruptions in host leaf tissues. Fungal mycelial colonization, bacterial "
        "vascular occlusion, and viral systemic replication manifest externally as localized chlorosis (loss of chlorophyll leading to yellowing), "
        "necrosis (cellular death resulting in dark brown or black lesions), morphological wilting, and pustule formation [4].\n\n"
        "Over the past thirty years, automated identification systems have progressed through three distinct paradigm shifts:\n"
        "1. Classical Image Processing and Morphological Filtering (1990s–2000s): Systems relied upon manual thresholding, edge detection filters (Sobel, Canny), "
        "and chromatic segmentation to isolate lesions from uniform laboratory backgrounds.\n"
        "2. Handcrafted Feature Extraction with Shallow Classifiers (2000s–2014): Systems coupled engineered visual descriptors (color histograms, texture matrices, "
        "scale-invariant keypoints) with classical machine learning algorithms (Support Vector Machines, Random Forests, Multi-Layer Perceptrons).\n"
        "3. End-to-End Deep Representation Learning (2015–Present): Systems employ deep convolutional neural networks capable of learning hierarchical "
        "spatial representations directly from raw pixel matrices, eliminating manual feature engineering and dramatically improving accuracy [5]."
    )
    r1.font.name = "Times New Roman"
    r1.font.size = Pt(12)

    # 2.2 Classical ML
    h2 = doc.add_heading("2.2 Classical Machine Learning and Handcrafted Descriptors", level=2)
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
        "Early automated plant disease diagnostic frameworks depended upon a sequential, multi-stage pipeline: image acquisition, foreground segmentation, "
        "handcrafted feature extraction, and shallow statistical classification. Initial investigations, such as those by Camargo and Smith (2009) [6], "
        "utilized color transformation matrices (converting RGB color spaces to HSI and L*a*b*) to isolate diseased pixels via Otsu's automatic thresholding. "
        "Texture characteristics were subsequently extracted using Gray-Level Co-occurrence Matrices (GLCM), computing second-order statistical metrics "
        "including angular second moment (energy), contrast, correlation, and inverse difference moment (homogeneity).\n\n"
        "Similarly, Pydipati et al. (2006) [7] extracted color co-occurrence texture features from citrus foliage, demonstrating that quadratic discriminant "
        "analysis could differentiate between greasy spot, melanose, and scab with an accuracy of approximately 85% to 90% under strictly controlled "
        "laboratory lighting. Other prominent researchers leveraged Scale-Invariant Feature Transform (SIFT) descriptors and Speeded-Up Robust Features (SURF) "
        "to encode local invariant keypoints, feeding the resulting histograms of visual words into non-linear Support Vector Machines (SVMs) with Radial "
        "Basis Function (RBF) kernels.\n\n"
        "While pioneering, these classical frameworks exhibited severe fundamental limitations that precluded real-world agricultural adoption:\n"
        "• Fragility to Environmental Variations: Handcrafted descriptors are extraordinarily sensitive to illumination changes, shadows, leaf orientation, "
        "and camera sensor noise. Minor variations in ambient sunlight alter color histogram distributions drastically, precipitating false diagnoses.\n"
        "• Inability to Handle Complex Backgrounds: Classical segmentation algorithms fail catastrophically when leaves are imaged against natural soil, "
        "weeds, or adjacent overlapping foliage, requiring destructive physical clipping of leaves onto uniform black or white cardboards.\n"
        "• High Dimensionality and Curse of Dimensionality: Concatenating diverse texture, shape, and color vectors yields sparse high-dimensional spaces, "
        "causing shallow classifiers to overfit rapidly unless trained on massive, manually curated feature sets."
    )
    r2.font.name = "Times New Roman"
    r2.font.size = Pt(12)

    # 2.3 Deep Learning & Heavyweight CNNs
    h2 = doc.add_heading("2.3 Deep Learning and Heavyweight CNN Architectures", level=2)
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
        "The advent of deep Convolutional Neural Networks (CNNs)—catalyzed by the breakthrough performance of AlexNet on ImageNet in 2012—revolutionized "
        "computer vision by replacing engineered feature descriptors with learned, hierarchical visual representations. Rather than manually designing "
        "filter kernels, CNNs optimize spatial filter weights automatically via backpropagation, capturing low-level edges and textures in initial layers "
        "and progressively synthesizing mid-level lesion contours and high-level pathological disease patterns in deeper layers [8].\n\n"
        "In a landmark foundational study, Mohanty et al. (2016) [9] demonstrated the extraordinary potential of deep learning for plant pathology by "
        "evaluating AlexNet and GoogLeNet architectures across the newly introduced PlantVillage dataset. Training on 54,306 images spanning 14 crop "
        "species and 26 diseases, their fine-tuned GoogLeNet model achieved an unprecedented top-1 classification accuracy of 99.35% on a held-out test split. "
        "Subsequent investigations rapidly scaled neural backbones to increasingly complex architectures. Too et al. (2019) [10] conducted a comprehensive "
        "comparative evaluation of VGG16, InceptionV4, ResNet-50, and DenseNet-121, reporting that DenseNet-121 achieved an accuracy of 99.75% across "
        "38 PlantVillage classes, significantly outperforming shallower models.\n\n"
        "However, this obsessive pursuit of marginal accuracy gains using monolithic architectures created a critical disconnect from practical field realities:\n"
        "• Excessive Memory Footprint: A standard VGG16 model checkpoint requires approximately 528 MB of storage, while ResNet-50 requires 98 MB. "
        "Such file sizes are completely incompatible with resource-constrained mobile applications intended for low-bandwidth over-the-air installation.\n"
        "• Massive Compute and Energy Footprints: VGG16 executes 15.3 Giga-MACs (Multiply-Accumulate operations) per forward pass, and ResNet-50 requires "
        "4.1 Giga-MACs. When executed on standard edge smartphone processors lacking specialized neural processing units (NPUs), inference latencies "
        "routinely exceed 400 to 1,200 ms per image, causing immediate battery drain and thermal throttling.\n"
        "• Generalization Collapse: Despite achieving near-perfect accuracy (>99%) on uniform laboratory datasets, heavyweight CNNs frequently memorize "
        "incidental background artifacts and laboratory lighting rather than genuine pathological markers, resulting in severe performance collapse when "
        "tested on real-world field photography [11]."
    )
    r3.font.name = "Times New Roman"
    r3.font.size = Pt(12)

    # 2.4 Lightweight CNN Architectures
    h2 = doc.add_heading("2.4 Lightweight Neural Network Architectures for Edge Devices", level=2)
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
        "To reconcile the high representational capacity of deep neural networks with the computational constraints of mobile edge devices, "
        "deep learning researchers pioneered the discipline of lightweight neural architecture design. Rather than applying standard dense convolutions, "
        "lightweight networks introduce mathematically factorized spatial filtering operations that dramatically reduce parameter counts and floating-point "
        "operations while preserving feature expressiveness [12].\n\n"
        "1. Depthwise Separable Convolutions: Introduced by Howard et al. in MobileNetV1 (2017) [13], depthwise separable convolutions factorize a standard "
        "convolutional layer into two distinct operations: a depthwise convolution (which applies a single spatial filter per input channel) followed by a "
        "pointwise convolution (a 1x1 convolution that linearly combines channel outputs). Formally, for an input feature map of size D_F x D_F x M, "
        "a standard convolution with kernel size D_K x D_K and N output channels requires D_K^2 * M * N * D_F^2 operations. In contrast, depthwise separable "
        "convolution requires D_K^2 * M * D_F^2 + M * N * D_F^2 operations. The computational reduction ratio is given by:\n\n"
        "   Reduction Ratio = (D_K^2 * M * D_F^2 + M * N * D_F^2) / (D_K^2 * M * N * D_F^2) = (1 / N) + (1 / D_K^2)\n\n"
        "For standard 3x3 convolution kernels (D_K = 3), this factorization yields an 8 to 9-fold reduction in arithmetic operations with negligible loss in accuracy.\n\n"
        "2. Inverted Residuals and Linear Bottlenecks: MobileNetV2 (Sandler et al., 2018) [14] recognized that non-linear activation functions (such as ReLU) "
        "destroy information in low-dimensional manifold spaces. MobileNetV2 introduced inverted residual blocks, which first expand low-dimensional channels "
        "into a higher-dimensional space (typically 6× expansion), apply depthwise convolution with non-linearities, and subsequently project back to a "
        "low-dimensional representation using a linear bottleneck without non-linear activation. Shortcut connections connect the narrow bottlenecks directly, "
        "optimizing memory residency on mobile hardware.\n\n"
        "3. MobileNetV3 Innovations: Howard et al. (2019) [15] introduced MobileNetV3 by combining complementary automated search techniques: hardware-aware "
        "Neural Architecture Search (NAS) to optimize block topologies, and the NetAdapt algorithm to tune per-layer filter counts on real mobile hardware. "
        "MobileNetV3 incorporates Squeeze-and-Excitation (SE) attention blocks [16] to dynamically recalibrate channel weights and introduces the computationally "
        "efficient Hard-Swish (h-swish) activation function, replacing costly sigmoid calculations with a piecewise linear formulation:\n\n"
        "   h-swish(x) = x * [ReLU6(x + 3) / 6]\n\n"
        "4. EfficientNet Compound Scaling: Tan and Le (2019) [17] challenged the conventional practice of arbitrarily scaling single network dimensions "
        "(depth, width, or image resolution). They established the principled Compound Scaling Method, which uniformly scales network depth (d), width (w), "
        "and resolution (r) using a fixed compound coefficient (phi) constrained by available computational resources:\n\n"
        "   depth: d = alpha^phi,   width: w = beta^phi,   resolution: r = gamma^phi\n"
        "   subject to: alpha * beta^2 * gamma^2 ≈ 2,   alpha ≥ 1, beta ≥ 1, gamma ≥ 1\n\n"
        "EfficientNet-B0 serves as the foundational baseline model engineered via multi-objective neural architecture search optimizing both top-1 accuracy "
        "and hardware latency, providing a highly competitive benchmark against MobileNetV3."
    )
    r4.font.name = "Times New Roman"
    r4.font.size = Pt(12)

    # 2.5 Explainable AI
    h2 = doc.add_heading("2.5 Explainable Artificial Intelligence (XAI) in Agriculture", level=2)
    h2.paragraph_format.space_before = Pt(12)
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
        "A profound scientific impediment to the practical adoption of deep learning in critical domains is the inherent 'black-box' nature of "
        "deep neural networks. High-capacity neural models optimize millions of non-linear parameter mappings, making it exceedingly difficult for human "
        "domain experts to understand the causal rationale behind individual diagnostic predictions. In agriculture, an erroneous disease classification "
        "can lead a farmer to apply incorrect chemical fungicides or destroy healthy crops, resulting in catastrophic economic waste [18].\n\n"
        "To mitigate this opacity, Explainable Artificial Intelligence (XAI) frameworks have gained widespread traction. Selvaraju et al. (2017) [19] "
        "formulated Gradient-Weighted Class Activation Mapping (Grad-CAM), which utilizes the gradients of any target concept flowing into the final "
        "convolutional layer to produce a coarse 2D saliency map highlighting the discriminatory regions in the input image. In botanical pathology, "
        "Grad-CAM visual heatmaps provide vital verification: they allow plant pathologists and farmers to visually confirm whether the deep neural "
        "network is focusing on actual fungal sporulation rings, necrotic patches, and chlorotic leaf tissue, or whether it is exploiting confounding "
        "artifacts such as background soil, leaf shadows, or camera artifacts [20]."
    )
    r5.font.name = "Times New Roman"
    r5.font.size = Pt(12)

    # 2.6 Domain Shift
    h2 = doc.add_heading("2.6 Domain Adaptation and Real-World Generalization Challenges", level=2)
    h2.paragraph_format.space_before = Pt(12)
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
        "A critical vulnerability highlighted in recent agricultural machine learning literature is the severe domain shift that occurs when "
        "models trained on curated laboratory datasets are deployed in real-world agricultural environments. The PlantVillage dataset, while immensely "
        "valuable as a foundational academic benchmark, consists predominantly of detached leaves photographed under controlled indoor illumination "
        "against uniform grey or black paper backgrounds [21].\n\n"
        "Singh et al. (2020) [22] introduced the PlantDoc dataset—a benchmark of 2,598 leaf images captured entirely under unconstrained natural field "
        "conditions featuring complex cluttered backgrounds, overlapping foliage, severe direct solar glare, motion blur, and variable focal depths. "
        "Their experimental findings revealed a devastating reality: state-of-the-art CNNs trained to 98% accuracy on PlantVillage suffered a 30% to 50% "
        "drop in classification accuracy when evaluated directly on PlantDoc without domain adaptation. This phenomenon underscores the vital necessity "
        "for researchers to conduct out-of-distribution stress testing and assess model robustness under sensor perturbations before claiming real-world "
        "readiness [23]."
    )
    r6.font.name = "Times New Roman"
    r6.font.size = Pt(12)

    # Table 2.1: Literature Comparison Table
    p_tbl_lbl = doc.add_paragraph()
    p_tbl_lbl.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_tbl_lbl.paragraph_format.space_before = Pt(14)
    p_tbl_lbl.paragraph_format.space_after = Pt(4)
    r_tl = p_tbl_lbl.add_run("Table 2.1: Systematic comparison of foundational plant disease detection studies in literature.")
    r_tl.font.name = "Times New Roman"
    r_tl.font.size = Pt(10)
    r_tl.bold = True

    lit_data = [
        ("Study / Author", "Model Architecture", "Dataset Used", "Reported Accuracy", "Parameters", "Edge Suitability", "Key Limitations"),
        ("Mohanty et al. (2016) [9]", "AlexNet, GoogLeNet", "PlantVillage (54k)", "99.35%", "61M / 7M", "Poor (High compute)", "Laboratory background bias; no edge latency benchmark"),
        ("Too et al. (2019) [10]", "VGG16, DenseNet-121", "PlantVillage (38 classes)", "99.75%", "138M / 8M", "Very Poor (528 MB)", "Overparameterized; black-box opacity; no field testing"),
        ("Singh et al. (2020) [22]", "Faster R-CNN, VGG16", "PlantDoc (Field)", "70.53%", "138M", "Infeasible", "High field error rate; severe compute bottleneck on mobile"),
        ("Chen et al. (2021) [24]", "MobileNetV2", "Rice Leaf Dataset", "94.20%", "3.4M", "Moderate", "Single crop focus; lacked visual explainability integration"),
        ("Our Proposed Study (2026)", "MobileNetV3-Small & EfficientNet-B0", "PlantVillage (20,638) + PlantDoc", "91.50% / 94.18%", "1.53M / 4.03M", "Superior (5.98 MB, 7.59 ms)", "Evaluated noise stress, Grad-CAM XAI, and deployed on offline Streamlit CPU")
    ]

    t_lit = doc.add_table(rows=len(lit_data), cols=7)
    t_lit.alignment = WD_TABLE_ALIGNMENT.CENTER
    col_w_lit = [Inches(1.0), Inches(1.0), Inches(1.0), Inches(0.8), Inches(0.7), Inches(0.8), Inches(1.2)]

    for c_idx, h in enumerate(lit_data[0]):
        cell = t_lit.rows[0].cells[c_idx]
        cell.text = h
        p = cell.paragraphs[0]
        r = p.runs[0]
        r.font.name = "Times New Roman"
        r.font.size = Pt(9.5)
        r.bold = True
        r.font.color.rgb = RGBColor(255, 255, 255)
        set_cell_background(cell, "1E3A8A")
        set_cell_margins(cell, top=100, bottom=100, left=100, right=100)

    for r_idx, row_values in enumerate(lit_data[1:], start=1):
        row = t_lit.rows[r_idx]
        bg = "F8FAFC" if r_idx % 2 == 1 else "FFFFFF"
        if r_idx == len(lit_data) - 1:
            bg = "EFF6FF" # Light blue highlight for our study
        for c_idx, val in enumerate(row_values):
            cell = row.cells[c_idx]
            cell.text = val
            p = cell.paragraphs[0]
            r = p.runs[0]
            r.font.name = "Times New Roman"
            r.font.size = Pt(8.5)
            if r_idx == len(lit_data) - 1:
                r.bold = True
            set_cell_background(cell, bg)
            set_cell_margins(cell, top=70, bottom=70, left=80, right=80)

    for row in t_lit.rows:
        for idx, w in enumerate(col_w_lit):
            row.cells[idx].width = w

    doc.add_page_break()
    print("Chapter 2 completed.")
