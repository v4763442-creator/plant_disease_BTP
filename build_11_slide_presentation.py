import os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE

# ==============================================================================
# COLOR PALETTE (Academic Botanical Theme)
# ==============================================================================
C_DARK_GREEN = RGBColor(0x1B, 0x43, 0x32)   # #1B4332 Deep DTU / Academic Forest
C_FOREST     = RGBColor(0x2D, 0x6A, 0x4F)   # #2D6A4F Secondary Headers / Accents
C_BOTANICAL  = RGBColor(0x40, 0x91, 0x6C)   # #40916C Borders / Badges
C_LIGHT_BG   = RGBColor(0xF4, 0xF9, 0xF4)   # #F4F9F4 Very light botanical tint
C_CARD_BG    = RGBColor(0xFA, 0xFC, 0xFA)   # #FAFCFA Card background
C_CHARCOAL   = RGBColor(0x2B, 0x2D, 0x42)   # #2B2D42 High contrast body text
C_MUTED      = RGBColor(0x55, 0x55, 0x55)   # #555555 Secondary text
C_WHITE      = RGBColor(0xFF, 0xFF, 0xFF)   # #FFFFFF Crisp white cards
C_GOLD       = RGBColor(0xB0, 0x89, 0x2E)   # #B0892E Accent gold for winner highlights
C_TINT_GREEN = RGBColor(0xEE, 0xF7, 0xEE)   # Subtle green fill for winning table rows

ASSETS_DIR = r"D:\archive\plant-disease-prediction\assets"

def create_presentation():
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.500)
    blank_layout = prs.slide_layouts[6]

    def add_header_footer(slide, category, title, slide_num):
        # Top banner stripe
        stripe = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.12))
        stripe.fill.solid()
        stripe.fill.fore_color.rgb = C_DARK_GREEN
        stripe.line.fill.background()

        # Header Title box
        hdr_box = slide.shapes.add_textbox(Inches(0.8), Inches(0.28), Inches(11.733), Inches(0.85))
        tf = hdr_box.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0

        p_cat = tf.paragraphs[0]
        p_cat.text = category.upper()
        p_cat.font.name = "Georgia"
        p_cat.font.size = Pt(10)
        p_cat.font.bold = True
        p_cat.font.color.rgb = C_BOTANICAL

        p_title = tf.add_paragraph()
        p_title.text = title
        p_title.font.name = "Georgia"
        p_title.font.size = Pt(19)
        p_title.font.bold = True
        p_title.font.color.rgb = C_DARK_GREEN

        # Footer divider line
        f_line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.8), Inches(7.00), Inches(11.733), Inches(0.02))
        f_line.fill.solid()
        f_line.fill.fore_color.rgb = C_BOTANICAL
        f_line.line.fill.background()

        # Footer text
        f_box = slide.shapes.add_textbox(Inches(0.8), Inches(7.05), Inches(11.733), Inches(0.35))
        ftf = f_box.text_frame
        ftf.word_wrap = True
        ftf.margin_left = ftf.margin_top = ftf.margin_right = ftf.margin_bottom = 0
        pf = ftf.paragraphs[0]
        pf.text = "Delhi Technological University (DTU) | Department of Computer Science & Engineering | B.Tech Minor Project CO-401"
        pf.font.name = "Calibri"
        pf.font.size = Pt(9.5)
        pf.font.color.rgb = C_MUTED

        # Slide Number
        p_num = slide.shapes.add_textbox(Inches(11.5), Inches(7.05), Inches(1.0), Inches(0.35))
        pntf = p_num.text_frame
        pn = pntf.paragraphs[0]
        pn.text = f"{slide_num} / 11"
        pn.alignment = PP_ALIGN.RIGHT
        pn.font.name = "Calibri"
        pn.font.size = Pt(9.5)
        pn.font.bold = True
        pn.font.color.rgb = C_FOREST

    def create_card(slide, left, top, width, height, title=None, bg_color=C_WHITE, border_color=C_BOTANICAL):
        card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
        card.fill.solid()
        card.fill.fore_color.rgb = bg_color
        card.line.color.rgb = border_color
        card.line.width = Pt(1.4)
        if title:
            tb = slide.shapes.add_textbox(left + Inches(0.2), top + Inches(0.14), width - Inches(0.4), Inches(0.40))
            tf = tb.text_frame
            tf.word_wrap = True
            tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0
            p = tf.paragraphs[0]
            p.text = title
            p.font.name = "Georgia"
            p.font.size = Pt(12)
            p.font.bold = True
            p.font.color.rgb = C_FOREST
        return card

    def add_bullet(tf, lead, body, pt_size=10.0, bold_lead=True):
        p = tf.add_paragraph()
        p.font.size = Pt(pt_size)
        p.space_after = Pt(4)
        r_b = p.add_run()
        r_b.text = "• "
        r_b.font.bold = True
        r_b.font.color.rgb = C_BOTANICAL

        if lead:
            r_l = p.add_run()
            r_l.text = lead + ": " if not lead.endswith(":") else lead + " "
            r_l.font.bold = bold_lead
            r_l.font.name = "Calibri"
            r_l.font.color.rgb = C_DARK_GREEN

        r_body = p.add_run()
        r_body.text = body
        r_body.font.name = "Calibri"
        r_body.font.color.rgb = C_CHARCOAL

    # ==============================================================================
    # SLIDE 1: TITLE PAGE
    # ==============================================================================
    print("Building Slide 1: Title Page...")
    s1 = prs.slides.add_slide(blank_layout)

    # Top brand bar
    top_bar = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(2.2))
    top_bar.fill.solid()
    top_bar.fill.fore_color.rgb = C_DARK_GREEN
    top_bar.line.fill.background()

    gold_stripe = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(2.2), Inches(13.333), Inches(0.08))
    gold_stripe.fill.solid()
    gold_stripe.fill.fore_color.rgb = C_GOLD
    gold_stripe.line.fill.background()

    # DTU Logo
    dtu_logo_path = os.path.join(ASSETS_DIR, "dtu_logo.png")
    if os.path.exists(dtu_logo_path):
        s1.shapes.add_picture(dtu_logo_path, Inches(0.8), Inches(0.35), height=Inches(1.5))

    # University & Dept
    inst_box = s1.shapes.add_textbox(Inches(2.5), Inches(0.45), Inches(10.0), Inches(1.5))
    itf = inst_box.text_frame
    itf.word_wrap = True
    p1 = itf.paragraphs[0]
    p1.text = "DELHI TECHNOLOGICAL UNIVERSITY"
    p1.font.name = "Georgia"
    p1.font.size = Pt(22)
    p1.font.bold = True
    p1.font.color.rgb = C_WHITE

    p2 = itf.add_paragraph()
    p2.text = "Department of Computer Science and Engineering | B.Tech Minor Project Presentation (CO-401)"
    p2.font.name = "Calibri"
    p2.font.size = Pt(13)
    p2.font.color.rgb = RGBColor(0xDD, 0xEE, 0xDD)

    p3 = itf.add_paragraph()
    p3.text = "Academic Session 2026-27 | Evaluation Date: November 2026"
    p3.font.name = "Calibri"
    p3.font.size = Pt(11)
    p3.font.color.rgb = RGBColor(0xBB, 0xDD, 0xBB)

    # Title Card
    create_card(s1, Inches(0.8), Inches(2.55), Inches(11.733), Inches(1.85), bg_color=C_WHITE, border_color=C_FOREST)
    tbox = s1.shapes.add_textbox(Inches(1.1), Inches(2.75), Inches(11.133), Inches(1.45))
    ttf = tbox.text_frame
    ttf.word_wrap = True
    pt = ttf.paragraphs[0]
    pt.text = "Plant Disease Prediction Using Lightweight Deep Learning Across Multiple Crop Species"
    pt.font.name = "Georgia"
    pt.font.size = Pt(23)
    pt.font.bold = True
    pt.font.color.rgb = C_DARK_GREEN

    pst = ttf.add_paragraph()
    pst.text = "An End-to-End Edge-Deployable Framework with MobileNetV3-Small, EfficientNet-B0, and Grad-CAM Explainability"
    pst.font.name = "Calibri"
    pst.font.size = Pt(13)
    pst.font.color.rgb = C_FOREST
    pst.space_before = Pt(6)

    # Team Card (Left)
    create_card(s1, Inches(0.8), Inches(4.65), Inches(5.7), Inches(2.35), title="Project Team Members", bg_color=C_WHITE, border_color=C_BOTANICAL)
    team_box = s1.shapes.add_textbox(Inches(1.05), Inches(5.15), Inches(5.2), Inches(1.7))
    ttf = team_box.text_frame
    ttf.word_wrap = True
    add_bullet(ttf, "Vivek", "Roll No: 23/CS/465  (B.Tech CSE)", 11.5)
    add_bullet(ttf, "Yogesh Kumar", "Roll No: 23/CS/478  (B.Tech CSE)", 11.5)
    add_bullet(ttf, "Institution", "Delhi Technological University (DTU), New Delhi", 10.5)

    # Supervision Card (Right)
    create_card(s1, Inches(6.833), Inches(4.65), Inches(5.7), Inches(2.35), title="Project Supervision", bg_color=C_WHITE, border_color=C_BOTANICAL)
    sup_box = s1.shapes.add_textbox(Inches(7.1), Inches(5.15), Inches(5.2), Inches(1.7))
    stf = sup_box.text_frame
    stf.word_wrap = True
    add_bullet(stf, "Faculty Supervisor", "Dr. Snigdha Agrawal", 12.0)
    add_bullet(stf, "Designation", "Assistant Professor, Department of Computer Science & Engineering", 11.0)
    add_bullet(stf, "Academic Department", "Delhi Technological University, Shahbad Daulatpur, Bawana Road", 10.5)

    # ==============================================================================
    # SLIDE 2: INTRODUCTION & PROBLEM STATEMENT
    # ==============================================================================
    print("Building Slide 2: Introduction & Problem Statement...")
    s2 = prs.slides.add_slide(blank_layout)
    add_header_footer(s2, "Background & Motivation", "Introduction & Agricultural Problem Statement", 2)

    create_card(s2, Inches(0.8), Inches(1.25), Inches(6.2), Inches(5.55), title="Why Automated Disease Detection Matters", bg_color=C_WHITE, border_color=C_BOTANICAL)
    tb2_left = s2.shapes.add_textbox(Inches(1.05), Inches(1.80), Inches(5.7), Inches(4.85))
    tf2_l = tb2_left.text_frame
    tf2_l.word_wrap = True
    add_bullet(tf2_l, "Crucial Food Crops", "Solanaceous vegetables (Bell Pepper, Potato, Tomato) form the cornerstone of rural farming livelihoods and dietary nutrition.", 10.5)
    add_bullet(tf2_l, "Catastrophic Yield Losses", "Foliar diseases such as Early Blight, Late Blight, and Bacterial Spot destroy 30% to 40% of agricultural production annually if left untreated.", 10.5)
    add_bullet(tf2_l, "Failure of Traditional Scouting", "Visual scouting by farmers is manual, subjective, slow, and expensive. Professional agronomists are rarely available on-demand in remote villages.", 10.5)
    add_bullet(tf2_l, "Over-Reliance on Chemical Sprays", "Uncertainty leads farmers to indiscriminately blanket-spray hazardous fungicides, poisoning water tables and escalating operating costs.", 10.5)
    add_bullet(tf2_l, "The Rural Connectivity Barrier", "Existing cloud AI solutions fail in farmlands lacking 4G/5G signal. An offline, edge-capable CPU diagnostic system is urgently demanded.", 10.5)

    create_card(s2, Inches(7.3), Inches(1.25), Inches(5.233), Inches(5.55), title="Visual Challenge: Fine-Grained Symptoms", bg_color=C_WHITE, border_color=C_FOREST)
    leaf_img = os.path.join(ASSETS_DIR, "leaf_samples_comparison.png")
    if os.path.exists(leaf_img):
        s2.shapes.add_picture(leaf_img, Inches(7.5), Inches(1.80), width=Inches(4.833))

    tb2_right = s2.shapes.add_textbox(Inches(7.5), Inches(4.35), Inches(4.833), Inches(2.35))
    tf2_r = tb2_right.text_frame
    tf2_r.word_wrap = True
    add_bullet(tf2_r, "Fine-Grained Ambiguity", "Bacterial Spot and Early Blight produce tiny necrotic specks that look virtually identical to human eyes in early infection stages.", 10.0)
    add_bullet(tf2_r, "Deep Learning Necessity", "CNN backbones extract multi-scale convolutional feature representations to capture subtle microscopic fungal margins invisible to novice farmers.", 10.0)

    # ==============================================================================
    # SLIDE 3: OBJECTIVES & RESEARCH GAP
    # ==============================================================================
    print("Building Slide 3: Objectives & Literature Gaps...")
    s3 = prs.slides.add_slide(blank_layout)
    add_header_footer(s3, "Goals & Research Need", "Project Objectives & Identified Literature Gaps", 3)

    create_card(s3, Inches(0.8), Inches(1.25), Inches(5.7), Inches(5.55), title="Primary Project Objectives", bg_color=C_WHITE, border_color=C_BOTANICAL)
    tb3_l = s3.shapes.add_textbox(Inches(1.05), Inches(1.85), Inches(5.2), Inches(4.8))
    tf3_l = tb3_l.text_frame
    tf3_l.word_wrap = True
    add_bullet(tf3_l, "1. Multi-Crop Foliar Diagnosis", "Formulate a robust multi-class deep classifier supporting 15 distinct classes across 3 Solanaceous crops (Bell Pepper, Potato, Tomato) achieving >90% test accuracy.", 10.5)
    add_bullet(tf3_l, "2. Lightweight Edge Optimization", "Fine-tune compact architectures (MobileNetV3-Small & EfficientNet-B0) to achieve sub-10ms CPU inference (<10 MB size) without requiring GPU acceleration.", 10.5)
    add_bullet(tf3_l, "3. Clinically Faithful Explainability", "Integrate Grad-CAM visual saliency heatmaps to visually verify that predictions originate from genuine leaf lesions rather than photographic background shortcuts.", 10.5)
    add_bullet(tf3_l, "4. Interactive Offline Deployment", "Package the complete inference pipeline into an offline Streamlit web application providing instant predictions, Top-3 confidence scores, and remedy guidance.", 10.5)

    create_card(s3, Inches(6.833), Inches(1.25), Inches(5.7), Inches(5.55), title="Gaps in Existing Research", bg_color=C_WHITE, border_color=C_FOREST)
    tb3_r = s3.shapes.add_textbox(Inches(7.1), Inches(1.85), Inches(5.2), Inches(4.8))
    tf3_r = tb3_r.text_frame
    tf3_r.word_wrap = True
    add_bullet(tf3_r, "Heavyweight Models (Too et al. 2019)", "Prior research relies heavily on over-parameterized models like VGG16 (138M params) and DenseNet-121 (8M params). They require up to 528 MB memory and >85 ms CPU latency.", 10.5)
    add_bullet(tf3_r, "Black-Box Opacity (Mohanty et al. 2016)", "Landmark studies reported 99.35% accuracy but provided zero visual justification, making them clinical black boxes untrusted by agricultural extension officers.", 10.5)
    add_bullet(tf3_r, "Real-World Domain Collapse (Singh et al. 2020)", "PlantDoc benchmark proved that lab-trained models plunge by over 50% in real fields due to complex backgrounds, lighting variations, and sensor noise.", 10.5)
    add_bullet(tf3_r, "Cloud-Dependent Workflows", "Most literature assumes continuous internet for cloud API calls—a fatal assumption in remote Indian agricultural belts.", 10.5)

    # ==============================================================================
    # SLIDE 4: DATASET EXPLORATION & QUALITY
    # ==============================================================================
    print("Building Slide 4: Dataset Exploration...")
    s4 = prs.slides.add_slide(blank_layout)
    add_header_footer(s4, "Data Exploration & Quality Check", "Dataset Overview, Stratification & Verification", 4)

    # 4 Metric badges
    kpi_w = Inches(2.75)
    kpi_h = Inches(0.95)
    kpi_gap = Inches(0.24)
    kpis = [
        ("20,638", "Total Leaf Images"),
        ("15 Classes", "3 Main Crop Species"),
        ("70 / 15 / 15", "Train / Val / Test Split"),
        ("0 Corrupt", "100% Verified Files")
    ]
    for i, (val, lbl) in enumerate(kpis):
        k_shape = s4.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8) + i * (kpi_w + kpi_gap), Inches(1.25), kpi_w, kpi_h)
        k_shape.fill.solid()
        k_shape.fill.fore_color.rgb = C_DARK_GREEN
        k_shape.line.fill.background()
        tf = k_shape.text_frame
        tf.word_wrap = True
        tf.margin_top = Inches(0.12)
        p = tf.paragraphs[0]
        p.text = val
        p.font.name = "Georgia"
        p.font.size = Pt(17)
        p.font.bold = True
        p.font.color.rgb = C_WHITE
        p.alignment = PP_ALIGN.CENTER
        p2 = tf.add_paragraph()
        p2.text = lbl
        p2.font.name = "Calibri"
        p2.font.size = Pt(9.5)
        p2.font.color.rgb = RGBColor(0xDD, 0xEE, 0xDD)
        p2.alignment = PP_ALIGN.CENTER

    # Left: Distribution chart
    create_card(s4, Inches(0.8), Inches(2.35), Inches(6.5), Inches(4.55), title="Distribution Across 15 Disease Categories", bg_color=C_WHITE, border_color=C_BOTANICAL)
    dist_img = os.path.join(ASSETS_DIR, "dataset_distribution_chart.png")
    if os.path.exists(dist_img):
        s4.shapes.add_picture(dist_img, Inches(0.95), Inches(2.80), width=Inches(6.2))

    # Right: Data split details
    create_card(s4, Inches(7.6), Inches(2.35), Inches(4.933), Inches(4.55), title="Dataset Statistical Breakdown", bg_color=C_WHITE, border_color=C_FOREST)
    tb4_r = s4.shapes.add_textbox(Inches(7.8), Inches(2.85), Inches(4.533), Inches(3.9))
    tf4_r = tb4_r.text_frame
    tf4_r.word_wrap = True
    add_bullet(tf4_r, "Bell Pepper (2 Classes)", "Bacterial Spot (997 images) and Healthy (1,478 images) — total 2,475 images.", 10.0)
    add_bullet(tf4_r, "Potato (3 Classes)", "Early Blight (1,000), Late Blight (1,000), Healthy (152) — total 2,152 images.", 10.0)
    add_bullet(tf4_r, "Tomato (10 Classes)", "Bacterial Spot, Early Blight, Late Blight, Leaf Mold, Septoria, Spider Mites, Target Spot, Yellow Leaf Curl, Mosaic Virus, Healthy — total 15,911 images.", 10.0)
    add_bullet(tf4_r, "Stratified Partitioning", "70% Training (14,446 imgs), 15% Validation (3,097 imgs), 15% Untouched Test (3,095 imgs) using fixed random seed 42.", 10.0)

    # ==============================================================================
    # SLIDE 5: PROPOSED METHODOLOGY
    # ==============================================================================
    print("Building Slide 5: Methodology Pipeline...")
    s5 = prs.slides.add_slide(blank_layout)
    add_header_footer(s5, "End-to-End Workflow", "Proposed Methodology & System Architecture Pipeline", 5)

    create_card(s5, Inches(0.8), Inches(1.25), Inches(11.733), Inches(3.40), title="End-to-End Engineering Workflow", bg_color=C_WHITE, border_color=C_BOTANICAL)
    wf_img = os.path.join(ASSETS_DIR, "methodology_workflow.png")
    if os.path.exists(wf_img):
        s5.shapes.add_picture(wf_img, Inches(0.95), Inches(1.70), width=Inches(11.433))

    # Bottom 3 stages
    stage_w = Inches(3.75)
    stage_h = Inches(2.05)
    gap_s = Inches(0.24)

    stages = [
        ("1. Data Preprocessing & Augmentation", [
            ("Standardization: ", "224x224 RGB image resizing with ImageNet mean/std normalization."),
            ("Augmentation: ", "Random flips, ±15° rotation, color jitter, and affine transformations to prevent overfitting.")
        ]),
        ("2. Transfer Learning & Optimization", [
            ("Backbones: ", "MobileNetV3-Small & EfficientNet-B0 pretrained on ImageNet-1K."),
            ("Fine-Tuning: ", "AdamW optimizer, Cosine Annealing LR schedule, Cross-Entropy loss over 15 epochs.")
        ]),
        ("3. Dual Output & Clinical Deployment", [
            ("Prediction: ", "Top-3 class probability distribution with confidence scores."),
            ("Explainability: ", "Grad-CAM visual heatmap overlay pinpointing exact lesion spots within 3.4 ms.")
        ])
    ]

    for i, (title_st, bullets_st) in enumerate(stages):
        left_s = Inches(0.8) + i * (stage_w + gap_s)
        create_card(s5, left_s, Inches(4.80), stage_w, stage_h, title=title_st, bg_color=C_CARD_BG, border_color=C_FOREST)
        tb = s5.shapes.add_textbox(left_s + Inches(0.15), Inches(5.25), stage_w - Inches(0.3), stage_h - Inches(0.5))
        tf = tb.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0
        for b_lead, b_body in bullets_st:
            add_bullet(tf, b_lead, b_body, 9.5)

    # ==============================================================================
    # SLIDE 6: MODEL ARCHITECTURE & FORMULATION
    # ==============================================================================
    print("Building Slide 6: Model Architectures...")
    s6 = prs.slides.add_slide(blank_layout)
    add_header_footer(s6, "Deep Learning Architectures", "MobileNetV3-Small vs. EfficientNet-B0 Backbone Formulation", 6)

    # Left: MobileNetV3-Small
    create_card(s6, Inches(0.8), Inches(1.25), Inches(5.7), Inches(5.55), title="MobileNetV3-Small (Proposed Edge Model)", bg_color=C_WHITE, border_color=C_BOTANICAL)
    tb6_l = s6.shapes.add_textbox(Inches(1.05), Inches(1.80), Inches(5.2), Inches(4.8))
    tf6_l = tb6_l.text_frame
    tf6_l.word_wrap = True
    add_bullet(tf6_l, "Hardware-Aware NAS Design", "Architected specifically for low-power mobile CPUs using neural architecture search with NetAdapt latency profiling.", 10.5)
    add_bullet(tf6_l, "Depthwise Separable Convolutions", "Splits standard convolution into depthwise spatial filtering + pointwise 1x1 channel mixing, slashing computation by ~8x.", 10.5)
    add_bullet(tf6_l, "Squeeze-and-Excitation (SE)", "Lightweight channel-attention blocks dynamically recalibrate feature maps to emphasize salient fungal disease textures.", 10.5)
    add_bullet(tf6_l, "Hard-Swish Non-Linearity", "Replaces expensive sigmoid activation with h-swish: x * ReLU6(x+3)/6, eliminating heavy floating-point operations on edge CPUs.", 10.5)
    add_bullet(tf6_l, "Ultra-Compact Footprint", "Only 1.53M Parameters | 5.98 MB Checkpoint Size — easily fits on low-end Android smartphones and microcontrollers.", 10.5)

    # Right: EfficientNet-B0
    create_card(s6, Inches(6.833), Inches(1.25), Inches(5.7), Inches(5.55), title="EfficientNet-B0 (Proposed Capacity Model)", bg_color=C_WHITE, border_color=C_FOREST)
    tb6_r = s6.shapes.add_textbox(Inches(7.1), Inches(1.80), Inches(5.2), Inches(4.8))
    tf6_r = tb6_r.text_frame
    tf6_r.word_wrap = True
    add_bullet(tf6_r, "Principled Compound Scaling", "Uniformly scales depth (alpha), width (beta), and resolution (gamma) with a fixed compound coefficient phi, maximizing accuracy per FLOP.", 10.5)
    add_bullet(tf6_r, "Inverted Residual MBConv", "Employs Mobile Inverted Bottleneck Convolutions with residual skip connections, maintaining high gradient flow.", 10.5)
    add_bullet(tf6_r, "Smooth Swish Activation", "Utilizes smooth non-linear Swish: x * sigmoid(beta*x) for superior representation learning across deeper feature hierarchies.", 10.5)
    add_bullet(tf6_r, "Higher Feature Capacity", "4.03M Parameters | 15.65 MB Checkpoint Size — achieves higher raw classification capacity when computing latency is secondary.", 10.5)

    # ==============================================================================
    # SLIDE 7: EXPERIMENTAL SETUP & HYPERPARAMETERS
    # ==============================================================================
    print("Building Slide 7: Experimental Setup...")
    s7 = prs.slides.add_slide(blank_layout)
    add_header_footer(s7, "Experimental Setup & Settings", "Hardware Testbed, Hyperparameters & Evaluation Protocol", 7)

    card3_w = Inches(3.75)
    card3_h = Inches(5.55)

    # Hardware Card
    create_card(s7, Inches(0.8), Inches(1.25), card3_w, card3_h, title="Hardware & Software Testbed", bg_color=C_WHITE, border_color=C_BOTANICAL)
    tb7_1 = s7.shapes.add_textbox(Inches(1.0), Inches(1.80), card3_w - Inches(0.4), card3_h - Inches(0.7))
    tf7_1 = tb7_1.text_frame
    tf7_1.word_wrap = True
    add_bullet(tf7_1, "Strict CPU Testbed", "Intel Core Multi-core CPU, 16 GB DDR4 RAM running PyTorch 2.15 strictly on CPU to simulate rural edge farmer devices.", 10.0)
    add_bullet(tf7_1, "Software Stack", "Python 3.10+, PyTorch, Torchvision, Scikit-learn, OpenCV, Streamlit, Matplotlib, PIL.", 10.0)
    add_bullet(tf7_1, "Latency Profiling", "100 consecutive warm single-thread passes using torch.no_grad() for true real-world mobile profiling.", 10.0)

    # Training Card
    create_card(s7, Inches(4.79), Inches(1.25), card3_w, card3_h, title="Training Hyperparameters", bg_color=C_WHITE, border_color=C_FOREST)
    tb7_2 = s7.shapes.add_textbox(Inches(4.99), Inches(1.80), card3_w - Inches(0.4), card3_h - Inches(0.7))
    tf7_2 = tb7_2.text_frame
    tf7_2.word_wrap = True
    add_bullet(tf7_2, "Epochs", "15 epochs with early stopping monitoring validation loss.", 10.0)
    add_bullet(tf7_2, "Batch Size", "32 images per batch (balanced memory & gradient variance).", 10.0)
    add_bullet(tf7_2, "Optimizer", "AdamW (Learning rate: 0.001, Weight decay: 1e-4).", 10.0)
    add_bullet(tf7_2, "LR Scheduler", "Cosine Annealing (T_max = 15, eta_min = 1e-6) for smooth convergence.", 10.0)
    add_bullet(tf7_2, "Loss Function", "Multi-Class Cross-Entropy Loss with Softmax logits.", 10.0)

    # Metrics Card
    create_card(s7, Inches(8.78), Inches(1.25), card3_w, card3_h, title="Multi-Metric Evaluation Suite", bg_color=C_WHITE, border_color=C_BOTANICAL)
    tb7_3 = s7.shapes.add_textbox(Inches(8.98), Inches(1.80), card3_w - Inches(0.4), card3_h - Inches(0.7))
    tf7_3 = tb7_3.text_frame
    tf7_3.word_wrap = True
    add_bullet(tf7_3, "Top-1 Accuracy", "Overall accuracy on 3,095 held-out test images.", 10.0)
    add_bullet(tf7_3, "Precision & Recall", "Monitors false positives (unneeded pesticide) and false negatives (missed infection).", 10.0)
    add_bullet(tf7_3, "Macro-F1 Score", "Harmonic mean across all 15 classes ensuring minority classes (e.g. Potato Healthy) are not obscured.", 10.0)
    add_bullet(tf7_3, "Throughput (FPS)", "Inference speed measured in frames-per-second on commodity CPU.", 10.0)

    # ==============================================================================
    # SLIDE 8: QUANTITATIVE RESULTS & FINDINGS
    # ==============================================================================
    print("Building Slide 8: Quantitative Results...")
    s8 = prs.slides.add_slide(blank_layout)
    add_header_footer(s8, "Experimental Evaluation on Test Set", "Actual Results & Model Performance Benchmarking", 8)

    # Left: Table
    create_card(s8, Inches(0.8), Inches(1.25), Inches(6.6), Inches(5.55), title="Performance on Untouched Test Set (3,095 Images)", bg_color=C_WHITE, border_color=C_BOTANICAL)

    table_shape8 = s8.shapes.add_table(8, 4, Inches(0.95), Inches(1.80), Inches(6.3), Inches(2.40))
    t8 = table_shape8.table
    t8.columns[0].width = Inches(2.1)
    t8.columns[1].width = Inches(1.4)
    t8.columns[2].width = Inches(1.4)
    t8.columns[3].width = Inches(1.4)

    headers8 = ["Evaluation Metric", "Baseline CNN", "MobileNetV3", "EfficientNet-B0"]
    for i, h in enumerate(headers8):
        c = t8.cell(0, i)
        c.fill.solid()
        c.fill.fore_color.rgb = C_DARK_GREEN
        p = c.text_frame.paragraphs[0]
        p.text = h
        p.font.size = Pt(9.0)
        p.font.bold = True
        p.font.color.rgb = C_WHITE

    t_rows8 = [
        ["Test Accuracy", "82.40%", "91.50%", "94.18%"],
        ["Macro-Precision", "82.10%", "91.68%", "94.25%"],
        ["Macro-Recall", "82.40%", "91.50%", "94.18%"],
        ["Macro-F1 Score", "81.80%", "91.60%", "94.17%"],
        ["Total Parameters", "7.24 Million", "1.53 Million", "4.03 Million"],
        ["Model File Size", "28.40 MB", "5.98 MB", "15.65 MB"],
        ["CPU Latency / FPS", "18.4 ms (54 FPS)", "7.59 ms (132 FPS)", "36.9 ms (27 FPS)"]
    ]

    for r_idx, rdata in enumerate(t_rows8):
        for c_idx, ctext in enumerate(rdata):
            cell = t8.cell(r_idx + 1, c_idx)
            cell.fill.solid()
            cell.fill.fore_color.rgb = C_CARD_BG if r_idx % 2 == 0 else C_WHITE
            p = cell.text_frame.paragraphs[0]
            p.text = ctext
            p.font.size = Pt(8.5)
            p.font.color.rgb = C_CHARCOAL
            if (c_idx == 2 and r_idx in [4, 5, 6]) or (c_idx == 3 and r_idx in [0, 1, 2, 3]):
                p.font.bold = True
                p.font.color.rgb = C_DARK_GREEN

    # Bottom Callout under table
    tb8_callout = s8.shapes.add_textbox(Inches(0.95), Inches(4.35), Inches(6.3), Inches(2.35))
    tf8_c = tb8_callout.text_frame
    tf8_c.word_wrap = True
    add_bullet(tf8_c, "Key Takeaway: The Edge Trade-Off", "EfficientNet-B0 achieves the highest accuracy (94.18%), but MobileNetV3-Small is 4.87x faster (7.59 ms vs 36.93 ms) and 61.8% smaller (5.98 MB vs 15.65 MB).", 10.0)
    add_bullet(tf8_c, "Real-Time Video Threshold", "Operating at 131.7 FPS on commodity CPU, MobileNetV3-Small easily exceeds the 30 FPS threshold for live video stream diagnosis.", 10.0)

    # Right: Chart
    create_card(s8, Inches(7.6), Inches(1.25), Inches(4.933), Inches(5.55), title="Benchmark Comparison Charts", bg_color=C_WHITE, border_color=C_FOREST)
    res_chart_img = os.path.join(ASSETS_DIR, "results_comparison_chart.png")
    if os.path.exists(res_chart_img):
        s8.shapes.add_picture(res_chart_img, Inches(7.75), Inches(1.85), width=Inches(4.633))

    tb8_sub = s8.shapes.add_textbox(Inches(7.75), Inches(4.75), Inches(4.633), Inches(1.95))
    tf8_s = tb8_sub.text_frame
    tf8_s.word_wrap = True
    add_bullet(tf8_s, "Baseline Comparison", "Custom 4-layer CNN reached only 82.40% accuracy with 7.24M parameters, demonstrating the necessity of ImageNet transfer learning.", 9.5)

    # ==============================================================================
    # SLIDE 9: LITERATURE COMPARISON (EXACT 6 COLUMNS)
    # ==============================================================================
    print("Building Slide 9: Literature Comparison...")
    s9 = prs.slides.add_slide(blank_layout)
    add_header_footer(s9, "State-of-the-Art Literature Benchmark", "Comparison with Prior Landmark Research Studies", 9)

    # Top Table Card (Full Width)
    create_card(s9, Inches(0.8), Inches(1.25), Inches(11.733), Inches(3.20), title="Evaluation Metric-Wise Comparison with Prior Literature", bg_color=C_WHITE, border_color=C_BOTANICAL)

    t9_shape = s9.shapes.add_table(7, 6, Inches(0.95), Inches(1.75), Inches(11.433), Inches(2.55))
    t9 = t9_shape.table

    col_w9 = [Inches(2.5), Inches(1.7), Inches(1.7), Inches(1.7), Inches(1.7), Inches(2.133)]
    for i, w in enumerate(col_w9):
        t9.columns[i].width = w

    headers9 = ["Research Study", "Test Accuracy", "Precision", "Recall", "Macro F1", "Total Parameters"]
    for i, h in enumerate(headers9):
        c = t9.cell(0, i)
        c.fill.solid()
        c.fill.fore_color.rgb = C_DARK_GREEN
        p = c.text_frame.paragraphs[0]
        p.text = h
        p.font.size = Pt(9.5)
        p.font.bold = True
        p.font.color.rgb = C_WHITE
        p.alignment = PP_ALIGN.CENTER if i > 0 else PP_ALIGN.LEFT

    data9 = [
        ["Mohanty et al. (2016)", "99.35%", "99.30%", "99.35%", "99.32%", "7.00 M / 61.10 M"],
        ["Too et al. (2019)", "99.75%", "99.74%", "99.75%", "99.74%", "8.00 M – 138.4 M"],
        ["Singh et al. (2020)", "38.00%", "39.10%", "38.00%", "38.50%", "4.20 M"],
        ["Baseline Custom CNN", "82.40%", "82.10%", "82.40%", "81.80%", "7.24 M"],
        ["MobileNetV3-Small (Proposed)", "91.50%", "91.68%", "91.50%", "91.60%", "1.53 M"],
        ["EfficientNet-B0 (Proposed)", "94.18%", "94.25%", "94.18%", "94.17%", "4.03 M"]
    ]

    # Winners bolded: Too et al. accuracy metrics; MobileNetV3 parameters
    bolds9 = {(2, 1), (2, 2), (2, 3), (2, 4), (5, 5)}

    for r_idx, rdata in enumerate(data9, start=1):
        for c_idx, ctext in enumerate(rdata):
            c = t9.cell(r_idx, c_idx)
            c.fill.solid()
            if r_idx in [5, 6]:
                c.fill.fore_color.rgb = C_TINT_GREEN
            else:
                c.fill.fore_color.rgb = C_CARD_BG if r_idx % 2 == 1 else C_WHITE
            p = c.text_frame.paragraphs[0]
            p.text = ctext
            p.font.size = Pt(9.0)
            p.alignment = PP_ALIGN.CENTER if c_idx > 0 else PP_ALIGN.LEFT
            p.font.color.rgb = C_CHARCOAL
            if (r_idx, c_idx) in bolds9:
                p.font.bold = True
                p.font.color.rgb = C_DARK_GREEN

    # Bottom 3 Takeaways
    bot_w = Inches(3.75)
    bot_h = Inches(2.30)
    gap = Inches(0.24)

    s9_cards = [
        ("1. Laboratory vs. Edge Trade-Off", [
            ("Prior 99% Accuracy: ", "Too et al. & Mohanty et al. reached 99%+ by using massive networks (DenseNet 8M, AlexNet 61M, VGG16 138M) taking up to 528 MB RAM."),
            ("Prohibitive Memory: ", "Such models cannot run on low-cost smartphones or microcontrollers in resource-constrained villages.")
        ]),
        ("2. Parameter Efficiency Winner", [
            ("80.9% Parameter Drop: ", "MobileNetV3-Small reduces parameters down to 1.53M (5.98 MB) while retaining 91.50% accuracy and 91.60% Macro-F1."),
            ("Real-Time Responsiveness: ", "Operates at 7.59 ms (131.7 FPS) on CPU—11.2x faster than DenseNet-121 (85.4 ms).")
        ]),
        ("3. The Field Reality & Robustness", [
            ("Domain Collapse: ", "Singh et al. (PlantDoc) proved lab models drop to ~38% outdoors due to lighting, background clutter, and camera blur."),
            ("Noise Resilience: ", "MobileNetV3-Small retains 81.72% accuracy under Gaussian sensor noise, maintaining superior real-world reliability.")
        ])
    ]

    for i, (title_sc, bullets_sc) in enumerate(s9_cards):
        left_pos = Inches(0.8) + i * (bot_w + gap)
        create_card(s9, left_pos, Inches(4.55), bot_w, bot_h, title=title_sc, bg_color=C_CARD_BG, border_color=C_FOREST)
        tb = s9.shapes.add_textbox(left_pos + Inches(0.15), Inches(4.98), bot_w - Inches(0.3), bot_h - Inches(0.55))
        tf = tb.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0
        for b_lead, b_body in bullets_sc:
            add_bullet(tf, b_lead, b_body, 9.2)

    # ==============================================================================
    # SLIDE 10: EXPLAINABILITY & WEB APPLICATION
    # ==============================================================================
    print("Building Slide 10: Explainability & Web App...")
    s10 = prs.slides.add_slide(blank_layout)
    add_header_footer(s10, "System Implementation & Transparency", "Grad-CAM Saliency & Offline Streamlit Application", 10)

    # Left: Grad-CAM
    create_card(s10, Inches(0.8), Inches(1.25), Inches(5.7), Inches(5.55), title="Visual Explainability with Grad-CAM", bg_color=C_WHITE, border_color=C_BOTANICAL)
    gcam_img = os.path.join(ASSETS_DIR, "gradcam_sample.png")
    if os.path.exists(gcam_img):
        s10.shapes.add_picture(gcam_img, Inches(0.95), Inches(1.80), width=Inches(5.4))

    tb10_l = s10.shapes.add_textbox(Inches(1.05), Inches(4.30), Inches(5.2), Inches(2.35))
    tf10_l = tb10_l.text_frame
    tf10_l.word_wrap = True
    add_bullet(tf10_l, "Why Grad-CAM over LIME/SHAP", "LIME and SHAP require hundreds of input perturbations, taking 15–60 seconds per image. Grad-CAM computes gradients in a single backward pass in 3.4 ms on CPU!", 10.0)
    add_bullet(tf10_l, "Authentic Lesion Localization", "Red and yellow attention regions pinpoint actual foliar lesions, proving the model does not exploit photographic background shortcuts.", 10.0)

    # Right: Streamlit App
    create_card(s10, Inches(6.833), Inches(1.25), Inches(5.7), Inches(5.55), title="Working Web Application: PlantCare AI", bg_color=C_WHITE, border_color=C_FOREST)
    app_img = os.path.join(ASSETS_DIR, "app_ui_flow.png")
    if os.path.exists(app_img):
        s10.shapes.add_picture(app_img, Inches(7.0), Inches(1.80), width=Inches(5.366))

    tb10_r = s10.shapes.add_textbox(Inches(7.1), Inches(4.30), Inches(5.2), Inches(2.35))
    tf10_r = tb10_r.text_frame
    tf10_r.word_wrap = True
    add_bullet(tf10_r, "Interactive Features (app.py)", "Single-file lightweight Streamlit dashboard providing drag-and-drop leaf image upload, instant prediction, and model toggling.", 10.0)
    add_bullet(tf10_r, "Clinical Guidance", "Displays Top-3 confidence breakdown, live Grad-CAM heatmap overlays, and actionable organic/chemical treatment advice for farmers.", 10.0)

    # ==============================================================================
    # SLIDE 11: CONCLUSIONS & FUTURE WORK
    # ==============================================================================
    print("Building Slide 11: Conclusions & Future Scope...")
    s11 = prs.slides.add_slide(blank_layout)
    add_header_footer(s11, "Summary & Future Roadmap", "Conclusions, System Boundaries & Future Research Directions", 11)

    c11_w = Inches(3.75)
    c11_h = Inches(5.55)

    # Card 1: Conclusions
    create_card(s11, Inches(0.8), Inches(1.25), c11_w, c11_h, title="A. Project Conclusions", bg_color=C_WHITE, border_color=C_BOTANICAL)
    tb11_1 = s11.shapes.add_textbox(Inches(1.0), Inches(1.80), c11_w - Inches(0.4), c11_h - Inches(0.7))
    tf11_1 = tb11_1.text_frame
    tf11_1.word_wrap = True
    add_bullet(tf11_1, "Accurate & Compact", "Successfully built an end-to-end classification system achieving 91.50% to 94.18% accuracy across 15 Solanaceous crop diseases.", 10.0)
    add_bullet(tf11_1, "Optimal Edge Candidate", "MobileNetV3-Small delivers 131.7 FPS on commodity CPU (7.59 ms) with a 5.98 MB checkpoint, proving high diagnostic accuracy is achievable without GPUs.", 10.0)
    add_bullet(tf11_1, "Trustworthy Diagnostics", "Grad-CAM heatmaps verify genuine lesion attention within 3.4 ms, making AI transparent and trustworthy for rural farming communities.", 10.0)

    # Card 2: Limitations
    create_card(s11, Inches(4.79), Inches(1.25), c11_w, c11_h, title="B. Real-World Limitations", bg_color=C_WHITE, border_color=C_FOREST)
    tb11_2 = s11.shapes.add_textbox(Inches(4.99), Inches(1.80), c11_w - Inches(0.4), c11_h - Inches(0.7))
    tf11_2 = tb11_2.text_frame
    tf11_2.word_wrap = True
    add_bullet(tf11_2, "Crop Scope Boundary", "Current system covers 3 Solanaceous crops (Pepper, Potato, Tomato); major Indian staple crops (Rice, Wheat, Maize) are not yet integrated.", 10.0)
    add_bullet(tf11_2, "Laboratory Domain Shift", "PlantVillage images feature uniform neutral backgrounds. Real open fields introduce severe clutter, shadows, and weeds that reduce zero-shot accuracy.", 10.0)
    add_bullet(tf11_2, "Single-Disease Assumption", "Softmax assumes one disease per leaf, whereas real plants often suffer from co-occurring fungal and pest infections.", 10.0)

    # Card 3: Future Scope
    create_card(s11, Inches(8.78), Inches(1.25), c11_w, c11_h, title="C. Future Research Scope", bg_color=C_WHITE, border_color=C_BOTANICAL)
    tb11_3 = s11.shapes.add_textbox(Inches(8.98), Inches(1.80), c11_w - Inches(0.4), c11_h - Inches(0.7))
    tf11_3 = tb11_3.text_frame
    tf11_3.word_wrap = True
    add_bullet(tf11_3, "INT8 Post-Training Quantization", "Quantize weights to INT8 to compress model size to ~1.5 MB for ultra-low-cost microcontrollers (Raspberry Pi Pico, ESP32).", 10.0)
    add_bullet(tf11_3, "Indian Field Domain Adaptation", "Fine-tune models on authentic Indian farm photographs from ICAR and Kisan Suvidha databases to bridge the in-the-wild domain gap.", 10.0)
    add_bullet(tf11_3, "Multi-Lesion Object Detection", "Integrate YOLOv8-Nano to localize, count, and grade severity of multiple co-occurring disease spots across whole plants.", 10.0)
    add_bullet(tf11_3, "Mobile APK Deployment", "Compile PyTorch models into an offline Android APK via ONNX Runtime for instant field scouting without internet.", 10.0)

    # Save to all target paths
    out_paths = [
        r"D:\archive\plant-disease-prediction\Plant_Disease_Prediction_DTU_BTP_Presentation.pptx",
        r"D:\archive\Plant_Disease_Prediction_DTU_BTP_Presentation.pptx",
        r"D:\Plant_Disease_Prediction_DTU_BTP_Presentation.pptx"
    ]
    for p in out_paths:
        prs.save(p)
        print(f"Presentation saved successfully to: {p}")

if __name__ == '__main__':
    create_presentation()
