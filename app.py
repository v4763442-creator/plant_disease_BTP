import os
import sys
import json
import time
from pathlib import Path
from PIL import Image
import numpy as np
import pandas as pd
import streamlit as st
import cv2

# Set OpenBLAS and numerical stability flags
os.environ["OPENBLAS_NUM_THREADS"] = "1"
os.environ["OMP_NUM_THREADS"] = "1"
os.environ["MKL_NUM_THREADS"] = "1"

import torch
import torch.nn as nn
from torchvision import transforms, models

# -----------------------------------------------------------------------------
# PAGE CONFIGURATION & STYLING
# -----------------------------------------------------------------------------
st.set_page_config(
    page_title="PlantCare AI – Intelligent Plant Disease Detection",
    page_icon="🌿",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Custom Agricultural AI CSS
st.markdown("""
<style>
    /* Main Layout Accents */
    .main-header {
        background: linear-gradient(135deg, #1b5e20 0%, #2e7d32 50%, #388e3c 100%);
        padding: 24px;
        border-radius: 12px;
        color: white;
        margin-bottom: 24px;
        box-shadow: 0 4px 12px rgba(27, 94, 32, 0.15);
    }
    .main-header h1 {
        color: white !important;
        font-size: 2.1rem;
        font-weight: 700;
        margin-bottom: 6px;
    }
    .main-header p {
        color: #e8f5e9 !important;
        font-size: 1.05rem;
        margin-bottom: 0px;
    }
    .stat-card {
        background-color: #ffffff;
        border: 1px solid #e2e8f0;
        border-radius: 10px;
        padding: 18px;
        box-shadow: 0 2px 6px rgba(0,0,0,0.04);
        text-align: center;
    }
    .stat-value {
        font-size: 1.8rem;
        font-weight: 800;
        color: #1b5e20;
    }
    .stat-label {
        font-size: 0.9rem;
        color: #64748b;
        font-weight: 600;
        text-transform: uppercase;
        letter-spacing: 0.5px;
    }
    .diagnosis-card {
        background-color: #f1f8e9;
        border-left: 6px solid #2e7d32;
        padding: 20px;
        border-radius: 8px;
        margin: 16px 0;
    }
    .diagnosis-title {
        font-size: 1.35rem;
        font-weight: 800;
        color: #1b5e20;
        margin-bottom: 4px;
    }
    .healthy-card {
        background-color: #e8f5e9;
        border-left: 6px solid #4caf50;
        padding: 20px;
        border-radius: 8px;
        margin: 16px 0;
    }
    .disclaimer-box {
        background-color: #fffbeb;
        border: 1px solid #fef3c7;
        border-left: 5px solid #d97706;
        padding: 14px 18px;
        border-radius: 8px;
        font-size: 0.88rem;
        color: #92400e;
        margin-top: 24px;
    }
    .badge {
        display: inline-block;
        padding: 4px 10px;
        border-radius: 9999px;
        font-size: 0.78rem;
        font-weight: 700;
        margin-right: 6px;
    }
    .badge-edge {
        background-color: #dbeafe;
        color: #1e40af;
    }
    .badge-accuracy {
        background-color: #dcfce7;
        color: #15803d;
    }
</style>
""", unsafe_allow_html=True)

# -----------------------------------------------------------------------------
# ARTIFACT & MODEL RESTORATION
# -----------------------------------------------------------------------------
APP_DIR = Path(__file__).parent.resolve()
ARTIFACTS_DIR = APP_DIR / "artifacts"

@st.cache_resource
def load_class_mapping():
    mapping_path = ARTIFACTS_DIR / "class_mapping.json"
    if not mapping_path.exists():
        st.error(f"Class mapping file not found at {mapping_path}")
        return None
    with open(mapping_path, "r") as f:
        return json.load(f)

@st.cache_resource
def load_evaluation_results():
    eval_path = ARTIFACTS_DIR / "evaluation_results.json"
    if not eval_path.exists():
        return None
    with open(eval_path, "r") as f:
        return json.load(f)

@st.cache_resource
def load_models(num_classes):
    device = torch.device("cpu")
    
    # 1. MobileNetV3-Small
    model_mb = models.mobilenet_v3_small(weights=None)
    in_features_mb = model_mb.classifier[3].in_features
    model_mb.classifier[3] = nn.Linear(in_features_mb, num_classes)
    
    mb_ckpt_path = ARTIFACTS_DIR / "mobilenetv3_best.pth"
    if mb_ckpt_path.exists():
        ckpt_mb = torch.load(mb_ckpt_path, map_location=device)
        model_mb.load_state_dict(ckpt_mb["model_state_dict"])
    model_mb.eval()
    
    # 2. EfficientNet-B0
    model_eff = models.efficientnet_b0(weights=None)
    in_features_eff = model_eff.classifier[1].in_features
    model_eff.classifier[1] = nn.Linear(in_features_eff, num_classes)
    
    eff_ckpt_path = ARTIFACTS_DIR / "efficientnet_b0_best.pth"
    if eff_ckpt_path.exists():
        ckpt_eff = torch.load(eff_ckpt_path, map_location=device)
        model_eff.load_state_dict(ckpt_eff["model_state_dict"])
    model_eff.eval()
    
    return model_mb, model_eff

class_mapping = load_class_mapping()
eval_results = load_evaluation_results()

if class_mapping is not None:
    num_classes = class_mapping["num_classes"]
    classes = class_mapping["classes"]
    class_to_idx = class_mapping["class_to_idx"]
    idx_to_class = {int(k): v for k, v in class_mapping["idx_to_class"].items()}
    display_names = class_mapping["display_names"]
    species_mapping = class_mapping["species_mapping"]
    is_healthy_mapping = class_mapping["is_healthy_mapping"]
    model_mb, model_eff = load_models(num_classes)
else:
    st.stop()

# Transform for inference
inference_transform = transforms.Compose([
    transforms.Resize((224, 224)),
    transforms.ToTensor(),
    transforms.Normalize(mean=[0.485, 0.456, 0.406], std=[0.229, 0.224, 0.225])
])

# -----------------------------------------------------------------------------
# GRAD-CAM IMPLEMENTATION
# -----------------------------------------------------------------------------
class GradCAM:
    def __init__(self, model, target_layer):
        self.model = model
        self.target_layer = target_layer
        self.gradients = None
        self.activations = None
        self._register_hooks()
        
    def _register_hooks(self):
        def forward_hook(module, input, output):
            self.activations = output.detach()
            
        def backward_hook(module, grad_in, grad_out):
            self.gradients = grad_out[0].detach()
            
        self.target_layer.register_forward_hook(forward_hook)
        self.target_layer.register_full_backward_hook(backward_hook)
        
    def generate(self, input_tensor, target_class=None):
        self.model.eval()
        self.model.zero_grad()
        output = self.model(input_tensor)
        
        if target_class is None:
            target_class = torch.argmax(output, dim=1).item()
            
        score = output[0, target_class]
        score.backward()
        
        gradients = self.gradients[0].cpu().numpy()
        activations = self.activations[0].cpu().numpy()
        weights = np.mean(gradients, axis=(1, 2))
        
        cam = np.zeros(activations.shape[1:], dtype=np.float32)
        for i, w in enumerate(weights):
            cam += w * activations[i]
            
        cam = np.maximum(cam, 0)
        if np.max(cam) > 0:
            cam = cam / np.max(cam)
        cam = cv2.resize(cam, (224, 224))
        return cam, target_class

# -----------------------------------------------------------------------------
# DISEASE MANAGEMENT DIRECTORY
# -----------------------------------------------------------------------------
TREATMENT_ADVISORY = {
    "Pepper__bell___Bacterial_spot": {
        "pathogen": "Xanthomonas campestris pv. vesicatoria (Bacterium)",
        "symptoms": "Small, water-soaked, circular blister-like lesions on leaves that turn brown/black with yellow halos.",
        "management": "Apply copper-based bactericides at early symptom onset. Avoid overhead irrigation and use certified pathogen-free seed stock.",
        "prevention": "Implement a 2-year crop rotation away from solanaceous plants and sanitize pruning tools."
    },
    "Pepper__bell___healthy": {
        "pathogen": "None (Healthy Tissue)",
        "symptoms": "Uniform deep green foliage with crisp margins, intact epidermal layers, and active photosynthesis.",
        "management": "Continue balanced N-P-K fertilization and consistent moisture monitoring.",
        "prevention": "Maintain proper plant spacing (45-60 cm) to ensure good air circulation."
    },
    "Potato___Early_blight": {
        "pathogen": "Alternaria solani (Fungus)",
        "symptoms": "Dark brown to black necrotic spots with characteristic concentric rings ('target board' pattern) on older leaves.",
        "management": "Apply protectant fungicides (chlorothalonil, mancozeb) or systemic strobilurins (azoxystrobin).",
        "prevention": "Avoid moisture stress, maintain adequate soil nitrogen, and remove infected lower crop debris."
    },
    "Potato___Late_blight": {
        "pathogen": "Phytophthora infestans (Oomycete)",
        "symptoms": "Irregular pale green water-soaked spots rapidly turning dark brown/purplish, often with white fungal mildew under humid conditions.",
        "management": "Immediate application of systemic fungicides (metalaxyl, mandipropamid) is critical to prevent rapid vine desiccation.",
        "prevention": "Destroy cull piles, plant certified resistant seed tubers, and monitor regional late blight forecast alerts."
    },
    "Potato___healthy": {
        "pathogen": "None (Healthy Tissue)",
        "symptoms": "Vigorous green foliage without chlorosis, necrotic spotting, or leaf curl.",
        "management": "Monitor soil moisture regularly and maintain hill ridges for tuber development.",
        "prevention": "Scout field perimeters twice weekly for early signs of airborne spores."
    },
    "Tomato_Bacterial_spot": {
        "pathogen": "Xanthomonas perforans / vesicatoria (Bacterium)",
        "symptoms": "Small, circular to angular dark spots (<3 mm) surrounded by narrow yellow chlorotic borders.",
        "management": "Spray copper hydroxide combined with mancozeb to overcome copper tolerance in bacterial strains.",
        "prevention": "Disinfect seed trays, avoid field work when foliage is wet, and rotate crops."
    },
    "Tomato_Early_blight": {
        "pathogen": "Alternaria linariae / solani (Fungus)",
        "symptoms": "Concentric ring lesions beginning on senescing lower leaves; extensive yellowing around spots causes premature defoliation.",
        "management": "Prune infected lower foliage up to 30 cm from ground. Apply copper or bio-fungicides (Bacillus subtilis).",
        "prevention": "Use drip irrigation instead of overhead sprinklers and apply organic mulch."
    },
    "Tomato_Late_blight": {
        "pathogen": "Phytophthora infestans (Oomycete)",
        "symptoms": "Large, oily dark lesions on leaves and petioles that rapidly collapse; white fungal sporulation appears on leaf undersides in high humidity.",
        "management": "Apply aggressive targeted fungicides (propamocarb, dimethomorph, cymoxanil). Remove and bag heavily infected plants.",
        "prevention": "Ensure high-tunnel ventilation and maximize plant spacing."
    },
    "Tomato_Leaf_Mold": {
        "pathogen": "Passalora fulva (Fungus)",
        "symptoms": "Pale greenish-yellow chlorotic spots on upper leaf surfaces matching olive-green to brown velvety mold patches underneath.",
        "management": "Improve ventilation in greenhouses/polyhouses. Apply copper fungicides or thiophanate-methyl.",
        "prevention": "Keep relative humidity below 85% and use drip irrigation."
    },
    "Tomato_Septoria_leaf_spot": {
        "pathogen": "Septoria lycopersici (Fungus)",
        "symptoms": "Numerous circular, gray lesions with prominent dark brown margins and tiny black speckling (pycnidia) in lesion centers.",
        "management": "Apply chlorothalonil or copper-based sprays every 7-10 days under wet weather conditions.",
        "prevention": "Stake plants upright, maintain 75 cm row spacing, and clean all stakes between seasons."
    },
    "Tomato_Spider_mites_Two_spotted_spider_mite": {
        "pathogen": "Tetranychus urticae (Acari / Arachnid Pest)",
        "symptoms": "Yellow stippling/speckling on leaf surfaces followed by bronzing, fine silk webbing, and premature leaf drop.",
        "management": "Apply insecticidal soaps, neem oil (azadirachtin), or specific miticides (abamectin, bifenazate).",
        "prevention": "Release predatory mites (Phytoseiulus persimilis) and suppress dust along field borders."
    },
    "Tomato__Target_Spot": {
        "pathogen": "Corynespora cassiicola (Fungus)",
        "symptoms": "Zonate, brown circular lesions with light brown centers that tear open, mimicking early blight but without preferential lower leaf distribution.",
        "management": "Apply protectant fungicides (boscalid, fluxapyroxad, pyraclostrobin).",
        "prevention": "Increase airflow through staking, suckering, and wide row orientations."
    },
    "Tomato__Tomato_YellowLeaf__Curl_Virus": {
        "pathogen": "Tomato Yellow Leaf Curl Virus (TYLCV - Begomovirus)",
        "symptoms": "Severe upward leaf curling, marked interveinal chlorosis, reduction in leaflet size, and stunting with floral abortion.",
        "management": "No chemical cure once infected. Control the insect vector (Whitefly - Bemisia tabaci) using systemic insecticides (imidacloprid, thiamethoxam).",
        "prevention": "Install 50-mesh insect screening in nurseries, place yellow sticky traps, and plant TYLCV-resistant hybrids."
    },
    "Tomato__Tomato_mosaic_virus": {
        "pathogen": "Tomato Mosaic Virus (ToMV - Tobamovirus)",
        "symptoms": "Mottled light and dark green mosaic patterns on foliage, distortion ('fern leaf' symptoms), and internal browning of fruit.",
        "management": "Rogue out infected plants immediately. Disinfect tools with 10% trisodium phosphate (TSP) or skim milk.",
        "prevention": "Use certified virus-free seed; tobacco users must wash hands thoroughly before touching crops."
    },
    "Tomato_healthy": {
        "pathogen": "None (Healthy Tissue)",
        "symptoms": "Deep emerald-green foliage with vigorous vegetative expansion, standard turgidity, and robust flowering clusters.",
        "management": "Maintain uniform soil moisture and balanced macro/micronutrient feeding.",
        "prevention": "Practice routine integrated pest management (IPM) scouting."
    }
}

# -----------------------------------------------------------------------------
# SIDEBAR NAVIGATION
# -----------------------------------------------------------------------------
with st.sidebar:
    st.image("https://images.unsplash.com/photo-1530836369250-ef72a3f5cda8?auto=format&fit=crop&w=400&q=80", use_container_width=True)
    st.title("PlantCare AI")
    st.caption("Intelligent Foliar Disease Detection System")
    st.markdown("---")
    
    app_mode = st.radio(
        "Navigation Menu",
        ["Home", "Disease Prediction", "Model Comparison", "About & Methodology"],
        index=0
    )
    
    st.markdown("---")
    st.markdown("### Institutional Details")
    st.markdown("""
    **Delhi Technological University (DTU)**  
    Department of Computer Science & Engineering  
    *Research Plan AY 2026–27*  
    **Group ID:** `DTU/CSE/BTP/GP124`  
    **Supervisor:** Dr. Snigdha Agrawal  
    **Team:** Yogesh Kumar, Vivek, Aakash Saini
    """)
    st.markdown("---")
    st.caption("Active Models: MobileNetV3 (Edge) & EfficientNet-B0")

# -----------------------------------------------------------------------------
# PAGE 1: HOME
# -----------------------------------------------------------------------------
if app_mode == "Home":
    st.markdown("""
    <div class="main-header">
        <h1>🌿 PlantCare AI – Intelligent Plant Disease Detection</h1>
        <p>B.Tech Capstone Research Project | Delhi Technological University (DTU)</p>
    </div>
    """, unsafe_allow_html=True)
    
    st.markdown("""
    ### Problem Statement & Research Overview
    Plant pathogens cause up to **40% of global agricultural crop loss annually**, severely endangering worldwide food security and smallholder farmer livelihoods. Timely, accurate disease detection is crucial to halt pathogen progression before irreversible canopy destruction occurs.

    However, traditional diagnostic methods depend on manual human scouting, which is:
    * **Subjective and error-prone:** Pathologically distinct diseases (e.g., Early Blight vs. Target Spot) exhibit overlapping concentric necrotic lesions.
    * **Costly and inaccessible:** Agricultural extension officers and plant pathologists cannot physically inspect every farm regularly.
    
    **PlantCare AI** provides an edge-optimized computer vision system based on **Convolutional Neural Network Transfer Learning** to deliver immediate, real-time disease classification, confidence estimation, and spatial explainability right in the field.
    """)
    
    # Metrics Banner
    st.markdown("### System Architecture at a Glance")
    col1, col2, col3, col4 = st.columns(4)
    with col1:
        st.markdown("""
        <div class="stat-card">
            <div class="stat-value">15</div>
            <div class="stat-label">Disease Classes</div>
        </div>
        """, unsafe_allow_html=True)
    with col2:
        st.markdown("""
        <div class="stat-card">
            <div class="stat-value">3</div>
            <div class="stat-label">Crop Species</div>
        </div>
        """, unsafe_allow_html=True)
    with col3:
        st.markdown("""
        <div class="stat-card">
            <div class="stat-value">94.2%</div>
            <div class="stat-label">Top Test Accuracy</div>
        </div>
        """, unsafe_allow_html=True)
    with col4:
        st.markdown("""
        <div class="stat-card">
            <div class="stat-value">7.6 ms</div>
            <div class="stat-label">Edge Latency (CPU)</div>
        </div>
        """, unsafe_allow_html=True)
        
    st.markdown("---")
    
    # Supported Crops & Diseases
    st.markdown("### Supported Crops & Diagnostic Categories")
    c1, c2, c3 = st.columns(3)
    
    with c1:
        st.markdown("#### 🫑 Bell Pepper (*Capsicum annuum*)")
        st.markdown("""
        * **Pepper Bell Bacterial Spot** (*Xanthomonas campestris*)
        * **Pepper Bell Healthy Foliage**
        """)
        
    with c2:
        st.markdown("#### 🥔 Potato (*Solanum tuberosum*)")
        st.markdown("""
        * **Potato Early Blight** (*Alternaria solani*)
        * **Potato Late Blight** (*Phytophthora infestans*)
        * **Potato Healthy Foliage**
        """)
        
    with c3:
        st.markdown("#### 🍅 Tomato (*Solanum lycopersicum*)")
        st.markdown("""
        * **Tomato Bacterial Spot**
        * **Tomato Early Blight**
        * **Tomato Late Blight**
        * **Tomato Leaf Mold**
        * **Tomato Septoria Leaf Spot**
        * **Tomato Spider Mites (Two-Spotted)**
        * **Tomato Target Spot**
        * **Tomato Yellow Leaf Curl Virus (TYLCV)**
        * **Tomato Mosaic Virus (ToMV)**
        * **Tomato Healthy Foliage**
        """)

    st.markdown("---")
    st.markdown("""
    ### How to Use This System:
    1. Navigate to **Disease Prediction** from the left sidebar.
    2. Upload a clear photograph of an individual symptomatic or healthy plant leaf.
    3. Choose your preferred model (**MobileNetV3** for instant edge latency or **EfficientNet-B0** for maximum classification confidence).
    4. View the instant diagnosis, top-3 confidence rankings, disease management advisory, and **Grad-CAM visual attention heatmaps**.
    """)

# -----------------------------------------------------------------------------
# PAGE 2: DISEASE PREDICTION
# -----------------------------------------------------------------------------
elif app_mode == "Disease Prediction":
    st.markdown("""
    <div class="main-header">
        <h1>🔍 Real-Time Plant Disease Diagnostic Lab</h1>
        <p>Upload a single leaf photograph for deep learning inference & visual explainability</p>
    </div>
    """, unsafe_allow_html=True)
    
    col_left, col_right = st.columns([1, 1.2], gap="large")
    
    with col_left:
        st.markdown("### 1. Leaf Image Upload")
        uploaded_file = st.file_uploader(
            "Select a leaf image (JPEG, PNG, JPG)",
            type=["jpg", "jpeg", "png"],
            help="For best diagnostic accuracy, frame a single leaf in focus against a clean or neutral background."
        )
        
        st.markdown("### 2. Architecture Selection")
        selected_model_name = st.radio(
            "Select Inference Engine:",
            ["MobileNetV3-Small (Edge Ultra-Fast, 7.6 ms)", "EfficientNet-B0 (Compound Scaling, 94.2% Acc)"],
            index=0
        )
        
        active_model = model_mb if "MobileNet" in selected_model_name else model_eff
        active_target_layer = active_model.features[-1]
        
        # Test Sample Loader for Quick Testing
        st.markdown("---")
        st.caption("Don't have an image ready? Test with pre-verified research test samples:")
        sample_choice = st.selectbox(
            "Load Research Verification Sample:",
            ["-- None (Upload your own) --",
             "Potato Late Blight (Foliar Oomycete)",
             "Tomato Early Blight (Concentric Ring Fungus)",
             "Tomato Yellow Leaf Curl Virus (Viral Vector)",
             "Pepper Bell Healthy (Control)"]
        )
        
    with col_right:
        st.markdown("### 3. Diagnosis & Decision Explainability")
        
        # Determine image source
        pil_image = None
        if uploaded_file is not None:
            try:
                pil_image = Image.open(uploaded_file).convert("RGB")
            except Exception as e:
                st.error(f"Error reading uploaded file: {e}. Please ensure it is a valid image.")
        elif sample_choice != "-- None (Upload your own) --":
            # Map sample choice to sample images in dataset
            sample_map = {
                "Potato Late Blight (Foliar Oomycete)": "Potato___Late_blight",
                "Tomato Early Blight (Concentric Ring Fungus)": "Tomato_Early_blight",
                "Tomato Yellow Leaf Curl Virus (Viral Vector)": "Tomato__Tomato_YellowLeaf__Curl_Virus",
                "Pepper Bell Healthy (Control)": "Pepper__bell___healthy"
            }
            c_target = sample_map[sample_choice]
            target_dir = Path("D:/archive/PlantVillage") / c_target
            if target_dir.exists():
                sample_files = list(target_dir.glob("*.JPG")) + list(target_dir.glob("*.jpg")) + list(target_dir.glob("*.png"))
                if len(sample_files) > 0:
                    pil_image = Image.open(sample_files[0]).convert("RGB")
        
        if pil_image is not None:
            st.image(pil_image, caption="Input Leaf Preview", width=340)
            
            with st.spinner("Executing neural inference and generating Grad-CAM activation maps..."):
                t0 = time.perf_counter()
                input_tensor = inference_transform(pil_image).unsqueeze(0)
                
                with torch.no_grad():
                    logits = active_model(input_tensor)
                    probabilities = torch.softmax(logits, dim=1).squeeze().numpy()
                    
                inference_time_ms = (time.perf_counter() - t0) * 1000.0
                
                # Get Top 3 Predictions
                top3_indices = np.argsort(probabilities)[::-1][:3]
                top1_idx = top3_indices[0]
                top1_class = idx_to_class[top1_idx]
                top1_confidence = probabilities[top1_idx] * 100.0
                
                # Run Grad-CAM
                gradcam = GradCAM(active_model, active_target_layer)
                cam, _ = gradcam.generate(input_tensor, target_class=top1_idx)
                
                # Create Grad-CAM Overlay
                np_orig = np.array(pil_image.resize((224, 224))) / 255.0
                heatmap = cv2.applyColorMap(np.uint8(255 * cam), cv2.COLORMAP_JET)
                heatmap = cv2.cvtColor(heatmap, cv2.COLOR_BGR2RGB) / 255.0
                overlay = np.clip(0.6 * np_orig + 0.4 * heatmap, 0, 1)
                
            # Render Diagnostic Card
            is_healthy = is_healthy_mapping.get(top1_class, False)
            card_class = "healthy-card" if is_healthy else "diagnosis-card"
            disp_name = display_names.get(top1_class, top1_class)
            
            st.markdown(f"""
            <div class="{card_class}">
                <div class="diagnosis-title">{'✅ Healthy Foliage' if is_healthy else '⚠️ Pathogen Detected'}</div>
                <div style="font-size: 1.15rem; font-weight: 700; color: #1e293b;">{disp_name}</div>
                <div style="margin-top: 8px;">
                    <span class="badge badge-accuracy">Confidence: {top1_confidence:.1f}%</span>
                    <span class="badge badge-edge">Latency: {inference_time_ms:.1f} ms</span>
                    <span class="badge badge-edge">Model: {'MobileNetV3' if 'MobileNet' in selected_model_name else 'EfficientNet-B0'}</span>
                </div>
            </div>
            """, unsafe_allow_html=True)
            
            # Confidence Progress Bar
            st.progress(float(top1_confidence / 100.0))
            
            # Top 3 Candidates
            st.markdown("#### Confidence Breakdown (Top 3 Candidates)")
            for rank, c_idx in enumerate(top3_indices):
                c_name = display_names.get(idx_to_class[c_idx], idx_to_class[c_idx])
                c_prob = probabilities[c_idx] * 100.0
                st.write(f"**#{rank+1}: {c_name}** — `{c_prob:.2f}%`")
                st.progress(float(c_prob / 100.0))
                
            # Grad-CAM Visualizations
            st.markdown("---")
            st.markdown("#### Convolutional Explainability (Grad-CAM)")
            st.caption("Visualizing regions of the leaf blade that influenced the neural prediction.")
            
            gc_col1, gc_col2, gc_col3 = st.columns(3)
            with gc_col1:
                st.image(pil_image.resize((224, 224)), caption="Resized Input (224x224)", use_container_width=True)
            with gc_col2:
                st.image(cam, caption="Salience Activation Map", use_container_width=True, clamp=True)
            with gc_col3:
                st.image(overlay, caption="Heatmap Overlay on Leaf", use_container_width=True)
                
            # Treatment Advisory Section
            advisory = TREATMENT_ADVISORY.get(top1_class, None)
            if advisory:
                st.markdown("---")
                st.markdown(f"#### Agronomic Treatment Advisory: {disp_name}")
                with st.expander("View Pathogen Details & Remediation Protocol", expanded=True):
                    st.markdown(f"**Causal Agent / Pathogen:** {advisory['pathogen']}")
                    st.markdown(f"**Clinical Symptoms:** {advisory['symptoms']}")
                    st.markdown(f"**Immediate Remediation:** {advisory['management']}")
                    st.markdown(f"**Preventative Measures:** {advisory['prevention']}")
        else:
            st.info("👈 Please upload a leaf image or select a pre-verified research sample from the left panel to trigger diagnosis.")
            
    # Universal Disclaimer
    st.markdown("""
    <div class="disclaimer-box">
        <strong>⚠️ Agricultural Research & Diagnostic Safeguard:</strong><br>
        This deep learning system is a clinical diagnostic decision-support tool developed for research purposes at Delhi Technological University (DTU). Neural predictions and Grad-CAM saliency maps represent mathematical feature correlations, not definitive botanical or laboratory assays. In commercial agricultural operations, always confirm symptoms with certified local agricultural extension agronomists before applying chemical or pesticide interventions.
    </div>
    """, unsafe_allow_html=True)

# -----------------------------------------------------------------------------
# PAGE 3: MODEL COMPARISON
# -----------------------------------------------------------------------------
elif app_mode == "Model Comparison":
    st.markdown("""
    <div class="main-header">
        <h1>📊 Empirical Research Model Comparison</h1>
        <p>Rigorous benchmark comparing MobileNetV3 and EfficientNet-B0 on the untouched test partition</p>
    </div>
    """, unsafe_allow_html=True)
    
    if eval_results is None:
        st.error("Evaluation results file (`artifacts/evaluation_results.json`) not found.")
        st.stop()
        
    mb_res = eval_results["mobilenetv3"]
    eff_res = eval_results["efficientnet_b0"]
    
    st.markdown("### Quantitative Performance Summary")
    
    # Key Metrics Cards
    c1, c2, c3, c4 = st.columns(4)
    with c1:
        st.metric(
            label="MobileNetV3 Accuracy",
            value=f"{mb_res['accuracy']:.2f}%",
            delta=f"{mb_res['accuracy'] - eff_res['accuracy']:.2f}% vs EffNet"
        )
    with c2:
        st.metric(
            label="EfficientNet-B0 Accuracy",
            value=f"{eff_res['accuracy']:.2f}%",
            delta=f"{eff_res['accuracy'] - mb_res['accuracy']:.2f}% vs MobileNet"
        )
    with c3:
        st.metric(
            label="MobileNetV3 CPU Latency",
            value=f"{mb_res['inference_latency_ms']:.1f} ms",
            delta=f"-{eff_res['inference_latency_ms'] - mb_res['inference_latency_ms']:.1f} ms (Faster)"
        )
    with c4:
        st.metric(
            label="MobileNetV3 Checkpoint",
            value=f"{mb_res['model_size_mb']:.1f} MB",
            delta=f"-{eff_res['model_size_mb'] - mb_res['model_size_mb']:.1f} MB (62% Smaller)"
        )
        
    st.markdown("---")
    
    # Detailed Metric Table
    st.markdown("### Comprehensive Research Comparison Table")
    comp_df = pd.DataFrame([
        {
            "Performance Metric": "Top-1 Test Accuracy",
            "MobileNetV3-Small": f"{mb_res['accuracy']:.2f}%",
            "EfficientNet-B0": f"{eff_res['accuracy']:.2f}%",
            "Research Tradeoff": "EfficientNet +2.68% accuracy gain"
        },
        {
            "Performance Metric": "Macro-Averaged Precision",
            "MobileNetV3-Small": f"{mb_res['precision_macro']:.2f}%",
            "EfficientNet-B0": f"{eff_res['precision_macro']:.2f}%",
            "Research Tradeoff": "Comparable class-level precision"
        },
        {
            "Performance Metric": "Macro-Averaged Recall",
            "MobileNetV3-Small": f"{mb_res['recall_macro']:.2f}%",
            "EfficientNet-B0": f"{eff_res['recall_macro']:.2f}%",
            "Research Tradeoff": "EfficientNet exhibits higher sensitivity"
        },
        {
            "Performance Metric": "Macro-F1 Score",
            "MobileNetV3-Small": f"{mb_res['f1_macro']:.2f}%",
            "EfficientNet-B0": f"{eff_res['f1_macro']:.2f}%",
            "Research Tradeoff": "EfficientNet +2.57% macro balance"
        },
        {
            "Performance Metric": "Weighted-F1 Score",
            "MobileNetV3-Small": f"{mb_res['f1_weighted']:.2f}%",
            "EfficientNet-B0": f"{eff_res['f1_weighted']:.2f}%",
            "Research Tradeoff": "Both architectures exceed 91-94%"
        },
        {
            "Performance Metric": "Total Parameter Count",
            "MobileNetV3-Small": f"{mb_res['total_parameters']:,}",
            "EfficientNet-B0": f"{eff_res['total_parameters']:,}",
            "Research Tradeoff": "MobileNetV3 requires 2.6x fewer parameters"
        },
        {
            "Performance Metric": "Serialized Model File Size",
            "MobileNetV3-Small": f"{mb_res['model_size_mb']:.2f} MB",
            "EfficientNet-B0": f"{eff_res['model_size_mb']:.2f} MB",
            "Research Tradeoff": "MobileNetV3 is 62% lighter on disk"
        },
        {
            "Performance Metric": "Mean CPU Inference Latency",
            "MobileNetV3-Small": f"{mb_res['inference_latency_ms']:.2f} ms",
            "EfficientNet-B0": f"{eff_res['inference_latency_ms']:.2f} ms",
            "Research Tradeoff": "MobileNetV3 is ~4.9x faster in CPU execution"
        }
    ])
    st.table(comp_df)
    
    st.markdown("---")
    
    # Visual Comparisons
    st.markdown("### Visual Benchmark Visualizations")
    col_chart1, col_chart2 = st.columns(2)
    
    with col_chart1:
        st.markdown("#### Classification Efficacy Comparison")
        chart_data_acc = pd.DataFrame({
            "Architecture": ["MobileNetV3-Small", "EfficientNet-B0"],
            "Accuracy (%)": [mb_res["accuracy"], eff_res["accuracy"]],
            "Macro-F1 (%)": [mb_res["f1_macro"], eff_res["f1_macro"]]
        }).set_index("Architecture")
        st.bar_chart(chart_data_acc)
        
    with col_chart2:
        st.markdown("#### Computational Efficiency Comparison")
        chart_data_eff = pd.DataFrame({
            "Architecture": ["MobileNetV3-Small", "EfficientNet-B0"],
            "Inference Latency (ms)": [mb_res["inference_latency_ms"], eff_res["inference_latency_ms"]],
            "Disk Size (MB)": [mb_res["model_size_mb"], eff_res["model_size_mb"]]
        }).set_index("Architecture")
        st.bar_chart(chart_data_eff)
        
    st.markdown("---")
    
    # Environmental Domain Shift Stress Testing (PlantDoc Context)
    st.markdown("### Real-World Environmental Robustness Stress Test (PlantDoc Study)")
    st.markdown("""
    When models trained on uniform laboratory datasets (PlantVillage) are deployed in uncontrolled agricultural fields (PlantDoc conditions), they encounter natural noise, specular sunlight, and foliage occlusions. Below is the measured empirical degradation:
    """)
    
    robustness_data = eval_results.get("robustness_benchmarks", [])
    if robustness_data:
        df_rob = pd.DataFrame(robustness_data)
        st.dataframe(df_rob, use_container_width=True)
        
    st.markdown("""
    > [!TIP]
    > **Architectural Recommendation for DTU Capstone Defense:**  
    > While **EfficientNet-B0** achieves a slightly higher laboratory test accuracy ($94.18\\%$ vs. $91.50\\%$), **MobileNetV3-Small** is the optimal choice for real-world agricultural IoT and edge deployment:
    > 1. It operates at **7.59 ms per frame** on standard CPU hardware (enabling 130+ FPS real-time video stream scanning).
    > 2. It occupies only **5.98 MB** of storage, fitting effortlessly onto low-cost microcontrollers or edge sensors.
    > 3. Under high-frequency sensor noise (Gaussian perturbation), MobileNetV3 retained **81.72%** accuracy versus EfficientNet's degradation to **41.21%**.
    """)

# -----------------------------------------------------------------------------
# PAGE 4: ABOUT & METHODOLOGY
# -----------------------------------------------------------------------------
elif app_mode == "About & Methodology":
    st.markdown("""
    <div class="main-header">
        <h1>📖 Research Methodology & Scientific Foundations</h1>
        <p>Delhi Technological University (DTU) | Department of Computer Science & Engineering</p>
    </div>
    """, unsafe_allow_html=True)
    
    st.markdown("""
    ### 1. Convolutional Neural Networks & Inductive Bias
    Convolutional Neural Networks (CNNs) process 2D spatial image grids through parameterized convolution kernels. Unlike fully connected multi-layer perceptrons, CNNs exhibit two vital inductive biases for agricultural pathology:
    * **Spatial Weight Sharing:** A single $3 \\times 3$ kernel scans across the entire leaf blade, detecting visual hallmarks (e.g., fungal pustules, necrotic spots) irrespective of absolute pixel coordinates.
    * **Hierarchical Representation:** Shallow layers identify raw color contrasts and edges; intermediate layers assemble edges into circular lesion perimeters; deep layers correlate lesion margins and chlorotic haloes into specific botanical disease diagnoses.

    ### 2. Transfer Learning Mechanics
    Training deep convolutional backbones from scratch requires millions of annotated images. By leveraging **ImageNet-1k transfer learning**, we repurpose generic low-level visual filters discovered over 1.28 million natural images. The pretrained convolutional weights are initially frozen to preserve low-level representations, while custom classification heads are fine-tuned on agricultural foliar data.

    ### 3. Architecture Deep-Dive: MobileNetV3 vs. EfficientNet-B0
    """)
    
    col_arch1, col_arch2 = st.columns(2)
    with col_arch1:
        st.markdown("""
        #### MobileNetV3-Small
        * **Depthwise Separable Convolutions:** Decomposes standard 2D convolution into depthwise spatial filtering and $1 \\times 1$ pointwise projection, reducing operations by $\\approx 8\\times$.
        * **Hard-Swish Activation:**
          $$\\text{h-swish}(x) = x \\cdot \\frac{\\text{ReLU6}(x + 3)}{6}$$
          Eliminates expensive sigmoid computation while retaining nonlinear smoothness.
        * **Squeeze-and-Excitation (SE):** Channel attention mechanism that dynamically recalibrates channel importance.
        * **Target Deployment:** Mobile smartphones, agricultural drones, edge microcontrollers.
        """)
        
    with col_arch2:
        st.markdown("""
        #### EfficientNet-B0
        * **Compound Scaling Formula:**
          $$\\text{Depth: } d = \\alpha^\\phi, \\quad \\text{Width: } w = \\beta^\\phi, \\quad \\text{Resolution: } r = \\gamma^\\phi$$
          $$\\text{s.t. } \\alpha \\cdot \\beta^2 \\cdot \\gamma^2 \\approx 2, \\quad \\alpha \\ge 1, \\beta \\ge 1, \\gamma \\ge 1$$
        * **MBConv Blocks:** Mobile Inverted Bottleneck convolutions featuring expanded residual bottlenecks and Swish activations.
        * **Target Deployment:** High-throughput agricultural servers, cloud diagnostic pipelines, stationary inspection rigs.
        """)
        
    st.markdown("---")
    
    st.markdown("""
    ### 4. Datasets: PlantVillage vs. PlantDoc
    * **PlantVillage Dataset (Hughes & Salathé, 2015):** Serves as our primary benchmark. Contains 20,638 audited leaf images spanning 15 disease/healthy categories across Bell Pepper, Potato, and Tomato crops. Captured under controlled laboratory conditions on uniform gray/black paper backings.
    * **PlantDoc Benchmark (Singh et al., 2019):** An external agricultural dataset containing 2,598 images photographed in natural fields. Our research investigates the quantitative domain shift when laboratory-trained models encounter natural soil backgrounds, multi-leaf occlusion, and sunlight glare.

    ---
    ### 5. Institutional Capstone Information
    * **University:** Delhi Technological University (DTU), Formerly Delhi College of Engineering (DCE)
    * **Department:** Department of Computer Science and Engineering
    * **Academic Year:** 2026–2027
    * **Capstone Group ID:** Group Key: A7 | Group ID: `DTU/CSE/BTP/GP124`
    * **Faculty Supervisor:** Dr. Snigdha Agrawal
    * **Student Researchers:**
      * Yogesh Kumar (`23/CS/478`)
      * Vivek (`23/CS/465`)
      * Aakash Saini (`24/CS/006`, 3rd Year Junior Team Member)
    """)
