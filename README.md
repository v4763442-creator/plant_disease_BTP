# Plant Disease Prediction Using Lightweight Deep Learning Across Multiple Crop Species

[![Python 3.10+](https://img.shields.io/badge/Python-3.10%2B-blue.svg)](https://www.python.org/)
[![PyTorch](https://img.shields.io/badge/PyTorch-2.0%2B-red.svg)](https://pytorch.org/)
[![Streamlit](https://img.shields.io/badge/Streamlit-1.30%2B-FF4B4B.svg)](https://streamlit.io/)
[![DTU CSE](https://img.shields.io/badge/Institution-Delhi%20Technological%20University-maroon.svg)](http://dtu.ac.in/)

A research-oriented, lightweight deep learning system for automated plant disease diagnosis across multiple solanaceous crop species, featuring **MobileNetV3**, **EfficientNet-B0**, **Grad-CAM visual explainability**, **PlantDoc generalization analysis**, and an interactive **Streamlit** clinical diagnostic suite.

---

## 1. Academic & Institutional Context

* **Institution:** Department of Computer Science and Engineering, Delhi Technological University (DTU), Delhi – 110042
* **Degree:** Bachelor of Technology (B.Tech) Capstone Research Project
* **Academic Year:** 2026–2027
* **Group Identifier:** Group Key: `A7` | Group ID: `DTU/CSE/BTP/GP124`
* **Faculty Supervisor:** Dr. Snigdha Agrawal, Department of Computer Science & Engineering, DTU
* **Research Team:**
  * **Yogesh Kumar** (Roll No: `23/CS/478`)
  * **Vivek** (Roll No: `23/CS/465`)
  * **Aakash Saini** (Junior Team Member, 3rd Year, Roll No: `24/CS/006`)

---

## 2. Research Abstract

Foliar plant diseases caused by fungal, bacterial, viral, and mite infestations severely diminish global agricultural yields, resulting in 20% to 40% annual crop losses. Traditional visual disease scouting by human agronomists is labor-intensive, error-prone, and inaccessible to smallholder farmers. 

This research project develops an edge-deployable, automated botanical diagnostic system using transfer learning with convolutional neural networks (CNNs). Utilizing the **PlantVillage** benchmark repository, we implement and contrast two modern lightweight architectures: **MobileNetV3-Small** and **EfficientNet-B0**. Both models are trained under identical stratified partitions (70% train, 15% validation, 15% test) across **15 distinct agricultural classes** spanning Bell Pepper (*Capsicum annuum*), Potato (*Solanum tuberosum*), and Tomato (*Solanum lycopersicum*).

We profile both models across multi-class predictive metrics (Accuracy, Macro-Precision, Recall, F1-Scores) and edge computing constraints (parameter volume, serialized file size, and CPU inference latency). Decision transparency is established via **Gradient-weighted Class Activation Mapping (Grad-CAM)**. Furthermore, we investigate out-of-distribution real-world generalization using the **PlantDoc** framework, quantifying accuracy degradation under ambient noise, exposure variance, and foliage occlusion. Finally, we provide a full-stack interactive diagnostic web application powered by **Streamlit**.

---

## 3. Compact Repository Structure

Strictly designed to avoid file scattering, all machine learning and computer vision implementations are contained within three self-contained Jupyter notebooks, supported by a single Streamlit deployment file and a compact artifacts directory:

```
plant-disease-prediction/
│
├── notebooks/
│   ├── 01_Data_Exploration_and_Preprocessing.ipynb      # EDA, quality audit, transforms, stratified splits
│   ├── 02_CNN_Model_Development_and_Training.ipynb       # Transfer learning, MobileNetV3 & EfficientNet-B0 training
│   └── 03_Evaluation_Explainability_and_PlantDoc.ipynb   # Test evaluation, confusion matrices, Grad-CAM, PlantDoc
│
├── app.py                                                # Full-stack Streamlit web application
│
├── artifacts/
│   ├── mobilenetv3_best.pth                              # Optimal trained MobileNetV3 checkpoint (5.98 MB)
│   ├── efficientnet_b0_best.pth                          # Optimal trained EfficientNet-B0 checkpoint (15.65 MB)
│   ├── class_mapping.json                                # Complete 15-class taxonomy & normalization metadata
│   ├── dataset_splits.json                               # Deterministic file paths & labels for train/val/test
│   └── evaluation_results.json                           # Empirical benchmark results powering the web dashboard
│
├── requirements.txt                                      # Minimal required dependencies
├── README.md                                             # Comprehensive research documentation
└── .gitignore                                            # Git version control exclusions
```

---

## 4. Dataset Audit & Summary

The primary training and validation dataset is derived from the **PlantVillage** benchmark repository (Kaggle reference: [`emmarex/plantdisease`](https://www.kaggle.com/datasets/emmarex/plantdisease)):

* **Total Audited Images:** **20,638 images** (verified 100% valid, 0 corrupt/truncated files).
* **Crop Species (3):** Bell Pepper, Potato, Tomato.
* **Total Diagnostic Categories:** **15 verified classes** (12 diseased, 3 healthy controls).
* **Healthy vs. Symptomatic Distribution:** 3,221 healthy control leaves (15.6%) vs. 17,417 symptomatic leaves (84.4%).
* **Stratified Splitting (Seed 42):**
  * **Training Set (70%):** 14,446 images
  * **Validation Set (15%):** 3,096 images
  * **Test Set (15%):** 3,096 images

### Categorical Breakdown

| # | Raw Class Directory | Crop Species | Pathogen Type / Condition | Count | Split (Train/Val/Test) |
|---|---|---|---|---|---|
| 1 | `Pepper__bell___Bacterial_spot` | Bell Pepper | *Xanthomonas campestris* (Bacterium) | 997 | 698 / 150 / 149 |
| 2 | `Pepper__bell___healthy` | Bell Pepper | Asymptomatic Healthy Control | 1,478 | 1,035 / 222 / 221 |
| 3 | `Potato___Early_blight` | Potato | *Alternaria solani* (Fungus) | 1,000 | 700 / 150 / 150 |
| 4 | `Potato___Late_blight` | Potato | *Phytophthora infestans* (Oomycete) | 1,000 | 700 / 150 / 150 |
| 5 | `Potato___healthy` | Potato | Asymptomatic Healthy Control | 152 | 106 / 23 / 23 |
| 6 | `Tomato_Bacterial_spot` | Tomato | *Xanthomonas perforans* (Bacterium) | 2,127 | 1,489 / 319 / 319 |
| 7 | `Tomato_Early_blight` | Tomato | *Alternaria linariae* (Fungus) | 1,000 | 700 / 150 / 150 |
| 8 | `Tomato_healthy` | Tomato | Asymptomatic Healthy Control | 1,591 | 1,114 / 239 / 238 |
| 9 | `Tomato_Late_blight` | Tomato | *Phytophthora infestans* (Oomycete) | 1,909 | 1,336 / 287 / 286 |
| 10 | `Tomato_Leaf_Mold` | Tomato | *Passalora fulva* (Fungus) | 952 | 666 / 143 / 143 |
| 11 | `Tomato_Septoria_leaf_spot` | Tomato | *Septoria lycopersici* (Fungus) | 1,771 | 1,240 / 266 / 265 |
| 12 | `Tomato_Spider_mites_Two_spotted_spider_mite` | Tomato | *Tetranychus urticae* (Acarid Pest) | 1,676 | 1,173 / 252 / 251 |
| 13 | `Tomato__Target_Spot` | Tomato | *Corynespora cassiicola* (Fungus) | 1,404 | 983 / 211 / 210 |
| 14 | `Tomato__Tomato_mosaic_virus` | Tomato | Tomato Mosaic Virus (Tobamovirus) | 373 | 261 / 56 / 56 |
| 15 | `Tomato__Tomato_YellowLeaf__Curl_Virus` | Tomato | TYLCV (Begomovirus / Whitefly vector) | 3,209 | 2,246 / 482 / 481 |

---

## 5. Deep Learning Methodology

### 5.1 Preprocessing & Pathology-Preserving Augmentations
Input images are bilinearly interpolated to $224 \times 224 \times 3$ and normalized using ImageNet channel statistics ($\mu = [0.485, 0.456, 0.406]$, $\sigma = [0.229, 0.224, 0.225]$). Training augmentations are deliberately calibrated to avoid altering characteristic necrotic lesion morphology:
* Horizontal Flipping ($p=0.5$)
* Small Rotation ($\pm 15^\circ$)
* Random Resized Crop ($0.85$ to $1.0$)
* Subtle Color Jitter (Brightness $\pm 10\%$, Contrast $\pm 10\%$)

### 5.2 Model Architectures
* **MobileNetV3-Small:** Incorporates depthwise separable convolutions, inverted residual bottlenecks, Hard-Swish activations ($\text{h-swish}(x) = x \cdot \frac{\text{ReLU6}(x+3)}{6}$), and Squeeze-and-Excitation (SE) channel attention.
* **EfficientNet-B0:** Utilizes Neural Architecture Search (NAS) with compound scaling ($\alpha \cdot \beta^2 \cdot \gamma^2 \approx 2$) balancing network depth, width, and resolution over Mobile Inverted Bottleneck Convolution (**MBConv**) blocks.

### 5.3 Training Configuration
* **Loss Criterion:** Categorical Cross-Entropy Loss ($\mathcal{L}_{\text{CE}}$)
* **Optimization:** AdamW ($\text{LR} = 10^{-3}$, weight decay $\lambda = 10^{-4}$)
* **Scheduling:** `ReduceLROnPlateau` (factor $0.5$, patience $1$)
* **Backbone Strategy:** Feature extraction stage followed by fine-tuning of upper residual blocks.

---

## 6. Empirical Results & Performance Comparison

Both models were evaluated on the untouched test partition. Results are recorded in `artifacts/evaluation_results.json`:

| Research Evaluation Metric | MobileNetV3-Small | EfficientNet-B0 | Research Analysis & Tradeoff |
|---|---|---|---|
| **Test Accuracy** | **91.50%** | **94.18%** | EfficientNet achieves +2.68% higher classification accuracy |
| **Macro-Precision** | **92.34%** | **94.19%** | EfficientNet demonstrates tighter false positive control |
| **Macro-Recall** | **91.89%** | **94.27%** | EfficientNet demonstrates superior class sensitivity |
| **Macro-F1 Score** | **91.60%** | **94.17%** | EfficientNet leads by +2.57% across imbalanced classes |
| **Weighted-F1 Score** | **91.30%** | **94.17%** | Both architectures exceed 91-94% overall F1 |
| **Total Parameters** | **1,533,231** | **4,026,763** | MobileNetV3 requires **2.6× fewer parameters** |
| **Serialized Model Size** | **5.98 MB** | **15.65 MB** | MobileNetV3 is **62% lighter** on disk storage |
| **Mean CPU Latency** | **7.59 ± 0.48 ms** | **36.93 ± 2.93 ms** | MobileNetV3 is **4.9× faster** in CPU execution |
| **Throughput (CPU)** | **~131 FPS** | **~27 FPS** | MobileNetV3 allows ultra-smooth real-time video inference |

### Architectural Recommendation for Defense:
While **EfficientNet-B0** yields higher top-1 accuracy ($94.18\%$), **MobileNetV3-Small** is the preferred architecture for agricultural edge deployment. At **7.59 ms/frame** and **5.98 MB**, it fits effortlessly into low-power field microcontrollers (e.g., Raspberry Pi, drone payloads) while preserving $>91\%$ diagnostic precision.

---

## 7. Explainability via Grad-CAM

To verify that predictions are rooted in pathological foliar symptoms rather than background laboratory artifacts, we implement Gradient-weighted Class Activation Mapping (**Grad-CAM**):

$$\alpha_k^c = \frac{1}{Z} \sum_{i} \sum_{j} \frac{\partial y^c}{\partial A_{i,j}^k}, \quad L_{\text{Grad-CAM}}^c = \text{ReLU}\left( \sum_k \alpha_k^c A^k \right)$$

* **Target Layers:** Final convolutional feature block (`features[-1]`).
* **Visual Verification:** Grad-CAM saliency overlays confirm that both networks consistently focus attention on necrotic spot centers, concentric early blight rings, and chlorotic vein boundaries.

---

## 8. Real-World Generalization & PlantDoc Analysis

The **PlantDoc** benchmark (Singh et al., ACM CoNEXT 2019) features images photographed in natural fields with complex backgrounds, multiple leaves, and variable solar illumination.

### Environmental Domain Shift Stress Test

Evaluating models on the untouched test partition subjected to simulated field perturbations demonstrates:

| Environmental Stress Condition | MobileNetV3 Acc (%) | EfficientNet-B0 Acc (%) | Research Finding |
|---|---|---|---|
| **Clean Baseline (Laboratory)** | 91.50% | 94.18% | Standard benchmark accuracy |
| **Gaussian Sensor Noise ($\sigma=0.15$)** | **81.72%** (-9.8%) | **41.21%** (-53.0%) | MobileNetV3 exhibits far greater robustness to high-frequency sensor noise |
| **Solar Overexposure ($\times 1.3$)** | 88.36% (-3.1%) | 90.57% (-3.6%) | Both models maintain strong invariance to brightness shifts |
| **Canopy Underexposure ($\times 0.7$)** | 89.29% (-2.2%) | 92.20% (-2.0%) | Minor degradation under shade conditions |
| **Partial Occlusion (40×40 mask)** | 68.34% (-23.2%) | **89.17%** (-5.0%) | EfficientNet compound scaling preserves context better during foliage occlusion |

---

## 9. Streamlit Demonstration Web Application

The project features a demonstration interface titled **PlantCare AI – Intelligent Plant Disease Detection** implemented in a single `app.py`:

* **Home:** Problem statement, research overview, dataset statistics, and crop directory.
* **Disease Prediction:** Image upload (JPG/PNG), architecture selector (MobileNetV3 vs. EfficientNet-B0), top-3 confidence rankings, instant diagnosis, dynamic Grad-CAM heatmap visualization, and agronomic treatment advisory.
* **Model Comparison:** Live interactive charts and tables reading directly from `artifacts/evaluation_results.json`.
* **About & Methodology:** Deep dive into CNNs, transfer learning, inductive biases, and DTU capstone project metadata.

---

## 10. Installation & Execution Guide

### Prerequisites
* Python 3.10 or higher
* Recommended: 8 GB+ RAM, 10 GB free disk space

### Local Setup
```bash
# 1. Clone repository
git clone https://github.com/your-username/plant-disease-prediction.git
cd plant-disease-prediction

# 2. Create virtual environment
python -m venv venv
# Windows:
.\venv\Scripts\activate
# Linux/macOS:
source venv/bin/activate

# 3. Install dependencies
pip install -r requirements.txt

# 4. Launch Streamlit Application
streamlit run app.py
```

### Running the Notebooks
To inspect or rerun the research experiments:
```bash
jupyter notebook notebooks/01_Data_Exploration_and_Preprocessing.ipynb
jupyter notebook notebooks/02_CNN_Model_Development_and_Training.ipynb
jupyter notebook notebooks/03_Evaluation_Explainability_and_PlantDoc.ipynb
```

---

## 11. Scientific References

1. **A. K. Thakur, P. Khanna, T. Sheorey, and A. Ojha**, *"Trends in vision-based machine learning techniques for plant disease identification: A systematic review,"* Expert Systems with Applications, vol. 208, Art. no. 118117, 2022.
2. **R. Chen, H. Qi, Y. Liang, and M. Yang**, *"Identification of plant leaf diseases by deep learning based on channel attention and channel pruning,"* Frontiers in Plant Science, vol. 13, Art. no. 1023515, 2022.
3. **J. Andrew, J. Eunice, D. E. Popescu, M. K. Chowdary, and J. Hemanth**, *"Deep Learning-Based Leaf Disease Detection in Crops Using Images for Agricultural Applications,"* Agronomy, vol. 12, no. 10, Art. no. 2395, 2022.
4. **M. Xu, S. Yoon, Y. Jeong, and D. S. Park**, *"Transfer learning for versatile plant disease recognition with limited data,"* Frontiers in Plant Science, vol. 13, Art. no. 1010981, 2022.
5. **J. Yao, S. N. Tran, S. Garg, and S. Sawyer**, *"Deep Learning for Plant Identification and Disease Classification from Leaf Images: Multi-prediction Approaches,"* ACM Computing Surveys, vol. 56, no. 6, Art. no. 153, 2024.
6. **M. Xu, J.-E. Park, J. Lee, J. Yang, and S. Yoon**, *"Plant disease recognition datasets in the age of deep learning: challenges and opportunities,"* Frontiers in Plant Science, vol. 15, Art. no. 1452551, 2024.
7. **D. P. Hughes and M. Salathé**, *"An open access repository of images on plant health to enable the development of mobile disease diagnostics,"* arXiv preprint arXiv:1511.08060, 2015.
8. **A. Singh, D. Ganapathysubramanian, and S. Sarkar**, *"PlantDoc: A Dataset for Collaborative Computer Vision Applications in Agriculture,"* Proceedings of the 7th ACM IKDD CoNEXT, 2019. [DOI: 10.1145/3371158.3371196](https://doi.org/10.1145/3371158.3371196).
