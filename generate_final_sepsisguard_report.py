from pathlib import Path
import pymupdf

OUTPUT = Path(r"C:\Users\amala\Downloads\SepsisGuard_Final_Project_Report.pdf")

W, H = 612, 792
NAVY = (31/255, 62/255, 92/255)
TEAL = (38/255, 139/255, 130/255)
RED = (157/255, 54/255, 54/255)
DARK = (28/255, 38/255, 48/255)
MID = (90/255, 105/255, 116/255)
LIGHT = (244/255, 247/255, 249/255)
WHITE = (1, 1, 1)

pdf = pymupdf.open()


def add_page(title=None, section=None):
    page = pdf.new_page(width=W, height=H)
    page.draw_rect(pymupdf.Rect(0, 0, W, H), fill=WHITE, color=None)
    if title:
        page.draw_rect(pymupdf.Rect(0, 0, W, 70), fill=NAVY, color=None)
        page.insert_text((42, 43), title, fontsize=17, fontname="hebo", color=WHITE)
    if section:
        page.insert_text((42, 92), section, fontsize=10, fontname="hebo", color=TEAL)
    page.draw_line(pymupdf.Point(42, 748), pymupdf.Point(570, 748), color=(0.78, 0.78, 0.78), width=0.6)
    page.insert_text((42, 765), f"SepsisGuard Final Project Report  |  {len(pdf) - 1}", fontsize=7.5, fontname="helv", color=MID)
    return page


def textbox(page, x, y, w, h, text, size=9.5, font="helv", color=DARK, lineheight=1.32):
    rect = pymupdf.Rect(x, y, x+w, y+h)
    page.insert_textbox(rect, text, fontsize=size, fontname=font, color=color, lineheight=lineheight, align=0)


def heading(page, y, text, color=NAVY):
    textbox(page, 42, y, 528, 28, text, size=12, font="hebo", color=color)


def paragraph(page, y, text, h=60, size=9.5):
    textbox(page, 42, y, 528, h, text, size=size, font="helv", color=DARK)


def bullets(page, y, items, h=130, size=9.2, gap=8):
    x, w = 42, 528
    line = y
    for item in items:
        page.insert_text((x, line+8), "•", fontsize=10, fontname="helv", color=TEAL)
        lines = pymupdf.get_text_length(item, fontname="helv", fontsize=size)
        textbox(page, x+14, line, w-14, 34, item, size=size)
        line += 28


def table(page, y, headers, rows, widths, row_height=30, font_size=8.2):
    x = 42
    for i, header in enumerate(headers):
        page.draw_rect(pymupdf.Rect(x, y, x+widths[i], y+row_height), fill=NAVY, color=(0.55, 0.62, 0.68))
        textbox(page, x+5, y+5, widths[i]-10, row_height-8, str(header), size=font_size, font="hebo", color=WHITE)
        x += widths[i]
    y += row_height
    for r, row in enumerate(rows):
        fill = (0.96, 0.97, 0.98) if r % 2 == 0 else WHITE
        x = 42
        for c, value in enumerate(row):
            page.draw_rect(pymupdf.Rect(x, y, x+widths[c], y+row_height), fill=fill, color=(0.72, 0.76, 0.79))
            textbox(page, x+5, y+5, widths[c]-10, row_height-8, str(value), size=font_size, font="hebo" if c == 0 else "helv", color=DARK)
            x += widths[c]
        y += row_height
    return y


# Title page
page = pdf.new_page(width=W, height=H)
page.draw_rect(pymupdf.Rect(0, 0, W, H), fill=WHITE, color=None)
page.draw_rect(pymupdf.Rect(0, 0, W, 250), fill=NAVY, color=None)
page.insert_text((42, 70), "SEPSISGUARD", fontsize=30, fontname="hebo", color=WHITE)
page.insert_text((42, 102), "Hourly ICU Sepsis-Risk Research Prototype", fontsize=16, fontname="helv", color=(0.74, 0.88, 0.86))
textbox(page, 42, 145, 528, 70, "Final Project Report\nRetrospective Model Development, System Implementation and Evidence Assessment", 15, "hebo", WHITE)
page.draw_rect(pymupdf.Rect(42, 280, 570, 282), fill=TEAL, color=None)
textbox(page, 42, 315, 528, 120,
        "Prepared for academic submission\n\nProject scope: PhysioNet 2019 hourly ICU observations, causal feature engineering, calibrated XGBoost prediction, FastAPI backend, TreeSHAP explanations and React dashboard.",
        11, "helv", DARK)
page.draw_rect(pymupdf.Rect(42, 510, 570, 635), fill=LIGHT, color=None)
textbox(page, 62, 530, 488, 85,
        "IMPORTANT STATUS\n\nThis project is a retrospective research prototype. It is not clinically validated, is not a diagnosis system, and does not establish treatment benefit, mortality reduction, regulatory readiness or physical-hardware performance.",
        10, "hebo", RED)
textbox(page, 42, 690, 528, 35, "Document date: 9 December 2026", 9, "helv", MID)

# Contents
page = add_page("Contents", "DOCUMENT MAP")
contents = [
    "1  Project overview",
    "2  Problem definition and clinical framing",
    "3  Dataset and target definition",
    "4  Data preparation and feature engineering",
    "5  Patient-level splitting and model development",
    "6  Verified performance results",
    "7  Risk tiers, lead-time evidence and explainability",
    "8  Software architecture and implementation",
    "9  User-facing functions",
    "10 Verification and reproducibility",
    "11 Limitations and responsible use",
    "12 Applications and future work",
    "13 References and evidence sources",
]
y = 120
for item in contents:
    textbox(page, 42, y, 528, 36, item, 11, "helv", DARK)
    y += 38

# 1 Overview
page = add_page("1. Project Overview", "EXECUTIVE SUMMARY")
heading(page, 112, "Purpose")
paragraph(page, 142,
          "SepsisGuard is an ICU early-warning research prototype designed to estimate hourly sepsis risk from routine physiological and laboratory observations. It converts patient-local temporal measurements into 176 features, applies an XGBoost estimator, calibrates the score and presents risk with dashboard indicators and TreeSHAP explanations.", 70)
heading(page, 220, "Project components")
bullets(page, 248, [
    "Retrospective model pipeline using the public PhysioNet 2019 Challenge training data.",
    "Causal feature construction from current measurements, missingness indicators, recency, rolling windows, changes and trends.",
    "Frozen XGBoost model with sigmoid calibration and fixed prototype risk tiers.",
    "FastAPI backend for health checks, patient records, prediction, trajectories and counterfactual simulation.",
    "React dashboard for ward monitoring, patient details, alerts, analytics and model insights.",
], 160)
heading(page, 430, "Principal project result")
paragraph(page, 460,
          "On the fixed held-out test cohort, calibrated XGBoost achieved AUROC 0.8364 and average precision 0.0881. The cohort contained 5,985 eligible patients and 232,838 hourly records. These are hourly retrospective discrimination metrics, not patient-level diagnostic performance.", 72)
heading(page, 540, "Status statement")
paragraph(page, 568,
          "The implementation and frozen evidence are complete enough for an academic prototype and controlled verification. It is not a clinically validated medical device, and no mortality benefit, treatment benefit or physical-hardware performance is established.", 78)

# 2 Problem
page = add_page("2. Problem Definition", "CLINICAL AND COMPUTATIONAL CONTEXT")
heading(page, 112, "Problem")
paragraph(page, 142,
          "Sepsis is a life-threatening dysregulated host response to infection. Early detection is difficult because vital-sign and laboratory changes may be gradual, incomplete or nonspecific. A retrospective model can identify statistical patterns associated with supplied sepsis labels, but cannot independently establish onset, diagnosis or treatment effectiveness.", 82)
heading(page, 232, "System objective")
paragraph(page, 262,
          "The objective is to assign a continuous risk estimate to an hourly patient state and present that estimate alongside four risk tiers and feature explanations. The target framing uses supplied SepsisLabel data strictly before a label-implied onset.", 72)
heading(page, 342, "What the system is")
bullets(page, 370, [
    "A retrospective hour-level risk estimator.",
    "A workflow demonstration for ICU command-center review.",
    "A deterministic causal feature-generation and saved-model inference pipeline.",
    "A proof-of-concept interface for probability review, patient trajectories and simulation.",
], 130)
heading(page, 520, "What the system is not")
bullets(page, 548, [
    "Not a clinical diagnosis or a patient-specific treatment recommendation.",
    "Not validated prospectively or across independent clinical sites.",
    "Not evidence that a wearable or bedside sensor device works clinically.",
], 100)

# 3 Data
page = add_page("3. Dataset and Target", "DATA SOURCE AND LABEL FRAMING")
heading(page, 112, "PhysioNet Challenge 2019 training data")
rows = [
    ["training_setA", "20,336", "790,215", "1,790"],
    ["training_setB", "20,000", "761,995", "1,142"],
    ["Total", "40,336", "1,552,210", "2,932"],
]
table(page, 142, ["Source", "Patients", "Observed rows", "Eventually-positive patients"], rows, [145, 95, 140, 148], 32, 8)
paragraph(page, 255,
          "Each patient file supplies 40 predictor variables and SepsisLabel. The project uses only the public Challenge training directory and did not use real nursing notes or original event timestamps.", 54)
heading(page, 320, "Label definition")
paragraph(page, 350,
          "SepsisLabel is supplied from six hours before the label-implied onset and continues afterward. For a 0-to-1 transition, the project derives onset_hour = first_positive_ICULOS + 6. The primary pre-onset analysis uses only positive hours strictly before this derived onset.", 72)
heading(page, 430, "Class context")
rows = [
    ["All released observed hours", "27,916", "1,524,294", "1.7985%"],
    ["Held-out test hours", "2,235", "230,603", "0.9599%"],
]
table(page, 460, ["Population", "Positive", "Negative", "Positive percentage"], rows, [210, 85, 105, 128], 34, 8)
paragraph(page, 550,
          "The test population is hourly and highly imbalanced. AUROC, average precision and threshold metrics must be interpreted with this prevalence and with the fact that multiple hourly observations belong to the same patients.", 74)

# 4 preprocessing
page = add_page("4. Preprocessing and Features", "CAUSAL HOURLY REPRESENTATION")
heading(page, 112, "Cleaning and preprocessing")
bullets(page, 140, [
    "ICULOS must be strictly increasing and positive integer-valued.",
    "Values outside documented mechanical bounds become missing with explicit violation indicators.",
    "Missing observations are not interpreted as normal measurements.",
    "Vital carry-forward expires after six hours.",
    "Lactate and WBC carry-forward expires after 24 hours.",
    "No backward fill or future interpolation is used.",
], 190)
heading(page, 340, "Feature construction")
paragraph(page, 370,
          "The preparation generated 176 patient-local causal features. HR, O2Sat, MAP and Resp include means over 3-, 6-, 12- and 24-hour windows. Core signals include 6-hour minima, maxima, standard deviations, observed counts, changes and least-squares trends where causal support exists.", 76)
heading(page, 452, "Model-specific preprocessing")
rows = [
    ["Logistic Regression", "Training-fitted median imputation, binary mode imputation and scaling"],
    ["Random Forest", "Training-fitted median imputation"],
    ["XGBoost", "Native missing-value handling; no scaling"],
]
table(page, 482, ["Model", "Preprocessing"], rows, [145, 383], 38, 8.5)

# 5 split
page = add_page("5. Model Development", "PATIENT-LEVEL SPLIT AND CANDIDATE SELECTION")
heading(page, 112, "Partition")
rows = [
    ["Train", "28,235", "27,935", "160,000 sampled", "1,578"],
    ["Validation selection", "2,018", "1,999", "78,059", "763"],
    ["Validation calibration", "2,017", "1,991", "77,137", "726"],
    ["Validation threshold", "2,016", "2,000", "77,533", "780"],
    ["Test", "6,050", "5,985", "232,838", "2,235"],
]
table(page, 142, ["Partition", "Assigned", "Eligible", "Hours", "Positive"], rows, [130, 92, 92, 115, 99], 34, 7.8)
paragraph(page, 335,
          "Records were split at the patient level with seed 2019 and stratification by source and eventual label. Matching raw/numeric connected groups were treated as indivisible. The validation partition was divided into selection, calibration and threshold subsets.", 66)
heading(page, 410, "Training resource constraint")
paragraph(page, 440,
          "Training used at most 160,000 eligible hours from a uniform, non-overlapping training-hour sample. The same sampled rows were supplied to all three models.", 54)
heading(page, 500, "XGBoost candidate search")
rows = [
    ["0", "3", "1.0000", "0.0928", "Selected"],
    ["1", "4", "1.0000", "0.0872", "No"],
    ["2", "3", "10.0197", "0.0769", "No"],
]
table(page, 530, ["Candidate", "Depth", "Positive weight", "Selection AP", "Status"], rows, [92, 82, 135, 135, 84], 30, 8)

# 6 metrics
page = add_page("6. Verified Performance", "HELD-OUT TEST COHORT")
heading(page, 112, "Primary discrimination and calibration")
rows = [
    ["Logistic Regression", "0.7932", "0.7932", "0.0597", "0.0093"],
    ["Random Forest", "0.7908", "0.7908", "0.0507", "0.0093"],
    ["XGBoost", "0.8364", "0.8364", "0.0881", "0.0091"],
]
table(page, 142, ["Model", "Raw AUROC", "Calibrated AUROC", "Average precision", "Brier score"], rows, [155, 85, 115, 105, 68], 38, 7.8)
paragraph(page, 300,
          "The full XGBoost cohort used 232,838 eligible hours and 2,235 positive hours. The inference interface withheld predictions for 4,992 hours with no available clinical history after cleaning, leaving 227,846 inference-available hours. Restricted AUROC was 0.8328 and average precision remained 0.0881.", 76)
heading(page, 385, "Operating point")
rows = [
    ["Precision", "12.45%"],
    ["Recall/sensitivity", "22.82%"],
    ["Specificity", "98.44%"],
    ["F1", "0.1611"],
]
table(page, 415, ["Metric", "Value"], rows, [250, 278], 30, 8.5)
paragraph(page, 548,
          "Frozen XGBoost threshold: p >= 0.06359397084821286. Test counts: TN 227,016; FP 3,587; FN 1,725; TP 510.", 55)

# 7 tiers lead shap
page = add_page("7. Risk Tiers, Timing and SHAP", "MODEL OPERATING CONTEXT")
heading(page, 112, "Prototype risk tiers")
rows = [
    ["Low", "p < 0.30", "Routine monitoring context"],
    ["Watch", "0.30 <= p < 0.50", "Repeat monitoring/review context"],
    ["Elevated", "0.50 <= p <= 0.75", "Accelerated clinical review context"],
    ["Critical", "p > 0.75", "Immediate high-risk context"],
]
table(page, 142, ["Tier", "Boundary", "Design intent"], rows, [105, 145, 278], 34, 8)
paragraph(page, 285,
          "Exactly 0.75 is Elevated. The tiers are prototype settings, not clinically optimized thresholds. The Watch threshold detected only 5 of 2,235 positive test hours; Elevated and Critical detected 0 positive hours.", 72)
heading(page, 365, "Retrospective lead-time evidence")
paragraph(page, 395,
          "At the frozen research threshold, 130 of 374 eligible septic patients had an alert in the experimental 1–12-hour window. The conditional median lead was 11 hours. A further 230 septic patients had no pre-onset alert. The separate first-alert median of 38.5 hours includes very early detections and is not a useful six-hour warning claim.", 92)
heading(page, 495, "Explainability")
paragraph(page, 525,
          "Global SHAP used 1,000 validation-selection hours and had maximum additivity error 0.00000572. Top measured mean absolute values were ICULOS 0.4881, Lactate_hours_since_last 0.1788, Temp_last 0.1770 and HospAdmTime 0.1559. These values explain raw log odds, not calibrated probability, and do not establish causality.", 92)

# 8 architecture
page = add_page("8. Software Architecture", "BACKEND AND FRONTEND IMPLEMENTATION")
heading(page, 112, "Backend")
bullets(page, 140, [
    "Python 3.12-compatible FastAPI and Uvicorn microservice.",
    "Pydantic schemas for patient, prediction and temporal inputs.",
    "NumPy/Pandas feature construction and saved preprocessing pipeline.",
    "Saved XGBoost estimator with sigmoid calibration.",
    "TreeSHAP explanations calculated from the same feature pipeline.",
], 160)
heading(page, 330, "Frontend")
bullets(page, 358, [
    "React 19, Vite and TypeScript application.",
    "Tailwind CSS interface for clinical dashboard views.",
    "Ward summary, patient monitoring, alerts, analytics and model insights.",
    "Simulation Lab for counterfactual model-behavior exploration.",
], 140)
heading(page, 510, "Runtime APIs")
paragraph(page, 540,
          "The backend exposes health, patient, prediction, trajectory and simulation endpoints. Synthetic simulation state is process-local and resets on server restart. One worker is retained for consistent process-local state.", 70)

# 9 user
page = add_page("9. User-Facing Functions", "WORKFLOW AND INFORMATION DESIGN")
heading(page, 112, "Dashboard workflow")
rows = [
    ["Dashboard", "Ward KPI overview, immediate attention alerts and aggregate risk trajectory"],
    ["Patients", "Patient registry, bed assignment and hourly monitoring context"],
    ["Risk Monitoring", "Risk tier, current observations and temporal risk details"],
    ["Alerts", "Active risk alerts and patient-level review"],
    ["Analytics", "Model and population visualizations"],
    ["Model Insights", "AUROC, average precision, latency evidence and SHAP context"],
    ["Simulation Lab", "Interactive what-if model exploration"],
    ["Reports and Settings", "Project report access and system configuration"],
]
table(page, 142, ["View", "Primary function"], rows, [145, 383], 44, 8)
heading(page, 530, "Interpretive use")
paragraph(page, 560,
          "The interface should present model risk as decision support, not diagnosis. High-risk states require clinical interpretation. Counterfactual outputs describe model sensitivity and are not evidence that a treatment caused a result.", 74)

# 10 verification
page = add_page("10. Verification and Reproducibility", "EXECUTION EVIDENCE")
heading(page, 112, "Recorded validation checks")
rows = [
    ["Automated tests", "227 passed; 0 failures; 0 errors"],
    ["Saved-model inference", "Passed with synthetic patients and 60 causal-prefix predictions"],
    ["Live API", "Passed with 34 localhost HTTP requests"],
    ["Artifact integrity", "13 frozen artifact hashes reverified"],
    ["Dependency check", "No broken requirements reported"],
    ["Physical hardware", "Not tested"],
    ["Clinical validation", "Not established"],
]
table(page, 142, ["Check", "Result"], rows, [180, 348], 44, 8.5)
heading(page, 470, "Reproducibility artifacts")
paragraph(page, 500,
          "The project retains model files, preprocessing pipeline, feature names, threshold configuration, calibration parameters, split/sample manifests, frozen decisions, dataset audit and reports. Synthetic inference evidence does not substitute for test-set performance evidence.", 76)

# 11 limitations
page = add_page("11. Limitations and Responsible Use", "INTERPRETATION BOUNDARY")
heading(page, 112, "Principal limitations")
items = [
    "Random internal patient holdout, not external, chronological or prospective validation.",
    "Repeated hourly observations are correlated; no patient-bootstrap confidence intervals are reported.",
    "Training used a 160,000-hour cap and a fixed search of only three XGBoost configurations.",
    "Calibration is internal and target-specific.",
    "Pre-onset censoring and uncertain-onset exclusions narrow applicability.",
    "The data contains no real nursing notes or original event timestamps.",
    "Full qSOFA and NEWS2 scores are unavailable because key fields are missing.",
    "Prototype tiers are not clinically optimal thresholds.",
    "Retrospective discrimination and lead-time analyses do not establish mortality or treatment benefit.",
]
bullets(page, 140, items, 300, 8.8)
heading(page, 455, "Responsible presentation")
paragraph(page, 485,
          "The report must not call SepsisGuard a medical device or clinically validated system. Static clinical checklists are reference material, not patient-specific treatment orders. Model Critical status does not diagnose sepsis.", 84)

# 12 applications future
page = add_page("12. Applications and Future Work", "DEVELOPMENT ROADMAP")
heading(page, 112, "Potential applications")
bullets(page, 140, [
    "Internal retrospective auditing and model behavior review.",
    "ICU dashboard workflow prototyping.",
    "Clinical data-science education and simulation.",
    "Evaluation of missingness, temporal features and alert burden.",
    "Future integration planning for validated hospital data pipelines.",
], 150)
heading(page, 300, "Required future work")
bullets(page, 328, [
    "Prospective multi-center validation with independent patient-level outcomes.",
    "Patient-bootstrap confidence intervals and uncertainty reporting.",
    "External and temporal holdouts.",
    "Comparison with complete clinical scores only where all required fields exist.",
    "Evaluation of alert burden, missed patients and intervention timing.",
    "Human factors, governance, privacy and regulatory assessment.",
    "Physical-hardware integration only after safety and accuracy evidence is established.",
], 235)

# 13 references
page = add_page("13. Evidence and References", "PROJECT-LEVEL SOURCES")
refs = [
    "1. PhysioNet. Computing in Cardiology Challenge 2019, public training sets A and B.",
    "2. SepsisGuard/CareSense frozen model report: reports/CARESENSE_MODEL_REPORT.md.",
    "3. SepsisGuard model methodology: reports/METHODOLOGY.md.",
    "4. Frozen model metrics: reports/model_metrics.json.",
    "5. Feature definitions and bounds: artifacts/feature_dictionary.json.",
    "6. Saved model metadata: artifacts/model_metadata.json.",
    "7. Frozen decisions and threshold configuration: artifacts/frozen_decisions.json and threshold_config.json.",
    "8. Global SHAP ranking: reports/feature_importance.csv.",
    "9. Dataset and split audit: reports/dataset_audit.json and the preserved patient split manifest.",
    "10. API and inference verification: reports/api_checks.json and reports/inference_checks.json.",
]
y = 112
for ref in refs:
    textbox(page, 42, y, 528, 44, ref, 8.8, "helv", DARK)
    y += 44
heading(page, 600, "Final report statement")
paragraph(page, 630,
          "All numerical results in this report come from the frozen project artifacts or the documented implementation state. Values not present in those artifacts have been omitted or marked as unavailable rather than replaced with illustrative claims.", 74)

pdf.save(str(OUTPUT), garbage=4, deflate=True)
pdf.close()
print(OUTPUT)
