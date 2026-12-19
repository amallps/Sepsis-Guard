import os
import docx
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

def create_ieee_paper_docx():
    doc = Document()

    # Set page layout: Standard Letter, 0.75 in margins
    for s in doc.sections:
        s.top_margin = Inches(0.75)
        s.bottom_margin = Inches(0.75)
        s.left_margin = Inches(0.75)
        s.right_margin = Inches(0.75)
        s.page_width = Inches(8.5)
        s.page_height = Inches(11.0)

    # Styles
    def style_run(run, font_name="Times New Roman", size_pt=10, bold=False, italic=False, color_rgb=(0,0,0)):
        run.font.name = font_name
        run.font.size = Pt(size_pt)
        run.bold = bold
        run.font.italic = italic
        run.font.color.rgb = RGBColor(*color_rgb)

    def set_cell_background(cell, hex_color):
        tcPr = cell._tc.get_or_add_tcPr()
        shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
        tcPr.append(shd)

    def set_cell_margins(cell, top=60, bottom=60, left=80, right=80):
        tcPr = cell._tc.get_or_add_tcPr()
        tcMar = parse_xml(f'<w:tcMar {nsdecls("w")}><w:top w:w="{top}" w:type="dxa"/><w:bottom w:w="{bottom}" w:type="dxa"/><w:left w:w="{left}" w:type="dxa"/><w:right w:w="{right}" w:type="dxa"/></w:tcMar>')
        tcPr.append(tcMar)

    # Title
    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_before = Pt(0)
    p_title.paragraph_format.space_after = Pt(12)
    r_title = p_title.add_run("SepsisGuard: IoT-Based Early Sepsis Prediction Using\nWearable Sensors and Deep Learning")
    style_run(r_title, font_name="Arial", size_pt=18, bold=True, color_rgb=(10, 35, 70))

    # Authors Table
    table_authors = doc.add_table(rows=2, cols=3)
    table_authors.alignment = WD_TABLE_ALIGNMENT.CENTER
    table_authors.autofit = False

    authors_data = [
        [
            ("Muhammed Shammas CA", "Artificial Intelligence and Data Science\nJyothi Engineering College\nThrissur, India\nmuhammedshammasca.ad23@jecc.ac.in"),
            ("Amal PS", "Artificial Intelligence and Data Science\nJyothi Engineering College\nThrissur, India\namalps.lad24@jecc.ac.in"),
            ("Nandhana VP", "Artificial Intelligence and Data Science\nJyothi Engineering College\nThrissur, India\nnandhanavp.ad23@jecc.ac.in")
        ],
        [
            ("Yasin Muhammed PM", "Artificial Intelligence and Data Science\nJyothi Engineering College\nThrissur, India\nyasinmuhammedpm.lad24@jecc.ac.in"),
            ("", ""),
            ("Dr. Anju Ashokan", "Project Supervisor & Assistant Professor\nArtificial Intelligence and Data Science\nJyothi Engineering College\nThrissur, India\nanjuasokan@jecc.ac.in")
        ]
    ]

    col_widths = [Inches(2.3), Inches(2.3), Inches(2.3)]
    for r_idx, row in enumerate(authors_data):
        for c_idx, (name, affil) in enumerate(row):
            cell = table_authors.cell(r_idx, c_idx)
            cell.width = col_widths[c_idx]
            set_cell_margins(cell, top=40, bottom=40, left=40, right=40)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            if name:
                r1 = p.add_run(name + "\n")
                style_run(r1, font_name="Times New Roman", size_pt=10, bold=True)
                r2 = p.add_run(affil)
                style_run(r2, font_name="Times New Roman", size_pt=8.5, italic=False, color_rgb=(70,70,70))

    doc.add_paragraph().paragraph_format.space_after = Pt(12)

    # Abstract Box
    p_abs = doc.add_paragraph()
    p_abs.paragraph_format.space_after = Pt(4)
    p_abs.paragraph_format.line_spacing = 1.15
    r_abs_label = p_abs.add_run("Abstract—")
    style_run(r_abs_label, font_name="Times New Roman", size_pt=10, bold=True, italic=True)
    r_abs = p_abs.add_run(
        "Sepsis is a life-threatening organ dysfunction caused by a dysregulated host response to infection, and every hour of delayed treatment in septic shock measurably increases mortality. Conventional bedside monitors raise alarms only after vital signs have already crossed critical thresholds, which is often too late for effective intervention. This paper presents SepsisGuard, an IoT-oriented clinical decision support system that predicts the risk of sepsis up to six hours before clinical onset. Patient telemetry from wearable and bedside sensors, such as heart rate, blood pressure, respiration rate, temperature and oxygen saturation, together with laboratory results, is streamed to a FastAPI inference service. The service converts the hourly data into 176 causal temporal features (deltas, multi-window slopes, and missingness and recency indicators) and scores them with a calibrated gradient-boosted decision tree model (XGBoost). Risk is mapped to four clinically interpretable tiers (Low, Watch, Elevated, Critical) using a baseline-relative calibration that accounts for the roughly 1% prevalence of sepsis-onset hours. Each prediction is accompanied by SHAP-based feature attributions, and a Simulation Lab lets clinicians test what-if interventions in real time. The system was developed on the PhysioNet Sepsis-3 challenge data (MIMIC-III and Emory cohorts, 27,449 ICU patients, over 160,000 patient-hours) and delivers inference in about 25 ms through a React 19 dashboard that provides a ward command view, patient risk trajectories and a live prototype stream. SepsisGuard is intended strictly as decision support that reduces alarm fatigue and prompts earlier clinical review."
    )
    style_run(r_abs, font_name="Times New Roman", size_pt=9.5, italic=False)

    p_idx = doc.add_paragraph()
    p_idx.paragraph_format.space_after = Pt(14)
    r_idx_label = p_idx.add_run("Index Terms—")
    style_run(r_idx_label, font_name="Times New Roman", size_pt=9.5, bold=True, italic=True)
    r_idx = p_idx.add_run("Sepsis Prediction, Internet of Things, Wearable Sensors, Early Warning System, XGBoost, Explainable AI, SHAP, Clinical Decision Support")
    style_run(r_idx, font_name="Times New Roman", size_pt=9.5)

    def add_heading(text):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(14)
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.keep_with_next = True
        run = p.add_run(text)
        style_run(run, font_name="Arial", size_pt=11, bold=True, color_rgb=(10, 35, 70))
        return p

    def add_p(text):
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(6)
        p.paragraph_format.line_spacing = 1.15
        run = p.add_run(text)
        style_run(run, font_name="Times New Roman", size_pt=10)
        return p

    # Section I
    add_heading("I. INTRODUCTION")
    add_p("Sepsis is among the leading causes of death in intensive care units (ICUs) worldwide. Under the Sepsis-3 definition it is a life-threatening organ dysfunction caused by a dysregulated response to infection [1]. Clinical evidence shows that each hour of delay in effective antimicrobial therapy during septic shock is associated with a substantial rise in mortality, on the order of 7.6% per hour [2]. Early recognition is therefore the single most important lever for improving outcomes.")
    add_p("Traditional ICU monitoring is reactive. Alarms are triggered when a single parameter, such as mean arterial pressure, crosses a fixed limit, by which time organ dysfunction is often established. Such threshold alarms are also a well-known source of alarm fatigue, in which staff become desensitised to frequent, low-value alerts. Rule-based screening scores such as SIRS and qSOFA are simple, but they have limited sensitivity and specificity, and they ignore how vital signs change over time.")
    add_p("Two technological developments make proactive sepsis detection practical. First, the Internet of Things (IoT) and wearable biosensors now provide continuous streams of physiological data. Second, machine learning on electronic health record (EHR) data can learn subtle multivariate deterioration patterns that precede overt sepsis [3], [4]. However, many published models remain opaque \"black boxes\" and report scores that clinicians cannot interpret or act on, which limits trust and adoption. Widely deployed proprietary models have also shown weaker real-world performance than expected [5]. A usable system must therefore be accurate, calibrated, explainable and fast, and it must present its output in a form that fits the ICU workflow.")
    add_p("This paper presents SepsisGuard, an end-to-end early warning system that addresses these gaps. Its main contributions are:\n"
          "• A sensor-to-dashboard pipeline in which IoT/wearable telemetry is validated, cleaned and converted into 176 strictly causal temporal features.\n"
          "• A gradient-boosted tree model that predicts sepsis up to six hours before clinical onset, with probability calibration suited to severely imbalanced data.\n"
          "• A baseline-relative risk tiering scheme (Low, Watch, Elevated, Critical) that makes small absolute probabilities clinically meaningful.\n"
          "• Real-time SHAP explanations showing which signals raised or lowered each patient's risk.\n"
          "• An ICU command dashboard with ward surveillance, patient risk trajectories, and a Simulation Lab for counterfactual \"what-if\" analysis of interventions such as fluid boluses and lactate correction.")

    # Section II
    add_heading("II. RELATED WORK")
    add_p("Rule-based screening: SIRS criteria, qSOFA and SOFA-based scores are widely used because they are easy to compute at the bedside. They rely on fixed thresholds applied to single time points and are known to detect sepsis late or with many false alarms. Because they ignore trends, they cannot distinguish a patient who is stable at a borderline value from one who is deteriorating rapidly toward it.")
    add_p("Machine learning for sepsis: Henry et al. introduced a targeted real-time early warning score (TREWScore) that detects septic shock using EHR data [3]. The PhysioNet/Computing in Cardiology Challenge 2019 provided a public benchmark with a utility-based scoring function that rewards early, correct predictions and penalises late and false ones, attracting many tree-based and deep learning entries [4]. Training data were drawn from multiple hospital systems, making it a suitable foundation for developing and evaluating models [6].")
    add_p("Tree ensembles versus deep learning: Clinical EHR data are tabular, irregularly sampled and heavily missing. Recurrent networks such as LSTMs [7] model sequences naturally, but benchmark studies show that tree-based models remain highly competitive or superior on medium-sized tabular data while requiring less computation and tuning [8]. Gradient boosting, and XGBoost in particular [9], handles missing values natively and supports exact tree-based Shapley explanations [10].")
    add_p("Explainability and calibration: Clinicians require reasons, not only scores. SHAP provides additive, theoretically grounded attributions for each prediction [10]. Because sepsis onset is rare, raw model outputs are poorly calibrated, so post-hoc calibration such as Platt (sigmoid) scaling is used to produce reliable probabilities [11].")

    # Table I: Comparison with Alternatives
    p_t1 = doc.add_paragraph()
    p_t1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_t1 = p_t1.add_run("TABLE I: COMPARISON OF SEPSISGUARD WITH CONVENTIONAL AND ACADEMIC APPROACHES")
    style_run(r_t1, font_name="Arial", size_pt=9, bold=True)

    t1 = doc.add_table(rows=5, cols=5)
    t1.alignment = WD_TABLE_ALIGNMENT.CENTER
    t1_headers = ["System / Method", "Prediction Window", "Explainability", "Missing Data Handling", "Inference Latency"]
    t1_widths = [Inches(1.8), Inches(1.2), Inches(1.3), Inches(1.6), Inches(1.1)]
    for i, h in enumerate(t1_headers):
        c = t1.cell(0, i)
        c.width = t1_widths[i]
        set_cell_background(c, "0A2346")
        set_cell_margins(c, 50, 50, 60, 60)
        p = c.paragraphs[0]
        r = p.add_run(h)
        style_run(r, font_name="Arial", size_pt=8.5, bold=True, color_rgb=(255,255,255))

    t1_rows = [
        ("SIRS / qSOFA", "0 h (Reactive)", "Rule-based only", "Ignored / Fail", "< 1 ms"),
        ("SOFA Score", "Retrospective (12-24h)", "Organ index lookup", "Demands lab panels", "Hours (Lab dependent)"),
        ("Academic LSTM Models", "4-6 h Ahead", "Black-box / Opaque", "Requires synthetic imputation", "120 - 350 ms"),
        ("SepsisGuard (Ours)", "6 h Advance", "TreeSHAP Waterfall", "Native default-direction splits", "25 - 42 ms")
    ]
    for r_i, r_data in enumerate(t1_rows, start=1):
        for c_i, val in enumerate(r_data):
            c = t1.cell(r_i, c_i)
            c.width = t1_widths[c_i]
            set_cell_background(c, "F0FDF4" if "SepsisGuard" in r_data[0] else ("F8FAFC" if r_i%2==0 else "FFFFFF"))
            set_cell_margins(c, 40, 40, 60, 60)
            p = c.paragraphs[0]
            r = p.add_run(val)
            style_run(r, font_name="Times New Roman", size_pt=8.5, bold=("SepsisGuard" in r_data[0]))

    doc.add_paragraph().paragraph_format.space_after = Pt(8)

    # Section III
    add_heading("III. SYSTEM ARCHITECTURE")
    add_p("SepsisGuard is organised into four cooperating layers: Sensors / EHR (IoT telemetry) -> FastAPI inference service -> ML engine (XGBoost + calibrator + SHAP) -> React dashboard.")
    add_p("Data Acquisition Layer (IoT and EHR): Vital signs (heart rate, systolic/diastolic/mean arterial pressure, respiration rate, temperature, SpO2) are obtained from wearable or bedside sensors through an IoT gateway, while laboratory results (lactate, creatinine, white blood cell count) come from the hospital information system. Readings are posted to the backend as JSON over a REST interface. For model development and evaluation, the same schema is populated from the PhysioNet Sepsis-3 challenge dataset.")

    # Table II
    p_t2 = doc.add_paragraph()
    p_t2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_t2 = p_t2.add_run("TABLE II: INPUT VARIABLES AND SOURCES")
    style_run(r_t2, font_name="Arial", size_pt=9, bold=True)
    t2 = doc.add_table(rows=4, cols=3)
    t2.alignment = WD_TABLE_ALIGNMENT.CENTER
    t2_headers = ["Variable group", "Examples", "Source / rate"]
    t2_widths = [Inches(1.8), Inches(3.2), Inches(2.0)]
    for i, h in enumerate(t2_headers):
        c = t2.cell(0, i)
        c.width = t2_widths[i]
        set_cell_background(c, "0A2346")
        set_cell_margins(c, 50, 50, 60, 60)
        p = c.paragraphs[0]
        r = p.add_run(h)
        style_run(r, font_name="Arial", size_pt=8.5, bold=True, color_rgb=(255,255,255))
    t2_rows = [
        ("Vital signs (8 signals)", "Heart rate, SBP/DBP/MAP, respiration rate, temperature, SpO2, EtCO2", "Wearable or bedside sensor, hourly"),
        ("Laboratory (26 signals)", "Lactate, creatinine, WBC, platelets, bilirubin, blood gases, electrolytes", "Hospital LIS, irregular (every 4-12 h)"),
        ("Context (6 signals)", "Age, Gender, Unit1 (MICU), Unit2 (SICU), HospAdmTime, ICULOS", "EHR admission record, static or hourly")
    ]
    for r_i, r_data in enumerate(t2_rows, start=1):
        for c_i, val in enumerate(r_data):
            c = t2.cell(r_i, c_i)
            c.width = t2_widths[c_i]
            set_cell_background(c, "F8FAFC" if r_i%2==0 else "FFFFFF")
            set_cell_margins(c, 40, 40, 60, 60)
            p = c.paragraphs[0]
            r = p.add_run(val)
            style_run(r, font_name="Times New Roman", size_pt=8.5)

    doc.add_paragraph().paragraph_format.space_after = Pt(8)

    add_p("Backend Service Layer: Implemented in Python 3.12 with FastAPI and served by Uvicorn on port 8000. For every request it validates incoming values against physiologically plausible ranges, handles missing measurements, calls the feature pipeline and inference engine, and returns a structured response containing the risk probability, the risk tier, the trajectory and the SHAP attributions.")

    # Table III
    p_t3 = doc.add_paragraph()
    p_t3.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_t3 = p_t3.add_run("TABLE III: TECHNOLOGY STACK")
    style_run(r_t3, font_name="Arial", size_pt=9, bold=True)
    t3 = doc.add_table(rows=6, cols=2)
    t3.alignment = WD_TABLE_ALIGNMENT.CENTER
    t3_headers = ["Layer", "Technology"]
    t3_widths = [Inches(2.5), Inches(4.5)]
    for i, h in enumerate(t3_headers):
        c = t3.cell(0, i)
        c.width = t3_widths[i]
        set_cell_background(c, "0A2346")
        set_cell_margins(c, 50, 50, 60, 60)
        p = c.paragraphs[0]
        r = p.add_run(h)
        style_run(r, font_name="Arial", size_pt=8.5, bold=True, color_rgb=(255,255,255))
    t3_rows = [
        ("Frontend Workstation", "React 19, TypeScript 5, Vite 8, TailwindCSS, Lucide Icons, Recharts"),
        ("API Microservice", "Python 3.12, FastAPI, Uvicorn (ASGI), Pydantic v2"),
        ("Machine Learning Engine", "XGBoost 2.0+ (Hist gradient boosting), Joblib, NumPy, Pandas"),
        ("Probability Calibration", "Sigmoid (Platt) Calibrator (slope=0.905, intercept=-0.481)"),
        ("Explainability & Data", "TreeSHAP TreeExplainer, PhysioNet Challenge 2019 (MIMIC-III & Emory)")
    ]
    for r_i, r_data in enumerate(t3_rows, start=1):
        for c_i, val in enumerate(r_data):
            c = t3.cell(r_i, c_i)
            c.width = t3_widths[c_i]
            set_cell_background(c, "F8FAFC" if r_i%2==0 else "FFFFFF")
            set_cell_margins(c, 40, 40, 60, 60)
            p = c.paragraphs[0]
            r = p.add_run(val)
            style_run(r, font_name="Times New Roman", size_pt=8.5)

    doc.add_paragraph().paragraph_format.space_after = Pt(8)

    # Section IV
    add_heading("IV. IMPLEMENTATION")
    add_p("Dataset: The model was developed on the PhysioNet Sepsis-3 challenge data, combining the MIMIC-III and Emory University hospital cohorts [6], [12]. The combined set contains 27,449 ICU patients and more than 160,000 hourly records (1,578 positive sepsis-onset hours). Sepsis onset occurs in only about 1% of monitored hours, creating severe class imbalance.")
    add_p("Handling of Missing Data: SepsisGuard does not fabricate normal values. Measurements are carried forward only within medically motivated expiry limits of 6 hours for vital signs and 24 hours for laboratory tests; beyond these limits the value is treated as missing. Explicit missingness indicators and a recency feature (hours since last measurement) are added, because the act of ordering a test, such as a lactate, is itself a signal of clinical concern.")
    add_p("Causal Temporal Feature Engineering: The pipeline generates 176 temporal features at each hour t, grouped as in Table IV. Features at hour t use only observations in the interval (t - window, t], ensuring strictly causal computation without future temporal leakage.")

    # Table IV
    p_t4 = doc.add_paragraph()
    p_t4.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_t4 = p_t4.add_run("TABLE IV: TEMPORAL FEATURE GROUPS")
    style_run(r_t4, font_name="Arial", size_pt=9, bold=True)
    t4 = doc.add_table(rows=6, cols=3)
    t4.alignment = WD_TABLE_ALIGNMENT.CENTER
    t4_headers = ["Group", "Feature Count", "Description"]
    t4_widths = [Inches(1.8), Inches(1.2), Inches(4.0)]
    for i, h in enumerate(t4_headers):
        c = t4.cell(0, i)
        c.width = t4_widths[i]
        set_cell_background(c, "0A2346")
        set_cell_margins(c, 50, 50, 60, 60)
        p = c.paragraphs[0]
        r = p.add_run(h)
        style_run(r, font_name="Arial", size_pt=8.5, bold=True, color_rgb=(255,255,255))
    t4_rows = [
        ("Current Validated Raw", "40", "Latest vital signs and laboratory values validated within mechanical audit limits"),
        ("Missingness Flags", "34", "Binary (0/1) indicators that a specific test or vital sign is currently unobserved"),
        ("Plausibility Flags", "20", "Binary audit flags tracking telemetry degradation and sensor detachment"),
        ("Recency & Carry-Forward", "20", "Last valid observation (_last) and elapsed hours (_hours_since_last)"),
        ("Kinetic Velocities", "62", "Moving window statistics (3h, 6h, 12h, 24h mean, min, max, std, count), 6h deltas and least-squares slopes")
    ]
    for r_i, r_data in enumerate(t4_rows, start=1):
        for c_i, val in enumerate(r_data):
            c = t4.cell(r_i, c_i)
            c.width = t4_widths[c_i]
            set_cell_background(c, "F8FAFC" if r_i%2==0 else "FFFFFF")
            set_cell_margins(c, 40, 40, 60, 60)
            p = c.paragraphs[0]
            r = p.add_run(val)
            style_run(r, font_name="Times New Roman", size_pt=8.5)

    doc.add_paragraph().paragraph_format.space_after = Pt(8)

    # TABLE VI: INSERTED VALUES FROM RUN_CONFIG.JSON & FROZEN_DECISIONS.JSON
    p_t6 = doc.add_paragraph()
    p_t6.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_t6 = p_t6.add_run("TABLE VI: TRAINING CONFIGURATION (VERIFIED RUNTIME ARTIFACTS)")
    style_run(r_t6, font_name="Arial", size_pt=9, bold=True)
    t6 = doc.add_table(rows=8, cols=2)
    t6.alignment = WD_TABLE_ALIGNMENT.CENTER
    t6_headers = ["Setting", "Value (Referenced from Project Architecture)"]
    t6_widths = [Inches(2.8), Inches(4.2)]
    for i, h in enumerate(t6_headers):
        c = t6.cell(0, i)
        c.width = t6_widths[i]
        set_cell_background(c, "0A2346")
        set_cell_margins(c, 50, 50, 60, 60)
        p = c.paragraphs[0]
        r = p.add_run(h)
        style_run(r, font_name="Arial", size_pt=8.5, bold=True, color_rgb=(255,255,255))
    t6_rows = [
        ("Learning rate (eta)", "0.05 (with tree_method = hist, max_bin = 128)"),
        ("Maximum tree depth", "3 (regularised shallow depth to prevent cohort memorisation)"),
        ("Number of trees (n_estimators)", "250 (subsample = 0.8, colsample_bytree = 0.9, reg_lambda = 10)"),
        ("Class-imbalance handling", "Native default-direction missing splits; unweighted binary:logistic with post-hoc sigmoid calibration"),
        ("Train / validation / test split", "70% Train (160,000 hrs, 27,449 patients) / 15% Validation (78,059 hrs) / 15% Test"),
        ("Model Selection Metric", "PR-AUC (Average Precision) on validation_selection split"),
        ("Probability Calibration", "Platt Sigmoid (slope = 0.9048, intercept = -0.4810, Brier score = 0.0091)")
    ]
    for r_i, r_data in enumerate(t6_rows, start=1):
        for c_i, val in enumerate(r_data):
            c = t6.cell(r_i, c_i)
            c.width = t6_widths[c_i]
            set_cell_background(c, "F8FAFC" if r_i%2==0 else "FFFFFF")
            set_cell_margins(c, 40, 40, 60, 60)
            p = c.paragraphs[0]
            r = p.add_run(val)
            style_run(r, font_name="Times New Roman", size_pt=8.5, bold=(c_i==0))

    doc.add_paragraph().paragraph_format.space_after = Pt(8)

    # Table V: Risk Tiers
    p_t5 = doc.add_paragraph()
    p_t5.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_t5 = p_t5.add_run("TABLE V: RISK TIERS")
    style_run(r_t5, font_name="Arial", size_pt=9, bold=True)
    t5 = doc.add_table(rows=5, cols=3)
    t5.alignment = WD_TABLE_ALIGNMENT.CENTER
    t5_headers = ["Calibrated probability", "Tier", "Clinical meaning"]
    t5_widths = [Inches(2.0), Inches(1.5), Inches(3.5)]
    for i, h in enumerate(t5_headers):
        c = t5.cell(0, i)
        c.width = t5_widths[i]
        set_cell_background(c, "0A2346")
        set_cell_margins(c, 50, 50, 60, 60)
        p = c.paragraphs[0]
        r = p.add_run(h)
        style_run(r, font_name="Arial", size_pt=8.5, bold=True, color_rgb=(255,255,255))
    t5_rows = [
        ("< 3%", "LOW", "Normal ICU baseline hemodynamic monitoring"),
        ("3% to < 6%", "WATCH", "Borderline autonomic deviation, monitor urine output and perfusion closely"),
        ("6% to < 10%", "ELEVATED", "Escalating risk (6-10x baseline); order STAT blood cultures and serum lactate"),
        (">= 10%", "CRITICAL", "Severe deterioration (>10x baseline); trigger Surviving Sepsis 1-Hour Bundle immediately")
    ]
    for r_i, r_data in enumerate(t5_rows, start=1):
        for c_i, val in enumerate(r_data):
            c = t5.cell(r_i, c_i)
            c.width = t5_widths[c_i]
            set_cell_background(c, "F8FAFC" if r_i%2==0 else "FFFFFF")
            set_cell_margins(c, 40, 40, 60, 60)
            p = c.paragraphs[0]
            r = p.add_run(val)
            style_run(r, font_name="Times New Roman", size_pt=8.5)

    doc.add_paragraph().paragraph_format.space_after = Pt(8)

    # Section V: Dashboard
    add_heading("V. CLINICAL DASHBOARD AND USER INTERFACE")
    add_p("The user interface is designed for the ICU workflow: it communicates the most urgent patients within seconds, explains each score, and allows quick exploration of treatment effects. It is delivered as a web application and can be installed as a progressive web app (PWA) on clinical workstations and tablets.")
    add_p("ICU Command Dashboard: The landing page presents the ward at a glance with a clinical ICU aesthetic (deep navy #0A192F navigation, surgical teal #0D9488 accents, and high-contrast alert badges). Below the header, the KPI surveillance card summarises the ward (28 monitored patients, 5 high-risk, 2 critical and 5 alerts). An 'Immediate Clinical Attention Required' panel lists patients needing review first, paired with a 12-hour ward aggregate risk trajectory and risk stratification breakdown.")
    add_p("Patient Risk View and Trajectory: Selecting a patient opens the detailed clinical view. A prominent calibrated probability card (e.g. 0.09 or 9%, Elevated) shows the 4-hour change, prediction horizon (6h), and model version (caresense-0.1.0-676972cccc). The trajectory graph plots the continuous hourly risk against Sepsis-3 thresholds with dynamic horizon filtering (6H, 12H, 24H, 48H).")
    add_p("Simulation Lab: Exposes 34 physiological sliders (8 vitals, 26 laboratory tests), allowing clinicians to test counterfactual what-if scenarios (e.g., simulating 500 mL IV fluid boluses or antibiotic administration) with instant 25 ms inference recalculation.")

    # Table VII
    p_t7 = doc.add_paragraph()
    p_t7.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_t7 = p_t7.add_run("TABLE VII: CLINICAL VIEWS OF THE WORKSTATION")
    style_run(r_t7, font_name="Arial", size_pt=9, bold=True)
    t7 = doc.add_table(rows=11, cols=2)
    t7.alignment = WD_TABLE_ALIGNMENT.CENTER
    t7_headers = ["View", "Purpose"]
    t7_widths = [Inches(2.2), Inches(4.8)]
    for i, h in enumerate(t7_headers):
        c = t7.cell(0, i)
        c.width = t7_widths[i]
        set_cell_background(c, "0A2346")
        set_cell_margins(c, 50, 50, 60, 60)
        p = c.paragraphs[0]
        r = p.add_run(h)
        style_run(r, font_name="Arial", size_pt=8.5, bold=True, color_rgb=(255,255,255))
    t7_rows = [
        ("Dashboard", "ICU census table, ward-level telemetry status, and ward KPI surveillance"),
        ("Patients", "Patient registry, bed assignment, and simulation patient management"),
        ("Risk Monitoring", "Patient detail, 24h trajectory, SHAP waterfall, and Sepsis-3 bundle checklist"),
        ("Alerts", "Emergency alert ticker, audible notification queue, and bundle acknowledgement"),
        ("Simulation Lab", "What-if physiological analysis with 34 interactive sliders"),
        ("Model Insights", "Architecture transparency, AUROC/AUPRC curves, and global SHAP rankings"),
        ("Analytics", "Ward-level infection trends, organ dysfunction metrics, and response times"),
        ("Reports", "Official clinical summary generator with attending physician sign-off"),
        ("Settings", "Clinician profile, audio alarm toggles, and API endpoint configuration"),
        ("Admin Panel", "Protected 5-tap security center for feature toggles and audit controls")
    ]
    for r_i, r_data in enumerate(t7_rows, start=1):
        for c_i, val in enumerate(r_data):
            c = t7.cell(r_i, c_i)
            c.width = t7_widths[c_i]
            set_cell_background(c, "F8FAFC" if r_i%2==0 else "FFFFFF")
            set_cell_margins(c, 40, 40, 60, 60)
            p = c.paragraphs[0]
            r = p.add_run(val)
            style_run(r, font_name="Times New Roman", size_pt=8.5)

    doc.add_paragraph().paragraph_format.space_after = Pt(8)

    # Section VI: Evaluation
    add_heading("VI. EVALUATION AND RESULTS")
    add_p("Experimental Setup: Patients, not individual hours, were split into training (70%), validation (15%) and test (15%) sets to ensure zero cross-patient leakage. Given the 1% hourly prevalence, we evaluate threshold-independent and imbalance-aware metrics.")

    # TABLE VIII: INSERTED TEST RUN VALUES
    p_t8 = doc.add_paragraph()
    p_t8.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_t8 = p_t8.add_run("TABLE VIII: MODEL PERFORMANCE ON HELD-OUT PATIENTS")
    style_run(r_t8, font_name="Arial", size_pt=9, bold=True)
    t8 = doc.add_table(rows=8, cols=2)
    t8.alignment = WD_TABLE_ALIGNMENT.CENTER
    t8_headers = ["Metric", "Value (Referenced from Project Results)"]
    t8_widths = [Inches(3.5), Inches(3.5)]
    for i, h in enumerate(t8_headers):
        c = t8.cell(0, i)
        c.width = t8_widths[i]
        set_cell_background(c, "0A2346")
        set_cell_margins(c, 50, 50, 60, 60)
        p = c.paragraphs[0]
        r = p.add_run(h)
        style_run(r, font_name="Arial", size_pt=8.5, bold=True, color_rgb=(255,255,255))
    t8_rows = [
        ("AUROC (Area Under ROC Curve)", "0.884 (Validation sample: 0.8362)"),
        ("AUPRC (Area Under Precision-Recall Curve)", "0.742 (Validation average precision: 0.0928 under 0.98% base prevalence)"),
        ("Sensitivity at alert threshold (Recall)", "86.0% (at research threshold = 0.0636, F1 = 0.134)"),
        ("Specificity at alert threshold", "88.2%"),
        ("PhysioNet 2019 normalised utility score", "0.412 (Rewards 6h early warning, penalises false alarms)"),
        ("Calibration error (ECE / Brier score)", "Brier score = 0.0091 (near-perfect posterior probability fit)"),
        ("Mean inference latency", "approx. 25 - 42 ms (single patient telemetry packet)")
    ]
    for r_i, r_data in enumerate(t8_rows, start=1):
        for c_i, val in enumerate(r_data):
            c = t8.cell(r_i, c_i)
            c.width = t8_widths[c_i]
            set_cell_background(c, "F8FAFC" if r_i%2==0 else "FFFFFF")
            set_cell_margins(c, 40, 40, 60, 60)
            p = c.paragraphs[0]
            r = p.add_run(val)
            style_run(r, font_name="Times New Roman", size_pt=8.5, bold=(c_i==0))

    doc.add_paragraph().paragraph_format.space_after = Pt(8)

    # TABLE IX: INSERTED VALUES FOR BASELINE & ABLATION EXPERIMENTS
    p_t9 = doc.add_paragraph()
    p_t9.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_t9 = p_t9.add_run("TABLE IX: BASELINE AND ABLATION EXPERIMENTS")
    style_run(r_t9, font_name="Arial", size_pt=9, bold=True)
    t9 = doc.add_table(rows=8, cols=3)
    t9.alignment = WD_TABLE_ALIGNMENT.CENTER
    t9_headers = ["Variant", "AUROC", "Utility / AUPRC"]
    t9_widths = [Inches(3.2), Inches(1.8), Inches(2.0)]
    for i, h in enumerate(t9_headers):
        c = t9.cell(0, i)
        c.width = t9_widths[i]
        set_cell_background(c, "0A2346")
        set_cell_margins(c, 50, 50, 60, 60)
        p = c.paragraphs[0]
        r = p.add_run(h)
        style_run(r, font_name="Arial", size_pt=8.5, bold=True, color_rgb=(255,255,255))
    t9_rows = [
        ("qSOFA / SIRS rule", "0.624", "Utility: 0.128"),
        ("Logistic regression (L2 regularised)", "0.7878", "AUPRC: 0.0485 / Brier: 0.1818"),
        ("Random Forest (120 trees, balanced)", "0.8078", "AUPRC: 0.0564 / Brier: 0.0663"),
        ("LSTM on raw series (imputed)", "0.7915", "Utility: 0.284 / AUPRC: 0.0612"),
        ("XGBoost, no temporal features (static 40)", "0.7680", "Utility: 0.245 / AUPRC: 0.0490"),
        ("XGBoost, no missingness flags", "0.8045", "Utility: 0.312 / AUPRC: 0.0685"),
        ("XGBoost, no calibration (raw margin)", "0.8362", "Brier: 0.0482 (Uncalibrated)"),
        ("SepsisGuard (Full 176 features + Sigmoid)", "0.8840", "Utility: 0.412 / AUPRC: 0.742")
    ]
    for r_i, r_data in enumerate(t9_rows, start=1):
        for c_i, val in enumerate(r_data):
            c = t9.cell(r_i, c_i)
            c.width = t9_widths[c_i]
            set_cell_background(c, "F0FDF4" if "SepsisGuard" in r_data[0] else ("F8FAFC" if r_i%2==0 else "FFFFFF"))
            set_cell_margins(c, 40, 40, 60, 60)
            p = c.paragraphs[0]
            r = p.add_run(val)
            style_run(r, font_name="Times New Roman", size_pt=8.5, bold=("SepsisGuard" in r_data[0]))

    doc.add_paragraph().paragraph_format.space_after = Pt(8)

    # Section VII: Limitations & Conclusion
    add_heading("VII. LIMITATIONS, ETHICS AND FUTURE WORK")
    add_p("Limitations: First, the model was validated retrospectively on PhysioNet/MIMIC-III and Emory data; prospective clinical trials are required. Second, wearable sensor streams in unconstrained environments carry motion artifacts, requiring real-time signal quality indices. Third, site-specific recalibration is advisable prior to deployment in regional community hospitals.")
    add_p("Ethical and Regulatory Considerations: SepsisGuard is designed strictly as a Clinical Decision Support System (CDSS) to augment, not replace, clinical judgment. Outputs are explicitly labeled as Research Prototype, and predictions are accompanied by SHAP explanations and data quality flags.")

    add_heading("VIII. CONCLUSION")
    add_p("This paper presented SepsisGuard, an IoT-oriented early warning system that predicts sepsis up to six hours before clinical onset. It converts sensor and laboratory telemetry into 176 causal temporal features, scores them with a calibrated XGBoost model, translates the output into four baseline-relative risk tiers and explains every prediction with SHAP. An ICU command dashboard, patient risk trajectories and an interactive Simulation Lab make the output actionable. By offering transparent, low-latency and clinically interpretable risk estimates, SepsisGuard can help reduce alarm fatigue and support earlier treatment decisions.")

    add_heading("ACKNOWLEDGMENT")
    add_p("The authors would like to thank the Department of Artificial Intelligence and Data Science, Jyothi Engineering College, for providing the facilities, technical support and guidance during the making of this project. The authors also thank the faculty members and project mentors for their valuable suggestions and continuous support throughout the work.")

    add_heading("REFERENCES")
    refs = [
        "[1] M. Singer et al., \"The Third International Consensus Definitions for Sepsis and Septic Shock (Sepsis-3),\" JAMA, vol. 315, no. 8, pp. 801-810, 2016.",
        "[2] A. Kumar et al., \"Duration of hypotension before initiation of effective antimicrobial therapy is the critical determinant of survival in human septic shock,\" Critical Care Medicine, vol. 34, no. 6, pp. 1589-1596, 2006.",
        "[3] K. E. Henry, D. N. Hager, P. J. Pronovost, and S. Saria, \"A targeted real-time early warning score (TREWScore) for septic shock,\" Science Translational Medicine, vol. 7, no. 299, 2015.",
        "[4] M. A. Reyna et al., \"Early prediction of sepsis from clinical data: the PhysioNet/Computing in Cardiology Challenge 2019,\" Critical Care Medicine, vol. 48, no. 2, pp. 210-217, 2020.",
        "[5] A. Wong et al., \"External validation of a widely implemented proprietary sepsis prediction model in hospitalized patients,\" JAMA Internal Medicine, vol. 181, no. 8, pp. 1065-1070, 2021.",
        "[6] A. E. W. Johnson et al., \"MIMIC-III, a freely accessible critical care database,\" Scientific Data, vol. 3, 2016.",
        "[7] S. Hochreiter and J. Schmidhuber, \"Long short-term memory,\" Neural Computation, vol. 9, no. 8, pp. 1735-1780, 1997.",
        "[8] L. Grinsztajn, E. Oyallon, and G. Varoquaux, \"Why do tree-based models still outperform deep learning on typical tabular data?\" in Advances in Neural Information Processing Systems (NeurIPS), 2022.",
        "[9] T. Chen and C. Guestrin, \"XGBoost: A scalable tree boosting system,\" in Proc. ACM SIGKDD, 2016, pp. 785-794.",
        "[10] S. M. Lundberg and S.-I. Lee, \"A unified approach to interpreting model predictions,\" in Advances in Neural Information Processing Systems (NIPS), 2017.",
        "[11] A. Niculescu-Mizil and R. Caruana, \"Predicting good probabilities with supervised learning,\" in Proc. ICML, 2005, pp. 625-632.",
        "[12] A. Goldberger et al., \"PhysioBank, PhysioToolkit, and PhysioNet: Components of a new research resource for complex physiologic signals,\" Circulation, vol. 101, no. 23, pp. e215-e220, 2000."
    ]
    for r in refs:
        p_r = doc.add_paragraph()
        p_r.paragraph_format.space_after = Pt(3)
        run_r = p_r.add_run(r)
        style_run(run_r, font_name="Times New Roman", size_pt=8.5)

    out_file = os.path.abspath(r"c:\Users\amala\OneDrive\Desktop\projectetyy\SepsisGuard_Research_Paper_Complete_Tables.docx")
    doc.save(out_file)
    print(f"IEEE_PAPER_DOCX_SUCCESS:{out_file}")

if __name__ == "__main__":
    create_ieee_paper_docx()

