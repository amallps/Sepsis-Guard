from pathlib import Path
import fitz
import matplotlib.pyplot as plt

OUTPUT = Path(r"C:\Users\amala\Downloads\SepsisGuard_Corrected_Results_and_Discussion.pdf")
CHART = Path(r"C:\Users\amala\Downloads\sepsisguard_corrected_metrics_chart.png")

models = ["Logistic Regression", "Random Forest", "XGBoost"]
auroc = [0.7932, 0.7908, 0.8364]
ap = [0.0597, 0.0507, 0.0881]

plt.figure(figsize=(8.4, 4.2))
x = range(len(models))
width = 0.36
plt.bar([i - width/2 for i in x], auroc, width=width, label="AUROC", color="#315B7D")
plt.bar([i + width/2 for i in x], ap, width=width, label="Average precision", color="#2A8C82")
plt.xticks(list(x), models)
plt.ylim(0, 1.0)
plt.ylabel("Metric value")
plt.title("Corrected held-out test discrimination metrics")
plt.grid(axis="y", alpha=0.25)
plt.legend(loc="upper left")
for i, value in enumerate(auroc):
    plt.text(i - width/2, value + 0.02, f"{value:.4f}", ha="center", fontsize=9)
for i, value in enumerate(ap):
    plt.text(i + width/2, value + 0.02, f"{value:.4f}", ha="center", fontsize=9)
plt.tight_layout()
plt.savefig(CHART, dpi=180, bbox_inches="tight")
plt.close()

PDF = fitz.open()
BLUE = (39/255, 72/255, 98/255)
TEAL = (42/255, 140/255, 130/255)
RED = (170/255, 45/255, 45/255)
LIGHT = (244/255, 247/255, 249/255)
DARK = (28/255, 38/255, 48/255)


def new_page(title):
    page = PDF.new_page(width=612, height=792)
    page.draw_rect(fitz.Rect(0, 0, 612, 792), color=None, fill=(1, 1, 1))
    page.draw_rect(fitz.Rect(0, 0, 612, 74), color=None, fill=BLUE)
    page.insert_text((42, 45), title, fontsize=18, fontname="helv", color=(1, 1, 1))
    page.draw_line(fitz.Point(42, 748), fitz.Point(570, 748), color=(0.75, 0.75, 0.75), width=0.6)
    page.insert_text((42, 768), "SepsisGuard corrected evidence report  |  9 December 2026", fontsize=7.5, fontname="helv", color=(0.35, 0.35, 0.35))
    return page


def text(page, rect, content, size=9, color=DARK, bold=False, bullets=False):
    font = "hebo" if bold else "helv"
    page.insert_textbox(fitz.Rect(*rect), content, fontsize=size, fontname=font, color=color,
                        lineheight=1.25, overlay=True)


def table(page, y, headers, rows, widths, height=28, font_size=8):
    x = 42
    for i, h in enumerate(headers):
        page.draw_rect(fitz.Rect(x, y, x + widths[i], y + height), color=(0.45, 0.55, 0.62), fill=BLUE)
        text(page, (x+5, y+7, x+widths[i]-5, y+height-4), h, size=font_size, color=(1,1,1), bold=True)
        x += widths[i]
    y += height
    for r_idx, row in enumerate(rows):
        x = 42
        fill = (0.95, 0.97, 0.98) if r_idx % 2 == 0 else (1, 1, 1)
        for c_idx, value in enumerate(row):
            page.draw_rect(fitz.Rect(x, y, x + widths[c_idx], y + height), color=(0.75, 0.78, 0.80), fill=fill)
            text(page, (x+5, y+7, x+widths[c_idx]-5, y+height-4), str(value), size=font_size,
                 bold=(c_idx == 0), color=DARK)
            x += widths[c_idx]
        y += height
    return y

# Page 1
page = new_page("Corrected Results and Discussion")
text(page, (42, 92, 570, 145),
     "Source basis: frozen CareSense backend artifacts in reports/model_metrics.json and "
     "reports/CARESENSE_MODEL_REPORT.md. These values describe hourly held-out test records, not patient-level clinical validation.",
     size=9.5)

page.insert_image(fitz.Rect(42, 155, 570, 345), filename=str(CHART), keep_proportion=True)

text(page, (42, 355, 570, 390), "Held-out discrimination metrics", size=12, bold=True, color=BLUE)
y = table(page, 397, ["Model", "AUROC", "Average precision", "Research sensitivity"], [
    ["Logistic Regression", "0.7932", "0.0597", "9.31%"],
    ["Random Forest", "0.7908", "0.0507", "8.41%"],
    ["XGBoost", "0.8364", "0.0881", "22.82%"],
], [210, 95, 145, 80], height=34, font_size=8.5)
text(page, (42, y+18, 570, y+72),
     "Cohort: 5,985 patients, 232,838 hourly records, 2,235 positive hours. Prevalence: 0.9599%, not 1.8%. "
     "All three frozen models have equal calibrated and raw AUROC/AP values in the full cohort.", size=9)

# Page 2
page = new_page("XGBoost Operating Point and Lead Time")
text(page, (42, 92, 570, 128), "Frozen XGBoost maximum-F1 research threshold: p >= 0.06359397084821286", size=11, bold=True, color=BLUE)

y = table(page, 145, ["Metric", "Correct value", "Units / note"], [
    ["AUROC", "0.8364", "Full held-out hourly cohort"],
    ["Average precision", "0.0881", "Average precision, not trapezoidal PR-AUC"],
    ["Precision", "12.45%", "510 true positives / 4,097 predicted positives"],
    ["Sensitivity / recall", "22.82%", "510 / 2,235 positive hours"],
    ["Specificity", "98.44%", "227,016 / 230,603 negative hours"],
    ["F1", "0.1611", "Maximum-F1 research threshold"],
], [170, 125, 235], height=32, font_size=8.5)

text(page, (42, 375, 570, 405), "Test confusion matrix", size=12, bold=True, color=BLUE)
y = table(page, 418, ["", "Predicted negative", "Predicted positive"], [
    ["Actual negative", "TN 227,016", "FP 3,587"],
    ["Actual positive", "FN 1,725", "TP 510"],
], [160, 195, 195], height=38, font_size=9)

text(page, (42, 520, 570, 550), "Experimental 1–12-hour lead-time summary", size=12, bold=True, color=BLUE)
text(page, (42, 555, 570, 680),
     "Eligible septic patients: 374\n"
     "Patients with an alert in the 1–12-hour window: 130\n"
     "Patients with no pre-onset alert: 230\n"
     "Conditional median lead inside 1–12 hours: 11.0 hours\n"
     "The 38.5-hour first-alert median includes much earlier alerts and is not proof of useful six-hour warning.",
     size=9.5)

# Page 3
page = new_page("Discussion Corrections and Unsupported Claims")
text(page, (42, 92, 570, 125), "Replace the incorrect PDF statements", size=12, bold=True, color=BLUE)

items = [
    ("Incorrect benchmark table", "Replace SepsisGuard 0.884 AUROC / 0.742 AUPRC / 86.0% sensitivity with 0.8364 / 0.0881 / 22.82%."),
    ("Incorrect Random Forest row", "Replace 0.812 / 0.528 / 72.4% with 0.7908 / 0.0507 / 8.41% at the frozen threshold."),
    ("SOFA and qSOFA rows", "Remove unless the project performs and reports independently reproduced held-out measurements on the same cohort and split."),
    ("Relative difference claim", "XGBoost minus Random Forest: AUROC +0.0456 and average precision +0.0374. The frozen research sensitivities differ by approximately 0.14 percentage points, not 13.6 percentage points."),
    ("Lead-time claim", "Do not state that the model gives a reliable six-hour advance warning. The experimental within-window result is conditional, with 230 missed septic patients."),
    ("Missingness claim", "An 80%-missing-laboratory stress test and AUROC above 0.84 are unsupported by the frozen reports."),
]
y = 138
for heading, body in items:
    page.draw_rect(fitz.Rect(42, y, 570, y+70), color=(0.82,0.84,0.86), fill=LIGHT)
    text(page, (54, y+8, 558, y+28), heading, size=9.5, bold=True, color=RED)
    text(page, (54, y+29, 558, y+66), body, size=8.5)
    y += 78

text(page, (42, 610, 570, 640), "P-1004 and latency clarification", size=12, bold=True, color=BLUE)
text(page, (42, 645, 570, 735),
     "The demo/P-1004 measurements include lactate 6.58 mmol/L, MAP 49 mmHg, platelets 82 x10^3/uL, and WBC 28.8 x10^3/uL. "
     "The exact PDF SHAP values +0.38, +0.28, +0.15, and +0.11 are not frozen result evidence and should be recreated or labeled illustrative. "
     "The 42 ms latency and 50 ms counterfactual latency claims are not established by the repository benchmark artifacts.", size=8.8)

PDF.save(str(OUTPUT), garbage=4, deflate=True)
PDF.close()
CHART.unlink(missing_ok=True)
print(OUTPUT)
