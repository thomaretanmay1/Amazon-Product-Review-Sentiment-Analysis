#!/usr/bin/env python3
"""Regenerate Sentiment_Analysis_Report.docx from sentiment_metrics.json and charts."""

import json
from datetime import datetime

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt, RGBColor

M = json.load(open("sentiment_metrics.json"))
OUT = "Sentiment_Analysis_Report.docx"
MUTED = RGBColor(0x55, 0x5F, 0x6E)


def table(doc, headers, rows, size=9, cap=None):
    if cap:
        c = doc.add_paragraph(cap)
        c.runs[0].font.size = Pt(9)
        c.runs[0].font.color.rgb = MUTED
        c.paragraph_format.space_after = Pt(2)
    t = doc.add_table(rows=1, cols=len(headers))
    t.style = "Light List Accent 1"
    for i, h in enumerate(headers):
        t.rows[0].cells[i].text = h
    for row in rows:
        cells = t.add_row().cells
        for i, v in enumerate(row):
            cells[i].text = str(v)
            for p in cells[i].paragraphs:
                for r in p.runs:
                    r.font.size = Pt(size)
    doc.add_paragraph()
    return t


def figure(doc, path, caption, width=6.0):
    doc.add_picture(path, width=Inches(width))
    doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
    cap = doc.add_paragraph(caption)
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cap.runs[0].font.size = Pt(9)
    cap.runs[0].font.color.rgb = MUTED


def build():
    f, d = M["final"], M["dataset"]
    doc = Document()
    doc.core_properties.title = "Amazon Product Review Sentiment Analysis - Project Report"
    doc.core_properties.author = ""
    doc.core_properties.comments = ""

    doc.add_heading("Amazon Product Review Sentiment Analysis", 0)
    sub = doc.add_paragraph("Project report: data, method, evaluation and demo predictions")
    sub.runs[0].font.color.rgb = MUTED
    meta = doc.add_paragraph(
        f"Document date: {datetime.now().strftime('%d %B %Y')}    "
        f"Test accuracy {f['accuracy']:.3f}    F1 {f['f1']:.3f}")
    meta.runs[0].font.color.rgb = MUTED
    meta.runs[0].font.size = Pt(9)

    doc.add_heading("1. Overview", level=1)
    doc.add_paragraph(
        "This project is a machine learning application that classifies Amazon product "
        "reviews as positive or negative. Review text is loaded and cleaned, converted "
        "to numerical TF-IDF features, split into training and test sets, and used to "
        "train Scikit-learn classifiers. The tuned model is saved to disk and applied "
        "to new, unseen reviews. Evaluation uses accuracy and F1-score together with "
        "precision, recall, ROC AUC and a confusion matrix."
    )
    for o in [
        "Classify product reviews as positive or negative.",
        "Load and clean review text, vectorize it, split train/test data.",
        "Train classification models with Scikit-learn and predict on new reviews.",
        "Evaluate with accuracy and F1-score.",
    ]:
        doc.add_paragraph(o, style="List Bullet")

    doc.add_heading("2. Dataset", level=1)
    doc.add_paragraph(
        f"1,000 labelled Amazon cell-phone reviews from the Sentiment Labelled "
        f"Sentences collection (Kotzias et al., KDD 2015; UCI repository ID 331). "
        f"The classes are perfectly balanced and the stratified split keeps that "
        f"balance in both parts.")
    table(doc, ["Property", "Value"], [
        ["Reviews", f"{d['rows']:,}"],
        ["Positive / negative", f"{d['positive']} / {d['negative']}"],
        ["Training rows", d["train"]],
        ["Test rows", d["test"]],
        ["Format", "tab-separated: review text, label (0 or 1)"],
    ])

    doc.add_heading("3. Project Files", level=1)
    table(doc, ["File", "Purpose"], [
        ["Sentiment_Analysis.ipynb", "Executable notebook: full pipeline, charts, saved metrics"],
        ["sentiment_data/amazon_cells_labelled.txt", "Raw labelled reviews"],
        ["sentiment_model.joblib", "Tuned TF-IDF + logistic regression pipeline"],
        ["sentiment_metrics.json", "All result tables consumed by the report and paper generators"],
        ["charts_sentiment/", "Four PNG charts saved by the notebook"],
        ["generate_sentiment_report_docx.py", "Regenerates this report"],
        ["generate_sentiment_paper_docx.py", "Regenerates the research paper"],
    ])

    doc.add_heading("4. Running the Application", level=1)
    doc.add_paragraph("In Google Colab: upload Sentiment_Analysis.ipynb and run all cells; "
                      "the loader downloads the dataset from UCI when no local copy exists.")
    doc.add_paragraph("Locally, with pandas, numpy, matplotlib and scikit-learn installed:")
    p = doc.add_paragraph()
    r = p.add_run("jupyter notebook Sentiment_Analysis.ipynb")
    r.font.name = "Consolas"; r.font.size = Pt(9.5)
    doc.add_paragraph("To classify new reviews with the saved model:")
    p = doc.add_paragraph()
    r = p.add_run('python -c "import joblib; m = joblib.load(\'sentiment_model.joblib\'); '
                  'print(m.predict([\'great phone, works well\']))"')
    r.font.name = "Consolas"; r.font.size = Pt(9)

    doc.add_heading("5. How It Works", level=1)
    for i, s in enumerate([
        "Load: read the tab-separated file with pandas; verify balance and missing values.",
        "Clean: lower-case, remove URLs and non-letter characters, collapse whitespace; "
        "stopwords are kept because negations carry sentiment.",
        "Split: stratified 80/20 train/test split with a fixed seed.",
        "Vectorize: TF-IDF over unigrams and bigrams converts text to a numeric matrix.",
        "Train and compare: logistic regression, multinomial Naive Bayes, linear SVC and "
        "random forest, each scored on the held-out test set and with 5-fold cross-validation.",
        "Tune: grid search with 5-fold cross-validation over n-gram range, minimum document "
        "frequency, sublinear scaling and regularization strength.",
        "Evaluate: accuracy, precision, recall, F1, ROC AUC, confusion matrix and "
        "classification report on the test set.",
        "Persist and predict: the tuned pipeline is saved with joblib, reloaded, and used "
        "to predict the sentiment of new review sentences with probabilities.",
    ], 1):
        doc.add_paragraph(f"{i}. {s}")

    doc.add_heading("6. Cleaning and Vectorization Choices", level=1)
    doc.add_paragraph(
        "The ablation below fixes the classifier (logistic regression, C=10) and varies "
        "only the text preparation. Cleaning helps slightly over raw text; removing "
        "stopwords costs six accuracy points because negations and intensifiers are "
        "informative; bigrams add the largest single gain.")
    table(doc, ["Vectorizer", "Text variant", "Features", "Accuracy", "F1"],
          [[a["vectorizer"], a["variant"], a["features"],
            f"{a['accuracy']:.3f}", f"{a['f1']:.3f}"] for a in M["ablation"]],
          cap="Table 1. Vectorization and cleaning ablation.")
    figure(doc, "charts_sentiment/01_ablation.png",
           "Figure 1. Ablation over vectorizers and cleaning variants.", 6.0)

    doc.add_heading("7. Model Comparison and Tuning", level=1)
    table(doc, ["Model", "Accuracy", "Precision", "Recall", "F1", "CV accuracy", "CV F1"],
          [[r["model"], f"{r['accuracy']:.3f}", f"{r['precision']:.3f}",
            f"{r['recall']:.3f}", f"{r['f1']:.3f}", r["cv_acc"], r["cv_f1"]]
           for r in M["models"]],
          cap="Table 2. Classifier comparison on the held-out test set with 5-fold CV on training data.")
    figure(doc, "charts_sentiment/02_model_comparison.png",
           "Figure 2. Accuracy and F1 by classifier.", 6.0)
    doc.add_paragraph(
        "Grid search selected " + ", ".join(f"{k}={v}" for k, v in M["grid"]["best_params"].items())
        + f" with cross-validated F1 {M['grid']['best_cv_f1']:.3f}."
    )

    doc.add_heading("8. Final Evaluation", level=1)
    table(doc, ["Metric", "Value"], [
        ["Accuracy", f"{f['accuracy']:.3f}"],
        ["Precision", f"{f['precision']:.3f}"],
        ["Recall", f"{f['recall']:.3f}"],
        ["F1-score", f"{f['f1']:.3f}"],
        ["ROC AUC", f"{f['auc']:.3f}"],
        ["Confusion matrix (neg, pos)", str(M["confusion_matrix"])],
        ["Test errors", f"{M['n_errors']} of {M['dataset']['test']}"],
    ], cap="Table 3. Tuned model on the held-out test set.")
    figure(doc, "charts_sentiment/03_confusion_roc.png",
           "Figure 3. Confusion matrix and ROC curve of the tuned model.", 6.2)

    doc.add_heading("9. Demo: Predicting Sentiment on New Reviews", level=1)
    doc.add_paragraph(
        "The saved pipeline is reloaded from disk and applied to eight unseen sentences. "
        "All eight receive the intended label; the probability column shows confidence.")
    table(doc, ["Review", "Predicted", "P(positive)"],
          [[r["review"], r["predicted"], f"{r['p(positive)']:.3f}"] for r in M["demo"]],
          cap="Table 4. Predictions on new reviews.")

    doc.add_heading("10. Error Analysis", level=1)
    doc.add_paragraph(
        f"{M['n_errors']} of {M['dataset']['test']} test reviews are misclassified. "
        "Typical failures are terse or ironic sentences whose polarity depends on context "
        "the bag-of-words model cannot see.")
    table(doc, ["Review", "True", "Predicted"],
          [[e["review"][:90], "positive" if e["true"] == 1 else "negative",
            "positive" if e["predicted"] == 1 else "negative"] for e in M["errors"]],
          cap="Table 5. Sample misclassifications.")

    doc.add_heading("11. Key Findings", level=1)
    for i, s in enumerate([
        f"The tuned TF-IDF + logistic regression pipeline reaches accuracy "
        f"{f['accuracy']:.3f}, F1 {f['f1']:.3f} and ROC AUC {f['auc']:.3f} on held-out data.",
        "Bigram TF-IDF on lightly cleaned text is the strongest representation; removing "
        "stopwords degrades F1 by about six points.",
        "Linear models match or beat the random forest at a fraction of the training cost, "
        "consistent with the literature on sparse text features.",
        "The most positive weights are great, good, works, excellent; the most negative are "
        "not, poor, worst, bad - face-valid polarity cues.",
        "Remaining errors concentrate in short, context-dependent reviews, the known limit "
        "of bag-of-words models.",
    ], 1):
        doc.add_paragraph(f"{i}. {s}")

    doc.add_heading("12. Reproducing", level=1)
    for cmd in ["jupyter notebook Sentiment_Analysis.ipynb",
                "python generate_sentiment_report_docx.py",
                "python generate_sentiment_paper_docx.py"]:
        p = doc.add_paragraph()
        r = p.add_run(cmd)
        r.font.name = "Consolas"; r.font.size = Pt(9.5)
    doc.add_paragraph(
        "The notebook recomputes every metric and rewrites sentiment_metrics.json; both "
        "generators read that file, so documents always match the executed analysis.")

    doc.save(OUT)
    print("wrote", OUT)


if __name__ == "__main__":
    build()
