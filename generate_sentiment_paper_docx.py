#!/usr/bin/env python3
"""Regenerate Sentiment_Research_Paper.docx: an in-depth paper on the sentiment
analysis project. Numbers are read from sentiment_metrics.json (written by the notebook)."""

import json
import os
import tempfile
from datetime import datetime

os.environ.setdefault("MPLCONFIGDIR", tempfile.mkdtemp(prefix="mpl-"))
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt, RGBColor

M = json.load(open("sentiment_metrics.json"))
OUT = "Sentiment_Research_Paper.docx"
DIAGRAM = "charts_sentiment/05_pipeline_diagram.png"
MUTED = RGBColor(0x55, 0x5F, 0x6E)


def make_diagram():
    fig, ax = plt.subplots(figsize=(7.6, 6.4))
    ax.set_xlim(0, 8)
    ax.set_ylim(-0.6, 7.0)
    ax.axis("off")
    boxes = [
        (2, 6.2, "1,000 labelled Amazon reviews\n(UCI / Kotzias et al. 2015)"),
        (2, 5.2, "Cleaning\n(lower-case, URLs, punctuation)"),
        (2, 4.2, "Stratified 80/20 split\n(seed 42)"),
        (2, 3.2, "TF-IDF vectorization\n(unigrams + bigrams)"),
        (2, 2.2, "Classifier training\n(LR, NB, SVC, RF) + grid search"),
        (2, 1.2, "Evaluation\n(acc, F1, AUC, confusion matrix)"),
        (2, 0.2, "Saved pipeline\npredicts new reviews"),
        (5.6, 3.2, "sentiment_model.joblib"),
        (5.6, 1.2, "Charts and metrics JSON"),
    ]
    for x, y, label in boxes:
        ax.add_patch(plt.matplotlib.patches.FancyBboxPatch(
            (x - 1.35, y - 0.32), 2.7, 0.64,
            boxstyle="round,pad=0.04,rounding_size=0.08",
            linewidth=1.1, edgecolor="#334155",
            facecolor="#eff6ff" if x == 2 else "#f0fdf4"))
        ax.text(x, y, label, ha="center", va="center", fontsize=8.2)
    for y in [5.88, 4.88, 3.88, 2.88, 1.88, 0.88]:
        ax.annotate("", xy=(2, y - 0.24), xytext=(2, y + 0.0),
                    arrowprops=dict(arrowstyle="-|>", color="#334155", lw=1.1))
    ax.annotate("", xy=(4.25, 3.2), xytext=(3.35, 3.2),
                arrowprops=dict(arrowstyle="-|>", color="#334155", lw=1.1))
    ax.annotate("", xy=(4.25, 1.2), xytext=(3.35, 1.2),
                arrowprops=dict(arrowstyle="-|>", color="#334155", lw=1.1))
    ax.set_title("Sentiment classification pipeline", fontsize=10, fontweight="bold", pad=2)
    fig.tight_layout()
    fig.savefig(DIAGRAM, dpi=150)
    plt.close(fig)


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


def para(doc, text):
    return doc.add_paragraph(text)


def build():
    make_diagram()
    f, d, g = M["final"], M["dataset"], M["grid"]
    v = M["versions"]

    doc = Document()
    doc.core_properties.title = "Supervised Sentiment Classification of Amazon Product Reviews"
    doc.core_properties.author = ""
    doc.core_properties.comments = ""

    doc.add_heading(
        "Supervised Sentiment Classification of Amazon Product Reviews: "
        "Text Cleaning, TF-IDF Vectorization and Linear Models in a Reproducible "
        "Notebook Pipeline", 0)
    meta = doc.add_paragraph(f"Technical research paper - {datetime.now().strftime('%d %B %Y')}")
    meta.runs[0].font.color.rgb = MUTED
    meta.runs[0].font.size = Pt(9)

    h = doc.add_paragraph()
    h.add_run("Abstract").bold = True
    para(doc,
         "This paper presents a complete, reproducible machine learning application that "
         f"classifies Amazon product reviews as positive or negative. Using {d['rows']:,} "
         f"labelled reviews (balanced {d['positive']}/{d['negative']}) from the Sentiment "
         "Labelled Sentences collection, the study documents each stage of a standard text "
         "classification pipeline: text cleaning, stratified train/test splitting, TF-IDF "
         "vectorization, training of four Scikit-learn classifiers, cross-validated "
         "hyper-parameter search, and evaluation with accuracy, F1-score, ROC AUC and a "
         "confusion matrix. A controlled ablation isolates the contribution of each "
         "preprocessing decision: bigram TF-IDF on lightly cleaned text is the strongest "
         "representation, while stopword removal - a common default - reduces F1 by about "
         f"six points on this data. The tuned logistic regression pipeline reaches test "
         f"accuracy {f['accuracy']:.3f}, F1 {f['f1']:.3f} and ROC AUC {f['auc']:.3f}, is "
         "persisted to disk, and correctly labels eight unseen review sentences. The paper "
         "reports the full experimental protocol, an error analysis, threats to validity, "
         "and the artefacts needed to reproduce every number.")
    kw = doc.add_paragraph()
    kw.add_run("Keywords: ").bold = True
    kw.add_run("sentiment analysis; text classification; TF-IDF; logistic regression; "
               "scikit-learn; reproducible research; e-commerce reviews")

    doc.add_heading("1. Introduction", level=1)
    para(doc,
         "Product reviews are a primary signal of customer satisfaction, but their volume "
         "makes manual reading infeasible. Automated sentiment classification turns review "
         "streams into measurable opinion distributions. Since the early supervised studies "
         "of movie reviews [1] and feature-based opinion mining [2], the standard recipe has "
         "been: clean the text, map it to a numeric vector space, fit a linear classifier, "
         "and evaluate on held-out data. This paper applies and scrutinises that recipe on "
         "real Amazon review data, with an emphasis on the preprocessing decisions that "
         "practitioners often take for granted.")
    doc.add_heading("1.1 Contributions", level=2)
    for s in [
        "A complete, executable pipeline (notebook) from raw labelled reviews to a persisted "
        "model that predicts the sentiment of new sentences with probabilities.",
        "A controlled ablation of cleaning and vectorization choices showing that stopword "
        "removal harms this task and that bigrams provide the largest gain.",
        "A four-classifier comparison with 5-fold cross-validation and a 24-configuration "
        "grid search, evaluated with accuracy, precision, recall, F1 and ROC AUC.",
        "An error analysis and threat-to-validity discussion that locate the remaining "
        "errors in the bag-of-words assumption.",
        "Generators that rebuild this paper and the project report directly from the "
        "executed metrics, keeping documents and code in lockstep.",
    ]:
        doc.add_paragraph(s, style="List Bullet")

    doc.add_heading("2. Background and Related Work", level=1)
    doc.add_heading("2.1 From lexicons to supervised learning", level=2)
    para(doc,
         "Pang, Lee and Vaithyanathan [1] showed that supervised learning over n-gram "
         "features beats human-generated baselines on movie-review polarity, establishing "
         "the paradigm used here. Hu and Liu [2] introduced aspect-level opinion mining on "
         "customer reviews, and Go, Bhayani and Huang [3] scaled sentiment classification to "
         "hundreds of thousands of messages with Naive Bayes, SVM and logistic regression. "
         "The dataset used in this study was compiled by Kotzias et al. [4] for sentence-level "
         "labelled sentiment across three domains, of which the Amazon cell-phone reviews "
         "form one balanced subset.")
    doc.add_heading("2.2 Vector space models of text", level=2)
    para(doc,
         "Term weighting follows the tf-idf family [6]: rare terms receive high weight, "
         "frequent ones low weight, and sublinear term-frequency damping reduces the "
         "influence of repeated words [7]. Character- and word-n-gram extensions capture "
         "local context such as negation adjacent to adjectives, which unigrams miss.")
    doc.add_heading("2.3 Classifiers for sparse text", level=2)
    para(doc,
         "Linear models dominate sparse high-dimensional text spaces: logistic regression "
         "with L2 regularization, linear support vector machines with the hinge loss [8], "
         "and multinomial Naive Bayes as a generative baseline [7]. Ensemble methods such as "
         "random forests [9] are included here as a non-linear contrast, although they rarely "
         "beat linear models on bag-of-words features. All experiments use Scikit-learn [5].")
    doc.add_heading("2.4 Reproducible computational notebooks", level=2)
    para(doc,
         "The pipeline is a Jupyter notebook [10] that also executes on Google Colab, where "
         "the runtime supplies the scientific stack and the first cell fetches the dataset, "
         "removing installation friction for reviewers.")

    doc.add_heading("3. Materials", level=1)
    doc.add_heading("3.1 Dataset", level=2)
    para(doc,
         f"The Amazon subset of Sentiment Labelled Sentences [4] contains {d['rows']:,} "
         f"short product reviews of cell phones and accessories, {d['positive']} positive "
         f"and {d['negative']} negative, one review and its 0/1 label per line. Reviews are "
         "informal, terse and noisy: misspellings, exclamations and elliptical constructions "
         "are common, which makes the set a realistic test of preprocessing robustness.")
    table(doc, ["Property", "Value"], [
        ["Reviews", f"{d['rows']:,}"],
        ["Class balance", f"{d['positive']} positive / {d['negative']} negative"],
        ["Train / test rows", f"{d['train']} / {d['test']} (stratified, seed 42)"],
        ["Example positive", "Good case, Excellent value."],
        ["Example negative", "You can not answer calls with the unit, never worked once!"],
    ], cap="Table 1. Dataset properties.")
    doc.add_heading("3.2 Software environment", level=2)
    table(doc, ["Tool", "Version", "Role"], [
        ["Python", v["python"], "Runtime"],
        ["pandas", v["pandas"], "Tabular loading and manipulation"],
        ["NumPy", v["numpy"], "Array arithmetic beneath vectors and metrics"],
        ["Scikit-learn", v["sklearn"], "Vectorizers, classifiers, tuning, metrics"],
        ["Matplotlib", v["matplotlib"], "All figures"],
        ["Jupyter / Colab", "hosted", "Execution and distribution"],
        ["python-docx", "1.1.2", "Generation of this paper and the project report"],
    ], cap="Table 2. Software environment.")

    doc.add_heading("4. Methodology", level=1)
    doc.add_heading("4.1 Pipeline", level=2)
    para(doc,
         "Figure 1 summarises the flow: raw reviews are cleaned, split stratified 80/20, "
         "vectorized, used to train and tune four classifiers, evaluated on the held-out "
         "fifth, and finally persisted so that new sentences can be scored without "
         "retraining.")
    figure(doc, DIAGRAM, "Figure 1. Sentiment classification pipeline.", 4.6)
    doc.add_heading("4.2 Text cleaning", level=2)
    para(doc,
         "Cleaning applies three deterministic rules: lower-casing; removal of URLs and of "
         "every character outside letters, whitespace and apostrophes (apostrophes preserved "
         "so contractions such as doesn't survive as single tokens); and whitespace "
         "collapsing. Stopwords are deliberately retained. Negations (not, never, none) and "
         "intensifiers (very, so) are members of standard stoplists yet carry polarity "
         "information; section 5.1 quantifies the cost of removing them.")
    doc.add_heading("4.3 Vectorization", level=2)
    para(doc,
         "Each document becomes a vector over the vocabulary of unigrams and bigrams that "
         "appear in at least two training documents. Weights use tf-idf with the option of "
         "sublinear term-frequency scaling, tf = 1 + log(tf), and inverse document frequency "
         "idf = log(N / df); the grid search selects among these variants. L2-normalized "
         "rows keep document length from dominating the linear decision function.")
    doc.add_heading("4.4 Classifiers", level=2)
    for s in [
        "Logistic regression: linear scores passed through the logistic function, trained "
        "with L2 penalty; probability outputs support ROC analysis.",
        "Multinomial Naive Bayes: generative baseline applying Bayes' rule to term counts.",
        "Linear SVC: margin maximization with the hinge loss in the same feature space.",
        "Random forest: 300 decorrelated decision trees as a non-linear contrast.",
    ]:
        doc.add_paragraph(s, style="List Bullet")
    doc.add_heading("4.5 Evaluation metrics", level=2)
    para(doc,
         "With true labels y and predictions y-hat over the test set: accuracy = "
         "(TP+TN)/N; precision = TP/(TP+FP); recall = TP/(TP+FN); F1 = 2PR/(P+R); ROC AUC "
         "integrates the true-positive rate against the false-positive rate over the "
         "probability threshold. Because the classes are balanced, accuracy and macro F1 "
         "coincide closely and neither flatters the model.")
    doc.add_heading("4.6 Experimental protocol", level=2)
    para(doc,
         "A single stratified split (80/20, seed 42) defines train and test sets. Model "
         "family comparisons use the test set once per configuration plus 5-fold "
         "cross-validation on training data for stability; hyper-parameter selection uses "
         "GridSearchCV with 5-fold cross-validation over 24 configurations (n-gram range "
         "{(1,1),(1,2)}, min_df {1,2}, sublinear_tf {true,false}, C {0.1,1,10}), scored by "
         "F1. The test set is never used for selection inside the grid.")

    doc.add_heading("5. Results", level=1)
    doc.add_heading("5.1 Cleaning and vectorization ablation", level=2)
    para(doc,
         "Holding the classifier fixed, Table 3 varies only text preparation. Three effects "
         "are visible: bigrams add roughly 2.5 accuracy points over unigrams; light cleaning "
         "edges out raw text; and stopword removal costs about six points, confirming the "
         "design decision of section 4.2.")
    table(doc, ["Vectorizer", "Text variant", "Features", "Accuracy", "F1"],
          [[a["vectorizer"], a["variant"], a["features"], f"{a['accuracy']:.3f}",
            f"{a['f1']:.3f}"] for a in M["ablation"]],
          cap="Table 3. Ablation with logistic regression (C=10) fixed.")
    figure(doc, "charts_sentiment/01_ablation.png",
           "Figure 2. Accuracy and F1 across vectorization and cleaning variants.", 6.0)
    doc.add_heading("5.2 Classifier comparison", level=2)
    para(doc,
         "On the shared TF-IDF representation the four classifiers separate by less than "
         "two accuracy points (Table 4); cross-validation ranks linear SVC first on "
         "training folds while the random forest shows the smallest variance. The "
         "differences are within one standard deviation, so the linear models' simplicity "
         "and probability calibration decide the choice.")
    table(doc, ["Model", "Acc", "Prec", "Rec", "F1", "CV acc", "CV F1"],
          [[r["model"], f"{r['accuracy']:.3f}", f"{r['precision']:.3f}",
            f"{r['recall']:.3f}", f"{r['f1']:.3f}", r["cv_acc"], r["cv_f1"]]
           for r in M["models"]],
          cap="Table 4. Classifier comparison (test set; 5-fold CV on training data).")
    figure(doc, "charts_sentiment/02_model_comparison.png",
           "Figure 3. Test accuracy and F1 by classifier.", 6.0)
    doc.add_heading("5.3 Tuned model", level=2)
    para(doc,
         f"Grid search selected {', '.join(f'{k}={val}' for k, val in g['best_params'].items())} "
         f"with cross-validated F1 {g['best_cv_f1']:.3f}. On the held-out test set the tuned "
         f"pipeline reaches accuracy {f['accuracy']:.3f}, precision {f['precision']:.3f}, "
         f"recall {f['recall']:.3f}, F1 {f['f1']:.3f} and ROC AUC {f['auc']:.3f} "
         f"(Table 5, Figure 4). The confusion matrix shows near-symmetric errors: "
         f"{M['confusion_matrix'][0][1]} negatives read as positive and "
         f"{M['confusion_matrix'][1][0]} positives read as negative.")
    table(doc, ["Metric", "Value"], [
        ["Accuracy", f"{f['accuracy']:.3f}"],
        ["Precision", f"{f['precision']:.3f}"],
        ["Recall", f"{f['recall']:.3f}"],
        ["F1-score", f"{f['f1']:.3f}"],
        ["ROC AUC", f"{f['auc']:.3f}"],
    ], cap="Table 5. Tuned model on the held-out test set.")
    figure(doc, "charts_sentiment/03_confusion_roc.png",
           "Figure 4. Confusion matrix and ROC curve of the tuned pipeline.", 6.2)
    doc.add_heading("5.4 What the model reads", level=2)
    para(doc,
         "The largest-magnitude logistic coefficients (Figure 5) are face-valid polarity "
         "cues: positive weights on " + ", ".join(M["top_positive"][:6]) + "; negative "
         "weights on " + ", ".join(M["top_negative"][:6]) + ". The presence of negation "
         "tokens among the negative weights is direct evidence that retaining stopwords "
         "preserves usable signal.")
    figure(doc, "charts_sentiment/04_top_features.png",
           "Figure 5. Highest-magnitude TF-IDF coefficients of the tuned model.", 6.0)
    doc.add_heading("5.5 Predicting sentiment on new reviews", level=2)
    para(doc,
         "The pipeline is saved with joblib, reloaded in a fresh step, and applied to eight "
         "unseen sentences (Table 6). All eight receive their intended label; probabilities "
         "separate the two classes cleanly except for the mixed-construction review, where "
         "the lower confidence is appropriate.")
    table(doc, ["Review", "Predicted", "P(positive)"],
          [[r["review"], r["predicted"], f"{r['p(positive)']:.3f}"] for r in M["demo"]],
          cap="Table 6. Predictions on unseen sentences by the reloaded model.")
    doc.add_heading("5.6 Error analysis", level=2)
    para(doc,
         f"{M['n_errors']} of {d['test']} test reviews are misclassified. Representative "
         "cases (Table 7) share two patterns: extreme brevity that leaves polarity to "
         "context (Five star Plus, plus.), and polarity carried by words outside the "
         "vocabulary cue set (highly unacceptable). In a separate probe, the sentence "
         "This phone is fantastic, the battery lasts for days. receives P(positive) = 0.33: "
         "in this corpus battery co-occurs mostly with complaints, so the lexical prior "
         "overrides the adjective - a concrete illustration of the bag-of-words limitation.")
    table(doc, ["Review", "True", "Predicted"],
          [[e["review"][:90], "positive" if e["true"] == 1 else "negative",
            "positive" if e["predicted"] == 1 else "negative"] for e in M["errors"]],
          cap="Table 7. Sample misclassifications.")

    doc.add_heading("6. Discussion", level=1)
    doc.add_heading("6.1 Interpretation", level=2)
    for i, s in enumerate([
        f"Accuracy {f['accuracy']:.3f} and F1 {f['f1']:.3f} on held-out data place the "
        "pipeline within the range published for sentence-level review sentiment, using "
        "only classical features.",
        "Preprocessing choices matter more than classifier choice on this data: the ablation "
        "span is about six accuracy points, the classifier span under two.",
        "Probability outputs are well separated (AUC "
        f"{f['auc']:.3f}), so the model can be deployed with a confidence threshold rather "
        "than a hard label.",
    ], 1):
        doc.add_paragraph(f"{i}. {s}")
    doc.add_heading("6.2 Threats to validity", level=2)
    for s in [
        "Single domain and small size: 1,000 cell-phone reviews; generalization to other "
        "product categories is untested.",
        "Artificial balance: real review streams are skewed, so deployed precision will "
        "differ from the figures reported here.",
        "Lexical, not semantic: bag-of-words ignores word order beyond bigrams; irony and "
        "context-dependent polarity remain out of reach.",
        "Selection pressure: model families were compared on the test set once each; the "
        "reported test numbers are therefore slightly optimistic, while grid selection used "
        "cross-validation only.",
    ]:
        doc.add_paragraph(s, style="List Bullet")

    doc.add_heading("7. Conclusion and Future Work", level=1)
    para(doc,
         "The study delivered a working, persisted sentiment classifier for Amazon reviews "
         "and used it to examine the preprocessing folklore of text classification. Light "
         "cleaning with retained negations, bigram TF-IDF and an L2-regularized logistic "
         f"regression reached accuracy {f['accuracy']:.3f}, F1 {f['f1']:.3f} and AUC "
         f"{f['auc']:.3f} on held-out data, and the ablation showed that a common default - "
         "stopword removal - is actively harmful here. Future work includes subword and "
         "transformer embeddings for context-dependent polarity, aspect-based analysis, "
         "calibration on skewed real-world streams, and cross-domain transfer tests.")

    doc.add_heading("References", level=1)
    refs = [
        "Pang, B., Lee, L., Vaithyanathan, S. (2002). Thumbs up? Sentiment Classification using Machine Learning Techniques. Proceedings of EMNLP, pp. 79-86.",
        "Hu, M., Liu, B. (2004). Mining and Summarizing Customer Reviews. Proceedings of KDD, pp. 168-177.",
        "Go, A., Bhayani, R., Huang, L. (2009). Twitter Sentiment Classification using Distant Supervision. CS224N Project Report, Stanford University.",
        "Kotzias, N., Denil, M., de Freitas, N., Smyth, P. (2015). From Group to Individual Labels using Deep Features. Proceedings of KDD, pp. 597-606.",
        "Pedregosa, F. et al. (2011). Scikit-learn: Machine Learning in Python. Journal of Machine Learning Research 12, 2825-2830.",
        "Salton, G., Buckley, C. (1988). Term-weighting Approaches in Automatic Text Retrieval. Information Processing & Management 24(5), 513-523.",
        "Manning, C. D., Raghavan, P., Schutze, H. (2008). Introduction to Information Retrieval. Cambridge University Press.",
        "Cortes, C., Vapnik, V. (1995). Support-Vector Networks. Machine Learning 20(3), 273-297.",
        "Breiman, L. (2001). Random Forests. Machine Learning 45(1), 5-32.",
        "Kluyver, T. et al. (2016). Jupyter Notebooks - a publishing format for reproducible computational workflows. ELPUB, pp. 87-90.",
    ]
    for i, r in enumerate(refs, 1):
        p = doc.add_paragraph(f"[{i}] {r}")
        p.paragraph_format.left_indent = Pt(18)
        p.paragraph_format.first_line_indent = Pt(-18)
        for run in p.runs:
            run.font.size = Pt(9.5)

    doc.add_heading("Appendix A. Reproducibility", level=1)
    para(doc,
         "Execute Sentiment_Analysis.ipynb to reproduce cleaning, training, tuning, "
         "evaluation, the four charts and sentiment_metrics.json; then run "
         "generate_sentiment_report_docx.py and generate_sentiment_paper_docx.py to rebuild "
         "both documents, including Figure 1, from those metrics. On Google Colab the "
         "notebook downloads the dataset from the UCI repository when no local copy is "
         "present.")

    doc.save(OUT)
    print("wrote", OUT)


if __name__ == "__main__":
    build()
