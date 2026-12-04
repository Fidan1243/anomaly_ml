from pathlib import Path
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.enum.style import WD_STYLE_TYPE

ROOT = Path(__file__).resolve().parent
OUT = ROOT / 'Fidan_Imanova_2026150029_ML_Experiment_Report.docx'


def set_cell_shading(cell, fill):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = tcPr.find(qn('w:shd'))
    if shd is None:
        shd = OxmlElement('w:shd')
        tcPr.append(shd)
    shd.set(qn('w:fill'), fill)


def set_cell_text(cell, text, bold=False, color=None, size=9):
    cell.text = ''
    p = cell.paragraphs[0]
    run = p.add_run(str(text))
    run.bold = bold
    run.font.size = Pt(size)
    if color:
        run.font.color.rgb = RGBColor(*color)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER


def add_table(doc, headers, rows, widths=None):
    table = doc.add_table(rows=1, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = 'Table Grid'
    for i, h in enumerate(headers):
        set_cell_text(table.rows[0].cells[i], h, bold=True, color=(255, 255, 255), size=9)
        set_cell_shading(table.rows[0].cells[i], '1F4E79')
    for row in rows:
        cells = table.add_row().cells
        for i, value in enumerate(row):
            set_cell_text(cells[i], value, size=8.5)
    if widths:
        for row in table.rows:
            for i, width in enumerate(widths):
                row.cells[i].width = Inches(width)
    doc.add_paragraph()
    return table


def add_caption(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(text)
    r.italic = True
    r.font.size = Pt(9)
    r.font.color.rgb = RGBColor(70, 70, 70)


def add_figure(doc, filename, caption, width=6.35):
    path = ROOT / filename
    if path.exists():
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.add_run().add_picture(str(path), width=Inches(width))
        add_caption(doc, caption)
    else:
        p = doc.add_paragraph(f'[Figure unavailable: {filename}]')
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER


def add_bullet(doc, text, level=0):
    p = doc.add_paragraph(style='List Bullet' if level == 0 else 'List Bullet 2')
    p.add_run(text)
    return p


def add_number(doc, text):
    p = doc.add_paragraph(style='List Number')
    p.add_run(text)
    return p


def add_source_note(doc, text):
    p = doc.add_paragraph()
    r = p.add_run('Source note: ')
    r.bold = True
    r.font.size = Pt(8.5)
    r2 = p.add_run(text)
    r2.font.size = Pt(8.5)
    r2.italic = True
    r2.font.color.rgb = RGBColor(80, 80, 80)


def add_heading(doc, text, level=1):
    return doc.add_heading(text, level=level)


def add_para(doc, text, bold_prefix=None):
    p = doc.add_paragraph()
    if bold_prefix and text.startswith(bold_prefix):
        r = p.add_run(bold_prefix)
        r.bold = True
        p.add_run(text[len(bold_prefix):])
    else:
        p.add_run(text)
    return p


def set_repeat_table_header(row):
    trPr = row._tr.get_or_add_trPr()
    tblHeader = OxmlElement('w:tblHeader')
    tblHeader.set(qn('w:val'), 'true')
    trPr.append(tblHeader)


def main():
    doc = Document()
    sec = doc.sections[0]
    sec.top_margin = Inches(0.75)
    sec.bottom_margin = Inches(0.75)
    sec.left_margin = Inches(0.85)
    sec.right_margin = Inches(0.85)

    styles = doc.styles
    styles['Normal'].font.name = 'Arial'
    styles['Normal']._element.rPr.rFonts.set(qn('w:eastAsia'), 'Arial')
    styles['Normal'].font.size = Pt(10.5)
    styles['Normal'].paragraph_format.space_after = Pt(6)
    styles['Normal'].paragraph_format.line_spacing = 1.08
    for name, size, color in [('Title', 24, (31, 78, 121)), ('Heading 1', 16, (31, 78, 121)), ('Heading 2', 12.5, (47, 84, 150)), ('Heading 3', 11, (70, 70, 70))]:
        styles[name].font.name = 'Arial'
        styles[name]._element.rPr.rFonts.set(qn('w:eastAsia'), 'Arial')
        styles[name].font.size = Pt(size)
        styles[name].font.color.rgb = RGBColor(*color)
        styles[name].font.bold = True

    # Title page
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(80)
    r = p.add_run('MACHINE LEARNING\nEXPERIMENT REPORT')
    r.bold = True
    r.font.name = 'Arial'
    r.font.size = Pt(25)
    r.font.color.rgb = RGBColor(31, 78, 121)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(35)
    r = p.add_run('Classifier-Based Anomaly Detection for Simpsons Character Images')
    r.bold = True
    r.font.size = Pt(15)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(45)
    r = p.add_run('Student Name: Fidan Imanova\nStudent ID: 2026150029\nSubject: Machine Learning\nDeliverable Language: English')
    r.font.size = Pt(12)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(55)
    r = p.add_run('Prepared from the supplied experiment guide, source code, trained checkpoint, dataset, and saved visual outputs')
    r.italic = True
    r.font.size = Pt(10)
    doc.add_page_break()

    # Contents / evidence basis
    add_heading(doc, 'Report Basis and Structure', 1)
    add_para(doc, 'The supplied EXPERIMENT_GUIDE.md contains an explicit report template. Accordingly, this report preserves the requested sequence: (1) Experiment Setup, (2) Training Results, (3) Anomaly Detection Results, (4) Visual Analysis, and (5) Conclusions. Additional sections are included only to provide the required academic context, source traceability, critical discussion, and limitations.')
    add_para(doc, 'The quantitative results in this report are taken from a UTF-8 rerun of the supplied inference script using the supplied best_classifier.pth checkpoint. The training curves are available only as a saved PNG, so values read from that plot are identified as approximate. No training log or serialized history object was supplied.')
    add_table(doc, ['Evidence artifact', 'Role in this report', 'Inspection result'], [
        ('EXPERIMENT_GUIDE.md', 'Primary instructions, workflow, expected outputs, report template, technical background', 'Read in full; explicit report template and requirements found'),
        ('simpsons_anomaly_classifier.py', 'Training implementation and configuration', 'Read in full; ResNet18, preprocessing, split, loss, optimizer, checkpointing'),
        ('inference_only.py', 'Inference, anomaly scores, metrics, and visualization implementation', 'Read in full; 1,009-image test evaluation and four output plots'),
        ('check_dataset.py', 'Dataset verification and class-count report', 'Executed with UTF-8 output; dataset structure verified'),
        ('best_classifier.pth', 'Trained model evidence', 'Loaded successfully; ResNet18 state dict with 43-output classifier and 11,198,571 parameters'),
        ('training_history.png', 'Training and validation evidence', 'Inspected; five-epoch loss and accuracy curves'),
        ('logit_distributions.png', 'Score-distribution evidence', 'Inspected; six normal/anomaly histogram and box-plot panels'),
        ('roc_curves.png', 'Ranking-performance evidence', 'Inspected; ROC curves and AUC labels for three scores'),
        ('sample_predictions_anomaly_focus.png', 'Anomaly visual evidence', 'Inspected; 16 anomaly examples with class, probability, and entropy'),
        ('sample_predictions_mixed.png', 'Normal prediction visual evidence', 'Inspected; normal examples with predicted class, probability, and entropy'),
    ], widths=[1.65, 2.4, 2.3])

    add_heading(doc, 'Abstract', 1)
    add_para(doc, 'This experiment investigates classifier-based anomaly detection for Simpsons character images. A ResNet18 image classifier was fine-tuned to predict 43 output indices using 20,933 images organized under the supplied training directory. The implementation used 128 x 128 RGB inputs, ImageNet normalization, light geometric and color augmentation, cross-entropy loss, the Adam optimizer with a learning rate of 0.001, a batch size of 32, and five training epochs. The supplied test set contained 990 normal images and 19 images labeled as anomalies. Inference used three confidence-derived anomaly scores: negative maximum logit, entropy of the softmax distribution, and negative maximum probability. In the reproduced evaluation, the AUC values were 0.9759, 0.9708, and 0.9677, respectively. Negative maximum logit ranked the anomalies best on this test set, although all three scores showed strong separation. The result supports the central hypothesis that out-of-distribution images tend to produce less confident classifier outputs, while the severe class imbalance, lack of a preselected operating threshold, empty nominal class index, and absence of repeated runs limit the strength of the generalization claim.')

    # Required template section 1
    add_heading(doc, '1. Experiment Setup', 1)
    add_heading(doc, '1.1 Objective and Problem Statement', 2)
    add_para(doc, 'The objective was to train a multi-class classifier on normal Simpsons character categories and then use the classifier output distribution to identify samples that do not resemble the learned character classes. This is a classifier-based, confidence-driven anomaly-detection design rather than a reconstruction-based autoencoder or a directly supervised binary anomaly classifier.')
    add_para(doc, 'For an input image x, the classifier produces logits z(x) in R^C, where C is the number of output indices. Softmax converts these values into class probabilities p_i(x). The experiment treats low confidence or high predictive uncertainty as evidence of anomalousness. The practical problem is therefore to rank test images by an anomaly score while preserving the multi-class classifier as the only trained model.')
    add_heading(doc, '1.2 Configuration', 2)
    add_table(doc, ['Parameter', 'Implemented value', 'Evidence'], [
        ('Architecture', 'ResNet18 backbone with a linear final layer', 'simpsons_anomaly_classifier.py; checkpoint keys'),
        ('Output dimension', '43 indices', 'Training/inference scripts and checkpoint fc.weight shape (43, 512)'),
        ('Image size', '128 x 128 pixels', 'Both scripts'),
        ('Batch size', '32', 'Both scripts'),
        ('Training epochs', '5', 'Training script and five points in training_history.png'),
        ('Learning rate', '0.001', 'Training script'),
        ('Optimizer', 'Adam', 'Training script'),
        ('Loss', 'CrossEntropyLoss', 'Training script'),
        ('Train/validation split', '80% / 20%; stratified; random_state=42', 'Training and inference scripts'),
        ('Random seeds', 'NumPy 42 and PyTorch 42', 'Training and inference scripts'),
        ('Device', 'CPU in the reproduced run', 'Runtime output'),
        ('DataLoader workers', '2 in the supplied scripts', 'Both scripts'),
        ('Checkpoint selection', 'Best validation accuracy', 'train_model function'),
    ], widths=[1.5, 2.35, 2.5])
    add_heading(doc, '1.3 Dataset and Data Quality', 2)
    add_para(doc, 'The dataset checker reported 43 nominal directory entries and 20,933 training images, followed by an 80/20 split of 16,746 training images and 4,187 validation images. The image-bearing classes are 42; the directory dataset/simpsons_dataset/simpsons_dataset is empty but is still included in the class-to-index mapping by the supplied scripts. The model consequently has an output index for a class with no training examples. The mean image count across the 42 non-empty classes is 498.4, the median is 154.5, and the largest class contains 2,246 images while the smallest contains 3. The maximum-to-minimum count ratio is therefore approximately 748.7, indicating substantial class imbalance.')
    add_para(doc, 'All inspected training and test images were RGB JPEG files, and the image-opening audit found no unreadable files. The normal test directory contains 990 images; the anomaly directory contains 19 images, giving 1,009 test samples in total and an anomaly prevalence of approximately 1.9%. The source materials do not document how the test images were sampled or whether they are strictly disjoint from all training frames beyond their separate directory locations.')
    add_table(doc, ['Dataset component', 'Count', 'Role'], [
        ('Training images', '20,933', 'Normal character-class data'),
        ('Training split', '16,746', 'Optimization'),
        ('Validation split', '4,187', 'Model-selection metric'),
        ('Normal test images', '990', 'Negative class for anomaly ranking'),
        ('Anomaly test images', '19', 'Positive class for anomaly ranking'),
        ('Total test images', '1,009', 'Inference evaluation'),
    ], widths=[2.0, 1.2, 3.2])
    add_source_note(doc, 'Counts are supported by check_dataset.py output and the directory audit. The empty nominal class is visible in the source directory and in the scripts\' class mapping logic.')

    # Required template section 2
    add_heading(doc, '2. Training Results', 1)
    add_heading(doc, '2.1 Preprocessing and Model Methodology', 2)
    add_para(doc, 'The training transform resizes each image to 128 x 128, applies random horizontal flipping, random rotation within 10 degrees, and color jitter for brightness and contrast, then converts the image to a tensor and applies ImageNet normalization with mean (0.485, 0.456, 0.406) and standard deviation (0.229, 0.224, 0.225). Validation images use resizing, tensor conversion, and the same normalization but no random augmentation. This distinction is appropriate because validation should estimate performance under a fixed transformation rather than a randomly altered view.')
    add_para(doc, 'The model is a ResNet18 backbone initialized with pretrained ImageNet weights and modified by replacing its 1,000-class final layer with a linear layer whose output dimension is 43. The checkpoint contains 11,198,571 parameters. Training minimizes cross-entropy, L = -log p_y, for the target class y. Adam updates all model parameters with learning rate 0.001. The best checkpoint is saved whenever validation accuracy improves.')
    add_heading(doc, '2.2 Training Curve Evidence', 2)
    add_figure(doc, 'training_history.png', 'Figure 1. Supplied training_history.png showing training and validation loss and accuracy over five epochs.')
    add_para(doc, 'Figure 1 shows rapid improvement during the first two epochs followed by slower gains. The training loss decreases from approximately 0.94 to 0.26, while validation loss decreases from approximately 0.89 to 0.31. Training accuracy rises from approximately 75.6% to 92.8%, and validation accuracy rises from approximately 77.5% to 92.1%. These values are graphical estimates because the underlying history dictionary or console training log was not supplied.')
    add_para(doc, 'The curves remain close throughout the run. At the final plotted point, the training-validation accuracy gap is approximately 0.7 percentage points, while the loss gap is approximately 0.05. This pattern does not show severe overfitting within the five epochs. However, the short run and the highly imbalanced class distribution mean that the curves should not be interpreted as evidence of uniformly strong performance for every character class.')
    add_heading(doc, '2.3 Training Observations', 2)
    add_bullet(doc, 'Optimization is fast and monotonic at the aggregate level: both loss curves decline and both accuracy curves increase.')
    add_bullet(doc, 'Validation accuracy exceeds 90% by approximately the third plotted epoch and reaches approximately 92.1% at the final point.')
    add_bullet(doc, 'No class-balanced accuracy, macro F1-score, per-class recall, or confusion matrix was produced by the training script.')
    add_bullet(doc, 'The empty nominal class receives an output index but no positive training examples, which is a structural issue rather than a curve-level failure.')
    add_source_note(doc, 'Figure 1 is an original saved output from the supplied training implementation. Approximate values were read from the plotted axes; they are not presented as exact logged metrics.')

    # Required template section 3
    add_heading(doc, '3. Anomaly Detection Results', 1)
    add_heading(doc, '3.1 Scoring Functions', 2)
    add_para(doc, 'The inference script computes three scores from the classifier logits. Let z_i denote the logit for output i and p_i = softmax(z)_i. The scores are:')
    add_table(doc, ['Score', 'Definition used in code', 'Higher score means'], [
        ('Negative maximum logit', 's_logit = -max_i z_i', 'More anomalous according to the ranking convention'),
        ('Entropy', 's_entropy = -sum_i p_i log(p_i)', 'More uncertain / more anomalous'),
        ('Negative maximum probability', 's_prob = -max_i p_i', 'Lower maximum confidence / more anomalous'),
    ], widths=[1.8, 2.8, 1.8])
    add_para(doc, 'Entropy uses the full output distribution. Its theoretical maximum for 43 outputs is log(43), approximately 3.76, while a distribution concentrated on one class has entropy near zero. The negative signs in the other two scores ensure that larger values correspond to lower classifier confidence under the ROC-ranking convention.')
    add_heading(doc, '3.2 Quantitative Results', 2)
    add_table(doc, ['Method', 'AUC', 'Normal mean +/- std', 'Anomaly mean +/- std'], [
        ('Negative maximum logit', '0.9759', '-13.0410 +/- 5.5483', '-2.6065 +/- 1.6863'),
        ('Entropy', '0.9708', '0.1540 +/- 0.4378', '2.2392 +/- 0.9482'),
        ('Negative maximum probability', '0.9677', '-0.9569 +/- 0.1335', '-0.3828 +/- 0.2771'),
    ], widths=[2.0, 0.75, 2.0, 2.0])
    add_para(doc, 'All three AUC values are far above the random-ranking reference of 0.5. On this reproduced test set, negative maximum logit is the strongest ranking score, followed by entropy and negative maximum probability. The means also show clear directional separation: anomaly samples have substantially less negative maximum logits, higher entropy, and less negative maximum-probability scores than normal samples.')
    add_heading(doc, '3.3 ROC Evidence', 2)
    add_figure(doc, 'roc_curves.png', 'Figure 2. ROC curves for the three confidence-derived anomaly scores. The curves are evaluated on 990 normal and 19 anomaly images.')
    add_para(doc, 'Figure 2 shows that the three curves approach the upper-left region of the ROC space, consistent with the high AUC values. The small performance differences should not be overstated because only 19 positive examples are available. With so few anomalies, one or two samples can change the ranking metric noticeably.')
    add_heading(doc, '3.4 Derived Operating-Point Analysis', 2)
    add_para(doc, 'The original inference script reports AUC but does not choose a deployment threshold or print a confusion matrix. For additional analysis, a Youden-J threshold was calculated from the reproduced test scores. This is a post hoc calculation on the same evaluation set and is therefore optimistic; it is not a substitute for a threshold validated on a separate calibration set.')
    add_table(doc, ['Score', 'Threshold', 'TP', 'FN', 'FP', 'TN', 'Precision', 'Recall'], [
        ('Negative maximum logit', '-6.9680', '19', '0', '141', '849', '0.1188', '1.0000'),
        ('Entropy', '0.4020', '18', '1', '109', '881', '0.1417', '0.9474'),
        ('Negative maximum probability', '-0.9140', '18', '1', '103', '887', '0.1488', '0.9474'),
    ], widths=[1.6, 1.0, 0.45, 0.45, 0.45, 0.45, 0.85, 0.7])
    add_para(doc, 'This derived table exposes an important practical limitation: high AUC does not automatically imply high precision at an operational threshold when anomalies are rare. At the selected thresholds, every method produces many false positives relative to the 19 positive examples. A production system would require a threshold chosen according to the cost of false positives and false negatives, preferably using a validation or calibration set separate from the final test set.')
    add_source_note(doc, 'AUC, class-wise score means, and standard deviations were reproduced by executing inference_only.py with PYTHONIOENCODING=utf-8. Threshold results are transparent calculations added for this report and are not printed by the supplied script.')

    # Required template section 4
    add_heading(doc, '4. Visual Analysis', 1)
    add_heading(doc, '4.1 Logit and Confidence Distributions', 2)
    add_figure(doc, 'logit_distributions.png', 'Figure 3. Normal-versus-anomaly distributions for negative maximum logit, entropy, and negative maximum probability; each method is shown as a histogram and a box plot.')
    add_para(doc, 'Figure 3 provides distribution-level evidence for the ROC results. Normal samples are concentrated around low entropy and high classifier confidence, whereas anomaly samples occupy higher-entropy and lower-confidence regions. The negative maximum-logit panels show a particularly visible displacement between the groups. There is still overlap, especially among normal outliers, so a hard rule based on confidence will inevitably produce false positives.')
    add_heading(doc, '4.2 Sample Predictions', 2)
    add_figure(doc, 'sample_predictions_anomaly_focus.png', 'Figure 4. Supplied anomaly-focused prediction grid. The titles report the folder label, predicted class index, maximum probability, and entropy for 16 displayed anomaly samples.')
    add_para(doc, 'Figure 4 shows that many visually non-character images receive low maximum probabilities and high entropy. The displayed anomaly examples include food images and other cartoon imagery that differ from the Simpsons character training domain. The classifier still assigns a known class index to every image, which is expected for a closed-set classifier; anomaly detection comes from the confidence distribution rather than from an explicit unknown class.')
    add_para(doc, 'The grid also reveals hard anomaly cases. For example, displayed anomaly samples include predictions with maximum probabilities around 0.87, 0.91, and 1.00, accompanied by comparatively low entropy. Such samples illustrate why a confidence-based detector is not guaranteed to identify every out-of-distribution image. The supplied guide describes the anomaly-focus output as showing all 19 anomalies, but the implementation calls the visualization function with num_samples=16, and the saved grid contains 16 displayed samples. The remaining three anomaly files are not represented in this figure.')
    add_figure(doc, 'sample_predictions_mixed.png', 'Figure 5. Supplied mixed prediction grid showing normal test samples with predicted class index, maximum probability, and entropy.')
    add_para(doc, 'Figure 5 demonstrates the expected behavior on in-domain images: many normal samples receive a high maximum probability and low entropy. Some normal examples are less confident, showing that visual variability and class overlap can also produce uncertainty without the image being anomalous. This explains why distributional separation is strong but not perfect.')
    add_heading(doc, '4.3 Visual Evidence Summary', 2)
    add_table(doc, ['Figure', 'Evidence shown', 'Interpretation'], [
        ('Figure 1', 'Five-epoch training/validation curves', 'Stable convergence with a small final train-validation gap'),
        ('Figure 2', 'Three ROC curves', 'All scores rank anomalies strongly; negative maximum logit is best in the reproduced run'),
        ('Figure 3', 'Histograms and box plots', 'Anomaly distributions are displaced toward low confidence and high uncertainty'),
        ('Figure 4', 'Anomaly-focused sample predictions', 'Most displayed anomalies are uncertain, but several hard cases remain confident'),
        ('Figure 5', 'Mixed normal sample predictions', 'Normal samples are often confident, but some in-domain images are uncertain'),
    ], widths=[0.8, 2.5, 3.0])

    # Required template section 5
    add_heading(doc, '5. Conclusions', 1)
    add_heading(doc, '5.1 Key Findings', 2)
    add_number(doc, 'The supplied implementation successfully loads the dataset, trains a ResNet18-based classifier, loads the saved checkpoint, processes all 1,009 test images, and generates the requested visual outputs.')
    add_number(doc, 'The five-epoch training curves show a rapid reduction in loss and an increase in validation accuracy to approximately 92.1% as read from the saved plot.')
    add_number(doc, 'All three confidence-based anomaly scores perform strongly on the supplied test set, with AUC values between 0.9677 and 0.9759.')
    add_number(doc, 'Negative maximum logit is the best of the three methods in the reproduced run. Entropy remains interpretable and competitive because it considers the full probability distribution.')
    add_number(doc, 'The visual outputs support the hypothesis that many anomalous images produce less concentrated classifier distributions, but hard anomalies and uncertain normal images demonstrate that confidence is an imperfect proxy for out-of-distribution status.')
    add_heading(doc, '5.2 Achievement of Objective', 2)
    add_para(doc, 'The experiment achieves its stated objective as a proof-of-concept: a classifier trained only on normal character categories can provide useful anomaly rankings through output confidence. The evidence is strongest for ranking performance on this particular test set. It is not sufficient to claim robust deployment-level anomaly detection because no independent threshold set, repeated trials, calibration analysis, or external benchmark is provided.')

    # Extra academic sections
    add_heading(doc, '6. Critical Discussion and Limitations', 1)
    add_heading(doc, '6.1 Data and Labeling Limitations', 2)
    add_para(doc, 'The class distribution is highly imbalanced, ranging from 3 to 2,246 images among non-empty classes. Aggregate accuracy can therefore hide poor performance on rare characters. The supplied training and inference scripts use a stratified split, but they do not use class weights, weighted sampling, macro-averaged metrics, or per-class diagnostics. The anomaly set contains only 19 positive examples, and its provenance is not described in the materials. Folder labels are treated as ground truth by the script.')
    add_para(doc, 'The dataset root contains a nested directory named simpsons_dataset with no direct image files. Because the scripts create the class mapping before skipping empty image lists, this directory contributes a nominal output index but no training examples. This does not prevent the checkpoint from loading, but it makes the model definition less clean and can affect interpretation of class indices.')
    add_heading(doc, '6.2 Methodological Limitations', 2)
    add_para(doc, 'AUC evaluates ranking across thresholds, not a chosen operating point. The supplied implementation does not select a threshold, report a confusion matrix, or evaluate precision-recall performance. This is particularly important at a 1.9% anomaly prevalence, where false positives can dominate the number of alerts. The post hoc Youden-J analysis in Section 3.4 illustrates this issue but is optimistic because the same test set is used for threshold selection and evaluation.')
    add_para(doc, 'The entropy computation in the supplied code uses direct exponentiation of logits rather than a numerically stabilized softmax implementation. The present checkpoint produced finite values, but subtracting the row-wise maximum logit or using torch.softmax would be safer for general checkpoints. The source also contains a final message referring to inference_analysis.py even though the supplied inference file is named inference_only.py.')
    add_heading(doc, '6.3 Reproducibility and Execution Issues', 2)
    add_para(doc, 'The initial executions of check_dataset.py and inference_only.py failed only when printing a Unicode check-mark character under the Windows cp1252 console encoding. Re-running with PYTHONIOENCODING=utf-8 completed successfully without modifying the source. No GPU was available in the reproduced run, so inference was performed on CPU. The workspace contains no environment lockfile, package version manifest, training log, or exact serialized training history, which limits bit-for-bit reproducibility.')
    add_heading(doc, '6.4 Missing or Incomplete Evidence', 2)
    add_bullet(doc, 'No PDF, Word template, grading rubric, notebook, CSV, or Excel file was present in the workspace.')
    add_bullet(doc, 'No exact training console log or history object was present; training values in Figure 1 are therefore approximate visual readings.')
    add_bullet(doc, 'The anomaly-focused figure shows 16 samples although the guide describes all 19 anomaly samples.')
    add_bullet(doc, 'No per-character confusion matrix, classification report, precision-recall curve, or calibrated threshold analysis was supplied.')
    add_bullet(doc, 'The source materials do not specify the experiment date, software package versions, hardware details beyond the reproduced CPU execution, or test-set provenance.')

    add_heading(doc, '7. Future Improvements', 1)
    add_para(doc, 'The supplied guide proposes experiments involving training duration, image resolution, architecture depth, and data augmentation. These are reasonable extensions, but they should be implemented with controlled seeds, repeated runs, and a common evaluation protocol. Recommended improvements are:')
    add_number(doc, 'Remove the empty nested directory from class discovery and explicitly verify that the number of output classes equals the number of non-empty classes.')
    add_number(doc, 'Use class-balanced sampling or class-weighted loss, and report macro precision, macro recall, macro F1, balanced accuracy, and per-class results.')
    add_number(doc, 'Reserve a calibration set for selecting an anomaly threshold, then evaluate the final threshold on an untouched test set using confusion matrices and precision-recall curves.')
    add_number(doc, 'Replace direct exp(logits) with a numerically stable softmax and record software versions, hardware, runtime, and the complete training history.')
    add_number(doc, 'Increase the number and diversity of anomaly examples, document their provenance, and test other out-of-distribution sources rather than relying on a single small anomaly folder.')
    add_number(doc, 'Compare the classifier score with energy-based scores, calibrated confidence, ensembles, temperature scaling, or a dedicated out-of-distribution detection method.')
    add_number(doc, 'Repeat each configuration over multiple seeds and report mean and standard deviation of AUC, precision-recall AUC, and thresholded detection metrics.')

    add_heading(doc, '8. References', 1)
    add_para(doc, '[1] EXPERIMENT_GUIDE.md, “Simpsons Character Anomaly Detection - Experiment Guide,” supplied project artifact, last updated 2025-12-14.')
    add_para(doc, '[2] simpsons_anomaly_classifier.py, supplied training implementation for the ResNet18 classifier.')
    add_para(doc, '[3] inference_only.py, supplied inference, anomaly-score, ROC, and visualization implementation.')
    add_para(doc, '[4] check_dataset.py, supplied dataset verification implementation.')
    add_para(doc, '[5] He et al. (2016), “Deep Residual Learning for Image Recognition,” reference listed in EXPERIMENT_GUIDE.md.')
    add_para(doc, '[6] Hendrycks and Gimpel (2017), “A Baseline for Detecting Misclassified and Out-of-Distribution Examples,” reference listed in EXPERIMENT_GUIDE.md.')

    add_heading(doc, '9. Appendices', 1)
    add_heading(doc, 'Appendix A. Class Index Mapping Used by the Scripts', 2)
    mapping = [
        ('0', 'abraham_grampa_simpson'), ('1', 'agnes_skinner'), ('2', 'apu_nahasapeemapetilon'), ('3', 'barney_gumble'), ('4', 'bart_simpson'), ('5', 'carl_carlson'), ('6', 'charles_montgomery_burns'), ('7', 'chief_wiggum'), ('8', 'cletus_spuckler'), ('9', 'comic_book_guy'), ('10', 'disco_stu'), ('11', 'edna_krabappel'), ('12', 'fat_tony'), ('13', 'gil'), ('14', 'groundskeeper_willie'), ('15', 'homer_simpson'), ('16', 'kent_brockman'), ('17', 'krusty_the_clown'), ('18', 'lenny_leonard'), ('19', 'lionel_hutz'), ('20', 'lisa_simpson'), ('21', 'maggie_simpson'), ('22', 'marge_simpson'), ('23', 'martin_prince'), ('24', 'mayor_quimby'), ('25', 'milhouse_van_houten'), ('26', 'miss_hoover'), ('27', 'moe_szyslak'), ('28', 'ned_flanders'), ('29', 'nelson_muntz'), ('30', 'otto_mann'), ('31', 'patty_bouvier'), ('32', 'principal_skinner'), ('33', 'professor_john_frink'), ('34', 'rainier_wolfcastle'), ('35', 'ralph_wiggum'), ('36', 'selma_bouvier'), ('37', 'sideshow_bob'), ('38', 'sideshow_mel'), ('39', 'simpsons_dataset (empty)'), ('40', 'snake_jailbird'), ('41', 'troy_mcclure'), ('42', 'waylon_smithers')
    ]
    add_table(doc, ['Index', 'Directory/class name'], mapping, widths=[0.7, 5.8])
    add_source_note(doc, 'This mapping follows sorted directory order in the supplied scripts. Index 39 is a nominal class with no direct images in the inspected training directory.')

    add_heading(doc, 'Appendix B. Reproduction Commands', 2)
    add_para(doc, 'From the project root, the supplied workflow is:')
    p = doc.add_paragraph()
    p.style = 'No Spacing'
    for line in ['python check_dataset.py', 'python simpsons_anomaly_classifier.py', 'python inference_only.py']:
        r = p.add_run(line + '\n')
        r.font.name = 'Consolas'
        r.font.size = Pt(9)
    add_para(doc, 'On the reproduced Windows environment, the first and third commands required UTF-8 console output because the scripts print a Unicode check mark:')
    p = doc.add_paragraph()
    p.style = 'No Spacing'
    r = p.add_run('$env:PYTHONIOENCODING="utf-8"; python check_dataset.py\n$env:PYTHONIOENCODING="utf-8"; python inference_only.py')
    r.font.name = 'Consolas'
    r.font.size = Pt(9)

    add_heading(doc, 'Appendix C. File Inventory and Limitations', 2)
    add_table(doc, ['Path/type', 'Observed contents', 'Report use'], [
        ('*.py (3 files)', 'Training, inference, and dataset-checking code', 'Methodology and traceability'),
        ('EXPERIMENT_GUIDE.md', 'Workflow, report template, expected outputs, technical background', 'Requirements and contextual interpretation'),
        ('best_classifier.pth', 'ResNet18 state dictionary; 43 output units', 'Model evidence'),
        ('*.png (5 files)', 'Training, distribution, ROC, and sample-prediction figures', 'Figures 1-5'),
        ('Training dataset', '42 non-empty character directories plus one empty nested nominal directory; 20,933 images', 'Dataset description'),
        ('Test dataset', '990 normal and 19 anomaly JPEG images', 'Anomaly evaluation'),
        ('No notebooks or tabular logs', 'No IPYNB, CSV, XLSX, PDF, or DOCX source materials supplied', 'Limitation'),
    ], widths=[1.7, 3.1, 1.7])
    add_para(doc, 'The separate file REPORT_LIMITATIONS.txt accompanies this report and lists the principal access, reproducibility, and evidence limitations in concise form.')

    # Footer and page numbers
    for section in doc.sections:
        footer = section.footer.paragraphs[0]
        footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = footer.add_run('Fidan Imanova | 2026150029 | Machine Learning Experiment Report')
        run.font.size = Pt(8)
        run.font.color.rgb = RGBColor(100, 100, 100)

    doc.core_properties.title = 'Machine Learning Experiment Report - Fidan Imanova'
    doc.core_properties.author = 'Fidan Imanova'
    doc.core_properties.subject = 'Classifier-Based Anomaly Detection for Simpsons Character Images'
    doc.save(OUT)
    print(OUT)


if __name__ == '__main__':
    main()
