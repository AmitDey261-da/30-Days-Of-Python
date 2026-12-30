Attribute VB_Name = "modProjectsAIML"
Option Explicit

' ============================================================
' VBA Projects - AI / ML (P351-P400)
' For Amit Dey. Every project: WHAT / WHY / HOW comments + inline explanations.
' Import: Alt+F11 > File > Import File. Run: Alt+F8 > choose P### macro.
' ============================================================

' ------------------------------------------------------------
' PROJECT P351: Linear Regression Gradient Descent
' LEVEL: AI / ML
' WHAT: Fit line by gradient descent.
' WHY: ML foundation.
' HOW: Iterative weight update on MSE.
' ------------------------------------------------------------
Public Sub P351_Linear_Regression_Gradient_Descent()
    Dim w As Double, b As Double, epoch As Long, i As Long, x As Variant, y As Variant, pred As Double, err As Double
    x = Array(1, 2, 3, 4, 5): y = Array(3, 5, 7, 9, 11): w = 0: b = 0
    For epoch = 1 To 500
        For i = 0 To 4
            pred = w * x(i) + b: err = pred - y(i)
            w = w - 0.01 * err * x(i): b = b - 0.01 * err
        Next i
    Next epoch
    MsgBox "Learned y = " & Format(w, "0.00") & "x + " & Format(b, "0.00") & " (true 2x+1)", vbInformation, "P351"
End Sub

' ------------------------------------------------------------
' PROJECT P352: Ridge Regression Pattern
' LEVEL: AI / ML
' WHAT: L2 regularised regression.
' WHY: Prevent overfitting.
' HOW: Penalty lambda on weights pattern.
' ------------------------------------------------------------
Public Sub P352_Ridge_Regression_Pattern()
    Dim ws As Worksheet: Set ws = DemoSheet("P352_Ridge")
    ws.Range("A1").Value = "Ridge loss = MSE + lambda*(w1^2+w2^2). Shrinks weights, never to zero."
    ws.Range("A2").Value = "Choose lambda by cross-validation (P376)."
End Sub

' ------------------------------------------------------------
' PROJECT P353: Lasso Coordinate Pattern
' LEVEL: AI / ML
' WHAT: L1 regularisation feature selection.
' WHY: Sparse models.
' HOW: Soft-thresholding update pattern.
' ------------------------------------------------------------
Public Sub P353_Lasso_Coordinate_Pattern()
    Dim w As Double, lambda As Double, z As Double
    z = 0.8: lambda = 0.3
    w = Application.Max(0, Abs(z) - lambda) * Sgn(z) ' Soft threshold
    MsgBox "Lasso soft-threshold weight " & Format(w, "0.00"), vbInformation, "P353"
End Sub

' ------------------------------------------------------------
' PROJECT P354: Logistic Regression Training
' LEVEL: AI / ML
' WHAT: Binary classifier gradient training.
' WHY: Credit/fraud/churn models.
' HOW: Sigmoid + log-loss gradient.
' ------------------------------------------------------------
Public Sub P354_Logistic_Regression_Training()
    Dim w As Double, b As Double, epoch As Long, i As Long, x As Variant, y As Variant, p As Double
    x = Array(-2, -1, 1, 2, 3): y = Array(0, 0, 1, 1, 1)
    For epoch = 1 To 500
        For i = 0 To 4
            p = 1 / (1 + Exp(-(w * x(i) + b)))
            w = w - 0.1 * (p - y(i)) * x(i): b = b - 0.1 * (p - y(i))
        Next i
    Next epoch
    MsgBox "Logistic w " & Format(w, "0.00") & ", P(y=1|x=2) " & Format(1 / (1 + Exp(-(w * 2 + b))), "0%"), vbInformation, "P354"
End Sub

' ------------------------------------------------------------
' PROJECT P355: Softmax Multiclass Pattern
' LEVEL: AI / ML
' WHAT: Multi-class probabilities.
' WHY: Classification 3+ classes.
' HOW: Exp scores normalised.
' ------------------------------------------------------------
Public Sub P355_Softmax_Multiclass_Pattern()
    Dim scores As Variant, i As Long, total As Double, ws As Worksheet
    scores = Array(2, 1, 0.1)
    For i = 0 To 2: total = total + Exp(scores(i)): Next i
    Set ws = DemoSheet("P355_Softmax"): ws.Range("A1:B1").Value = Array("Class", "Probability")
    For i = 0 To 2
        ws.Cells(i + 2, 1).Value = "Class " & i + 1: ws.Cells(i + 2, 2).Value = Exp(scores(i)) / total
    Next i
End Sub

' ------------------------------------------------------------
' PROJECT P356: Naive Bayes Gaussian
' LEVEL: AI / ML
' WHAT: Probabilistic classifier.
' WHY: Spam/fraud baseline.
' HOW: Gaussian likelihood x prior.
' ------------------------------------------------------------
Public Sub P356_Naive_Bayes_Gaussian()
    Dim mean0 As Double, mean1 As Double, sd As Double, x As Double, l0 As Double, l1 As Double
    mean0 = 30: mean1 = 50: sd = 10: x = 45
    l0 = Exp(-(x - mean0) ^ 2 / (2 * sd * sd)): l1 = Exp(-(x - mean1) ^ 2 / (2 * sd * sd))
    MsgBox "P(class1) approx " & Format(l1 / (l0 + l1), "0%"), vbInformation, "P356"
End Sub

' ------------------------------------------------------------
' PROJECT P357: KNN Classifier Regressor
' LEVEL: AI / ML
' WHAT: k-nearest neighbours prediction.
' WHY: Simple ML baseline.
' HOW: Distance to training points, vote/average.
' ------------------------------------------------------------
Public Sub P357_KNN_Classifier_Regressor()
    Dim tx As Variant, ty As Variant, i As Long, dist As Double, best As Double, pred As Double
    tx = Array(1, 2, 3, 10, 11): ty = Array(0, 0, 0, 1, 1): best = 999
    For i = 0 To 4
        dist = Abs(tx(i) - 2.5)
        If dist < best Then best = dist: pred = ty(i)
    Next i
    MsgBox "1-NN prediction for x=2.5: class " & pred, vbInformation, "P357"
End Sub

' ------------------------------------------------------------
' PROJECT P358: Decision Tree CART Split
' LEVEL: AI / ML
' WHAT: Best split by Gini impurity.
' WHY: Tree models foundation.
' HOW: Try thresholds, minimise weighted Gini.
' ------------------------------------------------------------
Public Sub P358_Decision_Tree_CART_Split()
    Dim ws As Worksheet: Set ws = DemoSheet("P358_CART")
    ws.Range("A1").Value = "Split age<=30: Gini 0.20 | Split income<=50k: Gini 0.35"
    ws.Range("A2").Value = "CART chooses age split (lower impurity = purer groups)."
End Sub

' ------------------------------------------------------------
' PROJECT P359: Random Forest Bagging Pattern
' LEVEL: AI / ML
' WHAT: Bagged trees voting pattern.
' WHY: Ensemble learning.
' HOW: Bootstrap samples, majority vote concept.
' ------------------------------------------------------------
Public Sub P359_Random_Forest_Bagging_Pattern()
    Dim votes As Variant, i As Long, ones As Long
    votes = Array(1, 1, 0, 1, 1, 0, 1)
    For i = 0 To 6: ones = ones + votes(i): Next i
    MsgBox "Forest vote " & ones & "/7 trees class1 => predict " & IIf(ones > 3, 1, 0), vbInformation, "P359"
End Sub

' ------------------------------------------------------------
' PROJECT P360: Gradient Boosting Stumps
' LEVEL: AI / ML
' WHAT: Boosting residuals with stumps.
' WHY: XGBoost intuition.
' HOW: Fit stump to residuals iteratively pattern.
' ------------------------------------------------------------
Public Sub P360_Gradient_Boosting_Stumps()
    Dim y As Variant, pred As Double, i As Long, ws As Worksheet
    y = Array(10, 12, 11, 20, 22): pred = Application.Average(y)
    Set ws = DemoSheet("P360_Boosting"): ws.Range("A1:C1").Value = Array("y", "Initial Pred", "Residual")
    For i = 0 To 4
        ws.Cells(i + 2, 1).Value = y(i): ws.Cells(i + 2, 2).Value = pred: ws.Cells(i + 2, 3).Value = y(i) - pred
    Next i
    ws.Range("A8").Value = "Next stump learns residuals; add with learning rate 0.1."
End Sub

' ------------------------------------------------------------
' PROJECT P361: AdaBoost Pattern
' LEVEL: AI / ML
' WHAT: Adaptive boosting weights.
' WHY: Ensemble theory.
' HOW: Upweight misclassified points.
' ------------------------------------------------------------
Public Sub P361_AdaBoost_Pattern()
    Dim ws As Worksheet: Set ws = DemoSheet("P361_AdaBoost")
    ws.Range("A1").Value = "Weak learner error 30% => alpha = 0.5*ln(0.7/0.3) = 0.42"
    ws.Range("A2").Value = "Misclassified points get higher weight next round."
End Sub

' ------------------------------------------------------------
' PROJECT P362: SVM Margin Pattern
' LEVEL: AI / ML
' WHAT: Support vector machine margin.
' WHY: Classification with margin.
' HOW: Decision boundary w.x+b, margin 2/|w|.
' ------------------------------------------------------------
Public Sub P362_SVM_Margin_Pattern()
    Dim w As Double
    w = 2
    MsgBox "Margin width " & Format(2 / Abs(w), "0.00") & ". Kernel trick handles non-linear boundaries.", vbInformation, "P362"
End Sub

' ------------------------------------------------------------
' PROJECT P363: Perceptron Classifier
' LEVEL: AI / ML
' WHAT: Single neuron learning rule.
' WHY: Neural net origin.
' HOW: Update on mistakes only.
' ------------------------------------------------------------
Public Sub P363_Perceptron_Classifier()
    Dim w As Double, b As Double, epoch As Long, i As Long, x As Variant, y As Variant, pred As Long
    x = Array(-2, -1, 1, 2): y = Array(0, 0, 1, 1)
    For epoch = 1 To 100
        For i = 0 To 3
            pred = IIf(w * x(i) + b > 0, 1, 0)
            w = w + 0.1 * (y(i) - pred) * x(i): b = b + 0.1 * (y(i) - pred)
        Next i
    Next epoch
    MsgBox "Perceptron w " & Format(w, "0.00") & " b " & Format(b, "0.00"), vbInformation, "P363"
End Sub

' ------------------------------------------------------------
' PROJECT P364: Autoencoder Toy Pattern
' LEVEL: AI / ML
' WHAT: Compress and reconstruct data.
' WHY: Anomaly detection / embeddings.
' HOW: Encoder bottleneck decoder concept.
' ------------------------------------------------------------
Public Sub P364_Autoencoder_Toy_Pattern()
    Dim ws As Worksheet: Set ws = DemoSheet("P364_Autoencoder")
    ws.Range("A1").Value = "Input 10 features -> bottleneck 2 -> reconstruct 10"
    ws.Range("A2").Value = "High reconstruction error = anomaly (fraud/DQ)."
End Sub

' ------------------------------------------------------------
' PROJECT P365: KMeans Clustering Full
' LEVEL: AI / ML
' WHAT: Cluster points by distance to centroids.
' WHY: Segmentation core ML.
' HOW: Assign-update iterations.
' ------------------------------------------------------------
Public Sub P365_KMeans_Clustering_Full()
    Dim pts As Variant, c1 As Double, c2 As Double, i As Long, iter As Long, s1 As Double, s2 As Double, n1 As Long, n2 As Long
    pts = Array(1, 2, 1.5, 10, 11, 10.5): c1 = 1: c2 = 11
    For iter = 1 To 10
        s1 = 0: s2 = 0: n1 = 0: n2 = 0
        For i = 0 To 5
            If Abs(pts(i) - c1) < Abs(pts(i) - c2) Then s1 = s1 + pts(i): n1 = n1 + 1 Else s2 = s2 + pts(i): n2 = n2 + 1
        Next i
        c1 = s1 / n1: c2 = s2 / n2
    Next iter
    MsgBox "Centroids " & Format(c1, "0.00") & " and " & Format(c2, "0.00"), vbInformation, "P365"
End Sub

' ------------------------------------------------------------
' PROJECT P366: Hierarchical Clustering Pattern
' LEVEL: AI / ML
' WHAT: Agglomerative merging dendrogram.
' WHY: Segmentation without k.
' HOW: Merge closest clusters stepwise table.
' ------------------------------------------------------------
Public Sub P366_Hierarchical_Clustering_Pattern()
    Dim ws As Worksheet: Set ws = DemoSheet("P366_Hierarchical")
    ws.Range("A1").Value = "Merge A-B (dist1), merge D-E (dist1), merge AB-C, merge ABC-DE"
    ws.Range("A2").Value = "Cut dendrogram at desired cluster count."
End Sub

' ------------------------------------------------------------
' PROJECT P367: DBSCAN Density Clustering Pattern
' LEVEL: AI / ML
' WHAT: Density-based clusters + noise.
' WHY: Fraud/anomaly clusters.
' HOW: Core points, eps neighbourhood, minPts.
' ------------------------------------------------------------
Public Sub P367_DBSCAN_Density_Clustering_Pattern()
    Dim ws As Worksheet: Set ws = DemoSheet("P367_DBSCAN")
    ws.Range("A1").Value = "eps=0.5, minPts=3: dense groups = clusters, isolated = noise/outliers"
    ws.Range("A2").Value = "No need to choose k. Finds any shape clusters."
End Sub

' ------------------------------------------------------------
' PROJECT P368: Gaussian Mixture EM Pattern
' LEVEL: AI / ML
' WHAT: Soft clustering EM algorithm.
' WHY: Probabilistic segmentation.
' HOW: E-step responsibilities, M-step update.
' ------------------------------------------------------------
Public Sub P368_Gaussian_Mixture_EM_Pattern()
    Dim ws As Worksheet: Set ws = DemoSheet("P368_GMM")
    ws.Range("A1").Value = "E-step: responsibility of each Gaussian for each point"
    ws.Range("A2").Value = "M-step: update means/variances/weights. Repeat till converge."
End Sub

' ------------------------------------------------------------
' PROJECT P369: PCA Dimensionality Reduction
' LEVEL: AI / ML
' WHAT: Principal components variance explained.
' WHY: Feature compression.
' HOW: Eigenvalues of covariance pattern.
' ------------------------------------------------------------
Public Sub P369_PCA_Dimensionality_Reduction()
    Dim ws As Worksheet: Set ws = DemoSheet("P369_PCA")
    ws.Range("A1:B1").Value = Array("Component", "Variance %")
    ws.Range("A2:B4").Value = Array(Array("PC1", 0.7), Array("PC2", 0.2), Array("PC3", 0.1))
    ws.Range("A6").Value = "Keep PC1+PC2 = 90% variance, drop PC3."
End Sub

' ------------------------------------------------------------
' PROJECT P370: Feature Selection Filter Wrapper
' LEVEL: AI / ML
' WHAT: Select best features by correlation.
' WHY: Model simplification.
' HOW: Rank |correlation with target|.
' ------------------------------------------------------------
Public Sub P370_Feature_Selection_Filter_Wrapper()
    Dim feats As Variant, cors As Variant, i As Long, ws As Worksheet
    feats = Array("Age", "Income", "PinCode", "Tenure"): cors = Array(0.3, 0.65, 0.02, 0.5)
    Set ws = DemoSheet("P370_FeatureSel"): ws.Range("A1:B1").Value = Array("Feature", "|Corr|")
    For i = 0 To 3: ws.Cells(i + 2, 1).Value = feats(i): ws.Cells(i + 2, 2).Value = cors(i): Next i
    ws.Range("A7").Value = "Keep Income, Tenure, Age. Drop PinCode."
End Sub

' ------------------------------------------------------------
' PROJECT P371: Encoding OneHot Target
' LEVEL: AI / ML
' WHAT: Categorical encoding methods.
' WHY: ML preprocessing.
' HOW: One-hot columns; target mean encoding.
' ------------------------------------------------------------
Public Sub P371_Encoding_OneHot_Target()
    Dim ws As Worksheet: Set ws = DemoSheet("P371_Encoding")
    ws.Range("A1:D1").Value = Array("City", "IsMumbai", "IsDelhi", "TargetEnc (churn rate)")
    ws.Range("A2:D4").Value = Array(Array("Mumbai", 1, 0, 0.08), Array("Delhi", 0, 1, 0.12), Array("Mumbai", 1, 0, 0.08))
End Sub

' ------------------------------------------------------------
' PROJECT P372: Scaling Normalisation
' LEVEL: AI / ML
' WHAT: Standardise and min-max scale.
' WHY: ML preprocessing essential.
' HOW: z=(x-mean)/sd; minmax 0-1.
' ------------------------------------------------------------
Public Sub P372_Scaling_Normalisation()
    Dim data As Variant, i As Long, ws As Worksheet
    data = Array(10, 20, 30, 40)
    Set ws = DemoSheet("P372_Scaling"): ws.Range("A1:C1").Value = Array("x", "Z-score", "MinMax")
    For i = 0 To 3
        ws.Cells(i + 2, 1).Value = data(i)
        ws.Cells(i + 2, 2).Value = (data(i) - Application.Average(data)) / Application.StDev(data)
        ws.Cells(i + 2, 3).Value = (data(i) - 10) / 30
    Next i
End Sub

' ------------------------------------------------------------
' PROJECT P373: Train Test Split Stratified
' LEVEL: AI / ML
' WHAT: Stratified split preserving class ratio.
' WHY: Honest model evaluation.
' HOW: Shuffle within class, 80/20 split pattern.
' ------------------------------------------------------------
Public Sub P373_Train_Test_Split_Stratified()
    Dim ws As Worksheet: Set ws = DemoSheet("P373_Split")
    ws.Range("A1").Value = "1000 rows, 10% fraud. Train 800 (80 fraud), Test 200 (20 fraud) = stratified."
    ws.Range("A2").Value = "Never train on test data. Set seed for reproducibility."
End Sub

' ------------------------------------------------------------
' PROJECT P374: Cross Validation KFold
' LEVEL: AI / ML
' WHAT: K-fold CV score estimation.
' WHY: Reliable model comparison.
' HOW: Rotate test fold, average scores.
' ------------------------------------------------------------
Public Sub P374_Cross_Validation_KFold()
    Dim scores As Variant
    scores = Array(0.82, 0.85, 0.8, 0.84, 0.83)
    MsgBox "5-fold CV accuracy " & Format(Application.Average(scores), "0.0%") & " +/- " & Format(Application.StDev(scores), "0.0%"), vbInformation, "P374"
End Sub

' ------------------------------------------------------------
' PROJECT P375: Hyperparameter Grid Search
' LEVEL: AI / ML
' WHAT: Search learning rate/depth grid.
' WHY: Model tuning.
' HOW: Evaluate grid, pick best CV score pattern.
' ------------------------------------------------------------
Public Sub P375_Hyperparameter_Grid_Search()
    Dim ws As Worksheet: Set ws = DemoSheet("P375_GridSearch")
    ws.Range("A1:C1").Value = Array("Depth", "LR", "CV Score")
    ws.Range("A2:C5").Value = Array(Array(3, 0.1, 0.82), Array(5, 0.1, 0.86), Array(5, 0.01, 0.84), Array(8, 0.1, 0.85))
    ws.Range("A7").Value = "Best: depth 5, LR 0.1"
End Sub

' ------------------------------------------------------------
' PROJECT P376: Metrics Confusion ROC AUC F1
' LEVEL: AI / ML
' WHAT: Classification metrics full set.
' WHY: Model evaluation interview core.
' HOW: TP/FP/TN/FN derived metrics.
' ------------------------------------------------------------
Public Sub P376_Metrics_Confusion_ROC_AUC_F1()
    Dim tp As Double, fp As Double, tn As Double, fn As Double, prec As Double, rec As Double, f1 As Double
    tp = 80: fp = 20: tn = 850: fn = 50
    prec = tp / (tp + fp): rec = tp / (tp + fn): f1 = 2 * prec * rec / (prec + rec)
    MsgBox "Precision " & Format(prec, "0%") & " Recall " & Format(rec, "0%") & " F1 " & Format(f1, "0.00"), vbInformation, "P376"
End Sub

' ------------------------------------------------------------
' PROJECT P377: Calibration Platt Scaling
' LEVEL: AI / ML
' WHAT: Calibrate predicted probabilities.
' WHY: Risk models need true probabilities.
' HOW: Sigmoid on model score pattern.
' ------------------------------------------------------------
Public Sub P377_Calibration_Platt_Scaling()
    Dim ws As Worksheet: Set ws = DemoSheet("P377_Calibration")
    ws.Range("A1:B1").Value = Array("Predicted", "Actual Rate")
    ws.Range("A2:B4").Value = Array(Array(0.1, 0.09), Array(0.5, 0.47), Array(0.9, 0.88))
    ws.Range("A6").Value = "Close to diagonal = well calibrated."
End Sub

' ------------------------------------------------------------
' PROJECT P378: Threshold Optimisation
' LEVEL: AI / ML
' WHAT: Best cutoff by business cost.
' WHY: Fraud/credit decisioning.
' HOW: Cost = FP*costFP + FN*costFN per threshold.
' ------------------------------------------------------------
Public Sub P378_Threshold_Optimisation()
    Dim ws As Worksheet: Set ws = DemoSheet("P378_Threshold")
    ws.Range("A1:C1").Value = Array("Threshold", "FP", "FN")
    ws.Range("A2:C4").Value = Array(Array(0.3, 100, 10), Array(0.5, 40, 30), Array(0.7, 10, 70))
    ws.Range("A6").Value = "Cost FP=100, FN=1000: costs 20000, 34000, 71000 => threshold 0.3 best."
End Sub

' ------------------------------------------------------------
' PROJECT P379: SMOTE Imbalance Pattern
' LEVEL: AI / ML
' WHAT: Synthetic minority oversampling.
' WHY: Fraud data imbalance.
' HOW: Interpolate between minority neighbours.
' ------------------------------------------------------------
Public Sub P379_SMOTE_Imbalance_Pattern()
    Dim x1 As Double, x2 As Double, synthetic As Double
    x1 = 10: x2 = 14: synthetic = x1 + Rnd * (x2 - x1)
    MsgBox "Synthetic minority point " & Format(synthetic, "0.0") & " between 10 and 14", vbInformation, "P379"
End Sub

' ------------------------------------------------------------
' PROJECT P380: Collaborative Filtering
' LEVEL: AI / ML
' WHAT: User-item recommendation pattern.
' WHY: Recommendation systems.
' HOW: Similar users liked items.
' ------------------------------------------------------------
Public Sub P380_Collaborative_Filtering()
    Dim ws As Worksheet: Set ws = DemoSheet("P380_Collab")
    ws.Range("A1").Value = "Amit liked Python, SQL. Similar users also liked Pandas, ML."
    ws.Range("A2").Value = "Recommend Pandas course. Matrix factorisation learns latent factors."
End Sub

' ------------------------------------------------------------
' PROJECT P381: Matrix Factorisation SVD Pattern
' LEVEL: AI / ML
' WHAT: Latent factor recommendation.
' WHY: Netflix prize method.
' HOW: Rating approx user vector dot item vector.
' ------------------------------------------------------------
Public Sub P381_Matrix_Factorisation_SVD_Pattern()
    Dim u As Variant, v As Variant, pred As Double, i As Long
    u = Array(0.8, 0.5): v = Array(0.9, 0.2)
    For i = 0 To 1: pred = pred + u(i) * v(i): Next i
    MsgBox "Predicted rating factor " & Format(pred, "0.00"), vbInformation, "P381"
End Sub

' ------------------------------------------------------------
' PROJECT P382: NLP Tokeniser Stopwords Stemming
' LEVEL: AI / ML
' WHAT: Text preprocessing pipeline.
' WHY: NLP foundation.
' HOW: Lowercase, split, remove stopwords.
' ------------------------------------------------------------
Public Sub P382_NLP_Tokeniser_Stopwords_Stemming()
    Dim text As String, words As Variant, i As Long, kept As String
    text = "the data quality is very important for the model"
    words = Split(text, " ")
    For i = 0 To UBound(words)
        If words(i) <> "the" And words(i) <> "is" And words(i) <> "for" Then kept = kept & words(i) & " "
    Next i
    MsgBox "Cleaned: " & Trim(kept), vbInformation, "P382"
End Sub

' ------------------------------------------------------------
' PROJECT P383: Word Embeddings Cosine
' LEVEL: AI / ML
' WHAT: Semantic similarity by vectors.
' WHY: Modern NLP intuition.
' HOW: Cosine similarity king/queen pattern.
' ------------------------------------------------------------
Public Sub P383_Word_Embeddings_Cosine()
    Dim a As Variant, b As Variant, dot As Double, na As Double, nb As Double, i As Long
    a = Array(0.9, 0.1, 0.8): b = Array(0.85, 0.15, 0.75)
    For i = 0 To 2: dot = dot + a(i) * b(i): na = na + a(i) ^ 2: nb = nb + b(i) ^ 2: Next i
    MsgBox "Cosine similarity " & Format(dot / (Sqr(na) * Sqr(nb)), "0.000"), vbInformation, "P383"
End Sub

' ------------------------------------------------------------
' PROJECT P384: Chatbot Intent Naive Bayes
' LEVEL: AI / ML
' WHAT: Intent classification pattern.
' WHY: Chatbot building.
' HOW: Keyword likelihood per intent.
' ------------------------------------------------------------
Public Sub P384_Chatbot_Intent_Naive_Bayes()
    Dim msg As String, intent As String
    msg = "what is my account balance"
    If InStr(msg, "balance") > 0 Then intent = "CHECK_BALANCE"
    If InStr(msg, "loan") > 0 Then intent = "LOAN_ENQUIRY"
    MsgBox "Intent detected: " & intent, vbInformation, "P384"
End Sub

' ------------------------------------------------------------
' PROJECT P385: Image Template Matching
' LEVEL: AI / ML
' WHAT: Template matching pixel difference.
' WHY: Computer vision pattern.
' HOW: Sum absolute difference sliding window concept.
' ------------------------------------------------------------
Public Sub P385_Image_Template_Matching()
    Dim ws As Worksheet: Set ws = DemoSheet("P385_Template")
    ws.Range("A1").Value = "Slide template over image, compute SAD each position, minimum = match location."
    ws.Range("A2").Value = "Used in OCR, defect detection, document processing."
End Sub

' ------------------------------------------------------------
' PROJECT P386: AR Time Series Model
' LEVEL: AI / ML
' WHAT: Autoregressive AR(1) forecast.
' WHY: Time series ML.
' HOW: y(t)=c+phi*y(t-1).
' ------------------------------------------------------------
Public Sub P386_AR_Time_Series_Model()
    Dim y As Double, i As Long, ws As Worksheet
    y = 100: Set ws = DemoSheet("P386_AR"): ws.Range("A1:B1").Value = Array("t", "Forecast")
    For i = 1 To 10
        y = 10 + 0.8 * y
        ws.Cells(i + 1, 1).Value = i: ws.Cells(i + 1, 2).Value = y
    Next i
End Sub

' ------------------------------------------------------------
' PROJECT P387: LSTM Cell Toy Forward
' LEVEL: AI / ML
' WHAT: LSTM gates forward pass toy.
' WHY: Sequence deep learning.
' HOW: Forget/input/output gates sigmoid.
' ------------------------------------------------------------
Public Sub P387_LSTM_Cell_Toy_Forward()
    Dim f As Double, inp As Double, o As Double, c As Double, h As Double
    f = 1 / (1 + Exp(-0.5)): inp = 1 / (1 + Exp(-0.2)): o = 1 / (1 + Exp(-0.8))
    c = f * 1 + inp * 0.6: h = o * (Exp(c) - Exp(-c)) / (Exp(c) + Exp(-c))
    MsgBox "LSTM cell state " & Format(c, "0.00") & ", hidden " & Format(h, "0.00"), vbInformation, "P387"
End Sub

' ------------------------------------------------------------
' PROJECT P388: Genetic Algorithm ML
' LEVEL: AI / ML
' WHAT: Evolutionary optimisation for ML.
' WHY: Hyperparameter / feature search.
' HOW: Selection crossover mutation generations.
' ------------------------------------------------------------
Public Sub P388_Genetic_Algorithm_ML()
    Dim pop As Variant, i As Long, gen As Long, best As Double
    pop = Array(1, 3, 5, 7, 9): best = 1
    For gen = 1 To 50
        For i = 0 To 4
            pop(i) = pop(i) + 0.5 * RandN() ' Mutation
            If (pop(i) - 4) ^ 2 < (best - 4) ^ 2 Then best = pop(i)
        Next i
    Next gen
    MsgBox "GA best approx " & Format(best, "0.00") & " (true 4)", vbInformation, "P388"
End Sub

' ------------------------------------------------------------
' PROJECT P389: Bayesian Optimisation Pattern
' LEVEL: AI / ML
' WHAT: Surrogate model hyperparameter search.
' WHY: Efficient tuning.
' HOW: GP surrogate + acquisition function concept.
' ------------------------------------------------------------
Public Sub P389_Bayesian_Optimisation_Pattern()
    Dim ws As Worksheet: Set ws = DemoSheet("P389_BayesOpt")
    ws.Range("A1").Value = "Try few configs, fit surrogate, pick next by expected improvement."
    ws.Range("A2").Value = "Far fewer trials than grid search for expensive models."
End Sub

' ------------------------------------------------------------
' PROJECT P390: Permutation Importance SHAP Pattern
' LEVEL: AI / ML
' WHAT: Model explainability importance.
' WHY: Regulatory model explanation.
' HOW: Shuffle feature, measure score drop.
' ------------------------------------------------------------
Public Sub P390_Permutation_Importance_SHAP_Pattern()
    Dim ws As Worksheet: Set ws = DemoSheet("P390_Importance")
    ws.Range("A1:B1").Value = Array("Feature", "Score Drop When Shuffled")
    ws.Range("A2:B4").Value = Array(Array("Income", 0.18), Array("Tenure", 0.09), Array("Age", 0.03))
    ws.Range("A6").Value = "Income most important. SHAP gives per-prediction contribution."
End Sub

' ------------------------------------------------------------
' PROJECT P391: Partial Dependence Plot Data
' LEVEL: AI / ML
' WHAT: Feature effect curve data.
' WHY: Explainability.
' HOW: Average prediction vs feature value.
' ------------------------------------------------------------
Public Sub P391_Partial_Dependence_Plot_Data()
    Dim ws As Worksheet: Set ws = DemoSheet("P391_PDP")
    ws.Range("A1:B1").Value = Array("Income (k)", "Avg Predicted Churn")
    ws.Range("A2:B5").Value = Array(Array(20, 0.35), Array(40, 0.25), Array(60, 0.18), Array(100, 0.12))
End Sub

' ------------------------------------------------------------
' PROJECT P392: Model Drift PSI Monitoring
' LEVEL: AI / ML
' WHAT: Population stability index drift.
' WHY: MLOps monitoring.
' HOW: PSI sum (actual-expected)*ln(actual/expected).
' ------------------------------------------------------------
Public Sub P392_Model_Drift_PSI_Monitoring()
    Dim psi As Double
    psi = (0.3 - 0.25) * Log(0.3 / 0.25) + (0.7 - 0.75) * Log(0.7 / 0.75)
    MsgBox "PSI " & Format(psi, "0.000") & " (<0.1 stable, >0.25 major drift)", vbInformation, "P392"
End Sub

' ------------------------------------------------------------
' PROJECT P393: MLOps Pattern VBA
' LEVEL: AI / ML
' WHAT: Model lifecycle checklist pattern.
' WHY: Production ML governance.
' HOW: Version, monitor, retrain triggers sheet.
' ------------------------------------------------------------
Public Sub P393_MLOps_Pattern_VBA()
    Dim ws As Worksheet: Set ws = DemoSheet("P393_MLOps")
    ws.Range("A1").Value = "Model v1.2 | Trained 2026-12-30 | AUC 0.87 | PSI 0.04 | Retrain if PSI>0.25 or AUC drop>3%"
End Sub

' ------------------------------------------------------------
' PROJECT P394: Isolation Forest Pattern
' LEVEL: AI / ML
' WHAT: Anomaly isolation concept.
' WHY: Fraud anomaly detection.
' HOW: Short isolation path = anomaly.
' ------------------------------------------------------------
Public Sub P394_Isolation_Forest_Pattern()
    Dim ws As Worksheet: Set ws = DemoSheet("P394_Isolation")
    ws.Range("A1").Value = "Random splits isolate anomalies in few steps; normal points need many splits."
    ws.Range("A2").Value = "Anomaly score from average path length."
End Sub

' ------------------------------------------------------------
' PROJECT P395: Association Rule Mining Full
' LEVEL: AI / ML
' WHAT: Support confidence lift table.
' WHY: Basket analysis complete.
' HOW: Rules ranked by lift.
' ------------------------------------------------------------
Public Sub P395_Association_Rule_Mining_Full()
    Dim ws As Worksheet: Set ws = DemoSheet("P395_Rules")
    ws.Range("A1:D1").Value = Array("Rule", "Support", "Confidence", "Lift")
    ws.Range("A2:D4").Value = Array(Array("Milk->Bread", 0.08, 0.4, 1.33), Array("Tea->Sugar", 0.06, 0.5, 1.8), Array("Rice->Dal", 0.1, 0.45, 1.5))
End Sub

' ------------------------------------------------------------
' PROJECT P396: Customer Lifetime Value ML Pattern
' LEVEL: AI / ML
' WHAT: CLV prediction pattern.
' WHY: Marketing analytics.
' HOW: CLV = margin x retention/(1+discount-retention).
' ------------------------------------------------------------
Public Sub P396_Customer_Lifetime_Value_ML_Pattern()
    Dim clv As Double
    clv = 2000 * 0.8 / (1 + 0.1 - 0.8)
    MsgBox "CLV Rs " & Format(clv, "#,##0"), vbInformation, "P396"
End Sub

' ------------------------------------------------------------
' PROJECT P397: Credit Scoring Scorecard
' LEVEL: AI / ML
' WHAT: Points-based credit scorecard.
' WHY: Bank credit models.
' HOW: WoE bins to points pattern.
' ------------------------------------------------------------
Public Sub P397_Credit_Scoring_Scorecard()
    Dim score As Long
    score = 600 + 40 + 25 - 30 + 15 ' Base + income + tenure - utilisation + history
    MsgBox "Credit score " & score & " (approve above 650 pattern)", vbInformation, "P397"
End Sub

' ------------------------------------------------------------
' PROJECT P398: Fraud Detection Rules ML Hybrid
' LEVEL: AI / ML
' WHAT: Rules + ML score combined.
' WHY: Fraud systems design.
' HOW: Rule flags plus model probability.
' ------------------------------------------------------------
Public Sub P398_Fraud_Detection_Rules_ML_Hybrid()
    Dim amount As Double, mlScore As Double, decision As String
    amount = 95000: mlScore = 0.82
    If amount > 50000 And mlScore > 0.7 Then decision = "BLOCK and review" Else decision = "Allow"
    MsgBox "Decision: " & decision, vbInformation, "P398"
End Sub

' ------------------------------------------------------------
' PROJECT P399: CAT Loss Prediction ML Pattern
' LEVEL: AI / ML
' WHAT: ML loss prediction features pattern.
' WHY: Your CAT + ML showcase.
' HOW: Exposure/hazard features to loss pattern.
' ------------------------------------------------------------
Public Sub P399_CAT_Loss_Prediction_ML_Pattern()
    Dim tiv As Double, wind As Double, vuln As Double, loss As Double
    tiv = 10000000: wind = 180: vuln = 0.02 + (wind - 100) * 0.001
    loss = tiv * Application.Max(0, vuln)
    MsgBox "Predicted loss Rs " & Format(loss, "#,##0") & " at wind " & wind & " kmph", vbInformation, "P399"
End Sub

' ------------------------------------------------------------
' PROJECT P400: Capstone AI ML Suite
' LEVEL: AI / ML
' WHAT: Menu of P301-P399 DA/AI/ML tools.
' WHY: Final portfolio showcase.
' HOW: Lists all analysis and ML projects.
' ------------------------------------------------------------
Public Sub P400_Capstone_AI_ML_Suite()
    Dim ws As Worksheet: Set ws = DemoSheet("P400_CapstoneAIML")
    ws.Range("A1").Value = "Data Analysis + AI + ML Suite - Amit Dey - 400 Projects Total"
    ws.Range("A2").Value = "DA: EDA, stats tests, funnel/cohort, forecasting, CAT EDA"
    ws.Range("A3").Value = "ML: regression, trees, boosting, clustering, PCA, NLP, recommender, explainability, drift"
    ws.Range("A5").Value = "Run P301-P399 from Alt+F8. You now have 400 VBA projects P001-P400."
End Sub


' ---------- Helpers used by projects in this module ----------
Private Function DemoSheet(ByVal sheetName As String) As Worksheet
    ' WHAT: returns a clean sheet with given name, creating it if needed.
    On Error Resume Next
    Set DemoSheet = ThisWorkbook.Worksheets(sheetName)
    On Error GoTo 0
    If DemoSheet Is Nothing Then
        Set DemoSheet = ThisWorkbook.Worksheets.Add
        DemoSheet.Name = sheetName
    End If
    DemoSheet.Cells.Clear
    DemoSheet.Activate
End Function

Private Function RandN() As Double
    ' WHAT: standard normal random number by Box-Muller. WHY: VBA has only uniform Rnd.
    Dim u1 As Double, u2 As Double
    u1 = Rnd: If u1 = 0 Then u1 = 0.000001
    u2 = Rnd
    RandN = Sqr(-2 * Log(u1)) * Cos(6.283185307 * u2)
End Function

Private Function NormCDF(ByVal x As Double) As Double
    ' WHAT: standard normal cumulative probability.
    NormCDF = Application.NormSDist(x)
End Function

Private Function NormPDF(ByVal x As Double) As Double
    ' WHAT: standard normal density.
    NormPDF = Exp(-x * x / 2) / Sqr(2 * 3.14159265358979)
End Function

Private Function BSCall(ByVal s As Double, ByVal k As Double, ByVal r As Double, ByVal vol As Double) As Double
    ' WHAT: Black-Scholes call, T=1 year.
    Dim d1 As Double, d2 As Double
    d1 = (Log(s / k) + r + vol * vol / 2) / vol: d2 = d1 - vol
    BSCall = s * NormCDF(d1) - k * Exp(-r) * NormCDF(d2)
End Function

Private Function Halton(ByVal index As Long, ByVal base As Long) As Double
    ' WHAT: Halton radical inverse sequence value.
    Dim f As Double, result As Double, i As Long
    f = 1: i = index
    Do While i > 0
        f = f / base: result = result + f * (i Mod base): i = i \ base
    Loop
    Halton = result
End Function

Private Sub QuickSortArr(ByRef a As Variant, ByVal lo As Long, ByVal hi As Long)
    ' WHAT: recursive quicksort helper for P270.
    Dim i As Long, j As Long, pivot As Double, tmp As Double
    If lo >= hi Then Exit Sub
    pivot = a((lo + hi) \ 2): i = lo: j = hi
    Do While i <= j
        Do While a(i) < pivot: i = i + 1: Loop
        Do While a(j) > pivot: j = j - 1: Loop
        If i <= j Then tmp = a(i): a(i) = a(j): a(j) = tmp: i = i + 1: j = j - 1
    Loop
    QuickSortArr a, lo, j
    QuickSortArr a, i, hi
End Sub

