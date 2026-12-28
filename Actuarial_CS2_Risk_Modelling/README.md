# CS2 Actuarial Science — Risk Modelling and Survival Analysis

A complete start-to-end learning package for **Amit Dey** (Senior CAT Modelling Analyst,
Gallagher Re, Mumbai), written in **simple words** with real-life examples and
**catastrophe-modelling applications** throughout.

CS2 is a Core Principles actuarial subject (IFoA UK / IAI India). Its five topics are:

| Topic | Weight | What it is, in one line |
|---|---|---|
| 1. Random variables & distributions for risk modelling | 20% | Claim-size distributions, deductibles, reinsurance layers, compound (frequency × severity) models, copulas, extreme value theory |
| 2. Time series | 20% | Patterns in data over time: stationarity, ACF/PACF, AR/MA/ARMA/ARIMA forecasting |
| 3. Stochastic processes | 25% | Poisson process (event arrivals), Markov chains, Markov jump processes |
| 4. Survival models | 25% | Time-to-event: survival function, force of mortality, Kaplan–Meier, Cox model, graduation, projection |
| 5. Machine learning | 10% | Bias–variance, cross-validation, trees/forests/boosting, PCA, k-means |

## Files in this folder

- **`CS2_Complete_Guide.pdf`** — the full guide (32 pages). Every chapter has: a
  plain-English explanation, key formulas, a worked numerical example with all steps,
  a real-life example, a CAT-modelling application (AAL, EP curves, PML, ground-up →
  gross → ceded → net, reinsurance towers, hurricane frequency), common mistakes and a
  cheat-sheet summary. It ends with **48 original exam-style practice questions with full
  worked answers**, organised chapter-wise from easy to hard (including R-style Paper B
  tasks), plus a formula cheat sheet. The questions are newly written for this guide in
  exam style — they are not copied from any institute past paper.
  *(The PDF is a binary file, so it is kept with the local copy of this folder; the text
  files below are on GitHub.)*
- **`CS2_Python_Notebook.ipynb`** — executed Jupyter notebook (34 cells, outputs included)
  implementing every topic in Python: distribution plots and fitting (MoM/MLE/AIC/QQ),
  deductible and layer pricing, inflation leverage, compound simulation + Panjer
  recursion, Gaussian copula joint extremes, GPD tail fitting, VaR/TVaR, ACF/PACF and
  SARIMA forecasting, Poisson/Markov/jump processes, Kaplan–Meier/Nelson–Aalen,
  Gompertz survival, and ML (ridge/tree/forest/boosting with cross-validation,
  calibration, PCA, k-means). Heavily commented in simple words.
- **`CS2_Python_Script.py`** — the same Python analyses as a runnable script:
  `python CS2_Python_Script.py` (needs numpy, pandas, scipy, matplotlib,
  scikit-learn, statsmodels).
- **`CS2_R_Script.R`** — the same analyses in R, because CS2 Paper B is examined in R:
  distributions and `fitdistr`, layer pricing with `integrate`, compound simulation and
  Panjer recursion, copula simulation, VaR/TVaR, `arima` forecasting, Markov chains,
  `survival::survfit` (Kaplan–Meier) and `coxph` (Cox model), `rpart` trees, PCA and
  k-means. Optional package sections (copula, evd, forecast, randomForest, expm) are
  included as commented code with install instructions.
- **`README.md`** — this guide.

## How this connects to CAT modelling work

- **Topic 1 is your daily work in mathematical form.** The event loss table is a loss
  distribution; AAL is its mean; the EP curve is its survival function; PML is a
  quantile (VaR). Deductibles/limits = ground-up → gross. XL layers = gross → ceded →
  net, and expected layer loss is the area under the EP curve across the layer.
  Frequency × severity (compound model) is exactly how stochastic catalogues build the
  year loss table. Copulas explain diversification between perils/regions; EVT explains
  tail extrapolation and why TVaR exceeds PML.
- **Topic 2** supports hurricane-frequency trending, seasonal outlooks and annual-loss
  forecasting. **Topic 3** explains Poisson event occurrence and regime switching
  (El Niño/La Niña). **Topic 4** mirrors fragility curves and time-to-recovery analysis.
  **Topic 5** formalises the ML loss-prediction work (validation, calibration,
  bias–variance) behind pricing/underwriting models.

## Suggested study order

1. Read Topic 1 in the PDF, then run the matching notebook sections and change numbers.
2. Attempt the practice questions chapter by chapter before reading answers.
3. Repeat for Topics 5 → 3 → 2 → 4 (most to least immediately useful for CAT work).
4. Run the R script section by section in RStudio to build Paper B skills.
5. Explain each concept aloud in simple words, as if to a client — that is the real test.

Note: for formal actuarial exam entry, CS1 (Actuarial Statistics) is normally studied
before CS2. This package is for working knowledge first; it also covers the CS2 syllabus
topics if you later sit the exam.
