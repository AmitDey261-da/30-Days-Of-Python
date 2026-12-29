# Data Science Notebooks — A Simple-Words Guide

Welcome! This folder contains **12 Jupyter notebooks** that teach data science step by step,
from your very first Pandas table to machine-learning models that predict hurricane losses
for an insurance company. Everything is explained in simple words, every notebook runs
from top to bottom, and **no downloads or API keys are needed** — all data is either
created inside the notebook or is the small sample file in this folder.

> **Already run for you:** every notebook was executed before being saved here, so you can
> read the answers (outputs, tables, charts) without running anything. When you are ready,
> run the cells yourself and change the numbers to learn faster.

---

## Table of contents

- [Who is this for?](#who-is-this-for)
- [Suggested learning order](#suggested-learning-order)
- [How to run the notebooks](#how-to-run-the-notebooks)
- [The sample portfolio file, column by column](#the-sample-portfolio-file-column-by-column)
- [Notebook-by-notebook guide](#notebook-by-notebook-guide)
- [Key concepts in simple words](#key-concepts-in-simple-words)
- [The loss waterfall, step by step (one house)](#the-loss-waterfall-step-by-step-one-house)
- [Famous hurricanes at a glance](#famous-hurricanes-at-a-glance)
- [FAQ and common errors](#faq-and-common-errors)
- [Glossary](#glossary)
- [What to learn next](#what-to-learn-next)

---

## Who is this for?

- **Beginners** who know a little Python and want to work with data.
- **Data analysts** who want stronger Pandas, SQL, statistics and charting skills.
- **Insurance / reinsurance / actuarial professionals** (especially CAT modelling) who want
  to see how ground-up, gross, ceded and net losses are calculated — and then predicted
  with machine learning.
- **Students preparing for interviews** — each notebook ends with exercises, worked
  solutions and a cheat sheet.

You do **not** need any insurance knowledge to start. The insurance ideas are explained
from zero in notebooks 09 and 10, and again in simple words further down this page.

## Suggested learning order

Think of it as levels. Do not rush — running the code and changing numbers teaches
more than reading quickly.

| Level | Notebooks | What you gain | Rough time* |
|---|---|---|---|
| **1. Foundations** | 01 Pandas → 02 NumPy → 03 Matplotlib | Load, clean, summarise and chart any dataset | 6–10 hours |
| **2. Analyst toolkit** | 04 Seaborn → 06 Statistics → 07 SQL → 08 Plotly | Statistical thinking, database questions, interactive charts | 8–12 hours |
| **3. Machine learning** | 05 Scikit-Learn | Train, test and judge prediction models properly | 5–8 hours |
| **4. Specialisation** | 09 CAT Modeling → 10 ML CAT Loss Prediction | Hurricane risk, reinsurance, actuarial pricing, then ML for losses | 8–12 hours |

\* Time if you run every cell and try the exercises. Reading only is much faster.

**Short on time?** A minimum path is 01 → 03 → 05 → 09 → 10.
**Only here for insurance?** Read the [concepts section](#key-concepts-in-simple-words)
below, then go straight to 09 and 10, dipping into 01/05 when code is unfamiliar.

## How to run the notebooks

### Option A — On your own computer (recommended)

1. Install Python 3.10 or newer from [python.org](https://www.python.org/downloads/).
2. Open a terminal and install the libraries:

   ```bash
   pip install pandas numpy matplotlib seaborn scikit-learn scipy statsmodels plotly openpyxl jupyter
   pip install xgboost lightgbm shap   # optional, used in notebook 10 if present
   ```

3. Download/clone this repository, open a terminal in this folder, and start Jupyter:

   ```bash
   jupyter notebook
   ```

4. Click a notebook, then **Kernel → Restart & Run All**, or press `Shift+Enter`
   cell by cell (better for learning).

### Option B — VS Code

Install the **Python** and **Jupyter** extensions, open the `.ipynb` file, choose your
Python interpreter (top-right), and click **Run All**.

### Option C — Google Colab (nothing to install)

Upload the notebook to [colab.research.google.com](https://colab.research.google.com).
Most libraries are pre-installed. For notebooks 09/10, also upload `sample_portfolio.csv`
next to the notebook (the notebooks can also recreate a similar portfolio themselves if
the file is missing). Optional libraries: run `!pip install xgboost lightgbm shap` in a
first cell.

### Good to know

- **Outputs are already saved** in every notebook, so reading on GitHub works fine.
- Charts in notebook 08 (Plotly) are interactive when run live; on GitHub they may show
  as static previews.
- SQL notebook 07 uses SQLite, which ships with Python — nothing extra to install.
- If a cell is slow, see the [FAQ](#faq-and-common-errors).

## The sample portfolio file, column by column

`sample_portfolio.csv` is a **made-up (synthetic) list of 3,000 insured properties in
Florida**, used by notebooks 09 and 10. It is not real customer data. Total insured
value is about **$3.19 billion**.

| Column | Simple meaning |
|---|---|
| `location_id` | A unique ID for each property, e.g. `FL00042` |
| `county` | Florida county, e.g. Miami-Dade, Hillsborough (Tampa) |
| `latitude`, `longitude` | Map coordinates of the property |
| `occupancy` | How the building is used: Residential, Commercial or Industrial |
| `construction` | What it is built from: Frame (wood), Masonry (brick/block), Concrete |
| `year_built` | Year the building was built (older usually = weaker in wind) |
| `stories` | Number of floors |
| `tiv_building` | Insured value of the building itself, in dollars |
| `tiv_contents` | Insured value of things inside |
| `tiv_bi` | Business-interruption value (income lost while closed) |
| `tiv_total` | **TIV** = building + contents + BI (see concepts below) |
| `hurricane_deductible_pct` | Hurricane deductible as a % of TIV (2%, 3% or 5%) |
| `deductible_usd` | The same deductible in dollars |
| `policy_limit_usd` | Maximum the policy will pay for this location |
| `geocode_precision` | How exact the map location is: rooftop, street, or ZIP-code centre |

Notebook 10 adds a few more made-up columns in code (roof type, roof age, opening
protection, elevation, coinsurance) — each is explained where it is created.

---

## Notebook-by-notebook guide

Each notebook has **Part 1** (fundamentals, start to end) and **Part 2: Deep Dive**
(advanced topics, a realistic case study with written insights, exercises with worked
solutions, common mistakes, and a cheat sheet). Notebooks 09 and 10 are specialist
notebooks structured around case studies instead.

### 01 · Pandas — working with tables

**In one line:** Pandas is Excel for Python, but far more powerful and repeatable.

**You will learn:** creating tables (DataFrames); reading/writing CSV, Excel and JSON;
looking at data (`head`, `describe`, `info`); picking rows and columns (`loc`/`iloc`);
filtering; sorting; fixing missing values and duplicates; **groupby** (summarising by
category, like a pivot table); merging/joining tables; pivot tables and crosstabs;
text and date handling; rolling windows; and in Part 2: MultiIndex, time-series
resampling, memory optimisation, `query`/`eval`, styling tables, wide↔long reshaping,
outlier treatment, feature engineering, and a **2-year sales data case study**.

**Key functions:** `read_csv`, `groupby`, `merge`, `pivot_table`, `fillna`, `apply`,
`resample`, `melt`.

**Real work:** the daily tool for cleaning data, monthly reports, joining exposure data
to claims data, and almost every analysis in notebooks 09–10. *107 cells.*
[Open notebook](01_Pandas.ipynb)

### 02 · NumPy — fast maths on arrays

**In one line:** NumPy does maths on whole lists of numbers at once, very fast.

**You will learn:** creating arrays; data types; slicing; views vs copies; boolean
masks; reshaping; **broadcasting** (combining a small array with a big one);
statistics; linear algebra; random numbers; sorting; and in Part 2: structured
arrays, `einsum`, FFT, polynomial fitting, SVD/eigen/QR decompositions, vectorisation
speed tests, memory strides, masked arrays, financial calculations, treating an image
as numbers, and a **Monte Carlo simulation case study** (simulating thousands of
random futures — the same idea behind catastrophe year-loss tables). *79 cells.*
[Open notebook](02_NumPy.ipynb)

**Real work:** heavy numeric calculation, simulations, and the engine under Pandas
and scikit-learn.

### 03 · Matplotlib — drawing charts

**In one line:** the original Python charting library; if a chart exists, Matplotlib
can draw it.

**You will learn:** line, bar, scatter, histogram, box, violin and pie charts;
subplots; titles, labels and legends; saving figures; and in Part 2: complex layouts
(GridSpec), inset charts, house styles, colour maps, contour/stream/polar/radar
charts, confidence bands, dual axes done safely, tick formatting, small multiples,
and an **insurance KPI dashboard case study**. *72 cells.*
[Open notebook](03_Matplotlib.ipynb)

**Real work:** report-ready charts for management, regulators and clients.

### 04 · Seaborn — beautiful statistical charts

**In one line:** Seaborn sits on top of Matplotlib and makes statistical charts
(distributions, relationships, categories) in one line of code.

**You will learn:** distribution plots, categorical and relational plots, regression
plots, heatmaps, pairplots, faceting (one small chart per group); and in Part 2:
figure-level functions, residual plots, heatmap craft, violin+strip combinations,
colour-palette design, custom FacetGrid mapping, and an **insurance EDA storytelling
case study** (EDA = exploratory data analysis: looking at data before modelling).
*65 cells.* [Open notebook](04_Seaborn.ipynb)

**Real work:** quickly understanding a new dataset and spotting patterns/outliers.

### 05 · Scikit-Learn — machine learning basics

**In one line:** the standard Python library for classical machine learning.

**You will learn:** train/test split (why we hide some data from the model);
preprocessing (scaling, encoding categories); pipelines; regression (predicting a
number) and classification (predicting a category); measuring quality (MAE, RMSE, R²,
ROC-AUC); cross-validation; hyperparameter tuning; clustering (K-Means) and PCA;
saving models; and in Part 2: the full algorithm zoo (forests, boosting, SVM, KNN,
Naive Bayes), ensembles, imbalanced data, feature selection, learning curves,
calibration, threshold/cost tuning, time-series splits, outlier detection, DBSCAN,
and an **end-to-end motor-insurance ML case study**. *76 cells.*
[Open notebook](05_Scikit_Learn.ipynb)

**Real work:** pricing models, claim prediction, churn, fraud flags — and the
foundation for notebook 10.

### 06 · Statistics — understanding uncertainty

**In one line:** how to tell real signal from random noise.

**You will learn:** mean/median/spread; probability distributions (normal, binomial,
Poisson…); the central limit theorem; confidence intervals; hypothesis tests
(t-test, chi-square, ANOVA); correlation; linear regression; A/B testing; and in
Part 2: Bayes' theorem, more distributions (exponential, gamma, lognormal…), QQ
plots and normality tests, bootstrap, permutation tests, multiple-testing
correction, effect sizes, logistic-regression inference, two-way ANOVA,
non-parametric tests, Kaplan–Meier survival curves, and an **insurance
frequency × severity GLM case study**. *86 cells.*
[Open notebook](06_Statistics.ipynb)

**Real work:** deciding whether a change in losses is real or luck; pricing; A/B
tests; every confidence statement you will ever make.

### 07 · SQL — asking questions of a database

**In one line:** SQL is the language for asking questions of data stored in tables —
and it runs here on a real in-memory database (SQLite).

**You will learn:** creating/inserting/updating/deleting rows; `SELECT … WHERE …
ORDER BY`; aggregates with `GROUP BY`/`HAVING`; JOINs (combining tables);
subqueries; CTEs (named step-by-step queries); window functions (rank, running
totals); `CASE`; string/date functions; indexes; views; transactions; using SQL
from Pandas; and in Part 2: recursive CTEs, advanced windows, pivoting with `CASE`,
cohort/retention and funnel analysis, calendar tables, JSON functions, query
optimisation with `EXPLAIN QUERY PLAN`, normalisation, custom functions/UPSERT, and
an **e-commerce case study with 22 analytical queries including RFM segmentation in
pure SQL**. *97 cells.* [Open notebook](07_SQL.ipynb)

**Real work:** almost every company stores data in SQL databases; a must-have analyst
skill and a common interview topic.

### 08 · Plotly — interactive charts

**In one line:** charts you can hover, zoom and filter — perfect for dashboards.

**You will learn:** Plotly Express and Graph Objects; line/bar/scatter/histogram/
box/violin/pie; heatmaps; maps; 3D scatter; subplots; animations; themes; hover
text; saving to HTML; and in Part 2: dashboard layouts, dropdowns/sliders/buttons,
range sliders, candlestick charts, funnel/waterfall, sunburst/treemap, parallel
coordinates, ternary plots, gauge/KPI cards, custom templates, and a **KPI dashboard
case study**. *82 cells.* [Open notebook](08_Plotly.ipynb)

**Real work:** stakeholder dashboards and exploring data interactively.

### 09 · CAT Modeling — hurricane risk, reinsurance and actuarial science

**In one line:** how insurers estimate hurricane losses, buy reinsurance, and set
prices — with code, on a synthetic Florida portfolio.

**You will learn:** the four modules of a catastrophe model (hazard, exposure,
vulnerability, financial); exposure/TIV analysis and data-quality checks; wind
footprints and damage-ratio curves; calculating **ground-up → gross → ceded → net**
loss; reinsurance types (quota share, surplus share, per-risk XL, catastrophe XL
layers with reinstatements, aggregate XL, facultative); event and year loss tables
(ELT/YLT); **AAL, EP curves, PML and TVaR**; pricing (exposure/experience rating,
burning cost, rate-on-line, payback, cat load, combined ratio); reserving (chain
ladder, IBNR, Bornhuetter–Ferguson, credibility); portfolio contribution and
sensitivities.

**Case studies (8):** Tampa Cat 4 landfall; Miami Cat 5 worst case; two events in one
season; choosing a reinsurance programme at renewal; 2% vs 5% deductible; growing a
coastal book; post-event reserving and model validation; climate-conditioned
repricing.

**Historical hurricanes (14):** Andrew, Katrina, Wilma, Ike, Sandy, Harvey, Irma,
Michael, Laura, Ida, Ian, Idalia, Helene and Milton — facts, lessons, and each storm
type replayed on the sample portfolio. *114 cells.*
[Open notebook](09_CAT_Modeling.ipynb)

**Real work:** the daily language of CAT modelling, reinsurance broking and actuarial
teams (e.g. Florida hurricane portfolios).

### 10 · ML CAT Loss Prediction — machine learning for hurricane losses

**In one line:** use machine learning to predict ground-up, gross, ceded and net
hurricane losses — basic to advanced, the right way.

**You will learn:** framing the problem (pricing mode vs post-event mode); leakage
and why we split by event, not by row; building a location × event training set;
feature engineering; baselines (including the classic damage-curve formula); linear
models, trees, Random Forest, Extra Trees, KNN, SVR, MLP; gradient boosting,
XGBoost, LightGBM, ensembles and stacking; **actuarial ML** (Poisson/Gamma/Tweedie
GLMs, frequency × severity, hurdle models, quantile regression); classification
(claim? large loss?); multi-target prediction — direct models vs the recommended
"predict ground-up, then apply policy + reinsurance formulas" method;
**reinsurance ML** (layer losses, attachment/exhaustion probability, reinstatement
premium, programme optimisation); aggregation to AAL/EP/PML/TVaR; leaderboard,
tuning, calibration, Gini/lift; explainability (permutation importance, partial
dependence, SHAP); uncertainty intervals; and productionising with a
`predict_losses()` function, validation and drift monitoring (PSI).

**Case studies (4):** Milton-like rapid post-event estimate; pricing/cat load for a
new coastal book; reinsurance renewal under three structures; deductible-change
impact. *59 cells.* [Open notebook](10_ML_CAT_Loss_Prediction.ipynb)

**Real work:** rapid loss estimation after landfall, pricing support, reinsurance
decision support — always alongside, never instead of, vendor CAT models.

### 11 · Python Built-ins Complete — Python's own syntax and functions, start to end

**In one line:** only Python's own syntax and built-in functions — no external
library needed — explained in simple English with day-to-day life examples.

**You will learn:** ALL 35 Python keywords plus soft keywords match/case/type/_ (with, def, try, except, finally, raise, yield, async, await, del, assert, global, nonlocal, pass, break, continue and every other keyword, each with day-to-day examples and a complete keyword cheat table); variables, comments, indentation, print/input; all built-in
types (int, float, bool, str, list, tuple, dict, set, frozenset, range, bytes,
bytearray, complex, None); string/list/tuple/dict/set methods; operators; control
flow; built-in functions grouped logically (print, len, type, sorted, enumerate,
zip, map, filter, any, all, and many more); functions, args/kwargs, lambda,
recursion, scope, decorators, generators; comprehensions; classes and OOP basics
with dunder methods; exceptions; standard library for daily life (os, sys, pathlib,
datetime, math, random, statistics, collections, itertools, functools, json, csv,
re); and file handling. Examples use salary, EMI, shopping, bank interest, job
tracking and CAT exposure reconciliation. Also includes an exhaustive EVERYTHING ELSE part: all operators incl. walrus/bitwise, string formatting, Decimal/Fraction, slicing/unpacking, iterators/generators, decorators with arguments and functools, typing, dataclasses/namedtuple/Enum, collections, itertools, heapq/bisect, copy/pickle/json, regex, datetime/timezone, pathlib/shutil/glob, subprocess/argparse, logging/unittest/doctest, threading/multiprocessing/asyncio concepts, memory/mutability, LEGB/closures, property/ABC/descriptor/metaclass, import system, exceptions hierarchy and dunder methods. Ends with common mistakes, a cheat
sheet, and exercises with solutions. *165 cells, all executed, 0 errors.*
[Open notebook](11_Python_Builtins_Complete.ipynb)

**Real work:** the core Python depth banking and analytics interviews test —
data structures, functions and standard library for cleaning, reconciliation
and automation.


### 12 · Titanic Deep Dive — Data Analysis & ML, start to end

**In one line:** the complete deep-and-deep analysis of the Titanic dataset (891 passengers,
`titanic.csv` included in this folder) — every possible way to explore, test, engineer,
model and explain, in simple English.

**You will learn:** problem framing and data dictionary; data-quality profiling (missing
values MCAR/MAR/MNAR, duplicates, outliers); univariate, bivariate and multivariate EDA
(hist/box/violin/KDE, crosstabs, heatmaps, pairplot, Pearson/Spearman correlation);
statistical tests (chi-square, t-test, Mann-Whitney, ANOVA, Kruskal, effect sizes);
storytelling (women and children first, class effect, Simpson's paradox check); feature
engineering every way (title, family size, is-alone, fare per person, deck, ticket prefix,
age/fare bands, interactions); imputation every way (median, group median, KNN, iterative,
missing flag); encoding and scaling every way (one-hot, ordinal, target, frequency;
standard/minmax/robust); honest ML (stratified split, cross-validation, pipelines, leakage);
13 models compared (logistic, tree, random forest, extra trees, gradient boosting,
HistGradientBoosting, AdaBoost, SVM, KNN, Naive Bayes, MLP, XGBoost, LightGBM); tuning
(grid/random/manual), class imbalance, voting/stacking ensembles; metrics deep-dive
(confusion matrix, precision/recall/F1, ROC/PR curves, calibration, threshold and cost);
interpretability (odds ratios, permutation importance, SHAP, partial dependence, tree rules);
error analysis; statsmodels logit; interview talking points, exercises with solutions and a
master all-possible-ways cheat-sheet. *66 cells, all executed, 0 errors.*
[Open notebook](12_Titanic_Deep_Dive_Data_Analysis_ML.ipynb)

**Real work:** the exact analyst workflow banking, risk and CAT teams use — profile data,
segment, test, model, validate honestly, explain clearly.

---

## Key concepts in simple words

One small example runs through the insurance concepts: **a house in Tampa insured for
$500,000** (building $350k + contents $100k + business interruption $50k). A hurricane
damages 40% of it. The policy has a **2% hurricane deductible** and a **$480,000 limit**.
The insurer has reinsurance: a **20% quota share** plus catastrophe XL layers.

### Insurance and catastrophe concepts

**TIV (Total Insured Value).** Everything the policy covers, added together:
building + contents + business interruption. Our house: $350k + $100k + $50k =
**$500,000**. TIV is the maximum scale of loss for that location.

**Damage ratio.** The fraction of TIV that is damaged. 40% damage means a damage ratio
of 0.40. Weak wooden houses have higher damage ratios in the same wind than concrete
ones — that relationship is called a *vulnerability curve*.

**Ground-up loss.** The full physical loss before any policy rules:
`ground-up = TIV × damage ratio` = $500,000 × 0.40 = **$200,000**. Nobody has paid
anything yet; this is just "how much damage happened".

**Deductible.** The first part of the loss the policyholder pays themselves, like the
excess on car insurance. Hurricane deductibles are often a % of TIV: 2% of $500,000 =
**$10,000**. Small losses below the deductible never reach the insurer.

**Limit.** The most the policy will pay, here **$480,000**. If damage were $600,000,
the policy would still pay at most $480,000 (after the deductible).

**Gross loss.** What the insurer owes after policy rules, **before reinsurance**:
`gross = min(max(ground-up − deductible, 0), limit)` =
min($200,000 − $10,000, $480,000) = **$190,000**.
(Some people call this "net pre-cat" — net of policy terms, before catastrophe
reinsurance. In these notebooks: gross = pre-reinsurance, net = post-reinsurance.)

**Reinsurance.** Insurance for insurers. The insurer pays a premium to reinsurers, who
then pay part of big losses. It turns a company-threatening loss into a survivable one.

**Quota share (QS).** The simplest reinsurance: the reinsurer takes a fixed % of every
policy's premium and every loss. With 20% QS, the reinsurer pays 20% × $190,000 =
**$38,000** of our house's gross loss, and the insurer keeps $152,000 before other covers.

**XL layer (excess of loss).** Reinsurance that only pays when a single event's loss
exceeds a threshold. Written as "**$40m xs $20m**" (read: 40 million excess 20
million): the layer pays the part of the event loss between $20m and $60m.
**Attachment** = where it starts paying ($20m); **limit** = how much it can pay ($40m);
**exhaustion** = attachment + limit ($60m), where it stops. Layers stack into a
*tower*: e.g. $40m xs $20m, then $80m xs $60m, then $160m xs $140m.
Analogy: floors of a building — flood water (the loss) fills floor by floor; each
layer is responsible for its own floor.

**Ceded loss.** The total recovered from reinsurers (quota share + XL layers +
aggregate covers). If this house were part of a big event, its share of ceded loss
would be allocated in proportion to its gross loss.

**Net loss.** What the insurer finally keeps: `net = gross − ceded`. This is the
number that hits the insurer's profit and capital.

**Reinstatement.** After an XL layer pays, it is used up. A reinstatement "refills"
the layer for the next event, usually in exchange for an extra premium
(100% additional premium = pay the same premium again, pro-rated to the loss).
With one reinstatement, the tower protects against two events, not one.

**AAL (Average Annual Loss).** The expected loss per year, averaging quiet years and
disaster years: `AAL = Σ (annual probability of event × its loss)`. If a $100m event
has a 2% chance each year and nothing else happens, AAL = $2m/year. AAL is the
starting point for pricing: premium must cover AAL plus expenses plus profit.

**EP curve (Exceedance Probability curve).** A graph answering "how bad could a year
be, and how likely?" The x-axis is return period, y-axis is loss. **OEP** (occurrence)
uses the single biggest event of the year; **AEP** (aggregate) uses the sum of all
events in the year.

**PML / return period.** The **1-in-100 PML** is the loss level exceeded with 1%
probability in a year (the 99th percentile of annual loss). "1-in-100" does **not**
mean it happens once a century like clockwork — it could happen twice next year.
Boards and regulators use 1-in-100 and 1-in-250 PML to check the company can survive.

**TVaR (Tail Value at Risk).** The *average* loss in the worst years beyond a point,
e.g. TVaR99 = average annual loss in the worst 1% of years. PML tells you the doorstep
of the tail; TVaR tells you how bad the tail is on average once you are in it.

**Rate-on-line (ROL).** Reinsurance price tag: `ROL = premium ÷ limit`. Paying $4m
for a $40m layer is a 10% ROL. Higher layers (rarer losses) have lower ROL.

**Burning cost.** A simple pricing check from history: average annual ceded loss in
the past, adjusted to today's exposure. If a layer burned $3m/year historically and
costs $4m premium, the reinsurer has margin; if it burned $5m, it is underpriced.

**Cat load.** The part of the insurance premium that exists to pay for catastrophe
losses: roughly `cat load = AAL ÷ premium base`. If expected hurricane loss is $10m
and total premium is $100m, the cat load is 10%.

**Combined ratio.** Insurer health score: `(claims + expenses) ÷ premium × 100`.
Below 100 = underwriting profit; above 100 = losing money on insurance itself
(investment income may still save the year).

**IBNR.** *Incurred But Not Reported* — claims that have happened but the insurer
doesn't know about yet (after a hurricane, thousands of homeowners haven't called).
Reserves must include an estimate for them.

**Chain ladder.** A reserving method: look at how past claims grew month by month
(reported → developed → settled), find the growth pattern (development factors), and
apply it to today's incomplete claims to estimate their final cost.

**Frequency × severity.** Split expected loss into *how often* claims happen
(frequency) and *how big* they are when they do (severity):
`expected loss = frequency × severity`. Pricing and GLM models are often built this way.

### Machine-learning concepts

**Features and target.** Features are the inputs the model may look at (wind speed,
TIV, construction, year built…). The target is what it must predict (ground-up loss).
Analogy: features are the exam questions, the target is the answer key.

**Training and testing.** We show the model past examples with answers (training),
then exam it on examples it has never seen (testing). Only the test score tells us
how it will do in real life. In notebook 10 the test set is whole *unseen storms*.

**Overfitting.** Memorising the training data instead of learning the pattern — like a
student who memorises past exam answers and fails new questions. Signs: great training
score, poor test score. Cures: simpler models, more data, regularisation, cross-validation.

**Leakage.** Accidentally letting the model peek at the answer — e.g. using "damage
ratio" as a feature to predict ground-up loss, when damage ratio × TIV *is* the loss.
Leakage gives beautiful test scores and useless real-world models. It is the number-one
ML mistake in insurance.

**MAE / RMSE / R².** Ways to score predictions. **MAE** = average size of the error
("typically wrong by $12,000"). **RMSE** = like MAE but punishes big errors extra
hard. **R²** = fraction of variation explained (1.0 perfect, 0 = no better than
guessing the average). For skewed losses we also use **RMSLE** (error on log scale,
so being wrong by 2× counts the same for small and large losses).

**Classification vs regression.** Regression predicts a number (loss = $190,000).
Classification predicts a category or probability (claim yes/no, P(large loss) = 7%).
Notebook 10 uses both: classification for "will there be a claim?", regression for
"how big?".

**GLM / Tweedie.** A GLM (generalised linear model) is the actuary's classic
regression, with a chosen error distribution: **Poisson** for counts (frequency),
**Gamma** for positive amounts (severity), and **Tweedie** for pure premium — many
zeros plus a long tail of big losses, exactly the shape of insurance data.

**Ensemble.** Combining several models so their mistakes cancel out — a committee
instead of one expert. Random Forest (many trees voting), gradient boosting (trees
fixing each other's errors in sequence), and stacking (a small model that learns how
to blend bigger models) are all ensembles.

**Hyperparameter tuning.** Models have settings chosen by us (tree depth, learning
rate, number of trees). Tuning = trying combinations systematically (e.g.
RandomizedSearchCV) and keeping the best on validation data — never on the test set.

**SHAP / feature importance.** Ways to explain *why* the model predicted what it did.
Permutation importance shuffles one feature and sees how much worse predictions get.
SHAP assigns each feature a fair share of credit/blame for an individual prediction.
If wind speed and TIV are not the top drivers of hurricane loss, something is wrong.

**Calibration.** Do predictions match reality on average? If the model says
"$100,000 average" for a group of policies, does that group actually average
$100,000? Pricing lives or dies on calibration, not just ranking.

**Gini / lift.** Ranking quality: if we sort locations by predicted loss, how much of
the real loss sits in the top 10%? A good model concentrates real losses at the top.

---

## The loss waterfall, step by step (one house)

Our Tampa house again, now as part of a big hurricane event. Follow one dollar of damage:

| Step | What happens | Amount |
|---|---|---|
| 1. TIV | House + contents + BI insured value | $500,000 |
| 2. Damage | Hurricane damages 40% → **ground-up loss** | $200,000 |
| 3. Deductible | Homeowner pays first 2% of TIV | − $10,000 |
| 4. Limit check | $190,000 is below the $480,000 limit, so no cap | — |
| 5. **Gross loss** | Insurer owes this before reinsurance | **$190,000** |
| 6. Quota share | Reinsurer A pays 20% of every loss | − $38,000 |
| 7. Retained | Insurer's share before XL layers | $152,000 |
| 8. Cat XL | The whole event's retained loss is $85m; layers $40m xs $20m and $80m xs $60m pay $40m + $25m = $65m of the event. This house's proportional share of that recovery | − ~$116,000 |
| 9. **Net loss** | What the insurer finally keeps from this house | **~$36,000** |

So a $200,000 physical loss becomes ~$36,000 net to the insurer — the homeowner paid
$10,000 and reinsurers paid ~$154,000. That is the whole point of deductibles and
reinsurance: **sharing** a loss so no single party is wiped out. (Notebook 09 does
this for 3,000 locations and full events; notebook 10 teaches ML to predict step 2,
then applies steps 3–9 by exact formula.)

---

## Famous hurricanes at a glance

Approximate insured losses (nominal dollars, industry estimates — sources vary).
Full case studies with replays on the sample portfolio are in notebook 09.

| Storm | Year | Peak / landfall | Approx. insured loss | One-line lesson |
|---|---|---|---|---|
| Andrew | 1992 | Cat 5, Florida | ~$15–16bn | Birth of modern CAT modelling; building codes tightened |
| Katrina | 2005 | Cat 5 → Cat 3, Louisiana | ~$60–65bn | Storm surge and levee failure dwarf wind; flood exclusion fights |
| Wilma | 2005 | Cat 5 → Cat 3, Florida | ~$10–12bn | Third Florida landfall in two seasons — aggregate pain |
| Ike | 2008 | Cat 4 → Cat 2, Texas | ~$15–18bn | Huge storm, surge far from centre; size matters, not just category |
| Sandy | 2012 | Cat 3 → post-tropical, New York | ~$25–30bn | "Not a hurricane at landfall" still caused massive loss; deductibles disputed |
| Harvey | 2017 | Cat 4, Texas | ~$15–20bn insured (far larger economic) | Rainfall flooding, mostly uninsured — the protection gap |
| Irma | 2017 | Cat 5 → Cat 4, Florida | ~$30bn+ | Statewide footprint; loss creep from litigation/repairs |
| Michael | 2018 | Cat 5, Florida Panhandle | ~$10bn | Rapid intensification; inland wind damage underestimated |
| Laura | 2020 | Cat 4, Louisiana | ~$10bn | Strong landfall in a less-modelled region |
| Ida | 2021 | Cat 4, Louisiana → Northeast floods | ~$30–36bn | One storm, two perils: Gulf wind + Northeast flash flood |
| Ian | 2022 | Cat 5 → Cat 4, Florida | ~$55–60bn | Costliest Florida storm; demand surge and litigation again |
| Idalia | 2023 | Cat 4 → Cat 3, Florida Big Bend | ~$3–4bn | Rapid intensification over very warm Gulf water |
| Helene | 2024 | Cat 4, Florida → Appalachians | ~$6–11bn | Inland flooding far from the coast killed and destroyed |
| Milton | 2024 | Cat 5 → Cat 3, Florida | ~$5bn | Tampa track-shift scare: small path changes = huge loss swings |

---

## FAQ and common errors

**"ModuleNotFoundError: No module named 'xgboost' (or lightgbm/shap/catboost)"**
These are optional in notebook 10. Install with `pip install xgboost lightgbm shap`,
or just continue — the notebook detects missing libraries and uses scikit-learn
fallbacks, printing a note instead of crashing.

**Plotly chart errors or blank charts (notebook 08/10).**
Old Plotly with new Pandas can throw errors on grouped line charts. Fix:
`pip install -U plotly pandas`. In Jupyter, also try restarting the kernel. On
GitHub, Plotly figures may render as static images — run locally for interactivity.

**"Unable to import Axes3D" warning.**
Harmless Matplotlib environment warning; 3D plots are avoided in these notebooks.
Outputs were cleaned of it before saving.

**A cell takes very long / memory error.**
Notebook 10 trains many models on ~270,000 rows. On a small machine, reduce
`n_estimators`, use the subsamples already coded for KNN/SVR/MLP, or run in Colab.
Close other notebooks to free memory.

**My numbers differ slightly from the saved outputs.**
Library versions and random seeds: notebooks set seeds, but algorithm internals change
between versions. Small differences are normal; conclusions should match.

**Kernel died / notebook won't start.**
Check you selected the Python environment where you installed the libraries
(`pip list` in a terminal vs `!pip list` in the notebook should agree).

**Can I use my own data?**
Yes — replace `sample_portfolio.csv` with your exposure file using the same column
names (see the column guide above), or adapt the loading cell. Never commit real
customer data to a public repository.

**Are these models suitable for real pricing/reserving decisions?**
No. They are teaching models on synthetic data. Real decisions need vendor CAT
models, validated data, actuarial review and regulatory approval.

---

## Glossary

| Term | Simple meaning |
|---|---|
| AAL | Average annual loss — expected loss per year |
| Attachment | Loss level where an XL layer starts paying |
| Burning cost | Historical average annual loss to a layer |
| Cat load | Part of premium charged for catastrophe risk |
| Ceded | Loss passed to reinsurers |
| Combined ratio | (Claims + expenses) ÷ premium; <100 = underwriting profit |
| Deductible | First part of loss paid by the policyholder |
| ELT / YLT | Event Loss Table / Year Loss Table from a stochastic catalogue |
| EP curve | Graph of loss vs annual exceedance probability |
| Exhaustion | Attachment + limit; where a layer stops paying |
| Gross loss | After policy terms, before reinsurance |
| Ground-up loss | Full physical loss before policy terms |
| Hurdle model | P(claim) × E[loss \| claim] two-stage model |
| IBNR | Claims incurred but not yet reported |
| Leakage | Model accidentally peeking at the answer |
| Limit | Maximum payable (policy or reinsurance layer) |
| MDR | Mean damage ratio at a given wind speed |
| Net loss | Gross minus ceded; what the insurer keeps |
| OEP / AEP | Occurrence / aggregate exceedance probability |
| Overfitting | Memorising training data, failing on new data |
| PML | Probable maximum loss at a return period (e.g. 1-in-100) |
| Quota share | Reinsurance taking a fixed % of premium and losses |
| Reinstatement | Refilling a used XL layer, usually for extra premium |
| ROL | Rate-on-line = premium ÷ limit |
| TIV | Total insured value |
| TVaR | Average loss in the worst tail years |
| XL | Excess of loss (layer) reinsurance |

---

## What to learn next

- **Deeper Python/data:** Polars, DuckDB, dbt, Airflow; writing clean, tested code.
- **Deeper ML:** PyTorch/TensorFlow for neural networks; MLflow for experiment
  tracking; feature stores and model monitoring in production.
- **Geospatial:** GeoPandas, rasterio, QGIS — hazard footprints are maps, after all.
- **CAT modelling proper:** vendor model documentation (Verisk, Moody's RMS, KCC),
  Oasis Loss Modelling Framework (open source), AIR/RMS event sets, Florida
  Commission on Hurricane Loss Projection Methodology standards.
- **Actuarial:** CAS/IFoA exam material on ratemaking and reserving; GLM pricing
  (e.g. `statsmodels`, R `ChainLadder`); reinsurance contract wording.
- **Communication:** the best model is useless if decision-makers don't understand
  it — practice one-page summaries with EP curves and waterfall charts.

*Happy learning — run the cells, break things, and change the numbers. That is where
the real understanding comes from.*
