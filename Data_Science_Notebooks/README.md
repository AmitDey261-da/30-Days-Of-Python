# Data Science Notebooks

Start-to-end, runnable Jupyter notebooks for the core Python data-science
stack. Every notebook uses small synthetic data or scikit-learn's built-in
datasets — **no downloads and no API keys needed**. Just run the cells top
to bottom.

Each notebook has two parts: **Part 1** covers the fundamentals start to
end, and **Part 2: Deep Dive** goes much further — advanced topics, a
realistic end-to-end data-study case study with written insights, practice
exercises with worked solutions, common mistakes/tips, and a cheat sheet.

| # | Notebook | Cells | What it covers |
|---|----------|-------|----------------|
| 01 | [01_Pandas.ipynb](01_Pandas.ipynb) | 107 | Part 1: Series/DataFrame creation, CSV/Excel/JSON read & write, inspection, `loc`/`iloc`, filtering, sorting & ranking, missing values, duplicates, `groupby`, merge/join/concat, pivot & crosstab, `.str`/`.dt`, `apply`/`map`, `cut`/`qcut`, window functions, plotting. Part 2: MultiIndex, time-series & resampling, categorical dtype & memory optimisation, `query`/`eval`, Styler, `explode`, wide↔long, advanced groupby transform/filter, outlier treatment, feature engineering & encodings, merge validation, **2-year sales EDA case study**, exercises + solutions |
| 02 | [02_NumPy.ipynb](02_NumPy.ipynb) | 79 | Part 1: array creation, dtypes, indexing/slicing, views vs copies, masks, reshaping, broadcasting, maths & statistics, linear algebra, random, sorting/searching, stacking/splitting, NaN/inf, saving/loading. Part 2: structured arrays, advanced broadcasting, `einsum`, FFT, polynomial fitting, SVD/eigen/QR/Cholesky, solving linear systems, vectorisation timing, strides & memory, masked arrays, financial calculations, image-as-array manipulation, **Monte Carlo case study**, exercises + solutions |
| 03 | [03_Matplotlib.ipynb](03_Matplotlib.ipynb) | 72 | Part 1: line/bar/scatter/histogram/box/violin/pie charts, subplots, styles, annotations, twin axes, error bars, heatmaps, saving figures. Part 2: GridSpec/mosaic layouts, inset axes, house styles & rcParams, colormaps & colourbars, contour/quiver/stream/polar/radar, bootstrap confidence bands, dual axes done right, tick formatters, custom legends, saving for reports, small multiples, **insurance KPI dashboard case study**, exercises + solutions |
| 04 | [04_Seaborn.ipynb](04_Seaborn.ipynb) | 65 | Part 1: distributions, categorical & relational plots, regression plots, heatmaps, pairplot, jointplot, faceting, themes & palettes, clustermap. Part 2: figure-level functions deep dive, `regplot`/`lmplot`/`residplot`, heatmap craft, violin+strip/swarm, boxen/point plots, palette design, `FacetGrid` custom mapping, pairplot/jointplot advanced, **insurance EDA storytelling case study**, exercises + solutions |
| 05 | [05_Scikit_Learn.ipynb](05_Scikit_Learn.ipynb) | 76 | Part 1: built-in datasets, train/test split, preprocessing, pipelines & `ColumnTransformer`, regression, classification, metrics, cross-validation, tuning, K-Means, PCA, saving models. Part 2: full algorithm zoo (forests, boosting, SVM, KNN, Naive Bayes), ensembles (voting/stacking/bagging/AdaBoost), imbalanced data, feature selection, learning/validation curves, calibration, threshold & business-cost tuning, time-series split, outlier detection, DBSCAN, **end-to-end motor-insurance ML case study**, exercises + solutions |
| 06 | [06_Statistics.ipynb](06_Statistics.ipynb) | 86 | Part 1: descriptive statistics, distributions, CLT, confidence intervals, hypothesis testing, correlation, OLS regression, A/B testing. Part 2: Bayes' theorem & Naive Bayes by hand, exponential/gamma/lognormal/beta/t/chi-square/F distributions, QQ plots & normality tests, bootstrap, permutation tests, multiple-testing correction, effect sizes, logistic-regression inference, two-way ANOVA, non-parametric tests, Kaplan–Meier survival, **insurance claims frequency×severity GLM case study**, exercises + solutions |
| 07 | [07_SQL.ipynb](07_SQL.ipynb) | 97 | Part 1: real SQL on in-memory SQLite — CRUD, filtering, aggregates, JOINs, subqueries, CTEs, window functions, CASE, string/date functions, indexes, views, transactions, pandas `read_sql`/`to_sql`. Part 2: recursive CTEs, advanced windows (NTILE, frames, gaps-and-islands), pivot with CASE, cohort/retention & funnel analysis, calendar tables, JSON functions, `EXPLAIN QUERY PLAN` optimisation, normalisation, custom SQL functions & UPSERT, **e-commerce case study with 22 analytical queries incl. RFM in pure SQL**, exercises + solutions |
| 08 | [08_Plotly.ipynb](08_Plotly.ipynb) | 82 | Part 1: Plotly Express & Graph Objects — line/bar/scatter/histogram/box/violin/pie, heatmaps, geo maps, 3D scatter, subplots, animations, themes, hover templates, saving HTML/JSON. Part 2: Dash-style layout concepts, dropdowns/buttons/sliders, range slider/selector, candlestick/OHLC, funnel & waterfall, sunburst/treemap, parallel coordinates, ternary, indicator/gauge KPI cards, custom templates, secondary axes & shapes, **KPI dashboard case study**, exercises + solutions |
| 09 | [09_CAT_Modeling.ipynb](09_CAT_Modeling.ipynb) | 114 | **Catastrophe modelling & reinsurance (Florida hurricane)**: hazard–exposure–vulnerability–financial workflow, synthetic 3,000-location portfolio ([sample_portfolio.csv](sample_portfolio.csv)), exposure/TIV analysis & data quality, wind footprints & damage-ratio curves, **ground-up → gross → ceded → net loss**, quota/surplus/per-risk XL/cat XL layers with reinstatements, aggregate XL, ELT/YLT, AAL, OEP/AEP EP curves, PML & TVaR, pricing (exposure/experience rating, burning cost, ROL, payback, cat load, combined ratio), chain ladder & IBNR, credibility, portfolio contribution/diversification/sensitivities, **8 case-by-case studies** (Tampa Cat 4, Miami Cat 5, two-event season, reinsurance renewal, deductible strategy, coastal growth, post-event reserving, climate-conditioned), **14 historical hurricane case studies** (Andrew, Katrina, Wilma, Ike, Sandy, Harvey, Irma, Michael, Laura, Ida, Ian, Idalia, Helene, Milton) replayed on the portfolio, exercises + formula cheat sheet |

## How to run

```bash
pip install pandas numpy matplotlib seaborn scikit-learn scipy statsmodels plotly openpyxl jupyter
jupyter notebook
```

(SQLite ships with Python, so the SQL notebook needs nothing extra.)

Then open any notebook in this folder and run all cells
(**Kernel → Restart & Run All**). Suggested order: Pandas → NumPy →
Matplotlib → Seaborn → Scikit-Learn → Statistics → SQL → Plotly → CAT Modeling.
