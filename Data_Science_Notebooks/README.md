# Data Science Notebooks

Start-to-end, runnable Jupyter notebooks for the core Python data-science
stack. Every notebook uses small synthetic data or scikit-learn's built-in
datasets — **no downloads and no API keys needed**. Just run the cells top
to bottom.

| # | Notebook | What it covers |
|---|----------|----------------|
| 01 | [01_Pandas.ipynb](01_Pandas.ipynb) | Series/DataFrame creation, CSV/Excel/JSON read & write, inspection, `loc`/`iloc` selection, filtering, sorting & ranking, missing values, duplicates, `groupby`, merge/join/concat, pivot tables & crosstab, string (`.str`) and datetime (`.dt`) methods, `apply`/`map`, `cut`/`qcut`, rolling/expanding window functions, plotting basics |
| 02 | [02_NumPy.ipynb](02_NumPy.ipynb) | Array creation, dtypes & casting, indexing/slicing, views vs copies, boolean masks, reshaping, broadcasting, maths & statistics, linear algebra, random numbers, sorting/searching, stacking/splitting, NaN/inf handling, saving/loading `.npy`/`.npz`/text |
| 03 | [03_Matplotlib.ipynb](03_Matplotlib.ipynb) | Line, bar (grouped/stacked/horizontal), scatter, histogram, box/violin, pie/donut charts, subplots, markers & styles, annotations, twin axes, error bars, heatmaps, saving figures (PNG/PDF/SVG) |
| 04 | [04_Seaborn.ipynb](04_Seaborn.ipynb) | Distributions (hist/KDE/ECDF), categorical plots (count/bar/box/violin/strip/point), relational plots, regression plots, correlation & pivot heatmaps, pairplot, jointplot, faceting (`relplot`/`catplot`/`displot`), themes & palettes, clustermap |
| 05 | [05_Scikit_Learn.ipynb](05_Scikit_Learn.ipynb) | Built-in datasets, train/test split, scaling/encoding/imputation, pipelines & `ColumnTransformer`, regression, classification, evaluation metrics (confusion matrix, ROC-AUC, feature importances), cross-validation, hyperparameter tuning, K-Means clustering, PCA, saving/loading models with pickle/joblib |
| 06 | [06_Statistics.ipynb](06_Statistics.ipynb) | Descriptive statistics (centre/spread/shape, percentiles, IQR, outliers), normal/binomial/Poisson/uniform distributions, sampling & the Central Limit Theorem, confidence intervals, hypothesis testing (z-test, t-tests, chi-square, ANOVA + Tukey HSD, Mann-Whitney), correlation & covariance, OLS regression with statsmodels, sample-size calculation and a full A/B testing example |
| 07 | [07_SQL.ipynb](07_SQL.ipynb) | Real SQL on an in-memory SQLite database: CREATE/INSERT/UPDATE/DELETE, SELECT/WHERE/ORDER BY/LIMIT, aggregates with GROUP BY/HAVING, INNER/LEFT/FULL/self JOINs, subqueries, CTEs, window functions (ROW_NUMBER, RANK, running totals, LAG), CASE expressions, string & date functions, indexes, views, transactions, pandas `read_sql`/`to_sql` |
| 08 | [08_Plotly.ipynb](08_Plotly.ipynb) | Interactive charts with Plotly Express & Graph Objects: line, bar (grouped/stacked), scatter with trendline, histogram/ECDF, box/violin, pie/donut, heatmaps, choropleth & scatter_geo maps, 3D scatter, subplots, animations, themes, hover templates, annotations, saving to HTML/JSON |

## How to run

```bash
pip install pandas numpy matplotlib seaborn scikit-learn scipy statsmodels plotly openpyxl jupyter
jupyter notebook
```

(SQLite ships with Python, so the SQL notebook needs nothing extra.)

Then open any notebook in this folder and run all cells
(**Kernel → Restart & Run All**). Suggested order: Pandas → NumPy →
Matplotlib → Seaborn → Scikit-Learn → Statistics → SQL → Plotly.
