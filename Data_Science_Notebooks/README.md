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

## How to run

```bash
pip install pandas numpy matplotlib seaborn scikit-learn openpyxl jupyter
jupyter notebook
```

Then open any notebook in this folder and run all cells
(**Kernel → Restart & Run All**). Suggested order: Pandas → NumPy →
Matplotlib → Seaborn → Scikit-Learn.
