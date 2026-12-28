# CS2 Actuarial Science - Python script (same analyses as CS2_Python_Notebook.ipynb)
# Run: python CS2_Python_Script.py  (needs numpy pandas scipy matplotlib scikit-learn statsmodels)

# # CS2 Actuarial Science — Risk Modelling and Survival Analysis (Python)
# **For Amit Dey, Senior CAT Modelling Analyst.** Every CS2 topic in code, in simple words:
# 1. Loss distributions, fitting, deductibles/limits, reinsurance, inflation, compound models, copulas, EVT/VaR/TVaR
# 2. Time series (AR/MA/ARMA/ARIMA)
# 3. Stochastic processes (Poisson, Markov chains, jump processes)
# 4. Survival models (Kaplan-Meier, Nelson-Aalen, Cox-style hazard ratios)
# 5. Machine learning (bias-variance, CV, trees/forest/boosting, PCA, k-means)
# 
# Run cells top to bottom. Change numbers and re-run to learn. Companion: `CS2_Complete_Guide.pdf` and `CS2_R_Script.R` (same analyses in R, as CS2 Paper B uses R).

# Setup: libraries and reproducible random numbers
import numpy as np, pandas as pd
import matplotlib.pyplot as plt
from scipy import stats, integrate, optimize
rng = np.random.default_rng(42)   # fixed seed = same results every run
plt.rcParams['figure.figsize'] = (8, 4.5)
print('Libraries ready. numpy', np.__version__)

# ## Topic 1.1 — Loss distributions: shape of claim sizes
# Most claims small, few huge (right skew). Compare light tail (exponential) vs heavy tail (Pareto/lognormal).

# Plot pdfs with SAME mean 100 ($000): only the tail shape differs
x = np.linspace(0.1, 800, 800)
plt.plot(x, stats.expon.pdf(x, scale=100), label='Exponential mean 100')
plt.plot(x, stats.gamma.pdf(x, a=2, scale=50), label='Gamma mean 100')
mu = np.log(100) - 0.5*1.0**2
plt.plot(x, stats.lognorm.pdf(x, s=1.0, scale=np.exp(mu)), label='Lognormal mean 100')
# Pareto(alpha=2.5, lambda=150): mean = 150/1.5 = 100. scipy pareto is Lomax-shifted form:
plt.plot(x, 2.5*150**2.5/(150+x)**3.5, label='Pareto a=2.5 mean 100')
plt.xlim(0, 800); plt.xlabel('Claim size $000'); plt.ylabel('Density')
plt.title('Same mean, very different tails'); plt.legend(); plt.show()
for name, p in [('Exponential', np.exp(-4)), ('Pareto', (150/550)**2.5)]:
    print(f'P(claim > 400k) {name}: {p:.4f}')  # heavy tail => big claims far more likely

# Moments and quantiles table (mean, SD, CV, 99th percentile)
rows = []
dists = {'Exponential(100)': stats.expon(scale=100),
         'Gamma(2, scale50)': stats.gamma(a=2, scale=50),
         'Lognormal(mu,1)': stats.lognorm(s=1.0, scale=np.exp(mu))}
for n, d in dists.items():
    rows.append([n, d.mean(), d.std(), d.std()/d.mean(), d.ppf(0.99)])
# Pareto manual: mean 100, var = a*l^2/((a-1)^2(a-2)) = 2.5*22500/(2.25*0.5)
rows.append(['Pareto(2.5,150)', 100, np.sqrt(2.5*150**2/(1.5**2*0.5)), np.sqrt(50000)/100,
             150*((0.01)**(-1/2.5)-1)])
print(pd.DataFrame(rows, columns=['Distribution','Mean','SD','CV','99th pct']).round(2).to_string(index=False))
print('Lesson: CV and 99th percentile explode with heavy tails -> capital driven by tail.')

# ## Topic 1.2 — Fitting: method of moments vs MLE

# Simulate lognormal claims, fit by MoM and MLE, compare with truth
claims = rng.lognormal(mean=4.0, sigma=1.0, size=5000)   # true mu=4, sigma=1
xbar, s2 = claims.mean(), claims.var(ddof=1)
sig2_mom = np.log(1 + s2/xbar**2); mu_mom = np.log(xbar) - sig2_mom/2
mu_mle, sig_mle = np.log(claims).mean(), np.log(claims).std()   # MLE uses log scale
print(f'True mu=4.00 sigma=1.00 | MoM mu={mu_mom:.3f} sigma={np.sqrt(sig2_mom):.3f} | MLE mu={mu_mle:.3f} sigma={sig_mle:.3f}')
# AIC comparison: gamma vs lognormal fit by scipy MLE
for name, dist in [('gamma', stats.gamma), ('lognorm', stats.lognorm), ('weibull', stats.weibull_min)]:
    pars = dist.fit(claims, floc=0); ll = dist.logpdf(claims, *pars).sum()
    print(f'{name}: AIC = {2*len(pars)-2*ll:.1f}')   # smaller AIC = better

# QQ plot: fitted lognormal vs data (points on line = good fit, esp. in tail)
qs = np.linspace(0.01, 0.99, 99)
plt.scatter(stats.lognorm.ppf(qs, s=sig_mle, scale=np.exp(mu_mle)), np.quantile(claims, qs), s=14)
lim = [0, np.quantile(claims, 0.99)]; plt.plot(lim, lim, 'r--')
plt.xlabel('Fitted quantile'); plt.ylabel('Data quantile'); plt.title('Lognormal QQ plot'); plt.show()

# ## Topic 1.3 — Deductibles and policy limits
# E[payment] = area under survival curve between deductible d and d+limit.

# Exponential mean 100, deductible 50: analytic vs simulation check
d = 50
print('P(payment) =', round(np.exp(-d/100), 4))
print('E[payment per loss] =', round(100*np.exp(-d/100), 2))
print('E[payment per payment] = 100 (memoryless!)')
sim = rng.exponential(100, 200000); pay = np.maximum(sim-d, 0)
print(f'Simulation check: E per loss {pay.mean():.2f}, per payment {pay[pay>0].mean():.2f}')
# Pareto mean excess grows with deductible (heavy tail signature)
for dd in [0, 50, 100, 200]:
    print(f'Pareto(2.5,150) mean excess over {dd}: {(150+dd)/1.5:.1f}')

# ## Topic 1.4 — Reinsurance layers (gross -> ceded -> net)
# Expected layer loss = area under EP/survival curve across the layer.

# Layer 30 xs 10 ($m), event loss Pareto(alpha=2, lambda=20)
S = lambda x: (20/(20+x))**2
exp_layer, _ = integrate.quad(S, 10, 40)
print(f'Expected layer loss = ${exp_layer:.2f}m | P(hit)={S(10):.3f} P(exhaust)={S(40):.3f}')
print(f'If premium $10m: ROL={10/30:.1%}, expected loss ratio={exp_layer/10:.1%}')
# Reinsurance tower on simulated hurricane events: retained / ceded split
events = 20*((1-rng.random(100000))**(-1/2)-1)   # Pareto(2,20) by inverse CDF
def layer(x, R, L): return np.clip(x-R, 0, L)
tower = pd.DataFrame({'Retention 0-10': np.minimum(events,10),
                      'Layer 30xs10': layer(events,10,30),
                      'Layer 60xs40': layer(events,40,60),
                      'Above 100 retained': np.maximum(events-100,0)})
print(tower.mean().round(2).to_string()); print('Total mean event loss:', round(events.mean(),2))

# ## Topic 1.5 — Inflation leverage
# Fixed deductible + inflating losses => payments rise faster than inflation.

for infl in [0, 0.05, 0.10, 0.20]:
    mean = 100*(1+infl); e = mean*np.exp(-50/mean)
    print(f'Inflation {infl:.0%}: E[payment]={e:.2f} (base 60.65, leverage={(e/60.65-1)/infl if infl else 0:.2f})')

# ## Topic 1.6 — Compound distributions (frequency x severity)
# This is the CAT stochastic catalogue in miniature: events per year x loss per event = annual loss (YLT).

# Compound Poisson: lambda=20 claims/yr, severity lognormal mean 50 SD 80 ($000)
lam = 20; sig2 = np.log(1+(80/50)**2); mu_s = np.log(50)-sig2/2
years = 50000; N = rng.poisson(lam, years)
S = np.array([rng.lognormal(mu_s, np.sqrt(sig2), n).sum() if n else 0 for n in N])
print(f'AAL (mean annual loss) simulated ${S.mean():,.0f}k, theory {lam*50}k')
print(f'SD simulated ${S.std():,.0f}k, theory {np.sqrt(lam*(80**2+50**2)):,.0f}k')
for rp in [10, 50, 100, 250]:
    print(f'1-in-{rp} aggregate PML = ${np.quantile(S, 1-1/rp):,.0f}k')
plt.hist(S, bins=60); plt.xlabel('Annual aggregate loss $000'); plt.title('YLT: compound Poisson-lognormal')
plt.axvline(S.mean(), color='r', label='AAL'); plt.legend(); plt.show()

# Panjer recursion: exact aggregate distribution (discretised severity), Poisson frequency
# Severity discretised in units of 10 ($000): f[j] = P(j*span <= claim < (j+1)*span),
# so a claim in bucket j counts as j units (bucket 0 = claims below one span).
lam2, span, J = 5, 10, 300
edges = np.arange(J+2)*span
cdf = stats.lognorm.cdf(edges, s=np.sqrt(sig2), scale=np.exp(mu_s))
f = np.diff(cdf); f = f/f.sum()
g = np.zeros(J+1); g[0] = np.exp(-lam2*(1-f[0]))
for s in range(1, J+1):
    j = np.arange(1, s+1)
    g[s] = np.sum(lam2*j/s * f[j]*g[s-j])
print('Panjer probabilities sum (should be ~1):', round(g.sum(),4))
print('P(aggregate = 0 units):', round(g[0],4),
      ' (above e^-5 =', round(np.exp(-5),4), 'because claims below one span count as 0)')
plt.bar(np.arange(J+1)*span, g); plt.xlabel('Aggregate loss $000'); plt.title('Panjer aggregate distribution'); plt.show()

# ## Topic 1.7 — Copulas and dependence
# Same marginals, different dependence => very different joint extremes.

# Gaussian copula simulation: wind & flood losses, correlation rho
def joint_exceed(rho, n=200000):
    z = rng.multivariate_normal([0,0], [[1,rho],[rho,1]], n)
    u = stats.norm.cdf(z)                      # uniforms with Gaussian dependence
    loss = -100*np.log(1-u)                    # exponential(100) marginals each
    return ((loss[:,0]>460.5)&(loss[:,1]>460.5)).mean()   # 460.5 = 99th pct of Exp(100)
for rho in [0, 0.3, 0.6, 0.9]:
    print(f'rho={rho}: P(both > 99th pct) = {joint_exceed(rho):.5f}  (independent theory 0.00010)')
print('Note: Gaussian copula still has ZERO tail dependence; t/Gumbel would give more joint extremes.')

# ## Topic 1.8 — Extreme value theory, VaR and TVaR

# Pareto annual loss: VaR (PML) vs TVaR at return periods
alpha, lam_p = 2.5, 150
for T in [10, 50, 100, 250, 500]:
    q = 1-1/T; var = lam_p*((1-q)**(-1/alpha)-1); tvar = var + (lam_p+var)/(alpha-1)
    print(f'1-in-{T}: VaR/PML ${var:,.0f}m   TVaR ${tvar:,.0f}m   ratio {tvar/var:.2f}')
# GPD fit to peaks over threshold on simulated heavy-tail data
data = 150*((1-rng.random(20000))**(-1/2.5)-1); u = np.quantile(data, 0.95)
excess = data[data>u]-u
xi, loc, beta = stats.genpareto.fit(excess, floc=0)
print(f'Threshold u={u:.0f}, excesses={len(excess)}, GPD xi={xi:.3f} (true 0.40), beta={beta:.1f}')

# ## Topic 2 — Time series: stationarity, ACF/PACF, ARMA/ARIMA

# Simulate AR(1) phi=0.7 (persistent series) vs white noise; compare ACF
from statsmodels.tsa.stattools import acf, pacf, adfuller
n=300; e=rng.normal(0,1,n); ar=np.zeros(n)
for t in range(1,n): ar[t]=0.7*ar[t-1]+e[t]
print('AR(1) ACF lags1-5 :', np.round(acf(ar, nlags=5, fft=False)[1:],2), ' theory phi^k:', [round(0.7**k,2) for k in range(1,6)])
print('AR(1) PACF lags1-5:', np.round(pacf(ar, nlags=5)[1:],2), ' <- cuts off after lag 1')
print('White noise ACF   :', np.round(acf(e, nlags=5, fft=False)[1:],2))
print('ADF p-value AR(1) (stationary if <0.05):', round(adfuller(ar)[1],4))
rw = np.cumsum(e)  # random walk: non-stationary
print('ADF p-value random walk:', round(adfuller(rw)[1],4), '| after differencing:', round(adfuller(np.diff(rw))[1],4))

# Fit ARIMA to monthly claim counts with trend+seasonality; forecast 12 months
from statsmodels.tsa.arima.model import ARIMA
t = np.arange(72)
counts = 100 + 0.4*t + 15*np.sin(2*np.pi*t/12) + rng.normal(0, 6, 72)
model = ARIMA(counts, order=(1,1,1), seasonal_order=(1,0,0,12)).fit()
print(model.summary().tables[1].as_text())
fc = model.get_forecast(12); print('Forecast next 12 months:', np.round(np.asarray(fc.predicted_mean),1))
plt.plot(counts, label='history'); plt.plot(range(72,84), fc.predicted_mean, 'r', label='forecast')
plt.legend(); plt.title('Monthly claims: SARIMA forecast'); plt.show()

# ## Topic 3 — Stochastic processes: Poisson, Markov chains, jump processes

# Poisson process: hurricane landfalls rate 0.4/yr over 30 years
lam_h = 0.4
print('P(no major hurricane next year) =', round(np.exp(-lam_h),3))
print('P(at least 2) =', round(1-np.exp(-lam_h)*(1+lam_h),3))
waits = rng.exponential(1/lam_h, 10000)
print(f'Mean wait {waits.mean():.2f} yrs (theory 2.5), median wait {np.median(waits):.2f} yrs')
# Markov chain: no-claims discount Full/Reduced
P = np.array([[0.9,0.1],[0.5,0.5]])
print('P^2 =\n', np.round(P@P,3), '\nP^10 =\n', np.round(np.linalg.matrix_power(P,10),3))
# Stationary distribution: eigenvector of P^T with eigenvalue 1
w, v = np.linalg.eig(P.T); pi = np.real(v[:,np.argmin(abs(w-1))]); pi = pi/pi.sum()
print('Stationary [Full, Reduced] =', np.round(pi,3))

# Markov jump process: healthy/sick/dead intensities -> occupation probabilities
from scipy.linalg import expm
Q = np.array([[-0.04, 0.03, 0.01],     # healthy -> sick 0.03, -> dead 0.01
              [ 0.60,-0.65, 0.05],     # sick -> healthy 0.60, -> dead 0.05
              [ 0.00, 0.00, 0.00]])    # dead absorbing
for yrs in [1, 5, 10, 30]:
    p = expm(Q*yrs)[0]
    print(f'After {yrs:2d} yrs from healthy: healthy {p[0]:.3f} sick {p[1]:.3f} dead {p[2]:.3f}')
print('Kolmogorov forward: P(t)=exp(Qt). Holding time in sick mean =', round(1/0.65,2), 'yrs')

# ## Topic 4 — Survival models: Kaplan-Meier, Nelson-Aalen, hazard ratios

# Kaplan-Meier + Nelson-Aalen with censoring (small example, then larger simulation)
times  = np.array([2,3,5,5,7,9,9,12,15,20], dtype=float)
events = np.array([1,0,1,1,0,1,0,1,0,1])          # 1=death, 0=censored
order = np.argsort(times); times, events = times[order], events[order]
n_risk, S_km, H_na, out = len(times), 1.0, 0.0, []
for t in sorted(set(times[events==1])):
    d = ((times==t)&(events==1)).sum(); n_risk = (times>=t).sum()
    S_km *= (1-d/n_risk); H_na += d/n_risk
    out.append([t, n_risk, d, round(S_km,3), round(H_na,3), round(np.exp(-H_na),3)])
print(pd.DataFrame(out, columns=['time','at risk','deaths','KM S(t)','NA H(t)','exp(-H)']).to_string(index=False))
# Gompertz mortality: mu_x = B c^x, survival from age 60
B, c = 0.00003, 1.10
ages = np.arange(60, 101); mu = B*c**ages
S60 = np.exp(-np.cumsum(mu))   # approx integral of mu
plt.plot(ages, S60); plt.xlabel('Age'); plt.ylabel('Survival from 60'); plt.title('Gompertz survival curve'); plt.show()
print('mu_60, mu_80, mu_100 =', [round(B*c**a,4) for a in (60,80,100)])

# Cox-style hazard ratio illustration: smoker beta=0.7
beta = 0.7; print('Hazard ratio smoker vs non-smoker =', round(np.exp(beta),2))
H0 = 0.105  # baseline 1-yr cumulative hazard (survival 0.90)
print('Non-smoker 1yr death prob:', round(1-np.exp(-H0),3),
      '| Smoker:', round(1-np.exp(-H0*np.exp(beta)),3))
print('Full Cox fitting: use lifelines CoxPHFitter in Python, survival::coxph in R (see R script).')

# ## Topic 5 — Machine learning: validation, trees, boosting, PCA, k-means

# Claim severity prediction: compare GLM-style ridge, tree, forest, boosting with CV
from sklearn.model_selection import cross_val_score, train_test_split
from sklearn.ensemble import RandomForestRegressor, HistGradientBoostingRegressor
from sklearn.tree import DecisionTreeRegressor
from sklearn.linear_model import Ridge
from sklearn.preprocessing import StandardScaler
from sklearn.pipeline import make_pipeline
n=4000
X = pd.DataFrame({'tiv': rng.lognormal(12,0.8,n), 'age': rng.integers(1,60,n),
                  'coast_km': rng.exponential(30,n), 'wood': rng.binomial(1,0.4,n)})
y = (0.02*X.tiv*np.exp(-X.coast_km/25)*(1+0.8*X.wood)*(1+X.age/100)
     * rng.lognormal(0,0.7,n))   # true damage with noise
Xtr,Xte,ytr,yte = train_test_split(X,y,test_size=0.25,random_state=1)
for name, m in [('Ridge', make_pipeline(StandardScaler(), Ridge())),
                ('Tree depth4', DecisionTreeRegressor(max_depth=4, random_state=1)),
                ('Random forest', RandomForestRegressor(300, random_state=1, n_jobs=-1)),
                ('Gradient boosting', HistGradientBoostingRegressor(random_state=1))]:
    cv = cross_val_score(m, Xtr, ytr, cv=5, scoring='neg_root_mean_squared_error')
    m.fit(Xtr,ytr); pred=m.predict(Xte)
    print(f'{name:18s} CV RMSE {-cv.mean():,.0f} | test RMSE {np.sqrt(np.mean((yte-pred)**2)):,.0f} | test mean pred/actual {pred.mean()/yte.mean():.3f}')
print('Check calibration (pred/actual ~1) as well as RMSE: pricing needs both.')

# PCA + k-means on location risk features (segmentation of exposure)
from sklearn.decomposition import PCA
from sklearn.cluster import KMeans
Z = StandardScaler().fit_transform(X.assign(log_tiv=np.log(X.tiv)).drop(columns='tiv'))
pca = PCA().fit(Z)
print('PCA variance explained:', np.round(pca.explained_variance_ratio_,3))
km = KMeans(n_clusters=3, n_init=10, random_state=1).fit(Z)
print('Cluster sizes:', np.bincount(km.labels_))
print(pd.DataFrame(X).assign(cluster=km.labels_).groupby('cluster').mean(numeric_only=True).round(2).to_string())
print('Interpret clusters (e.g. coastal wooden high-TIV = highest risk segment) before using in pricing.')

# ## Exercises (try yourself)
# 1. Re-run compound model with Pareto severity: how do AAL/PML change vs lognormal?
# 2. Price layer 100 xs 50 for Pareto(1.8, 40) event loss; find ROL at premium 8.
# 3. Fit ARIMA to simulated AR(1) and check phi recovery; inspect residual ACF.
# 4. Extend Markov chain to 3 states (Full/Partial/None discount); find stationary distribution.
# 5. Simulate censored survival data; plot KM vs true survival.
# 6. Tune gradient boosting depth/learning rate by CV; check calibration by decile.
# 
# **Remember:** theory (PDF) + Python (here) + R (CS2_R_Script.R, Paper B style) together = complete CS2. Explain each result in simple words, as you would to a client.

