# =====================================================================
# CS2 Actuarial Science - Risk Modelling and Survival Analysis (R)
# For Amit Dey. Same analyses as CS2_Python_Notebook.ipynb, in R because
# CS2 Paper B is examined in R. Run section by section in RStudio.
# Packages: MASS, survival (usually pre-installed); optional: actuar,
# copula, evd, forecast, randomForest, rpart. Install once if needed:
# install.packages(c("MASS","survival","actuar","copula","evd",
#                    "forecast","randomForest","rpart"))
# NOTE: written in standard R; test each section in your RStudio.
# =====================================================================
set.seed(42)

# ---- 1.1 Loss distributions -----------------------------------------
x <- seq(0.1, 800, length.out = 800)
plot(x, dexp(x, rate = 1/100), type = "l", xlim = c(0, 800),
     xlab = "Claim size $000", ylab = "Density",
     main = "Same mean 100, different tails")
lines(x, dgamma(x, shape = 2, scale = 50), col = "blue")
mu <- log(100) - 0.5
lines(x, dlnorm(x, meanlog = mu, sdlog = 1), col = "red")
lines(x, 2.5 * 150^2.5 / (150 + x)^3.5, col = "darkgreen")  # Pareto(2.5,150)
legend("topright", c("Exponential","Gamma","Lognormal","Pareto"),
       col = c("black","blue","red","darkgreen"), lty = 1)
cat("P(claim>400) Exponential:", exp(-4), " Pareto:", (150/550)^2.5, "\n")
qexp(0.99, rate = 1/100); qlnorm(0.99, mu, 1)   # 99th percentiles

# ---- 1.2 Fitting: MoM and MLE ---------------------------------------
claims <- rlnorm(5000, meanlog = 4, sdlog = 1)          # true mu=4 sigma=1
xbar <- mean(claims); s2 <- var(claims)
sig2_mom <- log(1 + s2/xbar^2); mu_mom <- log(xbar) - sig2_mom/2
cat("MoM mu", mu_mom, "sigma", sqrt(sig2_mom),
    "| MLE mu", mean(log(claims)), "sigma", sd(log(claims)), "\n")
library(MASS)
fit_g <- fitdistr(claims, "gamma"); fit_l <- fitdistr(claims, "lognormal")
aic <- function(fit) 2*length(fit$estimate) - 2*fit$loglik
cat("AIC gamma", aic(fit_g), " lognormal", aic(fit_l), "\n")  # smaller = better
qqplot(qlnorm(ppoints(500), mean(log(claims)), sd(log(claims))),
       quantile(claims, ppoints(500)), xlab = "Fitted", ylab = "Data",
       main = "Lognormal QQ plot"); abline(0, 1, col = "red")

# ---- 1.3 Deductibles and limits -------------------------------------
d <- 50
cat("P(payment)", exp(-d/100), "E per loss", 100*exp(-d/100),
    "E per payment 100 (memoryless)\n")
sim <- rexp(200000, rate = 1/100); pay <- pmax(sim - d, 0)
cat("Simulation E per loss", mean(pay), "per payment", mean(pay[pay > 0]), "\n")
for (dd in c(0, 50, 100, 200))
  cat("Pareto mean excess over", dd, ":", (150 + dd)/1.5, "\n")

# ---- 1.4 Reinsurance layer 30 xs 10, Pareto(2,20) -------------------
S <- function(x) (20/(20 + x))^2
cat("Expected layer loss $m:", integrate(S, 10, 40)$value,
    "P(hit)", S(10), "P(exhaust)", S(40), "\n")
events <- 20 * ((1 - runif(100000))^(-1/2) - 1)         # Pareto(2,20)
layer <- function(x, R, L) pmin(pmax(x - R, 0), L)
cat("Mean retained 0-10:", mean(pmin(events, 10)),
    "30xs10:", mean(layer(events, 10, 30)),
    "60xs40:", mean(layer(events, 40, 60)),
    "above100:", mean(pmax(events - 100, 0)), "\n")

# ---- 1.5 Inflation leverage -----------------------------------------
for (infl in c(0, .05, .10, .20)) {
  m <- 100 * (1 + infl); cat("Inflation", infl, "E[payment]", m*exp(-50/m), "\n")
}

# ---- 1.6 Compound Poisson-lognormal (CAT YLT in miniature) ----------
lam <- 20; sig2 <- log(1 + (80/50)^2); mu_s <- log(50) - sig2/2
years <- 50000; N <- rpois(years, lam)
Sagg <- sapply(N, function(n) if (n == 0) 0 else sum(rlnorm(n, mu_s, sqrt(sig2))))
cat("AAL simulated", mean(Sagg), "theory", lam*50,
    "| SD", sd(Sagg), "theory", sqrt(lam*(80^2 + 50^2)), "\n")
for (rp in c(10, 50, 100, 250))
  cat("1-in-", rp, "PML", quantile(Sagg, 1 - 1/rp), "\n", sep = "")
hist(Sagg, breaks = 60, xlab = "Annual aggregate loss $000",
     main = "YLT compound Poisson-lognormal"); abline(v = mean(Sagg), col = "red")
# Panjer recursion (discretised severity, span 10)
# f[j+1] = P(j*span <= claim < (j+1)*span): bucket j counts as j units.
lam2 <- 5; span <- 10; J <- 300
edges <- (0:(J+1)) * span
f <- diff(plnorm(edges, mu_s, sqrt(sig2))); f <- f/sum(f)
g <- numeric(J+1); g[1] <- exp(-lam2 * (1 - f[1]))   # g[1] = P(S = 0 units)
for (s in 1:J) {
  j <- 1:s
  g[s+1] <- sum(lam2 * j/s * f[j+1] * g[s-j+1])
}
cat("Panjer P(S=0 units)", g[1], "(above exp(-5) =", exp(-5),
    "as claims below one span count as 0) sum g (should be ~1)", sum(g), "\n")
barplot(g, names.arg = (0:J)*span, xlab = "Aggregate $000",
        main = "Panjer aggregate distribution")

# ---- 1.7 Copulas -----------------------------------------------------
# Gaussian copula by hand (or library(copula): normalCopula / tCopula)
joint_exceed <- function(rho, n = 200000) {
  z1 <- rnorm(n); z2 <- rho*z1 + sqrt(1 - rho^2)*rnorm(n)
  loss <- -100 * log(1 - pnorm(cbind(z1, z2)))   # Exp(100) marginals
  mean(loss[,1] > 460.5 & loss[,2] > 460.5)     # both above 99th pct
}
for (rho in c(0, .3, .6, .9))
  cat("rho", rho, "P(both > 99th pct)", joint_exceed(rho), "\n")
# With copula package: t copula has tail dependence, Gaussian does not:
# library(copula); u <- rCopula(10000, tCopula(0.6, df = 4))

# ---- 1.8 EVT, VaR, TVaR ---------------------------------------------
alpha <- 2.5; lam_p <- 150
for (T in c(10, 50, 100, 250, 500)) {
  q <- 1 - 1/T; var <- lam_p * ((1 - q)^(-1/alpha) - 1)
  cat("1-in-", T, " VaR/PML $", round(var), "m TVaR $",
      round(var + (lam_p + var)/(alpha - 1)), "m\n", sep = "")
}
# GPD peaks-over-threshold (evd package): fpot(data, threshold)
# library(evd); data <- 150*((1-runif(20000))^(-1/2.5)-1)
# fit <- fpot(data, quantile(data, .95)); print(fit)  # xi approx 0.4

# ---- 2 Time series ---------------------------------------------------
n <- 300; e <- rnorm(n); ar <- numeric(n)
for (t in 2:n) ar[t] <- 0.7*ar[t-1] + e[t]
acf(ar, main = "AR(1) ACF: geometric decay"); pacf(ar, main = "AR(1) PACF: cuts after lag 1")
# Monthly claims with trend + seasonality: SARIMA forecast
tt <- 0:71
counts <- 100 + 0.4*tt + 15*sin(2*pi*tt/12) + rnorm(72, 0, 6)
fit <- arima(counts, order = c(1,1,1),
             seasonal = list(order = c(1,0,0), period = 12))
print(fit); print(predict(fit, n.ahead = 12)$pred)
# library(forecast); auto.arima(counts, seasonal = TRUE)  # automatic order choice
# Box.test(residuals(fit), lag = 20, type = "Ljung-Box")   # residual check

# ---- 3 Stochastic processes -----------------------------------------
cat("P(no hurricane)", exp(-0.4), "P(at least 2)", 1 - exp(-0.4)*1.4, "\n")
waits <- rexp(10000, rate = 0.4); cat("Mean wait", mean(waits), "yrs\n")
P <- matrix(c(.9,.1,.5,.5), nrow = 2, byrow = TRUE)   # no-claims discount
print(P %*% P)                                        # 2-step transitions
ev <- eigen(t(P)); pi <- Re(ev$vectors[, which.min(abs(ev$values - 1))])
cat("Stationary [Full, Reduced]:", pi/sum(pi), "\n")
# Jump process healthy/sick/dead: P(t) = expm(Qt)
# library(expm); Q <- matrix(c(-.04,.03,.01, .6,-.65,.05, 0,0,0), 3, byrow=TRUE)
# expm(Q*10)[1, ]   # occupation probabilities after 10 years

# ---- 4 Survival models ----------------------------------------------
library(survival)
times  <- c(2,3,5,5,7,9,9,12,15,20)
events <- c(1,0,1,1,0,1,0,1,0,1)                     # 1 death, 0 censored
km <- survfit(Surv(times, events) ~ 1); print(summary(km))
plot(km, xlab = "Time", ylab = "Survival", main = "Kaplan-Meier")
# Cox proportional hazards on lung dataset (built into survival)
cox <- coxph(Surv(time, status) ~ age + sex, data = lung)
print(summary(cox))                                   # exp(coef) = hazard ratio
cox.zph(cox)                                          # test proportionality
# Gompertz survival from age 60
ages <- 60:100; mu_x <- 0.00003 * 1.10^ages
plot(ages, exp(-cumsum(mu_x)), type = "l", xlab = "Age",
     ylab = "Survival from 60", main = "Gompertz survival")

# ---- 5 Machine learning ---------------------------------------------
# Claim severity: tree vs random forest, train/test split + calibration
n <- 4000
dat <- data.frame(tiv = rlnorm(n, 12, 0.8), age = sample(1:60, n, TRUE),
                  coast_km = rexp(n, 1/30), wood = rbinom(n, 1, 0.4))
dat$y <- 0.02*dat$tiv*exp(-dat$coast_km/25)*(1 + 0.8*dat$wood)*
         (1 + dat$age/100)*rlnorm(n, 0, 0.7)
idx <- sample(n, 0.75*n); train <- dat[idx, ]; test <- dat[-idx, ]
library(rpart)
tree <- rpart(y ~ ., data = train, control = rpart.control(maxdepth = 4))
pred_t <- predict(tree, test)
cat("Tree test RMSE", sqrt(mean((test$y - pred_t)^2)), "\n")
# library(randomForest)
# rf <- randomForest(y ~ ., data = train, ntree = 300)
# pred_rf <- predict(rf, test)
# cat("Forest test RMSE", sqrt(mean((test$y - pred_rf)^2)),
#     "calibration pred/actual", mean(pred_rf)/mean(test$y), "\n")
# PCA + k-means segmentation (scale first!)
Z <- scale(dat[, c("age","coast_km","wood")])
print(summary(prcomp(Z)))                             # variance explained
km <- kmeans(Z, centers = 3, nstart = 10); print(km$size)
print(aggregate(dat, by = list(cluster = km$cluster), mean))

cat("\nDone. Compare every R result with the Python notebook.\n")
