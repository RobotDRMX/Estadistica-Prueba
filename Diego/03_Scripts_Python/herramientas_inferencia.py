"""Verificación en Python de los temas: correlación poblacional y bondad de ajuste
(general, binomial y normal). Cada función imprime el mismo esquema de las plantillas de Excel:
estadístico, punto crítico, valor p y decisión.

Uso:  python herramientas_inferencia.py     (ejecuta los ejemplos de las plantillas)
"""
import math
import numpy as np
from scipy import stats


def decision(rechaza):
    return "Se rechaza Ho" if rechaza else "No se rechaza Ho"


# ---------------- Correlación poblacional ----------------
def corr_t(n, r, alfa, cola="der"):
    """Ho: rho = 0 (o <=0 / >=0). Estadístico t = r*sqrt(n-2)/sqrt(1-r^2), gl = n-2.
    cola: 'der' (H1: rho>0), 'izq' (H1: rho<0), 'dos' (H1: rho!=0)."""
    gl = n - 2
    t = r * math.sqrt(gl) / math.sqrt(1 - r ** 2)
    if cola == "dos":
        crit, p, rech = stats.t.ppf(1 - alfa / 2, gl), 2 * stats.t.sf(abs(t), gl), abs(t) >= stats.t.ppf(1 - alfa / 2, gl)
    elif cola == "der":
        crit, p = stats.t.ppf(1 - alfa, gl), stats.t.sf(t, gl)
        rech = t >= crit
    else:
        crit, p = -stats.t.ppf(1 - alfa, gl), stats.t.cdf(t, gl)
        rech = t <= crit
    print(f"t = {t:.4f}  gl = {gl}  punto crítico = {crit:.4f}  valor p = {p:.6g}  -> {decision(rech)}")
    return t, crit, p


def corr_fisher(n, r, rho0, alfa, cola="der"):
    """Ho: rho = rho0. Z = sqrt(n-3)/2 * ln[(1+r)(1-rho0)/((1-r)(1+rho0))]  (Excel: LN, SQRT)."""
    z = math.sqrt(n - 3) / 2 * math.log(((1 + r) * (1 - rho0)) / ((1 - r) * (1 + rho0)))
    if cola == "dos":
        crit, p = stats.norm.ppf(1 - alfa / 2), 2 * stats.norm.sf(abs(z))
        rech = abs(z) >= crit
    elif cola == "der":
        crit, p = stats.norm.ppf(1 - alfa), stats.norm.sf(z)
        rech = z >= crit
    else:
        crit, p = -stats.norm.ppf(1 - alfa), stats.norm.cdf(z)
        rech = z <= crit
    print(f"Z = {z:.4f}  punto crítico = {crit:.4f}  valor p = {p:.6g}  -> {decision(rech)}")
    return z, crit, p


# ---------------- Bondad de ajuste (chi-cuadrado) ----------------
def _chi2(obs, esp, alfa, parametros_estimados=0):
    obs, esp = np.asarray(obs, float), np.asarray(esp, float)
    if (esp < 5).any():
        print("AVISO: hay frecuencias esperadas < 5; agrupa clases antes de concluir.")
    x2 = ((obs - esp) ** 2 / esp).sum()
    gl = len(obs) - 1 - parametros_estimados
    crit = stats.chi2.ppf(1 - alfa, gl)  # Excel: =CHISQ.INV.RT(alfa; gl)
    p = stats.chi2.sf(x2, gl)
    print(f"Esperadas = {np.round(esp, 3).tolist()}")
    print(f"X2 = {x2:.4f}  gl = {gl}  X2 crítico = {crit:.4f}  valor p = {p:.6g}  -> {decision(x2 > crit)}")
    return x2, crit, p


def gof_proporciones(obs, props, alfa):
    """Ho: las categorías tienen proporciones dadas (plantilla BONDAD DE AJUSTE)."""
    obs = np.asarray(obs, float)
    return _chi2(obs, obs.sum() * np.asarray(props, float), alfa)


def gof_binomial(freq, m, p, alfa, p_estimado=False):
    """Ho: X ~ Binomial(m, p); freq[i] = frecuencia observada de X = i (Excel: BINOM.DIST(x; m; p; FALSO))."""
    freq = np.asarray(freq, float)
    esp = freq.sum() * stats.binom.pmf(np.arange(len(freq)), m, p)
    return _chi2(freq, esp, alfa, 1 if p_estimado else 0)


def gof_normal(limites, freq, mu, sigma, alfa, parametros_estimados=0):
    """Ho: X ~ Normal(mu, sigma). limites = [L0, L1, ..., Lk] (k clases). Prob = NORM.DIST(LS)-NORM.DIST(LI).
    Si mu y sigma se estimaron de la muestra: parametros_estimados = 2."""
    freq = np.asarray(freq, float)
    prob = np.diff(stats.norm.cdf(limites, mu, sigma))
    return _chi2(freq, freq.sum() * prob, alfa, parametros_estimados)


if __name__ == "__main__":
    print("== Correlación: n=30, r=0.81, Ho: rho<=0 (cola derecha, alfa 0.05)")
    corr_t(30, 0.81, 0.05, "der")
    corr_fisher(30, 0.81, 0.0, 0.05, "der")
    print("\n== Correlación (plantilla 6.4.12): n=20, r=0.733, Ho: rho=0.5, alfa 0.05")
    corr_fisher(20, 0.733, 0.5, 0.05, "der")
    print("\n== Bondad de ajuste (plantilla peces)")
    gof_proporciones([132, 100, 200, 168], [0.2, 0.15, 0.4, 0.25], 0.05)
    print("\n== Binomial m=3, p=0.5 (plantilla caras)")
    gof_binomial([20, 38, 18, 4], 3, 0.5, 0.05)
    print("\n== Normal mu=3.5, sigma=0.7, n=40 (plantilla edades); clases agrupadas como en la plantilla")
    lim = [1.45 + 0.5 * i for i in range(8)]
    obs = [2, 1, 4, 15, 10, 5, 3]
    prob = np.diff(stats.norm.cdf(lim, 3.5, 0.7))
    esp = 40 * prob
    o = [sum(obs[0:3]), obs[3], obs[4], sum(obs[5:7])]
    e = [esp[0:3].sum(), esp[3], esp[4], esp[5:7].sum()]
    _chi2(o, e, 0.05)
