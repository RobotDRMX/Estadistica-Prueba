"""Genera los gráficos de región crítica del taller con Python (scipy + matplotlib).
Los resultados mostrados en cada imagen se calculan aquí, no están escritos a mano."""
import math, os
import numpy as np
from scipy import stats
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

OUT = os.path.dirname(os.path.abspath(__file__))


# Estilo Statgraphics (imagen de referencia): fondo blanco, marco negro, curva azul,
# cola sombreada azul claro con linea roja en el punto critico, textos en negrita.
AZUL, ROJO, NEGRO, RELLENO = "#0000FF", "#FF0000", "black", "#9DB2E8"
plt.rcParams["font.family"] = ["DejaVu Sans"]


def c(v, d=4):
    return f"{v:.{d}f}".replace(".", ",")


def grafico(nombre, titulo, dist, stat, crit, cola, pvalor, decision, extra, xlim):
    fig, ax = plt.subplots(figsize=(8, 6), dpi=200, facecolor="white")
    x = np.linspace(*xlim, 800)
    y = dist.pdf(x)
    mascara = (x >= crit) | (x <= -crit) if cola == "dos" else (x >= crit)
    ax.fill_between(x, y, where=mascara, color=RELLENO, lw=0)
    ax.plot(x, y, color=AZUL, lw=1.4)
    for k in ([crit, -crit] if cola == "dos" else [crit]):
        ax.axvline(k, color=ROJO, lw=1.2)
    ax.axvline(stat, color=NEGRO, ls="--", lw=1.4)
    ax.margins(x=0.02)
    ax.set_ylim(-0.03 * y.max(), y.max() * 1.15)
    for sp in ax.spines.values():
        sp.set_color(NEGRO)
        sp.set_linewidth(1.0)
    ax.tick_params(direction="in", labelsize=11, top=True, right=True)
    plt.setp(ax.get_yticklabels(), rotation=90, va="center")
    ax.set_yticks([t for t in ax.get_yticks() if t >= 0])
    ax.set_title(titulo, fontsize=13, fontweight="bold", pad=14)
    ax.set_xlabel(f"Estadístico = {c(stat)}   |   Punto crítico = " +
                  (f"±{c(crit)}" if cola == "dos" else c(crit)), fontsize=11, fontweight="bold", labelpad=8)
    ax.set_ylabel("densidad", fontsize=11, fontweight="bold", labelpad=10)
    resumen = "\n".join([extra, f"Valor p = {c(pvalor, 6)}", decision])
    ax.text(0.98, 0.97, resumen, transform=ax.transAxes, ha="right", va="top", fontsize=9.5,
            fontweight="bold", linespacing=1.4)
    fig.tight_layout()
    fig.savefig(os.path.join(OUT, nombre), facecolor="white")
    plt.close(fig)


def dec(p, a):
    return "Rechazar Ho" if p < a else "No rechazar Ho"


# Ejercicio 1: t de una muestra, bilateral, mu0 = 14, alfa = 0.05
x1 = [16.1, 14.4, 12.9, 13.7, 14.9, 14.6, 12.5, 15.3]
r = stats.ttest_1samp(x1, 14)
n = len(x1)
grafico("statgraphics_ejercicio1.png", f"Ejercicio 1 - gl = {n-1}, dos colas, α = 0,05",
        stats.t(n - 1), r.statistic, stats.t.ppf(1 - .05 / 2, n - 1), "dos", r.pvalue, dec(r.pvalue, .05),
        f"media = {np.mean(x1):.4f}  s = {np.std(x1, ddof=1):.4f}", (-5, 5))

# Ejercicio 2: diferencia de proporciones, bilateral, alfa = 0.10
x, m = np.array([17, 23]), np.array([50, 50])
po = x.sum() / m.sum()
z = (x[0] / m[0] - x[1] / m[1]) / math.sqrt(po * (1 - po) * (1 / m[0] + 1 / m[1]))
p = 2 * (1 - stats.norm.cdf(abs(z)))
grafico("statgraphics_ejercicio2.png", "Ejercicio 2 - Normal estándar, dos colas, α = 0,10", stats.norm, z,
        stats.norm.ppf(1 - .10 / 2), "dos", p, dec(p, .10),
        f"p1 = {x[0]/m[0]:.2f}  p2 = {x[1]/m[1]:.2f}  p0 = {po:.2f}", (-4, 4))

# Ejercicio 3: dos medias, varianzas iguales, cola derecha, alfa = 0.10
n1, m1, s1, n2, m2, s2 = 10, 9.254, 2.107, 10, 8.167, 1.681
r3 = stats.ttest_ind_from_stats(m1, s1, n1, m2, s2, n2, equal_var=True, alternative="greater")
v = n1 + n2 - 2
grafico("statgraphics_ejercicio3.png", f"Ejercicio 3 - t de Student (gl = {v}), cola derecha, α = 0,10",
        stats.t(v), r3.statistic, stats.t.ppf(1 - .10, v), "der", r3.pvalue, dec(r3.pvalue, .10),
        f"gl = {v}", (-4.5, 4.5))

# Ejercicio 4: correlación, Ho: rho <= 0, cola derecha, alfa = 0.05
n4, r4 = 30, 0.81
z4 = math.sqrt(n4 - 3) / 2 * math.log((1 + r4) / (1 - r4))
p4 = 1 - stats.norm.cdf(z4)
grafico("statgraphics_ejercicio4.png", "Ejercicio 4 - Normal estándar, cola derecha, α = 0,05", stats.norm, z4,
        stats.norm.ppf(.95), "der", p4, dec(p4, .05), f"n = {n4}  r = {r4}", (-4, 7))
print("ok")
