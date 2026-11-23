"""Genera los gráficos de región crítica del taller con Python (scipy + matplotlib).
Los resultados mostrados en cada imagen se calculan aquí, no están escritos a mano."""
import math, os
import numpy as np
from scipy import stats
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

OUT = os.path.dirname(os.path.abspath(__file__))


# Estilo Statgraphics Centurion: ventana gris claro, area de trazado blanca con
# rejilla gris, curva azul, region de rechazo roja, estadistico en verde.
SG_AZUL, SG_ROJO, SG_VERDE = "#0000CD", "#FF0000", "#008000"
SG_FONDO, SG_REJILLA = "#F0F0F0", "#C8C8C8"
plt.rcParams["font.family"] = ["Arial", "DejaVu Sans"]


def grafico(nombre, titulo, dist, stat, crit, cola, pvalor, decision, extra, xlim):
    fig, ax = plt.subplots(figsize=(9, 5.2), dpi=130, facecolor=SG_FONDO)
    ax.set_facecolor("white")
    x = np.linspace(*xlim, 800)
    y = dist.pdf(x)
    ax.grid(True, color=SG_REJILLA, lw=0.8)
    ax.set_axisbelow(True)
    for s in ax.spines.values():
        s.set_color("black")
        s.set_linewidth(1)
    ax.plot(x, y, color=SG_AZUL, lw=1.6, label="Distribución", zorder=3)
    mascara = (x >= crit) | (x <= -crit) if cola == "dos" else (x >= crit)
    ax.fill_between(x, y, where=mascara, color=SG_ROJO, alpha=.45, lw=0, zorder=2,
                    label="Región de rechazo")
    crit_txt = f"±{crit:.4f}" if cola == "dos" else f"{crit:.4f}"
    for c in ([crit, -crit] if cola == "dos" else [crit]):
        ax.axvline(c, color=SG_ROJO, ls="--", lw=1, zorder=3)
    ax.axvline(stat, color=SG_VERDE, lw=1.8, label=f"Estadístico = {stat:.4f}", zorder=4)
    ax.set_title(titulo, fontsize=12, fontweight="bold")
    ax.set_xlabel("Estadístico de prueba")
    ax.set_ylabel("Densidad")
    ax.set_xlim(*xlim)
    ax.set_ylim(0, y.max() * 1.08)
    ax.legend(loc="upper left", fontsize=8, frameon=True, facecolor="white", edgecolor="black",
              fancybox=False)
    resumen = (f"{extra}\nPunto crítico = {crit_txt}\nEstadístico = {stat:.4f}\n"
               f"Valor p = {pvalor:.6f}\n{decision}")
    ax.text(0.98, 0.97, resumen, transform=ax.transAxes, ha="right", va="top", fontsize=8.5,
            bbox=dict(fc="#FFFFE1", ec="black", boxstyle="square,pad=0.4"), zorder=5)
    fig.text(0.99, 0.01, "Generado con Python (scipy + matplotlib)", ha="right", fontsize=7, color="#666")
    fig.tight_layout()
    fig.savefig(os.path.join(OUT, nombre), facecolor=SG_FONDO)
    plt.close(fig)


def dec(p, a):
    return "Rechazar Ho" if p < a else "No rechazar Ho"


# Ejercicio 1: t de una muestra, bilateral, mu0 = 14, alfa = 0.05
x1 = [16.1, 14.4, 12.9, 13.7, 14.9, 14.6, 12.5, 15.3]
r = stats.ttest_1samp(x1, 14)
n = len(x1)
grafico("python_ejercicio1.png", f"Ejercicio 1 - t de Student (gl = {n-1}), dos colas, α = 0,05",
        stats.t(n - 1), r.statistic, stats.t.ppf(1 - .05 / 2, n - 1), "dos", r.pvalue, dec(r.pvalue, .05),
        f"media = {np.mean(x1):.4f}  s = {np.std(x1, ddof=1):.4f}", (-5, 5))

# Ejercicio 2: diferencia de proporciones, bilateral, alfa = 0.10
x, m = np.array([17, 23]), np.array([50, 50])
po = x.sum() / m.sum()
z = (x[0] / m[0] - x[1] / m[1]) / math.sqrt(po * (1 - po) * (1 / m[0] + 1 / m[1]))
p = 2 * (1 - stats.norm.cdf(abs(z)))
grafico("python_ejercicio2.png", "Ejercicio 2 - Normal estándar, dos colas, α = 0,10", stats.norm, z,
        stats.norm.ppf(1 - .10 / 2), "dos", p, dec(p, .10),
        f"p1 = {x[0]/m[0]:.2f}  p2 = {x[1]/m[1]:.2f}  p0 = {po:.2f}", (-4, 4))

# Ejercicio 3: dos medias, varianzas iguales, cola derecha, alfa = 0.10
n1, m1, s1, n2, m2, s2 = 10, 9.254, 2.107, 10, 8.167, 1.681
r3 = stats.ttest_ind_from_stats(m1, s1, n1, m2, s2, n2, equal_var=True, alternative="greater")
v = n1 + n2 - 2
grafico("python_ejercicio3.png", f"Ejercicio 3 - t de Student (gl = {v}), cola derecha, α = 0,10",
        stats.t(v), r3.statistic, stats.t.ppf(1 - .10, v), "der", r3.pvalue, dec(r3.pvalue, .10),
        f"gl = {v}", (-4.5, 4.5))

# Ejercicio 4: correlacion, Ho: rho <= 0, cola derecha, alfa = 0.05 (prueba t, Teorema 6.4.8)
n4, r4 = 30, 0.81
t4 = r4 * math.sqrt(n4 - 2) / math.sqrt(1 - r4 ** 2)
p4 = 1 - stats.t.cdf(t4, n4 - 2)
grafico("python_ejercicio4.png", f"Ejercicio 4 - t de Student (gl = {n4-2}), cola derecha, α = 0,05", stats.t(n4 - 2), t4,
        stats.t.ppf(.95, n4 - 2), "der", p4, dec(p4, .05), f"n = {n4}  r = {r4}", (-4, 8.5))
print("ok")
