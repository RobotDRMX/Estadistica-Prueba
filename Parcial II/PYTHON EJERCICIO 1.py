import math
import numpy as np
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from scipy import stats

# =====================================================
# PASO 1. DATOS
# =====================================================

n1 = 15
x1 = 3.84
s1 = 3.07

n2 = 12
x2 = 1.49
s2 = 0.80

confianza = 0.90
alpha = 1 - confianza
alpha_medio = alpha / 2

print("=" * 60)
print("EJERCICIO 1 - IC DIFERENCIA DE MEDIAS (varianzas DIFERENTES, Welch)")
print("=" * 60)
print("PASO 1. DATOS")
print("=" * 60)
print("Estacion 1: n1 =", n1, " x̄1 =", x1, " s1 =", s1)
print("Estacion 2: n2 =", n2, " x̄2 =", x2, " s2 =", s2)
print("Nivel de confianza =", confianza)
print("α =", alpha)
print("α/2 =", alpha_medio)

# =====================================================
# PASO 2. FORMULA DEL INTERVALO
# =====================================================

print("\n" + "=" * 60)
print("PASO 2. FORMULA DEL INTERVALO")
print("=" * 60)
print("(x̄1 - x̄2) ± tα/2,v * √[s1²/n1 + s2²/n2]")
print("v = (s1²/n1 + s2²/n2)² / [(s1²/n1)²/(n1-1) + (s2²/n2)²/(n2-1)]  (Welch-Satterthwaite)")

# =====================================================
# PASO 3. CALCULO DE v Y tα/2, Y GRAFICA
# =====================================================

a = s1**2 / n1
b = s2**2 / n2

v = (a + b)**2 / ((a**2 / (n1 - 1)) + (b**2 / (n2 - 1)))
v_redondeado = round(v)

t = stats.t.ppf(1 - alpha_medio, v_redondeado)

print("\n" + "=" * 60)
print("PASO 3. CALCULO DE v Y tα/2")
print("=" * 60)
print("v (sin redondear) =", round(v, 5))
print("v (redondeado) =", v_redondeado)
print("tα/2,v =", round(t, 5))

x = np.linspace(-4, 4, 1000)
y = stats.t.pdf(x, v_redondeado)

plt.figure(figsize=(10, 6))
plt.plot(x, y, color="blue", linewidth=3)

x_central = np.linspace(-t, t, 500)
y_central = stats.t.pdf(x_central, v_redondeado)
plt.fill_between(x_central, y_central, color="lightblue", alpha=0.8,
                  label=f"{int(confianza*100)}% de confianza")

plt.axvline(-t, color="red", linestyle="--", linewidth=2)
plt.axvline(t, color="red", linestyle="--", linewidth=2)
plt.text(-t, 0.02, f"-{t:.4f}", color="red", ha="right")
plt.text(t, 0.02, f"{t:.4f}", color="red", ha="left")

plt.title(f"Ejercicio 1 - Distribución t-Student (v = {v_redondeado})")
plt.xlabel("Valores t")
plt.ylabel("Densidad")
plt.grid(True)
plt.legend()
plt.savefig("resultados_ejercicio_1.png", dpi=150, bbox_inches="tight")
print("\nGrafica guardada en: resultados_ejercicio_1.png")

# =====================================================
# PASO 4. CALCULO DEL INTERVALO
# =====================================================

diferencia = x1 - x2
error_estandar = math.sqrt(a + b)
margen_error = t * error_estandar

LI = diferencia - margen_error
LS = diferencia + margen_error

print("\n" + "=" * 60)
print("PASO 4. INTERVALO DE CONFIANZA")
print("=" * 60)
print("x̄1 - x̄2 =", round(diferencia, 5))
print("Error estándar =", round(error_estandar, 5))
print("Margen de error =", round(margen_error, 5))
print("\nIntervalo de confianza:")
print(round(LI, 5), "< μ1 - μ2 <", round(LS, 5))

# =====================================================
# PASO 5. CONCLUSION
# =====================================================

print("\n" + "=" * 60)
print("PASO 5. CONCLUSION")
print("=" * 60)
print(f"Con un {int(confianza*100)}% de confianza, la diferencia en el contenido promedio "
      f"de sustancia entre las dos estaciones esta entre {LI:.2f} y {LS:.2f} mg/L.")

if LI <= 0 <= LS:
    print("Como el cero pertenece al intervalo, no hay diferencia significativa.")
else:
    print("Como el cero no pertenece al intervalo, si hay diferencia significativa.")
