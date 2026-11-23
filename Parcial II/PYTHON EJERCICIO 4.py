import math
import numpy as np
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from statistics import NormalDist

# =====================================================
# PASO 1. DATOS
# =====================================================

n1 = 1000
sin_habito_A = 726
x1 = n1 - sin_habito_A  # con habito, colegio A
p1_hat = x1 / n1

n2 = 760
x2 = 240  # con habito, colegio B
p2_hat = x2 / n2

confianza = 0.94
alpha = 1 - confianza
alpha_medio = alpha / 2

print("=" * 60)
print("EJERCICIO 4 (Parcial II) - IC PARA LA DIFERENCIA DE DOS PROPORCIONES")
print("=" * 60)
print("PASO 1. DATOS")
print("=" * 60)
print("Colegio A: n1 =", n1, " x1 (con habito) =", x1, " p1̂ =", round(p1_hat, 5))
print("Colegio B: n2 =", n2, " x2 (con habito) =", x2, " p2̂ =", round(p2_hat, 5))
print("Nivel de confianza =", confianza)
print("α =", alpha)
print("α/2 =", alpha_medio)

# =====================================================
# PASO 2. FORMULA DEL INTERVALO
# =====================================================

print("\n" + "=" * 60)
print("PASO 2. FORMULA DEL INTERVALO")
print("=" * 60)
print("(p1̂ - p2̂) ± Zα/2 * √[p1̂(1-p1̂)/n1 + p2̂(1-p2̂)/n2]")

# =====================================================
# PASO 3. CALCULO DE Zα/2 Y GRAFICA
# =====================================================

z = NormalDist().inv_cdf(1 - alpha_medio)

print("\n" + "=" * 60)
print("PASO 3. CALCULO DE Zα/2")
print("=" * 60)
print("Zα/2 =", round(z, 5))

xg = np.linspace(-4, 4, 1000)
yg = (1 / np.sqrt(2 * np.pi)) * np.exp(-(xg**2) / 2)

plt.figure(figsize=(10, 6))
plt.plot(xg, yg, color="blue", linewidth=3)

x_central = np.linspace(-z, z, 500)
y_central = (1 / np.sqrt(2 * np.pi)) * np.exp(-(x_central**2) / 2)
plt.fill_between(x_central, y_central, color="lightblue", alpha=0.8,
                  label=f"{int(confianza*100)}% de confianza")

plt.axvline(-z, color="red", linestyle="--", linewidth=2)
plt.axvline(z, color="red", linestyle="--", linewidth=2)
plt.text(-z, 0.02, f"-{z:.4f}", color="red", ha="right")
plt.text(z, 0.02, f"{z:.4f}", color="red", ha="left")

plt.title("Ejercicio 4 - Distribución Normal Estándar")
plt.xlabel("Valores Z")
plt.ylabel("Densidad")
plt.grid(True)
plt.legend()
plt.savefig("resultados_ejercicio_4.png", dpi=150, bbox_inches="tight")
print("\nGrafica guardada en: resultados_ejercicio_4.png")

# =====================================================
# PASO 4. CALCULO DEL INTERVALO
# =====================================================

diferencia = p1_hat - p2_hat
error_estandar = math.sqrt((p1_hat * (1 - p1_hat) / n1) + (p2_hat * (1 - p2_hat) / n2))
margen_error = z * error_estandar

LI = diferencia - margen_error
LS = diferencia + margen_error

print("\n" + "=" * 60)
print("PASO 4. INTERVALO DE CONFIANZA")
print("=" * 60)
print("p1̂ - p2̂ =", round(diferencia, 5))
print("Error estándar =", round(error_estandar, 5))
print("Margen de error =", round(margen_error, 5))
print("\nIntervalo de confianza:")
print(round(LI, 5), "< p1 - p2 <", round(LS, 5))

# =====================================================
# PASO 5. CONCLUSION
# =====================================================

print("\n" + "=" * 60)
print("PASO 5. CONCLUSION")
print("=" * 60)
print(f"Con un {int(confianza*100)}% de confianza, la diferencia entre las proporciones "
      f"(colegio A - colegio B) esta entre {LI*100:.2f}% y {LS*100:.2f}%.")

if LI <= 0 <= LS:
    print("Como el cero pertenece al intervalo, no hay diferencia significativa.")
else:
    print("Como el cero no pertenece al intervalo, si hay diferencia significativa.")
