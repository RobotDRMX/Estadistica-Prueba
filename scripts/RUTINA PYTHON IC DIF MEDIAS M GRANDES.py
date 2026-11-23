import math
import numpy as np
import matplotlib.pyplot as plt
from statistics import NormalDist

# =====================================================
# PASO 1. DATOS
# =====================================================

n1 = 321
x1 = 3.01
s1 = 1.09

n2 = 94
x2 = 2.88
s2 = 1.01

confianza = 0.95

alpha = 1 - confianza
alpha_medio = alpha / 2

print("=" * 60)
print("PASO 1. DATOS")
print("=" * 60)

print("Muestra 1 (Fumadores)")
print("n1 =", n1)
print("x̄1 =", x1)
print("s1 =", s1)

print("\nMuestra 2 (No fumadores)")
print("n2 =", n2)
print("x̄2 =", x2)
print("s2 =", s2)

print("\nNivel de confianza =", confianza)
print("α =", alpha)
print("α/2 =", alpha_medio)

# =====================================================
# PASO 2. FORMULA DEL INTERVALO
# =====================================================

print("\n" + "=" * 60)
print("PASO 2. FORMULA DEL INTERVALO")
print("=" * 60)

print("(x̄1 - x̄2) ± Zα/2 * √[(s1²/n1) + (s2²/n2)]")

# =====================================================
# PASO 3. CALCULO DE Zα/2 Y GRAFICA
# =====================================================

z = NormalDist().inv_cdf(1 - alpha_medio)

print("\n" + "=" * 60)
print("PASO 3. CALCULO DE Zα/2")
print("=" * 60)

print("Zα/2 =", round(z, 5))

# Distribución Normal Estándar

x = np.linspace(-4, 4, 1000)
y = (1 / np.sqrt(2 * np.pi)) * np.exp(-(x**2) / 2)

plt.figure(figsize=(10, 6))

plt.plot(x, y, color="blue", linewidth=3)

# Región central del 95%

x_central = np.linspace(-z, z, 500)
y_central = (1 / np.sqrt(2 * np.pi)) * np.exp(-(x_central**2) / 2)

plt.fill_between(
    x_central,
    y_central,
    color="lightblue",
    alpha=0.8,
    label="95% de confianza"
)

# Valores críticos

plt.axvline(-z, color="red", linestyle="--", linewidth=2)
plt.axvline(z, color="red", linestyle="--", linewidth=2)

plt.text(-z, 0.05, f"-{z:.4f}",
         color="red",
         ha="right")

plt.text(z, 0.05, f"{z:.4f}",
         color="red",
         ha="left")

plt.text(-2.8, 0.02, "α/2 = 0.025")
plt.text(2.2, 0.02, "α/2 = 0.025")

plt.title("Distribución Normal Estándar")
plt.xlabel("Valores Z")
plt.ylabel("Densidad")
plt.grid(True)
plt.legend()

plt.show()

# =====================================================
# PASO 4. CALCULO DEL INTERVALO
# =====================================================

diferencia = x1 - x2

error_estandar = math.sqrt(
    (s1**2 / n1) +
    (s2**2 / n2)
)

margen_error = z * error_estandar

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

print(f"IC(95%) = ({LI:.5f}, {LS:.5f})")

print("\nRedondeado a dos decimales:")

print(
    f"{LI:.2f} < μ1 - μ2 < {LS:.2f}"
)

if LI <= 0 <= LS:
    print("\nComo el cero pertenece al intervalo de confianza,")
    print("no existe evidencia suficiente para concluir")
    print("que las medias poblacionales sean diferentes.")
else:
    print("\nExiste evidencia de diferencia significativa")
    print("entre las medias poblacionales.")
