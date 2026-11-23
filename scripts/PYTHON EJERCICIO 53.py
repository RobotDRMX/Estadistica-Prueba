import math
import numpy as np
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from statistics import NormalDist

# =====================================================
# PASO 1. DATOS
# =====================================================

x = 74
n = 140
p_hat = x / n

confianza = 0.90
alpha = 1 - confianza
alpha_medio = alpha / 2

print("=" * 60)
print("EJERCICIO 53 - IC PARA UNA PROPORCION")
print("=" * 60)
print("PASO 1. DATOS")
print("=" * 60)
print("x (estratos altos) =", x)
print("n =", n)
print("p̂ =", round(p_hat, 5))
print("Nivel de confianza =", confianza)
print("α =", alpha)
print("α/2 =", alpha_medio)

# =====================================================
# PASO 2. FORMULA DEL INTERVALO
# =====================================================

print("\n" + "=" * 60)
print("PASO 2. FORMULA DEL INTERVALO")
print("=" * 60)
print("p̂ ± Zα/2 * √[p̂(1-p̂)/n]")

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

plt.title("Ejercicio 53 - Distribución Normal Estándar")
plt.xlabel("Valores Z")
plt.ylabel("Densidad")
plt.grid(True)
plt.legend()
plt.savefig("resultados_ejercicio_53.png", dpi=150, bbox_inches="tight")
print("\nGrafica guardada en: resultados_ejercicio_53.png")

# =====================================================
# PASO 4. CALCULO DEL INTERVALO
# =====================================================

error_estandar = math.sqrt(p_hat * (1 - p_hat) / n)
margen_error = z * error_estandar

LI = p_hat - margen_error
LS = p_hat + margen_error

print("\n" + "=" * 60)
print("PASO 4. INTERVALO DE CONFIANZA")
print("=" * 60)
print("Error estándar =", round(error_estandar, 5))
print("Margen de error =", round(margen_error, 5))
print("\nIntervalo de confianza:")
print(round(LI, 5), "< p <", round(LS, 5))

# =====================================================
# PASO 5. CONCLUSION
# =====================================================

print("\n" + "=" * 60)
print("PASO 5. CONCLUSION")
print("=" * 60)
print(f"Con un {int(confianza*100)}% de confianza, la proporcion poblacional de estudiantes "
      f"de estratos altos esta entre {LI*100:.1f}% y {LS*100:.1f}%.")
