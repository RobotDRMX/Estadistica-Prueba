import math
import numpy as np
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from scipy import stats

# =====================================================
# PASO 1. DATOS
# =====================================================

datos = [1.014, 1.009, 1.041, 0.962, 1.058, 1.024, 1.019, 1.020, 1.002, 0.958]

n = len(datos)
x_barra = np.mean(datos)
s = np.std(datos, ddof=1)

confianza = 0.92
alpha = 1 - confianza
alpha_medio = alpha / 2
gl = n - 1

print("=" * 60)
print("EJERCICIO 3 (Parcial II) - IC PARA LA MEDIA (poblacion normal, n < 30)")
print("=" * 60)
print("PASO 1. DATOS")
print("=" * 60)

print("Datos (diametros, cm):", datos)
print("n =", n)
print("x̄ =", round(x_barra, 5))
print("s =", round(s, 5))
print("Nivel de confianza =", confianza)
print("α =", alpha)
print("α/2 =", alpha_medio)
print("grados de libertad =", gl)

# =====================================================
# PASO 2. FORMULA DEL INTERVALO
# =====================================================

print("\n" + "=" * 60)
print("PASO 2. FORMULA DEL INTERVALO")
print("=" * 60)
print("x̄ ± tα/2,gl * s/√n")

# =====================================================
# PASO 3. CALCULO DE tα/2 Y GRAFICA
# =====================================================

t = stats.t.ppf(1 - alpha_medio, gl)

print("\n" + "=" * 60)
print("PASO 3. CALCULO DE tα/2")
print("=" * 60)
print("tα/2,gl =", round(t, 5))

x = np.linspace(-4.5, 4.5, 1000)
y = stats.t.pdf(x, gl)

plt.figure(figsize=(10, 6))
plt.plot(x, y, color="blue", linewidth=3)

x_central = np.linspace(-t, t, 500)
y_central = stats.t.pdf(x_central, gl)
plt.fill_between(x_central, y_central, color="lightblue", alpha=0.8,
                  label=f"{int(confianza*100)}% de confianza")

plt.axvline(-t, color="red", linestyle="--", linewidth=2)
plt.axvline(t, color="red", linestyle="--", linewidth=2)
plt.text(-t, 0.02, f"-{t:.4f}", color="red", ha="right")
plt.text(t, 0.02, f"{t:.4f}", color="red", ha="left")

plt.title(f"Ejercicio 3 - Distribución t-Student (gl = {gl})")
plt.xlabel("Valores t")
plt.ylabel("Densidad")
plt.grid(True)
plt.legend()
plt.savefig("resultados_ejercicio_3.png", dpi=150, bbox_inches="tight")
print("\nGrafica guardada en: resultados_ejercicio_3.png")

# =====================================================
# PASO 4. CALCULO DEL INTERVALO
# =====================================================

error_estandar = s / math.sqrt(n)
margen_error = t * error_estandar

LI = x_barra - margen_error
LS = x_barra + margen_error

print("\n" + "=" * 60)
print("PASO 4. INTERVALO DE CONFIANZA")
print("=" * 60)
print("Error estándar =", round(error_estandar, 5))
print("Margen de error =", round(margen_error, 5))
print("\nIntervalo de confianza:")
print(round(LI, 5), "< μ <", round(LS, 5))

# =====================================================
# PASO 5. CONCLUSION
# =====================================================

print("\n" + "=" * 60)
print("PASO 5. CONCLUSION")
print("=" * 60)
print(f"Con un {int(confianza*100)}% de confianza, el diametro medio poblacional de las "
      f"varillas esta entre {LI:.3f} y {LS:.3f} cm.")
