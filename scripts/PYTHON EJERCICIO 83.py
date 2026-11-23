import math
import numpy as np
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from scipy import stats

# =====================================================
# PASO 1. DATOS
# =====================================================

n1 = 9
x1 = 9.78
s1_2 = 17.64  # varianza muestral

n2 = 10
x2 = 15.10
s2_2 = 27.01  # varianza muestral

confianza = 0.90
alpha = 1 - confianza
alpha_medio = alpha / 2
gl = n1 + n2 - 2

print("=" * 60)
print("EJERCICIO 83 - IC DIFERENCIA DE MEDIAS (muestras pequeñas, varianzas iguales)")
print("=" * 60)
print("PASO 1. DATOS")
print("=" * 60)
print("Con medicamento: n1 =", n1, " x̄1 =", x1, " s1² =", s1_2)
print("Grupo control:   n2 =", n2, " x̄2 =", x2, " s2² =", s2_2)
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
print("(x̄1 - x̄2) ± tα/2,gl * √[Sp² * (1/n1 + 1/n2)]")
print("Sp² = [(n1-1)s1² + (n2-1)s2²] / (n1+n2-2)")

# =====================================================
# PASO 3. CALCULO DE tα/2 Y GRAFICA
# =====================================================

t = stats.t.ppf(1 - alpha_medio, gl)

print("\n" + "=" * 60)
print("PASO 3. CALCULO DE tα/2")
print("=" * 60)
print("tα/2,gl =", round(t, 5))

x = np.linspace(-4, 4, 1000)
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

plt.title(f"Ejercicio 83 - Distribución t-Student (gl = {gl})")
plt.xlabel("Valores t")
plt.ylabel("Densidad")
plt.grid(True)
plt.legend()
plt.savefig("resultados_ejercicio_83.png", dpi=150, bbox_inches="tight")
print("\nGrafica guardada en: resultados_ejercicio_83.png")

# =====================================================
# PASO 4. CALCULO DEL INTERVALO
# =====================================================

diferencia = x1 - x2
sp2 = ((n1 - 1) * s1_2 + (n2 - 1) * s2_2) / gl
error_estandar = math.sqrt(sp2 * (1/n1 + 1/n2))
margen_error = t * error_estandar

LI = diferencia - margen_error
LS = diferencia + margen_error

print("\n" + "=" * 60)
print("PASO 4. INTERVALO DE CONFIANZA")
print("=" * 60)
print("x̄1 - x̄2 =", round(diferencia, 5))
print("Sp² =", round(sp2, 5))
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
print(f"Con un {int(confianza*100)}% de confianza, la diferencia entre las calificaciones "
      f"medias esta entre {LI:.2f} y {LS:.2f}.")

if LI <= 0 <= LS:
    print("Como el cero pertenece al intervalo, no hay diferencia significativa.")
else:
    print("Como el cero no pertenece al intervalo, si hay diferencia significativa.")
