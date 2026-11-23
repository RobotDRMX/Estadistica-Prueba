import math
import numpy as np
import matplotlib.pyplot as plt
from scipy import stats

# =====================================================
# PASO 1. DATOS
# =====================================================

n1 = 6
x1 = 9.972
s1 = 7.47

n2 = 9
x2 = 2.098
s2 = 10.834

confianza = 0.90

alpha = 1 - confianza
alpha_medio = alpha / 2
gl = n1 + n2 - 2

print("=" * 60)
print("PASO 1. DATOS")
print("=" * 60)

print("Muestra 1")
print("n1 =", n1)
print("x̄1 =", x1)
print("s1 =", s1)

print("\nMuestra 2")
print("n2 =", n2)
print("x̄2 =", x2)
print("s2 =", s2)

print("\nNivel de confianza =", confianza)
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
print("Sp² = [(n1-1)s1² + (n2-1)s2²] / (n1+n2-2)   (varianzas poblacionales iguales)")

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

# Región central de confianza

x_central = np.linspace(-t, t, 500)
y_central = stats.t.pdf(x_central, gl)

plt.fill_between(
    x_central,
    y_central,
    color="lightblue",
    alpha=0.8,
    label=f"{int(confianza*100)}% de confianza"
)

# Valores críticos

plt.axvline(-t, color="red", linestyle="--", linewidth=2)
plt.axvline(t, color="red", linestyle="--", linewidth=2)

plt.text(-t, 0.02, f"-{t:.4f}",
         color="red",
         ha="right")

plt.text(t, 0.02, f"{t:.4f}",
         color="red",
         ha="left")

plt.title(f"Distribución t-Student (gl = {gl})")
plt.xlabel("Valores t")
plt.ylabel("Densidad")
plt.grid(True)
plt.legend()

plt.show()

# =====================================================
# PASO 4. CALCULO DEL INTERVALO
# =====================================================

diferencia = x1 - x2

sp2 = ((n1 - 1) * s1**2 + (n2 - 1) * s2**2) / gl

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

print(f"IC({int(confianza*100)}%) = ({LI:.5f}, {LS:.5f})")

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
