# ============================================================
# PARCIAL III - ESTADISTICA INFERENCIAL
# Ejercicio 1: correlacion positiva entre el nivel de amebas
#              y el consumo de agua sin hervir
# n = 25, r = 0,78, alpha = 0,05
# ============================================================

n      <- 25
r      <- 0.78
rho0   <- 0        # valor de rho bajo Ho
alpha  <- 0.05

# ---------- Salida por consola y a archivo -------------------
salida <- file("salida_ejercicio1.txt", open = "wt", encoding = "UTF-8")
escribir <- function(...) {
  linea <- paste0(...)
  cat(linea, "\n")
  writeLines(linea, salida)
}

f <- function(x, d = 4) formatC(x, format = "f", digits = d, decimal.mark = ",")

escribir("==========================================================")
escribir(" EJERCICIO 1: PRUEBA DE CORRELACION POBLACIONAL")
escribir(" Nivel de amebas vs. consumo de agua sin hervir")
escribir("==========================================================")
escribir("")
escribir("PASO 1. DATOS")
escribir("   n = ", n, "     r = ", f(r, 2), "     rho0 = ", rho0,
         "     alpha = ", f(alpha, 2))
escribir("")
escribir("PASO 2. HIPOTESIS")
escribir("   Ho: rho = 0   (no hay correlacion lineal)")
escribir("   H1: rho > 0   (hay correlacion lineal positiva)")
escribir("")
escribir("PASO 3. ESTADISTICO DE PRUEBA (transformacion Z de Fisher)")
Z  <- (sqrt(n - 3) / 2) * log(((1 + r) * (1 + rho0)) / ((1 - r) * (1 - rho0)))
escribir("   Z = (raiz(n-3)/2) * ln[((1+r)(1+rho0))/((1-r)(1-rho0))]")
escribir("   Z = ", f(Z, 4))
escribir("")
escribir("PASO 4. REGION CRITICA")
Zc <- qnorm(1 - alpha)
p  <- 1 - pnorm(Z)
escribir("   Z(1-alpha) = Z(0,95) = ", f(Zc, 4))
escribir("   p-valor = ", formatC(p, format = "e", digits = 3, decimal.mark = ","))
escribir("   Se rechaza Ho si Z > ", f(Zc, 4))
escribir("")
escribir("PASO 5. CONCLUSION")
escribir("   Como Z = ", f(Z, 4), " > ", f(Zc, 4),
         " y p-valor < 0,05, se rechaza Ho.")
escribir("   Existe evidencia suficiente para afirmar que hay una")
escribir("   correlacion positiva entre el nivel de amebas y el")
escribir("   consumo de agua sin hervir.")
escribir("")
escribir("----------------------------------------------------------")
escribir(" COMPROBACION CON LA PRUEBA t DE LA CORRELACION")
t  <- r * sqrt(n - 2) / sqrt(1 - r^2)
gl <- n - 2
tc <- qt(1 - alpha, gl)
pt <- 1 - pt(t, gl)
escribir("   t = r*raiz(n-2)/raiz(1-r^2) = ", f(t, 4))
escribir("   gl = ", gl, "     t(0,95; ", gl, ") = ", f(tc, 4))
escribir("   p-valor = ", formatC(pt, format = "e", digits = 3, decimal.mark = ","))
escribir("   Conclusion: igualmente se rechaza Ho (t > t critico).")
escribir("==========================================================")

close(salida)

# ---------- Imagen tipo pantallazo de la consola ------------
txt <- readLines("salida_ejercicio1.txt", warn = FALSE)
alto <- round(95 + 15.5 * length(txt))
png("Evidencia_Ejercicio1_R.png", width = 1150, height = alto, res = 110, bg = "white")
par(mar = c(0.4, 0.4, 0.4, 0.4))
plot.new()
text(0.012, 0.985, paste(txt, collapse = "\n"), adj = c(0, 1),
     family = "mono", cex = 0.78, col = "#101010")
dev.off()

# ---------- Grafica: diagrama de dispersion (ilustrativo) -----
set.seed(2026)
x <- rnorm(n)
y <- r * x + sqrt(1 - r^2) * rnorm(n)
# reescalar a unidades plausibles
x <- 10 + 5 * x
y <- 8  + 4 * y
png("Grafica_Ejercicio1_R.png", width = 900, height = 600, res = 110, bg = "white")
par(mar = c(4.5, 4.5, 3, 1))
plot(x, y, pch = 19, col = "#1F3864",
     xlab = "Nivel de amebas (x)", ylab = "Consumo de agua sin hervir (y)",
     main = "Diagrama de dispersion (ilustrativo, r = 0,78)")
abline(lm(y ~ x), col = "#C00000", lwd = 2)
legend("topleft", legend = paste("r =", f(r, 2)), bty = "n", text.col = "#C00000")
dev.off()
cat("Grafica guardada: Grafica_Ejercicio1_R.png\n")
