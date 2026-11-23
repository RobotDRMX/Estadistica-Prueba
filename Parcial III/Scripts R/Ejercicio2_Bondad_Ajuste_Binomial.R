# ============================================================
# PARCIAL III - ESTADISTICA INFERENCIAL
# Ejercicio 2: una moneda esta "cargada"?
# 100 lanzamientos: 63 caras y 37 sellos, alpha = 0,05
# Prueba de bondad de ajuste a una Binomial(m = 1, p = 0,5)
# ============================================================

O     <- c(37, 63)        # 0 caras (sello) y 1 cara
m     <- 1
p0    <- 0.5
alpha <- 0.05
n     <- sum(O)

salida <- file("salida_ejercicio2.txt", open = "wt", encoding = "UTF-8")
escribir <- function(...) {
  linea <- paste0(...)
  cat(linea, "\n")
  writeLines(linea, salida)
}

f <- function(x, d = 4) formatC(x, format = "f", digits = d, decimal.mark = ",")
volcar <- function(x) {
  for (l in capture.output(print(x))) escribir(l)
}

escribir("==========================================================")
escribir(" EJERCICIO 2: PRUEBA DE BONDAD DE AJUSTE BINOMIAL")
escribir(" La moneda esta cargada? (100 lanzamientos)")
escribir("==========================================================")
escribir("")
escribir("PASO 1. DATOS")
escribir("   Caras observadas  = ", O[2])
escribir("   Sellos observados = ", O[1])
escribir("   n = ", n, "     m = ", m, "     p = ", f(p0, 2),
         "     alpha = ", f(alpha, 2))
escribir("")
escribir("PASO 2. HIPOTESIS")
escribir("   Ho: la moneda NO esta cargada; X ~ Binomial(m=1, p=0,5)")
escribir("   H1: la moneda SI esta cargada; X no sigue Binomial(1; 0,5)")
escribir("")
escribir("PASO 3. ESTADISTICO DE PRUEBA")
E  <- n * c(p0, 1 - p0)
X2 <- sum((O - E)^2 / E)
gl <- length(O) - 1
escribir("   Frecuencias esperadas: sello = ", f(E[1], 2),
         "   cara = ", f(E[2], 2))
escribir("   X^2 = suma (O - E)^2 / E")
escribir("   X^2 = (", O[1], "-", f(E[1], 2), ")^2/", f(E[1], 2),
         " + (", O[2], "-", f(E[2], 2), ")^2/", f(E[2], 2))
escribir("   X^2 = ", f(X2, 4), "     gl = ", gl)
escribir("")
escribir("PASO 4. REGION CRITICA")
X2c <- qchisq(1 - alpha, gl)
p   <- pchisq(X2, gl, lower.tail = FALSE)
escribir("   X^2(0,05; ", gl, ") = ", f(X2c, 4))
escribir("   p-valor = ", f(p, 4))
escribir("   Se rechaza Ho si X^2 > ", f(X2c, 4))
escribir("")
escribir("PASO 5. CONCLUSION")
escribir("   Como X^2 = ", f(X2, 4), " > ", f(X2c, 4),
         " y p-valor < 0,05, se rechaza Ho.")
escribir("   La moneda esta cargada (no es equilibrada).")
escribir("")
escribir("----------------------------------------------------------")
escribir(" COMPROBACION CON LAS FUNCIONES DE R")
escribir("")
escribir(" > chisq.test(c(37, 63), p = c(0.5, 0.5))")
volcar(chisq.test(O, p = c(0.5, 0.5), correct = FALSE))
escribir("")
escribir(" > binom.test(63, 100, 0.5)")
volcar(binom.test(63, 100, 0.5))
escribir("")
escribir(" > prop.test(63, 100, 0.5, correct = FALSE)")
volcar(prop.test(63, 100, 0.5, correct = FALSE))
escribir("==========================================================")

close(salida)

# ---------- Imagen tipo pantallazo de la consola ------------
txt <- readLines("salida_ejercicio2.txt", warn = FALSE)
alto <- round(95 + 14.5 * length(txt))
png("Evidencia_Ejercicio2_R.png", width = 1150, height = alto, res = 110, bg = "white")
par(mar = c(0.4, 0.4, 0.4, 0.4))
plot.new()
text(0.012, 0.985, paste(txt, collapse = "\n"), adj = c(0, 1),
     family = "mono", cex = 0.72, col = "#101010")
dev.off()

# ---------- Grafica: frecuencias observadas vs esperadas -----
png("Grafica_Ejercicio2_R.png", width = 900, height = 600, res = 110, bg = "white")
par(mar = c(4.5, 4.5, 3, 1))
bp <- barplot(rbind(O, E), beside = TRUE, col = c("#1F3864", "#C00000"),
              names.arg = c("Sello (0 caras)", "Cara (1 cara)"),
              ylab = "Frecuencia", main = "Frecuencias observadas vs esperadas",
              ylim = c(0, max(O, E) + 10), legend.text = c("Observada", "Esperada"),
              args.legend = list(x = "topright", bty = "n"))
text(bp, rbind(O, E), labels = rbind(O, E), pos = 3, cex = 0.9)
dev.off()
cat("Grafica guardada: Grafica_Ejercicio2_R.png\n")
