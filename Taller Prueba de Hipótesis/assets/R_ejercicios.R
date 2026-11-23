# Ejecuta este script en R / RStudio y toma TÚ el pantallazo de la consola y de los gráficos.
# Cada bloque imprime el resultado y dibuja la región crítica.

region <- function(dist_d, dist_q, stat, alfa, cola, xlim, titulo) {
  x <- seq(xlim[1], xlim[2], length.out = 600)
  y <- dist_d(x)
  plot(x, y, type = "l", col = "blue", lwd = 2, main = titulo, xlab = "", ylab = "densidad")
  if (cola == "dos") {
    c <- dist_q(1 - alfa / 2)
    for (s in c(-1, 1)) {
      i <- if (s == 1) x >= c else x <= -c
      polygon(c(x[i][1], x[i], tail(x[i], 1)), c(0, y[i], 0), col = "red", border = NA)
    }
  } else {
    c <- dist_q(1 - alfa)
    i <- x >= c
    polygon(c(x[i][1], x[i], tail(x[i], 1)), c(0, y[i], 0), col = "red", border = NA)
  }
  abline(v = stat, col = "darkgreen", lwd = 2)
}

## Ejercicio 1: t de una muestra, H1: mu != 14, alfa = 0.05
x1 <- c(16.1, 14.4, 12.9, 13.7, 14.9, 14.6, 12.5, 15.3)
r1 <- t.test(x1, mu = 14, alternative = "two.sided", conf.level = 0.95)
print(r1)
region(function(x) dt(x, 7), function(p) qt(p, 7), r1$statistic, 0.05, "dos", c(-5, 5), "Ejercicio 1: t (gl=7)")

## Ejercicio 2: diferencia de proporciones, H1: p1 != p2, alfa = 0.10
r2 <- prop.test(c(17, 23), c(50, 50), alternative = "two.sided", conf.level = 0.90, correct = FALSE)
print(r2)
region(dnorm, qnorm, -sqrt(r2$statistic), 0.10, "dos", c(-4, 4), "Ejercicio 2: Normal")

## Ejercicio 3: dos medias, varianzas iguales, H1: mu1 > mu2, alfa = 0.10 (datos resumidos)
n1 <- 10; m1 <- 9.254; s1 <- 2.107; n2 <- 10; m2 <- 8.167; s2 <- 1.681
gl <- n1 + n2 - 2
sp2 <- ((n1 - 1) * s1^2 + (n2 - 1) * s2^2) / gl
t3 <- (m1 - m2) / sqrt(sp2 / n1 + sp2 / n2)
cat("t =", t3, " gl =", gl, " t critico =", qt(0.90, gl), " valor p =", 1 - pt(t3, gl), "\n")
region(function(x) dt(x, gl), function(p) qt(p, gl), t3, 0.10, "der", c(-4.5, 4.5), "Ejercicio 3: t (gl=18)")

## Ejercicio 4: correlacion, H0: rho <= 0 vs H1: rho > 0, alfa = 0.05 (prueba t, Teorema 6.4.8)
n <- 30; r <- 0.81
t4 <- r * sqrt(n - 2) / sqrt(1 - r^2)
cat("t =", t4, " gl =", n - 2, " t critico =", qt(0.95, n - 2), " valor p =", 1 - pt(t4, n - 2), "
")
region(function(x) dt(x, n - 2), function(p) qt(p, n - 2), t4, 0.05, "der", c(-4, 8.5), "Ejercicio 4: t (gl=28)")
