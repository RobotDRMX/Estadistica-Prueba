# Carpeta Diego - Correlación poblacional y Bondad de ajuste

## Contenido
| Carpeta | Qué hay |
|---|---|
| 01_Plantillas_Excel | Plantillas de Excel: correlación (Fisher y t), bondad de ajuste, binomial, normal |
| 02_Scripts_R | Scripts de R de bondad de ajuste (general, binomial, normal) y de los gráficos |
| 03_Scripts_Python | `herramientas_inferencia.py`: verificación de los 4 temas (ejecutable) |
| 04_Tablas_Estadisticas | Tablas C1, C2, C5-C8 y Tablas.pdf (chi-cuadrado, normal, t) |
| 05_Libro_y_Formulas | Libro de Llinás y resúmenes de fórmulas |
| 06_Ejemplos_Resueltos | Taller resuelto de ejemplo (un Excel, una hoja por ejercicio) |

## Qué plantilla usar
| Tema | Plantilla | Comandos de Excel |
|---|---|---|
| Correlación, Ho: ρ = ρ0 (ρ0 ≠ 0 o = 0) | PRUEBA CORRELACIÓN POBLACIONAL BINORMAL | `=(RAIZ(n-3)/2)*LN(((1+r)*(1-ρ0))/((1-r)*(1+ρ0)))`, `=INV.NORM.ESTAND(1-α)` |
| Correlación, Ho: ρ = 0 (prueba t) | MODEL REGRE..., hoja "INF. ESTAD 6.4.9" | `=r*RAIZ(n-2)/RAIZ(1-r^2)`, `=INV.T(1-α; n-2)`, `=DISTR.T.CD(t; n-2)` |
| Bondad de ajuste (proporciones) | PLANTILLA BONDAD DE AJUSTE | E = n·p, `=(O-E)^2/E`, `=INV.CHICUAD.CD(α; k-1)` |
| Bondad de ajuste binomial | PLANTILLA PRUEBA DE BONDAD DE AJUSTE BINOMIAL | `=DISTR.BINOM.N(x; m; p; FALSO)`, E = n·prob, `=INV.CHICUAD.CD(α; k-1)` |
| Distribución normal | PLANTILLA BON AJUSTE DISTRI NORMAL | `=DISTR.NORM.N(LS; µ; σ; VERDADERO) - DISTR.NORM.N(LI; µ; σ; VERDADERO)`, E = n·prob |

(En Excel en inglés: NORM.S.INV, T.INV, T.DIST.RT, BINOM.DIST, CHISQ.INV.RT, NORM.DIST.)

## Reglas importantes
- Regla de decisión de correlación: cola derecha, rechazar si Z (o t) ≥ valor crítico; cola izquierda, rechazar si ≤ -crítico; dos colas, rechazar si |Z| (o |t|) ≥ crítico de α/2.
- Bondad de ajuste: gl = k - 1 - (parámetros estimados de la muestra). Si µ, σ o p vienen dados en el enunciado, no se resta nada; si se estiman, resta 1 (p) o 2 (µ y σ).
- Cada frecuencia esperada debe ser ≥ 5; si no, agrupa clases contiguas (como hace la plantilla normal).
- Normal: las clases de los extremos se pueden abrir (-∞ y +∞) para que las probabilidades sumen 1.

## Flujo de trabajo por ejercicio (los 5 pasos)
1. Datos y α; 2. Hipótesis (Ho y H1 en palabras); 3. Estadístico de prueba; 4. Punto crítico / región crítica; 5. Conclusión.
Luego corroborar con Python (`herramientas_inferencia.py`) y R (`02_Scripts_R`); el pantallazo de Statgraphics lo toma el estudiante.

## Verificación rápida
`python 03_Scripts_Python/herramientas_inferencia.py` reproduce los ejemplos de las 4 plantillas.
R: `Rscript.exe` está en `C:\Program Files\R\R-4.6.1\bin\` (no está en el PATH).
