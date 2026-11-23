# -*- coding: utf-8 -*-
"""
Genera un unico libro Excel con los dos ejercicios del Parcial III,
usando la metodologia y las formulas de las plantillas Excel del repositorio.

Salida:
  Parcial III/Parcial III - Ejercicios.xlsx
  (pestanas: EJERCICIO 1, EJERCICIO 2, EVIDENCIAS R)
"""
import os
from copy import copy

from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

BASE = r"C:\Users\diego\OneDrive\Datos adjuntos\Documentos\GitHub\Estadistica-Prueba"
OUT = os.path.join(BASE, "Parcial III")
R_DIR = os.path.join(OUT, "Scripts R")

AMARILLO = "FFFFFF00"
AZUL = "1F3864"
CREMA = "FFFFF2CC"

FINO = Side(style="thin", color="FF808080")
BORDE = Border(left=FINO, right=FINO, top=FINO, bottom=FINO)

FUENTE = "Calibri"


def preparar_hoja(ws):
    ws.sheet_view.showGridLines = False
    ws.sheet_format.defaultRowHeight = 15
    anchos = {"A": 33, "B": 13, "C": 13, "D": 13, "E": 13, "F": 13, "G": 13, "H": 13}
    for col, w in anchos.items():
        ws.column_dimensions[col].width = w


def titulo(ws, texto):
    c = ws["A1"]
    c.value = texto
    c.font = Font(name=FUENTE, size=14, bold=True, color="FFFFFFFF")
    c.fill = PatternFill("solid", fgColor=AZUL)
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 30


def seccion(ws, fila, texto):
    ws.merge_cells(f"A{fila}:H{fila}")
    c = ws[f"A{fila}"]
    c.value = texto
    c.font = Font(name=FUENTE, size=11, bold=True, color="FF000000")
    c.fill = PatternFill("solid", fgColor=AMARILLO)
    c.alignment = Alignment(horizontal="center", vertical="center")
    c.border = BORDE
    ws.row_dimensions[fila].height = 20


def etiqueta(ws, coord, texto, negrita=False):
    c = ws[coord]
    c.value = texto
    c.font = Font(name=FUENTE, size=11, bold=negrita)
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    return c


def valor(ws, coord, v, fmt=None, negrita=False):
    c = ws[coord]
    c.value = v
    c.font = Font(name=FUENTE, size=11, bold=negrita)
    c.border = BORDE
    c.alignment = Alignment(horizontal="center", vertical="center")
    if fmt:
        c.number_format = fmt
    return c


def bloque(ws, rango, texto, relleno=CREMA, altura=None, negrita=False, tam=11):
    ws.merge_cells(rango)
    c = ws[rango.split(":")[0]]
    c.value = texto
    c.font = Font(name=FUENTE, size=tam, bold=negrita)
    c.fill = PatternFill("solid", fgColor=relleno)
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    for fila in ws[rango]:
        for celda in fila:
            celda.border = BORDE
    if altura:
        rd = ws.row_dimensions[int("".join(ch for ch in rango.split(":")[0] if ch.isdigit()))]
        rd.height = altura


def espacios(ws, filas, alto=8):
    for f in filas:
        ws.row_dimensions[f].height = alto


def configurar_impresion(ws, ultima_fila):
    ws.print_area = f"A1:H{ultima_fila}"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.scale = 95
    ws.print_options.horizontalCentered = True


def poner_imagen(ws, ruta, ancla, ancho=660):
    img = XLImage(ruta)
    proporcion = img.height / img.width
    img.width = ancho
    img.height = int(ancho * proporcion)
    ws.add_image(img, ancla)


# ============================================================
# LIBRO UNICO
# ============================================================
wb = Workbook()
# quitar hoja por defecto
for _ws in list(wb.worksheets):
    wb.remove(_ws)

# ============================================================
# EJERCICIO 1 - PRUEBA DE CORRELACION POBLACIONAL (BINORMAL)
# ============================================================
ws = wb.create_sheet("EJERCICIO 1")
preparar_hoja(ws)
titulo(ws, "PRUEBA DE CORRELACION POBLACIONAL (BINORMAL) - EJERCICIO 1")

# 1. DATOS
seccion(ws, 3, "1. DATOS")
bloque(ws, "A4:H4", "Poblaciones normales: nivel de amebas (x) y consumo de agua sin hervir (y)",
       relleno="FFFFFFFF", tam=10, altura=15)
etiqueta(ws, "A5", "Tamano de la muestra  n")
valor(ws, "B5", 25, fmt="0")
etiqueta(ws, "A6", "Coeficiente de correlacion muestral  r")
valor(ws, "B6", 0.78, fmt="0.00")
etiqueta(ws, "A7", "Valor de rho bajo la hipotesis nula  rho0")
valor(ws, "B7", 0, fmt="0")
etiqueta(ws, "A8", "Nivel de significancia  alpha")
valor(ws, "B8", 0.05, fmt="0.00")

# 2. HIPOTESIS
seccion(ws, 10, "2. HIPOTESIS")
etiqueta(ws, "A11", "Ho: rho = 0", negrita=True)
bloque(ws, "B11:H11", "No existe correlacion lineal entre el nivel de amebas y el consumo de agua sin hervir.", altura=30)
etiqueta(ws, "A12", "H1: rho > 0", negrita=True)
bloque(ws, "B12:H12", "Existe correlacion lineal positiva entre el nivel de amebas y el consumo de agua sin hervir.", altura=30)

# 3. ESTADISTICO
seccion(ws, 14, "3. ESTADISTICO DE PRUEBA")
bloque(ws, "A15:H15", "Z = ( sqrt(n-3) / 2 ) * ln [ ((1+r)(1+rho0)) / ((1-r)(1-rho0)) ]",
       relleno="FFFFFFFF", negrita=True, tam=12, altura=15)
etiqueta(ws, "A16", "Z calculado")
valor(ws, "B16", "=((SQRT(B5-3)/2)*LN(((1+B6)*(1+B7))/((1-B6)*(1-B7))))", fmt="0.0000", negrita=True)

# 4. REGION CRITICA
seccion(ws, 18, "4. REGION CRITICA")
etiqueta(ws, "A19", "Punto critico  Z(1-alpha)")
valor(ws, "B19", "=NORMSINV(1-B8)", fmt="0.0000", negrita=True)
etiqueta(ws, "A20", "p-valor")
valor(ws, "B20", "=1-NORMSDIST(B16)", fmt="0.00E+00", negrita=True)
etiqueta(ws, "A21", "Regla de decision")
bloque(ws, "B21:H21", "Se rechaza Ho si Z calculado > 1,6449  (equivalente: p-valor < 0,05).", altura=22)

# 5. CONCLUSION
seccion(ws, 23, "5. CONCLUSION")
bloque(ws, "A24:H24",
       "Para un nivel de significancia del 5 %, como Z = 4,9032 > Z(0,95) = 1,6449 y el p-valor "
       "(4,71E-07) es menor que 0,05, se rechaza Ho. Existe evidencia suficiente para afirmar que "
       "hay una correlacion positiva entre el nivel de amebas y el consumo de agua sin hervir.",
       altura=60)

# 6. EVIDENCIAS
seccion(ws, 26, "6. EVIDENCIAS (R)")
bloque(ws, "A27:H27", "El pantallazo de la solucion en R se encuentra en la hoja 'EVIDENCIAS R'.",
       relleno="FFFFFFFF", tam=10, altura=15)

for r in (5, 6, 7, 8, 16, 19, 20):
    ws.row_dimensions[r].height = 16
espacios(ws, [2, 9, 13, 17, 22, 25], 8)
configurar_impresion(ws, 27)

# ============================================================
# EJERCICIO 2 - BONDAD DE AJUSTE BINOMIAL (MONEDA CARGADA)
# ============================================================
ws = wb.create_sheet("EJERCICIO 2")
preparar_hoja(ws)
titulo(ws, "PRUEBA DE BONDAD DE AJUSTE BINOMIAL - EJERCICIO 2")

# 1. DATOS
seccion(ws, 3, "1. DATOS")
etiqueta(ws, "A4", "N de caras en un lanzamiento (x)")
valor(ws, "B4", 0, fmt="0")
valor(ws, "C4", 1, fmt="0")
valor(ws, "D4", "Total", negrita=True)
etiqueta(ws, "A5", "Frecuencia observada (O)")
valor(ws, "B5", 37, fmt="0")
valor(ws, "C5", 63, fmt="0")
valor(ws, "D5", "=SUM(B5:C5)", fmt="0", negrita=True)
etiqueta(ws, "A7", "Numero de lanzamientos por ensayo  m")
valor(ws, "B7", 1, fmt="0")
etiqueta(ws, "A8", "Probabilidad de cara bajo Ho  p")
valor(ws, "B8", 0.5, fmt="0.00")
etiqueta(ws, "A9", "Nivel de significancia  alpha")
valor(ws, "B9", 0.05, fmt="0.00")

# 2. HIPOTESIS
seccion(ws, 11, "2. HIPOTESIS")
bloque(ws, "A12:H12", "Ho: La moneda no esta cargada; X ~ Binomial(m = 1, p = 0,5).", altura=24)
bloque(ws, "A13:H13", "H1: La moneda esta cargada; X no sigue una distribucion Binomial(m = 1, p = 0,5).", altura=24)

# 3. ESTADISTICO
seccion(ws, 15, "3. ESTADISTICO DE PRUEBA")
valor(ws, "A16", "Resultado (x)", negrita=True)
valor(ws, "B16", 0, fmt="0", negrita=True)
valor(ws, "C16", 1, fmt="0", negrita=True)
valor(ws, "D16", "Total", negrita=True)
etiqueta(ws, "A17", "Frecuencia observada (O)")
valor(ws, "B17", 37, fmt="0")
valor(ws, "C17", 63, fmt="0")
valor(ws, "D17", "=SUM(B17:C17)", fmt="0", negrita=True)
etiqueta(ws, "A18", "Probabilidad bajo Ho")
valor(ws, "B18", "=_xlfn.BINOM.DIST(B16,$B$7,$B$8,FALSE)", fmt="0.0000")
valor(ws, "C18", "=_xlfn.BINOM.DIST(C16,$B$7,$B$8,FALSE)", fmt="0.0000")
valor(ws, "D18", "=SUM(B18:C18)", fmt="0.0000", negrita=True)
etiqueta(ws, "A19", "Frecuencia esperada (E)")
valor(ws, "B19", "=$D$17*B18", fmt="0.00")
valor(ws, "C19", "=$D$17*C18", fmt="0.00")
valor(ws, "D19", "=SUM(B19:C19)", fmt="0.00", negrita=True)
etiqueta(ws, "A20", "Contribucion (O-E)^2/E")
valor(ws, "B20", "=((B17-B19)^2)/B19", fmt="0.0000")
valor(ws, "C20", "=((C17-C19)^2)/C19", fmt="0.0000")
valor(ws, "D20", "=SUM(B20:C20)", fmt="0.0000", negrita=True)
bloque(ws, "A21:H21",
       "x = numero de caras en un lanzamiento (m = 1): x = 0 -> sello, x = 1 -> cara.",
       relleno="FFFFFFFF", tam=10, altura=15)

# 4. REGION CRITICA
seccion(ws, 23, "4. REGION CRITICA")
etiqueta(ws, "A24", "Punto critico  X^2(0,05; 1)")
valor(ws, "B24", "=_xlfn.CHISQ.INV.RT(B9,COUNT(B4:C4)-1)", fmt="0.0000", negrita=True)
etiqueta(ws, "A25", "p-valor")
valor(ws, "B25", "=_xlfn.CHISQ.DIST.RT(D20,COUNT(B4:C4)-1)", fmt="0.0000", negrita=True)
etiqueta(ws, "A26", "Regla de decision")
bloque(ws, "B26:H26", "Se rechaza Ho si X^2 calculado > 3,8415  (equivalente: p-valor < 0,05).", altura=24)

# 5. CONCLUSION
seccion(ws, 28, "5. CONCLUSION")
bloque(ws, "A29:H29",
       "Para un nivel de significancia del 5 %, como X^2 = 6,7600 > X^2(0,05; 1) = 3,8415 y el p-valor "
       "(0,0093) es menor que 0,05, se rechaza Ho; es decir, la moneda esta cargada (no es equilibrada).",
       altura=60)

# 6. EVIDENCIAS
seccion(ws, 31, "6. EVIDENCIAS (R)")
bloque(ws, "A32:H32", "El pantallazo de la solucion en R se encuentra en la hoja 'EVIDENCIAS R'.",
       relleno="FFFFFFFF", tam=10, altura=15)

for r in (4, 5, 7, 8, 9, 16, 17, 18, 19, 20):
    ws.row_dimensions[r].height = 16
espacios(ws, [2, 6, 10, 14, 22, 27, 30], 8)
configurar_impresion(ws, 32)

# ============================================================
# EVIDENCIAS R (una sola hoja con los dos pantallazos)
# ============================================================
ws = wb.create_sheet("EVIDENCIAS R")
ws.sheet_view.showGridLines = False
ws.column_dimensions["A"].width = 130
ws.sheet_format.defaultRowHeight = 15

t = ws["A1"]
t.value = "EVIDENCIAS EN R - PARCIAL III"
t.font = Font(name=FUENTE, size=14, bold=True, color="FFFFFFFF")
t.fill = PatternFill("solid", fgColor=AZUL)
t.alignment = Alignment(horizontal="center", vertical="center")
ws.row_dimensions[1].height = 24

lbl = ws["A3"]
lbl.value = "Ejercicio 1: Correlacion poblacional - Pantallazo R"
lbl.font = Font(name=FUENTE, size=12, bold=True)
lbl.fill = PatternFill("solid", fgColor=AMARILLO)
lbl.alignment = Alignment(horizontal="left", vertical="center")
ws.row_dimensions[3].height = 20
poner_imagen(ws, os.path.join(R_DIR, "Evidencia_Ejercicio1_R.png"), "A4", ancho=800)

# grafica ex1
lblg1 = ws["A12"]
lblg1.value = "Ejercicio 1: Grafica - Diagrama de dispersion (ilustrativo, r = 0,78)"
lblg1.font = Font(name=FUENTE, size=12, bold=True)
lblg1.fill = PatternFill("solid", fgColor=AMARILLO)
lblg1.alignment = Alignment(horizontal="left", vertical="center")
ws.row_dimensions[12].height = 20
poner_imagen(ws, os.path.join(R_DIR, "Grafica_Ejercicio1_R.png"), "A13", ancho=800)

lbl2 = ws["A24"]
lbl2.value = "Ejercicio 2: Bondad de ajuste binomial (moneda cargada) - Pantallazo R"
lbl2.font = Font(name=FUENTE, size=12, bold=True)
lbl2.fill = PatternFill("solid", fgColor=AMARILLO)
lbl2.alignment = Alignment(horizontal="left", vertical="center")
ws.row_dimensions[24].height = 20
poner_imagen(ws, os.path.join(R_DIR, "Evidencia_Ejercicio2_R.png"), "A25", ancho=450)

# grafica ex2
lblg2 = ws["A38"]
lblg2.value = "Ejercicio 2: Grafica - Frecuencias observadas vs esperadas"
lblg2.font = Font(name=FUENTE, size=12, bold=True)
lblg2.fill = PatternFill("solid", fgColor=AMARILLO)
lblg2.alignment = Alignment(horizontal="left", vertical="center")
ws.row_dimensions[38].height = 20
poner_imagen(ws, os.path.join(R_DIR, "Grafica_Ejercicio2_R.png"), "A39", ancho=600)

ws.page_setup.orientation = "landscape"
ws.page_setup.paperSize = ws.PAPERSIZE_A4
ws.page_setup.scale = 100
ws.print_options.horizontalCentered = True
ws.page_margins.left = 0.5
ws.page_margins.right = 0.5
ws.page_margins.top = 0.5
ws.page_margins.bottom = 0.5
ws.print_area = "A1:H40"

# ============================================================
# GUARDAR
# ============================================================
wb.properties.title = "Parcial III - Ejercicios"
destino = os.path.join(OUT, "Parcial III - Ejercicios.xlsx")
wb.save(destino)
print("OK ->", destino)
