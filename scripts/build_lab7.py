# Construye "Laboratorio 7/Laboratorio 7.xlsx" siguiendo la guía de laboratorio 7 (Colab):
#   1. resumen descriptivo (describe), 2. CV por SEXO, 3. CV e IC de la media (Z y t) por ESTRATO,
#   Entregable 2: lo mismo con otras dos variables (PESO y ESTATURA), y el IC del cociente de varianzas del Lab 10.
# Los IC usan las hojas de las plantillas (media: EJEMPLO 2.2.6 · cociente de varianzas: EJEMPLO 2.6.6).
# Uso: python build_lab7.py   (requiere Excel y pywin32)
import os, sys
import win32com.client as w

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import lab7_datos as D

RAIZ = r"C:\xampp\htdocs\Estadistica"
SALIDA_DIR = os.path.join(RAIZ, "Laboratorio 7")
SALIDA = os.path.join(SALIDA_DIR, "Laboratorio 7.xlsx")
TPL_MEDIA = os.path.join(RAIZ, "plantillas", "PLANTILLA I.C. MEDIA POB(1).xlsx")
TPL_VAR = os.path.join(RAIZ, "plantillas", "PLANTILLA IC PARA LA VARIANZA Y COCIENTE DE VARIANZAS(1).xlsx")

N = len(D.SEXO)
AMARILLO = 0x00FFFF
NUMERICAS = ["ASISTENCIA", "EDAD", "PESO", "ESTATURA", "DEFINITIVA"]
CATEGORICAS = ["CURSO", "PROGRAMA", "URBANO", "TRANSPORTE", "SEXO", "ESTRATO", "GR_SANGUINEO"]
# mismo orden de columnas que el DataFrame del notebook (DEFINITIVA se agrega al final)
COLS_BASE = ["CURSO", "ASISTENCIA", "PROGRAMA", "EDAD", "URBANO", "PESO", "ESTATURA", "TRANSPORTE", "SEXO", "ESTRATO", "GR_SANGUINEO", "DEFINITIVA"]


def serie(nombre):
    v = getattr(D, nombre)
    return [float(x) for x in v] if nombre in NUMERICAS else [x.strip() for x in v]


DATA = {c: serie(c) for c in COLS_BASE}
GRUPOS = {"SEXO": ["Femenino", "Masculino"], "ESTRATO": ["I", "II", "III", "IV", "V"]}
# (variable, categoría): una hoja de ejercicio por cada una
EJERCICIOS = [
    ("DEFINITIVA", "SEXO", "2 DEFINITIVA x SEXO"),
    ("DEFINITIVA", "ESTRATO", "3 DEFINITIVA x ESTRATO"),
    ("PESO", "SEXO", "E2 PESO x SEXO"),
    ("PESO", "ESTRATO", "E2 PESO x ESTRATO"),
    ("ESTATURA", "SEXO", "E2 ESTATURA x SEXO"),
    ("ESTATURA", "ESTRATO", "E2 ESTATURA x ESTRATO"),
]


def letra(i):  # 1 -> A
    s = ""
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


COL = {c: letra(i + 1) for i, c in enumerate(COLS_BASE)}      # columna de cada variable en Datos
split_col = {}                                                # (variable, cat, grupo) -> columna en Datos
col = len(COLS_BASE) + 2
for var, cat, _ in EJERCICIOS:
    for g in GRUPOS[cat]:
        split_col[(var, cat, g)] = letra(col)
        col += 1


def rango(var, cat, g):
    c = split_col[(var, cat, g)]
    return f"Datos!${c}$2:${c}${N + 1}"


def rcol(nombre):
    return f"Datos!${COL[nombre]}$2:${COL[nombre]}${N + 1}"


xl = w.Dispatch("Excel.Application")
xl.Visible = False
xl.DisplayAlerts = False
wb = xl.Workbooks.Add()
tm = xl.Workbooks.Open(TPL_MEDIA, 0, True)
tv = xl.Workbooks.Open(TPL_VAR, 0, True)


def hoja_nueva(nombre):
    s = wb.Worksheets.Add(None, wb.Worksheets(wb.Worksheets.Count))
    s.Name = nombre
    return s


def hoja_plantilla(libro, nombre_origen, nombre):
    libro.Worksheets(nombre_origen).Copy(None, wb.Worksheets(wb.Worksheets.Count))
    s = wb.Worksheets(wb.Worksheets.Count)
    s.Name = nombre
    return s


# ---------------- hoja Datos ----------------
ds = wb.Worksheets(1)
ds.Name = "Datos"
for j, c in enumerate(COLS_BASE):
    ds.Cells(1, j + 1).Value = c
ds.Range(ds.Cells(2, 1), ds.Cells(N + 1, len(COLS_BASE))).Value = tuple(
    tuple(DATA[c][i] for c in COLS_BASE) for i in range(N))
for (var, cat, g), c in split_col.items():
    ds.Range(f"{c}1").Value = f"{var} · {cat} = {g}"
    vals = [v for v, s in zip(DATA[var], DATA[cat]) if s == g]
    ds.Range(f"{c}2:{c}{len(vals) + 1}").Value = tuple((v,) for v in vals)
ds.Rows(1).Font.Bold = True
ds.Range(ds.Cells(1, 1), ds.Cells(1, col - 1)).Interior.Color = AMARILLO
ds.Columns.AutoFit()


# ---------------- 1. Resumen estadístico (describe) ----------------
s1 = hoja_nueva("1 Descriptivos")
s1.Range("A1").Value = "1. Resumen estadístico de los datos (equivale a df.describe())"
s1.Range("A1").Font.Bold = True
s1.Range("A3").Value = "a. Variables categóricas"
s1.Range("A3").Font.Bold = True
for j, c in enumerate(CATEGORICAS):
    s1.Cells(4, 2 + j).Value = c
for i, etq in enumerate(["count", "unique", "top", "freq"]):
    s1.Cells(5 + i, 1).Value = etq
    for j, c in enumerate(CATEGORICAS):
        r, cell = rcol(c), s1.Cells(5 + i, 2 + j)
        if etq == "count":
            cell.Formula = f"=COUNTA({r})"
        elif etq == "unique":
            cell.Formula = f"=ROUND(SUMPRODUCT(1/COUNTIF({r},{r})),0)"
        elif etq == "top":
            cell.Formula = f"=INDEX({r},MATCH(1,INDEX(--(COUNTIF({r},{r})={letra(2 + j)}8),0),0))"
        else:
            cell.Formula = f"=MAX(INDEX(COUNTIF({r},{r}),0))"
s1.Range("A11").Value = "d. Variables numéricas"
s1.Range("A11").Font.Bold = True
for j, c in enumerate(NUMERICAS):
    s1.Cells(12, 2 + j).Value = c
stats = [("count", "=COUNT({r})"), ("mean", "=AVERAGE({r})"), ("std", "=STDEV.S({r})"), ("min", "=MIN({r})"),
         ("25%", "=PERCENTILE.INC({r},0.25)"), ("50%", "=PERCENTILE.INC({r},0.5)"), ("75%", "=PERCENTILE.INC({r},0.75)"), ("max", "=MAX({r})")]
for i, (etq, f) in enumerate(stats):
    s1.Cells(13 + i, 1).Value = "'" + etq
    for j, c in enumerate(NUMERICAS):
        s1.Cells(13 + i, 2 + j).Formula = f.format(r=rcol(c))
s1.Range("B13:F20").NumberFormat = "0.000000"
s1.Range("B13:F13").NumberFormat = "0"
for rg in ("A4:H4", "A12:F12"):
    s1.Range(rg).Font.Bold = True
    s1.Range(rg).Interior.Color = AMARILLO
s1.Range("A5:A8").Font.Bold = True
s1.Range("A13:A20").Font.Bold = True
s1.Range("B5:H8").HorizontalAlignment = -4152
s1.Columns("A:H").ColumnWidth = 16


# ---------------- IC de la media: resumen de la guía + bloques de la plantilla ----------------
STEP = 20


def quitar_imagenes_del_ejemplo(s):
    """Borra las imágenes anchas con el enunciado y la respuesta del ejemplo del libro; deja la de la fórmula."""
    for i in range(s.Shapes.Count, 0, -1):
        if s.Shapes(i).Width > 300 and s.Shapes(i).Width != 213.0 and s.Shapes(i).Name != "Picture 3":
            s.Shapes(i).Delete()


def preparar_bloque_media(s):
    """Deja el bloque base (filas 1-19) listo para copiarlo: vacía los datos de ejemplo y añade Z, CV y error estándar."""
    quitar_imagenes_del_ejemplo(s)
    s.Range("L7:L13").ClearContents()
    s.Range("E8").Value = "3. CALCULO DE tα/2"
    s.Range("E10").Formula = "=TINV(C8,C5-1)"
    s.Range("B15").Value = "zα/2"
    s.Range("C15").Formula = "=NORMSINV(C7+C9)"
    s.Range("B16").Formula = "=C6-(C15*C4/SQRT(C5))"
    s.Range("C16").Value = "<"
    s.Range("D16").Value = "µ"
    s.Range("E16").Value = "<"
    s.Range("F16").Formula = "=C6+(C15*C4/SQRT(C5))"
    s.Range("B14:F14").Copy()
    s.Range("B16:F16").PasteSpecial(-4122)
    xl.CutCopyMode = False
    s.Range("A16").Value = "IC con Z"
    s.Range("A14").Value = "IC con t"
    s.Range("B17").Value = "CV (%)"
    s.Range("C17").Formula = "=C4/C6*100"
    s.Range("B18").Value = "s/√n"
    s.Range("C18").Formula = "=C4/SQRT(C5)"
    s.Range("I11:L13").Merge()
    s.Range("I11:L13").WrapText = True
    s.Range("I11:L13").VerticalAlignment = -4160   # arriba
    for a in ("C4", "C6", "E10", "B14", "F14", "C15", "B16", "F16", "C17", "C18"):
        s.Range(a).NumberFormat = "0.0000"
    s.Range("A1").Font.Bold = True


ENC = ["", "mean", "std", "var", "count", "coef_var(%)", "std_mean", "critical_t", "Z -IC(µ) - 95%", "t-IC(µ) - 95%"]


def hoja_media(nombre, var, cat):
    s = hoja_plantilla(tm, "EJEMPLO 2.2.6", nombre)
    preparar_bloque_media(s)
    grupos = GRUPOS[cat]
    ng = len(grupos)
    K = 3 + ng + 2                         # filas de la tabla-resumen que se insertan sobre las plantillas
    s.Rows(f"1:{K}").Insert()
    s.Range(f"A1:L{K}").ClearFormats()
    for k in range(1, ng):
        s.Range(f"A{K + 1}:L{K + 19}").Copy(s.Range(f"A{K + 1 + STEP * k}"))
    xl.CutCopyMode = False

    # tabla-resumen con el formato de la guía (df.groupby(cat)[var].agg(...))
    s.Range("A1").Value = f"{var} vs {cat}  ·  coeficiente de variación e intervalo de confianza para la media"
    s.Range("A1").Font.Bold = True
    s.Range("A2").Value = cat
    for j, h in enumerate(ENC):
        s.Cells(3, 1 + j).Value = h if j else cat
    hdr = s.Range("A3:J3")
    hdr.Font.Bold = True
    hdr.Interior.Color = AMARILLO
    hdr.WrapText = True
    hdr.HorizontalAlignment = -4108
    s.Range("A2").ClearContents()
    for k, g in enumerate(grupos):
        r, row = rango(var, cat, g), 4 + k
        s.Cells(row, 1).Value = g
        s.Cells(row, 2).Formula = f"=AVERAGE({r})"
        s.Cells(row, 3).Formula = f"=STDEV.S({r})"
        s.Cells(row, 4).Formula = f"=VAR.S({r})"
        s.Cells(row, 5).Formula = f"=COUNT({r})"
        s.Cells(row, 6).Formula = f"=ROUND(C{row}/B{row}*100,1)"
        s.Cells(row, 7).Formula = f"=ROUND(C{row}/SQRT(E{row}),3)"
        s.Cells(row, 8).Formula = f"=TINV(0.05,E{row}-1)"
        s.Cells(row, 9).Formula = f'="("&TEXT(B{row}-NORMSINV(0.975)*C{row}/SQRT(E{row}),"0.00")&", "&TEXT(B{row}+NORMSINV(0.975)*C{row}/SQRT(E{row}),"0.00")&")"'
        s.Cells(row, 10).Formula = f'="("&TEXT(B{row}-H{row}*C{row}/SQRT(E{row}),"0.00")&", "&TEXT(B{row}+H{row}*C{row}/SQRT(E{row}),"0.00")&")"'
    s.Range(f"B4:D{3 + ng}").NumberFormat = "0.000000"
    s.Range(f"H4:H{3 + ng}").NumberFormat = "0.000000"
    s.Range(f"A4:A{3 + ng}").Font.Bold = True
    s.Range(f"B4:J{3 + ng}").HorizontalAlignment = -4108
    s.Range(f"A{3 + ng + 1}").Value = "Detalle con las plantillas de IC para la media (población normal, σ desconocida):"
    s.Range(f"A{3 + ng + 1}").Font.Italic = True

    for k, g in enumerate(grupos):
        o = K + STEP * k
        r = rango(var, cat, g)
        s.Range(f"A{1 + o}").Value = f"{var} · {cat} = {g}"
        s.Range(f"C{4 + o}").Formula = f"=STDEV.S({r})"
        s.Range(f"C{5 + o}").Formula = f"=COUNT({r})"
        s.Range(f"C{6 + o}").Formula = f"=AVERAGE({r})"
        s.Range(f"I{11 + o}").Formula = (
            f'="Con "&TEXT(C{7 + o}*100,"0")&"% de confianza, la media de {var} para {cat} = {g} '
            f'está entre "&TEXT(B{14 + o},"0.000")&" y "&TEXT(F{14 + o},"0.000")&" (con t); con Z: "&TEXT(B{16 + o},"0.000")&" a "&TEXT(F{16 + o},"0.000")&"."')
    return s


for var, cat, nombre in EJERCICIOS:
    hoja_media(nombre, var, cat)

# ---------------- Laboratorio 10: IC del cociente de varianzas ----------------
VSTEP = 22
sv = hoja_plantilla(tv, "EJEMPLO 2.6.6", "Lab10 Cociente varianzas")
for i in range(sv.Shapes.Count, 0, -1):
    if sv.Shapes(i).Width > 300:
        sv.Shapes(i).Delete()
sv.Range("K15:Q18").Merge()
sv.Range("K15:Q18").WrapText = True
sv.Range("K15:Q18").VerticalAlignment = -4160
for a in ("B6", "B7", "B15", "B16", "D15", "H15", "D17", "H17"):
    sv.Range(a).NumberFormat = "0.0000"
vars_ = ["DEFINITIVA", "PESO", "ESTATURA"]
for k in range(1, len(vars_)):
    sv.Range("A1:Q20").Copy(sv.Range(f"A{1 + VSTEP * k}"))
xl.CutCopyMode = False
for k, var in enumerate(vars_):
    o = VSTEP * k
    rf, rm = rango(var, "SEXO", "Femenino"), rango(var, "SEXO", "Masculino")
    sv.Range(f"A{1 + o}").Value = f"{var}: Femenino (1) vs Masculino (2)"
    sv.Range(f"A{1 + o}").Font.Bold = True
    sv.Range(f"B{4 + o}").Formula = f"=COUNT({rf})"
    sv.Range(f"B{5 + o}").Formula = f"=COUNT({rm})"
    sv.Range(f"B{6 + o}").Formula = f"=STDEV.S({rf})"
    sv.Range(f"B{7 + o}").Formula = f"=STDEV.S({rm})"
    sv.Range(f"B{10 + o}").Formula = "=0.95"
    sv.Range(f"K{15 + o}").Formula = (
        f'="Con "&TEXT(B{10 + o}*100,"0")&"% de confianza, σ1²/σ2² de {var} (F/M) está entre "&TEXT(D{15 + o},"0.000")&" y "&TEXT(H{15 + o},"0.000")'
        f'&". Como el intervalo "&IF(AND(D{15 + o}<1,H{15 + o}>1),"contiene el 1, no hay evidencia de que las varianzas sean distintas.","no contiene el 1, las varianzas poblacionales difieren.")')

# ---------------- guardar ----------------
tm.Close(False)
tv.Close(False)
for s in wb.Worksheets:
    s.Activate()
    xl.ActiveWindow.DisplayGridlines = (s.Name == "Datos")
    s.Range("A1").Select()
wb.Worksheets("1 Descriptivos").Activate()
xl.Calculate()
os.makedirs(SALIDA_DIR, exist_ok=True)
if os.path.exists(SALIDA):
    os.remove(SALIDA)
wb.SaveAs(SALIDA, 51)
print("Hojas:", [s.Name for s in wb.Worksheets])
wb.Close(False)
xl.Quit()
print("LISTO:", SALIDA)
