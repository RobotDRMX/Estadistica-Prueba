# Genera los dos PDF que pide la guía del Laboratorio 7, con el aspecto de un notebook de Colab
# (celda de código + salida), ejecutando de verdad cada celda con pandas/scipy:
#   Entregable 1 -> trabajo del laboratorio (variable DEFINITIVA)
#   Entregable 2 -> la misma experiencia con otras dos variables (PESO y ESTATURA)
# Uso: python build_lab7_pdf.py   (requiere pandas, matplotlib, scipy y Edge para imprimir a PDF)
import base64, contextlib, html, io, os, subprocess, sys

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from scipy import stats

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import lab7_datos as D

SALIDA_DIR = r"C:\xampp\htdocs\Estadistica\Laboratorio 7"
EDGE = r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"
TMP = os.environ.get("TEMP", ".")

COLS = ["CURSO", "ASISTENCIA", "PROGRAMA", "EDAD", "URBANO", "PESO", "ESTATURA", "TRANSPORTE", "SEXO", "ESTRATO", "GR_SANGUINEO"]
NS = {"np": np, "stats": stats, "pd": pd, "plt": plt}
NS["data"] = {c: list(getattr(D, c)) for c in COLS}
NS["DEFINITIVA"] = list(D.DEFINITIVA)


def correr(codigo):
    """Ejecuta una celda y devuelve el HTML de su salida (texto impreso, valor final y figuras)."""
    arbol = compile(codigo, "<celda>", "exec", flags=__import__("ast").PyCF_ONLY_AST)
    import ast
    cuerpo = arbol.body
    ultimo = None
    if cuerpo and isinstance(cuerpo[-1], ast.Expr):
        ultimo = ast.Expression(cuerpo.pop().value)
    buf = io.StringIO()
    salida = ""
    with contextlib.redirect_stdout(buf):
        exec(compile(ast.Module(cuerpo, []), "<celda>", "exec"), NS)
        valor = eval(compile(ultimo, "<celda>", "eval"), NS) if ultimo else None
    if buf.getvalue():
        salida += f"<pre>{html.escape(buf.getvalue())}</pre>"
    if valor is not None:
        if isinstance(valor, pd.DataFrame):
            salida += valor.to_html(classes="df", border=0, na_rep="NaN")
        elif isinstance(valor, pd.Series):
            salida += valor.to_frame().to_html(classes="df", border=0)
        else:
            salida += f"<pre>{html.escape(repr(valor))}</pre>"
    for n in plt.get_fignums():
        b = io.BytesIO()
        plt.figure(n).savefig(b, format="png", dpi=110, bbox_inches="tight")
        salida += f'<img src="data:image/png;base64,{base64.b64encode(b.getvalue()).decode()}">'
    plt.close("all")
    return salida


CSS = """
@page { size: A4; margin: 14mm 12mm; }
body { font-family: 'Segoe UI', Arial, sans-serif; color: #212121; font-size: 12px; }
header { border: 1px solid #000; display: grid; grid-template-columns: 1fr 1.4fr 1fr; text-align: center; margin-bottom: 14px; }
header div { padding: 10px; border-right: 1px solid #000; } header div:last-child { border: 0; text-align: left; }
h1 { font-size: 20px; margin: 18px 0 6px; } h2 { font-size: 15px; margin: 16px 0 4px; } p { margin: 4px 0; }
.celda { margin: 8px 0 12px; page-break-inside: avoid; }
.titulo { font-weight: 600; margin: 10px 0 3px; }
.codigo { background: #f5f5f5; border: 1px solid #e0e0e0; border-radius: 4px; padding: 6px 10px; font-family: Consolas, monospace; font-size: 11px; white-space: pre-wrap; }
.salida { padding: 4px 4px 0 14px; } .salida pre { margin: 2px 0; font-family: Consolas, monospace; font-size: 11px; white-space: pre-wrap; }
img { max-width: 100%; }
table.df { border-collapse: collapse; font-size: 10px; font-family: Arial, sans-serif; margin: 2px 0; }
table.df th, table.df td { padding: 3px 6px; text-align: right; white-space: nowrap; } table.df thead th { font-weight: 600; } table.df tbody th { text-align: left; font-weight: 700; }
"""


def pagina(titulo, subtitulo, bloques):
    cuerpo = ""
    for b in bloques:
        if b[0] == "h1":
            cuerpo += f"<h1>{html.escape(b[1])}</h1>"
        elif b[0] == "p":
            cuerpo += f"<p>{html.escape(b[1])}</p>"
        else:
            _, tit, codigo, mostrar = b
            salida = correr(codigo)
            cuerpo += (f'<div class="celda"><div class="titulo">{html.escape(tit)}</div>'
                       f'<div class="codigo">{html.escape(mostrar or codigo)}</div><div class="salida">{salida}</div></div>')
    return (f'<!doctype html><html lang="es"><head><meta charset="utf-8"><title>{html.escape(titulo)}</title><style>{CSS}</style></head><body>'
            f'<header><div><b>Universidad Tecnológica de Bolívar</b></div><div><b>FORMATO</b><br>LABORATORIOS DE<br>ESTADÍSTICA INFERENCIAL</div>'
            f'<div><b>CÓDIGO: XXXX</b><br>Versión: 01<br>Fecha: 08-17-2025</div></header>'
            f'<h1>{html.escape(titulo)}</h1><p>{html.escape(subtitulo)}</p>{cuerpo}</body></html>')


def imprimir(html_txt, nombre):
    ruta_html = os.path.join(TMP, nombre + ".html")
    with open(ruta_html, "w", encoding="utf-8") as f:
        f.write(html_txt)
    os.makedirs(SALIDA_DIR, exist_ok=True)
    pdf = os.path.join(SALIDA_DIR, nombre + ".pdf")
    subprocess.run([EDGE, "--headless", "--disable-gpu", "--no-pdf-header-footer", f"--print-to-pdf={pdf}", "file:///" + ruta_html.replace("\\", "/")],
                   check=True, capture_output=True)
    print("PDF:", pdf)


# ------------------------------------------------------------------ celdas
IMPORTS = "import numpy as np\nfrom scipy import stats\nimport pandas as pd"
CARGA = "# Definición de los datos (76 registros: CURSO, ASISTENCIA, PROGRAMA, EDAD, URBANO, PESO, ESTATURA, TRANSPORTE, SEXO, ESTRATO, GR_SANGUINEO)\ndata = {...}\n\n# Creación del DataFrame\ndf = pd.DataFrame(data)"


def celdas_base():
    """Pasos 1-3 de la guía: datos, resumen estadístico y nueva variable."""
    return [
        ("h1", "1. Datos"),
        ("c", "Importamos las librerías que necesitamos", "pass", IMPORTS),
        ("c", "Creación del DataFrame", "df = pd.DataFrame(data)", CARGA),
        ("c", "c. Accediendo al atributo shape, la cantidad de filas y columnas", "df.shape", None),
        ("c", "d. El atributo columns muestra el nombre de las variables", "df.columns", None),
        ("c", "f. df.info(): algunas variables numéricas aparecen como cadena", "df.info()", None),
        ("h1", "2. Resumen estadístico de los datos"),
        ("c", "a. Análisis descriptivo (todas las variables se consideran objetos)", "df.describe()", None),
        ("c", "b. Usando astype() cambiamos el tipo de las variables numéricas",
         'df["ASISTENCIA"]=df["ASISTENCIA"].astype(np.int64)\ndf["EDAD"]=df["EDAD"].astype(np.int64)\ndf["PESO"]=df["PESO"].astype(np.int64)\ndf["ESTATURA"]=df["ESTATURA"].astype(np.int64)', None),
        ("c", "c. info() muestra el tipo de las variables", "df.info()", None),
        ("c", "d. describe() calcula los estadísticos de las variables numéricas", "df.describe()", None),
        ("h1", "3. Ampliando el DataFrame - Ingresando una nueva variable"),
        ("c", "b. Se agrega al DataFrame la columna DEFINITIVA", 'df["DEFINITIVA"] = DEFINITIVA\ndf.head()', "DEFINITIVA = [4.5, 4.5, 1.5, ..., 3.6, 3.4]   # 76 notas\n\ndf[\"DEFINITIVA\"] = DEFINITIVA\ndf.head()"),
        ("c", "c. Descriptores numéricos de la data", "df.describe()", None),
    ]


def celdas_variable(v, n):
    """Pasos 4 (coeficiente de variación e IC de la media) para la variable v."""
    por_sexo = f"""print('{v} vs SEXO')
df2 = df.groupby('SEXO')['{v}'].agg(['mean', 'std', 'var', 'count'])
df2['coef_var(%)'] = round((df2['std'] / df2['mean']) * 100,1)
df2['std_mean'] = round(df2['std'] / np.sqrt(df2['count']),3)
df2"""
    por_estrato = f"""print('{v} vs ESTRATO')
df3 = df.groupby('ESTRATO')['{v}'].agg(['mean', 'std', 'var', 'count'])
df3['coef_var(%)'] = round((df3['std'] / df3['mean']) * 100,1)
df3['std_mean'] = round(df3['std'] / np.sqrt(df3['count']),3)
df3['critical_t'] = stats.t.ppf(0.975, df3['count'] - 1)
df3['Z -IC(μ) - 95%'] = df3.apply(lambda r: (round(r['mean'] - 1.96 * r['std_mean'], 2), round(r['mean'] + 1.96 * r['std_mean'], 2)), axis=1)
df3['t -IC(μ) - 95%'] = df3.apply(lambda r: (round(r['mean'] - r['critical_t'] * r['std_mean'], 2), round(r['mean'] + r['critical_t'] * r['std_mean'], 2)), axis=1)
df3"""
    graf = f"""fig, ax = plt.subplots(1, 2, figsize=(11, 4))
df['{v}'].plot.hist(bins=10, ax=ax[0], color='steelblue', edgecolor='white')
ax[0].set_title('Histograma de {v}'); ax[0].set_xlabel('{v}')
df.boxplot(column='{v}', by='SEXO', ax=ax[1])
ax[1].set_title('{v} por SEXO'); plt.suptitle('')
plt.show()"""
    return [
        ("h1", f"{n}. Descriptores numéricos — {v}"),
        ("c", f"a. Resumen de {v}", f"df['{v}'].describe()", None),
        ("c", f"b. Coeficiente de variación - Descriptores numéricos bivariados '{v} vs SEXO'", por_sexo, None),
        ("c", f"c. Coeficiente de variación - Intervalo de confianza para la media '{v} vs ESTRATO'", por_estrato, None),
        ("c", f"d. Gráficos de la variable cuantitativa {v}", graf, None),
    ]


def principal():
    # un solo DataFrame compartido: se construye una vez y los pasos 1-3 lo transforman, como en el notebook
    base = celdas_base()
    ent1 = base + celdas_variable("DEFINITIVA", 4)
    imprimir(pagina("Laboratorio 7. Estadística Inferencial - Intervalos de Confianza · Entregable 1",
                    "Trabajo realizado en el laboratorio: análisis exploratorio con intervalos de confianza (Python, Colab). Variable analizada: DEFINITIVA.", ent1),
             "Entregable 1 - Laboratorio 7")
    # Entregable 2: dos variables diferentes (el DataFrame ya está preparado por el entregable anterior)
    ent2 = [("h1", "Entregable 2 · Repetición de la experiencia con dos variables diferentes: PESO y ESTATURA")]
    ent2 += celdas_variable("PESO", 1) + celdas_variable("ESTATURA", 2)
    imprimir(pagina("Laboratorio 7. Estadística Inferencial - Intervalos de Confianza · Entregable 2",
                    "Se repite la experiencia del laboratorio con dos variables diferentes (PESO y ESTATURA). DataFrame df con los tipos ya convertidos (astype) y la columna DEFINITIVA.", ent2),
             "Entregable 2 - Laboratorio 7")


if __name__ == "__main__":
    principal()
