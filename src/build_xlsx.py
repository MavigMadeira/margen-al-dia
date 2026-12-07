import json
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import LineChart, BarChart, Reference
from openpyxl.utils import get_column_letter as L

D = json.load(open("data.json"))
ING, DISH, HIST, MONTHS = D["ing"], D["dish"], D["hist"], D["months"]
NOV = 23
F = "Arial"
HFILL = PatternFill("solid", fgColor="1F1F1F")
HFONT = Font(name=F, bold=True, color="FFFFFF", size=10)
BASE = Font(name=F, size=10)
INP = Font(name=F, size=10, color="0000FF")
LINK = Font(name=F, size=10, color="008000")
BOLD = Font(name=F, size=10, bold=True)
TOTF = PatternFill("solid", fgColor="F2F2F2")
EUR = '#,##0.00 €;-#,##0.00 €;"-"'
EUR0 = '#,##0 €;-#,##0 €;"-"'
PCT = '0.0%;-0.0%;"-"'
PTS = '+0.0" pts";-0.0" pts";"-"'
INT = '#,##0;-#,##0;"-"'
thin = Border(bottom=Side(style="thin", color="D9D9D9"))

wb = Workbook()

def sheet(name, headers, widths):
    ws = wb.create_sheet(name)
    for j, h in enumerate(headers, 1):
        c = ws.cell(1, j, h); c.font = HFONT; c.fill = HFILL
        c.alignment = Alignment(wrap_text=True, vertical="center")
        ws.column_dimensions[L(j)].width = widths[j-1]
    ws.row_dimensions[1].height = 30
    ws.freeze_panes = "A2"
    return ws

def put(ws, r, c, v, font=BASE, fmt=None):
    cell = ws.cell(r, c, v); cell.font = font
    if fmt: cell.number_format = fmt
    cell.border = thin
    return cell

# Léeme
ws = wb.active; ws.title = "Léeme"
ws.column_dimensions["A"].width = 110
lines = [
 ("Taberna Mar i Muntanya: márgenes, histórico y previsión", Font(name=F, size=14, bold=True)),
 ("Datos de ejemplo creados para un prototipo de producto (candidatura AI Product Maker, Lucas Mavignier Madeira). No son datos reales.", BASE),
 ("", BASE),
 ("Pestañas", BOLD),
 ("Ingredientes: precio de compra de octubre y noviembre de 2026 y estado del documento que lo respalda.", BASE),
 ("Escandallos: cantidad de cada ingrediente por ración. El coste se calcula con los precios de Ingredientes.", BASE),
 ("Margen noviembre: margen por plato con las ventas de noviembre y los precios de octubre y noviembre.", BASE),
 ("Histórico mensual: raciones, PV y coste por ración de cada plato, de diciembre de 2024 a noviembre de 2026.", BASE),
 ("Resumen mensual: ventas, coste y margen por mes, con los tres meses de previsión al final.", BASE),
 ("Previsión: diciembre 2026 a febrero 2027.", BASE),
 ("Ingeniería de menú: popularidad y margen de contribución de sep. a nov. 2026 (método Kasavana y Smith).", BASE),
 ("Sugerencias: acciones derivadas de estos datos, con impacto estimado.", BASE),
 ("", BASE),
 ("Cómo leerlo", BOLD),
 ("Texto azul: datos de entrada que puedes cambiar (precios, cantidades, raciones, PV). Texto negro: fórmulas. Texto verde: vínculos a otra pestaña.", BASE),
 ("Importes sin IVA. Solo comida: no incluye bebidas, personal ni gastos fijos.", BASE),
 ("Previsión: raciones del mismo mes del año anterior × tendencia (raciones de sep.–nov. 2026 / sep.–nov. 2025) de cada plato, con los precios de noviembre de 2026.", BASE),
 ("Coste por ración del histórico: calculado con el precio de compra de cada mes (inflación de ingredientes y temporada del tomate y la verdura).", BASE),
]
for i, (t, f) in enumerate(lines, 1):
    c = ws.cell(i, 1, t); c.font = f; c.alignment = Alignment(wrap_text=True)

# Ingredientes
wi = sheet("Ingredientes", ["Ingrediente", "Unidad", "Precio oct 26 (€)", "Precio nov 26 (€)", "Variación", "Documento de noviembre"], [32, 10, 16, 16, 12, 24])
ING_ROW = {}
for r, (k, v) in enumerate(ING.items(), 2):
    n, u, oc, nv, doc, _ = v
    ING_ROW[k] = r
    put(wi, r, 1, n); put(wi, r, 2, u)
    put(wi, r, 3, oc, INP, EUR); put(wi, r, 4, nv, INP, EUR)
    put(wi, r, 5, f"=IFERROR(D{r}/C{r}-1,0)", fmt=PCT)
    put(wi, r, 6, "Por revisar" if doc else "Verificado")
NI = len(ING) + 1
wi.cell(NI + 2, 1, "Precios sin IVA. 'Por revisar': factura leída con poca confianza, sin albarán o sin factura del mes.").font = Font(name=F, size=9, italic=True)

# Escandallos
we = sheet("Escandallos", ["Plato", "Ingrediente", "Cantidad por ración", "Unidad", "Precio oct (€)", "Precio nov (€)", "Coste oct (€)", "Coste nov (€)"], [26, 30, 12, 10, 13, 13, 13, 13])
r = 2
for d in DISH:
    for k, q in d[4].items():
        put(we, r, 1, d[0]); put(we, r, 2, ING[k][0])
        put(we, r, 3, q, INP, "0.000")
        rng = f"Ingredientes!$A$2:$A${NI}"
        put(we, r, 4, f"=INDEX(Ingredientes!$B$2:$B${NI},MATCH(B{r},{rng},0))", LINK)
        put(we, r, 5, f"=INDEX(Ingredientes!$C$2:$C${NI},MATCH(B{r},{rng},0))", LINK, EUR)
        put(we, r, 6, f"=INDEX(Ingredientes!$D$2:$D${NI},MATCH(B{r},{rng},0))", LINK, EUR)
        put(we, r, 7, f"=C{r}*E{r}", fmt=EUR); put(we, r, 8, f"=C{r}*F{r}", fmt=EUR)
        r += 1
NE = r - 1

# Margen noviembre
wm = sheet("Margen noviembre", ["Plato", "PV sin IVA (€)", "Raciones nov 26", "Coste ración oct (€)", "Coste ración nov (€)", "Margen oct", "Margen nov", "Variación", "Ventas nov (€)", "Coste producto nov (€)", "Beneficio bruto nov (€)"], [26, 12, 12, 13, 13, 11, 11, 11, 14, 14, 15])
nov_units = {h["d"]: h["u"] for h in HIST if h["m"] == NOV}
for r, d in enumerate(DISH, 2):
    put(wm, r, 1, d[0]); put(wm, r, 2, d[1], INP, EUR); put(wm, r, 3, nov_units[d[0]], INP, INT)
    put(wm, r, 4, f"=SUMIFS(Escandallos!$G$2:$G${NE},Escandallos!$A$2:$A${NE},A{r})", LINK, EUR)
    put(wm, r, 5, f"=SUMIFS(Escandallos!$H$2:$H${NE},Escandallos!$A$2:$A${NE},A{r})", LINK, EUR)
    put(wm, r, 6, f"=1-D{r}/B{r}", fmt=PCT); put(wm, r, 7, f"=1-E{r}/B{r}", fmt=PCT)
    put(wm, r, 8, f"=(G{r}-F{r})*100", fmt=PTS)
    put(wm, r, 9, f"=B{r}*C{r}", fmt=EUR0); put(wm, r, 10, f"=E{r}*C{r}", fmt=EUR0); put(wm, r, 11, f"=I{r}-J{r}", fmt=EUR0)
NM = len(DISH) + 1; t = NM + 1
put(wm, t, 1, "Total", BOLD); put(wm, t, 3, f"=SUM(C2:C{NM})", BOLD, INT)
put(wm, t, 6, f"=1-SUMPRODUCT(D2:D{NM},C2:C{NM})/I{t}", BOLD, PCT)
put(wm, t, 7, f"=1-J{t}/I{t}", BOLD, PCT); put(wm, t, 8, f"=(G{t}-F{t})*100", BOLD, PTS)
for c in (9, 10, 11): put(wm, t, c, f"=SUM({L(c)}2:{L(c)}{NM})", BOLD, EUR0)
for c in range(1, 12): wm.cell(t, c).fill = TOTF
wm.cell(t + 2, 1, "Margen oct: mismas raciones de noviembre con precios de octubre, para aislar el efecto de los precios de compra.").font = Font(name=F, size=9, italic=True)

# Histórico mensual
wh = sheet("Histórico mensual", ["Mes", "Plato", "Raciones", "PV sin IVA (€)", "Coste ración (€)", "Ventas (€)", "Coste producto (€)", "Beneficio bruto (€)"], [10, 26, 10, 12, 13, 13, 14, 15])
for r, h in enumerate(HIST, 2):
    put(wh, r, 1, MONTHS[h["m"]]); put(wh, r, 2, h["d"])
    put(wh, r, 3, h["u"], INP, INT); put(wh, r, 4, h["pv"], INP, EUR); put(wh, r, 5, h["c"], INP, EUR)
    put(wh, r, 6, f"=C{r}*D{r}", fmt=EUR0); put(wh, r, 7, f"=C{r}*E{r}", fmt=EUR0); put(wh, r, 8, f"=F{r}-G{r}", fmt=EUR0)
NH = len(HIST) + 1
wh.auto_filter.ref = f"A1:H{NH}"
HA, HB, HC = f"'Histórico mensual'!$A$2:$A${NH}", f"'Histórico mensual'!$B$2:$B${NH}", f"'Histórico mensual'!$C$2:$C${NH}"

# Previsión
wp = sheet("Previsión", ["Mes previsto", "Plato", "Raciones mismo mes año anterior", "Tendencia del plato", "Raciones previstas", "PV sin IVA (€)", "Coste ración nov (€)", "Ventas previstas (€)", "Coste producto previsto (€)", "Beneficio bruto previsto (€)"], [12, 26, 14, 12, 12, 12, 13, 14, 15, 15])
FCM = [("dic 26", "dic 25"), ("ene 27", "ene 26"), ("feb 27", "feb 26")]
def s3(months):
    return "+".join(f'SUMIFS({HC},{HA},"{m}",{HB},B{{r}})' for m in months)
r = 2
for fm, ly in FCM:
    for i, d in enumerate(DISH):
        mr = i + 2
        put(wp, r, 1, fm); put(wp, r, 2, d[0])
        put(wp, r, 3, f'=SUMIFS({HC},{HA},"{ly}",{HB},B{r})', LINK, INT)
        num = s3(["sep 26", "oct 26", "nov 26"]).format(r=r); den = s3(["sep 25", "oct 25", "nov 25"]).format(r=r)
        put(wp, r, 4, f"=IFERROR(({num})/({den}),1)", fmt="0.00x")
        put(wp, r, 5, f"=ROUND(C{r}*D{r},0)", fmt=INT)
        put(wp, r, 6, f"='Margen noviembre'!B{mr}", LINK, EUR); put(wp, r, 7, f"='Margen noviembre'!E{mr}", LINK, EUR)
        put(wp, r, 8, f"=E{r}*F{r}", fmt=EUR0); put(wp, r, 9, f"=E{r}*G{r}", fmt=EUR0); put(wp, r, 10, f"=H{r}-I{r}", fmt=EUR0)
        r += 1
NP = r - 1
wp.cell(NP + 2, 1, "Tendencia = raciones sep.–nov. 2026 / raciones sep.–nov. 2025 de cada plato. Precios: los de noviembre de 2026 se mantienen.").font = Font(name=F, size=9, italic=True)

# Resumen mensual
wr = sheet("Resumen mensual", ["Mes", "Tipo", "Raciones", "Ventas (€)", "Coste producto (€)", "Margen bruto", "Beneficio bruto (€)"], [10, 11, 11, 14, 15, 12, 15])
r = 2
for m in MONTHS:
    put(wr, r, 1, m); put(wr, r, 2, "Real")
    put(wr, r, 3, f'=SUMIFS({HC},{HA},A{r})', LINK, INT)
    put(wr, r, 4, f"=SUMIFS('Histórico mensual'!$F$2:$F${NH},{HA},A{r})", LINK, EUR0)
    put(wr, r, 5, f"=SUMIFS('Histórico mensual'!$G$2:$G${NH},{HA},A{r})", LINK, EUR0)
    put(wr, r, 6, f"=IFERROR(1-E{r}/D{r},0)", fmt=PCT); put(wr, r, 7, f"=D{r}-E{r}", fmt=EUR0); r += 1
PA = f"'Previsión'!$A$2:$A${NP}"
for fm, _ in FCM:
    put(wr, r, 1, fm); put(wr, r, 2, "Previsión")
    put(wr, r, 3, f"=SUMIFS('Previsión'!$E$2:$E${NP},{PA},A{r})", LINK, INT)
    put(wr, r, 4, f"=SUMIFS('Previsión'!$H$2:$H${NP},{PA},A{r})", LINK, EUR0)
    put(wr, r, 5, f"=SUMIFS('Previsión'!$I$2:$I${NP},{PA},A{r})", LINK, EUR0)
    put(wr, r, 6, f"=IFERROR(1-E{r}/D{r},0)", fmt=PCT); put(wr, r, 7, f"=D{r}-E{r}", fmt=EUR0)
    for c in range(1, 8): wr.cell(r, c).fill = PatternFill("solid", fgColor="FFF2CC")
    r += 1
NR = r - 1
ch = BarChart(); ch.title = "Ventas de comida por mes (las tres últimas, previsión)"; ch.y_axis.title = "€"
ch.add_data(Reference(wr, min_col=4, min_row=1, max_row=NR), titles_from_data=True)
ch.set_categories(Reference(wr, min_col=1, min_row=2, max_row=NR))
ch.height, ch.width = 8, 24; ch.roundedCorners = False; ch.legend = None
ch.title.overlay = False; ch.y_axis.title.overlay = False
ch.x_axis.delete = False; ch.y_axis.delete = False
wr.add_chart(ch, "I2")
lc = LineChart(); lc.title = "Margen bruto por mes"
lc.add_data(Reference(wr, min_col=6, min_row=1, max_row=NR), titles_from_data=True)
lc.set_categories(Reference(wr, min_col=1, min_row=2, max_row=NR))
lc.height, lc.width = 8, 24; lc.roundedCorners = False; lc.legend = None; lc.title.overlay = False
lc.y_axis.number_format = "0%"; lc.x_axis.delete = False; lc.y_axis.delete = False
wr.add_chart(lc, "I20")

# Ingeniería de menú
wg = sheet("Ingeniería de menú", ["Plato", "Raciones sep–nov 26", "% de raciones", "Margen de contribución por ración (€)", "Categoría"], [26, 14, 12, 18, 20])
core = [d for d in DISH if d[0] not in ("Gazpacho", "Helado artesano", "Crema catalana")]
for r, d in enumerate(core, 2):
    mr = [x[0] for x in DISH].index(d[0]) + 2
    put(wg, r, 1, d[0])
    put(wg, r, 2, "=" + "+".join(f'SUMIFS({HC},{HA},"{m}",{HB},A{r})' for m in ("sep 26", "oct 26", "nov 26")), LINK, INT)
    put(wg, r, 4, f"='Margen noviembre'!B{mr}-'Margen noviembre'!E{mr}", LINK, EUR)
NG = len(core) + 1
for r in range(2, NG + 1):
    put(wg, r, 3, f"=B{r}/SUM($B$2:$B${NG})", fmt=PCT)
    put(wg, r, 5, f'=IF(AND(C{r}>=$B${NG+3},D{r}>=$B${NG+4}),"Estrella",IF(C{r}>=$B${NG+3},"Caballo de batalla",IF(D{r}>=$B${NG+4},"Enigma","Perro")))')
put(wg, NG + 3, 1, "Umbral de popularidad (70 % de 1/n)", BOLD); put(wg, NG + 3, 2, f"=0.7/COUNTA(A2:A{NG})", fmt=PCT)
put(wg, NG + 4, 1, "Margen de contribución medio ponderado", BOLD); put(wg, NG + 4, 2, f"=SUMPRODUCT(B2:B{NG},D2:D{NG})/SUM(B2:B{NG})", fmt=EUR)
wg.cell(NG + 6, 1, "Estrella: popular y rentable, mantener. Caballo de batalla: popular y poco rentable, revisar precio o receta. Enigma: rentable y poco pedido, dar visibilidad. Perro: ni una cosa ni otra. Postres y platos de temporada se analizan aparte.").font = Font(name=F, size=9, italic=True)
wg.cell(NG + 6, 1).alignment = Alignment(wrap_text=True); wg.merge_cells(start_row=NG + 6, start_column=1, end_row=NG + 6, end_column=5); wg.row_dimensions[NG + 6].height = 42

# Sugerencias
wsg = sheet("Sugerencias", ["#", "Tema", "Sugerencia", "Lo que dicen los datos", "Qué hacer", "Impacto estimado (€/mes)"], [4, 12, 40, 60, 60, 14])
for r, s in enumerate(D["sug"], 2):
    for c, v in enumerate([r - 1, s["k"], s["t"], s["x"], s["a"]], 1):
        cell = put(wsg, r, c, v); cell.alignment = Alignment(wrap_text=True, vertical="top")
    put(wsg, r, 6, s["v"] if s["v"] else "-", INP, EUR0).alignment = Alignment(vertical="top")
    wsg.row_dimensions[r].height = 80
wsg.cell(len(D["sug"]) + 3, 1, "Impactos aproximados con las ventas de noviembre de 2026; no se suman entre sí.").font = Font(name=F, size=9, italic=True)

wb.save("Margenes_y_prevision_Taberna_Mar_i_Muntanya.xlsx")
print("ok")
