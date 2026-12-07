"""Single source of sample data for the prototype page and the Excel file."""
import json, math, random

random.seed(7)
MONTHS = []  # (year, month)
y, m = 2024, 12
for _ in range(24):
    MONTHS.append((y, m)); m += 1
    if m == 13: y, m = y + 1, 1
MES = ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"]
label = lambda ym: f"{MES[ym[1]-1]} {str(ym[0])[2:]}"
FC = [(2026, 12), (2027, 1), (2027, 2)]

ING = {
 "salmon": ["Salmón fresco", "kg", 18.5, 21.9, "d1", 1.0],
 "pulpo": ["Pulpo cocido", "kg", 24, 26.5, "d2", 1.0],
 "aceite": ["Aceite de oliva virgen extra", "l", 7.8, 8.9, None, 1.0],
 "gambas": ["Gamba roja", "kg", 14, 15.2, None, 1.0],
 "pan": ["Pan de coca", "ud", .35, .38, "d3", 1.0],
 "patata": ["Patata", "kg", .95, .92, None, 1.0],
 "tomate": ["Tomate de colgar", "kg", 2.1, 1.85, None, "tomato"],
 "jamon": ["Jamón ibérico", "kg", 32, 32, None, 1.0],
 "huevos": ["Huevos L", "docena", 2.6, 2.6, None, 1.0],
 "arroz": ["Arroz bomba", "kg", 2.4, 2.4, None, 1.0],
 "leche": ["Leche entera", "l", .95, .95, None, 1.0],
 "harina": ["Harina", "kg", .8, .8, None, 1.0],
 "ternera": ["Lomo bajo de ternera", "kg", 22, 22.6, None, 1.0],
 "calamar": ["Calamar limpio", "kg", 9.2, 9.6, None, 1.0],
 "burrata": ["Burrata 125 g", "ud", 2.9, 2.9, None, 1.0],
 "helado": ["Base de helado artesano", "l", 6.4, 6.4, None, 1.0],
 "azucar": ["Azúcar", "kg", 1.1, 1.1, None, 1.0],
 "pepino": ["Pepino y pimiento", "kg", 1.6, 1.9, None, "tomato"],
}
# name, PV, Nov-26 units, profile, recipe
DISH = [
 ["Entrecot con patatas", 24, 260, "n", {"ternera": .32, "patata": .2, "aceite": .04}],
 ["Salmón a la plancha", 18.5, 240, "n", {"salmon": .2, "aceite": .02, "patata": .15}],
 ["Pulpo a la gallega", 22, 150, "n", {"pulpo": .25, "aceite": .03, "patata": .2}],
 ["Calamares a la romana", 12, 420, "n", {"calamar": .22, "harina": .04, "aceite": .06}],
 ["Burrata con tomate", 13, 300, "s", {"burrata": 1, "tomate": .18, "aceite": .02}],
 ["Arroz de gambas", 19, 240, "w", {"arroz": .12, "gambas": .2, "aceite": .04, "tomate": .08}],
 ["Pan con tomate", 4.5, 520, "n", {"pan": 2, "tomate": .12, "aceite": .02}],
 ["Patatas bravas", 6.5, 640, "n", {"patata": .3, "aceite": .05, "tomate": .05}],
 ["Tortilla de patatas", 8, 380, "n", {"huevos": .5, "patata": .25, "aceite": .06}],
 ["Croquetas de jamón", 9, 450, "w", {"jamon": .08, "leche": .25, "harina": .06, "aceite": .06}],
 ["Gazpacho", 7, 70, "S", {"tomate": .3, "pepino": .12, "aceite": .03, "pan": .5}],
 ["Helado artesano", 6, 90, "S", {"helado": .15}],
 ["Crema catalana", 6.5, 260, "W", {"leche": .15, "huevos": .25, "azucar": .04}],
]
TRAFFIC = [.82, .85, .95, 1.0, 1.06, 1.14, 1.22, 1.12, 1.06, 1.0, .9, 1.02]
SEAS = {
 "n": [1]*12,
 "s": [.7, .72, .85, .95, 1.1, 1.3, 1.4, 1.4, 1.2, 1.0, .8, .72],
 "w": [1.15, 1.12, 1.05, .98, .92, .85, .8, .82, .9, 1.0, 1.1, 1.18],
 "S": [.3, .35, .55, .85, 1.25, 1.9, 2.4, 2.4, 1.6, .9, .45, .3],
 "W": [1.6, 1.45, 1.15, .9, .6, .4, .3, .3, .55, .9, 1.3, 1.65],
}
TOMATO = [1.2, 1.18, 1.1, 1.0, .9, .8, .75, .75, .85, 1.0, 1.1, 1.18]
GROWTH = 1.005  # +0.5 % per month (about +6 % a year)
NOV = 23  # index of Nov 2026

def price(k, i):
    n, u, oc, nv, doc, sf = ING[k]
    ym = MONTHS[i] if i < 24 else None
    if i == NOV: return nv
    mon = MONTHS[i][1]
    infl = 0.95 + 0.05 * i / 22
    f = (TOMATO[mon-1] / TOMATO[9]) if sf == "tomato" else 1
    return round(oc * infl * f, 2)

hist = []  # per month per dish
for i, ym in enumerate(MONTHS):
    for d in DISH:
        nm, pv, nu, prof, rec = d
        base = nu / (TRAFFIC[10] * SEAS[prof][10])
        noise = 1 + random.uniform(-.035, .035) if i != NOV else 1
        u = round(base * TRAFFIC[ym[1]-1] * SEAS[prof][ym[1]-1] * GROWTH ** (i - NOV) * noise)
        cost = round(sum(q * price(k, i) for k, q in rec.items()), 4)
        hist.append({"m": i, "d": nm, "u": u, "pv": pv, "c": cost})

def H(i, nm): return next(h for h in hist if h["m"] == i and h["d"] == nm)
def tot(i):
    s = sum(h["u"]*h["pv"] for h in hist if h["m"] == i); c = sum(h["u"]*h["c"] for h in hist if h["m"] == i)
    return s, c
monthly = []
for i, ym in enumerate(MONTHS):
    s, c = tot(i); monthly.append({"lab": label(ym), "s": round(s), "c": round(c), "mg": round(1-c/s, 4)})

# forecast: same month last year x YoY ratio of last 3 months, Nov-26 prices
fc = []
for j, ym in enumerate(FC):
    last = MONTHS.index((ym[0]-1, ym[1]))
    rows = []
    for d in DISH:
        nm, pv = d[0], d[1]
        r = sum(H(i, nm)["u"] for i in (21, 22, 23)) / sum(H(i, nm)["u"] for i in (9, 10, 11))
        u = round(H(last, nm)["u"] * r)
        rows.append({"d": nm, "u": u, "ly": H(last, nm)["u"], "r": round(r, 3), "pv": pv, "c": H(NOV, nm)["c"]})
    s = sum(x["u"]*x["pv"] for x in rows); c = sum(x["u"]*x["c"] for x in rows)
    fc.append({"lab": label(ym), "rows": rows, "s": round(s), "c": round(c), "mg": round(1-c/s, 4)})

# menu engineering on Sep-Nov 26
SEASONAL = ("Gazpacho", "Helado artesano", "Crema catalana")
me = []
for d in DISH:
    if d[0] in SEASONAL: continue
    nm, pv = d[0], d[1]
    u = sum(H(i, nm)["u"] for i in (21, 22, 23)); cm = pv - H(NOV, nm)["c"]
    me.append({"d": nm, "u": u, "cm": round(cm, 2), "pv": pv})
TU = sum(x["u"] for x in me); avgcm = sum(x["u"]*x["cm"] for x in me) / TU
popth = .7 / len(me)
for x in me:
    hp = x["u"]/TU >= popth; hc = x["cm"] >= avgcm
    x["cat"] = "Estrella" if hp and hc else "Caballo de batalla" if hp else "Enigma" if hc else "Perro"
    x["share"] = round(x["u"]/TU, 4)

def peak(nm):
    vals = [(H(i, nm)["u"], i) for i in range(12, 24)]
    return max(vals)
eur = lambda v, d=0: f"{v:,.{d}f} €".replace(",", "X").replace(".", ",").replace("X", ".")
num = lambda v: f"{v:,.0f}".replace(",", ".")
pc = lambda v, d=0: f"{v*100:.{d}f} %".replace(".", ",")

sug = []
# 1 seasonal dessert/soup
hel, gaz, cre = "Helado artesano", "Gazpacho", "Crema catalana"
hp_, hpi = peak(hel); hn = H(NOV, hel)["u"]; hdec = fc[0]["rows"][11]["u"]
cdec = fc[0]["rows"][12]["u"]; cn = H(NOV, cre)["u"]
sug.append({"t": "Ajusta la carta a la temporada: helado y gazpacho fuera, crema catalana dentro",
 "k": "Temporada",
 "x": f"El helado pasó de {hp_} raciones en {label(MONTHS[hpi])} a {hn} en noviembre ({pc(hn/hp_-1)}), y el gazpacho cae igual. Para diciembre se esperan unas {hdec} raciones de helado y {fc[0]['rows'][10]['u']} de gazpacho, mientras la crema catalana sube a unas {cdec}.",
 "a": f"Compra base de helado por semana y no por mes, y saca el gazpacho de noviembre a marzo. Destaca la crema catalana: deja {eur(6.5-H(NOV,cre)['c'],2)} por ración, y cada ración que sustituye a un helado suma margen sin mermas de producto.",
 "v": None})
# 2 plowhorse price nudge
ph = sorted([x for x in me if x["cat"] == "Caballo de batalla"], key=lambda x: x["cm"]/x["pv"])
if ph:
    p = ph[0]; mu = H(NOV, p["d"])["u"]
    sug.append({"t": f"{p['d']}: se vende mucho y deja poco, sube 0,50 €",
     "k": "Precio", "x": f"Es de lo más pedido ({num(p['u'])} raciones en tres meses) pero deja {eur(p['cm'],2)} por ración ({pc(p['cm']/p['pv'],1)} de margen), por debajo de la media de la carta ({eur(avgcm,2)}).",
     "a": f"Subir 0,50 € el PV apenas se nota en un plato tan pedido y suma unos {eur(.5*mu)} al mes con las ventas de noviembre.", "v": round(.5*mu)})
# 3 puzzle push
pz = sorted([x for x in me if x["cat"] == "Enigma"], key=lambda x: -x["cm"])
if pz:
    p = pz[0]
    sug.append({"t": f"{p['d']}: deja mucho y se pide poco, hazlo visible",
     "k": "Promoción", "x": f"Deja {eur(p['cm'],2)} por ración, de los mejores márgenes en euros, pero solo es el {pc(p['share'],1)} de las raciones.",
     "a": f"Ponlo arriba en la carta y pide a sala que lo recomiende. Con 40 raciones más al mes son unos {eur(40*p['cm'])} más de beneficio bruto.", "v": round(40*p["cm"])})
# 4 biggest margin loss
def mgm(nm, i): h = H(i, nm); return 1 - h["c"]/h["pv"]
lossd = min([d[0] for d in DISH], key=lambda nm: mgm(nm, NOV) - mgm(nm, 22))
p = next(x for x in me if x["d"] == lossd) if lossd not in SEASONAL else None
o = mgm(lossd, 22); pv0 = H(NOV, lossd)["pv"]; dc = H(NOV, lossd)["c"] - H(22, lossd)["c"]
np_ = math.ceil((pv0 + dc)*10)/10; need = math.ceil(H(NOV, lossd)["c"]/(1-o)*10)/10
sug.append({"t": f"{lossd}: el plato que más margen ha perdido, sube {eur(np_-pv0,2)}",
 "k": "Precio", "x": f"Pasó de {pc(o,1)} a {pc(mgm(lossd, NOV),1)} de margen en un mes: el coste por ración subió {eur(dc,2)}. Ese precio sale de una factura que la IA leyó con poca confianza.",
 "a": f"Confirma primero la factura de Pescados Ronda. Si el precio es correcto, sube el PV a {eur(np_,2)} para ganar los mismos euros por ración que en octubre. Mantener el mismo porcentaje exigiría {eur(need,2)}, demasiado para la carta.",
 "v": round((np_ - pv0) * H(NOV, lossd)["u"])})
# 5 supplier
ac = (ING["aceite"][3]-ING["aceite"][2]) * sum(q*H(NOV, d[0])["u"] for d in DISH for k, q in d[4].items() if k == "aceite")
sug.append({"t": "Aceite: el ingrediente que más ha subido en euros, negocia o cambia de formato",
 "k": "Compras", "x": f"El aceite subió de {eur(ING['aceite'][2],2)} a {eur(ING['aceite'][3],2)} por litro y está en casi todos los platos: son {eur(ac)} más al mes.",
 "a": "Pide precio por garrafa de 25 l o compromiso trimestral a dos proveedores. Recuperar la mitad de la subida ya vale más que cualquier cambio de carta.", "v": round(ac/2)})
# 6 forecast purchasing
dec = fc[0]
kg = {k: sum(q*r["u"] for r in dec["rows"] for d in DISH if d[0] == r["d"] for kk, q in d[4].items() if kk == k) for k in ("salmon", "pulpo", "gambas", "helado")}
sug.append({"t": "Compra de diciembre según la previsión, no según el mes pasado",
 "k": "Previsión", "x": f"La previsión de diciembre es de {num(sum(r['u'] for r in dec['rows']))} raciones y {eur(dec['s'])} en ventas de comida.",
 "a": f"Planifica unos {kg['salmon']:.0f} kg de salmón, {kg['pulpo']:.0f} kg de pulpo y {kg['gambas']:.0f} kg de gamba, y solo {kg['helado']:.0f} l de base de helado. Menos producto parado y menos merma.", "v": None})

data = {"months": [label(m) for m in MONTHS], "monthly": monthly, "fc": fc, "me": me, "avgcm": round(avgcm, 2), "sug": sug,
        "hist": hist, "ing": ING, "dish": DISH}
json.dump(data, open("data.json", "w"), ensure_ascii=False)
if __name__ == "__main__":
    for x in monthly: print(x)
    for f in fc: print(f["lab"], f["s"], f["mg"])
    for x in me: print(x["d"], x["u"], x["cm"], x["cat"])
    print("avgcm", round(avgcm, 2))
    for s in sug: print("-", s["t"], "|", s["x"], "|", s["a"], s["v"])
