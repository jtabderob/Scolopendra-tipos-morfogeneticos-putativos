#!/usr/bin/env python3
"""Builds deliverables 1.2 (catalog of putative morpho-genetic types) and
1.3 (tabulator of mutational distances) from the final (v3) outputs."""
import csv, re, os, collections, openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

R = "/home/claude/jtabderob"
REC = os.environ.get("REC", "/home/claude/v4/res/v4/recon")
GAP = os.environ.get("GAP", "/home/claude/v4/res/v4/gap")
OUT = os.environ.get("OUT", "/home/claude/prod/out_v4")
os.makedirs(OUT, exist_ok=True)
MARC = ["COI", "16S", "28Sa", "28Sb"]
MNAME = {"COI": "COI", "16S": "16S", "28Sa": "28S-1", "28Sb": "28S-2"}
HEAD = PatternFill("solid", fgColor="DDE7F0")

def tsv(p):
    return list(csv.DictReader(open(p, encoding="utf-8"), delimiter="\t"))

def num(x):
    try:
        v = float(x)
        return 0.0 if abs(v) < 5e-5 else v
    except (TypeError, ValueError):
        return None

def pct(x):
    v = num(x)
    return None if v is None else round(100 * v, 2)

# ---------------- ChiloBase list (+ especies posteriores a 2015, marcadas con *) ----------------
wb = openpyxl.load_workbook(os.environ.get("LISTA", "/home/claude/prod/src/especies_validas_v2.xlsx"))
ws = wb.active
chilo = collections.OrderedDict()
for row in ws.iter_rows(min_row=3):
    name = row[1].value
    if not isinstance(name, str) or not name.strip().startswith("S."):
        continue
    name = name.replace("\xa0", " ").strip()
    post = name.endswith("*")
    name = name.rstrip("*").strip()
    if name == "S. subcrostalis":
        name = "S. subcrustalis"        # grafía de GenBank; ChiloBase escribe subcrostalis
    gb = {mk: row[i].fill.fgColor.rgb == "FFCCF4C6" for i, mk in zip(range(2, 6), ["COI", "16S", "28S", "18S"])}
    chilo[name] = {"distribucion": (row[6].value or "").strip() if isinstance(row[6].value, str) else "", "genbank": gb, "post2015": post}

# ---------------- molecular data ----------------
seqs = {}      # marker -> list of rows
for m in MARC:
    seqs[m] = [d for d in tsv(f"{REC}/{m}_MOTUs_por_secuencia.tsv") if d["especie_nominal"] != "OUTGROUP"]
n_seq = {m: collections.Counter(d["especie_nominal"] for d in seqs[m]) for m in MARC}

estado = {m: {} for m in MARC}          # marker -> species -> method -> (estado, nMOTUs)
for m in MARC:
    for d in tsv(f"{REC}/{m}_estado_por_especie.tsv"):
        estado[m].setdefault(d["especie_nominal"], {})[d["metodo"]] = (d["estado"], int(d["n_MOTUs"]))

socios = {m: collections.defaultdict(lambda: collections.defaultdict(set)) for m in MARC}
for m in MARC:
    for d in tsv(f"{REC}/{m}_taxones_que_comparten_MOTU.tsv"):
        socios[m][d["taxon_A"]][d["metodo"]].add(d["taxon_B"])
        socios[m][d["taxon_B"]][d["metodo"]].add(d["taxon_A"])

gap_sp = {m: {d["especie"]: d for d in tsv(f"{GAP}/{m}_gap_especies.tsv")} for m in MARC}
gap_lin = {m: tsv(f"{GAP}/{m}_gap_linajes.tsv") for m in MARC}

GMYC_OK = {"28Sb"}          # v4: GMYC sólo informativo en 28S-2
METODOS = {m: [x for x in ("bPTP", "ASAP") if x in seqs[m][0]] for m in MARC}   # 16S: sólo bPTP
# Métodos no degenerados por marcador: MOTUs >= 0.5 × especies nominales (los que fusionan casi todo no aportan señal de límites)
RES = {(d["marcador"], d["metodo"]): d for d in tsv(f"{REC}/resumen_MOTUs.tsv")}
INFORM = {m: [x for x in METODOS[m] + (["GMYC"] if m in GMYC_OK else [])
              if (m, x) in RES and int(RES[(m, x)]["MOTUs_ingroup"]) >= 0.5 * int(RES[(m, x)]["especies_nominales"])] for m in MARC}
print("métodos informativos:", INFORM)

# label history: re-identifications and exclusions (Tables S1, S2)
NOTAS = {
    "S. mutilans": "95 accesiones COI reidentificadas desde S. subspinipes (MG991680–742, Han et al. 2018; KX525589–618 y JF700178–179, centípedo medicinal chino). ChiloBase (2016) la trata como S. subspinipes mutilans y Siriwut et al. (2016) como sinónimo de S. subspinipes; Han et al. (2018) la separan con morfología y COI. LC504087 (Japón) y AB612892 (Taiwán), depositadas como S. subspinipes, caen con S. mutilans.",
    "S. dehaani": "2 accesiones COI reidentificadas desde S. japonica (PX245700–701).",
    "S. subspinipes": "95 accesiones COI depositadas como S. subspinipes pasaron a S. mutilans; trinomiales armonizados a binomios.",
    "S. japonica": "Excluida OR906056 (<80% con cualquier Scolopendra); PX245700–701 pasaron a S. dehaani; OR413626 conservada (99.8–100% con S. mojiangica).",
    "S. calcarata": "Excluida OR906038 (probable S. multidens).",
    "S. dawydoffi": "Excluidas OR906045, OR906046 (probable S. multidens) y PX245710 (probable S. japonica).",
    "S. cataracta": "Excluida PX245695 (probable S. multidens).",
    "S. mojiangica": "Comparte MOTU con S. japonica OR413626 (99.8–100%); relación no resuelta.",
    "S. morsitans": "Incluye S. cf. amazonica de India (Joshi & Karanth 2011; 6 secuencias). S. morsitans amazonica Bücherl, 1946 es sinónimo de S. morsitans (Würmli 1975; ChiloBase), aunque podría ser especie válida (Jangi & Dass 1984); Siriwut et al. (2016) señalan la parafilia de S. morsitans respecto a esos ejemplares.",
}

def consenso(m, sp):
    e = estado[m].get(sp, {})
    met = METODOS[m] + (["GMYC"] if m in GMYC_OK and "GMYC" in e else [])
    vals = [e[x][0] for x in met if x in e]
    if not vals:
        return None, ""
    txt = " | ".join(f"{x}: {e[x][0].replace('_', ' ')} ({e[x][1]})" for x in met if x in e)
    vs = {e[x][0] for x in METODOS[m] if x in e}
    c = vs.pop() if len(vs) == 1 else "Discordante"
    return c, txt

def n_linajes(m, sp):
    g = gap_sp[m].get(sp)
    if not g:
        return None
    mm = re.match(r"(\d+) linaje", g["contenido"])
    return int(mm.group(1)) if mm else 1

# ---------------- lineages (putative types) ----------------
tipos = []
lin_por_sp = {m: collections.defaultdict(list) for m in MARC}
for m in MARC:
    pair2acc = collections.defaultdict(list)
    for d in seqs[m]:
        pair2acc[tuple(d[x] for x in METODOS[m])].append(d["clave"])
    for d in gap_lin[m]:
        mm = re.search(r"\[([^\]]+)\]", d["contenido"])
        clave = tuple(mm.group(1).split("|")) if mm else None
        acc = sorted(pair2acc.get(clave, []))
        mb = re.search(r"bPTP_\d+", d["contenido"]); ma = re.search(r"ASAP_\d+", d["contenido"])
        comp = d["contenido"].split("[")[0].strip()
        spp = re.findall(r"(S\. [\w]+) \((\d+)\)", comp)
        tid = f"{MNAME[m]}-{d['linaje']}"
        for s, k in spp:
            lin_por_sp[m][s].append((tid, int(d["n"]), d["estado"]))
        tipos.append({
            "tipo_ID": tid, "marcador": MNAME[m], "linaje": d["linaje"],
            "especies": "; ".join(s for s, _ in spp), "composicion": comp,
            "n": int(d["n"]), "MOTU_bPTP": mb.group(0) if mb else "", "MOTU_ASAP": ma.group(0) if ma else "",
            "intra_max_%": pct(d["intra_max"]), "intra_media_%": pct(d["intra_media"]),
            "linaje_vecino": d["vecino_mas_cercano"], "dist_vecino_%": pct(d["dist_vecino"]),
            "gap_%": pct(d["gap"]), "estado_gap": d["estado"].replace("_", " "),
            "accesiones": ", ".join(acc), "_nacc": len(acc), "_spp": [s for s, _ in spp],
        })
# classify each lineage
for t in tipos:
    m = [k for k, v in MNAME.items() if v == t["marcador"]][0]
    if len(t["_spp"]) > 1:
        t["clase"] = "Linaje compartido entre especies nominales"
    else:
        s = t["_spp"][0]
        if len(lin_por_sp[m][s]) > 1:
            t["clase"] = "Tipo putativo (una de varias líneas de la especie)"
        else:
            t["clase"] = "Linaje único de la especie"
    t["respaldo"] = ("fuerte (n ≥ 2 y con gap)" if t["n"] >= 2 and t["estado_gap"] == "gap"
                     else "débil (n ≥ 2, sin gap)" if t["n"] >= 2 else "insuficiente (n = 1)")

# ---------------- species catalog ----------------
datasp = set().union(*[set(n_seq[m]) for m in MARC])
allsp = list(chilo) + sorted(datasp - set(chilo))
cat = []
for sp in allsp:
    r = {"especie": sp}
    inchilo = sp in chilo
    r["en_lista_ChiloBase"] = (("válida, posterior a 2015 (no está en ChiloBase)" if chilo[sp]["post2015"] else "sí") if inchilo
        else ("nomenclatura abierta" if "cf_" in sp else "no"))
    r["distribucion_ChiloBase"] = chilo[sp]["distribucion"] if inchilo else ""
    r["GenBank_COI_16S_28S_18S"] = (", ".join(k for k, v in chilo[sp]["genbank"].items() if v) or "ninguno") if inchilo else ""
    split = complex_ = discord = False
    partners = set()
    maxn = 0
    present = []
    for m in MARC:
        n = n_seq[m].get(sp, 0)
        r[f"n_{MNAME[m]}"] = n or ""
        if not n:
            for k in ("estado", "linajes", "gap_especie"):
                r[f"{k}_{MNAME[m]}"] = ""
            continue
        present.append(MNAME[m]); maxn = max(maxn, n)
        c, txt = consenso(m, sp)
        r[f"estado_{MNAME[m]}"] = txt
        nl = n_linajes(m, sp)
        r[f"linajes_{MNAME[m]}"] = nl
        g = gap_sp[m].get(sp)
        r[f"gap_especie_{MNAME[m]}"] = g["estado"].replace("_", " ") if g else ""
        e = estado[m].get(sp, {})
        both = [e.get(x, ("",))[0] for x in INFORM[m]]
        if both and all(x in ("Splitting", "Lumping_y_Splitting") for x in both) and (nl or 0) >= 2:
            split = True
        if both and all(x in ("Lumping", "Lumping_y_Splitting") for x in both):
            complex_ = True
            p = set.intersection(*[socios[m][sp].get(x, set()) for x in INFORM[m]])
            partners |= {f"{q} ({MNAME[m]})" for q in p}
        if c == "Discordante" and INFORM[m]:
            vs = {e[x][0] for x in INFORM[m] if x in e}
            discord = discord or len(vs) > 1
    r["marcadores_analizados"] = ", ".join(present)
    if not present:
        cls = "Sin secuencias en el conjunto analizado"
    elif split and complex_:
        cls = "Complejo con linajes múltiples"
    elif split:
        cls = "Linajes múltiples (tipo morfo-genético putativo)"
    elif complex_:
        cls = "Límites no resueltos (comparte MOTU)"
    elif discord:
        cls = "Discordante entre métodos"
    elif maxn >= 2:
        cls = "Congruente"
    else:
        cls = "Congruente (solo n = 1)"
    r["categoria"] = cls
    r["comparte_MOTU_con"] = "; ".join(sorted(partners))
    tl = [t for t in tipos if sp in t["_spp"] and t["clase"].startswith("Tipo putativo")]
    r["tipos_putativos_n≥2"] = "; ".join(t["tipo_ID"] for t in tl if t["n"] >= 2)
    r["tipos_putativos_con_gap"] = "; ".join(t["tipo_ID"] for t in tl if t["n"] >= 2 and t["estado_gap"] == "gap")
    if split:
        bym = collections.Counter(t["marcador"] for t in tl if t["n"] >= 2 and t["estado_gap"] == "gap")
        if bym and max(bym.values()) >= 2:
            r["solidez_tipos"] = "alta: ≥ 2 tipos con n ≥ 2 y gap en un mismo marcador"
        elif any(t["n"] >= 2 for t in tl):
            r["solidez_tipos"] = "media: al menos un tipo con n ≥ 2"
        else:
            r["solidez_tipos"] = "baja: tipos representados solo por secuencias únicas"
    else:
        r["solidez_tipos"] = ""
    r["historial_etiquetas"] = NOTAS.get(sp, "")
    if cls.startswith("Sin secuencias"):
        nxt = "Obtener secuencias COI/16S de material identificado." if inchilo and r["GenBank_COI_16S_28S_18S"] == "ninguno" else "Incorporar secuencias disponibles (no entraron al conjunto curado)."
    elif "linajes" in cls.lower():
        nxt = "Comparar morfología entre los tipos putativos (accesiones en la hoja Tipos_putativos)."
        if complex_:
            nxt += " Revisar caracteres diagnósticos frente a: " + ", ".join(sorted({q.split(' (')[0] for q in partners})) + "."
    elif complex_:
        nxt = "Revisar caracteres diagnósticos frente a: " + ", ".join(sorted({q.split(' (')[0] for q in partners})) + "."
    elif cls.startswith("Discordante"):
        nxt = "Ampliar muestreo y marcadores; resultado dependiente del método."
    elif cls == "Congruente (solo n = 1)":
        nxt = "Ampliar muestreo intraespecífico."
    else:
        nxt = "Sin conflicto molecular; mantener como referencia."
    r["siguiente_paso"] = nxt
    cat.append(r)

SPCOLS = (["especie", "en_lista_ChiloBase", "distribucion_ChiloBase", "GenBank_COI_16S_28S_18S", "marcadores_analizados", "categoria"]
          + [f"n_{MNAME[m]}" for m in MARC]
          + [f"estado_{MNAME[m]}" for m in MARC]
          + [f"linajes_{MNAME[m]}" for m in MARC]
          + [f"gap_especie_{MNAME[m]}" for m in MARC]
          + ["comparte_MOTU_con", "solidez_tipos", "tipos_putativos_n≥2", "tipos_putativos_con_gap", "historial_etiquetas", "siguiente_paso"])
TCOLS = ["tipo_ID", "marcador", "linaje", "clase", "respaldo", "especies", "composicion", "n", "MOTU_bPTP", "MOTU_ASAP",
         "intra_max_%", "intra_media_%", "linaje_vecino", "dist_vecino_%", "gap_%", "estado_gap", "accesiones"]
tipos.sort(key=lambda t: (MARC.index([k for k, v in MNAME.items() if v == t["marcador"]][0]), int(t["linaje"][1:])))

def write_csv(path, rows, cols):
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=cols, extrasaction="ignore")
        w.writeheader(); w.writerows(rows)

def sheet(wb, title, rows, cols, widths=None):
    ws = wb.create_sheet(title)
    ws.append(cols)
    for c in ws[1]:
        c.font = Font(bold=True); c.fill = HEAD; c.alignment = Alignment(wrap_text=True, vertical="top")
    for r in rows:
        ws.append([r.get(c, "") if r.get(c, "") is not None else "" for c in cols])
    ws.freeze_panes = "B2"
    ws.auto_filter.ref = ws.dimensions
    for i, c in enumerate(cols, 1):
        w = (widths or {}).get(c)
        if w is None:
            L = max([len(str(c))] + [len(str(r.get(c, "") or "")) for r in rows[:300]])
            w = min(max(10, L + 2), 60)
        ws.column_dimensions[get_column_letter(i)].width = w
    return ws

def leeme(wb, lines):
    ws = wb.active; ws.title = "Leeme"
    for l in lines:
        ws.append([l])
    ws["A1"].font = Font(bold=True, size=13)
    ws.column_dimensions["A"].width = 130
    for row in ws.iter_rows():
        row[0].alignment = Alignment(wrap_text=True, vertical="top")

# ---- 1.2 output
write_csv(f"{OUT}/catalogo_tipos_putativos.csv", cat, SPCOLS)
write_csv(f"{OUT}/catalogo_tipos_putativos_linajes.csv", tipos, TCOLS)
cnt = collections.Counter(r["categoria"] for r in cat)
resumen = [{"categoria": k, "n_especies": v} for k, v in sorted(cnt.items(), key=lambda x: -x[1])]
tcnt = collections.Counter((t["marcador"], t["clase"], t["respaldo"]) for t in tipos)
tres = [{"marcador": a, "clase": b, "respaldo": c, "n_linajes": v} for (a, b, c), v in sorted(tcnt.items())]
wb = openpyxl.Workbook()
leeme(wb, [
    "Catálogo actualizado de tipos morfo-genéticos putativos de Scolopendra dentro del corpus taxonómico actual (Entregable 1.2)",
    "",
    "Corpus taxonómico: especies válidas de ChiloBase 2.0 (Bonato et al. 2016; https://chilobase.biologia.unipd.it/searches/result_genres/117; incluye las descritas hasta finales de 2015) más las descritas o elevadas a especie después de 2015 y ausentes del catálogo (S. lufengia, S. mojiangica, S. mutilans; ver Han et al. 2018, Liu et al. 2020): 102 + 3 = 105 especies, compiladas en Especies válidas Scolopendra.xlsx. [AGREGAR fecha de consulta]",
    "Datos moleculares (v4): secuencias públicas de GenBank (descarga ampliada del 18 de diciembre de 2026, que incluye mitogenomas y registros titulados 'large subunit ribosomal RNA') de COI (539 secuencias), 16S (317) y 28S en dos bloques homólogos (28S-1: 90; 28S-2: 69), curadas, con nombres armonizados y reidentificadas (repositorio Scolopendra-barcoding-taxonomia).",
    "Delimitación: bPTP, ASAP y GMYC por marcador (repositorio Scolopendra-filogenia-delimitacion). GMYC solo se considera en 28S-2 y ASAP no se usa en 16S (resultados degenerados: umbral en las puntas, fusión de casi todo, o 241 grupos de 317 secuencias). Nivel binomial: S. cf. amazonica se incluye en S. morsitans (sinónimo según ChiloBase).",
    "",
    "Hoja Especies: una fila por especie válida de ChiloBase, más los taxones con secuencias que no aparecen en esa lista.",
    "  n_<marcador>: secuencias analizadas (ingroup, tras curaduría y exclusiones).",
    "  estado_<marcador>: estatus por método (número de MOTUs). Congruente = un MOTU exclusivo; Splitting = varios MOTUs exclusivos; Lumping = comparte MOTU con otra especie; Lumping y Splitting = ambos.",
    "  linajes_<marcador>: número de linajes (intersección bPTP ∩ ASAP; en 16S, MOTUs de bPTP) en que se reparten las secuencias de la especie.",
    "  gap_especie_<marcador>: gap de barcoding K2P de la especie nominal (gap / sin gap / singleton).",
    "  categoria (reglas, en este orden):",
    "    Sin secuencias en el conjunto analizado: ninguna secuencia en los cuatro conjuntos curados.",
    "    Complejo con linajes múltiples: cumple las dos condiciones siguientes.",
    "    Sólo cuentan los métodos no degenerados de cada marcador (número de MOTUs ≥ la mitad del número de especies): COI bPTP y ASAP; 16S bPTP; 28S-2 bPTP y GMYC; en 28S-1 ninguno (bPTP 4 y ASAP 2 MOTUs para 14 especies: el marcador no resuelve especies).",
    "    Linajes múltiples (tipo morfo-genético putativo): en al menos un marcador todos los métodos no degenerados coinciden en Splitting (o Lumping y Splitting) y hay ≥ 2 linajes.",
    "    Límites no resueltos (comparte MOTU): en al menos un marcador todos los métodos no degenerados coinciden en que la especie comparte MOTU con otra.",
    "    Discordante entre métodos: los métodos no degenerados no coinciden y no hay otro conflicto.",
    "    Congruente / Congruente (solo n = 1): un MOTU exclusivo en todos los marcadores; la segunda indica que ningún marcador tiene más de una secuencia.",
    "  solidez_tipos (solo especies con linajes múltiples): alta = ≥ 2 tipos con n ≥ 2 y gap en un mismo marcador; media = al menos un tipo con n ≥ 2; baja = todos los tipos son secuencias únicas.",
    "  comparte_MOTU_con: especies con las que todos los métodos no degenerados coinciden en un MOTU compartido, con el marcador entre paréntesis. 28S-1 no se usa para esto (ver arriba); sus estados por método sí aparecen en estado_28S-1.",
    "  tipos_putativos_n≥2 y tipos_putativos_con_gap: identificadores de la hoja Tipos_putativos.",
    "",
    "Hoja Tipos_putativos: una fila por linaje (bPTP ∩ ASAP; en 16S, MOTU de bPTP) en cada marcador; tipo_ID = <marcador>-<linaje>.",
    "  clase: Tipo putativo = una de varias líneas exclusivas de una misma especie; Linaje único = la especie entera; Linaje compartido = incluye más de una especie nominal.",
    "  respaldo: fuerte = n ≥ 2 y gap positivo frente al linaje más cercano; débil = n ≥ 2 sin gap; insuficiente = n = 1.",
    "  Distancias K2P en porcentaje. accesiones: números de acceso de GenBank que forman el linaje.",
    "",
    "Los tipos putativos son hipótesis moleculares para contrastar con morfología; no son decisiones taxonómicas.",
    "Los identificadores de linaje (L1, L2…) son independientes en cada marcador: COI-L1 y 16S-L1 no son el mismo linaje.",
])
sheet(wb, "Especies", cat, SPCOLS, {"distribucion_ChiloBase": 40, "historial_etiquetas": 60, "siguiente_paso": 60, "comparte_MOTU_con": 40,
                                     **{f"estado_{MNAME[m]}": 48 for m in MARC}})
sheet(wb, "Tipos_putativos", tipos, TCOLS, {"accesiones": 80, "composicion": 45, "clase": 42})
ws = sheet(wb, "Resumen", resumen, ["categoria", "n_especies"])
ws.append([]); ws.append(["marcador", "clase", "respaldo", "n_linajes"])
for c in ws[ws.max_row]: c.font = Font(bold=True); c.fill = HEAD
for r in tres: ws.append([r["marcador"], r["clase"], r["respaldo"], r["n_linajes"]])
ws.column_dimensions["B"].width = 48; ws.column_dimensions["C"].width = 28
wb.save(f"{OUT}/catalogo_tipos_putativos.xlsx")

# ---------------- 1.3 tabulator ----------------
def parse_res(m):
    t = open(f"{GAP}/{m}_resumen_gap.txt", encoding="utf-8").read()
    out = {}
    for nivel, blk in zip(["especie", "linaje"], t.split("== Por ")[1:]):
        g = lambda pat: re.search(pat, blk)
        out[nivel] = {
            "grupos": int(g(r"\((\d+) grupos")[1]),
            "con_gap": int(g(r"con gap: (\d+)")[1]), "sin_gap": int(g(r"sin gap: (\d+)")[1]),
            "singletons": int(g(r"singletons: (\d+)")[1]),
            "intra_mediana": float(g(r"intra: mediana ([-\d.]+)")[1]), "intra_max": float(g(r"intra: mediana [-\d.]+, máx ([-\d.]+)")[1]),
            "inter_min": float(g(r"inter: mínimo ([-\d.]+)")[1]), "inter_mediana": float(g(r"inter: mínimo [-\d.]+, mediana ([-\d.]+)")[1]),
            "solap": float(g(r"fracción de pares intra > mínimo inter: ([\d.]+)")[1]),
            "umbral": float(g(r"umbral sugerido \(mínimo local\): ([\d.]+)")[1]),
        }
    return out

filas, res = [], []
for m in MARC:
    rs = parse_res(m)
    for nivel, rows in (("especie", list(gap_sp[m].values())), ("linaje", gap_lin[m])):
        for d in rows:
            unidad = d["especie"] if nivel == "especie" else f"{MNAME[m]}-{d['linaje']}"
            comp = d["contenido"].split("[")[0].strip() if nivel == "linaje" else d["contenido"]
            vec = d["vecino_mas_cercano"] if nivel == "especie" else f"{MNAME[m]}-{d['vecino_mas_cercano']}"
            filas.append({"marcador": MNAME[m], "nivel": nivel, "unidad": unidad, "composicion": comp, "n": int(d["n"]),
                          "intra_max_%": pct(d["intra_max"]), "intra_media_%": pct(d["intra_media"]),
                          "vecino_mas_cercano": vec, "dist_vecino_%": pct(d["dist_vecino"]), "gap_%": pct(d["gap"]),
                          "estado": d["estado"].replace("_", " ")})
        s = rs[nivel]
        gu = [d for d in rows if d["estado"] == "gap" and int(d["n"]) >= 2]
        res.append({"marcador": MNAME[m], "nivel": nivel, "unidades": s["grupos"], "con_gap": s["con_gap"], "sin_gap": s["sin_gap"],
                    "singletons": s["singletons"],
                    "%_con_gap_(n≥2)": round(100 * s["con_gap"] / max(1, s["con_gap"] + s["sin_gap"]), 1),
                    "intra_mediana_%": round(100 * s["intra_mediana"], 2), "intra_max_%": round(100 * s["intra_max"], 2),
                    "inter_min_%": round(100 * max(0, s["inter_min"]), 2), "inter_mediana_%": round(100 * s["inter_mediana"], 2),
                    "pares_intra>min_inter": s["solap"],
                    "umbral_sugerido_%": round(100 * s["umbral"], 2),
                    "intra_max_unidades_con_gap_%": round(100 * max(num(d["intra_max"]) for d in gu), 2) if gu else None,
                    "dist_vecino_min_unidades_con_gap_%": round(100 * min(num(d["dist_vecino"]) for d in gu), 2) if gu else None})
FCOLS = ["marcador", "nivel", "unidad", "composicion", "n", "intra_max_%", "intra_media_%", "vecino_mas_cercano", "dist_vecino_%", "gap_%", "estado"]
RCOLS = list(res[0].keys())
write_csv(f"{OUT}/tabulador_distancias.csv", filas, FCOLS)
write_csv(f"{OUT}/tabulador_distancias_resumen.csv", res, RCOLS)
wb = openpyxl.Workbook()
leeme(wb, [
    "Tabulador de distancias mutacionales para diferenciar tipos morfo-genéticos de Scolopendra (Entregable 1.3)",
    "",
    "Distancia: Kimura 2 parámetros (K2P) entre pares de secuencias de cada alineamiento final, expresada en porcentaje.",
    "Marcadores (v4, descarga del 18 de diciembre de 2026): COI (539 secuencias), 16S (317), 28S-1 (90) y 28S-2 (69); sin grupo externo.",
    "Niveles: especie = especie nominal tras armonización y reidentificación; linaje = intersección de las particiones bPTP ∩ ASAP (en 16S, MOTU de bPTP; tipo morfo-genético putativo, ver Entregable 1.2).",
    "",
    "Columnas por unidad:",
    "  intra_max_% / intra_media_%: distancia máxima y media dentro de la unidad (vacía si n = 1).",
    "  vecino_mas_cercano / dist_vecino_%: unidad con la distancia mínima a cualquier secuencia de la unidad, y esa distancia.",
    "  gap_% = dist_vecino − intra_max. estado: gap (> 0), sin gap (≤ 0), singleton (n = 1, no evaluable).",
    "",
    "Hoja Resumen por marcador y nivel:",
    "  %_con_gap_(n≥2): porcentaje de unidades evaluables (n ≥ 2) con gap positivo.",
    "  pares_intra>min_inter: fracción de distancias intra-unidad mayores que la menor distancia inter-unidad (solapamiento; 0 = separación perfecta).",
    "  umbral_sugerido_%: mínimo local de la distribución de todas las distancias por pares (barcoding_gap.py). Es orientativo: separa la moda intra de la inter, no garantiza separar todas las unidades.",
    "  intra_max_unidades_con_gap_% y dist_vecino_min_unidades_con_gap_%: entre las unidades con gap, la mayor distancia interna y la menor distancia al vecino; delimitan el intervalo en que el marcador discrimina las unidades bien resueltas.",
    "",
    "Uso: un par de secuencias por debajo del umbral del marcador apunta al mismo tipo; por encima, a tipos distintos. En unidades sin gap (p. ej. S. cingulata en COI) la distancia sola no basta y debe acompañarse de la delimitación y la morfología.",
    "Fuente: salidas barcoding_gap_v4 (*_gap_especies.tsv, *_gap_linajes.tsv, *_resumen_gap.txt).",
])
sheet(wb, "Resumen", res, RCOLS)
sheet(wb, "Especies", [f for f in filas if f["nivel"] == "especie"], FCOLS, {"composicion": 60})
sheet(wb, "Linajes", [f for f in filas if f["nivel"] == "linaje"], FCOLS, {"composicion": 45})
wb.save(f"{OUT}/tabulador_distancias.xlsx")
print("ok", len(cat), "especies;", len(tipos), "linajes;", len(filas), "filas tabulador")
print(cnt)
