# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl"]
# ///
"""
Paper 1 (project 769): IRR-overzicht + feitentelling voor de analyse (pre-discussie, 2 menselijke annotators).

Bronnen
  - Lawnotation-export met 3 annotators (Annotator 1, Annotator 2, gpt5_preannotation = ongewijzigde GPT-5-voorannotatie):
    Lawnotation_pipeline/Results pre-discussion with 3 annotators/Feiten in AI-generated scenarios-3 annotators.json
  - Lawnotation IAA-rapport in dezelfde map (pairs.csv, labels.csv) -> IRR wordt NIET herberekend,
    alleen samengevat (keuze Annotator 1 25-11-2026: alleen Lawnotation-cijfers rapporteren).
  - Feitenlijsten per casus: Lawnotation_pipeline/guidelines/human_annotation_guideline.md
  - Human benchmark (feiten_mens): data/human_benchmark.xlsx, sheet Human_benchmark

Output (Analysis/)
  - IRR_Paper1_Lawnotation.xlsx
  - Feitentelling_Paper1.xlsx  (+ Feitentelling_Paper1_long.csv en _per_document.csv voor R/SPSS)

Feitentelling: per document x feit of het feit genoemd is, volgens Annotator 1, Annotator 2, unie (>=1),
intersectie (beide) en gemiddelde (0/0.5/1). Er is nog geen adjudicatie; kies zelf de hoofdvariabele en
gebruik de andere als robuustheidscheck.

Gebruik:  <venv>/python irr_en_feitentelling.py
"""

import csv
import json
import re
import statistics
from collections import defaultdict
from pathlib import Path

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parents[1]  # package root
RES = ROOT / "data" / "lawnotation_agreement"
EXPORT = ROOT / "data" / "lawnotation_export_pre-discussion.json"
GUIDELINE = ROOT / "data" / "fact_lists.md"
BENCHMARK = ROOT / "data" / "human_benchmark.xlsx"
OUT = ROOT / "derived"

ANNOTATORS = {1: "annotator1", 2: "annotator2", 3: "gpt5"}
EMAIL = {"annotator1": "Annotator 1",
         "annotator2": "Annotator 2",
         "gpt5_preannotation": "GPT-5 (voorannotatie)"}
TOPIC_TO_DOMAIN = {
    "Dringend eigen gebruik": "Huurrecht", "Gebreken": "Huurrecht", "Ontbinding": "Huurrecht",
    "renovatie": "Huurrecht", "Herroepingsrecht": "Consumentenrecht", "Non conformiteit": "Consumentenrecht",
    "Vaste arbeidsomvang": "Arbeidsrecht", "Studiekostenbeding": "Arbeidsrecht",
    "Voorspelbaar werkrooster": "Arbeidsrecht",
}
DOC_RE = re.compile(r"^(?P<model>\S+) - (?P<topic>.+?) - (?P<words>\d+)w - detail (?P<detail>\d+)$")
TOPIC_RE = re.compile(r"^### (.+)$", re.M)
FEIT_RE = re.compile(r"^- `(feit \d+)` — (.+)$", re.M)
POST = ROOT / "data" / "lawnotation_export_post-discussion.json"
# Na de discussie resterende onenigheden, met de beslissing (Annotator 1, 25-11-2026).
OVERRIDES = {("Gemini - Dringend eigen gebruik - 150w - detail 1", "feit 8"): 0}

VARIANTS = ["definitief", "annotator1_pre", "annotator2_pre", "unie_pre", "intersectie_pre", "gemiddelde_pre"]

HEAD = Font(bold=True, color="FFFFFF")
HEAD_FILL = PatternFill("solid", fgColor="305496")


# ---------------------------------------------------------------- helpers
def feitenlijsten():
    md = GUIDELINE.read_text(encoding="utf-8")
    m = re.search(r"^## Project 769\b.*?$\n", md, re.M)
    section = md[m.end():]
    nxt = re.search(r"^## ", section, re.M)
    section = section[:nxt.start()] if nxt else section
    out = {}
    tms = list(TOPIC_RE.finditer(section))
    for i, tm in enumerate(tms):
        body = section[tm.end(): tms[i + 1].start() if i + 1 < len(tms) else len(section)]
        out[tm.group(1).strip()] = {f.group(1): f.group(2).strip() for f in FEIT_RE.finditer(body)}
    return out


def human_benchmark():
    ws = openpyxl.load_workbook(BENCHMARK, data_only=True)["Human_benchmark"]
    rows = list(ws.iter_rows(values_only=True))
    idx = {h: i for i, h in enumerate(rows[0])}
    return {(r[idx["Casus"]].strip().lower(), int(r[idx["Woorden"]])): r[idx["feiten_mens"]]
            for r in rows[1:] if r[idx["Casus"]]}


def write_sheet(wb, title, rows, note=None, widths=None):
    ws = wb.create_sheet(title)
    r0 = 1
    if note:
        for line in note:
            ws.cell(r0, 1, line).font = Font(italic=True)
            r0 += 1
        r0 += 1
    if not rows:
        return ws
    cols = list(rows[0])
    for j, c in enumerate(cols, 1):
        cell = ws.cell(r0, j, c)
        cell.font, cell.fill = HEAD, HEAD_FILL
        cell.alignment = Alignment(wrap_text=True, vertical="top")
    for i, row in enumerate(rows, r0 + 1):
        for j, c in enumerate(cols, 1):
            v = row[c]
            ws.cell(i, j, round(v, 4) if isinstance(v, float) else v)
    for j, c in enumerate(cols, 1):
        ws.column_dimensions[get_column_letter(j)].width = (widths or {}).get(c, max(10, min(45, len(str(c)) + 2)))
    ws.freeze_panes = ws.cell(r0 + 1, 1)
    ws.auto_filter.ref = f"A{r0}:{get_column_letter(len(cols))}{r0 + len(rows)}"
    return ws


def write_csv(path, rows):
    with open(path, "w", newline="", encoding="utf-8-sig") as fh:
        w = csv.DictWriter(fh, fieldnames=list(rows[0]))
        w.writeheader()
        w.writerows(rows)


# ---------------------------------------------------------------- IRR (Lawnotation-cijfers)
def build_irr():
    pairs = list(csv.DictReader(open(RES / "pairs.csv", encoding="utf-8")))
    labels = {r["label"]: r for r in csv.DictReader(open(RES / "labels.csv", encoding="utf-8"))}
    f = lambda v: float(v) if v not in ("", None) else None  # noqa: E731

    def pair_name(r):
        return " – ".join(sorted([EMAIL[r["annotator_a"]], EMAIL[r["annotator_b"]]],
                                 key=lambda x: ["Annotator 1", "Annotator 2", "GPT-5 (voorannotatie)"].index(x)))

    order = ["Annotator 1 – Annotator 2", "Annotator 1 – GPT-5 (voorannotatie)", "Annotator 2 – GPT-5 (voorannotatie)"]
    rol = {order[0]: "Hoofdmaat: mens – mens", order[1]: "AI vs. mens (validatie voorannotatie)",
           order[2]: "AI vs. mens (validatie voorannotatie)"}

    by_pair = defaultdict(list)
    for r in pairs:
        by_pair[pair_name(r)].append(r)

    summary = []
    for p in order:
        rs = by_pair[p]
        row = {"paar": p, "rol": rol[p], "n_labels": len(rs)}
        for m in ("kappa", "alpha", "f1_strict", "f1_lenient"):
            vals = [f(r[m]) for r in rs if f(r[m]) is not None]
            w = [int(labels[r["label"]]["marked_units"]) for r in rs if f(r[m]) is not None]
            row[f"{m}_gemiddeld"] = statistics.mean(vals)
            row[f"{m}_gewogen"] = sum(v * x for v, x in zip(vals, w)) / sum(w)
            row[f"{m}_min"], row[f"{m}_max"] = min(vals), max(vals)
        for m in ("matched", "boundary_smaller", "boundary_larger", "boundary_overlap", "only_a", "only_b"):
            row[m] = sum(int(r[m]) for r in rs)
        row["documents_compared"] = rs[0]["documents_compared"]
        summary.append(row)

    per_label = []
    for lab in sorted(labels, key=lambda x: int(x.split()[1])):
        row = {"label": lab, "documenten_met_label": int(labels[lab]["documents_with_label"]),
               "gemarkeerde_woorden": int(labels[lab]["marked_units"]),
               "alpha_3_annotators": f(labels[lab]["alpha"])}
        for p in order:
            r = next(x for x in by_pair[p] if x["label"] == lab)
            short = {order[0]: "A1-A2", order[1]: "A1-GPT", order[2]: "A2-GPT"}[p]
            for m in ("kappa", "alpha", "f1_strict", "f1_lenient"):
                row[f"{m}_{short}"] = f(r[m])
        per_label.append(row)

    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    note = [
        "Inter-annotator agreement, Paper 1 (project 769), 162 documenten, pre-discussie. Bron: Lawnotation IAA-rapport "
        "(Results pre-discussion with 3 annotators/).",
        "Kappa (Cohen) en alpha (Krippendorff) zijn door Lawnotation per label WOORD-VOOR-WOORD berekend over alle "
        "documenten; niet-geannoteerde woorden tellen als overeenstemming (hoge basiswaarde).",
        "F1 strict = exact dezelfde span; F1 lenient = gedeeltelijke overlap telt half. 'gewogen' = gewogen naar aantal "
        "gemarkeerde woorden per label.",
        "LET OP: 'feit N' betekent per casus iets anders; per-label-cijfers bundelen dus verschillende feiten over casussen.",
        "LET OP: beide mensen corrigeerden de GPT-5-voorannotatie (geen blanco annotatie) -> overeenstemming kan door "
        "anchoring hoger uitvallen; AI-vs-mens-cijfers meten hoeveel de mensen de voorannotatie lieten staan.",
    ]
    write_sheet(wb, "Samenvatting", summary, note, {"paar": 34, "rol": 36})
    write_sheet(wb, "Per label", per_label,
                ["Per label en annotatorpaar (A1 = Annotator 1, A2 = Annotator 2, GPT = GPT-5-voorannotatie). alpha_3_annotators = "
                 "Krippendorff's alpha over alle drie tegelijk (alleen ter info)."])
    wb.save(OUT / "IRR_Paper1_Lawnotation.xlsx")
    return summary


# ---------------------------------------------------------------- feitentelling
def build_counts():
    feiten = feitenlijsten()
    bench = human_benchmark()
    data = json.loads(EXPORT.read_text(encoding="utf-8"))
    post = {d["name"]: d for d in json.loads(POST.read_text(encoding="utf-8"))["documents"]}
    # in de post-discussie-export: annotator 1 = Annotator 1, 2 = Annotator 2 (gecontroleerd via overlap met pre-export)
    post_pres = {n: {ANNOTATORS[a["annotator"]]: {x["label"] for x in a["annotations"]} for a in d["assignments"]}
                 for n, d in post.items()}
    unresolved = []

    long_rows, doc_rows = [], []
    for doc in sorted(data["documents"], key=lambda d: d["name"]):
        m = DOC_RE.match(doc["name"])
        topic, model, words, detail = m["topic"], m["model"], int(m["words"]), f"d{m['detail']}"
        spans = {ANNOTATORS[a["annotator"]]: defaultdict(int) for a in doc["assignments"]}
        for a in doc["assignments"]:
            for x in a["annotations"]:
                spans[ANNOTATORS[a["annotator"]]][x["label"]] += 1
        base = {"Document": doc["name"], "Rechtsgebied": TOPIC_TO_DOMAIN[topic], "Casus": topic, "Model": model,
                "Woorden": words, "Detail": detail}
        tot = defaultdict(float)
        n_feiten = len(feiten[topic])
        for lab, oms in sorted(feiten[topic].items(), key=lambda kv: int(kv[0].split()[1])):
            l, s = int(spans["annotator1"][lab] > 0), int(spans["annotator2"][lab] > 0)
            if doc["name"] in post:
                pl = int(lab in post_pres[doc["name"]]["annotator1"])
                ps = int(lab in post_pres[doc["name"]]["annotator2"])
                bron = "post-discussie"
                if pl == ps:
                    final = pl
                elif (doc["name"], lab) in OVERRIDES:
                    final, bron = OVERRIDES[(doc["name"], lab)], "post-discussie + beslissing"
                else:
                    final = None
                    unresolved.append((doc["name"], lab))
            else:
                if l != s:
                    unresolved.append((doc["name"], lab))
                final, bron = (l if l == s else None), "pre-discussie (eens)"
            v = {"definitief": final, "annotator1_pre": l, "annotator2_pre": s, "unie_pre": max(l, s),
                 "intersectie_pre": min(l, s), "gemiddelde_pre": (l + s) / 2}
            long_rows.append({**base, "Feit": lab, "Feit_nr": int(lab.split()[1]), "Feit_omschrijving": oms,
                              **{f"genoemd_{k}": val for k, val in v.items()},
                              "bron_definitief": bron,
                              "overeenstemming_A1A2_pre": int(l == s),
                              "spans_annotator1": spans["annotator1"][lab], "spans_annotator2": spans["annotator2"][lab],
                              "genoemd_gpt5_voorannotatie": int(spans["gpt5"][lab] > 0)})
            for k, val in v.items():
                tot[k] += val
        fm = bench.get((topic.strip().lower(), words))
        row = {**base, "Feiten_in_casus": n_feiten, "Feiten_mens": fm,
               "Proportie_mens": fm / n_feiten if fm is not None else None}
        for k in VARIANTS:
            row[f"Uniek_genoemd_{k}"] = tot[k]
        for k in VARIANTS:
            row[f"Proportie_uniek_{k}"] = tot[k] / n_feiten
        row["Onenigheden_A1A2_pre"] = sum(1 for r in long_rows
                                        if r["Document"] == doc["name"] and not r["overeenstemming_A1A2_pre"])
        row["In_discussie"] = int(doc["name"] in post)
        doc_rows.append(row)

    if unresolved:
        raise SystemExit(f"STOP: {len(unresolved)} onopgeloste onenigheden zonder beslissing in OVERRIDES: {unresolved}")

    # beschrijvend per factor en per factorpaar (gemiddelde proportie unieke feiten per document)
    def group(keys):
        g = defaultdict(list)
        for r in doc_rows:
            g[tuple(r[k] for k in keys)].append(r)
        out = []
        for k, rs in sorted(g.items(), key=lambda kv: [str(x) for x in kv[0]]):
            row = dict(zip(keys, k))
            row["n_documenten"] = len(rs)
            for v in VARIANTS:
                vals = [r[f"Proportie_uniek_{v}"] for r in rs]
                row[f"prop_{v}_M"] = statistics.mean(vals)
                row[f"prop_{v}_SD"] = statistics.stdev(vals) if len(vals) > 1 else None
            out.append(row)
        return out

    factors = ["Model", "Detail", "Woorden", "Casus", "Rechtsgebied"]
    pairs = [("Model", "Detail"), ("Model", "Woorden"), ("Detail", "Woorden"), ("Model", "Casus"),
             ("Detail", "Casus"), ("Woorden", "Casus"), ("Model", "Rechtsgebied"), ("Detail", "Rechtsgebied"),
             ("Woorden", "Rechtsgebied")]

    # per feit: hoe vaak genoemd (aantal documenten), per variant
    per_feit = defaultdict(lambda: defaultdict(float))
    for r in long_rows:
        k = (r["Rechtsgebied"], r["Casus"], r["Feit"], r["Feit_omschrijving"])
        per_feit[k]["n_documenten"] += 1
        for v in VARIANTS:
            per_feit[k][v] += r[f"genoemd_{v}"]
    feit_rows = []
    for (dom, casus, feit, oms), c in sorted(per_feit.items(), key=lambda kv: (kv[0][1], int(kv[0][2].split()[1]))):
        row = {"Rechtsgebied": dom, "Casus": casus, "Feit": feit, "Feit_omschrijving": oms,
               "n_documenten": int(c["n_documenten"])}
        for v in VARIANTS:
            row[f"genoemd_{v}"] = c[v]
            row[f"prop_{v}"] = c[v] / c["n_documenten"]
        feit_rows.append(row)

    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    uitleg = [
        {"Onderdeel": "Bron", "Uitleg": f"162 documenten (3 modellen x 9 casussen x 3 woordlimieten x 2 detailniveaus). Pre-discussie: {EXPORT.name}. Post-discussie: {POST.name} (97 documenten met onenigheid, opnieuw besproken door Annotator 1 en Annotator 2)."},
        {"Onderdeel": "definitief (HOOFDVARIABELE)", "Uitleg": "Consensus na discussie. Voor de 97 besproken documenten: de post-discussie-annotaties (Annotator 1 en Annotator 2 eens); voor de 65 overige documenten: de pre-discussie-annotaties (daar waren beiden het al eens over aanwezigheid van elk feit). 1 resterende onenigheid is beslist (Gemini - Dringend eigen gebruik - 150w - detail 1, feit 8 -> niet genoemd). Zie kolom bron_definitief."},
        {"Onderdeel": "Eenheid", "Uitleg": "Een feit telt als 'genoemd' in een document als het minstens één keer geannoteerd is (0/1). Herhaalde annotaties van hetzelfde feit tellen niet extra (zie spans_* in 'Long' voor ruwe aantallen, pre-discussie)."},
        {"Onderdeel": "Varianten *_pre (robuustheid)", "Uitleg": "Vóór de discussie: annotator1_pre / annotator2_pre = per annotator; unie_pre = minstens één van beiden; intersectie_pre = beiden; gemiddelde_pre = (annotator1 + annotator2) / 2."},
        {"Onderdeel": "Proportie_uniek", "Uitleg": "Uniek_genoemd / Feiten_in_casus: het aandeel feiten uit de feitenlijst dat in het document voorkomt. Feiten_mens / Proportie_mens = human benchmark uit data/human_benchmark.xlsx."},
        {"Onderdeel": "Long", "Uitleg": "1 rij per document x feit (1674 rijen) -> geschikt voor (mixed) logistische regressie met interacties, bv. genoemd ~ Model * Detail * Woorden + (1|Casus) + (1|Feit)."},
        {"Onderdeel": "Per document", "Uitleg": "1 rij per document (162 rijen) -> geschikt voor ANOVA / regressie op de proportie, incl. interacties Model x Detail x Woorden x Casus."},
        {"Onderdeel": "Beschrijvend", "Uitleg": "Gemiddelde (M) en SD van de proportie unieke feiten per document, per factor en per factorpaar, voor alle varianten."},
        {"Onderdeel": "GPT-5-voorannotatie", "Uitleg": "genoemd_gpt5_voorannotatie in 'Long' = wat GPT-5 vóór de menselijke correctie had geannoteerd (alleen ter info, niet voor de analyse)."},
    ]
    write_sheet(wb, "Uitleg", uitleg, widths={"Onderdeel": 22, "Uitleg": 140})
    write_sheet(wb, "Per document", doc_rows, widths={"Document": 48, "Casus": 24})
    write_sheet(wb, "Long (doc x feit)", long_rows, widths={"Document": 48, "Casus": 24, "Feit_omschrijving": 60})
    write_sheet(wb, "Per feit", feit_rows, widths={"Casus": 24, "Feit_omschrijving": 60})
    for f_ in factors:
        write_sheet(wb, f"Per {f_}", group([f_]), widths={"Casus": 24})
    for a, b in pairs:
        write_sheet(wb, f"{a} x {b}"[:31], group([a, b]), widths={"Casus": 24})
    write_sheet(wb, "Model x Detail x Woorden", group(["Model", "Detail", "Woorden"]))
    wb.save(OUT / "Feitentelling_Paper1.xlsx")
    write_csv(OUT / "Feitentelling_Paper1_long.csv", long_rows)
    write_csv(OUT / "Feitentelling_Paper1_per_document.csv", doc_rows)
    return doc_rows, long_rows


def main():
    summary = build_irr()
    for r in summary:
        print(f"{r['paar']:<36} kappa M={r['kappa_gemiddeld']:.3f} (gewogen {r['kappa_gewogen']:.3f}, "
              f"{r['kappa_min']:.2f}-{r['kappa_max']:.2f})  alpha M={r['alpha_gemiddeld']:.3f}  "
              f"F1 strict M={r['f1_strict_gemiddeld']:.3f}  lenient M={r['f1_lenient_gemiddeld']:.3f}")
    docs, long_rows = build_counts()
    missing = [d["Document"] for d in docs if d["Feiten_mens"] is None]
    print(f"\n{len(docs)} documenten, {len(long_rows)} document x feit-rijen; zonder human benchmark: {len(missing)}")
    for v in VARIANTS:
        print(f"  {v:<12} gem. proportie unieke feiten = {statistics.mean(d[f'Proportie_uniek_{v}'] for d in docs):.3f}")


if __name__ == "__main__":
    main()
