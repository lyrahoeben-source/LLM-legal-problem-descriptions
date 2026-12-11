"""Qualitative analysis (4.2) on the FINAL data: most/least mentioned facts per case (top-2 / bottom-2 frequency
levels, ties included, counted over the 18 outputs per case), with English translation and a PROPOSED classification
(technical/legally formal vs narrative/situational) for Annotator 1 to check.
Output: results/Kwalitatief_4.2_classificatie_PROPOSED.xlsx (the final, checked classes are in data/qualitative_classification_final.xlsx)"""
import collections
import csv
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill

ROOT = Path(__file__).resolve().parents[1]  # package root
AN = ROOT / "derived"
T, N = "Technical / legally formal", "Narrative / situational"

# (case, fact nr): (English translation, proposed class, check?, note)
EN = {
    ("Dringend eigen gebruik", 1): ("The tenant is a PhD candidate", N, False, "personal circumstance"),
    ("Dringend eigen gebruik", 7): ("Substantiation of the landlord's urgent personal use", N, True, "landlord's stated reasons (health, age); framed as a legal requirement"),
    ("Dringend eigen gebruik", 8): ("The tenancy agreement is for an indefinite term", T, False, "contract term"),
    ("Dringend eigen gebruik", 9): ("Facts relevant to the balancing of interests", N, True, "concrete circumstances, but defined by a legal test"),
    ("Dringend eigen gebruik", 11): ("Urgency and reasonableness must be demonstrated", T, False, "legal requirement"),
    ("Gebreken", 1): ("The tenancy started in January 2023", T, True, "start of the lease; V3 counted this type as a legal technicality"),
    ("Gebreken", 5): ("The tenant takes measures herself, without effect", N, False, "action"),
    ("Gebreken", 7): ("The ventilation system does not work", N, False, "circumstance"),
    ("Gebreken", 9): ("Written notification to the landlord", N, True, "action, but 'written' is a legally relevant modifier"),
    ("Gebreken", 10): ("The landlord did not respond within the prescribed period", T, True, "event framed with a legal term ('prescribed period')"),
    ("Gebreken", 11): ("Health damage caused by the defects", N, False, "consequence / circumstance"),
    ("Herroepingsrecht", 1): ("Esther buys as a private individual, not as a business", T, False, "legal status (consumer)"),
    ("Herroepingsrecht", 2): ("A crochet hook case with her name embroidered on it", N, False, "product detail"),
    ("Herroepingsrecht", 6): ("The return was notified without further explanation", N, True, "action; legally relevant because no reason is required"),
    ("Herroepingsrecht", 8): ("Return costs of EUR 4.95 are charged to Esther", N, False, "event / amount"),
    ("Herroepingsrecht", 10): ("The initial shipping costs of EUR 3.95 are not refunded", N, False, "event / amount"),
    ("Herroepingsrecht", 12): ("The webshop refunds the order, except the amount for the case", N, False, "event"),
    ("Non conformiteit", 2): ("Bought from the webshop BankParadijs.nl", N, False, "event"),
    ("Non conformiteit", 3): ("BankParadijs.nl is a registered private limited company (BV)", T, False, "legal entity"),
    ("Non conformiteit", 6): ("After 6 months: severe wear, inner lining visible despite normal use", N, False, "circumstance"),
    ("Non conformiteit", 8): ("The sofa is not fit for normal use; normal use should not lead to damage within a short time", T, False, "legal norm (conformity)"),
    ("Non conformiteit", 13): ("The seller rejects the claim, arguing the defect is minor", N, True, "action, but invokes a legal concept ('minor shortcoming')"),
    ("Non conformiteit", 16): ("The seller refuses a refund", N, False, "action"),
    ("Ontbinding", 2): ("Failure to perform (breach of contract)", T, True, "legal concept; describes the non-payment"),
    ("Ontbinding", 3): ("Rent arrears of more than 3 months, which also occurred before", N, False, "circumstance"),
    ("Ontbinding", 4): ("In default by operation of law; no notice of default required", T, False, "legal rule"),
    ("Ontbinding", 6): ("According to the tenant, termination is disproportionate", N, True, "party's argument; refers to a legal test"),
    ("Ontbinding", 7): ("Imputability is not required for the failure to perform", T, False, "legal rule"),
    ("Studiekostenbeding", 2): ("She works under an employment contract", T, False, "contract / legal relationship"),
    ("Studiekostenbeding", 4): ("The sales course is not required for performing her job", T, True, "legally decisive condition, but also a factual circumstance"),
    ("Studiekostenbeding", 8): ("Ingrid leaves after 1 year and 2 months; claim of 10 × 4.2% × EUR 20,000; she earned the minimum wage", N, False, "events / amounts"),
    ("Studiekostenbeding", 9): ("She argues: resignation due to bullying, course not usable elsewhere, course aimed at Fashion4You's working methods", N, False, "party's arguments / circumstances"),
    ("Vaste arbeidsomvang", 2): ("She works under an employment contract", T, False, "contract / legal relationship"),
    ("Vaste arbeidsomvang", 3): ("Henk BV is a small company; besides Lucia, 2 other employees (Ingrid and Jan)", T, False, "institutional detail (company size = legal threshold)"),
    ("Vaste arbeidsomvang", 4): ("Lucia submits a request for fixed working hours to Henk on 21 July 2025", N, False, "action"),
    ("Vaste arbeidsomvang", 7): ("Henk considers it for about 4 months and rejects the request", N, False, "action"),
    ("Vaste arbeidsomvang", 8): ("Lucia is still called in under her old contract", N, False, "circumstance"),
    ("Voorspelbaar werkrooster", 1): ("Lisa works under an employment contract with Max", T, False, "contract / legal relationship"),
    ("Voorspelbaar werkrooster", 2): ("On-call worker for Max in the field of legal consultancy", T, True, "type of contract; also a job description"),
    ("Voorspelbaar werkrooster", 3): ("On-call contract of 4 hours per week", T, False, "contract term"),
    ("Voorspelbaar werkrooster", 5): ("Called on Tuesday to work on Wednesday, regularly cancelled the same Tuesday evening", N, False, "events"),
    ("Voorspelbaar werkrooster", 6): ("No collective labour agreement (CAO) applies to Lisa's legal consultancy work", T, False, "institutional / legal framework"),
    ("Voorspelbaar werkrooster", 7): ("Lisa is fed up, has to change plans at the last minute, and claims wages for cancelled shifts", N, False, "circumstance / action"),
    ("renovatie", 1): ("The tenancy agreement is for an indefinite term", T, False, "contract term"),
    ("renovatie", 5): ("A reasonable proposal with details about the nature of the renovation", T, False, "legal requirement"),
    ("renovatie", 7): ("Balancing of interests", T, False, "legal test"),
    ("renovatie", 8): ("Consent is required", T, False, "legal requirement"),
    ("renovatie", 9): ("With continuation of the tenancy agreement", T, False, "legal condition"),
}
CASE_EN = {"Dringend eigen gebruik": "Urgent personal use (tenancy)", "Gebreken": "Defects (tenancy)",
           "Ontbinding": "Termination (tenancy)", "renovatie": "Renovation (tenancy)",
           "Herroepingsrecht": "Right of withdrawal (consumer)", "Non conformiteit": "Non-conformity (consumer)",
           "Studiekostenbeding": "Study costs (employment)", "Vaste arbeidsomvang": "Fixed working hours (employment)",
           "Voorspelbaar werkrooster": "Predictable work schedule (employment)"}

L = list(csv.DictReader(open(AN / "Feitentelling_Paper1_long.csv", encoding="utf-8-sig")))
cnt, desc = collections.defaultdict(collections.Counter), {}
for r in L:
    cnt[r["Casus"]][int(r["Feit_nr"])] += int(r["genoemd_definitief"])
    desc[(r["Casus"], int(r["Feit_nr"]))] = r["Feit_omschrijving"]

rows = []
for c in sorted(cnt, key=lambda x: list(CASE_EN).index(x)):
    v = cnt[c]
    lv = sorted(set(v.values()), reverse=True)
    for f in sorted(v):
        sets = (["most"] if v[f] in lv[:2] else []) + (["least"] if v[f] in lv[-2:] else [])
        if not sets:
            continue
        en, cls, check, note = EN[(c, f)]
        rows.append({"Case": CASE_EN[c], "Fact": f"fact {f}", "Set": "/".join(sets), "Mentioned (of 18)": v[f],
                     "Dutch (fact list)": desc[(c, f)], "English translation": en, "Proposed class": cls,
                     "Check?": "CHECK" if check else "", "Reason": note, "Your class (if different)": ""})
assert len(rows) == len(EN)

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Facts most-least"
cols = list(rows[0])
for j, c in enumerate(cols, 1):
    cell = ws.cell(1, j, c)
    cell.font, cell.fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="305496")
for i, r in enumerate(rows, 2):
    for j, c in enumerate(cols, 1):
        cell = ws.cell(i, j, r[c])
        cell.alignment = Alignment(wrap_text=True, vertical="top")
        if c == "Check?" and r[c]:
            cell.fill = PatternFill("solid", fgColor="FFE699")
        if c == "Your class (if different)":
            cell.fill = PatternFill("solid", fgColor="E2EFDA")
for j, w in enumerate([30, 9, 10, 11, 45, 50, 24, 9, 45, 24], 1):
    ws.column_dimensions[openpyxl.utils.get_column_letter(j)].width = w
ws.freeze_panes = "A2"
ws.auto_filter.ref = f"A1:{openpyxl.utils.get_column_letter(len(cols))}{len(rows) + 1}"

# summary with the proposed classification
s = wb.create_sheet("Summary (proposed)")
least = [r for r in rows if "least" in r["Set"]]
most = [r for r in rows if "most" in r["Set"]]
summ = [
    ("Facts in 'least mentioned' sets", len(least)),
    ("  of which technical / legally formal", sum(r["Proposed class"] == T for r in least)),
    ("Facts in 'most mentioned' sets", len(most)),
    ("  of which technical / legally formal", sum(r["Proposed class"] == T for r in most)),
    ("Facts never mentioned (0 of 18)", sum(r["Mentioned (of 18)"] == 0 for r in rows)),
    ("Facts mentioned exactly once", sum(r["Mentioned (of 18)"] == 1 for r in rows)),
    ("Facts marked CHECK", sum(bool(r["Check?"]) for r in rows)),
]
for i, (k, val) in enumerate(summ, 1):
    s.cell(i, 1, k)
    s.cell(i, 2, val)
s.column_dimensions["A"].width = 45
s.cell(len(summ) + 2, 1, "Counting rule (as in V3): per case, the facts at the two highest and the two lowest frequency "
                         "levels, ties included; frequency = number of the 18 outputs (3 models × 3 lengths × 2 input "
                         "conditions) in which the fact was mentioned (final, post-discussion annotations).")
# writes the PROPOSED classes only; the final (checked) classification is data/qualitative_classification_final.xlsx
wb.save(ROOT / "results" / "Kwalitatief_4.2_classificatie_PROPOSED.xlsx")
for k, val in summ:
    print(f"{k:<45} {val}")
print("\nCHECK items:")
for r in rows:
    if r["Check?"]:
        print(f"  {r['Case']:<40} {r['Fact']:<8} {r['Set']:<6} {r['English translation'][:60]:<60} -> {r['Proposed class']}")
print("\nnever / once:")
for r in rows:
    if r["Mentioned (of 18)"] <= 1:
        print(f"  {r['Mentioned (of 18)']}  {r['Case']:<40} {r['English translation']}")
