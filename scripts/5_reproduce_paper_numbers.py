"""Reproduces every number reported in the paper (V3, final consensus data) and prints it per section.
Input : derived/Feitentelling_Paper1_long.csv, derived/IRR_Paper1_Lawnotation.xlsx (both from script 1),
        data/lawnotation_agreement/labels.csv, data/qualitative_classification_final.xlsx,
        results/Statistiek_definitief_Paper1.xlsx (from script 2)
Output: printed report + results/paper_numbers.txt
Run   : python3 scripts/5_reproduce_paper_numbers.py   (needs pandas, statsmodels, openpyxl)
"""
import io
from contextlib import redirect_stdout
from pathlib import Path

import openpyxl
import pandas as pd
import statsmodels.formula.api as smf
from statsmodels.stats.anova import anova_lm
from statsmodels.stats.multicomp import pairwise_tukeyhsd

ROOT = Path(__file__).resolve().parents[1]
D = ROOT / "derived"
long = pd.read_csv(D / "Feitentelling_Paper1_long.csv", encoding="utf-8-sig")
KEYS = ["Document", "Rechtsgebied", "Casus", "Model", "Woorden", "Detail"]


def per_doc(col):
    return long.groupby(KEYS)[col].mean().reset_index().rename(columns={col: "PU"})


def anova(df, formula):
    t = anova_lm(smf.ols(formula, df).fit(), typ=2)
    res = t.loc["Residual", "sum_sq"]
    t["partial_eta2"] = t["sum_sq"] / (t["sum_sq"] + res)
    return t


MAIN = "PU ~ C(Rechtsgebied) + C(Model) + C(Woorden) + C(Detail)"
TWOWAY = "PU ~ (C(Rechtsgebied) + C(Model) + C(Woorden) + C(Detail))**2"
doc = per_doc("genoemd_definitief")
out = io.StringIO()
with redirect_stdout(out):
    print("=== Dataset ===")
    print(f"outputs: {len(doc)}; fact-output pairs: {len(long)}; facts per case:",
          long.groupby('Casus').Feit_nr.nunique().to_dict())

    print("\n=== 2.x Annotation / inter-annotator agreement (pre-discussion) ===")
    lab = pd.read_excel(D / "IRR_Paper1_Lawnotation.xlsx", sheet_name="Per label", header=2)
    lab = lab[lab.label.astype(str).str.startswith("feit")]
    w = lab.gemarkeerde_woorden
    for pair in ["A1-A2", "A1-GPT", "A2-GPT"]:
        k = lab[f"kappa_{pair}"]
        print(f"{pair}: mean kappa {k.mean():.3f} (weighted {(k * w).sum() / w.sum():.3f}, range {k.min():.2f}-{k.max():.2f}); "
              f"alpha {lab[f'alpha_{pair}'].mean():.3f}; F1 strict {lab[f'f1_strict_{pair}'].mean():.3f}, "
              f"lenient {lab[f'f1_lenient_{pair}'].mean():.3f}")
    labels = pd.read_csv(ROOT / "data/lawnotation_agreement/labels.csv")
    print("words in all 162 outputs (LawNotation total_units):", labels.total_units.iloc[0])
    dis = long[long.genoemd_annotator1_pre != long.genoemd_annotator2_pre]
    print(f"fact-level disagreements before discussion: {len(dis)} of {len(long)} ({len(dis) / len(long):.1%}), "
          f"in {dis.Document.nunique()} outputs")

    print("\n=== 4.1.1 Descriptives (per-document Proportion Unique) ===")
    for g in ["Woorden", "Model", "Detail", "Rechtsgebied", "Casus"]:
        print(doc.groupby(g).PU.agg(["mean", "std", "count"]).round(3).to_string(), "\n")
    print("Merged outputs + golden standard (from results/Statistiek_definitief_Paper1.xlsx):")
    print(pd.read_excel(ROOT / "results/Statistiek_definitief_Paper1.xlsx", sheet_name="Merged + golden").round(3).to_string())

    print("\n=== 4.1.2 Inferential: ANOVA main effects, F(., 154) ===")
    print(anova(doc, MAIN).round(4).to_string())
    print("\n=== 4.1.2 ANOVA with all two-way interactions, F(., 136) ===")
    print(anova(doc, TWOWAY).round(4).to_string())
    print("\nTukey HSD, Model:\n", pairwise_tukeyhsd(doc.PU, doc.Model))
    print("Tukey HSD, Legal domain:\n", pairwise_tukeyhsd(doc.PU, doc.Rechtsgebied))

    print("\n=== Model interactions without ChatGPT (DeepSeek + Gemini only) ===")
    t = anova(doc[doc.Model != "GPT"], TWOWAY)
    print(t.loc[["C(Rechtsgebied):C(Model)", "C(Model):C(Woorden)"]].round(4).to_string())
    print("\nModel x word count means:")
    print(doc.pivot_table(index="Model", columns="Woorden", values="PU").round(2).to_string())

    print("\n=== Robustness: main-effects ANOVA on each pre-discussion variant (p-values) ===")
    for col in ["genoemd_annotator1_pre", "genoemd_annotator2_pre", "genoemd_unie_pre", "genoemd_intersectie_pre"]:
        print(col, anova(per_doc(col), MAIN)["PR(>F)"].drop("Residual").round(4).to_dict())

    print("\n=== Limitations: GPT-5 pre-annotation and anchoring ===")
    g = long.genoemd_gpt5_voorannotatie
    for col, name in [("genoemd_annotator1_pre", "annotator 1"), ("genoemd_annotator2_pre", "annotator 2"),
                      ("genoemd_definitief", "final consensus")]:
        print(f"{name}: {(long[col] != g).mean():.1%} of fact-output judgments differ from the GPT-5 pre-annotation")
    added = long[(g == 0) & (long.genoemd_definitief == 1)]
    removed = long[(g == 1) & (long.genoemd_definitief == 0)]
    print(f"final vs pre-annotation: {len(added)} added, {len(removed)} removed; added per model:",
          added.Model.value_counts().to_dict())
    print("proportion of facts marked as mentioned per model:")
    print(long.groupby("Model")[["genoemd_gpt5_voorannotatie", "genoemd_annotator1_pre", "genoemd_annotator2_pre",
                                 "genoemd_definitief"]].mean().round(2).to_string())
    s = pd.read_excel(D / "IRR_Paper1_Lawnotation.xlsx", sheet_name="Samenvatting", header=None)
    hdr = s.index[s[0] == "paar"][0]
    pairs = pd.read_excel(D / "IRR_Paper1_Lawnotation.xlsx", sheet_name="Samenvatting", header=hdr).dropna(subset=["paar"])
    for _, r in pairs[pairs.paar.str.contains("GPT")].iterrows():
        changed = r.boundary_smaller + r.boundary_larger + r.boundary_overlap + r.only_a + r.only_b
        total_gpt = r.matched + r.boundary_smaller + r.boundary_larger + r.boundary_overlap + r.only_a
        print(f"span level, {r.paar}: kept {int(r.matched)}, boundary changed {int(r.boundary_smaller + r.boundary_larger + r.boundary_overlap)}, "
              f"removed {int(r.only_a)}, added {int(r.only_b)} -> {changed / total_gpt:.1%} of {int(total_gpt)} GPT-5 spans")

    print("\n=== 4.2 Qualitative results (final classification) ===")
    ws = openpyxl.load_workbook(ROOT / "data" / "qualitative_classification_final.xlsx")["Facts most-least"]
    rows = [r for r in ws.iter_rows(min_row=2, values_only=True) if r[0]]
    for st in ["least", "most"]:
        sel = [r for r in rows if r[2] == st]
        tech = sum((r[9] or r[6]).startswith("Technical") for r in sel)
        print(f"{st}-mentioned facts: {tech} of {len(sel)} technical / legally formal")
    tot = long.groupby(["Casus", "Feit_nr", "Feit_omschrijving"]).genoemd_definitief.sum()
    print("facts never mentioned:", int((tot == 0).sum()), "| mentioned once:", int((tot == 1).sum()))
    print(tot[tot <= 1].to_string())

print(out.getvalue())
(ROOT / "results" / "paper_numbers.txt").write_text(out.getvalue(), encoding="utf-8")
print(f"-> {ROOT / 'results' / 'paper_numbers.txt'}")
