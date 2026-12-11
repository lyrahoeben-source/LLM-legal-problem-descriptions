"""Robustness checks reported in 4.1.2, Method (IRR) and Discussion.

1. Actual output length: words per model and word limit, share of outputs over the limit, and the
   main-effects ANOVA with the actual word count added.
2. Linear mixed model with a random intercept per case (outputs are nested in cases; legal domain varies
   only between cases), plus likelihood-ratio tests for the two-way interactions.
3. Fact-level agreement between the two annotators before discussion (1,674 fact-output pairs).
4. Share of fully complete outputs (Proportion Unique = 1) per word limit.
5. Recall of the least/most mentioned facts (4.2) by class and input detail.
Writes results/robustness_checks.txt.
"""
import json
import re
import warnings
from pathlib import Path

import pandas as pd
import statsmodels.api as sm
import statsmodels.formula.api as smf
from scipy import stats

warnings.filterwarnings("ignore")
ROOT = Path(__file__).resolve().parents[1]
out = []
say = lambda *a: out.append(" ".join(str(x) for x in a))  # noqa: E731

docs = json.loads((ROOT / "data/lawnotation_export_pre-discussion.json").read_text())["documents"]
words = pd.DataFrame([{"Document": x["name"], "words": len(re.findall(r"\w[\w'’-]*", x["full_text"]))} for x in docs])
d = pd.read_csv(ROOT / "derived/Feitentelling_Paper1_per_document.csv").merge(words, on="Document")
d["Model"] = pd.Categorical(d.Model, ["DeepSeek", "GPT", "Gemini"])
d["Rechtsgebied"] = pd.Categorical(d.Rechtsgebied, ["Arbeidsrecht", "Consumentenrecht", "Huurrecht"])
y = "Proportie_uniek_definitief"

say("== 1. Actual output length (word tokens)")
say(d.pivot_table(index="Model", columns="Woorden", values="words", aggfunc="mean", observed=True).round(0).to_string())
say("share of outputs over the word limit:")
say(d.groupby("Model", observed=True).apply(lambda g: (g.words > g.Woorden).mean()).round(3).to_string())
m = smf.ols(f"{y} ~ C(Model) + C(Woorden) + C(Detail) + C(Rechtsgebied) + words", d).fit()
say("main-effects ANOVA (Type II) with actual word count:")
say(sm.stats.anova_lm(m, typ=2).round(3).to_string())

say("\n== 2. Mixed model, random intercept per case (REML)")
base = f"{y} ~ C(Model) + C(Woorden) + C(Detail) + C(Rechtsgebied)"
mm = smf.mixedlm(base, d, groups=d.Casus).fit(reml=True)
ci = mm.conf_int()
say(pd.DataFrame({"b": mm.params, "ci_low": ci[0], "ci_high": ci[1], "p": mm.pvalues}).round(3).to_string())
dom = [c for c in mm.params.index if "Rechtsgebied" in c]
w = mm.wald_test(" , ".join(f"{c} = 0" for c in dom), scalar=True)
say(f"legal domain (Wald): chi2({len(dom)}) = {float(w.statistic):.2f}, p = {float(w.pvalue):.3f}")
say("likelihood-ratio tests for interactions (ML):")
ml = lambda f: smf.mixedlm(f, d, groups=d.Casus).fit(reml=False)  # noqa: E731
m0 = ml(base)
for name, extra, df in [("Model x Domain", "C(Model):C(Rechtsgebied)", 4), ("Model x Word Count", "C(Model):C(Woorden)", 4),
                        ("Detail x Word Count", "C(Detail):C(Woorden)", 2)]:
    lr = 2 * (ml(f"{base} + {extra}").llf - m0.llf)
    say(f"  {name}: chi2({df}) = {lr:.2f}, p = {stats.chi2.sf(lr, df):.4f}")

say("\n== 3. Fact-level agreement annotator 1 vs annotator 2 (before discussion)")
lng = pd.read_csv(ROOT / "derived/Feitentelling_Paper1_long.csv")
a, b = lng.genoemd_annotator1_pre, lng.genoemd_annotator2_pre
po = (a == b).mean()
pe = a.mean() * b.mean() + (1 - a.mean()) * (1 - b.mean())
say(f"n = {len(lng)}, agreement = {po:.3f}, Cohen's kappa = {(po - pe) / (1 - pe):.3f}")

say("\n== 4. Share of fully complete outputs (Proportion Unique = 1)")
say(d.groupby("Woorden")[y].apply(lambda s: (s >= 0.999).mean()).round(3).to_string())
say(d[d[y] >= 0.999].groupby(["Woorden", "Model"], observed=True).size().to_string())

say("\n== 5. Recall of the 4.2 facts by class and input detail")
q = pd.read_excel(ROOT / "data/qualitative_classification_final.xlsx")
q["class"] = q["Final class (if different from proposal)"].fillna(q["Proposed class"]).str.split(" /").str[0]
q["Feit_nr"] = q.Fact.str.extract(r"(\d+)").astype(int)
q["Casus"] = q.Case.map({
    "Defects (tenancy)": "Gebreken", "Fixed working hours (employment)": "Vaste arbeidsomvang",
    "Non-conformity (consumer)": "Non conformiteit", "Predictable work schedule (employment)": "Voorspelbaar werkrooster",
    "Renovation (tenancy)": "renovatie", "Right of withdrawal (consumer)": "Herroepingsrecht",
    "Study costs (employment)": "Studiekostenbeding", "Termination (tenancy)": "Ontbinding",
    "Urgent personal use (tenancy)": "Dringend eigen gebruik"})
x = lng.merge(q[["Casus", "Feit_nr", "class", "Set"]], on=["Casus", "Feit_nr"])
say(x.pivot_table(index=["Set", "class"], columns="Detail", values="genoemd_definitief", aggfunc="mean").round(3).to_string())

txt = "\n".join(out)
(ROOT / "results/robustness_checks.txt").write_text(txt + "\n")
print(txt)
