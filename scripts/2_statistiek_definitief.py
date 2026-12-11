"""
Paper 1: statistics on the FINAL (post-discussion) fact counts, same design as V3 (Table 1).

Input : Analysis/Feitentelling_Paper1_per_document.csv (from irr_en_feitentelling.py), DV = Proportie_uniek_definitief
Output: Analysis/Statistiek_definitief_Paper1.xlsx  + Analysis/figuren_definitief/*.png

Models (Type II SS, as in the original analyse_resultaten.ipynb):
  1. ANOVA main effects      DV ~ Rechtsgebied + Model + Woorden + Detail                 -> F(., 154)
  2. ANOVA + 2-way interact. DV ~ (Rechtsgebied + Model + Woorden + Detail)^2              -> F(., 136)
Effect sizes: eta^2 = SS_effect / SS_total (what the original code computed) AND partial eta^2.
Also: Tukey HSD per factor, assumption checks, merged outputs (union over the 3 models), golden standard.
Robustness: the same main-effects ANOVA on the pre-discussion variants.
"""

from pathlib import Path

import matplotlib
import pandas as pd
import statsmodels.api as sm
from scipy import stats
from statsmodels.formula.api import ols
from statsmodels.stats.multicomp import pairwise_tukeyhsd

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402

ROOT = Path(__file__).resolve().parents[1]  # package root
AN = ROOT / "derived"
OUT_XLSX = ROOT / "results" / "Statistiek_definitief_Paper1.xlsx"
FIG = ROOT / "results" / "figures"
DV = "Proportie_uniek_definitief"
EN_DOMAIN = {"Huurrecht": "Tenancy", "Consumentenrecht": "Consumer", "Arbeidsrecht": "Employment"}
MODEL_ORDER = ["GPT", "Gemini", "DeepSeek"]
MODEL_LABEL = {"GPT": "GPT-4o", "Gemini": "Gemini 2.5 Pro", "DeepSeek": "DeepSeek-R1"}
COLORS = {"GPT": "#2a78d6", "Gemini": "#eb6834", "DeepSeek": "#1baf7a"}  # default palette slots 1-3
MARKERS = {"GPT": "o", "Gemini": "s", "DeepSeek": "^"}

df = pd.read_csv(AN / "Feitentelling_Paper1_per_document.csv", encoding="utf-8-sig")
df["Woorden"] = df["Woorden"].astype(int)
df["Model"] = pd.Categorical(df["Model"], MODEL_ORDER)


def anova(formula, data):
    fit = ols(formula, data=data).fit()
    t = sm.stats.anova_lm(fit, typ=2)
    ss_res = t.loc["Residual", "sum_sq"]
    t["eta_sq"] = t["sum_sq"] / t["sum_sq"].sum()
    t["partial_eta_sq"] = t["sum_sq"] / (t["sum_sq"] + ss_res)
    t.loc["Residual", ["eta_sq", "partial_eta_sq"]] = None
    t.index = [i.replace("C(", "").replace(")", "") for i in t.index]
    return t.reset_index().rename(columns={"index": "term", "PR(>F)": "p"}), fit


def report(t, term):
    r = t[t.term == term].iloc[0]
    res = int(t[t.term == "Residual"].iloc[0]["df"])
    p = "< .001" if r.p < .001 else f"= {r.p:.3f}".replace("0.", ".")
    return f"F({int(r.df)}, {res}) = {r.F:.2f}, p {p}, η² = {r.eta_sq:.3f}, partial η² = {r.partial_eta_sq:.3f}"


def desc(data, cols, dv=DV):
    g = data.groupby(cols, observed=True)[dv].agg(N="count", M="mean", SD="std").reset_index()
    return g.round(3)


# ---------------------------------------------------------------- models
main_f = f"{DV} ~ C(Rechtsgebied) + C(Model) + C(Woorden) + C(Detail)"
int_f = f"{DV} ~ (C(Rechtsgebied) + C(Model) + C(Woorden) + C(Detail))**2"
t_main, fit_main = anova(main_f, df)
t_int, fit_int = anova(int_f, df)

tukey = []
for f in ["Model", "Woorden", "Rechtsgebied", "Detail"]:
    tk = pairwise_tukeyhsd(df[DV], df[f].astype(str), alpha=0.05)
    s = pd.DataFrame(tk.summary().data[1:], columns=tk.summary().data[0])
    s.insert(0, "factor", f)
    tukey.append(s)
tukey = pd.concat(tukey)

resid = fit_int.resid
checks = pd.DataFrame([
    {"check": "Shapiro-Wilk on residuals (2-way model)", **dict(zip(["W", "p"], stats.shapiro(resid)))},
    {"check": "Levene across Model x Woorden cells",
     **dict(zip(["W", "p"], stats.levene(*[g[DV] for _, g in df.groupby(["Model", "Woorden"], observed=True)])))},
])

# robustness: pre-discussion variants
rob = []
for v in ["definitief", "annotator1_pre", "annotator2_pre", "unie_pre", "intersectie_pre", "gemiddelde_pre"]:
    t, _ = anova(f"Proportie_uniek_{v} ~ C(Rechtsgebied) + C(Model) + C(Woorden) + C(Detail)", df)
    for term in ["Woorden", "Model", "Rechtsgebied", "Detail"]:
        r = t[t.term == term].iloc[0]
        rob.append({"variant": v, "term": term, "F": round(r.F, 2), "p": round(r.p, 4),
                    "partial_eta_sq": round(r.partial_eta_sq, 3)})
rob = pd.DataFrame(rob)

# merged outputs: union of facts over the 3 models per case x words x detail
long = pd.read_csv(AN / "Feitentelling_Paper1_long.csv", encoding="utf-8-sig")
mg = (long.groupby(["Casus", "Woorden", "Detail", "Feit"])["genoemd_definitief"].max()
      .groupby(["Casus", "Woorden", "Detail"]).mean().rename("Proportie_uniek_merged").reset_index())
merged = mg.groupby("Woorden")["Proportie_uniek_merged"].agg(N="count", M="mean", SD="std").round(3).reset_index()
gold = (df.groupby("Woorden")["Proportie_mens"].agg(M="mean", SD="std").round(3).reset_index()
        .rename(columns={"M": "golden_M", "SD": "golden_SD"}))
merged = merged.merge(gold, on="Woorden").merge(
    desc(df, ["Woorden"]).rename(columns={"M": "single_model_M", "SD": "single_model_SD", "N": "N_single"}),
    on="Woorden")

# ---------------------------------------------------------------- write Excel
summary_lines = [
    ("Word count (H1a)", report(t_main, "Woorden")),
    ("Detail (H1b)", report(t_main, "Detail")),
    ("Model (H1c)", report(t_main, "Model")),
    ("Legal domain", report(t_main, "Rechtsgebied")),
    ("2-way model: Word count", report(t_int, "Woorden")),
    ("2-way model: Detail x Word count (H2a)", report(t_int, "Woorden:Detail") if "Woorden:Detail" in set(t_int.term)
     else report(t_int, "Detail:Woorden") if "Detail:Woorden" in set(t_int.term) else "n/a"),
    ("2-way model: Model x Domain", report(t_int, "Rechtsgebied:Model")),
    ("2-way model: Model x Detail", report(t_int, "Model:Detail")),
    ("2-way model: Model x Word count", report(t_int, "Model:Woorden")),
]
with pd.ExcelWriter(OUT_XLSX) as xw:
    pd.DataFrame(summary_lines, columns=["effect", "statistics"]).to_excel(xw, sheet_name="Summary", index=False)
    for name, cols in [("Desc Words", ["Woorden"]), ("Desc Model", ["Model"]), ("Desc Detail", ["Detail"]),
                       ("Desc Domain", ["Rechtsgebied"]), ("Desc Model x Domain", ["Model", "Rechtsgebied"]),
                       ("Desc Model x Words", ["Model", "Woorden"]), ("Desc Detail x Words", ["Detail", "Woorden"])]:
        desc(df, cols).to_excel(xw, sheet_name=name, index=False)
    t_main.round(4).to_excel(xw, sheet_name="ANOVA main effects", index=False)
    t_int.round(4).to_excel(xw, sheet_name="ANOVA 2-way", index=False)
    tukey.to_excel(xw, sheet_name="Tukey HSD", index=False)
    checks.round(4).to_excel(xw, sheet_name="Assumptions", index=False)
    merged.to_excel(xw, sheet_name="Merged + golden", index=False)
    rob.to_excel(xw, sheet_name="Robustness pre-discussion", index=False)

# ---------------------------------------------------------------- figures
FIG.mkdir(exist_ok=True)
plt.rcParams.update({"font.size": 10, "axes.spines.top": False, "axes.spines.right": False,
                     "axes.edgecolor": "#888888", "axes.labelcolor": "#222222", "xtick.color": "#444444",
                     "ytick.color": "#444444"})


def ci95(s):
    return stats.t.ppf(0.975, len(s) - 1) * s.std() / len(s) ** 0.5


def lineplot(xcol, xorder, xlabels, fname, title, groups=MODEL_ORDER, gcol="Model", glabel=MODEL_LABEL,
             colors=COLORS, markers=MARKERS):
    fig, ax = plt.subplots(figsize=(6, 4), dpi=200)
    n = len(groups)
    for i, g in enumerate(groups):
        sub = df[df[gcol] == g]
        m = [sub[sub[xcol] == x][DV].mean() for x in xorder]
        e = [ci95(sub[sub[xcol] == x][DV]) for x in xorder]
        xs = [j + (i - (n - 1) / 2) * 0.08 for j in range(len(xorder))]
        ax.errorbar(xs, m, yerr=e, color=colors[g], marker=markers[g], markersize=7, linewidth=2, capsize=3,
                    label=glabel[g])
        ax.annotate(glabel[g], (xs[-1], m[-1]), xytext=(8, 0), textcoords="offset points", va="center",
                    fontsize=9, color="#222222")
    ax.set_xticks(range(len(xorder)), xlabels)
    ax.set_ylim(0, 1)
    ax.set_ylabel("Proportion Unique (mean, 95% CI)")
    ax.yaxis.grid(True, color="#e5e5e5", linewidth=0.8)
    ax.set_axisbelow(True)
    ax.set_title(title, fontsize=11, loc="left")
    ax.legend(frameon=False, loc="lower right", fontsize=9)
    ax.set_xlim(-0.4, len(xorder) - 0.2)
    fig.tight_layout()
    fig.savefig(FIG / fname)
    plt.close(fig)


lineplot("Woorden", [50, 150, 250], ["50 words", "150 words", "250 words"], "graph_wordcount_by_model.png",
         "Facts mentioned by output length, per model")
lineplot("Rechtsgebied", ["Huurrecht", "Consumentenrecht", "Arbeidsrecht"], ["Tenancy", "Consumer", "Employment"],
         "graph_domain_by_model.png", "Facts mentioned by legal domain, per model")
lineplot("Woorden", [50, 150, 250], ["50 words", "150 words", "250 words"], "graph_wordcount_by_detail.png",
         "Facts mentioned by output length, per input detail", groups=["d1", "d2"], gcol="Detail",
         glabel={"d1": "Narrative only", "d2": "Narrative + legal criteria"},
         colors={"d1": "#2a78d6", "d2": "#eb6834"}, markers={"d1": "o", "d2": "s"})

# ---------------------------------------------------------------- console
print("ANOVA main effects:")
for k, v in summary_lines[:4]:
    print(f"  {k:<16} {v}")
print("Two-way model:")
for k, v in summary_lines[4:]:
    print(f"  {k:<40} {v}")
print("\nDescriptives:")
for cols in (["Woorden"], ["Model"], ["Detail"], ["Rechtsgebied"]):
    print(desc(df, cols).to_string(index=False))
print("\nTukey (p-adj < .05):")
print(tukey[tukey["reject"] == True].to_string(index=False))  # noqa: E712
print("\nAssumptions:\n", checks.round(4).to_string(index=False))
print("\nMerged + golden:\n", merged.to_string(index=False))
print("\nRobustness (Model):\n", rob[rob.term == "Model"].to_string(index=False))
