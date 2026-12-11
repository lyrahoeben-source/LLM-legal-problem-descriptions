# Replication package – LLM-generated legal problem descriptions

This package contains only the data and code needed to reproduce the results reported in the paper
(quantitative results 4.1, qualitative results 4.2, inter-annotator agreement, and the pre-annotation check in the Limitations).
Annotator identities are anonymised: **annotator 1** and **annotator 2** are the two human annotators,
**annotator 3 / `gpt5_preannotation`** is the unmodified GPT-5 (`gpt-5-2025-08-07`) pre-annotation.

## Contents

```
data/                                   input data (not modified by the scripts)
  lawnotation_export_pre-discussion.json    all 162 model outputs (full text) with the annotations of
                                            annotator 1, annotator 2 (independent review) and annotator 3 (GPT-5)
  lawnotation_export_post-discussion.json   the 97 outputs re-annotated in the consensus discussion
  lawnotation_agreement/labels.csv, pairs.csv   LawNotation agreement statistics per label / annotator pair
  fact_lists.md                             predefined fact list per case (labels "feit 1" ... "feit N")
  human_benchmark.xlsx                      golden-standard (expert) fact counts per case and word limit
  qualitative_classification_final.xlsx     final classification of the most/least mentioned facts (4.2)
derived/                                written by script 1
  Feitentelling_Paper1_long.csv             one row per output x fact (1,674 rows): final consensus code
                                            and every pre-discussion variant (each annotator, union, intersection, GPT-5)
  Feitentelling_Paper1_per_document.csv     Proportion Unique per output (162 rows)
  Feitentelling_Paper1.xlsx                 the same tables as a workbook, with explanations
  IRR_Paper1_Lawnotation.xlsx               agreement summary (per label and per annotator pair)
results/                                written by scripts 2-6
  Statistiek_definitief_Paper1.xlsx         descriptives, ANOVA, Tukey HSD, assumptions, merged outputs + golden standard, robustness
  figures/boxplot_graph1-3_*.png            Graphs 1-3
  Kwalitatief_4.2_classificatie_PROPOSED.xlsx   automatic selection of most/least mentioned facts (before manual checking)
  paper_numbers.txt                         every number reported in the paper, per section
  robustness_checks.txt                     actual output length, mixed model (case random intercept), fact-level agreement
scripts/
  1_irr_en_feitentelling.py   exports -> fact counts per output and agreement summary
  2_statistiek_definitief.py  ANOVA main effects F(.,154) and with all two-way interactions F(.,136) (Type II SS,
                              partial eta squared), Tukey HSD, merged outputs, golden standard, robustness
  3_figuren_boxplots.py       Graphs 1-3
  4_kwalitatief_classificatie.py   selects the two most / two least mentioned frequency levels per case (ties included)
  5_reproduce_paper_numbers.py     prints all reported numbers, incl. model interactions without ChatGPT
                                   and the comparison of the human annotations with the GPT-5 pre-annotation
  6_robustness_checks.py           actual word counts vs. word limits, ANOVA with actual word count, linear mixed model
                                   with a random intercept per case (+ LR tests for interactions), fact-level kappa,
                                   share of fully complete outputs, recall of the 4.2 facts by input detail
```

## How to run

```
pip install -r requirements.txt        # Python >= 3.11
python3 scripts/1_irr_en_feitentelling.py
python3 scripts/2_statistiek_definitief.py
python3 scripts/3_figuren_boxplots.py
python3 scripts/4_kwalitatief_classificatie.py
python3 scripts/5_reproduce_paper_numbers.py
python3 scripts/6_robustness_checks.py
```

Script 1 resolves the single disagreement that remained after discussion (coded as "not mentioned", see `OVERRIDES`).

## Variable names (Dutch)

| Name | Meaning |
|---|---|
| `Model` | `GPT` = GPT-4o (called ChatGPT in the paper), `Gemini` = Gemini 2.5 Pro, `DeepSeek` = DeepSeek-R1 |
| `Woorden` | word limit (50, 150, 250) |
| `Detail` | `d1` = case narrative only, `d2` = narrative + structured legal criteria |
| `Rechtsgebied` | legal domain: `Huurrecht` = tenancy, `Consumentenrecht` = consumer, `Arbeidsrecht` = employment |
| `Casus` | case (9) |
| `Feit` / `Feit_nr` | fact label within the case |
| `genoemd_definitief` | fact mentioned (1) or not (0), final consensus |
| `genoemd_annotator1_pre`, `genoemd_annotator2_pre` | each annotator's independent coding before discussion |
| `genoemd_unie_pre`, `genoemd_intersectie_pre`, `genoemd_gemiddelde_pre` | union / intersection / mean of the two annotators before discussion |
| `genoemd_gpt5_voorannotatie` | GPT-5 pre-annotation |
| `Proportie_uniek_definitief` | Proportion Unique (recall): share of the case's facts mentioned at least once |

Model outputs and fact lists are in Dutch. All persons named in the case narratives and outputs are fictional.
