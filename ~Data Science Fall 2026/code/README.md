# Lab code

## Association Rule Mining

The source handout is `ARM_Lecture_Handout.qmd`. Its matching runnable companion is
`ARM_Lecture_Handout.R`. Install `arules`, then use the same ten transactions in
both files to verify the hand calculation and run the Apriori examples.

```powershell
Rscript ARM_Lecture_Handout.R
quarto render ARM_Lecture_Handout.qmd --to pdf --output v2_ARM_Lecture_Handout.pdf
```

## Clustering

`Clustering_Lecture_Handout.qmd` introduces clustering concepts from easy to
difficult without manual calculations. `Clustering_Lecture_Handout.R` uses the same
small customer example for k-means, diagnostics, profiles, and hierarchical
comparison.

```powershell
Rscript Clustering_Lecture_Handout.R
quarto render Clustering_Lecture_Handout.qmd --to pdf
```

## Other runnable lab extracts

Runnable extracts from the **Try It Yourself** boxes in the main handout. Each file is
named for the chapter it comes from.

Files with no external data dependency run standalone and are listed as
*self-contained* below — those are the ones used to verify the labs. The rest
expect a dataset you supply; the handout box says which.

| File | Chapter | Self-contained? |
|---|---|---|
| `ch04_distance_descent.py` | 4 — The Mathematical Toolkit | yes |
| `ch06_base_rate.py` | 6 — Probability and Uncertainty | yes |
| `ch10_confounder.py` | 10 — Relationships and Causality | yes |
| `ch17_network_from_scratch.py` | 17 — Neural Network Foundations | yes |
| `ch28_fairness.py` | 28 — Responsible AI | yes |
| `ch29_provenance.py` | 29 — Research Methods | yes (needs a git repo) |

## Running

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install numpy pandas scikit-learn
python ch06_base_rate.py
```
