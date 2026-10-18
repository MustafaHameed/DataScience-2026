# Data Science for Learning Analytics — Fall 2026

The **Learning Analytics edition** of the BSIT Data Science unified handout.
Same course, same methods and the same opening sequence as
`../Data Science Fall 2026/`, which is left untouched. The difference is
the domain: every worked example, laboratory, figure, checkpoint and review
question here is about learners, courses and the decisions an institution
makes about them.

**Current build:** 230 pages · six parts, 28 chapters, seven appendices · zero
LaTeX errors, zero undefined references, zero overfull or underfull boxes, zero
font or PDF-string warnings.

## What changed from the multi-domain edition

### Removed

- **The Four Lenses panels**, one per chapter. The `fourlenses` environment and
  the `\lensLA`, `\lensPM`, `\lensIOT`, `\lensSEC` commands are no longer
  defined in `dshandout.sty`, so a leftover panel fails the build instead of
  printing. Where a panel's learning-analytics paragraph carried something
  worth keeping, it became an ordinary concept box in the chapter.
- **Four chapters** that existed to serve the other domains:
  24 Cloud & Edge Computing, 25 Data Science for IoT, 26 Data Science for
  Cybersecurity, 30 Managing Data Science Projects. The one idea from them this
  edition needs — containers — is now defined in Chapter 24 (MLOps).
- **The four-domain framing** in the front matter, the course map, the part
  openers and the capstone.

### Kept in the same order

Chapters 1–23 keep the multi-domain edition's sequence exactly. The later
chapters close up behind the removals:

| Multi-domain edition | This edition |
|---|---|
| 1–23 | 1–23 (unchanged order) |
| 27 MLOps | 24 |
| 28 Responsible AI | 25 |
| 29 Research Methods | 26 |
| 31 Communicating | 27 |
| 32 Capstone | 28 |

Part V is renamed **Learning Analytics in Production** (Data Engineering,
MLOps). Part VI is Ethics, Research Methods, Communication and the Capstone.

### Rewritten as learning analytics

Every example that used IoT, security, project-management or other non-education
data now uses student data. The largest changes:

| Ch | Was | Now |
|---|---|---|
| 1 | Four-domain examples; generic AI illustrations | New section *Learning Analytics: The Domain of This Course* (LAK 2011 definition, EDM and academic analytics, the five institutional data sources, what makes the domain hard); roles table with institutional researcher, learning designer, student-success adviser |
| 3 | Protocols, Celsius, sensor −999 | Programmes, Likert scales, clock time of submission, quiz −999 for unopened quizzes |
| 5 | API response times; a security login session | Minutes on an online quiz; an LMS session for a struggling student |
| 6 | Intrusion detector (1 in 10,000) | Online-exam proctor (1 in 1,000; precision ≈ 9%); expected value of an adviser's call; lab and `code/ch06_base_rate.py` rewritten and re-run |
| 9 | Support-ticket resolution times | Time on a lab exercise; error-types figure in terms of teaching formats |
| 10 | Hiring collider; firewall before/after | Honours-stream admission collider; attendance-policy before/after |
| 12 | Ticket triage vs turbine life | Planning tutorial groups vs predicting the pass line |
| 14 | Intrusion detector, same counts | Early-withdrawal model, same counts, so the ROC figure still matches |
| 16 | Compromised accounts | Clustering 12,000 students' first-month behaviour |
| 18 | Industrial-defect images; "server crashed" attention example | Scanned exam scripts; "student … withdrew"; new box on **deep knowledge tracing** |
| 19 | Server sizing horizon; adversarial drift | Peer-tutoring demand horizon; **feedback drift** (people responding to the model) |
| 20 | IT support tickets, phishing | Forum posts, course-evaluation comments, faculty-office email; Roman Urdu code-mixing |
| 21–22 | Firewall/IT examples; SIEM agent | Feedback drafting, prompt injection in an essay; a safely designed outreach agent |
| 23 | Sensor fleets | New subsection on **xAPI, learning record stores and Caliper**; identity reconciliation across registry, LMS and library |
| 28 | One problem across four domains | One problem across four LA settings: course failure, adaptive practice, course review, integrity screening |

Appendix D's answers, Appendix E's glossary (13 removed, 10 added, renumbered),
Appendix F's datasets (OULAD, UCI Student Performance, xAPI-Edu-Data, KDD Cup
2015, HarvardX–MITx, ASSISTments, EdNet, KDD Cup 2010) and Appendix G's schedule
(weeks 14–16 re-planned) all follow.

### Figure faults fixed along the way

These are in the multi-domain edition too; they are fixed here only.

- Agent-loop figure (Ch 22): the GOAL box sat underneath the MEMORY box.
- Conditional-probability and base-rate figures (Ch 6): labels printed over
  each other once the new wording was in place.

## Build

```powershell
.\build.ps1            # build DataScienceLA_Fall2026_Handout.pdf
.\build.ps1 -Clean     # remove aux files, then build
```

Same toolchain as the multi-domain edition (MiKTeX or TeX Live, `latexmk`,
Perl borrowed from Git for Windows when none is on `PATH`). `build.ps1` prints
the page count and every warning class, and exits non-zero on any error.

## Layout

| Path | Contents |
|---|---|
| `DataScienceLA_Fall2026_Handout.tex` | Master file. |
| `dshandout.sty` | Style, boxes, figure wrapper. Running head reads *Data Science (LA) — Fall 2026*. |
| `parts/00_*.tex` | Front matter and the six part openers. |
| `parts/01_*.tex` … `parts/28_*.tex` | The 28 chapters, numbered in teaching order. |
| `parts/A_*.tex` … `parts/G_*.tex` | Appendices A–G. |
| `code/` | Runnable lab extracts; see `code/README.md`. |
| `slides/` | The deck pipeline and `out/` — 29 lecture decks, 1,138 slides; see `slides/README.md`. |

## Not produced for this edition

The multi-domain folder also holds a one-page lecture schedule and a
course-at-a-glance sheet. Neither has
been made for this edition yet; Appendix G is the schedule of record.
