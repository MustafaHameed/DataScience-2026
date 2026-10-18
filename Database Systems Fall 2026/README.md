# Database Systems — Fall 2026

Teaching materials for the BSIT *Database Systems* course (**CS-103**, 2nd
semester, 4 credit hours, 3+1): a handout, lecture decks, one SQLite database
that the class builds week by week and that becomes the semester project, and
the measurements that keep the handout's claims honest.

**Dr. Mustafa Hameed · Department of Information Technology · The Islamia
University of Bahawalpur**

> **Status: complete.** All 23 chapters, all seven appendices, 24 decks, the
> one-page schedule, 11 measurement harnesses and a per-chapter PDF for every
> chapter and appendix. See [Not done](#not-done) for what was planned and
> left out.

---

## What is here

| Artefact | Size | Build with |
|---|---|---|
| `DBS_Fall2026_Handout.pdf` | **213 pp.**, 6 parts, 23 chapters, 7 appendices | `.\build.ps1` |
| `DBS_Fall2026_Lecture_Schedule.pdf` | one page, 16 weeks | `pdflatex DBS_Fall2026_Lecture_Schedule.tex` |
| `handouts/*.pdf` | **30 class extracts**, one per chapter and appendix | `python makechapters.py` |
| `slides/out/*.pptx` | **24 decks, 1,047 slides** (23 chapters + overview) | `python slides\build_slides.py --all --overview` |
| `code/` | the schema, a reproducible seeder, 11 harnesses, two checkers | `python code\run_all.py` |

### Per-chapter PDFs, for handing out in class

The master is the right thing for a student to keep and the wrong thing to
hand out in a ninety-minute class. `makechapters.py` builds the same `parts/`
files one chapter at a time. Each extract gets a cover sheet naming the week
it is taught, that week's laboratory and that week's assessment, all read from
`parts/G_schedule.tex`, which stays the single source of record.

```powershell
python makechapters.py            # all 23 chapters and 7 appendices
python makechapters.py 9 10       # just those
python makechapters.py A B        # appendices
```

Page numbers restart at 1 in each extract. Chapter, figure and table numbers
are the full volume's, so a reference followed in an extract lands where it
does in the book.

---

## HEC provenance

HEC **specified the course twice, then deleted its content.** That history
has to be traced rather than assumed.

| Edition | Status | Semester | Credits | Contents published? |
|---|---|---|---|---|
| **2017** | Computing Core, BSCS + BSSE + BSIT | IV, IV, **V** | 3-1 | **Yes — p. 88** |
| **2023** | Computing Core, all computing BS + ADCS | **2** | 4 (3-3) | **Yes — p. 58** |
| 2025 | Major Compulsory, BSCS + ADCS only (no BSIT) | III | 3+1 | **No — deleted** |

The department's 2nd-semester placement matches HEC 2023. The code, semester
and credit hours come from the registrar's CBT sheet (row 54). Unlike every
sibling course, this one has no `INFT-` twin code.

The course-content paragraph has **33 clauses, 32 distinct**. The Course
Specification traces every one of them to a chapter and marks the duplicate.

### Six defects in the published documents, recorded rather than inherited

The front matter states each one, with the correction the handout uses:

1. **The syllabus is textually frozen.** The 2023 text is the 2017 text word
   for word, plus one added full stop (`vs` → `vs.`). Then 2025 deletes it.
2. **The ER model comes after normalisation.** The clause list normalises a
   schema before designing one, and all four of HEC's own reference books do
   it the other way round. **The handout reorders, and says so.**
3. **"attributes" appears twice**, once in the relational-model clauses and
   once in the ER clauses.
4. **The prerequisite contradicts itself within one booklet.** HEC 2017's
   course page says *None*; all three of its scheme-of-studies tables say
   *Data Structures & Algorithms*. At 2nd semester Data Structures cannot be
   assumed, so the handout assumes none, and Chapters 21–22 are
   self-contained.
5. **The 2023 CLO table is mangled.** CLO-3's text is cut off mid-sentence and
   its remainder is printed as CLO-4. The real CLO-4 sits in a row with no
   number and no Bloom level.
6. **A Bloom level is wrong.** CLO-3, *"Identify functional dependencies and
   resolve database anomalies by normalizing database tables"*, is tagged
   **C2**. Resolving anomalies is C3 at least.

The four reference books carry **no publication years in any edition**, and
the editions named are old. Appendix E cites current editions and says why.

The handout publishes **HEC 2017's four CLOs verbatim**, with the Bloom error
flagged. It adds four department CLOs that cover HEC 2025's five rewritten
outcomes (transactions, concurrency, recovery, security), each marked as
departmental and traced back.

### Three topics the outline does not name

The Course Specification justifies each one:

- **Views and triggers (Ch 20).** Required by CLO-2 and by HEC 2025's security
  outcome, and assumed by *E-Commerce Application Development* downstream.
- **Schema evolution (Ch 11).** A student who cannot `ALTER` a schema cannot
  carry one database through sixteen weeks.
- **Security and authorisation (Ch 23).** Absent from 2017 and 2023 entirely,
  and required by name in HEC 2025.

---

## The tool decision: SQLite, and only SQLite

**HEC names no database product in any edition.** 2017 and 2023 say *"in any
DBMS"*; 2025 says *"popular database management systems"*. Choosing SQLite is
therefore within the published curriculum, not a departure from it.

It needs **no installation**. It ships inside Python, so
`python -c "import sqlite3; print(sqlite3.sqlite_version)"` is the whole
setup. That gives the first fortnight back to the subject. A database is one
file that can be copied, deleted and rebuilt from a script, which is what
makes "one database, built weekly" practical.

**What it costs** is stated in Appendix A and again in Chapter 23, because a
tool's limits are part of what students learn:

| Missing | How the handout handles it |
|---|---|
| Users, `GRANT`, `REVOKE` | Chapter 23 writes the SQL a server would need and runs it nowhere |
| Stored procedures | Taught by contrast; triggers carry the "logic in the database" argument |
| Row-level locking, isolation levels | `SQLITE_BUSY`, `busy_timeout` and `DEFERRED` vs `IMMEDIATE` are run; a two-row deadlock cycle is drawn |

### Two findings that each became a chapter

Both have the shape the series is built on: a feature that is declared and
accepted, and does nothing.

- **`PRAGMA foreign_keys` is 0 by default, per connection.** A correct
  `REFERENCES` clause is parsed and stored, and an orphan row still goes in
  without an error (Ch 8).
- **A column declared `INTEGER` accepts `'hello'`**, and `typeof()` reports
  `text`. The same table declared `STRICT` refuses it (Ch 10).

---

## One database, built weekly

The university enrolment database (students, courses, sections, instructors,
enrolments, grades, prerequisites) is created in Week 2 and every lab adds to
it. Nobody needs the domain explained, and it contains a genuine M:N
relationship (enrolment), a self-referencing one (prerequisites), a weak
entity (section) and real normalisation faults to find.

| Version | Made in | What it is |
|---|---|---|
| `code/schema/v1_create.sql` | Ch 9–10 | eight `STRICT` tables, mapped rule by rule from the ER diagram |
| `code/schema/v2_constraints.sql` | Ch 11 | the twelve-step rebuild that adds `email NOT NULL`; `user_version = 2` |
| `v2_rollback.sql`, `v3_final.sql` | Ch 11, Ch 23 | **written by the student**; the project hands in `v3_final.sql` |
| `code/schema/seed.py` | Ch 12 on | 4,000 students, 60,037 enrolments, 1,500 sections, the same rows on every machine |

The seeded data contains the irregularities the chapters rely on: 73 sections
with no instructor, and 19,992 FALL2026 enrolments with no grade yet.

---

## The measured strand

Eleven of the twenty-three chapters end with a number that was **produced by
running something, not asserted**. Each one comes from a harness in `code/`
and is quoted in a `\begin{measured}` box. The machine is described in
Appendix A: an Intel i5-6600 with a **mechanical disk**, which is why the
storage-bound figures are larger than a student's will be.

| Ch | Finding |
|---|---|
| 4 | **An empty database is 0 bytes**; one `CREATE TABLE` costs 8,192; the file grows in whole 4,096-byte pages, at rows 1, 181 and 351. 49.75 ms from nothing to a row read back |
| 8 | **Foreign keys are off by default**: the orphan is accepted, then refused with the pragma on, and the setting does not survive the connection. `TEXT PRIMARY KEY` stores a null. Enforcement costs **+24%** on bulk inserts. A single run said 3%, which is why the harness repeats |
| 10 | `'hello'` goes into `INTEGER`, `REAL` and `NUMERIC` columns unchanged. On a mixed column `AVG` reads text as 0 and still divides by every row, so a class average comes out **20% low**, silently. `STRICT` costs nothing measurable |
| 13 | **`NATURAL JOIN` returned 0 rows**, because `student` and `enrolment` both have a `semester` column that means different things. An inner join silently dropped **73 of 1,500 sections**. An unindexed join was 108× slower |
| 15 | **`NOT IN` returned 0** where `NOT EXISTS`, `LEFT JOIN … IS NULL` and `EXCEPT` all returned 3: one null empties it. A correlated sub-query was 4× slower than `GROUP BY` without an index, and **2× faster with one**. The cost was never the correlation |
| 16 | `COALESCE` to zero lowered the average by a third (2.383 → 1.590). `WHERE` and `HAVING` on a column **compile to the same program**. An index removed the grouping sort (5.5–6.2×) |
| 18 | One department name held 7,936 times; renaming it changed 7,869 rows, not 1. The wide table was 1.7× the size, **162× slower on an unindexed lookup**, and 1.5× faster only on a full scan |
| 19 | A lossy split **invented 143,768 tuples**, 4.7× the real facts. A trigger-maintained summary table saved 69.73 ms per read for 3.679 ms per write: break-even at **one read per 19 writes** |
| 20 | A view compiled to **the same 23 instructions** as the query it wraps, differing only in cursor numbers. An audit trigger cost what the same `INSERT` cost written by hand |
| 21 | An index was 3,501× faster on a point lookup at a million rows, and **stopped winning at about 2%** of the table. At the whole table it was 21× slower, and **the optimiser chose it anyway**: `sqlite_stat1` holds only row counts, and STAT4 is not compiled into Python's SQLite |
| 22 | Autocommit left a student enrolled in nothing. Two clerks **lost an update** with no transaction, deadlocked under `DEFERRED`, and were both counted under `IMMEDIATE`. One commit for 200 inserts was 165× faster than one each; `synchronous = OFF` was still 9× slower than batching |

**Several first drafts were wrong, and the handout says where.** Chapter 20's
harness first reported that a trigger was cheaper than the same insert written
by hand. A re-run overturned it, and the chapter now says how the claim was
established in three tries. Chapter 8's +24% was 3% on a single run. Chapter
15's "correlated sub-queries are slow" turned out to be "unindexed
sub-queries are slow." The *ratios* should reproduce on a student's machine;
the absolute numbers will not, and Appendix A says so.

---

## Building

```powershell
.\build.ps1                           # the handout
pdflatex DBS_Fall2026_Lecture_Schedule.tex
python makechapters.py                # the 30 class extracts
python checkfigs.py                   # TikZ line-break and reserved-name traps
python checklabs.py                   # listings: ASCII, <= 76 cols, step markers
python code\sync_labs.py              # every command the handout prints would run
python code\run_all.py                # every quoted result still holds
python slides\texparse.py --all       # every chapter parses; Q/A counts match
python slides\scanprose.py            # no sibling course's prose survives
python slides\figures\extract_figures.py
python slides\build_slides.py --all --overview
python slides\qa.py --render          # static checks, then LOOK at the sheets
```

`build.ps1` and `makechapters.py` both need Perl for `latexmk`. MiKTeX ships
the script but not an interpreter, so both borrow the one bundled with Git for
Windows.

### What "clean" means

| Gate | Required | Now |
|---|---|---|
| handout build | 0 errors, 0 undefined refs, 0 overfull, 0 underfull, 0 font, 0 PDF-string warnings | ✅ **213 pp.** |
| schedule build | one page, 0 errors | ✅ |
| `makechapters.py` | 30 extracts, 0 errors and 0 undefined refs each | ✅ 30/30 |
| `checkfigs.py` | clean | ✅ |
| `checklabs.py` | clean | ✅ |
| `code/sync_labs.py` | six contracts: scripts, flags, positionals, `.read` paths, pragmas, `INSERT` widths | ✅ 121 checked, 0 problems |
| `code/run_all.py` | every quoted result's shape still holds | ✅ **58/58** |
| `texparse.py --all` | every chapter parses; 3 checkpoints = 3 answers | ✅ **23/23** |
| `scanprose.py` | **0 suspicious literals** | ✅ |
| `qa.py` | static checks clean | ✅ |
| `qa.py --render` | **every contact sheet looked at** | ✅ 24/24 |

`run_all.py` checks the *shape* of each result, not the number. Some claims
are exact (0 bytes, 8,192 bytes) because they are facts about SQLite's file
format, not about the machine. If a check fails, the handout and the software
have diverged, and the first job is to find out which one moved.

---

## Authoring contract

```latex
\chapter{...}\label{ch:shortname}
\locator{<part 1-6>}{<part title>}
\begin{outcomes} ... \end{outcomes}      % 5 Bloom-verb outcomes
\begin{prereq}   ... \end{prereq}
\begin{keyterms} ... \end{keyterms}      % every term defined in the chapter
\section{...}                            % 2-5 sections, mixing:
  definitionbox / conceptbox / alertbox / examplebox
  \begin{measured} ... \end{measured}    % 11 chapters only
  \dsfig{<TikZ>}{caption}{label}
  \begin{worked} ... \end{worked}        % every arithmetic step shown
\begin{pitfall}        ... \end{pitfall}
\begin{lab}[title]     ... \end{lab}     % steps marked -- --- n. or # --- n.
\begin{checkpoint}     ... \end{checkpoint}   % exactly 3
\begin{chaptersummary} ... \end{chaptersummary}
\begin{reviewq}        ... \end{reviewq}      % 7: 2 MCQ, 3 Short, 2 Applied
```

### Style additions this course needs

- **`\relation{student}{roll\_no, name}`**: a relation schema in the
  standard notation; **`\relkey{...}`** underlines a key with a lowered rule,
  so the underline does not merge with an underscore.
- **`\fd{A, B}{C}`**: a functional dependency with a proper arrow.
- **`\sqlkw{GROUP BY}`**: SQL keywords in running prose.
- **`\ent{student}`**: an entity name, in small capitals that stay upright
  inside bold. **`\unk`**: SQL's third truth value, *unknown*.
- **`R{width}`**: a right-aligned column type for numbers.

Each one is also handled by the slide pipeline, in `texparse.py` (and in
`mathrender.py` for the ones that appear in maths).

### Table widths

`\tabcolsep` costs about 0.42 cm per gap between columns. Column widths must
total **15.0 cm at top level** and **14.3 cm inside a box**, gaps included.

---

## Layout

```
Database Systems Fall 2026/
├── DBS_Fall2026_Handout.tex     master: 6 parts, 23 chapters, 7 appendices
├── DBS_Fall2026_Lecture_Schedule.tex   the one-page schedule
├── dbshandout.sty               house style + \relation, \fd, \sqlkw, measured
├── dbschapter.sty               cover sheet for a single-chapter extract
├── makechapters.py              builds handouts/, one PDF per chapter
├── build.ps1  checklog.py  checkfigs.py  checklabs.py
├── parts/                       00_frontmatter, 6 openers, chapters, A–G
├── handouts/                    30 class extracts
├── code/                        schema, seeder, 11 harnesses — see its README
├── assets/                      logos
└── slides/                      the deck pipeline — see slides/README.md
```

**`parts/G_schedule.tex` is the source of record for the schedule.** The
slide pipeline and `makechapters.py` both parse that appendix, not the
one-page PDF.

**`parts/C_answers.tex` has a hard format contract**: `\ansch{<N> --- <title>}`
followed by an `ans` environment of **exactly three** items. The title must
contain no braces, because the parser reads it with `[^}]*`.
`texparse.py --all` checks it.

---

## Scope

Everything in this course runs against **a database file the student created,
on a machine they own**. Chapter 23 demonstrates SQL injection against
`university.db` with invented data. Appendix A §A.6 states that running the
same thing against any system the student does not own and has not been
authorised in writing to test is a criminal offence in Pakistan under the
**Prevention of Electronic Crimes Act 2016**, sections 3 and 4.

---

## Not done

- **`code/queries/`**, planned as runnable copies of the SQL the handout
  quotes, was not created. Every query a student needs is in a lab listing,
  and `sync_labs.py` checks those against the schema instead.
- **`code/schema/v3_normalised.sql`**, also in the plan, does not exist,
  because it would be a copy of v1. Chapter 18 builds the wide one-table copy
  and decomposes it back into *exactly* the tables designed in Part III.
  That is the chapter's point, and a separate file would hide it.
- The curriculum map in `../HEC AI-DS Curriculum Map/` has no entry for this
  course. That was out of scope.
- No git commit has been made; nothing is staged.
