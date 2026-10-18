# `code/` — the schema, the seeder and the harnesses

Every figure the handout quotes was produced by a file in this folder, and
running that file reproduces it. This README says what each file is for and
what it does to your disk.

Everything is **Python 3 standard library plus SQLite**. There is nothing to
install, no server and no container. The `sqlite3` module that ships with
Python is the database. On the machine the handout was written on, that is
SQLite 3.51.2.

## Start here

```bash
python schema/seed.py university.db      # the database every lab from Ch 12 uses
sqlite3 university.db                    # or: python -m sqlite3 university.db
```

`seed.py` **deletes the file it is given** and rebuilds it from
`schema/v1_create.sql`, so it always produces the same 4,000 students. Point
it at a copy if you have work in the file you care about.

## The schema

| File | What it is |
|---|---|
| `schema/v1_create.sql` | Eight `STRICT` tables: department, instructor, course, prerequisite, section, student, student_phone, enrolment. The schema Chapter 9 maps from the ER diagram and Chapter 10 writes |
| `schema/v2_constraints.sql` | Chapter 11's migration: the twelve-step table rebuild that adds `email NOT NULL` to a table already full of rows, and sets `user_version = 2`. Run it only against a version-1 database |
| `schema/seed.py` | Reproducible data at any scale, from a fixed seed |

```bash
python schema/seed.py university.db                    # 4,000 students
python schema/seed.py big.db --students 100000
python schema/seed.py t.db --students 500 --seed 7
```

At the default size: 8 departments, 100 instructors, 48 courses, 1,500
sections, 4,000 students and 60,037 enrolments. Two irregularities are there
on purpose, because chapters depend on them: **73 sections have no
instructor** (Chapters 13 and 15), and **19,992 FALL2026 enrolments have no
grade yet** (Chapters 14 and 16).

As a module, `build(path, students=4000, seed=2026, fk=True)` returns an open
connection, and `counts(cx)` returns the row count per table. Every harness
from Chapter 13 on uses it.

Two files a lab tells the student to write are, correctly, **not here**:
`schema/v2_rollback.sql` (Ch 11) and `schema/v3_final.sql` (Ch 23, the
project).

## The measurement harnesses

Each harness is named for the chapter that quotes it and deletes what it
made. All of them work in a temporary directory except `m04_firstdatabase.py`,
which uses `code/m04_scratch.db` so that `--keep` leaves it somewhere you can
find it and look at it.

| File | Ch | What it measures | Options |
|---|---|---|---|
| `m04_firstdatabase.py` | 4 | Bytes and milliseconds from nothing to a row; page-by-page growth; `VACUUM` | `--growth`, `--keep` |
| `m08_constraints.py` | 8 | Foreign keys declared and not enforced; per-connection pragma; nulls in a `TEXT PRIMARY KEY`; enforcement cost, repeated | — |
| `m10_ddl.py` | 10 | Type affinity against `STRICT`; what `ORDER BY`, `MAX` and `AVG` do to a mixed column; the cost of `STRICT` | — |
| `m13_joins.py` | 13 | Four spellings of one join; `NATURAL JOIN`; inner against left; join cost with and without an index | `--quick` |
| `m15_subqueries.py` | 15 | Semi-join three ways, anti-join four ways, correlated against `GROUP BY`, with and without an index | `--quick` |
| `m16_grouping.py` | 16 | Aggregates and nulls; `GROUP BY` with and without an index; `WHERE` against `HAVING` bytecode; window against correlated rank | `--quick` |
| `m18_normalforms.py` | 18 | The wide one-table copy against the eight tables: size, the three anomalies, lookup and scan time | `--quick` |
| `m19_decomposition.py` | 19 | A lossy split's spurious tuples; a lost dependency; a trigger-maintained summary table and its break-even | `--quick` |
| `m20_views.py` | 20 | A view's compiled program against its query's; filter push-down; trigger cost against the same work by hand | `--quick` |
| `m21_indexes.py` | 21 | Point lookup at three sizes; **the crossover share**; what the optimiser picks; `+column`; `ORDER BY` | `--quick` |
| `m22_transactions.py` | 22 | Autocommit against a transaction; lost update, `DEFERRED` deadlock, `IMMEDIATE`; `busy_timeout`; commit batching and `synchronous` | — |

`--quick` uses smaller sizes; for Chapter 21 that is 200,000 rows instead of
1,000,000. The handout's figures come from full runs. The quick runs are for
`run_all.py`, which checks shapes, not numbers.

**Disk.** The harnesses use the system temp directory. Chapter 21's full run
builds a million-row table there. On a machine whose system drive is nearly
full, point `TEMP`/`TMP` somewhere roomier first.

## The two checkers

```bash
python run_all.py              # every harness; 58 claims about 11 chapters
python run_all.py --quick      # skip the slow ones (20, 21)
python run_all.py --ch 13 15   # just those
python run_all.py --list       # what it would run
python sync_labs.py            # every command the handout prints would run
python sync_labs.py --verbose  # and list what it checked
```

**`run_all.py`** matches each harness's output against patterns describing the
*shape* of what the handout claims. One example: Chapter 15's claim is that
`NOT IN` returned zero while `NOT EXISTS` returned three on the same data, not
that it took 0.76 ms. Claims about SQLite's file format (0 bytes, 8,192
bytes) are exact, because they do not depend on the machine. The exit status
is the number of claims that failed.

It has already earned its place. Chapter 20 once claimed that a trigger was
cheaper than the same `INSERT` written by hand. A full `run_all` overturned
it, and the chapter, its summary, a review question and Appendix C's answer
were all rewritten.

**`sync_labs.py`** checks that what the handout tells a student to type would
work. LaTeX will happily typeset a command that cannot run. It has six
contracts:

1. every `python <script>` a lab names exists, and every `--flag` given to it
   is one the script accepts;
2. every `.read <path>` exists;
3. every `PRAGMA` is one this SQLite knows;
4. every `INSERT INTO t VALUES (...)` gives as many values as `t` has
   columns, following the chapter's own `CREATE` and `ALTER ... ADD COLUMN`;
5. every `code/` path mentioned anywhere in the handout exists;
6. every `python <script>` in **any** listing, appendices included, gets the
   positional arguments the script declares.

Contracts 4 and 6 each found a real fault the first time they ran. Chapter 9's
lab inserted four values into an eight-column table. Appendix A's reset recipe
ran `seed.py 1000`, which would have created a database file named `1000`.

## The machine every timing was taken on

Appendix A states it: Intel Core i5-6600, 16 GB, Windows 11, Python 3.13.13,
SQLite 3.51.2, and a **mechanical disk**. Every millisecond in this folder's
output is a fact about that machine. The ratios are what should transfer, and
if one does not, that is worth investigating.
