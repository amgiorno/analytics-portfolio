# Personal Library & Collection Analytics
Anne Giorno | Business and Operations Analytics portfolio

## Business question
How can a collector avoid unnecessary purchases, identify missing series volumes, understand reading status, and track spending when multiple editions of the same title are owned?

## Run the analysis
Requires Python 3.10+; no extra packages, network, accounts or personal information.
Run `python run_analysis.py` in this folder. It creates an in-memory SQLite database, loads an entirely fictional collection, executes five SQL queries, validates key results with assertions, and prints structured JSON. The included results.json is the verified output.

## Results on synthetic data
8 owned copies, 4 read, 3 unread, 1 currently reading. $67 recorded spending across 7 priced copies; one purchase price is unknown. The Lantern Chronicles has 3 of 5 main volumes owned, and Distant Skies has 2 of 3. One work has two distinct owned editions. These findings are illustrative rather than actual consumer behavior.

## Relational model
Users own collection items; items reference editions; editions reference works. Works may belong to a series. Many-to-many junction tables connect works to authors and genres.

```mermaid
erDiagram
 USERS ||--o{ COLLECTION_ITEMS : owns
 EDITIONS ||--o{ COLLECTION_ITEMS : identifies
 WORKS ||--o{ EDITIONS : has
 SERIES o|--o{ WORKS : includes
 WORKS ||--o{ WORK_AUTHORS : has
 AUTHORS ||--o{ WORK_AUTHORS : contributes
 WORKS ||--o{ WORK_GENRES : has
 GENRES ||--o{ WORK_GENRES : categorizes
```

## Implementation
- `schema.sql`: normalized SQLite tables, constraints and indexes.
- `sample_data.sql`: transparent, wholly synthetic fixture.
- `queries.sql`: ownership metrics, genre distribution, completion, missing-volume titles and duplicate editions.
- `run_analysis.py`: repeatable execution and verification.
- `results.json`: output of the checked analysis.

## Limitations
Series counts assume the roster of known published main volumes is complete. Unknown prices are not treated as free purchases. Reading counts are per owned copy, not distinct work. Multiple genre assignments may count an item in more than one genre. The standalone SQLite workflow is complete and reproducible; an independent browser catalog exists as a separate prototype but does not yet read this relational database. A hosted service, data integration and production deployment are future work.
