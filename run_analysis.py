"""Reproducible personal library SQL case study; Python standard library only."""
from pathlib import Path
import sqlite3, json
ROOT=Path(__file__).resolve().parent
db=sqlite3.connect(":memory:")
db.row_factory=sqlite3.Row
for name in ["schema.sql","sample_data.sql"]:
    db.executescript((ROOT/name).read_text())
sql="\n".join(line for line in (ROOT/"queries.sql").read_text().splitlines() if not line.lstrip().startswith("--"))
queries=[q for q in sql.split(";") if q.strip()]
names=["ownership","genres","series_completion","missing_volumes","duplicate_works"]
results={name:[dict(row) for row in db.execute(query,{"user_id":1})]
         for name,query in zip(names,queries,strict=True)}
assert results["ownership"]==[{"owned_copies":8,"read_copies":4,"unread_copies":3,"recorded_spend_usd":67.0,"priced_copies":7}]
assert {r["name"]:r["owned_volumes"] for r in results["series_completion"]}=={"The Lantern Chronicles":3,"Distant Skies":2}
assert len(results["missing_volumes"])==3
assert results["duplicate_works"]==[{"title":"Lantern at Dawn","owned_copies":2}]
print(json.dumps(results,indent=2))
