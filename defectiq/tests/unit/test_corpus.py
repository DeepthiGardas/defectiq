import json
from pathlib import Path

import pandas as pd

SETS = ("core", "update", "experiment")


def test_manifest_files_exist():
    for name in SETS:
        df = pd.read_csv(f"data/manifest_{name}.csv")
        for _, row in df.iterrows():
            if row["action"] == "delete":
                continue
            assert (Path("data") / row["file_path"]).exists(), row["file_path"]


def test_golden_questions_reference_known_docs():
    ids = set()
    for name in SETS:
        ids |= set(pd.read_csv(f"data/manifest_{name}.csv")["doc_id"])
    for q in json.load(open("evals/datasets/golden_qa.json", encoding="utf-8")):
        for doc_id in q["source_doc_ids"]:
            assert doc_id in ids, doc_id