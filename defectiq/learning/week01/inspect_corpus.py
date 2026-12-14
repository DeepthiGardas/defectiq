"""Phase 0 lab: inspect the corpus manifests with pandas."""
import pandas as pd

core = pd.read_csv("data/manifest_core.csv")
print(core.shape)
print(core.groupby("file_type").size().sort_values(ascending=False))
print(core.groupby("access_level").size())

restricted = core[~core["allowed_roles"].str.contains("employee")]
print(restricted[["doc_id", "allowed_roles"]])