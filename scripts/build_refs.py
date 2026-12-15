#!/usr/bin/env python3
"""Regenerate the schema references from scripts/schema_source.py, the single source of the schema.

Writes:
  assets/impact_pathway_template.xlsx   (via scripts/build_template.py)
  references/schema.json                (fields with label, required, description, values; types; lists)
  references/schema.md                  (human-readable reference)
  README.md                             (the field table under "Schema fields")

Usage: python3 scripts/build_refs.py
Edit fields, descriptions, labels, types or value descriptions in schema_source.py, never in the generated files.
"""
import json, pathlib, subprocess, sys
import openpyxl

HERE = pathlib.Path(__file__).resolve().parent
ROOT = HERE.parent
sys.path.insert(0, str(HERE))
import schema_source as s

# 1. template (its Lists sheet holds the value lists and the type table)
tpl = ROOT / "assets" / "impact_pathway_template.xlsx"
subprocess.run([sys.executable, str(HERE / "build_template.py"), str(tpl)], check=True)
ws = openpyxl.load_workbook(tpl)["Lists"]
L = {c.value: [x.value for x in ws[c.column_letter][1:] if x.value is not None] for c in ws[1] if c.value}

# 2. schema.json
types = {t: {"category": c, "rhythm": r, "description": s.TYPE_DESC[t]} for t, c, r in zip(L["type"], L["type_category"], L["type_rhythm"])}
lists = {k: L[k] for k in ["category", "input_kind", "change_in", "impact_area", "timeframe", "purpose", "timing", "stakeholders",
                           "indicator_type", "collection_method", "availability", "effort", "evidence_type"]}
lists["output_kinds"] = ["people", "artifacts", "relationships"]
fields = {}
for blk, f, req, desc, val in s.FIELDS:
    fields.setdefault(blk, {})[f] = {"label": s.field_label(blk, f), "required": req, "description": desc, "values": val}
schema = {"version": s.VERSION, "supported_versions": [s.VERSION],
          "older_versions": {"0.9": "no schema_version field; lift with scripts/migrate.py",
                             "0.10": "indicators without id, data attributes on the indicator; lift with scripts/migrate.py"},
          "renamed_types": {"selflearning_material": "self_learning_material"},
          "fields": fields, "types": types, "lists": lists, "value_descriptions": s.VALUE_DESC}
with open(ROOT / "references" / "schema.json", "w") as fh:
    json.dump(schema, fh, indent=1, ensure_ascii=False)

# 3. schema.md
out = [f"# Impact pathway schema (version {s.VERSION})", "",
       f"Every file starts with `schema_version: \"{s.VERSION}\"` (required). Files without it follow the 0.9 rules; lift them with `scripts/migrate.py`.", "",
       "Each pathway has three blocks: `service_activity_metadata`, `assessment_context` and `pathway` (inputs → activities → outputs → outcomes → impacts). Every entry on every stage has a required `id`; stages link to the next stage with `contributes_to`. Indicators and evidence are optional objects on activities, outputs, outcomes and impacts; inputs have none.", ""]
for blk, fs in fields.items():
    out += [f"## {blk}", "", "| field | required | description | values |", "|---|---|---|---|"]
    out += [f"| {f} | {v['required']} | {v['description']} | {v['values']} |" for f, v in fs.items()] + [""]
out += ["## Types per category (fixed rhythm)", "", "Pick the type whose description fits best. When two seem to fit, ask the person and name both descriptions.", "",
        "| type | category | rhythm | description |", "|---|---|---|---|"] + [f"| {t} | {v['category']} | {v['rhythm']} | {v['description']} |" for t, v in types.items()]
out += ["", "## Value lists", "", "Each value with a one-line description, to explain the options when you offer a choice."]
for k, v in lists.items():
    out += ["", f"### {k}", ""] + [f"- `{x}`: {s.VALUE_DESC.get(k, {}).get(x, '')}".rstrip(': ') for x in v]
(ROOT / "references" / "schema.md").write_text("\n".join(out) + "\n")

# 4. README field table (the table that starts with "| Block | Field |")
readme = ROOT / "README.md"
t = readme.read_text()
head = "| Block | Field | Description | Allowed values |"
if head in t:
    a = t.index(head); b = t.index("\n\n", a)
    rows = [head, "|---|---|---|---|"]
    for blk, f, req, desc, val in s.FIELDS:
        name = f"**`{f}`**" if req != s.O else f"`{f}`"
        rows.append(f"| {blk} | {name} | {desc.replace('|', '/')} | {val} |")
    readme.write_text(t[:a] + "\n".join(rows) + t[b:])
print("wrote references/schema.json, references/schema.md, README.md table, assets/impact_pathway_template.xlsx")
