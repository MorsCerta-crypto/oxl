#!/usr/bin/env python3
"""Offline importer that extracts SpreadsheetML schema metadata from a local Microsoft Open-XML-SDK checkout without requiring .NET.

Usage:
    python scripts/import_sdk.py --sdk /path/to/Open-XML-SDK
"""

from __future__ import annotations

import argparse, json
from pathlib import Path

DEFAULT_REVISION = "431ab05cf160248cc3885a4a766026d4f8243792"
SPREADSHEETML_REL = Path("data/schemas/schemas_openxmlformats_org_spreadsheetml_2006_main.json")


def extract_child_sequence(particle: dict | None, types_by_name: dict[str, dict]) -> list[str]:
    "Flatten top-level element sequence order from an SDK particle definition."
    if not particle: return []
    out = []
    if "Name" in particle:
        qname = types_by_name.get(particle["Name"], {}).get("Name", "")
        if "/" in qname:
            local = qname.split("/", 1)[1].split(":")[-1]
            if local and local not in out: out.append(local)
    for item in particle.get("Items", []):
        for name in extract_child_sequence(item, types_by_name):
            if name not in out: out.append(name)
    return out


def extract_required_attrs(type_def: dict) -> list[str]:
    "Collect attributes marked Required in SDK validators."
    req = []
    for attr in type_def.get("Attributes", []):
        qname = attr.get("QName", "")
        local = qname.split(":")[-1] if ":" in qname else qname
        validators = attr.get("Validators", [])
        if any(v.get("Name") == "RequiredValidator" for v in validators) and local and local not in req: req.append(local)
    return req


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--sdk", type=Path, required=True, help="Path to local Open-XML-SDK checkout")
    parser.add_argument("--revision", default=DEFAULT_REVISION)
    parser.add_argument("--output", type=Path, default=Path("schema/metadata.json"))
    args = parser.parse_args()

    src = args.sdk / SPREADSHEETML_REL
    if not src.exists(): raise SystemExit(f"SpreadsheetML schema file not found at: {src}")

    raw = json.loads(src.read_text(encoding="utf-8"))
    types = raw.get("Types", [])
    types_by_name = {t["Name"]: t for t in types if "Name" in t}
    child_orders, required_attrs = {}, {}

    for t in types:
        name = t.get("Name", "")
        if "/" not in name: continue
        local = name.split("/", 1)[1].split(":")[-1]
        if not local: continue
        seq = extract_child_sequence(t.get("Particle"), types_by_name)
        if seq: child_orders[local] = seq
        req = extract_required_attrs(t)
        if req: required_attrs[local] = req

    payload = dict(sdk_revision=args.revision, source_file=str(SPREADSHEETML_REL),
        namespace=raw.get("TargetNamespace", "http://schemas.openxmlformats.org/spreadsheetml/2006/main"),
        type_count=len(types), child_orders=child_orders, required_attrs=required_attrs)
    args.output.parent.mkdir(parents=True, exist_ok=True)
    args.output.write_text(json.dumps(payload, indent=2) + "\n", encoding="utf-8")
    print(f"Wrote {len(child_orders)} child-order tables and {len(required_attrs)} required-attr rules ({len(types)} SDK types) to {args.output}")


if __name__ == "__main__": main()
