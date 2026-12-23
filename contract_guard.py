"""contract_guard.py -- validate a result.json against the case's output_contract.

CLI
    python contract_guard.py --result result.json --contract contract.json
    python contract_guard.py --result result.json --requirements req.json
    python contract_guard.py --result result.json --contract contract.json --report guard.json

Exit codes
    0  every contract field is present (null values are reported, not hidden)
    1  at least one contract field is missing or has the wrong type
    2  the inputs themselves are unusable

Accepted contract shapes (all four occur in the wild)
    1. ["case_id", "artifact", ...]                        list of field names
    2. {"case_id": {...}, "artifact": {...}}               dict of field -> spec
    3. {"required": [...], "properties": {...}}            JSON schema subset
    4. {"fields": [...]}                                   wrapped list
"""

from __future__ import annotations

import argparse
import copy
import json
import os
import sys

import pptlib

TYPE_MAP = {
    "string": (str,),
    "number": (int, float),
    "integer": (int,),
    "boolean": (bool,),
    "object": (dict,),
    "array": (list,),
    "null": (type(None),),
}


def normalise_contract(contract):
    """Return {field: spec-or-None} from any supported contract shape."""
    if contract is None:
        return {}
    if isinstance(contract, list):
        return {str(item): None for item in contract}
    if isinstance(contract, dict):
        # a case file usually wraps the field list as {"output_contract": {...}},
        # and the check has to look at the inner object, not at the wrapper key
        if isinstance(contract.get("output_contract"), (dict, list)):
            return normalise_contract(contract["output_contract"])
        if "fields" in contract and isinstance(contract["fields"], list):
            return {str(item): None for item in contract["fields"]}
        if "properties" in contract and isinstance(contract["properties"], dict):
            specs = dict(contract["properties"])
            for name in contract.get("required") or []:
                specs.setdefault(name, None)
            return specs
        return {str(key): value for key, value in contract.items()}
    raise ValueError(f"unsupported contract type: {type(contract).__name__}")


DEFAULT_BY_TYPE = {
    "string": "",
    "number": 0.0,
    "integer": 0,
    "boolean": False,
    "array": [],
    "object": {},
    "null": None,
}


def failure_defaults(contract=None):
    """Build contract-shaped defaults for a failure exit that produced nothing."""
    payload = {
        "case_id": "",
        "status": "failed",
        "pptx": "",
        "pages": [],
        "failures": [],
        "uncertainties": [],
        "all_pass": False,
        "export_pdf": "",
        "pdf_path": "",
        "pdf_page_count": 0,
    }
    specs = normalise_contract(contract) if contract is not None else {}
    status_spec = specs.get("status") if isinstance(specs, dict) else None
    if isinstance(status_spec, dict) and isinstance(status_spec.get("enum"), list):
        allowed = status_spec["enum"]
        if payload["status"] not in allowed:
            for candidate in ("failed", "partial", "fail"):
                if candidate in allowed:
                    payload["status"] = candidate
                    break
    for field, spec in specs.items():
        if field in payload:
            continue
        declared = spec.get("type") if isinstance(spec, dict) else None
        if isinstance(declared, list):
            declared = next((item for item in declared if item != "null"), None)
        payload[field] = copy.deepcopy(DEFAULT_BY_TYPE.get(declared, ""))
    return payload


def apply_failure_defaults(payload, contract=None):
    """Fill missing required fields on a failure result without inventing data.

    A failure result never contains deck pages. If the input contract explicitly
    declares ``pages.minItems > 0``, keep the container length contract-shaped
    with a non-artifact diagnostic record (``produced=False``); no slide, PDF or
    cover is generated.
    """
    specs = normalise_contract(contract) if contract is not None else {}
    for field, value in failure_defaults(contract).items():
        if field not in payload or payload.get(field) is None:
            payload[field] = copy.deepcopy(value)
    if not isinstance(payload.get("pages"), list):
        payload["pages"] = []
    if not isinstance(payload.get("failures"), list):
        payload["failures"] = []
    if not isinstance(payload.get("uncertainties"), list):
        payload["uncertainties"] = []
    status_spec = specs.get("status") if isinstance(specs, dict) else None
    if isinstance(status_spec, dict) and isinstance(status_spec.get("enum"), list):
        if payload.get("status") not in status_spec["enum"]:
            payload["status"] = failure_defaults(contract)["status"]
    page_spec = specs.get("pages") if isinstance(specs, dict) else None
    min_items = int(page_spec.get("minItems") or 0) if isinstance(page_spec, dict) else 0
    if min_items > len(payload["pages"]):
        first_failure = payload["failures"][0] if payload["failures"] else {}
        check = first_failure.get("check") or "failure"
        detail = first_failure.get("detail") or "no deck was produced"
        payload["pages"] = [
            {"page": 0, "role": "failed", "produced": False,
             "failure": check, "detail": detail}
            for _ in range(min_items)
        ]
    return payload


def _lookup(payload, dotted):
    node = payload
    for part in dotted.split("."):
        if isinstance(node, dict) and part in node:
            node = node[part]
        else:
            return False, None
    return True, node


def validate(result, contract):
    specs = normalise_contract(contract)
    missing, wrong_type, null_fields, present, enum_errors = [], [], [], [], []
    for field, spec in specs.items():
        exists, value = _lookup(result, field)
        if not exists:
            missing.append(field)
            continue
        present.append(field)
        if value is None:
            null_fields.append(field)
            continue
        if isinstance(spec, dict) and isinstance(spec.get("enum"), list):
            if value not in spec["enum"]:
                enum_errors.append({"field": field, "value": value, "allowed": spec["enum"]})
                continue
        if isinstance(spec, dict) and spec.get("type"):
            declared = spec["type"]
            allowed = TYPE_MAP.get(declared if isinstance(declared, str) else "")
            if allowed and not isinstance(value, allowed):
                wrong_type.append({"field": field, "expected": declared,
                                   "actual": type(value).__name__})
                continue
            if declared == "array" and isinstance(value, list) and spec.get("minItems"):
                if len(value) < int(spec["minItems"]):
                    wrong_type.append({"field": field, "expected": f"minItems {spec['minItems']}",
                                       "actual": f"len {len(value)}"})
    semantic_errors = []
    warnings = result.get("warnings")
    if "warnings" in result and warnings is not None and not isinstance(warnings, list):
        semantic_errors.append({"field": "warnings", "error": "must be an array; warnings are advisory"})
    degradations = result.get("degradations")
    if "degradations" in result and degradations is not None and not isinstance(degradations, list):
        semantic_errors.append({"field": "degradations", "error": "must be an array; degradations are advisory"})
    if result.get("status") == "pass":
        if "all_pass" in result and result.get("all_pass") is not True:
            semantic_errors.append({"field": "all_pass", "error": "status=pass requires all_pass=true"})
        if result.get("failures"):
            semantic_errors.append({"field": "failures",
                                    "error": "status=pass requires failures=[]; warnings/degradations are not blocking"})
    nonblocking_failure_entries = [
        item.get("check") for item in (result.get("failures") or [])
        if isinstance(item, dict) and item.get("level") not in ("blocking", "", None)
    ]
    if nonblocking_failure_entries:
        semantic_errors.append({"field": "failures",
                                "error": "non-blocking entries belong in warnings/degradations",
                                "checks": nonblocking_failure_entries})
    ok = not missing and not wrong_type and not enum_errors and not semantic_errors
    return {
        "ok": ok,
        "checked_fields": sorted(specs.keys()),
        "present": present,
        "missing": missing,
        "wrong_type": wrong_type,
        "enum_violations": enum_errors,
        "semantic_errors": semantic_errors,
        "nonblocking_failure_entries": nonblocking_failure_entries,
        "warning_policy": "warnings and degradations are advisory and never treated as blocking; "
                          "valid deck with warning/degradation fields may be status=pass and all_pass=true",
        "null_fields": null_fields,
        "note": "null means the value could not be measured; it is reported instead of being invented",
    }


def check(result_path, contract):
    if not os.path.isfile(result_path):
        print(json.dumps({"ok": False, "error": f"result file missing: {result_path}"}, ensure_ascii=False))
        return 2
    payload = pptlib.read_json(result_path)
    report = validate(payload, contract)
    print(json.dumps(report, ensure_ascii=False, indent=2, sort_keys=True))
    return 0 if report["ok"] else 1


def main(argv=None):
    parser = argparse.ArgumentParser(description="validate result.json against output_contract")
    parser.add_argument("--result", required=True)
    parser.add_argument("--contract", help="contract JSON file")
    parser.add_argument("--requirements", help="requirement JSON file that embeds output_contract")
    parser.add_argument("--report", help="write the guard report here")
    args = parser.parse_args(argv)

    if args.contract:
        contract = pptlib.read_json(args.contract)
    elif args.requirements:
        contract = pptlib.load_requirements(args.requirements).get("output_contract")
        if contract is None:
            print(json.dumps({"ok": False, "error": "requirements file carries no output_contract"},
                             ensure_ascii=False))
            return 2
    elif os.path.isfile(os.path.join(os.path.dirname(os.path.abspath(args.result)), "requirements.json")):
        contract = pptlib.load_requirements(
            os.path.join(os.path.dirname(os.path.abspath(args.result)), "requirements.json")).get("output_contract")
    else:
        print(json.dumps({"ok": False, "error": "no contract supplied"}, ensure_ascii=False))
        return 2

    if not os.path.isfile(args.result):
        print(json.dumps({"ok": False, "error": f"result file missing: {args.result}"}, ensure_ascii=False))
        return 2

    report = validate(pptlib.read_json(args.result), contract)
    if args.report:
        pptlib.write_json(args.report, report)
    print(json.dumps(report, ensure_ascii=False, indent=2, sort_keys=True))
    return 0 if report["ok"] else 1


if __name__ == "__main__":
    sys.exit(main())
