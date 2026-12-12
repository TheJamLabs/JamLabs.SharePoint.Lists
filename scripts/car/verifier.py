#!/usr/bin/env python3
"""
CAR Verifier — independently establishes whether a Continuous Assurance
Record satisfies the CAR policy.

The CAR has three components and this is the third:
  1. CAR Schema       (car.schema.v0.1.json)        — what evidence is recorded
  2. CAR Assurance Policy (assurance-policy.md)     — what is sufficient/current
  3. CAR Verifier     (this script)                 — whether the record meets it

The verifier NEVER declares software secure. It checks the EVIDENCE:
schema validity, evidence existence + SHA-256, finding<->assessment
correspondence, mandatory category coverage, currency, and remediation
accountability (fixes need verification evidence; accepted risks need a
decision authority and unexpired expiry).

Usage:
  verifier.py --car <car.json> [--repo-root <dir>] [--policy <md>]
              [--freshness-hours 24] [--offline] [--json]

Exit codes:
  0 = record admissible under the policy (findings may still be open)
  1 = policy violations found (report printed)
  2 = record unreadable or schema-invalid
"""

from __future__ import annotations

import argparse
import hashlib
import json
import sys
import urllib.request
from datetime import datetime, timedelta, timezone
from pathlib import Path
from typing import Any

REPO_ROOT_HINT = "Path to the repository root; relative/file:// evidence URIs resolve against it."


def load_json(path: Path) -> Any:
    with open(path, "r", encoding="utf-8") as fh:
        return json.load(fh)


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as fh:
        for chunk in iter(lambda: fh.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def resolve_uri(uri: str, repo_root: Path) -> Path | None:
    """Resolve a file:// or relative evidence URI against the repo root."""
    if uri.startswith("file://"):
        p = Path(uri[len("file://"):])
    elif uri.startswith("http://") or uri.startswith("https://"):
        return None  # handled by the online fetch path
    else:
        p = Path(uri)
    if not p.is_absolute():
        p = repo_root / p
    return p


def check_evidence(uri: str, want_sha: str, repo_root: Path, online: bool) -> tuple[bool, str]:
    """Returns (ok, detail). Verifies existence + SHA-256 match."""
    if uri.startswith("http://") or uri.startswith("https://"):
        if not online:
            return False, f"https evidence '{uri}' skipped (offline mode)"
        try:
            with urllib.request.urlopen(uri, timeout=30) as resp:
                data = resp.read()
        except Exception as exc:  # noqa: BLE001 - any fetch failure is a verifier finding
            return False, f"https evidence '{uri}' unreachable: {exc}"
    else:
        p = resolve_uri(uri, repo_root)
        if p is None or not p.is_file():
            return False, f"evidence '{uri}' does not exist (resolved against {repo_root})"
        try:
            data = p.read_bytes()
        except OSError as exc:
            return False, f"evidence '{uri}' unreadable: {exc}"
    actual = hashlib.sha256(data).hexdigest()
    if actual != want_sha:
        return False, f"evidence '{uri}' SHA-256 mismatch (got {actual[:12]}…, record says {want_sha[:12]}…)"
    return True, f"evidence '{uri}' exists and hash matches"


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--car", required=True, help="Path to the CAR JSON record")
    ap.add_argument("--repo-root", default=".", help=REPO_ROOT_HINT)
    ap.add_argument("--policy", default=None, help="Path to assurance-policy.md (informational; policy params are flags)")
    ap.add_argument("--freshness-hours", type=int, default=24, help="Freshness window in hours (policy §3)")
    ap.add_argument("--offline", action="store_true", help="Do not fetch https evidence URIs (they are reported as unverifiable)")
    ap.add_argument("--json", action="store_true", help="Emit machine-readable report")
    args = ap.parse_args()

    repo_root = Path(args.repo_root).resolve()
    car_path = Path(args.car)
    findings: list[dict[str, str]] = []
    schema_ok = True

    # ---- 0. load + schema validation -------------------------------------
    try:
        car = load_json(car_path)
    except Exception as exc:  # noqa: BLE001
        print(f"CAR UNREADABLE: {exc}")
        return 2
    try:
        import jsonschema  # type: ignore

        schema_path = Path(__file__).resolve().parent / "car.schema.v0.1.json"
        schema = load_json(schema_path)
        try:
            jsonschema.Draft202012Validator(schema).validate(car)
        except jsonschema.ValidationError as exc:
            schema_ok = False
            findings.append({"kind": "schema", "finding": str(exc)[:400]})
    except ImportError:
        print("WARNING: jsonschema not installed — skipping schema validation, structural checks only")

    def add(kind: str, finding: str) -> None:
        findings.append({"kind": kind, "finding": finding})

    assessments = {a["exam_id"]: a for a in car.get("assessments", [])}
    findings_list = car.get("findings", [])
    remediation = {r["finding_id"]: r for r in car.get("remediation", [])}

    # ---- 1. evidence existence + hash (policy §4) -------------------------
    evidence_uris: dict[str, str] = {}  # uri -> expected sha256

    def collect(refs: list[dict[str, str]]) -> None:
        for ref in refs or []:
            evidence_uris.setdefault(ref["uri"], ref["sha256"])

    collect(car.get("composition", {}).get("sbom", {}).get("refs"))
    for a in assessments.values():
        collect(a.get("evidence"))
    for f in findings_list:
        collect(f.get("evidence"))
    for r in remediation.values():
        collect((r.get("verification") or {}).get("evidence"))

    for uri, want in evidence_uris.items():
        ok, detail = check_evidence(uri, want, repo_root, online=not args.offline)
        if not ok:
            add("evidence", detail)

    # ---- 2. finding <-> assessment correspondence -------------------------
    for f in findings_list:
        ref = f.get("assessment_ref")
        if ref not in assessments:
            add("correspondence", f"finding {f['finding_id']} references unknown assessment '{ref}'")
            continue
        st = assessments[ref]["execution_status"]
        if st not in ("completed", "partial"):
            add("correspondence", f"finding {f['finding_id']} referenced assessment '{ref}' has execution_status '{st}'")

    # every executed assessment with findings reported must have findings recorded
    for exam_id, a in assessments.items():
        if a["execution_status"] in ("completed", "partial") and a["result"]["counts"]["total"] > 0:
            linked = [f for f in findings_list if f.get("assessment_ref") == exam_id]
            if not linked:
                add("correspondence", f"assessment '{exam_id}' reports {a['result']['counts']['total']} findings but none are recorded in findings[]")

    # ---- 3. mandatory category coverage (policy §1, §2) -------------------
    cats = {a["category"] for a in assessments.values()}
    coverage = car.get("composition", {}).get("coverage", {})
    has_deps = coverage.get("declared_dependencies", 0) > 0
    has_images = coverage.get("container_images", 0) > 0 or coverage.get("has_dockerfile", False)
    mandatory = {
        "dependency_scan": has_deps,
        "container_image_scan": has_images,
        "secret_scan": True,
        "repository_hygiene": True,
        "ci_configuration": True,
    }
    for cat, applies in mandatory.items():
        exams = [a for a in assessments.values() if a["category"] == cat]
        if not applies:
            continue
        if not exams:
            add("coverage", f"mandatory category '{cat}' has no assessment entry")
            continue
        if any(e["execution_status"] in ("completed", "partial") for e in exams):
            continue  # >=1 completed exam — category covered
        exam = exams[0]
        if exam["execution_status"] == "not_performed":
            add("coverage", f"mandatory category '{cat}' is 'not_performed' — incomplete evidence (policy §2)")
        elif exam["execution_status"] == "not_applicable" and not exam.get("status_detail"):
            add("coverage", f"mandatory category '{cat}' is 'not_applicable' without a reason")
        elif exam["execution_status"] == "failed":
            add("coverage", f"mandatory category '{cat}' failed — see assurance.gaps (policy §2)")

    # ---- 4. currency (policy §3) ------------------------------------------
    now = datetime.now(timezone.utc)
    window = timedelta(hours=args.freshness_hours)
    as_of = car.get("assurance", {}).get("currency", {}).get("as_of")
    if as_of:
        try:
            as_of_dt = datetime.fromisoformat(as_of.replace("Z", "+00:00"))
            if now - as_of_dt > window:
                add("currency", f"evidence as_of {as_of} older than {args.freshness_hours}h window")
        except ValueError:
            add("currency", f"assurance.currency.as_of '{as_of}' is not an ISO datetime")
    else:
        add("currency", "assurance.currency.as_of missing")

    # ---- 5. remediation accountability (policy §5) ------------------------
    for f in findings_list:
        rid = f["finding_id"]
        entry = remediation.get(rid)
        status = f.get("status", "open")
        if status in ("fixed", "risk_accepted", "deferred") and entry is None:
            add("remediation", f"finding {rid} is '{status}' but has no remediation entry")
            continue
        if entry is None:
            continue
        if entry["resolution"] == "fixed":
            ver = entry.get("verification") or {}
            if not ver.get("verified"):
                add("remediation", f"finding {rid} fixed but verification.verified is not true")
            if not ver.get("evidence"):
                add("remediation", f"finding {rid} fixed with NO verification evidence (policy §5)")
            if ver.get("verified") and ver.get("independent") is False:
                add("remediation", f"finding {rid} fix verified by the fixer's own evidence without independent verification")
        elif entry["resolution"] == "risk_accepted":
            auth = entry.get("decision_authority") or {}
            if not (auth.get("name") and auth.get("role") and auth.get("decided_at")):
                add("remediation", f"finding {rid} risk_accepted without identifiable decision authority (name/role/decided_at)")
            if not entry.get("expiry_date"):
                add("remediation", f"finding {rid} risk_accepted without expiry_date (policy §5)")
            else:
                try:
                    exp = datetime.fromisoformat(entry["expiry_date"]).replace(tzinfo=timezone.utc)
                    if exp < now:
                        add("remediation", f"finding {rid} risk acceptance EXPIRED {exp.isoformat()} — treat as open")
                except ValueError:
                    add("remediation", f"finding {rid} expiry_date '{entry['expiry_date']}' not an ISO date")
        elif entry["resolution"] == "deferred" and not entry.get("resolution_detail"):
            add("remediation", f"finding {rid} deferred without a reason (policy §5)")

    # ---- 6. assurance self-consistency (design decision 5) ----------------
    compl = car.get("assurance", {}).get("completeness", {})
    if compl.get("status") == "complete":
        missing_covered = {
            c for c, applies in mandatory.items()
            if applies
        } - set(compl.get("covered_categories", []))
        for cat in missing_covered:
            add("assurance", f"assurance.completeness claims 'complete' but '{cat}' is not covered")
    gaps = car.get("assurance", {}).get("gaps", [])
    failed_exams = [a["category"] for a in assessments.values() if a["execution_status"] == "failed"]
    for cat in failed_exams:
        if cat not in [g["category"] for g in gaps]:
            add("assurance", f"failed assessment category '{cat}' not listed in assurance.gaps (policy §2)")

    # ---- report ------------------------------------------------------------
    admissible = schema_ok and not findings
    report = {
        "car": str(car_path),
        "admissible": admissible,
        "schema_valid": schema_ok,
        "violations": findings,
        "checked_at": now.isoformat(timespec="seconds"),
    }
    if args.json:
        print(json.dumps(report, indent=2))
    else:
        print(f"CAR: {car_path}")
        print(f"Schema valid: {schema_ok}")
        print(f"Violations: {len(findings)}")
        for f in findings:
            print(f"  [{f['kind']}] {f['finding']}")
        print("VERDICT: admissible — evidence complete, current and accountable" if admissible
              else "VERDICT: NOT admissible — see violations above")
    return 0 if admissible else (1 if schema_ok else 2)


if __name__ == "__main__":
    sys.exit(main())
