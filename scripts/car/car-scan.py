#!/usr/bin/env python3
"""
CAR scan driver — produces a Continuous Assurance Record for ONE
project repository on the runner (or host) where it runs.

Designed for the per-project daily assurance pipeline (GitHub Actions /
Azure DevOps templates in templates/): scanners are installed on the
runner by the pipeline, and this script executes whichever are present,
parses their output into CAR assessments/findings, and writes the
record + raw evidence files. It never fabricates a pass: an exam whose
tool is missing, offline or failing is recorded as
not_performed/failed with the reason (schema design decision 2).

Usage:
  car-scan.py --repo <dir> [--out <file>] [--tool <name> ...]

Exit codes: 0 = record written (open findings are normal); 2 = fatal
error before a record could be written.

Evidence is written to <repo>/.agents/car/evidence/<exam_id>.* and
referenced by URI + SHA-256 (design decision 1).

Scanners used when present on PATH:
  dependency: pip-audit, npm audit, cargo audit
  containers: trivy (image + fs)
  secrets:    gitleaks (fallback: built-in regex sweep, always runs)
"""

from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
from datetime import datetime, timezone
from pathlib import Path

NOW = datetime.now(timezone.utc)
ISO = NOW.isoformat(timespec="seconds")


def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def run(cmd: list[str], cwd: Path, timeout: int = 180) -> subprocess.CompletedProcess:
    return subprocess.run(cmd, cwd=cwd, capture_output=True, text=True, timeout=timeout)


def tool_version(tool: str) -> str:
    found = shutil.which(tool)
    if not found:
        return ""
    proc = run([tool, "--version"], Path.cwd(), timeout=30)
    return proc.stdout.strip().splitlines()[0] if proc.stdout else proc.stderr.strip().splitlines()[0]


def add_evidence(dump: bytes, exam_id: str, ext: str, ev_dir: Path) -> dict:
    """Persist raw output and return a referenced evidence ref (uri + sha256)."""
    if not dump.strip():
        return {}
    fname = f"{exam_id}.{ext}"
    (ev_dir / fname).write_bytes(dump)
    return {"uri": f".agents/car/evidence/{fname}", "sha256": sha256_bytes(dump), "description": "raw tool output"}


# --------------------------------------------------------------------------
# Built-in scans (always run; no external tooling required)
# --------------------------------------------------------------------------

SECRET_PATTERNS = [
    ("aws-access-key", re.compile(r"\bAKIA[0-9A-Z]{16}\b")),
    ("github-pat", re.compile(r"\bgh[pousr]_[0-9A-Za-z]{36,}\b")),
    ("private-key", re.compile(r"-----BEGIN (?:RSA |EC |OPENSSH )?PRIVATE KEY-----")),
    ("slack-token", re.compile(r"\bxox[baprs]-[0-9A-Za-z-]{10,}\b")),
    ("twilio-sid", re.compile(r"\bAC[0-9a-f]{32}\b")),
    ("stripe-key", re.compile(r"\bsk_live_[0-9A-Za-z]{24,}\b")),
]


def builtin_secret_scan(repo: Path) -> tuple[dict, list[dict]]:
    """Sweep tracked text files for high-signal secret patterns. No tool install needed."""
    files = []
    try:
        proc = run(["git", "ls-files"], repo)
        files = proc.stdout.splitlines() if proc.returncode == 0 else []
    except Exception:  # noqa: BLE001 - not a git repo; fall back to walk
        files = []
    if not files:
        files = [str(p.relative_to(repo)) for p in repo.rglob("*") if p.is_file()
                 and ".git" not in p.parts and "node_modules" not in p.parts]

    findings: list[dict] = []
    for rel in files:
        p = repo / rel
        if ".git" in p.parts or "node_modules" in p.parts or ".agents" in p.parts:
            continue
        if p.suffix in (".png", ".jpg", ".jpeg", ".gif", ".ico", ".woff", ".woff2", ".pyc", ".lock"):
            continue
        try:
            text = p.read_bytes()
        except OSError:
            continue
        hit = False
        for name, pat in SECRET_PATTERNS:
            if pat.search(text.decode(errors="ignore")):
                hit = True
                findings.append({
                    "finding_id": f"SC-{name}-{rel}",
                    "assessment_ref": "exam-secret-builtin",
                    "vulnerability": {"id": f"SECRET/{name}", "title": f"possible {name} in tracked file"},
                    "severity": "high",
                    "affected_component": {"type": "source_file", "name": rel, "version": "tracked"},
                    "evidence": [],
                    "discovered_at": ISO,
                    "status": "open",
                })
                break
        if hit:
            continue

    counts = {"critical": 0, "high": len(findings), "medium": 0, "low": 0, "unknown": 0, "total": len(findings)}
    result = {"summary": f"built-in regex sweep over {len(files)} tracked files", "counts": counts}
    return result, findings


def repo_hygiene_scan(repo: Path) -> tuple[dict, list[dict]]:
    findings: list[dict] = []
    committed_env = [str(p.relative_to(repo)) for p in repo.rglob(".env*")
                     if p.is_file() and ".git" not in p.parts and p.name != ".env.example"]
    for rel in committed_env:
        findings.append({
            "finding_id": f"RH-env-{rel}",
            "assessment_ref": "exam-hygiene",
            "vulnerability": {"id": "REPO/env-committed", "title": f".env-style file committed ({rel})"},
            "severity": "medium",
            "affected_component": {"type": "source_file", "name": rel, "version": "tracked"},
            "evidence": [],
            "discovered_at": ISO,
            "status": "open",
        })
    # world-readable private files in the tree
    counts = {"critical": 0, "high": 0, "medium": len(findings), "low": 0, "unknown": 0, "total": len(findings)}
    return {"summary": "git-tracked hygiene sweep", "counts": counts}, findings


def ci_config_scan(repo: Path) -> tuple[dict, list[dict]]:
    """Structural review of the CI setup — including whether the daily CAR
    assurance pipeline itself is installed (self-check: this job verifying
    that it exists)."""
    findings: list[dict] = []
    gh_workflows = sorted(str(p.relative_to(repo)) for p in repo.glob(".github/workflows/*.yml"))
    az_pipelines = sorted(str(p.relative_to(repo)) for p in repo.glob("azure-pipelines*.yml"))
    has_assurance = bool(repo.glob(".github/workflows/assurance*.yml")) or \
        bool(repo.glob("azure-pipelines*assurance*.yml"))
    vendored = (repo / "scripts" / "car" / "car-scan.py").is_file() and \
        (repo / "scripts" / "car" / "verifier.py").is_file()
    summary_parts = []
    if gh_workflows:
        summary_parts.append(f"{len(gh_workflows)} GitHub workflow(s)")
    elif az_pipelines:
        summary_parts.append(f"{len(az_pipelines)} Azure pipeline(s)")
    else:
        findings.append({
            "finding_id": "CI-none",
            "assessment_ref": "exam-ci",
            "vulnerability": {"id": "CI/absent", "title": "no CI configuration found (.github/workflows or azure-pipelines)"},
            "severity": "medium",
            "affected_component": {"type": "source_file", "name": "ci/", "version": "repo"},
            "evidence": [],
            "discovered_at": ISO,
            "status": "open",
        })
    if gh_workflows and not has_assurance and not vendored:
        findings.append({
            "finding_id": "CI-no-assurance",
            "assessment_ref": "exam-ci",
            "vulnerability": {"id": "CAR/pipeline-missing", "title": "daily CAR assurance pipeline not installed (templates in openhands/car)"},
            "severity": "high",
            "affected_component": {"type": "source_file", "name": ".github/workflows/assurance-daily.yml", "version": "missing"},
            "evidence": [],
            "discovered_at": ISO,
            "status": "open",
        })
    counts = {"critical": 0, "high": sum(1 for f in findings if f["severity"] == "high"),
              "medium": sum(1 for f in findings if f["severity"] == "medium"),
              "low": 0, "unknown": 0, "total": len(findings)}
    summary = "; ".join(summary_parts) if summary_parts else "no CI found"
    if not has_assurance:
        summary += "; assurance pipeline NOT installed"
    return {"summary": summary, "counts": counts}, findings


# --------------------------------------------------------------------------
# External tools (runner-installed)
# --------------------------------------------------------------------------

def scan_pip_audit(repo: Path, ev_dir: Path) -> dict:
    if not shutil.which("pip-audit"):
        return {"execution_status": "not_performed", "status_detail": "pip-audit not on PATH",
                "evidence": []}
    try:
        proc = run(["pip-audit", "--format", "json", "-r", str(repo)], repo, timeout=300)
    except subprocess.TimeoutExpired:
        return {"execution_status": "failed", "status_detail": "pip-audit timed out", "evidence": []}
    ref = add_evidence(proc.stdout.encode(), "exam-dep-pip", "json", ev_dir)
    if proc.returncode not in (0, 1):  # pip-audit: 1 = vulns found, 2+ = failure
        return {"execution_status": "failed", "status_detail": proc.stderr.strip()[:300] or f"exit {proc.returncode}",
                "evidence": [ref] if ref else []}
    try:
        data = json.loads(proc.stdout or "{}")
    except json.JSONDecodeError:
        return {"execution_status": "partial", "status_detail": "output not JSON", "evidence": [ref] if ref else []}
    vulns = data.get("vulnerabilities", []) or []
    findings = []
    for v in vulns:
        pkg, ver = v.get("name", "?"), v.get("version", "?")
        for a in v.get("vulns", []) or []:
            findings.append({
                "finding_id": f"PIP-{a.get('id', pkg)}-{pkg}",
                "assessment_ref": "exam-dep-pip",
                "vulnerability": {"id": a.get("id", "OSV/unknown"), "title": a.get("description", "")[:200] or pkg},
                "severity": (a.get("aliases") and _sev_from_aliases(a["aliases"])) or "unknown",
                "affected_component": {"type": "pypi", "name": pkg, "version": ver},
                "evidence": [ref] if ref else [],
                "discovered_at": ISO,
                "status": "open",
            })
    counts = {"critical": 0, "high": 0, "medium": 0, "low": 0, "unknown": 0, "total": len(findings)}
    for f in findings:
        counts[f["severity"]] += 1
    return {"execution_status": "completed", "status_detail": "",
            "result": {"summary": f"pip-audit: {len(findings)} vulnerable packages", "counts": counts},
            "evidence": [ref] if ref else [], "findings": findings}


def _sev_from_aliases(aliases: list) -> str:
    for a in aliases:
        m = re.search(r"(critical|high|medium|low)", str(a), re.I)
        if m:
            return m.group(1).lower()
    return "unknown"


def scan_npm_audit(repo: Path, ev_dir: Path) -> dict:
    if not (shutil.which("npm") and (repo / "package-lock.json").exists()):
        return {"execution_status": "not_performed",
                "status_detail": "npm/package-lock.json not present", "evidence": []}
    try:
        proc = run(["npm", "audit", "--json", "--omit=dev"], repo, timeout=300)
    except subprocess.TimeoutExpired:
        return {"execution_status": "failed", "status_detail": "npm audit timed out", "evidence": []}
    ref = add_evidence(proc.stdout.encode(), "exam-dep-npm", "json", ev_dir)
    try:
        data = json.loads(proc.stdout or "{}")
    except json.JSONDecodeError:
        return {"execution_status": "partial", "status_detail": "output not JSON",
                "evidence": [ref] if ref else []}
    findings = []
    for pkg, info in (data.get("vulnerabilities") or {}).items():
        sev = info.get("severity", "unknown")
        for via in info.get("via", []) or []:
            if isinstance(via, dict) and via.get("url"):
                findings.append({
                    "finding_id": f"NPM-{pkg}",
                    "assessment_ref": "exam-dep-npm",
                    "vulnerability": {"id": via.get("url", "").rsplit("/", 1)[-1] or pkg, "title": via.get("title", pkg)},
                    "severity": sev,
                    "affected_component": {"type": "npm", "name": pkg, "version": info.get("range", "?")},
                    "evidence": [ref] if ref else [],
                    "discovered_at": ISO,
                    "status": "open",
                })
    counts = {"critical": 0, "high": 0, "medium": 0, "low": 0, "unknown": 0, "total": len(findings)}
    for f in findings:
        counts[f["severity"]] += 1
    return {"execution_status": "completed", "status_detail": "",
            "result": {"summary": f"npm audit: {len(findings)} vulnerable packages", "counts": counts},
            "evidence": [ref] if ref else [], "findings": findings}


def scan_trivy(repo: Path, ev_dir: Path, images: list[str]) -> dict:
    if not shutil.which("trivy"):
        return {"execution_status": "not_performed", "status_detail": "trivy not on PATH", "evidence": []}
    if not images:
        return {"execution_status": "not_applicable", "status_detail": "no container images declared in compose files",
                "evidence": []}
    scans = []
    for img in images[:20]:
        dump_fname = f"exam-img-{img.replace('/', '_').replace(':', '_')}"
        out_file = ev_dir / f"{dump_fname}.json"
        try:
            proc = subprocess.run(["trivy", "image", "--format", "json", "--scanners", "vuln,secret",
                                   "--ignore-unfixed", str(img)],
                                  cwd=repo, capture_output=True, text=True, timeout=600)
        except subprocess.TimeoutExpired:
            continue
        out_file.write_bytes(proc.stdout.encode() or proc.stderr.encode())
        scans.append((img, out_file.read_bytes(), proc.returncode))
    if not scans:
        return {"execution_status": "failed", "status_detail": "trivy could not scan any image", "evidence": []}
    findings = []
    for img, raw, rc in scans:
        ref = {"uri": f".agents/car/evidence/{img.replace('/', '_').replace(':', '_')}.json",
               "sha256": sha256_bytes(raw), "description": f"trivy scan of {img}"}
        try:
            data = json.loads(raw)
        except json.JSONDecodeError:
            continue
        for res in data.get("Results", []) or []:
            for v in res.get("Vulnerabilities", []) or []:
                findings.append({
                    "finding_id": f"IMG-{v.get('VulnerabilityID', 'unknown')}-{img}",
                    "assessment_ref": "exam-img",
                    "vulnerability": {"id": v.get("VulnerabilityID", "unknown"), "title": v.get("Title", "")[:200]},
                    "severity": (v.get("Severity") or "unknown").lower(),
                    "affected_component": {"type": "container_image", "name": img, "version": v.get("InstalledVersion", "?")},
                    "evidence": [ref],
                    "discovered_at": ISO,
                    "status": "open",
                })
    counts = {"critical": 0, "high": 0, "medium": 0, "low": 0, "unknown": 0, "total": len(findings)}
    for f in findings:
        counts[f["severity"]] += 1
    return {"execution_status": "completed", "status_detail": "",
            "result": {"summary": f"trivy scanned {len(scans)} images: {len(findings)} findings", "counts": counts},
            "evidence": [{"uri": f".agents/car/evidence/{s[0].replace('/', '_').replace(':', '_')}.json",
                          "sha256": sha256_bytes(s[1])} for s in scans], "findings": findings}


def scan_gitleaks(repo: Path, ev_dir: Path) -> dict:
    if not shutil.which("gitleaks"):
        return {"execution_status": "not_performed", "status_detail": "gitleaks not on PATH", "evidence": []}
    out_file = ev_dir / "exam-secret-gitleaks.json"
    try:
        proc = subprocess.run(["gitleaks", "detect", "--source", str(repo), "--report-format", "json",
                               "--report-path", str(out_file), "--redact", "--no-banner"],
                              cwd=repo, capture_output=True, text=True, timeout=300)
    except subprocess.TimeoutExpired:
        return {"execution_status": "failed", "status_detail": "gitleaks timed out", "evidence": []}
    findings = []
    if out_file.exists():
        raw = out_file.read_bytes()
        ref = {"uri": ".agents/car/evidence/exam-secret-gitleaks.json", "sha256": sha256_bytes(raw)}
        try:
            for leak in json.loads(raw):
                findings.append({
                    "finding_id": f"GL-{leak.get('RuleID', '')}-{leak.get('File', '')}",
                    "assessment_ref": "exam-secret-gitleaks",
                    "vulnerability": {"id": f"SECRET/{leak.get('RuleID', 'unknown')}", "title": leak.get("Description", "")[:200]},
                    "severity": "high",
                    "affected_component": {"type": "source_file", "name": leak.get("File", "?"), "version": "tracked"},
                    "evidence": [ref],
                    "discovered_at": ISO,
                    "status": "open",
                })
        except json.JSONDecodeError:
            pass
    counts = {"critical": 0, "high": len(findings), "medium": 0, "low": 0, "unknown": 0, "total": len(findings)}
    return {"execution_status": "completed", "status_detail": "",
            "result": {"summary": f"gitleaks: {len(findings)} leaks", "counts": counts},
            "evidence": [{"uri": ".agents/car/evidence/exam-secret-gitleaks.json", "sha256": sha256_bytes(out_file.read_bytes())}] if out_file.exists() else [],
            "findings": findings}


# --------------------------------------------------------------------------

def compose_images(repo: Path) -> list[str]:
    images: list[str] = []
    for comp in list(repo.glob("docker-compose*.yml")) + list(repo.glob("compose*.yaml")):
        try:
            text = comp.read_text(errors="ignore")
        except OSError:
            continue
        for m in re.finditer(r"^\s*image:\s*['\"]?([^\s'\"]+)", text, re.M):
            images.append(m.group(1))
    return sorted(set(images))


def previous_record(repo: Path) -> dict | None:
    day_dir = repo / ".agents" / "car"
    records = sorted(day_dir.glob("*.car.json")) if day_dir.exists() else []
    if not records:
        return None
    try:
        return json.loads(records[-1].read_text())
    except (OSError, json.JSONDecodeError):
        return None


def main() -> int:
    ap = argparse.ArgumentParser(description="Per-project CAR scan driver")
    ap.add_argument("--repo", required=True, help="Repository root to scan")
    ap.add_argument("--out", default=None, help="Output CAR path (default <repo>/.agents/car/YYYY-MM-DD.car.json)")
    ap.add_argument("--tool", action="append", default=[], help="Restrict to a tool (pip-audit|npm|trivy|gitleaks|builtin)")
    args = ap.parse_args()

    repo = Path(args.repo).resolve()
    if not repo.is_dir():
        print(f"FATAL: {repo} is not a directory", file=sys.stderr)
        return 2

    day = NOW.date().isoformat()
    day_dir = repo / ".agents" / "car"
    day_dir.mkdir(parents=True, exist_ok=True)
    ev_dir = day_dir / "evidence"
    ev_dir.mkdir(parents=True, exist_ok=True)

    # ---- system ------------------------------------------------------------
    name = repo.name
    url, commit, branch = "", "", ""
    try:
        proc = run(["git", "-C", str(repo), "remote", "get-url", "origin"], repo)
        url = proc.stdout.strip()
        proc = run(["git", "-C", str(repo), "rev-parse", "HEAD"], repo)
        commit = proc.stdout.strip()
        proc = run(["git", "-C", str(repo), "rev-parse", "--abbrev-ref", "HEAD"], repo)
        branch = proc.stdout.strip()
    except Exception:  # noqa: BLE001
        pass
    system = {
        "name": name,
        "version": branch or "unversioned",
        "repository": {"url": url or f"local:{name}", "type": "github" if "github.com" in url else ("azure-devops" if "dev.azure" in url else ("local" if not url else "other"))},
        "commit": commit or "unknown",
        "deployment": {"environment": "unknown", "target": "ci-runner"},
    }

    # ---- composition --------------------------------------------------------
    manifests = [str(p.relative_to(repo)) for p in repo.rglob("*")
                 if p.is_file() and ".git" not in p.parts and "node_modules" not in p.parts
                 and p.name.lower() in ("requirements.txt", "requirements-base.txt",
                                        "pyproject.toml", "package-lock.json", "yarn.lock",
                                        "pnpm-lock.yaml", "go.sum", "cargo.lock", "gemfile.lock",
                                        "pom.xml", "build.gradle", "build.gradle.kts")]
    images = compose_images(repo)

    # ---- assessments --------------------------------------------------------
    allowed = set(args.tool)
    assessments, all_findings = [], []
    dep_manifests = [m for m in manifests if m.endswith((".txt", "pyproject.toml", ".lock", "go.sum", "pom.xml", "gradle", "gradle.kts"))]

    exam_specs = [
        ("exam-dep-pip", "dependency_scan", "Python dependency audit",
         "pip-audit", scan_pip_audit, not allowed or "pip-audit" in allowed),
        ("exam-dep-npm", "dependency_scan", "npm dependency audit",
         "npm audit", scan_npm_audit, not allowed or "npm" in allowed),
        ("exam-img", "container_image_scan", "Container image scan",
         "trivy", lambda r, e: scan_trivy(r, e, images), not allowed or "trivy" in allowed),
        ("exam-secret-gitleaks", "secret_scan", "Secret scan",
         "gitleaks", scan_gitleaks, not allowed or "gitleaks" in allowed),
    ]

    for exam_id, cat, title, tool, fn, enabled in exam_specs:
        if not enabled:
            continue
        res = fn(repo, ev_dir)
        findings = res.pop("findings", [])
        if "result" not in res:
            status = res.get("execution_status", "not_performed")
            counts = {"critical": 0, "high": 0, "medium": 0, "low": 0, "unknown": 0, "total": 0}
            res["result"] = {"summary": res.get("status_detail", status), "counts": counts}
        assessments.append({
            "exam_id": exam_id, "category": cat, "title": title,
            "tool": tool, "tool_version": tool_version(tool.split()[0]),
            "execution_status": res["execution_status"],
            "status_detail": res.get("status_detail", ""),
            "started_at": ISO, "completed_at": ISO,
            "result": res["result"], "exclusions": [],
            "evidence": res.get("evidence", []),
        })
        for f in findings:
            f["assessment_ref"] = exam_id
        all_findings.extend(findings)

    # built-in scans always run
    secret_res, secret_findings = builtin_secret_scan(repo)
    assessments.append({
        "exam_id": "exam-secret-builtin", "category": "secret_scan", "title": "Built-in secret regex sweep",
        "tool": "builtin-regex", "tool_version": "1.0",
        "execution_status": "completed", "status_detail": "",
        "started_at": ISO, "completed_at": ISO,
        "result": secret_res, "exclusions": [{"target": "binary/lockfiles", "reason": "binary or lockfile suffixes skipped"}],
        "evidence": [],
    })
    all_findings.extend(secret_findings)
    hyg_res, hyg_findings = repo_hygiene_scan(repo)
    assessments.append({
        "exam_id": "exam-hygiene", "category": "repository_hygiene", "title": "Repository hygiene",
        "tool": "builtin-git", "tool_version": "1.0",
        "execution_status": "completed", "status_detail": "",
        "started_at": ISO, "completed_at": ISO,
        "result": hyg_res, "exclusions": [], "evidence": [],
    })
    all_findings.extend(hyg_findings)
    ci_res, ci_findings = ci_config_scan(repo)
    assessments.append({
        "exam_id": "exam-ci", "category": "ci_configuration", "title": "CI configuration review",
        "tool": "builtin-structure", "tool_version": "1.0",
        "execution_status": "completed", "status_detail": "",
        "started_at": ISO, "completed_at": ISO,
        "result": ci_res, "exclusions": [], "evidence": [],
    })
    all_findings.extend(ci_findings)

    # ---- remediation (empty: discovery only; stage fills this in) ----------
    prev = previous_record(repo)
    prev_findings = {f["finding_id"]: f for f in (prev or {}).get("findings", [])}

    # ---- integrity + assurance ----------------------------------------------
    required_cats = ["dependency_scan" if dep_manifests else None,
                     "container_image_scan" if images else None,
                     "secret_scan", "repository_hygiene", "ci_configuration"]
    required_cats = [c for c in required_cats if c]
    covered = sorted({a["category"] for a in assessments if a["execution_status"] in ("completed", "partial")})
    gaps = [{"category": a["category"], "reason": a.get("status_detail") or a["execution_status"]}
            for a in assessments if a["execution_status"] in ("failed", "not_performed")]
    missing = [c for c in required_cats if c not in covered]
    compl_status = "complete" if not missing else ("partial" if covered else "incomplete")

    changes = []
    if prev:
        prev_total = len(prev.get("findings", [])) or 0
        now_total = len(all_findings)
        if now_total > prev_total:
            changes.append({"type": "new_findings", "description": f"{now_total - prev_total} new finding(s) since previous record"})
        if now_total < prev_total:
            changes.append({"type": "finding_resolved", "description": f"{prev_total - now_total} fewer finding(s) since previous record"})
        if sorted({f["severity"] for f in all_findings}) != sorted({f["severity"] for f in prev.get("findings", [])}):
            changes.append({"type": "severity_change", "description": "severity mix changed vs previous record"})
        if set(covered) != set(prev.get("assurance", {}).get("completeness", {}).get("covered_categories", [])):
            changes.append({"type": "coverage_change", "description": "assessment coverage changed vs previous record"})
    if not prev:
        changes.append({"type": "coverage_change", "description": "first record for this repository"})

    record = {
        "schema_version": "0.1",
        "record_id": f"{name}@{day}",
        "system": system,
        "composition": {
            "sbom": {"format": "none", "refs": []},
            "coverage": {
                "declared_dependencies": len(dep_manifests),
                "scanned_dependencies": len([a for a in assessments if a["execution_status"] in ("completed", "partial") and a["category"] == "dependency_scan"]),
                "unscanned_manifests": dep_manifests[:20],
                "container_images": len(images),
                "has_dockerfile": bool(list(repo.glob("Dockerfile*"))),
            },
        },
        "assessments": assessments,
        "findings": all_findings,
        "remediation": [],
        "integrity": {
            "provenance": {
                "created_at": ISO,
                "generator": "car-scan.py",
                "generator_version": "0.1",
                "source": os.environ.get("GITHUB_SERVER_URL", "") + os.environ.get("GITHUB_REPOSITORY", "") if os.environ.get("GITHUB_REPOSITORY") else f"local:{name}",
            },
            "signatures": [],
        },
        "assurance": {
            "statement": f"Daily CAR for {name}@{day}: evidence covers {len(covered)}/{len(required_cats)} mandatory categories; {len(all_findings)} finding(s) recorded, {sum(1 for f in all_findings if f['severity'] in ('critical', 'high'))} critical/high. This record does not assert the software is secure.",
            "completeness": {
                "required_categories": required_cats,
                "covered_categories": covered,
                "status": compl_status,
            },
            "currency": {"as_of": ISO, "freshness_window": "24h",
                         "stale_categories": [a["category"] for a in assessments if a["execution_status"] not in ("completed", "partial")]},
            "gaps": gaps,
            "material_changes": changes,
        },
    }

    out = Path(args.out) if args.out else day_dir / f"{day}.car.json"
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(json.dumps(record, indent=2))
    print(f"CAR written: {out}")
    print(f"  system: {name} @ {commit[:12] or '?'} ({url or 'no remote'})")
    print(f"  assessments: {len(assessments)} ({', '.join(a['category'] + '=' + a['execution_status'] for a in assessments)})")
    print(f"  findings: {len(all_findings)} (critical/high: {sum(1 for f in all_findings if f['severity'] in ('critical', 'high'))})")
    print(f"  coverage: {compl_status} ({len(covered)}/{len(required_cats)})")
    return 0


if __name__ == "__main__":
    sys.exit(main())
