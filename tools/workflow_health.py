#!/usr/bin/env python3
"""Report scheduled workflows that failed or stopped running (#15).

Run by .github/workflows/workflow-health.yml. For every workflow with an
on.schedule, the cadence comes from its cron (tools/check_source.py accepts
only daily and weekly crons) and the freshness threshold from the cadence.
A workflow is unhealthy when:

- it is not active (disabled by hand, or by GitHub after repository inactivity);
- its latest completed scheduled run failed, timed out, could not start or
  waits for approval;
- no scheduled run has succeeded within the freshness threshold, or none ever
  has and the workflow is older than the threshold.

While anything is unhealthy one alert issue stays open: it is opened on the
first problem, its description is replaced and a comment added when the set
of problems changes, and it is closed with a comment on recovery. The run
itself succeeds once the issue is up to date, so this workflow does not report
itself as failed because another one did; it fails when it cannot read the
Actions API or update the issue, and that failure is what the next health run
reports about it.
"""
from __future__ import annotations

import argparse
import hashlib
import json
import os
import subprocess
import sys
from collections.abc import Callable
from dataclasses import dataclass
from datetime import UTC, datetime
from pathlib import Path
from typing import Any
from urllib.parse import quote

from check_source import freshness_hours, scheduled_workflows

ISSUE_TITLE = "Scheduled workflow health alert"
ISSUE_CREATOR = "github-actions[bot]"
FINGERPRINT = "<!-- workflow-health: {} -->"
FAILED_CONCLUSIONS = {"failure", "timed_out", "startup_failure", "action_required"}
API_VERSION = "2022-11-28"
ISSUE_PAGE = 100

Api = Callable[[str, str, dict[str, str] | None], Any]


class ApiError(RuntimeError):
    """A GitHub API call failed."""


@dataclass(frozen=True)
class Monitored:
    """A scheduled workflow and the cadence derived from its cron."""

    path: str
    name: str
    cadence: int


@dataclass(frozen=True)
class Problem:
    """One reason a monitored workflow is unhealthy.

    key identifies the problem across runs (a run id, a last-success id), so
    the age of a stale run, which changes every hour, does not count as a new
    problem."""

    workflow: Monitored
    kind: str
    message: str
    key: str


def gh_api(method: str, path: str, fields: dict[str, str] | None = None) -> Any:
    """Call the GitHub REST API with the gh CLI and return the decoded JSON."""
    command = ["gh", "api", "-X", method, "-H", f"X-GitHub-Api-Version: {API_VERSION}", path]
    for key, value in (fields or {}).items():
        command.extend(["-f", f"{key}={value}"])
    result = subprocess.run(command, capture_output=True, text=True, check=False)
    if result.returncode != 0:
        raise ApiError(f"{method} {path} failed: {result.stderr.strip() or result.stdout.strip()}")
    return json.loads(result.stdout) if result.stdout.strip() else None


def monitored_workflows(root: Path) -> list[Monitored]:
    """The scheduled workflows of the checkout at root, with their cadence."""
    folder = root / ".github" / "workflows"
    texts = {f".github/workflows/{path.name}": path.read_text(encoding="utf-8")
             for path in sorted(folder.iterdir()) if path.suffix in {".yml", ".yaml"}}
    scheduled, findings = scheduled_workflows(texts)
    if findings:
        raise ValueError("; ".join(findings))
    return [Monitored(path, name, cadence) for path, (name, cadence) in sorted(scheduled.items())]


def timestamp(text: str) -> datetime:
    """A GitHub API timestamp as an aware UTC datetime."""
    return datetime.fromisoformat(text).astimezone(UTC)


def first_run(api: Api, repo: str, workflow: Monitored, status: str) -> dict[str, Any] | None:
    """The newest scheduled run of a workflow with the given status, or None."""
    file = quote(Path(workflow.path).name)
    found = api("GET", f"repos/{repo}/actions/workflows/{file}/runs"
                       f"?event=schedule&status={status}&per_page=1", None)
    runs = found.get("workflow_runs", []) if isinstance(found, dict) else []
    return runs[0] if runs else None


def failed_steps(api: Api, repo: str, run_id: int) -> list[str]:
    """The failed job/step names of a run, so the alert says where it failed."""
    found = api("GET", f"repos/{repo}/actions/runs/{run_id}/jobs?per_page=100", None)
    names: list[str] = []
    for job in found.get("jobs", []) if isinstance(found, dict) else []:
        steps = [step["name"] for step in job.get("steps") or [] if step.get("conclusion") == "failure"]
        if steps:
            names.extend(f"{job['name']} / {step}" for step in steps)
        elif job.get("conclusion") in FAILED_CONCLUSIONS:
            names.append(f"{job['name']} ({job['conclusion']})")
    return names


def workflow_problems(api: Api, repo: str, workflow: Monitored, now: datetime) -> list[Problem]:
    """Every reason one scheduled workflow is unhealthy now."""
    file = quote(Path(workflow.path).name)
    details = api("GET", f"repos/{repo}/actions/workflows/{file}", None)
    problems: list[Problem] = []
    state = details.get("state", "unknown") if isinstance(details, dict) else "unknown"
    if state != "active":
        problems.append(Problem(workflow, "disabled", f"the workflow is {state}, so its schedule "
                                "does not start runs; enable it in the Actions tab", state))
    latest = first_run(api, repo, workflow, "completed")
    if latest is not None and latest.get("conclusion") in FAILED_CONCLUSIONS:
        steps = failed_steps(api, repo, int(latest["id"]))
        where = f" in {'; '.join(steps)}" if steps else ""
        problems.append(Problem(workflow, "failed", f"the latest scheduled run ended "
                                f"{latest['conclusion']}{where}: {latest['html_url']}", str(latest["id"])))
    threshold = freshness_hours(workflow.cadence)
    success = first_run(api, repo, workflow, "success")
    if success is not None:
        age = (now - timestamp(success["updated_at"])).total_seconds() / 3600
        if age > threshold:
            problems.append(Problem(workflow, "stale", f"no scheduled run has succeeded for {age:.0f} h "
                                    f"(threshold {threshold} h); the last success was "
                                    f"{success['updated_at']}: {success['html_url']}", str(success["id"])))
    elif isinstance(details, dict) and details.get("created_at"):
        age = (now - timestamp(details["created_at"])).total_seconds() / 3600
        if age > threshold:
            problems.append(Problem(workflow, "stale", f"no scheduled run has ever succeeded, and the "
                                    f"workflow is older than the {threshold} h threshold", "never"))
    return problems


def fingerprint(problems: list[Problem]) -> str:
    """A short hash of the problems that ignores how old a stale run is."""
    keys = sorted(f"{problem.workflow.path}|{problem.kind}|{problem.key}" for problem in problems)
    return hashlib.sha256("\n".join(keys).encode()).hexdigest()[:16]


def report(workflows: list[Monitored], problems: list[Problem], now: datetime) -> str:
    """Markdown for the job summary and the alert issue."""
    lines = [f"Checked {now:%Y-%m-%d %H:%M} UTC.", "",
             "| Workflow | Cadence | Threshold | Status |", "| --- | --- | --- | --- |"]
    for workflow in workflows:
        status = "unhealthy" if any(problem.workflow == workflow for problem in problems) else "healthy"
        cadence = "daily" if workflow.cadence == 24 else "weekly"
        lines.append(f"| {workflow.name} (`{workflow.path}`) | {cadence} | "
                     f"{freshness_hours(workflow.cadence)} h | {status} |")
    if problems:
        lines.extend(["", "## Problems", ""])
        lines.extend(f"- **{problem.workflow.name}**: {problem.message}" for problem in problems)
        lines.extend(["", "A failure in a step that authenticates (for example *Mint a short-lived traffic "
                      "token*) points at the credential; see SECURITY.md, *Repository automation "
                      "credentials*. The thresholds and the alert lifecycle are described in "
                      "tools/README.md, *Scheduled workflow health*."])
    return "\n".join(lines) + "\n"


def alert_issue(api: Api, repo: str) -> dict[str, Any] | None:
    """The open alert issue opened by this workflow, or None.

    Every page is read, because the same bot also opens traffic alerts, so the
    health alert need not be among the first hundred open bot issues."""
    page = 1
    while True:
        found = api("GET", f"repos/{repo}/issues?state=open&creator={quote(ISSUE_CREATOR)}"
                           f"&per_page={ISSUE_PAGE}&page={page}", None)
        issues = found if isinstance(found, list) else []
        for issue in issues:
            if issue.get("title") == ISSUE_TITLE and "pull_request" not in issue:
                return dict(issue)
        if len(issues) < ISSUE_PAGE:
            return None
        page += 1


def sync_issue(api: Api, repo: str, problems: list[Problem], text: str, now: datetime) -> str:
    """Open, update or close the alert issue; return what was done."""
    issue = alert_issue(api, repo)
    if problems:
        marker = FINGERPRINT.format(fingerprint(problems))
        body = f"{text}\n{marker}\n"
        if issue is None:
            created = api("POST", f"repos/{repo}/issues", {"title": ISSUE_TITLE, "body": body})
            return f"opened alert issue #{created['number']}"
        if marker in (issue.get("body") or ""):
            return f"alert issue #{issue['number']} already describes these problems"
        api("PATCH", f"repos/{repo}/issues/{issue['number']}", {"body": body})
        api("POST", f"repos/{repo}/issues/{issue['number']}/comments",
            {"body": f"The problems changed on {now:%Y-%m-%d %H:%M} UTC; the description lists them."})
        return f"updated alert issue #{issue['number']}"
    if issue is None:
        return "all scheduled workflows are healthy"
    api("POST", f"repos/{repo}/issues/{issue['number']}/comments",
        {"body": f"Every monitored scheduled workflow is healthy again on {now:%Y-%m-%d %H:%M} UTC."})
    api("PATCH", f"repos/{repo}/issues/{issue['number']}", {"state": "closed", "state_reason": "completed"})
    return f"closed alert issue #{issue['number']}"


def run(api: Api, repo: str, root: Path, now: datetime, summary: Path | None, update_issue: bool) -> int:
    """Check every scheduled workflow and report; return the exit code."""
    try:
        workflows = monitored_workflows(root)
    except ValueError as error:
        print(f"::error::Scheduled workflows cannot be monitored: {error}")
        return 1
    try:
        problems = [problem for workflow in workflows for problem in workflow_problems(api, repo, workflow, now)]
        text = report(workflows, problems, now)
        outcome = sync_issue(api, repo, problems, text, now) if update_issue else "issue not updated"
    except ApiError as error:
        print(f"::error::Scheduled workflow health could not be checked: {error}")
        return 1
    for problem in problems:
        print(f"::warning::{problem.workflow.name}: {problem.message}")
    print(text)
    print(outcome)
    if summary is not None:
        with summary.open("a", encoding="utf-8") as handle:
            handle.write(f"# Scheduled workflow health\n\n{text}\n{outcome}\n")
    return 0


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=(__doc__ or "").splitlines()[0])
    parser.add_argument("--repo", required=True, help="owner/name of the repository")
    parser.add_argument("--root", type=Path, default=Path("."), help="checkout holding .github/workflows")
    parser.add_argument("--now", help="ISO 8601 UTC time to check against instead of the current time")
    parser.add_argument("--no-issue", action="store_true", help="report only; leave the alert issue alone")
    args = parser.parse_args(argv)
    now = timestamp(args.now) if args.now else datetime.now(UTC)
    summary = Path(os.environ["GITHUB_STEP_SUMMARY"]) if os.environ.get("GITHUB_STEP_SUMMARY") else None
    return run(gh_api, args.repo, args.root, now, summary, not args.no_issue)


if __name__ == "__main__":
    sys.exit(main())
