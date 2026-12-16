"""Tests for tools/workflow_health.py: scheduled-run health and the alert issue (#15)."""
from __future__ import annotations

import tempfile
import unittest
from datetime import UTC, datetime
from pathlib import Path
from typing import Any

import workflow_health as health

REPO = "owner/repo"
NOW = datetime(2026, 12, 16, 12, 0, tzinfo=UTC)
DAILY = health.Monitored(".github/workflows/daily.yml", "Daily job", 24)
WEEKLY = health.Monitored(".github/workflows/weekly.yml", "Weekly job", 168)


def run(run_id: int, conclusion: str, updated: str) -> dict[str, Any]:
    return {"id": run_id, "conclusion": conclusion, "updated_at": updated,
            "html_url": f"https://github.com/{REPO}/actions/runs/{run_id}"}


class FakeApi:
    """Answers GET calls from a table and records every write."""

    def __init__(self, responses: dict[str, Any]) -> None:
        self.responses = responses
        self.writes: list[tuple[str, str, dict[str, str] | None]] = []

    def __call__(self, method: str, path: str, fields: dict[str, str] | None) -> Any:
        if method != "GET":
            self.writes.append((method, path, fields))
            return {"number": 7}
        for prefix, response in self.responses.items():
            if path.startswith(prefix):
                if isinstance(response, Exception):
                    raise response
                return response
        raise AssertionError(f"unexpected call {path}")


def workflow_api(file: str, state: str = "active", created: str = "2026-01-01T00:00:00Z",
                 latest: dict[str, Any] | None = None, success: dict[str, Any] | None = None,
                 jobs: list[dict[str, Any]] | None = None) -> dict[str, Any]:
    base = f"repos/{REPO}/actions/workflows/{file}"
    responses: dict[str, Any] = {
        f"{base}/runs?event=schedule&status=completed": {"workflow_runs": [latest] if latest else []},
        f"{base}/runs?event=schedule&status=success": {"workflow_runs": [success] if success else []},
        base: {"state": state, "created_at": created},
    }
    if latest is not None:
        responses[f"repos/{REPO}/actions/runs/{latest['id']}/jobs"] = {"jobs": jobs or []}
    return responses


class WorkflowProblemTests(unittest.TestCase):
    def problems(self, workflow: health.Monitored = DAILY, **kwargs: Any) -> list[health.Problem]:
        api = FakeApi(workflow_api(Path(workflow.path).name, **kwargs))
        return health.workflow_problems(api, REPO, workflow, NOW)

    def test_recent_success_is_healthy(self) -> None:
        ok = run(1, "success", "2026-12-16T06:05:00Z")
        self.assertEqual(self.problems(latest=ok, success=ok), [])

    def test_disabled_workflow_is_unhealthy(self) -> None:
        ok = run(1, "success", "2026-12-16T06:05:00Z")
        for state in ("disabled_manually", "disabled_inactivity"):
            with self.subTest(state=state):
                problems = self.problems(state=state, latest=ok, success=ok)
                self.assertEqual([p.kind for p in problems], ["disabled"])
                self.assertIn(state, problems[0].message)

    def test_failed_latest_run_names_the_failed_step(self) -> None:
        ok = run(1, "success", "2026-12-15T06:05:00Z")
        failed = run(2, "failure", "2026-12-16T06:05:00Z")
        jobs = [{"name": "Export GitHub traffic", "conclusion": "failure",
                 "steps": [{"name": "Checkout", "conclusion": "success"},
                           {"name": "Mint a short-lived traffic token", "conclusion": "failure"}]}]
        problems = self.problems(latest=failed, success=ok, jobs=jobs)
        self.assertEqual([p.kind for p in problems], ["failed"])
        self.assertIn("ended failure in Export GitHub traffic / Mint a short-lived traffic token",
                      problems[0].message)
        self.assertEqual(problems[0].key, "2")

    def test_failing_conclusions(self) -> None:
        ok = run(1, "success", "2026-12-15T06:05:00Z")
        for conclusion in ("failure", "timed_out", "startup_failure", "action_required"):
            with self.subTest(conclusion=conclusion):
                problems = self.problems(latest=run(2, conclusion, "2026-12-16T06:05:00Z"), success=ok,
                                         jobs=[{"name": "job", "conclusion": conclusion, "steps": []}])
                self.assertEqual([p.kind for p in problems], ["failed"])
        for conclusion in ("cancelled", "skipped", "neutral", "success"):
            with self.subTest(conclusion=conclusion):
                self.assertEqual(self.problems(latest=run(2, conclusion, "2026-12-16T06:05:00Z"), success=ok), [])

    def test_stale_success_is_unhealthy_after_the_threshold(self) -> None:
        fresh = run(1, "success", "2026-12-14T07:00:00Z")  # 53 h ago, threshold 54 h
        self.assertEqual(self.problems(latest=fresh, success=fresh), [])
        stale = run(1, "success", "2026-12-14T05:00:00Z")  # 55 h ago
        problems = self.problems(latest=stale, success=stale)
        self.assertEqual([p.kind for p in problems], ["stale"])
        self.assertIn("for 55 h (threshold 54 h)", problems[0].message)
        weekly = run(3, "success", "2026-12-02T05:00:00Z")  # 343 h ago, threshold 342 h
        self.assertEqual([p.kind for p in self.problems(WEEKLY, latest=weekly, success=weekly)], ["stale"])

    def test_never_succeeded_counts_only_after_the_threshold(self) -> None:
        self.assertEqual(self.problems(created="2026-12-15T00:00:00Z"), [])
        problems = self.problems(created="2026-12-10T00:00:00Z")
        self.assertEqual([p.kind for p in problems], ["stale"])
        self.assertIn("has ever succeeded", problems[0].message)

    def test_fingerprint_ignores_the_age_of_a_stale_run(self) -> None:
        first = health.Problem(DAILY, "stale", "no success for 55 h", "1")
        later = health.Problem(DAILY, "stale", "no success for 80 h", "1")
        other = health.Problem(DAILY, "failed", "run 2 failed", "2")
        self.assertEqual(health.fingerprint([first]), health.fingerprint([later]))
        self.assertNotEqual(health.fingerprint([first]), health.fingerprint([first, other]))


class AlertIssueTests(unittest.TestCase):
    PROBLEM = health.Problem(DAILY, "failed", "the latest scheduled run ended failure", "2")

    def issue(self, body: str, title: str = health.ISSUE_TITLE) -> dict[str, Any]:
        return {"number": 5, "title": title, "body": body}

    def api(self, issues: list[dict[str, Any]]) -> FakeApi:
        return FakeApi({f"repos/{REPO}/issues?state=open&creator=github-actions%5Bbot%5D": issues})

    def test_healthy_without_issue_writes_nothing(self) -> None:
        api = self.api([])
        self.assertEqual(health.sync_issue(api, REPO, [], "report", NOW), "all scheduled workflows are healthy")
        self.assertEqual(api.writes, [])

    def test_first_problem_opens_the_issue(self) -> None:
        api = self.api([self.issue("x", title="Traffic alert: 2026-12-16")])
        self.assertEqual(health.sync_issue(api, REPO, [self.PROBLEM], "report", NOW), "opened alert issue #7")
        self.assertEqual(len(api.writes), 1)
        method, path, fields = api.writes[0]
        self.assertEqual((method, path), ("POST", f"repos/{REPO}/issues"))
        assert fields is not None
        self.assertEqual(fields["title"], health.ISSUE_TITLE)
        self.assertIn(health.FINGERPRINT.format(health.fingerprint([self.PROBLEM])), fields["body"])

    def test_same_problems_leave_the_issue_alone(self) -> None:
        marker = health.FINGERPRINT.format(health.fingerprint([self.PROBLEM]))
        api = self.api([self.issue(f"old report\n{marker}\n")])
        self.assertIn("already describes", health.sync_issue(api, REPO, [self.PROBLEM], "report", NOW))
        self.assertEqual(api.writes, [])

    def test_changed_problems_update_the_issue_and_comment(self) -> None:
        api = self.api([self.issue("old report\n<!-- workflow-health: 0000 -->\n")])
        self.assertEqual(health.sync_issue(api, REPO, [self.PROBLEM], "report", NOW), "updated alert issue #5")
        self.assertEqual([(m, p) for m, p, _ in api.writes],
                         [("PATCH", f"repos/{REPO}/issues/5"), ("POST", f"repos/{REPO}/issues/5/comments")])

    def test_recovery_comments_and_closes(self) -> None:
        api = self.api([self.issue("old report")])
        self.assertEqual(health.sync_issue(api, REPO, [], "report", NOW), "closed alert issue #5")
        self.assertEqual([(m, p) for m, p, _ in api.writes],
                         [("POST", f"repos/{REPO}/issues/5/comments"), ("PATCH", f"repos/{REPO}/issues/5")])
        self.assertEqual(api.writes[1][2], {"state": "closed", "state_reason": "completed"})

    def test_alert_issue_is_found_after_the_first_page(self) -> None:
        prefix = f"repos/{REPO}/issues?state=open&creator=github-actions%5Bbot%5D&per_page=100"
        traffic = [{"number": n, "title": f"Traffic alert: {n}", "body": ""} for n in range(100, 200)]
        api = FakeApi({f"{prefix}&page=1": traffic, f"{prefix}&page=2": [self.issue("old")]})
        found = health.alert_issue(api, REPO)
        assert found is not None
        self.assertEqual(found["number"], 5)
        self.assertIsNone(health.alert_issue(FakeApi({f"{prefix}&page=1": traffic, f"{prefix}&page=2": []}), REPO))

    def test_pull_requests_with_the_title_are_ignored(self) -> None:
        api = self.api([{**self.issue("x"), "pull_request": {}}])
        self.assertIsNone(health.alert_issue(api, REPO))


class RunTests(unittest.TestCase):
    def root(self, folder: Path) -> Path:
        workflows = folder / ".github" / "workflows"
        workflows.mkdir(parents=True)
        (workflows / "daily.yml").write_text('name: Daily job\non:\n  schedule:\n    - cron: "0 6 * * *"\n',
                                             encoding="utf-8")
        (workflows / "push.yml").write_text("name: Push\non:\n  push:\n", encoding="utf-8")
        return folder

    def test_repository_workflows_are_monitored(self) -> None:
        root = Path(__file__).resolve().parent.parent
        monitored = {w.path: w.cadence for w in health.monitored_workflows(root)}
        self.assertEqual(monitored[".github/workflows/workflow-health.yml"], 24)
        self.assertEqual(monitored[".github/workflows/markdown-links.yml"], 168)
        self.assertNotIn(".github/workflows/static-checks.yml", monitored)

    def test_unhealthy_run_reports_and_succeeds(self) -> None:
        with tempfile.TemporaryDirectory() as temp:
            root = self.root(Path(temp))
            failed = run(2, "failure", "2026-12-16T06:05:00Z")
            ok = run(1, "success", "2026-12-15T06:05:00Z")
            api = FakeApi({**workflow_api("daily.yml", latest=failed, success=ok), f"repos/{REPO}/issues?": []})
            summary = root / "summary.md"
            self.assertEqual(health.run(api, REPO, root, NOW, summary, True), 0)
            text = summary.read_text(encoding="utf-8")
            self.assertIn("| Daily job (`.github/workflows/daily.yml`) | daily | 54 h | unhealthy |", text)
            self.assertIn("opened alert issue #7", text)

    def test_api_failure_fails_the_run(self) -> None:
        with tempfile.TemporaryDirectory() as temp:
            root = self.root(Path(temp))
            api = FakeApi({f"repos/{REPO}/actions/workflows/daily.yml": health.ApiError("HTTP 401")})
            self.assertEqual(health.run(api, REPO, root, NOW, None, True), 1)
            self.assertEqual(api.writes, [])

    def test_unreadable_schedule_fails_the_run(self) -> None:
        with tempfile.TemporaryDirectory() as temp:
            root = self.root(Path(temp))
            (root / ".github" / "workflows" / "bad.yml").write_text(
                'name: Bad\non:\n  schedule:\n    - cron: "*/5 * * * *"\n', encoding="utf-8")
            self.assertEqual(health.run(FakeApi({}), REPO, root, NOW, None, True), 1)

    def test_no_issue_mode_writes_nothing(self) -> None:
        with tempfile.TemporaryDirectory() as temp:
            root = self.root(Path(temp))
            api = FakeApi(workflow_api("daily.yml", latest=run(2, "failure", "2026-12-16T06:05:00Z"),
                                       success=run(1, "success", "2026-12-15T06:05:00Z")))
            self.assertEqual(health.run(api, REPO, root, NOW, None, False), 0)
            self.assertEqual(api.writes, [])


if __name__ == "__main__":
    unittest.main()
