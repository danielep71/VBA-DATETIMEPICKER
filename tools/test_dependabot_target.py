"""Guard Dependabot's target branch against the active release branch (#261).

GitHub reads .github/dependabot.yml from the default branch and sends every
update to its target-branch. When that branch is deleted, Dependabot opens no
pull request and says nothing, as happened after v1.2.3. CONTRIBUTING names the
active release branch; every target-branch must name the same one.
"""
import re
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
DEPENDABOT = ROOT / ".github" / "dependabot.yml"
CONTRIBUTING = ROOT / "CONTRIBUTING.md"

ACTIVE = re.compile(r"\(currently\s+`(release/v\d+\.\d+\.\d+)`\)")
TARGET = re.compile(r"^\s*target-branch:\s*[\"']?([^\"'\s#]+)", re.M)
ECOSYSTEM = re.compile(r"^\s*-\s*package-ecosystem:", re.M)


def active_branch(text: str) -> str:
    """The release branch CONTRIBUTING names as current."""
    names: list[str] = ACTIVE.findall(text)
    if len(names) != 1:
        raise ValueError(f"CONTRIBUTING names {len(names)} current release branches, expected 1")
    return names[0]


def target_findings(config: str, active: str) -> list[str]:
    """Findings for update entries without a target-branch or with another one."""
    ecosystems = len(ECOSYSTEM.findall(config))
    targets: list[str] = TARGET.findall(config)
    findings = []
    if len(targets) != ecosystems:
        findings.append(f"{ecosystems} update entries but {len(targets)} target-branch lines")
    findings += [f"target-branch {target} is not the active release branch {active}"
                 for target in targets if target != active]
    return findings


class DependabotTargetTests(unittest.TestCase):
    def test_every_update_targets_the_active_release_branch(self) -> None:
        active = active_branch(CONTRIBUTING.read_text(encoding="utf-8"))
        self.assertEqual(target_findings(DEPENDABOT.read_text(encoding="utf-8"), active), [])

    def test_a_stale_target_is_reported(self) -> None:
        # The active branch is read, not written here, so the test survives a new cycle.
        active = active_branch(CONTRIBUTING.read_text(encoding="utf-8"))
        config = DEPENDABOT.read_text(encoding="utf-8")
        stale = TARGET.sub(lambda m: m.group(0).replace(m.group(1), "release/v0.0.0"), config, count=1)
        findings = target_findings(stale, active)
        self.assertEqual(findings, [f"target-branch release/v0.0.0 is not the active release branch {active}"])

    def test_an_update_without_a_target_is_reported(self) -> None:
        active = active_branch(CONTRIBUTING.read_text(encoding="utf-8"))
        config = DEPENDABOT.read_text(encoding="utf-8")
        missing = TARGET.sub("", config, count=1)
        self.assertIn("2 update entries but 1 target-branch lines", target_findings(missing, active))

    def test_contributing_must_name_one_current_branch(self) -> None:
        self.assertEqual(active_branch("on `release/vX.Y.Z` (currently `release/v2.0.1`); "), "release/v2.0.1")
        with self.assertRaises(ValueError):
            active_branch("no current branch named here")


if __name__ == "__main__":
    unittest.main()
