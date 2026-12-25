<div align="center">

# 🔒 VBA-DATETIMEPICKER Security Policy

### Security, safe deployment, runtime ownership, and workbook integrity

[![Reporting](https://img.shields.io/badge/Reporting-Private-d97706?style=for-the-badge)](#reporting-a-vulnerability)
[![Support](https://img.shields.io/badge/Support-Latest_release-217346?style=for-the-badge)](#supported-versions)
[![Scope](https://img.shields.io/badge/Scope-Source_%7C_Releases_%7C_Automation-0969da?style=for-the-badge)](#security-scope)
[![Disclosure](https://img.shields.io/badge/Disclosure-Coordinated-6f42c1?style=for-the-badge)](#coordinated-disclosure)

<br>

**Protect users · Minimize exposure · Preserve evidence · Coordinate disclosure**

</div>

---

**VBA-DATETIMEPICKER** is an Excel/VBA date-entry component that can interact with worksheet cells, formulas, Tables, application-wide shortcuts and timers, context menus, Shapes, persisted settings, Ribbon callbacks, and optional Windows APIs.

This policy explains which versions receive security attention, how to report a
suspected vulnerability privately, what the project considers security-relevant,
and which trust boundaries remain the responsibility of users and host
organizations.

> [!IMPORTANT]
> A security policy does not make macros, workbooks, add-ins, source archives, or
> release artifacts inherently trustworthy. Establish provenance and apply your
> organization's security controls before enabling executable content.

---

<a id="security-model"></a>

## 🧭 Security model

The project assumes that:

- Microsoft Excel, the operating system, and the VBA runtime are trusted;
- the current user is authorized to open and run the workbook or add-in;
- macros are enabled only through an approved trust mechanism;
- project source or artifacts were obtained from an official channel; and
- the host workbook and other code already trusted in the Excel process are not
  malicious.

These are trust boundaries, not guarantees. VBA projects running in the same
Excel process are not isolated security sandboxes.

The component coordinates shared Excel resources but is not an access-control mechanism or security sandbox. Provider leases and settings namespaces reduce accidental conflict; they do not isolate trusted malicious VBA already running in the same process.

---

<a id="supported-versions"></a>

## 📦 Supported versions

| Source state | Security support |
|---|---|
| **Latest tagged functional release** | ✅ Supported |
| **Release candidate before publication** | ⚠️ Testing and best-effort remediation |
| **main** | ⚠️ Latest release plus any merged, unreleased work; best effort until tagged |
| **Unreleased `release/*` branches** | ⚠️ Development code; best effort |
| **Older tagged releases** | ❌ Normally unsupported; upgrade first |
| **Modified copies, unofficial forks, or mirrors** | ❌ Unsupported unless the issue reproduces in official supported source |

Security fixes are developed on a `release/*` branch and are supported once they
ship in a tagged release. **main** can carry merged work that is not yet released;
the `[Unreleased]` section of `CHANGELOG.md` and the README status say when it
does. Only the latest tagged release is the supported source. Older releases are
not normally patched in place unless the maintainer states otherwise.

Reports must identify an exact release tag or full commit SHA. Descriptions such
as “latest” or “yesterday's main” are insufficient because branches change.

---

<a id="reporting-a-vulnerability"></a>

## 📣 Reporting a vulnerability

Do **not** disclose a suspected vulnerability in a public issue, discussion,
pull request, commit message, Wiki page, sample workbook, screenshot, or release
thread.

Use a private channel:

1. Use GitHub private vulnerability reporting: open the repository
   **Security** tab and choose **Report a vulnerability**, or go directly to
   <https://github.com/danielep71/VBA-DATETIMEPICKER/security/advisories/new>.
   The report is visible only to you and the maintainer.
2. Or email **danielep71@gmail.com** with the subject:
   **Private security report — VBA-DATETIMEPICKER**.

Include the smallest amount of information needed to reproduce and assess the
issue:

| Evidence | Requested detail |
|---|---|
| 🧾 **Identity** | Repository, exact tag or full commit SHA, file, module, procedure, and artifact |
| 🖥️ **Environment** | Excel version/build, Office bitness, Windows version, locale, and deployment model |
| 🎯 **Impact** | Confidentiality, integrity, availability, code-execution, or supply-chain consequence |
| 🔬 **Reproduction** | Minimal steps and proof using synthetic data |
| 🧨 **Exploitability** | Preconditions, required trust, user interaction, affected scope, and persistence |
| 🛡️ **Mitigation** | Workaround or containment already tested, if any |
| 📎 **Evidence** | Sanitized logs, diagnostics, screenshots, hashes, or proof of concept |
| 📘 **Workbook context** | Embedded or add-in deployment, affected workbook/range/Table/formula/protection state, and caller intent |
| 🔐 **Runtime ownership** | Loaded providers, application events, shortcuts, timers, menus, Shapes, settings namespace, reset/restart history, and cleanup state |
| 🪟 **Native UI** | Windows version, handle/style state, WinAPI feature status, and rollback/recovery outcome |

Do not send real client, employer, counterparty, student, production, or personal
workbooks. Remove credentials, tokens, personal data, internal paths,
connections, external links, document metadata, hidden names, cached values,
queries, and other unrelated content.

If a secret has been exposed, revoke or rotate it immediately before spending
time perfecting the report.

---

<a id="response-process"></a>

## ⏱️ Response process

This project is maintained by one person. Response times are best-effort rather than a contractual SLA.

The maintainer aims to:

| Stage | Target |
|---|---|
| **Acknowledgement** | Within 5 business days |
| **Initial scope and severity assessment** | Within 10 business days after sufficient evidence is available |
| **Progress update for an active investigation** | At least every 14 days |
| **Remediation and disclosure** | Proportionate to severity, exploitability, affected users, and validation needs |

The process normally includes reproducing the issue, determining affected
versions and artifacts, containing active risk, developing a fix, adding
regression or fault-injection evidence, validating in the relevant Excel and
Windows environment, and preparing a corrected release or advisory.

Targets may change when reproduction requires unavailable Office versions,
hardware, long-running behavior, third-party coordination, or sanitized evidence
from the reporter. Material delays will be communicated when practical.

Reporter credit can be included in an advisory or release notes when requested.
Anonymous credit is also acceptable.

---

<a id="security-triage"></a>

## 🎯 Security issue or ordinary defect?

When uncertain, report privately. The maintainer can reclassify a report safely.

Security reports include credible risks of:

- unintended code execution or crossing a documented trust boundary;
- unauthorized reading, modification, deletion, or disclosure of data;
- persistent or exploitable loss of availability;
- credential, token, signing-key, runner, or automation compromise;
- malicious, substituted, or misleading official release artifacts;
- validation or provenance bypasses that can represent an unsafe artifact as
  trusted; or
- a correctness defect deliberately exploitable to defeat a security,
  authorization, integrity, or control boundary.

An incorrect result, compatibility problem, bounded performance regression,
documentation error, or recoverable UI defect is normally an ordinary bug unless
it creates a concrete security impact.

### Severity guide

| Severity | Typical impact |
|---|---|
| **Critical** | Unintended code execution, exposed release credentials, compromised official artifacts, or broad unauthorized data access |
| **High** | Significant integrity/confidentiality loss, persistent host compromise, or practical supply-chain exploitation |
| **Moderate** | Bounded availability or integrity impact requiring meaningful preconditions |
| **Low** | Hardening weakness or limited impact without demonstrated exploitation |

Severity considers impact, exploitability, required privileges, user
interaction, affected versions, recoverability, and whether trusted malicious
VBA is already required.

---

<a id="security-scope"></a>

## 🛠️ Security scope

### In scope

- official source and committed executable or macro-enabled artifacts;
- official GitHub Release assets, archives, checksums, manifests, and provenance
  claims;
- repository-owned build, test, validation, packaging, and release tooling;
- GitHub Actions workflows, permissions, dependencies, and project-managed
  credentials;
- documented runtime integrations and trust boundaries; and
- security or integrity behavior introduced by this project's code.

### Project-specific risk surfaces

- **Worksheet integrity** — writes outside the resolved target, formula destruction, misleading partial-success results, or protection bypass.
- **Runtime ownership** — unauthorized removal or takeover of application-wide shortcuts, timers, context menus, Shapes, or another provider's registrations.
- **Persistence** — settings or runtime state crossing namespaces or deployments unexpectedly; namespaces are not access-control boundaries.
- **Native UI** — unsafe handle use, pointer-width declarations, window-style changes, positioning, rollback, or recovery through Windows APIs.
- **Availability** — persistent Excel hangs, uncontrolled callbacks, resource growth, or an unrecoverable shared-state condition.
- **Release and automation** — tampered add-ins/demo workbooks, undisclosed executable content, workflow credential exposure, or misleading provenance.

### Out of scope

- vulnerabilities in Microsoft Excel, Office, Windows, GitHub, Python, or the
  VBA runtime themselves;
- organization-controlled macro security, endpoint controls, access rights, or
  deployment policy;
- malicious VBA already trusted and running in the same Excel process;
- unrelated workbooks, add-ins, dependencies, or infrastructure;
- modified copies that do not reproduce the issue in official supported source;
- unofficial mirrors, repackaged binaries, or unsupported historical snapshots;
- lost or stolen user credentials not exposed by this project;
- social engineering unrelated to official project content; and
- ordinary defects without a concrete security impact.

Upstream vulnerabilities should be reported to the responsible vendor or
platform.

---

<a id="data-and-secrets"></a>

## 🔐 Data and secret handling

Never commit, upload, log, or attach:

- passwords, personal access tokens, API keys, signing keys, certificates, or
  connection strings;
- client, employer, counterparty, student, employee, or personal data;
- proprietary source, models, workbooks, market data, production extracts, or
  licensed vendor content;
- internal URLs, machine-specific paths, environment dumps, or unredacted
  screenshots; or
- proof-of-concept material beyond what is necessary to establish the issue.

Use synthetic data and a minimal reproduction. Excel files can carry sensitive
material outside visible cells, including document properties, defined names,
hidden sheets, VBA, cached values, Power Query data, external links, and
connections.

Repository secrets must be scoped to the smallest necessary workflow, protected
from untrusted pull-request code, excluded from logs and artifacts, and rotated
after suspected exposure.

<a id="automation-credentials"></a>

### Repository automation credentials

The only automation credential beyond the per-job `GITHUB_TOKEN` belongs to
the **Daily traffic export** workflow, because the traffic API requires
`Administration: read`:

| Item | Value |
|---|---|
| Identity | A GitHub App owned by the maintainer, installed on this repository only |
| Permission | Repository `Administration: read`, nothing else; no webhook |
| Storage | `analytics` environment: client ID as the variable `TRAFFIC_APP_CLIENT_ID`, private key as the secret `TRAFFIC_APP_PRIVATE_KEY` |
| Exposure | Only the token step receives the key; only the fetch step receives the token |
| Token lifetime | One hour, scoped to this repository and `administration: read`, revoked when the job ends |

No personal access token is used. The private key is the only long-lived
material, and it never leaves the environment secret.

The `analytics` environment's own settings, as last inventoried from the
repository settings on 2026-12-17 (#15):

| Setting | Value |
|---|---|
| Deployment branches and tags | Selected: `main` only |
| Required reviewers | None, so the daily scheduled run needs no approval |
| Wait timer | None |
| Administrators may bypass protection rules | Yes |
| Environment secrets | `TRAFFIC_APP_PRIVATE_KEY` |
| Environment variables | `TRAFFIC_APP_CLIENT_ID` |

The branch restriction is the environment's own barrier: a workflow on any
other branch that names `analytics` gets no secret, even before
`tools/check_source.py` sees it. GitHub does not expose these settings to the
static checks, so re-read them in the repository settings whenever the App,
the secret or `daily-traffic.yml` changes, and update this table.

- **Rotate the key** at least yearly, after a maintainer change, or if the
  workflow is ever modified by someone other than the maintainer: generate a
  new private key in the App settings, replace `TRAFFIC_APP_PRIVATE_KEY`, run
  the workflow manually, then delete the old key in the App settings.
- **Revoke immediately** on suspected exposure: delete the key in the App
  settings (or suspend the installation), then rotate as above.
- **Keep secrets out of logs:** a workflow reads a credential only from
  `env`, never turns on shell tracing or debug logging, never prints or dumps
  a credential, and masks any value derived from it with `::add-mask::`
  before its first use. `tools/check_source.py` enforces these rules (#15).
- **Diagnose a failure** from the step that failed: *Mint a short-lived
  traffic token* means the key or client ID was rejected (wrong, rotated,
  deleted, or the installation suspended); *Fetch GitHub traffic API data*
  says HTTP 401 for a rejected token and HTTP 403 or 404 for a missing
  permission or installation. Neither message contains the key or the token.
  The **Scheduled workflow health** workflow opens an alert issue naming the
  failed step, and opens one too if the export stops running (see
  `tools/README.md`, "Scheduled workflow health").
- **Never** grant the App further permissions or install it on other
  repositories, and never declare the `analytics` environment in a job that
  builds, tests or runs pull-request code. `tools/check_source.py` fails when
  any job other than `traffic` in `daily-traffic.yml` names that environment,
  names its environment in any form other than a plain `environment: <name>`
  or a block `name: <name>` (expressions, flow mappings, anchors, aliases,
  explicit keys, continuation lines and indented layouts all fail), or when `analytics`
  appears anywhere else in a workflow (#15).

---

<a id="supply-chain"></a>

## 📦 Supply-chain and release integrity

Trusted distribution is limited to the official repository and its GitHub
Releases page.

Maintainers should:

- review executable and macro-enabled artifacts before publication;
- pin third-party workflow actions to immutable commit SHAs;
- grant workflows the minimum required permissions;
- keep build, validation, signing, and publication responsibilities separated
  where practical;
- publish checksums, manifests, attestations, or signatures when the release
  process supports them; and
- document exactly what each piece of release evidence proves.

A checksum proves file identity. It does not prove that the file is safe, that
it was built from the stated source, or that it executed successfully in Excel.

Source hashes, artifact hashes, source-to-artifact provenance, Excel execution
evidence, and signing identity are distinct claims and must not be conflated.

<a id="verify-a-download"></a>

### Verify a download

From v1.3.0 every release publishes `release-manifest.json`
([format](RELEASING.md#release-manifest)). It records the commit the release
was certified at and the SHA-256 of every published file and of every source,
test and build-tool file at that commit. Download it into the folder that holds
the files you downloaded, then run in Windows PowerShell:

```powershell
$manifest = Get-Content -LiteralPath .\release-manifest.json -Raw | ConvertFrom-Json
foreach ($asset in $manifest.assets) {
    if (Test-Path -LiteralPath $asset.filename) {
        $hash = (Get-FileHash -Algorithm SHA256 -LiteralPath $asset.filename).Hash.ToLowerInvariant()
        "{0}  {1}" -f $(if ($hash -eq $asset.sha256) { "OK     " } else { "DIFFERS" }), $asset.filename
    }
}
(Get-FileHash -Algorithm SHA256 -LiteralPath .\release-manifest.json).Hash.ToLowerInvariant()
```

Every file you downloaded must print `OK`, and the last line must equal the
SHA-256 of `release-manifest.json` in the release page's download table. Do
not enable macros in a file that prints `DIFFERS`.

To relate the files to the source, clone the repository with Git's default
settings, check out the release tag, and compare each input with the same
manifest (`$manifest` from above). The tag must point to the manifest's
`candidate_sha`; the loop prints nothing when every file matches:

```powershell
git clone https://github.com/danielep71/VBA-DATETIMEPICKER.git
Set-Location VBA-DATETIMEPICKER
git checkout vX.Y.Z
git rev-parse "vX.Y.Z^{commit}"
foreach ($file in $manifest.inputs) {
    $hash = (Get-FileHash -Algorithm SHA256 -LiteralPath $file.path).Hash.ToLowerInvariant()
    if ($hash -ne $file.sha256) { "DIFFERS  $($file.path)" }
}
```

A match shows that your files are the bytes the release evidence describes and
that the source is the certified commit. It does not show that the files are
safe, or that the binaries were built from that source: Office builds are not
reproducible, and the manifest, the evidence and the files are published by the
same account. The `release-evidence.json` it names records the Excel results
and the test environment.

Each package from v1.3.0 also names its build in Excel, under **File > Info >
Properties > Advanced Properties > Custom**: `DateTimePicker.SourceCommit`,
`DateTimePicker.Version` and `DateTimePicker.BuildTime`. That stamp helps tell
which build a file came from; it is not a check, because anyone can edit
document properties. Only the SHA-256 comparison above verifies a file.

---

<a id="automation"></a>

## 🤖 Repository automation and runners

Workflow code and configuration are security-sensitive.

- Do not expose secrets to pull requests from forks or other untrusted code.
- Do not run untrusted contributions on a persistent self-hosted Excel/Windows
  runner with repository, user, network, or signing credentials.
- Use ephemeral or isolated runners where practical.
- Clean workbooks, temporary files, Excel processes, credentials, and workspace
  state between jobs.
- Treat logs, screenshots, workbooks, test artifacts, and environment metadata
  as potentially sensitive.
- Review changes to workflow permissions, action pins, release jobs, dependency
  acquisition, and artifact upload/download paths as security changes.

Automation that writes repository content or publishes releases must have
explicit, least-privilege authorization.
The one credential beyond `GITHUB_TOKEN`, the traffic export's GitHub App key, is
described under [Repository automation credentials](#automation-credentials).

---

<a id="safe-use"></a>

## ✅ Safe-use guidance

Users should:

- obtain source or artifacts only from the official repository or Releases page;
- preserve macro security and do not disable Protected View globally;
- choose a controlled embedded or add-in deployment and avoid conflicting providers in one Excel process;
- treat broad write-back and formula overwrite as explicit destructive choices;
- keep an accessible recovery path and restart Excel after irrecoverable VBA reset or uncertain shared state;
- sanitize workbooks, screenshots, settings, links, and metadata before reporting; and
- validate source, compilation, regression evidence, and release provenance in the target Office environment.

No numerical, statistical, pricing, timing, or UI result from this project is by
itself an authentication, authorization, access-control, cryptographic,
financial-advice, or safety-critical mechanism.

---

<a id="coordinated-disclosure"></a>

## 📣 Coordinated disclosure

Avoid public disclosure while exploitability is being assessed, a fix is being
prepared, affected users have not had reasonable time to update, an exposed
secret remains valid, or a malicious artifact or runner remains reachable.

The maintainer and reporter should agree a disclosure plan based on severity,
active exploitation, remediation complexity, availability of a workaround, and
the time needed to validate a corrected release.

The maintainer may ask for a sanitized reproduction, additional environment
detail, confirmation against a candidate fix, or a reasonable embargo. The
reporter does not surrender ownership of their research.

When remediation is available, the project may publish a GitHub Security
Advisory, corrected release, release-note entry, mitigation guidance, and credit
agreed with the reporter.

---

<a id="safe-harbor"></a>

## 🛡️ Good-faith research and safe harbor

Good-faith security research is welcome when it:

- stays within this project's source, artifacts, and documented integrations;
- avoids privacy violations, data destruction, service disruption, persistence,
  social engineering, and access to data beyond what is necessary;
- stops after establishing the minimum evidence required;
- reports the issue privately and promptly; and
- allows reasonable time for investigation and remediation.

The project will not initiate or recommend legal action solely for research
conducted in good faith and consistently with this policy. This statement does
not authorize testing of third-party systems or bind Microsoft, GitHub, an
employer, a client, or any other third party.

No paid bug bounty is offered unless the maintainer states otherwise in writing.

---

<a id="related-policies"></a>

## 📚 Related policies

- [Code of Conduct](CODE_OF_CONDUCT.md)
- [Contributing Guidelines](CONTRIBUTING.md)
- The repository README, license, release notes, and project documentation where
  present
- GitHub's platform security and acceptable-use policies

Conduct complaints and vulnerability reports are different. Use the Code of
Conduct for participant behavior and this policy for software risk.

---

<div align="center">

### Security principle

**Trust deliberately · Run minimally · Protect secrets · Preserve evidence · Disclose responsibly**

<br>

Maintained by **Daniele Penza**

</div>
