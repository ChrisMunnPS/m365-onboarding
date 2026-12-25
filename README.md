# Microsoft 365 User Onboarding GUI

![Version](https://img.shields.io/badge/version-1.0.0-0078D4?style=flat-square)
![PowerShell](https://img.shields.io/badge/PowerShell-5.1%20%7C%207%2B-5391FE?style=flat-square&logo=powershell&logoColor=white)
![Platform](https://img.shields.io/badge/platform-Windows%20(WPF)-0F2942?style=flat-square&logo=windows&logoColor=white)
![Posture](https://img.shields.io/badge/posture-Dry--Run%20Default%20%7C%20Least%20Privilege-0E7A0D?style=flat-square)
![Microsoft Graph](https://img.shields.io/badge/Microsoft%20Graph-v1.0-0078D4?style=flat-square&logo=microsoft&logoColor=white)

**Version:** `1.0.0` &nbsp;|&nbsp; **Release Date:** `2026-12-25` &nbsp;|&nbsp; **Platform:** Windows PowerShell 5.1 &amp; PowerShell 7+ (WPF) &nbsp;|&nbsp; **Posture:** Dry-Run by Default / Least-Privilege Write

---

## Executive Summary

Onboarding a new starter should take a minute, follow the same rules every time, and leave a clean audit trail. **Microsoft 365 User Onboarding GUI** (`M365-Onboarding-GUI.ps1`) is a single-file PowerShell + WPF desktop tool that turns an admin-maintained JSON configuration into a guided, validated and auditable new-user provisioning workflow against Microsoft Entra ID and Microsoft 365.

The operator enters the new starter's first and last name, confirms the department and location, optionally picks a manager, reviews the execution plan and clicks **Run dry run** (default) or **Create user**. Everything else - display name, username candidates and UPN, mail nickname, job title, usage location, office, company, postal address, preferred language, default licenses and default groups - is filled in from the configuration and checked live against the tenant before anything is written.

### Business Value & Outcomes

- **Consistent onboarding, every time:** Departments and locations in the config define the exact title list, license bundle and group memberships, so the helpdesk does not need to remember per-team rules.
- **Safe by construction:** Dry run is the default. Live creation needs an explicit confirmation dialog and, when configured, the exact UPN typed by the operator. The worker re-validates the request and re-checks identity collisions immediately before creating anything.
- **Least privilege:** Delegated Microsoft Graph scopes are computed from the configuration. License and group write scopes are only requested when the configuration actually contains licenses or groups.
- **No secrets leaked:** Temporary passwords use a cryptographic random generator, are never written to logs, JSON summaries, settings or configuration, and are cleared from the clipboard after 60 seconds, on reset and on exit.
- **Audit-ready:** Every run writes a timestamped session log and, when enabled, a structured JSON summary with the validated request, steps, errors and warnings - without the password.
- **Tested offline:** A Pester 5+ suite exercises configuration validation, username generation and collision handling, password policy, plan validation, and complete dry-run and live creation flows against a mocked Microsoft Graph layer.

### At-a-Glance Capabilities

| Capability | Business Impact |
|------------|-----------------|
| Config-driven departments, locations and job titles | One source of truth for onboarding standards |
| Priority-ordered username formats with suffix collisions | Predictable UPNs (`jdoe`, `john.doe`, `johnd`, `jdoe1`, ...) |
| Live Entra ID availability check (UPN + mailNickname) | No duplicate identities or failed creates |
| Seat availability and group resolution checks | Problems surface before the user exists |
| Manager search by display name, UPN or email | Correct reporting line without leaving the tool |
| Dry-run mode and typed UPN confirmation | Safe operator experience for high-impact writes |
| Partial-failure reporting without auto-delete | No surprising destructive cleanup |
| Password-free logs and JSON run summaries | Auditable without credential exposure |
| `-CheckConfig` and `-ValidateOnly` switches | Safe configuration changes and CI/build validation |

---

## Table of Contents

1. [Files in This Project](#files-in-this-project)
2. [Requirements & Dependencies](#requirements--dependencies)
3. [Security Architecture & Controls](#security-architecture--controls)
4. [Permissions (Least Privilege)](#permissions-least-privilege)
5. [Quick Start & CLI Parameters](#quick-start--cli-parameters)
6. [Using the WPF Interface](#using-the-wpf-interface)
7. [Configuration Reference](#configuration-reference)
8. [Username Generation](#username-generation)
9. [Passwords, Safety and Failure Behavior](#passwords-safety-and-failure-behavior)
10. [Outputs, Logging and Privacy](#outputs-logging-and-privacy)
11. [Automated Tests](#automated-tests)
12. [Troubleshooting](#troubleshooting)
13. [Versioning & Release Policy](#versioning--release-policy)

---

## Files in This Project

| File | Purpose |
|------|---------|
| `M365-Onboarding-GUI.ps1` | The complete application: configuration loader/validator, pure planning and password functions, background worker Graph functions, embedded WPF XAML and UI event wiring. |
| `onboarding.config.json` | Sample Contoso configuration - replace the organization, domains, locations, departments, licenses and groups with your own tenant values. |
| `onboarding-config.schema.json` | JSON Schema (draft-07) for editor autocomplete and inline validation. The application validates the config itself and does not require the schema file at runtime. |
| `tests/` | Pester 5+ test suite (`Common.ps1` loads production functions from the application script via the PowerShell AST; no GUI is shown). |
| `VERSION` | Authoritative semantic version (`1.0.0`). |
| `CHANGELOG.md` | Release history in Keep a Changelog format. |
| `.gitignore` | Keeps generated logs, JSON run summaries, exports, local overrides and secrets out of source control. |

Generated at runtime (not in source control):

| Output | Location |
|--------|----------|
| Session log | `<LogDirectory>\M365Onboarding_yyyyMMdd_HHmmss.log` (default `<script folder>\Logs`) |
| JSON run summary | `<LogDirectory>\OnboardingRun_<yyyyMMdd_HHmmss>_<user>_<run>.json` (when `logging.writeJsonSummary` is true) |
| UI preferences | `%APPDATA%\M365Onboarding\settings.json` (configuration path and log folder only) |

---

## Requirements & Dependencies

| Component | Requirement |
|-----------|-------------|
| Operating System | Windows 10/11 or Windows Server with WPF (Windows PowerShell 5.1 or PowerShell 7+) |
| PowerShell | Windows PowerShell **5.1** or PowerShell **7+**. The script requires an STA thread and automatically relaunches itself in `-STA` mode when launched from a `.ps1` file on an MTA thread. |
| Required Module | `Microsoft.Graph.Authentication` 2.x (`Invoke-MgGraphRequest` and `Connect-MgGraph` are used directly; no sub-modules are required). |
| Exchange Online module | **Not required.** Mailboxes provision automatically after a license that includes Exchange Online is assigned. |
| Tests only | Pester 5+ with PowerShell 7 for the `tests/` suite. |

Install the Graph module for the current user:

```powershell
Install-Module Microsoft.Graph.Authentication -Scope CurrentUser
```

---

## Security Architecture & Controls

- **Configuration is data, not code.** `onboarding.config.json` is parsed with `ConvertFrom-Json` into normalized hashtables and validated. Nothing from the file is ever executed, dot-sourced or passed through the PowerShell parser as script.
- **Least-privilege scopes computed from config.** `User.Read`, `User.ReadWrite.All` and `Directory.Read.All` are always requested. `LicenseAssignment.ReadWrite.All` is requested only when the license catalog is non-empty, and `GroupMember.ReadWrite.All` only when the group catalog is non-empty. If the config later adds licenses or groups, the tool warns that a Disconnect/Connect is required to request the new scopes.
- **Dry run by default.** `safety.dryRunDefault` controls the initial state of the dry-run checkbox and the worker enforces the request's `DryRun` flag. A dry run performs validation and a read-only collision check (`GET /users`) and makes no Graph writes.
- **Explicit confirmation for live writes.** Live creation opens a confirmation dialog showing the plan. When `safety.requireTypedConfirmation` is true, the operator must type the exact UPN (case-sensitive) before the request is sent.
- **Defense in depth in the worker.** Before creating anything, the worker re-validates the request against the loaded configuration and tenant cache: Graph connection, tenant inventory, required scopes, domain allow-list and verified domains, name and job title lengths, department/location IDs and their derived values (never trusting client-supplied text for office, company or language), reserved names, password policy, license/group keys, seat availability, dynamic/group resolution state, manager presence when required, session cap, typed confirmation, and a fresh exact UPN/mailNickname collision query.
- **No automatic cleanup.** If a step fails after the user was created (manager, license, group membership or verification), the run is reported as `CreatedWithWarnings` with clear guidance and the account is **never deleted automatically**.
- **Reset gate between users.** After a live creation (`Created` or `CreatedWithWarnings`), the plan is blocked and the create button reads `User created` until the operator selects **Start next user**. After a failed live creation, the username check is cleared and re-run so collisions created in the meantime are detected.
- **Passwords are secrets.** Passwords are generated with `System.Security.Cryptography.RandomNumberGenerator` using rejection sampling, contain all four character classes and avoid ambiguous characters (`O`, `0`, `I`, `l`, `1`). They are never written to logs, JSON summaries, settings or configuration. Copying to the clipboard starts a 60-second auto-clear timer that only clears the clipboard if it still contains the copied value. Passwords are cleared on **Start next user** and when the window closes.
- **No credential or token storage.** `%APPDATA%\M365Onboarding\settings.json` stores only the last configuration path and log folder.
- **Execution policy respected.** The STA relaunch does not pass `-ExecutionPolicy Bypass`; the caller's policy is preserved.
- **Input hardening.** Domain names, id patterns, GUIDs, ISO two-letter usage location codes, integer ranges, and JSON object/array shapes are validated. Duplicate license SKUs, duplicate keys, unknown department references and impossible requirement/catalog combinations are rejected.
- **Safe logging.** The Graph query used for the exact identity check escapes single quotes. The log and summary writers are best-effort and report write failures as warnings rather than crashing a successful run.

---

## Permissions (Least Privilege)

### Delegated Microsoft Graph Scopes

| Scope | When Requested | Purpose |
|-------|----------------|---------|
| `User.Read` | Always | Identify the signed-in operator. |
| `User.ReadWrite.All` | Always | Create the user, set profile fields and manager, verify the account, and check for existing identities. |
| `Directory.Read.All` | Always | Read verified domains, organization details, subscribed SKUs, configured groups and directory role assignments. |
| `LicenseAssignment.ReadWrite.All` | Only when `licenses` is non-empty | Assign the configured license bundles to the new user. |
| `GroupMember.ReadWrite.All` | Only when `groups` is non-empty | Add the new user to the configured security/Microsoft 365 groups. |

> **Note:** `GroupMember.ReadWrite.All` is the exact delegated scope name requested by the tool for adding group members.

### Entra ID Directory Roles

The signed-in operator also needs suitable directory role assignments in the target tenant - for example:

- **User Administrator** - create users, set profile attributes and manager.
- **License Administrator** - assign licenses.
- **Groups Administrator** - add group members.
- Custom roles with equivalent permissions may also work.

The tool reads the operator's directory role names on connect and shows them in **Help & Permissions**. The exact role names are informational; the Graph call itself still requires the delegated scope and the underlying permission.

### Authentication Flow

1. Optionally enter a Tenant ID (GUID, domain or tenant name) in the header; it is passed to `Connect-MgGraph -TenantId` when supplied.
2. Click **Connect**. The tool requests the computed scopes with `Connect-MgGraph -Scopes ... -NoWelcome`.
3. After sign-in it records the operator, tenant, granted scopes and missing required scopes, then loads verified domains, organization details, subscribed SKUs and configured groups into the tenant cache.
4. Click **Disconnect** to clear the session (`Disconnect-MgGraph`) and cache. No tokens are stored by the tool.

---

## Quick Start & CLI Parameters

```powershell
# Launch the GUI with the sample config next to the script
pwsh -STA -File .\M365-Onboarding-GUI.ps1

# Windows PowerShell 5.1
powershell.exe -STA -File .\M365-Onboarding-GUI.ps1

# Use a specific config and log folder
pwsh -STA -File .\M365-Onboarding-GUI.ps1 -ConfigPath .\onboarding.config.json -LogDirectory D:\OnboardingLogs
```

| Parameter | Description |
|-----------|-------------|
| `-ConfigPath <path>` | Configuration JSON. Defaults to the last valid saved path in `%APPDATA%\M365Onboarding\settings.json`, then `onboarding.config.json` next to the script. |
| `-LogDirectory <path>` | Folder for session logs and JSON summaries. Defaults to the last saved folder, then `.\Logs` next to the script. |
| `-CheckConfig` | Validate the configuration, print a summary of counts and safety settings plus any errors or warnings, and exit with code `0` (valid) or `1` (invalid). Does not start WPF or need an STA thread. |
| `-ValidateOnly` | Load the XAML, verify every named control, validate the configuration, open the worker runspace and verify function injection, then exit without showing the window or writing logs. Intended for build validation and CI. |

> When the script is started from a `.ps1` file on an MTA thread it relaunches itself with `-STA -NoProfile` and propagates `-ConfigPath`, `-LogDirectory` and `-ValidateOnly`, then exits with the child process exit code.

Validate the sample config before launching:

```powershell
pwsh -File .\M365-Onboarding-GUI.ps1 -CheckConfig -ConfigPath .\onboarding.config.json
```

---

## Using the WPF Interface

### Header

- Displays tool name, version, operator/tenant line, and the configuration and Graph status cards.
- **Tenant ID (optional)** input, **Reload config** button, and **Connect** / **Disconnect** button.
- A configuration card shows a short criteria summary (organization, domains, counts, safety settings, required scopes) and the loaded configuration path. **Reload config** re-reads the file; an invalid reload keeps the previous valid configuration active and logs the errors.

### New User Tab

1. **Name and username** - enter first and last name. The display name is auto-generated as `First Last` (editable). The username panel previews the candidate and checks availability in Entra ID automatically after a short debounce. **Username format** offers `Auto` (all enabled formats in priority order, then numeric suffixes) or a specific configured format. **Domain** lists `organization.allowedDomains`.
2. **Role and location** - select **Department** and **Location**. Selecting a department seeds the job title list (editable, with suggestions), usage location, default licenses and default groups. Selecting a location fills usage location, office, company, preferred language and address. The location's usage location is used automatically when no explicit usage location is chosen.
3. **Manager** - type two or more characters and click **Search** (or wait for the debounce) to search by display name, UPN or email. Pick a result. Guests produce a warning; disabled managers block the plan. Clear the selection with **Clear**.
4. **Licenses and groups** - checkbox lists built from the configuration, pre-selected from the department. Each license shows live seat availability from the connected tenant; each group shows its resolution state (resolved, dynamic, unresolved, synced, or name mismatch).
5. **Account and temporary password** - a generated password is shown in a read-only field with **Copy** and **Regenerate**; or enable **Use a custom temporary password** and enter/confirm one. Toggles control **Require password change at first sign-in** and **Create the account enabled**.
6. **Validation and execution plan** - live plan preview with blocking issues, warnings, identity, access and steps. **Read / review plan** opens a larger dialog with the full plan. The footer contains **Dry run (no changes to the tenant)**, **Start next user**, **Create user** / **Run dry run** (becomes **User created** after a live creation until reset), and **Open log folder**.

### Configuration and Help Tabs

- **Configuration** - read-only view of the criteria summary and raw JSON currently loaded.
- **Help & Permissions** - how the workflow operates, safety controls and secrets handling, required permissions, current session permissions, and troubleshooting quick reference.
- **Activity Log (panel)** - live color-coded view of the same lines written to the session log. The full audit trail is always in the log file.

---

## Configuration Reference

The configuration is JSON using `schemaVersion` `"1.0"`. Unknown properties are ignored for forward compatibility; invalid values produce explicit validation errors and prevent the configuration from loading. `organization`, `usageLocations`, `username`, `locations` and `departments` are required; the remaining sections have defaults when omitted.

### `organization`

| Field | Required | Notes |
|-------|----------|-------|
| `displayName` | Yes | Tenant/organization display name shown in the UI and summary. |
| `companyName` | No | Defaults to `displayName`. Used as the default `companyName` Graph field. |
| `defaultDomain` | Yes | Valid domain name (for example `contoso.com`). Always added to `allowedDomains` (with a warning if missing). |
| `allowedDomains` | Recommended | Array of valid domains offered in the Domain list. If empty, `defaultDomain` is used with a warning. |
| `defaultUsageLocation` | Recommended | Two-letter code that must exist in `usageLocations`; defaults to the first default-marked usage location. |
| `defaultLanguage` | No | Preferred language fallback (default `en-US`). |

### `usageLocations`

Array with at least one object:

| Field | Required | Notes |
|-------|----------|-------|
| `code` | Yes | Two-letter ISO 3166-1 alpha-2 code (for example `US`). Duplicates are rejected. |
| `name` | No | Display label; defaults to the code. |
| `default` | No | Exactly one default is used; if none is marked, the first entry becomes the default (with a warning). If several are marked, the first wins (with a warning). |

### `username`

| Field | Default | Allowed values / notes |
|-------|---------|------------------------|
| `maxLength` | `64` | Integer `8-64`. Applies to the local part after truncation (trailing separators trimmed). |
| `lowercase` | `true` | Lowercase generated local parts. |
| `stripDiacritics` | `true` | Remove diacritics and transliterate common Latin characters (`o` with stroke, sharp s, ae/oe ligatures, stroked l/d, etc.). |
| `formats` | - | At least one enabled, valid format object: `id` (letters, digits, dots, underscores, hyphens; unique), `pattern` (must include `{first}` or `{last}`), optional `label`, optional `enabled` (default `true`). Supported tokens: `{first}`, `{last}`, `{f}`, `{l}`. Unknown tokens are rejected. |
| `collision.maxAttempts` | `25` | Integer `1-100`. Number of numeric suffix values tried per format base candidate. |
| `collision.suffixStart` | `1` | Integer `1-9999`. First numeric suffix. |
| `reserved` | `[]` | Local parts that are always skipped (case-insensitive). |

### `licenses`

Array of license bundle objects (may be empty when `requirements.requireLicense` is false):

| Field | Required | Notes |
|-------|----------|-------|
| `key` | Yes | Unique id used by department `licenseKeys` and the UI. |
| `displayName` | Recommended | Friendly name shown in plans, logs and summaries. Defaults to the key when omitted. |
| `skuPartNumber` | Yes | Graph `skuPartNumber` from `/subscribedSkus` (for example `SPE_E3`, `ENTERPRISEPACK`, `SPB`). Each SKU may appear only once. |
| `disabledPlans` | No | Array of service plan GUIDs to disable when assigning the license. |

### `groups`

Array of group objects (may be empty when `requirements.requireAtLeastOneGroup` is false):

| Field | Required | Notes |
|-------|----------|-------|
| `key` | Yes | Unique id used by department `groupKeys` and the UI. |
| `displayName` | Yes | Group display name. Resolution prefers `id` when provided; otherwise the name must match exactly one group in the tenant. |
| `id` | No | Group object ID (GUID) or empty. Recommended to avoid ambiguity and renames. |

### `locations`

Array with at least one location object:

| Field | Required | Notes |
|-------|----------|-------|
| `id` | Yes | Unique id matching `^[A-Za-z0-9][A-Za-z0-9._-]*$`. |
| `name` | Yes | Display name. |
| `usageLocation` | Yes | Two-letter code. A warning is logged if not listed in `usageLocations`. |
| `office`, `companyName`, `streetAddress`, `city`, `state`, `postalCode`, `country`, `phone`, `preferredLanguage` | No | Copied into the new user's Graph profile (when non-empty). `companyName` falls back to `organization.companyName`; `preferredLanguage` falls back to `organization.defaultLanguage`. |

### `departments`

Array with at least one department object:

| Field | Required | Notes |
|-------|----------|-------|
| `id` | Yes | Unique id (same pattern as location id). |
| `name` | Yes | Display name; must be unique. |
| `defaultLocationId` | No | Must reference a configured location id. |
| `jobTitles` | No | List of suggested job titles (deduplicated). |
| `defaultJobTitle` | No | Must be listed in `jobTitles` if provided; otherwise the first `jobTitles` entry is used. |
| `licenseKeys` | No | Must reference configured license keys; pre-selects licenses in the UI. |
| `groupKeys` | No | Must reference configured group keys; pre-selects groups in the UI. |

### `defaults`, `requirements`, `password`, `safety`, `logging`

| Section | Field | Default | Notes |
|---------|-------|---------|-------|
| `defaults` | `departmentId` | `""` | Must reference a configured department id. |
| | `locationId` | `""` | Must reference a configured location id. |
| | `accountEnabled` | `true` | Initial state of the "Create the account enabled" checkbox. |
| `requirements` | `requireDepartment` | `true` | Blocking error when no department is selected. |
| | `requireLocation` | `true` | Blocking error when no location is selected. |
| | `requireJobTitle` | `false` | Blocking error when the job title is empty. |
| | `requireManager` | `false` | Blocking error when no manager is selected. |
| | `requireLicense` | `false` | Blocking error when no license is selected. Cannot be true with an empty `licenses` catalog. |
| | `requireAtLeastOneGroup` | `false` | Blocking error when no group is selected. Cannot be true with an empty `groups` catalog. |
| `password` | `length` | `16` | Integer `12-64`. Length of generated temporary passwords. |
| | `requireChangeNextSignIn` | `true` | Initial state of the forced password change checkbox. |
| `safety` | `dryRunDefault` | `true` | Dry-run checkbox starts enabled. |
| | `requireTypedConfirmation` | `true` | Live creation requires the exact UPN typed in the confirmation dialog. |
| | `maxCreatesPerSession` | `20` | Integer `0-1000`. Live creations allowed per tool session; `0` means no session limit. Enforced in UI plan and worker. |
| `logging` | `writeJsonSummary` | `true` | Write `OnboardingRun_*.json` for every dry run and live attempt (including failures and partial successes). |

The shipped `onboarding.config.json` is a working Contoso example: it sets `requireDepartment`, `requireLocation`, `requireJobTitle`, `requireLicense` and `requireAtLeastOneGroup` to `true`, `requireManager` to `false`, `password.length` to `16`, `safety.maxCreatesPerSession` to `10`, and keeps `dryRunDefault` and `requireTypedConfirmation` enabled. Adjust the sample values, domains, catalogs and departments to match your tenant.

---

## Username Generation

Given first and last name and the enabled formats in configuration order:

1. Both names are normalized: trimmed, diacritics optionally stripped, common Latin special characters transliterated, non-alphanumeric characters removed, and optionally lowercased.
2. Each format pattern expands `{first}`, `{last}`, `{f}` (first initial) and `{l}` (last initial). Repeated separators are collapsed, leading/trailing `.`, `_` and `-` are trimmed, and the result is truncated to `username.maxLength` with trailing separators removed again. Results must match `^[a-z0-9]([a-z0-9._-]*[a-z0-9])?$` (or the case-preserving equivalent when `lowercase` is false).
3. Duplicate base candidates are removed. The **base candidate of every enabled format** is generated first (for example `jdoe`, `john.doe`, `johnd`), then numeric suffixes starting at `collision.suffixStart` for each base in format order (`jdoe1`, `john.doe1`, `johnd1`, `jdoe2`, ...). The total candidate list is capped at 80 entries.
4. For each candidate in order, the tool skips reserved local parts and then queries Microsoft Graph for an exact match on `userPrincipalName` or `mailNickname`. The first free candidate wins; skipped candidates are reported as collisions with a reason (`Reserved by configuration`, `Already exists in the tenant`).
5. Choosing a specific **Username format** uses only that format (still with numeric suffixes). Choosing a disabled or unknown format returns an error.
6. The username check is debounced (350 ms) and guarded by a request key, so stale worker responses never overwrite newer inputs.

---

## Passwords, Safety and Failure Behavior

### Generated Temporary Passwords

- Generated with `System.Security.Cryptography.RandomNumberGenerator` using rejection sampling (no modulo bias).
- Length: `password.length` (clamped to 8-64; the validator allows 12-64); always includes at least one uppercase letter, lowercase letter, digit and symbol, then shuffled with a cryptographic random shuffle.
- Character sets exclude ambiguous characters `O`, `0`, `I`, `l`, `1`.
- Shown only in the read-only password field. **Copy** places it on the clipboard and starts a 60-second auto-clear timer. When the timer fires (and on reset or exit), the clipboard is cleared only if it still contains the exact value the tool copied, so unrelated clipboard content is not destroyed. The copied value is held in memory only until it is cleared.

### Custom Passwords

- Optional. Validated at 8-256 characters with at least 3 of: uppercase, lowercase, digit, symbol. Both password fields must match.
- Validated again in the worker at execution time.
- Never logged, summarized or saved.

### Safety Gate Summary

| Control | Behavior |
|---------|----------|
| Dry run default | `safety.dryRunDefault` sets the initial checkbox; **Run dry run** only reads from Graph. |
| Live confirmation | A dialog shows the full plan; when enabled, the exact UPN must be typed (case-sensitive). |
| Worker re-validation | Re-checks config, Graph connection, inventory, scopes, domain, names, IDs, password, seats, groups, manager, cap and typed confirmation before any write. |
| Collision re-check | Queries `GET /users` for exact UPN/mailNickname immediately before creation and again before resuming after a failed step on retry. |
| Session creation cap | Blocked in the plan and worker when `maxCreatesPerSession` is reached; live count is shown in the footer. |
| Partial failure | Manager/license/group/verification failures after creation produce `CreatedWithWarnings`; the user is not deleted. |
| Reset gate | After a live creation the create button is disabled and reads `User created` until **Start next user** clears the form. |
| Retry after failure | After a failed live creation, the username check is cleared and re-scheduled so any new collision is detected before a retry. |
| Closing the window | Blocked while an operation or search is running. |

---

## Outputs, Logging and Privacy

### Session Log

`<LogDirectory>\M365Onboarding_yyyyMMdd_HHmmss.log` starts with a header containing tool name/version, start time, operator/session details and the log path. Lines are pipe-delimited with local time, severity, category and message, for example:

```text
2026-12-25 09:15:04.123 [INFO  ] [Onboarding] Starting DRYRUN for John Doe <jdoe@contoso.com> (run ...).
```

Typical events: session start/stop, module availability, configuration load/warnings, required scopes, Graph connect/disconnect, permissions and directory roles, tenant inventory counts, username checks and collisions, plan validation, each creation step, license/group results, verification, summary path, and exit confirmation.

### JSON Run Summary

When `logging.writeJsonSummary` is true, each run writes `OnboardingRun_<timestamp>_<localpart>_<runid>.json` with:

- `Tool`, `ToolVersion`, `RunId`, `StartedAt`, `CompletedAt`
- `Outcome` (`DryRun`, `Created`, `CreatedWithWarnings`, `Failed`) and `Mode` (`DryRun` or `Live`)
- `Operator` and `TenantId`
- `Request` - the validated request including resolved name, UPN, mail nickname, job title, department, usage location, office, company, address, preferred language, selected licenses (key, display name, SKU part number) and groups (key, object ID, display name), account flags and `PasswordMode` (`Generated` or `Custom`). It never contains `Password` or `CustomPassword`.
- `CreatedUser` (ID, UPN, display name when created), `Steps` (key, title, status, message, duration), `Errors`, `Warnings`, `LogFile`.

### Privacy Notes

- Logs and summaries contain operator UPN, tenant ID, new user details, requested access and Graph run IDs - treat the `Logs` folder as internal/confidential data and exclude it from source control (the `.gitignore` does this).
- Passwords are never written to disk by the tool.
- The settings file contains only `Version`, `ConfigPath`, `LogDirectory` and `UpdatedUtc`.

---

## Automated Tests

The `tests/` folder contains a Pester 5+ suite. Each test file dot-sources `tests/Common.ps1`, which parses `M365-Onboarding-GUI.ps1` and loads its function definitions via the PowerShell AST without executing the GUI. `Invoke-OnboardCreate` tests replace `Invoke-MgGraphRequest` with an in-memory fake and isolate logs/summaries in the Pester `TestDrive`.

| Test file | Coverage |
|-----------|----------|
| `tests/Config.Tests.ps1` | Sample config validation and normalization, missing sections, malformed JSON, inert-data handling, schema version, default domain insertion, duplicate keys/SKUs, unknown references, group GUID validation, token/pattern validation, disabled formats, usage location codes/duplicates, numeric ranges, requirement/catalog consistency, defaults references, and file loading (missing file, invalid JSON, raw JSON/timestamp). |
| `tests/Username.Tests.ps1` | Name token normalization (diacritics, transliteration, punctuation, empty), candidate ordering and suffix behavior, explicit format override, invalid/unknown formats, deduplication, length limiting and separator trimming, candidate cap, and `Test-OnboardUsername` with reserved names, tenant collisions, failure when all candidates are taken and request keys. |
| `tests/Password.Tests.ps1` | Generator length handling, all four classes, ambiguous character exclusion, uniqueness, minimum floor and 64-character cap, default policy compliance, and policy length/class validation including custom minimums. |
| `tests/Plan.Tests.ps1` | Ready dry-run and live plans, plan text rendering, usage-location/language/company derivation, manager step, custom password, missing config, and every blocking/warning category (connection, inventory, scopes, username freshness/failure, domains, department/location/job title, seats, unknown license/group, dynamic/unresolved groups, manager state, password rules, session cap, names) plus warning-only cases. |
| `tests/Create.Tests.ps1` | Worker dry run (no Graph writes, resolved request, JSON summary, no password in outputs), config-derived fields overriding client text, collision before execution, department/location/job title/usage/domain/UPN/reserved-name/password/license/group/seat/connection/scope validation, summary toggle, and live creation: full Graph payload, post-create success, partial failures (license, verification), create failure, typed UPN confirmation cases, session cap, confirmation disabled, and custom password mode - with no password in logs, results or summaries. |

Run with PowerShell 7 and Pester 5 or later:

```powershell
Install-Module Pester -Scope CurrentUser -MinimumVersion 5.0
Invoke-Pester -Path .\tests -Output Detailed
```

> Windows PowerShell 5.1 ships with Pester 3.4, which cannot run this Pester 5+ suite. Use PowerShell 7 (`pwsh`) for tests. The application itself supports both Windows PowerShell 5.1 and PowerShell 7+.

### Verification Performed for 1.0.0

- PowerShell parser: 0 syntax errors; script is ASCII-only (`M365-Onboarding-GUI.ps1` and all test files).
- Pester 6.3.0 on PowerShell 7: **94 passed, 0 failed**.
- `-CheckConfig` passes on the sample configuration under both `pwsh` and `powershell.exe`.
- `-ValidateOnly` passes under both `pwsh` and `powershell.exe` (named WPF controls bound, worker functions injected, sample candidates generated, Graph module detected).
- GUI smoke test under both `pwsh -STA` and `powershell.exe -STA`: window opens with no stderr output, closes cleanly with exit code 0 and writes the expected session log line.
- PSScriptAnalyzer: no errors (remaining style warnings are intentional, such as approved-verb naming for internal UI helpers and empty catch blocks in WPF event handlers).
- Live tenant flows: **not executed** against a real tenant in this release validation; creation, manager/license/group assignment, verification and partial-failure paths are verified through the mocked-Graph tests. Perform a dry run and then a test-user live creation in a non-production tenant before helpdesk rollout.

---

## Troubleshooting

| Symptom | Resolution |
|---------|------------|
| `Microsoft.Graph.Authentication` not installed | `Install-Module Microsoft.Graph.Authentication -Scope CurrentUser`, then restart the tool. |
| WPF/STA error | Launch with `-STA` (for example `pwsh -STA -File .\M365-Onboarding-GUI.ps1`). Automatic relaunch requires launching from a `.ps1` file. |
| Missing scope after editing the config | The config now requires a license or group scope that the current session did not request. Select **Disconnect**, then **Connect** again. |
| License not found or disabled | Confirm the license `skuPartNumber` matches `/subscribedSkus` and the subscription capability status is `Enabled`. Only enabled subscriptions count toward seats. |
| Not enough seats | The plan shows available seats (enabled minus consumed) versus needed. Free seats or remove the license from the plan. |
| Group cannot be resolved | Ensure `displayName` matches exactly one group in the tenant or set the group `id` (GUID). Dynamic membership groups cannot be assigned manually. Synced groups may reject cloud membership changes - add the member on-premises instead. |
| Username unavailable | The tool tried all enabled formats and suffix rounds. Adjust `username.formats`, `collision.maxAttempts` or `collision.suffixStart`, or add names to `username.reserved`. If the max candidate cap (80) is reached, reduce the number of enabled formats or attempts. |
| Config reload fails | The previous valid configuration remains active and the errors are shown/logged. Fix the JSON and run `-CheckConfig` before reloading. |
| Custom password rejected | Use 8-256 characters with at least 3 of uppercase, lowercase, digit, symbol, and make sure both fields match. |
| Live creation blocked after success | Select **Start next user** to reset the form and release the reset gate. |
| Partial success reported | The user exists but one or more post-create steps failed. Complete the failed step in Microsoft 365 (for example assign the license or add the group) and record it in the ticket - do not delete and recreate unless policy requires it. |

---

## Versioning & Release Policy

This project follows [Semantic Versioning](https://semver.org/spec/v2.0.0.html) (`MAJOR.MINOR.PATCH`). The version is kept in sync across:

- `VERSION`
- `CHANGELOG.md`
- `$script:ToolVersion` in `M365-Onboarding-GUI.ps1`
- The WPF header badge
- JSON run summary `ToolVersion` and log header

| Version | Date | Summary |
|---------|------|---------|
| `1.0.0` | `2026-12-25` | Initial release: config-driven WPF onboarding tool, dynamic least-privilege Graph scopes, dry-run and typed-confirmation live flow, secure temporary passwords, audit log and JSON summaries, sample config, JSON Schema, and 94-test Pester suite. |
