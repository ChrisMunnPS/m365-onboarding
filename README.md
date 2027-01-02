# Microsoft 365 User Onboarding GUI

![Version](https://img.shields.io/badge/version-1.6.0-0078D4?style=flat-square)
![PowerShell](https://img.shields.io/badge/PowerShell-5.1%20%7C%207%2B-5391FE?style=flat-square&logo=powershell&logoColor=white)
![Platform](https://img.shields.io/badge/platform-Windows%20(WPF)-0F2942?style=flat-square&logo=windows&logoColor=white)
![Posture](https://img.shields.io/badge/posture-Dry--Run%20Default%20%7C%20Least%20Privilege-0E7A0D?style=flat-square)
![Microsoft Graph](https://img.shields.io/badge/Microsoft%20Graph-v1.0-0078D4?style=flat-square&logo=microsoft&logoColor=white)

**Version:** `1.6.0` &nbsp;|&nbsp; **Release Date:** `2027-01-02` &nbsp;|&nbsp; **Platform:** Windows PowerShell 5.1 &amp; PowerShell 7+ (WPF) &nbsp;|&nbsp; **Posture:** Dry-Run by Default / Least-Privilege Write

---

## Executive Summary

Onboarding a new starter should take a minute, follow the same rules every time, and leave a clean audit trail. **Microsoft 365 User Onboarding GUI** (`M365-Onboarding-GUI.ps1`) is a single-file PowerShell + WPF desktop tool that turns an admin-maintained JSON configuration into a guided, validated and auditable new-user provisioning workflow against Microsoft Entra ID and Microsoft 365.

The operator enters the new starter's first and last name, confirms the department and location, optionally picks a manager, reviews the execution plan and clicks **Run dry run** (default) or **Create user**. Everything else - display name, username candidates and UPN, mail nickname, job title, usage location, office, company, postal address, preferred language, default licenses and default groups - is filled in from the configuration and checked live against the tenant before anything is written.

For returning staff (for example interns returning from a summer break whose account was disabled or stripped of access), the **Restore** tab exports a read-only JSON permission snapshot of an existing user and later imports it - or imports the onboarding run JSON saved when the user was created - to restore that user's previous account-enabled state, direct licenses (including disabled plans), direct group memberships and manager. Restore is dry-run by default, requires the exact target UPN for live changes, never removes existing access, and skips dynamic, synced and role-assignable groups with warnings.

An optional companion script, `setup.ps1`, provides a WPF configuration editor for `onboarding.config.json` with tabbed forms, JSON preview and validation through `M365-Onboarding-GUI.ps1 -CheckConfig` before changes are saved.

### Business Value & Outcomes

- **Consistent onboarding, every time:** Departments and locations in the config define the exact title list, license bundle and group memberships, so the helpdesk does not need to remember per-team rules.
- **Safe by construction:** Dry run is the default. Live creation needs an explicit confirmation dialog and, when configured, the exact UPN typed by the operator. The worker re-validates the request and re-checks identity collisions immediately before creating anything.
- **Tenant-derived licenses:** assignable licences are read from the connected tenant's `subscribedSkus` instead of a hard-coded list. `onboarding.config.json` optionally supplies friendly keys, names and `disabledPlans`; extra assignable tenant SKUs appear automatically and departments can preselect by SKU part number.
- **Least privilege with clear readiness:** Delegated Microsoft Graph scopes are computed from the configuration and permission profile. License assignment is always requested for provisioning; group membership, Temporary Access Pass and lifecycle attribute scopes are requested only when the related feature is enabled or configured. A read-only profile requests only `User.Read`, `User.Read.All`, `Group.Read.All` and `Organization.Read.All`. The GUI shows per-operation readiness so the operator can see exactly which step (create user, licence assignment, group membership, manager assignment, Temporary Access Pass, lifecycle attributes or verification) is blocked and why.
- **Tier 1 onboarding features:** CSV bulk onboarding (one row per new starter, processed sequentially), Temporary Access Pass instead of a password, lifecycle and start-date attributes, copy access from a colleague, optional approval ticket and webhook hand-off, exportable plan text, automatic retry with exponential backoff and `Retry-After`, and **Resume failed steps** that re-runs only failed post-create steps. A prominent **GitHub repository** button is available in the header, and plan review, creation and restore result/summary dialogs include a **Copy** button beside **OK**.
- **Comfortable on any screen:** the main window opens at 1520x1280 and fits the available screen work area (lowering its minimum size when needed); the **New User** and **Restore** tabs scroll vertically so lower cards such as **Lifecycle and start-date attributes** and **Copy access and approval** stay reachable on smaller displays. The optional **WPF configuration editor** (`setup.ps1`) edits `onboarding.config.json` section by section, validates candidate JSON with `-CheckConfig` and saves atomically.
- **Advisory role detection:** On connect the tool inspects direct directory roles, group-based roles, PIM eligible vs active roles, administrative-unit scoped assignments, role-assignable groups and custom roles, then greys out the sections the operator cannot use. Detection is advisory only - Microsoft Graph server-side authorisation remains the source of truth.
- **No secrets leaked:** Temporary passwords use a cryptographic random generator - memorable word-based passwords by default (for example `Amber-River-Copper-Meadow7`) or classic random four-class passwords when configured. Values are never written to logs, JSON summaries, settings or configuration, and are cleared from the clipboard after 60 seconds, on reset and on exit.
- **Restore returning users:** Export a permission snapshot for an existing user (read-only) to `<LogDirectory>\<yyyy>\<MMMM>\<username>_permissions_<culture date>_<HHmm>.json`, or reuse the onboarding run JSON saved beside the creation log (`<username>_onboarding_<culture date>_<HHmm>.json`), validate and preview the imported file, and restore it in dry-run (default) or live mode with the typed UPN confirmation. A creation JSON is accepted only when its `Outcome` is `Created` or `CreatedWithWarnings`; its recorded request supplies the account-enabled state, direct licenses with disabled plans, groups and manager. Restore re-enables the account when the source showed it enabled, assigns missing direct licenses, updates disabled plans when they differ, adds missing direct groups (re-checking each group live because a creation JSON has no safety flags) and sets a different manager. It never removes licenses or group memberships, skips dynamic, synced and role-assignable groups with warnings, and continues past individual failures so a partial restore is reported as `RestoredWithWarnings`.
- **Audit-ready:** Every run writes into a culture-independent year and English month-name folder (`<LogDirectory>\<yyyy>\<MMMM>`, for example `Logs\2026\December`). The session log uses the operator's username; each create, resume or restore run writes a per-user log and JSON summary sharing the base name `<target username>_onboarding_<culture date>_<HHmm>` (for example `jdoe_onboarding_25122026_0231.log` and `.json` in en-GB, `jdoe_onboarding_12252026_0231` in en-US). The culture date keeps the Windows regional short-date field order with separators removed and always pads day and month to two digits (`dd`/`MM`, four-digit `yyyy`), so 5 December 2026 is `12052026` in en-US and `05122026` in en-GB instead of a short 7-digit value. The JSON summary contains the validated request, steps, errors and warnings - without the password. The log folder can be changed from the footer and is remembered.
- **Partial-success clarity:** User creation, manager assignment, licence assignment, group membership and verification are reported as distinct steps with the Microsoft Graph error code and a remediation hint when a step fails. The created account is never deleted automatically.
- **Tested offline:** A Pester 5+ suite exercises configuration validation (including single-item and empty array shapes), username generation and collision handling, password policy, memorable and configured passwords, plan validation, permission profiles and per-operation readiness, role detection, contractor groups, hidden group-assigned licences, tenant-derived license catalogs, URI normalization and retry/backoff, Temporary Access Pass, lifecycle attributes, copy access, resume, webhooks, CSV bulk conversion, Graph error extraction, complete dry-run and live creation flows, culture-dated year/month-name artifact naming and `dd`/`MM` date padding, permission snapshot export/validation, onboarding run JSON validation, restore planning, dry-run and live permission restore (from snapshots and creation JSON) against a mocked Microsoft Graph layer, and the `setup.ps1` configuration editor's XAML load, JSON round-trip, default filling and atomic file writer.

### At-a-Glance Capabilities

| Capability | Business Impact |
|------------|-----------------|
| Config-driven departments, locations and job titles | One source of truth for onboarding standards |
| Priority-ordered username formats with suffix collisions | Predictable UPNs (`jdoe`, `john.doe`, `johnd`, `jdoe1`, ...) |
| Live Entra ID availability check (UPN + mailNickname) | No duplicate identities or failed creates |
| Seat availability and group resolution checks | Problems surface before the user exists |
| Manager search by display name, UPN or email | Correct reporting line without leaving the tool |
| Dry-run mode and typed UPN confirmation | Safe operator experience for high-impact writes |
| Partial-failure reporting with Graph error codes and remediation, without auto-delete | No surprising destructive cleanup; operators know exactly what failed and how to fix it |
| Per-operation permission readiness and advisory role detection | Sections the operator cannot use are greyed out; blocked steps are named before execution |
| Permission profiles (`provisioning` / `readonly`) | Run the tool with the least scopes needed for the task |
| Memorable word-based passwords (default) or random four-class passwords | Passwords users can actually type, still policy-compliant |
| Contractor mode and hidden group-assigned licences | Correct group membership and licence selection for contractors |
| Configurable company logo (jpg, png, gif) | Branded onboarding screen |
| Culture-dated year/month-name artifact folders and changeable log folder | Easy-to-find audit files under `<yyyy>\<MMMM>\` (for example `2026\December`) named `<username>_onboarding_<culture date>_<HHmm>.log` with matching `.json` summary; day and month are two digits (`dd`/`MM`) |
| WPF configuration editor (`setup.ps1`) | Tabbed form editing of `onboarding.config.json` with JSON preview, `-CheckConfig` validation and atomic save |
| Copy button on plan, result and summary dialogs | One click copies the complete dialog text beside **OK** without selecting text manually |
| Resizable window and scrollable New User/Restore tabs | Fits the available screen work area; lower cards remain reachable on smaller displays |
| Permission snapshot export and restore (Restore tab) | Returning staff regain their previous account state, licenses, groups and manager with a dry-run preview and typed UPN confirmation |
| Restore from onboarding run JSON | The JSON summary saved when a user was created can be imported directly into the Restore tab as an alternative to a permission snapshot |
| Permission snapshot JSON export | Read-only `<username>_permissions_<culture date>_<HHmm>.json` backup for returning interns and seasonal staff |
| Tenant-derived licence catalog | Works with whatever licences the connected tenant actually has, with no hard-coded catalog to maintain |
| Temporary Access Pass (TAP) | Passwordless onboarding with a one-time pass shown once and never saved |
| Lifecycle and start-date attributes | Employee ID, type, hire/leave dates, mobile, other emails and address-list visibility written after creation |
| Copy access from a colleague | Reuses a colleague's configured group memberships and direct licences at run time |
| CSV bulk onboarding | Onboard many starters from `onboarding-template.csv` with per-row results |
| Retry with backoff and Resume failed steps | Handles throttling/transient Graph errors and re-runs only the failed follow-up steps |
| Approval ticket, plan export and webhook hand-off | Fits change-control and approval workflows without exposing secrets |
| Prominent GitHub repository link | One click to the project page from the header and Help tab |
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
| `setup.ps1` | Optional WPF configuration editor for `onboarding.config.json`: tabbed forms for organization, username, locations, licenses, groups, departments and options, live tenant licence inventory (Total/Assigned/Available, exhausted-pool flags, catalog checkboxes), searchable country pickers that fill the matching language, checkbox department defaults, auto-sized buttons, unique placeholder ids for added list entries, removal confirmations with reference details, single-default usage location enforcement, unsaved-change prompts and a visible saved/unsaved indicator, copy-enabled validation dialogs that open the affected tab, automatic timestamped `.bak` backups, JSON preview, `-CheckConfig` validation and atomic save. |
| `onboarding.config.json` | Sample Contoso configuration - replace the organization, domains, locations, departments, licenses and groups with your own tenant values. The `licenses` block is an optional friendly mapping; assignable licenses are derived from the connected tenant. |
| `onboarding-config.schema.json` | JSON Schema (draft-07) for editor autocomplete and inline validation. The application validates the config itself and does not require the schema file at runtime. |
| `onboarding-template.csv` | Column template for **Import CSV** bulk onboarding (one row per user; unused columns may be blank). |
| `tests/` | Pester 5+ test suite (9 test files; `Common.ps1` loads production functions from the application script via the PowerShell AST; no GUI is shown). |
| `VERSION` | Authoritative semantic version (`1.6.0`). |
| `CHANGELOG.md` | Release history in Keep a Changelog format. |
| `.gitignore` | Keeps generated logs, JSON run summaries, exports, local overrides and secrets out of source control. |

Generated at runtime (not in source control):

| Output | Location |
|--------|----------|
| Session log | `<LogDirectory>\<yyyy>\<MMMM>\<operator>_onboarding_<culture date>_<HHmm>.log` (default `<script folder>\Logs`; UK example `Logs\2026\December\cmunn_onboarding_30122026_0109.log`) |
| Per-run log | `<LogDirectory>\<yyyy>\<MMMM>\<target username>_onboarding_<culture date>_<HHmm>.log` for each create, resume and restore run (UK example `Logs\2026\December\jdoe_onboarding_29122026_0125.log`) |
| JSON run summary | `<LogDirectory>\<yyyy>\<MMMM>\<target username>_onboarding_<culture date>_<HHmm>.json` sharing the per-run log base name (when `logging.writeJsonSummary` is true) |
| Permission snapshot export | `<LogDirectory>\<yyyy>\<MMMM>\<username>_permissions_<culture date>_<HHmm>.json` (exports are user-selectable, defaulting to this name) |
| UI preferences | `%APPDATA%\M365Onboarding\settings.json` (configuration path, log folder and optional logo path only) |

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
- **Least-privilege scopes computed from config and profile.** Under the default `provisioning` profile, `User.Read`, `User.ReadWrite.All`, `Directory.Read.All` and `LicenseAssignment.ReadWrite.All` are always requested (assignable licences are discovered from the tenant); `GroupMember.ReadWrite.All` is requested only when the group catalog is non-empty, `UserAuthenticationMethod.ReadWrite.All` only when `options.temporaryAccessPass.enabled` is true, and `User-LifeCycleInfo.ReadWrite.All` only when `options.lifecycle.enabled` is true. Under `readonly`, only `User.Read`, `User.Read.All`, `Group.Read.All` and `Organization.Read.All` are requested and every write operation is blocked. If the config later adds groups or toggles TAP/lifecycle, the tool warns that a Disconnect/Connect is required to request the new scopes. Permission restore validates the session against the computed scopes and also requires `GroupMember.ReadWrite.All` when the imported snapshot or onboarding creation JSON contains restorable direct groups, even if the configuration lists no groups; a missing scope is blocked before any Graph call with guidance to add groups under `groups` in `onboarding.config.json` and reconnect.
- **Permission snapshots and creation run JSON are validated data.** Imported JSON is limited to 5 MB, must be a single JSON object and is strictly validated before any tenant lookup. A permissions snapshot needs a `User` object with a valid user identity (`userPrincipalName` or `mailNickname`), `Licenses`/`Groups` arrays and a `Manager` object or null. An onboarding run summary (recognised by its `Request` object with no top-level `User`) is accepted only when its `Outcome` is `Created` or `CreatedWithWarnings`; dry-run, failed and incomplete run files are rejected. Its identity comes from `CreatedUser` with a fallback to `Request`, and `Request.Licenses`, `Request.Groups`, `Request.Manager` and `Request.AccountEnabled` are validated with the same rules as a snapshot. The file is never executed and its contents are only used to build the restore plan. Imported files are previewed before running, and dry run is the default.
- **Restore never removes access.** The restore plan can only enable a disabled account (when the source shows it enabled), assign missing direct licenses, update disabled plans when they differ, add missing direct groups and set a different manager. It never removes licenses or group memberships, warns when the source has no manager, and warns and skips dynamic, on-premises-synced and role-assignable groups. A creation JSON does not store group safety flags, so every group from it is re-checked live before membership is added. Item failures do not stop later steps, and the final outcome is `Restored`, `RestoredWithWarnings`, `DryRun` or `Failed`.
- **Per-operation readiness.** Each workflow operation (create user, assign manager, assign licence, add group membership, create Temporary Access Pass, write lifecycle attributes, verify account) is mapped to the delegated scopes it needs. The GUI shows whether each operation is allowed, which scope or profile blocks it and how to remediate, and the plan adds blocking errors only for operations the plan actually uses.
- **Tenant-derived licences.** The licence list is built from the tenant's `subscribedSkus` after connect. Only enabled subscriptions with a SKU id that apply to users (or have no `AppliesTo` restriction) are assignable; config entries that are missing, disabled or not user-applicable are shown disabled with the reason.
- **Secrets in new features.** Temporary Access Pass values are returned only on the run result object, shown once in the result dialog, and excluded from logs, JSON summaries and webhook payloads. Webhook URLs are never logged. Copy access only reads the colleague's memberships and licences and skips hidden, excluded, dynamic, role-assignable and on-premises-synced groups with warnings.
- **Resilient Microsoft Graph calls.** Every Graph request goes through `Invoke-OnboardGraphRequest`, which normalizes the URI to an absolute versioned URL (`https://graph.microsoft.com/v1.0/...` or `/beta/...`) and retries transient failures (HTTP 408, 425, 429, 5xx and throttling/transient error codes) with exponential backoff, honouring `Retry-After` and the `options.retry` limits.
- **Role detection is advisory.** On connect the tool reads active directory roles (direct and PIM-activated), PIM-eligible roles, group-based and role-assignable group assignments, administrative-unit scoped assignments and custom administrative roles. Sections the operator cannot manage according to the detected roles are greyed out with an explanation; detection never grants access and Microsoft Graph still enforces authorisation server-side. If role information cannot be read, all sections stay enabled and the result is marked inconclusive.
- **Dry run by default.** `safety.dryRunDefault` controls the initial state of the dry-run checkbox and the worker enforces the request's `DryRun` flag. A dry run performs validation and a read-only collision check (`GET /users`) and makes no Graph writes. The Restore tab's dry-run checkbox is checked by default and a restore dry run only reads the target user's current state; it returns `DryRun` with a warning that no changes were made.
- **Explicit confirmation for live writes.** Live creation opens a confirmation dialog showing the plan; live restore opens a confirmation dialog describing the changes. When `safety.requireTypedConfirmation` is true, the operator must type the exact UPN (case-sensitive) before the request is sent; the worker also requires the typed target UPN for live restore.
- **Defense in depth in the worker.** Before creating anything, the worker re-validates the request against the loaded configuration and tenant cache: Graph connection, tenant inventory, required scopes, domain allow-list and verified domains, name and job title lengths, department/location IDs and their derived values (never trusting client-supplied text for office, company or language), reserved names, password policy, license/group keys, seat availability, dynamic/group resolution state, manager presence when required, session cap, typed confirmation, and a fresh exact UPN/mailNickname collision query.
- **No automatic cleanup.** If a step fails after the user was created (manager, license, group membership or verification), the run is reported as `CreatedWithWarnings` with distinct step labels (`User created successfully`, `Manager assignment failed`, `License assignment failed`, `Group membership failed`, `Verification failed`), the Microsoft Graph error code and a remediation hint, and the account is **never deleted automatically**.
- **Contractor mode.** When the operator ticks **Contractor**, groups listed in `options.contractor.excludeGroupKeys` (for example `all-staff`) are removed from the selection and groups in `options.contractor.extraGroupKeys` are added; department defaults are re-applied with the contractor rules. `options.hideGroupAssignedLicenses` hides licences that are already assigned through group membership so only direct assignments are shown and requested.
- **Reset gate between users.** After a live creation (`Created` or `CreatedWithWarnings`), the plan is blocked and the create button reads `User created` until the operator selects **Start next user**. After a failed live creation, the username check is cleared and re-run so collisions created in the meantime are detected.
- **Passwords are secrets.** Memorable passwords combine CSPRNG-selected dictionary words with separators (`-`, `,` or `.`), an uppercase letter and at least one digit; random passwords use `System.Security.Cryptography.RandomNumberGenerator` with rejection sampling, all four character classes and no ambiguous characters (`O`, `0`, `I`, `l`, `1`). Passwords are never written to logs, JSON summaries, settings or configuration. Copying to the clipboard starts a 60-second auto-clear timer that only clears the clipboard if it still contains the copied value. Passwords are cleared on **Start next user** and when the window closes.
- **No credential or token storage.** `%APPDATA%\M365Onboarding\settings.json` stores only the last configuration path, log folder and optional logo path.
- **Graph error details without secrets.** Error reporting extracts the Graph error code and HTTP status from error details and maps them to deterministic remediation text; only the Graph message and code are shown, never access tokens or passwords.
- **Execution policy respected.** The STA relaunch does not pass `-ExecutionPolicy Bypass`; the caller's policy is preserved.
- **Input hardening.** Domain names, id patterns, GUIDs, ISO two-letter usage location codes, integer ranges, and JSON object/array shapes are validated. Duplicate license SKUs, duplicate keys, unknown department references and impossible requirement/catalog combinations are rejected.
- **Safe logging.** The Graph query used for the exact identity check escapes single quotes. The log and summary writers are best-effort and report write failures as warnings rather than crashing a successful run.

---

## Permissions (Least Privilege)

### Permission Profiles

`options.permissionProfile` selects how much the tool requests and allows:

| Profile | Scopes Requested | Behaviour |
|---------|------------------|-----------|
| `provisioning` (default) | `User.Read`, `User.ReadWrite.All`, `Directory.Read.All`, `LicenseAssignment.ReadWrite.All`, plus `GroupMember.ReadWrite.All` when `groups` is non-empty, `UserAuthenticationMethod.ReadWrite.All` when `options.temporaryAccessPass.enabled` is true and `User-LifeCycleInfo.ReadWrite.All` when `options.lifecycle.enabled` is true | Full dry-run and live creation workflow, including TAP, lifecycle attributes, copy access and CSV bulk onboarding. |
| `readonly` | `User.Read`, `User.Read.All`, `Group.Read.All`, `Organization.Read.All` | Runs plan validation, username checks and dry runs only; every write operation is blocked in the plan, in the permission readiness panel and in the worker before any Graph call. |

### Delegated Microsoft Graph Scopes (provisioning profile)

| Scope | When Requested | Purpose |
|-------|----------------|---------|
| `User.Read` | Always | Identify the signed-in operator. |
| `User.ReadWrite.All` | Always | Create the user, set profile fields and manager, verify the account, and check for existing identities. |
| `Directory.Read.All` | Always | Read verified domains, organization details, subscribed SKUs, configured groups and directory role assignments. |
| `LicenseAssignment.ReadWrite.All` | Always (provisioning) | Assign tenant-derived licence bundles (and copy licences) to the new user. |
| `GroupMember.ReadWrite.All` | When `groups` is non-empty; permission restore also requires it when the imported snapshot or onboarding creation JSON contains restorable direct groups | Add the new user to the configured security/Microsoft 365 groups; add missing direct group memberships during restore. |
| `UserAuthenticationMethod.ReadWrite.All` | Only when `options.temporaryAccessPass.enabled` is true (default) | Create a Temporary Access Pass for the new user. |
| `User-LifeCycleInfo.ReadWrite.All` | Only when `options.lifecycle.enabled` is true (default) | Write employee lifecycle and start-date attributes (employee ID/type, hire/leave dates, etc.). |

> **Note:** `GroupMember.ReadWrite.All` is the exact delegated scope name requested by the tool for adding group members. Permission export is read-only and does not require write scopes; permission restore requires the `provisioning` profile (the `readonly` profile blocks it before any Graph call).

### Per-Operation Permission Readiness

Each operation is mapped to the scopes it needs, and the permissions card in the **New User** tab lists the result for all seven operations:

| Operation | Scopes Needed (provisioning) | Blocked When |
|-----------|------------------------------|--------------|
| Create user account | `User.ReadWrite.All` (plus `User.Read.All` under `readonly`) | Not connected, missing scope, or `readonly` profile. |
| Assign manager | `User.ReadWrite.All` | Not connected, missing scope, or `readonly` profile. |
| Assign licenses | `LicenseAssignment.ReadWrite.All` | Not connected, missing scope, or `readonly` profile. |
| Add group memberships | `GroupMember.ReadWrite.All` (only when `groups` is non-empty) | Not connected, missing scope, or `readonly` profile. No scope is needed when no groups are configured. |
| Create Temporary Access Pass | `UserAuthenticationMethod.ReadWrite.All` (only when TAP is enabled) | Not connected, missing scope, or `readonly` profile. |
| Write lifecycle attributes | `User.ReadWrite.All` plus `User-LifeCycleInfo.ReadWrite.All` (when lifecycle is enabled) | Not connected, missing scope, or `readonly` profile. |
| Verify created account | `User.ReadWrite.All` (plus `User.Read.All` under `readonly`) | Not connected, missing scope, or `readonly` profile. |

The readiness panel explains exactly which operation is blocked (for example *Assign licenses - missing required delegated scope(s): LicenseAssignment.ReadWrite.All*) and what to do: select **Disconnect**, then **Connect** again so the new scopes are requested, or change `options.permissionProfile` to `"provisioning"` in the configuration. In the plan preview, read-only blocking errors are only added for operations the current plan actually uses.

### Entra ID Directory Roles (Advisory Detection)

The signed-in operator also needs suitable Entra ID directory role assignments in the target tenant - for example:

- **Global Administrator** - all capabilities.
- **User Administrator** - create users, set profile attributes and manager.
- **License Administrator** - assign licenses.
- **Groups Administrator** - add group members.
- Custom roles with equivalent permissions may also work.

On connect the tool collects evidence from active directory role assignments (including PIM-activated roles), PIM-eligible roles, roles assigned through role-assignable groups, administrative-unit scoped assignments and custom administrative roles. Capabilities are then derived per section:

| Detected Evidence | User / profile / manager sections | License section | Group section |
|-------------------|----------------------------------|-----------------|---------------|
| Global Administrator active | Enabled | Enabled | Enabled |
| User Administrator active | Enabled | Greyed out | Greyed out |
| License Administrator active | Greyed out | Enabled | Greyed out |
| Groups Administrator active | Greyed out | Greyed out | Enabled |
| Only PIM-eligible roles (not activated) | Greyed out with a note to activate the role in PIM | Greyed out | Greyed out |
| Custom directory role present | Enabled, result marked inconclusive | Enabled | Enabled |
| No role information / not connected | Enabled, result marked inconclusive | Enabled | Enabled |
| `readonly` permission profile | Greyed out | Greyed out | Greyed out |

Detected roles are shown in **Help & Permissions**. Detection is **advisory only** - it never grants access, it explains why a section is greyed out, and Microsoft Graph still enforces authorisation server-side. Administrative-unit scoping and role-assignable group membership are reported as notes because their effect depends on the target objects.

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

- Displays tool name, version, a **GitHub repository** button that opens `https://github.com/ChrisMunnPS/m365-onboarding` in the default browser, and an optional company logo (from the saved logo path, or `organization.logoPath` resolved relative to the configuration file). Supported formats: `.jpg`, `.jpeg`, `.png` and `.gif`.
- Operator/tenant line, and the configuration and Graph status cards.
- **Tenant ID (optional)** input, **Reload config** button, and **Connect** / **Disconnect** button.
- A configuration card shows a short criteria summary (organization, domains, counts, safety settings, permission profile, required scopes) and the loaded configuration path. **Reload config** re-reads the file; an invalid reload keeps the previous valid configuration active and logs the errors.
- **Logo** card: **Choose...** picks a jpg/png/gif file and remembers it; **Clear** removes it. The remembered logo takes precedence over the configured logo.
- **Window size:** the window opens at 1520x1280 and is fitted to the available screen work area at startup (up to 1520x1280, with the minimum size lowered when the work area is smaller). Resize or maximize it at any time.

### New User Tab (scrollable single form, resizable window)

All options are on one three-column form inside a vertical scroll viewer. On displays shorter than the form, scroll the **New User** tab (mouse wheel or scrollbar) to reach the lower cards such as **Lifecycle and start-date attributes (optional)** and **Copy access and approval**; the window itself also starts as tall as the screen work area allows.

1. **Name and username** - enter first and last name. The display name is auto-generated as `First Last` (editable). The username panel previews the candidate and checks availability in Entra ID automatically after a short debounce. **Username format** offers `Auto` (all enabled formats in priority order, then numeric suffixes) or a specific configured format. **Domain** lists `organization.allowedDomains`.
2. **Role and location** - select **Department** and **Location**. Selecting a department seeds the job title list (editable, with suggestions), usage location, default licenses (by `licenseKeys` and `licenseSkuPartNumbers`) and default groups. Selecting a location fills usage location, office, company, preferred language and address. The location's usage location is used automatically when no explicit usage location is chosen.
3. **Manager** - type two or more characters and click **Search** (or wait for the debounce) to search by display name, UPN or email. Pick a result. Guests produce a warning; disabled managers block the plan. Clear the selection with **Clear**.
4. **Lifecycle and start-date attributes (optional)** - **Employee ID**, **Employee type**, **Hire date** (yyyy-MM-dd), **Leave date**, **Mobile phone**, **Other email addresses** (comma, semicolon or pipe separated, up to 20) and **Show in global address list**. The card is hidden when `options.lifecycle.enabled` is false. Values are written with a PATCH after creation.
5. **Copy access and approval** - **Copy access from colleague (UPN)** copies that colleague's configured group memberships and direct licences at run time (including during dry run); **Ticket / approval reference** records the change/approval ticket (required when `options.approval.requireTicket` is true).
6. **Licenses and groups** - licence checkboxes are derived from the connected tenant's subscribed SKUs (see [Tenant-derived licences](#licenses)), with friendly names from the optional config mapping, live seat availability, and disabled entries with a reason when a configured SKU is missing, disabled or not user-applicable. Group checkboxes show each group's resolution state (resolved, dynamic, unresolved, synced, or name mismatch). When `options.hideGroupAssignedLicenses` is true, licences already assigned through group membership are hidden from the list and explained in the plan. Tick **Contractor** to remove the groups in `options.contractor.excludeGroupKeys` (for example `All Staff`) and add the groups in `options.contractor.extraGroupKeys`; the contractor state is sent to the worker and recorded in the request and summary.
7. **Account and temporary password** - a generated password is shown in a read-only field with **Copy** and **Regenerate**. **Password style** (`Memorable` or `Random`) and **Separator** (`,` `-` `.`) regenerate the password when changed unless a custom password is selected. Enable **Use a custom temporary password** to enter/confirm one. Tick **Use a Temporary Access Pass instead of a password** to create the user without a password and issue a TAP after creation (lifetime 10-480 minutes, default 60, and **One-time use** default on); the pass value is shown once in the result. Toggles control **Require password change at first sign-in** and **Create the account enabled**.
8. **Permissions and plan** - the permissions card shows the permission profile, advisory detected roles and the seven-operation readiness list; sections the operator cannot use are greyed out. The plan card shows a compact preview with counts, blocking issues and warnings; **Review plan** opens a larger dialog with the full plan, **Export plan** saves it as a text file for approval or a ticket. **Resume failed steps** re-runs only the failed follow-up steps of the last created user.
9. **CSV bulk onboarding** - **Import CSV** loads `onboarding-template.csv`-shaped rows (required columns `FirstName` and `LastName`; other columns fall back to configuration defaults). **Run CSV** processes rows sequentially through the same validation, username generation, confirmation and worker pipeline in dry-run or live mode, showing a per-row results dialog and stopping at the session creation limit.
10. **Activity log** - collapsed by default. Use **Show log** / **Hide log** to expand the live color-coded log panel. The full audit trail is always in the log file.
11. **Footer** - **Dry run (no changes to the tenant)**, **Start next user**, **Change log folder**, **Open logs**, and **Create user** / **Run dry run** (becomes **User created** after a live creation until reset).

### Restore Tab (returning users and seasonal staff)

The **Restore** tab is placed between **New User** and **Configuration**, scrolls vertically on shorter displays and works in two phases:

1. **Export or import a permissions JSON** - enter the existing user's UPN and select **Export snapshot** to read (read-only) the user's direct licenses with disabled plans, direct group memberships with dynamic/synced/role-assignable flags, and manager, then save them as `<username>_permissions_<culture date>_<HHmm>.json` under the current year and month-name log folder (the save dialog can change the location/name). **Import JSON** loads either a previously exported permissions snapshot or the onboarding run JSON saved with a completed user creation (`<username>_onboarding_<culture date>_<HHmm>.json`), validates it (5 MB limit, single JSON object, valid user identity, safe identifiers, no duplicate licenses, strict arrays and manager object) and fills the target UPN from the source when it has one. **Clear** resets the tab and checks dry run again.
   - **Onboarding creation JSON:** the run summary saved beside the creation log is accepted directly when its `Outcome` is `Created` or `CreatedWithWarnings`; `DryRun`, `Failed` and incomplete run files are rejected with an explanation. The identity is read from `CreatedUser` (falling back to `Request`), `Request.AccountEnabled` supplies the account-enabled state (default `true`), and `Request.Licenses` with their disabled plans, `Request.Groups` and `Request.Manager` supply the rest. A creation JSON has no group safety flags, so every group is re-checked live before membership is added.
2. **Restore source preview** - a read-only preview of the imported file: tool/version, source (permissions snapshot with export time, or onboarding creation JSON with completion time, `Outcome` and run id), user and account-enabled state, direct licenses with disabled plans, direct groups with safety flags (and a note for creation JSON when groups are present) and the manager, plus any restore warnings such as unsafe groups.
3. **Restore options** - **Dry run (preview the restore only - no changes to the tenant)** is checked by default. The button reads **Restore dry run** in dry-run mode and **Restore access** in live mode. Live restore opens a confirmation dialog and, when `safety.requireTypedConfirmation` is true, requires the exact target UPN (case-sensitive). The worker re-validates the imported JSON, target UPN, configuration, Graph connection, tenant inventory, permission profile, required scopes and confirmation before any read or write.

What a restore changes (only before the live run):

- **Account enabled** - re-enables the account when the source shows it enabled and the live account is disabled. A source that shows a disabled account leaves `accountEnabled` unchanged and records a warning.
- **Licenses** - assigns direct licenses from the source (with their disabled plans) when the license is missing. Licenses already assigned are updated only when the normalized set of disabled plans differs; identical licenses are left alone. Licenses that are missing from the tenant catalog, not assignable, have no SKU id or have no free seats are skipped with warnings.
- **Groups** - adds direct group memberships that are missing, after re-checking each group live. Existing memberships not in the source are never removed. Dynamic, on-premises-synced and role-assignable (privileged) groups are skipped with warnings; groups flagged as unsafe in the snapshot are warned about before any write.
- **Manager** - sets the source manager when it differs from the current manager. A source without a manager leaves the current manager unchanged and records a warning.

The run result dialog shows the outcome (`Restored`, `RestoredWithWarnings`, `DryRun` or `Failed`), steps, warnings and errors, and links the per-user log and JSON summary. Plan review, creation/resume result dialogs, restore result dialogs and error dialogs all include a **Copy** button beside **OK**; it copies the full dialog text to the clipboard and briefly changes to **Copied** (or **Copy failed**). Item failures do not stop later steps; if every live action fails the outcome is `Failed`, while any success plus a failure or warning gives `RestoredWithWarnings`. The restore run writes its own log and JSON summary in the year and month-name folder using the target username scheme (for example `jdoe_onboarding_29122026_0125.log` and `.json`).

### Configuration and Help Tabs

- **Configuration** - read-only view of the criteria summary and raw JSON currently loaded. The hint above the cards points to `setup.ps1` (or a text editor) for editing and to **Reload config** after validating.
- **Help & Permissions** - how the workflow operates, safety controls and secrets handling, required permissions and role guidance, current session permissions, logging and `setup.ps1` guidance, and troubleshooting quick reference. The **About and links** card opens the GitHub repository (`https://github.com/ChrisMunnPS/m365-onboarding`), portfolio (`https://chrismunnps.github.io/`) and LinkedIn (`https://www.linkedin.com/in/chrismunn/`).
- **Activity Log (panel)** - live color-coded view of the same lines written to the session log (on the New User tab, collapsed by default).

### Configuration Editor (`setup.ps1`)

`setup.ps1` is a separate WPF editor for `onboarding.config.json` that ships beside the main script. It never executes configuration content and stores no credentials. Start it with either host:

```powershell
pwsh -STA -File .\setup.ps1
powershell.exe -STA -ExecutionPolicy Bypass -File .\setup.ps1
```

Use `-ConfigPath` to edit another file (the default is `onboarding.config.json` beside `setup.ps1`):

```powershell
pwsh -STA -File .\setup.ps1 -ConfigPath .\onboarding.config.json
```

- **Tabs:** **Organization and defaults** (organization, allowed domains, default department/location, requirements, password policy, safety and logging), **Username** (formats, collision limits, reserved names), **Locations** (usage locations and office/address locations), **Licenses and groups** (live tenant licence inventory, optional friendly license catalog with disabled plans, and group catalog), **Departments** (job title lists, default title/location, `licenseSkuPartNumbers`, default license checkboxes and group checkboxes), **Options** (permission profile, hidden group-assigned licences, contractor rules, copy access, Temporary Access Pass, lifecycle, retry, approval and webhook) and **JSON preview** (refresh and validate).
- **Live tenant licences:** select **Load tenant licences** to connect interactively with the read-only `Organization.Read.All` scope (no credentials are stored). The editor reads `/subscribedSkus` with paging, aggregates records by SKU part number and shows each licence with its SKU, **Total** (`prepaidUnits.enabled`), **Assigned** (`consumedUnits`), **Available** seats and status. Suspended/disabled, non-user or SKU-id-less licences are marked not assignable; pools with zero Available seats are flagged **Exhausted** in red. Checking a row adds it to the configuration `licenses` catalog with a generated key, making it selectable as a department default and available for onboarding assignment; unchecking removes it unless a department still references its key. Without a connection or when sign-in is cancelled, offline editing, validation and saving still work.
- **Searchable country pickers with language auto-fill:** default usage location, location usage location and usage-location catalog entries use editable country ComboBoxes populated from an embedded offline ISO 3166-1 alpha-2 list (249 codes, English names and a per-country default language code such as `en-GB` for `GB`). Type a country name or ISO code to filter the list; selecting or leaving the field resolves the exact code and canonical name. Selecting a country in **Default usage location** also fills **Default language** (for example `GB - United Kingdom` sets `en-GB`), and selecting a country for a location in the **Locations** tab fills that location's language field; changing the country refreshes the language, while opening a saved configuration keeps its stored language values. Existing custom two-letter codes not in the list are preserved, and a blank or unknown value is left for `-CheckConfig` to report.
- **Auto-sized buttons:** all editor buttons use `MinWidth` rather than a fixed `Width`, so labels such as **Load tenant licences** and **Apply changes to selected department** fit their text at any DPI or font scale without clipping.
- **Department defaults and checkbox pickers:** department default licences and groups are checkbox lists built from the catalogs, so one or more defaults can be checked without Ctrl-click. When tenant inventory is loaded, licence checkboxes show seat availability and flag exhausted pools. List refreshes preserve the selected default department/location and the checked department licences/groups.
- **Usage location editing:** **Add** starts a new usage location with a valid unused country (never a blank code), and choosing or typing a country in the **Country / usage location** picker updates the selected usage location and its list label immediately; **Update selected** remains available for setting the default flag. A blank code is not left behind to fail `-CheckConfig` validation.
- **Single default usage location:** checking **Default usage location** for one row clears the default flag on every other usage-location row, and the list marks the default with `(default)`. Unchecking clears that row; the list never keeps two defaults.
- **Unique placeholder list entries:** **Add** in Username formats, Locations, Licenses, Groups and Departments generates unique ids or keys (`new-format-2`, `new-location-2`, `new-license-2`, `new-group-2`, `new-department-2`) and unique names (`New location 2`, `New department 2`) so repeated adds never create duplicate entries that fail validation.
- **Removal confirmations:** removing an entry from any of the six lists asks for confirmation first and lists what references it (for example a department default location, default license, group keys used in departments or options, organization default usage location, or only-remaining-entry warnings). Cancelling leaves the configuration unchanged.
- **Unsaved-changes prompts and indicator:** the status bar shows **No unsaved changes** in green or **Unsaved changes** in amber. Closing the window, reloading, or loading another configuration while edits are pending prompts **Yes** (save), **No** (discard) or **Cancel** (return to the editor); cancelling a failed save also cancels the close or reload.
- **Organization name text is kept exact:** display name and company name text boxes have no length limit (`MaxLength="0"`), and values including apostrophes or trailing text such as `Chris Munn's Labs` are written to JSON without trimming or truncation.
- **List editing:** each catalog has add, update and remove actions; edits are kept in the in-memory JSON model and written only when you select **Save** or **Save as**.
- **Validation and saving:** **Validate** and every save write the candidate JSON to a temporary file and run `M365-Onboarding-GUI.ps1 -CheckConfig -ConfigPath <temp>` when the main script is beside `setup.ps1`. Validation results open in a dedicated dialog with **Copy** and **OK** buttons; the temporary file path and `Config OK`/`Config INVALID` header are stripped from the text. When validation errors are reported, the editor selects the tab for the first affected error (Organization and defaults, Username, Locations, Licenses and groups, Departments, Options or JSON preview), and **Save** offers **Save anyway** or **Cancel**. If the main script is absent, validation is skipped with a notice. Saves write a temporary file in the target folder and atomically replace the target (`File.Replace`) so an interrupted save does not truncate the configuration.
- **Automatic backups:** before **Save** overwrites an existing configuration file, the previous file is copied beside it as `<name>.<yyyyMMdd-HHmmss>.bak` (with `-2`, `-3`, ... if a backup for that second already exists). The status message names the backup file, and no backup is created when the target does not yet exist.
- **Preserving data:** starting from an existing file keeps unknown properties, fills missing sections from built-in defaults, and preserves empty and single-item arrays (for example one department, one location, one license or one group). If the file does not exist, the editor starts from built-in defaults and can create it on save.
- **Build validation:** `setup.ps1 -ValidateOnly -ConfigPath <file>` loads the XAML, binds every named control, loads the configuration through the editor model, serializes it back to JSON, checks the section counts and runs `-CheckConfig` on the round-trip JSON without showing a window; it never connects to Graph and exits `0` on success and `1` on failure.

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
| `logoPath` | No | Optional company logo shown in the header: `.jpg`, `.jpeg`, `.png` or `.gif` (other extensions are rejected). Relative paths are resolved against the configuration file folder; an absolute path is used as-is. A logo chosen in the UI is remembered and takes precedence. Empty by default. |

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

**Optional friendly mapping (since 1.2.0).** Assignable licences are always derived from the connected tenant's `/subscribedSkus`, so this array may be omitted or empty even when `requirements.requireLicense` is true. Entries here only add friendly keys, display names and disabled plans to matching tenant SKUs:

| Field | Required | Notes |
|-------|----------|-------|
| `key` | Yes | Unique id used by department `licenseKeys` and the UI. |
| `displayName` | Recommended | Friendly name shown in plans, logs and summaries. Defaults to the key (config entry) or the lower-case SKU part number (tenant-derived entry). |
| `skuPartNumber` | Yes | Graph `skuPartNumber` from `/subscribedSkus` (for example `SPE_E3`, `ENTERPRISEPACK`, `SPB`). Each SKU may appear only once. Matched against the tenant case-insensitively. |
| `disabledPlans` | No | Array of service plan GUIDs to disable when assigning the license. |

Tenant SKUs that are enabled, applicable to users (`AppliesTo` missing or includes `User`) and carry a SKU id are offered automatically. A tenant SKU without a config entry uses its lower-case `skuPartNumber` as the key (for example `spe_e3`; `-2`, `-3`, ... is appended on a key collision). Config entries whose SKU is missing, disabled or not applicable to users are shown disabled with the reason. `disabledPlans` on a config entry are preserved when that entry is assigned.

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
| `licenseKeys` | No | Pre-selects licenses in the UI. Keys may be config license keys or tenant-derived keys (lower-case SKU part number). Unknown keys are reported when the licenses are resolved. |
| `licenseSkuPartNumbers` | No | Pre-selects licenses by SKU part number (for example `SPE_E3`) once the tenant catalog is loaded. Works with no `licenses` catalog at all. |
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
| | `requireLicense` | `false` | Blocking error when no license is selected. Assignable licences are derived from the tenant, so an empty `licenses` catalog is allowed. |
| | `requireAtLeastOneGroup` | `false` | Blocking error when no group is selected. Cannot be true with an empty `groups` catalog. |
| `password` | `length` | `16` | Integer `12-64`. Minimum length of generated temporary passwords. |
| | `style` | `memorable` | `memorable` (dictionary words with separator, uppercase and digit) or `random` (four-class cryptographically random). |
| | `wordCount` | `4` | Integer `3-8`. Number of dictionary words in memorable passwords. |
| | `separator` | `-` | `,` (comma), `-` (dash) or `.` (dot). Used between words in memorable passwords. |
| | `requireChangeNextSignIn` | `true` | Initial state of the forced password change checkbox. |
| `safety` | `dryRunDefault` | `true` | Dry-run checkbox starts enabled. |
| | `requireTypedConfirmation` | `true` | Live creation requires the exact UPN typed in the confirmation dialog. |
| | `maxCreatesPerSession` | `20` | Integer `0-1000`. Live creations allowed per tool session; `0` means no session limit. Enforced in UI plan and worker. |
| `logging` | `writeJsonSummary` | `true` | Write `<ArtifactBasePath>.json` (same year and month-name folder and culture-dated base name as the per-run log) for every create, resume and restore attempt, including dry runs, failures and partial successes. |

### `options`

Optional. All fields have defaults when `options` is omitted.

| Field | Default | Notes |
|-------|---------|-------|
| `permissionProfile` | `provisioning` | `provisioning` (read/write workflow) or `readonly` (read-only scopes; all write operations blocked). See [Permissions](#permissions-least-privilege). |
| `hideGroupAssignedLicenses` | `false` | When `true`, licences whose SKU is already assigned through a tenant group are hidden from the licence list, plan and worker request, and a warning explains each hidden licence. |
| `contractor.enabled` | `true` | When `false`, ticking **Contractor** in the UI has no effect. |
| `contractor.excludeGroupKeys` | `[]` | Array of configured group keys removed from the selection while **Contractor** is ticked (for example `["all-staff"]`). Unknown keys are rejected. |
| `contractor.extraGroupKeys` | `[]` | Array of configured group keys added while **Contractor** is ticked (for example a `contractors` group). Unknown keys are rejected. |
| `temporaryAccessPass.enabled` | `true` | Enables the TAP option and requests `UserAuthenticationMethod.ReadWrite.All`. |
| `temporaryAccessPass.defaultLifetimeMinutes` | `60` | Integer `10-480`. Default TAP lifetime in minutes. |
| `temporaryAccessPass.defaultOneTimeUse` | `true` | Default state of the TAP one-time-use option. |
| `lifecycle.enabled` | `true` | Enables lifecycle/start-date fields and requests `User-LifeCycleInfo.ReadWrite.All`. |
| `retry.maxAttempts` | `4` | Integer `1-10`. Attempts per Graph request (including the first) for transient failures. |
| `retry.baseDelayMs` | `500` | Integer `0-60000`. Backoff base in milliseconds; doubles per retry. |
| `retry.maxDelayMs` | `30000` | Integer `0-300000`. Upper bound for computed backoff. `Retry-After` from Graph is honoured (capped at 300000 ms). |
| `copyAccess.enabled` | `true` | Enables **Copy access from colleague**. |
| `copyAccess.excludeGroupKeys` | `[]` | Group keys never copied from a colleague. Unknown keys are rejected. |
| `approval.requireTicket` | `false` | Requires a ticket/approval reference in the plan and worker. |
| `approval.webhook.enabled` | `false` | Posts `onboarding.requested` before creation and `onboarding.completed` / `onboarding.created_with_warnings` / `onboarding.failed` afterwards. |
| `approval.webhook.url` | `""` | Absolute http(s) URL. Required when the webhook is enabled. The URL is never logged. |
| `approval.webhook.timeoutSeconds` | `10` | Integer `1-60`. |
| `approval.webhook.blockOnFailure` | `false` | When `true`, a failed `onboarding.requested` pre-flight aborts creation before any user is created. |
| `approval.webhook.includePlan` | `true` | Includes the plan text in webhook payloads. Payloads never include passwords or TAP values. |

The shipped `onboarding.config.json` is a working Contoso example: it sets `requireDepartment`, `requireLocation`, `requireJobTitle`, `requireLicense` and `requireAtLeastOneGroup` to `true`, `requireManager` to `false`, `password.style` to `memorable` with `length` `16`, `wordCount` `4` and `separator` `-`, `safety.maxCreatesPerSession` to `10`, keeps `dryRunDefault` and `requireTypedConfirmation` enabled, and configures `options.contractor` to exclude `all-staff` (the department builder then drops `All Staff` while still pre-selecting the appropriate department group such as `IT Team`). It also includes all v1.2.0 `options` blocks with their defaults and keeps a 5-entry friendly `licenses` example (which is optional). Adjust the sample values, domains, catalogs and departments to match your tenant.

Example `options` block:

```json
"options": {
  "permissionProfile": "provisioning",
  "hideGroupAssignedLicenses": false,
  "contractor": {
    "enabled": true,
    "excludeGroupKeys": ["all-staff"],
    "extraGroupKeys": []
  },
  "temporaryAccessPass": {
    "enabled": true,
    "defaultLifetimeMinutes": 60,
    "defaultOneTimeUse": true
  },
  "lifecycle": { "enabled": true },
  "retry": { "maxAttempts": 4, "baseDelayMs": 500, "maxDelayMs": 30000 },
  "copyAccess": { "enabled": true, "excludeGroupKeys": [] },
  "approval": {
    "requireTicket": false,
    "webhook": {
      "enabled": false,
      "url": "",
      "timeoutSeconds": 10,
      "blockOnFailure": false,
      "includePlan": true
    }
  }
}
```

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

The **Password style** selector (or `password.style`) chooses between two generators; both always satisfy the password policy (at least 8 characters and at least 3 of uppercase, lowercase, digit and symbol).

**Memorable style (default)** - similar in spirit to a random-keygen memorable password:

- Combines `password.wordCount` (default 4, range 3-8) capitalised words drawn with a cryptographic random generator from a curated list of everyday, non-offensive dictionary words (for example `Amber`, `River`, `Copper`, `Meadow`).
- Words are joined with `password.separator` (default `-`; also `,` or `.`) and followed by one or more random digits so the result always contains uppercase, lowercase and digits. If `password.length` requires more characters, additional digits are appended up to a 256-character cap.
- Example shape: `Amber-River-Copper-Meadow7`.
- Changing the style or separator in the GUI regenerates the password immediately (unless a custom password is in use).

**Random style** (`password.style = "random"`):

- Generated with `System.Security.Cryptography.RandomNumberGenerator` using rejection sampling (no modulo bias).
- Length: `password.length` (clamped to 8-64; the validator allows 12-64); always includes at least one uppercase letter, lowercase letter, digit and symbol, then shuffled with a cryptographic random shuffle.
- Character sets exclude ambiguous characters `O`, `0`, `I`, `l`, `1`.

For both styles:

- Shown only in the read-only password field with **Copy** and **Regenerate**. **Copy** places it on the clipboard and starts a 60-second auto-clear timer. When the timer fires (and on reset or exit), the clipboard is cleared only if it still contains the exact value the tool copied, so unrelated clipboard content is not destroyed. The copied value is held in memory only until it is cleared.
- `-CheckConfig` prints the active style, length, word count and separator.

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
| Transient Graph failures | Every Graph request retries HTTP 408/425/429/5xx and throttling/transient error codes with exponential backoff (`options.retry`), honouring `Retry-After`. |
| Temporary Access Pass | When TAP is selected the user is created without a password; the pass value is shown once in the result and never logged, summarised, saved or sent to a webhook. |
| Resume failed steps | Re-runs only the failed post-create steps of the last created user; it never creates another account or password. A new Temporary Access Pass is issued only when the TAP step itself failed, and its value is shown once. |
| CSV bulk onboarding | Live runs require a confirmation dialog; each row goes through the same username check, validation, typed-confirmation (handled by the batch worker for the generated UPN) and session creation limit. |
| Restore dry run default | The Restore tab's dry-run checkbox is checked by default; dry-run restore performs read-only lookups and returns `DryRun` with a warning that no changes were made. |
| Restore live confirmation | Live restore opens a confirmation dialog; when enabled, the exact target UPN must be typed (case-sensitive). The worker blocks a live restore with a missing or wrong confirmation before any Graph call. |
| Restore profile and scopes | Restore requires the `provisioning` profile; the `readonly` profile, a disconnected session, unloaded tenant inventory or a missing required scope (including `GroupMember.ReadWrite.All` for snapshot groups) blocks before any Graph call. |
| Restore safety | Restore never deletes licenses or memberships; it skips dynamic, synced and role-assignable groups, re-checks groups live and records each skipped item as a warning. |
| Approval webhook | The `onboarding.requested` pre-flight can block creation (`blockOnFailure`). Webhook URLs are never logged and payloads exclude passwords and TAP values. |
| Closing the window | Blocked while an operation or search is running. |

---

## Outputs, Logging and Privacy

### Log Folder Layout and File Naming (v1.4.0)

All logs, JSON run summaries and default permission snapshot exports are saved under a culture-independent year and English month-name folder (the month name is the invariant English name, for example `2026\December`, regardless of Windows display language):

```text
<LogDirectory>\<yyyy>\<MMMM>\
```

File names follow the local Windows culture's short-date field order with separators removed and a 24-hour `HHmm` time. Day and month are always padded to two digits (`dd`/`MM`) and the year is four digits (`yyyy`), so en-GB and es-ES produce `ddMMyyyy`, en-US produces `MMddyyyy` and en-CA produces `yyyyMMdd`, even on single-digit days or months (5 December 2026 is `12052026` in en-US, not `1252026`):

- Starter log / session log: `<operator>_onboarding_<culture date>_<HHmm>.log` in `<LogDirectory>\<yyyy>\<MMMM>\` (written as soon as the tool starts, with a header containing tool name/version, start time, operator/session details and the log path).
- Per-user run log: every create, resume and restore run switches to its own `<target username>_onboarding_<culture date>_<HHmm>.log` in `<LogDirectory>\<yyyy>\<MMMM>\`, using the target user's username scheme (`jdoe`, `john.doe`, `doej`, ...). The operator-named session log keeps the startup/session events.
- JSON run summary: the same base name as the per-run log with `.json` (for example `jdoe_onboarding_25122026_0231.log` and `jdoe_onboarding_25122026_0231.json` in `2026\December`).
- Permission snapshot export: `<target username>_permissions_<culture date>_<HHmm>.json` in `<LogDirectory>\<yyyy>\<MMMM>\` (the save dialog can choose another location or name).

Examples for 25 December 2026 02:31 (all in `2026\December`):

| Culture | Digits | Run log | Run summary |
|---------|--------|---------|-------------|
| en-GB | `25122026` | `jdoe_onboarding_25122026_0231.log` | `jdoe_onboarding_25122026_0231.json` |
| en-US | `12252026` | `jdoe_onboarding_12252026_0231.log` | `jdoe_onboarding_12252026_0231.json` |
| es-ES | `25122026` | `jdoe_onboarding_25122026_0231.log` | `jdoe_onboarding_25122026_0231.json` |
| en-CA | `20261225` | `jdoe_onboarding_20261225_0231.log` | `jdoe_onboarding_20261225_0231.json` |

Single-digit examples for 5 December 2026 09:05 (all in `2026\December`):

| Culture | Digits | Run log |
|---------|--------|---------|
| en-GB | `05122026` | `jdoe_onboarding_05122026_0905.log` |
| en-US | `12052026` | `jdoe_onboarding_12052026_0905.log` |
| en-CA | `20261205` | `jdoe_onboarding_20261205_0905.log` |

Username tokens keep letters, digits, dots, hyphens and underscores (trimmed of leading/trailing `.`, `-`, `_`, capped at 64 characters, falling back to `user`) so schemes such as `john.doe`, `doej` and `jdoe` are preserved. When either the `.log` or the `.json` with that base name already exists, `_2`, `_3`, ... is appended before both extensions so a run's log and summary always share one base name (`ArtifactBasePath` in the run result).

Log lines are pipe-delimited with local time, severity, category and message, for example:

```text
2026-12-25 09:15:04.123 [INFO  ] [Onboarding] Starting DryRun for John Doe <jdoe@contoso.com> (run 0f3c...).
```

**Change log folder** in the footer lets the operator pick another folder; the choice is remembered in settings and a fresh culture-dated year/month-name log is started in the new folder immediately (earlier lines remain in the previous file). **Open logs** opens the current log folder in Explorer. The `-LogDirectory` parameter overrides both for that session.

Typical events: session start/stop, module availability, configuration load/warnings, required scopes, Graph connect/disconnect, permissions and directory roles, tenant inventory counts, username checks and collisions, plan validation, each creation step, license/group results, verification, restore plan and steps, summary path, and exit confirmation.

### JSON Run Summary

When `logging.writeJsonSummary` is true, each run writes `<ArtifactBasePath>.json` beside the per-run log with:

- `Tool`, `ToolVersion`, `RunId`, `StartedAt`, `CompletedAt`, `ArtifactBasePath`
- `Outcome` (`DryRun`, `Created`, `CreatedWithWarnings`, `Restored`, `RestoredWithWarnings`, `Failed`) and `Mode` (`DryRun`, `Live` or `Resume`)
- `Operator` and `TenantId`
- `Request` - for create/resume runs: the validated request including resolved name, UPN, mail nickname, job title, department, usage location, office, company, address, preferred language, selected licenses (key, display name, SKU part number, SKU id, disabled plans) and groups (key, object ID, display name) after contractor, copy-access and hidden-license resolution, `Contractor` (whether contractor rules were applied), account flags, `PasswordMode` (`Generated`, `Custom` or `TemporaryAccessPass`), `TicketReference`, `CopyAccessFromUpn`, `UseTemporaryAccessPass`/TAP lifetime/one-time settings, and lifecycle attributes (`EmployeeId`, `EmployeeType`, `EmployeeHireDate`, `EmployeeLeaveDateTime`, `MobilePhone`, `OtherMails`, `ShowInAddressList`). It never contains `Password` or `CustomPassword`. For restore runs: `Action` (`RestorePermissions`), `TargetUserPrincipalName`, `TargetDisplayName`, source metadata (`SnapshotUserPrincipalName`, `SnapshotMailNickname`, `SnapshotExportedAt`, `SnapshotTool`, `SnapshotToolVersion`, `SnapshotSource` as `PermissionsSnapshot` or `OnboardingRun`, `SnapshotOutcome` and `SnapshotRunId` for creation JSON) and the source licenses, groups and manager.
- `CreatedUser` (ID, UPN, display name when created) for create/resume runs; `TargetUser` (ID, display name, UPN, mail nickname, account-enabled state when resolved) for restore runs; `TemporaryAccessPassIssued` (boolean only - never the value), `Steps` (key, title, status, message, duration, and for failures `Label`, `ErrorCode` and `Remediation`), `Errors`, `Warnings`, `LogFile`, `SummaryPath`.
- Resume runs add `ResumedFromRunId` and `ResumedStepKeys`. CSV batch row results also carry `LogFile` and `ArtifactBasePath` (null for skipped or failed rows that never started a run).
- Restore summaries never contain secrets; the imported snapshot's raw JSON is not copied into the summary, only the validated metadata and planned items.

### Partial Success and Error Reporting

- Step labels distinguish `User created successfully`, `Manager assignment failed`, `License assignment failed`, `Group membership failed`, `Lifecycle attributes written` / `Lifecycle attribute update failed`, `Temporary Access Pass created` / `Temporary Access Pass creation failed`, `Verification failed` and `Completion webhook delivered` / `Completion webhook failed`.
- When Microsoft Graph returns an error, the tool extracts the Graph error code (for example `Authorization_RequestDenied`), the HTTP status when available, and maps it to deterministic remediation text (check the operator's Entra ID role and delegated scope, reconnect, refresh the inventory, retry later for throttling, and so on). Tokens and passwords are never included.
- The result dialog shows the failing step, Graph error code and remediation; the account is not deleted automatically. Use **Resume failed steps** to re-run only the failed follow-up steps, or fix them in Microsoft 365 and record the outcome in the ticket.

### Privacy Notes

- Logs and summaries contain operator UPN, tenant ID, new user details, requested access, restored access and Graph run IDs - treat the `Logs` folder as internal/confidential data and exclude it from source control (`.gitignore` ignores `Logs/`, `*_onboarding_*.log`, `*_onboarding_*.json`, `*_permissions_*.json`, `*.log`, residual `OnboardingRun_*.json` and `M365Onboarding_*.log`).
- Permission snapshots and onboarding run JSON files contain tenant data and PII (user identity, licenses, group names and manager). Store them in a protected location and exclude them from source control; the default log folder layout keeps snapshots under `Logs\<yyyy>\<MMMM>` (for example `Logs\2026\December`), and `.gitignore` ignores `*_permissions_*.json` and `*_onboarding_*.json`. The tool never executes file content beyond parsing JSON data.
- Passwords and Temporary Access Pass values are never written to disk by the tool. The TAP value exists only on the in-memory result object and in the result dialog text. Restore never requests, creates or reveals passwords or TAP values.
- Webhook URLs are never logged. Webhook payloads include user/request metadata and optionally the plan text, never passwords or TAP values.
- The settings file contains only `Version`, `ConfigPath`, `LogDirectory`, `LogoPath` (optional) and `UpdatedUtc`.

---

## Automated Tests

The `tests/` folder contains a Pester 5+ suite. Each test file dot-sources `tests/Common.ps1`, which parses `M365-Onboarding-GUI.ps1` and loads its function definitions via the PowerShell AST without executing the GUI. `Invoke-OnboardCreate` tests replace `Invoke-MgGraphRequest` with an in-memory fake and isolate logs/summaries in the Pester `TestDrive`.

| Test file | Coverage |
|-----------|----------|
| `tests/Config.Tests.ps1` | Sample config validation and normalization, missing sections, malformed JSON, inert-data handling, schema version, default domain insertion, duplicate keys/SKUs, unknown references, group GUID validation, token/pattern validation, disabled formats, usage location codes/duplicates, numeric ranges, requirement/catalog consistency, defaults references, single-item and empty arrays kept as arrays (one domain, format, usage location, location, license, group, department, job title or group key list without PowerShell unrolling them into scalars or null), file loading (missing file, invalid JSON, raw JSON/timestamp), and v1.1 settings: normalisation and defaults for `organization.logoPath`, `password.style/wordCount/separator`, `options.permissionProfile`, `options.hideGroupAssignedLicenses` and `options.contractor` (including invalid shapes/extensions/unknown group keys). |
| `tests/Username.Tests.ps1` | Name token normalization (diacritics, transliteration, punctuation, empty), candidate ordering and suffix behavior, explicit format override, invalid/unknown formats, deduplication, length limiting and separator trimming, candidate cap, and `Test-OnboardUsername` with reserved names, tenant collisions, failure when all candidates are taken and request keys. |
| `tests/Password.Tests.ps1` | Generator length handling, all four classes, ambiguous character exclusion, uniqueness, minimum floor and 64-character cap, default policy compliance, policy length/class validation including custom minimums, and v1.1 `New-OnboardMemorablePassword` (4 dash-separated words plus digit, comma/dot separators, word counts 3-8, length padding and 256 cap, invalid input clamping, policy compliance, uniqueness, allowed characters) plus `New-OnboardConfiguredPassword` (memorable default, configured word count/separator/length, random style, null config fallback). |
| `tests/Plan.Tests.ps1` | Ready dry-run and live plans, plan text rendering, usage-location/language/company derivation, manager step, custom password, missing config, and every blocking/warning category (connection, inventory, scopes, username freshness/failure, domains, department/location/job title, seats, unknown license/group, dynamic/unresolved groups, manager state, password rules, session cap, names) plus warning-only cases. |
| `tests/Create.Tests.ps1` | Worker dry run (no Graph writes, resolved request, JSON summary, no password in outputs), config-derived fields overriding client text, collision before execution, department/location/job title/usage/domain/UPN/reserved-name/password/license/group/seat/connection/scope validation, summary toggle, live creation (full Graph payload, post-create success, create failure, typed UPN confirmation cases, session cap, confirmation disabled, custom password mode - with no password in logs, results or summaries), v1.1 partial failures with distinct labels and Graph error code/remediation (manager, group membership, verification, license denial), readonly worker block before any Graph call, contractor group substitution in request/summary/steps, and hidden group-assigned license filtering with warnings. |
| `tests/Features.Tests.ps1` | v1.1/v1.4 features: `Get-OnboardLogPath` and `Get-OnboardRunArtifactBasePath` year and English month-name folders (`2026\December`, `2027\January`) with culture-dated names and padded two-digit day/month (en-GB `jdoe_onboarding_25122026_0231.log`, en-US/es-ES/en-CA digits, single-digit en-US `01052027`, dot and reverse username schemes, `.json` extension, `_2`/`_3` collisions on log or JSON, username sanitisation and fallback, pure no-folder-creation), `Get-OnboardPermissionSnapshotFileName`, permission profiles and scopes, per-operation scope map and readiness (disconnected, all scopes, missing scope, readonly, plan blocking errors), advisory role detection (inconclusive, readonly, Global/User/License/Groups Administrator, PIM-eligible vs active, custom roles, administrative-unit and role-assignable group notes), contractor group resolution and plan warnings, group-assigned SKU collection and hidden-license filtering in plan, logo extension and path resolution, settings persistence (non-sensitive keys only, preserved logo path, missing/corrupt files), Graph error extraction/remediation without secrets, and partial-success result text. |
| `tests/V12Features.Tests.ps1` | v1.2 features and fixes: tenant-derived license catalog and assignability rules (aggregation, disabled/non-user/id-less/missing SKUs, key collisions, missing inventory), department license defaults, new `options` validation and schema/VERSION/template checks, `Resolve-OnboardGraphUri`, retry advice and `Invoke-OnboardGraphRequest` backoff/Retry-After/max-attempts behaviour, plan and result text for TAP/lifecycle/copy access/ticket/resume, CSV list splitting and row conversion, and connection regression coverage for the `/domains` query and verified-domain loading. |
| `tests/Restore.Tests.ps1` | v1.3/v1.4 restore features: year and English month-name artifact naming (`<yyyy>\<MMMM>`) with `dd`/`MM`/`yyyy` digit padding in the culture's field order (`Get-OnboardCultureDateDigits`, `Get-OnboardFileToken`, `Get-OnboardArtifactFolder`, `Get-OnboardRunArtifactBasePath`, `Get-OnboardLogPath`, `Get-OnboardPermissionSnapshotFileName`, `Switch-OnboardRunLog`), strict snapshot parsing (`ConvertFrom-OnboardRestoreSnapshot`: valid round trip, alternate flag names, defaults, duplicate group skipping, empty/whitespace/malformed/single-element-array/oversized JSON rejection, root/User/Licenses/Groups/Manager validation errors, duplicate license rejection), onboarding creation JSON parsing (completed `Created`/`CreatedWithWarnings` mapping, `CreatedUser` fallback to `Request`, `AccountEnabled` default, `CompletedAt` fallback to `StartedAt`, rejection of `DryRun`/`Failed`/missing `Outcome`, malformed `Request`/licenses/groups/manager and duplicate/unsafe values, plan integration), `Get-OnboardRestorePlan` (enable, snapshot-disabled warning, assign/update/no-change licenses, missing/non-assignable/no-SKU-id/no-seat warnings, existing/dynamic/synced/role-assignable groups, manager none/same/different, action ordering), `Get-OnboardUserPermissionSnapshot` with a fake Graph (read-only calls, license deduplication, disabled plans, group safety flags, per-group fallback, manager missing/failure), `Invoke-OnboardUserRestore` with a fake Graph (dry run with no writes and `DryRun`, live full restore payloads and `Restored`, live restore from a creation JSON with source metadata in the summary, creation JSON live dynamic-group re-check and skip, creation JSON `DryRun` rejection before any Graph call, disabled-plan update, warning/skip cases and `RestoredWithWarnings`, partial failure continues, all-fail `Failed`, typed confirmation wrong/missing/disabled, readonly profile, missing scope, no-groups config requiring `GroupMember.ReadWrite.All`, disconnected/unloaded tenant, invalid snapshot, unknown user, artifact naming for `jdoe`/`john.doe`/`doej`, summary fields and secret-free output) and restore snapshot/summary text rendering including creation-JSON source lines. 60 tests. |
| `tests/Setup.Tests.ps1` | v1.4.0/v1.5.x/v1.6.0 `setup.ps1` editor and main-window UI checks: parseable ASCII script with all editor sections and `-CheckConfig` wiring, `-ValidateOnly` XAML load and sample-config round-trip on the current host, single-item/empty array round-trip against `-CheckConfig`, `ConvertTo-OrderedData` keeping arrays and nested objects, `Initialize-ModelDefaults` filling missing sections without replacing existing values and rejecting wrong JSON shapes, atomic `Write-SetupConfigFile` for new and existing files with no leftover temp files, scroll viewers and opening window size/fit regex checks, shared text dialog Copy button placement and clipboard handler, creation/restore result dialogs routed through the Copy-enabled dialog, the 249-entry ISO country list with language codes, code/name/partial search resolution and custom-code preservation, `/subscribedSkus` aggregation into Total/Assigned/Available rows with exhausted/non-user/disabled flags, tenant catalog add/remove/block-referenced behavior and annotated department licence options, read-only `Organization.Read.All` Graph wrapper paging, exact organization-name round-trip, searchable country ComboBoxes, country-to-language auto-fill wiring, valid unique usage-location placeholders and immediate country updates, auto-sized `MinWidth` buttons with no fixed widths, checkbox department panels, selection-preserving list refreshes, unique placeholder helpers and Add-button wiring, single-default usage location flag helper and labels, validation output sanitizing/error-warning parsing and tab mapping, removal-context details and six confirmation handlers, timestamped `.bak` backups ordered before writes, dirty tracking/status indicator and close/reload/load prompts, Copy-enabled validation dialog layout and calls, and sanitized `-ValidateOnly` failure output. 29 tests. |

Run with PowerShell 7 and Pester 5 or later:

```powershell
Install-Module Pester -Scope CurrentUser -MinimumVersion 5.0
Invoke-Pester -Path .\tests -Output Detailed
```

> Windows PowerShell 5.1 ships with Pester 3.4, which cannot run this Pester 5+ suite. Use PowerShell 7 (`pwsh`) for tests. The application itself supports both Windows PowerShell 5.1 and PowerShell 7+.

### Verification Performed for 1.6.0

- PowerShell parser: 0 syntax errors for `M365-Onboarding-GUI.ps1`, `setup.ps1` and all test scripts on both PowerShell 7.7.1 and Windows PowerShell 5.1; all scanned deliverables and tests are ASCII-only.
- Pester 6.3.0 on PowerShell 7: **341 passed, 0 failed, 0 skipped** across all 9 test files (`Config` 29, `Create` 48, `Features` 50, `Password` 22, `Plan` 28, `Restore` 60, `Setup` 29, `Username` 16, `V12Features` 59). New coverage in `Setup.Tests.ps1` checks unique list placeholders, single-default usage location enforcement, validation output sanitizing and error/warning parsing, validation-error tab mapping, removal reference details and confirmation handlers, `.bak` backup creation and save ordering, dirty tracking/prompt wiring/status indicator, the Copy-enabled validation dialog, and sanitized `-ValidateOnly` failure output.
- `-CheckConfig` and `-ValidateOnly` pass under both `pwsh` and `powershell.exe` (XAML loads, 124 named controls bind, sample configuration validates, no logs or folders are created).
- Automated `setup.ps1` UI harness under both `pwsh -STA` and `powershell.exe -STA`: repeated Add actions create unique placeholder ids/keys/names in all five lists and confirmed removals restore the counts; checking one usage-location default clears the others and marks the row `(default)`; the status indicator switches between **Unsaved changes** and **No unsaved changes**; selection changes and tenant licence UI refreshes stay clean while field edits and tenant licence checks mark dirty; reload prompts handle Cancel, Discard and Save; validation errors open the mapped Locations tab with clean Copy-ready output containing no temp path or header, Save cancel leaves the file untouched, Save anyway writes the file, and a valid config shows the valid dialog; every overwrite creates a timestamped `.bak` containing the previous content; and removal confirmations list referencing departments and can be cancelled.
- Validation dialog XAML loads with all five named controls, and the real **Copy**, **OK** and **Save anyway** button handlers were exercised in an STA host (clipboard text captured, OK returns false, Save anyway returns true).
- GUI smoke test under both `pwsh -STA` and `powershell.exe -STA`: window opens, restores the expected tabs and closes cleanly; no stderr output.
- PSScriptAnalyzer (PowerShell 7): 0 errors for `M365-Onboarding-GUI.ps1`, `setup.ps1` and changed test files; remaining warnings are the same intentional style categories as previous releases.

### Verification Performed for 1.5.2

- PowerShell parser: 0 syntax errors for `M365-Onboarding-GUI.ps1`, `setup.ps1` and all test scripts on both PowerShell 7.7.1 and Windows PowerShell 5.1; all scanned deliverables and tests are ASCII-only.
- Pester 6.3.0 on PowerShell 7: **332 passed, 0 failed, 0 skipped** across all 9 test files (`Config` 29, `Create` 48, `Features` 50, `Password` 22, `Plan` 28, `Restore` 60, `Setup` 20, `Username` 16, `V12Features` 59). New coverage in `Setup.Tests.ps1` checks newly added usage locations receive a valid unique country and that the usage-location picker applies country selections immediately.
- `-CheckConfig` and `-ValidateOnly` pass under both `pwsh` and `powershell.exe` (XAML loads, 123 named controls bind, sample configuration validates, no logs or folders are created).
- Automated `setup.ps1` UI harness under both `pwsh -STA` and `powershell.exe -STA`: clicking **Add** creates a valid unique usage location rather than a blank code, typing `France` and leaving the field auto-updates the selected row to `FR`/`France`, a second added row starts valid and unique, selecting `IT` auto-updates it to `IT`/`Italy`, removing it leaves `France` as the last row, and the saved configuration round-trips through `-CheckConfig` with no invalid usage-location code.
- GUI smoke test under both `pwsh -STA` and `powershell.exe -STA`: window opens, restores the expected tabs and closes cleanly; no stderr output.
- PSScriptAnalyzer (PowerShell 7): 0 errors for `M365-Onboarding-GUI.ps1`, `setup.ps1` and changed test files; remaining warnings are the same intentional style categories as previous releases.

### Verification Performed for 1.5.1

- PowerShell parser: 0 syntax errors for `M365-Onboarding-GUI.ps1`, `setup.ps1` and all test scripts on both PowerShell 7.7.1 and Windows PowerShell 5.1; all scanned deliverables and tests are ASCII-only.
- Pester 6.3.0 on PowerShell 7: **331 passed, 0 failed, 0 skipped** across all 9 test files (`Config` 29, `Create` 48, `Features` 50, `Password` 22, `Plan` 28, `Restore` 60, `Setup` 19, `Username` 16, `V12Features` 59). New coverage in `Setup.Tests.ps1` checks every country has a language code, `Get-CountryLanguage` maps GB/US/FR/DE/CA/JP/BR and unknown codes, the default and Locations pickers are wired to their language fields, and all 27 editor buttons use `MinWidth` with no fixed `Width`.
- `-CheckConfig` and `-ValidateOnly` pass under both `pwsh` and `powershell.exe` (XAML loads, 123 named controls bind, sample configuration validates, no logs or folders are created).
- Automated `setup.ps1` UI harness under both `pwsh -STA` and `powershell.exe -STA`: selecting `GB - United Kingdom` in **Default usage location** sets **Default language** to `en-GB`, typing `France` and leaving the field resolves to `FR - France` and sets `fr-FR`, selecting `GB` and `CA` for a location in the **Locations** tab sets `en-GB`/`en-CA`, using `DisplayMemberPath="Label"` and `SelectedValuePath="Code"` keeps the label text and two-letter code, a saved configuration's existing language is preserved on open, and the full save round-trips through `-CheckConfig`.
- GUI smoke test under both `pwsh -STA` and `powershell.exe -STA`: window opens, restores the expected tabs and closes cleanly; no stderr output.
- PSScriptAnalyzer (PowerShell 7): 0 errors for `M365-Onboarding-GUI.ps1`, `setup.ps1` and changed test files; remaining warnings are the same intentional style categories as previous releases.

### Verification Performed for 1.5.0

- PowerShell parser: 0 syntax errors for `M365-Onboarding-GUI.ps1`, `setup.ps1` and all test scripts on both PowerShell 7.7.1 and Windows PowerShell 5.1; all scanned deliverables and tests are ASCII-only.
- Pester 6.3.0 on PowerShell 7: **329 passed, 0 failed, 0 skipped** across all 9 test files (`Config` 29, `Create` 48, `Features` 50, `Password` 22, `Plan` 28, `Restore` 60, `Setup` 17, `Username` 16, `V12Features` 59). New coverage in `Setup.Tests.ps1` covers the embedded 249-country ISO list and resolution/search helpers, SKU inventory aggregation and exhausted-pool detection, tenant licence catalog add/remove with department-reference protection, read-only `Organization.Read.All` Graph wrapper paging, exact organization-name JSON round-trip, searchable country pickers, checkbox panels and selection-preserving list refreshes.
- `-CheckConfig` and `-ValidateOnly` pass under both `pwsh` and `powershell.exe` (XAML loads, all named controls bind, worker runspace injects all functions, sample configuration validates, no logs or folders are created).
- `setup.ps1 -ValidateOnly -ConfigPath <file>` passes under both `pwsh` and `powershell.exe` for the sample configuration (123 named controls bound; 7 departments, 4 locations, 4 usage locations, 5 licenses, 7 groups) and for the minimal single-item/empty-array configuration (1 of each) with the round-trip JSON accepted by `-CheckConfig`.
- Automated `setup.ps1` UI harness under both `pwsh -STA` and `powershell.exe -STA`: organization names with an apostrophe and trailing `s` (`Chris Munn's Labs`) save exactly, typed country names resolve to ISO codes and search narrows the list, default department/location survive list refreshes and edits, department default group/licence checkboxes persist multiple keys, mocked tenant inventory shows Total/Assigned/Available with exhausted flags, checking a tenant licence adds it to the catalog and department licences, unchecking a department-referenced licence is rejected, and a full save round-trips through `-CheckConfig`. The searchable editable ComboBox text-filter behaviour was also exercised on both hosts.
- GUI smoke test under both `pwsh -STA` and `powershell.exe -STA`: window opens, restores the expected tabs and closes cleanly; no stderr output.
- PSScriptAnalyzer (PowerShell 7): 0 errors for `M365-Onboarding-GUI.ps1`, `setup.ps1` and changed test files; remaining warnings are the same intentional style categories as previous releases.
- Live tenant flows: tenant licence retrieval, catalog sync and subsequent onboarding licence assignment are verified with mocked Microsoft Graph `subscribedSkus` responses in the test suite and UI harness, not against a live tenant in this validation. Before using a checked tenant licence for real starts, connect once in `setup.ps1` to confirm Total/Assigned/Available counts and run an onboarding dry run to confirm the department default licence is selected.

### Verification Performed for 1.4.0

- PowerShell parser: 0 syntax errors for `M365-Onboarding-GUI.ps1`, `setup.ps1` and all test scripts on both PowerShell 7.7.1 and Windows PowerShell 5.1; all deliverables and tests are ASCII-only.
- Pester 6.3.0 on PowerShell 7: **323 passed, 0 failed, 0 skipped** across all 9 test files (`Config` 29, `Create` 48, `Features` 50, `Password` 22, `Plan` 28, `Restore` 60, `Setup` 11, `Username` 16, `V12Features` 59). New coverage includes importing onboarding creation JSON, single-item and empty config arrays, month-name folders with `dd`/`MM` date padding, `setup.ps1` XAML/round-trip/defaults/atomic-write behavior, tab scroll viewers and window fitting, and the shared dialog Copy button.
- `-CheckConfig` and `-ValidateOnly` pass under both `pwsh` and `powershell.exe` (XAML loads, all named controls bind including the Restore tab and scroll viewers, worker runspace injects all functions, sample configuration validates, no logs or folders are created).
- `setup.ps1 -ValidateOnly -ConfigPath <file>` passes under both `pwsh` and `powershell.exe` for the sample configuration (7 departments, 4 locations, 4 usage locations, 5 licenses, 7 groups) and for a minimal single-item/empty-array configuration (1 of each) with the round-trip JSON accepted by `-CheckConfig`.
- Automated `setup.ps1` UI harness under both `pwsh -STA` and `powershell.exe -STA`: add/update a usage location, add/update a username format, edit a department to a single job title, save to an existing config through `File.Replace`, and verify the saved JSON and status message.
- GUI smoke test under both `pwsh -STA` and `powershell.exe -STA`: window opens, restores the expected tabs and closes cleanly; no stderr output.
- PSScriptAnalyzer: no errors (remaining style warnings are the same intentional categories as previous releases).
- Live tenant flows: permission export and restore (from exported snapshots and from onboarding run JSON files saved by earlier versions) are verified with mocked Microsoft Graph responses in the test suite, not against a live tenant in this validation. Before using restore on real leavers or interns, run a dry run against a test user, confirm the preview lists the expected licenses/groups/manager, then perform a live restore on a non-production account and check the generated year and month-name log folder and JSON summary.

### Verification Performed for 1.3.0

- PowerShell parser: 0 syntax errors on both PowerShell 7.7.1 and Windows PowerShell 5.1; `M365-Onboarding-GUI.ps1` and all deliverables are ASCII-only.
- Pester 6.3.0 on PowerShell 7: **299 passed, 0 failed** across all 8 test files, including the new `tests/Restore.Tests.ps1` (49 tests) covering artifact naming, snapshot validation, restore planning, read-only snapshot export, dry-run and live restore against an in-memory Graph fake, and restore summary text.
- `-CheckConfig` and `-ValidateOnly` pass under both `pwsh` and `powershell.exe` (XAML loads, all named controls bind including the Restore tab, worker runspace injects all functions, sample configuration validates, no logs or folders are created).
- GUI smoke test under both `pwsh -STA` and `powershell.exe -STA`: window opens, restores the expected tabs and closes cleanly; no stderr output.
- PSScriptAnalyzer: no errors (remaining style warnings are the same intentional categories as previous releases).
- Live tenant flows: permission export and restore are verified with mocked Microsoft Graph responses in the test suite, not against a live tenant in this validation. Before using restore on real leavers or interns, run a dry run against a test user, confirm the preview lists the expected licenses/groups/manager, then perform a live restore on a non-production account and check the generated year/month log and JSON summary.

### Verification Performed for 1.2.2

- PowerShell parser: 0 syntax errors; script and all deliverables are ASCII-only.
- Pester 6.3.0 on PowerShell 7: **245 passed, 0 failed** across all 7 test files, including connection regression tests that reject invalid `/domains` and `/subscribedSkus` OData properties.
- `-CheckConfig` and `-ValidateOnly` pass under both `pwsh` and `powershell.exe`.
- GUI smoke test under both `pwsh -STA` and `powershell.exe -STA`: window opens, closes cleanly and writes the session log; no stderr output.
- PSScriptAnalyzer: no errors (remaining style warnings are the same intentional categories as previous releases).
- Live tenant flows: the v1.2.1 logs confirmed verified domains load after the `/domains` fix, and exposed the invalid `enabled` property in the `/subscribedSkus` query. The corrected `/subscribedSkus` query and license auto-selection are verified with mocked Graph responses and the WPF smoke harness; run a dry run after connecting to confirm seat counts, then a test-user live creation in a non-production tenant before helpdesk rollout.

### Verification Performed for 1.1.0

- PowerShell parser: 0 syntax errors; script is ASCII-only (`M365-Onboarding-GUI.ps1` and all test files).
- Pester 6.3.0 on PowerShell 7: **158 passed, 0 failed**.
- `-CheckConfig` passes on the sample configuration under both `pwsh` and `powershell.exe` (including the `Options` and `Password` summary lines).
- `-ValidateOnly` passes under both `pwsh` and `powershell.exe` (named WPF controls bound, worker functions injected, sample candidates generated, Graph module detected).
- GUI smoke test under both `pwsh -STA` and `powershell.exe -STA`: window opens with no stderr output, closes cleanly with exit code 0 and writes the expected regionally named session log line (for example `cmunn_onboarding_26122026_0128.log`).
- Layout check: the New User tab renders all main user options at 1520x1000 without outer scrolling, the activity log is collapsed by default with **Show log**, and the permissions, password, contractor and logo controls are visible; the Copy and Regenerate button caption clipping found during the visual check was fixed.
- PSScriptAnalyzer: no errors (remaining style warnings are intentional, such as approved-verb naming for internal UI helpers and empty catch blocks in WPF event handlers).
- Live tenant flows: **not executed** against a real tenant in this release validation; creation, manager/license/group assignment, verification, permission profiles, hidden-license filtering and partial-failure paths are verified through the mocked-Graph tests. Perform a dry run and then a test-user live creation in a non-production tenant before helpdesk rollout, and validate the role detection against your actual role assignments (including PIM and administrative units).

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
| Config reload fails | The previous valid configuration remains active and the errors are shown/logged. Fix the JSON with `setup.ps1` or a text editor and run `-CheckConfig` before reloading. |
| Custom password rejected | Use 8-256 characters with at least 3 of uppercase, lowercase, digit, symbol, and make sure both fields match. |
| Live creation blocked after success | Select **Start next user** to reset the form and release the reset gate. |
| Partial success reported | The user exists but one or more post-create steps failed. Complete the failed step in Microsoft 365 (for example assign the license or add the group) and record it in the ticket - do not delete and recreate unless policy requires it. Use the Graph error code and remediation shown in the result. |
| A section is greyed out | Advisory role detection found no active role that grants that capability (for example User Administrator cannot assign licences). The notes in the permissions card explain which role is needed. If the operator does have the role, check PIM activation and, if detection is inconclusive (custom role or administrative-unit scope), fix the underlying Graph error shown on execution. |
| An operation shows "blocked" | Read the permission readiness line: it names the missing delegated scope or the `readonly` profile. Reconnect to request new scopes, or set `options.permissionProfile` to `"provisioning"`. |
| Licences missing from the list | `options.hideGroupAssignedLicenses` is hiding SKUs assigned through group membership. Set it to `false` to show them, or rely on group membership to deliver the licence. |
| Contractor tick does not remove All Staff | Check `options.contractor.enabled` is `true`, `all-staff` is listed in `excludeGroupKeys`, and the selected department's groups included it. The worker re-applies the same rules server-side before creating the user. |
| Logo not shown | Only `.jpg`, `.jpeg`, `.png` and `.gif` are accepted. A relative `organization.logoPath` is resolved against the configuration file folder. A logo chosen with **Choose...** is remembered and overrides the config value; use **Clear** to remove it. |
| Password is not memorable | Check `password.style` is `memorable` in the configuration and the **Password style** selector shows `Memorable`. Changing the selector regenerates the password. |
| Lower cards are cut off or a card is not visible | The **New User** and **Restore** tabs scroll vertically: use the mouse wheel or scrollbar to reach lower cards such as **Lifecycle and start-date attributes** and **Copy access and approval**. The window opens up to 1520x1280 and fits the available screen work area; resize or maximize it as needed. |
| Wrong log file name or folder | Names use the current Windows culture's short-date field order with separators removed, two-digit day/month and four-digit year (`dd`/`MM`/`yyyy`) plus `HHmm` time under `<log folder>\<yyyy>\<MMMM>` using the invariant English month name (for example `2026\December`): `<username>_onboarding_<culture date>_<HHmm>.log` and matching `.json`. Use **Change log folder** to pick the folder (remembered in settings), or pass `-LogDirectory` to override for one session. The session log uses the operator username; per-run logs and summaries use the target username. |
| Need to copy a plan, result or error summary | Every shared text dialog (plan review, creation/resume result, restore result and errors) has a **Copy** button beside **OK**. It copies the complete dialog text; the button briefly shows **Copied** or **Copy failed**. |
| `setup.ps1` will not save or validation fails | Fix the reported fields in the editor, run **Validate**, and check the message from `M365-Onboarding-GUI.ps1 -CheckConfig`. If `setup.ps1` cannot find `M365-Onboarding-GUI.ps1` beside it, validation is skipped with a notice. Saving writes via a temporary file and replaces the target atomically; ensure the target file and folder are writable. |
| Restore export says the user was not found | The export is read-only and resolves the exact UPN (`GET /users/{upn}`). Check the UPN, that you are connected to the right tenant, and that the operator has at least `User.Read.All`/`Directory.Read.All` (provisioning profile) to read the user. |
| Snapshot or JSON import rejected | A permissions snapshot must be a single JSON object under 5 MB with a `User` object carrying a valid `userPrincipalName` or `mailNickname`, `Licenses`/`Groups` arrays of objects (safe ids, licenses with `skuId` or `skuPartNumber`, no duplicate licenses) and `Manager` as an object or `null`. An onboarding run JSON is accepted only when its `Outcome` is `Created` or `CreatedWithWarnings` and its `Request` contains the same valid identity, licenses, groups and manager shapes. Use a snapshot exported by this tool or a completed creation JSON and fix the reported field. |
| Restore blocked by missing `GroupMember.ReadWrite.All` | The snapshot contains direct groups (or the config has groups) but the current Graph session did not request that scope. Add your groups under `groups` in `onboarding.config.json` if needed, select **Disconnect** then **Connect** again to consent to the new scope, and reload the config. |
| Restore skipped a group | Dynamic-membership, on-premises-synced and role-assignable (privileged) groups are skipped by design and reported as warnings. Add synced memberships on-premises and manage dynamic/privileged groups manually through the appropriate admin workflow. |
| Restore left the account disabled | Restore only re-enables an account when the snapshot shows `accountEnabled: true`. A snapshot exported while the account was already disabled leaves it disabled and records a warning; enable the account manually or re-export a snapshot from an enabled account. |
| Restore skipped a license | The license is missing from the tenant catalog, not assignable (disabled/suspended or not applicable to users), has no SKU id or has no free seats. Review the warning, buy/free seats or remove the license from the snapshot, then rerun. |
| Restore outcome is `RestoredWithWarnings` | At least one step failed or an item was skipped/warned (for example a dynamic group or missing seat). Successful steps were still applied; review the warnings/errors in the result dialog, log and JSON summary, fix the cause and rerun the restore - already-restored items are left alone. |
| Restore blocked by `readonly` profile | Set `options.permissionProfile` to `"provisioning"` in `onboarding.config.json`, reload the configuration, then Disconnect and Connect again. |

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
| `1.6.0` | `2027-01-02` | `setup.ps1` editor safeguards: unique placeholders for list adds, single-default usage location enforcement, removal confirmations with reference details, Save/Discard/Cancel prompts and a visible saved/unsaved indicator, Copy-enabled validation dialogs that strip temp paths and open the tab for the first error, and automatic timestamped `.bak` backups before overwriting a configuration. |
| `1.5.2` | `2027-01-01` | Fixed `setup.ps1` usage-location editing: **Add** now inserts a valid unused country instead of a blank code, and choosing or typing a country in the usage-location picker immediately updates the selected row, preventing the `usageLocations entry has an invalid code ''` validation failure. |
| `1.5.1` | `2027-01-01` | `setup.ps1` country pickers now set the matching language when a country is selected or typed: **Default usage location** fills **Default language** (for example `GB` sets `en-GB`) and each location's country fills its language field, while saved language values are preserved on load. All 27 editor buttons use `MinWidth` so button text never clips. |
| `1.5.0` | `2026-12-31` | `setup.ps1` gains live tenant licence inventory over read-only `Organization.Read.All` (Total/Assigned/Available seats, exhausted-pool flags, catalog checkboxes that feed department defaults and onboarding assignment), searchable offline ISO country pickers for default/location/usage-location fields, department default licence/group checkbox lists, selection-preserving list refreshes, and exact organization-name saving (for example `Chris Munn's Labs`). |
| `1.4.0` | `2026-12-30` | Restore tab can import the onboarding run JSON saved during user creation as well as exported permission snapshots; completed creation runs (`Created`/`CreatedWithWarnings`) map their recorded request and created user to the restore plan while dry-run/failed files are rejected, and creation JSON groups are re-checked live. Adds the `setup.ps1` WPF configuration editor (tabbed editing, JSON preview, `-CheckConfig` validation, atomic save, `-ValidateOnly` round-trip), a **Copy** button beside **OK** on plan/result/summary/error dialogs, a taller window fitted to the screen work area with vertical scrolling on the **New User** and **Restore** tabs so lower cards stay reachable, English month-name log folders (`<yyyy>\<MMMM>`, e.g. `2026\December`) and padded two-digit day/month culture dates (`dd`/`MM`/`yyyy`). Fixes strict array handling for single-item and empty config arrays. |
| `1.3.0` | `2026-12-30` | Restore tab: export/import a read-only JSON permission snapshot and restore a returning user's account-enabled state, direct licenses with disabled plans, direct group memberships and manager (dry-run default, typed UPN confirmation, never removes access, skips dynamic/synced/role-assignable groups), plus culture-dated year/month artifact folders and `<username>_onboarding_<culture date>_<HHmm>` log/JSON naming using the target username scheme. |
| `1.2.2` | `2026-12-29` | Fixed tenant license inventory loading: the `/subscribedSkus` query no longer requests the invalid `enabled` property (seat counts come from `prepaidUnits.enabled`), restoring tenant-derived assignable licenses and post-connect department license defaults; plan validation now explains why licenses are unavailable. |
| `1.2.1` | `2026-12-29` | Fixed tenant domain loading: the `/domains` query no longer requests invalid `name`/`status` OData properties and reads domain names from `id`; after connecting, the current department's assignable default licenses are selected automatically once tenant seat data is available. |
| `1.2.0` | `2026-12-28` | Tenant-derived license catalog (no hard-coded licenses), prominent GitHub repository button, Temporary Access Pass, lifecycle/start-date attributes, copy access from a colleague, CSV bulk onboarding, retry with exponential backoff and resume failed steps, approval ticket and optional webhook hand-off, plan export, and the `/v1.0` Graph URI normalization fix. |
| `1.1.0` | `2026-12-26` | Logging and branding options: regional log naming, changeable log folder, configurable company logo, memorable passwords, permission profiles with per-operation readiness, advisory Entra ID role detection with greyed-out sections, partial-success labels with Graph error code and remediation, contractor group handling and hidden group-assigned licences, compact no-scroll layout, About links, and 158-test Pester suite. |
| `1.0.0` | `2026-12-25` | Initial release: config-driven WPF onboarding tool, dynamic least-privilege Graph scopes, dry-run and typed-confirmation live flow, secure temporary passwords, audit log and JSON summaries, sample config, JSON Schema, and 94-test Pester suite. |
