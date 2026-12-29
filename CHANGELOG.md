# Changelog

All notable changes to **Microsoft 365 User Onboarding GUI** will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [1.2.2] - 2026-12-29

### Fixed
- **License inventory failed to load from Microsoft Graph:** the `/subscribedSkus` query requested `enabled`, which is not a property on `microsoft.graph.subscribedSku` (`Parsing OData Select and Expand failed: Could not find a property named 'enabled' on type 'microsoft.graph.subscribedSku'`). Each SKU's enabled seat count is nested in `prepaidUnits.enabled`, so the query now selects only valid properties. This restores tenant-derived assignable licenses and allows the post-connect department defaults to be selected, fixing the remaining "Select at least one license" validation block.
- **License validation now explains inventory failures:** when no license is selected, the plan validation message appends the reason assignable licenses are unavailable (not connected, inventory query failed, or the tenant has no assignable licenses) instead of only saying "Select at least one license".

### Added
- Connection regression coverage for the `/subscribedSkus` OData property list (the fake Graph layer rejects invalid properties such as `enabled`) and for the license validation diagnostics. Pester suite: **245 passed, 0 failed**.

## [1.2.1] - 2026-12-29

### Fixed
- **Verified domains failed to load from Microsoft Graph:** the tenant inventory query requested the invalid OData properties `name` and `status` on `/domains` (`Parsing OData Select and Expand failed: Could not find a property named 'name' on type 'microsoft.graph.domain'`). The query now selects only valid domain properties and reads each domain name from the `id` property (with a `name` fallback for older fixtures), so verified domains, the default domain and domain validation in the plan work again.
- **Department default licenses were not selected after connecting to Microsoft Graph:** license assignability cannot be evaluated before tenant seat data is loaded, so defaults applied at startup were skipped and the plan showed "Select at least one license" until the operator ticked them manually. On a successful connection, the current department's now-assignable default licenses are selected automatically (only when no licenses are already selected) and the plan is refreshed.

### Added
- Connection regression test covering the `/domains` OData property list, domain/default-domain loading from `id`, tenant SKU loading and tenant-derived assignable licenses, plus `Get-OnboardDomainName` unit tests. Pester suite: **244 passed, 0 failed**.

## [1.2.0] - 2026-12-28

### Added
- **Tenant-derived license catalog (no hard-coded licenses):** after connecting, `Get-OnboardAvailableLicenses` builds the assignable license list from the tenant's `/subscribedSkus` (enabled, applicable to users and carrying a SKU id). The `licenses` block in `onboarding.config.json` is now an optional friendly mapping: matched entries keep their key, display name and `disabledPlans`, extra assignable tenant SKUs appear with the lower-case `skuPartNumber` as key (with `-2`, `-3`, ... on collisions), and configured entries that are missing, disabled or not user-applicable are shown as not assignable with the reason. Departments can preselect by SKU part number via `licenseSkuPartNumbers`. License assignment scope `LicenseAssignment.ReadWrite.All` is always requested under the provisioning profile.
- **Prominent GitHub link:** a **GitHub repository** button in the header opens `https://github.com/ChrisMunnPS/m365-onboarding` (in addition to the existing Help card link).
- **Temporary Access Pass (TAP):** `options.temporaryAccessPass` (`enabled` default `true`, `defaultLifetimeMinutes` 10-480 default 60, `defaultOneTimeUse` default `true`). Ticking **Use a Temporary Access Pass instead of a password** creates the user without a password and issues a TAP after creation (lifetime validated 10-480 minutes). The pass value is shown once in the result and never logged, summarised or saved. Requests `UserAuthenticationMethod.ReadWrite.All` only when enabled.
- **Lifecycle and start-date attributes:** `options.lifecycle` (`enabled` default `true`). The New User tab gains optional **Employee ID**, **Employee type**, **Hire date**, **Leave date**, **Mobile phone**, **Other email addresses** and **Show in global address list** fields. Dates accept yyyy-MM-dd or ISO 8601 and are normalized to UTC; attributes are written with a PATCH after creation, with `User-LifeCycleInfo.ReadWrite.All` requested only when enabled. A failed write is a resumable post-create step.
- **Copy access from a colleague:** `options.copyAccess` (`enabled` default `true`, `excludeGroupKeys` default `[]`). Entering a colleague's UPN resolves their group memberships and direct licenses at run time (also during dry run) and merges them with the configured selections: only configured groups and catalog licenses are copied, hidden group-assigned licenses are skipped, and excluded, dynamic, role-assignable (`isAssignableToRole`) or on-premises-synced groups are skipped with warnings. Disabled service plans on the source user are preserved.
- **CSV bulk onboarding:** **Import CSV** loads a file with one row per user (see `onboarding-template.csv`); **Run CSV** processes rows sequentially through the same validation, username generation, confirmation and creation pipeline (dry run or live). Per-row outcomes are logged and summarised in a results dialog; the session creation limit stops remaining rows with a `NotProcessed` outcome. Secrets are never included in the summary.
- **Retry with exponential backoff and resume failed steps:** every Microsoft Graph request goes through `Invoke-OnboardGraphRequest`, which retries transient failures (HTTP 408, 425, 429, 5xx and throttling/transient error codes) with exponential backoff, honours `Retry-After`, and is configured by `options.retry` (`maxAttempts` 1-10 default 4, `baseDelayMs` 0-60000 default 500, `maxDelayMs` 0-300000 default 30000). **Resume failed steps** re-runs only the failed manager, license, group, lifecycle, TAP or verification steps of the last created user without creating a new account or password; a new Temporary Access Pass is issued only when the failed TAP step itself is resumed and is shown once.
- **Approval and ticket hand-off:** optional **Ticket / approval reference** field, `options.approval.requireTicket` (enforced in the plan and worker) and `options.approval.webhook` (`enabled`, `url`, `timeoutSeconds`, `blockOnFailure`, `includePlan`) posting `onboarding.requested` before creation and `onboarding.completed` / `onboarding.created_with_warnings` / `onboarding.failed` afterwards. **Export plan** saves the current plan as a text file for approval. Webhook URLs are never logged and payloads never include passwords or TAP values.
- **Graph request hardening:** new `Resolve-OnboardGraphUri` normalizes every request URI to an absolute versioned Graph URL (`/v1.0` or `/beta`), fixing the "Invalid version" error reported with Microsoft.Graph.Authentication 2.4x when a bare path was passed.
- **Schema, sample config and CSV template:** `onboarding-config.schema.json` documents the optional `licenses` mapping, `licenseSkuPartNumbers` and all new `options` blocks; the sample config includes them; `onboarding-template.csv` is the starting point for CSV bulk onboarding.
- **Tests:** Pester suite expanded with tests for tenant-derived catalogs, feature-scope toggles, URI normalization, retry/backoff, TAP, lifecycle attributes, copy access, resume, webhooks, CSV conversion/batch and the new plan/result text.

### Changed
- **Provisioning scopes:** `User.Read`, `User.ReadWrite.All`, `Directory.Read.All` and `LicenseAssignment.ReadWrite.All` are always requested under `provisioning`; `GroupMember.ReadWrite.All` only when groups are configured; `UserAuthenticationMethod.ReadWrite.All` when TAP is enabled; `User-LifeCycleInfo.ReadWrite.All` when lifecycle is enabled. The read-only profile is unchanged.
- **Operation readiness:** the scope map has seven operations (create user, assign manager, assign licenses, add group membership, create Temporary Access Pass, write lifecycle attributes, verify account).
- **License list in the UI:** built from the tenant-derived catalog once connected; entries that are not assignable are shown disabled with the reason. Reloading the configuration keeps only selections that are still assignable.
- **Worker functions:** post-create steps are factored into reusable helpers (`Invoke-OnboardPostCreateSteps` and per-step functions) shared by `Invoke-OnboardCreate` and `Invoke-OnboardResume`; results now carry `ResumedFromRunId` and `ResumedStepKeys`.
- **Result summary text:** resume results use resume-specific headlines and show the new Temporary Access Pass value once when the TAP step was resumed; JSON run summaries add `TemporaryAccessPassIssued` and resume fields, and never contain the TAP value.
- **Worker runspace:** `Initialize-OnboardWorker` now injects the new helper functions so the background worker and resume/CSV batch actions can use them.

### Fixed
- **"Invalid version" Microsoft Graph error:** all Graph requests now include the required `/v1.0` (or `/beta`) path segment and absolute `https://graph.microsoft.com` host regardless of how the caller supplied the URI.
- Transient Graph throttling and service errors no longer fail a step immediately; they are retried with backoff and `Retry-After` support before reporting a failure.
- License catalog validation no longer rejects an empty `licenses` array when `requirements.requireLicense` is true, because assignable licenses are discovered from the tenant at connect time.

## [1.1.0] - 2026-12-26

### Added
- **Regional, operator-named log files:** the session log is now `<username>_onboarding_<dateformat>_<time>.log` using the current culture's short date (separators removed) and `HHmm` time - for example `jdoe_onboarding_25122026_0231.log` in en-GB - with `_2`, `_3`, ... suffixes on collision and a sanitised username fallback. `.gitignore` now ignores `*_onboarding_*.log`.
- **Changeable log folder:** **Change log folder** in the footer picker switches to a new folder, opens a fresh timestamped log file there, and remembers the choice in settings; **Open logs** opens the current folder. `-LogDirectory` still overrides.
- **Company logo:** optional `organization.logoPath` (`.jpg`, `.jpeg`, `.png`, `.gif`; relative paths resolved against the configuration folder), a header logo slot and a **Logo** card with **Choose...** / **Clear**. The chosen logo is remembered in settings and takes precedence over the configured logo.
- **Memorable temporary passwords:** `password.style` (`memorable` default, or `random`), `password.wordCount` (3-8, default 4) and `password.separator` (`,` `-` `.`, default `-`). Memorable passwords combine capitalised dictionary words with a separator and trailing digit(s) (for example `Amber-River-Copper-Meadow7`), still meeting the 8-character and 3-of-4 class policy. The GUI adds **Password style** and **Separator** selectors that regenerate the password on change.
- **Permission profiles:** `options.permissionProfile` - `provisioning` (default, unchanged scopes) or `readonly` (`User.Read`, `User.Read.All`, `Group.Read.All`, `Organization.Read.All`), with all write operations blocked in the plan, readiness panel and worker.
- **Per-operation permission readiness:** each workflow operation (create user, assign manager, assign licences, add group membership, verify account) is mapped to the delegated scopes it needs; the permissions card explains exactly which operation is blocked, which scope or profile caused it and how to remediate.
- **Advisory Entra ID role detection:** on connect the tool inspects direct role assignments, group-based roles, PIM eligible and activated roles, administrative-unit scoped assignments, role-assignable groups and custom roles. Sections the operator cannot manage (Global Administrator, User Administrator, License Administrator, Groups Administrator, custom roles) are greyed out with explanatory notes; inconclusive detection leaves controls enabled and Graph remains the source of truth.
- **Partial-success detail:** step labels now distinguish `User created successfully`, `Manager assignment failed`, `License assignment failed`, `Group membership failed` and `Verification failed`; failures show the Microsoft Graph error code and a deterministic remediation hint (never tokens or passwords) in results, logs and JSON summaries.
- **Contractor handling:** `options.contractor.enabled` (default `true`), `excludeGroupKeys` (for example `["all-staff"]`) and `extraGroupKeys`. Ticking **Contractor** removes excluded groups, adds extra groups and is re-applied after department defaults; the worker applies the same rules before creating the user and records `Contractor` in the request and summary.
- **Hide group-assigned licences:** `options.hideGroupAssignedLicenses` (default `false`) hides licences whose SKU is already assigned through tenant groups from the UI list, plan and worker request, with an explanatory warning.
- **Help & Permissions links:** an **About and links** card with GitHub repository (`https://github.com/ChrisMunnPS/m365-onboarding`), portfolio (`https://chrismunnps.github.io/`) and LinkedIn (`https://www.linkedin.com/in/chrismunn/`) buttons opened in the default browser.
- **JSON Schema and sample config** updated for `organization.logoPath`, `password.style`, `password.wordCount`, `password.separator` and the full `options` block.
- **Tests:** expanded Pester suite (158 tests) - new `tests/Features.Tests.ps1` plus additions to `Config.Tests.ps1`, `Password.Tests.ps1` and `Create.Tests.ps1` covering all v1.1.0 features. `-CheckConfig` output now includes `Options` and `Password` summary lines.
- Settings file now also stores an optional `LogoPath` (still no secrets); saving settings without a logo value preserves the remembered logo path.

### Changed
- **Compact New User layout:** default window 1520x1000 (minimum 1280x860), three-column main tab with no outer scrolling so every user option is visible; plan preview is compact with **Review plan** for the full view; permissions readiness has a fixed-height panel.
- **Activity log collapsed by default:** **Show log** / **Hide log** toggles the live log panel; the audit file is unchanged.
- **Password generation** now defaults to the memorable style via `New-OnboardConfiguredPassword`; the existing random generator remains available as `New-OnboardPassword` and through `password.style = "random"`.
- **Plan, result and log text** include permission profile, contractor mode, hidden group-assigned licences, per-operation blocking reasons, Graph error codes and remediation hints.
- **Role detection internals:** `Get-OnboardOperatorCapabilities` now classifies only active roles as granting capabilities; PIM-eligible roles are reported as needing activation and no-role evidence remains inconclusive and advisory.

### Fixed
- Corrected the **Copy** and **Regenerate** password button widths/padding so captions no longer clip.
- `Get-OnboardJsonArrayProperty` preserves single-element JSON arrays (such as `["all-staff"]`) during configuration validation instead of unrolling them.
- Role detection no longer treats PIM-eligible (not activated) roles as active capabilities.

## [1.0.0] - 2026-12-25

### Added
- Initial release of `M365-Onboarding-GUI.ps1` (PowerShell 5.1 & 7+ compatible, WPF STA UI with a background worker runspace, shared synchronized state and queued audit logging).
- **Configuration-driven onboarding** from `onboarding.config.json` (schema `1.0`): organization, allowed domains, usage locations, office locations, departments and job titles, license catalog, group catalog, defaults, requirements, password policy, safety limits and logging. The configuration is parsed strictly as JSON data and is never executed as PowerShell.
- **Automatic form filling**: display name, username/UPN and mail nickname, usage location, office, company, postal address, business phone, preferred language, default job title, default licenses and default groups are derived from the first/last name and the selected department and location. Managers are selected through live Microsoft Graph search by display name, UPN or email.
- **Priority-ordered username generation** from configurable patterns (`{first}`, `{last}`, `{f}`, `{l}`), with diacritic stripping, common Latin transliterations, lowercase normalization, separator cleanup, length limiting and numeric suffix collision handling (`collision.suffixStart`, `collision.maxAttempts`). Base candidates for every enabled format are tried first, followed by numbered suffixes. Reserved local parts are skipped and collisions are checked against both `userPrincipalName` and `mailNickname` in Entra ID. An explicit format override skips Auto mode.
- **Least-privilege delegated Microsoft Graph permissions** computed from the active configuration: `User.Read`, `User.ReadWrite.All` and `Directory.Read.All` always; `LicenseAssignment.ReadWrite.All` only when a license catalog is configured; `GroupMember.ReadWrite.All` only when a group catalog is configured.
- **Tenant inventory cache** loaded on connect: verified domains, subscribed SKUs (enabled seat counts minus consumed seats), organization details and configured groups (resolved by object ID when provided, otherwise by unique exact display name, with dynamic, on-premises-synced and name-mismatch warnings).
- **Live validation and execution plan**: blocking errors and warnings for missing connection/scopes/inventory, username check freshness, domain allow-list and verified-domain checks, name/job title length limits, required fields, seat availability, license/group catalog references, unresolved or dynamic groups, manager state and guest warnings, password policy, and the per-session creation limit.
- **Dry-run and live creation workflow**:
  - Dry run is the default (`safety.dryRunDefault`) and performs validation plus a read-only collision re-check only.
  - Live creation requires a confirmation dialog and, when `safety.requireTypedConfirmation` is true, the exact UPN typed by the operator.
  - The worker re-validates the entire request, including department/location-derived fields, against the configuration and tenant cache, and re-checks the exact UPN/mail nickname immediately before creating anything.
  - Creates the Entra ID user, assigns the manager, assigns licenses (including configured disabled plans), adds group memberships, then verifies the created account.
  - Partial post-create failures are reported as `CreatedWithWarnings` and never trigger automatic deletion.
  - A per-session live creation cap (`safety.maxCreatesPerSession`) is enforced in the UI plan and again in the worker.
  - After successful creation, a reset gate blocks further creation until **Start next user** is selected.
- **Temporary password handling**: cryptographically secure generator (rejection sampling over `RandomNumberGenerator`) producing 8-64 characters with all four character classes and no ambiguous characters (`O`, `0`, `I`, `l`, `1`). Custom passwords are validated as 8-256 characters with at least 3 of 4 classes and must be confirmed. Passwords are never written to logs, JSON summaries, settings or configuration. Clipboard copy auto-clears after 60 seconds, and secrets are cleared on reset or exit.
- **Audit outputs**: timestamped session log `M365Onboarding_yyyyMMdd_HHmmss.log` and optional per-run JSON summary `OnboardingRun_<timestamp>_<user>_<run>.json` containing the validated request (never the password), steps, errors, warnings, operator and tenant IDs.
- **Non-sensitive settings persistence** in `%APPDATA%\M365Onboarding\settings.json` (configuration path and log folder only).
- **CLI switches**: `-ConfigPath`, `-LogDirectory`, `-CheckConfig` (validate configuration and exit with code 0/1) and `-ValidateOnly` (verify XAML, named controls, configuration and worker runspace function injection without showing the window). Automatic `-STA` relaunch preserves the caller's execution policy.
- **Sample Contoso configuration** (`onboarding.config.json`), **JSON Schema** for editors (`onboarding-config.schema.json`), and **Pester 5+ test suite** under `tests/` covering configuration validation, username generation and availability logic, password policy and generation, plan validation, and mocked-Graph dry-run/live creation flows.
