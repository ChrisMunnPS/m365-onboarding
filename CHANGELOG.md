# Changelog

All notable changes to **Microsoft 365 User Onboarding GUI** will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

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
