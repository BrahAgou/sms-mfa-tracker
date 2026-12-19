# SMS MFA Tracker

**Sign in with your M365 admin account and track who still depends on SMS or voice for MFA before you switch them off: per subsidiary, burn-down to the switch-off date, pace needed, cutover readiness.**

One HTML page, 100% client-side, read-only. No backend, no telemetry: the data goes from Microsoft Graph straight to your browser.

**Try it with sample data:** `https://BrahAgou.github.io/sms-mfa-tracker/` → *Try with sample data*

## What you get

- **Overview**: accounts still on SMS or voice only, countdown to the switch-off date, pace needed per week, current pace, projected end date and a status (*On track*, *At risk*, *Late*). KPIs: strong-method coverage, SMS as default method, accounts without any MFA method, admins on SMS only, inactive SMS-only accounts.
- **Burn-down**: one point per scan, a target line down to zero on the switch-off date, and the current pace extended into a projection.
- **By group**: any attribute as the subsidiary key (`companyName`, UPN domain, department, country, usage location, `extensionAttribute1-15`), switchable after the scan. For each group: SMS-only users, share, change since the baseline, and a status that compares the pace since the baseline with the pace needed. Click a group to list its users and export them to brief the subsidiary.
- **Users**: every account in scope with its registered methods, default method, last sign-in, admin flag. Filters, search, CSV export.
- **Admins, PIM included**: an account counts as admin if it holds an active directory role or is eligible for one in PIM, directly or through a role-assignable group.
- **Accounts already stuck**: once the migration to the authentication methods policy is complete, accounts that sit in a group excluded from SMS (and from voice) while their only method is the phone are flagged: they cannot complete MFA today.
- **Cutover readiness**: checks read from the authentication methods policy: Microsoft Authenticator targets, registration campaign, system-preferred MFA, migration state of the legacy MFA and SSPR settings, SMS and voice still enabled (and for whom), SMS sign-in, Temporary Access Pass, FIDO2 and passkeys. Plus a suggested switch-off sequence.
- **Progress tracking**: every scan is kept as a point (last 104 per tenant). Download a JSON snapshot each week, reload several at once to rebuild the curve, pick a baseline and see who moved off SMS, who is still on it and who is new on it.
- **Exports**: users CSV, groups CSV, KPIs and history CSV, and a **PowerPoint deck** (summary, burn-down, progress by group, readiness, method), in the page language.
- English and French, light and dark themes.

## How accounts are classified

| Category | Rule |
| --- | --- |
| SMS / voice only | A phone method (`mobilePhone`, `alternateMobilePhone`, `officePhone`) and no strong method. **Blocked when SMS and voice are off.** |
| SMS by default | A strong method exists, but the preferred or default MFA method is SMS or voice and system-preferred MFA is off for the user |
| Strong method | Microsoft Authenticator (push or passwordless), software or hardware OTP, FIDO2 key, passkey, Windows Hello for Business, platform credential, external MFA |
| No MFA method | Nothing registered, or only email and security questions (SSPR only) |
| Pace | Linear trend of SMS-only accounts over the scans of the last 180 days |
| Group status | Pace since the baseline ≥ pace needed: *On track*; ≥ 75 %: *At risk*; below: *Late* |

Scope: enabled member accounts by default; guests and disabled accounts can be included. *Inactive* means no sign-in for *N* days (default 90).

## Setup (once per tenant)

1. Entra admin center → **App registrations** → **New registration**, single tenant.
2. **Authentication** → **Add a platform** → **Single-page application** → redirect URI: the exact URL where you open the page, for example `https://brahagou.github.io/sms-mfa-tracker/` (the page shows the value to copy).
3. **API permissions** → Microsoft Graph → **Delegated**: `AuditLog.Read.All`, `Directory.Read.All`, `Policy.Read.All`, `RoleEligibilitySchedule.Read.Directory` → **Grant admin consent**.
4. Open the page, enter the tenant ID, the client ID and the switch-off date, sign in.

No client secret: the page uses the authorization code flow with PKCE.

### Or with Microsoft Graph PowerShell

```powershell
# Sign in with the right to create an app registration and grant consent
Connect-MgGraph -Scopes 'Application.ReadWrite.All','DelegatedPermissionGrant.ReadWrite.All'

# Find Microsoft Graph and the ids of the four delegated permissions by name
$graph  = Get-MgServicePrincipal -Filter "appId eq '00000003-0000-0000-c000-000000000000'"
$scopes = 'AuditLog.Read.All','Directory.Read.All','Policy.Read.All','RoleEligibilitySchedule.Read.Directory'
$access = $graph.Oauth2PermissionScopes | Where-Object Value -in $scopes |
          ForEach-Object { @{ Id = $_.Id; Type = 'Scope' } }

# Create the app registration with an SPA redirect URI (change it if you host the page elsewhere)
$app = New-MgApplication -DisplayName 'SMS MFA Tracker' -SignInAudience AzureADMyOrg `
  -Spa @{ RedirectUris = @('https://brahagou.github.io/sms-mfa-tracker/') } `
  -RequiredResourceAccess @{ ResourceAppId = $graph.AppId; ResourceAccess = $access }

# Create its service principal, then grant tenant-wide admin consent for the four scopes
$sp = New-MgServicePrincipal -AppId $app.AppId
New-MgOauth2PermissionGrant -ClientId $sp.Id -ConsentType AllPrincipals -ResourceId $graph.Id `
  -Scope ($scopes -join ' ') | Out-Null

# Values to paste into the page
"Client ID: $($app.AppId)"; "Tenant ID: $((Get-MgContext).TenantId)"
```

## Requirements

- A read role: **Global Reader**, or **Reports Reader** plus **Security Reader**.
- **Entra ID P1 or P2** for the registration report (`userRegistrationDetails`) and for sign-in activity. Without sign-in activity, everything works except the inactive flag.
- Without `Policy.Read.All`, the readiness checks only use the user data.
- Without `RoleEligibilitySchedule.Read.Directory`, only admins with an active role are flagged: admins who are only eligible in PIM look like regular users.

## Under the hood

- Microsoft Graph: `v1.0/users` (attributes, `signInActivity`), `v1.0/reports/authenticationMethods/userRegistrationDetails`, `beta/policies/authenticationMethodsPolicy`, `v1.0/groups/{id}` and `/transitiveMembers` for policy targets, `v1.0/roleManagement/directory/roleEligibilityScheduleInstances` for eligible admins. Pages of 999, retry on throttling.
- The PowerPoint library (pptxgenjs 3.12.0) ships with the page in `docs/vendor/`, checked against the npm registry, and loads with Subresource Integrity: no script comes from a CDN.

## Security and data handling

| Data | Where it lives | Protection |
| --- | --- | --- |
| Access and refresh tokens | Page memory only | Never written to `localStorage` or `sessionStorage`; gone on reload or sign-out. The PKCE verifier sits in `sessionStorage` only during the redirect and is deleted right after. |
| User list (names, UPNs, methods) | Page memory only | Never stored by the page. Leaves the browser only in the CSV exports you download. |
| History and baseline | This tab (`sessionStorage`), erased when the tab closes | Counters, counts per group and object IDs of SMS-only accounts, no names. Opt-in **Remember on this device**: AES-256-GCM, key derived from your passphrase with PBKDF2-SHA256 (310,000 iterations), expires after 30 days. The passphrase is never stored. |
| Tenant ID, client ID, settings, language, theme | `localStorage` | Not secret; removed by **Erase data from this browser** |

- A Content Security Policy limits connections to `login.microsoftonline.com` and `graph.microsoft.com`, and scripts to the page itself.
- Snapshots you download are clear-text JSON with object IDs; CSV exports contain names and UPNs: handle them as personal data.
- CSV cells that start with `=`, `+`, `-` or `@` are prefixed with `'` so a crafted display name cannot run as a formula in Excel.
- Snapshots from another tenant are refused when rebuilding the history; the burn-down only uses points taken with the current scope.

## Run locally

```bash
cd docs && python -m http.server 8080
# then open http://localhost:8080/ and register http://localhost:8080/ as SPA redirect URI
```

## Host on GitHub Pages

Settings → Pages → *Deploy from a branch* → `main` / `docs`.

## Limits

- Microsoft refreshes the registration report every few hours: a user who registered Authenticator a moment ago may still show as SMS only.
- The *mobile phone* method covers both SMS and voice: the report cannot tell which one the user picks.
- Before the migration to the authentication methods policy, the legacy per-user MFA and SSPR settings are not readable through Graph: turn SMS and voice off there too.
- A user with both a phone and Authenticator can still pick SMS at sign-in as long as SMS is enabled.

## License

MIT
