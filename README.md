# Entra ID Joiner-Mover-Leaver (JML) Automation

Automates the identity lifecycle in **Microsoft Entra ID** from an HR export, the way IAM teams do it in real organisations:

| Event | What the automation does |
|---|---|
| **Joiner** | Creates the account (unique UPN, temporary password, forced change at first sign-in), sets department/job title, grants baseline + department access groups |
| **Mover** | Updates department/job title, **removes old access** and grants new access (least privilege, no privilege creep) |
| **Leaver** | Disables the account, **revokes all sign-in sessions**, removes managed group access; the account is kept for audit/retention, not deleted |

Built-in IAM controls:
- **Access drift detection**: a user holding a group their department shouldn't have gets it removed
- **Rehire protection**: HR says *Active* but the account is disabled → flagged for manual approval, never auto-enabled
- **Orphan account detection**: enabled accounts with no HR record are flagged
- **Pre-start handling**: future joiners aren't created early
- **Dry run** (`-WhatIf`) and per-action confirmation (`-Confirm`)
- **Audit trail**: every decision is written to a timestamped CSV in `logs/`
- **Idempotent**: running it twice changes nothing the second time

## Repository layout

```
config/access_mapping.json        Role-based access model: department -> groups
data/hr_employees.csv             Sample HR export (source of truth)
data/simulated_directory.seed.json  Fake directory for testing without a tenant
scripts/Invoke-JML.ps1            The JML engine
scripts/New-LabGroups.ps1         Creates the access groups in Entra ID
logs/                             Audit logs (CSV)
screenshots/                      Lab evidence
```

## Try it without Azure (simulation mode)

```powershell
.\scripts\Invoke-JML.ps1 -Simulate -WhatIf   # preview
.\scripts\Invoke-JML.ps1 -Simulate           # apply to the fake directory
```
Delete `data/simulated_directory.json` to reset the simulation.

## Run it against a real Entra ID tenant

```powershell
Install-Module Microsoft.Graph.Users, Microsoft.Graph.Groups, Microsoft.Graph.Users.Actions -Scope CurrentUser
.\scripts\New-LabGroups.ps1 -TenantId <your-tenant-id>
.\scripts\Invoke-JML.ps1 -TenantId <your-tenant-id> -Domain yourtenant.onmicrosoft.com -WhatIf
.\scripts\Invoke-JML.ps1 -TenantId <your-tenant-id> -Domain yourtenant.onmicrosoft.com
```
Graph permissions used (delegated): `User.ReadWrite.All`, `Group.ReadWrite.All`.

`-TenantId` (Entra admin center → Overview) makes sure you sign in to the right directory. Without it, an admin who uses a personal Microsoft account gets signed in to their personal account instead of the tenant, and Graph returns *"This API is not supported for MSA accounts"*.

## Lab results: NordGrid GmbH

I tested the automation in my own Entra ID tenant, set up for a fictional company, **NordGrid GmbH**.

### 1. Simulation: every scenario before touching a real tenant

Dry run against the simulated directory. Joiners, a mover, a leaver, access drift, a pre-start joiner, a rehire, an unmapped department and an orphan account are each handled correctly:

![Simulation dry run](screenshots/01-sim-dryrun-part3-summary.png)

Running it a second time changes nothing (idempotent), so it's safe to schedule daily:

![Second run, no changes](screenshots/03-sim-rerun-idempotent-part2-summary.png)

### 2. Access model created in Entra ID

`New-LabGroups.ps1` created the 9 role-based access groups:

![Groups in Entra ID](screenshots/07-entra-portal-9-groups.png)

### 3. Go-live: first run onboards everyone

The first real run created 6 employees with their department access (24 changes). Former employees and future starters were correctly skipped:

![Users created in Entra ID](screenshots/09-entra-portal-7-users.png)

### 4. Mover and leaver in production

HR moved Megan Bowen from Sales to Finance and terminated Lee Gu. Preview first, then apply:

![Mover and leaver dry run](screenshots/10-entra-mover-leaver-dryrun.png)

**Mover**: Megan lost Sales/CRM and received Finance/ERP access (no privilege creep):

![Megan's groups after the move](screenshots/13-entra-mover-megan-finance-groups.png)

**Leaver**: Lee's account is disabled, her sessions are revoked and her access is removed:

![Lee disabled](screenshots/12-entra-leaver-lee-disabled.png)

### 5. Independent evidence: Entra ID audit logs

Microsoft's own audit log confirms every action: *Disable account*, *Update StsRefreshTokenValidFrom* (session revocation), *Update user*, and *Remove/Add member to group*:

![Entra audit logs](screenshots/14-entra-audit-logs.png)

## What I'd add before using this in production

This is a lab version. In a real organisation I would also:
- run it **unattended** as an app registration with a certificate or a managed identity (not a personal admin sign-in), with least-privilege Graph permissions
- test it in a **non-production tenant** and put changes through code review and change management
- read HR data from the **HR system's API** instead of a CSV export
- **alert** the IAM team on failures and send Review items to a ticket queue
- extend offboarding: remove licenses, transfer mailbox/OneDrive to the manager, notify the manager
- support **hybrid** environments, where synced users must be changed in on-premises Active Directory

## Roadmap

- [ ] Run unattended on a schedule (Azure Automation + managed identity)
- [ ] MFA and Conditional Access baseline for all users
- [ ] Privileged Identity Management (just-in-time admin roles)
- [ ] Quarterly access reviews
- [ ] KQL queries over sign-in/audit logs to detect risky activity
