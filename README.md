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
```

## Try it without Azure (simulation mode)

```powershell
.\scripts\Invoke-JML.ps1 -Simulate -WhatIf   # preview
.\scripts\Invoke-JML.ps1 -Simulate           # apply to the fake directory
```
Delete `data/simulated_directory.json` to reset the simulation.

## Run it against a real Entra ID tenant

```powershell
Install-Module Microsoft.Graph -Scope CurrentUser
.\scripts\New-LabGroups.ps1
.\scripts\Invoke-JML.ps1 -Domain yourtenant.onmicrosoft.com -WhatIf
.\scripts\Invoke-JML.ps1 -Domain yourtenant.onmicrosoft.com
```
Graph permissions used (delegated): `User.ReadWrite.All`, `Group.ReadWrite.All`.

## Evidence

_Add screenshots here: dry-run output, the Entra users/groups after a run, Entra audit logs showing the changes._

## Roadmap

- [ ] Run unattended on a schedule (Azure Automation + managed identity)
- [ ] MFA and Conditional Access baseline for all users
- [ ] Privileged Identity Management (just-in-time admin roles)
- [ ] Quarterly access reviews
- [ ] KQL queries over sign-in/audit logs to detect risky activity
