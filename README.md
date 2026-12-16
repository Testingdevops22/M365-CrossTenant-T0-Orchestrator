# M365 Cross-Tenant Migration Orchestrator — v10.3 (T-0 Cutover Engine)

![PowerShell](https://img.shields.io/badge/PowerShell-7.1%2B-5391FE?logo=powershell&logoColor=white)
![Microsoft 365](https://img.shields.io/badge/Microsoft%20365-Exchange%20Online%20%7C%20OneDrive%20%7C%20SharePoint-0078D4?logo=microsoft&logoColor=white)
![Version](https://img.shields.io/badge/version-10.3-success)
![Default](https://img.shields.io/badge/default-DRY%20RUN-orange)

A PowerShell 7 controller that runs the **T-0 cutover day** of a Microsoft 365 cross-tenant migration end to end — Exchange Online mailbox cutover, OneDrive for Business provisioning and migration, delegations, forwarding and group clean-up — as a dependency-aware pipeline with **human approval gates**, **Teams alerts**, a **full evidence trail** and an **auto-filled runbook**.

It does not rewrite the migration logic. It orchestrates the team's eight proven child scripts, passes each one the right mapping file, runs independent steps in parallel, and stops for an operator decision wherever a step is destructive.

---

## Table of contents

- [Why it exists](#why-it-exists)
- [Key features](#key-features)
- [How a T-0 run flows](#how-a-t-0-run-flows)
- [Repository layout](#repository-layout)
- [Prerequisites](#prerequisites)
- [Quick start](#quick-start)
- [Configuration](#configuration)
- [Operator decisions during a run](#operator-decisions-during-a-run)
- [Outputs](#outputs)
- [Parameters](#parameters)
- [Child scripts](#child-scripts)
- [Safety model](#safety-model)
- [Troubleshooting](#troubleshooting)
- [Version history](#version-history)
- [Author](#author)

---

## Why it exists

On cutover day an engineer normally runs eight or more scripts by hand, in order, picking CSVs in file dialogs, watching sign-ins and MFA prompts, copying results into the runbook and posting updates to Teams. One wrong file or a skipped check can cut over a user who should have been removed.

The orchestrator turns that into one guided run:

| Manual cutover | With the orchestrator |
|---|---|
| Scripts run one after another | Independent steps run **in parallel** (DAG ready-queue) |
| CSVs picked in dialogs | Mapping files **built from the final valid-user list** and passed automatically |
| Removals decided ad hoc | **Explicit A / K / R / N choice**, list shown again, removed only after `Y` |
| Status posted by hand | **Teams card** for every step, sign-in and MFA number; email at milestones |
| Runbook filled afterwards | **Cutover Tasks sheet filled** by a background writer while the run is live |
| Evidence scattered | One workspace per batch with every input, output and log |

---

## Key features

- **DAG execution engine** — dynamic ready-queue; in-process steps run in a runspace pool, tenant steps run as async child PowerShell windows with submit-and-poll status.
- **Compatibility gate** — target PIM role activation and expiry check, then SharePoint cross-tenant compatibility. *Not compatible* stops T-0 with a high-priority alert.
- **Single sign-in lock** — one machine-wide sign-in at a time with an 8-second stagger; admin UPN pre-filled so the operator only approves MFA.
- **Teams notifications** — Workflows webhook cards for each step, sign-in and MFA number (read by OCR from periodic screenshots).
- **Final-valid-user reconciliation** — every downstream mapping file is generated from the users that actually *Completed* the EXO cutover.
- **OneDrive split** — bulk provisioning check sends not-provisioned users down the first-party path and provisioned users down the third-party path, each with its own migrate and monitor mapping.
- **Resume support** — relaunch with the same MASS number and choose *Resume*; the run continues from the last approved gate.
- **Runbook automation** — fills the Migration Factory rows of the Cutover Tasks sheet from `Templates\Runbook-Template.xlsx` without needing Excel installed.
- **Dry run by default** — scripts are discovered and fingerprinted, but a simulation runs in their place until you pass `-ExecuteScripts`.

---

## How a T-0 run flows

```mermaid
flowchart TD
    A[Start: MASS number + batch name] --> B[PIM role check]
    B --> C{SharePoint cross-tenant<br/>compatibility}
    C -- Not compatible --> X[STOP + high-priority Teams alert]
    C -- Compatible --> D[Teams card + email]
    D --> E1[Preflight checks]
    D --> E2[InProgress start]
    E1 --> F[Batch removals<br/>invalid / not found]
    E2 --> F
    F --> G{Operator: A / K / R / N}
    G --> H[Confirm final list - Y]
    H --> I[EXO cutover to 100%]
    I --> J{Cutover failures?}
    J -- Yes --> K[Approve removal from batch<br/>PAUSE until go-ahead]
    J -- No --> L
    K --> L[FINAL valid users<br/>+ Valid-User-Reconciliation.csv]
    L --> M1[EXO report]
    L --> M2[Delegations]
    L --> M3[Group removals]
    L --> M4[Post-forwarding check]
    L --> M5[ODB provisioning check]
    M5 --> N[ODB mapping]
    N --> O[Release - move - monitor]
    M1 & M2 & M3 & M4 & O --> P[Summary + runbook]
```

In text form:

1. **Compatibility** — PIM role active, then SharePoint cross-tenant compatibility must be *Compatible + GoodToProceed*.
2. **Preflight ∥ InProgress** — run in parallel once the gate passes.
3. **Batch removals** — users invalid or not found in Preflight (optional source ∥ target re-check). The operator chooses who leaves.
4. **EXO cutover to 100%.**
5. **Cutover failures** — shown with status and error; the operator approves removal, and T-0 pauses until the investigation is done.
6. **Final valid users** — only users *Completed* in the cutover. All mapping files are built from this list.
7. **Parallel tail** — EXO report ∥ delegations ∥ group removals ∥ post-forwarding ∥ ODB provisioning → ODB mapping → release → move → monitor → report.
8. **Summary + runbook.**

---

## Repository layout

```
.
├── M365-CrossTenant-Migration-Orchestrator-v10.3-T0.ps1   # Controller / DAG engine (entry point)
├── README.md
├── README-T0.txt                                          # One-page quick start for operators
├── Config/
│   └── T0-Config.sample.json                              # Copy to T0-Config.json and fill in
├── Scripts/
│   └── T0/                                                # Child scripts, adapted to take files instead of dialogs
│       ├── Preflight-Checks_Updated1.2-T0.ps1
│       ├── 1.newinprogressexo-T0.ps1
│       ├── 2.exocutover-T0.ps1
│       ├── Post_Cutover_EXO_Forwarding_Check-T0.ps1
│       ├── Provisioning_Checks-T0.ps1
│       ├── ODBMigrate-T0.ps1
│       ├── ODFB-Batch-Monitor-T0.ps1
│       └── 3.odbcutover-T0.ps1
└── Templates/
    └── Runbook-Template.xlsx                              # Cutover runbook template
```

Keep `Config`, `Scripts\T0` and `Templates` next to the controller `.ps1`.

---

## Prerequisites

| Requirement | Notes |
|---|---|
| Windows + **PowerShell 7.1 or later** | The controller has `#requires -Version 7.1` and starts every child in `pwsh`. |
| `ExchangeOnlineManagement` | EXO batch, cutover, delegation and forwarding steps. |
| `Microsoft.Online.SharePoint.PowerShell` | Cross-tenant compatibility and OneDrive steps. |
| `Microsoft.Graph.Authentication`, `Microsoft.Graph.Groups` | Group removal step. |
| Admin accounts in **source and target** tenants | With the roles the child scripts need; target PIM role activated before T-0. |
| A Teams **Workflows** webhook | Optional, for channel alerts. |
| Outlook (desktop) | Optional, for milestone emails. |

```powershell
Install-Module ExchangeOnlineManagement, Microsoft.Online.SharePoint.PowerShell, `
               Microsoft.Graph.Authentication, Microsoft.Graph.Groups -Scope CurrentUser
```

---

## Quick start

```powershell
# 1. Clone
git clone https://github.com/Testingdevops22/M365-CrossTenant-T0-Orchestrator.git
cd M365-CrossTenant-T0-Orchestrator

# 2. Create your private config
Copy-Item .\Config\T0-Config.sample.json .\Config\T0-Config.json
notepad .\Config\T0-Config.json

# 3. Dry run (default) - scripts are found and fingerprinted, a simulation runs instead
& ".\M365-CrossTenant-Migration-Orchestrator-v10.3-T0.ps1"

# 4. Live run - executes the real child scripts against the tenants
& ".\M365-CrossTenant-Migration-Orchestrator-v10.3-T0.ps1" -ExecuteScripts
```

At the prompts: enter the **MASS number**, press **Enter** to accept the batch name, then choose **T-0 menu → 1**.

> In dry-run mode every Teams card is tagged **[SIMULATION]** and no tenant command runs. Always do a dry run, then a live run on a non-production test batch, before using it in production.

---

## Configuration

`Config\T0-Config.json` (copied from the sample). Only these values are needed; everything else has a built-in default.

| Key | Purpose |
|---|---|
| `SetupComplete` | `true` = only the MASS number, batch list (if several match) and batch name are asked. |
| `WorkspaceRoot` | Where output goes. Empty = `C:\M365-T0\Workspaces`. **Keep it outside OneDrive** (sync locks and time-outs). |
| `OperatorName` | Shown on Teams cards, emails and the runbook. |
| `TargetAdminUpn` | Target-tenant admin, pre-filled at sign-in. |
| `SourceAdminUpn` | Empty = each child script keeps its own source-admin default. |
| `TeamsWebhookUrl` | Teams Workflows webhook for channel alerts. |
| `BatchUserlistFolder` | Folder holding the batch user lists. |
| `RunbookPath` | Empty = `Templates\Runbook-Template.xlsx`. |
| `GroupRemoval.Group` | Group to remove migrated users from. Empty = step skipped. |
| `OdbRequestProvisioning` | `true` = request OneDrive provisioning for users not yet provisioned. |
| `OdbMonitorEmailMode` | `Display` (open for review) or send directly. |
| `ChildScriptsSendTheirOwnEmails` | Let child scripts keep their own email behaviour. |
| `CutoverMonitorMinutes` | How long to monitor the EXO cutover. |
| `SpoCompatibilityGate` | `true` = T-0 stops unless SharePoint compatibility is *Compatible + GoodToProceed*. |
| `DelegationAutoMapping` | `true` = FullAccess delegations are added with Outlook auto-mapping. |

> **Security:** `T0-Config.json` is in `.gitignore`. The webhook URL lets anyone who has it post to your channel — never commit it.

---

## Operator decisions during a run

| Gate | Choices |
|---|---|
| **Batch removals** (after Preflight) | `A` remove all · `K` choose users to **keep** (e.g. `3, 17, 40-42`) · `R` choose users to **remove** · `N` remove nobody. The final list is shown again and removed only after `Y`. |
| **Cutover failures** | Failed users are shown with status and error; you approve their removal from the batch. |
| **Go-ahead after cutover failures** | `Y` continue · `N` stop. Relaunch with the same MASS number, choose *Resume*, and it asks again. |

---

## Outputs

Everything for a batch lands in one workspace:

```
C:\M365-T0\Workspaces\MASS###-T0-YYYYMMDD\
```

| File | Contents |
|---|---|
| `Final-Valid-Users` | Users that *Completed* the EXO cutover — the source for every mapping below. |
| `Valid-User-Reconciliation.csv` | Every raw user with `FinalState` (*FINAL VALID* / *Invalid – removed before cutover* / *Failed in cutover – removed from batch*) and `KeptByOperator`. |
| Group-Removal, Post-Forwarding, Provisioning, Proofpoint, Delegations | Mapping files for each downstream step. |
| ODB files | First-party and third-party migrate and monitor mappings. |
| `04 - Runbooks\T-0\*.xlsx` + `.CutoverTasks.csv` | Filled runbook. Close the template in Excel while T-0 runs. |
| Logs and transcripts | Per-step evidence. |

---

## Parameters

| Parameter | Default | Description |
|---|---|---|
| `-ExecuteScripts` | off | Run the real child scripts. Without it, a simulation runs. |
| `-Mode` | `T0` | `T0` starts straight in the cutover; `Full` shows the T-14 / T-10 / T-4 / T-0 menu. |
| `-ProjectRoot` | script folder | Root holding `Config`, `Scripts`, `Templates`. |
| `-T0ConfigPath` | `Config\T0-Config.json` | Alternative config file. |
| `-TeamsWebhookUrl` | from config | Override the webhook for one run. |
| `-NotificationRecipient` | built-in | Milestone email recipient. |
| `-CutoverMonitorMinutes` | `60` (1–240) | Cutover monitoring window (config value wins when set). |
| `-CutoverPollSeconds` | `60` (15–900) | Cutover status poll interval. |
| `-CutoverEmailIntervalMinutes` | `15` (1–240) | Progress email interval. |
| `-DelegationLaunchGapSeconds` | `3` (1–15) | Gap between delegation launches. |
| `-AuthStaggerSeconds` | `8` (5–30) | Gap between sign-ins under the sign-in lock. |
| `-ScreenshotIntervalSeconds` | `10` (5–120) | Screenshot interval for MFA-number OCR. |

`Full` mode also covers the earlier timelines: **T-14** (Batch Creation → Preflight → Preload), **T-10** and **T-4** (InProgress).

---

## Child scripts

The controller finds scripts **by name anywhere under the project folder**; an adapted `-T0` copy wins over an original.

| Step | Script | Match keyword |
|---|---|---|
| Preflight checks | `Preflight-Checks_Updated1.2-T0.ps1` | `preflight` |
| Start InProgress sync | `1.newinprogressexo-T0.ps1` | `inprogress` |
| EXO cutover | `2.exocutover-T0.ps1` | `exocutover` |
| Post-cutover forwarding check | `Post_Cutover_EXO_Forwarding_Check-T0.ps1` | `forwarding` |
| OneDrive provisioning check | `Provisioning_Checks-T0.ps1` | `provis` |
| OneDrive migration | `ODBMigrate-T0.ps1` | `odbmigrate` |
| OneDrive batch monitor | `ODFB-Batch-Monitor-T0.ps1` | `odfb…monitor` |
| OneDrive cutover | `3.odbcutover-T0.ps1` | `odbcutover` |

The `-T0` copies are only adapted so that files are **passed in** rather than picked in a dialog; the migration logic is unchanged.

---

## Safety model

- **Dry run is the default.** Nothing touches a tenant without `-ExecuteScripts`.
- **No silent removals.** Every batch change is shown, confirmed with `Y`, and recorded in the reconciliation file.
- **Hard stop on incompatibility** when `SpoCompatibilityGate` is on.
- **Pause after cutover failures** until the operator gives the go-ahead.
- **One sign-in at a time** to avoid token and MFA collisions.
- **Secrets stay local** — the real config is git-ignored.

---

## Troubleshooting

| Symptom | Fix |
|---|---|
| `#requires` error on start | Run in **PowerShell 7.1+** (`pwsh`), not Windows PowerShell 5.1. |
| Runbook not updated | Close `Runbook-Template.xlsx` / the output workbook in Excel while T-0 runs. |
| Files locked or slow writes | Move `WorkspaceRoot` outside OneDrive. |
| A step says *script not found* | Check the "YOUR SCRIPTS" map at start; the file name must contain the match keyword. |
| T-0 stopped at compatibility | Resolve the SharePoint cross-tenant compatibility status, then relaunch. |
| Run interrupted | Relaunch, enter the same MASS number, choose **Resume**. |

---

## Version history

| Version | Highlights |
|---|---|
| **10.3** | T-0 default mode, final-valid-user reconciliation drives all mapping files, A/K/R/N removal choice, pause-and-resume after cutover failures, background runbook writer. |
| **9.0** | DAG engine with runspace pool and async child windows, PIM + compatibility gate, sign-in lock, Teams alerts with MFA OCR, ODB provisioning split, runbook Cutover Tasks fill, `T0-Config.json`. |
| Earlier | Sequential T-14 / T-10 / T-4 / T-0 controller. |

---

## Author

**Priyanshu Upadhyay** — Microsoft 365 Solution Architect
[innovatict.com](https://innovatict.com) · [GitHub @Testingdevops22](https://github.com/Testingdevops22) · [X @InnovaticT](https://x.com/InnovaticT)

> Verify every script in a non-production test batch before production use. Provided as-is, without warranty.
