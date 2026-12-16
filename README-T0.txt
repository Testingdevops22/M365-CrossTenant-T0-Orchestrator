M365 T-0 CUTOVER ORCHESTRATOR v10.3 - QUICK START

1. Extract this folder anywhere (keep Config, Scripts\T0 and Templates next to the .ps1).
2. Run in PowerShell 7:   & ".\M365-CrossTenant-Migration-Orchestrator-v10.3-T0.ps1"
   - DRY RUN by default: your scripts are FOUND and fingerprinted (see the "YOUR SCRIPTS" map at start),
     but a simulation runs in their place. Teams cards are tagged [SIMULATION]. No tenant command runs.
   - LIVE (runs YOUR scripts):  & ".\M365-CrossTenant-Migration-Orchestrator-v10.3-T0.ps1" -ExecuteScripts
3. Enter the MASS number, press Enter to accept the batch name, then T-0 menu > 1.

ORDER
  Compatibility (PIM) -> SharePoint cross-tenant compatibility (NOT compatible = T-0 stops, HIGH PRIORITY alert;
  Compatible = Teams card + email, then Preflight || InProgress start)
  -> batch removals (Preflight invalid / not found, optional source || target re-check), then YOU choose:
       A = remove all | K = choose users to KEEP (e.g. 3, 17, 40-42) | R = choose users to REMOVE | N = remove nobody
     the final list is shown again and removed only after your Y
  -> EXO cutover to 100%
  -> users that FAIL in the cutover: shown with status + error -> you approve removal from the batch
     -> T-0 PAUSES ("Go-ahead after cutover failures"); answer Y when the investigation is done
        (N = stop; relaunch, same MASS, Resume, and it asks again)
  -> FINAL valid users = users Completed in the cutover. ALL mapping files are built from this list:
     Final-Valid-Users, Group-Removal, Post-Forwarding, Provisioning, Proofpoint, Delegations, ODB files
     + Valid-User-Reconciliation.csv: every raw user with FinalState
       (FINAL VALID / Invalid - removed before cutover / Failed in cutover - removed from batch), KeptByOperator
  -> EXO report || delegations (automatic, background, waits for any sign-in in progress) || group removals
     || post-forwarding || ODB provisioning -> ODB mapping -> release -> move -> monitor -> report
  -> summary + runbook.

SCRIPTS: Scripts\T0 holds your 8 scripts, adapted only so files are passed instead of picked.
  Scripts are matched by name anywhere under this folder (preflight, inprogress, exocutover, forwarding,
  provis, odbmigrate, odfb...monitor, odbcutover); the -T0 adapted copy wins over an original.
RUNBOOK: Templates\Runbook-Template.xlsx. Written by a separate background process (no Excel needed).
  Close it in Excel while T-0 runs. Output in 04 - Runbooks\T-0 (.xlsx + .CutoverTasks.csv).
Output: C:\M365-T0\Workspaces\MASS###-T0-YYYYMMDD\ (local; change with WorkspaceRoot).
Keep Config\T0-Config.json private: it holds the Teams webhook URL.
