# FleetAudit — Hardware compliance automation lab

A PowerShell portfolio lab based on a historical branch hardware audit workflow. The original remote Windows script is retained as historical reference in `check_system.ps1`; it is not executed by the new runner or CI. See [historical documentation](docs/legacy.md).

## Policy

The offline engine evaluates synthetic snapshots against a configurable baseline: at least 7 GiB of RAM and an explicitly identified system SSD of at least 128 decimal GB. This intentionally fixes two ambiguities of the original script: it no longer infers the system disk type from the presence of any SSD, and it does not compare rounded GiB to a decimal manufacturer capacity. Known violations are NonCompliant; missing evidence is Unknown unless another criterion is already known to fail. Offline and Error are not hardware compliance verdicts.

## Run

PowerShell 7, no extra modules required.

```powershell
./tests/Test-FleetAudit.ps1
./tests/Test-History.ps1
./Invoke-FleetAudit.ps1
```

The default fixture contains six synthetic devices. The runner produces a JSON audit, status counts and a chronological local history. It rejects malformed evidence and duplicate identifiers before writing. Each observation records the policy thresholds, last compliant timestamp and last complete hardware evidence. Offline or incomplete observations preserve prior evidence; only comparable complete snapshots are checked for hardware changes. An exclusive writer lock and atomic per-file replacement protect history from overlapping writes. History is authoritative, and the separate latest-report file is a derived output; the two are not a single transaction. Use a dedicated history file per independent scenario. This local history is not tamper-proof. Only synthetic DEMO device identifiers are accepted. No remote collection, credentials or network operations are performed by the new implementation. See [roadmap](docs/roadmap.md) for the next phases.

## Reporting

```powershell
./Export-FleetReport.ps1
# Optional real XLSX output (pinned dependency):
Install-Module ImportExcel -RequiredVersion 7.8.10 -Scope CurrentUser
./Export-FleetReport.ps1 -Excel
```

The reporting step exports device-level and summary CSV, summary JSON and optional Excel workbook with Devices and Summary sheets. Compliance percentage is computed over determinate verdicts (Compliant and NonCompliant), while evidence coverage uses all audited devices. No determinate verdicts yields a null compliance percentage. Hardware details are explicitly last known evidence, not live readings. Regression and improvement counts compare consecutive known verdicts only. Formula-like text is escaped before spreadsheet export. CI tests the CSV and XLSX round-trip. The module performs no remote collection; the existing runner processes the selected fixture as a batch. Excel is an optional external dependency; CSV/JSON require PowerShell only.

## Optional local Windows audit

On Windows with PowerShell 7, explicitly run:

```powershell
./Get-LocalWindowsAudit.ps1 -ConfirmLocalCollection
```

The adapter queries only the local machine, read-only, and never opens remote sessions. It returns RAM and system disk evidence without names, serials or identifiers. A physical disk must match the system disk by a unique storage identity; ambiguous or unavailable mappings remain Unknown. Local reports are labeled non-synthetic and are not accepted into synthetic fleet history. Windows CI checks only result structure, without publishing actual hardware values. No claim of remote fleet collection is made for this adapter.
