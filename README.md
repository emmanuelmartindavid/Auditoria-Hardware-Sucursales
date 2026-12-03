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

## Optional local Windows evidence collection

```powershell
./Get-LocalHardware.ps1 -ConfirmLocalCollection
```

This separate, opt-in adapter reads only local RAM and system disk evidence using CIM and Storage cmdlets on Windows with PowerShell 7. It does not accept remote host names or credentials, does not change system configuration, and does not persist the evidence. It outputs no serial numbers, computer names or network addresses. Unavailable or ambiguous evidence remains null or Unknown; an unrelated SSD never establishes system disk compliance. Permissions and storage provider support vary between Windows machines.

The adapter's real local output is intentionally separate from the synthetic audit and reporting pipeline. CI checks its behavior with mocked Windows cmdlets, not actual endpoint inventory. Do not publish local evidence or production inventories.

## Reproducible fleet scale exercise

```powershell
./Invoke-FleetScale.ps1 -Devices 2000
# With optional ImportExcel 7.8.10:
./Invoke-FleetScale.ps1 -Devices 2000 -Excel
```

Two deterministic synthetic audit waves exercise 2,000 devices (4,000 observations), including memory upgrades, regressions and offline devices. The expected second-wave outcome is 1,800 compliant, 100 noncompliant and 100 offline devices; 400 improvements and 100 regressions. The script verifies these counts, total history length and hardware-change counts before reporting success. JSON, CSV and optional XLSX outputs are saved under artifacts/scale. The measured audit time excludes fixture report export and does not measure remote Windows collection. Temporary history is discarded after the exercise. CI executes the full scenario with Excel export.
