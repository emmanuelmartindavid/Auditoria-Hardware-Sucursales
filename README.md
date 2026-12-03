# FleetAudit — Hardware compliance automation lab

A PowerShell portfolio lab based on a historical branch hardware audit workflow. The original remote Windows script is retained as historical reference in `check_system.ps1`; it is not executed by the new runner or CI. See [historical documentation](docs/legacy.md).

## Policy

The offline engine evaluates synthetic snapshots against a configurable baseline: at least 7 GiB of RAM and an explicitly identified system SSD of at least 128 decimal GB. This intentionally fixes two ambiguities of the original script: it no longer infers the system disk type from the presence of any SSD, and it does not compare rounded GiB to a decimal manufacturer capacity. Known violations are NonCompliant; missing evidence is Unknown unless another criterion is already known to fail. Offline and Error are not hardware compliance verdicts.

## Run

PowerShell 7, no extra modules required.

```powershell
./tests/Test-FleetAudit.ps1
./Invoke-FleetAudit.ps1
```

The default fixture contains six synthetic devices. The runner produces a JSON audit and status counts. Only synthetic DEMO device identifiers are accepted. No remote collection, credentials or network operations are performed by the new implementation. See [roadmap](docs/roadmap.md) for the next phases.
