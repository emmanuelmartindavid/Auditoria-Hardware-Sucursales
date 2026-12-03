# FleetAudit roadmap

1. Extract deterministic policy and offline fixture-based auditing.
2. Strict input schema, evidence normalization and historical compliance tracking.
3. Batch processing, summary and CSV/Excel-compatible reports.
4. Optional read-only local Windows collection adapter, cross-platform CI with synthetic Windows mocks; no remote scanning or actual runner hardware collection in CI.
5. Reproducible two-wave scale exercise, documentation, portfolio and release. The benchmark uses synthetic snapshots; local collection is tested separately with mocks.

The historical remote script is retained for reference but is not tested or used by the offline runner. No production inventory, credentials or endpoint data should be committed.
