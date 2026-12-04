# Reporting System HR Analyst

The HR specialist reads closed monthly Excel submissions from version-pinned blobs for both reporting windows. It checks each workbook against independent payroll controls and returns Finance-ready personnel costs by month, cost center and category. Production labor appears separately from additional personnel costs. Each group links back to its source posting IDs.

Use the [HR workbook contract and template](https://github.com/MichalBoczula/reporting-system-supervisor/tree/e81b6596894b09152f8c9886e7f8c4767907cb4a/contracts/hr/v1). The workbook uses aggregated payroll postings and carries no employee-level fields.

```python
from reporting_system_hr_analyst import analyze

result = analyze(request, read_blob)  # read_blob(blob_name, version_id) returns bytes
finance_input = result.handoff
```

Invalid input raises WorkbookError. A blob retrieval failure propagates to the caller so orchestration can retry the same version. See [development and distribution](docs/distribution.md) for the frozen reference and build commands.
