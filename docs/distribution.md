# Development and distribution

Use Python 3.14 and uv. CI uses the same pinned supervisor contract commit for the schemas, workbook template and closed example. From the repository root run

```sh
git clone --filter=blob:none --no-checkout https://github.com/MichalBoczula/reporting-system-supervisor.git .reference
git -C .reference fetch origin e81b6596894b09152f8c9886e7f8c4767907cb4a
git -C .reference checkout --detach FETCH_HEAD
uv sync --locked
uv run --locked ruff format --check .
uv run --locked ruff check .
uv run --locked pytest
uv build
```

For a local contracts checkout, set RS_CONTRACT_DIR to its contracts/hr/v1 directory. CI compares the packaged JSON schemas byte for byte with the frozen reference. It installs and imports the wheel in a fresh environment and records SHA-256 integrity. A push to main publishes the tested wheel and checksum in a versioned GitHub release. Update the version when modifying a previously released package.
