# Contributing

Contributions are welcome, especially small changes accompanied by a workbook
fixture or a precise description of the Excel behavior being implemented.

## Development setup

```console
python -m venv .venv
python -m pip install -e ".[dev]"
pytest
```

Before submitting a change:

1. Add tests for both the generated OOXML and the openpyxl save/load round trip.
2. Open the resulting workbook in desktop Excel and report the Excel version.
3. Confirm that Excel displays no repair warning or recovery log.
4. Do not commit workbooks containing confidential or personal data.

Changes that expand the supported PivotTable model should update the feature
limits and validation status in the README.

## Releasing

Releases are published by `.github/workflows/release.yml` through PyPI
[trusted publishing](https://docs.pypi.org/trusted-publishers/); no API token
is stored anywhere.

One-time setup, on pypi.org (and on test.pypi.org for dry runs): add a trusted
publisher for the project `openpyxl-pivots` with owner `ninohardt`, repository
`openpyxl-pivots`, workflow `release.yml`, and environment `pypi` (`testpypi`
on TestPyPI). Before the first upload this is done under "Publishing" in the
account settings as a *pending* publisher.

For each release:

1. Set the version in `pyproject.toml` and `src/openpyxl_pivots/__init__.py`,
   and give the changelog section that version and the release date.
2. Merge to `main` and wait for CI to pass.
3. Optional dry run: start the "Release" workflow by hand from the Actions tab.
   It uploads to TestPyPI, where the project page can be checked. A version
   number can be uploaded only once there too.
4. Tag the commit and push the tag: `git tag v0.3.0 && git push origin v0.3.0`.
   The workflow refuses a tag that differs from the version in
   `pyproject.toml`, tests the built wheel, and uploads it and the sdist.

A published version cannot be replaced, only yanked; fix mistakes with a new
version.
