# Contributing to docx-companion

[Quick feedback](https://github.com/cole-dexter/docx-companion/issues/new?template=feedback.yml) is welcome even if you have no code to share. For a specific problem, [choose a report type](https://github.com/cole-dexter/docx-companion/issues/new/choose). If someone has already reported the issue, add any new reproduction details to that thread.

For a pull request, work on a branch in your fork. Describe the document task, keep the change focused and add a test using invented data for any behavior change. For a speed improvement, compare against stock python-docx with cached styles and row-wise cell access. Say whether the timing includes saving and how you checked the output.

## Development and validation

Use a clean virtual environment. Run from the source root.

```sh
python -m pip install ".[test]"
python -I -m pytest -q tests
python -I examples/compare.py
```

Tests compare saved ZIP members, reopen outputs, inject failures and exercise interactions with subsequent stock edits. Use generated inputs with no private content. Include a minimized example, Python, python-docx and lxml versions, expected output and actual output with a bug report. Keep sensitive documents, credentials and potential vulnerability details out of public issues.

## Host upgrades

Treat the exact dependency pin as part of the contract. Recheck all private APIs before changing it. Validate against matching scalar calls, including tabs, line breaks, styles, whitespace, cell properties, comment relationships, IDs, stale objects and rollback after a late error. Check that importing or removing the package leaves the host unchanged. Test saved files with an independent reader and in target editors before claiming editor support.

## Building distributions

For a reproducible Linux build use Python 3.12.14 in a disposable checkout, the pinned tools and an empty output directory. The build frontend produces the wheel from the source distribution. The final step normalizes tar and gzip metadata.

```sh
python -m pip install -r requirements-build.txt
umask 022
export SOURCE_DATE_EPOCH=1750032000
chmod 0600 LICENSE LICENSE.upstream src/docx_companion/py.typed
python -m build --no-isolation
python normalize_sdist.py dist/*.tar.gz
```

Install the wheel and source archive independently, run the tests and compare checksums with a second clean build. Test-only dependencies are optional. The runtime uses python-docx and lxml, which python-docx already requires.
