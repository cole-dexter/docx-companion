# Changes

## Unreleased

- Require lxml 6.2.1 or later to include upstream security fixes. The python-docx pin remains at 1.2.0.

## 0.3.0rc3

- Accept an optional timezone-aware datetime as the fifth item of an `add_comments` request. Explicit instants are stored in UTC at whole-second precision. Four-item requests and an explicit `None` still use the current time for each comment.
- Validate every explicit timestamp before staging the first chunk. A missing UTC offset or a timestamp outside the representable UTC range raises `ValueError` and leaves the document unchanged.

## 0.3.0rc2

- Add a CSV-to-Word example and a configurable local comparison with exact document member checks.
- Add feedback forms for performance, compatibility and feature requests.
- Update installation instructions and package links for the PyPI preview.

The four runtime operations and the python-docx 1.2.0 pin are unchanged from 0.3.0rc1.

## 0.3.0rc1

First standalone release candidate. Four opt-in functions build paragraphs and grids, apply guarded plain-cell updates and add ordinary batch comments. The target is python-docx 1.2.0. The API can change during preview.

The candidate rejects detached header and footer references without recreating parts. It rejects conditional table markup, styles from another document, oversized grids and a conflicting package member at the default styles location.
