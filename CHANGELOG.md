# Changes

## 0.3.0rc1

First standalone release candidate. Four opt-in functions build paragraphs and grids, apply guarded plain-cell updates and add ordinary batch comments. The target is python-docx 1.2.0. The API can change during preview.

The candidate rejects detached header and footer references without recreating parts. It rejects conditional table markup, styles from another document, oversized grids and a conflicting package member at the default styles location.
