# Changelog

All notable changes to this project will be documented in this file.

## [v1.1] - 2026-07-06
### Added
- Preserve LLM original `Recommended HTS` when validation fails and mark the cell with a yellow background in the output Excel for manual review.

### Changed
- Minimal, surgical updates to `skill/scripts/batch_audit.py` to avoid clearing recommended HTS values and to apply Excel cell highlighting using `openpyxl.styles.PatternFill`.

### Fixed
- Improve retention of original LLM recommendations so they are not lost when USITC validation fails.

### Notes
- This is a patch/minor release focused on UX for manual review; no breaking API changes.
