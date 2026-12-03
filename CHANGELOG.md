# toolarium-outlook-exporter

All notable changes to this project will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.0.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [ 1.2.0 ] - 2026-12-01
### Fixed
- Fixed filter word loading in calendar-exporter.ps1 to trim whitespace and drop blank lines, preventing empty filter words from matching every calendar entry.

### Changed
- Bumped version to v1.2 in outlook-exporter.bat.
- Added commented alternative date format (`dd/MM/yyyy`) in calendar-exporter.ps1.

## [ 1.1.0 ] - 2026-09-29
### Fixed
- Fixed infinite loop in outlook-exporter.bat parameter parsing (exit condition used script name instead of checking for empty argument).
- Fixed uninitialized `$inputDate` variable in mail-exporter.ps1 and calendar-exporter.ps1 when date input contains no separator characters.
- Fixed calendar subject and attendee filters using exact array membership (`-contains`) instead of substring matching.
- Fixed "Foobar" placeholder in license headers across all scripts.
- Fixed typo in mail-exporter.ps1 file header (`mail-exportter.ps1`).
- Fixed CHANGELOG title (`toolarium-changelog-parser`).

## [ 1.0.0 ] - 2025-08-02
### Changed
- Calendar export.
- Mail Support.
- Split files into custom specific.
- Summarize all entries by customer.
