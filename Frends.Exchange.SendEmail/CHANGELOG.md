# Changelog

## [2.1.0] - 2026-12-18
### Important

- This package adds migration file (migration.json) for automatic migration. At the time of writing, this Frends feature is not available and will be added in a future Frends release.

## [2.0.0] - 2026-09-04 (UNLISTED, use 2.1.0)
> This version has been unlisted from the official NuGet feed and is no longer available for new installations or upgrades.
> Please use 2.1.0 instead. Existing 2.0.0 installations can remain as they are.
### Changed
- Target framework updated to .NET 8.
- Removed MimeKit library.
- [Breaking Change] Renamed `Options.ThrowExceptionOnFailure` to `Options.ThrowErrorOnFailure`.
- [Breaking Change] Updated failure handling behavior, including exception propagation, cancellation handling, and failure message formatting.
### Added
- Added `Options.ErrorMessageOnFailure` to allow overriding the error message shown on failure.
- Added `Result.Error` property containing structured error details when the Task fails.

## [1.1.0] - 2024-08-22
### Changed
- Updated the MimeKit and Azure.Identity libraries to their latest versions.

## [1.0.0] - 2023-11-29
### Added
- Initial implementation
