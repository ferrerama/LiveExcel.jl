# Changelog

All notable changes to LiveExcel.jl are documented in this file.
The format follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/), and versions follow [Semantic Versioning](https://semver.org/).

## [Unreleased]

## [0.1.0] - 2026-12-23

First tagged release.

### Added

- `excel` and `workbook` to connect to Excel or to the workbook of a file.
- Excel's object model with the syntax of VBA, including its constants and named arguments.
- `put` and `table` to write and read whole tables, with `DataFrames` or any `Tables.jl` source.
- `on_change` to run a Julia function when a range changes.
- A warning when a method is written without its parentheses.

[Unreleased]: https://github.com/ferrerama/LiveExcel.jl/compare/v0.1.0...HEAD
[0.1.0]: https://github.com/ferrerama/LiveExcel.jl/releases/tag/v0.1.0
