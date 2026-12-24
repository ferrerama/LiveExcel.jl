# Changelog

All notable changes to LiveExcel.jl are documented in this file.
The format follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/), and versions follow [Semantic Versioning](https://semver.org/).

## [Unreleased]

## [0.3.0] - 2026-12-24

### Changed

- The license is now the [PolyForm Noncommercial License 1.0.0](LICENSE) instead of MIT: free for any noncommercial use; commercial use needs a separate license from the author. Earlier versions keep the MIT license.

## [0.2.0] - 2026-12-24

### Added

- `workbook(path) do wb ... end` edits a closed `.xlsx` or `.csv` file, saves it and closes it.
- Closed `.xlsx`, `.xlsm` and `.csv` files can be edited without Excel installed, on any system: values and formulas.
- Editing a closed file never overwrites the changes that another program makes to it meanwhile.

### Fixed

- `workbook` creates `.csv`, `.xlsm`, `.xlsb` and `.xls` files in the format of their extension.
- `on_change` no longer overwrites what someone types in the watched range while the function works: it runs again with the new value.
- `on_change` no longer takes its own result as a new value when someone writes in another cell meanwhile.

## [0.1.0] - 2026-12-23

First tagged release.

### Added

- `excel` and `workbook` to connect to Excel or to the workbook of a file.
- Excel's object model with the syntax of VBA, including its constants and named arguments.
- `put` and `table` to write and read whole tables, with `DataFrames` or any `Tables.jl` source.
- `on_change` to run a Julia function when a range changes.
- A warning when a method is written without its parentheses.

[Unreleased]: https://github.com/ferrerama/LiveExcel.jl/compare/v0.3.0...HEAD
[0.3.0]: https://github.com/ferrerama/LiveExcel.jl/compare/v0.2.0...v0.3.0
[0.2.0]: https://github.com/ferrerama/LiveExcel.jl/compare/v0.1.0...v0.2.0
[0.1.0]: https://github.com/ferrerama/LiveExcel.jl/releases/tag/v0.1.0
