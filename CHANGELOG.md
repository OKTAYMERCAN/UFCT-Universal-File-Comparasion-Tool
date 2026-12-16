# Changelog

All notable changes to UFCT (Universal File Comparison Tool) are documented in this file.

## [2.1] - 2026-12-16

UFCT 2.1 makes reports easier to tell apart and adds an info section to every report.

### Added
- The program now asks which report format you want, Excel (`.xlsx`) or OpenDocument (`.ods`), when the report name has no extension. A new `--format xlsx|ods` option skips the question.
- Every report starts with an info sheet ("Info", in Turkish "Bilgi"): program version, date and time, the two compared sources, format, mode, hash algorithm, how long the comparison took, and the totals.
- The console summary shows how long the comparison took.

### Changed
- The report name is optional. Without a name, the report is called `UFCT_Report_<date>_<time>.xlsx` (or `.ods`), so each run creates a new file.
- The console prints only the report file name, not its location (the report is saved in the folder you run the program from).

### Fixed
- A report is never overwritten. If the file name already exists, the program saves `name_1`, `name_2` and so on.

### Notes
- Each build is smoke-tested on its own operating system before publishing. The Intel macOS build is cross-compiled on Apple Silicon and is not executed in CI.
- The programs are not code-signed. Windows SmartScreen or macOS Gatekeeper may ask for confirmation on first run (macOS: `xattr -d com.apple.quarantine ./ufct`).

### Downloads

| Platform | File |
| --- | --- |
| Windows 10/11 (x86_64) | `UFCT-2.1-windows-x86_64.zip` |
| Linux (x86_64) | `UFCT-2.1-linux-x86_64.tar.gz` |
| macOS Apple Silicon (M1 and later) | `UFCT-2.1-macos-arm64.tar.gz` |
| macOS Intel | `UFCT-2.1-macos-x86_64.tar.gz` |

## [2.0] - 2026-12-16

UFCT 2.0 is a native Rust port of the tool. It keeps every feature of 1.0 and ships as ready-to-run programs, so nothing has to be installed first.

### Added
- Native Rust implementation (`rust/`) with prebuilt downloads for Windows (x86_64), Linux (x86_64) and macOS (Apple Silicon and Intel).
- Single executable: no Python and no extra libraries are needed, so the requirements auto-install step of the Python version is no longer necessary.
- Every release file is published with SHA-256, SHA-512, SHA-1 and MD5 checksums, plus a `SHA256SUMS.txt` file.
- The hardware report (AES, SHA, AVX2, SSE4.2) now asks the processor directly, so it also works on Windows and macOS. The Python version only read `/proc/cpuinfo` (Linux).

### Changed
- Summary counts in the report are stored as real numbers instead of text.
- Command-line options are unchanged: `--mode quick|full`, `--algo md5|sha1|sha256|sha512|blake2b|blake2s`, `--lang en|tr`.

### Fixed
- A file that cannot be read on both sides is no longer reported as equal; it is flagged as different.

### Notes
- Quick Scan, Deep Scan (hash), the benchmark and algorithm selector, English/Turkish interface and `.xlsx` / `.ods` reports work exactly as in 1.0.
- The Python version (1.0) is no longer in the repository; it stays available on the Release 1.0 page.
- Each build is smoke-tested on its own operating system before publishing. The Intel macOS build is cross-compiled on Apple Silicon and is not executed in CI.
- The programs are not code-signed. Windows SmartScreen or macOS Gatekeeper may ask for confirmation on first run (macOS: `xattr -d com.apple.quarantine ./ufct`).

### Downloads

| Platform | File |
| --- | --- |
| Windows 10/11 (x86_64) | `UFCT-2.0-windows-x86_64.zip` |
| Linux (x86_64) | `UFCT-2.0-linux-x86_64.tar.gz` |
| macOS Apple Silicon (M1 and later) | `UFCT-2.0-macos-arm64.tar.gz` |
| macOS Intel | `UFCT-2.0-macos-x86_64.tar.gz` |

## [1.0] - 2026-12-16

First version, written with Python.

### Features
- Autocheck requirements and install: automatically checks the `openpyxl` and `odfpy` requirements and installs them.
- Quick Scan: high-speed comparison based on file names.
- Deep Scan: high-accuracy verification using hash values (checksums) to ensure file integrity.
- Backup Verification: ideal for comparing primary and secondary backup drives to detect missing or corrupted files.
- Flexible Reporting: export results to Excel (`.xlsx`) or OpenDocument (`.ods`) simply by changing the file extension.
