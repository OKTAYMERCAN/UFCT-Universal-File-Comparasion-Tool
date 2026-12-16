# 📂 UFCT (Universal File Comparison Tool)

![Rust](https://img.shields.io/badge/rust-2021-orange.svg)
![Platform](https://img.shields.io/badge/platform-Windows%20%7C%20Linux%20%7C%20macOS-darkred.svg)
![License](https://img.shields.io/badge/license-GPL--3.0-green.svg)

UFCT is a lightweight yet powerful utility designed to verify files across different directories and generate comprehensive reports. Whether you need a lightning-fast name check or bit-by-bit integrity verification, UFCT has you covered.

## 🚀 Key Features

* ✅ **Native & portable:** One program for Windows, Linux and macOS. No Python and no extra libraries to install.
* ✅ **Quick Scan:** Perform high-speed comparisons based on file names.
* ✅ **Deep Scan:** High-accuracy verification using Hash values (Checksums) to ensure file integrity. Choose MD5, SHA-1, SHA-256, SHA-512, BLAKE2b or BLAKE2s.
* ✅ **Benchmark & choose:** Shows your CPU's hardware acceleration and times every algorithm on your own machine, so you can pick the fastest one.
* ✅ **Backup Verification:** Ideal for comparing primary and secondary backup drives to detect missing or corrupted files.
* ✅ **Flexible Reporting:** Export your results to Excel (`.xlsx`) or OpenDocument (`.ods`). The tool asks which one you want, or simply use the extension of the report name. Results are colour-coded (green = equal, red = different, yellow = only on one side).
* ✅ **Report info sheet:** Every report starts with an info sheet: the two compared folders, date and time, mode, hash algorithm, how long the comparison took and the totals.
* ✅ **Reports are never overwritten:** Every run gets its own file name.
* ✅ **English & Turkish interface:** Pick the language at start-up or with `--lang`.

## 📦 Download

Get the latest version from the [Releases page](https://github.com/OKTAYMERCAN/UFCT-Universal-File-Comparasion-Tool/releases/latest).

| Platform | File |
| --- | --- |
| Windows 10/11 (x86_64) | `UFCT-2.1-windows-x86_64.zip` |
| Linux (x86_64) | `UFCT-2.1-linux-x86_64.tar.gz` |
| macOS Apple Silicon | `UFCT-2.1-macos-arm64.tar.gz` |
| macOS Intel | `UFCT-2.1-macos-x86_64.tar.gz` |

Unpack the archive and run `ufct` (`ufct.exe` on Windows). Every release lists SHA-256, SHA-512, SHA-1 and MD5 checksums and includes a `SHA256SUMS.txt` file. Verify a download with `sha256sum -c SHA256SUMS.txt` (macOS: `shasum -a 256 -c SHA256SUMS.txt`) or `Get-FileHash <file> -Algorithm SHA256` in PowerShell.

> [!NOTE]
> The programs are not code-signed, so Windows SmartScreen or macOS Gatekeeper may ask for confirmation on first run. On macOS: `xattr -d com.apple.quarantine ./ufct`.

The original Python version (1.0) is still available on the [Release 1.0](https://github.com/OKTAYMERCAN/UFCT-Universal-File-Comparasion-Tool/releases/tag/v1.0) page.

## 💻 Usage
Run the tool from your terminal or command prompt using the following syntax:  
[!NOTE]  The report name is optional. The tool detects the format from the extension you give (.xlsx or .ods). Without a name, or without an extension, it asks which format you want.  

    ufct <source_directory_1> <source_directory_2> [report_name.extension]

If you give no further options, the tool asks for the language, the mode (Quick or Full), the report format (Excel or OpenDocument) and, in Full mode, the hash algorithm. You can also skip the questions:

    ufct <source_directory_1> <source_directory_2> report.ods --lang en --mode full --algo sha256

| Option | Values | Meaning |
| --- | --- | --- |
| `--mode` | `quick`, `full` | `quick` = names and paths only, no hash. `full` = also compares hashes. |
| `--algo` | `md5`, `sha1`, `sha256`, `sha512`, `blake2b`, `blake2s` | Hash algorithm for `full` mode. Skips the benchmark. |
| `--format` | `xlsx`, `ods` | Report format, used when the report name has no extension. Skips the question. |
| `--lang` | `en`, `tr` | Interface language (default: English). |

**Report file name:** without a name the report is called `UFCT_Report_<date>_<time>.xlsx` (or `.ods`), so every run creates a new file. If the name you give already exists, the tool never overwrites it: `report.xlsx` becomes `report_1.xlsx`, `report_2.xlsx` and so on. The console shows the file name and the duration when it finishes.

**Report content:** the first sheet (*Info*) shows which two folders were compared, date and time, mode, algorithm, duration and totals. The second sheet lists the file names found in each source (empty where a file is missing), their paths, and a status. In Full mode the hashes of both sides are shown too.

## 🛠️ Build from source

Install Rust from [rustup.rs](https://rustup.rs), then:

    cd rust
    cargo build --release

The program is created as `rust/target/release/ufct` (`ufct.exe` on Windows).

## 📸 Screenshots  

(Quick Option View)  
<img width="581" height="834" alt="Screenshot 2026-05-15 181835" src="https://github.com/user-attachments/assets/2f1db656-4d8b-4d51-be29-f9633ca2f118" />  

(Full Option View)  
<img width="786" height="1175" alt="image" src="https://github.com/user-attachments/assets/310da3b2-82ef-4f4c-8894-6e60515b8dc6" />  

(Report Spreadsheet View)  
<img width="1932" height="383" alt="Screenshot 2026-05-15 181406" src="https://github.com/user-attachments/assets/40f75c69-7246-48bf-be91-e476c68a5391" />    

---

Copyright (c) 2026 Oktay Mercan https://github.com/OKTAYMERCAN/UFCT-Universal-File-Comparasion-Tool

---

AI used.
