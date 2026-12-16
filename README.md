# 📂 UFCT (Universal File Comparison Tool)

![Python Version](https://img.shields.io/badge/python-3.x-blue.svg)
![Platform](https://img.shields.io/badge/platform-Cross%20Platform-darkred.svg)

UFCT is a lightweight yet powerful utility designed to verify files across different directories and generate comprehensive reports. Whether you need a lightning-fast name check or bit-by-bit integrity verification, UFCT has you covered.

## 🚀 Key Features

* ✅ **Autocheck requirements and install:** Automaticly check "openpyxl, "odf", "odfpy" requirements and install.
* ✅ **Quick Scan:** Perform high-speed comparisons based on file names.
* ✅ **Deep Scan:** High-accuracy verification using Hash values (Checksums) to ensure file integrity.
* ✅ **Backup Verification:** Ideal for comparing primary and secondary backup drives to detect missing or corrupted files.
* ✅ **Flexible Reporting:** Export your results directly to Excel (`.xlsx`) or OpenDocument (`.ods`) formats simply by changing the file extension.

##  💻 Usage
Run the tool from your terminal or command prompt using the following syntax:  
[!NOTE]  The tool automatically detects the desired format based on the output file extension (.xlsx or .ods) you provide.  

    python "UFCT [Universal File Comparasion Tool].py" <source_directory_1> <source_directory_2> <report_name.extension>

## 📦 Downloads (Release 2.0)

Release 2.0 is a native Rust build: a single program, **no Python and no extra libraries needed**. Get it from the [Releases page](https://github.com/OKTAYMERCAN/UFCT-Universal-File-Comparasion-Tool/releases/latest).

| Platform | File |
| --- | --- |
| Windows 10/11 (x86_64) | `UFCT-2.0-windows-x86_64.zip` |
| Linux (x86_64) | `UFCT-2.0-linux-x86_64.tar.gz` |
| macOS Apple Silicon | `UFCT-2.0-macos-arm64.tar.gz` |
| macOS Intel | `UFCT-2.0-macos-x86_64.tar.gz` |

Every file is published with SHA-256 / SHA-512 / SHA-1 / MD5 checksums and a `SHA256SUMS.txt` file. Verify a download with `sha256sum -c SHA256SUMS.txt` (macOS: `shasum -a 256 -c SHA256SUMS.txt`) or `Get-FileHash <file> -Algorithm SHA256` in PowerShell.

    ufct <source_directory_1> <source_directory_2> <report_name.extension>
    ufct <source_directory_1> <source_directory_2> report.ods --lang en --mode full --algo sha256

Options: `--mode quick|full`, `--algo md5|sha1|sha256|sha512|blake2b|blake2s`, `--lang en|tr`. Without options the tool asks interactively.

> [!NOTE]
> The programs are not code-signed, so Windows SmartScreen or macOS Gatekeeper may ask for confirmation on first run. On macOS: `xattr -d com.apple.quarantine ./ufct`.

## 🛠️ Build from source (Rust)

Install Rust from [rustup.rs](https://rustup.rs), then:

    cd rust
    cargo build --release

The program is created as `rust/target/release/ufct` (`ufct.exe` on Windows). The Python script (`UFCT [Universal File Comparasion Tool].py`) still works as before.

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
