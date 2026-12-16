//! UFCT — Universal File Comparison Tool — Rust edition (v2.0)
//!
//! Usage / Kullanım:
//!   ufct <folder_A> <folder_B> [report.xlsx|report.ods]
//!        [--format xlsx|ods] [--mode quick|full] [--algo md5|sha1|sha256|sha512|blake2b|blake2s]
//!        [--lang en|tr]
//!
//! Single static binary: no interpreter, no extra libraries to install.

use clap::{Parser, ValueEnum};
use digest::Digest;
use rust_xlsxwriter::{
    Color, ConditionalFormatFormula, Format, FormatAlign, FormatBorder, Workbook,
};
use std::collections::{BTreeMap, BTreeSet};
use std::error::Error;
use std::fs::File;
use std::io::{self, Read, Write};
use std::path::{Path, PathBuf};
use std::time::{Duration, Instant};
use walkdir::WalkDir;

type Res<T> = Result<T, Box<dyn Error>>;

// ════════════════════════════════════════════════════════════════════════════
// 1.  TRANSLATIONS
// ════════════════════════════════════════════════════════════════════════════

struct T {
    hw_header: &'static str,
    hw_cpu: &'static str,
    hw_os: &'static str,
    hw_aes_yes: &'static str,
    hw_aes_no: &'static str,
    hw_sha_yes: &'static str,
    hw_sha_no: &'static str,
    hw_yes: &'static str,
    hw_no: &'static str,
    bench_running: &'static str,
    bench_algo: &'static str,
    bench_time: &'static str,
    bench_speed: &'static str,
    bench_fastest: &'static str,
    bench_choose: &'static str,
    bench_default: &'static str,
    bench_prompt: &'static str,
    bench_invalid: &'static str,
    bench_chosen: &'static str,
    mode_header: &'static str,
    mode_1: &'static str,
    mode_1b: &'static str,
    mode_1c: &'static str,
    mode_2: &'static str,
    mode_2b: &'static str,
    mode_2c: &'static str,
    mode_prompt: &'static str,
    mode_quick_ok: &'static str,
    mode_full_ok: &'static str,
    mode_invalid: &'static str,
    scan_a: &'static str,
    scan_b: &'static str,
    scan_files: &'static str,
    scan_total: &'static str,
    scan_hashing: &'static str,
    scan_quick: &'static str,
    col_name_a: &'static str,
    col_name_b: &'static str,
    col_hash_a: &'static str,
    col_hash_b: &'static str,
    col_path_a: &'static str,
    col_path_b: &'static str,
    col_status: &'static str,
    st_equal: &'static str,
    st_diff: &'static str,
    st_both: &'static str,
    st_only_a: &'static str,
    st_only_b: &'static str,
    sheet_cmp: &'static str,
    sheet_sum: &'static str,
    sum_title: &'static str,
    sum_src_a: &'static str,
    sum_src_b: &'static str,
    sum_format: &'static str,
    sum_mode: &'static str,
    sum_mode_quick: &'static str,
    sum_mode_full: &'static str,
    sum_total: &'static str,
    sum_both: &'static str,
    sum_hash_diff: &'static str,
    sum_only_a: &'static str,
    sum_only_b: &'static str,
    res_saved: &'static str,
    res_format: &'static str,
    res_mode: &'static str,
    res_both: &'static str,
    res_diff: &'static str,
    res_only_a: &'static str,
    res_only_b: &'static str,
    res_mode_quick: &'static str,
    res_mode_full: &'static str,
    err_ext: &'static str,
    err_write: &'static str,
    fmt_xlsx: &'static str,
    fmt_ods: &'static str,
    fmt_header: &'static str,
    fmt_1: &'static str,
    fmt_2: &'static str,
    fmt_prompt: &'static str,
    fmt_ok_xlsx: &'static str,
    fmt_ok_ods: &'static str,
    fmt_invalid: &'static str,
    sum_program: &'static str,
    sum_date: &'static str,
    sum_duration: &'static str,
    res_duration: &'static str,
    unit_h: &'static str,
    unit_min: &'static str,
    unit_s: &'static str,
}

const EN: T = T {
    hw_header: "HARDWARE INFO",
    hw_cpu: "CPU",
    hw_os: "OS",
    hw_aes_yes: "✔ Present — AES hardware acceleration",
    hw_aes_no: "✘ Not present",
    hw_sha_yes: "✔ Present — SHA native instructions",
    hw_sha_no: "✘ Not present",
    hw_yes: "✔ Present",
    hw_no: "✘ Not present",
    bench_running: "Running benchmark on {mb} MB of data...",
    bench_algo: "Algorithm",
    bench_time: "Time",
    bench_speed: "Speed",
    bench_fastest: "  ← FASTEST",
    bench_choose: "\n  Which algorithm would you like to use?",
    bench_default: "    0) Default — fastest ({algo})",
    bench_prompt: "\n  Your choice [0]: ",
    bench_invalid: "  Invalid number.",
    bench_chosen: "\n  ✔ Selected algorithm: {algo}\n",
    mode_header: "COMPARISON MODE",
    mode_1: "  1) ⚡ Quick Check   — File name & path list",
    mode_1b: "                       No hash, instant result.",
    mode_1c: "                       Which files are missing / extra?",
    mode_2: "  2) 🔍 Full Check    — Includes hash comparison",
    mode_2b: "                       Has file content changed?",
    mode_2c: "                       (Opens benchmark + algorithm selector)",
    mode_prompt: "  Your choice [1]: ",
    mode_quick_ok: "\n  ✔ Mode: Quick Check (no hash)\n",
    mode_full_ok: "\n  ✔ Mode: Full Check (hash enabled)\n",
    mode_invalid: "  Enter 1 or 2.",
    scan_a: "[*] Scanning source A: {path}",
    scan_b: "[*] Scanning source B: {path}",
    scan_files: "    {n} file(s).",
    scan_total: "[*] Total unique files: {n}",
    scan_hashing: "[*] Calculating hashes ({algo})...",
    scan_quick: "[*] Quick mode — skipping hash.",
    col_name_a: "File Name — A",
    col_name_b: "File Name — B",
    col_hash_a: "Hash A [{algo}]",
    col_hash_b: "Hash B [{algo}]",
    col_path_a: "Path — Source A",
    col_path_b: "Path — Source B",
    col_status: "Status",
    st_equal: "✔ EQUAL",
    st_diff: "✘ DIFFERENT",
    st_both: "✔ IN BOTH",
    st_only_a: "⚠ Only in A",
    st_only_b: "⚠ Only in B",
    sheet_cmp: "Comparison",
    sheet_sum: "Info",
    sum_title: "COMPARISON INFO",
    sum_src_a: "Source A",
    sum_src_b: "Source B",
    sum_format: "Format",
    sum_mode: "Mode",
    sum_mode_quick: "⚡ Quick (no hash)",
    sum_mode_full: "🔍 Full — {algo}",
    sum_total: "Total Files",
    sum_both: "✔ Present in Both",
    sum_hash_diff: "✘ Hash Different",
    sum_only_a: "⚠ Only in A",
    sum_only_b: "⚠ Only in B",
    res_saved: "  ✔  Report saved     : {path}",
    res_format: "  Format             : {fmt}",
    res_mode: "  Mode               : {mod}",
    res_both: "  Present in both    : {n}",
    res_diff: "  ✘ Hash different   : {n}",
    res_only_a: "  ⚠ Only in A        : {n}",
    res_only_b: "  ⚠ Only in B        : {n}",
    res_mode_quick: "Quick (no hash)",
    res_mode_full: "Full — {algo}",
    err_ext: "ERROR: Unsupported extension '{ext}'. Use .xlsx or .ods.",
    err_write: "ERROR: Could not write the report: {err}",
    fmt_xlsx: "Excel (.xlsx)",
    fmt_ods: "OpenDocument (.ods)",
    fmt_header: "REPORT FORMAT",
    fmt_1: "  1) 📊 Excel (.xlsx)        — Opens in Excel, LibreOffice, Google Sheets",
    fmt_2: "  2) 📄 OpenDocument (.ods)  — Open format; opens in LibreOffice, OpenOffice",
    fmt_prompt: "  Your choice [1]: ",
    fmt_ok_xlsx: "\n  ✔ Report format: Excel (.xlsx)\n",
    fmt_ok_ods: "\n  ✔ Report format: OpenDocument (.ods)\n",
    fmt_invalid: "  Enter 1 or 2.",
    sum_program: "Program",
    sum_date: "Date",
    sum_duration: "Duration",
    res_duration: "  Duration           : {d}",
    unit_h: "h",
    unit_min: "min",
    unit_s: "s",
};

const TR: T = T {
    hw_header: "DONANIM BİLGİSİ",
    hw_cpu: "CPU",
    hw_os: "İS",
    hw_aes_yes: "✔ Var — AES donanım hızlandırma",
    hw_aes_no: "✘ Yok",
    hw_sha_yes: "✔ Var — SHA native komutlar",
    hw_sha_no: "✘ Yok",
    hw_yes: "✔ Var",
    hw_no: "✘ Yok",
    bench_running: "{mb} MB veri üzerinde benchmark yapılıyor...",
    bench_algo: "Algoritma",
    bench_time: "Süre",
    bench_speed: "Hız",
    bench_fastest: "  ← EN HIZLI",
    bench_choose: "\n  Hangi algoritmayı kullanmak istersiniz?",
    bench_default: "    0) Varsayılan — en hızlı ({algo})",
    bench_prompt: "\n  Seçiminiz [0]: ",
    bench_invalid: "  Geçersiz numara.",
    bench_chosen: "\n  ✔ Seçilen algoritma: {algo}\n",
    mode_header: "KARŞILAŞTIRMA MODU",
    mode_1: "  1) ⚡ Hızlı Kontrol  — Dosya adı & konum listesi",
    mode_1b: "                         Hash hesaplanmaz, anında sonuç.",
    mode_1c: "                         Hangi dosyalar eksik / fazla?",
    mode_2: "  2) 🔍 Tam Kontrol    — Hash hesaplaması dahil",
    mode_2b: "                         Dosya içeriği değişmiş mi?",
    mode_2c: "                         (Benchmark + algoritma seçimi açılır)",
    mode_prompt: "  Seçiminiz [1]: ",
    mode_quick_ok: "\n  ✔ Mod: Hızlı Kontrol (hash hesaplanmayacak)\n",
    mode_full_ok: "\n  ✔ Mod: Tam Kontrol (hash hesaplanacak)\n",
    mode_invalid: "  1 veya 2 girin.",
    scan_a: "[*] Kaynak A taranıyor: {path}",
    scan_b: "[*] Kaynak B taranıyor: {path}",
    scan_files: "    {n} dosya.",
    scan_total: "[*] Toplam benzersiz dosya: {n}",
    scan_hashing: "[*] Hash hesaplanıyor ({algo})...",
    scan_quick: "[*] Hızlı mod — hash hesaplanmıyor.",
    col_name_a: "Dosya Adı — A",
    col_name_b: "Dosya Adı — B",
    col_hash_a: "Hash A [{algo}]",
    col_hash_b: "Hash B [{algo}]",
    col_path_a: "Konum — A Kaynağı",
    col_path_b: "Konum — B Kaynağı",
    col_status: "Durum",
    st_equal: "✔ EŞİT",
    st_diff: "✘ FARKLI",
    st_both: "✔ İKİSİNDE DE VAR",
    st_only_a: "⚠ Sadece A'da",
    st_only_b: "⚠ Sadece B'de",
    sheet_cmp: "Karşılaştırma",
    sheet_sum: "Bilgi",
    sum_title: "KARŞILAŞTIRMA BİLGİSİ",
    sum_src_a: "Kaynak A",
    sum_src_b: "Kaynak B",
    sum_format: "Format",
    sum_mode: "Mod",
    sum_mode_quick: "⚡ Hızlı (hash yok)",
    sum_mode_full: "🔍 Tam — {algo}",
    sum_total: "Toplam Dosya",
    sum_both: "✔ İki Kaynakta Da Var",
    sum_hash_diff: "✘ Hash Farklı",
    sum_only_a: "⚠ Sadece A'da",
    sum_only_b: "⚠ Sadece B'de",
    res_saved: "  ✔  Rapor kaydedildi : {path}",
    res_format: "  Format             : {fmt}",
    res_mode: "  Mod                : {mod}",
    res_both: "  İki kaynakta da var: {n}",
    res_diff: "  ✘ Hash farklı      : {n}",
    res_only_a: "  ⚠ Sadece A'da      : {n}",
    res_only_b: "  ⚠ Sadece B'de      : {n}",
    res_mode_quick: "Hızlı (hash yok)",
    res_mode_full: "Tam — {algo}",
    err_ext: "HATA: Desteklenmeyen uzantı '{ext}'. .xlsx veya .ods kullanın.",
    err_write: "HATA: Rapor yazılamadı: {err}",
    fmt_xlsx: "Excel (.xlsx)",
    fmt_ods: "OpenDocument (.ods)",
    fmt_header: "RAPOR FORMATI",
    fmt_1: "  1) 📊 Excel (.xlsx)        — Excel, LibreOffice, Google E-Tablolar'da açılır",
    fmt_2: "  2) 📄 OpenDocument (.ods)  — Açık format; LibreOffice, OpenOffice'te açılır",
    fmt_prompt: "  Seçiminiz [1]: ",
    fmt_ok_xlsx: "\n  ✔ Rapor formatı: Excel (.xlsx)\n",
    fmt_ok_ods: "\n  ✔ Rapor formatı: OpenDocument (.ods)\n",
    fmt_invalid: "  1 veya 2 girin.",
    sum_program: "Program",
    sum_date: "Tarih",
    sum_duration: "Süre",
    res_duration: "  Süre               : {d}",
    unit_h: "sa",
    unit_min: "dk",
    unit_s: "sn",
};

/// Replace `{key}` placeholders.
fn fill(s: &str, vars: &[(&str, String)]) -> String {
    let mut out = s.to_string();
    for (k, v) in vars {
        out = out.replace(&format!("{{{}}}", k), v);
    }
    out
}

// ════════════════════════════════════════════════════════════════════════════
// 2.  CLI TYPES
// ════════════════════════════════════════════════════════════════════════════

#[derive(Clone, Copy, PartialEq, Eq, ValueEnum)]
enum Lang {
    En,
    Tr,
}

impl Lang {
    fn t(self) -> &'static T {
        match self {
            Lang::En => &EN,
            Lang::Tr => &TR,
        }
    }
}

#[derive(Clone, Copy, PartialEq, Eq, ValueEnum)]
enum ReportFormat {
    Xlsx,
    Ods,
}

impl ReportFormat {
    fn ext(self) -> &'static str {
        match self {
            ReportFormat::Xlsx => "xlsx",
            ReportFormat::Ods => "ods",
        }
    }
}

#[derive(Clone, Copy, PartialEq, Eq, ValueEnum)]
enum Mode {
    Quick,
    Full,
}

#[derive(Clone, Copy, PartialEq, Eq, ValueEnum)]
enum Algo {
    Md5,
    Sha1,
    Sha256,
    Sha512,
    Blake2b,
    Blake2s,
}

const ALGOS: [Algo; 6] = [
    Algo::Md5,
    Algo::Sha1,
    Algo::Sha256,
    Algo::Sha512,
    Algo::Blake2b,
    Algo::Blake2s,
];

impl Algo {
    fn name(self) -> &'static str {
        match self {
            Algo::Md5 => "md5",
            Algo::Sha1 => "sha1",
            Algo::Sha256 => "sha256",
            Algo::Sha512 => "sha512",
            Algo::Blake2b => "blake2b",
            Algo::Blake2s => "blake2s",
        }
    }
    fn upper(self) -> String {
        self.name().to_uppercase()
    }
}

#[derive(Parser)]
#[command(
    name = "ufct",
    version,
    about = "Folder comparison tool — .xlsx / .ods report, EN/TR"
)]
struct Cli {
    /// First folder (A)
    src_a: PathBuf,
    /// Second folder (B)
    src_b: PathBuf,
    /// Report file name (.xlsx or .ods). Optional: without it a name with the
    /// date and time is used. An existing file is never overwritten.
    output: Option<PathBuf>,
    /// Report format when no file name with an extension is given
    #[arg(long, value_enum)]
    format: Option<ReportFormat>,
    /// quick = no hash | full = hash included
    #[arg(long, value_enum)]
    mode: Option<Mode>,
    /// Skip the benchmark and use this algorithm
    #[arg(long, value_enum)]
    algo: Option<Algo>,
    /// Language: en (default) or tr
    #[arg(long, value_enum)]
    lang: Option<Lang>,
}

// ════════════════════════════════════════════════════════════════════════════
// 3.  INPUT HELPERS
// ════════════════════════════════════════════════════════════════════════════

/// Prompt and read one trimmed line. `None` on EOF / read error.
fn ask(prompt: &str) -> Option<String> {
    print!("{}", prompt);
    let _ = io::stdout().flush();
    let mut s = String::new();
    match io::stdin().read_line(&mut s) {
        Ok(0) | Err(_) => None,
        Ok(_) => Some(s.trim().to_string()),
    }
}

fn select_lang(forced: Option<Lang>) -> Lang {
    if let Some(l) = forced {
        return l;
    }
    println!("\n{}", "=".repeat(62));
    println!("  LANGUAGE / DİL");
    println!("{}\n", "=".repeat(62));
    println!("  1) English  (default / varsayılan)");
    println!("  2) Türkçe\n");
    loop {
        match ask("  Select / Seçin [1]: ").as_deref() {
            None | Some("") | Some("1") => {
                println!("  ✔ Language: English\n");
                return Lang::En;
            }
            Some("2") => {
                println!("  ✔ Dil: Türkçe\n");
                return Lang::Tr;
            }
            _ => println!("  1 or 2 / 1 veya 2"),
        }
    }
}

fn select_mode(t: &T) -> Mode {
    println!("\n{}", "=".repeat(62));
    println!("  {}", t.mode_header);
    println!("{}\n", "=".repeat(62));
    println!("{}\n{}\n{}\n", t.mode_1, t.mode_1b, t.mode_1c);
    println!("{}\n{}\n{}\n", t.mode_2, t.mode_2b, t.mode_2c);
    loop {
        match ask(t.mode_prompt).as_deref() {
            None | Some("") | Some("1") => {
                println!("{}", t.mode_quick_ok);
                return Mode::Quick;
            }
            Some("2") => {
                println!("{}", t.mode_full_ok);
                return Mode::Full;
            }
            _ => println!("{}", t.mode_invalid),
        }
    }
}

fn select_format(t: &T) -> ReportFormat {
    println!("\n{}", "=".repeat(62));
    println!("  {}", t.fmt_header);
    println!("{}\n", "=".repeat(62));
    println!("{}\n{}\n", t.fmt_1, t.fmt_2);
    loop {
        match ask(t.fmt_prompt).as_deref() {
            None | Some("") | Some("1") => {
                println!("{}", t.fmt_ok_xlsx);
                return ReportFormat::Xlsx;
            }
            Some("2") => {
                println!("{}", t.fmt_ok_ods);
                return ReportFormat::Ods;
            }
            _ => println!("{}", t.fmt_invalid),
        }
    }
}

/// Never overwrite: if `p` exists, try `name_1.ext`, `name_2.ext`, ...
fn unique_path(p: PathBuf) -> PathBuf {
    if !p.exists() {
        return p;
    }
    let dir = p.parent().map(Path::to_path_buf).unwrap_or_default();
    let stem = p
        .file_stem()
        .map(|s| s.to_string_lossy().into_owned())
        .unwrap_or_else(|| "report".to_string());
    let ext = p.extension().map(|e| e.to_string_lossy().into_owned());
    let mut n: u32 = 1;
    loop {
        let name = match &ext {
            Some(e) => format!("{}_{}.{}", stem, n, e),
            None => format!("{}_{}", stem, n),
        };
        let cand = dir.join(name);
        if !cand.exists() {
            return cand;
        }
        n += 1;
    }
}

/// Default report name, different on every run: UFCT_Report_2026-12-16_10-30-00.xlsx
fn default_report_name(fmt: ReportFormat) -> String {
    format!(
        "UFCT_Report_{}.{}",
        chrono::Local::now().format("%Y-%m-%d_%H-%M-%S"),
        fmt.ext()
    )
}

fn fmt_duration(d: Duration, t: &T) -> String {
    let secs = d.as_secs_f64();
    if secs < 60.0 {
        format!("{:.2} {}", secs, t.unit_s)
    } else if secs < 3600.0 {
        let m = (secs / 60.0) as u64;
        format!("{} {} {:.1} {}", m, t.unit_min, secs - (m as f64) * 60.0, t.unit_s)
    } else {
        let h = (secs / 3600.0) as u64;
        let rem = secs - (h as f64) * 3600.0;
        let m = (rem / 60.0) as u64;
        format!(
            "{} {} {} {} {:.0} {}",
            h,
            t.unit_h,
            m,
            t.unit_min,
            rem - (m as f64) * 60.0,
            t.unit_s
        )
    }
}

// ════════════════════════════════════════════════════════════════════════════
// 4.  HASHING, HARDWARE & BENCHMARK
// ════════════════════════════════════════════════════════════════════════════

const BENCH_MB: usize = 64;
const UNREADABLE: &str = "UNREADABLE";

fn hex(bytes: &[u8]) -> String {
    let mut s = String::with_capacity(bytes.len() * 2);
    for b in bytes {
        s.push_str(&format!("{:02x}", b));
    }
    s
}

fn hash_reader<R: Read>(algo: Algo, mut r: R) -> io::Result<String> {
    macro_rules! run {
        ($h:expr) => {{
            let mut h = $h;
            let mut buf = vec![0u8; 64 * 1024];
            loop {
                let n = r.read(&mut buf)?;
                if n == 0 {
                    break;
                }
                h.update(&buf[..n]);
            }
            hex(&h.finalize())
        }};
    }
    Ok(match algo {
        Algo::Md5 => run!(md5::Md5::new()),
        Algo::Sha1 => run!(sha1::Sha1::new()),
        Algo::Sha256 => run!(sha2::Sha256::new()),
        Algo::Sha512 => run!(sha2::Sha512::new()),
        Algo::Blake2b => run!(blake2::Blake2b512::new()),
        Algo::Blake2s => run!(blake2::Blake2s256::new()),
    })
}

fn hash_file(path: &Path, algo: Algo) -> String {
    match File::open(path).and_then(|f| hash_reader(algo, f)) {
        Ok(h) => h,
        Err(_) => UNREADABLE.to_string(),
    }
}

struct Hw {
    cpu: String,
    os: String,
    aes: bool,
    sha: bool,
    avx2: bool,
    sse42: bool,
}

#[cfg(target_arch = "x86_64")]
fn cpu_features() -> (bool, bool, bool, bool) {
    (
        is_x86_feature_detected!("aes"),
        is_x86_feature_detected!("sha"),
        is_x86_feature_detected!("avx2"),
        is_x86_feature_detected!("sse4.2"),
    )
}

#[cfg(target_arch = "aarch64")]
fn cpu_features() -> (bool, bool, bool, bool) {
    (
        std::arch::is_aarch64_feature_detected!("aes"),
        std::arch::is_aarch64_feature_detected!("sha2"),
        false,
        false,
    )
}

#[cfg(not(any(target_arch = "x86_64", target_arch = "aarch64")))]
fn cpu_features() -> (bool, bool, bool, bool) {
    (false, false, false, false)
}

fn cpu_model() -> String {
    if let Ok(s) = std::fs::read_to_string("/proc/cpuinfo") {
        for line in s.lines() {
            if line.starts_with("model name") {
                if let Some((_, v)) = line.split_once(':') {
                    return v.trim().to_string();
                }
            }
        }
    }
    if let Ok(o) = std::process::Command::new("sysctl")
        .args(["-n", "machdep.cpu.brand_string"])
        .output()
    {
        if o.status.success() {
            let v = String::from_utf8_lossy(&o.stdout).trim().to_string();
            if !v.is_empty() {
                return v;
            }
        }
    }
    if let Ok(v) = std::env::var("PROCESSOR_IDENTIFIER") {
        return v;
    }
    "Unknown".to_string()
}

fn hw_info() -> Hw {
    let (aes, sha, avx2, sse42) = cpu_features();
    Hw {
        cpu: cpu_model(),
        os: format!("{} ({})", std::env::consts::OS, std::env::consts::ARCH),
        aes,
        sha,
        avx2,
        sse42,
    }
}

fn run_benchmark() -> Vec<(Algo, f64)> {
    let mut data = vec![0u8; BENCH_MB * 1024 * 1024];
    if getrandom::getrandom(&mut data).is_err() {
        // Fallback: cheap xorshift fill
        let mut x: u64 = 0x9E37_79B9_7F4A_7C15;
        for b in data.iter_mut() {
            x ^= x << 13;
            x ^= x >> 7;
            x ^= x << 17;
            *b = x as u8;
        }
    }
    let mut out = Vec::new();
    for algo in ALGOS {
        let t0 = Instant::now();
        let _ = hash_reader(algo, &data[..]);
        out.push((algo, t0.elapsed().as_secs_f64().max(1e-9)));
    }
    out.sort_by(|a, b| a.1.partial_cmp(&b.1).unwrap());
    out
}

fn benchmark_and_choose(t: &T) -> Algo {
    let hw = hw_info();
    let yn = |b: bool| if b { t.hw_yes } else { t.hw_no };
    println!("\n{}", "=".repeat(62));
    println!("  {}", t.hw_header);
    println!("{}", "=".repeat(62));
    println!("  {:<8}: {}", t.hw_cpu, hw.cpu);
    println!("  {:<8}: {}", t.hw_os, hw.os);
    println!("  AES     : {}", if hw.aes { t.hw_aes_yes } else { t.hw_aes_no });
    println!("  SHA     : {}", if hw.sha { t.hw_sha_yes } else { t.hw_sha_no });
    println!("  AVX2    : {}", yn(hw.avx2));
    println!("  SSE4.2  : {}", yn(hw.sse42));

    println!(
        "\n  {}\n",
        fill(t.bench_running, &[("mb", BENCH_MB.to_string())])
    );
    let ranked = run_benchmark();
    let max_spd = BENCH_MB as f64 / ranked[0].1;

    println!("  {}", "-".repeat(58));
    println!(
        "  {:<3} {:<12} {:>8}   {:>10}   Bar",
        "#", t.bench_algo, t.bench_time, t.bench_speed
    );
    println!("  {}", "-".repeat(58));
    for (i, (algo, sec)) in ranked.iter().enumerate() {
        let spd = BENCH_MB as f64 / sec;
        let bar = "█".repeat((spd / max_spd * 26.0) as usize);
        let badge = if i == 0 { t.bench_fastest } else { "" };
        println!(
            "  {:<3} {:<12} {:>7.3}s   {:>8.1} MB/s  {}{}",
            i + 1,
            algo.name(),
            sec,
            spd,
            bar,
            badge
        );
    }
    println!("  {}", "-".repeat(58));

    println!("{}", t.bench_choose);
    for (i, (algo, _)) in ranked.iter().enumerate() {
        println!("    {}) {}", i + 1, algo.name());
    }
    println!(
        "{}",
        fill(t.bench_default, &[("algo", ranked[0].0.name().to_string())])
    );

    let chosen = loop {
        match ask(t.bench_prompt).as_deref() {
            None | Some("") | Some("0") => break ranked[0].0,
            Some(s) => match s.parse::<usize>() {
                Ok(n) if (1..=ranked.len()).contains(&n) => break ranked[n - 1].0,
                _ => println!("{}", t.bench_invalid),
            },
        }
    };
    println!("{}", fill(t.bench_chosen, &[("algo", chosen.upper())]));
    chosen
}

// ════════════════════════════════════════════════════════════════════════════
// 5.  SCAN & COMPARE
// ════════════════════════════════════════════════════════════════════════════

/// relative path -> absolute path
fn scan(folder: &Path) -> BTreeMap<String, PathBuf> {
    let mut map = BTreeMap::new();
    for entry in WalkDir::new(folder).follow_links(true).into_iter().flatten() {
        if !entry.file_type().is_file() {
            continue;
        }
        if let Ok(rel) = entry.path().strip_prefix(folder) {
            map.insert(rel.to_string_lossy().into_owned(), entry.path().to_path_buf());
        }
    }
    map
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum Status {
    Equal,
    Diff,
    Both,
    OnlyA,
    OnlyB,
}

struct Row {
    name_a: String,
    name_b: String,
    hash_a: String,
    hash_b: String,
    path_a: String,
    path_b: String,
    status: Status,
}

#[derive(Default, Clone, Copy)]
struct Counts {
    eq: usize, // Equal (full) or Both (quick)
    diff: usize,
    only_a: usize,
    only_b: usize,
}

fn compare(
    da: &BTreeMap<String, PathBuf>,
    db: &BTreeMap<String, PathBuf>,
    mode: Mode,
    algo: Option<Algo>,
) -> (Vec<Row>, Counts) {
    let names: BTreeSet<&String> = da.keys().chain(db.keys()).collect();
    let mut rows = Vec::with_capacity(names.len());
    let mut c = Counts::default();

    for name in names {
        let pa = da.get(name);
        let pb = db.get(name);
        let (mut ha, mut hb) = (String::new(), String::new());
        if let (Mode::Full, Some(algo)) = (mode, algo) {
            if let Some(p) = pa {
                ha = hash_file(p, algo);
            }
            if let Some(p) = pb {
                hb = hash_file(p, algo);
            }
        }
        let status = match (pa.is_some(), pb.is_some()) {
            (true, true) => match mode {
                Mode::Quick => {
                    c.eq += 1;
                    Status::Both
                }
                Mode::Full => {
                    // An unreadable file can never be called "equal".
                    if ha == hb && ha != UNREADABLE {
                        c.eq += 1;
                        Status::Equal
                    } else {
                        c.diff += 1;
                        Status::Diff
                    }
                }
            },
            (true, false) => {
                c.only_a += 1;
                Status::OnlyA
            }
            _ => {
                c.only_b += 1;
                Status::OnlyB
            }
        };
        rows.push(Row {
            name_a: if pa.is_some() { name.clone() } else { String::new() },
            name_b: if pb.is_some() { name.clone() } else { String::new() },
            hash_a: ha,
            hash_b: hb,
            path_a: pa.map(|p| p.to_string_lossy().into_owned()).unwrap_or_default(),
            path_b: pb.map(|p| p.to_string_lossy().into_owned()).unwrap_or_default(),
            status,
        });
    }
    (rows, c)
}

// ════════════════════════════════════════════════════════════════════════════
// 6.  REPORT LAYOUT (shared by both writers)
// ════════════════════════════════════════════════════════════════════════════

const H_BG: u32 = 0x1F3864;
const H_FG: u32 = 0xFFFFFF;
const SHADE: u32 = 0xEEF2FF;
const WHITE: u32 = 0xFFFFFF;
const GREEN: u32 = 0xC6EFCE;
const RED: u32 = 0xFFC7CE;
const YELLOW: u32 = 0xFFEB9C;
const BLACK: u32 = 0x000000;
const BORDER: u32 = 0xBDBDBD;

#[derive(Clone, Copy, PartialEq, Eq)]
enum Col {
    NameA,
    NameB,
    HashA,
    HashB,
    PathA,
    PathB,
    Status,
}

fn columns(mode: Mode) -> Vec<Col> {
    match mode {
        Mode::Quick => vec![Col::NameA, Col::NameB, Col::PathA, Col::PathB, Col::Status],
        Mode::Full => vec![
            Col::NameA,
            Col::NameB,
            Col::HashA,
            Col::HashB,
            Col::PathA,
            Col::PathB,
            Col::Status,
        ],
    }
}

fn col_header(t: &T, col: Col, algo: Option<Algo>) -> String {
    let a = algo.map(|a| a.upper()).unwrap_or_default();
    match col {
        Col::NameA => t.col_name_a.to_string(),
        Col::NameB => t.col_name_b.to_string(),
        Col::HashA => fill(t.col_hash_a, &[("algo", a)]),
        Col::HashB => fill(t.col_hash_b, &[("algo", a)]),
        Col::PathA => t.col_path_a.to_string(),
        Col::PathB => t.col_path_b.to_string(),
        Col::Status => t.col_status.to_string(),
    }
}

fn status_text(t: &T, s: Status) -> &'static str {
    match s {
        Status::Equal => t.st_equal,
        Status::Diff => t.st_diff,
        Status::Both => t.st_both,
        Status::OnlyA => t.st_only_a,
        Status::OnlyB => t.st_only_b,
    }
}

fn status_bg(s: Status) -> u32 {
    match s {
        Status::Equal | Status::Both => GREEN,
        Status::Diff => RED,
        Status::OnlyA | Status::OnlyB => YELLOW,
    }
}

fn cell_text<'a>(t: &'a T, r: &'a Row, col: Col) -> &'a str {
    match col {
        Col::NameA => &r.name_a,
        Col::NameB => &r.name_b,
        Col::HashA => &r.hash_a,
        Col::HashB => &r.hash_b,
        Col::PathA => &r.path_a,
        Col::PathB => &r.path_b,
        Col::Status => status_text(t, r.status),
    }
}

/// Background colour for a data cell.
fn cell_bg(col: Col, r: &Row, zebra: u32) -> u32 {
    match col {
        Col::Status | Col::HashA | Col::HashB => status_bg(r.status),
        _ => zebra,
    }
}

struct Ctx<'a> {
    t: &'a T,
    src_a: String,
    src_b: String,
    mode: Mode,
    algo: Option<Algo>,
    rows: &'a [Row],
    counts: Counts,
    date: String,
    duration: Duration,
}

impl Ctx<'_> {
    fn mode_label(&self) -> String {
        match (self.mode, self.algo) {
            (Mode::Full, Some(a)) => fill(self.t.sum_mode_full, &[("algo", a.upper())]),
            _ => self.t.sum_mode_quick.to_string(),
        }
    }

    /// Summary lines: (label, value, value-bg, is_number)
    fn summary(&self, fmt_label: &str) -> Vec<(String, String, u32, bool)> {
        let t = self.t;
        let c = self.counts;
        let mut v = vec![
            (
                t.sum_program.to_string(),
                format!("UFCT {}", env!("CARGO_PKG_VERSION")),
                WHITE,
                false,
            ),
            (t.sum_date.to_string(), self.date.clone(), WHITE, false),
            (t.sum_src_a.to_string(), self.src_a.clone(), WHITE, false),
            (t.sum_src_b.to_string(), self.src_b.clone(), WHITE, false),
            (t.sum_format.to_string(), fmt_label.to_string(), WHITE, false),
            (t.sum_mode.to_string(), self.mode_label(), WHITE, false),
            (
                t.sum_duration.to_string(),
                fmt_duration(self.duration, t),
                WHITE,
                false,
            ),
            (String::new(), String::new(), WHITE, false),
            (t.sum_total.to_string(), self.rows.len().to_string(), WHITE, true),
            (t.sum_both.to_string(), c.eq.to_string(), GREEN, true),
        ];
        if self.mode == Mode::Full {
            v.push((t.sum_hash_diff.to_string(), c.diff.to_string(), RED, true));
        }
        v.push((t.sum_only_a.to_string(), c.only_a.to_string(), YELLOW, true));
        v.push((t.sum_only_b.to_string(), c.only_b.to_string(), YELLOW, true));
        v
    }
}

// ════════════════════════════════════════════════════════════════════════════
// 7a.  XLSX WRITER  (rust_xlsxwriter)
// ════════════════════════════════════════════════════════════════════════════

fn xf(bg: u32, fg: u32, bold: bool, center: bool, size: f64) -> Format {
    let mut f = Format::new()
        .set_font_name("Arial")
        .set_font_size(size)
        .set_font_color(Color::RGB(fg))
        .set_background_color(Color::RGB(bg))
        .set_border(FormatBorder::Thin)
        .set_border_color(Color::RGB(BORDER))
        .set_align(FormatAlign::VerticalCenter);
    if bold {
        f = f.set_bold();
    }
    f.set_align(if center { FormatAlign::Center } else { FormatAlign::Left })
}

fn write_xlsx(ctx: &Ctx, out: &Path) -> Res<()> {
    let t = ctx.t;
    let cols = columns(ctx.mode);
    let widths_quick = [36.0, 36.0, 52.0, 52.0, 24.0];
    let widths_full = [36.0, 36.0, 34.0, 34.0, 52.0, 52.0, 24.0];
    let widths: &[f64] = if ctx.mode == Mode::Quick { &widths_quick } else { &widths_full };

    let mut wb = Workbook::new();

    // ── Info sheet (first tab) ───────────────────────────────────────────────────
    {
        let ws = wb.add_worksheet();
        ws.set_name(t.sheet_sum)?;
        ws.set_column_width(0, 34)?;
        ws.set_column_width(1, 75)?;
        ws.set_row_height(0, 20)?;
        let head = xf(H_BG, H_FG, true, false, 10.0);
        ws.write_string_with_format(0, 0, t.sum_title, &head)?;
        ws.write_blank(0, 1, &head)?;

        let lbl = xf(SHADE, BLACK, false, false, 10.0);
        for (i, (label, value, bg, is_num)) in ctx.summary(t.fmt_xlsx).iter().enumerate() {
            let row = (i + 1) as u32;
            ws.set_row_height(row, 20)?;
            let vf = xf(*bg, BLACK, false, false, 10.0).set_align(FormatAlign::Left);
            if label.is_empty() {
                ws.write_blank(row, 0, &lbl)?;
                ws.write_blank(row, 1, &vf)?;
                continue;
            }
            ws.write_string_with_format(row, 0, label, &lbl)?;
            if *is_num {
                ws.write_number_with_format(row, 1, value.parse::<f64>().unwrap_or(0.0), &vf)?;
            } else {
                ws.write_string_with_format(row, 1, value, &vf)?;
            }
        }
    }

    // ── Comparison sheet ────────────────────────────────────────────────
    {
        let ws = wb.add_worksheet();
        ws.set_name(t.sheet_cmp)?;
        ws.set_freeze_panes(1, 0)?;

        let head = xf(H_BG, H_FG, true, true, 10.0);
        ws.set_row_height(0, 28)?;
        for (ci, col) in cols.iter().enumerate() {
            ws.set_column_width(ci as u16, widths[ci])?;
            ws.write_string_with_format(0, ci as u16, col_header(t, *col, ctx.algo), &head)?;
        }

        // Pre-build the formats we need (bg, bold/center)
        let mut cache: BTreeMap<(u32, bool), Format> = BTreeMap::new();
        for (i, r) in ctx.rows.iter().enumerate() {
            let row = (i + 1) as u32;
            let zebra = if i % 2 == 0 { SHADE } else { WHITE };
            ws.set_row_height(row, 15)?;
            for (ci, col) in cols.iter().enumerate() {
                let bg = cell_bg(*col, r, zebra);
                let is_status = *col == Col::Status;
                let fmt = cache
                    .entry((bg, is_status))
                    .or_insert_with(|| xf(bg, BLACK, is_status, is_status, 9.0));
                let text = cell_text(t, r, *col);
                if text.is_empty() {
                    ws.write_blank(row, ci as u16, fmt)?;
                } else {
                    ws.write_string_with_format(row, ci as u16, text, fmt)?;
                }
            }
        }

        let n = ctx.rows.len() as u32;
        if n > 0 {
            ws.autofilter(0, 0, n, (cols.len() - 1) as u16)?;

            // Conditional formatting on the hash columns (C & D): same → green, different → red
            if ctx.mode == Mode::Full {
                let same = ConditionalFormatFormula::new()
                    .set_rule("AND($C2<>\"\",$D2<>\"\",$C2=$D2)")
                    .set_format(Format::new().set_background_color(Color::RGB(GREEN)));
                let differ = ConditionalFormatFormula::new()
                    .set_rule("AND($C2<>\"\",$D2<>\"\",$C2<>$D2)")
                    .set_format(Format::new().set_background_color(Color::RGB(RED)));
                ws.add_conditional_format(1, 2, n, 3, &same)?;
                ws.add_conditional_format(1, 2, n, 3, &differ)?;
            }
        }
    }

    wb.save(out)?;
    Ok(())
}

// ════════════════════════════════════════════════════════════════════════════
// 7b.  ODS WRITER  (hand-written OpenDocument XML inside a zip)
// ════════════════════════════════════════════════════════════════════════════

fn esc(s: &str) -> String {
    let mut o = String::with_capacity(s.len());
    for ch in s.chars() {
        match ch {
            '&' => o.push_str("&amp;"),
            '<' => o.push_str("&lt;"),
            '>' => o.push_str("&gt;"),
            '"' => o.push_str("&quot;"),
            '\'' => o.push_str("&apos;"),
            c if (c as u32) < 0x20 && c != '\t' && c != '\n' && c != '\r' => {}
            c => o.push(c),
        }
    }
    o
}

fn hexcol(c: u32) -> String {
    format!("#{:06X}", c)
}

/// Name of the cell style for a (bg, bold, center, size) combination.
fn sname(bg: u32, bold: bool, center: bool, size: u32) -> String {
    format!(
        "s{:06X}{}{}{}",
        bg,
        if bold { "b" } else { "n" },
        if center { "c" } else { "l" },
        size
    )
}

fn ods_style_xml(bg: u32, fg: u32, bold: bool, center: bool, size: u32) -> String {
    format!(
        concat!(
            r#"<style:style style:name="{name}" style:family="table-cell">"#,
            r#"<style:table-cell-properties fo:background-color="{bg}" fo:border="0.5pt solid {bd}" style:vertical-align="middle"/>"#,
            r#"<style:paragraph-properties fo:text-align="{al}"/>"#,
            r#"<style:text-properties fo:color="{fg}" fo:font-size="{sz}pt" fo:font-family="Arial"{bold}/>"#,
            r#"</style:style>"#
        ),
        name = sname(bg, bold, center, size),
        bg = hexcol(bg),
        bd = hexcol(BORDER),
        al = if center { "center" } else { "start" },
        fg = hexcol(fg),
        sz = size,
        bold = if bold { r#" fo:font-weight="bold""# } else { "" },
    )
}

fn ods_text_cell(text: &str, style: &str) -> String {
    format!(
        r#"<table:table-cell table:style-name="{}" office:value-type="string"><text:p>{}</text:p></table:table-cell>"#,
        style,
        esc(text)
    )
}

fn ods_num_cell(n: &str, style: &str) -> String {
    format!(
        r#"<table:table-cell table:style-name="{}" office:value-type="float" office:value="{}"><text:p>{}</text:p></table:table-cell>"#,
        style, n, n
    )
}

fn write_ods(ctx: &Ctx, out: &Path) -> Res<()> {
    let t = ctx.t;
    let cols = columns(ctx.mode);
    let widths_quick = [8.5, 8.5, 14.0, 14.0, 6.0];
    let widths_full = [8.5, 8.5, 9.5, 9.5, 13.5, 13.5, 6.0];
    let widths: &[f64] = if ctx.mode == Mode::Quick { &widths_quick } else { &widths_full };

    // Collect the styles in use
    let mut styles: BTreeSet<(u32, u32, bool, bool, u32)> = BTreeSet::new();
    styles.insert((H_BG, H_FG, true, true, 10)); // header
    styles.insert((H_BG, H_FG, true, false, 11)); // summary header
    styles.insert((SHADE, BLACK, false, false, 10)); // summary label
    for bg in [SHADE, WHITE, GREEN, RED, YELLOW] {
        styles.insert((bg, BLACK, false, false, 9));
        styles.insert((bg, BLACK, true, true, 9));
        styles.insert((bg, BLACK, false, false, 10));
    }
    let mut auto = String::new();
    for (bg, fg, bold, center, size) in &styles {
        auto.push_str(&ods_style_xml(*bg, *fg, *bold, *center, *size));
    }
    for (i, w) in widths.iter().enumerate() {
        auto.push_str(&format!(
            r#"<style:style style:name="cc{i}" style:family="table-column"><style:table-column-properties style:column-width="{w}cm"/></style:style>"#
        ));
    }
    auto.push_str(r#"<style:style style:name="cs0" style:family="table-column"><style:table-column-properties style:column-width="8.0cm"/></style:style>"#);
    auto.push_str(r#"<style:style style:name="cs1" style:family="table-column"><style:table-column-properties style:column-width="22.0cm"/></style:style>"#);
    auto.push_str(r#"<style:style style:name="rH" style:family="table-row"><style:table-row-properties style:row-height="0.9cm" style:use-optimal-row-height="false"/></style:style>"#);
    auto.push_str(r#"<style:style style:name="rV" style:family="table-row"><style:table-row-properties style:row-height="0.55cm" style:use-optimal-row-height="false"/></style:style>"#);

    // ── Comparison table ────────────────────────────────────────────────
    let mut cmp = String::new();
    cmp.push_str(&format!(r#"<table:table table:name="{}">"#, esc(t.sheet_cmp)));
    for i in 0..cols.len() {
        cmp.push_str(&format!(r#"<table:table-column table:style-name="cc{i}"/>"#));
    }
    let head_style = sname(H_BG, true, true, 10);
    cmp.push_str(r#"<table:table-row table:style-name="rH">"#);
    for col in &cols {
        cmp.push_str(&ods_text_cell(&col_header(t, *col, ctx.algo), &head_style));
    }
    cmp.push_str("</table:table-row>");

    for (i, r) in ctx.rows.iter().enumerate() {
        let zebra = if i % 2 == 0 { SHADE } else { WHITE };
        cmp.push_str(r#"<table:table-row table:style-name="rV">"#);
        for col in &cols {
            let is_status = *col == Col::Status;
            let st = sname(cell_bg(*col, r, zebra), is_status, is_status, 9);
            cmp.push_str(&ods_text_cell(cell_text(t, r, *col), &st));
        }
        cmp.push_str("</table:table-row>");
    }
    cmp.push_str("</table:table>");

    let mut sum = String::new();
    // ── Info table (first tab) ───────────────────────────────────────────────────
    sum.push_str(&format!(r#"<table:table table:name="{}">"#, esc(t.sheet_sum)));
    sum.push_str(r#"<table:table-column table:style-name="cs0"/><table:table-column table:style-name="cs1"/>"#);
    let sum_head = sname(H_BG, true, false, 11);
    sum.push_str(r#"<table:table-row table:style-name="rH">"#);
    sum.push_str(&ods_text_cell(t.sum_title, &sum_head));
    sum.push_str(&ods_text_cell("", &sum_head));
    sum.push_str("</table:table-row>");
    let lbl_style = sname(SHADE, false, false, 10);
    for (label, value, bg, is_num) in ctx.summary(t.fmt_ods) {
        let vs = sname(bg, false, false, 10);
        sum.push_str(r#"<table:table-row table:style-name="rV">"#);
        sum.push_str(&ods_text_cell(&label, &lbl_style));
        if is_num {
            sum.push_str(&ods_num_cell(&value, &vs));
        } else {
            sum.push_str(&ods_text_cell(&value, &vs));
        }
        sum.push_str("</table:table-row>");
    }
    sum.push_str("</table:table>");

    let body = format!("{}{}", sum, cmp);

    let content = format!(
        concat!(
            r#"<?xml version="1.0" encoding="UTF-8"?>"#,
            r#"<office:document-content "#,
            r#"xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" "#,
            r#"xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" "#,
            r#"xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" "#,
            r#"xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" "#,
            r#"xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" "#,
            r#"office:version="1.2">"#,
            r#"<office:automatic-styles>{auto}</office:automatic-styles>"#,
            r#"<office:body><office:spreadsheet>{body}</office:spreadsheet></office:body>"#,
            r#"</office:document-content>"#
        ),
        auto = auto,
        body = body
    );

    let manifest = concat!(
        r#"<?xml version="1.0" encoding="UTF-8"?>"#,
        r#"<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.2">"#,
        r#"<manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.spreadsheet"/>"#,
        r#"<manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>"#,
        r#"</manifest:manifest>"#
    );

    use zip::{write::SimpleFileOptions, CompressionMethod, ZipWriter};
    let mut zip = ZipWriter::new(File::create(out)?);
    // `mimetype` must be the first entry and stored uncompressed.
    zip.start_file(
        "mimetype",
        SimpleFileOptions::default().compression_method(CompressionMethod::Stored),
    )?;
    zip.write_all(b"application/vnd.oasis.opendocument.spreadsheet")?;
    let deflated = SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);
    zip.start_file("META-INF/manifest.xml", deflated)?;
    zip.write_all(manifest.as_bytes())?;
    zip.start_file("content.xml", deflated)?;
    zip.write_all(content.as_bytes())?;
    zip.finish()?;
    Ok(())
}

// ════════════════════════════════════════════════════════════════════════════
// 8.  MAIN
// ════════════════════════════════════════════════════════════════════════════

fn abs(p: &Path) -> PathBuf {
    std::path::absolute(p).unwrap_or_else(|_| p.to_path_buf())
}

fn main() {
    let cli = Cli::parse();

    for folder in [&cli.src_a, &cli.src_b] {
        if !folder.is_dir() {
            eprintln!(
                "ERROR / HATA: '{}' is not a valid folder / geçerli klasör değil.",
                folder.display()
            );
            std::process::exit(1);
        }
    }

    let lang = select_lang(cli.lang);
    let t = lang.t();

    // The report format comes from the extension of the given name, if any.
    let mut fmt_from_name: Option<ReportFormat> = None;
    if let Some(ext) = cli.output.as_ref().and_then(|p| p.extension()) {
        match ext.to_string_lossy().to_lowercase().as_str() {
            "xlsx" => fmt_from_name = Some(ReportFormat::Xlsx),
            "ods" => fmt_from_name = Some(ReportFormat::Ods),
            other => {
                eprintln!("{}", fill(t.err_ext, &[("ext", format!(".{}", other))]));
                std::process::exit(1);
            }
        }
    }

    let mode = cli.mode.unwrap_or_else(|| select_mode(t));
    // Extension in the name wins, then --format, otherwise ask.
    let report_fmt = fmt_from_name
        .or(cli.format)
        .unwrap_or_else(|| select_format(t));
    let algo = if mode == Mode::Full {
        Some(cli.algo.unwrap_or_else(|| benchmark_and_choose(t)))
    } else {
        None
    };

    // Never overwrite an earlier report.
    let out_path = match &cli.output {
        Some(p) if p.extension().is_some() => unique_path(p.clone()),
        Some(p) => unique_path(p.with_extension(report_fmt.ext())),
        None => unique_path(PathBuf::from(default_report_name(report_fmt))),
    };

    // ── Scan & compare (timed) ──────────────────────────────────────────
    let started = Instant::now();
    let date = chrono::Local::now().format("%Y-%m-%d %H:%M:%S").to_string();
    let (abs_a, abs_b) = (abs(&cli.src_a), abs(&cli.src_b));
    println!("\n{}", fill(t.scan_a, &[("path", cli.src_a.display().to_string())]));
    let da = scan(&abs_a);
    println!("{}", fill(t.scan_files, &[("n", da.len().to_string())]));
    println!("{}", fill(t.scan_b, &[("path", cli.src_b.display().to_string())]));
    let db = scan(&abs_b);
    println!("{}", fill(t.scan_files, &[("n", db.len().to_string())]));
    let total: BTreeSet<&String> = da.keys().chain(db.keys()).collect();
    println!("{}", fill(t.scan_total, &[("n", total.len().to_string())]));
    match algo {
        Some(a) => println!("{}", fill(t.scan_hashing, &[("algo", a.upper())])),
        None => println!("{}", t.scan_quick),
    }

    let (rows, counts) = compare(&da, &db, mode, algo);
    let duration = started.elapsed();

    let ctx = Ctx {
        t,
        src_a: abs_a.display().to_string(),
        src_b: abs_b.display().to_string(),
        mode,
        algo,
        rows: &rows,
        counts,
        date,
        duration,
    };

    let (result, fmt_label) = match report_fmt {
        ReportFormat::Xlsx => (write_xlsx(&ctx, &out_path), t.fmt_xlsx),
        ReportFormat::Ods => (write_ods(&ctx, &out_path), t.fmt_ods),
    };
    if let Err(e) = result {
        eprintln!("{}", fill(t.err_write, &[("err", e.to_string())]));
        std::process::exit(1);
    }

    // ── Result ──────────────────────────────────────────────────────────
    let mode_label = match algo {
        Some(a) => fill(t.res_mode_full, &[("algo", a.upper())]),
        None => t.res_mode_quick.to_string(),
    };
    let file_name = out_path
        .file_name()
        .map(|n| n.to_string_lossy().into_owned())
        .unwrap_or_default();
    println!("\n{}", "=".repeat(58));
    println!("{}", fill(t.res_saved, &[("path", file_name)]));
    println!("{}", fill(t.res_format, &[("fmt", fmt_label.to_string())]));
    println!("{}", fill(t.res_mode, &[("mod", mode_label)]));
    println!("{}", fill(t.res_duration, &[("d", fmt_duration(duration, t))]));
    println!("{}", fill(t.res_both, &[("n", counts.eq.to_string())]));
    if mode == Mode::Full {
        println!("{}", fill(t.res_diff, &[("n", counts.diff.to_string())]));
    }
    println!("{}", fill(t.res_only_a, &[("n", counts.only_a.to_string())]));
    println!("{}", fill(t.res_only_b, &[("n", counts.only_b.to_string())]));
    println!("{}\n", "=".repeat(58));
}
