//! The `corpus-sweep` and `corpus-probe` commands.

use std::ffi::OsString;
use std::io::{BufRead, BufReader, Read, Write};
use std::path::{Path, PathBuf};
use std::process::{Command, Stdio};
use std::sync::Mutex;
use std::sync::atomic::{AtomicUsize, Ordering};
use std::time::{Duration, Instant};

use excel_oracle::{
    SWEEP_STAGES, SweepFile, SweepStage, SweepStatus, discover_workbooks, probe_workbook,
    sha256_hex, summarize_sweep,
};

const USAGE_EXIT: i32 = 2;

fn usage(message: &str) -> ! {
    eprintln!("excel-oracle: {message}");
    std::process::exit(USAGE_EXIT);
}

fn fail(message: &str) -> ! {
    eprintln!("excel-oracle: {message}");
    std::process::exit(1);
}

fn flag_value(args: &mut dyn Iterator<Item = OsString>, flag: &str) -> OsString {
    args.next()
        .unwrap_or_else(|| usage(&format!("missing value for {flag}")))
}

fn number_value(args: &mut dyn Iterator<Item = OsString>, flag: &str) -> usize {
    flag_value(args, flag)
        .to_str()
        .and_then(|value| value.parse().ok())
        .filter(|&value| value > 0)
        .unwrap_or_else(|| usage(&format!("{flag} expects a positive integer")))
}

/// The value of `--stage`, which is one of the stages after the first.
fn stage_value(args: &mut dyn Iterator<Item = OsString>) -> String {
    flag_value(args, "--stage")
        .into_string()
        .ok()
        .filter(|name| SWEEP_STAGES[1..].contains(&name.as_str()))
        .unwrap_or_else(|| usage(&format!("--stage expects one of {:?}", &SWEEP_STAGES[1..])))
}

fn password_value(args: &mut dyn Iterator<Item = OsString>) -> String {
    flag_value(args, "--password")
        .into_string()
        .unwrap_or_else(|_| usage("--password expects Unicode text"))
}

/// Probes one file and prints the producer and every finished stage as JSON lines.
pub fn corpus_probe(mut args: impl Iterator<Item = OsString>) {
    let mut file = None;
    let mut output = None;
    let mut only = Vec::new();
    let mut passwords = Vec::new();
    while let Some(arg) = args.next() {
        match arg.to_str() {
            Some("--file") => file = Some(PathBuf::from(flag_value(&mut args, "--file"))),
            Some("--output-dir") => {
                output = Some(PathBuf::from(flag_value(&mut args, "--output-dir")));
            }
            Some("--stage") => only.push(stage_value(&mut args)),
            Some("--password") => passwords.push(password_value(&mut args)),
            _ => usage("corpus-probe accepts --file, --output-dir, --stage, and --password"),
        }
    }
    let file = file.unwrap_or_else(|| usage("missing required --file"));
    let bytes = std::fs::read(&file)
        .unwrap_or_else(|error| fail(&format!("cannot read {}: {error}", file.display())));
    let emit = |value: serde_json::Value| {
        let mut stdout = std::io::stdout().lock();
        let _ = writeln!(stdout, "{value}");
        let _ = stdout.flush();
    };
    probe_workbook(
        &bytes,
        &passwords,
        output.as_deref(),
        &only,
        |producer| emit(serde_json::json!({ "producer": producer })),
        |stage| emit(serde_json::json!(stage)),
    );
}

fn probe_in_child(
    executable: &Path,
    path: &Path,
    output: Option<&Path>,
    only: &[String],
    passwords: &[String],
    limit: Duration,
) -> SweepFile {
    let bytes = std::fs::read(path).unwrap_or_default();
    let mut result = SweepFile {
        path: path.to_string_lossy().into_owned(),
        sha256: sha256_hex(&bytes),
        bytes: bytes.len(),
        producer: String::new(),
        stages: Vec::new(),
    };
    let mut command = Command::new(executable);
    command.arg("corpus-probe").arg("--file").arg(path);
    for stage in only {
        command.arg("--stage").arg(stage);
    }
    for password in passwords {
        command.arg("--password").arg(password);
    }
    if let Some(output) = output {
        let directory = output.join(&result.sha256[..16]);
        if let Err(error) = std::fs::create_dir_all(&directory) {
            fail(&format!("cannot create {}: {error}", directory.display()));
        }
        command.arg("--output-dir").arg(directory);
    }
    let mut child = command
        .stdin(Stdio::null())
        .stdout(Stdio::piped())
        .stderr(Stdio::piped())
        .spawn()
        .unwrap_or_else(|error| fail(&format!("cannot start a probe process: {error}")));
    let stdout = child.stdout.take().expect("piped probe stdout");
    let mut stderr = child.stderr.take().expect("piped probe stderr");
    let lines = std::thread::spawn(move || {
        BufReader::new(stdout)
            .lines()
            .map_while(Result::ok)
            .collect::<Vec<_>>()
    });
    let errors = std::thread::spawn(move || {
        let mut text = Vec::new();
        let _ = stderr.read_to_end(&mut text);
        String::from_utf8_lossy(&text).into_owned()
    });
    let started = Instant::now();
    let exit = loop {
        match child.try_wait() {
            Ok(Some(status)) => break Some(status),
            Ok(None) if started.elapsed() > limit => {
                let _ = child.kill();
                let _ = child.wait();
                break None;
            }
            Ok(None) => std::thread::sleep(Duration::from_millis(5)),
            Err(error) => fail(&format!("cannot wait for a probe process: {error}")),
        }
    };
    for line in lines.join().unwrap_or_default() {
        if let Ok(stage) = serde_json::from_str::<SweepStage>(&line) {
            result.stages.push(stage);
        } else if let Ok(value) = serde_json::from_str::<serde_json::Value>(&line)
            && let Some(producer) = value["producer"].as_str()
        {
            result.producer = producer.to_string();
        }
    }
    let errors = errors.join().unwrap_or_default();
    let dead = match exit {
        None => Some((
            SweepStatus::TimedOut,
            format!("exceeded {} seconds", limit.as_secs()),
        )),
        Some(status) if !status.success() => Some((
            SweepStatus::Crashed,
            errors
                .lines()
                .filter(|line| !line.trim().is_empty() && !line.starts_with("note:"))
                .take(2)
                .collect::<Vec<_>>()
                .join(" "),
        )),
        Some(_) => None,
    };
    let mut stages = SWEEP_STAGES.into_iter().filter(|stage| {
        *stage == "open" || only.is_empty() || only.iter().any(|name| name == stage)
    });
    if let Some((status, message)) = dead
        && let Some(stage) = stages.nth(result.stages.len())
    {
        result.stages.push(SweepStage {
            stage: stage.to_string(),
            status,
            message,
            calculation: None,
            fit: None,
            millis: u64::try_from(started.elapsed().as_millis()).unwrap_or(u64::MAX),
        });
    }
    result
}

/// Probes every workbook below the roots in its own process and prints the summary.
pub fn corpus_sweep(mut args: impl Iterator<Item = OsString>) {
    let mut roots = Vec::new();
    let mut details = None;
    let mut output = None;
    let mut jobs = std::thread::available_parallelism().map_or(1, usize::from);
    let mut limit = 60;
    let mut only = Vec::new();
    let mut passwords = Vec::new();
    while let Some(arg) = args.next() {
        match arg.to_str() {
            Some("--root") => roots.push(PathBuf::from(flag_value(&mut args, "--root"))),
            Some("--details") => details = Some(PathBuf::from(flag_value(&mut args, "--details"))),
            Some("--output-dir") => {
                output = Some(PathBuf::from(flag_value(&mut args, "--output-dir")));
            }
            Some("--jobs") => jobs = number_value(&mut args, "--jobs"),
            Some("--timeout-seconds") => limit = number_value(&mut args, "--timeout-seconds"),
            Some("--stage") => only.push(stage_value(&mut args)),
            Some("--password") => passwords.push(password_value(&mut args)),
            _ => usage(
                "corpus-sweep accepts --root, --details, --output-dir, --jobs, --stage, \
                 --password, and --timeout-seconds",
            ),
        }
    }
    if roots.is_empty() {
        usage("at least one --root is required");
    }
    let files = discover_workbooks(&roots)
        .unwrap_or_else(|error| fail(&format!("cannot list the corpus: {error}")));
    let executable = std::env::current_exe()
        .unwrap_or_else(|error| fail(&format!("cannot locate the probe executable: {error}")));
    let limit = Duration::from_secs(limit as u64);
    let next = AtomicUsize::new(0);
    let results = Mutex::new(Vec::with_capacity(files.len()));
    std::thread::scope(|scope| {
        for _ in 0..jobs.min(files.len().max(1)) {
            scope.spawn(|| {
                while let Some(path) = files.get(next.fetch_add(1, Ordering::Relaxed)) {
                    let result = probe_in_child(
                        &executable,
                        path,
                        output.as_deref(),
                        &only,
                        &passwords,
                        limit,
                    );
                    results.lock().expect("sweep results").push(result);
                }
            });
        }
    });
    let mut results = results.into_inner().expect("sweep results");
    results.sort_by(|left, right| left.path.cmp(&right.path));
    if let Some(details) = details {
        let lines = results
            .iter()
            .map(|file| serde_json::to_string(file).expect("sweep records serialize") + "\n")
            .collect::<String>();
        std::fs::write(&details, lines)
            .unwrap_or_else(|error| fail(&format!("cannot write {}: {error}", details.display())));
    }
    let stages = match only.len() {
        0 => SWEEP_STAGES.len(),
        named => named + 1,
    };
    let summary = summarize_sweep(&results, stages);
    println!(
        "{}",
        serde_json::to_string_pretty(&summary).expect("sweep summary serializes")
    );
}
