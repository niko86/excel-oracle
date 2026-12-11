//! The Windows backend: Excel through COM, and the verdict is whether a
//! workbook came back.
//!
//! Almost nothing the Mac has to do applies. Excel is not launched by the
//! document and is never asked to show anything, so there is no window to
//! wait for, no dialog to dismiss, no screen to read and no Accessibility
//! permission to hold. With `DisplayAlerts` off Excel does not silently repair
//! a package and does not log having done so — it refuses: `Workbooks.Open`
//! throws, and no workbook appears. That is the whole signal, and four runs of
//! a probe on the lab machine on 2026-09-14 are what established it. The probe
//! was xlsplice's `scripts/windows-probe.ps1`; it was deleted once this backend
//! was signed off against a real Excel, and what it read is in the comments on
//! niko86/xlsplice#15, where the backend was built.
//!
//! **The control is load-bearing.** Every failure of `Open` carries the same
//! `0x800A03EC` and the same exception type, whether the package needs repair,
//! is not there, or is not a package at all. So a throw on its own does not
//! mean "Excel objected to this package"; it means "that open failed". A
//! backend reading a bare throw as [`Verdict::Repair`] would report a locked
//! file or a bad path as a package Excel refused — the oracle *lying* rather
//! than skipping, which is worse than having no oracle. So a package known to
//! be good is opened first, in the same session, and a verdict is only read
//! out of the subject once the control has proved that Excel and the session
//! are working. ADR-0001 records the Mac's version of this mistake from the
//! other side: there, a probe asked a broader question than the suite did.
//!
//! "The lab machine" is the one Windows machine the backend was proved on, and
//! the twenty-two below were xlsplice's oracle cases at the time.
//!
//! Excel's own message is not read, though it would discriminate: Excel
//! describes the failures that are not repairs and says nothing about the one
//! that is. That decides by absence, so any failure Excel also declines to
//! describe would read as a repair, and the descriptions are localised, so it
//! would work here and not on an Excel in another language. It is carried in
//! the answer for diagnosis and decides nothing.
//!
//! One Excel per package, started and quit each time. The probe showed a
//! session surviving three refusals intact, so one Excel could serve the whole
//! suite; that is an optimisation with state to own and a cleanup to get right,
//! and at hundredths of a second an open it is not needed yet.
//!
//! One per package is also what lets the cases run alongside each other here.
//! Nothing is shared between them, none of them takes the screen, and the lab
//! machine ran all twenty-two on 2026-09-14 serialised and then again in
//! parallel, to the same verdicts. The Mac's `--test-threads=1` is a real
//! constraint there and habit here.

use std::path::{Path, PathBuf};
use std::process::Command;

use crate::{CONTROL, Protection, Ran, Verdict, Where, answered_clean, protections, read};

pub(crate) fn opened_by(at: &Where, package: &Path) -> Verdict {
    match said_by(at, package, "") {
        Err(verdict) => verdict,
        Ok(said) => read(said.trim()),
    }
}

/// Run [`asking`]'s script over the control and `package`, with `then` run
/// while the package is open, and give back everything it printed: the
/// verdict's line first, and whatever `then` added after it.
fn said_by(at: &Where, package: &Path, then: &str) -> Result<String, Verdict> {
    // Before Excel is troubled at all. A package that cannot be read is a
    // fault in the harness rather than a verdict about a package, and it is
    // exactly the confusion the control exists to prevent — caught here more
    // cheaply and said more plainly.
    if let Err(err) = std::fs::File::open(package) {
        return Err(Verdict::Unavailable(format!(
            "the package cannot be read, so there is nothing to ask Excel about: {} ({err})",
            package.display()
        )));
    }
    // The control is written out fresh for each asking, into a directory of
    // its own: Excel writes an owner file beside a workbook it opens, and two
    // cases running alongside each other must not share one.
    let control = Control::written().map_err(|why| {
        Verdict::Unavailable(format!("the control package could not be written: {why}"))
    })?;

    powershell(&asking(at, control.path(), package, then))
        .map_err(|why| Verdict::Unavailable(format!("could not ask Excel: {why}")))
}

/// [`protection`](crate::protection) on Windows: the same script as [`opened_by`]'s, the control
/// first, and once the package has opened the ranges asked about through
/// COM, one line each after the verdict's. A range COM will not answer for
/// says so on its line, which [`protections`] then refuses by the cell's name.
pub(crate) fn protection_by(
    at: &Where,
    package: &Path,
    cells: &[&str],
) -> Result<Vec<Protection>, Verdict> {
    let listed: Vec<String> = cells.iter().map(|cell| format!("'{cell}'")).collect();
    let then = format!(
        r#"
            $sheet = $opened.Worksheets.Item(1)
            foreach ($cell in @({listed})) {{
                try {{
                    $range = $sheet.Range($cell)
                    $said += "`n$cell $($range.Locked) $($range.FormulaHidden)"
                }} catch {{
                    $said += "`n$cell unanswered $($_.Exception.Message)"
                }}
            }}"#,
        listed = listed.join(", ")
    );
    let said = said_by(at, package, &then)?;
    let (verdict, rest) = said.trim().split_once('\n').unwrap_or((said.trim(), ""));
    answered_clean(read(verdict.trim()), || protections(rest, cells))
}

/// The script that opens the control and then the package, and prints the one
/// line [`read`] turns into a verdict — the same line the Mac's watcher
/// prints, so one parser serves both.
///
/// `then` is more PowerShell, run while the package is open: it may add lines
/// to `$said` after the verdict's, which is how a question asked of the open
/// workbook gets its answer out.
fn asking(at: &Where, control: &Path, package: &Path, then: &str) -> String {
    format!(
        r#"$ErrorActionPreference = 'Stop'
try {{
    $excel = New-Object -ComObject {program}
}} catch {{
    Write-Output "unavailable Excel is not installed, or is the Store build, which has no COM interface: $($_.Exception.Message)"
    exit
}}
$excel.Visible = $false
$excel.DisplayAlerts = $false
$excel.AskToUpdateLinks = $false
$said = ''
try {{
    $control = $null
    try {{ $control = $excel.Workbooks.Open('{control}') }} catch {{ }}
    if (-not $control) {{
        $said = 'unavailable the control package did not open, so it is Excel or this session that is wrong rather than the package under test'
    }} else {{
        $control.Close($false)
        $opened = $null
        $why = ''
        try {{ $opened = $excel.Workbooks.Open('{package}') }} catch {{ $why = $_.Exception.Message }}
        if ($opened) {{
            $said = 'clean ' + $opened.Name{then}
            $opened.Close($false)
        }} else {{
            $said = 'repair ' + $why
        }}
    }}
}} finally {{
    try {{ $excel.Quit() }} catch {{ }}
    try {{ [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null }} catch {{ }}
}}
Write-Output $said
"#,
        program = at.as_str(),
        control = single_quoted(control),
        package = single_quoted(package),
        then = then,
    )
}

/// A path as the body of a PowerShell single-quoted string, where the only
/// character with a meaning is the quote itself and it is escaped by doubling.
///
/// Single quotes rather than double, because a single-quoted string
/// interpolates nothing: a versioned template may be called `Report
/// [v12].xlsm`, and a package could as easily hold a `$`.
fn single_quoted(path: &Path) -> String {
    path.display().to_string().replace('\'', "''")
}

/// Run a PowerShell script and give back what it printed.
///
/// `-NoProfile` because a profile is the machine's and not the suite's, and
/// one that prints would be read as the answer.
fn powershell(script: &str) -> Result<String, String> {
    let out = Command::new("powershell")
        .args([
            "-NoProfile",
            "-ExecutionPolicy",
            "Bypass",
            "-Command",
            script,
        ])
        .output()
        .map_err(|err| format!("could not run powershell: {err}"))?;
    if out.status.success() {
        return Ok(String::from_utf8_lossy(&out.stdout).into_owned());
    }
    Err(String::from_utf8_lossy(&out.stderr).trim().to_owned())
}

/// [`ran`](crate::ran) is not built for Windows yet. It is the Mac's first
/// (niko86/vbasplice#34), and Windows follows in niko86/vbasplice#35, where
/// it is proved the first time it runs; until then it is no answer, and says
/// so, rather than a guess at what COM would do.
pub(crate) fn ran_by(_at: &Where, _package: &Path, _function: &str) -> Result<Ran, Verdict> {
    Err(Verdict::Unavailable(
        "ran is not built for Windows yet (niko86/vbasplice#35)".to_owned(),
    ))
}

/// The control package, written where Excel can open it, and taken away
/// with the directory it was written into when this is dropped.
struct Control {
    dir: PathBuf,
    path: PathBuf,
}

impl Control {
    /// [`CONTROL`]'s bytes, in a directory no other asking shares: this
    /// process's, and numbered within it.
    fn written() -> std::io::Result<Self> {
        use std::sync::atomic::{AtomicUsize, Ordering};
        static NEXT: AtomicUsize = AtomicUsize::new(0);

        let dir = std::env::temp_dir().join(format!(
            "excel-oracle-control-{}-{}",
            std::process::id(),
            NEXT.fetch_add(1, Ordering::Relaxed)
        ));
        std::fs::create_dir_all(&dir)?;
        let path = dir.join("control.xlsx");
        let control = Control { dir, path };
        std::fs::write(&control.path, CONTROL)?;
        Ok(control)
    }

    fn path(&self) -> &Path {
        &self.path
    }
}

impl Drop for Control {
    fn drop(&mut self) {
        let _ = std::fs::remove_dir_all(&self.dir);
    }
}
