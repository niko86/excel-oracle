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

use crate::{
    CONTROL, Protection, Ran, Verdict, Where, answered_clean, protections, ran_from, read, tracing,
};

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
/// characters with a meaning are the quotes, each escaped by doubling.
///
/// Single quotes rather than double, because a single-quoted string
/// interpolates nothing: a versioned template may be called `Report
/// [v12].xlsm`, and a package could as easily hold a `$`.
fn single_quoted(path: &Path) -> String {
    single_quoted_text(&path.display().to_string())
}

/// Text as the body of a PowerShell single-quoted string. PowerShell takes
/// any of four characters for the quote, the plain one and three curly ones,
/// so each is doubled, which PowerShell reads back as the one character.
fn single_quoted_text(text: &str) -> String {
    let mut quoted = String::with_capacity(text.len());
    for c in text.chars() {
        if matches!(c, '\'' | '\u{2018}' | '\u{2019}' | '\u{201A}' | '\u{201B}') {
            quoted.push(c);
        }
        quoted.push(c);
    }
    quoted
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

/// [`ran`](crate::ran) on Windows: the package opened as
/// [`opened`](crate::opened) opens it, and while it is open, `function` run
/// by a formula in a cell of a sheet added for the purpose, as on the Mac
/// (ADR-0002).
///
/// COM's `Application.Run` would return the value directly, but the Mac
/// showed a runtime error under the equivalent command opening VBA's modal
/// error window, and an Excel nobody can see has nobody to close it. A
/// formula that fails just shows an error value in its cell.
///
/// Nothing presses *Enable Macros*. Microsoft documents that a workbook
/// opened through automation runs its macros without asking
/// (`AutomationSecurity`), but that has not been seen here, and neither has
/// what Windows does with a project that will not load; so whatever the
/// cell says is the answer, and niko86/vbasplice#46 settles both.
pub(crate) fn ran_by(at: &Where, package: &Path, function: &str) -> Result<Ran, Verdict> {
    let said = said_by(at, package, &running(function))?;
    if tracing() {
        eprintln!("oracle: {function} said {said:?}");
    }
    ran_said(&said)
}

/// The PowerShell [`ran_by`] runs while the package is open: add a sheet,
/// write `=function()` into its first cell, and add one line to `$said`.
///
/// `returned` and the cell's `Value2` as text, or `failed` and what the cell
/// shows when `Value2` is an error. COM hands a cell's error value over as a
/// 32-bit integer and every other value as text, a double, a boolean or
/// nothing, so whether the function failed is read from the type and never
/// from what the cell shows: a function returning the text `#VALUE!` is a
/// value. A step Excel refuses, such as adding a sheet to a workbook whose
/// structure is protected, is `unanswered` and what Excel said, which
/// [`ran_said`] takes for no answer. `Calculate` returns a value, and
/// PowerShell prints any value nobody takes, ahead of the verdict's line, so
/// it is taken.
fn running(function: &str) -> String {
    format!(
        r#"
            try {{
                $sheet = $opened.Worksheets.Add()
                $cell = $sheet.Range('A1')
                $cell.Formula = '{formula}'
                $null = $cell.Calculate()
                $value = $cell.Value2
                if ($value -is [int]) {{
                    $said += "`nfailed " + $cell.Text
                }} else {{
                    $said += "`nreturned " + $value
                }}
            }} catch {{
                $said += "`nunanswered " + $_.Exception.Message
            }}"#,
        formula = single_quoted_text(&format!("={function}()")),
    )
}

/// What [`ran_by`]'s script printed, read into an answer: the verdict's line
/// first, and only after a clean open the run's line, which [`ran_from`]
/// reads as it does the Mac's. Only the line's end is taken off the value,
/// so a value that ends in a space keeps it.
fn ran_said(said: &str) -> Result<Ran, Verdict> {
    let said = said.trim_end_matches(['\r', '\n']);
    let (verdict, rest) = said.split_once('\n').unwrap_or((said, ""));
    answered_clean(read(verdict.trim()), || ran_from(rest))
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

#[cfg(test)]
mod tests {
    use super::*;

    /// What the script printed is the verdict's line and then the run's, and
    /// a package Excel opened clean answers what its function did: the value
    /// it returned, kept whole, or the error value its cell showed.
    #[test]
    fn a_clean_open_answers_what_the_function_did() {
        assert_eq!(
            ran_said("clean returns-old.xlsm\nreturned old\r\n"),
            Ok(Ran::Returned("old".to_owned()))
        );
        assert_eq!(
            ran_said("clean returns-old.xlsm\nreturned two words \r\n"),
            Ok(Ran::Returned("two words ".to_owned())),
            "only the line's end is taken off the value"
        );
        assert_eq!(
            ran_said("clean returns-old.xlsm\nfailed #NAME?\r\n"),
            Ok(Ran::Failed("#NAME?".to_owned()))
        );
    }

    /// Short of a clean open the verdict is the answer, and nothing the
    /// script printed after it is read.
    #[test]
    fn a_package_that_needed_repair_answers_repair() {
        assert_eq!(
            ran_said("repair Excel cannot open the file\r\n"),
            Err(Verdict::Repair)
        );
    }

    /// Anything else is no answer, carrying what was printed, rather than a
    /// guess at what it meant: a run line the script never prints, none at
    /// all, a step Excel would not take, and a verdict line no backend prints.
    #[test]
    fn output_that_is_neither_is_no_answer_and_carries_the_text() {
        for (said, quoted) in [
            ("clean a.xlsm\nran old\r\n", "ran old"),
            ("clean a.xlsm\r\n", "about the run: "),
            (
                "clean a.xlsm\nunanswered Add method of Sheets class failed\r\n",
                "Add method of Sheets class failed",
            ),
            ("Exception calling Open\r\n", "Exception calling Open"),
        ] {
            let Err(Verdict::Unavailable(why)) = ran_said(said) else {
                panic!("{said:?} is not an answer")
            };
            assert!(why.contains(quoted), "{why}");
        }
    }

    /// The name is written into the formula inside a PowerShell string with
    /// no interpolation, and a quote in it, of any of the four kinds
    /// PowerShell takes for one, is doubled so that it cannot end the
    /// string. `ran` lets only a plain name through, so this is the second
    /// fence, not the first.
    #[test]
    fn the_function_is_written_into_a_single_quoted_formula() {
        assert!(running("Probe").contains("$cell.Formula = '=Probe()'"));
        for quote in ['\'', '\u{2018}', '\u{2019}', '\u{201A}', '\u{201B}'] {
            let doubled = format!("'=a{quote}{quote}b()'");
            assert!(running(&format!("a{quote}b")).contains(&doubled), "{quote}");
        }
    }
}
