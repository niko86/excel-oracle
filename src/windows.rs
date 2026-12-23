//! The Windows backend: Excel and Word through COM, and the verdict is
//! whether a workbook or a document came back. Word is in its own section,
//! at the end; everything before it was learnt of Excel, and holds for Word
//! where that section says so.
//!
//! Almost nothing the Mac has to do applies. Excel is not launched by the
//! document and is never asked to show anything, so there is no window to
//! wait for, no verdict to read off the screen and no Accessibility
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
//! So each failure that is not the package's is caught in its own place, and
//! only what is left is [`Verdict::Repair`]:
//!
//! - **Before Excel:** a package that cannot be read at all.
//! - **By the control:** an Excel or a session that is broken.
//! - **After the package's open throws:** a package another program holds
//!   open for writing, found by an open that shares only reading, and
//!   [`Verdict::Unavailable`] (#15). Never before Excel: Excel opens a
//!   read-only copy of a package another COM Excel holds, and answers right.
//! - **Only then:** [`Verdict::Repair`].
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
//!
//! ## The guard
//!
//! Not asking Excel to show anything is not the same as Excel showing
//! nothing. A module Visual Basic cannot load stops the load behind Visual
//! Basic's own prompt, which `DisplayAlerts` does not reach because it is not
//! Excel's: *An error occurred while loading 'Module1'. Do you want to
//! continue loading the project?*, titled *Microsoft Visual Basic for
//! Applications*, with *Yes*, *No* and *Help*. It came up on every open of
//! `fails-to-load.xlsm`, once a case, in an Excel nobody could see, and the
//! COM call that opened the package waited behind it until the owner pressed
//! *Yes* by hand (#8, recorded on Excel 16.0.20527.20194 on 2026-12-14).
//!
//! So while PowerShell drives Excel, a thread here looks at the windows of
//! Excel's process four times a second (the [`Guard`]). Each case's guard
//! looks only at its own Excel, so cases can still run alongside each other.
//! As on the Mac, the looking is one thing and the deciding another:
//! [`look`](screen::look) reads each window's title, class, words and
//! buttons, and [`guarding`] decides, given one window and nothing else, so
//! the rule is tested on every platform.
//!
//! - Visual Basic's load failure is answered *Yes*, the button pressed by hand
//!   in #8, which let the run go on to the same `#NAME?` in the cell. It is
//!   recognised as a dialog whose buttons are exactly *Yes*, *No* and *Help*
//!   by their control ids, which a message box keeps in every language, and
//!   whose title starts *Microsoft Visual Basic*, as it did in English and in
//!   French (#11). Its words are in Excel's language and decide nothing. *Yes*
//!   is pressed by its id. The words are kept, and are what
//!   [`ran`](crate::ran) answers, without the question, as on the Mac.
//! - Any other window left up for [`LEFT_UP`] is one nobody is there to
//!   answer. Nothing is pressed on a guess: Excel is ended, which frees the
//!   COM call waiting on it, and the answer is [`Verdict::Unavailable`] with
//!   the window's title and words, so the run goes on and says plainly what
//!   stopped it.
//!
//! *No* has not been tried here. The Mac presses it, and Excel there then
//! offers to repair the workbook; whatever Windows does after it has not been
//! seen, and *Yes* has.
//!
//! ## Word
//!
//! Word is asked the same way: its control first, in the same session, then
//! the package, with the guard over Word's process, and a throw over the
//! package read as [`Verdict::Repair`] only once the control has opened. A
//! probe on Word 16.0.20625 (Microsoft 365, Windows 11) on 2026-12-22 settled
//! how Word signals a package it would repair (#26). Each package was opened
//! read-only, without repair, after the control had opened clean:
//!
//! - With `DisplayAlerts` at `wdAlertsNone`, `control/needs-repair.docx`
//!   threw at once, `0x800A16A0`, saying *The file appears to be corrupted.*
//!   A document that is not well-formed XML threw `0x800A1401`, saying *Word
//!   experienced an error trying to open the file.*, and a path with no file
//!   at it threw `0x800A1436`, saying *Sorry, we couldn't find your file. Was
//!   it moved, renamed, or deleted?* No window came up for any of them.
//! - With `DisplayAlerts` at `wdAlertsAll`, the repair case and the one that
//!   is not well-formed each put up a window of class `NUIDialog` titled
//!   *Microsoft Word*, whose words and buttons Windows does not give up, and
//!   `Open` waited behind it until the probe ended Word twenty seconds later.
//!
//! So alerts are off, and the throw is the whole signal, as it is for Excel.
//! Word's codes differ by failure where Excel's do not, but they decide
//! nothing here, for the reason Excel's message decides nothing: a verdict by
//! code would read any failure whose code was never seen as a repair, or as
//! not one. What Word said is carried for diagnosis, and
//! [`Verdict::Repair`] carries no words on Windows, since a throw's message
//! is COM's account and nothing Word showed. A package another program holds
//! for writing opened clean, read-only; held and needing repair it still
//! threw, and [`held_elsewhere`] makes that no answer, as for Excel (#15).
//!
//! Word gives no window handle through COM, so the script names Word's
//! window by setting `Application.Caption` to a mark of its own, and the
//! window is found by that caption and the class `OpusApp`, which the probe
//! saw it take while Word was hidden. Each `New-Object` started a Word of
//! its own, so the Word that is quit is never somebody else's. The guard
//! leaves `OpusApp` as it leaves `XLMAIN`, and with alerts on it ended Word
//! behind its `NUIDialog` and the answer was [`Verdict::Unavailable`] naming
//! it, which is all it can do with a window it cannot read.

use std::collections::{HashMap, HashSet};
use std::fmt;
use std::io::{BufRead, BufReader, Read};
use std::path::Path;
use std::process::{Command, Stdio};
use std::sync::Arc;
use std::sync::atomic::{AtomicBool, Ordering};
use std::thread::{self, JoinHandle};
use std::time::{Duration, Instant};

use crate::{
    Application, Control, Ran, Reading, Verdict, Where, load_failure, ran_from, read, tracing,
    unanswered,
};

/// How long a window may stay up before the [`Guard`] takes it for one
/// nobody is there to answer. Visual Basic's prompt in #8 was up from the
/// moment the package began to load, so this is not a wait for Excel to
/// finish something; it is room for a window that comes and goes by itself.
const LEFT_UP: Duration = Duration::from_secs(10);

/// How often the [`Guard`] looks.
const EVERY: Duration = Duration::from_millis(250);

/// The control ids of a message box's *Yes*, *No* and *Help*, the same in
/// every language.
const IDYES: i32 = 6;
const IDNO: i32 = 7;
const IDHELP: i32 = 9;

/// The class of a dialog, a message box among them.
const DIALOG: &str = "#32770";

/// How the title of Visual Basic's prompt begins in every language seen:
/// *for Applications* in English and *pour Applications* in French follow.
const VISUAL_BASIC: &str = "Microsoft Visual Basic";

/// The class of Excel's own top-level windows, the application's and each
/// workbook's. They are Excel at work, not something asking, so the guard
/// never takes one for a prompt.
const EXCEL_WINDOW: &str = "XLMAIN";

/// The class of Word's own top-level window, which the script finds by the
/// caption it gave it, and which the guard leaves as it does Excel's.
const WORD_WINDOW: &str = "OpusApp";

pub(crate) fn opened_by(application: Application, at: &Where, package: &Path) -> Verdict {
    match said_by(application, at, package, "") {
        Err(verdict) => verdict,
        Ok(_) => Verdict::Clean,
    }
}

/// What came of a package that opened clean.
#[derive(Debug, PartialEq)]
struct Opened {
    /// The lines the script added while the package was open, without the
    /// verdict's.
    said: String,
    /// What Visual Basic said about a project it could not load, when the
    /// [`Guard`] answered that.
    would_not_load: Option<String>,
}

/// Run [`asking`]'s script for `application` over its control and
/// `package`, with `then` run while the package is open, and give back what
/// `then` said. Short of a clean open, the verdict is the answer.
fn said_by(
    application: Application,
    at: &Where,
    package: &Path,
    then: &str,
) -> Result<Opened, Verdict> {
    let name = application.name();
    // Before the application is troubled at all. A package that cannot be
    // read is a fault in the harness rather than a verdict about a package,
    // and it is exactly the confusion the control exists to prevent — caught
    // here more cheaply and said more plainly.
    if let Err(err) = std::fs::File::open(package) {
        return Err(Verdict::Unavailable(format!(
            "the package cannot be read, so there is nothing to ask {name} about: {} ({err})",
            package.display()
        )));
    }
    // The control is written out fresh for each asking, into a directory of
    // its own: Excel writes an owner file beside a workbook it opens, and two
    // cases running alongside each other must not share one.
    let control = Control::written(application).map_err(|why| {
        Verdict::Unavailable(format!("the control package could not be written: {why}"))
    })?;

    let asked = powershell(&asking(application, at, control.path(), package, then))
        .map_err(|why| Verdict::Unavailable(format!("could not ask {name}: {why}")))?;
    if let Some(window) = asked.guarded.ended {
        return Err(Verdict::Unavailable(format!(
            "{name} stopped behind a window nobody was there to answer, so it was ended: {window}"
        )));
    }
    // Here, so that `opened`, `protection` and `ran` all answer it: a throw
    // over a package another program holds is no answer, not a repair.
    if let Some(verdict) = held_elsewhere(application, asked.said.trim(), package, || held(package))
    {
        return Err(verdict);
    }
    Ok(Opened {
        said: after_the_verdict(&asked.said)?.to_owned(),
        would_not_load: asked.guarded.would_not_load,
    })
}

/// What the script printed after the verdict's line, where that line says the
/// package opened clean, and otherwise the verdict.
///
/// Only the last line's end is taken off what follows: a cell that shows
/// nothing is its name and a tab, and a function may return a value that ends
/// in a space.
fn after_the_verdict(said: &str) -> Result<&str, Verdict> {
    let said = said.trim_start();
    let (verdict, rest) = said.split_once('\n').unwrap_or((said, ""));
    match read(verdict.trim()) {
        Verdict::Clean => Ok(rest.trim_end_matches(['\r', '\n'])),
        other => Err(other),
    }
}

/// What the script's `said` comes to when the package's open threw and
/// another program holds the package for writing: no answer, naming the
/// package and keeping what the application said, on one line. `None`
/// wherever `said` means what [`read`] makes of it.
///
/// Only a throw (`repair`) asks `held`, so a package that opened is never
/// opened again to see (#15).
fn held_elsewhere(
    application: Application,
    said: &str,
    package: &Path,
    held: impl FnOnce() -> bool,
) -> Option<Verdict> {
    let ("repair", it_said) = said.split_once(' ')? else {
        return None;
    };
    let name = application.name();
    held().then(|| {
        Verdict::Unavailable(format!(
            "another program has the package open, so {name} could not open it: {} ({name} said: {})",
            package.display(),
            it_said.split_whitespace().collect::<Vec<_>>().join(" ")
        ))
    })
}

/// Whether another program holds `package` open for writing: an open for
/// reading that shares only reading fails with `ERROR_SHARING_VIOLATION`
/// (32). Any other error decides nothing.
#[cfg(target_os = "windows")]
fn held(package: &Path) -> bool {
    use std::os::windows::fs::OpenOptionsExt;

    const FILE_SHARE_READ: u32 = 1;
    const ERROR_SHARING_VIOLATION: i32 = 32;
    std::fs::OpenOptions::new()
        .read(true)
        .share_mode(FILE_SHARE_READ)
        .open(package)
        .is_err_and(|err| err.raw_os_error() == Some(ERROR_SHARING_VIOLATION))
}

/// Off Windows nothing is held: this is compiled everywhere so that it is
/// checked everywhere, and only ever run there.
#[cfg(not(target_os = "windows"))]
fn held(_package: &Path) -> bool {
    false
}

impl Reading {
    /// What gives it of `$range`, as text, in COM's words.
    fn asked_of_range(self) -> &'static str {
        match self {
            Reading::Protection => r#""$($range.Locked) $($range.FormulaHidden)""#,
            Reading::Shown => "$range.Text",
            Reading::R1c1 => "$range.FormulaR1C1",
        }
    }
}

/// The questions about cells on Windows: the same script as [`opened_by`]'s,
/// the control first, and once the package has opened what `reading` names of
/// each cell, one line each. Nothing is told to calculate. A range COM will
/// not answer for says so on its line with no tab, which the reading of the
/// lines then refuses by the cell's name.
pub(crate) fn cells_by(
    at: &Where,
    package: &Path,
    cells: &[&str],
    reading: Reading,
) -> Result<String, Verdict> {
    let then = asking_of_cells(cells, reading);
    said_by(Application::Excel, at, package, &then).map(|opened| opened.said)
}

/// The PowerShell [`cells_by`] runs while the package is open.
fn asking_of_cells(cells: &[&str], reading: Reading) -> String {
    let listed: Vec<String> = cells
        .iter()
        .map(|cell| format!("'{}'", single_quoted_text(cell)))
        .collect();
    format!(
        r#"
            $sheet = $opened.Worksheets.Item(1)
            foreach ($cell in @({listed})) {{
                try {{
                    $range = $sheet.Range($cell)
                    $said += "`n$cell`t" + {property}
                }} catch {{
                    $said += "`n$cell unanswered $($_.Exception.Message)"
                }}
            }}"#,
        listed = listed.join(", "),
        property = reading.asked_of_range()
    )
}

/// The script that opens the control and then the package, and prints the one
/// line [`read`] turns into a verdict.
///
/// `then` is more PowerShell, run while the package is open: it may add lines
/// to `$said` after the verdict's, which is how a question asked of the open
/// workbook gets its answer out.
///
/// Before any of that it says which application it started, on a line of its
/// own and at once, so that [`powershell`] can set the [`Guard`] over its
/// process while the script is still running ([`started`]): `excel` and the
/// handle of Excel's window, or `word` and the caption the script gave
/// Word's, since Word gives no handle through COM. It is inside the `try`,
/// so an application that will not say is still quit.
///
/// The two differ only in how each is told to stay quiet, how a package is
/// opened and closed, and how each is quit, which is what [`Dialect`] holds.
fn asking(
    application: Application,
    at: &Where,
    control: &Path,
    package: &Path,
    then: &str,
) -> String {
    let dialect = Dialect::of(application);
    let open = |path: &Path| dialect.open.replace("{path}", &single_quoted(path));
    format!(
        r#"$ErrorActionPreference = 'Stop'
try {{
    $app = New-Object -ComObject {program}
}} catch {{
    Write-Output "unavailable {name} is not installed, or is the Store build, which has no COM interface: $($_.Exception.Message)"
    exit
}}
{quiet}
$said = ''
try {{
    {say}
    $control = $null
    try {{ $control = {open_control} }} catch {{ }}
    if (-not $control) {{
        $said = 'unavailable the control package did not open, so it is {name} or this session that is wrong rather than the package under test'
    }} else {{
        $control.{close}
        $opened = $null
        $why = ''
        try {{ $opened = {open_package} }} catch {{ $why = $_.Exception.Message }}
        if ($opened) {{
            $said = 'clean ' + $opened.Name{then}
            $opened.{close}
        }} else {{
            $said = 'repair ' + $why
        }}
    }}
}} finally {{
    try {{ $app.{quit} }} catch {{ }}
    try {{ [System.Runtime.InteropServices.Marshal]::ReleaseComObject($app) | Out-Null }} catch {{ }}
}}
Write-Output $said
"#,
        program = at.as_str(),
        name = application.name(),
        quiet = dialect.quiet,
        say = dialect.say,
        open_control = open(control),
        open_package = open(package),
        close = dialect.close,
        quit = dialect.quit,
        then = then,
    )
}

/// What [`asking`]'s script says to Excel or to Word where the two differ.
struct Dialect {
    /// Told before anything is opened, so that nothing is shown and nothing
    /// asked.
    quiet: &'static str,
    /// The line that says which application started, for [`started`].
    say: &'static str,
    /// The call that opens `{path}`.
    open: &'static str,
    /// The call, on an opened package, that closes it without saving.
    close: &'static str,
    /// The call that quits the application without saving.
    quit: &'static str,
}

impl Dialect {
    fn of(application: Application) -> Self {
        match application {
            Application::Excel => Dialect {
                quiet: "$app.Visible = $false\n$app.DisplayAlerts = $false\n$app.AskToUpdateLinks = $false",
                say: r#"[Console]::Out.WriteLine("excel $($app.Hwnd)")"#,
                open: "$app.Workbooks.Open('{path}')",
                close: "Close($false)",
                quit: "Quit()",
            },
            // `DisplayAlerts = 0` is `wdAlertsNone`. With alerts on, the
            // probe for #26 saw Word put up a prompt over a package it would
            // repair and the open wait behind it; with them off the open
            // throws. `Documents.Open`'s arguments by place: the path, no
            // conversion dialog, read-only, not added to the recent files,
            // no passwords, no revert, the format Word chooses, the encoding
            // Word chooses, not visible, `OpenAndRepair` off, the direction
            // Word chooses, no encoding dialog. `Quit` takes its
            // `SaveChanges` by reference, and `0` is `wdDoNotSaveChanges`.
            Application::Word => Dialect {
                quiet: "$app.Visible = $false\n$app.DisplayAlerts = 0\n$m = [Type]::Missing",
                say: "$mark = 'office-oracle-' + [guid]::NewGuid()\n    $app.Caption = $mark\n    [Console]::Out.WriteLine(\"word $mark\")",
                open: "$app.Documents.Open('{path}', $false, $true, $false, '', '', $false, '', '', 0, $m, $false, $false, $m, $true)",
                close: "Close(0)",
                quit: "Quit([ref]0)",
            },
        }
    }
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

/// What a script printed, and what the [`Guard`] did while it ran.
struct Asked {
    said: String,
    guarded: Guarded,
}

/// Run a PowerShell script and give back what it printed, with the
/// [`Guard`] over Excel from the moment the script says which Excel it
/// started until the script is done.
///
/// `-NoProfile` because a profile is the machine's and not the suite's, and
/// one that prints would be read as the answer.
///
/// The first line is read as it comes, which is why the output is a pipe
/// read here rather than collected at the end. Everything is read as bytes
/// and made text after, as before, so a message in the console's code page
/// is kept rather than refused.
fn powershell(script: &str) -> Result<Asked, String> {
    let mut child = Command::new("powershell")
        .args([
            "-NoProfile",
            "-ExecutionPolicy",
            "Bypass",
            "-Command",
            script,
        ])
        .stdin(Stdio::null())
        .stdout(Stdio::piped())
        .stderr(Stdio::piped())
        .spawn()
        .map_err(|err| format!("could not run powershell: {err}"))?;
    let mut errors = child.stderr.take().expect("stderr is piped");
    let errors = thread::spawn(move || {
        let mut said = Vec::new();
        let _ = errors.read_to_end(&mut said);
        said
    });
    let mut out = BufReader::new(child.stdout.take().expect("stdout is piped"));

    let mut first = Vec::new();
    let read_first = out.read_until(b'\n', &mut first);
    let started = started(&String::from_utf8_lossy(&first));
    let window = started.as_ref().and_then(|started| match started {
        Started::Window(window) => Some(*window),
        Started::Titled(caption) => screen::titled(WORD_WINDOW, caption),
    });
    let guard = match (&started, window.and_then(screen::process_of)) {
        (Some(started), Some(process)) => Some(Guard::over(process, started.name())),
        (Some(started), None) => {
            if tracing() {
                eprintln!("oracle: no process has the window of {started:?}, so nothing guards it");
            }
            None
        }
        (None, _) => None,
    };
    let mut said = match started {
        Some(_) => Vec::new(),
        None => first,
    };
    let read_rest = out.read_to_end(&mut said);
    let status = child.wait();
    let guarded = guard.map(Guard::stood_down).unwrap_or_default();
    let errors = errors.join().unwrap_or_default();

    // What the guard did comes first: the window it ended the application
    // over is the reason for whatever the script then made of losing it.
    if guarded.ended.is_some() {
        return Ok(Asked {
            said: String::from_utf8_lossy(&said).into_owned(),
            guarded,
        });
    }
    read_first
        .and(read_rest)
        .map_err(|err| format!("could not read what powershell printed: {err}"))?;
    let status = status.map_err(|err| format!("powershell did not finish: {err}"))?;
    if !status.success() {
        return Err(String::from_utf8_lossy(&errors).trim().to_owned());
    }
    Ok(Asked {
        said: String::from_utf8_lossy(&said).into_owned(),
        guarded,
    })
}

/// Which application [`asking`]'s script started, as its first line says.
#[derive(Debug, Clone, PartialEq, Eq)]
enum Started {
    /// Excel, and the handle of its window.
    Window(isize),
    /// Word, and the caption the script gave its window, which is how the
    /// window is found: Word gives no handle through COM.
    Titled(String),
}

impl Started {
    /// What a message calls the application.
    fn name(&self) -> &'static str {
        match self {
            Started::Window(_) => Application::Excel.name(),
            Started::Titled(_) => Application::Word.name(),
        }
    }
}

/// What the line [`asking`]'s script prints first says it started, or
/// nothing when that line is not it: the application never started, and the
/// line is the verdict's.
fn started(line: &str) -> Option<Started> {
    let line = line.trim();
    if let Some(handle) = line.strip_prefix("excel ") {
        return handle.trim().parse().ok().map(Started::Window);
    }
    let caption = line.strip_prefix("word ")?.trim();
    (!caption.is_empty()).then(|| Started::Titled(caption.to_owned()))
}

/// One of Excel's windows, as a look found it.
#[derive(Debug, Clone, PartialEq, Eq, Default)]
struct Window {
    handle: isize,
    /// Its title, empty where it has none.
    title: String,
    /// Its window class: `#32770` for a dialog, [`EXCEL_WINDOW`] for Excel's
    /// own.
    class: String,
    /// The text of everything in it that is not a button, in order.
    words: Vec<String>,
    buttons: Vec<Button>,
}

/// A button in a [`Window`]: its control id and its label, with the `&`
/// that marks its access key.
#[derive(Debug, Clone, PartialEq, Eq, Default)]
struct Button {
    handle: isize,
    id: i32,
    label: String,
}

impl Window {
    /// Its words as one line, each run of spaces and line ends made one
    /// space, since what Excel answers is read a line at a time.
    fn said(&self) -> String {
        self.words
            .iter()
            .flat_map(|words| words.split_whitespace())
            .collect::<Vec<_>>()
            .join(" ")
    }

    /// Whether it is Visual Basic's prompt about a module it cannot load: a
    /// dialog titled *Microsoft Visual Basic…* whose buttons are exactly
    /// *Yes*, *No* and *Help*, by their ids. Its title goes on in Excel's
    /// language and its words are all in it, so neither is read further
    /// (#11).
    fn is_visual_basic_prompt(&self) -> bool {
        let mut ids: Vec<i32> = self.buttons.iter().map(|button| button.id).collect();
        ids.sort_unstable();
        self.class == DIALOG && self.title.starts_with(VISUAL_BASIC) && ids == [IDYES, IDNO, IDHELP]
    }
}

impl fmt::Display for Window {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        let buttons: Vec<String> = self
            .buttons
            .iter()
            .map(|button| button.label.replace('&', ""))
            .collect();
        write!(
            f,
            "'{}' ({}) saying \"{}\" with [{}]",
            self.title,
            self.class,
            self.said(),
            buttons.join(", ")
        )
    }
}

/// Whether `window` is the application's own, Excel's or Word's: the
/// application at work, never something asking.
fn is_own(window: &Window) -> bool {
    window.class == EXCEL_WINDOW || window.class == WORD_WINDOW
}

/// What the [`Guard`] does about one window.
#[derive(Debug, Clone, PartialEq, Eq)]
enum Next {
    /// Nothing yet.
    Wait,
    /// Press this button, and keep what the window said.
    Press(Button, String),
    /// End Excel: this window will not go, and nobody is there to answer it.
    End,
}

/// The rule for a window the [`Guard`] has seen, given how long it has been
/// up and whether it has been pressed already.
///
/// Visual Basic's load failure is answered *Yes*, once; any other window,
/// and that one if pressing did not take it away, is waited on for
/// [`LEFT_UP`] and then ended. Excel's own windows are left.
fn guarding(window: &Window, up_for: Duration, pressed: bool) -> Next {
    if is_own(window) {
        return Next::Wait;
    }
    if !pressed && window.is_visual_basic_prompt() {
        if let Some(yes) = window.buttons.iter().find(|button| button.id == IDYES) {
            return Next::Press(yes.clone(), window.said());
        }
    }
    match up_for >= LEFT_UP {
        true => Next::End,
        false => Next::Wait,
    }
}

/// What the [`Guard`] did, once it stood down.
#[derive(Debug, Clone, PartialEq, Eq, Default)]
struct Guarded {
    /// What Visual Basic said about a project it could not load, when it
    /// said so and was answered.
    would_not_load: Option<String>,
    /// The window Excel was ended over, described.
    ended: Option<String>,
}

/// Looks at the windows of Excel's process while the script runs, and acts
/// on each by [`guarding`]: the one rule for every window, from the moment
/// it is first seen.
///
/// Only Excel's. PowerShell's own process is not looked at: a console
/// window Windows puts down to it would be taken for a prompt and the run
/// ended for nothing.
struct Guard {
    done: Arc<AtomicBool>,
    looking: JoinHandle<Guarded>,
}

impl Guard {
    /// Start looking at the windows of the Excel that is process `excel`.
    fn over(excel: u32, name: &'static str) -> Self {
        let done = Arc::new(AtomicBool::new(false));
        let looking = {
            let done = Arc::clone(&done);
            thread::spawn(move || guard(excel, name, &done))
        };
        Guard { done, looking }
    }

    /// Stop looking, and say what was done.
    fn stood_down(self) -> Guarded {
        self.done.store(true, Ordering::Relaxed);
        self.looking.join().unwrap_or_default()
    }
}

fn guard(excel: u32, name: &str, done: &AtomicBool) -> Guarded {
    let mut seen: HashMap<isize, Instant> = HashMap::new();
    let mut pressed: HashSet<isize> = HashSet::new();
    let mut guarded = Guarded::default();
    while !done.load(Ordering::Relaxed) {
        let look = screen::look(excel);
        let now = Instant::now();
        // A handle that has gone may come back as another window, which is
        // then seen for the first time.
        seen.retain(|handle, _| look.iter().any(|window| window.handle == *handle));
        pressed.retain(|handle| seen.contains_key(handle));
        for window in &look {
            let since = *seen.entry(window.handle).or_insert_with(|| {
                if tracing() && !is_own(window) {
                    eprintln!("oracle: {name} showed {window}");
                }
                now
            });
            match guarding(window, now - since, pressed.contains(&window.handle)) {
                Next::Wait => {}
                Next::Press(button, said) => {
                    if tracing() {
                        eprintln!("oracle: pressed {} on {window}", button.label);
                    }
                    screen::press(window, &button);
                    pressed.insert(window.handle);
                    guarded.would_not_load = Some(said);
                }
                Next::End => {
                    if tracing() {
                        eprintln!("oracle: ended {name}, which was showing {window}");
                    }
                    end(excel);
                    guarded.ended = Some(window.to_string());
                    return guarded;
                }
            }
        }
        thread::sleep(EVERY);
    }
    guarded
}

/// End the Excel the [`Guard`] watches, which frees the COM call waiting on
/// it: the script then goes on to quit an Excel that is gone, and says so.
fn end(excel: u32) {
    let _ = Command::new("taskkill")
        .args(["/F", "/PID", &excel.to_string()])
        .output();
}

/// Windows' own reading of its windows, through `user32`. The looking and
/// the pressing are here; what a look means is [`guarding`]'s, which needs
/// none of this.
#[cfg(target_os = "windows")]
mod screen {
    use super::{Button, Window};

    type Hwnd = isize;
    type Each = unsafe extern "system" fn(Hwnd, isize) -> i32;

    const WM_GETTEXT: u32 = 0x000D;
    const WM_GETTEXTLENGTH: u32 = 0x000E;
    const WM_COMMAND: u32 = 0x0111;
    const SMTO_ABORTIFHUNG: u32 = 0x0002;
    /// How long a window has to say its text before it is taken to have none.
    const ANSWER_WITHIN_MS: u32 = 500;

    #[link(name = "user32")]
    unsafe extern "system" {
        fn FindWindowW(class: *const u16, title: *const u16) -> Hwnd;
        fn EnumWindows(each: Each, with: isize) -> i32;
        fn EnumChildWindows(parent: Hwnd, each: Each, with: isize) -> i32;
        fn GetWindowThreadProcessId(window: Hwnd, process: *mut u32) -> u32;
        fn IsWindowVisible(window: Hwnd) -> i32;
        fn GetClassNameW(window: Hwnd, name: *mut u16, room: i32) -> i32;
        fn GetDlgCtrlID(window: Hwnd) -> i32;
        fn SendMessageTimeoutW(
            window: Hwnd,
            message: u32,
            w: usize,
            l: isize,
            flags: u32,
            timeout: u32,
            result: *mut usize,
        ) -> isize;
        fn PostMessageW(window: Hwnd, message: u32, w: usize, l: isize) -> i32;
    }

    /// The process that owns `window`.
    pub(super) fn process_of(window: Hwnd) -> Option<u32> {
        let mut process = 0;
        // SAFETY: `process` is a valid place for one u32, and an invalid
        // handle is answered with 0, not undefined behaviour.
        unsafe { GetWindowThreadProcessId(window, &mut process) };
        (process != 0).then_some(process)
    }

    /// The top-level window of class `class` titled `title`, seen or not.
    pub(super) fn titled(class: &str, title: &str) -> Option<Hwnd> {
        let wide = |text: &str| text.encode_utf16().chain([0]).collect::<Vec<u16>>();
        let (class, title) = (wide(class), wide(title));
        // SAFETY: both are nul-terminated and outlive the call.
        let window = unsafe { FindWindowW(class.as_ptr(), title.as_ptr()) };
        (window != 0).then_some(window)
    }

    /// Every visible top-level window of process `excel`, read.
    pub(super) fn look(excel: u32) -> Vec<Window> {
        gathered(None)
            .into_iter()
            // SAFETY: any handle may be asked about; a stale one says no.
            .filter(|&handle| unsafe { IsWindowVisible(handle) } != 0)
            .filter(|&handle| process_of(handle) == Some(excel))
            .map(window)
            .collect()
    }

    /// Press `button` in `window`, as a click on it would: the dialog is told
    /// the button was clicked. Posted, so a window that never takes it does
    /// not hold the guard.
    pub(super) fn press(window: &Window, button: &Button) {
        // BN_CLICKED is 0, so the high word is empty and the low word is the
        // button's id.
        let w = (button.id as u16) as usize;
        // SAFETY: posting a message holds no pointer; a stale handle fails.
        unsafe { PostMessageW(window.handle, WM_COMMAND, w, button.handle) };
    }

    fn window(handle: Hwnd) -> Window {
        let mut words = Vec::new();
        let mut buttons = Vec::new();
        for child in gathered(Some(handle)) {
            let text = text_of(child);
            if text.trim().is_empty() {
                continue;
            }
            match class_of(child).as_str() {
                "Button" => buttons.push(Button {
                    handle: child,
                    // SAFETY: any handle may be asked about.
                    id: unsafe { GetDlgCtrlID(child) },
                    label: text,
                }),
                _ => words.push(text),
            }
        }
        Window {
            handle,
            title: text_of(handle),
            class: class_of(handle),
            words,
            buttons,
        }
    }

    /// The top-level windows, or the windows within `parent`.
    fn gathered(parent: Option<Hwnd>) -> Vec<Hwnd> {
        unsafe extern "system" fn each(handle: Hwnd, into: isize) -> i32 {
            // SAFETY: `into` is the `Vec` below, alive for the whole
            // enumeration and touched by nothing else meanwhile.
            unsafe { (*(into as *mut Vec<Hwnd>)).push(handle) };
            1
        }
        let mut handles: Vec<Hwnd> = Vec::new();
        let into = &mut handles as *mut Vec<Hwnd> as isize;
        // SAFETY: `each` matches the callback's signature and only pushes
        // onto `handles`, which outlives the call.
        unsafe {
            match parent {
                None => EnumWindows(each, into),
                Some(parent) => EnumChildWindows(parent, each, into),
            }
        };
        handles
    }

    fn class_of(handle: Hwnd) -> String {
        let mut name = [0u16; 256];
        // SAFETY: the buffer's room is what is passed.
        let n = unsafe { GetClassNameW(handle, name.as_mut_ptr(), name.len() as i32) };
        String::from_utf16_lossy(&name[..n.max(0) as usize])
    }

    /// A window's text, asked of the window itself so that a control in
    /// another process answers, and given up on if it does not answer soon.
    fn text_of(handle: Hwnd) -> String {
        let mut length = 0usize;
        // SAFETY: `length` is a valid place for the result.
        let asked = unsafe {
            SendMessageTimeoutW(
                handle,
                WM_GETTEXTLENGTH,
                0,
                0,
                SMTO_ABORTIFHUNG,
                ANSWER_WITHIN_MS,
                &mut length,
            )
        };
        if asked == 0 || length == 0 {
            return String::new();
        }
        let mut text = vec![0u16; length + 1];
        let mut copied = 0usize;
        // SAFETY: the buffer holds `length + 1` units, which is what is
        // passed as its room; Windows copies at most that, with the nul.
        let asked = unsafe {
            SendMessageTimeoutW(
                handle,
                WM_GETTEXT,
                text.len(),
                text.as_mut_ptr() as isize,
                SMTO_ABORTIFHUNG,
                ANSWER_WITHIN_MS,
                &mut copied,
            )
        };
        if asked == 0 {
            return String::new();
        }
        String::from_utf16_lossy(&text[..copied.min(length)])
    }
}

/// No windows to read off Windows: this is compiled everywhere so that it
/// is checked everywhere, and only ever run there.
#[cfg(not(target_os = "windows"))]
mod screen {
    use super::{Button, Window};

    pub(super) fn process_of(_window: isize) -> Option<u32> {
        None
    }

    pub(super) fn titled(_class: &str, _title: &str) -> Option<isize> {
        None
    }

    pub(super) fn look(_excel: u32) -> Vec<Window> {
        Vec::new()
    }

    pub(super) fn press(_window: &Window, _button: &Button) {}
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
/// (`AutomationSecurity`), and `returns-old.xlsm` answering `"old"` on
/// Windows is what says it does (niko86/vbasplice#46).
///
/// A project Visual Basic cannot load is the one thing read from anywhere but
/// the cell: the [`Guard`] answers Visual Basic's prompt, and its words are
/// the answer, as on the Mac. The cell would say `#NAME?` in English, a
/// function Excel cannot find, which is true and says less (#6, #8).
pub(crate) fn ran_by(at: &Where, package: &Path, function: &str) -> Result<Ran, Verdict> {
    let opened = said_by(Application::Excel, at, package, &running(function))?;
    if tracing() {
        eprintln!("oracle: {function} said {:?}", opened.said);
    }
    ran_said(&opened)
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

/// What running a function in a package opened clean came to, read by
/// [`ran_from`] as the Mac's is.
///
/// What Visual Basic said about a project it could not load is the answer in
/// place of the run's line, without the question it asked, as
/// [`load_failure`] keeps it on the Mac.
fn ran_said(opened: &Opened) -> Result<Ran, Verdict> {
    match &opened.would_not_load {
        Some(words) => Ok(Ran::Failed(load_failure(words))),
        None => ran_from(&opened.said).map_err(unanswered),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    /// What `ran` answers when the script printed `said`, and Visual Basic
    /// said `would_not_load` while it ran.
    fn ran_after(said: &str, would_not_load: Option<&str>) -> Result<Ran, Verdict> {
        ran_said(&Opened {
            said: after_the_verdict(said)?.to_owned(),
            would_not_load: would_not_load.map(str::to_owned),
        })
    }

    /// What follows the verdict's line is given back with only its last line's
    /// end taken off, so that a last cell that shows nothing keeps the tab that
    /// says so; short of a clean open there is only the verdict.
    #[test]
    fn what_follows_a_clean_open_keeps_a_last_cell_that_shows_nothing() {
        assert_eq!(
            after_the_verdict("clean a.xlsx\r\nA1\t 1 \nE1\t\r\n"),
            Ok("A1\t 1 \nE1\t")
        );
        assert_eq!(after_the_verdict("clean a.xlsx\r\n"), Ok(""));
        assert_eq!(
            after_the_verdict("unavailable no control\r\nA1\t1\r\n"),
            Err(Verdict::Unavailable("no control".to_owned()))
        );
    }

    /// Each question about cells asks COM for its own property, and prints the
    /// cell and a tab before it.
    #[test]
    fn each_question_about_cells_asks_for_its_own_property() {
        for (reading, property) in [
            (Reading::Shown, "$range.Text"),
            (Reading::R1c1, "$range.FormulaR1C1"),
            (
                Reading::Protection,
                r#""$($range.Locked) $($range.FormulaHidden)""#,
            ),
        ] {
            let script = asking_of_cells(&["A1", "B2"], reading);
            assert!(script.contains("@('A1', 'B2')"), "{script}");
            assert!(
                script.contains(&format!("\"`n$cell`t\" + {property}\n")),
                "{script}"
            );
        }
    }

    /// What the script printed is the verdict's line and then the run's, and
    /// a package Excel opened clean answers what its function did: the value
    /// it returned, kept whole, or the error value its cell showed.
    #[test]
    fn a_clean_open_answers_what_the_function_did() {
        assert_eq!(
            ran_after("clean returns-old.xlsm\nreturned old\r\n", None),
            Ok(Ran::Returned("old".to_owned()))
        );
        assert_eq!(
            ran_after("clean returns-old.xlsm\nreturned two words \r\n", None),
            Ok(Ran::Returned("two words ".to_owned())),
            "only the line's end is taken off the value"
        );
        assert_eq!(
            ran_after("clean returns-old.xlsm\nfailed #NAME?\r\n", None),
            Ok(Ran::Failed("#NAME?".to_owned()))
        );
    }

    /// Short of a clean open the verdict is the answer, and nothing the
    /// script printed after it is read.
    #[test]
    fn a_package_that_needed_repair_answers_repair() {
        assert_eq!(
            ran_after("repair Excel cannot open the file\r\n", None),
            Err(Verdict::Repair(None))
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
            let Err(Verdict::Unavailable(why)) = ran_after(said, None) else {
                panic!("{said:?} is not an answer")
            };
            assert!(why.contains(quoted), "{why}");
        }
    }

    /// After a clean open, what Visual Basic said about a project it could
    /// not load is the answer, without the question, whatever the cell said;
    /// short of a clean open the verdict still is.
    #[test]
    fn a_project_that_would_not_load_answers_what_visual_basic_said() {
        assert_eq!(
            ran_after(
                "clean fails-to-load.xlsm\nfailed #NAME?\r\n",
                Some(WILL_NOT_LOAD_WORDS)
            ),
            Ok(Ran::Failed(
                "An error occurred while loading 'Module1'.".to_owned()
            ))
        );
        assert_eq!(
            ran_after(
                "clean fails-to-load.xlsm\nfailed #NOM?\r\n",
                Some(WILL_NOT_LOAD_FRENCH)
            ),
            Ok(Ran::Failed(
                "Une erreur s'est produite au cours du chargement de 'Module1'.".to_owned()
            ))
        );
        assert_eq!(
            ran_after(
                "repair Excel cannot open the file\r\n",
                Some(WILL_NOT_LOAD_WORDS)
            ),
            Err(Verdict::Repair(None))
        );
    }

    /// What Visual Basic's prompt says in English, as the guard reads it:
    /// one line, each run of spaces one space.
    const WILL_NOT_LOAD_WORDS: &str =
        "An error occurred while loading 'Module1'. Do you want to continue loading the project?";

    /// The same in French, from an Excel whose display language is French.
    const WILL_NOT_LOAD_FRENCH: &str = "Une erreur s'est produite au cours du chargement de \
         'Module1'. Voulez-vous continuer le chargement du projet ?";

    /// Visual Basic's prompt as #11 recorded it in English, two plain spaces
    /// between its sentences.
    fn will_not_load() -> Window {
        Window {
            handle: 7,
            title: "Microsoft Visual Basic for Applications".to_owned(),
            class: "#32770".to_owned(),
            words: vec![
                "An error occurred while loading 'Module1'.  Do you want to continue loading \
                 the project?"
                    .to_owned(),
            ],
            buttons: vec![button(6, "&Yes"), button(7, "&No"), button(9, "Help")],
        }
    }

    /// The same prompt as #11 recorded it from a French Excel. Its buttons
    /// follow Windows' language, which was English.
    fn will_not_load_in_french() -> Window {
        Window {
            title: "Microsoft Visual Basic pour Applications".to_owned(),
            words: vec![
                "Une erreur s'est produite au cours du chargement de 'Module1'.  Voulez-vous \
                 continuer le chargement du projet ?"
                    .to_owned(),
            ],
            ..will_not_load()
        }
    }

    fn button(id: i32, label: &str) -> Button {
        Button {
            handle: 100 + id as isize,
            id,
            label: label.to_owned(),
        }
    }

    /// Visual Basic's load failure is answered *Yes*, found by its control
    /// id, and its words are kept as one line.
    #[test]
    fn visual_basics_load_failure_is_answered_yes_and_its_words_kept() {
        assert_eq!(
            guarding(&will_not_load(), Duration::ZERO, false),
            Next::Press(button(6, "&Yes"), WILL_NOT_LOAD_WORDS.to_owned())
        );
    }

    /// *Yes* is found by its id and never by its label, which is in
    /// Windows' language.
    #[test]
    fn yes_is_the_button_whose_id_is_yes_whatever_it_is_labelled() {
        let mut prompt = will_not_load();
        prompt.buttons = vec![button(7, "&Yes"), button(6, "&Ja"), button(9, "Hilfe")];
        assert_eq!(
            guarding(&prompt, Duration::ZERO, false),
            Next::Press(button(6, "&Ja"), WILL_NOT_LOAD_WORDS.to_owned())
        );
    }

    /// The prompt from a French Excel is answered *Yes* too, and its words
    /// kept. Nothing that recognises it is in Excel's language: its class,
    /// its buttons' ids, and the start of its title, which in French goes on
    /// *pour Applications* (#11). Its words only say what the answer carries.
    #[test]
    fn visual_basics_load_failure_is_answered_yes_in_any_language() {
        assert_eq!(
            guarding(&will_not_load_in_french(), Duration::ZERO, false),
            Next::Press(button(6, "&Yes"), WILL_NOT_LOAD_FRENCH.to_owned())
        );
    }

    /// A window the rule does not know is never pressed. It is left for
    /// [`LEFT_UP`] and then Excel is ended; so is the load failure when
    /// pressing *Yes* did not take it away, and Visual Basic's title on
    /// anything but a dialog whose buttons are *Yes*, *No* and *Help*, and
    /// those buttons under any other title, such as Excel's own message box.
    #[test]
    fn a_window_left_up_is_ended_and_never_pressed_on_a_guess() {
        let unknown = Window {
            handle: 8,
            title: "Microsoft Excel".to_owned(),
            class: "#32770".to_owned(),
            words: vec!["Something nobody has seen.".to_owned()],
            buttons: vec![button(1, "OK"), button(2, "Cancel")],
        };
        let mut no_yes = will_not_load();
        no_yes.buttons.retain(|button| button.id != IDYES);
        let mut more = will_not_load();
        more.buttons.push(button(2, "Cancel"));
        let mut excels = will_not_load();
        excels.title = "Microsoft Excel".to_owned();
        let mut not_a_dialog = will_not_load();
        not_a_dialog.class = "ThunderDFrame".to_owned();
        for (window, pressed) in [
            (&unknown, false),
            (&will_not_load(), true),
            (&will_not_load_in_french(), true),
            (&no_yes, false),
            (&more, false),
            (&excels, false),
            (&not_a_dialog, false),
        ] {
            assert_eq!(
                guarding(window, Duration::ZERO, pressed),
                Next::Wait,
                "{window}"
            );
            assert_eq!(
                guarding(window, LEFT_UP - EVERY, pressed),
                Next::Wait,
                "{window}"
            );
            assert_eq!(guarding(window, LEFT_UP, pressed), Next::End, "{window}");
        }
    }

    /// Excel's own windows are Excel at work, and are never ended over
    /// however long they are up.
    #[test]
    fn excels_own_windows_are_left() {
        let excel = Window {
            handle: 9,
            title: "Book1 - Excel".to_owned(),
            class: EXCEL_WINDOW.to_owned(),
            ..Window::default()
        };
        assert_eq!(guarding(&excel, LEFT_UP * 10, false), Next::Wait);
    }

    /// A window ended over is described by its title, class, words and
    /// buttons, which is what the answer then carries.
    #[test]
    fn a_window_is_described_by_its_title_class_words_and_buttons() {
        assert_eq!(
            will_not_load().to_string(),
            format!(
                "'Microsoft Visual Basic for Applications' (#32770) saying \
                 \"{WILL_NOT_LOAD_WORDS}\" with [Yes, No, Help]"
            )
        );
    }

    /// The script's first line is Excel's window when Excel started, and
    /// otherwise it is the verdict's line and no window.
    #[test]
    fn the_first_line_names_excels_window_or_is_the_verdict() {
        assert_eq!(started("excel 1312\r\n"), Some(Started::Window(1312)));
        assert_eq!(started("excel -2147\r\n"), Some(Started::Window(-2147)));
        assert_eq!(started("unavailable Excel is not installed\r\n"), None);
        assert_eq!(started("excel \r\n"), None);
        assert_eq!(started(""), None);
    }

    /// Word has no window handle to give through COM, so its first line is
    /// the caption the script gave Word's window, by which the window is
    /// found; otherwise it is the verdict's line.
    #[test]
    fn the_first_line_names_words_caption_or_is_the_verdict() {
        assert_eq!(
            started("word office-oracle-1f2e\r\n"),
            Some(Started::Titled("office-oracle-1f2e".to_owned()))
        );
        assert_eq!(started("unavailable Word is not installed\r\n"), None);
        assert_eq!(started("word \r\n"), None);
    }

    /// What the guard's trace calls the application it watches.
    #[test]
    fn what_started_is_named_for_the_trace() {
        assert_eq!(Started::Window(1).name(), "Excel");
        assert_eq!(Started::Titled("m".to_owned()).name(), "Word");
    }

    /// Word's own window is Word at work, as Excel's is, and is never ended
    /// over however long it is up.
    #[test]
    fn words_own_window_is_left() {
        let word = Window {
            handle: 9,
            title: "office-oracle-1f2e".to_owned(),
            class: WORD_WINDOW.to_owned(),
            ..Window::default()
        };
        assert_eq!(guarding(&word, LEFT_UP * 10, false), Next::Wait);
    }

    /// The prompt Word puts up when its alerts are on, as the probe for #26
    /// saw it: a `NUIDialog` titled *Microsoft Word* whose words and buttons
    /// Windows cannot read. It is nothing the guard knows, so it is ended
    /// after [`LEFT_UP`] and never pressed.
    #[test]
    fn words_prompt_is_ended_and_never_pressed() {
        let prompt = Window {
            handle: 10,
            title: "Microsoft Word".to_owned(),
            class: "NUIDialog".to_owned(),
            ..Window::default()
        };
        assert_eq!(guarding(&prompt, LEFT_UP - EVERY, false), Next::Wait);
        assert_eq!(guarding(&prompt, LEFT_UP, false), Next::End);
    }

    /// Word's script opens the control and then the package the way the
    /// probe for #26 opened them: alerts off, so a package Word would repair
    /// throws rather than waiting behind a prompt; read-only and without
    /// repair; each closed without saving and Word quit without saving.
    #[test]
    fn words_script_opens_read_only_without_repair_and_alerts_off() {
        let script = asking(
            Application::Word,
            &Where("Word.Application".to_owned()),
            Path::new(r"C:\t\control.docx"),
            Path::new(r"C:\t\it's.docx"),
            "",
        );
        assert!(
            script.contains("New-Object -ComObject Word.Application"),
            "{script}"
        );
        assert!(script.contains("$app.DisplayAlerts = 0"), "{script}");
        let control = script.find(r"Open('C:\t\control.docx', $false, $true, $false, '', '', $false, '', '', 0, $m, $false, $false, $m, $true)");
        let package = script.find(r"Open('C:\t\it''s.docx', $false, $true, $false, '', '', $false, '', '', 0, $m, $false, $false, $m, $true)");
        assert!(control.is_some() && package.is_some(), "{script}");
        assert!(control < package, "the control is opened first: {script}");
        assert!(script.contains("$app.Quit([ref]0)"), "{script}");
        assert!(
            script.contains("[Console]::Out.WriteLine(\"word $mark\")"),
            "{script}"
        );
    }

    /// Excel's script is the one it was before Word had one.
    #[test]
    fn excels_script_is_unchanged_by_words() {
        let script = asking(
            Application::Excel,
            &Where::installed(),
            Path::new(r"C:\t\control.xlsx"),
            Path::new(r"C:\t\a.xlsm"),
            "",
        );
        assert!(script.contains("$app.DisplayAlerts = $false"), "{script}");
        assert!(
            script.contains("Workbooks.Open('C:\\t\\a.xlsm')"),
            "{script}"
        );
        assert!(script.contains("excel $($app.Hwnd)"), "{script}");
    }

    /// #15 holds for Word too: a throw over a package another program holds
    /// is no answer, and says it was Word that could not open it.
    #[test]
    fn a_throw_while_held_elsewhere_names_the_application() {
        let said = "repair The file appears to be corrupted.";
        let Some(Verdict::Unavailable(why)) =
            held_elsewhere(Application::Word, said, Path::new("a.docx"), || true)
        else {
            panic!("a held package is no answer")
        };
        assert_eq!(
            why,
            "another program has the package open, so Word could not open it: a.docx \
             (Word said: The file appears to be corrupted.)"
        );
    }

    /// #15: an open that threw while another program holds the package for
    /// writing is no answer. It names the package, says another program has
    /// it open, and keeps what Excel said, on one line.
    #[test]
    fn a_throw_while_the_package_is_held_elsewhere_is_unavailable_naming_it() {
        let package = Path::new(r"C:\work\Book [v2].xlsm");
        let said = "repair Microsoft Excel cannot access the file.\r\n\r\n• It is in use.";

        assert_eq!(
            held_elsewhere(Application::Excel, said, package, || true),
            Some(Verdict::Unavailable(
                r"another program has the package open, so Excel could not open it: C:\work\Book [v2].xlsm (Excel said: Microsoft Excel cannot access the file. • It is in use.)"
                    .to_owned()
            ))
        );
    }

    /// Not held, a throw means what [`read`] makes of it, as before: Repair.
    #[test]
    fn a_throw_while_the_package_is_not_held_is_still_repair() {
        let said = "repair Excel cannot open the file";

        assert_eq!(
            held_elsewhere(Application::Excel, said, Path::new("a.xlsm"), || false),
            None
        );
        assert_eq!(read(said), Verdict::Repair(None));
    }

    /// Only a throw is explained, and only a throw asks whether the package
    /// is held: a package that opened is never opened again to see.
    #[test]
    fn only_a_throw_asks_whether_the_package_is_held() {
        for said in [
            "clean a.xlsm",
            "clean a.xlsm\nreturned old",
            "repaired a.xlsm [Repaired]",
            "unavailable the control package did not open",
            "Exception calling Open",
        ] {
            assert_eq!(
                held_elsewhere(Application::Excel, said, Path::new("a.xlsm"), || panic!(
                    "{said:?} is not a throw"
                )),
                None
            );
        }
    }

    /// Any error but a sharing violation decides nothing: a package that is
    /// not there is not held, on every platform.
    #[test]
    fn a_package_that_is_not_there_is_not_held() {
        assert!(!held(Path::new("no-such-dir/no-such-package.xlsm")));
    }

    /// #15: a file this test holds open for writing, sharing only reading,
    /// as Excel holds a workbook, is held; once the handle is let go it is
    /// not. Windows only: elsewhere nothing is ever held.
    #[cfg(target_os = "windows")]
    #[test]
    fn a_package_open_for_writing_elsewhere_is_held_until_let_go() {
        use std::os::windows::fs::OpenOptionsExt;

        let control = Control::written(Application::Excel).expect("a file to hold");
        assert!(!held(control.path()), "nothing holds it yet");
        let holder = std::fs::OpenOptions::new()
            .read(true)
            .write(true)
            .share_mode(1)
            .open(control.path())
            .expect("the file, held for writing");
        assert!(held(control.path()), "held for writing, sharing reading");
        drop(holder);
        assert!(!held(control.path()), "let go");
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
