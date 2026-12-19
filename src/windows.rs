//! The Windows backend: Excel through COM, and the verdict is whether a
//! workbook came back.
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

use std::collections::{HashMap, HashSet};
use std::fmt;
use std::io::{BufRead, BufReader, Read};
use std::path::{Path, PathBuf};
use std::process::{Command, Stdio};
use std::sync::Arc;
use std::sync::atomic::{AtomicBool, Ordering};
use std::thread::{self, JoinHandle};
use std::time::{Duration, Instant};

use crate::{
    CONTROL, Protection, Ran, Reading, Verdict, Where, answered_clean, answers_in, load_failure,
    protections, ran_from, read, tracing,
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

pub(crate) fn opened_by(at: &Where, package: &Path) -> Verdict {
    match said_by(at, package, "") {
        Err(verdict) => verdict,
        Ok((said, _)) => read(said.trim()),
    }
}

/// Run [`asking`]'s script over the control and `package`, with `then` run
/// while the package is open, and give back everything it printed: the
/// verdict's line first, and whatever `then` added after it. With it comes
/// what Visual Basic said about a project it could not load, when the
/// [`Guard`] answered that.
fn said_by(at: &Where, package: &Path, then: &str) -> Result<(String, Option<String>), Verdict> {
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

    let asked = powershell(&asking(at, control.path(), package, then))
        .map_err(|why| Verdict::Unavailable(format!("could not ask Excel: {why}")))?;
    if let Some(window) = asked.guarded.ended {
        return Err(Verdict::Unavailable(format!(
            "Excel stopped behind a window nobody was there to answer, so it was ended: {window}"
        )));
    }
    // Here, so that `opened`, `protection` and `ran` all answer it: a throw
    // over a package another program holds is no answer, not a repair.
    if let Some(verdict) = held_elsewhere(asked.said.trim(), package, || held(package)) {
        return Err(verdict);
    }
    Ok((asked.said, asked.guarded.would_not_load))
}

/// What the script's `said` comes to when the package's open threw and
/// another program holds the package for writing: no answer, naming the
/// package and keeping what Excel said, on one line. `None` wherever `said`
/// means what [`read`] makes of it.
///
/// Only a throw (`repair`) asks `held`, so a package that opened is never
/// opened again to see (#15).
fn held_elsewhere(said: &str, package: &Path, held: impl FnOnce() -> bool) -> Option<Verdict> {
    let ("repair", excel_said) = said.split_once(' ')? else {
        return None;
    };
    held().then(|| {
        Verdict::Unavailable(format!(
            "another program has the package open, so Excel could not open it: {} (Excel said: {})",
            package.display(),
            excel_said.split_whitespace().collect::<Vec<_>>().join(" ")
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
    let (said, _) = said_by(at, package, &then)?;
    let (verdict, rest) = said.trim().split_once('\n').unwrap_or((said.trim(), ""));
    answered_clean(read(verdict.trim()), || protections(rest, cells))
}

/// [`shown`](crate::shown) and [`r1c1`](crate::r1c1) on Windows: the same
/// script as [`opened_by`]'s, the control first, and once the package has
/// opened each range's property that `reading` names, one line each after the
/// verdict's: `Text`, which is what Excel displays in it, or `FormulaR1C1`,
/// its formula in R1C1 notation. Nothing is told to calculate. A range COM
/// will not answer for says so on its line with no tab, which
/// [`answers_in`] then refuses by the cell's name.
pub(crate) fn cells_by(
    at: &Where,
    package: &Path,
    cells: &[&str],
    reading: Reading,
) -> Result<Vec<String>, Verdict> {
    let listed: Vec<String> = cells.iter().map(|cell| format!("'{cell}'")).collect();
    let then = format!(
        r#"
            $sheet = $opened.Worksheets.Item(1)
            foreach ($cell in @({listed})) {{
                try {{
                    $said += "`n$cell`t" + $sheet.Range($cell).{property}
                }} catch {{
                    $said += "`n$cell unanswered $($_.Exception.Message)"
                }}
            }}"#,
        listed = listed.join(", "),
        property = reading.com()
    );
    let (said, _) = said_by(at, package, &then)?;
    // Trimmed at the start only: the last cell may show nothing, and its line
    // is then the cell and a tab, which trimming the end would take for a
    // line with no tab.
    let said = said.trim_start();
    let (verdict, rest) = said.split_once('\n').unwrap_or((said, ""));
    answered_clean(read(verdict.trim()), || answers_in(rest, cells, reading))
}

/// The script that opens the control and then the package, and prints the one
/// line [`read`] turns into a verdict — the same line the Mac's watcher
/// prints, so one parser serves both.
///
/// `then` is more PowerShell, run while the package is open: it may add lines
/// to `$said` after the verdict's, which is how a question asked of the open
/// workbook gets its answer out.
///
/// Before any of that it prints `excel` and the handle of Excel's window, on
/// a line of its own and at once, so that [`powershell`] can set the
/// [`Guard`] over Excel's process while the script is still running. It is
/// inside the `try`, so an Excel that will not say is still quit.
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
    [Console]::Out.WriteLine("excel $($excel.Hwnd)")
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
    let excel = excel_window(&String::from_utf8_lossy(&first));
    let guard = match excel.map(|window| (window, screen::process_of(window))) {
        Some((_, Some(excel))) => Some(Guard::over(excel)),
        Some((window, None)) => {
            if tracing() {
                eprintln!("oracle: no process has Excel's window {window}, so nothing guards it");
            }
            None
        }
        None => None,
    };
    let mut said = match excel {
        Some(_) => Vec::new(),
        None => first,
    };
    let read_rest = out.read_to_end(&mut said);
    let status = child.wait();
    let guarded = guard.map(Guard::stood_down).unwrap_or_default();
    let errors = errors.join().unwrap_or_default();

    // What the guard did comes first: the window it ended Excel over is the
    // reason for whatever the script then made of losing Excel.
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

/// The handle of Excel's window, from the line [`asking`]'s script prints
/// first, or nothing when that line is not it: Excel never started, and the
/// line is the verdict's.
fn excel_window(line: &str) -> Option<isize> {
    line.trim().strip_prefix("excel ")?.trim().parse().ok()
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
    if window.class == EXCEL_WINDOW {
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
    fn over(excel: u32) -> Self {
        let done = Arc::new(AtomicBool::new(false));
        let looking = {
            let done = Arc::clone(&done);
            thread::spawn(move || guard(excel, &done))
        };
        Guard { done, looking }
    }

    /// Stop looking, and say what was done.
    fn stood_down(self) -> Guarded {
        self.done.store(true, Ordering::Relaxed);
        self.looking.join().unwrap_or_default()
    }
}

fn guard(excel: u32, done: &AtomicBool) -> Guarded {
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
                if tracing() && window.class != EXCEL_WINDOW {
                    eprintln!("oracle: Excel showed {window}");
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
                        eprintln!("oracle: ended Excel, which was showing {window}");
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
    let (said, would_not_load) = said_by(at, package, &running(function))?;
    if tracing() {
        eprintln!("oracle: {function} said {said:?}");
    }
    ran_said(&said, would_not_load.as_deref())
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
///
/// After a clean open, what Visual Basic said about a project it could not
/// load is the answer in place of the run's line, without the question it
/// asked, as [`load_failure`] keeps it on the Mac.
fn ran_said(said: &str, would_not_load: Option<&str>) -> Result<Ran, Verdict> {
    let said = said.trim_end_matches(['\r', '\n']);
    let (verdict, rest) = said.split_once('\n').unwrap_or((said, ""));
    answered_clean(read(verdict.trim()), || match would_not_load {
        Some(words) => Ok(Ran::Failed(load_failure(words))),
        None => ran_from(rest),
    })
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
            ran_said("clean returns-old.xlsm\nreturned old\r\n", None),
            Ok(Ran::Returned("old".to_owned()))
        );
        assert_eq!(
            ran_said("clean returns-old.xlsm\nreturned two words \r\n", None),
            Ok(Ran::Returned("two words ".to_owned())),
            "only the line's end is taken off the value"
        );
        assert_eq!(
            ran_said("clean returns-old.xlsm\nfailed #NAME?\r\n", None),
            Ok(Ran::Failed("#NAME?".to_owned()))
        );
    }

    /// Short of a clean open the verdict is the answer, and nothing the
    /// script printed after it is read.
    #[test]
    fn a_package_that_needed_repair_answers_repair() {
        assert_eq!(
            ran_said("repair Excel cannot open the file\r\n", None),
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
            let Err(Verdict::Unavailable(why)) = ran_said(said, None) else {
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
            ran_said(
                "clean fails-to-load.xlsm\nfailed #NAME?\r\n",
                Some(WILL_NOT_LOAD_WORDS)
            ),
            Ok(Ran::Failed(
                "An error occurred while loading 'Module1'.".to_owned()
            ))
        );
        assert_eq!(
            ran_said(
                "clean fails-to-load.xlsm\nfailed #NOM?\r\n",
                Some(WILL_NOT_LOAD_FRENCH)
            ),
            Ok(Ran::Failed(
                "Une erreur s'est produite au cours du chargement de 'Module1'.".to_owned()
            ))
        );
        assert_eq!(
            ran_said(
                "repair Excel cannot open the file\r\n",
                Some(WILL_NOT_LOAD_WORDS)
            ),
            Err(Verdict::Repair)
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
        assert_eq!(excel_window("excel 1312\r\n"), Some(1312));
        assert_eq!(excel_window("excel -2147\r\n"), Some(-2147));
        assert_eq!(excel_window("unavailable Excel is not installed\r\n"), None);
        assert_eq!(excel_window("excel \r\n"), None);
        assert_eq!(excel_window(""), None);
    }

    /// #15: an open that threw while another program holds the package for
    /// writing is no answer. It names the package, says another program has
    /// it open, and keeps what Excel said, on one line.
    #[test]
    fn a_throw_while_the_package_is_held_elsewhere_is_unavailable_naming_it() {
        let package = Path::new(r"C:\work\Book [v2].xlsm");
        let said = "repair Microsoft Excel cannot access the file.\r\n\r\n• It is in use.";

        assert_eq!(
            held_elsewhere(said, package, || true),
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

        assert_eq!(held_elsewhere(said, Path::new("a.xlsm"), || false), None);
        assert_eq!(read(said), Verdict::Repair);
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
                held_elsewhere(said, Path::new("a.xlsm"), || panic!(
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

        let control = Control::written().expect("a file to hold");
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
