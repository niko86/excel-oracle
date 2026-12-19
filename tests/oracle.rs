//! The oracle's behaviour where no Excel is needed to see it — the skip, the
//! require, the reading of what a backend printed — and one case that does
//! need Excel, ignored like every case that drives it:
//!
//! ```text
//! EXCEL_ORACLE=require cargo test -- --ignored --test-threads=1
//! ```

use std::io::BufRead;
use std::path::{Path, PathBuf};
use std::process::{Child, Command, Stdio};
use std::time::{Duration, Instant};

use excel_oracle::{
    CONTROL, Protection, REQUIRE, Ran, Verdict, Where, asked, asked_r1c1, asked_ran, asked_shown,
    decided, opened, opened_by, protections, ran, requires, shown_in,
};

/// A copy of the control in a directory of the test's own, removed when the
/// test is done with it.
struct Copied {
    dir: PathBuf,
    path: PathBuf,
}

impl Copied {
    fn control(name: &str) -> Self {
        Copied::written(name, "control.xlsx", CONTROL)
    }

    /// `bytes`, written out as `file` in a directory named for `name`.
    fn written(name: &str, file: &str, bytes: &[u8]) -> Self {
        let dir =
            std::env::temp_dir().join(format!("excel-oracle-test-{name}-{}", std::process::id()));
        std::fs::create_dir_all(&dir).expect("a directory for the test");
        let path = dir.join(file);
        std::fs::write(&path, bytes).expect("the package, written out");
        Copied { dir, path }
    }
}

impl Drop for Copied {
    fn drop(&mut self) {
        let _ = std::fs::remove_dir_all(&self.dir);
    }
}

/// The skip is a behaviour, not an accident, so it is asserted rather than
/// left to be noticed. A machine with no Excel is simulated by pointing the
/// oracle where Excel is not — an application bundle that is not there on a
/// Mac, a program id nothing answers to on Windows — so the backend's real
/// absence check is what runs, rather than a flag telling it to pretend.
/// Nothing is launched either way, so this one runs in an ordinary build.
#[test]
fn a_machine_without_excel_answers_unavailable_rather_than_guessing() {
    let package = Copied::control("absent");

    let said = opened_by(&Where::nowhere(), &package.path);

    let Verdict::Unavailable(why) = said else {
        panic!("there is no Excel there, so there is no verdict to be had")
    };
    assert!(
        why.contains("not installed") || why.contains("no oracle backend"),
        "the reason must say which of the two it is: {why}"
    );
}

#[test]
fn no_oracle_is_a_skip_that_says_why_rather_than_a_failure() {
    let nothing = Verdict::Unavailable("Excel is not installed".to_owned());

    assert_eq!(decided(nothing, false), None, "absence is not a failure");
    assert_eq!(
        decided(Verdict::Clean, false),
        Some(Verdict::Clean),
        "an answer is passed through whatever the policy is"
    );
}

/// The other half: on the machine the oracle is meant to run on, a skip means
/// the harness has broken rather than the machine being the wrong one, and
/// the environment says so.
#[test]
#[should_panic(expected = "EXCEL_ORACLE=require, and the oracle could not answer")]
fn requiring_an_oracle_turns_absence_into_a_failure() {
    decided(
        Verdict::Unavailable("Excel is not installed".to_owned()),
        true,
    );
}

#[test]
fn only_require_requires_an_oracle() {
    assert!(requires(Some("require")));
    assert!(!requires(Some("skip")));
    assert!(!requires(Some("")));
    assert!(
        !requires(None),
        "unset is the ordinary machine, which skips"
    );
}

/// What a backend prints about protection is one line a cell, the cell and
/// then whether it is locked and whether its formula is hidden. The Mac says
/// `true` and Windows says `True`, and both are the same answer. The cells
/// come back in the order they were asked about, whatever order the lines
/// are in, and a cell the backend said nothing about is no answer rather than
/// a guess.
#[test]
fn a_backends_lines_about_protection_are_read_one_cell_each_in_the_order_asked() {
    let read = protections("B1 True False\nA1 false true\n", &["A1", "B1"]);

    assert_eq!(
        read,
        Ok(vec![
            Protection {
                locked: false,
                hidden: true
            },
            Protection {
                locked: true,
                hidden: false
            },
        ])
    );
    let silent = protections("A1 false true\n", &["A1", "C1"]);
    assert!(
        silent.is_err_and(|why| why.contains("C1")),
        "a cell left out is named"
    );
    let garbled = protections("A1 maybe true\n", &["A1"]);
    assert!(
        garbled.is_err_and(|why| why.contains("maybe")),
        "what it said is shown"
    );
}

/// What a backend prints about what Excel shows is one line a cell: the cell,
/// a tab, and the cell's text as Excel displays it, which may be empty and may
/// hold spaces of its own. A line ending in a carriage return, as Windows
/// ends one, is read without it. The cells come back in the order they were
/// asked about, and a cell the backend said nothing about, or a line with no
/// tab after the cell, is no answer rather than a guess.
#[test]
fn a_backends_lines_about_what_excel_shows_are_read_one_cell_each_in_the_order_asked() {
    let read = shown_in("B1\t\r\nA1\t 1 234,50 kr\n", &["A1", "B1"]);

    assert_eq!(read, Ok(vec![" 1 234,50 kr".to_owned(), String::new()]));
    let silent = shown_in("A1\t3\n", &["A1", "C1"]);
    assert!(
        silent.is_err_and(|why| why.contains("C1")),
        "a cell left out is named"
    );
    let unanswered = shown_in("A1 unanswered The range is not valid\n", &["A1"]);
    assert!(
        unanswered.is_err_and(|why| why.contains("not valid")),
        "what it said is shown"
    );
}

/// What Excel shows in a cell of the control, which Excel saved holding a
/// number, a shared string and a negative number, and nothing in `E1`. The
/// date in `C1`, the boolean in `D1` and the decimal in `A2` are left out,
/// because how each is written depends on the language and region Office is
/// set to, as `#VALUE!` does for [`Ran::Failed`] (#16), and this case must
/// answer the same on every machine.
#[test]
#[ignore = "drives Excel"]
fn what_excel_shows_in_the_controls_cells_is_their_text() {
    let package = Copied::control("shown");

    if let Some(said) = asked_shown(&package.path, &["A1", "B1", "A3", "E1"]) {
        assert_eq!(
            said,
            Ok(vec![
                "1".to_owned(),
                "hello".to_owned(),
                "-3".to_owned(),
                String::new()
            ])
        );
    }
}

/// The control with formulas written into it by xlsplice 0.1.10, as the
/// README's "Asking a cell's R1C1 form" says: `A1*2` over `F1:F3` as one
/// shared formula, and `SUM($A$1:A2)` in `G1`.
const FORMULAS: &[u8] = include_bytes!("../control/formulas.xlsx");

/// The R1C1 form Excel gives the formula cells of [`FORMULAS`], and of a
/// constant and an empty cell beside them. The expected forms are worked from
/// Excel's R1C1 notation by hand: `A1` seen from column F is five columns
/// left on the same row, `RC[-5]`, and every cell of the shared formula has
/// that one form; `$A$1:A2` seen from `G1` is `R1C1:R[1]C[-6]`. A constant
/// gives itself, and an empty cell nothing. `shown` would give `2` in `F1`,
/// so a backend asking for the displayed text in place of the formula fails
/// here.
#[test]
#[ignore = "drives Excel"]
fn the_r1c1_form_of_each_cell_is_its_formula_in_r1c1_notation() {
    let package = Copied::written("r1c1", "formulas.xlsx", FORMULAS);

    if let Some(said) = asked_r1c1(&package.path, &["F1", "F2", "F3", "G1", "A1", "E1"]) {
        assert_eq!(
            said,
            Ok(vec![
                "=RC[-5]*2".to_owned(),
                "=RC[-5]*2".to_owned(),
                "=RC[-5]*2".to_owned(),
                "=SUM(R1C1:R[1]C[-6])".to_owned(),
                "1".to_owned(),
                String::new()
            ])
        );
    }
}

/// The control is what the Windows backend trusts to prove a session is
/// working, so it is held to opening clean on every Excel that can be asked.
/// On Windows this opens it twice over, as the control and as the subject.
#[test]
#[ignore = "drives Excel"]
fn the_control_opens_clean() {
    let package = Copied::control("clean");

    if let Some(said) = asked(&package.path) {
        assert_eq!(said, Verdict::Clean, "the control must open clean");
    }
}

/// The variable naming a directory of packages Excel saved, for the cases
/// that need a VBA project: `returns-old.xlsm`, whose one module holds
/// `Probe` returning `"old"`; `raises.xlsm`, whose `Probe` raises an error;
/// `needs-repair.xlsm`, the first with its worksheet's elements put out of
/// order; `fails-to-load.xlsm`, a package whose module Visual Basic cannot
/// load, such as vbasplice's raw-chunk variant of the first; and
/// `shows-a-message.xlsm`, whose `Workbook_Open` shows a message box saying
/// `the guard should end this`. Packages Excel saved carry their author, so
/// the directory is kept outside every repository, and unset it is a skip.
const PACKAGES: &str = "EXCEL_ORACLE_PACKAGES";

/// The package `name` from [`PACKAGES`], or `None` to skip, saying why.
fn package(name: &str) -> Option<PathBuf> {
    let Some(directory) = std::env::var_os(PACKAGES) else {
        eprintln!("skipping: {PACKAGES} is not set, so there are no packages Excel saved");
        return None;
    };
    let path = PathBuf::from(directory).join(name);
    assert!(path.is_file(), "{PACKAGES} must hold {name}");
    Some(path)
}

/// #34: a function Excel runs answers what it returned.
#[test]
#[ignore = "drives Excel"]
fn a_function_that_returns_answers_its_value() {
    let Some(package) = package("returns-old.xlsm") else {
        return;
    };

    if let Some(said) = asked_ran(&package, "Probe") {
        assert_eq!(said, Ok(Ran::Returned("old".to_owned())));
    }
}

/// #34: a function that raises an error, and one that is not there, are
/// findings about the package rather than faults in the oracle: each answers
/// `Failed`. And Excel is left fit to open the package after, which answers
/// as it would have alone.
#[test]
#[ignore = "drives Excel"]
fn a_function_that_fails_answers_failed_and_the_next_package_still_runs() {
    let (Some(raises), Some(returns)) = (package("raises.xlsm"), package("returns-old.xlsm"))
    else {
        return;
    };

    let Some(raised) = asked_ran(&raises, "Probe") else {
        return;
    };
    assert!(
        matches!(raised, Ok(Ran::Failed(_))),
        "an error raised in the function is a failure: {raised:?}"
    );
    let missing = asked_ran(&returns, "NoSuchFunction");
    assert!(
        matches!(missing, Some(Ok(Ran::Failed(_)))),
        "a function that is not there is a failure: {missing:?}"
    );
    assert_eq!(
        asked_ran(&returns, "Probe"),
        Some(Ok(Ran::Returned("old".to_owned()))),
        "and the next package runs as it would have alone"
    );
}

/// #34: a package Excel must repair answers its verdict, and its function is
/// never run.
#[test]
#[ignore = "drives Excel"]
fn a_package_excel_must_repair_answers_repair_and_runs_nothing() {
    let Some(package) = package("needs-repair.xlsm") else {
        return;
    };

    if let Some(said) = asked_ran(&package, "Probe") {
        assert_eq!(said, Err(Verdict::Repair));
    }
}

/// A package with macros opens clean. Excel's prompt about them is drawn over
/// the document window the watcher reads as a clean open, so `opened` leaves
/// it up, and tidying away answers it with *Disable Macros* (ADR-0002). This
/// holds that a package with macros is a clean open, and that the tidying
/// still puts Excel away.
#[test]
#[ignore = "drives Excel"]
fn a_package_with_macros_opens_clean() {
    let Some(package) = package("returns-old.xlsm") else {
        return;
    };

    if let Some(said) = asked(&package) {
        assert_eq!(said, Verdict::Clean);
    }
}

/// niko86/vbasplice#36: a package that opens clean but whose module Visual
/// Basic cannot load answers `Failed` with what Visual Basic said, rather
/// than leaving Excel stuck behind its dialog.
///
/// On both platforms. The Mac reads the dialog off the screen and answers
/// it `No`; Windows' guard reads it through `user32` and answers it `Yes`,
/// which is what let #6's run go on when it was pressed by hand (#8).
#[test]
#[ignore = "drives Excel"]
fn a_module_that_will_not_load_answers_failed_with_what_visual_basic_said() {
    let Some(package) = package("fails-to-load.xlsm") else {
        return;
    };

    let Some(said) = asked_ran(&package, "Probe") else {
        return;
    };
    let Ok(Ran::Failed(why)) = &said else {
        panic!("a module that will not load is a failure: {said:?}")
    };
    assert!(
        why.contains("'Module1'"),
        "Visual Basic's words are kept, in any language: {why}"
    );
    assert!(
        !why.contains('?'),
        "and not the question it asked, which ends in `?`: {why}"
    );
}

/// #10: a window the guard does not answer ends Excel, and the package
/// answers `Unavailable` naming that window, both when it is opened and when
/// a function in it is run. It does not answer `Repair`, which is what the
/// script makes of an `Open` that Excel's ending broke. It takes about the
/// ten seconds the guard leaves a window up, and leaves no Excel running.
/// Each question is held before the next is asked, so a failure names the
/// one that caused it.
///
/// `opened` and `ran` are asked directly. `asked` and `asked_ran` would take
/// the guard's `Unavailable` for no answer and skip. Any other `Unavailable`,
/// such as no Excel at all, goes to `decided` as it would there.
///
/// The window's title is Excel's, and in Excel's language: this holds the
/// English Excel it was recorded on (#10). Windows only. What the Mac does
/// with this package is not yet known.
///
/// An Excel an earlier case left can still be exiting when this starts, so
/// it waits up to [`EARLIER_EXCEL_EXITS_WITHIN`] for none to be running
/// before it decides whether one was there before (#20).
///
/// ```text
/// EXCEL_ORACLE=require cargo test --test oracle -- --ignored --nocapture a_window_the_guard
/// ```
#[test]
#[ignore = "drives Excel"]
fn a_window_the_guard_does_not_answer_ends_excel_and_answers_unavailable_naming_it() {
    if !cfg!(target_os = "windows") {
        eprintln!("skipping: what the Mac does with this package is not yet known (#10)");
        return;
    }
    let Some(package) = package("shows-a-message.xlsm") else {
        return;
    };
    let waiting = Instant::now();
    let excel_before = !gone_within(EARLIER_EXCEL_EXITS_WITHIN);
    if excel_before {
        eprintln!(
            "skipping the check that no Excel is left: one was still running after waiting {:.1?}",
            waiting.elapsed()
        );
    }

    let started = Instant::now();
    let said = Err(opened(&package));
    if !ended_naming_the_window("opened", said, started.elapsed(), excel_before) {
        return;
    }
    let started = Instant::now();
    let said = ran(&package, "Probe");
    ended_naming_the_window("ran", said, started.elapsed(), excel_before);
}

/// How long the window case waits for an Excel an earlier case left to exit.
/// After the fails-to-load case on Windows, Excel was seen listed for up to
/// about 30 s (18.6 s timed) before it exited by itself; this leaves room
/// (#20).
const EARLIER_EXCEL_EXITS_WITHIN: Duration = Duration::from_secs(45);

/// Hold what `question` answered, in `took`, to the guard having ended
/// Excel over `shows-a-message.xlsm`'s message box: `Unavailable` naming the
/// window, well inside the time it took on the machine it was recorded on
/// (13 to 16 seconds), and no Excel left unless one was there before.
/// `opened`'s verdict comes as an `Err`, as `ran`'s does.
///
/// Any other `Unavailable` goes to `decided`, which skips or, under
/// `require`, fails; then this answers `false`, and nothing more is asked.
fn ended_naming_the_window(
    question: &str,
    said: Result<Ran, Verdict>,
    took: Duration,
    excel_before: bool,
) -> bool {
    let Err(Verdict::Unavailable(why)) = said else {
        panic!("{question}: a window nobody answered is no answer, not {said:?}")
    };
    if !why.contains("nobody was there to answer") {
        decided(
            Verdict::Unavailable(why),
            requires(std::env::var(REQUIRE).ok().as_deref()),
        );
        return false;
    }
    assert_eq!(
        why,
        "Excel stopped behind a window nobody was there to answer, so it was ended: \
         'Microsoft Excel' (#32770) saying \"the guard should end this\" with [OK]",
        "{question}: the window is named by its title, class, words and buttons"
    );
    assert!(
        took < Duration::from_secs(30),
        "{question}: the guard ends Excel about ten seconds after the window, and asking took {took:?}"
    );
    if !excel_before {
        assert!(
            gone_within(Duration::from_secs(5)),
            "{question}: no Excel is left running"
        );
    }
    true
}

/// Whether any Excel is running on this machine.
fn excel_running() -> bool {
    let listed = std::process::Command::new("tasklist")
        .args(["/FI", "IMAGENAME eq EXCEL.EXE", "/NH"])
        .output()
        .expect("tasklist runs");
    String::from_utf8_lossy(&listed.stdout).contains("EXCEL.EXE")
}

/// Whether no Excel is running within `within`. An Excel just ended is
/// listed for a moment while Windows tears it down.
fn gone_within(within: Duration) -> bool {
    let started = Instant::now();
    while excel_running() {
        if started.elapsed() >= within {
            return false;
        }
        std::thread::sleep(Duration::from_millis(250));
    }
    true
}

/// niko86/vbasplice#35, beside the Mac's: the questions the cases above ask
/// of [`PACKAGES`], asked of Windows' Excel through COM, each answer printed
/// on a line of its own for the record niko86/vbasplice#46 keeps.
///
/// Two answers are printed here and held by the cases above rather than by
/// this one. Nothing presses *Enable Macros* on Windows, so `returns-old.xlsm`
/// answering `"old"` is what says macros ran without a prompt. And a project
/// that will not load answers Visual Basic's words, as on the Mac, once the
/// guard has answered its prompt (#8). The rest are held as the Mac holds
/// them.
///
/// ```text
/// EXCEL_ORACLE=require cargo test --test oracle -- --ignored --nocapture on_windows
/// ```
#[test]
#[ignore = "drives Excel"]
fn on_windows_each_package_answers_and_what_it_said_is_printed() {
    if !cfg!(target_os = "windows") {
        eprintln!("skipping: this asks Windows' Excel, and the cases above ask the Mac's");
        return;
    }
    let mut answers = Vec::new();
    for (name, function) in [
        ("returns-old.xlsm", "Probe"),
        ("raises.xlsm", "Probe"),
        ("returns-old.xlsm", "NoSuchFunction"),
        ("needs-repair.xlsm", "Probe"),
        ("fails-to-load.xlsm", "Probe"),
    ] {
        let Some(package) = package(name) else {
            return;
        };
        let Some(said) = asked_ran(&package, function) else {
            return;
        };
        println!("{name} {function}: {said:?}");
        answers.push(said);
    }
    assert!(
        matches!(&answers[1], Ok(Ran::Failed(_))),
        "an error raised in the function is a failure: {:?}",
        answers[1]
    );
    assert!(
        matches!(&answers[2], Ok(Ran::Failed(_))),
        "a function that is not there is a failure: {:?}",
        answers[2]
    );
    assert_eq!(answers[3], Err(Verdict::Repair));
}

/// The variable naming a package someone has opened by hand, by
/// double-click, for the manual half of #15's proof. Unset, a second Excel
/// started here holds the package instead.
const HELD: &str = "EXCEL_ORACLE_HELD";

/// #15: a package another program holds open never answers `Repair`, to
/// `opened` or to `ran`. Excel 16.0.20625 opened a read-only copy of a
/// package another COM Excel held, and answered `Clean` and `"old"`, so
/// that is what is expected here. An Excel that cannot open it answers
/// `Unavailable`, saying another program has the package open.
///
/// A second Excel, started through COM and never shown, holds a copy of
/// `returns-old.xlsm` while the oracle asks, and is quit however the case
/// ends. With [`HELD`] set, nothing is started and that package is asked
/// about as it is held. Windows only; the Mac is #18.
///
/// ```text
/// EXCEL_ORACLE=require cargo test --test oracle -- --ignored --test-threads=1 --nocapture open_elsewhere
/// ```
#[test]
#[ignore = "drives Excel"]
fn a_package_open_elsewhere_never_answers_repair() {
    if !cfg!(target_os = "windows") {
        eprintln!("skipping: this holds a package open in Windows' Excel, and the Mac is #18");
        return;
    }
    let copy;
    let _holder;
    let held = match std::env::var_os(HELD) {
        Some(by_hand) => PathBuf::from(by_hand),
        None => {
            let Some(original) = package("returns-old.xlsm") else {
                return;
            };
            let bytes = std::fs::read(&original).expect("returns-old.xlsm, read");
            copy = Copied::written("held", "returns-old.xlsm", &bytes);
            _holder = Holder::holding(&copy.path);
            copy.path.clone()
        }
    };

    let said = Err(opened(&held));
    println!("opened: {said:?}");
    never_repair("opened", said);
    let said = ran(&held, "Probe");
    println!("ran Probe: {said:?}");
    never_repair("ran", said);
}

/// Hold `question`'s answer to anything but `Repair`. An `Unavailable` that
/// is not about the package being open elsewhere, such as no Excel at all,
/// goes to `decided`, which skips or, under `require`, fails.
fn never_repair(question: &str, said: Result<Ran, Verdict>) {
    assert_ne!(
        said,
        Err(Verdict::Repair),
        "{question}: a package open elsewhere is not a package Excel must repair"
    );
    if let Err(Verdict::Unavailable(why)) = said {
        if !why.contains("another program has the package open") {
            decided(
                Verdict::Unavailable(why),
                requires(std::env::var(REQUIRE).ok().as_deref()),
            );
        }
    }
}

/// A second Excel, started through PowerShell's COM and never shown, holding
/// a package open until this is dropped. Dropping it ends the script's wait,
/// and the script's `finally` quits that Excel, whether the case passed or
/// not.
struct Holder(Child);

impl Holder {
    fn holding(package: &Path) -> Self {
        let script = format!(
            r#"$ErrorActionPreference = 'Stop'
$excel = New-Object -ComObject Excel.Application
try {{
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $book = $excel.Workbooks.Open('{package}')
    [Console]::Out.WriteLine('holding')
    $null = [Console]::In.ReadLine()
    $book.Close($false)
}} finally {{
    $excel.Quit()
    $null = [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
}}"#,
            package = package.display().to_string().replace('\'', "''")
        );
        let mut child = Command::new("powershell")
            .args(["-NoProfile", "-ExecutionPolicy", "Bypass", "-Command"])
            .arg(script)
            .stdin(Stdio::piped())
            .stdout(Stdio::piped())
            .spawn()
            .expect("powershell runs");
        let out = child.stdout.take().expect("stdout is piped");
        // Held from here, so a failure below still quits the second Excel.
        let holder = Holder(child);
        let mut line = String::new();
        std::io::BufReader::new(out)
            .read_line(&mut line)
            .expect("what the second Excel's script printed");
        assert_eq!(line.trim(), "holding", "the second Excel holds the package");
        holder
    }
}

impl Drop for Holder {
    fn drop(&mut self) {
        drop(self.0.stdin.take());
        let _ = self.0.wait();
    }
}
