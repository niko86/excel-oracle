//! The oracle's behaviour where no Office is needed to see it — the skip, the
//! require, the reading of what a backend printed, a command misused — and the
//! cases that do need Excel or Word, ignored like every case that drives one:
//!
//! ```text
//! OFFICE_ORACLE=require cargo test -- --ignored --test-threads=1
//! ```

use std::path::{Path, PathBuf};
use std::process::Command;
#[cfg(any(target_os = "macos", target_os = "windows"))]
use std::time::{Duration, Instant};

use office_oracle::{
    Application, CONTROL, Protection, Ran, TRACE, Verdict, WORD_CONTROL, Where, asked,
    asked_protection, asked_r1c1, asked_ran, asked_shown, decided, opened_by, protections,
    requires, shown_in,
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
            std::env::temp_dir().join(format!("office-oracle-test-{name}-{}", std::process::id()));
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
#[should_panic(expected = "OFFICE_ORACLE=require, and the oracle could not answer")]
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

/// What a backend prints about protection is one line a cell, the cell, a
/// tab, and then whether it is locked and whether its formula is hidden. The Mac says
/// `true` and Windows says `True`, and both are the same answer. The cells
/// come back in the order they were asked about, whatever order the lines
/// are in, and a cell the backend said nothing about is no answer rather than
/// a guess.
#[test]
fn a_backends_lines_about_protection_are_read_one_cell_each_in_the_order_asked() {
    let read = protections("B1\tTrue False\r\nA1\tfalse true\n", &["A1", "B1"]);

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
    let silent = protections("A1\tfalse true\n", &["A1", "C1"]);
    assert!(
        silent.is_err_and(|why| why.contains("C1")),
        "a cell left out is named"
    );
    let garbled = protections("A1\tmaybe true\n", &["A1"]);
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

/// The control with a formula written into `F1` by xlsplice 0.1.12 that names
/// a sheet it does not hold, `Elsewhere!A1`, which Excel takes for a link to
/// another workbook.
const LINKS: &[u8] = include_bytes!("../control/links.xlsx");

/// A package with links is asked every kind of question. Excel for Mac puts a
/// prompt over it, and while that was left standing `ran` had no answer
/// (2026-12-23). It has no macros, so the function is one Excel cannot find,
/// and only that it failed is the same in every language (#16).
#[test]
#[ignore = "drives Excel"]
fn a_package_with_links_is_asked_what_any_other_is() {
    let package = Copied::written("links", "links.xlsx", LINKS);

    if let Some(said) = asked(&package.path) {
        assert_eq!(said, Verdict::Clean);
    }
    if let Some(said) = asked_shown(&package.path, &["A1", "B1"]) {
        assert_eq!(said, Ok(vec!["1".to_owned(), "hello".to_owned()]));
    }
    if let Some(said) = asked_ran(&package.path, "Probe") {
        assert!(matches!(said, Ok(Ran::Failed(_))), "{said:?}");
    }
}

/// A package may be named for a repair and need none. Its window's title
/// holds the word Excel adds to one it did repair, and the answer was repair
/// for it until 2026-12-23.
#[test]
#[ignore = "drives Excel"]
fn a_clean_package_named_for_a_repair_opens_clean() {
    let package = Copied::written("named", "x-repaired.xlsx", CONTROL);

    if let Some(said) = asked(&package.path) {
        assert_eq!(said, Verdict::Clean);
    }
}

/// A package that may not be written is titled with its extension and
/// `Read-Only`, and is still the package.
#[test]
#[ignore = "drives Excel"]
fn a_read_only_package_opens_clean() {
    let package = Copied::written("locked", "locked.xlsx", CONTROL);
    let mut locked = std::fs::metadata(&package.path)
        .expect("the package is there")
        .permissions();
    locked.set_readonly(true);
    std::fs::set_permissions(&package.path, locked.clone()).expect("the package is locked");

    let said = asked(&package.path);
    // Windows will not delete a read-only file.
    #[allow(clippy::permissions_set_readonly_false)]
    locked.set_readonly(false);
    std::fs::set_permissions(&package.path, locked).expect("the package is unlocked");
    if let Some(said) = said {
        assert_eq!(said, Verdict::Clean);
    }
}

/// A cell of the control is as Excel makes every cell: locked once its sheet
/// is protected, with its formula in view.
#[test]
#[ignore = "drives Excel"]
fn the_controls_cells_are_locked_and_hide_nothing() {
    let package = Copied::control("protection");

    if let Some(said) = asked_protection(&package.path, &["A1", "E1"]) {
        let ordinary = Protection {
            locked: true,
            hidden: false,
        };
        assert_eq!(said, Ok(vec![ordinary, ordinary]));
    }
}

/// The variable naming a directory of packages Excel saved, for the cases
/// that need a VBA project: `returns-old.xlsm`, whose one module holds
/// `Probe` returning `"old"`; `raises.xlsm`, whose `Probe` raises an error;
/// `needs-repair.xlsm`, the first with its worksheet's elements put out of
/// order; and `fails-to-load.xlsm`, a package whose module Visual Basic cannot
/// load, such as vbasplice's raw-chunk variant of the first. Packages Excel
/// saved carry their author, so the directory is kept outside every
/// repository, and unset it is a skip.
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
        assert!(matches!(said, Err(Verdict::Repair(_))), "{said:?}");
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

/// What only Windows' Excel is asked. The module is compiled only there, so
/// that a case which asks nothing on another platform is not counted there as
/// one that passed; `scripts/gate.sh` lints it for Windows on every platform.
#[cfg(target_os = "windows")]
mod on_windows {
    use super::*;
    use std::io::BufRead;
    use std::process::{Child, Stdio};

    use office_oracle::{opened, ran, required};

    /// A package whose `Workbook_Open` shows a message box saying `the guard
    /// should end this`, and whose `Module1` holds `Probe`. vbasplice's
    /// fixture builder wrote it, and Excel never saved it, so it holds no
    /// user's name and is kept here.
    ///
    /// Its `ThisWorkbook` must keep its `Attribute` lines, `VB_Base` among
    /// them, which `vbasplice get control/shows-a-message.xlsm ThisWorkbook`
    /// prints. A copy without them opened clean with no message on Excel
    /// 16.0.20527 on 2026-12-22 (#30).
    const SHOWS_A_MESSAGE: &[u8] = include_bytes!("../control/shows-a-message.xlsm");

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
    /// English Excel it was recorded on (#10). #10 also records what the Mac does with
    /// such a package.
    ///
    /// An Excel an earlier case left can still be exiting when this starts, so
    /// it waits up to [`EARLIER_EXCEL_EXITS_WITHIN`] for none to be running
    /// before it decides whether one was there before (#20).
    ///
    /// ```text
    /// OFFICE_ORACLE=require cargo test --test oracle -- --ignored --nocapture a_window_the_guard
    /// ```
    #[test]
    #[ignore = "drives Excel"]
    fn a_window_the_guard_does_not_answer_ends_excel_and_answers_unavailable_naming_it() {
        let copied = Copied::written("message", "shows-a-message.xlsm", SHOWS_A_MESSAGE);
        let package = &copied.path;
        let waiting = Instant::now();
        let excel_before = !gone_within(EARLIER_EXCEL_EXITS_WITHIN);
        if excel_before {
            eprintln!(
                "skipping the check that no Excel is left: one was still running after waiting {:.1?}",
                waiting.elapsed()
            );
        }

        let started = Instant::now();
        let said = Err(opened(package));
        if !ended_naming_the_window("opened", said, started.elapsed(), excel_before) {
            return;
        }
        let started = Instant::now();
        let said = ran(package, "Probe");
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
            decided(Verdict::Unavailable(why), required());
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
    /// OFFICE_ORACLE=require cargo test --test oracle -- --ignored --nocapture on_windows_each
    /// ```
    #[test]
    #[ignore = "drives Excel"]
    fn on_windows_each_package_answers_and_what_it_said_is_printed() {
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
        assert_eq!(answers[3], Err(Verdict::Repair(None)));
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
    /// about as it is held. The Mac is #18.
    ///
    /// ```text
    /// OFFICE_ORACLE=require cargo test --test oracle -- --ignored --test-threads=1 --nocapture open_elsewhere
    /// ```
    #[test]
    #[ignore = "drives Excel"]
    fn a_package_open_elsewhere_never_answers_repair() {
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
        assert!(
            !matches!(said, Err(Verdict::Repair(_))),
            "{question}: a package open elsewhere is not a package Excel must repair"
        );
        if let Err(Verdict::Unavailable(why)) = said {
            if !why.contains("another program has the package open") {
                decided(Verdict::Unavailable(why), required());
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
}

/// A run that still sets the variable's old name would skip where it means
/// to fail, and every skip would look like a verdict, so the first question
/// of such a run fails and says what to set instead. The question here is
/// one refused before any application is asked, and it is asked in a second
/// run of this test, because the environment is the process's own.
#[test]
fn a_run_that_sets_only_the_old_variable_fails_and_names_the_new_one() {
    const ASKING: &str = "OFFICE_ORACLE_TEST_ASKS";
    if std::env::var_os(ASKING).is_some() {
        let _ = asked_ran(Path::new("nowhere.xlsm"), "not a name");
        return;
    }
    let again = |set: &[(&str, &str)]| {
        let out = Command::new(std::env::current_exe().expect("this test's own path"))
            .args([
                "--exact",
                "a_run_that_sets_only_the_old_variable_fails_and_names_the_new_one",
                "--nocapture",
            ])
            .env_remove("OFFICE_ORACLE")
            .env_remove("EXCEL_ORACLE")
            .env(ASKING, "1")
            .envs(set.iter().copied())
            .output()
            .expect("the test runs again");
        (
            out.status.success(),
            String::from_utf8_lossy(&out.stderr).into_owned(),
        )
    };

    let (passed, said) = again(&[("EXCEL_ORACLE", "require")]);
    assert!(!passed, "the old name alone is a failure");
    assert!(
        said.contains("EXCEL_ORACLE is now OFFICE_ORACLE: set OFFICE_ORACLE instead"),
        "{said}"
    );
    let (passed, said) = again(&[("EXCEL_ORACLE", "require"), ("OFFICE_ORACLE", "skip")]);
    assert!(passed, "the new name is the one read: {said}");
}

/// The control with a table whose cell ends in a table and not a paragraph,
/// written by `control/word_packages.py`.
const WORD_NEEDS_REPAIR: &[u8] = include_bytes!("../control/needs-repair.docx");

/// The Word control is what the Word backend trusts to prove a session is
/// working, so it is held to opening clean, through the library and through
/// the command. Each opens it twice over, as the control and as the subject.
#[test]
#[ignore = "drives Word"]
fn the_word_control_opens_clean() {
    let package = Copied::written("word-clean", "control.docx", WORD_CONTROL);

    let Some(said) = asked(&package.path) else {
        return;
    };
    assert_eq!(said, Verdict::Clean, "the control must open clean");
    let (exit, out, _) = commanded(&["opened".as_ref(), package.path.as_os_str()]);
    assert_eq!((exit, out.as_str()), (Some(0), "clean\n"));
}

/// A Word package whose document has its elements out of order needs repair,
/// through the library and through the command.
///
/// On the Mac the verdict carries what Word for Mac 16.118 was seen to say of
/// it on 2026-12-22. The words are an English Word's, which is the only one
/// whose dialogs the backend knows. On Windows Word only throws, as Excel
/// does there, so the verdict carries no words: what the throw says is COM's
/// account, not anything Word showed (the probe for #26, Word 16.0.20625 on
/// 2026-12-22).
#[test]
#[ignore = "drives Word"]
fn a_word_package_with_its_elements_out_of_order_needs_repair() {
    #[cfg(not(target_os = "windows"))]
    const SAYS: Option<&str> = Some(
        "Word found unreadable content in needs-repair.docx. Do you want to recover the \
         contents of this document? If you trust the source of this document, click Yes.",
    );
    #[cfg(target_os = "windows")]
    const SAYS: Option<&str> = None;
    let package = Copied::written("word-repair", "needs-repair.docx", WORD_NEEDS_REPAIR);

    let Some(said) = asked(&package.path) else {
        return;
    };
    assert_eq!(said, Verdict::Repair(SAYS.map(str::to_owned)));
    let (exit, out, _) = commanded(&["opened".as_ref(), package.path.as_os_str()]);
    let line = match SAYS {
        Some(says) => format!("repair: {says}\n"),
        None => "repair\n".to_owned(),
    };
    assert_eq!((exit, out), (Some(1), line));
}

/// A package somebody opens for themselves while a question is being asked:
/// `application` is handed it once it has started and `ready` returns, and it is closed when this
/// is dropped, with the application if nothing else is open.
#[cfg(target_os = "macos")]
struct SomebodyElses {
    application: &'static str,
    held: &'static str,
    package: Copied,
    opening: Option<std::thread::JoinHandle<()>>,
}

#[cfg(target_os = "macos")]
impl SomebodyElses {
    fn opened_after(
        application: &'static str,
        held: &'static str,
        package: Copied,
        ready: fn(),
    ) -> Self {
        let path = package.path.clone();
        let opening = std::thread::spawn(move || {
            let running = || {
                Command::new("/usr/bin/pgrep")
                    .args(["-x", application])
                    .output()
                    .is_ok_and(|out| out.status.success())
            };
            let since = Instant::now();
            while !running() && since.elapsed() < Duration::from_secs(60) {
                std::thread::sleep(Duration::from_millis(100));
            }
            ready();
            let _ = Command::new("/usr/bin/open")
                .args(["-g", "-a", application])
                .arg(path)
                .status();
        });
        SomebodyElses {
            application,
            held,
            package,
            opening: Some(opening),
        }
    }

    /// Ask the application, which is known to be running.
    fn told(&self, body: &str) -> String {
        let out = Command::new("/usr/bin/osascript")
            .args(["-e", "with timeout of 20 seconds"])
            .args(["-e", &format!("tell application \"{}\"", self.application)])
            .args(["-e", body, "-e", "end tell", "-e", "end timeout"])
            .output()
            .expect("osascript runs");
        String::from_utf8_lossy(&out.stdout).trim().to_owned()
    }

    fn name(&self) -> String {
        let name = self.package.path.file_name().expect("a file name");
        name.to_string_lossy().into_owned()
    }

    /// Hold that the application is still running with this open and nothing
    /// else, once the question has been answered.
    fn is_all_that_is_left(&mut self) {
        self.opening
            .take()
            .expect("opened once")
            .join()
            .expect("opened");
        assert!(
            Command::new("/usr/bin/pgrep")
                .args(["-x", self.application])
                .output()
                .is_ok_and(|out| out.status.success()),
            "{} was quit with somebody's work open in it",
            self.application
        );
        assert_eq!(
            self.told(&format!("get name of every {}", self.held)),
            self.name()
        );
    }
}

#[cfg(target_os = "macos")]
impl Drop for SomebodyElses {
    fn drop(&mut self) {
        let running = Command::new("/usr/bin/pgrep")
            .args(["-x", self.application])
            .output()
            .is_ok_and(|out| out.status.success());
        if !running {
            return;
        }
        self.told(&format!(
            "close {} \"{}\" saving no",
            self.held,
            self.name()
        ));
        if self.told(&format!("get count of {}s", self.held)) == "0" {
            self.told("quit saving ask");
            // The next case must not find it on its way out.
            for _ in 0..40 {
                if Command::new("/usr/bin/pgrep")
                    .args(["-x", self.application])
                    .output()
                    .is_ok_and(|out| !out.status.success())
                {
                    break;
                }
                std::thread::sleep(Duration::from_millis(250));
            }
            std::thread::sleep(Duration::from_secs(2));
        }
    }
}

/// Wait for Excel's dialog about macros to come up and be answered. Excel for
/// Mac 16.118 drops a workbook it is handed while that is up, and never opens
/// it: seen on 2026-12-23, when this case waited two seconds instead and handed
/// over a workbook that then was not there to be left alone.
#[cfg(target_os = "macos")]
fn the_macros_dialog_has_come_and_gone() {
    let is_up = || {
        let asked = Command::new("/usr/bin/osascript")
            .args(["-e", "tell application \"System Events\""])
            .args(["-e", "tell process \"Microsoft Excel\""])
            .args([
                "-e",
                "exists (first window whose name of buttons contains \"Enable Macros\")",
            ])
            .args(["-e", "end tell", "-e", "end tell"])
            .output()
            .expect("osascript runs");
        String::from_utf8_lossy(&asked.stdout).trim() == "true"
    };
    let since = Instant::now();
    for up in [true, false] {
        while is_up() != up && since.elapsed() < Duration::from_secs(60) {
            std::thread::sleep(Duration::from_millis(100));
        }
    }
}

/// A workbook somebody opens while Excel is being asked is theirs: the
/// function still runs in the package it was asked of, its sheet is added
/// there and not to theirs, and theirs is left open. It becomes the active
/// workbook on opening, which is what `ran` once wrote into.
#[cfg(target_os = "macos")]
#[test]
#[ignore = "drives Excel"]
fn a_workbook_somebody_opens_meanwhile_is_left_alone() {
    let Some(package) = package("returns-old.xlsm") else {
        return;
    };
    let theirs = Copied::written("meanwhile", "somebody-elses.xlsx", CONTROL);
    let mut theirs = SomebodyElses::opened_after(
        "Microsoft Excel",
        "workbook",
        theirs,
        the_macros_dialog_has_come_and_gone,
    );

    let Some(said) = asked_ran(&package, "Probe") else {
        return;
    };
    theirs.is_all_that_is_left();
    assert_eq!(said, Ok(Ran::Returned("old".to_owned())));
    assert_eq!(theirs.told("get count of worksheets of workbook 1"), "1");
}

/// A document somebody opens while Word is being asked is theirs, and is
/// left open.
#[cfg(target_os = "macos")]
#[test]
#[ignore = "drives Word"]
fn a_word_document_somebody_opens_meanwhile_is_left_alone() {
    let package = Copied::written("word-meanwhile", "control.docx", WORD_CONTROL);
    let theirs = Copied::written("word-theirs", "somebody-elses.docx", WORD_CONTROL);
    let mut theirs = SomebodyElses::opened_after("Microsoft Word", "document", theirs, || ());

    let Some(said) = asked(&package.path) else {
        return;
    };
    theirs.is_all_that_is_left();
    assert_eq!(said, Verdict::Clean);
}

/// Run the command, and give back its exit code, stdout and stderr.
fn commanded(args: &[&std::ffi::OsStr]) -> (Option<i32>, String, String) {
    let out = Command::new(env!("CARGO_BIN_EXE_office-oracle"))
        .args(args)
        .env_remove(TRACE)
        .output()
        .expect("the command runs");
    (
        out.status.code(),
        String::from_utf8_lossy(&out.stdout).into_owned(),
        String::from_utf8_lossy(&out.stderr).into_owned(),
    )
}

/// A command that cannot be acted on says why on stderr, prints nothing on
/// stdout, where a caller reads the verdict, and exits 64 and not 2, which a
/// caller would take for `unavailable`. No application is asked.
#[test]
fn a_command_that_cannot_be_acted_on_says_why_and_exits_64() {
    let package = Copied::written("misused", "slides.pptx", b"");
    let slides = package.path.to_str().expect("a path in UTF-8");
    let gone = package.dir.join("gone.docx");
    let gone = gone.to_str().expect("a path in UTF-8");
    for (args, says) in [
        (&[][..], "office-oracle opened <package>"),
        (&["opened"], "office-oracle opened <package>"),
        (&["closed", slides], "'closed'"),
        (&["opened", slides, slides], "one package"),
        (&["opened", slides], ".docx, .xlsx and .xlsm"),
        (&["opened", gone], "gone.docx"),
    ] {
        let args: Vec<_> = args.iter().map(std::ffi::OsStr::new).collect();
        let (exit, out, err) = commanded(&args);
        assert_eq!(exit, Some(64), "{args:?}: {err}");
        assert_eq!(out, "", "{args:?}");
        assert!(err.contains(says), "{args:?} says {says}: {err}");
    }
}

/// The extension chooses the application, whatever its case, and one that
/// chooses none is refused with the ones that do.
#[test]
fn a_packages_extension_chooses_the_application() {
    for (name, application) in [
        ("report.docx", Application::Word),
        ("REPORT.DOCX", Application::Word),
        ("book.xlsx", Application::Excel),
        ("book.v2.xlsm", Application::Excel),
    ] {
        assert_eq!(Application::of(Path::new(name)), Ok(application), "{name}");
    }
    for name in ["slides.pptx", "docx", "report.docx.bak"] {
        let refused = Application::of(Path::new(name)).expect_err(name);
        assert!(refused.contains(".docx, .xlsx and .xlsm"), "{refused}");
    }
}

/// Word says the same of a package it may not read as of one it cannot make
/// sense of, so a package that cannot be read is no answer before Word is
/// asked.
#[cfg(target_os = "macos")]
#[test]
fn a_word_package_that_cannot_be_read_is_no_answer() {
    let said = opened_by(&Where::nowhere(), Path::new("/no/such/report.docx"));

    let Verdict::Unavailable(why) = said else {
        panic!("a package that is not there has no verdict: {said:?}")
    };
    assert!(why.contains("/no/such/report.docx cannot be read"), "{why}");
}

/// A Word package is Word's to answer for: a machine without Word says it is
/// Word that is missing, and Excel is not handed the package in its place.
#[test]
fn a_word_package_is_not_answered_for_by_excel() {
    let package = Copied::written("no-word", "control.docx", WORD_CONTROL);

    let Verdict::Unavailable(why) = opened_by(&Where::nowhere(), &package.path) else {
        panic!("there is no Word there, so there is no verdict to be had")
    };
    assert!(
        why.contains("Word is not installed") || why.contains("no oracle backend"),
        "{why}"
    );
}
