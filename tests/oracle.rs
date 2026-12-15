//! The oracle's behaviour where no Excel is needed to see it — the skip, the
//! require, the reading of what a backend printed — and one case that does
//! need Excel, ignored like every case that drives it:
//!
//! ```text
//! EXCEL_ORACLE=require cargo test -- --ignored --test-threads=1
//! ```

use std::path::PathBuf;
use std::time::{Duration, Instant};

use excel_oracle::{
    CONTROL, Protection, REQUIRE, Ran, Verdict, Where, asked, asked_ran, decided, opened,
    opened_by, protections, ran, requires,
};

/// A copy of the control in a directory of the test's own, removed when the
/// test is done with it.
struct Copied {
    dir: PathBuf,
    path: PathBuf,
}

impl Copied {
    fn control(name: &str) -> Self {
        let dir =
            std::env::temp_dir().join(format!("excel-oracle-test-{name}-{}", std::process::id()));
        std::fs::create_dir_all(&dir).expect("a directory for the test");
        let path = dir.join("control.xlsx");
        std::fs::write(&path, CONTROL).expect("the control, written out");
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
/// `shows-a-message.xlsm`, whose `Workbook_Open` puts up a `MsgBox` saying
/// *The guard should end this.*, asked about only on Windows. Packages Excel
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
        why.contains("loading"),
        "Visual Basic's words are kept: {why}"
    );
    assert!(
        !why.contains("Do you want"),
        "and not the question it asked: {why}"
    );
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

/// #10: on Windows a window the guard does not know is never pressed. Excel
/// is ended once the window has been up for ten seconds, and the answer is no
/// answer, naming the window, rather than a wait for someone or a verdict
/// read out of an Excel that was killed.
///
/// `shows-a-message.xlsm` puts up a `MsgBox` from `Workbook_Open`, which
/// Excel runs under COM without asking, and `DisplayAlerts` does not stop.
/// Both `opened` and `ran` are asked, since the window comes up while the
/// package opens, before either has anything to read. Only on Windows: what
/// the Mac does with this package has not been seen (#10).
///
/// This is the one case where `Unavailable` is the answer being held to, so
/// it asks [`opened`] and [`ran`] directly. Any other `Unavailable`, such as
/// no Excel, goes through the skip-or-require policy as usual.
#[test]
#[ignore = "drives Excel"]
fn on_windows_a_window_nobody_answers_ends_excel_and_says_so() {
    if !cfg!(target_os = "windows") {
        eprintln!("skipping: the guard is Windows', and the Mac's answer to this is not known");
        return;
    }
    let Some(package) = package("shows-a-message.xlsm") else {
        return;
    };

    let started = Instant::now();
    let said = opened(&package);
    let took = started.elapsed();
    let Some(why) = ended_over(said) else {
        return;
    };
    assert!(
        why.contains("The guard should end this."),
        "the window's words are carried: {why}"
    );
    assert!(
        took < Duration::from_secs(90),
        "ended within the guard's ten seconds and Excel's start, not left: {took:?}"
    );

    let said = ran(&package, "Probe").map(|ran| panic!("Excel was ended, so nothing ran: {ran:?}"));
    let Some(why) = ended_over(said.unwrap_err()) else {
        return;
    };
    assert!(why.contains("The guard should end this."), "{why}");
}

/// What a case expecting the guard to end Excel makes of `said`: the reason,
/// when it is that, or `None` to skip when the oracle could not answer for
/// some other reason and the machine does not require one. Anything else
/// fails, since a verdict out of an Excel that was killed is the lie the
/// control exists to prevent.
fn ended_over(said: Verdict) -> Option<String> {
    match said {
        Verdict::Unavailable(why) if why.contains("nobody was there to answer") => Some(why),
        Verdict::Unavailable(why) => {
            decided(
                Verdict::Unavailable(why),
                requires(std::env::var(REQUIRE).ok().as_deref()),
            );
            None
        }
        verdict => panic!("Excel was ended, so there is no verdict to be had: {verdict:?}"),
    }
}
