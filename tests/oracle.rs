//! The oracle's behaviour where no Excel is needed to see it — the skip, the
//! require, the reading of what a backend printed — and one case that does
//! need Excel, ignored like every case that drives it:
//!
//! ```text
//! EXCEL_ORACLE=require cargo test -- --ignored --test-threads=1
//! ```

use std::path::PathBuf;

use excel_oracle::{
    CONTROL, Protection, Verdict, Where, asked, decided, opened_by, protections, requires,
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
