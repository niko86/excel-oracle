//! The oracle: a real Excel or Word deciding whether a package opens clean or
//! demands repair.
//!
//! A tool that writes packages can hold what it wrote against bytes its tests
//! spell out, which says the write landed where it was meant to and nothing
//! else moved. It cannot say whether the Office application will open the
//! result without complaint, because only the application knows that. So this is the
//! one judge a tool does not supply for itself.
//!
//! [`opened`] answers [`Verdict::Clean`], [`Verdict::Repair`] or
//! [`Verdict::Unavailable`], asking the application the package's extension
//! chooses. [`protection`], [`shown`] and [`r1c1`] open a
//! package the same way and, once Excel holds it open clean, ask what Excel
//! makes of some of its cells; short of a clean open they answer the verdict
//! instead.
//! Unavailable is not a failure: a machine without the application, or an operating
//! system with no backend here, cannot answer, and a suite that cannot be run
//! is not a suite that has failed. Setting [`REQUIRE`] to `require` turns that
//! round, for the one machine where the oracle is meant to run and its silence
//! would mean a broken harness rather than an absent application.
//!
//! Nothing in here should run unless an ignored test is asked for by name,
//! because driving a GUI application is slow, needs a logged-in session, and
//! on a Mac has the application to itself while it runs. The Mac backend also needs
//! Accessibility permission for whatever runs the tests, because the verdict
//! is read off the screen: without it System Events reports no windows for any
//! application at all and every package looks like a timeout. So the
//! permission is asked about before anything is launched, and its absence is a
//! skip that says what to grant rather than a suite of timeouts. Setting
//! [`TRACE`] prints what the application was seen to do, which is where to start when
//! one does.
//!
//! How Excel is driven, and why it is driven that way, is ADR-0001 in this
//! repository. The backends' own documentation says what each does.
//!
//! One backend is compiled in for each platform, and which one is the whole of
//! the platform split. Everything else — the three answers, the skip-or-require
//! policy, and the reading of what a backend printed — is shared, and so is
//! every case that asks.

use std::path::{Path, PathBuf};

// Both real backends are compiled on every platform, so that the Linux CI
// job typechecks the two that it cannot run. Only one is ever called.
#[cfg_attr(not(target_os = "macos"), allow(dead_code))]
mod mac;
#[cfg_attr(not(target_os = "macos"), allow(dead_code))]
mod turn;
#[cfg_attr(not(target_os = "windows"), allow(dead_code))]
mod windows;

#[cfg(target_os = "macos")]
use mac as backend;
#[cfg(not(any(target_os = "macos", target_os = "windows")))]
use none as backend;
#[cfg(target_os = "windows")]
use windows as backend;

/// The Office application a package is for.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Application {
    /// Asked about `.xlsx` and `.xlsm`.
    Excel,
    /// Asked about `.docx`.
    Word,
}

impl Application {
    /// What a message calls it.
    pub(crate) fn name(self) -> &'static str {
        match self {
            Application::Excel => "Excel",
            Application::Word => "Word",
        }
    }

    /// The application that `package`'s extension chooses, whatever its case.
    /// An extension that chooses none is an `Err` saying which ones do.
    pub fn of(package: &Path) -> Result<Self, String> {
        let extension = package
            .extension()
            .map(|extension| extension.to_string_lossy().to_ascii_lowercase());
        match extension.as_deref() {
            Some("docx") => Ok(Application::Word),
            Some("xlsx" | "xlsm") => Ok(Application::Excel),
            _ => Err(format!(
                "the oracle cannot tell which application to ask about {}: it knows .docx, \
                 .xlsx and .xlsm",
                package.display()
            )),
        }
    }
}

/// What the Office application made of a package.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum Verdict {
    /// It opened the package and said nothing.
    Clean,
    /// It would not open the package as it stands: it offered to recover what
    /// it could, opened a repaired copy, or could not open it at all. With it
    /// are the words the application showed, in Office's display language, or
    /// `None` where it showed none: a window titled as repaired has none, and
    /// Windows' Excel and Word only throw.
    Repair(Option<String>),
    /// No answer, and why. Not a failure unless [`REQUIRE`] says it is.
    Unavailable(String),
}

/// The variable that says an oracle must be there. Set it to `require` on a
/// machine where a missing application means the harness is broken rather than the
/// machine being the wrong one.
pub const REQUIRE: &str = "OFFICE_ORACLE";

/// What [`REQUIRE`] was called while this crate asked only Excel.
const WAS_REQUIRE: &str = "EXCEL_ORACLE";

/// The variable that, set to anything, has the oracle print what the
/// application was seen to do.
pub const TRACE: &str = "OFFICE_ORACLE_TRACE";

/// What Excel says one cell's format does once its sheet is protected: the
/// range's `Locked` and `FormulaHidden`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct Protection {
    /// Whether the cell cannot be edited on a protected sheet.
    pub locked: bool,
    /// Whether the cell's formula is hidden on a protected sheet.
    pub hidden: bool,
}

/// What a question about cells asks Excel for. Each is asked for the same way
/// and comes back the same way, one line a cell, so a backend has one script
/// for them all, and says only what its Excel calls each.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Reading {
    /// What [`protection`] answers: whether the cell is locked, a space, and
    /// whether its formula is hidden.
    Protection,
    /// What [`shown`] answers: the text Excel displays.
    Shown,
    /// What [`r1c1`] answers: the cell's R1C1 form.
    R1c1,
}

impl Reading {
    /// What it is, as a message about a line that does not give it says.
    fn what(self) -> &'static str {
        match self {
            Reading::Protection => "its protection",
            Reading::Shown => "what Excel shows",
            Reading::R1c1 => "its R1C1 form",
        }
    }
}

/// What Excel said when asked to run a function, once it held the package
/// open clean with its macros enabled.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum Ran {
    /// The function ran and returned this, as text.
    Returned(String),
    /// The function did not run to a value, and this is what Excel showed
    /// instead: the cell's error value, such as `#VALUE!` in English for an
    /// error raised inside the function or `#NAME?` for one Excel cannot find
    /// or was not allowed to run. A module Visual Basic cannot load gives
    /// Visual Basic's own words, on both platforms: each backend reads the
    /// prompt Visual Basic puts up, answers it, and keeps what it said. A
    /// finding about the package, not a fault in the oracle.
    ///
    /// The words are Excel's or Visual Basic's own, in Office's display
    /// language: French Excel shows `#VALEUR!` and `#NOM?`, and *Une erreur
    /// s'est produite au cours du chargement de 'Module1'.* for a module that
    /// would not load. Only the variant, `Failed` against [`Ran::Returned`],
    /// is the same in every language, so a test that needs a fixed answer
    /// compares the variant, not the words (#16).
    Failed(String),
}

/// Where Excel is, as a platform names it.
///
/// Not the same kind of thing on the two. A Mac has one Excel and it is an
/// application bundle at a known path, so absence is a question about the
/// filesystem. Windows has no path worth checking: what the backend reaches
/// for is a COM class the installer registered, and absence is that class not
/// answering — which is also how the Store build of Excel looks, having no COM
/// interface at all.
///
/// So this carries whatever the platform's backend asks for, and a test
/// simulating a machine without Excel names one that really is not there
/// rather than a flag that says to pretend. The real absence check then runs,
/// on both, which is the point: a simulated absence that skipped the check
/// would be testing the pretence.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Where(String);

impl Where {
    /// Where this platform keeps Excel.
    pub fn installed() -> Self {
        Where(INSTALLED.to_owned())
    }

    /// Where this platform keeps `application`.
    pub fn installed_for(application: Application) -> Self {
        match application {
            Application::Excel => Where::installed(),
            Application::Word => Where(WORD_INSTALLED.to_owned()),
        }
    }

    /// Somewhere no application is. Only a test simulating a machine without one
    /// has any business asking for this.
    pub fn nowhere() -> Self {
        Where(NOWHERE.to_owned())
    }

    fn as_str(&self) -> &str {
        &self.0
    }
}

#[cfg(target_os = "macos")]
const INSTALLED: &str = "/Applications/Microsoft Excel.app";
#[cfg(target_os = "macos")]
const WORD_INSTALLED: &str = "/Applications/Microsoft Word.app";
#[cfg(target_os = "macos")]
const NOWHERE: &str = "/Applications/No Such Application.app";

/// The program id Excel registers. A desktop install answers to it; the Store
/// build does not, having no COM interface, and neither does a machine with no
/// Excel — which is why one reading covers both.
#[cfg(target_os = "windows")]
const INSTALLED: &str = "Excel.Application";
#[cfg(target_os = "windows")]
const WORD_INSTALLED: &str = "Word.Application";
#[cfg(target_os = "windows")]
const NOWHERE: &str = "Excel.NoSuchApplication";

#[cfg(not(any(target_os = "macos", target_os = "windows")))]
const INSTALLED: &str = "nowhere this build knows to look";
#[cfg(not(any(target_os = "macos", target_os = "windows")))]
const WORD_INSTALLED: &str = "nowhere this build knows to look";
#[cfg(not(any(target_os = "macos", target_os = "windows")))]
const NOWHERE: &str = "nowhere this build knows to look";

/// Ask the Office application to open `package`, and say what it made of it.
///
/// The package's extension chooses the application ([`Application::of`]), and
/// one that chooses none is asked of Excel.
///
/// The application is left with nothing open however this ends: the package
/// is closed without saving, and a repair prompt is answered `No` so that
/// nothing is recovered and nothing is left on screen.
///
/// An application that already has a package open belongs to whoever is using
/// the machine, so the oracle refuses rather than closing something it did
/// not open.
pub fn opened(package: &Path) -> Verdict {
    opened_by(&Where::installed_for(asked_of(package)), package)
}

/// The application [`opened`] asks about `package`: the one its extension
/// chooses, and Excel where it chooses none.
fn asked_of(package: &Path) -> Application {
    Application::of(package).unwrap_or(Application::Excel)
}

/// The oracle, told where the application is. Only [`opened`] and a test
/// simulating a machine without it have any business saying.
pub fn opened_by(at: &Where, package: &Path) -> Verdict {
    backend::opened_by(asked_of(package), at, package)
}

/// Ask Excel to open `package` and say, for each of `cells` on its first
/// sheet, whether it is locked and its formula hidden: what Excel itself
/// makes of however the package spells the cell's protection.
///
/// A package Excel will not open clean has no answer to give, and comes back
/// as the verdict it got instead.
pub fn protection(package: &Path, cells: &[&str]) -> Result<Vec<Protection>, Verdict> {
    told_of(package, cells, Reading::Protection, protections)
}

/// Ask Excel to open `package` and say, for each of `cells` on its first
/// sheet, what Excel shows there: the cell's text as it is displayed, in the
/// cell's number format and Office's display language, and empty where the
/// cell shows nothing.
///
/// Nothing is calculated first. What comes back is what Excel shows once it
/// has the workbook open, so a formula Excel did not calculate on opening
/// shows whatever the package gave it, which is the question a caller writing
/// formulas without their values has to ask.
///
/// A package Excel will not open clean has no answer to give, and comes back
/// as the verdict it got instead.
pub fn shown(package: &Path, cells: &[&str]) -> Result<Vec<String>, Verdict> {
    told_of(package, cells, Reading::Shown, shown_in)
}

/// Ask Excel to open `package` and say, for each of `cells` on its first
/// sheet, the cell's R1C1 form: its formula as Excel's `FormulaR1C1` gives it,
/// beginning with `=`, in R1C1 notation and in the language of macros, so
/// that function names are English whatever language Office shows. A cell
/// holding no formula gives its constant, and an empty cell gives nothing.
///
/// Two cells whose formulas are one formula copied have one R1C1 form, so a
/// tool that groups formulas can hold its grouping to this. A package Excel
/// will not open clean has no answer to give, and comes back as the verdict it
/// got instead.
pub fn r1c1(package: &Path, cells: &[&str]) -> Result<Vec<String>, Verdict> {
    told_of(package, cells, Reading::R1c1, |said, cells| {
        answers_in(said, cells, Reading::R1c1)
    })
}

/// Ask Excel for `reading` of each of `cells` of `package`, and have `read`
/// make an answer of what the backend printed.
fn told_of<T>(
    package: &Path,
    cells: &[&str],
    reading: Reading,
    read: impl FnOnce(&str, &[&str]) -> Result<T, String>,
) -> Result<T, Verdict> {
    if let Some(cell) = cells.iter().find(|cell| !is_a_cell(cell)) {
        return Err(Verdict::Unavailable(format!(
            "'{cell}' is not a cell the oracle can ask about: name one cell, such as A1"
        )));
    }
    let said = backend::cells_by(&Where::installed(), package, cells, reading)?;
    read(&said, cells).map_err(unanswered)
}

/// Whether `cell` names one cell in A1 notation: up to three letters and then
/// a row. It goes into the script that asks Excel as it stands, so nothing
/// else is let near it.
fn is_a_cell(cell: &str) -> bool {
    let row = cell.trim_start_matches(|c: char| c.is_ascii_alphabetic());
    (1..=3).contains(&(cell.len() - row.len()))
        && (1..=7).contains(&row.len())
        && !row.starts_with('0')
        && row.chars().all(|c| c.is_ascii_digit())
}

/// Ask Excel to open `package`, enable its macros, run `function`, and say
/// what came of it.
///
/// A package Excel will not open clean is not run, and comes back as the
/// verdict it got instead. `function` must be a plain VBA name (letters,
/// digits and underscores, starting with a letter), because it is written
/// into a formula: anything else is no answer, and says so.
///
/// How the function is run is the backend's business; both write it into a
/// cell as `=function()`, which ADR-0002 explains.
pub fn ran(package: &Path, function: &str) -> Result<Ran, Verdict> {
    if !callable(function) {
        return Err(Verdict::Unavailable(format!(
            "'{function}' is not a function name the oracle can call"
        )));
    }
    backend::ran_by(&Where::installed(), package, function)
}

/// Whether `function` is a name that can go into a formula as it stands: a
/// letter, then letters, digits and underscores. Nothing else is let near
/// the script that asks Excel.
fn callable(function: &str) -> bool {
    let mut chars = function.chars();
    chars
        .next()
        .is_some_and(|first| first.is_ascii_alphabetic())
        && chars.all(|c| c.is_ascii_alphanumeric() || c == '_')
}

/// What a backend printed about running a function: `returned`, a space and
/// the value, or `failed`, a space and what Excel showed instead. The value
/// may be empty, and may itself contain spaces or look like an error value:
/// the word before it decides, not its text.
fn ran_from(said: &str) -> Result<Ran, String> {
    let (word, rest) = said.split_once(' ').unwrap_or((said, ""));
    match word {
        "returned" => Ok(Ran::Returned(rest.to_owned())),
        "failed" => Ok(Ran::Failed(rest.to_owned())),
        _ => Err(format!(
            "the oracle script said something unexpected about the run: {said}"
        )),
    }
}

/// What Visual Basic's dialog about a module it cannot load holds on the
/// Mac: *An error occurred while loading 'Module1'. Do you want to continue
/// loading the project?* The Mac finds the dialog by these words, so only an
/// Excel in English; Windows finds it by its title and buttons (#11).
const WILL_NOT_LOAD_SAYS: &str = "error occurred while loading";

/// What Visual Basic said about a project it could not load, without the
/// question it asked: "An error occurred while loading 'Module1'." and not
/// "Do you want to continue loading the project?", which was answered.
///
/// The question is found by its shape, not its words: the last sentence of
/// what Visual Basic said, when it ends in `?`, so it is dropped in any
/// language. What came after the prompt follows Visual Basic's words after
/// `?; `, as the Mac says it, and is kept. Short of that shape, every word is.
fn load_failure(said: &str) -> String {
    let (words, then) = match said.split_once("?; ") {
        Some((asked, then)) => (&said[..=asked.len()], Some(then)),
        None => (said, None),
    };
    match (without_question(words), then) {
        (Some(kept), Some(then)) => format!("{kept} {then}"),
        (Some(kept), None) => kept.to_owned(),
        (None, _) => said.to_owned(),
    }
}

/// `words` up to the end of the sentence before its last, when the last
/// ends in `?`: a sentence ends at `.`, `!` or `?` followed by a space.
fn without_question(words: &str) -> Option<&str> {
    let asking = words.strip_suffix('?')?;
    let (end, _) = asking.char_indices().rev().find(|&(at, c)| {
        matches!(c, '.' | '!' | '?') && asking[at + 1..].starts_with(char::is_whitespace)
    })?;
    Some(&words[..=end])
}

/// The backend of a platform that has none, and the suites say so rather
/// than answering.
#[cfg(not(any(target_os = "macos", target_os = "windows")))]
mod none {
    use super::{Application, Ran, Reading, Verdict, Where};
    use std::path::Path;

    const NO_BACKEND: &str = "there is no oracle backend for this platform";

    pub(crate) fn opened_by(_application: Application, _at: &Where, _package: &Path) -> Verdict {
        Verdict::Unavailable(NO_BACKEND.to_owned())
    }

    pub(crate) fn cells_by(
        _at: &Where,
        _package: &Path,
        _cells: &[&str],
        _reading: Reading,
    ) -> Result<String, Verdict> {
        Err(Verdict::Unavailable(NO_BACKEND.to_owned()))
    }

    pub(crate) fn ran_by(_at: &Where, _package: &Path, _function: &str) -> Result<Ran, Verdict> {
        Err(Verdict::Unavailable(NO_BACKEND.to_owned()))
    }
}

/// What a question asked of an open workbook comes to, given the verdict on
/// opening it: `ask`'s answer where Excel opened it clean, and otherwise the
/// verdict, since a workbook Excel did not open clean has nothing to say. A
/// question Excel would not answer is no answer, and says so.
fn answered_clean<T>(
    verdict: Verdict,
    ask: impl FnOnce() -> Result<T, String>,
) -> Result<T, Verdict> {
    match verdict {
        Verdict::Clean => ask().map_err(unanswered),
        other => Err(other),
    }
}

/// What a question of a package opened clean comes to when it got no answer
/// that can be read, and why.
fn unanswered(why: String) -> Verdict {
    Verdict::Unavailable(format!(
        "Excel opened the package clean and would not answer the question: {why}"
    ))
}

/// What the Windows script's one line about the open means: a word, a space,
/// and whatever Excel was seen to say. A repair keeps none of that, because a
/// throw's description is COM's account and nothing Excel showed.
fn read(said: &str) -> Verdict {
    match said.split_once(' ') {
        Some(("repair", _)) | Some(("repaired", _)) => Verdict::Repair(None),
        Some(("clean", _)) => Verdict::Clean,
        Some(("unavailable", why)) => Verdict::Unavailable(why.to_owned()),
        _ => Verdict::Unavailable(format!(
            "the oracle script said something unexpected: {said}"
        )),
    }
}

/// What a backend printed about protection, one line a cell, read into one
/// answer for each of `cells` in the order they were asked about.
///
/// A line is the cell, a tab, then `Locked` and `FormulaHidden` with a space
/// between, each `true` or `false` in either case: AppleScript says `true`,
/// PowerShell `True`. A cell no line is about, or a line that is not two
/// booleans, is no answer, and what was said comes back with it.
pub fn protections(said: &str, cells: &[&str]) -> Result<Vec<Protection>, String> {
    let flag = |word: &str| match word.to_ascii_lowercase().as_str() {
        "true" => Ok(true),
        "false" => Ok(false),
        _ => Err(format!("'{word}' is not true or false, in: {said}")),
    };
    answers_in(said, cells, Reading::Protection)?
        .iter()
        .map(|answer| match answer.split_once(' ') {
            Some((locked, hidden)) => Ok(Protection {
                locked: flag(locked)?,
                hidden: flag(hidden)?,
            }),
            None => Err(format!("'{answer}' is not two answers, in: {said}")),
        })
        .collect()
}

/// What a backend printed about what Excel shows, one line a cell, read into
/// one answer for each of `cells` in the order they were asked about.
///
/// A line is the cell, a tab, and the cell's text as Excel displays it, which
/// may be empty and may hold spaces of its own, so nothing of it is trimmed but
/// a carriage return ending the line, which is how Windows ends one. A cell no line is
/// about, or a line with no tab after the cell, is no answer, and what was said
/// comes back with it. A shown text with a line break in it would read as two
/// lines, which is why the cells asked about are ones that hold none.
///
/// What a backend prints about R1C1 forms and protection is read the same way.
pub fn shown_in(said: &str, cells: &[&str]) -> Result<Vec<String>, String> {
    answers_in(said, cells, Reading::Shown)
}

/// [`shown_in`]'s reading, for whatever a [`Reading`] names, so
/// that a line it cannot read says which was asked for.
pub(crate) fn answers_in(
    said: &str,
    cells: &[&str],
    reading: Reading,
) -> Result<Vec<String>, String> {
    cells
        .iter()
        .map(|cell| {
            let line = said
                .lines()
                .map(|line| line.trim_end_matches('\r'))
                .find(|line| line.split([' ', '\t']).next() == Some(cell))
                .ok_or_else(|| format!("nothing was said about {cell}, in: {said}"))?;
            match line.split_once('\t') {
                Some((_, text)) => Ok(text.to_owned()),
                None => Err(format!("'{line}' is not a cell and {}", reading.what())),
            }
        })
        .collect()
}

/// Ask the oracle, and say what a test should do about no answer.
///
/// `None` means skip. The reason is printed either way, because a suite that
/// quietly skipped is one nobody notices has stopped running.
pub fn asked(package: &Path) -> Option<Verdict> {
    let required = required();
    decided(opened(package), required)
}

/// Ask the oracle about the protection of `cells`, and say what a test should
/// do about no answer: `None` to skip, as for [`asked`]. A package Excel would
/// not open clean is an answer, and comes back as its verdict.
pub fn asked_protection(
    package: &Path,
    cells: &[&str],
) -> Option<Result<Vec<Protection>, Verdict>> {
    under_policy(|| protection(package, cells))
}

/// Ask the oracle what Excel shows in `cells`, and say what a test should do
/// about no answer: `None` to skip, as for [`asked`]. A package Excel would
/// not open clean is an answer, and comes back as its verdict.
pub fn asked_shown(package: &Path, cells: &[&str]) -> Option<Result<Vec<String>, Verdict>> {
    under_policy(|| shown(package, cells))
}

/// What a question comes to under the skip-or-require policy: the answer, a
/// verdict that is one, or `None` to skip. The policy is read before the
/// question is asked, so that a run setting it by its old name fails at once
/// and whatever the answer would have been.
fn under_policy<T>(ask: impl FnOnce() -> Result<T, Verdict>) -> Option<Result<T, Verdict>> {
    let required = required();
    match ask() {
        Ok(said) => Some(Ok(said)),
        Err(verdict) => decided(verdict, required).map(Err),
    }
}

/// Ask the oracle for the R1C1 form of `cells`, and say what a test should do
/// about no answer: `None` to skip, as for [`asked`]. A package Excel would
/// not open clean is an answer, and comes back as its verdict.
pub fn asked_r1c1(package: &Path, cells: &[&str]) -> Option<Result<Vec<String>, Verdict>> {
    under_policy(|| r1c1(package, cells))
}

/// Ask the oracle to run `function` in `package`, and say what a test should
/// do about no answer: `None` to skip, as for [`asked`]. A package Excel would
/// not open clean is an answer, and comes back as its verdict; so is a
/// function that failed, as [`Ran::Failed`].
pub fn asked_ran(package: &Path, function: &str) -> Option<Result<Ran, Verdict>> {
    under_policy(|| ran(package, function))
}

/// What a test does about an answer, apart from the asking so that both
/// halves of the policy can be held to without an Excel to hand.
///
/// `None` means skip, and the reason is printed rather than swallowed: a
/// suite that quietly skipped is one nobody notices has stopped running.
pub fn decided(said: Verdict, required: bool) -> Option<Verdict> {
    match said {
        Verdict::Unavailable(why) => {
            assert!(
                !required,
                "{REQUIRE}=require, and the oracle could not answer: {why}"
            );
            if unheard(&why) {
                eprintln!("skipping: the oracle could not answer: {why}");
            }
            None
        }
        answered => Some(answered),
    }
}

/// Whether this is the first time a run has been told `why`.
///
/// One case may ask the oracle fifty times, and fifty identical paragraphs
/// about a missing permission bury the line that says how many packages Excel
/// actually saw. Each distinct reason is worth reading once; the same one
/// fifty times is not.
fn unheard(why: &str) -> bool {
    use std::collections::HashSet;
    use std::sync::{Mutex, OnceLock};

    static HEARD: OnceLock<Mutex<HashSet<String>>> = OnceLock::new();
    HEARD
        .get_or_init(|| Mutex::new(HashSet::new()))
        .lock()
        .expect("the set of reasons already printed")
        .insert(why.to_owned())
}

/// Whether the environment says an oracle must be there: what [`decided`]
/// is given by every `asked` function here, and by a caller that asks one of
/// the others and decides for itself.
///
/// [`REQUIRE`] was `EXCEL_ORACLE` while this crate asked only Excel. A run
/// that sets the old name and not the new one fails, because a `require` that
/// quietly stopped being read would make every skip look like a verdict.
pub fn required() -> bool {
    let set_to = std::env::var_os(REQUIRE);
    assert!(
        set_to.is_some() || std::env::var_os(WAS_REQUIRE).is_none(),
        "{WAS_REQUIRE} is now {REQUIRE}: set {REQUIRE} instead, because {WAS_REQUIRE} is no longer read"
    );
    requires(set_to.as_deref().and_then(std::ffi::OsStr::to_str))
}

/// The reading of [`REQUIRE`], apart from the environment so that a test can
/// say what each setting means without setting anything.
pub fn requires(set_to: Option<&str>) -> bool {
    set_to == Some("require")
}

/// Whether the environment asks for what Excel was seen to do.
fn tracing() -> bool {
    std::env::var_os(TRACE).is_some()
}

/// The package the Windows backend opens first, to prove that Excel and the
/// session are working before it reads anything into the subject failing.
///
/// One sheet holding a number, a shared string, a date and a boolean across
/// its first row and two more numbers below, saved by Excel for Mac with its
/// document properties emptied. It came from xlsplice's fixtures, where
/// that suite asserts it opens clean, and the ignored case in this crate's
/// own tests asks the same of it.
pub const CONTROL: &[u8] = include_bytes!("../control/control.xlsx");

/// The package the Word backend opens first, as [`CONTROL`] is the Windows
/// backend's. `control/word_packages.py` writes it, and Word never saved it,
/// so it holds no user's name.
pub const WORD_CONTROL: &[u8] = include_bytes!("../control/control.docx");

/// The control package for an application, written where it can be opened,
/// and taken away with the directory it was written into when this is
/// dropped.
#[cfg_attr(not(any(target_os = "macos", target_os = "windows")), allow(dead_code))]
struct Control {
    dir: PathBuf,
    path: PathBuf,
}

#[cfg_attr(not(any(target_os = "macos", target_os = "windows")), allow(dead_code))]
impl Control {
    /// The control's bytes, in a directory no other asking shares: this
    /// process's, and numbered within it. The file is named for the oracle,
    /// so that its window is not taken for that of a package called `control`.
    fn written(application: Application) -> std::io::Result<Self> {
        use std::sync::atomic::{AtomicUsize, Ordering};
        static NEXT: AtomicUsize = AtomicUsize::new(0);

        let (extension, bytes) = match application {
            Application::Excel => ("xlsx", CONTROL),
            Application::Word => ("docx", WORD_CONTROL),
        };
        let name = format!(
            "office-oracle-control-{}-{}",
            std::process::id(),
            NEXT.fetch_add(1, Ordering::Relaxed)
        );
        let dir = std::env::temp_dir().join(&name);
        std::fs::create_dir_all(&dir)?;
        let path = dir.join(format!("{name}.{extension}"));
        let control = Control { dir, path };
        std::fs::write(&control.path, bytes)?;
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

    /// A line about R1C1 forms is read as a line about what Excel shows is,
    /// and a line it cannot read says it was an R1C1 form that was asked for,
    /// so a failure points at the question that was put.
    #[test]
    fn a_line_about_r1c1_forms_that_cannot_be_read_says_what_was_asked() {
        let read = answers_in("A1\t=RC[-5]*2\r\nB1\t\n", &["B1", "A1"], Reading::R1c1);
        assert_eq!(read, Ok(vec![String::new(), "=RC[-5]*2".to_owned()]));

        let unread = answers_in("A1 unanswered\n", &["A1"], Reading::R1c1);
        assert!(
            unread.is_err_and(|why| why.ends_with("is not a cell and its R1C1 form")),
            "the reading names the R1C1 form"
        );
    }

    /// The one line each backend prints is read the same way, whichever
    /// printed it: the word decides, and what follows it is Excel's own
    /// account, kept for diagnosis where there is no verdict.
    #[test]
    fn a_backends_line_is_read_by_its_first_word() {
        assert_eq!(read("clean Book.xlsx"), Verdict::Clean);
        assert_eq!(
            read("repair Excel offered to recover the workbook"),
            Verdict::Repair(None)
        );
        assert_eq!(
            read("repaired Book.xlsx [Repaired]"),
            Verdict::Repair(None),
            "both spellings of a repair are one verdict"
        );
        assert_eq!(
            read("unavailable Excel was not granted the file and asked for it"),
            Verdict::Unavailable("Excel was not granted the file and asked for it".to_owned())
        );
    }

    /// Anything else is no answer rather than a guess, and says what was
    /// printed, because a script that has started printing something new is
    /// a harness that has changed and wants reading.
    #[test]
    fn a_line_no_backend_prints_is_no_answer_and_says_what_it_was() {
        for said in ["", "clean", "opened Book.xlsx", "Clean Book.xlsx"] {
            let Verdict::Unavailable(why) = read(said) else {
                panic!("'{said}' is not a line a backend prints, so it is no verdict")
            };
            assert!(
                why.contains("unexpected") && why.ends_with(said),
                "the reason quotes the line: {why}"
            );
        }
    }

    /// A question is only asked of a workbook Excel opened clean. Short of
    /// that the verdict is the answer, and the question is never put.
    #[test]
    fn a_question_is_asked_only_of_a_clean_open() {
        assert_eq!(answered_clean(Verdict::Clean, || Ok(7)), Ok(7));
        assert_eq!(
            answered_clean(Verdict::Repair(None), || -> Result<(), String> {
                panic!("a repaired workbook is not asked anything")
            }),
            Err(Verdict::Repair(None))
        );
        let Err(Verdict::Unavailable(why)) =
            answered_clean(Verdict::Clean, || -> Result<(), String> {
                Err("no such range".to_owned())
            })
        else {
            panic!("a question Excel would not answer is no answer")
        };
        assert!(why.contains("no such range"), "and says why: {why}");
    }

    /// The word decides, and what follows it is kept whole: a value with
    /// spaces in it, an empty one, and a function that returned text which
    /// happens to look like an error value are all values.
    #[test]
    fn a_run_is_read_by_its_first_word_and_the_rest_is_kept_whole() {
        assert_eq!(
            ran_from("returned old"),
            Ok(Ran::Returned("old".to_owned()))
        );
        assert_eq!(
            ran_from("returned two words"),
            Ok(Ran::Returned("two words".to_owned()))
        );
        assert_eq!(ran_from("returned"), Ok(Ran::Returned(String::new())));
        assert_eq!(
            ran_from("returned #VALUE!"),
            Ok(Ran::Returned("#VALUE!".to_owned())),
            "a value is a value, whatever it spells"
        );
        assert_eq!(
            ran_from("failed #VALUE!"),
            Ok(Ran::Failed("#VALUE!".to_owned()))
        );
        assert_eq!(
            ran_from("failed #NAME?"),
            Ok(Ran::Failed("#NAME?".to_owned()))
        );
    }

    #[test]
    fn a_line_that_is_neither_is_no_answer_and_says_what_it_was() {
        for said in ["", "ran old", "Returned old"] {
            let why = ran_from(said).expect_err("not a line a backend prints");
            assert!(why.contains("unexpected") && why.ends_with(said), "{why}");
        }
    }

    /// The name goes into a formula and an AppleScript string, so only a
    /// plain VBA name is let through.
    #[test]
    fn only_a_plain_vba_name_is_callable() {
        for name in ["Probe", "probe2", "Has_Underscore", "P"] {
            assert!(callable(name), "{name}");
        }
        for name in [
            "",
            "2Probe",
            "_Probe",
            "Module1.Probe",
            "Probe()",
            "Pro be",
            "Probe\"",
            "Probé",
        ] {
            assert!(!callable(name), "{name}");
        }
    }

    /// A cell goes into the script that asks Excel as it stands, so only the
    /// name of one cell is let through, and anything else is refused before
    /// any backend is asked.
    #[test]
    fn only_the_name_of_one_cell_is_asked_about() {
        for cell in ["A1", "b2", "XFD1048576"] {
            assert!(is_a_cell(cell), "{cell}");
        }
        for cell in [
            "",
            "A",
            "1",
            "A0",
            "A1:B2",
            "$A$1",
            "A1\"",
            "A1'",
            "A 1",
            "ABCD1",
            "A12345678",
            "É1",
            "A1B",
        ] {
            assert!(!is_a_cell(cell), "{cell}");
            let refused = |said: Option<Verdict>| {
                assert!(
                    matches!(&said, Some(Verdict::Unavailable(why)) if why.contains("name one cell")),
                    "{cell}: {said:?}"
                );
            };
            let package = Path::new("nowhere.xlsx");
            refused(shown(package, &["A1", cell]).err());
            refused(r1c1(package, &[cell]).err());
            refused(protection(package, &[cell]).err());
        }
    }

    /// A name that is not callable is refused before any backend is asked,
    /// so this holds on every platform without an Excel.
    #[test]
    fn an_uncallable_name_is_no_answer_before_excel_is_asked() {
        let Err(Verdict::Unavailable(why)) = ran(Path::new("nowhere.xlsm"), "Probe()") else {
            panic!("a name that cannot go into a formula is no answer")
        };
        assert!(why.contains("Probe()"), "{why}");
    }

    /// The control is a package, not a placeholder: a zip, holding a
    /// workbook.
    #[test]
    fn the_control_is_a_workbook() {
        assert!(CONTROL.starts_with(b"PK\x03\x04"), "a zip begins so");
        let names = |needle: &[u8]| CONTROL.windows(needle.len()).any(|w| w == needle);
        assert!(names(b"xl/workbook.xml"));
        assert!(names(b"[Content_Types].xml"));
    }

    /// Visual Basic's words are kept and its question is dropped, since it
    /// was answered; the repair Excel offered after is said when it was.
    #[test]
    fn a_load_failure_keeps_what_visual_basic_said_and_not_what_it_asked() {
        assert_eq!(
            load_failure(
                "An error occurred while loading 'Module1'. Do you want to continue loading the \
                 project?; Excel then offered to repair the workbook."
            ),
            "An error occurred while loading 'Module1'. Excel then offered to repair the workbook."
        );
        assert_eq!(
            load_failure(
                "An error occurred while loading 'Module1'. Do you want to continue loading the project?"
            ),
            "An error occurred while loading 'Module1'."
        );
        assert_eq!(load_failure("something else"), "something else");
    }

    /// The question is found by its shape, the last sentence ending in `?`,
    /// so it is dropped in any language: here the prompt as Windows recorded
    /// it in English and in French, two spaces between its sentences (#11).
    #[test]
    fn a_load_failure_drops_the_question_in_any_language() {
        assert_eq!(
            load_failure(
                "An error occurred while loading 'Module1'.  Do you want to continue loading \
                 the project?"
            ),
            "An error occurred while loading 'Module1'."
        );
        assert_eq!(
            load_failure(
                "Une erreur s'est produite au cours du chargement de 'Module1'.  Voulez-vous \
                 continuer le chargement du projet ?"
            ),
            "Une erreur s'est produite au cours du chargement de 'Module1'."
        );
        assert_eq!(
            load_failure(
                "Une erreur s'est produite au cours du chargement de 'Module1'. Voulez-vous \
                 continuer le chargement du projet ?; Excel then offered to repair the workbook."
            ),
            "Une erreur s'est produite au cours du chargement de 'Module1'. Excel then offered \
             to repair the workbook."
        );
        assert_eq!(
            load_failure("Loading 'A.B' failed.  Continue?"),
            "Loading 'A.B' failed."
        );
    }

    /// Short of that shape the answer carries all the words: no question, a
    /// question that is not the last sentence, or nothing before it.
    #[test]
    fn a_load_failure_without_the_shape_keeps_every_word() {
        for said in [
            "An error occurred while loading 'Module1'.",
            "Is 'Module1' there?  It could not be loaded.",
            "Do you want to continue loading the project?",
        ] {
            assert_eq!(load_failure(said), said);
        }
    }
}
