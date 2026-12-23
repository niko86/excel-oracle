//! The Mac backend: Excel or Word handed the package through LaunchServices,
//! and the verdict read off the screen through System Events.
//!
//! ## Why Excel is driven the way it is
//!
//! Excel is sandboxed, so it may only read a file it has been handed access
//! to. Told to `open` a path over an Apple Event it puts up the sandbox's own
//! file-open panel and waits for a human, which arrives here as a timeout with
//! nothing said. Handed the file through LaunchServices, the way a double
//! click does it, it is granted the file and opens it. So the package is
//! always opened with `/usr/bin/open -a`, and Apple Events are only ever used
//! to ask questions afterwards.
//!
//! Excel is also never launched by an Apple Event, and never opened into at no
//! windows. An Excel that an Apple Event started comes up with no window, and
//! an Excel showing no window wedges when a document is opened into it: it
//! goes on answering questions cheerfully and silently does nothing it is
//! told, and only a kill gets it back. So every run starts from an Excel that
//! is not running, the package itself is the launch — which also avoids the
//! empty `Book1` a document-less launch creates — and Excel is quit afterwards
//! rather than left sitting at no windows.
//!
//! The repair prompt is a modal dialog rather than anything Excel's scripting
//! interface reports, so System Events reads it and answers it. The verdict is
//! also legible after the fact in the document window's title, which Excel
//! suffixes with `Repaired`, and both are believed.
//!
//! ADR-0001 records how each of these was found.
//!
//! ## Word
//!
//! Word is driven the same way, by the same looks and presses. It differs in
//! what it shows, which [`opening_in_word`] reads, and in opening the control
//! first: Word says no more of a damaged package than that it *experienced an
//! error trying to open the file*, which could be said of a broken session.
//!
//! ## Where things are
//!
//! AppleScript here only looks and presses, and what a look means is decided
//! in Rust, by a rule for each stage: [`opening`], [`opening_in_word`],
//! [`clearing`], [`starting`], [`dismissing`] and [`tidying`]. A rule is given
//! a look and nothing else, so each is tested on every platform without an
//! Excel. ADR-0003 records why.
//!
//! - [`look`] is what a look finds and what a press is told.
//! - [`dialogs`] has every dialog the oracle knows, once.
//! - [`titles`] has what a package is called on the screen.
//! - [`office`] is the seam to the application: all that reaches out to Excel
//!   or Word goes through [`Office`], which a test fills with one that is
//!   written down.
//! - This file has the questions, the life of one from the application being
//!   made ready to its being put away ([`held_open`]), the rules, and the wait.

mod dialogs;
mod look;
mod office;
mod titles;

use std::path::Path;
use std::time::Duration;

use crate::turn::{self, Turn};
use crate::{
    Application, Control, Ran, Reading, Verdict, Where, answered_clean, load_failure, ran_from,
    tracing,
};
use dialogs::{Kind, Known};
use look::{Dialog, Look, Press, Window, described, holds};
use office::{Installed, Office, reads_the_screen};
use titles::{file_name, is_ours, said_of, theirs};

/// How long to wait for the application to open the package. Generous, because a cold
/// Excel took some twenty seconds to draw its first window on the Mac this
/// was proved on, and a laden one takes longer.
const WAIT: u32 = 90;

/// How long to leave between an application going and the next one being asked for.
const SETTLE: Duration = Duration::from_millis(2000);

/// How often the screen is looked at: twice a second.
const EVERY: Duration = Duration::from_millis(500);

pub(crate) fn opened_by(application: Application, at: &Where, package: &Path) -> Verdict {
    if application == Application::Word {
        // Word says the same of a package it may not read as of one it cannot
        // make sense of, so the first is ruled out before Word is asked.
        if let Err(why) = std::fs::File::open(package) {
            return Verdict::Unavailable(format!("{} cannot be read: {why}", package.display()));
        }
    }
    match open_then(application, at, package, |_| Ok(())) {
        Ok(()) => Verdict::Clean,
        Err(verdict) => verdict,
    }
}

/// Take a turn at `application`, have it open `package`, and while it holds it
/// open clean, `ask` it something: [`held_open`], once it is known that the
/// application is there and the screen can be read.
fn open_then<T>(
    application: Application,
    at: &Where,
    package: &Path,
    ask: impl FnOnce(&mut Installed) -> Result<T, String>,
) -> Result<T, Verdict> {
    let bundle = Path::new(at.as_str());
    if !bundle.exists() {
        return Err(Verdict::Unavailable(format!(
            "{} is not installed: no {}",
            application.name(),
            bundle.display()
        )));
    }
    if let Some(refusal) = reads_the_screen() {
        return Err(Verdict::Unavailable(refusal));
    }
    let _turn = turn::kept()
        .and_then(|directory| Turn::taken(&directory, application, turn::PATIENCE))
        .map_err(Verdict::Unavailable)?;
    held_open(&mut Installed::of(application), package, ask)
}

/// The life of a question: the application made ready, `package` opened in it,
/// `ask` put to it while it holds the package open clean, and the application
/// put away whatever happened. The order is what keeps somebody else's work
/// safe (ADR-0005), and is held to by this file's tests with an [`Office`] that
/// is written down.
///
/// Word opens the control first and keeps it open, so that a package it then
/// cannot open is what is wrong, and not Word or the session. Excel needs no
/// such proof here: its repair prompt says which it is.
///
/// Anything short of a clean open is the verdict it was: a repair, or no
/// answer and why. A question Excel would not answer once the workbook was
/// open is no answer either, and says so.
fn held_open<O: Office, T>(
    office: &mut O,
    package: &Path,
    ask: impl FnOnce(&mut O) -> Result<T, String>,
) -> Result<T, Verdict> {
    if let Some(refusal) = readied(office) {
        return Err(Verdict::Unavailable(refusal));
    }
    let control = match office.application() {
        Application::Excel => None,
        Application::Word => Some(Control::written(Application::Word).map_err(|why| {
            Verdict::Unavailable(format!("the control package could not be written: {why}"))
        })?),
    };
    let control = control.as_ref().map(Control::path);
    let verdict = match control {
        None => watched(office, package),
        Some(control) => after_the_control(office, control, package),
    };
    let answer = answered_clean(verdict, || ask(office));
    let handed: Vec<&Path> = control.into_iter().chain([package]).collect();
    tidied(office, &handed);
    answer
}

/// The verdict on `package`, once `control` is open clean beside it. A
/// control that does not open clean leaves no verdict to be had.
fn after_the_control(office: &mut impl Office, control: &Path, package: &Path) -> Verdict {
    match watched(office, control) {
        Verdict::Clean => watched(office, package),
        other => Verdict::Unavailable(format!(
            "{} did not open the control clean, so nothing it says of another package can be \
             believed: {other:?}",
            office.application().name()
        )),
    }
}

impl Reading {
    /// What gives it of the range that `range` names, as text, in the words of
    /// Excel's scripting dictionary.
    fn asked_of(self, range: &str) -> String {
        match self {
            Reading::Protection => format!(
                "((locked of {range}) as text) & \" \" & ((formula hidden of {range}) as text)"
            ),
            Reading::Shown => format!("(string value of {range})"),
            Reading::R1c1 => format!("(formula r1c1 of {range})"),
        }
    }
}

/// The questions about cells, on the Mac: the workbook opened as
/// [`opened`](crate::opened) opens it, and what `reading` names of each cell
/// asked for over an Apple Event while it is open, one line a cell. Asking is
/// all an Apple Event is used for here, as everywhere in this backend, and
/// nothing is told to calculate.
pub(crate) fn cells_by(
    at: &Where,
    package: &Path,
    cells: &[&str],
    reading: Reading,
) -> Result<String, Verdict> {
    open_then(Application::Excel, at, package, |office| {
        cells_said(office, package, cells, reading)
    })
}

/// What Excel says of `cells` of the package it holds open, once nothing
/// stands over the workbook.
///
/// The tab is `character id 9` and not AppleScript's `tab`: inside a `tell`
/// to Excel the word is Excel's, and on 2026-12-18 the line came back
/// `A1tab1` from Excel for Mac 16.118.
fn cells_said(
    office: &mut impl Office,
    package: &Path,
    cells: &[&str],
    reading: Reading,
) -> Result<String, String> {
    cleared(office)?;
    let book = its_workbook(office, package)?;
    let asking: String = cells
        .iter()
        .map(|cell| {
            let property = reading.asked_of(&format!("range \"{cell}\" of worksheet 1 of {book}"));
            format!("set said to said & \"{cell}\" & (character id 9) & {property} & linefeed\n")
        })
        .collect();
    let said = office.tell(&format!("set said to \"\"\n{asking}return said"))?;
    if tracing() {
        eprintln!("oracle: Excel gives, for {reading:?}, {said:?}");
    }
    Ok(said)
}

/// [`ran`](crate::ran), on the Mac: the workbook opened as
/// [`opened`](crate::opened) opens it, its macros enabled, and `function` run
/// by a formula in a cell of a sheet added for the purpose.
///
/// Excel asks whether to enable macros the moment a package that has them
/// opens: an untitled dialog, *Disable Macros* or *Enable Macros*, over the
/// document window. The watcher reads the document window behind it as a
/// clean open, so the dialog is still up when this begins, and *Enable
/// Macros* is pressed through the accessibility interface, the way the
/// repair prompt is answered. No dialog at all is not a failure: an Excel set
/// to enable macros without asking shows none, and an Excel set never to run
/// them shows none either, and then the formula says `#NAME?`, or its
/// display language's form of it.
///
/// The function runs in a formula rather than through `run VB macro`. That
/// command does return a function's value, but an error raised inside the
/// function stops it behind VBA's own error window, and pressing *End* there
/// crashed Excel on the Mac it was tried on (niko86/vbasplice#34). A formula
/// that fails just shows an error value in its cell. The sheet is added so
/// that nothing of the package's own is written over, and the workbook is
/// closed without saving, as always.
///
/// Excel's `value` of a cell holding an error is `missing value`, and of a
/// cell holding text is that text, so which of the two came back is read from
/// `value` and never from what the cell shows: a function returning the text
/// `#VALUE!` is a value.
pub(crate) fn ran_by(at: &Where, package: &Path, function: &str) -> Result<Ran, Verdict> {
    open_then(Application::Excel, at, package, |office| {
        ran_in(office, package, function)
    })
}

/// How many looks to give a dialog that asks about macros to come up, and a
/// project that loads without asking to say that it will not.
const BEFORE_MACROS: u32 = 18;

/// How many looks to give the project once its macros are enabled. It loads
/// once the dialog goes, and a formula asked for in that moment can find no
/// function yet. Waiting is also when a project that will not load says so.
const AFTER_MACROS: u32 = 8;

/// [`ran_by`]'s asking, of the package Excel holds open.
fn ran_in(office: &mut impl Office, package: &Path, function: &str) -> Result<Ran, String> {
    let mut enabled = "not asked about";
    let mut looks = BEFORE_MACROS;
    let mut answered = 0;
    loop {
        match until(looks, office, starting)? {
            Waited::GaveUp { last } => match last.iter().any(Window::is_dialog) {
                true => return Err(in_the_way(&last)),
                false => break,
            },
            Waited::Answered(Started::Enabled) => {
                enabled = "enabled";
                looks = AFTER_MACROS;
            }
            Waited::Answered(Started::Cleared) => {}
            Waited::Answered(Started::WillNotLoad(said)) => {
                let offered = until(10, office, |look| dismissing(look, Kind::RepairOffer))?;
                let why = match offered {
                    Waited::Answered(()) => {
                        format!("{said}; Excel then offered to repair the workbook.")
                    }
                    Waited::GaveUp { .. } => said,
                };
                if tracing() {
                    eprintln!("oracle: macros {enabled}; the project did not load: {why}");
                }
                return Ok(Ran::Failed(load_failure(&why)));
            }
        }
        answered += 1;
        if answered > MOST_ANSWERED {
            return Err(still_in_the_way());
        }
    }
    let book = its_workbook(office, package)?;
    let said = office.tell(&format!(
        "set s to make new worksheet at end of {book}\n\
         set r to range \"A1\" of s\n\
         set formula of r to \"={function}()\"\n\
         calculate\n\
         set v to value of r\n\
         if v is missing value then return \"failed \" & (string value of r)\n\
         return \"returned \" & (v as text)"
    ))?;
    if tracing() {
        eprintln!("oracle: macros {enabled}; {function} said {said:?}");
    }
    ran_from(said.trim_end_matches(['\r', '\n']))
}

/// What a rule makes of a look.
#[derive(Debug, PartialEq)]
enum Next<T> {
    /// Nothing on the screen settles it yet.
    Wait,
    /// The screen settles it.
    Answer(T),
    /// The screen settles it once this is pressed. A press that finds its
    /// dialog gone settles nothing, and the screen is looked at again.
    Press(Press, T),
}

/// The rule for a package Excel is opening, `name` on disk.
///
/// Three things settle it: the repair prompt, which is answered `No` so that
/// Excel recovers nothing and leaves nothing behind; the sandbox's own
/// file-open panel, which means Excel was never granted the file and there is
/// no verdict to be had; and the document window, whose title Excel follows
/// with `Repaired` when it opened a recovered copy. The title must be the
/// package's own ([`said_of`]): a package may be named `x-repaired`, and
/// another's name may hold this one's. The first window that
/// settles it does, front first, and a dialog is never read as a document: the
/// macros dialog over the package's own window leaves that window a clean
/// open. Anything else, a dialog nobody has seen before included, is waited
/// through.
fn opening(look: &[Window], name: &str) -> Next<Verdict> {
    for window in look {
        if window.is_dialog() {
            let Some(known) = Known::of(window) else {
                continue;
            };
            match known.kind {
                Kind::RepairOffer => {
                    return Next::Press(known.safe_answer(), Verdict::Repair(window.words()));
                }
                Kind::FileOpen => {
                    let refused = Verdict::Unavailable(
                        "Excel was not granted the file and asked for it".to_owned(),
                    );
                    return match window.has(known.safely) {
                        true => Next::Press(known.safe_answer(), refused),
                        false => Next::Answer(refused),
                    };
                }
                _ => {}
            }
        } else if let Some(said) = said_of(&window.name, name) {
            return Next::Answer(match holds(&said, "Repaired") {
                true => Verdict::Repair(None),
                false => Verdict::Clean,
            });
        }
    }
    Next::Wait
}

/// The rule for `name` being opened by Word, once the control is open.
///
/// Word's offer to recover the package is answered `No`, so that nothing is
/// recovered, and Word then says it could not open the package, which
/// [`watched`] dismisses. A package whose document is not XML it says that of
/// at once. Both are a repair, with what Word said first. The clean open is a
/// window titled for the package.
///
/// Dialogs are read before windows, and the title must be the package's own
/// and not merely hold its name, because the control's window is up too. Word
/// titles a window with the package's name less its extension, square
/// brackets kept, and puts `  -  Compatibility Mode` after it for a package
/// that asks for no later mode, and `  -  Read-Only` before that for one it may
/// not write. A copy it recovered is titled `Document1`, so a recovery never
/// reads as a clean open. All of it was seen on Word for Mac 16.118 on
/// 2026-12-22 (#25). Anything else is waited through.
fn opening_in_word(look: &[Window], name: &str) -> Next<Verdict> {
    for window in look {
        if let Some(known) = Known::of(window)
            .filter(|known| matches!(known.kind, Kind::Unreadable | Kind::WouldNotOpen))
        {
            return Next::Press(known.safe_answer(), Verdict::Repair(window.words()));
        }
    }
    match look
        .iter()
        .any(|window| !window.is_dialog() && said_of(&window.name, name).is_some())
    {
        true => Next::Answer(Verdict::Clean),
        false => Next::Wait,
    }
}

/// The rule for a dialog that follows another, and says nothing new: it is
/// answered safely.
fn dismissing(look: &[Window], kind: Kind) -> Next<()> {
    match look
        .iter()
        .filter_map(Known::of)
        .find(|known| known.kind == kind)
    {
        Some(known) => Next::Press(known.safe_answer(), ()),
        None => Next::Wait,
    }
}

/// What was answered on the way to a workbook's macros being ready to run.
#[derive(Debug, PartialEq)]
enum Started {
    /// Excel asked about macros, and they were enabled.
    Enabled,
    /// Something else stood over the workbook.
    Cleared,
    /// Visual Basic could not load the project, and said this.
    WillNotLoad(String),
}

/// The rule for a workbook's macros being made ready: *Enable Macros* is
/// pressed where Excel offers it, and whatever else comes up over a workbook
/// opened clean is answered safely. A package with macros and links puts up
/// one after the other, seen on Excel for Mac on 2026-12-23. No dialog for as
/// long as the wait lasts is a project that loaded.
///
/// A module Visual Basic cannot load stops the load behind a dialog of its
/// own once macros are enabled. While it is up Excel answers no Apple Event,
/// so it is answered `No` here, before anything is asked of the workbook. Its
/// words are kept without the heading, *Microsoft Visual Basic*, that every
/// such dialog carries. Seen on Excel for Mac 16.115.3 with a module stored
/// as one raw chunk (niko86/vbasplice#36); a finding about the package, so it
/// is [`Ran::Failed`] with Visual Basic's words, decided on 2026-12-11.
fn starting(look: &[Window]) -> Next<Started> {
    for window in look {
        let Some(known) = Known::of(window) else {
            continue;
        };
        match known.kind {
            Kind::Macros => return Next::Press(known.answered("Enable Macros"), Started::Enabled),
            Kind::WillNotLoad => {
                let said = window
                    .texts
                    .iter()
                    .filter(|text| !text.eq_ignore_ascii_case("Microsoft Visual Basic"))
                    .map(String::as_str)
                    .collect();
                return Next::Press(known.safe_answer(), Started::WillNotLoad(said));
            }
            _ if known.over_a_clean_open => {
                return Next::Press(known.safe_answer(), Started::Cleared);
            }
            _ => {}
        }
    }
    Next::Wait
}

/// The rule for asking about cells: nothing stands over the workbook.
///
/// Some dialogs come up over a package Excel opened clean, and [`opening`]
/// reads past them to the document window behind. Each is answered safely: a
/// question about cells runs no macro, and the package's own values are kept
/// with nothing fetched for its links.
///
/// Answers whether it pressed anything, so that the screen is looked at
/// again, and a look with no dialog in it is clear. A dialog of any other
/// kind is waited through.
fn clearing(look: &[Window]) -> Next<bool> {
    if !look.iter().any(Window::is_dialog) {
        return Next::Answer(false);
    }
    match look
        .iter()
        .filter_map(Known::of)
        .find(|known| known.over_a_clean_open)
    {
        Some(known) => Next::Press(known.safe_answer(), true),
        None => Next::Wait,
    }
}

/// The most dialogs answered over one workbook before it is given up on: more
/// than Excel was seen to put up, so that one a press does not take away is
/// not pressed for ever.
const MOST_ANSWERED: u32 = 4;

/// Clear the way to a workbook opened clean by [`clearing`]'s rule, before
/// anything is asked about its cells. A dialog the rule does not know, still
/// up after ten looks (five seconds at [`EVERY`]), is no answer, and says what
/// it was.
fn cleared(office: &mut impl Office) -> Result<(), String> {
    for _ in 0..=MOST_ANSWERED {
        match until(10, office, clearing)? {
            Waited::Answered(false) => return Ok(()),
            Waited::Answered(true) => {}
            Waited::GaveUp { last } => return Err(in_the_way(&last)),
        }
    }
    Err(still_in_the_way())
}

fn in_the_way(look: &[Window]) -> String {
    format!("a dialog stood over the workbook: {}", described(look))
}

fn still_in_the_way() -> String {
    format!("more than {MOST_ANSWERED} dialogs stood over the workbook, one after another")
}

/// The rule for putting the application away: answer each dialog safely, so
/// that the next thing it is told is acted on rather than queued behind a
/// modal window. One nobody has seen before is answered with the first of
/// `No`, `Cancel` and `OK` that it has, and one with none of them is left.
fn tidying(look: &[Window]) -> Vec<Press> {
    look.iter()
        .filter(|window| window.is_dialog())
        .filter_map(|window| match Known::of(window) {
            Some(known) if window.has(known.safely) => Some(known.safe_answer()),
            _ => ["No", "Cancel", "OK"]
                .into_iter()
                .find(|button| window.has(button))
                .map(|button| Press {
                    button,
                    dialog: Dialog::Having(button),
                }),
        })
        .collect()
}

/// How a wait ended.
#[derive(Debug, PartialEq)]
enum Waited<T> {
    Answered(T),
    /// The rule never answered. `last` is the last look that showed any
    /// window, which is the nearest thing there is to why.
    GaveUp {
        last: Look,
    },
}

/// Look at the screen up to `ticks` times, one look [`EVERY`] so often, until
/// `rule` answers, pressing what it says to press on the way.
///
/// The looks are held to the clock rather than spaced by a sleep, because a
/// look takes a few tenths of a second itself, and a wait of ninety seconds
/// that slept half a second between looks would be one of nearer a hundred
/// and fifty.
///
/// It polls rather than waiting on Excel, because the answer may arrive as a
/// modal dialog, which is not something an open would return. With
/// [`TRACE`](crate::TRACE) set, each look that differs from the one before is
/// printed, so a run's trace is everything the application showed.
fn until<T>(
    ticks: u32,
    office: &mut impl Office,
    rule: impl Fn(&[Window]) -> Next<T>,
) -> Result<Waited<T>, String> {
    let mut last = Look::new();
    let mut before = None;
    let started = office.clock();
    for tick in 1..=ticks {
        if let Some(early) = (EVERY * tick).checked_sub(office.clock() - started) {
            office.pause(early);
        }
        let look = office.look()?;
        if tracing() && before.as_ref() != Some(&look) {
            eprintln!("oracle: the screen shows {}", described(&look));
            before = Some(look.clone());
        }
        match rule(&look) {
            Next::Wait => {}
            Next::Answer(answer) => return Ok(Waited::Answered(answer)),
            Next::Press(press, answer) => {
                if office.press(&press)? {
                    return Ok(Waited::Answered(answer));
                }
            }
        }
        if !look.is_empty() {
            last = look;
        }
    }
    Ok(Waited::GaveUp { last })
}

/// Get the application into the state the oracle needs, or say why it cannot
/// be had.
///
/// The state it needs is not running, so that the package itself is what
/// launches it. That is the one route into Excel that works: told to open a
/// document while it is showing no window, Excel wedges — it stops answering
/// and no window ever appears — and only a kill gets it back. Word is held to
/// the same.
///
/// So one that is running is looked at rather than used. One with a package
/// open, or with any window at all, belongs to whoever is at the machine and
/// the oracle refuses rather than closing their work or taking their screen.
/// One showing nothing is nobody's, and is asked to quit, or killed if it is
/// already wedged and past asking.
fn readied(office: &mut impl Office) -> Option<String> {
    if !office.running() {
        return None;
    }
    let (name, held) = (
        office.application().name(),
        office.application().calls_a_package(),
    );
    // Read off the screen because a wedged Excel will not answer for itself. A
    // screen that cannot be read is not one showing nothing.
    let showing = looked(office).map_or(1, |look| look.len());
    match holding(office) {
        Ok(open) if open > 0 => Some(format!(
            "{name} already has {open} {held}(s) open, and the oracle will not close them"
        )),
        Ok(_) if showing > 0 => Some(format!(
            "{name} is open in front of someone, showing {showing} window(s), and the oracle \
             will not take the screen from them"
        )),
        Ok(_) => closed_down(office, None, &[]),
        Err(why) if showing == 0 => closed_down(office, Some(why), &[]),
        Err(why) => Some(format!(
            "{name} is running and will not answer, and is showing {showing} window(s) that \
             someone may be in the middle of: {why}"
        )),
    }
}

/// Take the application away, so that the launch which follows starts a fresh
/// one, or say why it was left. `wedged` carries why it stopped answering,
/// when it had stopped: one past asking is killed rather than asked.
///
/// One holding anything but what it was `handed` is left as it is, since that
/// is someone's work ([`left_to_them`]). It is looked at again before it is killed,
/// because an application that would not quit may be one asking them whether
/// to save. For the same reason it is told to quit asking about changes: what
/// the oracle opened is closed by then, so there is nothing to ask unless
/// somebody opened something in the moment between.
fn closed_down(
    office: &mut impl Office,
    wedged: Option<String>,
    handed: &[&Path],
) -> Option<String> {
    let name = office.application().name();
    if wedged.is_none() {
        // One with nothing open names nothing, and one that will not say is
        // judged by what it is showing.
        let open = open_in(office).unwrap_or_default();
        if let Some(left) = left_to_them(office, &open, handed) {
            return Some(left);
        }
        let _ = office.tell("quit saving ask");
        if gone(office) {
            return None;
        }
    }
    if let Some(left) = left_to_them(office, &[], handed) {
        return Some(left);
    }
    office.kill();
    if gone(office) {
        return None;
    }
    Some(match wedged {
        Some(why) => format!("{name} is wedged and would not be killed: {why}"),
        None => format!("{name} would neither quit nor be killed"),
    })
}

/// Why the application is to be left running, if it is: something is `open`
/// in it or showing that the oracle did not hand over ([`theirs`]), or what it
/// is showing cannot be read, and then it may be holding somebody's work.
fn left_to_them(office: &mut impl Office, open: &[String], handed: &[&Path]) -> Option<String> {
    let name = office.application().name();
    match looked(office) {
        Ok(look) => theirs(&look, open, handed).map(|theirs| {
            format!(
                "{name} was left running, because {theirs} is open in it and the oracle did not \
                 open that"
            )
        }),
        Err(why) => Some(format!(
            "{name} was left running, because what it is showing could not be read, and \
             somebody's work may be open in it: {why}"
        )),
    }
}

/// A look that decides whether the application may be taken away. A window
/// that goes while it is being read fails the look, so a failure is only
/// believed the third time.
fn looked(office: &mut impl Office) -> Result<Look, String> {
    for _ in 0..2 {
        if let Ok(look) = office.look() {
            return Ok(look);
        }
        office.pause(EVERY);
    }
    office.look()
}

/// What the application calls each package it has open.
fn open_in(office: &mut impl Office) -> Result<Vec<String>, String> {
    let held = office.application().calls_a_package();
    let said = office.tell(&format!(
        "set said to \"\"\nrepeat with n in (get name of every {held})\n\
             set said to said & n & linefeed\nend repeat\nreturn said"
    ))?;
    Ok(said
        .lines()
        .filter(|name| !name.is_empty())
        .map(str::to_owned)
        .collect())
}

/// How AppleScript is told which open package is meant.
fn named(application: Application, open: &str) -> String {
    let held = application.calls_a_package();
    let open = open.replace('\\', "\\\\").replace('"', "\\\"");
    format!("{held} \"{open}\"")
}

/// The workbook Excel opened `package` as, for a script to ask. It is named
/// rather than called the active one, because somebody may have opened
/// another since, and [`ran_in`] writes into the one it asks. Excel's own name
/// for it is what is used: `X [v1].xlsx` it calls `X (v1).xlsx`, and does not
/// know by the first.
fn its_workbook(office: &mut impl Office, package: &Path) -> Result<String, String> {
    open_in(office)?
        .iter()
        .find(|open| is_ours(open, &[package]))
        .map(|open| named(Application::Excel, open))
        .ok_or_else(|| format!("Excel has no workbook called {} open", file_name(package)))
}

/// Wait for the application to leave the process table, and say whether it
/// did.
///
/// A moment is left after it goes. Leaving the process table is not the same
/// as LaunchServices having finished with it, and an open asked for in that
/// gap is one Excel never acts on.
fn gone(office: &mut impl Office) -> bool {
    for _ in 0..60 {
        if !office.running() {
            office.pause(SETTLE);
            return true;
        }
        office.pause(Duration::from_millis(250));
    }
    false
}

/// How many packages the application has open.
fn holding(office: &mut impl Office) -> Result<u32, String> {
    let application = office.application();
    let held = application.calls_a_package();
    let said = office.tell(&format!("set n to (count of {held}s)\nreturn n as text"))?;
    said.trim().parse().map_err(|_| {
        format!(
            "{} gave no number of {held}s: {}",
            application.name(),
            said.trim()
        )
    })
}

/// Hand the application the package and watch it until it says something: a
/// repair prompt, a window, or nothing at all for long enough that there is
/// no answer to be had. The screen is looked at twice a second, and
/// [`opening`] or [`opening_in_word`] says what each look means.
fn watched(office: &mut impl Office, package: &Path) -> Verdict {
    if let Err(why) = office.launch(package) {
        return Verdict::Unavailable(why);
    }
    let name = file_name(package);
    let application = office.application();
    let waited = until(WAIT * 2, office, |look| match application {
        Application::Excel => opening(look, &name),
        Application::Word => opening_in_word(look, &name),
    });
    let verdict = match waited {
        Err(why) => Verdict::Unavailable(why),
        Ok(Waited::Answered(verdict)) => verdict,
        Ok(Waited::GaveUp { last }) => Verdict::Unavailable(format!(
            "{} neither opened {name} nor said why within {WAIT} seconds; last seen: {}",
            application.name(),
            described(&last)
        )),
    };
    if application == Application::Word && matches!(verdict, Verdict::Repair(_)) {
        // The dialog that follows a refused offer takes a moment to come up,
        // and Word will not quit from under it. A package Word could not open
        // at all has had it already, and then this waits for nothing.
        let _ = until(4, office, |look| dismissing(look, Kind::WouldNotOpen));
    }
    if tracing() {
        eprintln!("oracle: watching {name} open came to {verdict:?}");
    }
    verdict
}

/// Put the application away, whatever happened, closing the packages it was
/// `handed` and nothing else: somebody may have opened their own while the
/// question was asked, and then the application is left to them. A dialog is answered before
/// the packages are closed, because a modal one stops it acting on anything
/// it is told, and it is then quit rather than left sitting at no windows,
/// which is the state the next run must not open into.
///
/// Answering one dialog may bring up another, as Word's does when its offer
/// to recover a package is answered `No`, so the screen is looked at until it
/// shows none that can be answered.
fn tidied(office: &mut impl Office, handed: &[&Path]) {
    if !office.running() {
        return;
    }
    for _ in 0..5 {
        let presses = office.look().map(|look| tidying(&look)).unwrap_or_default();
        if presses.is_empty() {
            break;
        }
        for press in presses {
            let _ = office.press(&press);
        }
        office.pause(EVERY);
    }
    for open in open_in(office).unwrap_or_default() {
        if is_ours(&open, handed) {
            let open = named(office.application(), &open);
            let _ = office.tell(&format!("close {open} saving no"));
        }
    }
    if let Some(why) = closed_down(office, None, handed) {
        eprintln!("oracle: {why}");
    }
}

#[cfg(test)]
mod tests {
    use super::look::written::{dialog, document};
    use super::*;
    use std::collections::VecDeque;

    const OFFER: &str = "We found a problem with some content in 'a.xlsm'. Do you want us to \
                         try to recover as much as we can?";
    const WILL_NOT_LOAD: &str =
        "An error occurred while loading 'Module1'. Do you want to continue loading the project?";
    const LINKS: &str =
        "This workbook contains links to one or more external sources that could be unsafe.";

    fn links() -> Window {
        dialog("", &[LINKS], &["Don't Update", "Update"])
    }

    fn macros() -> Window {
        dialog("", &[], &["Disable Macros", "Enable Macros"])
    }

    fn offer() -> Window {
        dialog("", &[OFFER], &["Yes", "No"])
    }

    fn known(window: &Window) -> &'static Known {
        Known::of(window).expect("a dialog the oracle knows")
    }

    /// An application that is written down. It is up or not, has packages open
    /// and windows showing, answers nothing while a dialog is up, as Excel
    /// does, and keeps what was done to it in order. Its clock moves only when
    /// it is waited for.
    struct Written {
        application: Application,
        up: bool,
        open: Vec<String>,
        windows: Look,
        /// Dialogs that come up one at a time, each once the one before it has
        /// been answered.
        queued: VecDeque<Window>,
        /// Looks given one after another in place of `windows`, the last one
        /// for good.
        looks: VecDeque<Look>,
        /// What a package handed over brings up in front of its own window.
        /// Word's control brings up nothing.
        brings: Vec<Window>,
        /// Whether a package that is handed over gets a window.
        opens: bool,
        /// What somebody opens for themselves as soon as a question is asked.
        meanwhile: Option<&'static str>,
        /// What a script that is neither housekeeping nor a name comes to.
        answers: &'static str,
        /// Whether it answers when told something.
        speaks: bool,
        quits: bool,
        seen: bool,
        lands: bool,
        clock: Duration,
        /// What was done to it, in order.
        done: Vec<String>,
        /// The last script that was a question and not housekeeping.
        asked: String,
    }

    impl Written {
        fn of(application: Application) -> Self {
            Written {
                application,
                up: false,
                open: Vec::new(),
                windows: Look::new(),
                queued: VecDeque::new(),
                looks: VecDeque::new(),
                brings: Vec::new(),
                opens: true,
                meanwhile: None,
                answers: "",
                speaks: true,
                quits: true,
                seen: true,
                lands: true,
                clock: Duration::from_secs(1000),
                done: Vec::new(),
                asked: String::new(),
            }
        }

        fn showing(looks: &[Look]) -> Self {
            Written {
                up: true,
                looks: looks.iter().cloned().collect(),
                ..Written::of(Application::Excel)
            }
        }

        fn opened(&mut self, name: &str) {
            let title = name.rsplit_once('.').map_or(name, |(stem, _)| stem);
            self.open.push(name.to_owned());
            self.windows.push(document(title));
        }

        fn pressed(&self) -> Vec<&str> {
            self.done
                .iter()
                .filter_map(|did| did.strip_prefix("press "))
                .collect()
        }

        fn did(&self, what: &str) -> bool {
            self.done.iter().any(|did| did == what)
        }

        fn gone(&mut self) {
            self.up = false;
            self.open.clear();
            self.windows.clear();
        }
    }

    impl Office for Written {
        fn application(&self) -> Application {
            self.application
        }

        fn look(&mut self) -> Result<Look, String> {
            if !self.seen {
                return Err("System Events got an error".to_owned());
            }
            Ok(match self.looks.len() {
                0 => self.windows.clone(),
                1 => self.looks[0].clone(),
                _ => self.looks.pop_front().expect("a look"),
            })
        }

        fn press(&mut self, press: &Press) -> Result<bool, String> {
            self.done.push(format!("press {}", press.button));
            if self.looks.is_empty() {
                let at = self
                    .windows
                    .iter()
                    .position(|window| press.dialog.is(window) && window.has(press.button));
                let Some(at) = at else { return Ok(false) };
                self.windows.remove(at);
                if let Some(next) = self.queued.pop_front() {
                    self.windows.insert(0, next);
                }
            }
            Ok(self.lands)
        }

        fn running(&mut self) -> bool {
            self.up
        }

        fn launch(&mut self, package: &Path) -> Result<(), String> {
            let name = file_name(package);
            self.up = true;
            let control = name.starts_with("office-oracle-control-");
            self.done.push(match control {
                true => "launch the control".to_owned(),
                false => format!("launch {name}"),
            });
            if control || self.opens {
                self.opened(&name);
            }
            if !control {
                let mut brings = VecDeque::from(std::mem::take(&mut self.brings));
                if let Some(first) = brings.pop_front() {
                    self.windows.insert(0, first);
                }
                self.queued = brings;
            }
            Ok(())
        }

        fn tell(&mut self, body: &str) -> Result<String, String> {
            assert!(
                self.up,
                "told something while not running, which launches it"
            );
            if !self.speaks || self.windows.iter().any(Window::is_dialog) {
                return Err("it would not answer (-1728)".to_owned());
            }
            if body.contains("get name of every") {
                return Ok(self.open.iter().map(|name| format!("{name}\n")).collect());
            }
            if body.contains("(count of") {
                return Ok(format!("{}\n", self.open.len()));
            }
            if body == "quit saving ask" {
                self.done.push("quit".to_owned());
                if self.quits {
                    self.gone();
                }
                return Ok(String::new());
            }
            if let Some(closing) = body.strip_prefix("close ") {
                let name = closing.split('"').nth(1).expect("a name in quotes");
                let at = self.open.iter().position(|open| open == name);
                let at = at.expect("only what is open is closed");
                self.open.remove(at);
                self.windows.remove(at);
                self.done
                    .push(match name.starts_with("office-oracle-control-") {
                        true => "close the control".to_owned(),
                        false => format!("close {name}"),
                    });
                return Ok(String::new());
            }
            self.done.push("ask".to_owned());
            self.asked = body.to_owned();
            if let Some(theirs) = self.meanwhile.take() {
                self.opened(theirs);
            }
            Ok(self.answers.to_owned())
        }

        fn kill(&mut self) {
            self.done.push("kill".to_owned());
            self.gone();
        }

        fn clock(&self) -> Duration {
            self.clock
        }

        fn pause(&mut self, wait: Duration) {
            self.clock += wait;
        }
    }

    /// A question in full: Excel is launched by the package, asked, has the
    /// package closed, and is quit, and nothing is killed.
    #[test]
    fn a_question_opens_asks_closes_and_quits() {
        let mut excel = Written::of(Application::Excel);
        excel.answers = "A1\t1\n";
        let said = held_open(&mut excel, Path::new("/t/a.xlsx"), |excel| {
            cells_said(excel, Path::new("/t/a.xlsx"), &["A1"], Reading::Shown)
        });
        assert_eq!(said, Ok("A1\t1\n".to_owned()));
        assert_eq!(excel.done, ["launch a.xlsx", "ask", "close a.xlsx", "quit"]);
        assert!(
            excel.asked.contains("worksheet 1 of workbook \"a.xlsx\""),
            "the workbook is asked by name: {}",
            excel.asked
        );
    }

    /// A package with links opens clean with a prompt over it, and that is
    /// answered before Excel is told to quit, which it will not do from under
    /// it: seen on 2026-12-23, when putting it away took a kill.
    #[test]
    fn a_package_with_links_is_put_away_without_a_kill() {
        let mut excel = Written::of(Application::Excel);
        excel.brings = vec![links()];
        let said = held_open(&mut excel, Path::new("/t/links.xlsx"), |_| Ok(()));
        assert_eq!(said, Ok(()));
        assert_eq!(
            excel.done,
            [
                "launch links.xlsx",
                "press Don't Update",
                "close links.xlsx",
                "quit"
            ]
        );
    }

    /// A package with macros and links puts up one dialog after the other, as
    /// seen on 2026-12-23. Its macros are enabled, its links are not fetched,
    /// and the function runs.
    #[test]
    fn a_function_runs_in_a_package_with_macros_and_links() {
        for brings in [vec![macros(), links()], vec![links(), macros()]] {
            let mut excel = Written::of(Application::Excel);
            excel.brings = brings;
            excel.answers = "returned old\n";
            let package = Path::new("/t/a.xlsm");
            let said = held_open(&mut excel, package, |excel| ran_in(excel, package, "Probe"));
            assert_eq!(said, Ok(Ran::Returned("old".to_owned())));
            let mut pressed = excel.pressed();
            pressed.sort_unstable();
            assert_eq!(pressed, ["Don't Update", "Enable Macros"]);
            assert!(
                excel.asked.contains("at end of workbook \"a.xlsm\"\n"),
                "the sheet is added to the package, by name: {}",
                excel.asked
            );
        }
    }

    /// A project that will not load answers with Visual Basic's words and the
    /// repair Excel offers after, each refused, and nothing is asked of the
    /// workbook.
    #[test]
    fn a_project_that_will_not_load_is_not_asked_to_run() {
        let mut excel = Written::of(Application::Excel);
        excel.brings = vec![
            macros(),
            dialog(
                "",
                &["Microsoft Visual Basic", WILL_NOT_LOAD],
                &["Yes", "No"],
            ),
            offer(),
        ];
        let package = Path::new("/t/a.xlsm");
        let said = held_open(&mut excel, package, |excel| ran_in(excel, package, "Probe"));
        assert_eq!(
            said,
            Ok(Ran::Failed(
                "An error occurred while loading 'Module1'. Excel then offered to repair the \
                 workbook."
                    .to_owned()
            ))
        );
        assert_eq!(excel.pressed(), ["Enable Macros", "No", "No"]);
        assert!(!excel.did("ask"));
    }

    /// A dialog nobody has seen before, standing over the workbook, is no
    /// answer and is named, whether a function or a cell was asked about.
    #[test]
    fn a_dialog_nobody_knows_over_the_workbook_is_no_answer_and_is_named() {
        let package = Path::new("/t/a.xlsm");
        let unknown = || vec![dialog("Other", &["Hello"], &["Stop"]), document("a")];
        let ran = ran_in(&mut Written::showing(&[unknown()]), package, "Probe");
        assert!(ran.is_err_and(|why| why.contains("Other")));
        let cells = cleared(&mut Written::showing(&[unknown()]));
        assert!(cells.is_err_and(|why| why.contains("Other")));
    }

    /// A dialog that comes back however often it is answered is given up on.
    #[test]
    fn a_dialog_that_is_never_done_with_is_given_up_on() {
        let package = Path::new("/t/a.xlsm");
        let over = || vec![links(), document("a")];
        let given_up = |said: Option<String>, excel: &Written| {
            assert!(said.is_some_and(|why| why.contains("more than 4 dialogs")));
            assert_eq!(excel.pressed().len(), 5);
        };
        let mut excel = Written::showing(&[over()]);
        given_up(cleared(&mut excel).err(), &excel);
        let mut excel = Written::showing(&[over()]);
        given_up(ran_in(&mut excel, package, "Probe").err(), &excel);
    }

    /// Somebody's own workbook, opened while the question was asked, is left
    /// open in an Excel left running; only the package is closed (ADR-0005).
    #[test]
    fn what_somebody_opens_meanwhile_is_left_open() {
        let mut excel = Written::of(Application::Excel);
        excel.meanwhile = Some("theirs.xlsx");
        let package = Path::new("/t/a.xlsx");
        let said = held_open(&mut excel, package, |excel| {
            cells_said(excel, package, &["A1"], Reading::Shown)
        });
        assert!(said.is_ok());
        assert_eq!(excel.done, ["launch a.xlsx", "ask", "close a.xlsx"]);
        assert_eq!(excel.open, ["theirs.xlsx"]);
    }

    /// An Excel whose windows cannot be read may be holding somebody's work,
    /// so it is neither quit nor killed.
    #[test]
    fn an_application_that_cannot_be_seen_is_left_running() {
        for wedged in [None, Some("it stopped answering".to_owned())] {
            let mut excel = Written::of(Application::Excel);
            excel.up = true;
            excel.seen = false;
            let left = closed_down(&mut excel, wedged, &[]);
            assert!(left.is_some_and(|why| why.contains("System Events got an error")));
            assert!(excel.up && excel.done.is_empty(), "{:?}", excel.done);
        }
    }

    /// One that will not quit is looked at again before it is killed, since
    /// it may be asking somebody whether to save what they opened since.
    #[test]
    fn one_that_will_not_quit_is_looked_at_again_before_it_is_killed() {
        let mut stuck = Written::of(Application::Excel);
        stuck.up = true;
        stuck.quits = false;
        assert_eq!(closed_down(&mut stuck, None, &[]), None);
        assert_eq!(stuck.done, ["quit", "kill"]);

        let mut theirs = Written::showing(&[vec![], vec![document("theirs")]]);
        theirs.quits = false;
        let left = closed_down(&mut theirs, None, &[]);
        assert!(left.is_some_and(|why| why.contains("'theirs'")));
        assert_eq!(theirs.done, ["quit"]);
    }

    /// Excel is somebody's when it has a workbook open or shows any window,
    /// or cannot be seen, and then it is refused and left as it was.
    #[test]
    fn an_application_in_use_is_refused_and_left_alone() {
        type Used = fn(&mut Written);
        let in_use: [(&str, Used); 4] = [
            ("already has 1 workbook(s) open", |excel| {
                excel.opened("theirs.xlsx")
            }),
            ("in front of someone", |excel| {
                excel.windows = vec![document("Workbook gallery")];
            }),
            ("in front of someone", |excel| excel.seen = false),
            ("will not answer", |excel| {
                excel.speaks = false;
                excel.windows = vec![document("Workbook gallery")];
            }),
        ];
        for (says, make) in in_use {
            let mut excel = Written::of(Application::Excel);
            excel.up = true;
            make(&mut excel);
            let said = held_open(&mut excel, Path::new("/t/a.xlsx"), |_| Ok(()));
            let Err(Verdict::Unavailable(why)) = said else {
                panic!("{says}: {said:?}")
            };
            assert!(why.contains(says), "{why}");
            assert!(
                excel.up && excel.done.is_empty(),
                "{says}: {:?}",
                excel.done
            );
        }
    }

    /// One showing nothing is nobody's. It is quit, or killed when it has
    /// stopped answering, and the package then launches a fresh one.
    #[test]
    fn an_application_showing_nothing_is_taken_away_before_the_launch() {
        for (speaks, first) in [(true, "quit"), (false, "kill")] {
            let mut excel = Written::of(Application::Excel);
            excel.up = true;
            excel.speaks = speaks;
            assert_eq!(readied(&mut excel), None);
            assert_eq!(excel.done, [first]);
            assert!(!excel.up);
        }
    }

    /// Word opens the control before the package. What follows its refused
    /// offer is dismissed, or Word would not quit, and both are closed.
    #[test]
    fn word_opens_the_control_first_and_is_left_with_no_dialog_up() {
        let mut word = Written::of(Application::Word);
        word.opens = false;
        word.brings = vec![
            dialog("", &["Microsoft Word", UNREADABLE], &["No", "Yes"]),
            dialog("", &["Microsoft Word", WOULD_NOT_OPEN], &["OK"]),
        ];
        let said = held_open(&mut word, Path::new("/t/nested-last.docx"), |_| Ok(()));
        assert_eq!(said, Err(Verdict::Repair(Some(UNREADABLE.to_owned()))));
        assert_eq!(
            word.done,
            [
                "launch the control",
                "launch nested-last.docx",
                "press No",
                "press OK",
                "close the control",
                "quit"
            ]
        );
    }

    /// A package that brings up nothing at all is given up on after the wait,
    /// by the clock.
    #[test]
    fn a_package_that_never_opens_is_given_up_on_after_the_wait() {
        let mut excel = Written::of(Application::Excel);
        excel.opens = false;
        let said = watched(&mut excel, Path::new("/t/a.xlsx"));
        assert!(matches!(said, Verdict::Unavailable(why) if why.contains("within 90 seconds")));
        assert_eq!(excel.clock, Duration::from_secs(1000 + 90));
    }

    /// Each question about cells asks Excel for its own property of each
    /// range, in the workbook by name.
    #[test]
    fn each_question_about_cells_asks_for_its_own_property() {
        let range = "range \"A1\" of worksheet 1 of workbook \"a.xlsx\"";
        assert_eq!(
            Reading::Shown.asked_of(range),
            format!("(string value of {range})")
        );
        assert_eq!(
            Reading::R1c1.asked_of(range),
            format!("(formula r1c1 of {range})")
        );
        assert_eq!(
            Reading::Protection.asked_of(range),
            format!(
                "((locked of {range}) as text) & \" \" & ((formula hidden of {range}) as text)"
            )
        );
    }

    /// The document window named for the package is a clean open, even with
    /// the macros dialog in front of it, and whatever the case of the name.
    #[test]
    fn the_packages_own_window_is_a_clean_open() {
        let look = vec![
            dialog("", &[], &["Disable Macros", "Enable Macros"]),
            document("Returns-Old"),
        ];
        assert_eq!(opening(&look, "returns-old"), Next::Answer(Verdict::Clean));
    }

    /// The repair prompt is answered No, so Excel recovers nothing, and is a
    /// repair; so is a window Excel titled Repaired.
    #[test]
    fn a_repair_offer_is_refused_and_a_repaired_window_is_a_repair() {
        let look = vec![dialog("", &[OFFER], &["Yes", "No"])];
        assert_eq!(
            opening(&look, "a.xlsm"),
            Next::Press(
                Press {
                    button: "No",
                    dialog: Dialog::Saying("We found a problem with some content")
                },
                Verdict::Repair(Some(OFFER.to_owned()))
            )
        );
        assert_eq!(
            opening(&[document("a.xlsm  -  Repaired")], "a.xlsm"),
            Next::Answer(Verdict::Repair(None))
        );
    }

    /// A package may be named for a repair, and another's name may hold this
    /// one's. `x-repaired.xlsx` opened clean and answered repair on
    /// 2026-12-23, when the title was only searched for the word.
    #[test]
    fn a_name_that_says_repaired_is_a_clean_open_and_anothers_window_is_neither() {
        assert_eq!(
            opening(&[document("x-repaired")], "x-repaired.xlsx"),
            Next::Answer(Verdict::Clean)
        );
        for another in ["data", "b  -  Repaired"] {
            assert_eq!(opening(&[document(another)], "a.xlsx"), Next::Wait);
        }
    }

    /// The sandbox's file-open panel means Excel was never granted the file:
    /// it is cancelled when it can be, and there is no verdict either way.
    #[test]
    fn the_file_open_panel_is_no_answer() {
        let refused =
            Verdict::Unavailable("Excel was not granted the file and asked for it".to_owned());
        assert_eq!(
            opening(&[dialog("Open", &[], &["Cancel", "Open"])], "a"),
            Next::Press(
                Press {
                    button: "Cancel",
                    dialog: Dialog::Named("Open")
                },
                refused.clone()
            )
        );
        assert_eq!(
            opening(&[dialog("Open", &[], &[])], "a"),
            Next::Answer(refused)
        );
    }

    /// Nothing, another workbook's window, and a dialog nobody has seen
    /// before are all waited through. A package with no name is never found
    /// in a title.
    #[test]
    fn anything_else_is_waited_through() {
        assert_eq!(opening(&[], "a"), Next::Wait);
        assert_eq!(opening(&[document("Book1")], "a"), Next::Wait);
        assert_eq!(
            opening(&[dialog("", &["Updating links"], &["Stop"])], "a"),
            Next::Wait
        );
        assert_eq!(opening(&[document("Book1")], ""), Next::Wait);
    }

    /// Enable Macros is pressed where Excel asks, on the dialog that has the
    /// button, and a dialog that says something of the verdict is left.
    #[test]
    fn enable_macros_is_pressed_where_it_is_offered() {
        assert_eq!(
            starting(&[macros(), document("a")]),
            Next::Press(
                Press {
                    button: "Enable Macros",
                    dialog: Dialog::Having("Enable Macros")
                },
                Started::Enabled
            )
        );
        assert_eq!(starting(&[document("a")]), Next::Wait);
        assert_eq!(starting(&[offer()]), Next::Wait);
    }

    /// Before cells are asked about, the prompt about links is answered
    /// Don't Update and the macros dialog Disable Macros, one at a time, and a
    /// look with no dialog in it is clear.
    #[test]
    fn the_links_prompt_and_the_macros_dialog_are_answered_before_cells_are_asked_about() {
        let mut screen = Written::showing(&[
            vec![links(), document("case")],
            vec![macros(), document("case")],
            vec![document("case")],
        ]);

        assert_eq!(cleared(&mut screen), Ok(()));
        assert_eq!(screen.pressed(), ["Don't Update", "Disable Macros"]);
    }

    /// What Word for Mac 16.118 showed on 2026-12-22 for a package whose table
    /// cell ends in a table and not a paragraph, recorded word for word.
    const UNREADABLE: &str = "Word found unreadable content in nested-last.docx. Do you want to \
         recover the contents of this document? If you trust the source of this document, click \
         Yes.";

    /// What Word showed after that was answered No, and at once for a package
    /// whose document is not well-formed XML. Same Word, same day.
    const WOULD_NOT_OPEN: &str = "Word experienced an error trying to open the file.\n\
         Try these suggestions.\n\
         * Check the file permissions for the document or drive.\n\
         * Make sure there is sufficient free memory and disk space.\n\
         * Open the file with the Text Recovery converter.\r(nested-last.docx)";

    /// The window Word showed for the control, behind each dialog above.
    fn words_control() -> Window {
        document("control-a  -  Compatibility Mode")
    }

    /// Word titles a window with the package's name without its extension,
    /// square brackets and all, and says after it when it opened the package
    /// in compatibility mode. The control's window is another package's, even
    /// where one name begins or ends the other.
    #[test]
    fn a_window_titled_for_the_package_is_a_clean_open_in_word() {
        let clean = Next::Answer(Verdict::Clean);
        assert_eq!(opening_in_word(&[words_control()], "control-a.docx"), clean);
        assert_eq!(
            opening_in_word(&[document("Modern [v1]")], "Modern [v1].docx"),
            clean
        );
        assert_eq!(
            opening_in_word(
                &[document("locked  -  Read-Only  -  Compatibility Mode")],
                "locked.docx"
            ),
            clean
        );
        assert_eq!(
            opening_in_word(
                &[document("Document1  -  Compatibility Mode")],
                "recovered.docx"
            ),
            Next::Wait,
            "a copy Word recovered is not the package"
        );
        for other in ["control.docx", "a.docx", "nested-last.docx", ""] {
            assert_eq!(
                opening_in_word(&[words_control()], other),
                Next::Wait,
                "{other}"
            );
        }
        assert_eq!(opening_in_word(&[], "control-a.docx"), Next::Wait);
    }

    /// Word's offer to recover a package is answered No, so that nothing is
    /// recovered, and is a repair with Word's words, without the heading its
    /// every dialog carries.
    #[test]
    fn words_offer_to_recover_is_refused_and_is_a_repair() {
        let look = [
            dialog("", &["Microsoft Word", UNREADABLE], &["No", "Yes"]),
            words_control(),
        ];
        assert_eq!(
            opening_in_word(&look, "nested-last.docx"),
            Next::Press(
                Press {
                    button: "No",
                    dialog: Dialog::Saying("Word found unreadable content in")
                },
                Verdict::Repair(Some(UNREADABLE.to_owned()))
            )
        );
    }

    /// A package Word cannot open at all is a repair too: Word has opened the
    /// control just before, so what is wrong is the package.
    #[test]
    fn a_package_word_cannot_open_at_all_is_a_repair() {
        let look = [
            dialog("", &["Microsoft Word", WOULD_NOT_OPEN], &["OK"]),
            words_control(),
        ];
        let ok = Press {
            button: "OK",
            dialog: Dialog::Saying("Word experienced an error trying to open the file"),
        };
        assert_eq!(
            opening_in_word(&look, "nested-last.docx"),
            Next::Press(ok.clone(), Verdict::Repair(Some(WOULD_NOT_OPEN.to_owned())))
        );
        assert_eq!(
            dismissing(&look, Kind::WouldNotOpen),
            Next::Press(ok, ()),
            "after No, it is only dismissed"
        );
        assert_eq!(
            dismissing(&[words_control()], Kind::WouldNotOpen),
            Next::Wait
        );
    }

    /// A package's name goes into a script between quotes, so a quote or a
    /// backslash in it is escaped.
    #[test]
    fn a_name_is_quoted_for_the_script_it_goes_into() {
        assert_eq!(
            named(Application::Word, r#"a "b" \ c.docx"#),
            r#"document "a \"b\" \\ c.docx""#
        );
    }

    /// Visual Basic's dialog about a project that will not load is answered
    /// No and its words kept, without the heading every such dialog carries.
    #[test]
    fn a_project_that_will_not_load_is_answered_no_and_its_words_kept() {
        let look = vec![
            document("a"),
            dialog(
                "",
                &["Microsoft Visual Basic", "", WILL_NOT_LOAD],
                &["Yes", "No"],
            ),
        ];
        assert_eq!(
            starting(&look),
            Next::Press(
                Press {
                    button: "No",
                    dialog: Dialog::Saying("error occurred while loading")
                },
                Started::WillNotLoad(WILL_NOT_LOAD.to_owned())
            )
        );
    }

    /// Putting it away answers each dialog it knows safely, and any other with
    /// the first of No, Cancel and OK that it has, and leaves the rest of the
    /// screen be.
    #[test]
    fn tidying_answers_each_dialog_with_the_least_it_can() {
        let look = vec![
            offer(),
            document("a"),
            dialog("Open", &[], &["Open", "Cancel"]),
            macros(),
            links(),
            dialog("", &["Working"], &["Stop"]),
            dialog("", &["Save it?"], &["OK", "Cancel"]),
            dialog("", &["Microsoft Word", WOULD_NOT_OPEN], &["OK"]),
        ];
        let buttons: Vec<_> = tidying(&look).iter().map(|press| press.button).collect();
        assert_eq!(
            buttons,
            [
                "No",
                "Cancel",
                "Disable Macros",
                "Don't Update",
                "Cancel",
                "OK"
            ]
        );
        assert!(tidying(&[document("a")]).is_empty());
        let without_its_button = tidying(&[dialog("Open", &[], &["OK"])]);
        assert_eq!(without_its_button[0].button, "OK");
    }

    /// Each dialog that was seen is told from the others, and the ones over a
    /// clean open are the two that say nothing of the verdict.
    #[test]
    fn each_dialog_is_known_for_what_it_is() {
        for (window, kind, over_a_clean_open) in [
            (offer(), Kind::RepairOffer, false),
            (dialog("Open", &[], &["Cancel"]), Kind::FileOpen, false),
            (dialog("", &[UNREADABLE], &["No"]), Kind::Unreadable, false),
            (
                dialog("", &[WOULD_NOT_OPEN], &["OK"]),
                Kind::WouldNotOpen,
                false,
            ),
            (
                dialog("", &[WILL_NOT_LOAD], &["No"]),
                Kind::WillNotLoad,
                false,
            ),
            (macros(), Kind::Macros, true),
            (links(), Kind::Links, true),
        ] {
            assert_eq!(known(&window).kind, kind);
            assert_eq!(known(&window).over_a_clean_open, over_a_clean_open);
        }
        assert!(Known::of(&dialog("", &["Hello"], &["OK"])).is_none());
        assert!(Known::of(&document("Open")).is_none(), "not a dialog");
    }

    /// The wait looks until the rule answers, and presses what the rule says
    /// to on the way.
    #[test]
    fn the_wait_looks_until_the_rule_answers_and_presses_on_the_way() {
        let mut screen = Written::showing(&[
            vec![],
            vec![document("Book1")],
            vec![dialog("", &[OFFER], &["Yes", "No"])],
        ]);
        let waited = until(10, &mut screen, |look| opening(look, "a.xlsm"));
        assert_eq!(
            waited,
            Ok(Waited::Answered(Verdict::Repair(Some(OFFER.to_owned()))))
        );
        assert_eq!(screen.pressed(), ["No"]);
    }

    /// A press that found its dialog gone is not an answer: the screen is
    /// looked at again, and the wait can run out.
    #[test]
    fn a_press_that_did_not_land_is_looked_at_again() {
        let mut screen = Written::showing(&[vec![dialog("", &[OFFER], &["Yes", "No"])]]);
        screen.lands = false;
        let waited = until(3, &mut screen, |look| opening(look, "a"));
        assert_eq!(screen.pressed().len(), 3);
        assert!(matches!(waited, Ok(Waited::GaveUp { .. })));
    }

    /// A wait that runs out hands back the last thing Excel showed, and what
    /// is said about it carries a dialog's words and buttons.
    #[test]
    fn a_wait_that_runs_out_says_what_excel_last_showed() {
        let unknown = vec![
            document("Book1"),
            dialog(
                "Alert",
                &["Updating links", "Please wait"],
                &["Stop", "Help"],
            ),
        ];
        let mut screen = Written::showing(&[unknown.clone(), vec![]]);
        let waited = until(4, &mut screen, |look| opening(look, "a"));
        assert_eq!(
            waited,
            Ok(Waited::GaveUp {
                last: unknown.clone()
            })
        );
        assert_eq!(
            described(&unknown),
            "[Book1] AXStandardWindow; [Alert] AXDialog \"Updating links\" \"Please wait\" \
             {Stop, Help}"
        );
        assert_eq!(described(&[]), "no window at all");
    }
}
