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
//! ## Where the rules are
//!
//! AppleScript here only looks and presses. One fixed script, [`looking`], says
//! what the application is showing, and what that means is decided in Rust, by a rule
//! for each stage: [`opening`], [`opening_in_word`], [`declined`], [`enabling`], [`loading`], [`offered`] and
//! [`tidying`]. A rule is given a look and nothing else, so each is tested
//! on every platform without an Excel. ADR-0003 records why.

use std::path::Path;
use std::process::Command;

use crate::turn::{self, Turn};
use crate::{
    Application, Control, Protection, Ran, Reading, Verdict, WILL_NOT_LOAD_SAYS, Where,
    answered_clean, answers_in, load_failure, protections, ran_from, tracing,
};

/// How long to wait for the application to open the package. Generous, because a cold
/// Excel took some twenty seconds to draw its first window on the Mac this
/// was proved on, and a laden one takes longer.
const WAIT: u32 = 90;

impl Application {
    /// Its process name, which is what [`running`] and the kill match on, and
    /// the name LaunchServices, System Events and Apple Events know it by.
    fn process(self) -> &'static str {
        match self {
            Application::Excel => "Microsoft Excel",
            Application::Word => "Microsoft Word",
        }
    }

    /// What its scripting dictionary calls an open package.
    fn calls_a_package(self) -> &'static str {
        match self {
            Application::Excel => "workbook",
            Application::Word => "document",
        }
    }
}

/// How long to leave between an application going and the next one being asked for.
const SETTLE: std::time::Duration = std::time::Duration::from_millis(2000);

pub(crate) fn opened_by(application: Application, at: &Where, package: &Path) -> Verdict {
    if application == Application::Word {
        // Word says the same of a package it may not read as of one it cannot
        // make sense of, so the first is ruled out before Word is asked.
        if let Err(why) = std::fs::File::open(package) {
            return Verdict::Unavailable(format!("{} cannot be read: {why}", package.display()));
        }
    }
    match open_then(application, at, package, || Ok(())) {
        Ok(()) => Verdict::Clean,
        Err(verdict) => verdict,
    }
}

/// Have `application` open `package`, and while it holds it open clean, `ask`
/// it something. The application is put away afterwards whatever happened.
///
/// Word opens the control first and keeps it open, so that a package it then
/// cannot open is what is wrong, and not Word or the session. Excel needs no
/// such proof here: its repair prompt says which it is.
///
/// Anything short of a clean open is the verdict it was: a repair, or no
/// answer and why. A question Excel would not answer once the workbook was
/// open is no answer either, and says so.
fn open_then<T>(
    application: Application,
    at: &Where,
    package: &Path,
    ask: impl FnOnce() -> Result<T, String>,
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
    if let Some(refusal) = readied(application) {
        return Err(Verdict::Unavailable(refusal));
    }
    let control = match application {
        Application::Excel => None,
        Application::Word => Some(Control::written(application).map_err(|why| {
            Verdict::Unavailable(format!("the control package could not be written: {why}"))
        })?),
    };
    let control = control.as_ref().map(Control::path);
    let verdict = match control {
        None => watched(application, package),
        Some(control) => after_the_control(application, control, package),
    };
    let answer = answered_clean(verdict, ask);
    let handed: Vec<&Path> = control.into_iter().chain([package]).collect();
    tidied(application, &handed);
    answer
}

/// The verdict on `package`, once `control` is open clean beside it. A
/// control that does not open clean leaves no verdict to be had.
fn after_the_control(application: Application, control: &Path, package: &Path) -> Verdict {
    match watched(application, control) {
        Verdict::Clean => watched(application, package),
        other => Verdict::Unavailable(format!(
            "{} did not open the control clean, so nothing it says of another package can be \
             believed: {other:?}",
            application.name()
        )),
    }
}

/// [`protection`](crate::protection), on the Mac: the workbook opened as
/// [`opened`](crate::opened) opens it, and the ranges asked about over an
/// Apple Event while it is open. Asking is all an Apple Event is used for
/// here, as everywhere in this file.
pub(crate) fn protection_by(
    at: &Where,
    package: &Path,
    cells: &[&str],
) -> Result<Vec<Protection>, Verdict> {
    let asking = |book: &str| -> String {
        cells
            .iter()
            .map(|cell| {
                format!(
                    "set r to range \"{cell}\" of worksheet 1 of {book}\n\
                 set said to said & \"{cell} \" & ((locked of r) as text) & \" \" & \
                 ((formula hidden of r) as text) & linefeed\n"
                )
            })
            .collect()
    };
    open_then(Application::Excel, at, package, || {
        cleared(&mut Showing(Application::Excel), EVERY)?;
        let asking = asking(&its_workbook(package)?);
        let said = tell(
            Application::Excel,
            &format!("set said to \"\"\n{asking}return said"),
        )?;
        protections(&said, cells)
    })
}

/// [`shown`](crate::shown) and [`r1c1`](crate::r1c1), on the Mac: the
/// workbook opened as [`opened`](crate::opened) opens it, and each range's
/// property that `reading` names asked for over an Apple Event while it is
/// open: `string value`, which is Excel's displayed text for it, or
/// `formula r1c1`, its R1C1 form. Nothing is told to calculate.
///
/// The tab is `character id 9` and not AppleScript's `tab`: inside a `tell`
/// to Excel the word is Excel's, and on 2026-12-18 the line came back
/// `A1tab1` from Excel for Mac 16.118.
pub(crate) fn cells_by(
    at: &Where,
    package: &Path,
    cells: &[&str],
    reading: Reading,
) -> Result<Vec<String>, Verdict> {
    let property = reading.apple_event();
    let asking = |book: &str| -> String {
        cells
            .iter()
            .map(|cell| {
                format!(
                    "set said to said & \"{cell}\" & (character id 9) & \
                 ({property} of range \"{cell}\" of worksheet 1 of {book}) & linefeed\n"
                )
            })
            .collect()
    };
    open_then(Application::Excel, at, package, || {
        cleared(&mut Showing(Application::Excel), EVERY)?;
        let asking = asking(&its_workbook(package)?);
        let said = tell(
            Application::Excel,
            &format!("set said to \"\"\n{asking}return said"),
        )?;
        if tracing() {
            eprintln!("oracle: Excel gives the {property} {said:?}");
        }
        answers_in(&said, cells, reading)
    })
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
    open_then(Application::Excel, at, package, || {
        let mut screen = Showing(Application::Excel);
        let enabled = match until(10, EVERY, &mut screen, enabling)? {
            Waited::Answered(()) => "enabled",
            Waited::GaveUp { .. } => "not asked about",
        };
        // The project loads once the dialog goes, and a formula asked for in
        // that moment can find no function yet. Waiting is also when a
        // project that will not load says so.
        if let Waited::Answered(said) = until(8, EVERY, &mut screen, loading)? {
            let why = match until(10, EVERY, &mut screen, offered)? {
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
        let book = its_workbook(package)?;
        let said = tell(
            Application::Excel,
            &format!(
                "set s to make new worksheet at end of {book}\n\
             set r to range \"A1\" of s\n\
             set formula of r to \"={function}()\"\n\
             calculate\n\
             set v to value of r\n\
             if v is missing value then return \"failed \" & (string value of r)\n\
             return \"returned \" & (v as text)"
            ),
        )?;
        if tracing() {
            eprintln!("oracle: macros {enabled}; {function} said {said:?}");
        }
        ran_from(said.trim_end_matches(['\r', '\n']))
    })
}

/// One of the application's windows, as a look found it.
#[derive(Debug, Clone, PartialEq, Eq, Default)]
struct Window {
    /// Its title, empty where it has none.
    name: String,
    /// What kind of window the accessibility interface says it is:
    /// `AXDialog` for a dialog, `AXStandardWindow` for a document.
    subrole: String,
    /// The value of each static text directly inside it, in order.
    texts: Vec<String>,
    /// The name of each button directly inside it, in order.
    buttons: Vec<String>,
}

impl Window {
    fn is_dialog(&self) -> bool {
        self.subrole == "AXDialog"
    }

    /// Everything the window says, run together.
    fn said(&self) -> String {
        self.texts.concat()
    }

    /// The words the application put in this dialog, for a verdict to carry:
    /// everything it says but the heading its every dialog has, or `None`
    /// where it says nothing else.
    fn words(&self) -> Option<String> {
        let words: Vec<_> = self
            .texts
            .iter()
            .map(String::as_str)
            .filter(|text| !text.is_empty())
            .filter(|text| {
                ![Application::Excel, Application::Word]
                    .map(Application::process)
                    .contains(text)
            })
            .collect();
        (!words.is_empty()).then(|| words.join(" "))
    }

    fn has(&self, button: &str) -> bool {
        self.buttons.iter().any(|name| name == button)
    }

    fn offers_repair(&self) -> bool {
        self.is_dialog() && holds(&self.said(), REPAIR_OFFER)
    }
}

/// One reading of the screen: every window the application is showing, front
/// first. None at all is an application showing nothing, or not running.
type Look = Vec<Window>;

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

/// A button to press, and the dialog it is on.
#[derive(Debug, Clone, PartialEq, Eq)]
struct Press {
    button: &'static str,
    dialog: Dialog,
}

/// How a press finds its dialog again. The screen may have changed since the
/// look the rule went by, so the dialog is named by what the rule matched and
/// never by where it stood among the windows.
#[derive(Debug, Clone, PartialEq, Eq)]
enum Dialog {
    /// The one whose words hold this.
    Saying(&'static str),
    /// The one with this title.
    Named(&'static str),
    /// Whichever has the button.
    Any,
}

/// How Excel's offer to repair a workbook begins: *We found a problem with
/// some content in 'NAME'. Do you want us to try to recover as much as we
/// can?*
const REPAIR_OFFER: &str = "We found a problem with some content";

/// Whether `text` holds `phrase`, whatever the case of either, and never an
/// empty phrase. This is how AppleScript's `contains` reads, which is what
/// decided these questions until the rules moved here.
fn holds(text: &str, phrase: &str) -> bool {
    !phrase.is_empty() && text.to_lowercase().contains(&phrase.to_lowercase())
}

/// The rule for a package Excel is opening, where `stem` is the name Excel will
/// show for it ([`shown`]).
///
/// Three things settle it: the repair prompt, which is answered `No` so that
/// Excel recovers nothing and leaves nothing behind; the sandbox's own
/// file-open panel, which means Excel was never granted the file and there is
/// no verdict to be had; and the document window, whose title Excel suffixes
/// with `Repaired` when it opened a recovered copy. The first window that
/// settles it does, front first, and a dialog is never read as a document: the
/// macros dialog over the package's own window leaves that window a clean
/// open. Anything else, a dialog nobody has seen before included, is waited
/// through.
fn opening(look: &[Window], stem: &str) -> Next<Verdict> {
    for window in look {
        if window.is_dialog() {
            if window.offers_repair() {
                return Next::Press(
                    Press {
                        button: "No",
                        dialog: Dialog::Saying(REPAIR_OFFER),
                    },
                    Verdict::Repair(window.words()),
                );
            }
            if window.name.eq_ignore_ascii_case("Open") {
                let refused = Verdict::Unavailable(
                    "Excel was not granted the file and asked for it".to_owned(),
                );
                return match window.has("Cancel") {
                    true => Next::Press(
                        Press {
                            button: "Cancel",
                            dialog: Dialog::Named("Open"),
                        },
                        refused,
                    ),
                    false => Next::Answer(refused),
                };
            }
        } else if holds(&window.name, "Repaired") {
            return Next::Answer(Verdict::Repair(None));
        } else if holds(&window.name, stem) {
            return Next::Answer(Verdict::Clean);
        }
    }
    Next::Wait
}

/// How Word's offer to recover a package begins: *Word found unreadable
/// content in NAME. Do you want to recover the contents of this document? If
/// you trust the source of this document, click Yes.*
const WORD_UNREADABLE: &str = "Word found unreadable content in";

/// How Word says it could not open a package at all, before some suggestions
/// and the package's name.
const WORD_WOULD_NOT_OPEN: &str = "Word experienced an error trying to open the file";

/// The rule for `name` being opened by Word, once the control is open.
///
/// Word's offer to recover the package is answered `No`, so that nothing is
/// recovered, and Word then says it could not open the package, which
/// [`declined`] dismisses. A package whose document is not XML it says that of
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
    for window in look.iter().filter(|window| window.is_dialog()) {
        for (phrase, button) in [(WORD_UNREADABLE, "No"), (WORD_WOULD_NOT_OPEN, "OK")] {
            if holds(&window.said(), phrase) {
                return Next::Press(
                    Press {
                        button,
                        dialog: Dialog::Saying(phrase),
                    },
                    Verdict::Repair(window.words()),
                );
            }
        }
    }
    match look
        .iter()
        .any(|window| !window.is_dialog() && titled(&window.name, name))
    {
        true => Next::Answer(Verdict::Clean),
        false => Next::Wait,
    }
}

/// `name` as Excel and Word may each show it, for one to be held to another:
/// Excel shows round brackets for square ones ([`shown`]) and Word keeps
/// them, and the case of a name on a Mac says nothing.
fn plain(name: &str) -> String {
    name.replace('[', "(").replace(']', ")").to_lowercase()
}

/// Whether a window titled `title` is that of the package `name`: its name
/// less the extension, and whatever the application says of it after
/// `  -  `, such as `Repaired` or `Read-Only`.
fn titled(title: &str, name: &str) -> bool {
    let (title, name) = (plain(title), plain(name));
    let stem = name.rsplit_once('.').map_or(&*name, |(stem, _)| stem);
    !stem.is_empty()
        && title
            .strip_prefix(stem)
            .is_some_and(|after| after.is_empty() || after.starts_with("  -  "))
}

/// The name of the package at `path`, as the file is called.
fn file_name(path: &Path) -> String {
    path.file_name()
        .map(|name| name.to_string_lossy().into_owned())
        .unwrap_or_default()
}

/// Whether an open package the application calls `open` is one of those it
/// was `handed`.
fn is_ours(open: &str, handed: &[&Path]) -> bool {
    handed
        .iter()
        .any(|path| plain(open) == plain(&file_name(path)))
}

/// What is open that the oracle did not hand over, by name: a package the
/// application says is `open`, or a window in `look` titled for none of those
/// it was `handed`. Someone opened it while a question was being asked, and it
/// is theirs. A dialog is nobody's, and is answered rather than kept.
fn theirs(look: &[Window], open: &[String], handed: &[&Path]) -> Option<String> {
    let window = |window: &&Window| {
        window.subrole == "AXStandardWindow"
            && !handed
                .iter()
                .any(|path| titled(&window.name, &file_name(path)))
    };
    open.iter()
        .find(|name| !is_ours(name, handed))
        .or_else(|| look.iter().find(window).map(|window| &window.name))
        .map(|name| match name.as_str() {
            "" => "a window with no title".to_owned(),
            name => format!("'{name}'"),
        })
}

/// The rule for what follows Word's offer being answered `No`: Word says it
/// could not open the package, and that is dismissed, because Word will not
/// quit while it is up: told to, it answered *User cancelled. (-128)* on Word
/// for Mac 16.118 on 2026-12-22.
fn declined(look: &[Window]) -> Next<()> {
    match look
        .iter()
        .any(|window| window.is_dialog() && holds(&window.said(), WORD_WOULD_NOT_OPEN))
    {
        true => Next::Press(
            Press {
                button: "OK",
                dialog: Dialog::Saying(WORD_WOULD_NOT_OPEN),
            },
            (),
        ),
        false => Next::Wait,
    }
}

/// The name Excel will show in the title of the window it opens `name` in:
/// without the extension, and with round brackets for square ones.
///
/// Excel will not show a square bracket in a window title, because a bracket
/// is how a reference names a workbook: `X [v1].xlsm` is titled `X (v1)`. So
/// the name watched for is the one Excel will show rather than the one on
/// disk. Templates are often versioned this way, which is how this was found:
/// Excel opened the package, drew its window, and the watcher looked straight
/// past it for ninety seconds.
fn shown(name: &str) -> String {
    let stem = name.rsplit_once('.').map_or(name, |(stem, _)| stem);
    stem.replace('[', "(").replace(']', ")")
}

/// The rule for macros: press *Enable Macros* on the dialog that offers it.
/// The dialog has no title, and its button says more exactly what it is than
/// its words do, so the button is what it is known by.
fn enabling(look: &[Window]) -> Next<()> {
    match look
        .iter()
        .any(|window| window.is_dialog() && window.has("Enable Macros"))
    {
        true => Next::Press(
            Press {
                button: "Enable Macros",
                dialog: Dialog::Any,
            },
            (),
        ),
        false => Next::Wait,
    }
}

/// The rule for the project loading: the answer is what Visual Basic said
/// about a module it could not load, and no such dialog for as long as the
/// wait lasts is a project that loaded.
///
/// A module Visual Basic cannot load stops the load behind a dialog of its
/// own once macros are enabled: *An error occurred while loading 'Module1'.
/// Do you want to continue loading the project?* While it is up Excel answers
/// no Apple Event, so it is answered `No` here, before anything is asked of
/// the workbook. Its words are kept without the heading, *Microsoft Visual
/// Basic*, that every such dialog carries. Seen on Excel for Mac 16.115.3
/// with a module stored as one raw chunk (niko86/vbasplice#36); a finding
/// about the package, so it is [`Ran::Failed`] with Visual Basic's words,
/// decided on 2026-12-11.
fn loading(look: &[Window]) -> Next<String> {
    for window in look.iter().filter(|window| window.is_dialog()) {
        let said: String = window
            .texts
            .iter()
            .filter(|text| !text.eq_ignore_ascii_case("Microsoft Visual Basic"))
            .map(String::as_str)
            .collect();
        if holds(&said, WILL_NOT_LOAD_SAYS) {
            return Next::Press(
                Press {
                    button: "No",
                    dialog: Dialog::Saying(WILL_NOT_LOAD_SAYS),
                },
                said,
            );
        }
    }
    Next::Wait
}

/// The rule for what follows a load failure: Excel then offers to repair the
/// workbook, and that is answered `No`, as [`opening`] answers it.
fn offered(look: &[Window]) -> Next<()> {
    match look.iter().any(Window::offers_repair) {
        true => Next::Press(
            Press {
                button: "No",
                dialog: Dialog::Saying(REPAIR_OFFER),
            },
            (),
        ),
        false => Next::Wait,
    }
}

/// The button that answers Excel's prompt about a package that refers to
/// another workbook, *This workbook contains links to one or more external
/// sources that could be unsafe.*, without fetching anything: the other is
/// *Update*.
const LINKS_PROMPT_BUTTON: &str = "Don't Update";

/// The rule for asking about cells: nothing stands over the workbook.
///
/// Two dialogs come up over a package Excel opened clean, and [`opening`]
/// reads past both to the document window behind. One is the macros dialog,
/// answered *Disable Macros*, since a question about cells runs no macro. The
/// other is the prompt about links, answered [`LINKS_PROMPT_BUTTON`], so that
/// the package's own values are kept and nothing is fetched. While either is
/// up Excel answers an Apple Event about a range with error -1700, *Can't
/// make ... into type Unicode text*: seen on Excel for Mac 16.118 on
/// 2026-12-19 with the prompt about links, over a package whose formula named
/// a sheet it did not hold (niko86/xlsplice#142), and with the macros dialog
/// in niko86/xlsplice#140.
///
/// Answers whether it pressed anything, so that the screen is looked at
/// again, and a look with no dialog in it is clear. A dialog with neither
/// button is waited through.
fn clearing(look: &[Window]) -> Next<bool> {
    let dialogs: Vec<&Window> = look.iter().filter(|window| window.is_dialog()).collect();
    if dialogs.is_empty() {
        return Next::Answer(false);
    }
    for button in [LINKS_PROMPT_BUTTON, "Disable Macros"] {
        if dialogs.iter().any(|window| window.has(button)) {
            return Next::Press(
                Press {
                    button,
                    dialog: Dialog::Any,
                },
                true,
            );
        }
    }
    Next::Wait
}

/// Clear the way to a workbook opened clean by [`clearing`]'s rule, before
/// anything is asked about its cells, looking every `pause`. A dialog the
/// rule does not know, still up after ten looks (five seconds at [`EVERY`]),
/// is no answer, and says what it was.
fn cleared(screen: &mut impl Screen, pause: std::time::Duration) -> Result<(), String> {
    for _ in 0..3 {
        match until(10, pause, screen, clearing)? {
            Waited::Answered(false) => return Ok(()),
            Waited::Answered(true) => {}
            Waited::GaveUp { last } => {
                return Err(format!(
                    "a dialog stood over the workbook: {}",
                    described(&last)
                ));
            }
        }
    }
    Err("a dialog stood over the workbook after three were answered".to_owned())
}

/// The rule for putting the application away: answer each dialog with the
/// first of `No`, `Cancel`, `Disable Macros` and `OK` that it has, so that the
/// next thing it is told is acted on rather than queued behind a modal window. A
/// dialog with none of them is left.
fn tidying(look: &[Window]) -> Vec<Press> {
    look.iter()
        .filter(|window| window.is_dialog())
        .filter_map(|window| {
            ["No", "Cancel", "Disable Macros", "OK"]
                .into_iter()
                .find(|button| window.has(button))
        })
        .map(|button| Press {
            button,
            dialog: Dialog::Any,
        })
        .collect()
}

/// Something that can be looked at and pressed: an application's windows, or in a
/// test, windows that were written down.
trait Screen {
    fn look(&mut self) -> Result<Look, String>;

    /// Press the button, and say whether its dialog was there to press.
    fn press(&mut self, press: &Press) -> Result<bool, String>;
}

/// What an application on this machine is showing, through System Events.
struct Showing(Application);

impl Screen for Showing {
    fn look(&mut self) -> Result<Look, String> {
        run(&looking(self.0)).map(|said| seen(&said))
    }

    fn press(&mut self, press: &Press) -> Result<bool, String> {
        run(&pressing(self.0, press)).map(|said| said.trim() == "pressed")
    }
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

/// How often the screen is looked at: twice a second.
const EVERY: std::time::Duration = std::time::Duration::from_millis(500);

/// Look at the screen up to `ticks` times, one look every `pause`, until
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
    pause: std::time::Duration,
    screen: &mut impl Screen,
    rule: impl Fn(&[Window]) -> Next<T>,
) -> Result<Waited<T>, String> {
    let mut last = Look::new();
    let mut before = None;
    let started = std::time::Instant::now();
    for tick in 1..=ticks {
        if let Some(early) = (pause * tick).checked_sub(started.elapsed()) {
            std::thread::sleep(early);
        }
        let look = screen.look()?;
        if tracing() && before.as_ref() != Some(&look) {
            eprintln!("oracle: the screen shows {}", described(&look));
            before = Some(look.clone());
        }
        match rule(&look) {
            Next::Wait => {}
            Next::Answer(answer) => return Ok(Waited::Answered(answer)),
            Next::Press(press, answer) => {
                if screen.press(&press)? {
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

/// A look in words, for a trace and for the reason a wait ran out: each
/// window's title and subrole, and whatever words and buttons it has.
fn described(look: &[Window]) -> String {
    if look.is_empty() {
        return "no window at all".to_owned();
    }
    look.iter()
        .map(|window| {
            let mut said = format!("[{}] {}", window.name, window.subrole);
            for text in window.texts.iter().filter(|text| !text.is_empty()) {
                said.push_str(&format!(" {text:?}"));
            }
            let buttons: Vec<_> = window
                .buttons
                .iter()
                .filter(|button| !button.is_empty())
                .map(String::as_str)
                .collect();
            if !buttons.is_empty() {
                said.push_str(&format!(" {{{}}}", buttons.join(", ")));
            }
            said
        })
        .collect::<Vec<_>>()
        .join("; ")
}

/// The one script that reads the screen. It decides nothing: every window of
/// the application's, with its title, its subrole, its static texts and its buttons.
///
/// A window ends with the record separator and its fields are parted by the
/// unit separator, two control characters no title or dialog holds, so a
/// dialog that says something over several lines, or in brackets, is still
/// read whole. A text is marked `T` and a button `B`. What has no name or
/// value, a title bar's buttons for one, is read as empty.
///
/// The texts of a window are asked for in one question and its buttons in
/// another, because every question is an Apple Event and a look that asked
/// about each in turn took half a second of a real Excel; this one takes
/// three tenths.
fn looking(application: Application) -> String {
    let process = application.process();
    format!(
        r#"
on run
	set US to character id 31
	set RS to character id 30
	set seen to ""
	tell application "System Events"
		if not (exists process "{process}") then return ""
		tell process "{process}"
			repeat with w in windows
				set winName to name of w
				if winName is missing value then set winName to ""
				set seen to seen & winName & US & ((value of attribute "AXSubrole" of w) as text)
				repeat with t in (get value of static texts of w)
					set said to contents of t
					if said is missing value then set said to ""
					set seen to seen & US & "T" & (said as text)
				end repeat
				repeat with b in (get name of buttons of w)
					set said to contents of b
					if said is missing value then set said to ""
					set seen to seen & US & "B" & (said as text)
				end repeat
				set seen to seen & RS
			end repeat
		end tell
	end tell
	return seen
end run
"#
    )
}

/// What [`looking`]'s script printed, read back into a look.
fn seen(said: &str) -> Look {
    said.strip_suffix('\n')
        .unwrap_or(said)
        .split('\u{1e}')
        .filter(|window| !window.is_empty())
        .map(|window| {
            let mut fields = window.split('\u{1f}');
            let mut read = Window {
                name: fields.next().unwrap_or_default().to_owned(),
                subrole: fields.next().unwrap_or_default().to_owned(),
                ..Window::default()
            };
            for field in fields {
                if let Some(text) = field.strip_prefix('T') {
                    read.texts.push(text.to_owned());
                } else if let Some(button) = field.strip_prefix('B') {
                    read.buttons.push(button.to_owned());
                }
            }
            read
        })
        .collect()
}

/// The script that presses a button: on the first dialog that has it and is
/// the one the rule meant, found afresh. It says `pressed`, or `not there`
/// when no such dialog is showing any more.
fn pressing(application: Application, press: &Press) -> String {
    let process = application.process();
    let button = press.button;
    let (reading, is_the_one) = match press.dialog {
        Dialog::Saying(phrase) => (
            "set said to \"\"\n\
             repeat with t in static texts of w\n\
             try\n\
             set said to said & ((value of t) as text)\n\
             end try\n\
             end repeat",
            format!("said contains \"{phrase}\""),
        ),
        Dialog::Named(name) => ("", format!("(name of w) is \"{name}\"")),
        Dialog::Any => ("", "true".to_owned()),
    };
    format!(
        r#"
on run
	tell application "System Events"
		if not (exists process "{process}") then return "not there"
		tell process "{process}"
			repeat with w in windows
				if ((value of attribute "AXSubrole" of w) as text) is "AXDialog" then
					if exists button "{button}" of w then
						{reading}
						if {is_the_one} then
							click button "{button}" of w
							return "pressed"
						end if
					end if
				end if
			end repeat
		end tell
	end tell
	return "not there"
end run
"#
    )
}

/// Whether System Events will say what is on the screen, and why not when it
/// will not.
///
/// The verdict is read off the screen, so the backend needs Accessibility
/// permission for whatever runs the tests. Without it System Events does not
/// refuse the question so much as answer nothing to it: no windows, for any
/// application, with no error — so Excel opens the package, draws its window,
/// and the watcher sits there for ninety seconds seeing nothing and calls it a
/// timeout. Every package then looks broken, and nothing says the permission
/// is what is missing.
///
/// Asked in the form that errors rather than the form that quietly answers
/// none, it says so, and the run says so in one second instead of ninety.
/// Only that refusal is read as one: any other trouble with System Events is
/// left to the watcher, which has a better view of it.
///
/// Asked, too, in the shape the watcher uses: one named process, its windows.
/// The first version of this asked about the windows of *every* visible
/// process, and on 2026-09-14 that shape was refused on a machine where every
/// shape the suite actually uses was allowed — one process in the enumeration
/// refusing is enough to fail the whole question. A probe that is stricter
/// than what it stands in for does not report a blocked suite, it blocks one.
fn reads_the_screen() -> Option<String> {
    let asked = run(r#"tell application "System Events"
	if not (exists process "Finder") then return "no Finder to ask about"
	return (count of windows of process "Finder") as text
end tell"#);
    let Err(why) = asked else { return None };
    (why.contains("assistive access") || why.contains("-25211")).then(|| {
        format!(
            "whatever runs the tests has no Accessibility permission, and the verdict \
             is read off the screen. Grant it in System Settings, Privacy & \
             Security, Accessibility: {why}"
        )
    })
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
fn readied(application: Application) -> Option<String> {
    if !running(application) {
        return None;
    }
    let (name, held) = (application.name(), application.calls_a_package());
    let showing = windows(application).unwrap_or(1);
    match holding(application) {
        Ok(open) if open > 0 => Some(format!(
            "{name} already has {open} {held}(s) open, and the oracle will not close them"
        )),
        Ok(_) if showing > 0 => Some(format!(
            "{name} is open in front of someone, showing {showing} window(s), and the oracle \
             will not take the screen from them"
        )),
        Ok(_) => closed_down(application, None, &[]),
        Err(why) if showing == 0 => closed_down(application, Some(why), &[]),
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
/// is someone's work ([`theirs`]). It is looked at again before it is killed,
/// because an application that would not quit may be one asking them whether
/// to save. For the same reason it is told to quit asking about changes: what
/// the oracle opened is closed by then, so there is nothing to ask unless
/// somebody opened something in the moment between.
fn closed_down(
    application: Application,
    wedged: Option<String>,
    handed: &[&Path],
) -> Option<String> {
    let name = application.name();
    let kept = |open: &[String]| {
        let look = Showing(application).look().unwrap_or_default();
        theirs(&look, open, handed).map(|theirs| {
            format!("{name} was left running, because {theirs} is open in it and the oracle did not open that")
        })
    };
    if wedged.is_none() {
        if let Some(left) = kept(&open_in(application).unwrap_or_default()) {
            return Some(left);
        }
        let _ = tell(application, "quit saving ask");
        if gone(application) {
            return None;
        }
    }
    if let Some(left) = kept(&[]) {
        return Some(left);
    }
    let _ = Command::new("/usr/bin/pkill")
        .args(["-9", "-x", application.process()])
        .status();
    if gone(application) {
        return None;
    }
    Some(match wedged {
        Some(why) => format!("{name} is wedged and would not be killed: {why}"),
        None => format!("{name} would neither quit nor be killed"),
    })
}

/// What the application calls each package it has open.
fn open_in(application: Application) -> Result<Vec<String>, String> {
    let held = application.calls_a_package();
    let said = tell(
        application,
        &format!(
            "set said to \"\"\nrepeat with n in (get name of every {held})\n\
             set said to said & n & linefeed\nend repeat\nreturn said"
        ),
    )?;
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
/// another since, and [`ran_by`] writes into the one it asks. Excel's own name
/// for it is what is used: `X [v1].xlsx` it calls `X (v1).xlsx`, and does not
/// know by the first.
fn its_workbook(package: &Path) -> Result<String, String> {
    open_in(Application::Excel)?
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
fn gone(application: Application) -> bool {
    for _ in 0..60 {
        if !running(application) {
            std::thread::sleep(SETTLE);
            return true;
        }
        std::thread::sleep(std::time::Duration::from_millis(250));
    }
    false
}

/// How many packages the application has open.
fn holding(application: Application) -> Result<u32, String> {
    let held = application.calls_a_package();
    let said = tell(
        application,
        &format!("set n to (count of {held}s)\nreturn n as text"),
    )?;
    said.trim().parse().map_err(|_| {
        format!(
            "{} gave no number of {held}s: {}",
            application.name(),
            said.trim()
        )
    })
}

/// How many windows the application is showing, read through System Events
/// because a wedged Excel will not answer for itself. `None` when System
/// Events cannot say either, which is not the same as none.
fn windows(application: Application) -> Option<u32> {
    let process = application.process();
    let said = run(&format!(
        r#"tell application "System Events"
	if not (exists process "{process}") then return "0"
	return (count of windows of process "{process}") as text
end tell"#
    ))
    .ok()?;
    said.trim().parse().ok()
}

/// Whether the application is running, asked of the process table rather than
/// of the application, because asking it would launch it.
///
/// By the process's name, `Microsoft Excel`, and never by its command line.
/// Matched by command line, any process that mentions Excel's path in its
/// arguments (a shell running a `grep` for it, say) reads as Excel, and then
/// [`tell`] asks a question that launches the wedged Excel this file is built
/// to avoid. That happened twice on 2026-12-11.
fn running(application: Application) -> bool {
    Command::new("/usr/bin/pgrep")
        .args(["-x", application.process()])
        .output()
        .map(|out| out.status.success())
        .unwrap_or(false)
}

/// Hand the package to the application through LaunchServices, which grants
/// its sandbox the file and launches it if it is not already up.
fn launched(application: Application, package: &Path) -> Result<(), String> {
    let out = Command::new("/usr/bin/open")
        // Behind whatever is in front, so a run of any length can be left
        // alone. The window is still drawn and still read: what `-g` withholds
        // is activation, not the screen. Nothing here may type, then — see the
        // watcher — because a keystroke goes to the front application, which
        // during a backgrounded run is somebody's work.
        .arg("-g")
        .arg("-a")
        .arg(application.process())
        .arg(package)
        .output()
        .map_err(|err| format!("could not run /usr/bin/open: {err}"))?;
    if out.status.success() {
        return Ok(());
    }
    Err(format!(
        "/usr/bin/open refused the package: {}",
        String::from_utf8_lossy(&out.stderr).trim()
    ))
}

/// Hand the application the package and watch it until it says something: a
/// repair prompt, a window, or nothing at all for long enough that there is
/// no answer to be had. The screen is looked at twice a second, and
/// [`opening`] or [`opening_in_word`] says what each look means.
fn watched(application: Application, package: &Path) -> Verdict {
    if let Err(why) = launched(application, package) {
        return Verdict::Unavailable(why);
    }
    let name = file_name(package);
    let stem = shown(&name);
    let mut screen = Showing(application);
    let waited = until(WAIT * 2, EVERY, &mut screen, |look| match application {
        Application::Excel => opening(look, &stem),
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
        let _ = until(4, EVERY, &mut screen, declined);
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
fn tidied(application: Application, handed: &[&Path]) {
    if !running(application) {
        return;
    }
    let mut screen = Showing(application);
    for _ in 0..5 {
        let presses = screen.look().map(|look| tidying(&look)).unwrap_or_default();
        if presses.is_empty() {
            break;
        }
        for press in presses {
            let _ = screen.press(&press);
        }
        std::thread::sleep(EVERY);
    }
    for open in open_in(application).unwrap_or_default() {
        if is_ours(&open, handed) {
            let open = named(application, &open);
            let _ = tell(application, &format!("close {open} saving no"));
        }
    }
    if let Some(why) = closed_down(application, None, handed) {
        eprintln!("oracle: {why}");
    }
}

/// Ask the application something, with a timeout, so that a modal dialog
/// nobody noticed stalls one call rather than the suite.
///
/// One that is not running is not asked. Addressing an application that is
/// not up launches it, and an Excel an Apple Event launched is the wedged one
/// this file opens by describing: the guard is what keeps the oracle from
/// creating the state it has to recover from.
fn tell(application: Application, body: &str) -> Result<String, String> {
    if !running(application) {
        return Err(format!("{} is not running", application.name()));
    }
    let process = application.process();
    run(&format!(
        "with timeout of 30 seconds\ntell application \"{process}\"\n{body}\nend tell\nend timeout\n"
    ))
}

/// Run an AppleScript and give back what it printed.
fn run(script: &str) -> Result<String, String> {
    let out = Command::new("/usr/bin/osascript")
        .arg("-")
        .stdin(std::process::Stdio::piped())
        .stdout(std::process::Stdio::piped())
        .stderr(std::process::Stdio::piped())
        .spawn()
        .and_then(|mut child| {
            use std::io::Write;
            child
                .stdin
                .take()
                .expect("a piped stdin is there to be taken")
                .write_all(script.as_bytes())?;
            child.wait_with_output()
        })
        .map_err(|err| format!("could not run osascript: {err}"))?;
    if out.status.success() {
        return Ok(String::from_utf8_lossy(&out.stdout).into_owned());
    }
    Err(String::from_utf8_lossy(&out.stderr).trim().to_owned())
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::collections::VecDeque;

    fn dialog(name: &str, texts: &[&str], buttons: &[&str]) -> Window {
        Window {
            name: name.to_owned(),
            subrole: "AXDialog".to_owned(),
            texts: texts.iter().map(|&t| t.to_owned()).collect(),
            buttons: buttons.iter().map(|&b| b.to_owned()).collect(),
        }
    }

    fn document(name: &str) -> Window {
        Window {
            name: name.to_owned(),
            subrole: "AXStandardWindow".to_owned(),
            ..Window::default()
        }
    }

    const OFFER: &str = "We found a problem with some content in 'a.xlsm'. Do you want us to \
                         try to recover as much as we can?";
    const WILL_NOT_LOAD: &str =
        "An error occurred while loading 'Module1'. Do you want to continue loading the project?";

    /// A screen that shows what it was told to, one look after another, the
    /// last one for good, and keeps what was pressed.
    struct Scripted {
        looks: VecDeque<Look>,
        pressed: Vec<Press>,
        lands: bool,
    }

    impl Scripted {
        fn showing(looks: &[Look]) -> Self {
            Scripted {
                looks: looks.iter().cloned().collect(),
                pressed: Vec::new(),
                lands: true,
            }
        }
    }

    impl Screen for Scripted {
        fn look(&mut self) -> Result<Look, String> {
            Ok(if self.looks.len() > 1 {
                self.looks.pop_front().expect("a look")
            } else {
                self.looks.front().cloned().unwrap_or_default()
            })
        }

        fn press(&mut self, press: &Press) -> Result<bool, String> {
            self.pressed.push(press.clone());
            Ok(self.lands)
        }
    }

    const NO_PAUSE: std::time::Duration = std::time::Duration::ZERO;

    /// What the look script prints is every window, its title, its subrole,
    /// and its texts and buttons in the order they were found; a text may
    /// hold a line break or a bracket and is kept whole.
    #[test]
    fn what_the_look_script_prints_is_read_window_by_window() {
        let said = "\u{1f}AXDialog\u{1f}Tfirst\nsecond [x]\u{1f}BDisable Macros\u{1f}BEnable Macros\u{1e}\
                    returns-old\u{1f}AXStandardWindow\u{1f}B\u{1e}\n";
        assert_eq!(
            seen(said),
            vec![
                dialog(
                    "",
                    &["first\nsecond [x]"],
                    &["Disable Macros", "Enable Macros"]
                ),
                Window {
                    buttons: vec![String::new()],
                    ..document("returns-old")
                },
            ]
        );
        assert_eq!(seen("\n"), Look::new(), "no Excel, or one showing nothing");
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
            opening(&look, "a"),
            Next::Press(
                Press {
                    button: "No",
                    dialog: Dialog::Saying(REPAIR_OFFER)
                },
                Verdict::Repair(Some(OFFER.to_owned()))
            )
        );
        assert_eq!(
            opening(&[document("a  -  Repaired")], "a"),
            Next::Answer(Verdict::Repair(None))
        );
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

    /// Excel shows `X [v1].xlsm` as `X (v1)`, so that is the name watched for.
    #[test]
    fn the_name_watched_for_is_the_one_excel_will_show() {
        assert_eq!(shown("Report [v12].xlsm"), "Report (v12)");
        assert_eq!(shown("control.xlsx"), "control");
        assert_eq!(shown("bare"), "bare");
    }

    /// Enable Macros is pressed where Excel asks, on the dialog that has the
    /// button, and nothing else is.
    #[test]
    fn enable_macros_is_pressed_where_it_is_offered() {
        let look = vec![
            dialog("", &[], &["Disable Macros", "Enable Macros"]),
            document("a"),
        ];
        assert_eq!(
            enabling(&look),
            Next::Press(
                Press {
                    button: "Enable Macros",
                    dialog: Dialog::Any
                },
                ()
            )
        );
        assert_eq!(enabling(&[document("a")]), Next::Wait);
        assert_eq!(
            enabling(&[dialog("", &[OFFER], &["Yes", "No"])]),
            Next::Wait
        );
    }

    /// Before cells are asked about, the prompt about links is answered
    /// Don't Update and the macros dialog Disable Macros, one at a time, and a
    /// look with no dialog in it is clear. A dialog with neither button is
    /// waited through, and still up at the end of the wait is no answer.
    #[test]
    fn the_links_prompt_and_the_macros_dialog_are_answered_before_cells_are_asked_about() {
        const LINKS: &str =
            "This workbook contains links to one or more external sources that could be unsafe.";
        let links = dialog("", &[LINKS], &["Don't Update", "Update"]);
        let macros = dialog("", &[], &["Disable Macros", "Enable Macros"]);
        let mut screen = Scripted::showing(&[
            vec![links, document("case")],
            vec![macros, document("case")],
            vec![document("case")],
        ]);

        assert_eq!(cleared(&mut screen, NO_PAUSE), Ok(()));
        let pressed: Vec<&str> = screen.pressed.iter().map(|press| press.button).collect();
        assert_eq!(pressed, ["Don't Update", "Disable Macros"]);

        let mut stuck = Scripted::showing(&[vec![dialog("Other", &[], &["OK"]), document("case")]]);
        assert!(
            cleared(&mut stuck, NO_PAUSE).is_err_and(|why| why.contains("Other")),
            "the dialog in the way is named"
        );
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
            declined(&look),
            Next::Press(ok, ()),
            "after No, it is only dismissed"
        );
        assert_eq!(declined(&[words_control()]), Next::Wait);
    }

    /// What the oracle was handed is told from what somebody opened since, by
    /// the names Excel and Word were seen to give them: Excel calls
    /// `Probe [v1].xlsx` `Probe (v1).xlsx`. A dialog is nobody's.
    #[test]
    fn what_somebody_else_opened_is_told_from_what_was_handed_over() {
        let handed = [Path::new("/a/Probe [v1].xlsx"), Path::new("/b/raises.xlsm")];
        let open = |names: &[&str]| {
            names
                .iter()
                .map(|&name| name.to_owned())
                .collect::<Vec<_>>()
        };
        let ours = [
            document("Probe (v1)"),
            document("raises  -  Repaired"),
            dialog("", &["Microsoft Excel"], &["OK"]),
        ];

        assert_eq!(
            theirs(&ours, &open(&["Probe (v1).xlsx", "raises.xlsm"]), &handed),
            None
        );
        assert_eq!(
            theirs(&ours, &open(&["Probe (v1).xlsx", "by.xlsx"]), &handed),
            Some("'by.xlsx'".to_owned())
        );
        assert_eq!(
            theirs(&[document("raises more")], &[], &handed),
            Some("'raises more'".to_owned()),
            "a name that only begins the same is another's"
        );
        assert_eq!(
            theirs(&[document("")], &[], &handed),
            Some("a window with no title".to_owned())
        );
        assert_eq!(theirs(&[], &[], &[]), None);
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
            loading(&look),
            Next::Press(
                Press {
                    button: "No",
                    dialog: Dialog::Saying(WILL_NOT_LOAD_SAYS)
                },
                WILL_NOT_LOAD.to_owned()
            )
        );
        assert_eq!(loading(&[document("a")]), Next::Wait);
        assert_eq!(
            loading(&[dialog("", &[], &["Disable Macros", "Enable Macros"])]),
            Next::Wait
        );
    }

    /// The repair Excel offers after a load failure is refused like any other.
    #[test]
    fn the_repair_offered_after_a_load_failure_is_refused() {
        assert_eq!(
            offered(&[document("a"), dialog("", &[OFFER], &["Yes", "No"])]),
            Next::Press(
                Press {
                    button: "No",
                    dialog: Dialog::Saying(REPAIR_OFFER)
                },
                ()
            )
        );
        assert_eq!(offered(&[document("a")]), Next::Wait);
    }

    /// Putting it away answers each dialog with the first of No, Cancel,
    /// Disable Macros and OK that it has, and leaves the rest of the screen be.
    #[test]
    fn tidying_answers_each_dialog_with_the_least_it_can() {
        let look = vec![
            dialog("", &[OFFER], &["Yes", "No"]),
            document("a"),
            dialog("Open", &[], &["Open", "Cancel"]),
            dialog("", &[], &["Enable Macros", "Disable Macros"]),
            dialog("", &["Working"], &["Stop"]),
            dialog("", &["Microsoft Word", WOULD_NOT_OPEN], &["OK"]),
        ];
        let buttons: Vec<_> = tidying(&look).iter().map(|press| press.button).collect();
        assert_eq!(buttons, ["No", "Cancel", "Disable Macros", "OK"]);
        assert!(tidying(&[document("a")]).is_empty());
    }

    /// The wait looks until the rule answers, and presses what the rule says
    /// to on the way.
    #[test]
    fn the_wait_looks_until_the_rule_answers_and_presses_on_the_way() {
        let mut screen = Scripted::showing(&[
            vec![],
            vec![document("Book1")],
            vec![dialog("", &[OFFER], &["Yes", "No"])],
        ]);
        let waited = until(10, NO_PAUSE, &mut screen, |look| opening(look, "a"));
        assert_eq!(
            waited,
            Ok(Waited::Answered(Verdict::Repair(Some(OFFER.to_owned()))))
        );
        assert_eq!(screen.pressed.len(), 1);
        assert_eq!(screen.pressed[0].button, "No");
    }

    /// A press that found its dialog gone is not an answer: the screen is
    /// looked at again, and the wait can run out.
    #[test]
    fn a_press_that_did_not_land_is_looked_at_again() {
        let mut screen = Scripted::showing(&[vec![dialog("", &[OFFER], &["Yes", "No"])]]);
        screen.lands = false;
        let waited = until(3, NO_PAUSE, &mut screen, |look| opening(look, "a"));
        assert_eq!(screen.pressed.len(), 3);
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
        let mut screen = Scripted::showing(&[unknown.clone(), vec![]]);
        let waited = until(4, NO_PAUSE, &mut screen, |look| opening(look, "a"));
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

    /// The press finds its dialog afresh, by the words or the title the rule
    /// went by, and says when it is not there.
    #[test]
    fn a_press_names_its_dialog_by_what_the_rule_went_by() {
        let by_words = pressing(
            Application::Excel,
            &Press {
                button: "No",
                dialog: Dialog::Saying(REPAIR_OFFER),
            },
        );
        assert!(by_words.contains("click button \"No\" of w"));
        assert!(by_words.contains("said contains \"We found a problem with some content\""));
        let by_title = pressing(
            Application::Excel,
            &Press {
                button: "Cancel",
                dialog: Dialog::Named("Open"),
            },
        );
        assert!(by_title.contains("(name of w) is \"Open\""));
        let any = pressing(
            Application::Excel,
            &Press {
                button: "Enable Macros",
                dialog: Dialog::Any,
            },
        );
        assert!(any.contains("exists button \"Enable Macros\" of w"));
        assert!(!any.contains("contains"));
        assert!(any.contains("return \"not there\""));
    }

    /// Whether Excel is running is a question about a process called
    /// `Microsoft Excel`, not about any command line that mentions it. A
    /// command line that did mention it once made the oracle think Excel was
    /// up, ask it something, and so launch the wedged, windowless Excel
    /// ADR-0001 describes. A decoy that names Excel in its arguments must not
    /// count. Skipped while a real Excel is up, which would answer yes for
    /// the right reason.
    #[cfg(target_os = "macos")]
    #[test]
    fn a_command_line_that_mentions_excel_is_not_excel() {
        let real = std::process::Command::new("/usr/bin/pgrep")
            .args(["-x", "Microsoft Excel"])
            .output()
            .is_ok_and(|out| out.status.success());
        if real {
            eprintln!("skipping: a real Excel is running");
            return;
        }
        let mut decoy = std::process::Command::new("/bin/sh")
            .args([
                "-c",
                "sleep 30; true",
                "/Applications/Microsoft Excel.app/Contents/MacOS/Microsoft Excel",
            ])
            .spawn()
            .expect("a decoy process");
        std::thread::sleep(std::time::Duration::from_millis(200));
        let seen = running(Application::Excel);
        let _ = decoy.kill();
        let _ = decoy.wait();
        assert!(
            !seen,
            "a process that only names Excel in its arguments is not Excel"
        );
    }
}
