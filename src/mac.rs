//! The Mac backend: Excel handed the package through LaunchServices, and the
//! verdict read off the screen through System Events.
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
//! ## Where the rules are
//!
//! AppleScript here only looks and presses. One fixed script, [`LOOK`], says
//! what Excel is showing, and what that means is decided in Rust, by a rule
//! for each stage: [`opening`], [`enabling`], [`loading`], [`offered`] and
//! [`tidying`]. A rule is given a look and nothing else, so each is tested
//! on every platform without an Excel. ADR-0003 records why.

use std::path::Path;
use std::process::Command;

use crate::{
    Protection, Ran, Reading, Verdict, WILL_NOT_LOAD_SAYS, Where, answered_clean, answers_in,
    load_failure, protections, ran_from, tracing,
};

/// How long to wait for Excel to open the package. Generous, because a cold
/// Excel took some twenty seconds to draw its first window on the Mac this
/// was proved on, and a laden one takes longer.
const WAIT: u32 = 90;

/// Excel's process name, which is what [`running`] and the kill match on.
const EXCEL: &str = "Microsoft Excel";

/// How long to leave between an Excel going and the next one being asked for.
const SETTLE: std::time::Duration = std::time::Duration::from_millis(2000);

pub(crate) fn opened_by(at: &Where, package: &Path) -> Verdict {
    match open_then(at, package, || Ok(())) {
        Ok(()) => Verdict::Clean,
        Err(verdict) => verdict,
    }
}

/// Have Excel open `package`, and while it holds the workbook open clean,
/// `ask` it something. Excel is put away afterwards whatever happened.
///
/// Anything short of a clean open is the verdict it was: a repair, or no
/// answer and why. A question Excel would not answer once the workbook was
/// open is no answer either, and says so.
fn open_then<T>(
    at: &Where,
    package: &Path,
    ask: impl FnOnce() -> Result<T, String>,
) -> Result<T, Verdict> {
    let excel = Path::new(at.as_str());
    if !excel.exists() {
        return Err(Verdict::Unavailable(format!(
            "Excel is not installed: no {}",
            excel.display()
        )));
    }
    if let Some(refusal) = reads_the_screen() {
        return Err(Verdict::Unavailable(refusal));
    }
    if let Some(refusal) = readied() {
        return Err(Verdict::Unavailable(refusal));
    }
    launched(package).map_err(Verdict::Unavailable)?;
    let outcome = answered_clean(watched(package), ask);
    tidied();
    outcome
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
    let asking: String = cells
        .iter()
        .map(|cell| {
            format!(
                "set r to range \"{cell}\" of worksheet 1 of active workbook\n\
                 set said to said & \"{cell} \" & ((locked of r) as text) & \" \" & \
                 ((formula hidden of r) as text) & linefeed\n"
            )
        })
        .collect();
    open_then(at, package, || {
        cleared(&mut Excels, EVERY)?;
        let said = tell(&format!("set said to \"\"\n{asking}return said"))?;
        protections(&said, cells)
    })
}

/// [`shown`](crate::shown) and [`r1c1`](crate::r1c1), on the Mac: the
/// workbook opened as [`opened`](crate::opened) opens it, and each range's
/// property that `reading` names asked for over an Apple Event while it is
/// open: `string value`, which is Excel's displayed text for it, or
/// `formula r1c1`, its formula in R1C1 notation. Nothing is told to calculate.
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
    let asking: String = cells
        .iter()
        .map(|cell| {
            format!(
                "set said to said & \"{cell}\" & (character id 9) & \
                 ({property} of range \"{cell}\" of worksheet 1 of active workbook) & linefeed\n"
            )
        })
        .collect();
    open_then(at, package, || {
        cleared(&mut Excels, EVERY)?;
        let said = tell(&format!("set said to \"\"\n{asking}return said"))?;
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
    open_then(at, package, || {
        let mut screen = Excels;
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
        let said = tell(&format!(
            "set s to make new worksheet at end of active workbook\n\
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
    })
}

/// One of Excel's windows, as a look found it.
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

    fn has(&self, button: &str) -> bool {
        self.buttons.iter().any(|name| name == button)
    }

    fn offers_repair(&self) -> bool {
        self.is_dialog() && holds(&self.said(), REPAIR_OFFER)
    }
}

/// One reading of the screen: every window Excel is showing, front first.
/// None at all is an Excel showing nothing, or no Excel.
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

/// The rule for a package being opened, where `stem` is the name Excel will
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
                    Verdict::Repair,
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
            return Next::Answer(Verdict::Repair);
        } else if holds(&window.name, stem) {
            return Next::Answer(Verdict::Clean);
        }
    }
    Next::Wait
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

/// How Excel's prompt about a package that refers to another workbook
/// begins: *This workbook contains links to one or more external sources that
/// could be unsafe.*, with *Don't Update* and *Update*.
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

/// The rule for putting Excel away: answer each dialog with the first of
/// `No`, `Cancel` and `Disable Macros` that it has, so that the next thing
/// told to Excel is acted on rather than queued behind a modal window. A
/// dialog with none of them is left.
fn tidying(look: &[Window]) -> Vec<Press> {
    look.iter()
        .filter(|window| window.is_dialog())
        .filter_map(|window| {
            ["No", "Cancel", "Disable Macros"]
                .into_iter()
                .find(|button| window.has(button))
        })
        .map(|button| Press {
            button,
            dialog: Dialog::Any,
        })
        .collect()
}

/// Something that can be looked at and pressed: Excel's windows, or in a
/// test, windows that were written down.
trait Screen {
    fn look(&mut self) -> Result<Look, String>;

    /// Press the button, and say whether its dialog was there to press.
    fn press(&mut self, press: &Press) -> Result<bool, String>;
}

/// The screen of the Excel on this machine, through System Events.
struct Excels;

impl Screen for Excels {
    fn look(&mut self) -> Result<Look, String> {
        run(LOOK).map(|said| seen(&said))
    }

    fn press(&mut self, press: &Press) -> Result<bool, String> {
        run(&pressing(press)).map(|said| said.trim() == "pressed")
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
/// printed, so a run's trace is everything Excel showed.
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
            eprintln!("oracle: Excel shows {}", described(&look));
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
/// Excel's, with its title, its subrole, its static texts and its buttons.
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
const LOOK: &str = r#"
on run
	set US to character id 31
	set RS to character id 30
	set seen to ""
	tell application "System Events"
		if not (exists process "Microsoft Excel") then return ""
		tell process "Microsoft Excel"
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
"#;

/// What [`LOOK`] printed, read back into a look.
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
fn pressing(press: &Press) -> String {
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
		if not (exists process "Microsoft Excel") then return "not there"
		tell process "Microsoft Excel"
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

/// Get Excel into the state the oracle needs, or say why it cannot be had.
///
/// The state it needs is Excel not running, so that the package itself is
/// what launches it. That is the one route into Excel that works: told to
/// open a document while it is showing no window, Excel wedges — it stops
/// answering and no window ever appears — and only a kill gets it back.
///
/// So a running Excel is looked at rather than used. One with a workbook open,
/// or with any window at all, belongs to whoever is at the machine and the
/// oracle refuses rather than closing their work or taking their screen. One
/// showing nothing is nobody's, and is asked to quit, or killed if it is
/// already wedged and past asking.
fn readied() -> Option<String> {
    if !running() {
        return None;
    }
    let showing = windows().unwrap_or(1);
    match workbooks() {
        Ok(open) if open > 0 => Some(format!(
            "Excel already has {open} workbook(s) open, and the oracle will not close them"
        )),
        Ok(_) if showing > 0 => Some(format!(
            "Excel is open in front of someone, showing {showing} window(s), and the oracle \
             will not take the screen from them"
        )),
        Ok(_) => closed_down(None),
        Err(why) if showing == 0 => closed_down(Some(why)),
        Err(why) => Some(format!(
            "Excel is running and will not answer, and is showing {showing} window(s) that \
             someone may be in the middle of: {why}"
        )),
    }
}

/// Take an Excel that is showing nothing away, so that the launch which
/// follows starts a fresh one. `wedged` carries why it stopped answering,
/// when it had stopped: one past asking is killed rather than asked.
///
/// Nothing is lost either way. An Excel with unsaved work has a window
/// holding it, and this only ever runs against one with no window at all.
fn closed_down(wedged: Option<String>) -> Option<String> {
    if wedged.is_none() {
        let _ = tell("quit saving no");
        if gone() {
            return None;
        }
    }
    let _ = Command::new("/usr/bin/pkill")
        .args(["-9", "-x", EXCEL])
        .status();
    if gone() {
        return None;
    }
    Some(match wedged {
        Some(why) => format!("Excel is wedged and would not be killed: {why}"),
        None => "Excel would neither quit nor be killed".to_owned(),
    })
}

/// Wait for Excel to leave the process table, and say whether it did.
///
/// A moment is left after it goes. Leaving the process table is not the same
/// as LaunchServices having finished with it, and an open asked for in that
/// gap is one Excel never acts on.
fn gone() -> bool {
    for _ in 0..60 {
        if !running() {
            std::thread::sleep(SETTLE);
            return true;
        }
        std::thread::sleep(std::time::Duration::from_millis(250));
    }
    false
}

/// How many workbooks Excel has open.
fn workbooks() -> Result<u32, String> {
    let said = tell("set n to (count of workbooks)\nreturn n as text")?;
    said.trim()
        .parse()
        .map_err(|_| format!("Excel gave no number of workbooks: {}", said.trim()))
}

/// How many windows Excel is showing, read through System Events because a
/// wedged Excel will not answer for itself. `None` when System Events cannot
/// say either, which is not the same as none.
fn windows() -> Option<u32> {
    let said = run(r#"tell application "System Events"
	if not (exists process "Microsoft Excel") then return "0"
	return (count of windows of process "Microsoft Excel") as text
end tell"#)
    .ok()?;
    said.trim().parse().ok()
}

/// Whether Excel is running, asked of the process table rather than of Excel,
/// because asking Excel would launch it.
///
/// By the process's name, `Microsoft Excel`, and never by its command line.
/// Matched by command line, any process that mentions Excel's path in its
/// arguments (a shell running a `grep` for it, say) reads as Excel, and then
/// [`tell`] asks a question that launches the wedged Excel this file is built
/// to avoid. That happened twice on 2026-12-11.
fn running() -> bool {
    Command::new("/usr/bin/pgrep")
        .args(["-x", EXCEL])
        .output()
        .map(|out| out.status.success())
        .unwrap_or(false)
}

/// Hand the package to Excel through LaunchServices, which grants Excel's
/// sandbox the file and launches Excel if it is not already up.
fn launched(package: &Path) -> Result<(), String> {
    let out = Command::new("/usr/bin/open")
        // Behind whatever is in front, so a run of any length can be left
        // alone. The window is still drawn and still read: what `-g` withholds
        // is activation, not the screen. Nothing here may type, then — see the
        // watcher — because a keystroke goes to the front application, which
        // during a backgrounded run is somebody's work.
        .arg("-g")
        .arg("-a")
        .arg("Microsoft Excel")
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

/// Watch Excel until it says something: a repair prompt, a window, or nothing
/// at all for long enough that there is no answer to be had. The screen is
/// looked at twice a second, and [`opening`] says what each look means.
fn watched(package: &Path) -> Verdict {
    let name = package
        .file_name()
        .map(|name| name.to_string_lossy().into_owned())
        .unwrap_or_default();
    let stem = shown(&name);
    let waited = until(WAIT * 2, EVERY, &mut Excels, |look| opening(look, &stem));
    let verdict = match waited {
        Err(why) => Verdict::Unavailable(why),
        Ok(Waited::Answered(verdict)) => verdict,
        Ok(Waited::GaveUp { last }) => Verdict::Unavailable(format!(
            "Excel neither opened {name} nor said why within {WAIT} seconds; last seen: {}",
            described(&last)
        )),
    };
    if tracing() {
        eprintln!("oracle: watching {name} open came to {verdict:?}");
    }
    verdict
}

/// Put Excel away, whatever happened. A dialog is answered before the
/// workbooks are closed, because a modal one stops Excel acting on anything it
/// is told, and Excel is then quit rather than left sitting at no windows,
/// which is the state the next run must not open into.
fn tidied() {
    if !running() {
        return;
    }
    let mut screen = Excels;
    if let Ok(look) = screen.look() {
        for press in tidying(&look) {
            let _ = screen.press(&press);
        }
    }
    let _ = tell("close every workbook saving no");
    closed_down(None);
}

/// Ask Excel something, with a timeout, so that a modal dialog nobody noticed
/// stalls one call rather than the suite.
///
/// An Excel that is not running is not asked. Addressing an application that
/// is not up launches it, and an Excel an Apple Event launched is the wedged
/// one this file opens by describing: the guard is what keeps the oracle from
/// creating the state it has to recover from.
fn tell(body: &str) -> Result<String, String> {
    if !running() {
        return Err("Excel is not running".to_owned());
    }
    run(&format!(
        "with timeout of 30 seconds\ntell application \"Microsoft Excel\"\n{body}\nend tell\nend timeout\n"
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
                Verdict::Repair
            )
        );
        assert_eq!(
            opening(&[document("a  -  Repaired")], "a"),
            Next::Answer(Verdict::Repair)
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
            vec![links.clone(), document("case")],
            vec![macros, document("case")],
            vec![document("case")],
        ]);

        assert_eq!(cleared(&mut screen, NO_PAUSE), Ok(()));
        let pressed: Vec<&str> = screen.pressed.iter().map(|press| press.button).collect();
        assert_eq!(pressed, ["Don't Update", "Disable Macros"]);

        assert_eq!(
            clearing(&[links]),
            Next::Press(
                Press {
                    button: "Don't Update",
                    dialog: Dialog::Any
                },
                true
            )
        );
        assert_eq!(clearing(&[document("case")]), Next::Answer(false));
        let mut stuck = Scripted::showing(&[vec![dialog("Other", &[], &["OK"]), document("case")]]);
        assert!(
            cleared(&mut stuck, NO_PAUSE).is_err_and(|why| why.contains("Other")),
            "the dialog in the way is named"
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

    /// Putting Excel away answers each dialog with the first of No, Cancel
    /// and Disable Macros that it has, and leaves the rest of the screen be.
    #[test]
    fn tidying_answers_each_dialog_with_the_least_it_can() {
        let look = vec![
            dialog("", &[OFFER], &["Yes", "No"]),
            document("a"),
            dialog("Open", &[], &["Open", "Cancel"]),
            dialog("", &[], &["Enable Macros", "Disable Macros"]),
            dialog("", &["Working"], &["Stop"]),
        ];
        let buttons: Vec<_> = tidying(&look).iter().map(|press| press.button).collect();
        assert_eq!(buttons, ["No", "Cancel", "Disable Macros"]);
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
        assert_eq!(waited, Ok(Waited::Answered(Verdict::Repair)));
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
        let by_words = pressing(&Press {
            button: "No",
            dialog: Dialog::Saying(REPAIR_OFFER),
        });
        assert!(by_words.contains("click button \"No\" of w"));
        assert!(by_words.contains("said contains \"We found a problem with some content\""));
        let by_title = pressing(&Press {
            button: "Cancel",
            dialog: Dialog::Named("Open"),
        });
        assert!(by_title.contains("(name of w) is \"Open\""));
        let any = pressing(&Press {
            button: "Enable Macros",
            dialog: Dialog::Any,
        });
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
        let seen = running();
        let _ = decoy.kill();
        let _ = decoy.wait();
        assert!(
            !seen,
            "a process that only names Excel in its arguments is not Excel"
        );
    }
}
