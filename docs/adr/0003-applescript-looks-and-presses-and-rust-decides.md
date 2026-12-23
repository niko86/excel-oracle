# AppleScript looks and presses, and Rust decides what the screen means

The Mac backend reads its answers off the screen (ADR-0001), and until
2026-12-12 the reading and the deciding were one thing. Four AppleScripts each
walked Excel's windows and held a rule of their own: the watcher knew the
repair prompt, the file-open panel and the `Repaired` title; another knew the
macros dialog; another knew Visual Basic's load failure and the repair offered
after it; the last knew which button dismisses a dialog. Each fix added a
check to a script, and a rule inside a script can only be tested by a real
Excel showing the real dialog, which a push never has.

We decided that AppleScript in this crate only looks and presses. One fixed
script reports a look: every window, its title, its kind, its words and its
buttons. One script presses a named button. What a look means is decided by a
rule in Rust that is given the look and nothing else, so every rule is tested
on every platform without an Excel.

The other way considered was a look that takes the question, "is there a
dialog saying X?", and answers yes or no. It is cheaper in what it reads, and
it puts half of each rule back in a script.

## Consequences

- A new dialog is handled by an entry in the one table of known dialogs
  (`src/mac/dialogs.rs`), an arm in a rule where it means something of its
  own, and a test that writes the dialog down, never by a new check in a
  script. The table came on 2026-12-23. Until then each rule described the
  dialogs it knew, and the prompt about links was taught to one rule of the
  three that met it. A script that tests what a
  window says is the thing this decision rules out.
- A look costs about three tenths of a second of a real Excel, because each
  question System Events answers is an Apple Event. The texts of a window are
  asked for in one question and its buttons in another to keep it there; asked
  one at a time a look took half a second. The Mac's own cases took 70 seconds
  after the change against 66 before.
- A press runs after the look it was decided from, so the screen may have
  changed. A press names its dialog by what the rule matched, its words or its
  title or the button alone, never by its place among the windows, and a press
  whose dialog has gone settles nothing: the screen is looked at again.
- With `OFFICE_ORACLE_TRACE` set, each look that differs from the one before is
  printed, so a trace is everything Excel showed. A wait that runs out carries
  the last look, words and buttons included, in its reason.
- Phrases are matched whatever their case, as AppleScript's `contains` matched
  them, so that moving the rules changed no answer.
- What was seen of a real Excel is unchanged by this: the six Mac cases gave
  the same answers before and after, on Excel for Mac 16.115.3. The file-open
  panel and the dialogs no case stages are covered by the rules' tests only.
