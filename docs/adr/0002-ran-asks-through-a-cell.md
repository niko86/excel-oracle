# `ran` asks through a cell, not through `run VB macro`

`ran(package, function)` answers what a function in a package returns once
Excel has it open clean with its macros enabled. On the Mac there were two
ways to ask, and both were tried on Excel for Mac 16.115.3 on 2026-12-11
against packages saved by hand (niko86/vbasplice#34; the scripts are on the
`prototype/ran-mac` branch).

**`run VB macro`** returns a function's value, so it answers the ordinary case.
But a runtime error inside the function opens VBA's error window, an ordinary
window rather than a dialog, and the command blocks behind it. Pressing *End*
there crashed Excel, twice, and Microsoft Error Reporting then offered to
recover the workbook at the next launch.

**A formula** answers the same question with no window at all. `=Probe()` in a
cell of a sheet added for the purpose: the cell's `value` is the text the
function returned, or `missing value` when it failed, and its `string value`
is then the error Excel shows: `#VALUE!` for an error raised in the function,
`#NAME?` for one it cannot find or may not run. Excel stays up, and quits
cleanly.

We decided on the formula.

## Consequences

- `Ran::Failed` carries the cell's error value, not VBA's message. That says
  whether the function ran to a value, which is what the survey needs, and no
  more.
- Whether a value came back is read from `value`, never from what the cell
  shows, so a function returning the text `#VALUE!` is a value, and the
  reading does not depend on Excel's language.
- The sheet is added, so nothing of the package is written over, and the
  workbook is closed without saving, as for every question.
- *Enable Macros* is pressed through the accessibility interface, as the repair
  prompt is answered. An Excel that never asks shows no prompt and is not a
  failure; one that never runs macros answers `#NAME?`.
- A module Visual Basic cannot load stops the load behind a dialog of its own
  once macros are enabled, and Excel answers no Apple Event while it is up.
  `ran` reads it, answers `No`, answers `No` again to the repair Excel then
  offers, and answers `Ran::Failed` with Visual Basic's words: the package
  opened clean and its code never loaded (niko86/vbasplice#36, decided
  2026-12-11).
- The prompt is drawn over the document window, which the watcher reads as a
  clean open, so a plain `opened` leaves it up. Tidying away answers it with
  *Disable Macros*.
- Only a plain name (letters, digits and underscores, from a letter) can be asked for,
  because it is written into a formula and a script.
- Windows asks through a cell too (niko86/vbasplice#35), added and written
  through COM. `Application.Run` would return the value directly, but an
  error raised under it may open the same modal window in an Excel nobody can
  see. A cell's error value comes through COM as an integer, so whether the
  function failed is read from that, and `Failed` carries what the cell
  shows. Nothing presses *Enable Macros*. Whether that holds is proved on
  Windows in niko86/vbasplice#46.
- On Windows a module Visual Basic cannot load first answered
  `Ran::Failed("#NAME?")`: the cell was all the COM backend read, and a
  function in a module that never loaded is one Excel cannot find (#6, seen on
  Excel 16.0.20527.20194). But the run only went on because someone pressed
  *Yes* on Visual Basic's prompt, which `DisplayAlerts` does not reach. Its
  words are the Mac's (#8). So a guard now reads Excel's windows through
  `user32` while COM waits, presses *Yes* by its control id, and keeps the
  words; `Ran::Failed` carries them on both platforms. Any other window left
  up ends Excel and answers `Unavailable` with what the window said.
  `src/windows.rs` has the rest.
- What `Failed` carries is in Office's display language, as Excel and Visual
  Basic show it: French Excel gives `#VALEUR!`, not `#VALUE!`. Whether it is
  `Failed` or `Returned` is not, so a test checks the variant (#16).
