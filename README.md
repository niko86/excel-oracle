# office-oracle

A real Excel or Word, asked whether it opens a package clean, demands a
repair, or cannot be asked at all. It is test support for tools that write
Office packages, and is not published to crates.io.

A tool can hold what it wrote against bytes its own tests spell out. Only the
Office application can say whether it will open the result without complaint,
so the tools ask it through this crate, or through its command from a test
suite in another language. On a Mac it hands the application the package
through LaunchServices and reads the verdict off the screen. On Windows it
drives Excel and Word through COM.
`docs/adr/0001-the-oracle-hands-excel-the-file-and-reads-the-screen.md`
says why the Mac backend works the way it does, and `src/windows.rs` covers the Windows backend.

## Using it

Take it as a git dev-dependency pinned by `rev`, because the oracle's
behaviour is part of what a verdict means:

```toml
[dev-dependencies]
office-oracle = { git = "https://github.com/niko86/office-oracle", rev = "…" }
```

Each case asks the oracle and skips when there is no answer:

```rust
#[test]
#[ignore = "drives Excel"]
fn what_we_wrote_opens_clean() {
    let package = write_something();
    if let Some(said) = office_oracle::asked(&package) {
        assert_eq!(said, office_oracle::Verdict::Clean);
    }
}
```

`Verdict::Repair` carries the words the application showed, or `None` where it
showed none, as on Windows, where Excel and Word only throw. They are in Office's
display language, so a test that must hold in any language matches
`Verdict::Repair(_)`.

Every case that drives an application is `#[ignore]`d. Driving a GUI
application needs a logged-in session, and on a Mac it has the application to
itself while it runs. So the
cases run only when someone asks for them, one at a time:

```
OFFICE_ORACLE=require cargo test -- --ignored --test-threads=1
```

## Asking about a Word package

`opened` and `asked` choose the application by the package's extension:
`.docx` asks Word, and anything else asks Excel. Word opens the control
package first, so that what it then says is about the package and not about
Word. It answers `Repair` for a package it offers to recover, and for one it
cannot open at all, such as one whose document is not well-formed XML. The
backend knows Word's dialogs by their English words, so a damaged package in a
Word set to another language answers `Unavailable` after ninety seconds, naming
the dialog.

Word forgives more than the schema does. `control/word_packages.py` lists the
elements out of order that it was seen to open without a word.

## The command

`office-oracle opened <package>` asks the same question from a test suite in
any language:

```
cargo install --git https://github.com/niko86/office-oracle --rev <rev> --locked
office-oracle opened report.docx
```

`.docx` asks Word, and `.xlsx` and `.xlsm` ask Excel. It prints one line and
exits to match:

| Verdict | Line | Exit |
|---|---|---|
| Clean | `clean` | 0 |
| Repair | `repair` or `repair: <the words>` | 1 |
| Unavailable | `unavailable: <why>` | 2 |

A command it cannot act on (another extension, no package or more than one, a
question it does not know, a path with no package at it) prints a sentence on
stderr, nothing on stdout, and exits 64.

It only reports. It does not read `OFFICE_ORACLE`: whether `unavailable` is a
skip or a failure is the caller's to decide, under a variable it names itself.
`docs/adr/0004-the-command-reports-and-its-caller-decides-about-a-skip.md`
says why.

## Asking which code ran

`ran(package, function)` opens the package, presses *Enable Macros*, runs the
function, and answers `Ran::Returned(value)` or `Ran::Failed(what Excel
showed)`. A package Excel will not open clean answers its `Verdict`, and the
function is not run. `asked_ran` puts it under the same skip-or-require policy
as `asked`. On both platforms it writes `=function()` into a cell of a sheet
it adds. On Windows nothing presses *Enable Macros*, because Excel opened
through COM is documented to run macros without asking
(niko86/vbasplice#46). A project that will not load answers `Failed` with
Visual Basic's words on both platforms. On Windows a guard watches
Excel's windows while COM drives it. It answers Visual Basic's prompt *Yes*,
and ends Excel behind any other window left up for ten seconds, which answers
`Unavailable` with that window's words rather than waiting for someone (#8).
`docs/adr/0002-ran-asks-through-a-cell.md` says how it asks and why.

## Asking what a cell shows

`shown(package, cells)` opens the package and answers, for each cell named on
its first sheet, the text Excel displays there: in the cell's number format
and Office's display language, and empty where the cell shows nothing. Nothing
is calculated first, so a formula the package carries without its value shows
whatever Excel made of it on opening. That is the question a tool writing
formulas has to ask. A package Excel will not open clean answers its
`Verdict`. `asked_shown` puts it under the same skip-or-require policy as
`asked`. The Mac reads each range's `string value` over an Apple Event, and
Windows reads its `Text` through COM.

## Asking a cell's R1C1 form

`r1c1(package, cells)` opens the package and answers, for each cell named on
its first sheet, the cell's R1C1 form, as Excel's `FormulaR1C1` gives it: beginning with `=`, in the language of macros, so function names are
English whatever language Office shows. Two cells holding one formula copied
have one R1C1 form, which is the question a tool that groups formulas has to
ask. A cell holding a constant gives the constant, and an empty cell gives
nothing. A package Excel will not open clean answers its `Verdict`.
`asked_r1c1` puts it under the same skip-or-require policy as `asked`. The
Mac reads each range's `formula r1c1` over an Apple Event, and Windows reads
its `FormulaR1C1` through COM.

Each cell is named on its own, such as `A1`. A range, or anything else, is
`Unavailable` before Excel is asked, as it is for `protection` and `shown`.

On the Mac two dialogs may stand over a package opened clean, and while either
is up Excel answers no question about a range. The prompt about links to other
workbooks is answered *Don't Update*, so the package's own values are kept and
nothing is fetched. The macros dialog is answered *Disable Macros*, except by
`ran`, which needs them. Windows opens
with `AskToUpdateLinks` off, so the prompt about links never comes up there.

Its case opens `control/formulas.xlsx`, which is the control with formulas
written into it by xlsplice 0.1.10, so that the displayed text and the R1C1
form differ:

```
cp control/control.xlsx control/formulas.xlsx
xlsplice set --type formula -- control/formulas.xlsx 'Sheet1!F1:F3' 'A1*2'
xlsplice set --type formula -- control/formulas.xlsx 'Sheet1!G1' 'SUM($A$1:A2)'
```

`control/links.xlsx`, for the case about links, is the control with a formula
naming a sheet it does not hold, written by xlsplice 0.1.12:

```
cp control/control.xlsx control/links.xlsx
xlsplice set --type formula -- control/links.xlsx 'Sheet1!F1' 'Elsewhere!A1'
```

## The variables

- **`OFFICE_ORACLE=require`.** On a machine without the application, or on a platform with no
  backend, a case skips and prints why. Setting this turns the skip into a
  failure, for the machine where the oracle is meant to run. There, an oracle
  that cannot answer means the harness is broken, not that the machine is the
  wrong one. Export it: a variable set on a line of its own never reaches the
  test process, so `require` would be off and the skips would look like verdicts.
  It was called `EXCEL_ORACLE` before the crate asked Word, and a run that
  sets only that name fails and says so.
- **`OFFICE_ORACLE_TRACE`.** Set to anything, it prints what the application was seen to
  do. Start here when a case times out. On the Mac that is every look that
  differed from the one before: each window it had up, its title, its
  kind, its words and its buttons. On Windows it is each window Excel or Word
  put up, and what the guard did about it.
- **`EXCEL_ORACLE_PACKAGES`.** Used only by this crate's own ignored cases. It
  keeps its name because the packages are all Excel's. It
  names a directory of packages saved by hand:
  - `returns-old.xlsm`, whose one module holds `Probe` returning `"old"`;
  - `raises.xlsm`, whose `Probe` raises an error;
  - `needs-repair.xlsm`, the first with its worksheet's elements out of order;
    and
  - `fails-to-load.xlsm`, a package whose module Visual Basic cannot load, such
    as vbasplice's raw-chunk variant of the first.

  Excel writes its user's name into what it saves, so keep the directory
  outside every repository. Unset, those cases skip.

The Mac backend reads the screen, so the terminal that starts the tests needs
Accessibility permission (System Settings, Privacy & Security,
Accessibility). Without it every case skips and names the permission.

## Sharing the application

A Mac has one Excel and one Word. Each question waits its turn for the one it
asks, so two suites can run at once and alternate, and says on stderr whom it
is waiting for. After five minutes it answers `Unavailable`.

The oracle does not start on an application that has anything open. If you
open something of your own while it is asking, it closes only its own package,
leaves yours, and does not quit. Nor does it quit an application whose windows
it cannot read, since that may be holding your work.
`docs/adr/0005-a-question-takes-a-turn-and-touches-only-what-it-opened.md`
says how.

## Its own tests

`scripts/gate.sh` runs every check that needs no Office, and CI runs the same
script.

`scripts/oracle.sh` runs the cases that ask the real Excel and Word on this
Mac, Excel's and Word's side by side, and keeps all they said, traced, in
`target/oracle/`. `scripts/oracle.sh word` and `scripts/oracle.sh excel` run
one of them. Excel's are the control package, a workbook somebody opens
meanwhile, and what `ran` makes of each package in `EXCEL_ORACLE_PACKAGES`,
which the script looks for in `~/excel-oracle-packages`. Word's are its
control and `control/needs-repair.docx`, both written by
`control/word_packages.py` and never saved by Word, and a document somebody
opens meanwhile.

On Windows the same cases run with `cargo test -- --ignored --test-threads=1`.
The Windows backend opens the control first, to prove that the application
and the session are working. Three more cases are compiled only there. One of
them opens `control/shows-a-message.xlsm`, whose `Workbook_Open` shows a
message box, and holds that a window the guard does not answer ends Excel and
is named (#10). vbasplice's fixture builder wrote that package, and Excel
never saved it. #10 records what the Mac does with such a package. Word's control and
`control/needs-repair.docx` are asked there as on the Mac; Word there only
throws over the repair case, so its verdict carries no words (#26).

## Licence

MIT.
