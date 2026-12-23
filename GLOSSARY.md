# office-oracle

Test support that asks a real Excel or Word what it makes of a file another
program wrote, so that a test can hold to its answer and not to a guess at it.

## Language

**Package**:
The file the Office application is asked about, as it is on disk: a workbook
such as an `.xlsx` or `.xlsm`, or a Word `.docx`.
_Avoid_: file, workbook, document (those are what the application has open,
once it has)

**Office application**:
The program a package is for and the oracle asks: Excel for an `.xlsx` or
`.xlsm`, Word for a `.docx`.
_Avoid_: app, program, host

**Command**:
`office-oracle opened <package>`, which answers a verdict to a test suite in
any language, as one line and an exit code. It reports and holds no policy.
_Avoid_: CLI, tool, binary

**Verdict**:
What the Office application made of opening a package: clean, repair with the
words it showed, or no answer and why.
_Avoid_: result, status, outcome

**Failed**:
What `ran` answers when a function did not run to a value: what Excel showed
instead, the cell's error value or Visual Basic's words, in Office's display
language (`#VALUE!` in English, `#VALEUR!` in French). Only that it failed is
the same in every language, so a test checks that, not the words (#16).
_Avoid_: error, exception

**Shown**:
What `shown` answers for a cell: the text Excel displays in it once it has
opened the package as a workbook, in the cell's number format and Office's
display language, with nothing calculated first.
_Avoid_: value (a cell's value is what it holds, not what it displays)

**R1C1 form**:
What `r1c1` answers for a cell: its formula as Excel's `FormulaR1C1` gives
it, in R1C1 notation and the language of macros, beginning with `=`. Two
cells holding one formula copied have one R1C1 form. A cell holding a
constant gives the constant, and an empty cell gives nothing.
_Avoid_: formula (a formula is written in A1 notation, as the package holds it)

**Turn**:
The hold a question has on the Mac's one Excel or one Word, from before it
looks whether the application is in use until it has put it away. Another
question of the same application, in any run, waits for it.
_Avoid_: lock (the file a turn is kept by), session

**Control**:
The package known to open clean, which a backend may open first to show that
the application and the session are working before a verdict on anything else is
believed.
_Avoid_: fixture, baseline, sample

**Look**:
One reading of the screen: every window the application is showing, with its title, its
kind, its words and its buttons.
_Avoid_: snapshot, poll, scrape

**Known dialog**:
A dialog the oracle has seen an Office application put up on the Mac, and can
tell from any other. Each has a safe answer: the button that recovers, runs
and fetches nothing. What the dialog means depends on the stage a question is
at, and only the stage says so.
_Avoid_: prompt (one the application shows, known or not), alert, popup

**Watcher**:
The wait, on the Mac, for a package to open: look after look until one
settles the verdict or the time runs out.
_Avoid_: poller, monitor, listener

**Guard**:
On Windows, the looks taken at Excel's windows while COM waits on it. It
answers Visual Basic's prompt about a project that will not load, and ends
Excel behind any other window left up, so that nothing waits for a person.
It decides no verdict.
_Avoid_: watchdog, watcher (the Mac's wait for a verdict)
