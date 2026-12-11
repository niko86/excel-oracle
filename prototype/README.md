# Prototype: `ran` on the Mac

Throwaway scripts that settled how the oracle should ask Excel for Mac which
code ran (niko86/vbasplice#34). They are kept here, on their own branch, as
the record of what was tried. Nothing on `master` uses them.

- `watch.applescript` records, for up to a minute, every window Excel shows
  while a package opens: its title, its subrole, its text and its buttons.
  This found the *Enable Macros* prompt.
- `snap.applescript` records the same once, on demand.
- `cell.sh PACKAGE` opens a package as the oracle does, presses
  *Enable Macros*, writes `=Probe()` and `=NoSuchFunction()` into cells, reads
  them back, and quits Excel.

What they found, on Excel for Mac 16.115.3, is in the two findings comments
on niko86/vbasplice#34. In short: `run VB macro` returns a function's value,
but a runtime error under it opens VBA's error window, and pressing *End* there
crashes Excel. A formula in a cell answers the same question with no window
and no crash. A value comes back as text, and a failure as `missing value`
with the cell showing `#VALUE!` or `#NAME?`. `ran` asks through a cell.
