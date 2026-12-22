# Domain Docs

How the engineering skills should consume this repo's domain documentation when exploring the codebase.

## Before exploring, read these

- **`GLOSSARY.md`** at the repo root.
- **`docs/adr/`**: read ADRs that touch the area you're about to work in.

If any of these files don't exist, **proceed silently**. Don't flag their absence; don't suggest creating them upfront. The `/domain-modeling` skill (reached via `/grill-with-docs` and `/improve-codebase-architecture`) creates them lazily when terms or decisions actually get resolved.

## File structure

Single-context:

```
/
├── GLOSSARY.md
├── docs/adr/
│   ├── 0001-the-oracle-hands-excel-the-file-and-reads-the-screen.md
│   ├── 0002-ran-asks-through-a-cell.md
│   ├── 0003-applescript-looks-and-presses-and-rust-decides.md
│   ├── 0004-the-command-reports-and-its-caller-decides-about-a-skip.md
│   └── 0005-a-question-takes-a-turn-and-touches-only-what-it-opened.md
└── src/
```

## Use the glossary's vocabulary

When your output names a domain concept (in an issue title, a refactor proposal, a hypothesis, a test name), use the term as defined in `GLOSSARY.md`. Don't drift to synonyms the glossary explicitly avoids.

If the concept you need isn't in the glossary yet, that's a signal: either you're inventing language the project doesn't use (reconsider) or there's a real gap (note it for `/domain-modeling`).

## Flag ADR conflicts

If your output contradicts an existing ADR, surface it explicitly rather than silently overriding:

> _Contradicts ADR-0002 (`ran` asks through a cell), but worth reopening because…_
