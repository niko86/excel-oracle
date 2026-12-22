## Agent skills

### Issue tracker

Issues are tracked in GitHub Issues for niko86/office-oracle, through the `gh` CLI. See `docs/agents/issue-tracker.md`.

### Triage labels

The default five: `needs-triage`, `needs-info`, `ready-for-agent`, `ready-for-human`, `wontfix`. See `docs/agents/triage-labels.md`.

### Domain docs

Single-context: `GLOSSARY.md` and `docs/adr/` at the repo root. See `docs/agents/domain.md`.

## Checks

Before pushing, run `scripts/gate.sh`, which is what CI runs. After changing how an application is driven, run `scripts/oracle.sh` too, which asks the real Excel and Word; each needs its application closed, so ask before running it if one is open. To see that a new test can fail, run `cargo mutants --re <the functions it covers> -- --lib`, and say in the pull request why each miss is harmless.

A pull request is finished when `gh pr checks` shows every check passed; stay with it until then. A test that passes on the machine it was written on can still fail on CI's Linux.
