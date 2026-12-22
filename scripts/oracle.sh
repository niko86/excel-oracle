#!/bin/sh
# Run the cases that drive a real Excel and Word, on this machine.
#
#   scripts/oracle.sh           both, side by side: they are two applications
#   scripts/oracle.sh excel     Excel's cases
#   scripts/oracle.sh word      Word's cases
#   scripts/oracle.sh NAME      the cases whose name holds NAME
#
# Everything each run said, traced, is kept in target/oracle/, and what is
# printed here is each case, how it ended, and the reason for any that failed.
#
# A skip is a failure here: this is a machine the oracle is meant to run on.
# Exported in this script, `require` cannot be lost on the way to the tests.

set -eu
cd "$(dirname "$0")/.."

export OFFICE_ORACLE=require OFFICE_ORACLE_TRACE=1
: "${EXCEL_ORACLE_PACKAGES:=$HOME/excel-oracle-packages}"
if [ -d "$EXCEL_ORACLE_PACKAGES" ]; then
	export EXCEL_ORACLE_PACKAGES
else
	echo "No packages at $EXCEL_ORACLE_PACKAGES, so the cases that need them ask nothing and still say ok." >&2
	unset EXCEL_ORACLE_PACKAGES
fi

logs=target/oracle
mkdir -p "$logs"
cargo test --test oracle --no-run

# run LOG ARGUMENTS...: the ignored cases the arguments choose, into LOG.
run() {
	log=$logs/$1.log
	shift
	cargo test --test oracle -- --ignored --test-threads=1 --nocapture "$@" >"$log" 2>&1
}

# told LOG: each case and how it ended, and all that a failed one said.
told() {
	echo "== $logs/$1.log"
	grep -E '^test |^ok$|^FAILED$' "$logs/$1.log" | sed 's/ \.\.\. oracle:.*/ .../' || true
	grep -A 8 'panicked at' "$logs/$1.log" || true
}

failed=0
case "${1-}" in
"")
	run word word &
	word=$!
	run excel --skip word || failed=1
	wait "$word" || failed=1
	told word
	told excel
	;;
excel) run excel --skip word || failed=1; told excel ;;
word) run word word || failed=1; told word ;;
*) run named "$1" || failed=1; told named ;;
esac
exit "$failed"
