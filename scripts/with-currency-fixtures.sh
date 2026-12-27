#!/usr/bin/env bash
# Generate public technical fixtures outside the checkout, run tests, then remove them.
set -euo pipefail

if (($# == 0)); then
    echo "Usage: $0 command [arguments...]" >&2
    exit 2
fi

script_dir=$(cd -- "$(dirname -- "${BASH_SOURCE[0]}")" && pwd)
scratch=$(mktemp -d /tmp/linaccess-currency.XXXXXXXX)
trap 'rm -rf -- "$scratch"' EXIT
trap 'exit 130' INT
trap 'exit 143' TERM

# The optional cache contains only the public pinned jar, never fixture data.
# Verify it (or fetch into this disposable scratch directory) before Java.
jar="${LINACCESS_JACKCESS_JAR:-$scratch/jackcess-5.0.4.jar}"
"$script_dir/fetch-jackcess.sh" "$jar"

mkdir "$scratch/classes" "$scratch/fixtures"
javac --release 11 -classpath "$jar" -d "$scratch/classes" \
    "$script_dir/../tests/jet_binary_reference/JetCurrencyReference.java" \
    "$script_dir/../tests/jet_binary_reference/JetAttachmentReference.java" \
    "$script_dir/../tests/jet_binary_reference/JetCounterStateReference.java"
java -Duser.timezone=UTC -classpath "$scratch/classes:$jar" JetCurrencyReference "$scratch/fixtures"
java -Duser.timezone=UTC -classpath "$scratch/classes:$jar" JetAttachmentReference "$scratch/attachments"
java -Duser.timezone=UTC -classpath "$scratch/classes:$jar" JetCounterStateReference "$scratch/fixtures" JET4
java -Duser.timezone=UTC -classpath "$scratch/classes:$jar" JetCounterStateReference "$scratch/fixtures" ACE2010

export LINACCESS_JET_CURRENCY_REFERENCE="$scratch/fixtures/currency-probe.mdb"
export LINACCESS_ACE_CURRENCY_REFERENCE="$scratch/fixtures/currency-probe.accdb"
export LINACCESS_ACE_ATTACHMENT_REFERENCE="$scratch/attachments"
export LINACCESS_JET_COUNTER_STATE_REFERENCE="$scratch/fixtures/counter-state-probe.mdb"
export LINACCESS_ACE_COUNTER_STATE_REFERENCE="$scratch/fixtures/counter-state-probe.accdb"
test -s "$LINACCESS_JET_CURRENCY_REFERENCE"
test -s "$LINACCESS_ACE_CURRENCY_REFERENCE"
test -s "$LINACCESS_ACE_ATTACHMENT_REFERENCE/attachment-probe.accdb"
test -s "$LINACCESS_JET_COUNTER_STATE_REFERENCE"
test -s "$LINACCESS_ACE_COUNTER_STATE_REFERENCE"
echo 'Running tests with independently verified Jet4/ACE2010 MONEY, scalar AutoNumber and ACE2010 attachment fixtures.'
"$@"
