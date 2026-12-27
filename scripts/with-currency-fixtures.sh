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
    "$script_dir/../tests/jet_binary_reference/JetCounterStateReference.java" \
    "$script_dir/../tests/jet_binary_reference/JetBinaryReference.java"
java -Duser.timezone=UTC -classpath "$scratch/classes:$jar" JetCurrencyReference "$scratch/fixtures"
java -Duser.timezone=UTC -classpath "$scratch/classes:$jar" JetAttachmentReference "$scratch/attachments"
java -Duser.timezone=UTC -classpath "$scratch/classes:$jar" JetCounterStateReference "$scratch/fixtures" JET4
java -Duser.timezone=UTC -classpath "$scratch/classes:$jar" JetCounterStateReference "$scratch/fixtures" ACE2010
mkdir "$scratch/jet-binary"
java -Duser.timezone=UTC -classpath "$scratch/classes:$jar" JetBinaryReference "$scratch/jet-binary"

export LINACCESS_JET_BINARY_REFERENCE="$scratch/jet-binary/binary-probe.mdb"
export LINACCESS_JET_OLE_PACKAGE_REFERENCE="$scratch/jet-binary/ole-package-probe.mdb"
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
test -s "$LINACCESS_JET_BINARY_REFERENCE"
test -s "$LINACCESS_JET_OLE_PACKAGE_REFERENCE"
test -s "$scratch/jet-binary/binary-oversize.mdb"
echo 'Running tests with independently verified Jet4 binary/OLE, MONEY and scalar AutoNumber fixtures, plus existing ACE regression fixtures.'
"$@"
