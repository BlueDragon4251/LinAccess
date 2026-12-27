# CI technical reference dependency

The native CI's current MONEY fixtures are generated afresh in a disposable
directory using Jackcess 5.0.4. The dependency is test-only: no Java or Maven
runtime is included in the native package. `scripts/fetch-jackcess.sh` pins the
published SHA-256; it checks both a pre-existing jar and a newly fetched jar
before the JVM can use it. A bad cached jar is refused instead of being executed
or silently overwritten. A failed transfer writes no final jar. Curl retries
transient responses with bounded backoff and honors Retry-After; HTTP 429 does
not trigger a switch to another endpoint. A persistently unavailable dependency
fails the CI stage before tests; it is not interpreted as a passing test.

Each Linux build restores/saves only this verified public jar using a fixed
version-specific cache key for its own environment. The original database test
artifacts, generated fixture data, tokens and credentials are not cached.
The Debian matrix does not cancel the other distribution when one fails, so a
network outage cannot erase its independent test result. Local execution of
`with-currency-fixtures.sh` still uses a disposable jar by default; an explicit
`LINACCESS_JACKCESS_JAR` points at a cache which is checked in the same manner.

The local offline checks simulated final HTTP 429, a corrupt cache, and a
corrupt downloaded response to confirm each failure is closed. Shell syntax
and workflow YAML parsed. Actual cold-cache and warm-cache operation on GitHub
Actions remains to be verified by real runs.
