#!/usr/bin/env bash
# Fetch a single public, pinned test-only dependency. A cached jar is never
# trusted just because GitHub reported a cache hit.
set -euo pipefail
if (($# != 1)); then
    echo "Usage: $0 destination.jar" >&2
    exit 2
fi
jar=$1
sha='19a7494a56f439a57fda85c059b019b665802085cec5ae8186d1e028cc1bdfbc'
artifact='maven2/com/healthmarketscience/jackcess/jackcess/5.0.4/jackcess-5.0.4.jar'
verify() {
    [[ -f $1 && ! -L $1 ]] && printf '%s  %s\n' "$sha" "$1" | sha256sum --check --status
}
if [[ -e $jar || -L $jar ]]; then
    if ! verify "$jar"; then
        echo 'Cached Jackcess SHA256 verification failed; refusing to generate fixtures.' >&2
        exit 1
    fi
    echo 'Using SHA256-verified cached Jackcess 5.0.4.'
    exit 0
fi
parent=$(dirname -- "$jar")
mkdir -p -- "$parent"
tmp=$(mktemp "$parent/.jackcess.XXXXXXXX")
trap 'rm -f -- "$tmp"' EXIT
trap 'exit 130' INT
trap 'exit 143' TERM

download_jackcess() {
    # curl honors Retry-After for 429; retry transient failures within a
    # bounded window. Do not switch endpoints on rate-limit responses.
    curl --disable --fail --silent --show-error --connect-timeout 30 --max-time 60 \
        --retry 4 --retry-delay 15 --retry-max-time 180 \
        --proto '=https' --output "$tmp" --write-out '%{http_code}' "$1"
}
curl_status=0
http_status=$(download_jackcess "https://repo.maven.apache.org/$artifact") || curl_status=$?
if ((curl_status == 22)) && [[ $http_status == 404 ]]; then
    echo 'Maven Central returned HTTP 404; checking the alternate official Maven Central endpoint.' >&2
    curl_status=0
    http_status=$(download_jackcess "https://repo1.maven.org/$artifact") || curl_status=$?
fi
if ((curl_status != 0)) || [[ $http_status != 200 ]]; then
    echo "Jackcess download unavailable (HTTP ${http_status:-unknown}, curl ${curl_status}); fixture tests cannot run." >&2
    exit 1
fi
if ! verify "$tmp"; then
    echo 'Jackcess SHA256 verification failed; refusing to generate fixtures.' >&2
    exit 1
fi
# Same-directory temporary plus exclusive link avoids replacing existing data.
if ! ln -- "$tmp" "$jar"; then
    if ! verify "$jar"; then exit 1; fi
fi
if ! verify "$jar"; then exit 1; fi
echo 'Downloaded SHA256-verified Jackcess 5.0.4.'
