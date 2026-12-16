#!/usr/bin/env bash
# Offline disk preflight tests for the ECS container capture helper.
set -euo pipefail
ROOT="$(cd "$(dirname "$0")/.." && pwd)"
TMP="$(mktemp -d)"
trap 'rm -rf "$TMP"' EXIT
mkdir -p "$TMP/bin"
cat >"$TMP/bin/jcmd" <<'STUB'
#!/bin/sh
if [ "$#" -eq 0 ]; then echo '123 org.jboss.as.standalone'; exit; fi
case "$2" in
    VM.flags) printf '%s\n' "$FLAGS"; exit "${FLAGS_EXIT:-0}" ;;
    GC.heap_dump) touch "$DUMP_CALLED"; printf dummy > "$3" ;;
    GC.run) touch "$GC_CALLED" ;;
    *) exit 99 ;;
esac
STUB
cat >"$TMP/bin/df" <<'STUB'
#!/bin/sh
case "$FREE_BYTES" in
    ''|*[!0-9]*) avail="$FREE_BYTES" ;;
    *) avail=$(( FREE_BYTES / 1024 )) ;;
esac
printf 'Filesystem 1024-blocks Used Available Capacity Mounted on\n'
printf '/dev/root 99999999 0 %s 1%% /\n' "$avail"
STUB
chmod +x "$TMP/bin/"*
export PATH="$TMP/bin:$PATH" DUMP_CALLED="$TMP/dump" GC_CALLED="$TMP/gc"
export MIN_FREE_MB=4096 FREE_BYTES=12000000000 FLAGS_EXIT=0 FLAGS=''
run() {
    local expectation="$1" label="$2" rc=0
    shift 2
    rm -f "$DUMP_CALLED" "$GC_CALLED"
    sh "$ROOT/scripts/ecs/capture_in_container.sh" before hprof "$TMP/$label" "$@" > "$TMP/log" 2>&1 || rc=$?
    if [[ "$rc" != "$expectation" ]] ||
       { [[ "$expectation" == 0 ]] && [[ ! -f "$DUMP_CALLED" ]]; } ||
       { [[ "$expectation" != 0 ]] && [[ -e "$DUMP_CALLED" || -e "$GC_CALLED" ]]; }; then
        cat "$TMP/log"
        echo "FAIL $label: expected rc=$expectation, got $rc" >&2
        exit 1
    fi
    echo "PASS $label"
}
FLAGS='size_t MaxHeapSize = 5725224960 {product} {command line}' run 0 jdk21-equals
FLAGS='size_t MaxHeapSize := 5725224960 {product}' run 0 legacy-colon-equals
FLAGS='size_t MaxHeapSize = 5725224960 {product}' FREE_BYTES=6000000000 run 3 raw-and-gzip-overlap '' --gc
FLAGS='size_t SoftMaxHeapSize = 1 {manageable}' run 3 wrong-flag-name
FLAGS='size_t MaxHeapSize = 5725224960' FLAGS_EXIT=4 run 3 failed-jcmd
FLAGS='size_t MaxHeapSize = 5725224960' FREE_BYTES=unknown run 3 invalid-df
FLAGS=$'size_t MaxHeapSize = 123456\nsize_t MaxHeapSize = 5725224960' run 3 duplicate-flag
FLAGS='size_t MaxHeapSize = 5725224960' MIN_FREE_MB=20000 run 3 explicit-floor
