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
    GC.heap_dump)
        touch "$DUMP_CALLED"
        echo "123:"
        echo "Dumping heap to $3 ..."
        case "${CAPTURE_STUB_MODE:-}" in
            nodump) echo "Unable to create $3: Permission denied"; exit 0 ;;
            # Real HotSpot behaviour when the disk fills mid-write: a truncated
            # file remains and jcmd still exits 0.
            incomplete) printf '%s' 'partial' > "$3"; echo 'Dump file is incomplete: No space left on device'; exit 0 ;;
            nomessage) printf '%s' "${DUMP_CONTENT:-dummy}" > "$3"; exit 0 ;;
        esac
        printf '%s' "${DUMP_CONTENT:-dummy}" > "$3"
        echo "Heap dump file created [7 bytes in 0.001 secs]" ;;
    GC.class_histogram)
        if [ "${CAPTURE_STUB_MODE:-}" = nototal ]; then echo 'Incomplete histogram'; exit 0; fi
        printf '%s\n' 'num #instances #bytes class name' '1: 1 16 example.Test' 'Total 1 16' ;;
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

# A frozen wall clock reproduces two captures with the same hostname and phase.
cat >"$TMP/bin/date" <<'STUB'
#!/bin/sh
echo 20261218_010203
STUB
chmod +x "$TMP/bin/date"
export FLAGS='size_t MaxHeapSize = 5725224960 {product}'
out="$TMP/same-second"
DUMP_CONTENT=first sh "$ROOT/scripts/ecs/capture_in_container.sh" before both "$out" >"$TMP/log" 2>&1
DUMP_CONTENT=second sh "$ROOT/scripts/ecs/capture_in_container.sh" before both "$out" >"$TMP/log" 2>&1
shopt -s nullglob
dumps=("$out/"*.hprof.gz)
histograms=("$out/"*_histogram.txt)
temporary=("$out"/.heap-capture.*)
[[ ${#dumps[@]} == 2 && ${#histograms[@]} == 2 && ${#temporary[@]} == 0 ]]
[[ "$(gzip -cd "${dumps[@]}" | grep -E 'firstsecond|secondfirst')" != '' ]]
echo 'PASS same-second artifacts stay separate'
rc=0
CAPTURE_STUB_MODE=nototal sh "$ROOT/scripts/ecs/capture_in_container.sh" before histogram "$TMP/bad-histo" >"$TMP/log" 2>&1 || rc=$?
bad=("$TMP/bad-histo/"*.txt "$TMP/bad-histo"/.heap-capture.*)
[[ $rc == 1 && ${#bad[@]} == 0 ]]
echo 'PASS jcmd success without complete table publishes nothing'
rc=0
CAPTURE_STUB_MODE=nodump sh "$ROOT/scripts/ecs/capture_in_container.sh" before hprof "$TMP/no-dump" >"$TMP/log" 2>&1 || rc=$?
bad=("$TMP/no-dump/"*.gz "$TMP/no-dump"/.heap-capture.*)
[[ $rc == 1 && ${#bad[@]} == 0 ]]
echo 'PASS jcmd success without dump publishes nothing'
for mode in incomplete nomessage; do
    rc=0
    CAPTURE_STUB_MODE=$mode sh "$ROOT/scripts/ecs/capture_in_container.sh" before hprof "$TMP/$mode" >"$TMP/log" 2>&1 || rc=$?
    bad=("$TMP/$mode/"*.gz "$TMP/$mode"/.heap-capture.*)
    if [[ $rc != 1 || ${#bad[@]} != 0 ]]; then
        cat "$TMP/log"
        echo "FAIL $mode: expected rc=1 and no artifacts, got rc=$rc" >&2
        exit 1
    fi
    echo "PASS jcmd exit 0 with $mode dump publishes nothing"
done
