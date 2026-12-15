#!/usr/bin/env bash
# =============================================================================
# capture_in_container.sh
# OpenJDK 21 + JBoss EAP 8.1.9 (AWS ECS コンテナ内部実行用) ダンプ取得ヘルパー
#
# 使用例 (ecs exec でコンテナ内シェルに入った後):
#   ./capture_in_container.sh before both /tmp/heapdump s3://my-bucket/perf-run-01
#   ./capture_in_container.sh during histogram /tmp/heapdump
#   ./capture_in_container.sh after both /tmp/heapdump s3://my-bucket/perf-run-01 --gc
# =============================================================================
set -euo pipefail

PHASE="${1:-during}"       # before | during | after
MODE="${2:-both}"          # histogram | hprof | both
OUT_DIR="${3:-/tmp/heapdump}"
S3_PREFIX="${4:-}"         # 任意: s3://bucket/prefix
RUN_GC="${5:-}"            # 任意: --gc

# 引数バリデーション: 未対応の値は「何も取得しないまま正常終了 (exit 0)」になる
# 事故を防ぐため、即エラーにする。
case "${PHASE}" in
    before|during|after) ;;
    *) echo "[ERROR] PHASE が不正です: '${PHASE}' (before | during | after のいずれかを指定してください)" >&2; exit 2 ;;
esac
case "${MODE}" in
    histogram|hprof|both) ;;
    *) echo "[ERROR] MODE が不正です: '${MODE}' (histogram | hprof | both のいずれかを指定してください)" >&2; exit 2 ;;
esac
case "${RUN_GC}" in
    ""|--gc) ;;
    *) echo "[ERROR] 第5引数が不正です: '${RUN_GC}' (--gc または省略のみ可)" >&2; exit 2 ;;
esac

MIN_FREE_MB="${MIN_FREE_MB:-4096}"
TS="$(date -u +%Y%m%d_%H%M%S)"
HOST_SHORT="$(hostname | cut -c1-12)"
BASE="${TS}_${PHASE}_${HOST_SHORT}"

mkdir -p "${OUT_DIR}"

# JBoss EAP 8.1.9 の JVM PID を自動特定
find_jboss_pid() {
    local pid
    pid="$(jcmd | grep -E 'jboss-modules\.jar|org\.jboss\.as\.standalone|wildfly' | head -n 1 | awk '{print $1}' || true)"
    if [[ -z "${pid}" ]]; then
        pid="$(jcmd | grep -v 'jdk\.jcmd' | head -n 1 | awk '{print $1}' || true)"
    fi
    if [[ -z "${pid}" ]]; then
        echo "[ERROR] OpenJDK JVM PID が見つかりません。" >&2
        exit 2
    fi
    echo "${pid}"
}

PID="$(find_jboss_pid)"
echo "[INFO] Target JBoss EAP JVM PID: ${PID} | Phase: ${PHASE} | Mode: ${MODE}"

# GC やダンプを開始する前に検査する。値が確認できなければ安全側で中止。
check_heap_dump_space() {
    local flags heap_bytes disk free_bytes required_bytes minimum_bytes
    if [[ ! "$MIN_FREE_MB" =~ ^[1-9][0-9]{0,8}$ ]]; then
        echo "[ERROR] MIN_FREE_MB は 1 ～ 999999999 の整数 (MiB) を指定してください。" >&2
        return 3
    fi
    if ! flags="$(jcmd "$PID" VM.flags -all)" ||
       ! heap_bytes="$(awk '
           $2 == "MaxHeapSize" {
               seen++
               if (($3 == "=" || $3 == ":=") && $4 ~ /^[1-9][0-9]*$/ && length($4) <= 18) value=$4
           }
           END { if (seen != 1 || value == "") exit 1; print value }
       ' <<< "$flags")"; then
        echo "[ERROR] VM.flags -all から MaxHeapSize を確認できないためダンプを中止します。" >&2
        return 3
    fi

    # gzip が完了するまで同じファイルシステムに raw と gzip が共存する。
    # ヒープの 2 倍 + 256 MiB を目安にする (HPROF の各種オーバーヘッド・圧縮率は可変)。
    minimum_bytes=$(( MIN_FREE_MB * 1048576 ))
    required_bytes=$(( heap_bytes * 2 + 256 * 1048576 ))
    if (( required_bytes < minimum_bytes )); then
        required_bytes="$minimum_bytes"
    fi
    if ! disk="$(LC_ALL=C df -B1 --output=avail -- "$OUT_DIR")" ||
       ! free_bytes="$(awk 'NR == 2 && NF == 1 && $1 ~ /^[0-9]+$/ && length($1) <= 18 {value=$1}
                            END {if (NR != 2 || value == "") exit 1; print value}' <<< "$disk")"; then
        echo "[ERROR] 空き容量を確認できないためダンプを中止します: $OUT_DIR" >&2
        return 3
    fi
    echo "[INFO] $OUT_DIR 空き容量: $free_bytes bytes (必要量の目安: $required_bytes bytes)"
    if (( 10#$free_bytes < required_bytes )); then
        echo "[ERROR] 空き容量不足のため GC.heap_dump を中止します。" >&2
        return 3
    fi
}

if [[ "$MODE" == "hprof" || "$MODE" == "both" ]]; then
    check_heap_dump_space || exit $?
fi

if [[ "${RUN_GC}" == "--gc" ]]; then
    echo "[INFO] Full GC (jcmd GC.run) を実行中..."
    jcmd "${PID}" GC.run
    sleep 3
    jcmd "${PID}" GC.run
fi

if [[ "${MODE}" == "histogram" || "${MODE}" == "both" ]]; then
    HISTO_FILE="${OUT_DIR}/${BASE}_histogram.txt"
    echo "[INFO] GC.class_histogram 取得中 -> ${HISTO_FILE}"
    jcmd "${PID}" GC.class_histogram > "${HISTO_FILE}"
    echo "[INFO] ヒストグラム完了: $(wc -l < "${HISTO_FILE}") 行 ($(du -h "${HISTO_FILE}" | awk '{print $1}'))"
    if [[ -n "${S3_PREFIX}" ]]; then
        aws s3 cp "${HISTO_FILE}" "${S3_PREFIX%/}/${BASE}_histogram.txt" --only-show-errors
        echo "[INFO] S3 アップロード完了: ${S3_PREFIX%/}/${BASE}_histogram.txt"
    fi
fi

if [[ "${MODE}" == "hprof" || "${MODE}" == "both" ]]; then
    # GC・ヒストグラム取得を挟んだ場合はダンプ直前の状態も確認する。
    if [[ "$MODE" == "both" || "$RUN_GC" == "--gc" ]]; then
        check_heap_dump_space || exit $?
    fi

    HPROF_RAW="${OUT_DIR}/${BASE}.hprof"
    HPROF_GZ="${HPROF_RAW}.gz"
    echo "[INFO] GC.heap_dump 取得中 -> ${HPROF_RAW} (一時的に STW が発生します)"
    jcmd "${PID}" GC.heap_dump "${HPROF_RAW}"
    echo "[INFO] gzip -1 圧縮中..."
    gzip -1 -f "${HPROF_RAW}"
    echo "[INFO] HPROF 完了: $(du -h "${HPROF_GZ}" | awk '{print $1}')"

    if [[ -n "${S3_PREFIX}" ]]; then
        aws s3 cp "${HPROF_GZ}" "${S3_PREFIX%/}/${BASE}.hprof.gz" --only-show-errors
        echo "[INFO] S3 アップロード完了: ${S3_PREFIX%/}/${BASE}.hprof.gz"
        rm -f "${HPROF_GZ}"
        echo "[INFO] コンテナ内一時ファイルを削除しました。"
    fi
fi

echo "[DONE] 取得完了: ${BASE}"
