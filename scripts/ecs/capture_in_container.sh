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

MIN_FREE_MB="${MIN_FREE_MB:-2048}"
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
    FREE_MB="$(df -Pm "${OUT_DIR}" | tail -1 | awk '{print $4}')"
    echo "[INFO] ${OUT_DIR} 空き容量: ${FREE_MB} MB (必要下限: ${MIN_FREE_MB} MB)"
    if [[ "${FREE_MB}" -lt "${MIN_FREE_MB}" ]]; then
        echo "[ERROR] ディスク空き容量不足のため GC.heap_dump を中止します (${FREE_MB}MB < ${MIN_FREE_MB}MB)。" >&2
        exit 3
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
