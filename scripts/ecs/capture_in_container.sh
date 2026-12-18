#!/bin/sh
# =============================================================================
# capture_in_container.sh
# OpenJDK 21 + JBoss EAP 8.1.9 (AWS ECS コンテナ内部実行用) ダンプ取得ヘルパー
# (POSIX /bin/sh 互換: bash 非搭載の最小コンテナでも動作)
#
# 使用例 (ecs exec でコンテナ内シェルに入った後):
#   ./capture_in_container.sh before both /tmp/heapdump s3://my-bucket/perf-run-01
#   ./capture_in_container.sh during histogram /tmp/heapdump
#   ./capture_in_container.sh after both /tmp/heapdump s3://my-bucket/perf-run-01 --gc
# =============================================================================
set -eu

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
if [ -n "${S3_PREFIX}" ]; then
    case "${S3_PREFIX}" in
        s3://?*) ;;
        *) echo "[ERROR] S3_PREFIX は s3://bucket[/prefix] 形式で指定してください: '${S3_PREFIX}'" >&2; exit 2 ;;
    esac
fi

# 必須コマンドの存在確認 (ダンプや STW 発生前に失敗させる)
if ! command -v jcmd >/dev/null 2>&1; then
    echo "[ERROR] jcmd コマンドが見つかりません (JDK ツールが導入されているか確認してください)。" >&2
    exit 2
fi
if [ "${MODE}" = "hprof" ] || [ "${MODE}" = "both" ]; then
    if ! command -v gzip >/dev/null 2>&1; then
        echo "[ERROR] gzip コマンドが見つかりません。" >&2
        exit 2
    fi
fi
if [ -n "${S3_PREFIX}" ]; then
    if ! command -v aws >/dev/null 2>&1; then
        echo "[ERROR] S3_PREFIX が指定されていますが aws CLI が見つかりません。" >&2
        exit 2
    fi
fi

MIN_FREE_MB="${MIN_FREE_MB:-4096}"
TS="$(date -u +%Y%m%d_%H%M%S)"
HOST_SHORT="$(uname -n | cut -c1-12)"
mkdir -p "${OUT_DIR}"

# Reserve a private workspace on the same filesystem. A concurrent capture or
# retry in the same second must not overwrite (or clean up) an earlier result.
WORK_DIR=$(mktemp -d "${OUT_DIR%/}/.heap-capture.XXXXXXXX")
SUFFIX=${WORK_DIR##*.}
BASE="${TS}_${PHASE}_${HOST_SHORT}_${SUFFIX}"
cleanup() { rm -rf -- "${WORK_DIR}"; }
trap cleanup 0
trap 'exit 129' HUP
trap 'exit 130' INT
trap 'exit 143' TERM

# JBoss EAP 8.1.9 の JVM PID を厳密に一意特定
find_jboss_pid() {
    processes="$(jcmd)"
    matches="$(printf '%s\n' "${processes}" | awk '$1 ~ /^[0-9]+$/ && $0 !~ /jdk\.jcmd/ && $0 ~ /jboss-modules\.jar|org\.jboss\.as\.standalone|wildfly/ { print $1 }')"
    if [ -z "${matches}" ]; then
        matches="$(printf '%s\n' "${processes}" | awk '$1 ~ /^[0-9]+$/ && $0 !~ /jdk\.jcmd/ { print $1 }')"
    fi
    case "${matches}" in
        ''|*[!0-9]*)
            echo "[ERROR] OpenJDK JVM PID を一意に特定できませんでした。" >&2
            exit 2
            ;;
    esac
    printf '%s\n' "${matches}"
}

PID="$(find_jboss_pid)"
echo "[INFO] Target JBoss EAP JVM PID: ${PID} | Phase: ${PHASE} | Mode: ${MODE}"

# GC やダンプを開始する前に検査する。値が確認できなければ安全側で中止。
check_heap_dump_space() {
    case "${MIN_FREE_MB}" in
        ''|0*|*[!0-9]*)
            echo "[ERROR] MIN_FREE_MB は 1 ～ 999999999 の整数 (MiB) を指定してください。" >&2
            return 3
            ;;
    esac
    if [ "${#MIN_FREE_MB}" -gt 9 ]; then
        echo "[ERROR] MIN_FREE_MB は 1 ～ 999999999 の整数 (MiB) を指定してください。" >&2
        return 3
    fi

    if ! flags="$(jcmd "${PID}" VM.flags -all)" ||
       ! heap_bytes="$(printf '%s\n' "${flags}" | awk '
           $2 == "MaxHeapSize" {
               seen++
               if (($3 == "=" || $3 == ":=") && $4 ~ /^[1-9][0-9]*$/ && length($4) <= 18) value=$4
           }
           END { if (seen != 1 || value == "") exit 1; print value }
       ')"; then
        echo "[ERROR] VM.flags -all から MaxHeapSize を確認できないためダンプを中止します。" >&2
        return 3
    fi

    # gzip が完了するまで同じファイルシステムに raw と gzip が共存する。
    # ヒープの 2 倍 + 256 MiB を目安にする (HPROF の各種オーバーヘッド・圧縮率は可変)。
    minimum_bytes=$(( MIN_FREE_MB * 1048576 ))
    required_bytes=$(( heap_bytes * 2 + 256 * 1048576 ))
    if [ "${required_bytes}" -lt "${minimum_bytes}" ]; then
        required_bytes="${minimum_bytes}"
    fi

    # POSIX 準拠 df -P -k (GNU coreutils / BusyBox / Alpine いずれでも動作)
    if ! disk="$(LC_ALL=C df -P -k -- "${OUT_DIR}")" ||
       ! free_kb="$(printf '%s\n' "${disk}" | awk '
           NR == 2 && NF >= 6 && $4 ~ /^[0-9]+$/ && length($4) <= 15 { value=$4 }
           END { if (NR != 2 || value == "") exit 1; print value }
       ')"; then
        echo "[ERROR] 空き容量を確認できないためダンプを中止します: ${OUT_DIR}" >&2
        return 3
    fi
    free_bytes=$(( free_kb * 1024 ))
    echo "[INFO] ${OUT_DIR} 空き容量: ${free_bytes} bytes (必要量の目安: ${required_bytes} bytes)"
    if [ "${free_bytes}" -lt "${required_bytes}" ]; then
        echo "[ERROR] 空き容量不足のため GC.heap_dump を中止します。" >&2
        return 3
    fi
}

if [ "${MODE}" = "hprof" ] || [ "${MODE}" = "both" ]; then
    check_heap_dump_space || exit $?
fi

if [ "${RUN_GC}" = "--gc" ]; then
    echo "[INFO] Full GC (jcmd GC.run) を実行中..."
    jcmd "${PID}" GC.run
    sleep 3
    jcmd "${PID}" GC.run
fi

if [ "${MODE}" = "histogram" ] || [ "${MODE}" = "both" ]; then
    HISTO_FILE="${OUT_DIR}/${BASE}_histogram.txt"
    echo "[INFO] GC.class_histogram 取得中 -> ${HISTO_FILE}"
    HISTO_TMP="${WORK_DIR}/capture_histogram.txt"
    if ! jcmd "${PID}" GC.class_histogram > "${HISTO_TMP}" ||
       ! LC_ALL=C awk '
           /^[[:space:]]*num[[:space:]]+#instances[[:space:]]+#bytes/ { headers++ }
           /^[[:space:]]*[0-9]+:[[:space:]]+[0-9]+[[:space:]]+[0-9]+/ { rows++ }
           /^[[:space:]]*Total[[:space:]]+[0-9]+[[:space:]]+[0-9]+[[:space:]]*$/ { totals++ }
           END { exit !(headers == 1 && rows > 0 && totals == 1) }
       ' "${HISTO_TMP}"; then
        echo "[ERROR] GC.class_histogram の出力を確認できません。不完全なファイルは公開しません。" >&2
        exit 1
    fi
    mv -- "${HISTO_TMP}" "${HISTO_FILE}"
    echo "[INFO] ヒストグラム完了: $(wc -l < "${HISTO_FILE}") 行 ($(du -h "${HISTO_FILE}" | awk '{print $1}'))"
    if [ -n "${S3_PREFIX}" ]; then
        aws s3 cp "${HISTO_FILE}" "${S3_PREFIX%/}/${BASE}_histogram.txt" --only-show-errors
        echo "[INFO] S3 アップロード完了: ${S3_PREFIX%/}/${BASE}_histogram.txt"
    fi
fi

if [ "${MODE}" = "hprof" ] || [ "${MODE}" = "both" ]; then
    # GC・ヒストグラム取得を挟んだ場合はダンプ直前の状態も確認する。
    if [ "${MODE}" = "both" ] || [ "${RUN_GC}" = "--gc" ]; then
        check_heap_dump_space || exit $?
    fi

    HPROF_RAW="${WORK_DIR}/capture.hprof"
    HPROF_GZ="${OUT_DIR}/${BASE}.hprof.gz"
    echo "[INFO] GC.heap_dump 取得中 -> ${HPROF_RAW} (一時的に STW が発生します)"
    # jcmd は「Unable to create ...」や「Dump file is incomplete: No space left on device」
    # (書き込み途中のディスク枯渇) でも終了コード 0 を返す。後者は途中までの .hprof が
    # 残るため、ファイルの有無だけでは判定できない。jcmd 自身の完了行も必須にする。
    if ! DUMP_LOG="$(jcmd "${PID}" GC.heap_dump "${HPROF_RAW}" 2>&1)"; then
        printf '%s\n' "${DUMP_LOG}" >&2
        echo "[ERROR] GC.heap_dump の実行に失敗しました。" >&2
        exit 1
    fi
    printf '%s\n' "${DUMP_LOG}"
    case "${DUMP_LOG}" in
        *"Dump file is incomplete"*|*"Unable to create"*)
            echo "[ERROR] GC.heap_dump が不完全または失敗と報告しました。不完全なダンプは公開しません。" >&2
            exit 1
            ;;
        *"Heap dump file created"*) ;;
        *)
            echo "[ERROR] GC.heap_dump の完了メッセージ (Heap dump file created) を確認できません。不完全なダンプは公開しません。" >&2
            exit 1
            ;;
    esac
    if [ ! -s "${HPROF_RAW}" ]; then
        echo "[ERROR] GC.heap_dump が有効な出力ファイルを作成しませんでした。" >&2
        exit 1
    fi
    echo "[INFO] gzip -1 圧縮中..."
    gzip -1 "${HPROF_RAW}"
    mv -- "${HPROF_RAW}.gz" "${HPROF_GZ}"
    echo "[INFO] HPROF 完了: $(du -h "${HPROF_GZ}" | awk '{print $1}')"

    if [ -n "${S3_PREFIX}" ]; then
        aws s3 cp "${HPROF_GZ}" "${S3_PREFIX%/}/${BASE}.hprof.gz" --only-show-errors
        echo "[INFO] S3 アップロード完了: ${S3_PREFIX%/}/${BASE}.hprof.gz"
        rm -f "${HPROF_GZ}"
        echo "[INFO] コンテナ内一時ファイルを削除しました。"
    fi
fi

echo "[DONE] 取得完了: ${BASE}"
