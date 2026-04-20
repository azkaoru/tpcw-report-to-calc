#!/usr/bin/env sh

set -eu

SCRIPT_DIR=$(CDPATH= cd -- "$(dirname -- "$0")" && pwd)
REPO_ROOT=$(CDPATH= cd -- "$SCRIPT_DIR/.." && pwd)
REF_DIR="$REPO_ROOT/_ref"

usage() {
  cat <<'EOF'
Usage:
  sh scripts/run_tpcw_report_to_calc.sh [tar.gz path ...] [exporter args...]

Examples:
  sh scripts/run_tpcw_report_to_calc.sh
  sh scripts/run_tpcw_report_to_calc.sh _ref/F5-NGINXv5.3.4_CL28000_20260417_4.tar.gz
  sh scripts/run_tpcw_report_to_calc.sh _ref/a.tar.gz _ref/b.tar.gz
  sh scripts/run_tpcw_report_to_calc.sh --default-section-limit 2
  sh scripts/run_tpcw_report_to_calc.sh _ref/F5-NGINXv5.3.4_CL28000_20260417_4.tar.gz --default-section-limit 2
EOF
}

find_tarballs() {
  find "$REF_DIR" -maxdepth 1 -type f -name '*.tar.gz' | sort
}

if [ "${1:-}" = "-h" ] || [ "${1:-}" = "--help" ]; then
  usage
  exit 0
fi

TMP_DIR=$(mktemp -d)
cleanup() {
  rm -rf "$TMP_DIR"
}
trap cleanup EXIT INT TERM

TARBALL_LIST="$TMP_DIR/tarballs.txt"
EXPORTER_ARGS="$TMP_DIR/exporter-args.txt"
: >"$TARBALL_LIST"
: >"$EXPORTER_ARGS"

while [ "$#" -gt 0 ]; do
  if [ -f "$1" ]; then
    case "$1" in
      *.tar.gz)
        printf '%s\n' "$1" >>"$TARBALL_LIST"
        shift
        continue
        ;;
    esac
  fi
  break
done

if [ ! -s "$TARBALL_LIST" ]; then
  find_tarballs >"$TARBALL_LIST"
fi

if [ ! -s "$TARBALL_LIST" ]; then
  echo "No tar.gz files were found under $REF_DIR"
  exit 0
fi

for arg in "$@"; do
  printf '%s\n' "$arg" >>"$EXPORTER_ARGS"
done

status=0

while IFS= read -r tarball; do
  if [ -z "$tarball" ]; then
    continue
  fi
  if [ ! -f "$tarball" ]; then
    echo "Tarball not found: $tarball" >&2
    status=1
    continue
  fi

  archive_name=$(basename "$tarball" .tar.gz)
  extract_dir="$REF_DIR/$archive_name"

  echo "Processing $tarball"
  mkdir -p "$extract_dir"
  tar -xzf "$tarball" -C "$extract_dir"

  ossc_dir=$(find "$extract_dir" -type d -name OSSC | sort | head -n 1)
  if [ -z "$ossc_dir" ]; then
    echo "Could not find an OSSC report directory under $extract_dir" >&2
    status=1
    continue
  fi

  set -- python3 -m tpcw_report_to_calc "$ossc_dir"
  while IFS= read -r exporter_arg; do
    [ -n "$exporter_arg" ] || continue
    set -- "$@" "$exporter_arg"
  done <"$EXPORTER_ARGS"

  if "$@"; then
    rm -f "$tarball"
    echo "Completed $tarball and removed it."
  else
    echo "Export failed for $tarball; keeping the tar.gz file." >&2
    status=1
  fi
done <"$TARBALL_LIST"

exit "$status"
