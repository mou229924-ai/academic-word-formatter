#!/usr/bin/env bash
# Cross-platform runner for academic-word-formatter (Windows Git Bash + macOS + Linux).
# Compatible with macOS default bash 3.2+ and Git Bash (MSYS2/MinGW).
#
# Subcommands:
#   word_ops.sh inspect  <input.docx> [inspect_docx.py args...]
#   word_ops.sh verify   <original.docx> <formatted.docx> [verify_docx.py args...]
#   word_ops.sh run-docx <script.py> [script args...]
#   word_ops.sh word     --action <Action> --input <path> [--output <path>] [--template <path>] [--pdf <path>] [--in-place]

set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"

UNAME_S="$(uname -s 2>/dev/null || echo unknown)"
case "$UNAME_S" in
  MINGW*|MSYS*|CYGWIN*) PLATFORM="windows-gitbash" ;;
  Darwin*)              PLATFORM="macos" ;;
  *)                    PLATFORM="linux" ;;
esac

is_windowsapps_stub() {
  case "$1" in
    *"/WindowsApps/"*|*"\\WindowsApps\\"*) return 0 ;;
    *) return 1 ;;
  esac
}

run_python_stdlib() {
  if command -v uv >/dev/null 2>&1; then
    uv run --no-project python "$@"
    return $?
  fi
  for cand in python3 python; do
    if command -v "$cand" >/dev/null 2>&1; then
      local p
      p="$(command -v "$cand")"
      if ! is_windowsapps_stub "$p"; then
        "$p" "$@"
        return $?
      fi
    fi
  done
  echo "ERROR: No working Python runtime found (install uv or a non-WindowsApps Python 3.10+)." >&2
  return 1
}

run_python_docx() {
  # Tier 1: offline uv cache (zero network delay when cached)
  if command -v uv >/dev/null 2>&1; then
    if uv run --no-project --offline --with python-docx python -c "import docx" >/dev/null 2>&1; then
      uv run --no-project --offline --with python-docx python "$@"
      return $?
    fi
  fi
  # Tier 2: local non-WindowsApps Python already having python-docx (works offline even when uv is installed!)
  for cand in python3 python; do
    if command -v "$cand" >/dev/null 2>&1; then
      local p
      p="$(command -v "$cand")"
      if ! is_windowsapps_stub "$p" && "$p" -c "import docx" >/dev/null 2>&1; then
        "$p" "$@"
        return $?
      fi
    fi
  done
  # Tier 3: online uv fallback when neither offline uv nor local Python has python-docx
  if command -v uv >/dev/null 2>&1; then
    uv run --no-project --with python-docx python "$@"
    return $?
  fi
  echo "ERROR: python-docx is unavailable offline/locally. Install uv/python-docx or use Word native path." >&2
  return 1
}

to_native_path() {
  local raw="$1"
  if [ -z "$raw" ]; then
    printf '%s' ""
    return 0
  fi
  if [ "$PLATFORM" = "windows-gitbash" ]; then
    cygpath -w -a "$raw"
  else
    run_python_stdlib -c "import os, sys; print(os.path.abspath(sys.argv[1]))" "$raw"
  fi
}

usage() {
  cat <<'EOF'
Usage:
  word_ops.sh inspect  <input.docx> [extra inspect_docx.py flags]
  word_ops.sh verify   <original.docx> <formatted.docx> [extra verify_docx.py flags]
  word_ops.sh run-docx <script.py> [script args...]
  word_ops.sh word     --action <UpdateFields|ExportPdf|UpdateAndExportPdf|CopyTemplateStyles|ConvertToTransitional> \
                       --input <path> [--output <path>] [--template <path>] [--pdf <path>] [--in-place]
EOF
}

if [ $# -lt 1 ]; then
  usage >&2
  exit 1
fi

SUBCMD="$1"
shift

case "$SUBCMD" in
  inspect)
    if [ $# -lt 1 ]; then
      echo "ERROR: inspect requires <input.docx>" >&2
      exit 1
    fi
    INPUT_NATIVE="$(to_native_path "$1")"
    shift
    INSPECT_SCRIPT="$(to_native_path "$SCRIPT_DIR/inspect_docx.py")"
    run_python_stdlib "$INSPECT_SCRIPT" "$INPUT_NATIVE" "$@"
    ;;

  verify)
    if [ $# -lt 2 ]; then
      echo "ERROR: verify requires <original.docx> <formatted.docx>" >&2
      exit 1
    fi
    ORIG_NATIVE="$(to_native_path "$1")"
    FMT_NATIVE="$(to_native_path "$2")"
    shift 2
    VERIFY_SCRIPT="$(to_native_path "$SCRIPT_DIR/verify_docx.py")"
    run_python_stdlib "$VERIFY_SCRIPT" "$ORIG_NATIVE" "$FMT_NATIVE" "$@"
    ;;

  run-docx)
    if [ $# -lt 1 ]; then
      echo "ERROR: run-docx requires <script.py>" >&2
      exit 1
    fi
    USER_SCRIPT="$(to_native_path "$1")"
    shift
    run_python_docx "$USER_SCRIPT" "$@"
    ;;

  word)
    ACTION="UpdateFields"
    INPUT_PATH=""
    OUTPUT_PATH=""
    TEMPLATE_PATH=""
    PDF_PATH=""
    IN_PLACE="false"

    while [ $# -gt 0 ]; do
      case "$1" in
        --action)   ACTION="${2:-}"; shift 2 ;;
        --input)    INPUT_PATH="${2:-}"; shift 2 ;;
        --output)   OUTPUT_PATH="${2:-}"; shift 2 ;;
        --template) TEMPLATE_PATH="${2:-}"; shift 2 ;;
        --pdf)      PDF_PATH="${2:-}"; shift 2 ;;
        --in-place) IN_PLACE="true"; shift 1 ;;
        -h|--help)  usage; exit 0 ;;
        *)
          echo "ERROR: Unknown argument for word: $1" >&2
          exit 1
          ;;
      esac
    done

    if [ -z "$INPUT_PATH" ]; then
      echo "ERROR: --input is required for word subcommand." >&2
      exit 1
    fi

    if [ "$PLATFORM" = "windows-gitbash" ]; then
      IN_WIN="$(to_native_path "$INPUT_PATH")"
      OUT_WIN="$(to_native_path "$OUTPUT_PATH")"
      TPL_WIN="$(to_native_path "$TEMPLATE_PATH")"
      PDF_WIN="$(to_native_path "$PDF_PATH")"
      PS_SCRIPT_WIN="$(to_native_path "$SCRIPT_DIR/word_com_ops.ps1")"

      # Pass parameters via UTF-8 JSON file with ASCII filename to avoid Git Bash -> PowerShell 5.1 Chinese mojibake
      PARAMS_JSON_WIN="$(run_python_stdlib -c '
import json, sys, tempfile
in_p, act, out_p, tpl_p, pdf_p, in_place = sys.argv[1:7]
payload = {
    "InputPath": in_p,
    "Action": act,
    "OutputPath": out_p,
    "TemplatePath": tpl_p,
    "PdfPath": pdf_p,
    "InPlace": (in_place == "true"),
}
f = tempfile.NamedTemporaryFile(mode="w", encoding="utf-8", prefix="wcom_", suffix=".json", delete=False)
json.dump(payload, f, ensure_ascii=False)
f.close()
print(f.name)
' "$IN_WIN" "$ACTION" "$OUT_WIN" "$TPL_WIN" "$PDF_WIN" "$IN_PLACE")"

      PARAMS_JSON_POSIX="$(cygpath -u "$PARAMS_JSON_WIN")"
      trap 'rm -f "$PARAMS_JSON_POSIX"' EXIT

      MSYS_NO_PATHCONV=1 powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$PS_SCRIPT_WIN" -ParamsJsonPath "$PARAMS_JSON_WIN"
      exit $?

    elif [ "$PLATFORM" = "macos" ]; then
      if [ ! -d "/Applications/Microsoft Word.app" ]; then
        echo "ERROR: Microsoft Word for Mac (/Applications/Microsoft Word.app) not found. Open the .docx in Word manually and press Cmd+A then F9." >&2
        exit 1
      fi
      if [ "$ACTION" = "CopyTemplateStyles" ]; then
        echo "ERROR: CopyTemplateStyles via AppleScript is not automated on macOS; attach the template in Microsoft Word for Mac (Tools -> Templates and Add-ins) or apply styles via python-docx." >&2
        exit 1
      fi

      # Phase 1: Pure validation & canonical path resolution (NO writes before all checks pass)
      PLAN_JSON="$(run_python_stdlib -c '
import json, os, sys
in_p, act, out_p, pdf_p, in_place_s = sys.argv[1:6]
in_place = (in_place_s == "true")
valid_actions = {"UpdateFields", "ExportPdf", "UpdateAndExportPdf", "ConvertToTransitional"}
if act not in valid_actions:
    sys.exit(f"Invalid macOS Action: {act}")
if in_p.endswith("/") or os.path.isdir(in_p) or not os.path.isfile(in_p):
    sys.exit(f"Input path does not exist or is not a file: {in_p}")
res_in = os.path.realpath(in_p)
ext_in = os.path.splitext(res_in)[1].lower()
if ext_in not in (".docx", ".doc", ".docm"):
    sys.exit(f"Unsupported Word file extension: {ext_in}")
mutates = act in ("UpdateFields", "UpdateAndExportPdf", "ConvertToTransitional")
exports_pdf = act in ("ExportPdf", "UpdateAndExportPdf")
if not mutates:
    if in_place:
        sys.exit(f"--in-place is not valid for {act}")
    if out_p:
        sys.exit(f"--output is not valid for {act}")

def canon_path(p):
    ap = os.path.abspath(p)
    parent = os.path.dirname(ap)
    base = os.path.basename(ap)
    if os.path.exists(parent):
        parent = os.path.realpath(parent)
    return os.path.join(parent, base)

work_path = res_in
need_def_doc = False
def_doc_suf = ""
def_doc_ext = ""
if mutates:
    if in_place:
        if act == "ConvertToTransitional":
            sys.exit("Do not use --in-place with ConvertToTransitional")
        if out_p:
            sys.exit("Do not combine --in-place with --output")
        work_path = res_in
    else:
        if not out_p:
            need_def_doc = True
            def_doc_suf = "transitional" if act == "ConvertToTransitional" else "updated"
            def_doc_ext = ".docx" if act == "ConvertToTransitional" else ext_in
        else:
            if out_p.endswith("/") or os.path.isdir(out_p):
                sys.exit(f"OutputPath points to a directory, not a file: {out_p}")
            work_path = canon_path(out_p)
            oext = os.path.splitext(work_path)[1].lower()
            if act == "ConvertToTransitional":
                if oext != ".docx":
                    sys.exit(f"OutputPath for ConvertToTransitional must end with .docx: {work_path}")
            elif oext != ext_in:
                sys.exit(f"OutputPath extension {oext!r} does not match InputPath extension {ext_in!r} for {act}")
            if os.path.normcase(work_path) == os.path.normcase(res_in):
                sys.exit("OutputPath matches InputPath; pass --in-place explicitly.")

res_pdf = ""
need_def_pdf = False
if exports_pdf:
    if not pdf_p:
        need_def_pdf = True
    else:
        if pdf_p.endswith("/") or os.path.isdir(pdf_p):
            sys.exit(f"PdfPath points to a directory, not a file: {pdf_p}")
        res_pdf = canon_path(pdf_p)
        if os.path.splitext(res_pdf)[1].lower() != ".pdf":
            sys.exit(f"PdfPath must end with .pdf: {res_pdf}")
        if os.path.normcase(res_pdf) == os.path.normcase(res_in) or (not need_def_doc and os.path.normcase(res_pdf) == os.path.normcase(work_path)):
            sys.exit("Refusing to overwrite Word file with PdfPath.")
elif pdf_p:
    sys.exit("--pdf is only valid for ExportPdf or UpdateAndExportPdf")

print(json.dumps({
    "input": res_in,
    "work": work_path,
    "pdf": res_pdf,
    "mutates": mutates,
    "exports_pdf": exports_pdf,
    "in_place": in_place,
    "need_def_doc": need_def_doc,
    "def_doc_suf": def_doc_suf,
    "def_doc_ext": def_doc_ext,
    "need_def_pdf": need_def_pdf,
}))
' "$INPUT_PATH" "$ACTION" "$OUTPUT_PATH" "$PDF_PATH" "$IN_PLACE")"

      RES_IN="$(run_python_stdlib -c 'import json,sys; print(json.loads(sys.argv[1])["input"])' "$PLAN_JSON")"
      WORK_PATH="$(run_python_stdlib -c 'import json,sys; print(json.loads(sys.argv[1])["work"])' "$PLAN_JSON")"
      RES_PDF="$(run_python_stdlib -c 'import json,sys; print(json.loads(sys.argv[1])["pdf"])' "$PLAN_JSON")"
      MUTATES="$(run_python_stdlib -c 'import json,sys; print("true" if json.loads(sys.argv[1])["mutates"] else "false")' "$PLAN_JSON")"
      EXPORTS_PDF="$(run_python_stdlib -c 'import json,sys; print("true" if json.loads(sys.argv[1])["exports_pdf"] else "false")' "$PLAN_JSON")"
      NEED_DEF_DOC="$(run_python_stdlib -c 'import json,sys; print("true" if json.loads(sys.argv[1])["need_def_doc"] else "false")' "$PLAN_JSON")"
      DEF_DOC_SUF="$(run_python_stdlib -c 'import json,sys; print(json.loads(sys.argv[1])["def_doc_suf"])' "$PLAN_JSON")"
      DEF_DOC_EXT="$(run_python_stdlib -c 'import json,sys; print(json.loads(sys.argv[1])["def_doc_ext"])' "$PLAN_JSON")"
      NEED_DEF_PDF="$(run_python_stdlib -c 'import json,sys; print("true" if json.loads(sys.argv[1])["need_def_pdf"] else "false")' "$PLAN_JSON")"

      BACKUP_DOC=""
      STAGE_PDF=""
      RESERVED_DOC="false"
      RESERVED_PDF="false"
      BACKUP_TAKEN="false"
      WORK_PLACED="false"
      COMMITTED="false"

      cleanup_mac() {
        if [ "$COMMITTED" != "true" ]; then
          if [ "$BACKUP_TAKEN" = "true" ] && [ -n "$BACKUP_DOC" ] && [ -f "$BACKUP_DOC" ]; then
            rm -f "$WORK_PATH" 2>/dev/null || true
            if ! mv -f "$BACKUP_DOC" "$WORK_PATH"; then
              echo "CRITICAL ROLLBACK ERROR: Failed to restore original file '$WORK_PATH' from backup '$BACKUP_DOC'. Your previous file is preserved at '$BACKUP_DOC' and must be restored manually." >&2
            fi
          elif { [ "$WORK_PLACED" = "true" ] || [ "$RESERVED_DOC" = "true" ]; } && [ "$MUTATES" = "true" ] && [ "$IN_PLACE" != "true" ]; then
            rm -f "$WORK_PATH" 2>/dev/null || true
          fi
          if [ "$RESERVED_PDF" = "true" ] && [ -n "$RES_PDF" ]; then
            rm -f "$RES_PDF" 2>/dev/null || true
          fi
          if [ -n "$STAGE_PDF" ] && [ -f "$STAGE_PDF" ]; then
            rm -f "$STAGE_PDF" 2>/dev/null || true
          fi
        fi
      }
      trap cleanup_mac EXIT

      # Atomically reserve default DOCX / PDF paths with O_CREAT|O_EXCL (_v2/_v3 avoidance)
      if [ "$NEED_DEF_DOC" = "true" ]; then
        WORK_PATH="$(run_python_stdlib -c '
import errno, os, sys
res_in, suf, fext = sys.argv[1:4]
stem = os.path.splitext(res_in)[0]
for n in range(1, 10001):
    cand = f"{stem}_{suf}{fext}" if n == 1 else f"{stem}_{suf}_v{n}{fext}"
    if os.path.exists(cand):
        continue
    try:
        fd = os.open(cand, os.O_CREAT | os.O_EXCL | os.O_WRONLY, 0o644)
        os.close(fd)
        print(cand)
        sys.exit(0)
    except OSError as exc:
        if exc.errno == errno.EEXIST:
            continue
        raise
sys.exit("Failed to reserve unique default DOCX output path")
' "$RES_IN" "$DEF_DOC_SUF" "$DEF_DOC_EXT")"
        RESERVED_DOC="true"
      fi

      if [ "$EXPORTS_PDF" = "true" ]; then
        if [ "$NEED_DEF_PDF" = "true" ]; then
          PDF_BASE="$RES_IN"
          if [ "$MUTATES" = "true" ]; then
            PDF_BASE="$WORK_PATH"
          fi
          RES_PDF="$(run_python_stdlib -c '
import errno, os, sys
base = sys.argv[1]
stem = os.path.splitext(base)[0]
for n in range(1, 10001):
    cand = f"{stem}.pdf" if n == 1 else f"{stem}_v{n}.pdf"
    if os.path.exists(cand):
        continue
    try:
        fd = os.open(cand, os.O_CREAT | os.O_EXCL | os.O_WRONLY, 0o644)
        os.close(fd)
        print(cand)
        sys.exit(0)
    except OSError as exc:
        if exc.errno == errno.EEXIST:
            continue
        raise
sys.exit("Failed to reserve unique default PDF output path")
' "$PDF_BASE")"
          RESERVED_PDF="true"
        else
          mkdir -p "$(dirname "$RES_PDF")"
        fi
        STAGE_PDF="$(dirname "$RES_PDF")/.$(basename "$RES_PDF").tmp_$$.pdf"
      fi

      if [ "$MUTATES" = "true" ] && [ "$IN_PLACE" != "true" ]; then
        if [ "$RESERVED_DOC" != "true" ]; then
          mkdir -p "$(dirname "$WORK_PATH")"
          if [ -f "$WORK_PATH" ]; then
            BACKUP_DOC="$(dirname "$WORK_PATH")/.$(basename "$WORK_PATH").bak_$$"
            mv -f "$WORK_PATH" "$BACKUP_DOC"
            BACKUP_TAKEN="true"
          fi
        fi
        if [ "$ACTION" != "ConvertToTransitional" ]; then
          cp -f "$RES_IN" "$WORK_PATH"
        fi
        WORK_PLACED="true"
      elif [ "$IN_PLACE" = "true" ] && [ "$EXPORTS_PDF" = "true" ]; then
        BACKUP_DOC="$(dirname "$WORK_PATH")/.$(basename "$WORK_PATH").bak_$$"
        cp -f "$WORK_PATH" "$BACKUP_DOC"
        BACKUP_TAKEN="true"
        WORK_PLACED="true"
      fi

      osascript "$SCRIPT_DIR/word_mac_ops.applescript" "$ACTION" "$RES_IN" "$WORK_PATH" "$STAGE_PDF"

      if [ "$EXPORTS_PDF" = "true" ]; then
        mv -f "$STAGE_PDF" "$RES_PDF"
      fi

      COMMITTED="true"
      if [ -n "$BACKUP_DOC" ] && [ -f "$BACKUP_DOC" ]; then
        rm -f "$BACKUP_DOC"
      fi

      run_python_stdlib -c '
import json, sys
act, inp, outp, pdfp, mut, epdf = sys.argv[1:7]
print(json.dumps({
    "status": "ok",
    "platform": "macos",
    "action": act,
    "input": inp,
    "output_docx": outp if mut == "true" else None,
    "output_pdf": pdfp if epdf == "true" else None,
    "platform_note": "macOS Word AppleScript cannot return Windows Fields.Update() error indices; verify cross-references with verify_docx.py and inspect in Word.",
}, ensure_ascii=False, indent=2))
' "$ACTION" "$RES_IN" "$WORK_PATH" "$RES_PDF" "$MUTATES" "$EXPORTS_PDF"
      exit 0
    else
      echo "ERROR: Native Microsoft Word automation is only available on Windows (PowerShell/Git Bash) and macOS." >&2
      exit 1
    fi
    ;;

  -h|--help)
    usage
    exit 0
    ;;

  *)
    echo "ERROR: Unknown subcommand '$SUBCMD'." >&2
    usage >&2
    exit 1
    ;;
esac
