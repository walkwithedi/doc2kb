#!/bin/bash
# doc2kb.sh - turn Office, PDF and mail files into a Markdown knowledge base
#
# Two ways to run it:
#   1) without arguments -> the browser interface (doc2kb_web.py: folder batch, chosen files,
#      incremental tasks, duplicate clean-up)
#      ./doc2kb.sh
#   2) with arguments    -> incremental command-line mode, no desktop needed, fit for crontab
#      ./doc2kb.sh -s SOURCE -o OUTPUT -d 7      # first run, sets the watermark
#      ./doc2kb.sh -s SOURCE -o OUTPUT           # later runs carry on from there
#      ./doc2kb.sh -h                            # every option
#
# The incremental mode is doc2kb_inc.py (Python, the same on Linux and Windows); this script only
# starts it, with every argument passed on unchanged, so options, messages, output and exit codes
# are those of doc2kb_inc.py. --upgrade and --rollback are passed on to doc2kb_web.py by it.
#
# Needs: python3 with doc2kb_core.py and doc2kb_inc.py in the same folder; the browser interface
#        also needs doc2kb_web.py, doc2kb.html and a web browser. Run it with bash, not sh.
#
# Language: messages and output labels are Chinese when DOC2KB_LANG=zh or the locale
# (LC_ALL, LC_MESSAGES, LANG) starts with zh, English otherwise. DOC2KB_LANG=en forces English.
#
# Exit codes: 0 done (also when nothing was new)  1 option or environment error
#             2 processing failed  3 first run without a time range (no watermark yet)

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"

# ---------------- language ----------------
UI_LANG="${DOC2KB_LANG:-}"
if [ "$UI_LANG" != "zh" ] && [ "$UI_LANG" != "en" ]; then
    case "${LC_ALL:-${LC_MESSAGES:-${LANG:-}}}" in
        zh*) UI_LANG=zh ;;
        *)   UI_LANG=en ;;
    esac
fi
export DOC2KB_LANG="$UI_LANG"

# t ENGLISH CHINESE: the text in the interface language
t() { if [ "$UI_LANG" = "zh" ]; then printf '%s' "$2"; else printf '%s' "$1"; fi; }

# ================ incremental mode (with arguments) ================
if [ $# -gt 0 ]; then
    INC="$SCRIPT_DIR/doc2kb_inc.py"
    if ! command -v python3 >/dev/null 2>&1 || [ ! -f "$INC" ]; then
        t "python3 or $INC not found; install python3 or unpack the whole doc2kb folder again." \
          "未找到 python3 或 $INC，请安装 python3 或重新解压完整的 doc2kb 目录。" >&2; echo >&2
        exit 1
    fi
    exec python3 "$INC" "$@"
fi

# ================ browser interface (no arguments) ================
WEB="$SCRIPT_DIR/doc2kb_web.py"
if ! command -v python3 >/dev/null 2>&1 || [ ! -f "$WEB" ]; then
    MSG="$(t "python3 or $WEB not found; install python3 or unpack the whole doc2kb folder again." \
             "未找到 python3 或 $WEB，请安装 python3 或重新解压完整的 doc2kb 目录。")"
    echo "$MSG" >&2
    # started without a terminal: show the message on the desktop when possible
    if [ ! -t 2 ]; then
        zenity --error --no-markup --text="$MSG" 2>/dev/null || notify-send "$MSG" 2>/dev/null
    fi
    exit 1
fi
exec python3 "$WEB" --lang "$UI_LANG"
