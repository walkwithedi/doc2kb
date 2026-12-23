#!/usr/bin/env bash
# The release files in dist/: doc2kb-<tag>.zip, and doc2kb-<tag>-windows.zip with Python and poppler.
# Arguments: tag. The tool only: converter, entry scripts, browser interface, dedup tool, docs and licence.
set -euo pipefail
tag="$1"
cd "$(dirname "$0")/.."
mkdir -p dist
git archive --format=zip --prefix=doc2kb/ -o "dist/doc2kb-${tag}.zip" HEAD \
  doc2kb_core.py doc2kb_inc.py doc2kb.sh doc2kb_dedup.py doc2kb_web.py doc2kb.html 文档转知识库.desktop 文档转知识库.pyw 文档转知识库.bat \
  tool_upgrade.py upgrade-keep.txt TOOL_UPGRADE_VERSION SPEC.md README.md README.zh-CN.md LICENSE CHANGELOG.md VERSION
python3 scripts/windows_bundle.py "dist/doc2kb-${tag}.zip" "dist/doc2kb-${tag}-windows.zip"
