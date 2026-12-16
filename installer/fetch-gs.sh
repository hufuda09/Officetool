#!/usr/bin/env bash
# Downloads Ghostscript (AGPL, Artifex) + the VC++ runtime it needs into build/gs.
# Used by Hufuda Printer to turn PostScript print jobs into vector PDFs.
set -euo pipefail
GS_TAG=gs10051; GS_EXE=gs10051w64.exe
VC_WHL=msvc_runtime-14.51.36231-cp312-cp312-win_amd64.whl
root="$(cd "$(dirname "$0")/.." && pwd)"; out="$root/build/gs"; tmp="$(mktemp -d)"
mkdir -p "$out"
curl -fsSL -o "$tmp/gs.exe" "https://github.com/ArtifexSoftware/ghostpdl-downloads/releases/download/$GS_TAG/$GS_EXE"
7z e -y -o"$out" "$tmp/gs.exe" bin/gsdll64.dll bin/gswin64c.exe >/dev/null
pip download msvc-runtime==14.51.36231 --only-binary=:all: --platform win_amd64 --python-version 3.12 --no-deps -d "$tmp" -q
unzip -o -q -j "$tmp/$VC_WHL" 'msvc_runtime-14.51.36231.data/data/Scripts/msvcp140.dll' \
  'msvc_runtime-14.51.36231.data/data/Scripts/vcruntime140.dll' 'msvc_runtime-14.51.36231.data/data/Scripts/vcruntime140_1.dll' -d "$out"
cp "$root/installer/gs-NOTICE.txt" "$out/NOTICE.txt"
rm -rf "$tmp"
ls -la "$out"
