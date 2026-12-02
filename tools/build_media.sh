#!/bin/sh
# Extracts media from the pptx and prepares it for the site:
# every GIF becomes an H.264 mp4 plus a first-frame poster,
# photos (png, jpeg) are copied as is.
# Run it before gen_slides.py whenever the deck changes.
#
# Usage: sh tools/build_media.sh "path/to/deck.pptx"
set -eu

PPTX="$1"
ROOT="$(cd "$(dirname "$0")/.." && pwd)"
TMP="$(mktemp -d)"
trap 'rm -rf "$TMP"' EXIT

unzip -q -o "$PPTX" 'ppt/media/*' -d "$TMP"
mkdir -p "$ROOT/assets/img" "$ROOT/assets/video" "$ROOT/assets/poster"

for f in "$TMP"/ppt/media/*; do
  name=$(basename "$f")
  base=${name%.*}
  ext=$(printf '%s' "${name##*.}" | tr 'A-Z' 'a-z')
  case "$ext" in
    gif)
      # cap width at 1280, even dimensions for yuv420p, faststart for quick playback
      ffmpeg -v error -y -i "$f" -an -movflags +faststart -pix_fmt yuv420p \
        -vf "scale='min(1280,iw)':-2:flags=lanczos" \
        -c:v libx264 -crf 24 -preset slow "$ROOT/assets/video/$base.mp4"
      ffmpeg -v error -y -i "$ROOT/assets/video/$base.mp4" -frames:v 1 -q:v 4 \
        "$ROOT/assets/poster/$base.jpg"
      echo "video  $base.mp4"
      ;;
    png|jpg|jpeg)
      cp "$f" "$ROOT/assets/img/$name"
      echo "image  $name"
      ;;
    *)
      echo "skip   $name"
      ;;
  esac
done
