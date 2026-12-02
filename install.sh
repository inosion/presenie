#!/bin/sh
# Install the latest (or $PRESENIE_VERSION) presenie release.
#   curl -fsSL https://inosion.github.io/presenie/install.sh | sh
# Env: PRESENIE_VERSION=v0.2.0  PRESENIE_INSTALL_DIR=~/.local/bin
set -eu
REPO="inosion/presenie"
DIR="${PRESENIE_INSTALL_DIR:-$HOME/.local/bin}"

case "$(uname -s)" in
  Linux)  os="unknown-linux-musl" ;;
  Darwin) os="apple-darwin" ;;
  *) echo "presenie: unsupported OS $(uname -s); on Windows use install.ps1" >&2; exit 1 ;;
esac
case "$(uname -m)" in
  x86_64|amd64)  arch="x86_64" ;;
  arm64|aarch64) arch="aarch64" ;;
  *) echo "presenie: unsupported CPU $(uname -m)" >&2; exit 1 ;;
esac
target="$arch-$os"

if [ -n "${PRESENIE_VERSION:-}" ]; then
  tag="$PRESENIE_VERSION"
else
  tag=$(curl -fsSL "https://api.github.com/repos/$REPO/releases/latest" | sed -n 's/.*"tag_name": *"\([^"]*\)".*/\1/p' | head -n1)
fi
[ -n "$tag" ] || { echo "presenie: cannot determine the latest release" >&2; exit 1; }

name="presenie-$tag-$target"
url="https://github.com/$REPO/releases/download/$tag/$name.tar.gz"
tmp=$(mktemp -d)
trap 'rm -rf "$tmp"' EXIT
echo "Downloading $url"
curl -fsSL "$url" -o "$tmp/$name.tar.gz"
curl -fsSL "$url.sha256" -o "$tmp/$name.tar.gz.sha256"
( cd "$tmp" && if command -v sha256sum >/dev/null; then sha256sum -c "$name.tar.gz.sha256"; else shasum -a 256 -c "$name.tar.gz.sha256"; fi ) >/dev/null \
  || { echo "presenie: checksum mismatch" >&2; exit 1; }
tar -xzf "$tmp/$name.tar.gz" -C "$tmp"
mkdir -p "$DIR"
install -m 0755 "$tmp/$name/presenie" "$DIR/presenie"
# keep the add-in files next to the binary for `presenie addin serve`
if [ -d "$tmp/$name/addin" ]; then rm -rf "$DIR/addin"; cp -R "$tmp/$name/addin" "$DIR/addin"; fi
echo "Installed $("$DIR/presenie" --version) to $DIR/presenie"
case ":$PATH:" in *":$DIR:"*) ;; *) echo "Add $DIR to your PATH." ;; esac
