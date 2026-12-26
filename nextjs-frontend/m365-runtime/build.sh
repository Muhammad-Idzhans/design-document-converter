#!/usr/bin/env bash
# Builds the PowerShell runtime of the hosted Microsoft 365 collectors (Linux x64): m365-runtime-<sha256>.tar.gz.
# Versions are the ones validated on Windows; the hashes pin the exact files. Usage: build.sh <output folder>
set -euo pipefail
output=$(cd "$1" && pwd)
work=$(mktemp -d)
trap 'rm -rf "$work"' EXIT
cd "$work"

fetch() { # url sha256 file
  if [ -n "${M365_RUNTIME_CACHE:-}" ] && [ -f "$M365_RUNTIME_CACHE/$3" ]; then cp "$M365_RUNTIME_CACHE/$3" "$3"
  else curl -fsSL --retry 5 --retry-delay 5 -o "$3" "$1"; fi
  echo "$2  $3" | sha256sum -c --quiet
}
module() { # name version sha256
  fetch "https://www.powershellgallery.com/api/v2/package/$1/$2" "$3" "$1.nupkg"
  mkdir -p "runtime/modules/$1/$2"
  unzip -q "$1.nupkg" -d "runtime/modules/$1/$2"
  # Package metadata and the Windows PowerShell 5.1 build are not used on Linux.
  (cd "runtime/modules/$1/$2" && rm -rf _rels package '[Content_Types].xml' ./*.nuspec _manifest net472 netFramework)
}

mkdir -p runtime/pwsh
fetch https://github.com/PowerShell/PowerShell/releases/download/v7.6.11/powershell-7.6.11-linux-x64.tar.gz \
  8c0150127a24e1d2058b725d205fde9c64217934f9ff7bb1b5e14ccc68a2d798 pwsh.tar.gz
tar -xzf pwsh.tar.gz -C runtime/pwsh
module ExchangeOnlineManagement 3.11.1 0b412656b758d8ea57978af3ea6cd28db8443318c86cf52375545d4341e97591
module MicrosoftTeams 8.1.0 78c5f73347a97b2e4810222e702f79b0fe6d5c8ec4f3b52b4b2891c70b445ab7
module PnP.PowerShell 3.5.0 8cb9c13e5dbbe69573c2d65cbcb05e68d5020902b91692cb735f12dd74a20ce7

chmod -R u=rwX,go=rX runtime
chmod 755 runtime/pwsh/pwsh
tar --sort=name --mtime=@0 --owner=0 --group=0 --numeric-owner -C runtime -cf - . | gzip -n > runtime.tar.gz
mv runtime.tar.gz "$output/m365-runtime-$(sha256sum runtime.tar.gz | cut -d' ' -f1).tar.gz"
du -sm runtime | cut -f1 | sed 's/$/ MB unpacked/'
ls -l "$output"/m365-runtime-*.tar.gz
