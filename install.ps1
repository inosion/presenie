# Install the latest (or $env:PRESENIE_VERSION) presenie release on Windows.
#   irm https://inosion.github.io/presenie/install.ps1 | iex
$ErrorActionPreference = 'Stop'
$repo = 'inosion/presenie'
$dir = if ($env:PRESENIE_INSTALL_DIR) { $env:PRESENIE_INSTALL_DIR } else { Join-Path $env:LOCALAPPDATA 'presenie' }
$arch = if ($env:PROCESSOR_ARCHITECTURE -eq 'ARM64') { 'aarch64' } else { 'x86_64' }
$target = "$arch-pc-windows-msvc"
$tag = if ($env:PRESENIE_VERSION) { $env:PRESENIE_VERSION } else { (Invoke-RestMethod "https://api.github.com/repos/$repo/releases/latest").tag_name }
$name = "presenie-$tag-$target"
$url = "https://github.com/$repo/releases/download/$tag/$name.zip"
$tmp = Join-Path ([IO.Path]::GetTempPath()) ([Guid]::NewGuid())
New-Item -ItemType Directory $tmp | Out-Null
try {
  Write-Host "Downloading $url"
  Invoke-WebRequest $url -OutFile "$tmp\$name.zip" -UseBasicParsing
  $expected = ((Invoke-WebRequest "$url.sha256" -UseBasicParsing).Content -split '\s+')[0]
  $actual = (Get-FileHash "$tmp\$name.zip" -Algorithm SHA256).Hash.ToLower()
  if ($expected.ToLower() -ne $actual) { throw "checksum mismatch" }
  Expand-Archive "$tmp\$name.zip" -DestinationPath $tmp
  New-Item -ItemType Directory -Force $dir | Out-Null
  Copy-Item "$tmp\$name\presenie.exe" $dir -Force
  if (Test-Path "$tmp\$name\addin") { Remove-Item -Recurse -Force "$dir\addin" -ErrorAction SilentlyContinue; Copy-Item -Recurse "$tmp\$name\addin" $dir }
  $userPath = [Environment]::GetEnvironmentVariable('Path', 'User')
  if (($userPath -split ';') -notcontains $dir) {
    [Environment]::SetEnvironmentVariable('Path', "$userPath;$dir", 'User')
    Write-Host "Added $dir to your user PATH (open a new terminal)."
  }
  & "$dir\presenie.exe" --version
} finally { Remove-Item -Recurse -Force $tmp }
