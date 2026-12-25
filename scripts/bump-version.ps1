param(
  [string]$Notes = "更新系統版本"
)

# 本檔需存成「UTF-8 含 BOM」：Windows PowerShell 5.1 讀無 BOM 檔會當成 Big5，中文字串會壞掉。
$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$utf8NoBom = New-Object System.Text.UTF8Encoding($false)
$today = Get-Date -Format "yyyy.MM.dd"
$versionPath = Join-Path $root "version.json"
$sequence = 1

if (Test-Path -LiteralPath $versionPath) {
  # 一律用 UTF-8 讀，避免 Get-Content 在 PowerShell 5.1 用系統預設編碼（Big5）讀壞中文說明
  $oldText = [System.IO.File]::ReadAllText($versionPath, [System.Text.Encoding]::UTF8)
  $oldVersion = ($oldText | ConvertFrom-Json).version
  if ($oldVersion -match "^$([regex]::Escape($today))-(\d+)$") {
    $sequence = [int]$Matches[1] + 1
  }
}

$version = "$today-$sequence"

# The static Pages document carries the application version used by the update check.
$indexPath = Join-Path $root "index.html"
$indexText = [System.IO.File]::ReadAllText($indexPath, [System.Text.Encoding]::UTF8)
$appPattern = 'data-app-version="[^"]+"'
$tagPattern = '<p class="version-tag">v[^<]+</p>'
if ([regex]::Matches($indexText, $appPattern).Count -ne 1 -or [regex]::Matches($indexText, $tagPattern).Count -ne 1) {
  throw "index.html application version markers missing or ambiguous"
}
$indexText = [regex]::Replace($indexText, $appPattern, "data-app-version=`"$version`"")
$indexText = [regex]::Replace($indexText, $tagPattern, "<p class=`"version-tag`">v$version</p>")
# 靜態腳本與樣式表的 ?v= 也要一起換，否則瀏覽器可能繼續用舊的 app.js／feedback.js／styles.css
$indexText = [regex]::Replace($indexText, '(static/(?:app\.js|feedback\.js|styles\.css)\?v=)[^"]+', ('${1}' + $version))

function ConvertTo-JsonString([string]$Text) {
  $sb = New-Object System.Text.StringBuilder
  foreach ($ch in $Text.ToCharArray()) {
    switch ($ch) {
      '"'  { [void]$sb.Append('\"') }
      '\'  { [void]$sb.Append('\\') }
      "`n" { [void]$sb.Append('\n') }
      "`r" { [void]$sb.Append('\r') }
      "`t" { [void]$sb.Append('\t') }
      default {
        if ([int]$ch -lt 0x20) { [void]$sb.AppendFormat('\u{0:x4}', [int]$ch) }
        else { [void]$sb.Append($ch) }
      }
    }
  }
  return '"' + $sb.ToString() + '"'
}

# 自己組 JSON：維持兩格縮排、中文原樣保留（PowerShell 5.1 的 ConvertTo-Json 縮排很亂）
$nl = "`n"
$versionJson = "{" + $nl +
  "  `"version`": " + (ConvertTo-JsonString $version) + "," + $nl +
  "  `"notes`": " + (ConvertTo-JsonString $Notes) + $nl +
  "}" + $nl
[System.IO.File]::WriteAllText($versionPath, $versionJson, $utf8NoBom)

$swPath = Join-Path $root "sw.js"
$swText = [System.IO.File]::ReadAllText($swPath, [System.Text.Encoding]::UTF8)
$pattern = "const BUILD_VERSION = '[^']+';"
if (-not [regex]::IsMatch($swText, $pattern)) {
  throw "sw.js 找不到 BUILD_VERSION，版本號未同步"
}
$swText = [regex]::Replace($swText, $pattern, "const BUILD_VERSION = '$version';")
[System.IO.File]::WriteAllText($swPath, $swText, $utf8NoBom)
[System.IO.File]::WriteAllText($indexPath, $indexText, $utf8NoBom)

Write-Host "版本已更新：$version（$Notes）"