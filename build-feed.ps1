param([string]$OutDir = (Join-Path $PSScriptRoot "docs"))
# Builds "HSV TV" calendar: which German broadcasters show HSV men's and women's matches.
# Source: FotMob TV guide (schema.org JSON-LD in the page), about 7 days ahead.
# Known matches are kept in state.json, so past entries stay in the calendar.
$ErrorActionPreference = "Stop"
$teams = @{ "9790" = "HSV"; "1638021" = "HSV Frauen" }
$links = [ordered]@{
  "DAZN" = "https://www.dazn.com/de-DE"; "Magenta" = "https://www.magentasport.de"; "OneFootball" = "https://onefootball.com/de/home"
  "Sky" = "https://www.sky.de/sport"; "WOW" = "https://www.wowtv.de/sport"; "RTL+" = "https://plus.rtl.de"; "RTL" = "https://plus.rtl.de"
  "Prime Video" = "https://www.amazon.de/primevideo"; "Sat.1" = "https://www.joyn.de"; "Joyn" = "https://www.joyn.de"
  "ARD" = "https://www.ardmediathek.de/sport"; "Sportschau" = "https://www.sportschau.de/live"; "ZDF" = "https://www.zdf.de/sport"
  "NDR" = "https://www.ndr.de/sport"; "Sport1" = "https://www.sport1.de/tv-video"; "Sportdigital" = "https://www.sportdigital.de"
}
function Get-Link([string]$s) { foreach ($k in $links.Keys) { if ($s -like "$k*") { return $links[$k] } }; return $null }
function Esc([string]$t) { $t.Replace('\','\\').Replace(';','\;').Replace(',','\,').Replace("`n",'\n') }

New-Item -ItemType Directory -Force $OutDir | Out-Null
$statePath = Join-Path $OutDir "state.json"
$state = @{}
if (Test-Path $statePath) { (Get-Content $statePath -Raw -Encoding UTF8 | ConvertFrom-Json).PSObject.Properties | ForEach-Object { $state[$_.Name] = $_.Value } }

$html = (Invoke-WebRequest -UseBasicParsing -Uri "https://www.fotmob.com/de/tv-guide/de" -UserAgent "Mozilla/5.0 (Windows NT 10.0; Win64; x64)" -TimeoutSec 60).Content
$found = 0
foreach ($m in [regex]::Matches($html, '<script[^>]*application/ld\+json[^>]*>(.*?)</script>', 'Singleline')) {
  try { $data = $m.Groups[1].Value | ConvertFrom-Json } catch { continue }
  $stack = New-Object System.Collections.Stack; $stack.Push($data)
  while ($stack.Count) {
    $o = $stack.Pop()
    if ($o -is [array]) { foreach ($x in $o) { if ($x) { $stack.Push($x) } }; continue }
    if ($o -isnot [pscustomobject]) { continue }
    if ($o.'@type' -eq 'SportsEvent' -and $o.homeTeam) {
      $ids = @($o.homeTeam.url, $o.awayTeam.url) | ForEach-Object { if ($_ -match '/teams/(\d+)/') { $Matches[1] } }
      $team = $ids | Where-Object { $teams.ContainsKey($_) } | Select-Object -First 1
      if ($team) {
        $tv = @([regex]::Matches(($o | ConvertTo-Json -Depth 20 -Compress), '"@type":"BroadcastService","name":"([^"]+)"') | ForEach-Object { $_.Groups[1].Value } | Select-Object -Unique)
        $id = if ($o.url -match '#(\d+)') { $Matches[1] } else { $o.url }
        $state[$id] = [pscustomobject]@{ team = $teams[$team]; name = $o.name; start = $o.startDate; url = $o.url; tv = $tv; seen = (Get-Date).ToUniversalTime().ToString("o") }
        $found++
      }
      continue
    }
    foreach ($p in $o.PSObject.Properties) { if ($p.Value -is [pscustomobject] -or $p.Value -is [array]) { $stack.Push($p.Value) } }
  }
}

# drop entries older than 120 days
$cut = (Get-Date).ToUniversalTime().AddDays(-120)
foreach ($k in @($state.Keys)) { if ([DateTime]::Parse($state[$k].start).ToUniversalTime() -lt $cut) { $state.Remove($k) } }

$now = (Get-Date).ToUniversalTime().ToString("yyyyMMddTHHmmssZ")
$L = New-Object System.Collections.Generic.List[string]
foreach ($hdr in "BEGIN:VCALENDAR","VERSION:2.0","PRODID:-//HSV TV//FotMob//DE","CALSCALE:GREGORIAN","METHOD:PUBLISH","X-WR-CALNAME:HSV TV","X-PUBLISHED-TTL:PT6H","REFRESH-INTERVAL;VALUE=DURATION:PT6H") { $L.Add($hdr) }
foreach ($k in ($state.Keys | Sort-Object { $state[$_].start })) {
  $e = $state[$k]
  $s = [DateTime]::Parse($e.start).ToUniversalTime()
  $tv = @($e.tv)
  # short title: one name per provider (all Sky channels -> "Sky", RTL/RTL+ -> "RTL+", ...)
  $prov = foreach ($t in $tv) { $n = $t -replace ' Deutschland$','' -replace ' \(DE\)$',''; switch -Regex ($n) { '^Sky' { 'Sky' } '^RTL' { 'RTL+' } '^Sportdigital' { 'Sportdigital' } default { $n } } }
  $short = if ($tv.Count) { (@($prov) | Select-Object -Unique) -join ', ' } else { 'noch kein Sender bekannt' }
  $desc = "$($e.team): $($e.name)`n`nSender / Streams:`n"
  foreach ($t in $tv) { $u = Get-Link $t; $desc += "- $t" + $(if ($u) { " -> $u" } else { "" }) + "`n" }
  $desc += "`nQuelle: FotMob TV-Programm (ohne Gewaehr)`n$($e.url)"
  $L.Add("BEGIN:VEVENT"); $L.Add("UID:hsvtv-$k@fotmob"); $L.Add("DTSTAMP:$now")
  $L.Add("DTSTART:" + $s.ToString("yyyyMMddTHHmmssZ")); $L.Add("DTEND:" + $s.AddHours(2).ToString("yyyyMMddTHHmmssZ"))
  $L.Add("SUMMARY:" + (Esc ("TV " + $e.team + ": " + $short)))
  $L.Add("DESCRIPTION:" + (Esc $desc)); $L.Add("URL:" + $e.url); $L.Add("TRANSP:TRANSPARENT"); $L.Add("END:VEVENT")
}
$L.Add("END:VCALENDAR")
$sb = New-Object System.Text.StringBuilder
foreach ($line in $L) { $r = $line; $f = $true; while ($r.Length -gt 73) { [void]$sb.Append($(if ($f) {''} else {' '}) + $r.Substring(0,73) + "`r`n"); $r = $r.Substring(73); $f = $false }; [void]$sb.Append($(if ($f) {''} else {' '}) + $r + "`r`n") }
$enc = New-Object System.Text.UTF8Encoding($false)
[System.IO.File]::WriteAllText((Join-Path $OutDir "hsv-tv.ics"), $sb.ToString(), $enc)
$json = [pscustomobject]@{}; foreach ($k in ($state.Keys | Sort-Object)) { $json | Add-Member -NotePropertyName $k -NotePropertyValue $state[$k] }
[System.IO.File]::WriteAllText($statePath, ($json | ConvertTo-Json -Depth 5), $enc)
"found $found HSV matches in guide, $($state.Count) in calendar"
if ($found -eq 0 -and $html -notmatch 'SportsEvent') { throw "FotMob page had no event data - layout changed?" }
