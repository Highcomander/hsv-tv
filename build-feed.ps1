param([string]$OutDir = (Join-Path $PSScriptRoot "docs"))
# Builds "HSV TV" calendar: where to watch every HSV men's and women's match.
# Fixtures: FotMob team calendars. Exact broadcasters: FotMob TV guide (about 7 days ahead),
# remembered in state.json. Matches further ahead get the expected broadcasters from the rights rules below.
$ErrorActionPreference = "Stop"
$UA = "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"
$teams = [ordered]@{ "9790" = "HSV"; "1638021" = "HSV Frauen" }
$links = [ordered]@{
  "DAZN" = "https://www.dazn.com/de-DE"; "Magenta" = "https://www.magentasport.de"; "OneFootball" = "https://onefootball.com/de/home"
  "Sky" = "https://www.sky.de/sport"; "WOW" = "https://www.wowtv.de/sport"; "RTL" = "https://plus.rtl.de"
  "Prime Video" = "https://www.amazon.de/primevideo"; "Sat.1" = "https://www.joyn.de"; "Joyn" = "https://www.joyn.de"
  "ARD" = "https://www.ardmediathek.de/sport"; "Sportschau" = "https://www.sportschau.de/live"; "ZDF" = "https://www.zdf.de/sport"
  "NDR" = "https://www.ndr.de/sport"; "Sport1" = "https://www.sport1.de/tv-video"; "Sportdigital" = "https://www.sportdigital.de"
}
function Get-Link([string]$s) { foreach ($k in $links.Keys) { if ($s -like "$k*") { return $links[$k] } }; return $null }
function Esc([string]$t) { $t.Replace('\','\\').Replace(';','\;').Replace(',','\,').Replace("`n",'\n') }
function Short($list) {
  $p = foreach ($t in $list) { $n = $t -replace ' Deutschland$','' -replace ' \(DE\)$',''; switch -Regex ($n) { '^Sky' { 'Sky' } '^RTL' { 'RTL+' } '^Sportdigital' { 'Sportdigital' } '^Magenta' { 'MagentaSport' } default { $n } } }
  (@($p) | Select-Object -Unique) -join ', '
}
$tzId = if ($IsLinux -or $IsMacOS) { "Europe/Berlin" } else { "W. Europe Standard Time" }
$berlin = [TimeZoneInfo]::FindSystemTimeZoneById($tzId)

# Expected broadcasters by competition and local kickoff slot (season 2026/27, without guarantee).
function Get-Expected([string]$team, [string]$comp, [DateTime]$local) {
  $d = $local.DayOfWeek; $hm = $local.ToString("HH:mm")
  if ($team -eq "HSV") {
    switch -Regex ($comp) {
      '^Bundesliga$' {
        if ($d -eq 'Friday') { return @("Sky", "WOW") }
        if ($d -eq 'Saturday' -and $hm -eq '15:30') { return @("Sky", "WOW", "DAZN (Konferenz)") }
        if ($d -eq 'Saturday') { return @("Sky", "WOW") }
        if ($d -eq 'Sunday') { return @("DAZN") }
        return @("Sky", "WOW", "DAZN")
      }
      'DFB Pokal' { return @("Sky", "WOW", "evtl. ARD/ZDF") }
    }
  } else {
    switch -Regex ($comp) {
      'Frauen-Bundesliga' { if ($d -eq 'Monday') { return @("DAZN", "MagentaSport", "Sport1") }; return @("DAZN", "MagentaSport") }
    }
  }
  return @()
}

New-Item -ItemType Directory -Force $OutDir | Out-Null
$statePath = Join-Path $OutDir "state.json"
$state = @{}
if (Test-Path $statePath) { (Get-Content $statePath -Raw -Encoding UTF8 | ConvertFrom-Json).PSObject.Properties | ForEach-Object { $state[$_.Name] = $_.Value } }

# 1) exact broadcasters from the TV guide
$html = (Invoke-WebRequest -UseBasicParsing -Uri "https://www.fotmob.com/de/tv-guide/de" -UserAgent $UA -TimeoutSec 60).Content
$found = 0; $guideAll = @{}
foreach ($m in [regex]::Matches($html, '<script[^>]*application/ld\+json[^>]*>(.*?)</script>', 'Singleline')) {
  try { $data = $m.Groups[1].Value | ConvertFrom-Json } catch { continue }
  $stack = New-Object System.Collections.Stack; $stack.Push($data)
  while ($stack.Count) {
    $o = $stack.Pop()
    if ($o -is [array]) { foreach ($x in $o) { if ($x) { $stack.Push($x) } }; continue }
    if ($o -isnot [pscustomobject]) { continue }
    if ($o.'@type' -eq 'SportsEvent' -and $o.homeTeam) {
      $ids = @($o.homeTeam.url, $o.awayTeam.url) | ForEach-Object { if ($_ -match '/teams/(\d+)/') { $Matches[1] } }
      $team = $ids | Where-Object { $teams.Contains($_) } | Select-Object -First 1
      $tv = @([regex]::Matches(($o | ConvertTo-Json -Depth 20 -Compress), '"@type":"BroadcastService","name":"([^"]+)"') | ForEach-Object { $_.Groups[1].Value } | Select-Object -Unique)
      $id = if ($o.url -match '#(\d+)') { $Matches[1] } else { $o.url }
      $guideAll[$id] = $tv
      if ($team) {
        $state[$id] = [pscustomobject]@{ team = $teams[$team]; name = $o.name; start = $o.startDate; url = $o.url; tv = $tv; seen = (Get-Date).ToUniversalTime().ToString("o") }
        $found++
      }
      continue
    }
    foreach ($p in $o.PSObject.Properties) { if ($p.Value -is [pscustomobject] -or $p.Value -is [array]) { $stack.Push($p.Value) } }
  }
}

# 2) all fixtures from the FotMob team calendars
$cut = (Get-Date).ToUniversalTime().AddDays(-120)
$matches2 = @{}
foreach ($tid in $teams.Keys) {
  $resp = Invoke-WebRequest -UseBasicParsing -Uri "https://pub.fotmob.com/prod/pub/api/v2/calendar/team/$tid.ics" -UserAgent $UA -TimeoutSec 60
  $ics = [Text.Encoding]::UTF8.GetString($resp.RawContentStream.ToArray())
  $ics = $ics -replace "`r?`n[ `t]", ""
  foreach ($v in [regex]::Matches($ics, 'BEGIN:VEVENT[\s\S]*?END:VEVENT')) {
    $t = $v.Value
    if ($t -notmatch 'UID:(\d+)-') { continue }; $id = $Matches[1]
    if ($t -notmatch 'DTSTART:(\d{8}T\d{6})Z') { continue }
    $s = [DateTime]::ParseExact($Matches[1], "yyyyMMddTHHmmss", [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::AssumeUniversal -bor [Globalization.DateTimeStyles]::AdjustToUniversal)
    if ($s -lt $cut) { continue }
    $sum = if ($t -match '(?m)^SUMMARY:(.*)$') { $Matches[1].Trim() } else { "" }
    $sum = ($sum -replace '^[^\p{L}\d]+', '' -replace '\s+\(\d+\s*-\s*\d+\)\s*$', '').Trim() -replace '\\,', ','
    $comp = if ($t -match '(?m)^DESCRIPTION:https?://\S+?\\n(.*)$') { $Matches[1].Trim() -replace '\\,', ',' } else { "" }
    $url = if ($t -match '(?m)^URL:(\S+)') { $Matches[1] } else { "https://www.fotmob.com/match/$id" }
    $matches2[$id] = [pscustomobject]@{ id = $id; team = $teams[$tid]; name = $sum; comp = $comp; start = $s; url = $url }
  }
}
if ($matches2.Count -eq 0) { throw "No fixtures from FotMob team calendars - layout changed?" }
# guide entries that are missing from the team calendars still count
foreach ($k in $state.Keys) { if ($k -notlike 'wm-*' -and -not $matches2.ContainsKey($k)) { $e = $state[$k]; $matches2[$k] = [pscustomobject]@{ id = $k; team = $e.team; name = $e.name; comp = ""; start = [DateTime]::Parse($e.start).ToUniversalTime(); url = $e.url } } }

# drop old state entries
foreach ($k in @($state.Keys)) { if ([DateTime]::Parse($state[$k].start).ToUniversalTime() -lt $cut) { $state.Remove($k) } }

$now = (Get-Date).ToUniversalTime().ToString("yyyyMMddTHHmmssZ")
$L = New-Object System.Collections.Generic.List[string]
foreach ($hdr in "BEGIN:VCALENDAR","VERSION:2.0","PRODID:-//HSV TV//FotMob//DE","CALSCALE:GREGORIAN","METHOD:PUBLISH","X-WR-CALNAME:HSV TV","X-PUBLISHED-TTL:PT6H","REFRESH-INTERVAL;VALUE=DURATION:PT6H") { $L.Add($hdr) }
$nExact = 0; $nExp = 0
foreach ($mt in ($matches2.Values | Where-Object { $_.start -ge $cut } | Sort-Object start)) {
  $local = [TimeZoneInfo]::ConvertTimeFromUtc($mt.start, $berlin)
  $tbd = ($mt.start.Hour -eq 0 -and $mt.start.Minute -eq 0)   # FotMob uses 00:00 UTC when kickoff is not fixed yet
  $known = $state[$mt.id]
  $desc = "$($mt.team): $($mt.name)" + $(if ($mt.comp) { " ($($mt.comp))" } else { "" }) + "`n" + $(if ($tbd) { "Anstoss noch nicht angesetzt.`n" } else { "" }) + "`n"
  if ($known -and @($known.tv).Count) {
    $tv = @($known.tv); $title = "TV $($mt.team): " + (Short $tv); $nExact++
    $desc += "Sender / Streams (laut TV-Programm):`n"
  } else {
    if ($tbd) {
      $tv = if ($mt.team -eq "HSV" -and $mt.comp -eq "Bundesliga") { @("Sky", "WOW", "DAZN") } else { @(Get-Expected $mt.team $mt.comp ($mt.start.Date.AddHours(12))) }
      $title = "TV $($mt.team) (Anstoss offen): " + $(if ($tv.Count) { (Short $tv) -replace ', DAZN$', ' oder DAZN' } else { "Sender noch offen" }); $nExp++
    } else {
      $tv = @(Get-Expected $mt.team $mt.comp $local)
      if ($tv.Count) { $title = "TV $($mt.team) (vorauss.): " + (Short $tv); $nExp++ } else { $title = "TV $($mt.team): Sender noch offen" }
    }
    $desc += "Voraussichtliche Sender (nach TV-Rechten, wird ca. 7 Tage vorher genau eingetragen):`n"
  }
  foreach ($t in $tv) { $u = Get-Link $t; $desc += "- $t" + $(if ($u) { " -> $u" } else { "" }) + "`n" }
  if (-not $tv.Count) { $desc += "- noch nicht bekannt`n" }
  $desc += "`nQuelle: FotMob (ohne Gewaehr)`n$($mt.url)"
  $L.Add("BEGIN:VEVENT"); $L.Add("UID:hsvtv-$($mt.id)@fotmob"); $L.Add("DTSTAMP:$now")
  if ($tbd) { $L.Add("DTSTART;VALUE=DATE:" + $mt.start.ToString("yyyyMMdd")); $L.Add("DTEND;VALUE=DATE:" + $mt.start.AddDays(1).ToString("yyyyMMdd")) }
  else { $L.Add("DTSTART:" + $mt.start.ToString("yyyyMMddTHHmmssZ")); $L.Add("DTEND:" + $mt.start.AddHours(2).ToString("yyyyMMddTHHmmssZ")) }
  $L.Add("SUMMARY:" + (Esc $title)); $L.Add("DESCRIPTION:" + (Esc $desc)); $L.Add("URL:" + $mt.url); $L.Add("TRANSP:TRANSPARENT"); $L.Add("END:VEVENT")
}
$L.Add("END:VCALENDAR")
$enc = New-Object System.Text.UTF8Encoding($false)
# fold at 73 UTF-16 chars without splitting surrogate pairs
function Write-Ics($lines, [string]$file) {
  $sb = New-Object System.Text.StringBuilder
  foreach ($line in $lines) { $r = $line; $f = $true; while ($r.Length -gt 73) { $n = 73; if ([char]::IsHighSurrogate($r[$n-1])) { $n-- }; [void]$sb.Append($(if ($f) {''} else {' '}) + $r.Substring(0,$n) + "`r`n"); $r = $r.Substring($n); $f = $false }; [void]$sb.Append($(if ($f) {''} else {' '}) + $r + "`r`n") }
  [System.IO.File]::WriteAllText((Join-Path $OutDir $file), $sb.ToString(), $enc)
}
Write-Ics $L "hsv-tv.ics"
"guide: $found HSV matches; HSV calendar: $($L.Where({$_ -eq 'BEGIN:VEVENT'}).Count) matches ($nExact exact, $nExp expected)"

# 3) Women's World Cup 2027 (Brazil): Germany's matches and all other matches, as two calendars
$wmNames = @{
  "Germany"="Deutschland"; "Brazil"="Brasilien"; "New Zealand"="Neuseeland"; "Colombia"="Kolumbien"; "Denmark"="D$([char]0xE4)nemark"; "England"="England"
  "Morocco"="Marokko"; "North Korea"="Nordkorea"; "Austria/El Salvador"="$([char]0xD6)sterreich/El Salvador"; "Italy"="Italien"; "Venezuela/South Africa"="Venezuela/S$([char]0xFC)dafrika"
  "Spain"="Spanien"; "Australia"="Australien"; "Malawi"="Malawi"; "Argentina"="Argentinien"; "Canada"="Kanada"; "China"="China"; "Haiti/Ghana"="Haiti/Ghana"
  "France"="Frankreich"; "Iceland"="Island"; "Cameroon"="Kamerun"; "Jamaica"="Jamaika"; "South Korea"="S$([char]0xFC)dkorea"; "Norway"="Norwegen"; "Algeria"="Algerien"
  "Ireland"="Irland"; "Japan"="Japan"; "Mexico"="Mexiko"; "Netherlands"="Niederlande"; "Philippines"="Philippinen"; "Sweden"="Schweden"; "USA"="USA"
}
function WmName([string]$n) {
  $n = $n.Trim()
  if ($wmNames.ContainsKey($n)) { return $wmNames[$n] }
  if ($n -match '^([12])([A-H])$') { return $(if ($Matches[1] -eq '1') { "Erster" } else { "Zweiter" }) + " Gruppe " + $Matches[2] }
  if ($n -match '^Winner (\d[A-H]/\d[A-H])$') { return "Sieger $($Matches[1])" }
  if ($n -match '^Winner QF (\d)$') { return "Sieger VF $($Matches[1])" }
  if ($n -match '^Winner SF (\d)$') { return "Sieger HF $($Matches[1])" }
  if ($n -match '^Loser SF (\d)$') { return "Verlierer HF $($Matches[1])" }
  # "A/B" playoff placeholders with names not in the list
  if ($n -match '/') { return (($n -split '/') | ForEach-Object { WmName $_ }) -join '/' }
  return $n
}
$rounds = @{ "Round 1"="Gruppenphase, 1. Spieltag"; "Round 2"="Gruppenphase, 2. Spieltag"; "Round 3"="Gruppenphase, 3. Spieltag"; "1/8"="Achtelfinale"; "1/4"="Viertelfinale"; "1/2"="Halbfinale"; "bronze"="Spiel um Platz 3"; "final"="Finale" }
$resp = Invoke-WebRequest -UseBasicParsing -Uri "https://pub.fotmob.com/prod/pub/api/v2/calendar/league/76.ics" -UserAgent $UA -TimeoutSec 60
$ics = [Text.Encoding]::UTF8.GetString($resp.RawContentStream.ToArray()) -replace "`r?`n[ `t]", ""
$wmDe = New-Object System.Collections.Generic.List[string]; $wmRest = New-Object System.Collections.Generic.List[string]
foreach ($hdr in "BEGIN:VCALENDAR","VERSION:2.0","PRODID:-//HSV TV//FotMob WM//DE","CALSCALE:GREGORIAN","METHOD:PUBLISH","X-PUBLISHED-TTL:PT6H","REFRESH-INTERVAL;VALUE=DURATION:PT6H") { $wmDe.Add($hdr); $wmRest.Add($hdr) }
$wmDe.Add("X-WR-CALNAME:Frauen-WM 2027 Deutschland"); $wmRest.Add("X-WR-CALNAME:Frauen-WM 2027 weitere Spiele")
$nDe = 0; $nRest = 0
foreach ($v in [regex]::Matches($ics, 'BEGIN:VEVENT[\s\S]*?END:VEVENT')) {
  $t = $v.Value
  if ($t -notmatch 'UID:(\d+)') { continue }; $id = $Matches[1]
  if ($t -notmatch 'DTSTART:(\d{8}T\d{6})Z') { continue }
  $s = [DateTime]::ParseExact($Matches[1], "yyyyMMddTHHmmss", [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::AssumeUniversal -bor [Globalization.DateTimeStyles]::AdjustToUniversal)
  $sum = if ($t -match '(?m)^SUMMARY:(.*)$') { $Matches[1] } else { "" }
  $sum = $sum -replace '\\,', ',' -replace '\s+\(\d+\s*-\s*\d+\)\s*$', ''
  $sides = @($sum -split ' - ' | ForEach-Object { ($_ -replace '[^\p{L}\p{N}/ ]', '').Trim() })
  if ($sides.Count -ne 2) { continue }
  $round = if ($t -match '(?m)^DESCRIPTION:https?://\S+?\\n[^\\]*\\n(.*)$') { $Matches[1].Trim() } else { "" }
  $roundDe = if ($rounds.ContainsKey($round)) { $rounds[$round] } else { $round }
  $score = if ($t -match '(?m)^SUMMARY:.*\((\d+\s*-\s*\d+)\)\s*$') { " ($($Matches[1] -replace '\s',''))" } else { "" }
  $isDe = $sides -contains "Germany"
  $tv = if ($guideAll.ContainsKey($id) -and @($guideAll[$id]).Count) { @($guideAll[$id]) } else { @() }
  if ($isDe -and $tv.Count) { $state["wm-$id"] = [pscustomobject]@{ team = "WM"; name = $sum; start = $s.ToString("o"); url = "https://www.fotmob.com/match/$id"; tv = $tv; seen = (Get-Date).ToUniversalTime().ToString("o") } }
  if ($isDe -and -not $tv.Count -and $state["wm-$id"]) { $tv = @($state["wm-$id"].tv) }
  $tvShort = if ($tv.Count) { Short $tv } else { "MagentaTV" }
  $title = $(if ($isDe) { "$([char]0x26BD) " } else { "" }) + "WM: " + (WmName $sides[0]) + " - " + (WmName $sides[1]) + $score + " | " + $tvShort
  $desc = "FIFA Frauen-WM 2027 in Brasilien`n$roundDe`n`n"
  if ($tv.Count) { $desc += "Sender / Streams (laut TV-Programm):`n"; foreach ($x in $tv) { $u = Get-Link $x; $desc += "- $x" + $(if ($u) { " -> $u" } else { "" }) + "`n" } }
  else { $desc += "Sender / Streams:`n- MagentaTV: alle 64 Spiele live, in allen MagentaTV-Tarifen enthalten (auch Flex) -> https://www.magenta.tv/sport`n- Free-TV (ARD/ZDF): bis zu 30 Spiele moeglich, noch nicht vergeben`n" }
  $desc += "`nQuelle: FotMob (ohne Gewaehr)`nhttps://www.fotmob.com/match/$id"
  $target = $wmRest; if ($isDe) { $target = $wmDe }   # plain assignment keeps the List (an if-expression would unroll it)
  $target.Add("BEGIN:VEVENT"); $target.Add("UID:wm2027-$id@fotmob"); $target.Add("DTSTAMP:$now")
  $target.Add("DTSTART:" + $s.ToString("yyyyMMddTHHmmssZ")); $target.Add("DTEND:" + $s.AddHours(2).ToString("yyyyMMddTHHmmssZ"))
  $target.Add("SUMMARY:" + (Esc $title)); $target.Add("DESCRIPTION:" + (Esc $desc)); $target.Add("URL:https://www.fotmob.com/match/$id")
  $target.Add("CATEGORIES:Frauen-WM 2027"); $target.Add("END:VEVENT")
  if ($isDe) { $nDe++ } else { $nRest++ }
}
$wmDe.Add("END:VCALENDAR"); $wmRest.Add("END:VCALENDAR")
if (($nDe + $nRest) -eq 0) { throw "No World Cup fixtures from FotMob - layout changed?" }
Write-Ics $wmDe "wm2027-deutschland.ics"; Write-Ics $wmRest "wm2027-weitere.ics"
"WM 2027: $nDe Deutschland, $nRest weitere"

$json = [pscustomobject]@{}; foreach ($k in ($state.Keys | Sort-Object)) { $json | Add-Member -NotePropertyName $k -NotePropertyValue $state[$k] }
[System.IO.File]::WriteAllText($statePath, ($json | ConvertTo-Json -Depth 5), $enc)
