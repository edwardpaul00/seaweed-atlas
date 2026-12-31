# PULL_ALL.ps1 — Unguja seaweed atlas v3 : the 5 layer fill, no API key, no login
# Run:  powershell -ExecutionPolicy Bypass -File .\PULL_ALL.ps1
$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $root
$out  = Join-Path $root "pull_v3"
New-Item -ItemType Directory -Force -Path $out | Out-Null
$today = (Get-Date).ToString("yyyy-MM-dd")

$sites = @(
 @{n="Nungwi";lat=-5.721;lon=39.302}, @{n="Kendwa";lat=-5.732;lon=39.29},
 @{n="Matemwe";lat=-5.853;lon=39.356}, @{n="Kiwengwa";lat=-5.92;lon=39.37},
 @{n="Pongwe";lat=-5.972;lon=39.381}, @{n="Uroa";lat=-6.115;lon=39.438},
 @{n="Marumbi";lat=-6.135;lon=39.408}, @{n="Chwaka";lat=-6.171;lon=39.452},
 @{n="Michamvi";lat=-6.161;lon=39.497}, @{n="Paje";lat=-6.268;lon=39.548},
 @{n="Jambiani";lat=-6.325;lon=39.56}, @{n="Makunduchi";lat=-6.427;lon=39.574},
 @{n="Kizimkazi";lat=-6.461;lon=39.469}, @{n="Fumba";lat=-6.335;lon=39.281},
 @{n="Bweleo";lat=-6.317;lon=39.269}, @{n="Stone Town";lat=-6.153;lon=39.194},
 @{n="Chumbe";lat=-6.28;lon=39.181}, @{n="Bububu";lat=-6.093;lon=39.212},
 @{n="Mkokotoni";lat=-5.875;lon=39.242}, @{n="Banda Kuu";lat=-5.895;lon=39.258}
)

# 1) CURRENTS + TIDE — Open-Meteo Marine hourly, per site ...................
foreach($s in $sites){
  $u = "https://marine-api.open-meteo.com/v1/marine?latitude=$($s.lat)&longitude=$($s.lon)" +
       "&start_date=2025-11-01&end_date=2026-12-29" +
       "&hourly=ocean_current_velocity,ocean_current_direction,sea_level_height_msl&timezone=Africa/Dar_es_Salaam"
  $j = Invoke-RestMethod $u
  $t  = $j.hourly.time; $cv = $j.hourly.ocean_current_velocity
  $cd = $j.hourly.ocean_current_direction; $sl = $j.hourly.sea_level_height_msl
  $acc = @{}
  for($i=0; $i -lt $t.Count; $i++){
    $ym = $t[$i].Substring(0,7); $day = $t[$i].Substring(0,10)
    if(-not $acc[$ym]){ $acc[$ym] = @{ cv=New-Object System.Collections.ArrayList; cd=New-Object System.Collections.ArrayList; sl=@{} } }
    if($null -ne $cv[$i]){ [void]$acc[$ym].cv.Add($cv[$i]) }
    if($null -ne $cd[$i]){ [void]$acc[$ym].cd.Add($cd[$i]) }
    if($null -ne $sl[$i] -and -not $acc[$ym].sl.ContainsKey($day)){ $acc[$ym].sl[$day] = @() }
    if($null -ne $sl[$i]){ $acc[$ym].sl[$day] += $sl[$i] }
  }
  $rows = foreach($ym in ($acc.Keys | Sort-Object)){
    $a=$acc[$ym]; $v=@($a.cv | ForEach-Object { [double]$_ / 3.6 } | Sort-Object)
    $n=$v.Count; if($n -eq 0){ continue }
    $mean = ($v | Measure-Object -Average).Average
    $p90  = $v[[Math]::Min($n-1,[Math]::Floor(0.9*$n))]
    $sx=0.0; $sy=0.0; foreach($d in $a.cd){ $sx += [Math]::Cos($d*[Math]::PI/180); $sy += [Math]::Sin($d*[Math]::PI/180) }
    $dir = (([Math]::Atan2($sy,$sx))*180/[Math]::PI + 360) % 360
    $rng=@(); foreach($k in $a.sl.Keys){ $m=($a.sl[$k] | Measure-Object -Maximum).Maximum - ($a.sl[$k] | Measure-Object -Minimum).Minimum; $rng += $m }
    $tr = if($rng.Count){ ($rng | Measure-Object -Average).Average } else { "" }
    $tx = if($rng.Count){ ($rng | Measure-Object -Maximum).Maximum } else { "" }
    [pscustomobject]@{site=$s.n; ym=$ym; cur_ms=[math]::Round($mean,3); cur_p90=[math]::Round($p90,3);
                       dir=[math]::Round($dir); tide_range_m=[math]::Round($tr,2); tide_max_m=[math]::Round($tx,2)}
  }
  $rows | Export-Csv (Join-Path $out ("marine_" + ($s.n -replace ' ','_') + ".csv")) -NoTypeInformation -Encoding UTF8
  Start-Sleep -Milliseconds 250
  Write-Host ("1/4 marine " + $s.n) -ForegroundColor Cyan
}

# 2) CHLOROPHYLL — NOAA VIIRS monthly, one box, 0.2 deg sample ..............
$chl = "https://oceanwatch.pifsc.noaa.gov/erddap/griddap/noaa_snpp_chla_monthly.csv?chlor_a%5B(2015-12-01):1:(2026-10-01)%5D%5B(-6.55):16:(-5.55)%5D%5B(38.95):16:(39.75)%5D"
Invoke-WebRequest $chl -OutFile (Join-Path $out "chl_box.csv") -TimeoutSec 600
Write-Host "2/4 chl box saved" -ForegroundColor Cyan

# 3) DEGREE HEATING WEEK — NOAA CRW v1.0 daily, 0.2 deg sample ...........
$dhw = "https://oceanwatch.pifsc.noaa.gov/erddap/griddap/CRW_dhw_v1_0.csv?degree_heating_week%5B(2015-12-01T00:00:00Z):1:(2026-12-30T00:00:00Z)%5D%5B(-6.55):4:(-5.55)%5D%5B(38.95):4:(39.75)%5D"
Invoke-WebRequest $dhw -OutFile (Join-Path $out "dhw_box.csv") -TimeoutSec 900
Write-Host "3/4 dhw box saved" -ForegroundColor Cyan

# 4) SALINITY — World Ocean Atlas 2018, November, 0 m ....................
$sal = "https://upwell.pfeg.noaa.gov/erddap/griddap/noaa_aoml_9452_6939_8a71.csv?s_an%5B0:1:0%5D%5B(0.0)%5D%5B(-6.75):1:(-5.50)%5D%5B(38.75):1:(39.75)%5D"
Invoke-WebRequest $sal -OutFile (Join-Path $out "sal_box.csv") -TimeoutSec 120
Write-Host "4/4 sal box saved" -ForegroundColor Cyan

# 5) GBIF — the world's occurrence records of both species ...............
$gb = @{}
foreach($sp in @("Kappaphycus alvarezii","Eucheuma denticulatum")){
  $m = Invoke-RestMethod ("https://api.gbif.org/v1/species/match?name=" + [uri]::EscapeDataString($sp))
  $g = Invoke-RestMethod ("https://api.gbif.org/v1/occurrence/search?taxonKey=" + $m.usageKey + "&limit=0")
  $t = Invoke-RestMethod ("https://api.gbif.org/v1/occurrence/search?taxonKey=" + $m.usageKey + "&limit=0&country=TZ")
  $gb[$sp] = @{ global=$g.count; tanzania=$t.count; usageKey=$m.usageKey }
}
$gb | ConvertTo-Json -Depth 4 | Set-Content (Join-Path $out "gbif_counts.json") -Encoding UTF8
Write-Host "DONE -> pull_v3\" -ForegroundColor Green

