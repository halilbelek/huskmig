# =====================================================================
#  Husk Mig  -  påmindelses-app til Outlook (klassisk Outlook) + synk til mobil
#  Ingen AI. Data:  Dokumenter\HuskMig\opgaver.json  (+ din egen Google-webapp, hvis sat op)
#  Version 2.0  -  2026-11-29
# =====================================================================
param(
    [switch]$Installer,     # lægger genvej i Windows' Start-mappe (starter med pc'en)
    [switch]$Afinstaller,   # fjerner genvejen igen
    [switch]$Test,          # kører selvtest af datalogikken (ingen vinduer)
    [string]$Aabn           # huskmig:aabn?e=...  (bruges af webappen til at åbne en mail i Outlook)
)

$ErrorActionPreference = 'Stop'
# Status og fejl ved start skrives ved siden af programmet, så de altid kan findes
$StatusFil = Join-Path (Split-Path -Parent $MyInvocation.MyCommand.Path) 'status.txt'
function Skriv-Status([string]$t) { try { Add-Content -LiteralPath $StatusFil -Value ('{0}  {1}' -f (Get-Date).ToString('yyyy-MM-dd HH:mm:ss'), $t) -Encoding UTF8 } catch {} }
trap {
    Skriv-Status ("STOPPET MED FEJL: " + $_.Exception.Message + "  (linje " + $_.InvocationInfo.ScriptLineNumber + ")")
    try { Add-Type -AssemblyName System.Windows.Forms; [Windows.Forms.MessageBox]::Show("Husk Mig kunne ikke starte:`n`n" + $_.Exception.Message, 'Husk Mig') | Out-Null } catch {}
    exit 1
}
$AppNavn   = 'Husk Mig'
$Version   = '2.0'
$Inv       = [Globalization.CultureInfo]::InvariantCulture
$Dk        = [Globalization.CultureInfo]::GetCultureInfo('da-DK')
$TidsFormat = 'yyyy-MM-ddTHH:mm:ss'

# ---------------------------------------------------------------------
#  Åbn et Outlook-element fra webappen (linket huskmig:aabn?e=...&s=...)
# ---------------------------------------------------------------------
if ($Aabn) {
    try {
        $q = ($Aabn -replace '^huskmig:(//)?aabn/?\??', '')
        $eid = ''; $sid = ''; $fil = ''
        foreach ($del in $q.Split('&')) {
            $kv = $del.Split('=', 2)
            if ($kv.Count -eq 2) {
                $v = [Uri]::UnescapeDataString($kv[1])
                if ($kv[0] -eq 'e') { $eid = $v } elseif ($kv[0] -eq 's') { $sid = $v } elseif ($kv[0] -eq 'f') { $fil = $v }
            }
        }
        if ($fil) {
            if ($fil -match '^https?://' -or (Test-Path -LiteralPath $fil)) { Start-Process $fil; exit 0 }
            throw "Filen findes ikke længere: $fil"
        }
        $ol = [Runtime.InteropServices.Marshal]::GetActiveObject('Outlook.Application')
        $ns = $ol.GetNamespace('MAPI')
        if ($sid) { $it = $ns.GetItemFromID($eid, $sid) } else { $it = $ns.GetItemFromID($eid) }
        $it.Display()
        try { $it.GetInspector().Activate() } catch {}
    } catch {
        Add-Type -AssemblyName System.Windows.Forms
        [Windows.Forms.MessageBox]::Show("Kunne ikke åbne elementet i Outlook.`nKører Outlook på denne pc?", 'Husk Mig') | Out-Null
    }
    exit 0
}

if ($Test) { $DataMappe = Join-Path ([IO.Path]::GetTempPath()) ('HuskMigTest_' + [guid]::NewGuid().ToString('N')) }
else       { $DataMappe = Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'HuskMig' }
$IndbakkeMappe  = Join-Path $DataMappe 'indbakke'
$OpgaveFil      = Join-Path $DataMappe 'opgaver.json'
$IndstillingFil = Join-Path $DataMappe 'indstillinger.json'
$TilstandFil    = Join-Path $DataMappe 'tilstand.json'
$LogFil         = Join-Path $DataMappe 'fejl.log'

# ---------------------------------------------------------------------
#  Installation / afinstallation (genvej i Start-mappen)
# ---------------------------------------------------------------------
if ($Installer -or $Afinstaller) { $GenvejSti = Join-Path ([Environment]::GetFolderPath('Startup')) 'Husk Mig.lnk' }
if ($Installer) {
    $mappe = Split-Path -Parent $MyInvocation.MyCommand.Path
    Get-ChildItem -LiteralPath $mappe -File | Unblock-File -ErrorAction SilentlyContinue
    $ws  = New-Object -ComObject WScript.Shell
    $lnk = $ws.CreateShortcut($GenvejSti)
    $lnk.TargetPath       = Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe'
    $lnk.Arguments        = '-NoProfile -STA -ExecutionPolicy Bypass -WindowStyle Hidden -File "' + $MyInvocation.MyCommand.Path + '"'
    $lnk.WorkingDirectory = $mappe
    $lnk.WindowStyle      = 7
    $lnk.Description      = 'Husk Mig - påmindelser fra Outlook'
    $lnk.Save()
    # Genveje til at starte Husk Mig: skrivebord + Start-menu (Ctrl+Alt+M)
    $ikonFil = Join-Path $mappe 'HuskMig.ico'
    $steder = @(
        @{ sti = (Join-Path ([Environment]::GetFolderPath('Desktop')) 'Husk Mig.lnk'); taster = '' },
        @{ sti = (Join-Path ([Environment]::GetFolderPath('Programs')) 'Husk Mig.lnk'); taster = 'CTRL+ALT+M' }
    )
    foreach ($g in $steder) {
        try {
            $l = $ws.CreateShortcut($g.sti)
            $l.TargetPath = $lnk.TargetPath; $l.Arguments = $lnk.Arguments; $l.WorkingDirectory = $mappe; $l.WindowStyle = 7
            $l.Description = 'Husk Mig - påmindelser'
            if (Test-Path -LiteralPath $ikonFil) { $l.IconLocation = "$ikonFil,0" }
            if ($g.taster) { $l.Hotkey = $g.taster }
            $l.Save()
            Write-Host "Genvej: $($g.sti)"
        } catch { Write-Host "Kunne ikke lave genvej $($g.sti): $_" }
    }
    Write-Host "Start Husk Mig med ikonet på skrivebordet eller Ctrl+Alt+M."
    # huskmig:-links (knappen 'Outlook' i webappen) - kun for din bruger, kræver ikke administrator
    $rod = 'HKCU:\Software\Classes\huskmig'
    New-Item -Path "$rod\shell\open\command" -Force | Out-Null
    Set-ItemProperty -Path $rod -Name '(default)' -Value 'URL:Husk Mig'
    Set-ItemProperty -Path $rod -Name 'URL Protocol' -Value ''
    Set-ItemProperty -Path "$rod\shell\open\command" -Name '(default)' -Value ('"' + $lnk.TargetPath + '" -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "' + $MyInvocation.MyCommand.Path + '" -Aabn "%1"')
    Write-Host "Husk Mig starter nu automatisk, når du logger på Windows."
    Write-Host "Genvej: $GenvejSti"
    Start-Process -FilePath $lnk.TargetPath -ArgumentList $lnk.Arguments -WindowStyle Hidden
    exit 0
}
if ($Afinstaller) {
    if (Test-Path -LiteralPath $GenvejSti) { Remove-Item -LiteralPath $GenvejSti -Force }
    foreach ($x in @((Join-Path ([Environment]::GetFolderPath('Desktop')) 'Husk Mig.lnk'), (Join-Path ([Environment]::GetFolderPath('Programs')) 'Husk Mig.lnk'))) {
        if (Test-Path -LiteralPath $x) { Remove-Item -LiteralPath $x -Force }
    }
    Remove-Item -Path 'HKCU:\Software\Classes\huskmig' -Recurse -Force -ErrorAction SilentlyContinue
    Write-Host "Genvejen i Start-mappen er fjernet. Dine data ligger stadig i $DataMappe"
    exit 0
}

foreach ($m in @($DataMappe, $IndbakkeMappe)) {
    if (-not (Test-Path -LiteralPath $m)) { New-Item -ItemType Directory -Path $m | Out-Null }
}

# ---------------------------------------------------------------------
#  Hjælpefunktioner: log, tid, json
# ---------------------------------------------------------------------
function Skriv-Log([string]$tekst) {
    try { Add-Content -LiteralPath $LogFil -Value ('{0}  {1}' -f (Get-Date).ToString('yyyy-MM-dd HH:mm:ss'), $tekst) -Encoding UTF8 } catch {}
}
function Til-Tekst([datetime]$d) { return $d.ToString($TidsFormat, $Inv) }
function Utc-Nu { return (Get-Date).ToUniversalTime().ToString("yyyy-MM-dd'T'HH:mm:ss.fff'Z'", $Inv) }
function Til-Dato($s) {
    # PowerShell 7 laver selv ISO-tekst om til datoer ved indlæsning af json - begge dele accepteres
    if ($s -is [datetime]) { return $s }
    try { return [datetime]::ParseExact([string]$s, $TidsFormat, $Inv) } catch { return (Get-Date) }
}
function Klokken([string]$hhmm, [datetime]$dag) {
    $p = $hhmm.Split(':')
    return $dag.Date.AddHours([int]$p[0]).AddMinutes([int]$p[1])
}
function Naeste-Arbejdsdag([datetime]$d) {
    $n = $d.Date.AddDays(1)
    while ($n.DayOfWeek -eq 'Saturday' -or $n.DayOfWeek -eq 'Sunday') { $n = $n.AddDays(1) }
    return $n
}
function Rund-Op([datetime]$d, [int]$min) {
    $t = $d.AddSeconds(-$d.Second).AddMilliseconds(-$d.Millisecond)
    $rest = $t.Minute % $min
    if ($rest -ne 0) { $t = $t.AddMinutes($min - $rest) }
    return $t
}
function Laes-Json([string]$fil) {
    if (-not (Test-Path -LiteralPath $fil)) { return $null }
    $txt = [IO.File]::ReadAllText($fil, [Text.Encoding]::UTF8)
    if ([string]::IsNullOrWhiteSpace($txt)) { return $null }
    return ($txt | ConvertFrom-Json)
}
function Gem-Json([string]$fil, $obj) {
    $json = ConvertTo-Json -InputObject $obj -Depth 6
    $tmp  = $fil + '.tmp'
    [IO.File]::WriteAllText($tmp, $json, (New-Object Text.UTF8Encoding($false)))
    try {
        if (Test-Path -LiteralPath $fil) { [IO.File]::Replace($tmp, $fil, $null) }
        else { [IO.File]::Move($tmp, $fil) }
    } catch {
        # fx hvis OneDrive holder filen et øjeblik: skriv direkte
        [IO.File]::WriteAllText($fil, $json, (New-Object Text.UTF8Encoding($false)))
        Remove-Item -LiteralPath $tmp -ErrorAction SilentlyContinue
    }
}

# ---------------------------------------------------------------------
#  Indstillinger (indstillinger.json oprettes med standardværdier)
# ---------------------------------------------------------------------
$Standard = [ordered]@{
    genvej               = 'Ctrl+Alt+H'
    morgenKlokken        = '08:00'
    eftermiddagKlokken   = '13:00'
    udsaetMinutter       = 30
    visKalender          = $true
    kalenderDage         = 7
    kalenderMinutterFoer = 10
    visFlagedeMails      = $true
    beholdUdfoerteDage   = 90
    webUrl               = ''      # din Google-webapp (.../exec) - se OPSÆTNING.md
    noegle               = ''      # nøglen fra visMitLink
    appUrl               = 'https://halilbelek.github.io/huskmig/'   # webappen på GitHub Pages
    synkSekunder         = 60
    sendOutlookTilGoogle = $false   # Outlook-kalender og flagede mails bliver på pc'en (Artelia-data forlader ikke pc'en)
}
function Indlaes-Indstillinger {
    $s = [ordered]@{}
    foreach ($k in $Standard.Keys) { $s[$k] = $Standard[$k] }
    try {
        $d = Laes-Json $IndstillingFil
        if ($d) { foreach ($p in $d.PSObject.Properties) { if ($s.Contains($p.Name)) { $s[$p.Name] = $p.Value } } }
    } catch { Skriv-Log "Indstillinger kunne ikke læses: $_" }
    try { Gem-Json $IndstillingFil ([pscustomobject]$s) } catch {}
    return $s
}
$script:S = Indlaes-Indstillinger

# ---------------------------------------------------------------------
#  Påmindelser (opgaver.json)
# ---------------------------------------------------------------------
$Felter = @('id','type','titel','note','fra','tidspunkt','vigtig','entryId','storeId','aftaleStart','link','kilde','oprettet','udfoert','udfoertTid','slettet','opdateret','notificeret','beskidt','lokal')
# felter der sendes til Google (notificeret og beskidt er kun lokale)
$SynkFelter = @('id','type','titel','note','fra','tidspunkt','vigtig','entryId','storeId','aftaleStart','link','kilde','oprettet','udfoert','udfoertTid','slettet','opdateret')

function Ny-Opgave {
    param([string]$type = 'note', [string]$titel = '', [string]$note = '', [string]$fra = '',
          [datetime]$tidspunkt = (Get-Date).AddHours(1), [bool]$vigtig = $false,
          [string]$entryId = '', [string]$storeId = '', [string]$aftaleStart = '')
    return [pscustomobject]@{
        id = [guid]::NewGuid().ToString(); type = $type; titel = $titel; note = $note; fra = $fra
        tidspunkt = (Til-Tekst $tidspunkt); vigtig = $vigtig; entryId = $entryId; storeId = $storeId
        aftaleStart = $aftaleStart; link = ''; kilde = 'pc'; oprettet = (Til-Tekst (Get-Date)); udfoert = $false; udfoertTid = ''
        slettet = $false; opdateret = (Utc-Nu); notificeret = $false; beskidt = $true; lokal = $false
    }
}
function Normaliser($o) {
    $n = Ny-Opgave
    foreach ($f in $Felter) {
        $p = $o.PSObject.Properties[$f]
        if ($p -ne $null -and $p.Value -ne $null) {
            if ($p.Value -is [datetime]) {
                if ($f -eq 'opdateret') { $n.$f = $p.Value.ToUniversalTime().ToString("yyyy-MM-dd'T'HH:mm:ss.fff'Z'", $Inv) } else { $n.$f = Til-Tekst $p.Value }
            } else { $n.$f = $p.Value }
        }
    }
    foreach ($b in 'vigtig', 'udfoert', 'notificeret', 'slettet', 'beskidt', 'lokal') { $v = $n.$b; $n.$b = ($v -eq $true -or $v -eq 'ja' -or $v -eq 'true' -or $v -eq 'True') }
    if (-not $n.type) { $n.type = 'note' }
    return $n
}

$script:Opgaver = New-Object System.Collections.ArrayList
function Indlaes-Opgaver {
    $script:Opgaver.Clear()
    $d = $null
    try { $d = Laes-Json $OpgaveFil }
    catch {
        Skriv-Log "opgaver.json kunne ikke læses: $_"
        Copy-Item -LiteralPath $OpgaveFil -Destination ($OpgaveFil + '.fejl_' + (Get-Date).ToString('yyyyMMdd_HHmmss')) -ErrorAction SilentlyContinue
    }
    $graense = (Get-Date).AddDays(-[int]$script:S.beholdUdfoerteDage)
    $slettetGraense = (Get-Date).AddDays(-30).ToUniversalTime().ToString("yyyy-MM-dd'T'HH:mm:ss.fff'Z'", $Inv)
    if ($d) {
        foreach ($o in @($d)) {
            $n = Normaliser $o
            if ($n.udfoert -and $n.udfoertTid -and (Til-Dato $n.udfoertTid) -lt $graense) { continue }
            if ($n.slettet -and -not $n.beskidt -and $n.opdateret -lt $slettetGraense) { continue }
            if (Er-Arbejde $n) { $n.lokal = $true }
            [void]$script:Opgaver.Add($n)
        }
    }
}
function Gem-Opgaver {
    try { Gem-Json $OpgaveFil @($script:Opgaver) }
    catch { Skriv-Log "Kunne ikke gemme: $_" }
}
function Find-AktivMedEntry([string]$entryId) {
    if (-not $entryId) { return $null }
    foreach ($o in $script:Opgaver) { if (-not $o.udfoert -and -not $o.slettet -and $o.entryId -eq $entryId) { return $o } }
    return $null
}

# Arbejdsdata (Outlook, Teams, Office, Loop ...) forlader aldrig pc'en
$ArbejdsKilder = @('outlook', 'teams', 'loop', 'word', 'excel', 'powerpoint', 'onenote', 'bluebeam', 'pdf', 'browser', 'outlook web')
function Er-Arbejde($o) { return ([string]$o.entryId -ne '') -or ($ArbejdsKilder -contains ([string]$o.kilde).ToLower()) }

# Kaldes ved enhver ændring: tidsstempel + markér til synk
function Aendret($o) { $o.opdateret = Utc-Nu; $o.beskidt = $true }
function Aktiv($o) { return (-not $o.udfoert -and -not $o.slettet) }

# Fletter påmindelser fra Google ind. Den nyeste ændring vinder (feltet opdateret).
function Flet-Ind($liste) {
    $antal = 0
    foreach ($r in @($liste)) {
        if ($r -eq $null) { continue }
        $n = Normaliser $r
        $n.beskidt = $false
        $lok = $null
        foreach ($o in $script:Opgaver) { if ($o.id -eq $n.id) { $lok = $o; break } }
        if ($lok -ne $null -and $lok.lokal) { continue }          # arbejdspåmindelser styres kun her på pc'en
        if ($lok -eq $null) { $n.notificeret = $false; [void]$script:Opgaver.Add($n); $antal++; continue }
        if ([string]$n.opdateret -ge [string]$lok.opdateret) {
            $nyTid = ($n.tidspunkt -ne $lok.tidspunkt)
            foreach ($f in $SynkFelter) { $lok.$f = $n.$f }
            if ($nyTid) { $lok.notificeret = $false }
            if ($n.opdateret -eq $lok.opdateret) { $lok.beskidt = $false }
            $antal++
        }
    }
    return $antal
}

# Forslag til hurtigknapper: liste af @(navn, tidspunkt)
function Forslag-Tider {
    $nu = Get-Date
    $l  = New-Object System.Collections.ArrayList
    [void]$l.Add(@('Om 1 time', (Rund-Op $nu.AddHours(1) 5)))
    $em = Klokken $script:S.eftermiddagKlokken $nu
    if ($em -gt $nu.AddMinutes(30)) { [void]$l.Add(@('I eftermiddag', $em)) }
    [void]$l.Add(@('Næste arbejdsdag', (Klokken $script:S.morgenKlokken (Naeste-Arbejdsdag $nu))))
    [void]$l.Add(@('Om 3 dage', (Klokken $script:S.morgenKlokken $nu.AddDays(3))))
    $dage = (8 - [int]$nu.DayOfWeek) % 7
    if ($dage -eq 0) { $dage = 7 }
    [void]$l.Add(@('Næste mandag', (Klokken $script:S.morgenKlokken $nu.AddDays($dage))))
    return ,$l
}

# Tilstand: hvilke kalenderaftaler der allerede er varslet
$script:KalVarslet = New-Object 'System.Collections.Generic.HashSet[string]'
$script:SidstSynk = ''
function Indlaes-Tilstand {
    try {
        $d = Laes-Json $TilstandFil
        $graense = (Get-Date).Date.AddDays(-2)
        if ($d -and $d.sidstSynk) { $script:SidstSynk = [string]$d.sidstSynk }
        if ($d -and $d.kalenderVarslet) {
            foreach ($k in @($d.kalenderVarslet)) {
                $dele = ([string]$k).Split('|')
                if ($dele.Count -ge 2 -and (Til-Dato $dele[-1]) -ge $graense) { [void]$script:KalVarslet.Add([string]$k) }
            }
        }
    } catch { Skriv-Log "tilstand.json: $_" }
}
function Gem-Tilstand {
    try { Gem-Json $TilstandFil ([pscustomobject]@{ kalenderVarslet = @($script:KalVarslet); sidstSynk = $script:SidstSynk }) } catch {}
}

# ---------------------------------------------------------------------
#  Selvtest (kører uden vinduer:  powershell -File HuskMig.ps1 -Test)
# ---------------------------------------------------------------------
if ($Test) {
    $fejl = 0
    function Tjek($navn, $ok) { if ($ok) { Write-Host "OK    $navn" } else { Write-Host "FEJL  $navn"; $script:fejl++ } }
    $d = Get-Date -Year 2026 -Month 11 -Day 27 -Hour 14 -Minute 7 -Second 33
    Tjek 'Tid frem og tilbage' ((Til-Dato (Til-Tekst $d)).ToString('s') -eq $d.ToString('s'))
    Tjek 'Næste arbejdsdag efter fredag = mandag' ((Naeste-Arbejdsdag $d).DayOfWeek -eq 'Monday')
    Tjek 'Rund op til 5 min' ((Rund-Op $d 5).ToString('HH:mm:ss') -eq '14:10:00')
    Tjek 'Klokken 08:00' ((Klokken '08:00' $d).ToString('HH:mm') -eq '08:00')
    $f = Forslag-Tider
    Tjek 'Forslag giver mindst 4 knapper' ($f.Count -ge 4)
    Tjek 'Alle forslag ligger i fremtiden' (@($f | Where-Object { $_[1] -le (Get-Date) }).Count -eq 0)
    Tjek 'Næste mandag er en mandag' (($f | Where-Object { $_[0] -eq 'Næste mandag' })[1].DayOfWeek -eq 'Monday')
    # gem/indlæs med 0, 1 og 3 opgaver (PowerShell 5.1 har fælder med 1-element-arrays)
    foreach ($antal in 0, 1, 3) {
        $script:Opgaver.Clear()
        for ($i = 1; $i -le $antal; $i++) { [void]$script:Opgaver.Add((Ny-Opgave -type mail -titel "Tilbud æøå ÆØÅ ğüşıöç nr $i" -fra 'Jens' -vigtig ($i -eq 2))) }
        Gem-Opgaver; Indlaes-Opgaver
        Tjek "Gem/indlæs $antal opgaver" ($script:Opgaver.Count -eq $antal)
    }
    Tjek 'Danske og tyrkiske tegn bevares' ($script:Opgaver[0].titel -eq 'Tilbud æøå ÆØÅ ğüşıöç nr 1')
    Tjek 'Vigtig er bool' ($script:Opgaver[1].vigtig -is [bool] -and $script:Opgaver[1].vigtig)
    Tjek 'Find aktiv med EntryID (tom = ingen)' ((Find-AktivMedEntry '') -eq $null)
    # gamle udførte ryddes
    $g = Ny-Opgave -titel 'gammel'; $g.udfoert = $true; $g.udfoertTid = Til-Tekst ((Get-Date).AddDays(-200))
    [void]$script:Opgaver.Add($g); Gem-Opgaver; Indlaes-Opgaver
    Tjek 'Udførte ældre end 90 dage ryddes' (@($script:Opgaver | Where-Object { $_.titel -eq 'gammel' }).Count -eq 0)
    # ukendte/manglende felter i filen
    [IO.File]::WriteAllText($OpgaveFil, '[{"titel":"kun titel","ekstra":1}]', [Text.Encoding]::UTF8)
    Indlaes-Opgaver
    Tjek 'Fil med manglende felter indlæses' ($script:Opgaver.Count -eq 1 -and $script:Opgaver[0].type -eq 'note' -and $script:Opgaver[0].id)
    [void]$script:KalVarslet.Add('ABC|' + (Til-Tekst (Get-Date))); [void]$script:KalVarslet.Add('GAMMEL|' + (Til-Tekst (Get-Date).AddDays(-10)))
    Gem-Tilstand; $script:KalVarslet.Clear(); Indlaes-Tilstand
    Tjek 'Kalender-tilstand: nye bevares, gamle ryddes' ($script:KalVarslet.Count -eq 1)
    # synk-fletning
    $script:Opgaver.Clear()
    $a = Ny-Opgave -titel 'Lokal'; $a.opdateret = '2026-11-29T10:00:00.000Z'; $a.notificeret = $true; [void]$script:Opgaver.Add($a)
    $fjernNy = [pscustomobject]@{ id = $a.id; titel = 'Rettet på mobil'; tidspunkt = '2026-12-01T08:00:00'; opdateret = '2026-11-29T11:00:00.000Z'; vigtig = $true; slettet = $false }
    $fjernGl = [pscustomobject]@{ id = $a.id; titel = 'Gammel'; tidspunkt = '2026-12-02T08:00:00'; opdateret = '2026-11-29T09:00:00.000Z' }
    $helt = [pscustomobject]@{ id = 'ny-fra-mobil'; titel = 'Fra Siri'; tidspunkt = '2026-12-01T09:00:00'; opdateret = '2026-11-29T11:00:00.000Z'; kilde = 'siri'; udfoert = 'ja' }
    [void](Flet-Ind @($fjernGl))
    Tjek 'Synk: ældre ændring fra mobil overskriver ikke' ($script:Opgaver[0].titel -eq 'Lokal')
    [void](Flet-Ind @($fjernNy, $helt))
    Tjek 'Synk: nyere ændring fra mobil vinder' ($script:Opgaver[0].titel -eq 'Rettet på mobil' -and $script:Opgaver[0].vigtig)
    Tjek 'Synk: nyt tidspunkt nulstiller påmindelse' (-not $script:Opgaver[0].notificeret -and -not $script:Opgaver[0].beskidt)
    Tjek 'Synk: ny påmindelse fra mobil tilføjes' ($script:Opgaver.Count -eq 2 -and $script:Opgaver[1].kilde -eq 'siri' -and $script:Opgaver[1].udfoert -eq $true)
    $u = Ny-Opgave; Aendret $u
    Tjek 'Ændring markeres til synk med UTC-tid' ($u.beskidt -and $u.opdateret -match '^\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d\.\d{3}Z$')
    Remove-Item -LiteralPath $DataMappe -Recurse -Force
    Write-Host ''
    if ($fejl -eq 0) { Write-Host 'Alle test bestået.' } else { Write-Host "$fejl test fejlede." }
    exit $fejl
}

# =====================================================================
#  Herfra: Windows-delen (vinduer, bakke-ikon, genvej, Outlook)
# =====================================================================
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[Windows.Forms.Application]::EnableVisualStyles()

# Kun én kørende kopi
$nyInstans = $false
$script:Mutex = New-Object Threading.Mutex($true, 'Local\HuskMig_App', [ref]$nyInstans)
if (-not $nyInstans) {
    # Kører allerede: åbn Husk Mig-vinduet i stedet
    Skriv-Status 'Kører allerede - åbner Husk Mig'
    $wu = [string]$script:S.webUrl; $kk = [string]$script:S.noegle; $au = [string]$script:S.appUrl
    if ($au -and $kk) {
        try { Start-Process -FilePath 'msedge.exe' -ArgumentList ('--app=' + $au + '#k=' + $kk) } catch { Start-Process ($au + '#k=' + $kk) }
        exit 0
    }
    [Windows.Forms.MessageBox]::Show('Husk Mig kører allerede - se ikonet nede ved uret.', $AppNavn) | Out-Null
    exit 0
}

Add-Type -ReferencedAssemblies System.Windows.Forms -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
using System.Windows.Forms;
public class HuskMigGenvej : NativeWindow {
    [DllImport("user32.dll")] static extern bool RegisterHotKey(IntPtr h, int id, uint mod, uint vk);
    [DllImport("user32.dll")] static extern bool UnregisterHotKey(IntPtr h, int id);
    [DllImport("user32.dll")] static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
    [DllImport("user32.dll")] public static extern bool DestroyIcon(IntPtr h);
    [DllImport("dwmapi.dll")] static extern int DwmSetWindowAttribute(IntPtr h, int attr, ref int val, int size);
    public static void MoerkTitel(IntPtr h) { try { int v = 1; DwmSetWindowAttribute(h, 20, ref v, 4); } catch { } }
    public static void Runde(IntPtr h) { try { int v = 2; DwmSetWindowAttribute(h, 33, ref v, 4); } catch { } }
    [DllImport("user32.dll")] static extern short GetAsyncKeyState(int vk);
    [DllImport("user32.dll")] static extern void keybd_event(byte vk, byte scan, uint flags, UIntPtr extra);
    [DllImport("user32.dll")] static extern uint GetClipboardSequenceNumber();
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetWindowText(IntPtr h, System.Text.StringBuilder s, int n);
    public static string ForgrundsTitel() { var sb = new System.Text.StringBuilder(512); GetWindowText(GetForegroundWindow(), sb, 512); return sb.ToString(); }
    public static uint KlipNr() { return GetClipboardSequenceNumber(); }
    public static void VentPaaSlip() {
        for (int i = 0; i < 60; i++) {
            if ((GetAsyncKeyState(0x11) & 0x8000) == 0 && (GetAsyncKeyState(0x12) & 0x8000) == 0 &&
                (GetAsyncKeyState(0x10) & 0x8000) == 0 && (GetAsyncKeyState(0x5B) & 0x8000) == 0) return;
            System.Threading.Thread.Sleep(25);
        }
    }
    public static void SendCtrlC() {
        keybd_event(0x11, 0, 0, UIntPtr.Zero); keybd_event(0x43, 0, 0, UIntPtr.Zero);
        keybd_event(0x43, 0, 2, UIntPtr.Zero); keybd_event(0x11, 0, 2, UIntPtr.Zero);
    }
    public event EventHandler Trykket;
    public bool Registreret;
    public HuskMigGenvej(uint mod, uint vk) {
        CreateHandle(new CreateParams());
        Registreret = RegisterHotKey(this.Handle, 1, mod | 0x4000, vk);
    }
    protected override void WndProc(ref Message m) {
        if (m.Msg == 0x0312 && Trykket != null) { Trykket(this, EventArgs.Empty); }
        base.WndProc(ref m);
    }
    public void Frigiv() { UnregisterHotKey(this.Handle, 1); DestroyHandle(); }
    public static string ForgrundsProces() {
        uint pid;
        GetWindowThreadProcessId(GetForegroundWindow(), out pid);
        try { return System.Diagnostics.Process.GetProcessById((int)pid).ProcessName; } catch { return ""; }
    }
}
'@

$script:Skrift     = New-Object Drawing.Font('Segoe UI', 9)
$script:SkriftFed  = New-Object Drawing.Font('Segoe UI', 9, [Drawing.FontStyle]::Bold)
$script:SkriftStor = New-Object Drawing.Font('Segoe UI', 11, [Drawing.FontStyle]::Bold)
$script:SkriftUdf  = New-Object Drawing.Font('Segoe UI', 9, [Drawing.FontStyle]::Strikeout)
function Farve([string]$hex) { return [Drawing.ColorTranslator]::FromHtml($hex) }
# Mørkt tema - samme farver som webappen
$script:C = @{
    bg = (Farve '#0b0f1a'); flade = (Farve '#141a2a'); flade2 = (Farve '#1d2538'); kant = (Farve '#2a3350')
    tekst = (Farve '#e8ecf8'); svag = (Farve '#8b95b3')
    roed = (Farve '#ff4d6d'); cyan = (Farve '#22d3ee'); violet = (Farve '#a78bfa'); groen = (Farve '#34d399'); gul = (Farve '#fbbf24'); graa = (Farve '#64748b')
}
$script:Blaa  = $script:C.violet
$script:Roed  = $script:C.roed
$script:Groen = $script:C.groen
function Moerk-Form($f) {
    $f.BackColor = $script:C.bg; $f.ForeColor = $script:C.tekst
    $f.Add_HandleCreated({ param($s, $e) [HuskMigGenvej]::MoerkTitel($s.Handle) })
}
function Moerk-Knap($b, $farve = $null, [switch]$Fyldt) {
    $b.FlatStyle = 'Flat'; $b.Cursor = [Windows.Forms.Cursors]::Hand
    $b.FlatAppearance.BorderSize = 1
    if ($Fyldt -and $farve) {
        $b.BackColor = $farve; $b.ForeColor = $script:C.bg; $b.FlatAppearance.BorderColor = $farve
        $b.FlatAppearance.MouseOverBackColor = [Drawing.Color]::FromArgb(230, $farve)
    } else {
        $b.BackColor = $script:C.flade2; $b.ForeColor = $(if ($farve) { $farve } else { $script:C.tekst })
        $b.FlatAppearance.BorderColor = $(if ($farve) { $farve } else { $script:C.kant })
        $b.FlatAppearance.MouseOverBackColor = $script:C.kant
    }
}
function Moerk-Felt($t) { $t.BackColor = $script:C.flade2; $t.ForeColor = $script:C.tekst; $t.BorderStyle = 'FixedSingle' }
$script:Synk = @{ job = $null; koe = (New-Object System.Collections.Queue); fejl = ''; sidst = $null; sendt = @{} }
$script:Aftaler    = New-Object System.Collections.ArrayList
$script:Flagede    = New-Object System.Collections.ArrayList
$script:PopKoe     = New-Object System.Collections.Queue
$script:PopAaben   = $null
$script:IkonAntal  = -1
$script:IkonHandle = [IntPtr]::Zero
$script:IDialog    = $null

function Type-Navn([string]$t) {
    switch ($t) { 'mail' { 'Mail' } 'aftale' { 'Aftale' } 'opgave' { 'Opgave' } 'besked' { 'Besked' } default { 'Note' } }
}
function Vis-Tid([datetime]$t) { return $t.ToString('ddd d. MMM  HH:mm', $Dk) }

function Lav-Ikon([int]$antal) {
    $bmp = New-Object Drawing.Bitmap 32, 32
    $g = [Drawing.Graphics]::FromImage($bmp)
    $g.SmoothingMode = 'AntiAlias'; $g.TextRenderingHint = 'AntiAliasGridFit'
    $c1 = $script:C.cyan; $c2 = $script:C.violet
    if ($antal -gt 0) { $c1 = $script:C.roed; $c2 = (Farve '#ff8a3d') }
    $pensel = New-Object Drawing.Drawing2D.LinearGradientBrush((New-Object Drawing.Rectangle(0, 0, 32, 32)), $c1, $c2, 45)
    $g.FillEllipse($pensel, 1, 1, 30, 30)
    $tekst = 'H'
    if ($antal -gt 9) { $tekst = '9+' } elseif ($antal -gt 0) { $tekst = [string]$antal }
    $font = New-Object Drawing.Font('Segoe UI', 15, [Drawing.FontStyle]::Bold, [Drawing.GraphicsUnit]::Pixel)
    $sf = New-Object Drawing.StringFormat; $sf.Alignment = 'Center'; $sf.LineAlignment = 'Center'
    $g.DrawString($tekst, $font, [Drawing.Brushes]::White, (New-Object Drawing.RectangleF(0, 1, 32, 32)), $sf)
    $g.Dispose()
    $h = $bmp.GetHicon(); $bmp.Dispose()
    return @([Drawing.Icon]::FromHandle($h), $h)
}

# ---------------------------------------------------------------------
#  Outlook (kun lokalt via Outlooks egen COM-grænseflade)
# ---------------------------------------------------------------------
function Hent-Outlook {
    try { return [Runtime.InteropServices.Marshal]::GetActiveObject('Outlook.Application') } catch { return $null }
}

function Aftale-Felter($a, $r) {
    $start = [datetime]$a.Start
    $r.aftaleStart = Til-Tekst $start
    try { $r.fra = [string]$a.Location } catch {}
    $nu = Get-Date
    $dagenFoer = Klokken $script:S.morgenKlokken $start.AddDays(-1)
    if ($dagenFoer -gt $nu.AddHours(1)) { $r.tid = $dagenFoer }
    else {
        $r.tid = $start.AddMinutes(-[int]$script:S.kalenderMinutterFoer)
        if ($r.tid -le $nu) { $r.tid = Rund-Op $nu.AddMinutes(15) 5 }
    }
}

function Fra-OutlookElement($item) {
    $r = @{ type = 'note'; titel = ''; fra = ''; entryId = ''; storeId = ''; aftaleStart = ''; tid = (Rund-Op (Get-Date).AddHours(1) 5) }
    $k = 0
    try { $k = [int]$item.Class } catch {}
    try { $r.titel = [string]$item.Subject } catch {}
    try { $r.entryId = [string]$item.EntryID } catch {}
    try { $r.storeId = [string]$item.Parent.StoreID } catch {}
    switch ($k) {
        43 {  # mail
            $r.type = 'mail'
            $r.tid  = Klokken $script:S.morgenKlokken (Naeste-Arbejdsdag (Get-Date))
            $erSendt = $false
            try { $erSendt = ($item.Parent.EntryID -eq $item.Session.GetDefaultFolder(5).EntryID) } catch {}
            if ($erSendt) { try { $r.fra = 'Til: ' + [string]$item.To } catch {}; $r.note = 'Venter på svar' }
            else { try { $r.fra = [string]$item.SenderName } catch {} }
        }
        26 { $r.type = 'aftale'; Aftale-Felter $item $r }               # aftale
        53 {                                                             # mødeindkaldelse
            $r.type = 'aftale'
            try { $a = $item.GetAssociatedAppointment($false); if ($a) { Aftale-Felter $a $r } } catch {}
        }
        48 {                                                             # Outlook-opgave
            $r.type = 'opgave'
            try { $dd = [datetime]$item.DueDate; if ($dd.Year -lt 4000) { $r.tid = Klokken $script:S.morgenKlokken $dd } } catch {}
        }
        default { if ($r.titel) { $r.type = 'mail' } }
    }
    return $r
}

function Outlook-Valgt {
    $ol = Hent-Outlook
    if (-not $ol) { return $null }
    $item = $null
    try {
        $w = $ol.ActiveWindow()
        if ($w -ne $null) {
            if ($w.Class -eq 35) { $item = $w.CurrentItem }                                   # åbent element
            elseif ($w.Class -eq 34 -and $w.Selection.Count -ge 1) { $item = $w.Selection.Item(1) }  # markeret i listen
        }
    } catch { Skriv-Log "Outlook-valg: $_" }
    if (-not $item) { return $null }
    return (Fra-OutlookElement $item)
}

function Aabn-IOutlook([string]$entryId, [string]$storeId) {
    if (-not $entryId) {
        [Windows.Forms.MessageBox]::Show('Denne påmindelse er ikke knyttet til en mail eller aftale i Outlook.', $AppNavn) | Out-Null
        return
    }
    $ol = Hent-Outlook
    if (-not $ol) {
        [Windows.Forms.MessageBox]::Show('Outlook kører ikke. Start Outlook og prøv igen.', $AppNavn) | Out-Null
        return
    }
    try {
        $ns = $ol.GetNamespace('MAPI')
        if ($storeId) { $e = $ns.GetItemFromID($entryId, $storeId) } else { $e = $ns.GetItemFromID($entryId) }
        $e.Display()
    } catch {
        [Windows.Forms.MessageBox]::Show('Elementet blev ikke fundet i Outlook. Det er måske slettet eller flyttet til en anden postkasse/arkiv.', $AppNavn) | Out-Null
    }
}

function Hent-Aftaler {
    $res = New-Object System.Collections.ArrayList
    if (-not $script:S.visKalender) { return ,$res }
    $ol = Hent-Outlook
    if (-not $ol) { return ,$res }
    try {
        $items = $ol.GetNamespace('MAPI').GetDefaultFolder(9).Items
        $items.Sort('[Start]')
        $items.IncludeRecurrences = $true
        $nu  = Get-Date
        $til = $nu.Date.AddDays([int]$script:S.kalenderDage + 1)
        $filter = "[Start] < '" + $til.ToString('g') + "' AND [End] > '" + $nu.ToString('g') + "'"
        $r = $items.Restrict($filter)
        $e = $r.GetFirst(); $n = 0
        while ($e -ne $null -and $n -lt 300) {
            $n++
            try {
                $afslaaet = $false
                try { $afslaaet = ($e.ResponseStatus -eq 4) } catch {}
                if (-not $afslaaet) {
                    $start = [datetime]$e.Start
                    [void]$res.Add([pscustomobject]@{
                        titel = [string]$e.Subject; sted = [string]$e.Location; start = $start; slut = [datetime]$e.End
                        heldag = [bool]$e.AllDayEvent; entryId = [string]$e.EntryID; storeId = ''
                        noegle = ([string]$e.EntryID + '|' + (Til-Tekst $start))
                    })
                }
            } catch {}
            $e = $r.GetNext()
        }
    } catch { Skriv-Log "Kalender: $_" }
    return ,$res
}

function Hent-FlagedeMails {
    $res = New-Object System.Collections.ArrayList
    if (-not $script:S.visFlagedeMails) { return ,$res }
    $ol = Hent-Outlook
    if (-not $ol) { return ,$res }
    try {
        $inbox = $ol.GetNamespace('MAPI').GetDefaultFolder(6)
        $storeId = [string]$inbox.StoreID
        $r = $inbox.Items.Restrict('[FlagStatus] = 2')
        $e = $r.GetFirst(); $n = 0
        while ($e -ne $null -and $n -lt 100) {
            $n++
            try {
                if ($e.Class -eq 43) {
                    $forfald = $null
                    try { $dd = [datetime]$e.TaskDueDate; if ($dd.Year -lt 4000) { $forfald = $dd } } catch {}
                    [void]$res.Add([pscustomobject]@{
                        titel = [string]$e.Subject; fra = [string]$e.SenderName; modtaget = [datetime]$e.ReceivedTime
                        forfald = $forfald; entryId = [string]$e.EntryID; storeId = $storeId
                    })
                }
            } catch {}
            $e = $r.GetNext()
        }
    } catch { Skriv-Log "Flagede mails: $_" }
    return ,$res
}

function Opdater-FraOutlook {
    $script:Aftaler = Hent-Aftaler
    $script:Flagede = Hent-FlagedeMails
    Opdater-Liste
    if ($script:S.sendOutlookTilGoogle -eq $true -and (Synk-Slaaet-Til) -and (Hent-Outlook) -and -not $script:Synk.koe.Contains('outlook')) { $script:Synk.koe.Enqueue('outlook') }
}

# ---------------------------------------------------------------------
#  Dialog: ny / ret påmindelse
# ---------------------------------------------------------------------
function Ny-Label([string]$tekst, [int]$x, [int]$y, [int]$b = 496) {
    $l = New-Object Windows.Forms.Label
    $l.Text = $tekst; $l.SetBounds($x, $y, $b, 18); $l.AutoEllipsis = $true
    $l.ForeColor = $script:C.svag; $l.BackColor = [Drawing.Color]::Transparent
    return $l
}

function Dlg-Knap([string]$tekst, [int]$w, [int]$h) {
    $b = New-Object Windows.Forms.Button
    $b.Text = $tekst; $b.Size = New-Object Drawing.Size($w, $h); $b.Margin = New-Object Windows.Forms.Padding(0, 0, 6, 6)
    $b.FlatStyle = 'Flat'; $b.FlatAppearance.BorderSize = 1; $b.FlatAppearance.BorderColor = $script:C.kant
    $b.BackColor = $script:C.flade2; $b.ForeColor = $script:C.tekst; $b.Cursor = [Windows.Forms.Cursors]::Hand
    $b.FlatAppearance.MouseOverBackColor = $script:C.kant
    return $b
}
function Dlg-Marker($b, [bool]$valgt, $farve) {
    if ($valgt) { $b.BackColor = $farve; $b.ForeColor = $script:C.bg; $b.FlatAppearance.BorderColor = $farve; $b.FlatAppearance.MouseOverBackColor = $farve }
    else { $b.BackColor = $script:C.flade2; $b.ForeColor = $script:C.tekst; $b.FlatAppearance.BorderColor = $script:C.kant; $b.FlatAppearance.MouseOverBackColor = $script:C.kant }
}
$script:DagNavn = @('Søn', 'Man', 'Tir', 'Ons', 'Tor', 'Fre', 'Lør')
function Dlg-Opdater($st) {
    $t = $st.tid
    foreach ($b in $st.dage) { Dlg-Marker $b ($b.Tag.dato.Date -eq $t.Date) $script:C.cyan }
    foreach ($b in $st.tider) { Dlg-Marker $b ($b.Tag.t -eq $t.TimeOfDay) $script:C.violet }
    $dagTekst = $t.ToString('dddd d. MMMM', $Dk)
    $dage = ($t.Date - (Get-Date).Date).Days
    if ($dage -eq 0) { $dagTekst = 'I dag, ' + $t.ToString('d. MMMM', $Dk) } elseif ($dage -eq 1) { $dagTekst = 'I morgen, ' + $t.ToString('d. MMMM', $Dk) }
    $dagTekst = $dagTekst.Substring(0, 1).ToUpper() + $dagTekst.Substring(1)
    $st.dag.Text = $dagTekst
    $st.klok.Text = $t.ToString('HH:mm', $Inv)
    if ($t -le (Get-Date)) { $st.rel.Text = 'ligger i fortiden'; $st.rel.ForeColor = $script:C.roed }
    else { $st.rel.Text = (Relativ $t); $st.rel.ForeColor = $script:C.svag }
    Dlg-Marker $st.vigKnap $st.vigtig $script:C.roed
}

function Vis-Dialog($o, [bool]$nyt) {
    # kun én dialog ad gangen (genvejen kan trykkes igen, mens en dialog er åben)
    if ($script:IDialog -ne $null -and -not $script:IDialog.IsDisposed) { $script:IDialog.Activate(); return $false }
    $FormBredde = 620
    $f = New-Object Windows.Forms.Form
    $script:IDialog = $f
    $f.Text = $AppNavn
    $f.FormBorderStyle = 'FixedSingle'; $f.MaximizeBox = $false; $f.MinimizeBox = $false
    $f.StartPosition = 'CenterScreen'; $f.TopMost = $true; $f.Font = New-Object Drawing.Font('Segoe UI', 9.5)
    $f.ShowInTaskbar = $true; $f.Icon = $script:AppIkon; $f.KeyPreview = $true
    Moerk-Form $f
    $f.Add_HandleCreated({ param($s, $e) [HuskMigGenvej]::Runde($s.Handle) })

    $st = @{ tid = (Til-Dato $o.tidspunkt); vigtig = [bool]$o.vigtig; dage = @(); tider = @() }
    $st.tid = $st.tid.AddSeconds(-$st.tid.Second)

    # farvebånd + overskrift
    $baand = New-Object Windows.Forms.Panel; $baand.SetBounds(0, 0, $FormBredde, 4); $baand.BackColor = $script:C.cyan; $f.Controls.Add($baand)
    $ikonL = New-Object Windows.Forms.Label
    $ikonL.Text = $(if ($nyt) { '🔔' } else { '✏️' }); $ikonL.Font = New-Object Drawing.Font('Segoe UI Emoji', 15)
    $ikonL.SetBounds(16, 14, 38, 34); $ikonL.TextAlign = 'MiddleCenter'; $f.Controls.Add($ikonL)
    $over = New-Object Windows.Forms.Label
    $over.Text = $(if ($nyt) { 'Ny påmindelse' } else { 'Ret påmindelse' })
    $over.Font = New-Object Drawing.Font('Segoe UI Semibold', 14); $over.ForeColor = $script:C.tekst
    $over.SetBounds(54, 16, 400, 30); $f.Controls.Add($over)
    $y = 54

    $info = ''
    if ($o.type -eq 'aftale' -and $o.aftaleStart) { $info = '●  Aftale ' + (Vis-Tid (Til-Dato $o.aftaleStart)); if ($o.fra) { $info += '   ·   ' + $o.fra } }
    elseif ($o.fra) { $info = '●  ' + $o.fra }
    if ($o.entryId) { $info += '   ·   åbnes i Outlook' } elseif ([string]$o.link -match '^https?://') { $info += '   ·   med link' }
    if (Er-Arbejde $o) { $info += '   ·   kun på denne pc' }
    if ($info) {
        $li = New-Object Windows.Forms.Label; $li.Text = $info; $li.ForeColor = $script:C.violet; $li.SetBounds(20, $y, $FormBredde - 40, 20); $li.AutoEllipsis = $true
        $f.Controls.Add($li); $y += 26
    }

    $tTitel = New-Object Windows.Forms.TextBox
    $tTitel.Font = New-Object Drawing.Font('Segoe UI', 12.5); $tTitel.SetBounds(20, $y, $FormBredde - 40, 32); $tTitel.Text = $o.titel
    Moerk-Felt $tTitel; $f.Controls.Add($tTitel); $y += 40

    $tNote = New-Object Windows.Forms.TextBox
    $tNote.Multiline = $true; $tNote.AcceptsReturn = $true; $tNote.ScrollBars = 'Vertical'
    $tNote.SetBounds(20, $y, $FormBredde - 40, 42); $tNote.Text = $o.note; Moerk-Felt $tNote; $tNote.ForeColor = (Farve '#b4bdd6')
    $f.Controls.Add($tNote); $y += 54

    # ---- hvornår: stort sammendrag ----
    $kort = New-Object Windows.Forms.Panel; $kort.SetBounds(20, $y, $FormBredde - 40, 62); $kort.BackColor = $script:C.flade
    $f.Controls.Add($kort)
    $ur = New-Object Windows.Forms.Label; $ur.Text = '⏰'; $ur.Font = New-Object Drawing.Font('Segoe UI Emoji', 20); $ur.SetBounds(10, 8, 46, 46); $ur.TextAlign = 'MiddleCenter'
    $kort.Controls.Add($ur)
    $st.dag = New-Object Windows.Forms.Label; $st.dag.Font = New-Object Drawing.Font('Segoe UI Semibold', 13); $st.dag.ForeColor = $script:C.tekst; $st.dag.SetBounds(62, 8, 300, 26)
    $st.rel = New-Object Windows.Forms.Label; $st.rel.ForeColor = $script:C.svag; $st.rel.SetBounds(63, 35, 300, 20)
    $minus = Dlg-Knap '−15' 46 34; $minus.Location = New-Object Drawing.Point(($FormBredde - 40 - 216), 14); $minus.Tag = -15
    $st.klok = New-Object Windows.Forms.Label; $st.klok.Font = New-Object Drawing.Font('Segoe UI Semibold', 20); $st.klok.ForeColor = $script:C.cyan
    $st.klok.SetBounds(($FormBredde - 40 - 166), 10, 110, 42); $st.klok.TextAlign = 'MiddleCenter'
    $plus = Dlg-Knap '+15' 46 34; $plus.Location = New-Object Drawing.Point(($FormBredde - 40 - 54), 14); $plus.Tag = 15
    foreach ($k in @($minus, $plus)) {
        $k.Add_Click({ param($s, $e) $stt = $s.FindForm().Tag; $stt.tid = $stt.tid.AddMinutes([int]$s.Tag); Dlg-Opdater $stt })
    }
    $kort.Controls.AddRange(@($st.dag, $st.rel, $minus, $st.klok, $plus))
    $y += 72

    # ---- hurtigvalg ----
    $lh = Ny-Label 'HURTIGT' 20 $y 200; $lh.Font = $script:SkriftFed; $lh.ForeColor = $script:C.svag; $f.Controls.Add($lh); $y += 20
    $p1 = New-Object Windows.Forms.FlowLayoutPanel; $p1.SetBounds(20, $y, $FormBredde - 34, 40); $p1.WrapContents = $false
    $nu = Get-Date
    $hurtig = New-Object System.Collections.ArrayList
    [void]$hurtig.Add(@('+15 min', (Rund-Op $nu.AddMinutes(15) 5)))
    [void]$hurtig.Add(@('+1 time', (Rund-Op $nu.AddHours(1) 5)))
    $em = Klokken $script:S.eftermiddagKlokken $nu; if ($em -gt $nu.AddMinutes(20)) { [void]$hurtig.Add(@('I eftermiddag', $em)) }
    $af = Klokken '19:00' $nu; if ($af -gt $nu.AddMinutes(20)) { [void]$hurtig.Add(@('I aften', $af)) }
    [void]$hurtig.Add(@('Næste arbejdsdag', (Klokken $script:S.morgenKlokken (Naeste-Arbejdsdag $nu))))
    $dm = (8 - [int]$nu.DayOfWeek) % 7; if ($dm -eq 0) { $dm = 7 }
    [void]$hurtig.Add(@('Næste mandag', (Klokken $script:S.morgenKlokken $nu.AddDays($dm))))
    foreach ($h in $hurtig) {
        $b = Dlg-Knap $h[0] 10 32; $b.AutoSize = $true; $b.AutoSizeMode = 'GrowOnly'; $b.Padding = New-Object Windows.Forms.Padding(6, 0, 6, 0)
        $b.Tag = $h[1]; $b.ForeColor = (Farve '#d8ccff'); $b.FlatAppearance.BorderColor = (Farve '#4b3f7a')
        $b.Add_Click({ param($s, $e) $stt = $s.FindForm().Tag; $stt.tid = [datetime]$s.Tag; Dlg-Opdater $stt })
        $p1.Controls.Add($b)
    }
    $f.Controls.Add($p1); $y += 44

    # ---- dag ----
    $ld = Ny-Label 'DAG' 20 $y 200; $ld.Font = $script:SkriftFed; $ld.ForeColor = $script:C.svag; $f.Controls.Add($ld); $y += 20
    $p2 = New-Object Windows.Forms.FlowLayoutPanel; $p2.SetBounds(20, $y, $FormBredde - 34, 58); $p2.WrapContents = $false
    $flise = New-Object Drawing.Font('Segoe UI', 8.75)
    for ($i = 0; $i -lt 7; $i++) {
        $d = (Get-Date).Date.AddDays($i)
        $navn = $script:DagNavn[[int]$d.DayOfWeek]
        if ($i -eq 0) { $navn = 'I dag' } elseif ($i -eq 1) { $navn = 'I morgen' }
        $b = Dlg-Knap ($navn + "`n" + $d.ToString('d. MMM', $Dk).TrimEnd('.')) 66 52; $b.Font = $flise
        $b.Tag = @{ dato = $d }
        if ($d.DayOfWeek -eq 'Saturday' -or $d.DayOfWeek -eq 'Sunday') { $b.ForeColor = $script:C.svag }
        $b.Add_Click({ param($s, $e) $stt = $s.FindForm().Tag; $stt.tid = $s.Tag.dato.Date + $stt.tid.TimeOfDay; Dlg-Opdater $stt })
        $p2.Controls.Add($b); $st.dage += $b
    }
    $anden = Dlg-Knap "Anden`ndato ▾" 66 52; $anden.Font = $flise; $anden.ForeColor = $script:C.svag
    $anden.Add_Click({
        param($s, $e)
        $hoved = $s.FindForm(); $stt = $hoved.Tag
        $k = New-Object Windows.Forms.Form
        $k.FormBorderStyle = 'FixedToolWindow'; $k.Text = 'Vælg dato'; $k.StartPosition = 'Manual'; $k.TopMost = $true; $k.ShowInTaskbar = $false
        $mc = New-Object Windows.Forms.MonthCalendar; $mc.MaxSelectionCount = 1; $mc.SetDate($stt.tid.Date); $mc.MinDate = (Get-Date).Date
        $mc.ShowWeekNumbers = $true; $mc.FirstDayOfWeek = 'Monday'
        $k.ClientSize = $mc.Size; $k.Controls.Add($mc)
        $pt = $s.PointToScreen((New-Object Drawing.Point(0, $s.Height)))
        $k.Location = $pt; $k.Tag = @{ st = $stt; mc = $mc }
        $mc.Tag = $k
        $mc.Add_DateSelected({ param($ss, $ee) $kk = $ss.Tag; $s2 = $kk.Tag.st; $s2.tid = $ee.Start.Date + $s2.tid.TimeOfDay; Dlg-Opdater $s2; $kk.Close() })
        [void]$k.ShowDialog($hoved); $k.Dispose()
    })
    $p2.Controls.Add($anden)
    $f.Controls.Add($p2); $y += 62

    # ---- klokkeslæt ----
    $lt = Ny-Label 'KLOKKESLÆT' 20 $y 200; $lt.Font = $script:SkriftFed; $lt.ForeColor = $script:C.svag; $f.Controls.Add($lt); $y += 20
    $p3 = New-Object Windows.Forms.FlowLayoutPanel; $p3.SetBounds(20, $y, $FormBredde - 34, 40); $p3.WrapContents = $false
    foreach ($k in @('07:00', '08:00', '09:00', '10:00', '12:00', '13:00', '15:00', '17:00', '19:00', '21:00')) {
        $b = Dlg-Knap $k 52 32; $b.Font = $flise; $b.Tag = @{ t = [timespan]::Parse($k) }
        $b.Add_Click({ param($s, $e) $stt = $s.FindForm().Tag; $stt.tid = $stt.tid.Date + $s.Tag.t; Dlg-Opdater $stt })
        $p3.Controls.Add($b); $st.tider += $b
    }
    $f.Controls.Add($p3); $y += 50

    # ---- bund ----
    $linje = New-Object Windows.Forms.Panel; $linje.SetBounds(0, $y, $FormBredde, 1); $linje.BackColor = $script:C.kant; $f.Controls.Add($linje); $y += 14
    $st.vigKnap = Dlg-Knap '!  Vigtig' 96 36; $st.vigKnap.Location = New-Object Drawing.Point(20, $y)
    $st.vigKnap.Add_Click({ param($s, $e) $stt = $s.FindForm().Tag; $stt.vigtig = -not $stt.vigtig; Dlg-Opdater $stt })
    $f.Controls.Add($st.vigKnap)
    $bUdklip = Dlg-Knap 'Indsæt tekst' 110 36; $bUdklip.Location = New-Object Drawing.Point(122, $y)
    $bUdklip.Tag = @{ titel = $tTitel; note = $tNote }
    $bUdklip.Add_Click({
        param($s, $e)
        $txt = ''
        try { $txt = [Windows.Forms.Clipboard]::GetText() } catch {}
        if (-not $txt) { return }
        if (-not $s.Tag.titel.Text) { $s.Tag.titel.Text = ($txt.Trim() -split "`r?`n")[0] }
        else { $s.Tag.note.Text = ($s.Tag.note.Text + "`r`n" + $txt.Trim()).Trim() }
    })
    $f.Controls.Add($bUdklip)
    $annuller = Dlg-Knap 'Annuller' 100 36; $annuller.Location = New-Object Drawing.Point(($FormBredde - 20 - 100 - 130), $y); $annuller.DialogResult = 'Cancel'
    $ok = Dlg-Knap 'Gem  ⏎' 120 36; $ok.Location = New-Object Drawing.Point(($FormBredde - 20 - 120), $y); $ok.DialogResult = 'OK'
    $ok.Font = New-Object Drawing.Font('Segoe UI Semibold', 10.5); Dlg-Marker $ok $true $script:C.cyan
    $f.Controls.Add($annuller); $f.Controls.Add($ok)
    $f.AcceptButton = $ok; $f.CancelButton = $annuller
    $f.ClientSize = New-Object Drawing.Size($FormBredde, ($y + 52))

    $st.titelFelt = $tTitel
    $f.Tag = $st
    Dlg-Opdater $st
    $f.Add_Shown({ param($s, $e) $s.Activate(); $s.Tag.titelFelt.Focus(); $s.Tag.titelFelt.SelectionStart = $s.Tag.titelFelt.Text.Length })

    try { $svar = $f.ShowDialog() } finally { $script:IDialog = $null }
    $gemt = $false
    if ($svar -eq [Windows.Forms.DialogResult]::OK) {
        $titel = $tTitel.Text.Trim()
        if (-not $titel) { $titel = '(uden titel)' }
        $nyTid = $st.tid
        $o.titel = $titel; $o.note = $tNote.Text.Trim(); $o.vigtig = [bool]$st.vigtig
        if ((Til-Tekst $nyTid) -ne $o.tidspunkt) { $o.notificeret = $false }
        $o.tidspunkt = Til-Tekst $nyTid
        Aendret $o
        $gemt = $true
    }
    $f.Dispose()
    return $gemt
}

function Ny-FraData($d) {
    $eks = Find-AktivMedEntry $d.entryId
    if ($eks) {
        if (Vis-Dialog $eks $false) { Gem-Opgaver; Opdater-Alt; Start-Synk }
        return
    }
    $o = Ny-Opgave -type $d.type -titel $d.titel -fra $d.fra -tidspunkt $d.tid -entryId $d.entryId -storeId $d.storeId -aftaleStart $d.aftaleStart
    if ($d.ContainsKey('note') -and $d.note) { $o.note = $d.note }
    if ($d.ContainsKey('link') -and $d.link) { $o.link = [string]$d.link }
    if ($d.ContainsKey('kilde') -and $d.kilde) { $o.kilde = [string]$d.kilde } elseif ($d.entryId) { $o.kilde = 'outlook' }
    $o.lokal = (Er-Arbejde $o)
    if (Vis-Dialog $o $true) { [void]$script:Opgaver.Add($o); Gem-Opgaver; Opdater-Alt; Start-Synk }
}
function Ny-Note {
    $o = Ny-Opgave -type 'note' -tidspunkt (Rund-Op (Get-Date).AddHours(1) 5)
    if (Vis-Dialog $o $true) { [void]$script:Opgaver.Add($o); Gem-Opgaver; Opdater-Alt; Start-Synk }
}
function Ny-FraOutlook {
    $d = Outlook-Valgt
    if ($d) { Ny-FraData $d }
    else {
        [Windows.Forms.MessageBox]::Show("Marker en mail eller aftale i Outlook først (eller tryk $($script:S.genvej) inde fra Outlook).", $AppNavn) | Out-Null
    }
}

# ---------------------------------------------------------------------
#  Handlinger på påmindelser
# ---------------------------------------------------------------------
function Udsaet($o, [datetime]$tid) {
    $o.tidspunkt = Til-Tekst $tid; $o.notificeret = $false; Aendret $o
    Gem-Opgaver; Opdater-Alt; Start-Synk
}
function Udsaet-Valg($o, [string]$valg) {
    $nu = Get-Date
    switch ($valg) {
        '15'      { Udsaet $o (Rund-Op $nu.AddMinutes(15) 5) }
        '30'      { Udsaet $o (Rund-Op $nu.AddMinutes(30) 5) }
        '60'      { Udsaet $o (Rund-Op $nu.AddHours(1) 5) }
        'morgen'  { Udsaet $o (Klokken $script:S.morgenKlokken (Naeste-Arbejdsdag $nu)) }
        'mandag'  { $dage = (8 - [int]$nu.DayOfWeek) % 7; if ($dage -eq 0) { $dage = 7 }; Udsaet $o (Klokken $script:S.morgenKlokken $nu.AddDays($dage)) }
        'vaelg'   { if (Vis-Dialog $o $false) { Gem-Opgaver; Opdater-Alt; Start-Synk } }
    }
}
function Marker-Udfoert($o) {
    $o.udfoert = $true; $o.udfoertTid = Til-Tekst (Get-Date); Aendret $o
    Gem-Opgaver; Opdater-Alt; Start-Synk
}
function Fortryd-Udfoert($o) {
    $o.udfoert = $false; $o.udfoertTid = ''; Aendret $o
    Gem-Opgaver; Opdater-Alt; Start-Synk
}
function Slet-Opgave($o) {
    $svar = [Windows.Forms.MessageBox]::Show("Slet påmindelsen `"$($o.titel)`"?`n`nDet kan ikke fortrydes. (Brug 'Udført', hvis du bare er færdig.)", $AppNavn, 'YesNo', 'Question')
    if ($svar -eq 'Yes') { $o.slettet = $true; Aendret $o; Gem-Opgaver; Opdater-Alt; Start-Synk }
}

# ---------------------------------------------------------------------
#  Popup-påmindelse (nederst til højre, altid øverst)
# ---------------------------------------------------------------------
function Vis-NaestePopup {
    if ($script:PopAaben -ne $null -and -not $script:PopAaben.IsDisposed) { return }
    while ($script:PopKoe.Count -gt 0) {
        $p = $script:PopKoe.Dequeue()
        if ($p.kind -eq 'opgave' -and (-not (Aktiv $p.obj) -or -not $script:Opgaver.Contains($p.obj))) { continue }
        Lav-Popup $p
        return
    }
}

function Ikon-For($o) {
    switch ([string]$o.kilde) { 'teams' { return '💬' } 'loop' { return '🔁' } 'word' { return '📄' } 'excel' { return '📊' } 'siri' { return '🎙️' } 'mail' { return '📨' } }
    switch ([string]$o.type) { 'mail' { return '✉️' } 'aftale' { return '📅' } 'besked' { return '💬' } 'opgave' { return '✅' } default { return '📝' } }
}
function Kilde-Navn($o) {
    switch ([string]$o.kilde) { 'teams' { return 'Teams-besked' } 'loop' { return 'Loop' } 'word' { return 'Word' } 'excel' { return 'Excel' } 'siri' { return 'Siri' } 'mail' { return 'Mail' } 'web' { return 'Fra telefonen' } }
    return (Type-Navn $o.type)
}
function Relativ([datetime]$t) {
    $min = [int][math]::Round(($t - (Get-Date)).TotalMinutes); $a = [math]::Abs($min)
    if ($a -lt 1) { return 'nu' }
    if ($a -lt 60) { $txt = "$a min" } elseif ($a -lt 1440) { $txt = [string][math]::Round($a / 60) + ' t' } else { $txt = [string][math]::Round($a / 1440) + ' d' }
    if ($min -lt 0) { return "for $txt siden" } else { return "om $txt" }
}

# Åbner det, påmindelsen handler om: Outlook-element, Teams/Loop/mail-link
function Link-Navn($obj) {
    if ($obj.entryId) { return 'Outlook' }
    $l = [string]$obj.link
    if ($l -match 'teams\.') { return 'Teams' }
    if ($l -match 'loop\.') { return 'Loop' }
    if ($l -match 'mail\.google') { return 'Mail' }
    if ($l -match '\.(docx?|docm)(\?|$)') { return 'Word' }
    if ($l -match '\.(xlsx?|xlsm|xlsb)(\?|$)') { return 'Excel' }
    if ($l -match '\.(pptx?)(\?|$)') { return 'PowerPoint' }
    if ($l -match '\.pdf(\?|$)') { return 'PDF' }
    return 'Åbn'
}

function Aabn-Element($obj) {
    if ($obj.entryId) { Aabn-IOutlook $obj.entryId $obj.storeId; return }
    $link = ''
    try { $link = [string]$obj.link } catch {}
    if ($link -match '^https?://') { try { Start-Process $link } catch { Skriv-Log "Link: $_" }; return }
    if ($link -match '^([A-Za-z]:\\|\\\\)') {
        if (Test-Path -LiteralPath $link) { try { Start-Process $link } catch { Skriv-Log "Fil: $_" } }
        else { [Windows.Forms.MessageBox]::Show("Filen findes ikke længere:`n$link", $AppNavn) | Out-Null }
        return
    }
    [Windows.Forms.MessageBox]::Show('Denne påmindelse er ikke knyttet til en mail, besked eller side.', $AppNavn) | Out-Null
}

function Lav-Popup($p) {
    $FormBredde = 440; $H = 214
    $f = New-Object Windows.Forms.Form
    $f.Text = $AppNavn; $f.FormBorderStyle = 'None'; $f.TopMost = $true; $f.ShowInTaskbar = $false
    $f.StartPosition = 'Manual'; $f.Font = $script:Skrift; $f.BackColor = $script:C.flade; $f.ForeColor = $script:C.tekst
    $f.ClientSize = New-Object Drawing.Size($FormBredde, $H)
    $f.Opacity = 0
    $omr = [Windows.Forms.Screen]::PrimaryScreen.WorkingArea
    $f.Location = New-Object Drawing.Point(($omr.Right - $FormBredde - 16), ($omr.Bottom - $H - 16))
    $f.Add_HandleCreated({ param($s, $e) [HuskMigGenvej]::Runde($s.Handle) })
    $p.valgt = $false
    $f.Tag = $p

    # farve efter type
    $farve = $script:C.cyan
    if ($p.kind -eq 'aftale') { $farve = $script:C.groen }
    elseif ($p.obj.vigtig) { $farve = $script:C.roed }
    elseif ([string]$p.obj.kilde -eq 'teams' -or [string]$p.obj.type -eq 'besked') { $farve = $script:C.violet }
    elseif ([string]$p.obj.type -eq 'mail') { $farve = $script:C.cyan }
    else { $farve = $script:C.gul }

    $kanAabneTitel = ([string]$p.obj.entryId -ne '') -or ([string]$p.obj.link -match '^(https?://|[A-Za-z]:\\|\\\\)')
    if ($p.kind -eq 'opgave') {
        $o = $p.obj; $t = Til-Dato $o.tidspunkt
        $ikon = Ikon-For $o; if ($o.vigtig) { $ikon = '❗' }
        $over = (Kilde-Navn $o).ToUpper() + '   ·   ' + (Relativ $t)
        if ($o.vigtig) { $over = 'VIGTIG   ·   ' + $over }
        $titel = $o.titel; $linje2 = $o.fra
        if ($o.type -eq 'aftale' -and $o.aftaleStart) { $linje2 = 'Starter ' + (Vis-Tid (Til-Dato $o.aftaleStart)) + $(if ($o.fra) { '   ·   ' + $o.fra } else { '' }) }
        elseif ($o.fra -and $o.fra -notlike 'Til:*') { $linje2 = 'fra ' + $o.fra }
        $linje3 = ($o.note -replace "`r?`n", '  /  ')
    } else {
        $a = $p.obj
        $ikon = '📅'
        $over = 'KALENDER   ·   om ' + [math]::Max(0, [int][math]::Ceiling(($a.start - (Get-Date)).TotalMinutes)) + ' min'
        $titel = $a.titel; $linje2 = $a.start.ToString('HH:mm', $Dk) + ' – ' + $a.slut.ToString('HH:mm', $Dk); if ($a.sted) { $linje2 += '   ·   ' + $a.sted }
        $linje3 = ''
    }

    $streg = New-Object Windows.Forms.Panel; $streg.SetBounds(0, 0, 5, $H); $streg.BackColor = $farve; $f.Controls.Add($streg)
    $top = New-Object Windows.Forms.Panel; $top.SetBounds(5, 0, $FormBredde - 5, 2); $top.BackColor = $farve; $f.Controls.Add($top)

    $boble = New-Object Windows.Forms.Label
    $boble.Text = $ikon; $boble.Font = New-Object Drawing.Font('Segoe UI Emoji', 20)
    $boble.SetBounds(20, 20, 52, 52); $boble.TextAlign = 'MiddleCenter'; $boble.BackColor = $script:C.flade2
    $f.Controls.Add($boble)

    $l1 = New-Object Windows.Forms.Label; $l1.Text = $over; $l1.Font = New-Object Drawing.Font('Segoe UI', 8.5, [Drawing.FontStyle]::Bold)
    $l1.ForeColor = $farve; $l1.SetBounds(86, 20, $FormBredde - 130, 18); $l1.AutoEllipsis = $true; $f.Controls.Add($l1)
    $l2 = New-Object Windows.Forms.Label; $l2.Text = $titel; $l2.Font = New-Object Drawing.Font('Segoe UI Semibold', 12.5)
    $l2.ForeColor = $script:C.tekst; $l2.SetBounds(86, 38, $FormBredde - 104, 46); $l2.AutoEllipsis = $true; $f.Controls.Add($l2)
    if ($kanAabneTitel) {
        $l2.Cursor = [Windows.Forms.Cursors]::Hand
        $l2.Add_MouseEnter({ param($s, $e) $s.Font = New-Object Drawing.Font('Segoe UI Semibold', 12.5, [Drawing.FontStyle]::Underline) })
        $l2.Add_MouseLeave({ param($s, $e) $s.Font = New-Object Drawing.Font('Segoe UI Semibold', 12.5) })
        $l2.Add_Click({ param($s, $e) $pp = $s.FindForm().Tag; try { Aabn-Element $pp.obj } catch { Skriv-Log "Popup-titel: $_" } })
    }
    $l3 = New-Object Windows.Forms.Label; $l3.Text = $linje2; $l3.ForeColor = $script:C.svag; $l3.SetBounds(86, 86, $FormBredde - 104, 18); $l3.AutoEllipsis = $true; $f.Controls.Add($l3)
    $l4 = New-Object Windows.Forms.Label; $l4.Text = $linje3; $l4.ForeColor = (Farve '#b4bdd6'); $l4.SetBounds(86, 106, $FormBredde - 104, 34); $l4.AutoEllipsis = $true; $f.Controls.Add($l4)

    $luk = New-Object Windows.Forms.Label; $luk.Text = '✕'; $luk.ForeColor = $script:C.svag; $luk.SetBounds($FormBredde - 32, 10, 22, 22)
    $luk.TextAlign = 'MiddleCenter'; $luk.Cursor = [Windows.Forms.Cursors]::Hand
    $luk.Add_Click({ param($s, $e) $s.FindForm().Close() })
    $f.Controls.Add($luk)

    $knapper = @()
    $kanAabne = ([string]$p.obj.entryId -ne '') -or ([string]$p.obj.link -match '^(https?://|[A-Za-z]:\\|\\\\)')
    if ($p.kind -eq 'opgave') {
        if ($kanAabne) {
            $aabnTekst = '↗ Åbn'
            $aabnTekst = '↗ ' + (Link-Navn $p.obj)
            $knapper += , @($aabnTekst, 'aabn')
        }
        $knapper += , @('15 min', '15'); $knapper += , @('1 time', '60'); $knapper += , @('I morgen', 'morgen'); $knapper += , @('✓ Udført', 'udfoert')
    } else {
        if ($kanAabne) { $knapper += , @('↗ Outlook', 'aabn') }
        $knapper += , @('OK', 'ok')
    }
    $x = 20
    $bredde = [int](($FormBredde - 40 - 6 * ($knapper.Count - 1)) / $knapper.Count)
    foreach ($k in $knapper) {
        $b = New-Object Windows.Forms.Button
        $b.Text = $k[0]; $b.SetBounds($x, $H - 56, $bredde, 36); $b.Tag = $k[1]
        Moerk-Knap $b
        if ($k[1] -eq 'udfoert' -or $k[1] -eq 'ok') { $b.Font = $script:SkriftFed; Moerk-Knap $b $script:C.groen -Fyldt }
        elseif ($k[1] -eq 'aabn') { Moerk-Knap $b $farve }
        $b.Add_Click({
            param($s, $e)
            $frm = $s.FindForm(); $pp = $frm.Tag; $pp.valgt = $true
            try {
                switch ([string]$s.Tag) {
                    'aabn'    { Aabn-Element $pp.obj; if ($pp.kind -eq 'opgave') { $pp.valgt = $false } }
                    'udfoert' { Marker-Udfoert $pp.obj }
                    'ok'      { }
                    default   { Udsaet-Valg $pp.obj ([string]$s.Tag) }
                }
            } catch { Skriv-Log "Popup-knap: $_" }
            if ([string]$s.Tag -ne 'aabn' -or $pp.kind -ne 'opgave') { $frm.Close() }
        })
        $f.Controls.Add($b)
        $x += $bredde + 6
    }

    # glid blødt frem
    $fade = New-Object Windows.Forms.Timer; $fade.Interval = 15; $fade.Tag = $f
    $fade.Add_Tick({ param($s, $e) $fm = $s.Tag; if ($fm.IsDisposed) { $s.Stop(); return }; $fm.Opacity = [math]::Min(1, $fm.Opacity + 0.1); if ($fm.Opacity -ge 1) { $s.Stop(); $s.Dispose() } })

    $f.Add_FormClosed({
        param($s, $e)
        $pp = $s.Tag
        try {
            # Lukket med ✕ uden at vælge: udsæt, så den ikke bliver glemt
            if ($pp.kind -eq 'opgave' -and -not $pp.valgt -and (Aktiv $pp.obj)) {
                Udsaet $pp.obj (Rund-Op (Get-Date).AddMinutes([int]$script:S.udsaetMinutter) 5)
            }
        } catch { Skriv-Log "Popup-luk: $_" }
        $script:PopAaben = $null
        Vis-NaestePopup
    })
    $script:PopAaben = $f
    [Media.SystemSounds]::Asterisk.Play()
    $f.Show()
    $fade.Start()
    $f.Activate()
}

# ---------------------------------------------------------------------
#  Ctrl+Alt+H i alle programmer (Teams, Loop, Word, browser ...)
#  Tager den markerede tekst, programmets navn, chat/side-titel og et kopieret link.
# ---------------------------------------------------------------------
function App-Navn([string]$proc, [string]$titel) {
    switch -Regex ($proc) {
        '^(ms-teams|Teams)$'           { return 'Teams' }
        '^(Loop|MicrosoftLoop)'        { return 'Loop' }
        '^WINWORD$'                    { return 'Word' }
        '^EXCEL$'                      { return 'Excel' }
        '^POWERPNT$'                   { return 'PowerPoint' }
        '^ONENOTE$'                    { return 'OneNote' }
        '^Revu'                        { return 'Bluebeam' }
        '^(Acrobat|AcroRd32)$'         { return 'PDF' }
        '^(msedge|chrome|firefox|brave)$' {
            if ($titel -match 'Loop') { return 'Loop' }
            if ($titel -match 'Microsoft Teams') { return 'Teams' }
            if ($titel -match 'Outlook') { return 'Outlook web' }
            return 'Browser'
        }
        default { return $proc }
    }
}

function Dokument-Sti([string]$app) {
    $prog = @{ 'Word' = 'Word.Application'; 'Excel' = 'Excel.Application'; 'PowerPoint' = 'PowerPoint.Application' }[$app]
    if (-not $prog) { return '' }
    try {
        $o = [Runtime.InteropServices.Marshal]::GetActiveObject($prog)
        switch ($app) {
            'Word'       { return [string]$o.ActiveDocument.FullName }
            'Excel'      { return [string]$o.ActiveWorkbook.FullName }
            'PowerPoint' { return [string]$o.ActivePresentation.FullName }
        }
    } catch {}
    return ''
}

function Fang-FraProgram([string]$proc) {
    $titel = ''
    try { $titel = [HuskMigGenvej]::ForgrundsTitel() } catch {}
    $app = App-Navn $proc $titel

    # kopiér det markerede (Ctrl+C) uden at ødelægge udklipsholderen
    $foer = ''
    try { $foer = [Windows.Forms.Clipboard]::GetText() } catch {}
    $nr = [HuskMigGenvej]::KlipNr()
    [HuskMigGenvej]::VentPaaSlip()
    [HuskMigGenvej]::SendCtrlC()
    $markeret = ''
    for ($i = 0; $i -lt 30; $i++) { Start-Sleep -Milliseconds 50; if ([HuskMigGenvej]::KlipNr() -ne $nr) { break } }
    if ([HuskMigGenvej]::KlipNr() -ne $nr) {
        Start-Sleep -Milliseconds 60
        try { $markeret = [string][Windows.Forms.Clipboard]::GetText() } catch {}
        if ($foer) { try { [Windows.Forms.Clipboard]::SetText($foer) } catch {} }
    }
    $markeret = $markeret.Trim()
    # Fik vi intet med Ctrl+C, men har du selv kopieret noget inden for det sidste minut, bruges det
    $frisk = ($script:KlipInfo -and $script:KlipInfo.tid -gt (Get-Date).AddSeconds(-60))
    if (-not $markeret -and $frisk -and $foer -and $foer -notmatch '^\s*https?://\S+\s*$') { $markeret = $foer.Trim() }
    Skriv-Log ("Genvej: program=$proc ($app), titel='$titel', markeret=" + $markeret.Length + " tegn, udklip-frisk=$frisk")

    # link: i den markerede tekst, eller et Teams/Loop/SharePoint/Office-link du lige har kopieret ("Kopiér link")
    $link = ''
    if ($markeret -match '(https?://[^\s<>"]+)') { $link = $Matches[1] }
    elseif ($foer -match '^\s*(https?://[^\s<>"]*(teams\.microsoft|teams\.live|loop\.cloud|loop\.microsoft|sharepoint\.com|office\.com|outlook\.office|cloud\.microsoft)[^\s<>"]*)\s*$') { $link = $Matches[1] }

    if (-not $link) { $sti = Dokument-Sti $app; if ($sti -match '^(https?://|[A-Za-z]:\\|\\\\)') { $link = $sti } }
    if (-not $link -and $app -eq 'Teams') { $link = 'https://teams.microsoft.com/' }
    if (-not $link -and $app -eq 'Loop') { $link = 'https://loop.cloud.microsoft/' }

    # hvem/hvad: chatnavn i Teams, dokument- eller sidenavn ellers
    $kontekst = $titel -replace '\s*[\|\-–—]\s*(Microsoft Teams|Microsoft​ Edge|Microsoft Edge|Google Chrome|Mozilla Firefox|Microsoft Loop|Loop|Word|Excel|PowerPoint|OneNote|Bluebeam Revu.*|Adobe Acrobat.*)\s*$', ''
    $kontekst = $kontekst -replace '\s*[\|\-–—]\s*(Microsoft Teams|Microsoft Loop|Loop)\s*$', ''
    if ($app -eq 'Teams') {
        $dele = @($titel -split '\s*\|\s*' | Where-Object { $_ -and $_ -notmatch '^(Microsoft Teams|Chat|Aktivitet|Teams|Kalender|Opkald|Calls|Activity|Calendar|Profil.*)$' -and $_ -notmatch 'Microsoft Edge|Google Chrome' })
        if ($dele.Count) { $kontekst = $dele[0].Trim() }
    }
    $kontekst = $kontekst.Trim()

    if (-not $markeret -and -not $link -and -not $kontekst) { return $null }

    $titelTekst = ''
    if ($markeret) {
        $titelTekst = @($markeret -split "`r?`n" | Where-Object { $_.Trim() -and $_ -notmatch '^\s*https?://\S+\s*$' } | Select-Object -First 1)
        $titelTekst = ([string]($titelTekst -join '')).Trim()
        if (-not $titelTekst) { $titelTekst = "$app" + $(if ($kontekst) { ': ' + $kontekst } else { '' }) }
        if ($titelTekst.Length -gt 90) { $titelTekst = $titelTekst.Substring(0, 87).TrimEnd() + '...' }
    } else {
        $titelTekst = "Følg op: $app" + $(if ($kontekst) { ' – ' + $kontekst } else { '' })
    }
    $note = ''
    if ($markeret -and ($markeret.Length -gt $titelTekst.Length + 3)) { $note = $markeret; if ($note.Length -gt 1500) { $note = $note.Substring(0, 1500) + ' ...' } }

    $type = 'note'
    if ($app -eq 'Teams') { $type = 'besked' }
    $fra = $app
    if ($kontekst -and $kontekst -ne $app) { $fra = "$app · $kontekst" }

    return @{
        type = $type; titel = $titelTekst; fra = $fra; note = $note; link = $link; kilde = $app.ToLower()
        entryId = ''; storeId = ''; aftaleStart = ''; tid = (Rund-Op (Get-Date).AddHours(1) 5)
    }
}

# ---------------------------------------------------------------------
#  Hovedvinduet
# ---------------------------------------------------------------------
function Valgt-Raekke {
    if ($script:Liste.SelectedItems.Count -eq 0) { return $null }
    return $script:Liste.SelectedItems[0].Tag
}

function Ny-Raekke([string[]]$tekster, $gruppe, $tag) {
    $it = New-Object Windows.Forms.ListViewItem($tekster[0])
    for ($i = 1; $i -lt $tekster.Count; $i++) { [void]$it.SubItems.Add([string]$tekster[$i]) }
    $it.Group = $gruppe; $it.Tag = $tag
    return $it
}

function Opdater-Liste {
    if (-not $script:Hoved -or -not $script:Hoved.Visible) { return }
    $lv = $script:Liste
    $valgtId = $null
    $v = Valgt-Raekke
    if ($v -and $v.kind -eq 'opgave') { $valgtId = $v.obj.id }
    $lv.BeginUpdate()
    $lv.Items.Clear()
    $nu = Get-Date; $iMorgen = $nu.Date.AddDays(1)

    $aktive = @($script:Opgaver | Where-Object { Aktiv $_ } | Sort-Object { $_.tidspunkt })
    foreach ($o in $aktive) {
        $t = Til-Dato $o.tidspunkt
        if ($t -le $nu) { $g = $script:GrForfalden } elseif ($t -lt $iMorgen) { $g = $script:GrIDag } else { $g = $script:GrKommende }
        $it = Ny-Raekke @((Vis-Tid $t), (Type-Navn $o.type), $o.titel, $o.fra, ($o.note -replace "`r?`n", ' / ')) $g @{ kind = 'opgave'; obj = $o }
        if ($o.vigtig) { $it.Font = $script:SkriftFed }
        if ($g -eq $script:GrForfalden) { $it.ForeColor = $script:C.roed } elseif ($g -eq $script:GrIDag) { $it.ForeColor = $script:C.cyan } else { $it.ForeColor = $script:C.violet }
        if ($o.id -eq $valgtId) { $it.Selected = $true }
        [void]$lv.Items.Add($it)
    }
    $script:GrKalender.Header = 'Kalender - de næste ' + $script:S.kalenderDage + ' dage'
    foreach ($a in $script:Aftaler) {
        $tid = Vis-Tid $a.start
        if ($a.heldag) { $tid = $a.start.ToString('ddd d. MMM', $Dk) + '  (hele dagen)' }
        $it = Ny-Raekke @($tid, 'Aftale', $a.titel, $a.sted, '') $script:GrKalender @{ kind = 'aftale'; obj = $a }
        if ($a.start -lt $iMorgen) { $it.Font = $script:SkriftFed }
        $it.ForeColor = $script:C.groen
        [void]$lv.Items.Add($it)
    }
    foreach ($m in ($script:Flagede | Sort-Object { if ($_.forfald) { $_.forfald } else { $_.modtaget } })) {
        $tid = 'modt. ' + $m.modtaget.ToString('d. MMM', $Dk)
        if ($m.forfald) { $tid = 'forfald ' + $m.forfald.ToString('ddd d. MMM', $Dk) }
        $it = Ny-Raekke @($tid, 'Flaget mail', $m.titel, $m.fra, '') $script:GrFlaget @{ kind = 'flag'; obj = $m }
        $it.ForeColor = $script:C.gul
        if ($m.forfald -and $m.forfald -lt $iMorgen) { $it.ForeColor = $script:C.roed }
        [void]$lv.Items.Add($it)
    }
    if ($script:VisUdfoerte.Checked) {
        foreach ($o in @($script:Opgaver | Where-Object { $_.udfoert -and -not $_.slettet } | Sort-Object { $_.udfoertTid } -Descending)) {
            $it = Ny-Raekke @(('udført ' + (Vis-Tid (Til-Dato $o.udfoertTid))), (Type-Navn $o.type), $o.titel, $o.fra, ($o.note -replace "`r?`n", ' / ')) $script:GrUdfoert @{ kind = 'opgave'; obj = $o }
            $it.Font = $script:SkriftUdf; $it.ForeColor = [Drawing.Color]::Gray
            [void]$lv.Items.Add($it)
        }
    }
    $lv.EndUpdate()
    $nAkt = $aktive.Count
    $script:Status.Text = "$nAkt aktive påmindelser   -   $($script:Aftaler.Count) aftaler   -   $($script:Flagede.Count) flagede mails   -   genvej: $($script:S.genvej)"
    if (-not (Hent-Outlook)) { $script:Status.Text += '   -   Outlook kører ikke' }
    if (Synk-Slaaet-Til) {
        if ($script:Synk.fejl) { $script:Status.Text += '   -   ⚠ synk: ' + $script:Synk.fejl }
        elseif ($script:Synk.sidst) { $script:Status.Text += '   -   ☁ synkroniseret ' + $script:Synk.sidst.ToString('HH:mm') }
    }
}

function Opdater-Ikon {
    $nu = Get-Date
    $forfaldne = @($script:Opgaver | Where-Object { (Aktiv $_) -and (Til-Dato $_.tidspunkt) -le $nu }).Count
    $aktive = @($script:Opgaver | Where-Object { Aktiv $_ }).Count
    if ($forfaldne -ne $script:IkonAntal) {
        $nyt = Lav-Ikon $forfaldne
        $script:BakkeIkon.Icon = $nyt[0]
        if ($script:IkonHandle -ne [IntPtr]::Zero) { [void][HuskMigGenvej]::DestroyIcon($script:IkonHandle) }
        $script:IkonHandle = $nyt[1]
        $script:IkonAntal = $forfaldne
    }
    $tip = "$AppNavn - $aktive aktive"
    if ($forfaldne -gt 0) { $tip += ", $forfaldne forfaldne" }
    if ($tip.Length -gt 63) { $tip = $tip.Substring(0, 63) }
    $script:BakkeIkon.Text = $tip
}

function Opdater-Alt { Opdater-Liste; Opdater-Ikon }

function Vis-Hovedvindue {
    $script:Hoved.Show()
    if ($script:Hoved.WindowState -eq 'Minimized') { $script:Hoved.WindowState = 'Normal' }
    $script:Hoved.Activate()
    Opdater-Liste
}

function Handling([string]$hvad) {
    try {
        $v = Valgt-Raekke
        switch ($hvad) {
            'ny'      { Ny-Note; return }
            'outlook' { Ny-FraOutlook; return }
            'opdater' { Opdater-FraOutlook; Start-Synk; return }
        }
        if (-not $v) { return }
        switch ($hvad) {
            'aabn'    { Aabn-Element $v.obj }
            'ret'     {
                if ($v.kind -eq 'opgave') { if (Vis-Dialog $v.obj $false) { Gem-Opgaver; Opdater-Alt; Start-Synk } }
                else {
                    # Lav en påmindelse ud fra en aftale eller en flaget mail
                    $d = @{ type = 'mail'; titel = $v.obj.titel; fra = ''; entryId = $v.obj.entryId; storeId = $v.obj.storeId; aftaleStart = ''; tid = (Klokken $script:S.morgenKlokken (Naeste-Arbejdsdag (Get-Date))) }
                    if ($v.kind -eq 'aftale') { $d.type = 'aftale'; $d.fra = $v.obj.sted; Aftale-Felter ([pscustomobject]@{ Start = $v.obj.start; Location = $v.obj.sted }) $d }
                    else { $d.fra = $v.obj.fra }
                    Ny-FraData $d
                }
            }
            'udfoert' { if ($v.kind -eq 'opgave') { if ($v.obj.udfoert) { Fortryd-Udfoert $v.obj } else { Marker-Udfoert $v.obj } } }
            'slet'    { if ($v.kind -eq 'opgave') { Slet-Opgave $v.obj } }
        }
    } catch { Skriv-Log "Handling ${hvad}: $_"; [Windows.Forms.MessageBox]::Show("Der skete en fejl: $_", $AppNavn) | Out-Null }
}

function Lav-UdsaetMenu {
    $m = New-Object Windows.Forms.ContextMenuStrip
    foreach ($par in @(@('15 minutter', '15'), @('30 minutter', '30'), @('1 time', '60'), @('Næste arbejdsdag kl. ' + $script:S.morgenKlokken, 'morgen'), @('Næste mandag', 'mandag'), @('Vælg tidspunkt ...', 'vaelg'))) {
        $mi = New-Object Windows.Forms.ToolStripMenuItem($par[0])
        $mi.Tag = $par[1]
        $mi.Add_Click({
            param($s, $e)
            try { $v = Valgt-Raekke; if ($v -and $v.kind -eq 'opgave') { Udsaet-Valg $v.obj ([string]$s.Tag) } } catch { Skriv-Log "Udsæt: $_" }
        })
        [void]$m.Items.Add($mi)
    }
    return $m
}

function Byg-Hovedvindue {
    $f = New-Object Windows.Forms.Form
    $f.Text = "$AppNavn $Version"; $f.Font = $script:Skrift; $f.Icon = $script:AppIkon
    $f.StartPosition = 'CenterScreen'; $f.ClientSize = New-Object Drawing.Size(980, 560); $f.MinimumSize = New-Object Drawing.Size(700, 360)
    Moerk-Form $f

    $top = New-Object Windows.Forms.FlowLayoutPanel
    $top.Dock = 'Top'; $top.Height = 44; $top.Padding = New-Object Windows.Forms.Padding(6, 6, 6, 0)
    $script:UdsaetMenu = Lav-UdsaetMenu
    foreach ($k in @(@('+ Ny påmindelse', 'ny'), @('Fra Outlook (' + $script:S.genvej + ')', 'outlook'), @('Åbn i Outlook', 'aabn'), @('Ret / påmind', 'ret'), @('Udsæt  ▾', 'udsaet'), @('Udført', 'udfoert'), @('Slet', 'slet'), @('Opdater', 'opdater'))) {
        $b = New-Object Windows.Forms.Button
        $b.Text = $k[0]; $b.AutoSize = $true; $b.Height = 30; $b.Tag = $k[1]
        Moerk-Knap $b
        if ($k[1] -eq 'ny') { $b.Font = $script:SkriftFed; Moerk-Knap $b $script:C.cyan -Fyldt }
        if ($k[1] -eq 'udfoert') { Moerk-Knap $b $script:C.groen }
        $b.Add_Click({
            param($s, $e)
            if ([string]$s.Tag -eq 'udsaet') { $script:UdsaetMenu.Show($s, (New-Object Drawing.Point(0, $s.Height))) }
            else { Handling ([string]$s.Tag) }
        })
        $top.Controls.Add($b)
    }
    $script:VisUdfoerte = New-Object Windows.Forms.CheckBox
    $script:VisUdfoerte.Text = 'Vis udførte'; $script:VisUdfoerte.AutoSize = $true; $script:VisUdfoerte.ForeColor = $script:C.svag
    $script:VisUdfoerte.Margin = New-Object Windows.Forms.Padding(12, 8, 0, 0)
    $script:VisUdfoerte.Add_CheckedChanged({ Opdater-Liste })
    $top.Controls.Add($script:VisUdfoerte)

    $lv = New-Object Windows.Forms.ListView
    $lv.Dock = 'Fill'; $lv.View = 'Details'; $lv.FullRowSelect = $true; $lv.MultiSelect = $false; $lv.HideSelection = $false
    $lv.BackColor = $script:C.flade; $lv.ForeColor = $script:C.tekst; $lv.BorderStyle = 'None'
    foreach ($c in @(@('Hvornår', 170), @('Type', 80), @('Titel', 330), @('Fra / sted', 170), @('Note', 220))) { [void]$lv.Columns.Add($c[0], $c[1]) }
    $script:GrForfalden = New-Object Windows.Forms.ListViewGroup('Forfaldne')
    $script:GrIDag      = New-Object Windows.Forms.ListViewGroup('I dag')
    $script:GrKommende  = New-Object Windows.Forms.ListViewGroup('Kommende')
    $script:GrKalender  = New-Object Windows.Forms.ListViewGroup('Kalender')
    $script:GrFlaget    = New-Object Windows.Forms.ListViewGroup('Flaget til opfølgning i Outlook (indbakke)')
    $script:GrUdfoert   = New-Object Windows.Forms.ListViewGroup('Udført')
    foreach ($g in @($script:GrForfalden, $script:GrIDag, $script:GrKommende, $script:GrKalender, $script:GrFlaget, $script:GrUdfoert)) { [void]$lv.Groups.Add($g) }
    $lv.Add_DoubleClick({
        $v = Valgt-Raekke
        if (-not $v) { return }
        if ($v.kind -eq 'opgave') { Handling 'ret' } else { Handling 'aabn' }
    })
    $lv.Add_KeyDown({
        param($s, $e)
        if ($e.KeyCode -eq 'Delete') { Handling 'slet' }
        elseif ($e.KeyCode -eq 'Enter') { Handling 'ret' }
        elseif ($e.KeyCode -eq 'Space') { Handling 'udfoert'; $e.Handled = $true }
    })
    $cm = New-Object Windows.Forms.ContextMenuStrip
    foreach ($k in @(@('Åbn i Outlook', 'aabn'), @('Ret / påmind mig om den', 'ret'), @('Udført (eller fortryd)', 'udfoert'), @('Slet', 'slet'))) {
        $mi = New-Object Windows.Forms.ToolStripMenuItem($k[0]); $mi.Tag = $k[1]
        $mi.Add_Click({ param($s, $e) Handling ([string]$s.Tag) })
        [void]$cm.Items.Add($mi)
    }
    $udsMi = New-Object Windows.Forms.ToolStripMenuItem('Udsæt')
    $tmp = Lav-UdsaetMenu
    $alle = @(); foreach ($i in $tmp.Items) { $alle += $i }
    foreach ($i in $alle) { [void]$udsMi.DropDownItems.Add($i) }
    [void]$cm.Items.Insert(2, $udsMi)
    $lv.ContextMenuStrip = $cm
    $script:Liste = $lv

    $st = New-Object Windows.Forms.StatusStrip
    $st.BackColor = $script:C.bg; $st.ForeColor = $script:C.svag
    $script:Status = New-Object Windows.Forms.ToolStripStatusLabel
    [void]$st.Items.Add($script:Status)

    $f.Controls.Add($lv); $f.Controls.Add($top); $f.Controls.Add($st)
    $f.Add_FormClosing({
        param($s, $e)
        if ($e.CloseReason -eq 'UserClosing') { $e.Cancel = $true; $s.Hide() }   # luk = skjul; appen kører videre ved uret
    })
    $f.Add_Shown({ Opdater-Liste })
    $script:Hoved = $f
}

# ---------------------------------------------------------------------
#  Synkronisering med din egen Google-webapp (kører i baggrunden)
# ---------------------------------------------------------------------
function Synk-Slaaet-Til {
    return ([string]$script:S.webUrl -match '^https://script\.google\.com/.+/exec$' -and [string]$script:S.noegle -ne '')
}

$script:HttpScript = @'
param($url, $json)
[Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
try { [Net.WebRequest]::DefaultWebProxy.Credentials = [Net.CredentialCache]::DefaultNetworkCredentials } catch {}
$b = [Text.Encoding]::UTF8.GetBytes($json)
$r = Invoke-WebRequest -Uri $url -Method Post -Body $b -ContentType 'application/json; charset=utf-8' -UseBasicParsing -TimeoutSec 40
[Text.Encoding]::UTF8.GetString($r.RawContentStream.ToArray())
'@

function Koer-Post([string]$formaal, $data) {
    $data.k = [string]$script:S.noegle
    $json = ConvertTo-Json -InputObject $data -Depth 6 -Compress
    $ps = [PowerShell]::Create()
    [void]$ps.AddScript($script:HttpScript).AddArgument([string]$script:S.webUrl).AddArgument($json)
    $script:Synk.job = @{ ps = $ps; h = $ps.BeginInvoke(); formaal = $formaal; start = (Get-Date) }
}

function Start-Synk {
    if ((Synk-Slaaet-Til) -and -not $script:Synk.koe.Contains('synk')) { $script:Synk.koe.Enqueue('synk') }
}

function Send-Synk {
    $beskidte = @($script:Opgaver | Where-Object { $_.beskidt -and -not $_.lokal -and -not (Er-Arbejde $_) })
    $script:Synk.sendt = @{}
    foreach ($o in $beskidte) { $script:Synk.sendt[$o.id] = $o.opdateret }
    $liste = @($beskidte | ForEach-Object { $_ | Select-Object $SynkFelter })
    Koer-Post 'synk' @{ handling = 'synk'; siden = $script:SidstSynk; opgaver = $liste }
}

function Send-Outlook {
    $af = @($script:Aftaler | ForEach-Object {
        [pscustomobject]@{ titel = $_.titel; sted = $_.sted; start = (Til-Tekst $_.start); slut = (Til-Tekst $_.slut); heldag = [bool]$_.heldag; entryId = $_.entryId } })
    $fl = @($script:Flagede | ForEach-Object {
        $ff = ''; if ($_.forfald) { $ff = Til-Tekst $_.forfald }
        [pscustomobject]@{ titel = $_.titel; fra = $_.fra; modtaget = (Til-Tekst $_.modtaget); forfald = $ff; entryId = $_.entryId; storeId = $_.storeId } })
    Koer-Post 'outlook' @{ handling = 'outlook'; aftaler = $af; flagede = $fl }
}

function Behandl-Svar([string]$formaal, [string]$svar, [string]$fejl) {
    $d = $null
    if (-not $fejl) {
        try { $d = $svar | ConvertFrom-Json } catch { $fejl = 'uventet svar fra Google - tjek webUrl i indstillingerne' }
        if (-not $fejl -and -not $d.ok) { $fejl = [string]$d.fejl; if (-not $fejl) { $fejl = 'ukendt fejl' } }
    }
    if ($fejl) {
        if ($script:Synk.fejl -ne $fejl) { Skriv-Log "Synk ($formaal): $fejl" }
        $script:Synk.fejl = $fejl
        Opdater-Liste
        return
    }
    $script:Synk.fejl = ''; $script:Synk.sidst = Get-Date
    if ($formaal -eq 'synk') {
        foreach ($o in $script:Opgaver) {
            if ($o.beskidt -and $script:Synk.sendt.ContainsKey($o.id) -and $script:Synk.sendt[$o.id] -eq $o.opdateret) { $o.beskidt = $false }
        }
        $n = Flet-Ind @($d.opgaver)
        if ($d.nu) { $script:SidstSynk = [string]$d.nu }
        Gem-Opgaver; Gem-Tilstand
        if ($n -gt 0) { Opdater-Alt; Tjek-Paamindelser }
    }
}

# kaldes hvert 1,5 sekund: afslutter et færdigt kald og starter det næste i køen
function Synk-Pump {
    $j = $script:Synk.job
    if ($j) {
        if (-not $j.h.IsCompleted) {
            if (((Get-Date) - $j.start).TotalSeconds -gt 90) {
                try { $j.ps.Stop() } catch {}
                $j.ps.Dispose(); $script:Synk.job = $null; $script:Synk.fejl = 'ingen svar fra Google (netværk?)'
            }
            return
        }
        $svar = ''; $fejl = ''
        try {
            $res = $j.ps.EndInvoke($j.h)
            if ($j.ps.Streams.Error.Count -gt 0) { $fejl = [string]$j.ps.Streams.Error[0] }
            elseif ($res.Count -gt 0) { $svar = [string]$res[$res.Count - 1] }
        } catch {
            $fejl = [string]$_.Exception.Message
            if ($_.Exception.InnerException) { $fejl = [string]$_.Exception.InnerException.Message }
        }
        $j.ps.Dispose(); $script:Synk.job = $null
        try { Behandl-Svar $j.formaal $svar $fejl } catch { Skriv-Log "Synk-svar: $_" }
    }
    if (-not (Synk-Slaaet-Til)) { $script:Synk.koe.Clear(); return }
    if ($script:Synk.koe.Count -gt 0) {
        $hvad = $script:Synk.koe.Dequeue()
        try { if ($hvad -eq 'synk') { Send-Synk } elseif ($hvad -eq 'outlook' -and $script:S.sendOutlookTilGoogle -eq $true) { Send-Outlook } } catch { Skriv-Log "Synk-start: $_" }
    }
}

function Aabn-Webapp {
    if (-not (Synk-Slaaet-Til)) { Vis-Hovedvindue; return }
    $url = [string]$script:S.webUrl + '?k=' + [string]$script:S.noegle
    if ([string]$script:S.appUrl) { $url = [string]$script:S.appUrl + '#k=' + [string]$script:S.noegle }
    try { Start-Process -FilePath 'msedge.exe' -ArgumentList ('--app=' + $url) }
    catch { try { Start-Process $url } catch { Vis-Hovedvindue } }
}

# ---------------------------------------------------------------------
#  Indbakke-mappen (bruges af den valgfri Outlook-knap, HuskMig.bas)
# ---------------------------------------------------------------------
function Tjek-Indbakke {
    if ($script:IDialog -ne $null) { return }   # venter til den åbne dialog er lukket
    $filer = @(Get-ChildItem -LiteralPath $IndbakkeMappe -Filter '*.txt' -File -ErrorAction SilentlyContinue | Sort-Object Name)
    foreach ($fil in $filer) {
        $felter = @{}
        try {
            foreach ($l in [IO.File]::ReadAllLines($fil.FullName)) {
                $i = $l.IndexOf('=')
                if ($i -gt 0) { $felter[$l.Substring(0, $i).Trim()] = $l.Substring($i + 1).Trim() }
            }
            Remove-Item -LiteralPath $fil.FullName -Force
        } catch { Skriv-Log "Indbakke: $_"; continue }
        $d = $null
        $ol = Hent-Outlook
        if ($ol -and $felter['entryId']) {
            try {
                $ns = $ol.GetNamespace('MAPI')
                if ($felter['storeId']) { $item = $ns.GetItemFromID($felter['entryId'], $felter['storeId']) } else { $item = $ns.GetItemFromID($felter['entryId']) }
                $d = Fra-OutlookElement $item
            } catch { Skriv-Log "Indbakke-element ikke fundet: $_" }
        }
        if ($d) { Ny-FraData $d }
    }
}

# ---------------------------------------------------------------------
#  Tjek for påmindelser der skal vises
# ---------------------------------------------------------------------
function Tjek-Paamindelser {
    $nu = Get-Date
    $aendret = $false
    foreach ($o in @($script:Opgaver)) {
        if ((Aktiv $o) -and -not $o.notificeret -and (Til-Dato $o.tidspunkt) -le $nu) {
            $o.notificeret = $true; $aendret = $true
            $script:PopKoe.Enqueue(@{ kind = 'opgave'; obj = $o })
        }
    }
    if ($aendret) { Gem-Opgaver }
    if ($script:S.visKalender -and [int]$script:S.kalenderMinutterFoer -gt 0) {
        $tilstand = $false
        foreach ($a in $script:Aftaler) {
            if ($a.heldag) { continue }
            $varsel = $a.start.AddMinutes(-[int]$script:S.kalenderMinutterFoer)
            if ($nu -ge $varsel -and $nu -lt $a.start.AddMinutes(5) -and -not $script:KalVarslet.Contains($a.noegle)) {
                [void]$script:KalVarslet.Add($a.noegle); $tilstand = $true
                $script:PopKoe.Enqueue(@{ kind = 'aftale'; obj = $a })
            }
        }
        if ($tilstand) { Gem-Tilstand }
    }
    Vis-NaestePopup
    Opdater-Ikon
    if ($aendret) { Opdater-Liste }
}

# ---------------------------------------------------------------------
#  Start
# ---------------------------------------------------------------------
Indlaes-Opgaver
Indlaes-Tilstand
# Påmindelser der allerede var vist før en genstart, vises igen, hvis de stadig er aktive og forfaldne
foreach ($o in $script:Opgaver) { if ((Aktiv $o) -and $o.notificeret -and (Til-Dato $o.tidspunkt) -le (Get-Date)) { $o.notificeret = $false } }

$script:AppIkon = (Lav-Ikon 0)[0]
$script:BakkeIkon = New-Object Windows.Forms.NotifyIcon
$forste = Lav-Ikon 0
$script:BakkeIkon.Icon = $forste[0]; $script:IkonHandle = $forste[1]; $script:IkonAntal = 0
$script:BakkeIkon.Text = $AppNavn
$script:BakkeIkon.Visible = $true

$bm = New-Object Windows.Forms.ContextMenuStrip
$bm.BackColor = $script:C.flade; $bm.ForeColor = $script:C.tekst; $bm.ShowImageMargin = $false
foreach ($k in @(@('Åbn Husk Mig (alle påmindelser)', 'lokal'), @('Ny påmindelse ...', 'ny'), @('Påmind mig om det valgte i Outlook', 'outlook'), @('-', ''), @('Åbn webappen (som på telefonen)', 'vis'), @('Synkroniser nu', 'synk'), @('Indstillinger (tekstfil) ...', 'indst'), @('Åbn datamappen', 'mappe'), @('-', ''), @('Afslut', 'afslut'))) {
    if ($k[0] -eq '-') { [void]$bm.Items.Add((New-Object Windows.Forms.ToolStripSeparator)); continue }
    $mi = New-Object Windows.Forms.ToolStripMenuItem($k[0]); $mi.Tag = $k[1]
    if ($k[1] -eq 'vis') { $mi.Font = $script:SkriftFed }
    $mi.Add_Click({
        param($s, $e)
        try {
            switch ([string]$s.Tag) {
                'vis'     { Aabn-Webapp }
                'lokal'   { Vis-Hovedvindue }
                'synk'    { Start-Synk; Opdater-FraOutlook; $script:BakkeIkon.ShowBalloonTip(2500, $AppNavn, $(if (Synk-Slaaet-Til) { 'Synkroniserer ...' } else { 'Synk er ikke sat op endnu - se OPSÆTNING.md (webUrl og noegle i indstillingerne).' }), 'Info') }
                'ny'      { Ny-Note }
                'outlook' { Ny-FraOutlook }
                'indst'   { Start-Process notepad.exe -ArgumentList ('"' + $IndstillingFil + '"'); [Windows.Forms.MessageBox]::Show('Gem filen i Notesblok og genstart Husk Mig (Afslut og start igen), så slår ændringerne igennem.', $AppNavn) | Out-Null }
                'mappe'   { Start-Process explorer.exe -ArgumentList ('"' + $DataMappe + '"') }
                'afslut'  { [Windows.Forms.Application]::Exit() }
            }
        } catch { Skriv-Log "Bakkemenu: $_" }
    })
    [void]$bm.Items.Add($mi)
}
$script:BakkeIkon.ContextMenuStrip = $bm
$script:BakkeIkon.Add_MouseClick({ param($s, $e) if ($e.Button -eq 'Left') { Vis-Hovedvindue } })

Byg-Hovedvindue

# Genvejstast
function Tolk-Genvej([string]$g) {
    $mod = 0; $vk = 0
    foreach ($del in $g.Split('+')) {
        $d = $del.Trim()
        switch ($d.ToLower()) {
            'ctrl'  { $mod = $mod -bor 2 }
            'alt'   { $mod = $mod -bor 1 }
            'shift' { $mod = $mod -bor 4 }
            'win'   { $mod = $mod -bor 8 }
            default { $vk = [int]([Enum]::Parse([Windows.Forms.Keys], $d, $true)) }
        }
    }
    return @($mod, $vk)
}
$script:Genvej = $null
try {
    $gv = Tolk-Genvej ([string]$script:S.genvej)
    $script:Genvej = New-Object HuskMigGenvej([uint32]$gv[0], [uint32]$gv[1])
    if (-not $script:Genvej.Registreret) {
        $script:BakkeIkon.ShowBalloonTip(8000, $AppNavn, "Genvejen $($script:S.genvej) bruges allerede af et andet program. Vælg en anden i Indstillinger.", 'Warning')
    }
    $script:Genvej.add_Trykket({
        try {
            $proc = [HuskMigGenvej]::ForgrundsProces()
            $d = $null
            if ($proc -ieq 'OUTLOOK') { $d = Outlook-Valgt }
            elseif ($proc -notmatch '^(powershell|pwsh|explorer|ApplicationFrameHost)$') { $d = Fang-FraProgram $proc }
            if ($d) { Ny-FraData $d } else { Ny-Note }
        } catch { Skriv-Log "Genvej: $_" }
    })
} catch { Skriv-Log "Genvej kunne ikke oprettes: $_" }

# Timere
$tHurtig = New-Object Windows.Forms.Timer; $tHurtig.Interval = 1500
$script:KlipInfo = @{ nr = [HuskMigGenvej]::KlipNr(); tid = [datetime]::MinValue }
$tHurtig.Add_Tick({ try { $n = [HuskMigGenvej]::KlipNr(); if ($n -ne $script:KlipInfo.nr) { $script:KlipInfo = @{ nr = $n; tid = (Get-Date) } } } catch {}; try { Tjek-Indbakke } catch { Skriv-Log "Timer indbakke: $_" }; try { Synk-Pump } catch { Skriv-Log "Timer synk: $_" } })
$tSynk = New-Object Windows.Forms.Timer; $tSynk.Interval = [Math]::Max(15, [int]$script:S.synkSekunder) * 1000
$tSynk.Add_Tick({ Start-Synk })
$tPaamind = New-Object Windows.Forms.Timer; $tPaamind.Interval = 20000
$tPaamind.Add_Tick({ try { Tjek-Paamindelser } catch { Skriv-Log "Timer påmind: $_" } })
$tOutlook = New-Object Windows.Forms.Timer; $tOutlook.Interval = 300000
$tOutlook.Add_Tick({ try { Opdater-FraOutlook } catch { Skriv-Log "Timer Outlook: $_" } })
$tStart = New-Object Windows.Forms.Timer; $tStart.Interval = 2000
$tStart.Add_Tick({
    param($s, $e)
    $s.Stop()
    try { Opdater-FraOutlook; Tjek-Paamindelser; Start-Synk } catch { Skriv-Log "Start: $_" }
})
$tHurtig.Start(); $tPaamind.Start(); $tOutlook.Start(); $tStart.Start(); $tSynk.Start()

$velkomst = "Kører ved uret. Tryk $($script:S.genvej) i Outlook for at blive påmindet om en mail eller aftale."
if (Synk-Slaaet-Til) { $velkomst += ' Synkroniserer med din telefon.' }
$script:BakkeIkon.ShowBalloonTip(4000, $AppNavn, $velkomst, 'Info')

Skriv-Status ("Kører. Data: $DataMappe  |  genvej: " + $script:S.genvej + "  |  synk: " + $(if (Synk-Slaaet-Til) { 'til' } else { 'fra' }) + "  |  PowerShell " + $PSVersionTable.PSVersion + "  |  " + [Threading.Thread]::CurrentThread.ApartmentState)
try {
    [Windows.Forms.Application]::Run()
} finally {
    $tHurtig.Stop(); $tPaamind.Stop(); $tOutlook.Stop(); $tSynk.Stop()
    if ($script:Genvej) { try { $script:Genvej.Frigiv() } catch {} }
    $script:BakkeIkon.Visible = $false
    $script:BakkeIkon.Dispose()
    Gem-Opgaver
    Skriv-Status 'Afsluttet'
    $script:Mutex.ReleaseMutex()
}
