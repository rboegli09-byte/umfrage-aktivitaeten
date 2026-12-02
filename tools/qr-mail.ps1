<#
  Hotdog-QR-Codes per Outlook versenden (klassisches Outlook, Konto remo.boegli@libs.swiss)

  Modi:
    -Modus Adressen   E-Mail-Adressen im Adressbuch suchen und in der Datenbank speichern
    -Modus Test       1 Testmail mit einem QR-Code an dich selbst (an -Konto)
    -Modus Entwuerfe  Mails nur als Entwurf speichern (Ordner "Entwürfe"), nichts wird gesendet
    -Modus Senden     Mails wirklich senden (fragt vorher nochmals nach)

  Optional:  -Nur "Remo Bögli","Luca Meyer"   nur an diese Personen

  Beispiel (PowerShell im Ordner tools):
    .\qr-mail.ps1 -Modus Adressen
#>
param(
  [ValidateSet('Adressen', 'Test', 'Entwuerfe', 'Senden')][string]$Modus = 'Entwuerfe',
  [string[]]$Nur,
  [string]$Konto = 'remo.boegli@libs.swiss',
  [string]$Passwort,
  [switch]$OhneRueckfrage,
  [string[]]$Ausser   # diese Personen auslassen (z. B. schon bekommen)
)
$ErrorActionPreference = 'Stop'
$SUPA = 'https://bducligzredygagssvwq.supabase.co'
$KEY  = 'sb_publishable_IEmWNrEtRw65kVFgzlqFUg__AsVmi8-'

if ($Passwort) { $pw = $Passwort } else {
  $sec = Read-Host 'Admin-Passwort' -AsSecureString
  $pw  = [Runtime.InteropServices.Marshal]::PtrToStringBSTR([Runtime.InteropServices.Marshal]::SecureStringToBSTR($sec))
}

function Rpc($fn, $body) {
  $json = $body | ConvertTo-Json -Compress
  Invoke-RestMethod -Method Post -Uri "$SUPA/rest/v1/rpc/$fn" -Headers @{ apikey = $KEY } `
    -ContentType 'application/json; charset=utf-8' -Body ([Text.Encoding]::UTF8.GetBytes($json))
}

# PS 5.1 liefert ein JSON-Array als ein Objekt -> einzeln auspacken
$leute = @(Rpc 'admin_teilnehmer' @{ p_pw = $pw } | ForEach-Object { $_ })
if ($Nur) { $leute = @($leute | Where-Object { $Nur -contains "$($_.vorname) $($_.name)" }) }
if ($Ausser) { $leute = @($leute | Where-Object { $Ausser -notcontains "$($_.vorname) $($_.name)" }) }
Write-Host "$($leute.Count) Personen geladen."

$ol = New-Object -ComObject Outlook.Application
$ns = $ol.GetNamespace('MAPI')
$acc = $null   # ohne Pipeline holen, sonst ist es kein echtes COM-Objekt
for ($i = 1; $i -le $ns.Accounts.Count; $i++) { $a = $ns.Accounts.Item($i); if ($a.SmtpAddress -eq $Konto) { $acc = $a } }
if (-not $acc) {
  throw "Das Konto $Konto ist im klassischen Outlook nicht eingerichtet (Datei > Konto hinzufügen)."
}

# ---------------- Adressen suchen ----------------
if ($Modus -eq 'Adressen') {
  # Umlaute so schreiben wie in Mailadressen (ö -> oe, é -> e ...)
  function Ascii($t) {
    $t = $t -creplace 'ä', 'ae' -creplace 'ö', 'oe' -creplace 'ü', 'ue' -creplace 'Ä', 'Ae' -creplace 'Ö', 'Oe' -creplace 'Ü', 'Ue'
    return ($t.Normalize([Text.NormalizationForm]::FormD) -replace '\p{Mn}', '')
  }
  $ergebnis = foreach ($p in $leute) {
    if ($p.email) { [pscustomobject]@{ Name = "$($p.vorname) $($p.name)"; EMail = $p.email }; continue }
    $mail = ''
    $v = Ascii $p.vorname; $n = Ascii $p.name
    $v1 = ($v -split ' ')[0]; $n2 = ($n -split ' ')[0]
    $versuche = @("$($p.vorname) $($p.name)", "$($p.name) $($p.vorname)", "$v $n", "$n $v")
    foreach ($dom in 'libs.swiss', 'libs.ch') {
      $versuche += "$v1.$($n -replace ' ', '')@$dom", "$v1.$n2@$dom", "$v1.$($n -replace ' ', '-')@$dom"
    }
    $versuche = $versuche | Select-Object -Unique
    foreach ($q in $versuche) {
      $r = $ns.CreateRecipient($q)
      if ($r.Resolve()) {
        $ex = $r.AddressEntry.GetExchangeUser()
        # erratene Adressen nur nehmen, wenn sie im Adressbuch als echte Person existieren
        $mail = if ($ex) { $ex.PrimarySmtpAddress } elseif ($q -notlike '*@*') { $r.Address } else { '' }
        if ($mail -notmatch '@') { $mail = '' } else { break }
      }
    }
    if ($mail) { Rpc 'admin_teilnehmer_email' @{ p_pw = $pw; p_id = $p.id; p_email = $mail } | Out-Null }
    [pscustomobject]@{ Name = "$($p.vorname) $($p.name)"; EMail = $(if ($mail) { $mail } else { '--- NICHT GEFUNDEN ---' }) }
  }
  $ergebnis | Format-Table -AutoSize
  $fehlt = @($ergebnis | Where-Object { $_.EMail -like '---*' })
  Write-Host "$($ergebnis.Count - $fehlt.Count) gefunden, $($fehlt.Count) nicht gefunden (im Admin-Bereich von Hand eintragen)."
  return
}

# ---------------- Mails erstellen ----------------
if ($Modus -eq 'Test') {
  $leute = @($leute | Select-Object -First 1)
  $leute[0].email = $Konto
} else {
  $ohne = @($leute | Where-Object { -not $_.email })
  if ($ohne.Count) { Write-Host "Ohne E-Mail (werden übersprungen): $(($ohne | ForEach-Object { "$($_.vorname) $($_.name)" }) -join ', ')" -ForegroundColor Yellow }
  $leute = @($leute | Where-Object { $_.email })
}
if (-not $leute.Count) { Write-Host 'Niemand zum Senden.'; return }

if ($Modus -eq 'Senden' -and -not $OhneRueckfrage) {
  $ok = Read-Host "Wirklich $($leute.Count) Mails von $Konto SENDEN? (ja/nein)"
  if ($ok -ne 'ja') { Write-Host 'Abgebrochen.'; return }
}

# QR-Codes als PNG erzeugen
$tmp = Join-Path $env:TEMP ('hotdog-qr-' + [guid]::NewGuid())
New-Item -ItemType Directory -Path $tmp | Out-Null
& node (Join-Path $PSScriptRoot 'qr-png.js') $tmp @($leute | ForEach-Object { $_.token })
if ($LASTEXITCODE) { throw 'QR-Erzeugung fehlgeschlagen (im Ordner tools einmal "npm install" ausführen).' }

$PR_CID = 'http://schemas.microsoft.com/mapi/proptag/0x3712001F'
$enc = { param($t) [System.Net.WebUtility]::HtmlEncode([string]$t) }
$n = 0
foreach ($p in $leute) {
  $anz   = [int]$p.erlaubt
  $text  = if ($anz -eq 1) { '1 Hotdog' } else { "$anz Hotdogs" }
  $sorte = if ($p.sorten) { " ($(& $enc $p.sorten))" } else { '' }
  # Mail direkt im Entwürfe-Ordner des libs-Kontos anlegen und Absenderkonto per InvokeMember setzen
  # (eine einfache Zuweisung ignoriert PowerShell bei COM still)
  $m = $acc.DeliveryStore.GetDefaultFolder(16).Items.Add(0)
  [void][System.__ComObject].InvokeMember('SendUsingAccount', [Reflection.BindingFlags]::SetProperty, $null, $m, $acc)
  if ($m.SendUsingAccount.SmtpAddress -ne $acc.SmtpAddress) { throw "Absenderkonto liess sich nicht auf $Konto setzen – nichts gesendet." }
  $m.To = $p.email
  $m.Subject = 'Dein Hotdog-QR-Code für das Weihnachtsessen am 09.12.2026'
  $att = $m.Attachments.Add((Join-Path $tmp "$($p.token).png"), 1, 0, 'Hotdog-QR.png')
  $att.PropertyAccessor.SetProperty($PR_CID, 'hotdogqr')
  $m.HTMLBody = @"
<div style="font-family:Calibri,Arial,sans-serif;font-size:15px;color:#222">
<p>Hallo $(& $enc $p.vorname)</p>
<p>Hier ist dein persönlicher QR-Code für die Hotdogs am <b>Weihnachtsessen vom 09.12.2026</b>. Es beginnt um <b>11:30 Uhr</b>.<br>
Er gilt für <b>$text</b>$sorte.<br>
Zeig ihn beim Hotdog-Stand vor (am Handy oder ausgedruckt). Jeder Scan zählt 1 Hotdog.</p>
<p><img src="cid:hotdogqr" width="220" height="220" alt="QR-Code"></p>
<p style="color:#777;font-size:13px">Bitte nicht weitergeben – der Code gilt nur für dich.</p>
<p>Gruss<br>Remo</p>
</div>
"@
  if ($Modus -eq 'Senden' -or $Modus -eq 'Test') { $m.Send() } else { $m.Save() }
  $n++
  Write-Host "$n/$($leute.Count)  $($p.vorname) $($p.name) <$($p.email)>"
}
Remove-Item -Recurse -Force $tmp
$was = @{ Test = 'Testmail gesendet'; Entwuerfe = 'Entwürfe gespeichert'; Senden = 'Mails gesendet' }[$Modus]
Write-Host "Fertig: $n $was." -ForegroundColor Green
