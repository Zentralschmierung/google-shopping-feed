# Baut die Google-Produktliste (Merchant Center) aus dem Ecwid-Shop mit BRUTTOPREISEN (netto x 1,19).
# Ausgabe: google_feed.tsv (Tab-getrennt, UTF-8) im selben Ordner. Freigabe Andreas 16.12.2026.
# Nur sichtbare Produkte: aktiv, nicht nur in der versteckten Rubrik 209688001, Preis > 0, mit Bild.
param([string]$Ziel = (Join-Path $PSScriptRoot 'google_feed.tsv'))
$ErrorActionPreference = 'Stop'
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
$inv = [Globalization.CultureInfo]::InvariantCulture
$ecwidToken = if ($env:ECWID_TOKEN) { $env:ECWID_TOKEN } else { . 'D:\IONOS HiDrive\Claude_ai\ecwid_key.ps1' | Out-Null; Get-EcwidToken 6>$null }   # GitHub: Secret ECWID_TOKEN
$eh  = @{ Authorization = "Bearer $($ecwidToken.Trim())" }
$api = 'https://app.ecwid.com/api/v3/88980555'
$MWST = 1.19
$VERSTECKT = 209688001
$MARKE_ID = 171262831
# Merkmale mit Herstellernummer (für MPN), in dieser Reihenfolge
$NR_MERKMALE = 'SKF Nr.','Lincoln Nr.','Lubmann Nr.','BEKA Nr.','Fritsche Nr.','Samoa Nr.','Hersteller Nr.','Eigene Nr.'

function Get-Text([string]$h) {
  if (-not $h) { return '' }
  $t = $h -replace '(?i)<br\s*/?>|</p>|</li>|</tr>', ' ' -replace '<[^>]+>', ' '
  $t = [Net.WebUtility]::HtmlDecode($t)
  ($t -replace '[\t\r\n]+', ' ' -replace '\s{2,}', ' ').Trim()
}
function Get-Sauber([string]$s, [int]$max) {
  if (-not $s) { return '' }
  $s = ($s -replace '[\t\r\n]+', ' ' -replace '\s{2,}', ' ').Trim()
  if ($s.Length -gt $max) { $s = $s.Substring(0, $max - 1).TrimEnd() + '…' }
  $s
}

$alle = @(); $o = 0
do {
  $r = Invoke-RestMethod "$api/products?enabled=true&limit=100&offset=$o" -Headers $eh
  $alle += $r.items; $o += 100
} while ($o -lt $r.total)

$kats = @(); $o = 0
do {
  $r = Invoke-RestMethod "$api/categories?limit=100&offset=$o&hidden_categories=true" -Headers $eh
  $kats += $r.items; $o += 100
} while ($o -lt $r.total)
$katId = @{}; foreach ($k in $kats) { $katId[[string]$k.id] = $k }
function Get-Pfad($id) {
  $p = @(); $x = $katId[[string]$id]
  while ($x) { $p = ,([string]$x.name) + $p; $x = if ($x.parentId) { $katId[[string]$x.parentId] } else { $null } }
  $p -join ' > '
}

# Google-Produktkategorie (seit 27.12.2026, Andreas „ja“): sonst ordnet Google z. B. Verteiler als „Metallschmierstoffe“ ein.
# IDs aus https://www.google.com/basepages/producttype/taxonomy-with-ids.de-DE.txt – erste passende Regel (Rubrikpfad) gewinnt.
$GOOGLE_KAT = @(
  @('Fettkartuschen',                                         1753),    # Heimwerkerbedarf > Baumaterial > Schmiermittel
  @('Schutzkappe für',                                        2909),    # … Rohrverbindungsstücke > Rohrkappen & -verschlüsse
  @('Dichtringe',                                             6732),    # … Rohrverbindungsstücke > Dichtungen & O-Ringe
  @('Befestigungsmaterial|Rohrschellen',                      2634),    # … Rohrverbindungsstücke > Rohrschellen
  @('Elektrokabel|Stecker, Sicherung',                        503729),  # Heimwerkerbedarf > Elektrobedarf > Kabelanschlüsse & Steckverbinder
  @('Kolbendetektoren|Näherungssensoren|Steuergeräte',        7261),    # Wirtschaft & Industrie > Automatisierungskomponenten
  @('Überdruckventile|Druckbegrenzungsventile|Rückschlagventil', 2466), # … Rohrverbindungsstücke > Ventile
  @('Hochdruckleitungen|Kunststoffrohre|Schlauchleitung',     6770),    # Heimwerkerbedarf > Bauzubehör > Schmierschläuche
  @('Verschraubungen|Rohrstutzen|Schraubhülsen|Verlängerungen|Verbindungstechnik|Anschlussstecker und Adapter|Schmiernippel', 2710),  # … Rohranschlüsse & Reduzierstücke
  @('Verteiler|Nippelblöcke|Verteilerleisten',                1470),    # Wirtschaft & Industrie > Herstellung
  @('Pumpe|Schmierstoffgeber|Befüllung|Füllgerät',            500096),  # Heimwerkerbedarf > Metallpumpen (engl. Hardware > Pumps)
  @('Leitungsmaterial|Fettfilter|Hochdruckkupplung|Zubehör',  1810)     # Heimwerkerbedarf > … > Rohrverbindungsstücke & -halterungen
)
function Get-GoogleKat([string]$pfad) {
  foreach ($r in $GOOGLE_KAT) { if ($pfad -match $r[0]) { return [string]$r[1] } }
  '1470'   # Rest: Wirtschaft & Industrie > Herstellung
}

$kopf = 'id','title','description','link','image_link','additional_image_link','availability','price','brand','mpn','gtin','identifier_exists','condition','shipping_weight','google_product_category','product_type','custom_label_0','custom_label_1','custom_label_2','custom_label_4'
$stand = Get-Date -Format 'yyyy-MM-dd HH:mm'   # je Lauf neu -> Facebook übernimmt jede Zeile
$zeilen = New-Object System.Collections.Generic.List[string]
$zeilen.Add(($kopf -join "`t"))
$ersatzGewicht = 0; $n = 0; $weg = @{ preis = 0; bild = 0; versteckt = 0; ausgeschlossen = 0 }
$AUSSCHLUSS = '^(Noch nicht fertig|KFG Kundensonderausf|Kundenrabatte)'   # Kundenrabatte = interne Rubriken
foreach ($p in $alle) {
  if (-not (@($p.categoryIds) | ? { $_ -ne $VERSTECKT })) { $weg.versteckt++; continue }
  # Seit 17.12.2026 (Andreas): Rubriken „Noch nicht fertig“ und „KFG Kundensonderausführungen“ nicht an Google/Facebook
  $gueltig = @($p.categoryIds | ? { $_ -ne $VERSTECKT -and (Get-Pfad $_) -notmatch $AUSSCHLUSS })
  if (-not $gueltig) { $weg.ausgeschlossen++; continue }
  if (-not $p.price -or $p.price -le 0) { $weg.preis++; continue }
  if (-not $p.imageUrl) { $weg.bild++; continue }

  $attr = @{}; foreach ($a in @($p.attributes)) { if ($a.value) { if ($a.show -ne 'NOTSHOW') { $attr[[string]$a.name] = [string]$a.value };   # seit 29.12.2026: versteckte Merkmale nie an Google
    if ($a.id -eq $MARKE_ID) { $attr['__marke'] = [string]$a.value } } }
  $marke = if ($attr['__marke']) { $attr['__marke'] } else { 'W. H. Fischer' }
  if ($marke -match '(?i)beka|groeneveld') { $marke = 'Groeneveld-BEKA' }
  elseif ($marke -match '(?i)samoa') { $marke = 'Samoa-Hallbauer' }
  $mpn = ''; foreach ($m in $NR_MERKMALE) { if ($attr[$m]) { $mpn = $attr[$m]; break } }
  if (-not $mpn -and $p.sku) { $mpn = $p.sku }

  # Block Vergleichsnummern (div.wf-nummern, nummern_schreiben.ps1): hinten angehängt, wird nie durch die 1500 Zeichen abgeschnitten
  $nummern = ''; $m = [regex]::Match([string]$p.description, '(?s)(<div class="wf-nummern">)?\s*<p><strong>Vergleichsnummern:.*?</ul>\s*(</div>)?')
  if ($m.Success) { $nummern = (Get-Text ($m.Value -replace '</li>\s*<li>', ' · ')) }
  if ($marke -in 'autosen', 'ifm' -and $nummern -match "$($marke):\s*([A-Z]{2,3}\d{2,4}[A-Z]?)") { $mpn = $Matches[1] }   # zugekaufte Kabel/Stecker: Herstellernummer passend zur Marke (29.12.2026)
  if ($marke -eq 'Hella' -and $p.description -match '\b\d[A-Z]{2} \d{3} \d{3}-\d{3}\b') { $mpn = $Matches[0] } elseif ($marke -in 'Mean Well', 'Lapp' -and $p.sku) { $mpn = [string]$p.sku }   # SKU = Herstellernummer
  $gtin = [string](@($p.attributes | ? { $_.id -eq 171262830 -and $_.value -match '^\d{13}$' } | % { $_.value })[0])   # EAN je Stück, nur wenn im Shop hinterlegt
  $besch = Get-Text $(if ($m.Success) { ([string]$p.description).Remove($m.Index, $m.Length) } else { $p.description })
  if ($besch.Length -lt 30) { $besch = (Get-Text $p.seoDescription) }
  if ($besch.Length -lt 30) { $besch = "$($p.name) – Ersatzteil für Zentralschmieranlagen von W. H. Fischer Zentralschmiertechnik, Duisburg." }

  # Seit 02.01.2027: Ist das erste Shopbild ein Bild mit Beschriftung (Alt-Text enthält „Infobild“), bekommt Google das erste schlichte Bild
  $haupt = [string]$p.imageUrl; $mi = @($p.media.images | Sort-Object orderBy)
  if ($mi.Count -and [string]$mi[0].alt.main -match 'Infobild') { $e = @($mi | ? { [string]$_.alt.main -notmatch 'Infobild|QR-' })[0]; if ($e.image1500pxUrl) { $haupt = [string]$e.image1500pxUrl } }
  $bilder = @($p.galleryImages | ? { $_.url -and $_.url -ne $haupt } | Select -First 10 | % { $_.url }) -join ','
  $verf = if ($p.unlimited -or $p.inStock) { 'in_stock' } else { 'out_of_stock' }
  $brutto = [math]::Round([double]$p.price * $MWST, 2, [MidpointRounding]::AwayFromZero)
  $gewicht = if ($p.weight -and $p.weight -ge 1) { ('{0} g' -f [math]::Round([double]$p.weight)) } else { '' }
  # Ersatzgewicht nur für Google (Shop-Gewichte nie ändern): fehlt/0 → 1 kg, Pumpen über 1.000 € netto → 12 kg
  if (-not $gewicht) {
    $istPumpe = (@($p.categoryIds) | % { Get-Pfad $_ }) -match '^Elektropumpen' -and $p.price -gt 1000
    $gewicht = if ($istPumpe) { '12000 g' } else { '1000 g' }
    $ersatzGewicht++
  }
  $kid = if ($p.defaultCategoryId -and $gueltig -contains $p.defaultCategoryId) { $p.defaultCategoryId } else { $gueltig[0] }
  $typ = Get-Sauber (Get-Pfad $kid) 750
  # Rubrik-Ebenen 1-3 einzeln (seit 17.12.2026): Facebook/WhatsApp-Sammlungen filtern exakt darauf
  $eb = @((Get-Pfad $kid) -split ' > ') + @('', '', '')

  $werte = @(
    [string]$p.id,
    (Get-Sauber $p.name 150),
    $(if ($nummern) { (Get-Sauber $besch ([Math]::Max(200, 1490 - $nummern.Length))) + ' ' + $nummern } else { Get-Sauber $besch 1500 }),
    [string]$p.url,
    $haupt,
    $bilder,
    $verf,
    ($brutto.ToString('0.00', $inv) + ' EUR'),
    (Get-Sauber $marke 70),
    (Get-Sauber $mpn 70),
    $gtin,
    $(if ($mpn) { 'yes' } else { 'no' }),
    'new',
    $gewicht,
    (Get-GoogleKat (Get-Pfad $kid)),
    $typ,
    (Get-Sauber $eb[0] 100),
    (Get-Sauber $eb[1] 100),
    (Get-Sauber $eb[2] 100),
    ('Stand ' + $stand)   # zwingt Facebook, jede Zeile neu zu übernehmen
  )
  $zeilen.Add(($werte -join "`t")); $n++
}
[IO.File]::WriteAllLines($Ziel, $zeilen, (New-Object Text.UTF8Encoding($false)))
"Produkte im Feed: $n · ohne Preis: $($weg.preis) · ohne Bild: $($weg.bild) · nur versteckt: $($weg.versteckt) · ausgeschlossen: $($weg.ausgeschlossen) · Ersatzgewicht: $ersatzGewicht · Datei: $Ziel"
