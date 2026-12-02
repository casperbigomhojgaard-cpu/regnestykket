# Eksporterer det offentlige indhold fra regnestykket.dk til mappen shopify\ (kør igen for at opdatere).
# Henter: blogartikler, sider, politikker, produkter og kollektioner (JSON) og alle billeder i Shopify Files.
# Kladder er ikke offentlige og kommer derfor ikke med i produkter.json.
param([string]$Out = $PSScriptRoot)
$ErrorActionPreference = 'Stop'
$base = 'https://regnestykket.dk'
$ua = @{ 'User-Agent' = 'regnestykket-export' }
$utf8 = New-Object Text.UTF8Encoding($false)
function Start-Milliseconds($ms) { [Threading.Thread]::Sleep($ms) }

function Get-Text($url) {
  # Shopify rate-limits quick requests, so pause between calls and retry on errors.
  for ($try = 1; ; $try++) {
    Start-Milliseconds 1500
    try { $r = Invoke-WebRequest -UseBasicParsing -Uri $url -Headers $ua; break }
    catch { if ($try -ge 6) { throw }; Start-Milliseconds (10000 * $try) }
  }
  $ms = New-Object IO.MemoryStream; $r.RawContentStream.CopyTo($ms)
  return [Text.Encoding]::UTF8.GetString($ms.ToArray())
}
function Save-Text($path, $text) {
  New-Item -ItemType Directory -Force (Split-Path $path) | Out-Null
  [IO.File]::WriteAllText($path, $text, $utf8)
}
function Get-Between($html, $startPattern) {
  # Returns the element that matches $startPattern, including nested divs.
  $m = [regex]::Match($html, $startPattern)
  if (-not $m.Success) { return $null }
  $i = $m.Index; $depth = 0
  foreach ($t in [regex]::Matches($html.Substring($i), '<div\b|</div>')) {
    if ($t.Value -eq '</div>') { $depth-- } else { $depth++ }
    if ($depth -eq 0) { return $html.Substring($i, $t.Index + 6) }
  }
  return $html.Substring($i)
}

# Blog articles (full HTML from the Atom feed)
$feed = [xml](Get-Text "$base/blogs/guides.atom")
foreach ($e in $feed.feed.entry) {
  $link = ($e.link | Where-Object { $_.rel -eq 'alternate' } | Select-Object -First 1).href
  if (-not $link) { $link = $e.link.href }
  $handle = ($link -split '/')[-1]
  $title = $e['title'].InnerText.Trim(); $summary = $e['summary'].InnerText.Trim(); $content = $e['content'].InnerText.Trim()
  $doc = "<!-- $link -->`n<!-- uddrag: $summary -->`n<h1>$title</h1>`n$content`n"
  Save-Text (Join-Path $Out "blog\$handle.html") $doc
  "blog: $handle"
}

# Pages linked from the shop (e.g. Kontakt)
$front = Get-Text "$base/"
$pages = [regex]::Matches($front, 'href="(/pages/[^"#?]+)"') | ForEach-Object { $_.Groups[1].Value } | Sort-Object -Unique
foreach ($p in $pages) {
  $html = Get-Text "$base$p"
  $body = Get-Between $html '<div[^>]*class="[^"]*\brte\b[^"]*"'
  if (-not $body) { $body = ([regex]::Match($html, '(?s)<main.*?</main>')).Value }
  Save-Text (Join-Path $Out ("sider\" + ($p -split '/')[-1] + '.html')) "<!-- $base$p -->`n$body`n"
  "side: $p"
}

# Policies
foreach ($p in 'terms-of-service','privacy-policy','refund-policy','shipping-policy','contact-information') {
  try {
    $html = Get-Text "$base/policies/$p"
    $body = Get-Between $html '<div class="shopify-policy__container"'
    Save-Text (Join-Path $Out "politikker\$p.html") "<!-- $base/policies/$p -->`n$body`n"
    "politik: $p"
  } catch { "politik mangler: $p" }
}

# Products and collections (published only)
Save-Text (Join-Path $Out 'produkter.json') (Get-Text "$base/products.json?limit=250")
Save-Text (Join-Path $Out 'kollektioner.json') (Get-Text "$base/collections.json?limit=250")
"produkter.json og kollektioner.json"
