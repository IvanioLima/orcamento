param(
  [switch]$Onerada,
  [string]$Url = "",
  [string]$Zip = "",
  [string]$Lista = "",
  [string]$Saida = "",
  [int]$Concorrencia = 12,
  [switch]$SemCache,
  [switch]$IgnorarSsl,
  [switch]$Ajuda
)

$ErrorActionPreference = "Stop"

if ($Ajuda) {
  Write-Host ""
  Write-Host "Extrator Oficial SEINFRA-CE -> Banco JSON (Windows PowerShell nativo)"
  Write-Host ""
  Write-Host "Uso:"
  Write-Host "  powershell -ExecutionPolicy Bypass -File .\extrair-seinfra.ps1 [opcoes]"
  Write-Host ""
  Write-Host "Opcoes:"
  Write-Host "  -Zip <arquivo.zip>    Converte o pacote oficial 'Arquivos CD (*-html.zip)' da SEINFRA"
  Write-Host "  -Onerada              Extrai a tabela Onerada (padrao: Desonerada 028.1)"
  Write-Host "  -Url <URL>            URL base da pasta /html da SEINFRA"
  Write-Host "  -Lista <arquivo>      Arquivo .txt ou .csv com codigos (ex.: C2920)"
  Write-Host "  -Saida <arquivo.json> Nome do JSON gerado (padrao: seinfra-desonerada.json)"
  Write-Host "  -Concorrencia <N>     Downloads simultaneos (padrao: 12)"
  Write-Host "  -SemCache             Ignora cache parcial e baixa tudo novamente"
  Write-Host "  -IgnorarSsl           Ignora erro de certificado SSL se ocorrer"
  Write-Host "  -Ajuda                Mostra esta ajuda"
  Write-Host ""
  exit 0
}

$URL_DESONERADA = "https://sin.seinfra.ce.gov.br/site-seinfra/siproce/desonerada/html"
$URL_ONERADA = "https://sin.seinfra.ce.gov.br/site-seinfra/siproce/onerada/html"

if (-not $Url) {
  $Url = if ($Onerada) { $URL_ONERADA } else { $URL_DESONERADA }
}
$Url = $Url.TrimEnd("/")

if (-not $Saida) {
  $Saida = if ($Onerada) { "seinfra-onerada.json" } else { "seinfra-desonerada.json" }
}
if ($Concorrencia -lt 1) { $Concorrencia = 1 }
if ($Concorrencia -gt 30) { $Concorrencia = 30 }

# Configura TLS 1.2+ e HttpClient
try {
  [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor 3072
} catch {}

if ($IgnorarSsl) {
  [Net.ServicePointManager]::ServerCertificateValidationCallback = { $true }
}

Add-Type -AssemblyName System.Net.Http
Add-Type -AssemblyName System.Web

$handler = New-Object System.Net.Http.HttpClientHandler
if ($IgnorarSsl) {
  try {
    $handler.ServerCertificateCustomValidationCallback = [System.Net.Http.HttpClientHandler]::DangerousAcceptAnyServerCertificateValidator
  } catch {
    try {
      $handler.ServerCertificateCustomValidationCallback = { param($a, $b, $c, $d) return $true }
    } catch {}
  }
}
$http = New-Object System.Net.Http.HttpClient($handler)
$http.Timeout = [TimeSpan]::FromSeconds(25)
$http.DefaultRequestHeaders.UserAgent.ParseAdd("Mozilla/5.0 (compatible; OrcamentoDeObras-Extrator/1.0)")

$INV = [System.Globalization.CultureInfo]::InvariantCulture
$UTF8_SEM_BOM = New-Object System.Text.UTF8Encoding($false)
$UTF8_ESTRITO = New-Object System.Text.UTF8Encoding($false, $true)
$WIN1252 = [System.Text.Encoding]::GetEncoding(1252)

function Normalizar([string]$s) {
  if ([string]::IsNullOrEmpty($s)) { return "" }
  $d = $s.Normalize([System.Text.NormalizationForm]::FormD)
  $sb = New-Object System.Text.StringBuilder
  foreach ($ch in $d.ToCharArray()) {
    if ([System.Globalization.CharUnicodeInfo]::GetUnicodeCategory($ch) -ne [System.Globalization.UnicodeCategory]::NonSpacingMark) {
      [void]$sb.Append($ch)
    }
  }
  return ([regex]::Replace($sb.ToString().ToLowerInvariant(), "\s+", " ")).Trim()
}

function Ler-Numero([string]$v) {
  if ([string]::IsNullOrWhiteSpace($v)) { return 0.0 }
  $s = ($v -replace '[R$\s]', '').Trim()
  if (-not $s) { return 0.0 }
  if ($s.Contains(",")) {
    $s = $s.Replace(".", "").Replace(",", ".")
  } elseif ($s -match '^-?\d{1,3}(\.\d{3})+$') {
    $s = $s.Replace(".", "")
  }
  $n = 0.0
  if ([double]::TryParse($s, [System.Globalization.NumberStyles]::Any, $INV, [ref]$n)) {
    return $n
  }
  return 0.0
}

function Arred([double]$val, [int]$casas) {
  return [Math]::Round($val + 1e-12, $casas, [System.MidpointRounding]::AwayFromZero)
}

function Escapar-Json([string]$s) {
  if ($null -eq $s) { return '""' }
  $sb = New-Object System.Text.StringBuilder
  [void]$sb.Append('"')
  foreach ($ch in $s.ToCharArray()) {
    $code = [int]$ch
    if ($ch -eq '"') { [void]$sb.Append('\"') }
    elseif ($ch -eq '\') { [void]$sb.Append('\\') }
    elseif ($code -eq 8) { [void]$sb.Append('\b') }
    elseif ($code -eq 12) { [void]$sb.Append('\f') }
    elseif ($code -eq 10) { [void]$sb.Append('\n') }
    elseif ($code -eq 13) { [void]$sb.Append('\r') }
    elseif ($code -eq 9) { [void]$sb.Append('\t') }
    elseif ($code -lt 32) { [void]$sb.AppendFormat('\u{0:x4}', $code) }
    else { [void]$sb.Append($ch) }
  }
  [void]$sb.Append('"')
  return $sb.ToString()
}

function Fmt-NumJson([double]$n) {
  return $n.ToString("G15", $INV)
}

function Limpar-Celula([string]$raw) {
  if ([string]::IsNullOrEmpty($raw)) { return "" }
  $semBr = [regex]::Replace($raw, '<br\s*/?>', ' ', [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
  $semTag = [regex]::Replace($semBr, '<[^>]+>', ' ')
  $dec = [System.Net.WebUtility]::HtmlDecode($semTag)
  return ([regex]::Replace($dec, '\s+', ' ')).Trim()
}

function Detectar-Subgrupo([string]$s) {
  $norm = (Normalizar $s).TrimEnd(':', '-').Trim()
  if (-not $norm -or $norm.StartsWith("total ") -or $norm -eq "total") { return $null }
  if ($norm -match '^mao[\s-]+de[\s-]+obra\b') { return "mao_de_obra" }
  if ($norm -match '^materia(l|is)\b') { return "materiais" }
  if ($norm -match '^equipamentos?\b' -or $norm.Contains("chorario")) { return "equipamentos" }
  if ($norm -match '^(servicos?|atividades?\s+auxiliares|outros?)\b') { return "servicos" }
  return $null
}

function Decodificar-Bytes([byte[]]$bytes, [string]$charset = "") {
  if ($charset -match '(iso-8859-1|windows-1252)') {
    return $WIN1252.GetString($bytes)
  }
  try {
    return $UTF8_ESTRITO.GetString($bytes)
  } catch {
    return $WIN1252.GetString($bytes)
  }
}

function Baixar-Lote([string[]]$urls) {
  $res = @{}
  $pendentes = @($urls)
  $ultimoErro = ""
  for ($tent = 1; $tent -le 3; $tent++) {
    if ($pendentes.Count -eq 0) { break }
    $tasks = @()
    foreach ($u in $pendentes) {
      $tasks += [pscustomobject]@{ Url = $u; Task = $http.GetAsync($u) }
    }
    try {
      [System.Threading.Tasks.Task[]]$listaTasks = @($tasks | ForEach-Object { $_.Task })
      [System.Threading.Tasks.Task]::WaitAll($listaTasks)
    } catch {
      # Erros individuais tratados item a item abaixo
    }

    $prox = New-Object System.Collections.Generic.List[string]
    foreach ($item in $tasks) {
      $u = $item.Url
      $t = $item.Task
      if ($t.IsFaulted -or $t.IsCanceled) {
        $msgErr = if ($t.Exception) { $t.Exception.GetBaseException().Message } else { "Timeout" }
        $msgNorm = Normalizar $msgErr
        if ($msgNorm -match 'ssl|tls|certificate|authenticat|trust|certificado|confianca|handshake') {
          throw "Erro de certificado SSL/TLS ao acessar o site da SEINFRA ($msgErr). Rode novamente acrescentando -IgnorarSsl ou baixe o pacote *-html.zip no site e use -Zip."
        }
        $ultimoErro = $msgErr
        $prox.Add($u)
        continue
      }
      $resp = $t.Result
      if ([int]$resp.StatusCode -eq 404) {
        $res[$u] = $null
        $resp.Dispose()
        continue
      }
      if (-not $resp.IsSuccessStatusCode) {
        $ultimoErro = "HTTP $([int]$resp.StatusCode)"
        $resp.Dispose()
        $prox.Add($u)
        continue
      }
      $bytes = $resp.Content.ReadAsByteArrayAsync().GetAwaiter().GetResult()
      $ct = ""
      if ($resp.Content.Headers.ContentType) { $ct = [string]$resp.Content.Headers.ContentType.CharSet }
      $res[$u] = Decodificar-Bytes $bytes $ct
      $resp.Dispose()
    }

    $pendentes = $prox.ToArray()
    if ($pendentes.Count -gt 0 -and $tent -lt 3) {
      Start-Sleep -Milliseconds (400 * $tent)
    }
  }
  if ($pendentes.Count -gt 0 -and $ultimoErro) {
    $res["__ERRO__"] = $ultimoErro
  }
  return $res
}

function Extrair-LinksHtml([string]$html) {
  $indices = New-Object System.Collections.Generic.List[string]
  $codigos = New-Object System.Collections.Generic.List[string]

  $ms = [regex]::Matches($html, '(?:href|location(?:\.href)?)\s*=\s*["'']([^"''?#]+\.html)(?:[?#][^"'']*)?["'']', [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
  foreach ($m in $ms) {
    $arq = ($m.Groups[1].Value -split '/')[-1]
    if (-not $arq) { continue }
    if ($arq -match '^C\d+[A-Z0-9._-]*\.html$') {
      $codigos.Add(($arq -replace '\.html$', '').ToUpperInvariant())
    } elseif ($arq -match '^\d+(?:\.\d+)*\.html$') {
      $indices.Add($arq)
    }
  }

  $tds = [regex]::Matches($html, '<td\b[^>]*>([\s\S]*?)</td>', [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
  foreach ($m in $tds) {
    $val = Limpar-Celula $m.Groups[1].Value
    if ($val -match '^C\d{3,6}[A-Z]?$') {
      $codigos.Add($val.ToUpperInvariant())
    } elseif ($val -match '^\d+(?:\.\d+){0,2}$') {
      $indices.Add("$val.html")
    }
  }

  return [pscustomobject]@{
    Indices = @($indices | Select-Object -Unique)
    Codigos = @($codigos | Select-Object -Unique)
  }
}

function Extrair-ComposicaoHtml([string]$html, [string]$codigoFallback) {
  $limpo = [regex]::Replace($html, '<script[\s\S]*?</script>', '', [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
  $limpo = [regex]::Replace($limpo, '<style[\s\S]*?</style>', '', [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)

  $textoNorm = Normalizar (Limpar-Celula $limpo)
  $versao = ""
  $mVer = [regex]::Match($textoNorm, 'versao\s*([0-9.]+(?:\s*-\s*enc\.?\s*sociais\s*[0-9.,]+%)?)')
  if ($mVer.Success) {
    $versao = $mVer.Groups[1].Value.ToUpperInvariant()
  }

  $codigo = $codigoFallback.Trim().ToUpperInvariant()
  $descricao = ""
  $unidade = "UN"
  $encargos = "INCLUSO"
  $bdi = 0.0
  $precoAdotado = $null
  $totalGeralPagina = $null
  $grupo = $null
  $leuTabelaItens = $false
  $encerrado = $false
  $itens = New-Object System.Collections.Generic.List[object]

  $trs = [regex]::Matches($limpo, '<tr\b[^>]*>[\s\S]*?</tr>', [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
  foreach ($tr in $trs) {
    if ($encerrado) { break }
    $tds = [regex]::Matches($tr.Value, '<t[dh]\b[^>]*>[\s\S]*?</t[dh]>', [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
    $cels = New-Object System.Collections.Generic.List[string]
    foreach ($td in $tds) {
      $txt = Limpar-Celula $td.Value
      if ($txt -ne "") { $cels.Add($txt) }
    }
    if ($cels.Count -eq 0) { continue }

    $linhaTexto = ($cels -join " | ")
    $linhaNorm = Normalizar $linhaTexto

    if (-not $leuTabelaItens) {
      $mUn = [regex]::Match($linhaTexto, '\bUnid(?:ade)?\s*:\s*([^\s|]+)', [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
      if ($mUn.Success) { $unidade = $mUn.Groups[1].Value.Trim().ToUpperInvariant() }

      $mAd = [regex]::Match($linhaNorm, 'preco\s+adotado\s*:\s*([\d.,]+)')
      if ($mAd.Success) { $precoAdotado = Ler-Numero $mAd.Groups[1].Value }
    }

    if (-not $descricao -and -not $leuTabelaItens) {
      foreach ($c in $cels) {
        $cNorm = Normalizar $c
        if ($cNorm -match '^tabela\s+de\s+custos') { continue }
        $mCab = [regex]::Match($c, '^([A-Za-z0-9._-]+)\s*-\s*(.+)$')
        if ($mCab.Success) {
          $codigo = $mCab.Groups[1].Value.Trim().ToUpperInvariant()
          $descBruta = $mCab.Groups[2].Value
          $idxAdot = [regex]::Match((Normalizar $descBruta), '\bpreco\s+adotado\s*:')
          if ($idxAdot.Success) {
            # corta antes de Preco Adotado na string original
            $mCorte = [regex]::Match($descBruta, '\bPre.{1,3}o\s+Adotado\s*:.*$', [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
            if ($mCorte.Success) { $descBruta = $descBruta.Substring(0, $mCorte.Index) }
          }
          $descBruta = [regex]::Replace($descBruta, '\bUnid(?:ade)?\s*:.*$', '', [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
          $descricao = $descBruta.Trim()
          break
        }
      }
      if ($descricao) { continue }
    }

    if ($cels.Count -ge 4) {
      $n0 = Normalizar $cels[0]
      $n1 = Normalizar $cels[1]
      if (($n0 -eq "codigo" -or $n0 -eq "cod") -and $n1.Contains("descri")) {
        $leuTabelaItens = $true
        continue
      }
    }

    $dist = @($cels | Select-Object -Unique)
    if ($dist.Count -eq 1) {
      $n = (Normalizar $dist[0]).TrimEnd(':')
      if ($n.StartsWith("total ") -and $n -ne "total geral" -and $n -ne "total simples") { continue }
      $g = Detectar-Subgrupo $dist[0]
      if ($g) {
        $grupo = $g
        $leuTabelaItens = $true
      }
      continue
    }

    $rotPrim = (Normalizar $cels[0]).TrimEnd(':')
    $rotPen = if ($cels.Count -ge 2) { (Normalizar $cels[$cels.Count - 2]).TrimEnd(':') } else { "" }
    $rot = if ($rotPrim -in @("total simples", "encargos", "encargos sociais", "bdi", "valor bdi", "total geral", "valor geral") -or $rotPrim.StartsWith("total ")) {
      $rotPrim
    } else {
      $rotPen
    }

    if ($rot -eq "total simples" -or $rot -eq "subtotal" -or ($rot.StartsWith("total ") -and $rot -ne "total geral")) {
      continue
    }
    if ($rot -eq "encargos" -or $rot -eq "encargos sociais") {
      $vEnc = $cels[$cels.Count - 1]
      if ($vEnc) { $encargos = $vEnc }
      continue
    }
    if ($rot -eq "bdi" -or $rot -eq "valor bdi") {
      $bdi = Ler-Numero $cels[$cels.Count - 1]
      continue
    }
    if ($rot -eq "total geral" -or $rot -eq "valor geral") {
      $totalGeralPagina = Ler-Numero $cels[$cels.Count - 1]
      $encerrado = $true
      continue
    }

    if ($grupo -and $cels.Count -ge 5) {
      $leuTabelaItens = $true
      $codItem = $cels[0]
      $descItem = $cels[1]
      $unItem = $cels[2].ToUpperInvariant()
      if (-not $unItem) { $unItem = "UN" }
      $coef = Ler-Numero $cels[3]
      $preco = Ler-Numero $cels[4]
      if ($descItem -and ($coef -gt 0 -or $preco -gt 0)) {
        $itens.Add([pscustomobject]@{
          id = "$codigo-$($itens.Count + 1)"
          grupo = $grupo
          codigo = $codItem
          descricao = $descItem
          unidade = $unItem
          coeficiente = $coef
          preco = $preco
        })
      }
    }
  }

  if (-not $codigo -or -not $descricao -or $itens.Count -eq 0) {
    return [pscustomobject]@{
      vazio = $true
      versao = $versao
      codigo = $codigoFallback
      totalPagina = $null
      totalCalculado = 0.0
      divergencia = 0.0
      composicao = $null
    }
  }

  # Calculo oficial do app: 4 casas por item/subgrupo, 2 casas no total
  $somaGrupos = 0.0
  foreach ($gId in @("mao_de_obra", "materiais", "equipamentos", "servicos")) {
    $doGrupo = @($itens | Where-Object { $_.grupo -eq $gId })
    if ($doGrupo.Count -eq 0) { continue }
    $somaGrupo = 0.0
    foreach ($it in $doGrupo) {
      $somaGrupo += Arred ($it.coeficiente * $it.preco) 4
    }
    $somaGrupos += Arred $somaGrupo 4
  }
  $totalSimples = Arred $somaGrupos 2
  $bdiVal = Arred $bdi 2
  $valorGeral = Arred ($totalSimples + $bdiVal) 2
  $ref = if ($null -ne $totalGeralPagina) { $totalGeralPagina } else { $precoAdotado }
  $divergencia = if ($null -ne $ref) { Arred ([Math]::Abs($valorGeral - $ref)) 2 } else { 0.0 }

  return [pscustomobject]@{
    vazio = $false
    versao = $versao
    codigo = $codigo
    totalPagina = $ref
    totalCalculado = $valorGeral
    divergencia = $divergencia
    composicao = [pscustomobject]@{
      codigo = $codigo
      descricao = $descricao
      unidade = $unidade
      encargos = $encargos
      bdi = $bdiVal
      total = $valorGeral
      itens = $itens.ToArray()
    }
  }
}

function Serializar-ComposicaoJson($c) {
  $sb = New-Object System.Text.StringBuilder
  [void]$sb.Append('{"codigo":')
  [void]$sb.Append((Escapar-Json $c.codigo))
  [void]$sb.Append(',"descricao":')
  [void]$sb.Append((Escapar-Json $c.descricao))
  [void]$sb.Append(',"unidade":')
  [void]$sb.Append((Escapar-Json $c.unidade))
  [void]$sb.Append(',"encargos":')
  [void]$sb.Append((Escapar-Json $c.encargos))
  [void]$sb.Append(',"bdi":')
  [void]$sb.Append((Fmt-NumJson $c.bdi))
  [void]$sb.Append(',"total":')
  [void]$sb.Append((Fmt-NumJson $c.total))
  [void]$sb.Append(',"itens":[')
  for ($i = 0; $i -lt $c.itens.Count; $i++) {
    $it = $c.itens[$i]
    if ($i -gt 0) { [void]$sb.Append(',') }
    [void]$sb.Append('{"id":')
    [void]$sb.Append((Escapar-Json $it.id))
    [void]$sb.Append(',"grupo":')
    [void]$sb.Append((Escapar-Json $it.grupo))
    [void]$sb.Append(',"codigo":')
    [void]$sb.Append((Escapar-Json $it.codigo))
    [void]$sb.Append(',"descricao":')
    [void]$sb.Append((Escapar-Json $it.descricao))
    [void]$sb.Append(',"unidade":')
    [void]$sb.Append((Escapar-Json $it.unidade))
    [void]$sb.Append(',"coeficiente":')
    [void]$sb.Append((Fmt-NumJson $it.coeficiente))
    [void]$sb.Append(',"preco":')
    [void]$sb.Append((Fmt-NumJson $it.preco))
    [void]$sb.Append('}')
  }
  [void]$sb.Append(']}')
  return $sb.ToString()
}

# ------------------------------------------------------------ Fluxo principal

try {
  $codigos = New-Object System.Collections.Generic.List[string]
  $cache = @{}

  if ($Zip) {
    $zipPath = [System.IO.Path]::GetFullPath((Join-Path (Get-Location) $Zip))
    if (-not (Test-Path $Zip)) { throw "Arquivo ZIP nao encontrado: $Zip" }
    $zipPath = (Resolve-Path $Zip).Path
    Write-Host "Lendo pacote ZIP oficial: $zipPath"
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $arc = [System.IO.Compression.ZipFile]::OpenRead($zipPath)
    try {
      $entradas = @($arc.Entries | Where-Object { ($_.Name -match '^C\d+[A-Z0-9._-]*\.html?$') -and ($_.FullName -notmatch '__MACOSX') })
      Write-Host ("Arquivos de composicao encontrados no ZIP: {0}" -f $entradas.Count)
      $idxZip = 0
      foreach ($ent in $entradas) {
        $cod = ($ent.Name -replace '\.html?$', '').ToUpperInvariant()
        if ($cache.ContainsKey($cod)) { continue }
        $st = $ent.Open()
        $ms = New-Object System.IO.MemoryStream
        try {
          $st.CopyTo($ms)
          $html = Decodificar-Bytes $ms.ToArray() ""
        } finally {
          $ms.Dispose()
          $st.Dispose()
        }
        $r = Extrair-ComposicaoHtml $html $cod
        $cache[$cod] = $r
        $codigos.Add($cod)
        $idxZip++
        if ($idxZip % 100 -eq 0 -or $idxZip -eq $entradas.Count) {
          $pct = [Math]::Round(($idxZip / [Math]::Max(1, $entradas.Count)) * 100)
          Write-Host -NoNewline ("`r  Extraidas do ZIP: {0}/{1} ({2}%)   " -f $idxZip, $entradas.Count, $pct)
        }
      }
      Write-Host ""
    } finally {
      $arc.Dispose()
    }
  } else {
    if ($Lista) {
      if (-not (Test-Path $Lista)) { throw "Arquivo de lista nao encontrado: $Lista" }
      $txtLista = [System.IO.File]::ReadAllText($Lista)
      $ms = [regex]::Matches($txtLista.ToUpperInvariant(), '\bC\d{3,6}[A-Z]?\b')
      $setL = New-Object System.Collections.Generic.HashSet[string]
      foreach ($m in $ms) { [void]$setL.Add($m.Value) }
      foreach ($c in ($setL | Sort-Object)) { $codigos.Add($c) }
    } else {
      Write-Host "Consultando indice da SEINFRA em: $Url/index.html"
      $visitadas = New-Object System.Collections.Generic.HashSet[string]
      [void]$visitadas.Add("index.html")
      $fila = New-Object System.Collections.Generic.List[string]
      $fila.Add("index.html")
      $descobertos = New-Object System.Collections.Generic.HashSet[string]

      while ($fila.Count -gt 0) {
        $qtdLote = [Math]::Min($Concorrencia, $fila.Count)
        $loteArqs = @($fila.GetRange(0, $qtdLote))
        $fila.RemoveRange(0, $qtdLote)

        $urlsLote = @($loteArqs | ForEach-Object { "$Url/$_" })
        $paginas = Baixar-Lote $urlsLote
        if ($paginas.ContainsKey("__ERRO__") -and $descobertos.Count -eq 0 -and $visitadas.Count -eq 1) {
          throw ("Falha ao acessar $Url/index.html: " + $paginas["__ERRO__"] + ". Tente com -IgnorarSsl ou baixe o pacote 'Arquivos CD (*-html.zip)' no site da SEINFRA e envie direto no app.")
        }
        foreach ($u in $urlsLote) {
          $html = $paginas[$u]
          if (-not $html) { continue }
          $links = Extrair-LinksHtml $html
          foreach ($c in $links.Codigos) { [void]$descobertos.Add($c) }
          foreach ($p in $links.Indices) {
            if ($visitadas.Add($p)) { $fila.Add($p) }
          }
        }
        Write-Host -NoNewline ("`r  Paginas de indice lidas: {0} | Codigos descobertos: {1}   " -f $visitadas.Count, $descobertos.Count)
      }
      Write-Host ""
      foreach ($c in ($descobertos | Sort-Object)) { $codigos.Add($c) }
    }

    if ($codigos.Count -eq 0) {
      throw "Nenhum codigo de composicao (Cxxxx) encontrado. Dica: baixe o arquivo *-html.zip na pagina de downloads da SEINFRA e importe direto no app."
    }
    Write-Host ("Total de codigos a extrair: {0}" -f $codigos.Count)

    $modo = if ($Onerada) { "onerada" } else { "desonerada" }
    $dirCache = Join-Path (Get-Location) (Join-Path ".cache-seinfra" $modo)
    $arqCache = Join-Path $dirCache "itens.jsonl"

    if ($SemCache -and (Test-Path $dirCache)) {
      Remove-Item -Recurse -Force $dirCache -ErrorAction SilentlyContinue
    }
    if (-not (Test-Path $dirCache)) {
      New-Item -ItemType Directory -Path $dirCache -Force | Out-Null
    }

    if ((-not $SemCache) -and (Test-Path $arqCache)) {
      foreach ($linha in [System.IO.File]::ReadLines($arqCache, $UTF8_SEM_BOM)) {
        if ([string]::IsNullOrWhiteSpace($linha)) { continue }
        try {
          $obj = $linha | ConvertFrom-Json
          if ($obj.codigo) { $cache[$obj.codigo] = $obj }
        } catch {}
      }
    }

    $pendentes = @($codigos | Where-Object { -not $cache.ContainsKey($_) })
    if ($pendentes.Count -lt $codigos.Count) {
      Write-Host ("Cache aproveitado: {0} composicoes ja baixadas, faltam {1}." -f ($codigos.Count - $pendentes.Count), $pendentes.Count)
    }

    $sw = New-Object System.IO.StreamWriter($arqCache, $true, $UTF8_SEM_BOM)
    try {
      $feitos = $codigos.Count - $pendentes.Count
      for ($i = 0; $i -lt $pendentes.Count; $i += $Concorrencia) {
        $fim = [Math]::Min($i + $Concorrencia - 1, $pendentes.Count - 1)
        $loteCods = @($pendentes[$i..$fim])
        $mapaUrlCod = @{}
        $urlsLote = @()
        foreach ($c in $loteCods) {
          $u = "$Url/$c.html"
          $mapaUrlCod[$u] = $c
          $urlsLote += $u
        }

        $baixados = Baixar-Lote $urlsLote
        foreach ($u in $urlsLote) {
          $cod = $mapaUrlCod[$u]
          if (-not $baixados.ContainsKey($u)) { continue }
          $html = $baixados[$u]
          if ($null -eq $html) {
            $regVazio = [pscustomobject]@{ vazio = $true; codigo = $cod; versao = ""; totalPagina = $null; totalCalculado = 0.0; divergencia = 0.0; composicao = $null }
            $cache[$cod] = $regVazio
            $sw.WriteLine(($regVazio | ConvertTo-Json -Depth 3 -Compress))
          } else {
            $r = Extrair-ComposicaoHtml $html $cod
            $cache[$cod] = $r
            $compJson = if ($r.composicao) { Serializar-ComposicaoJson $r.composicao } else { "null" }
            $totPagJson = if ($null -ne $r.totalPagina) { Fmt-NumJson $r.totalPagina } else { "null" }
            $linhaJson = '{"vazio":' + $(if ($r.vazio) { 'true' } else { 'false' }) +
              ',"codigo":' + (Escapar-Json $cod) +
              ',"versao":' + (Escapar-Json $r.versao) +
              ',"totalPagina":' + $totPagJson +
              ',"totalCalculado":' + (Fmt-NumJson $r.totalCalculado) +
              ',"divergencia":' + (Fmt-NumJson $r.divergencia) +
              ',"composicao":' + $compJson + '}'
            $sw.WriteLine($linhaJson)
          }
          $feitos++
        }
        $sw.Flush()
        $pct = [Math]::Round(($feitos / $codigos.Count) * 100)
        Write-Host -NoNewline ("`r  Progresso: {0}/{1} ({2}%)   " -f $feitos, $codigos.Count, $pct)
      }
    } finally {
      $sw.Dispose()
    }
    Write-Host ""
  }

  $versaoDetectada = ""
  $composicoesValidas = New-Object System.Collections.Generic.List[string]
  $conferidasExatas = 0
  $divergencias = New-Object System.Collections.Generic.List[object]
  $vazios = 0

  foreach ($cod in $codigos) {
    $r = $cache[$cod]
    if (-not $r -or $r.vazio -or -not $r.composicao) {
      $vazios++
      continue
    }
    if ($r.versao -and -not $versaoDetectada) { $versaoDetectada = [string]$r.versao }
    $composicoesValidas.Add((Serializar-ComposicaoJson $r.composicao))
    if ([double]$r.divergencia -le 0.02) {
      $conferidasExatas++
    } else {
      $divergencias.Add($r)
    }
  }

  $versaoFinal = if ($versaoDetectada) { $versaoDetectada } elseif ($Onerada) { "Onerada" } else { "Desonerada" }
  $caminhoSaida = [System.IO.Path]::GetFullPath((Join-Path (Get-Location) $Saida))

  $swOut = New-Object System.IO.StreamWriter($caminhoSaida, $false, $UTF8_SEM_BOM)
  try {
    $swOut.WriteLine("{")
    $swOut.WriteLine('  "formato": "orcamento-composicoes-v1",')
    $swOut.WriteLine('  "fonte": "SEINFRA",')
    $swOut.WriteLine(('  "versao": ' + (Escapar-Json $versaoFinal) + ','))
    $swOut.WriteLine(('  "url_origem": ' + (Escapar-Json $Url) + ','))
    $swOut.WriteLine(('  "gerado_em": ' + (Escapar-Json ([DateTime]::UtcNow.ToString("o"))) + ','))
    $swOut.WriteLine(('  "total_composicoes": ' + $composicoesValidas.Count + ','))
    $swOut.WriteLine(('  "conferidas_exatas": ' + $conferidasExatas + ','))
    $swOut.WriteLine('  "composicoes": [')
    for ($i = 0; $i -lt $composicoesValidas.Count; $i++) {
      $sep = if ($i -lt ($composicoesValidas.Count - 1)) { "," } else { "" }
      $swOut.WriteLine(("    " + $composicoesValidas[$i] + $sep))
    }
    $swOut.WriteLine('  ]')
    $swOut.WriteLine("}")
  } finally {
    $swOut.Dispose()
  }

  Write-Host ""
  Write-Host "==================== RESUMO DA EXTRACAO ===================="
  Write-Host "Arquivo gerado:         $caminhoSaida"
  Write-Host "Versao SEINFRA:         $versaoFinal"
  Write-Host ("Composicoes validas:    {0}" -f $composicoesValidas.Count)
  Write-Host ("100% conferidas:        {0}" -f $conferidasExatas)
  Write-Host ('Divergencias (>R$0,02): {0}' -f $divergencias.Count)
  if ($vazios -gt 0) { Write-Host ("Paginas sem itens/404:  {0}" -f $vazios) }
  if ($divergencias.Count -gt 0) {
    Write-Host ""
    Write-Host "Primeiras divergencias detectadas:"
    $limDiv = [Math]::Min(10, $divergencias.Count)
    for ($k = 0; $k -lt $limDiv; $k++) {
      $d = $divergencias[$k]
      Write-Host ("  - {0}: site={1} | calculado={2} (dif={3})" -f $d.codigo, $d.totalPagina, $d.totalCalculado, $d.divergencia)
    }
  }
  Write-Host ""
  Write-Host "Proximo passo: no app Orcamento de Obras, abra Composicoes -> Importar (Excel / JSON) e selecione este arquivo .json."
} finally {
  $http.Dispose()
}
