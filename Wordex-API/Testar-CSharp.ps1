param([switch]$AbrirPdf)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Net.Http
$config = Get-Content -Raw (Join-Path (Split-Path $PSScriptRoot -Parent) 'js\wordex-config.js')
$match = [regex]::Match($config, '(?m)^\s*serverUrl\s*:\s*[''"]([^''"]+)')
if (-not $match.Success) { throw 'serverUrl nao encontrado' }
$origin = $match.Groups[1].Value.TrimEnd('/')
$uri = [Uri]$origin
if ($uri.Scheme -ne 'http' -or $uri.Host -notin @('127.0.0.1','localhost')) { throw 'Endereco nao local' }
$handler = [System.Net.Http.HttpClientHandler]::new()
$handler.AllowAutoRedirect = $false
$client = [System.Net.Http.HttpClient]::new($handler)
$client.Timeout = [TimeSpan]::FromSeconds(190)
function Check($method, $path, $body, $requestOrigin, $expected) {
    $req = [System.Net.Http.HttpRequestMessage]::new([System.Net.Http.HttpMethod]::new($method), [Uri]($origin + $path))
    try {
        if ($requestOrigin) { [void]$req.Headers.TryAddWithoutValidation('Origin', $requestOrigin) }
        if ($null -ne $body) { $req.Content = [System.Net.Http.StringContent]::new($body,[System.Text.Encoding]::UTF8,'application/json') }
        $res = $client.SendAsync($req).GetAwaiter().GetResult()
        if ([int]$res.StatusCode -ne $expected) {
            $status = [int]$res.StatusCode
            $res.Dispose()
            throw "$method $path esperava $expected; recebeu $status"
        }
        Write-Host "OK $method $path -> $expected"
        return ,$res
    } finally { $req.Dispose() }
}
try {
    (Check 'GET' '/' $null $null 302).Dispose()
    (Check 'GET' '/wordex.html?wx-refresh=1' $null $null 200).Dispose()
    (Check 'GET' '/manifest.webmanifest?v=352' $null $null 200).Dispose()
    (Check 'GET' '/images/wordex-192.png?v=352' $null $null 200).Dispose()
    # A v462 fornecida não inclui o service-worker; testar conforme o artefato instalado.
    $swPath = Join-Path (Split-Path $PSScriptRoot -Parent) 'js\service-worker.js'
    $swExpected = if (Test-Path $swPath) { 200 } else { 404 }
    (Check 'GET' '/js/service-worker.js' $null $null $swExpected).Dispose()
    (Check 'GET' '/json/providers.json' $null $null 403).Dispose()
    (Check 'GET' '/js/wordex-config.js' $null 'https://nao-autorizado.invalid' 403).Dispose()
    $res = Check 'GET' '/api/wordex/status' $null $null 200
    $status = $res.Content.ReadAsStringAsync().GetAwaiter().GetResult() | ConvertFrom-Json
    Write-Host "IA disponivel: $($status.aiAvailable)"
    $res.Dispose()
    if ($null -eq $status.license) { throw 'API antiga: estado de licenciamento ausente' }
    Write-Host "Licenca valida: $($status.license.valid) - $($status.license.message)"
    if (-not $status.license.valid) {
        (Check 'GET' '/api/wordex/history' $null $null 403).Dispose()
        (Check 'POST' '/api/wordex/pdf' '{}' $origin 403).Dispose()
        (Check 'POST' '/api/wordex' '{}' $origin 403).Dispose()
        (Check 'POST' '/api/wordex/license' '{"license":"invalida"}' $origin 400).Dispose()
        Write-Host 'OK bloqueio sem licenca valida. Instale uma licenca e repita para testar PDF.'
        return
    }
    (Check 'GET' '/api/wordex/history' $null $null 200).Dispose()
    (Check 'POST' '/api/wordex/pdf' '{}' $null 403).Dispose()
    (Check 'POST' '/api/wordex/pdf' '{}' 'null' 403).Dispose()
    (Check 'POST' '/api/wordex/pdf' '{}' $origin 400).Dispose()
    $doc = @{
        styles = @('.pagex-page{box-sizing:border-box;padding:24px;font-family:Arial,sans-serif} h1{color:#18569b}')
        viewport = @{width=1280;height=900}
        pages = @(
            @{width=794;height=1123;html='<div class="pagex-page"><h1>WORDEX - PDF vetorial</h1><p>Pagina 1 de 2</p><svg width="100" height="60"><rect width="80" height="40" fill="green"/></svg></div>'},
            @{width=1123;height=794;html='<div class="pagex-page"><h1>WORDEX - segunda pagina</h1><p>Pagina 2 de 2</p></div>'}
        )
    } | ConvertTo-Json -Depth 10 -Compress
    $res = Check 'POST' '/api/wordex/pdf' $doc $origin 200
    if ($res.Content.Headers.ContentType.MediaType -ne 'application/pdf') { throw 'Content-Type incorreto' }
    $bytes = $res.Content.ReadAsByteArrayAsync().GetAwaiter().GetResult()
    $res.Dispose()
    $text = [System.Text.Encoding]::GetEncoding(28591).GetString($bytes)
    if (-not $text.StartsWith('%PDF-')) { throw 'PDF invalido' }
    if ([regex]::Matches($text, '/Type\s*/Page\b').Count -ne 2) { throw 'Quantidade de paginas incorreta' }
    $file = Join-Path ([System.IO.Path]::GetTempPath()) ('Wordex-CSharp-teste-' + [Guid]::NewGuid().ToString('N') + '.pdf')
    [System.IO.File]::WriteAllBytes($file, $bytes)
    Write-Host "OK PDF de duas paginas, incluindo orientacoes diferentes: $file"
    Write-Host 'Teste HTTP e PDF concluido. Nenhum registro de historico foi alterado.'
    if ($AbrirPdf) { Start-Process $file }
} finally { $client.Dispose(); $handler.Dispose() }
