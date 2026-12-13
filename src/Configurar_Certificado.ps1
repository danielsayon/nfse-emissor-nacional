# Configura o Microsoft Edge para escolher AUTOMATICAMENTE o certificado da empresa
# somente nos enderecos do Emissor Nacional (https://[*.]nfse.gov.br, inclusive certificado.nfse.gov.br).
# Usa a politica oficial do Edge "AutoSelectCertificateForUrls".
# Rodar uma vez. Pede permissao de administrador (UAC).
# Para desfazer:  Configurar_Certificado.bat remover

param([string]$acao = "")

$ErrorActionPreference = "Stop"
$CNPJ   = ((Get-Content (Join-Path $PSScriptRoot "config.json") -Raw -Encoding UTF8 | ConvertFrom-Json).cnpj_prestador) -replace "\D", ""
$SITE   = "https://[*.]nfse.gov.br"
$CHAVE  = "HKLM:\SOFTWARE\Policies\Microsoft\Edge\AutoSelectCertificateForUrls"

function Rodar-ComoAdmin([string]$script) {
    $enc = [Convert]::ToBase64String([Text.Encoding]::Unicode.GetBytes($script))
    try {
        $p = Start-Process powershell -Verb RunAs -Wait -PassThru `
             -ArgumentList "-NoProfile -ExecutionPolicy Bypass -EncodedCommand $enc"
        return $p.ExitCode
    } catch {
        Write-Host "A permissao de administrador foi negada ou cancelada."
        return -1
    }
}

if ($acao -eq "remover") {
    $s = @"
`$k = '$CHAVE'
if (Test-Path `$k) {
  (Get-Item `$k).Property | ForEach-Object {
    if ((Get-ItemProperty -Path `$k -Name `$_).`$_ -like '*nfse.gov.br*') { Remove-ItemProperty -Path `$k -Name `$_ }
  }
}
"@
    Rodar-ComoAdmin $s | Out-Null
    Write-Host "Regra do certificado removida. Feche e abra o Edge."
    exit 0
}

# 1) Acha o certificado da empresa (pelo CNPJ), valido e com chave privada
$todos = Get-ChildItem Cert:\CurrentUser\My
$certs = $todos | Where-Object {
    $_.HasPrivateKey -and $_.NotAfter -gt (Get-Date) -and (($_.Subject -replace '\D', '') -like "*$CNPJ*")
}
if (-not $certs) {
    Write-Host ""
    Write-Host "Nao encontrei o certificado da empresa (CNPJ $CNPJ) instalado para o seu usuario do Windows."
    Write-Host "Certificados encontrados:"
    $todos | ForEach-Object { Write-Host ("  - " + $_.GetNameInfo('SimpleName', $false) + "  (valido ate " + $_.NotAfter.ToString('dd/MM/yyyy') + ")") }
    exit 1
}
$c = $certs | Sort-Object NotAfter -Descending | Select-Object -First 1
$sujeito = $c.GetNameInfo([System.Security.Cryptography.X509Certificates.X509NameType]::SimpleName, $false)
$emissor = $c.GetNameInfo([System.Security.Cryptography.X509Certificates.X509NameType]::SimpleName, $true)

Write-Host ""
Write-Host "Certificado encontrado:"
Write-Host "  Titular : $sujeito"
Write-Host "  Emissor : $emissor"
Write-Host "  Validade: $($c.NotAfter.ToString('dd/MM/yyyy'))"
Write-Host ""

# 2) Regra JSON da politica (somente para o Emissor Nacional)
$regra = [ordered]@{
    pattern = $SITE
    filter  = [ordered]@{ ISSUER = @{ CN = $emissor }; SUBJECT = @{ CN = $sujeito } }
} | ConvertTo-Json -Compress -Depth 5
$regraEsc = $regra -replace "'", "''"

# 3) Grava no registro (precisa de administrador). Reaproveita a regra antiga do nfse, se houver.
$s = @"
`$k = '$CHAVE'
New-Item -Path `$k -Force | Out-Null
`$nome = `$null
foreach (`$n in (Get-Item `$k).Property) {
  if ((Get-ItemProperty -Path `$k -Name `$n).`$n -like '*nfse.gov.br*') { `$nome = `$n }
}
if (-not `$nome) {
  `$i = 1
  while ((Get-Item `$k).Property -contains [string]`$i) { `$i++ }
  `$nome = [string]`$i
}
New-ItemProperty -Path `$k -Name `$nome -Value '$regraEsc' -PropertyType String -Force | Out-Null
"@
Write-Host "O Windows vai pedir permissao de administrador (clique em Sim)..."
$codigo = Rodar-ComoAdmin $s

# 4) Confere
$ok = $false
if (Test-Path $CHAVE) {
    foreach ($n in (Get-Item $CHAVE).Property) {
        if ((Get-ItemProperty -Path $CHAVE -Name $n).$n -eq $regra) { $ok = $true }
    }
}
Write-Host ""
if ($ok) {
    Write-Host "PRONTO. Regra criada:"
    Write-Host "  $regra"
    Write-Host ""
    Write-Host "Agora FECHE TODAS as janelas do Edge (inclusive a do programa) e abra de novo."
    Write-Host "Para conferir: no Edge, abra  edge://policy  e procure AutoSelectCertificateForUrls."
} else {
    Write-Host "Nao consegui gravar a regra (codigo $codigo). A permissao de administrador foi negada?"
    exit 1
}
