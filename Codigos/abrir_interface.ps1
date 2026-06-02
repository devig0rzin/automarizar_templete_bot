Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$codigos = Split-Path -Parent $MyInvocation.MyCommand.Path
$root = Split-Path -Parent $codigos
$app = Join-Path $codigos 'interface_active_cases.py'

if (-not (Test-Path -LiteralPath $app)) {
    Write-Host "Arquivo principal nao encontrado:"
    Write-Host $app
    exit 1
}

Push-Location -LiteralPath $root
try {
    $candidatos = @('pyw.exe', 'pythonw.exe', 'py.exe', 'python.exe')
    foreach ($nome in $candidatos) {
        $comando = Get-Command $nome -ErrorAction SilentlyContinue
        if ($null -ne $comando) {
            Start-Process -FilePath $comando.Source -ArgumentList @($app) -WindowStyle Hidden
            exit 0
        }
    }

    Write-Host "Python nao encontrado nesta maquina."
    Write-Host ""
    Write-Host "Para usar este sistema sem instalar Python, gere a versao .exe."
    Write-Host "Se for usar via codigo, instale Python 3 e PyQt5 nesta maquina."
    exit 1
} finally {
    Pop-Location
}
