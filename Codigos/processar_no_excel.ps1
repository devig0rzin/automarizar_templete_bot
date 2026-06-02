[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$ArquivoEntrada,
    [Parameter(Mandatory)][string]$ArquivoTemplate,
    [Parameter(Mandatory)][string]$ArquivoSaida,
    [string]$Departamento = 'BOT'
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$abaBase = 'ANT-MBAC-MX-active-cases'
$abaTemplate = 'Templete'
$xlUp = -4162

function Liberar-ComObject {
    param($Objeto)
    if ($null -ne $Objeto) {
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($Objeto)
    }
}

$excel = $null
$workbookEntrada = $null
$workbookSaida = $null
$sheetEntrada = $null
$sheetBase = $null
$sheetTemplate = $null

try {
    if (-not (Test-Path -LiteralPath $ArquivoEntrada)) { throw "Arquivo de entrada nao encontrado." }
    if (-not (Test-Path -LiteralPath $ArquivoTemplate)) { throw "Arquivo template nao encontrado." }

    Copy-Item -LiteralPath $ArquivoTemplate -Destination $ArquivoSaida
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.ScreenUpdating = $false
    $excel.EnableEvents = $false

    $workbookEntrada = $excel.Workbooks.Open($ArquivoEntrada, 0, $true)
    $workbookSaida = $excel.Workbooks.Open($ArquivoSaida)
    $sheetEntrada = $workbookEntrada.Worksheets.Item($abaBase)
    $sheetBase = $workbookSaida.Worksheets.Item($abaBase)
    $sheetTemplate = $workbookSaida.Worksheets.Item($abaTemplate)

    $ultimaLinhaEntrada = [int]$sheetEntrada.Cells.Item($sheetEntrada.Rows.Count, 1).End($xlUp).Row
    if ($ultimaLinhaEntrada -lt 2) { throw "O arquivo de entrada nao possui dados." }

    $dados = $sheetEntrada.Range("A2:Y$ultimaLinhaEntrada").Value2
    $quantidadeLinhas = [int]$dados.GetLength(0)
    $selecionadas = [Collections.Generic.List[int]]::new()
    for ($linha = 1; $linha -le $quantidadeLinhas; $linha++) {
        if (([string]$dados[$linha, 8]).Trim() -ieq $Departamento) {
            $selecionadas.Add($linha)
        }
    }
    if ($selecionadas.Count -eq 0) { throw "Nenhum registro com Department = $Departamento foi encontrado." }

    $ultimaLinhaFormula = [int]$sheetTemplate.Cells.Item($sheetTemplate.Rows.Count, 2).End($xlUp).Row
    if (($selecionadas.Count + 1) -gt $ultimaLinhaFormula) {
        throw "A quantidade de registros BOT ultrapassa as linhas preparadas com formula no template."
    }

    $dadosFiltrados = New-Object 'object[,]' $selecionadas.Count, 25
    $references = New-Object 'object[,]' $selecionadas.Count, 1
    for ($indice = 0; $indice -lt $selecionadas.Count; $indice++) {
        $origem = $selecionadas[$indice]
        for ($coluna = 1; $coluna -le 25; $coluna++) {
            $dadosFiltrados[$indice, ($coluna - 1)] = $dados[$origem, $coluna]
        }
        $references[$indice, 0] = $dados[$origem, 1]
    }

    $ultimaLinhaBaseAtual = [int]$sheetBase.Cells.Item($sheetBase.Rows.Count, 1).End($xlUp).Row
    if ($ultimaLinhaBaseAtual -ge 2) {
        $sheetBase.Range("A2:Y$ultimaLinhaBaseAtual").ClearContents()
    }
    $ultimaLinhaResultado = $selecionadas.Count + 1
    $sheetBase.Range("A2:Y$ultimaLinhaResultado").Value2 = $dadosFiltrados

    $ultimaLinhaTemplateAtual = [int]$sheetTemplate.Cells.Item($sheetTemplate.Rows.Count, 16).End($xlUp).Row
    if ($ultimaLinhaTemplateAtual -ge 2) {
        $sheetTemplate.Range("P2:P$ultimaLinhaTemplateAtual").ClearContents()
    }
    $sheetTemplate.Range("P2:P$ultimaLinhaResultado").Value2 = $references

    $workbookSaida.ForceFullCalculation = $true
    $excel.CalculateFull()
    $workbookSaida.Save()
    Write-Output ("Finalizado: {0} registros BOT copiados para o template." -f $selecionadas.Count)
} catch {
    Write-Error ("Falha na linha {0}: {1}" -f $_.InvocationInfo.ScriptLineNumber, $_.Exception.Message)
    throw
} finally {
    if ($null -ne $workbookEntrada) { $workbookEntrada.Close($false) }
    if ($null -ne $workbookSaida) { $workbookSaida.Close($false) }
    if ($null -ne $excel) { $excel.Quit() }
    Liberar-ComObject $sheetEntrada
    Liberar-ComObject $sheetBase
    Liberar-ComObject $sheetTemplate
    Liberar-ComObject $workbookEntrada
    Liberar-ComObject $workbookSaida
    Liberar-ComObject $excel
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
