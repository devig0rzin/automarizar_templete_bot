[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$ArquivoEntrada,
    [Parameter(Mandatory)][string]$ArquivoTemplate,
    [Parameter(Mandatory)][string]$ArquivoSaida
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$abaBase = 'PTP_PTPR'
$abaTemplateOriginal = 'Templete'
$abaTemplateFinal = 'Broken Promise'
$xlUp = -4162

function Liberar-ComObject {
    param($Objeto)
    if ($null -ne $Objeto) {
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($Objeto)
    }
}

function Normalizar {
    param($Valor)
    return ([string]$Valor).Trim().ToLowerInvariant()
}

function Obter-IndiceHeader {
    param(
        [object[,]]$Headers,
        [string]$NomeHeader
    )
    $limite = [int]$Headers.GetLength(1)
    for ($indice = 1; $indice -le $limite; $indice++) {
        if ((Normalizar $Headers[1, $indice]) -eq (Normalizar $NomeHeader)) {
            return $indice
        }
    }
    throw "Coluna obrigatoria nao encontrada na aba ${abaBase}: $NomeHeader"
}

function Limpar-Filtros {
    param($Sheet)
    try {
        if ($Sheet.FilterMode) {
            $Sheet.ShowAllData()
        }
    } catch {}
    try {
        if ($Sheet.AutoFilterMode) {
            $Sheet.AutoFilterMode = $false
        }
    } catch {}
    try {
        foreach ($tabela in $Sheet.ListObjects) {
            if ($tabela.AutoFilter.FilterMode) {
                $tabela.AutoFilter.ShowAllData()
            }
        }
    } catch {}
    $Sheet.Rows.Hidden = $false
}

$excel = $null
$workbookEntrada = $null
$workbookSaida = $null
$sheetEntrada = $null
$sheetBase = $null
$sheetTemplate = $null

try {
    if (-not (Test-Path -LiteralPath $ArquivoEntrada)) { throw "Arquivo de entrada nao encontrado." }
    if (-not (Test-Path -LiteralPath $ArquivoTemplate)) { throw "Arquivo template Booking Promise nao encontrado." }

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
    try {
        $sheetTemplate = $workbookSaida.Worksheets.Item($abaTemplateFinal)
    } catch {
        $sheetTemplate = $workbookSaida.Worksheets.Item($abaTemplateOriginal)
        $sheetTemplate.Name = $abaTemplateFinal
    }

    $ultimaLinhaEntrada = [int]$sheetEntrada.Cells.Item($sheetEntrada.Rows.Count, 2).End($xlUp).Row
    if ($ultimaLinhaEntrada -lt 2) { throw "O arquivo de entrada nao possui dados na aba $abaBase." }
    $ultimaColunaEntrada = [int]$sheetEntrada.Cells.Item(1, $sheetEntrada.Columns.Count).End($xlUp).Column
    if ($ultimaColunaEntrada -lt 37) { $ultimaColunaEntrada = 37 }

    $headers = $sheetEntrada.Range("B1:AK1").Value2
    $dados = $sheetEntrada.Range("B2:AK$ultimaLinhaEntrada").Value2
    $quantidadeLinhas = [int]$dados.GetLength(0)

    $colRefNumber = Obter-IndiceHeader $headers 'Ref number'
    $colClient = Obter-IndiceHeader $headers 'Client'
    $colCaseStatus = Obter-IndiceHeader $headers 'Case status'
    $colDepartment = Obter-IndiceHeader $headers 'Department'
    $colIsLastPromise = Obter-IndiceHeader $headers 'Is last promise'
    $colPaidState = Obter-IndiceHeader $headers 'Paid state'

    $clientesPermitidos = @('211', '213', '505', '813')
    $statusPermitidos = @('ptp routine program', 'in collection')
    $filtradasDepartamento = [Collections.Generic.List[int]]::new()
    $filtradasStatus = [Collections.Generic.List[int]]::new()
    $filtradasCliente = [Collections.Generic.List[int]]::new()
    $filtradasPagamento = [Collections.Generic.List[int]]::new()
    $selecionadas = [Collections.Generic.List[int]]::new()

    for ($linha = 1; $linha -le $quantidadeLinhas; $linha++) {
        $refNumber = [string]$dados[$linha, $colRefNumber]
        if ([string]::IsNullOrWhiteSpace($refNumber)) { continue }
        if ((Normalizar $dados[$linha, $colDepartment]) -eq 'bot') { $filtradasDepartamento.Add($linha) }
    }
    foreach ($linha in $filtradasDepartamento) {
        if ($clientesPermitidos -contains (Normalizar $dados[$linha, $colClient])) { $filtradasCliente.Add($linha) }
    }
    foreach ($linha in $filtradasCliente) {
        if ($statusPermitidos -contains (Normalizar $dados[$linha, $colCaseStatus])) { $filtradasStatus.Add($linha) }
    }
    foreach ($linha in $filtradasStatus) {
        if ((Normalizar $dados[$linha, $colIsLastPromise]) -eq 'yes') { $filtradasPagamento.Add($linha) }
    }
    foreach ($linha in $filtradasPagamento) {
        if ((Normalizar $dados[$linha, $colPaidState]) -eq 'unpaid') { $selecionadas.Add($linha) }
    }

    if ($selecionadas.Count -eq 0) {
        throw "Nenhum registro encontrado para GUI Booking Promise com os filtros definidos."
    }

    Limpar-Filtros $sheetBase
    $sheetBase.Range("B:AK").ClearContents()
    $sheetBase.Range("B1:AK1").Value2 = $headers

    $linhasFiltradas = New-Object 'object[,]' $selecionadas.Count, 36
    for ($indiceLinha = 0; $indiceLinha -lt $selecionadas.Count; $indiceLinha++) {
        $origem = $selecionadas[$indiceLinha]
        for ($indiceColuna = 1; $indiceColuna -le 36; $indiceColuna++) {
            $destinoColuna = $indiceColuna - 1
            $linhasFiltradas[$indiceLinha, $destinoColuna] = $dados[$origem, $indiceColuna]
        }
    }
    $ultimaLinhaBaseFiltrada = $selecionadas.Count + 1
    $sheetBase.Range("B2:AK$ultimaLinhaBaseFiltrada").Value2 = $linhasFiltradas

    $ultimaLinhaFormula = [int]$sheetTemplate.Cells.Item($sheetTemplate.Rows.Count, 1).End($xlUp).Row
    if (($selecionadas.Count + 1) -gt $ultimaLinhaFormula) {
        throw "A quantidade de registros filtrados ultrapassa as linhas preparadas com formula no template."
    }

    $references = New-Object 'object[,]' $selecionadas.Count, 1
    for ($indice = 0; $indice -lt $selecionadas.Count; $indice++) {
        $origem = $selecionadas[$indice]
        $references[$indice, 0] = $dados[$origem, $colRefNumber]
    }

    $sheetTemplate.Columns.Item(5).ClearContents()
    $sheetTemplate.Cells.Item(1, 5).Value2 = 'Ref number'
    $ultimaLinhaResultado = $selecionadas.Count + 1
    $sheetTemplate.Range("E2:E$ultimaLinhaResultado").Value2 = $references
    if ($ultimaLinhaResultado -lt $ultimaLinhaFormula) {
        $primeiraLinhaLimpa = $ultimaLinhaResultado + 1
        $sheetTemplate.Range("A${primeiraLinhaLimpa}:AM$ultimaLinhaFormula").ClearContents()
    }

    $workbookSaida.ForceFullCalculation = $true
    $excel.CalculateFull()
    $workbookSaida.Save()
    Write-Output ("Finalizado: {0} registros GUI Booking Promise copiados para Broken Promise." -f $selecionadas.Count)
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
