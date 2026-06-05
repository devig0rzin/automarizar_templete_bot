[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$ArquivoEntrada,
    [Parameter(Mandatory)][string]$ArquivoTemplate,
    [Parameter(Mandatory)][string]$ArquivoSaida
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$abaBase = 'ANT-MBAC-MX-active-cases'
$abaCredCard = 'Cred Card'
$abaConsumo = 'Consumo'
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

function Normalizar-Batch {
    param($Valor)
    $texto = ([string]$Valor).Trim()
    if ($texto -match '^\d+$') {
        return ([int]$texto).ToString('000')
    }
    return $texto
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

function Limpar-Refs {
    param(
        $Sheet,
        [int]$Quantidade
    )
    $ultimaLinhaFormula = [int]$Sheet.Cells.Item($Sheet.Rows.Count, 2).End($xlUp).Row
    if ($ultimaLinhaFormula -lt 2) {
        $ultimaLinhaFormula = [int]$Sheet.Cells.Item($Sheet.Rows.Count, 16).End($xlUp).Row
    }
    if (($Quantidade + 1) -gt $ultimaLinhaFormula) {
        throw "A quantidade de registros ultrapassa as linhas preparadas com formula na aba $($Sheet.Name)."
    }
    $Sheet.Columns.Item(16).ClearContents()
    $Sheet.Cells.Item(1, 16).Value2 = 'd_reference_number'
    if ($Quantidade -lt ($ultimaLinhaFormula - 1)) {
        $primeiraLinhaLimpa = $Quantidade + 2
        $Sheet.Range("A${primeiraLinhaLimpa}:Y$ultimaLinhaFormula").ClearContents()
    }
}

$excel = $null
$workbookEntrada = $null
$workbookSaida = $null
$sheetEntrada = $null
$sheetBase = $null
$sheetCredCard = $null
$sheetConsumo = $null

try {
    if (-not (Test-Path -LiteralPath $ArquivoEntrada)) { throw "Arquivo de entrada nao encontrado." }
    if (-not (Test-Path -LiteralPath $ArquivoTemplate)) { throw "Arquivo template Santander nao encontrado." }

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
    $sheetCredCard = $workbookSaida.Worksheets.Item($abaCredCard)
    $sheetConsumo = $workbookSaida.Worksheets.Item($abaConsumo)

    $ultimaLinhaEntrada = [int]$sheetEntrada.Cells.Item($sheetEntrada.Rows.Count, 1).End($xlUp).Row
    if ($ultimaLinhaEntrada -lt 2) { throw "O arquivo de entrada nao possui dados na aba $abaBase." }

    $dados = $sheetEntrada.Range("A2:Y$ultimaLinhaEntrada").Value2
    $quantidadeLinhas = [int]$dados.GetLength(0)

    Limpar-Filtros $sheetBase
    $sheetBase.Range("A:Y").ClearContents()
    $null = $sheetEntrada.Range("A1:Y1").Copy($sheetBase.Range("A1"))
    $sheetBase.Range("A2:Y$ultimaLinhaEntrada").Value2 = $dados

    $refsCredCard = [Collections.Generic.List[object]]::new()
    $refsConsumo = [Collections.Generic.List[object]]::new()

    for ($linha = 1; $linha -le $quantidadeLinhas; $linha++) {
        $refNumber = $dados[$linha, 1]
        if ([string]::IsNullOrWhiteSpace([string]$refNumber)) { continue }

        $batch = Normalizar-Batch $dados[$linha, 2]
        $departamento = Normalizar $dados[$linha, 8]

        if ($departamento -eq 'bot' -and $batch -eq '001') {
            $refsCredCard.Add($refNumber)
        } elseif ($departamento -eq 'bot' -and $batch -eq '002') {
            $refsConsumo.Add($refNumber)
        }
    }

    if ($refsCredCard.Count -eq 0 -and $refsConsumo.Count -eq 0) {
        throw "Nenhum registro Santander com Department = BOT e Batch 001/002 foi encontrado."
    }

    Limpar-Refs $sheetCredCard $refsCredCard.Count
    Limpar-Refs $sheetConsumo $refsConsumo.Count

    if ($refsCredCard.Count -gt 0) {
        $matrizCred = New-Object 'object[,]' $refsCredCard.Count, 1
        for ($indice = 0; $indice -lt $refsCredCard.Count; $indice++) {
            $matrizCred[$indice, 0] = $refsCredCard[$indice]
        }
        $ultimaLinhaCred = $refsCredCard.Count + 1
        $sheetCredCard.Range("P2:P$ultimaLinhaCred").Value2 = $matrizCred
    }

    if ($refsConsumo.Count -gt 0) {
        $matrizConsumo = New-Object 'object[,]' $refsConsumo.Count, 1
        for ($indice = 0; $indice -lt $refsConsumo.Count; $indice++) {
            $matrizConsumo[$indice, 0] = $refsConsumo[$indice]
        }
        $ultimaLinhaConsumo = $refsConsumo.Count + 1
        $sheetConsumo.Range("P2:P$ultimaLinhaConsumo").Value2 = $matrizConsumo
    }

    $workbookSaida.ForceFullCalculation = $true
    $excel.CalculateFull()
    $workbookSaida.Save()
    Write-Output ("Finalizado: {0} Cred Card e {1} Consumo copiados para o template Santander." -f $refsCredCard.Count, $refsConsumo.Count)
} catch {
    Write-Error ("Falha na linha {0}: {1}" -f $_.InvocationInfo.ScriptLineNumber, $_.Exception.Message)
    throw
} finally {
    if ($null -ne $workbookEntrada) { $workbookEntrada.Close($false) }
    if ($null -ne $workbookSaida) { $workbookSaida.Close($false) }
    if ($null -ne $excel) { $excel.Quit() }
    Liberar-ComObject $sheetEntrada
    Liberar-ComObject $sheetBase
    Liberar-ComObject $sheetCredCard
    Liberar-ComObject $sheetConsumo
    Liberar-ComObject $workbookEntrada
    Liberar-ComObject $workbookSaida
    Liberar-ComObject $excel
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
