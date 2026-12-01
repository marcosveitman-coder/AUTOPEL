# Cria (ou refaz) a aba "evolução 2026" numa CÓPIA do MAPA pelo Excel (COM), 01/12/2026.
# A aba entra logo depois da "ORGANOGRAMA impressao" (a CONFIG DETALHE continua a última). Valores fixos, sem fórmula.
# Uso: powershell -File evolucao_grava.ps1 -Arquivo "<copia.xlsm>" -Tsv "<evol_matriz.tsv>"
param([Parameter(Mandatory = $true)][string]$Arquivo, [Parameter(Mandatory = $true)][string]$Tsv)
$ErrorActionPreference = "Stop"
$nomeAba = "evolução 2026"
$linhas = [IO.File]::ReadAllLines($Tsv, (New-Object Text.UTF8Encoding $true)) | Where-Object { $_ -ne "" }
$nLin = $linhas.Count; $nCol = 16
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.ScreenUpdating = $false; $xl.EnableEvents = $false
$xl.AutomationSecurity = 3
try {
    $wb = $xl.Workbooks.Open((Resolve-Path $Arquivo).Path)
    $ativa = $wb.ActiveSheet
    $ws = $null
    foreach ($s in $wb.Worksheets) { if ($s.Name -eq $nomeAba) { $ws = $s } }
    if ($ws) { [void]$ws.Cells.Clear() } else {
        $ref = $wb.Worksheets.Item("ORGANOGRAMA impressao")
        $ws = $wb.Worksheets.Add([Type]::Missing, $ref)
        $ws.Name = $nomeAba
    }
    $m = New-Object 'object[,]' $nLin, $nCol
    for ($i = 0; $i -lt $nLin; $i++) {
        $c = $linhas[$i].Split("`t")
        for ($j = 0; $j -lt [Math]::Min($c.Count, $nCol); $j++) {
            $v = $c[$j]
            if ($i -ge 5 -and $j -ge 4 -and $v -ne "") { $m[$i, $j] = [double]::Parse($v, [Globalization.CultureInfo]::InvariantCulture) }
            elseif ($v -ne "") { $m[$i, $j] = $v }
        }
    }
    $faixa = $ws.Range($ws.Cells.Item(1, 1), $ws.Cells.Item($nLin, $nCol))
    $faixa.Value2 = $m
    $ws.Cells.Font.Name = "Verdana"; $ws.Cells.Font.Size = 10
    $ws.Range("A1").Font.Size = 14; $ws.Range("A1").Font.Bold = $true
    $ws.Range("A2:A4").Font.Italic = $false
    $cab = $ws.Range($ws.Cells.Item(5, 1), $ws.Cells.Item(5, $nCol))
    $cab.Font.Bold = $true; $cab.Font.Color = 16777215; $cab.Interior.Color = 7884319
    $mil = $xl.International(4); $dec = $xl.International(3)
    $fmtInt = "#" + $mil + "##0"
    $fmtRs = "R$ #" + $mil + "##0"
    for ($i = 6; $i -le $nLin; $i++) {
        $ind = [string]$ws.Cells.Item($i, 4).Value2
        $lin = $ws.Range($ws.Cells.Item($i, 5), $ws.Cells.Item($i, $nCol))
        if ($ind -like "Vendas*") { $lin.NumberFormatLocal = $fmtRs } else { $lin.NumberFormatLocal = $fmtInt }
        if ([string]$ws.Cells.Item($i, 2).Value2 -like "TOTAL*") { $ws.Range($ws.Cells.Item($i, 1), $ws.Cells.Item($i, $nCol)).Font.Bold = $true }
    }
    $ws.Columns.Item(1).ColumnWidth = 22; $ws.Columns.Item(2).ColumnWidth = 30; $ws.Columns.Item(3).ColumnWidth = 14
    $ws.Columns.Item(4).ColumnWidth = 38
    for ($j = 5; $j -le $nCol; $j++) { $ws.Columns.Item($j).ColumnWidth = 13 }
    [void]$ws.Range($ws.Cells.Item(5, 1), $ws.Cells.Item($nLin, $nCol)).AutoFilter()
    $ws.Activate(); $xl.ActiveWindow.FreezePanes = $false
    [void]$ws.Range("E6").Select(); $xl.ActiveWindow.FreezePanes = $true
    $ativa.Activate()
    $wb.Save()
    "aba '$nomeAba': $nLin linhas, posicao $($ws.Index) de $($wb.Worksheets.Count)"
} finally {
    if ($wb) { $wb.Close($false) }
    $xl.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
}
