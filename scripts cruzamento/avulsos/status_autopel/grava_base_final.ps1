# Grava a saída do base_final_lojas.py na aba "base FINAL" (14/12/2026), pelo Excel (COM), num Excel oculto próprio.
# Mantém o cabeçalho A1:N1; põe a coluna O "REDE (LISTA)" com o formato do N1; códigos e CNPJ como texto; DT_FAT como data.
# Uso: powershell -File grava_base_final.ps1 -Arq PLANILHA.xlsx -Tsv base_final.tsv
param([string]$Arq, [string]$Tsv)
$ErrorActionPreference = 'Stop'
$linhas = Get-Content -LiteralPath $Tsv -Encoding UTF8 | Select-Object -Skip 1 | Where-Object { $_ -ne '' }
$qtd = $linhas.Count
$mat = New-Object 'object[,]' $qtd, 15
for ($i = 0; $i -lt $qtd; $i++) {
    $c = $linhas[$i].Split("`t")
    for ($j = 0; $j -lt 15; $j++) {
        $v = if ($j -eq 14) { $c[14] } else { $c[$j] }
        if ($j -eq 11 -and $v) { $v = [datetime]::ParseExact($v, 'dd/MM/yyyy', $null).ToOADate() }
        $mat[$i, $j] = $v
    }
}
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false
try {
    $wb = $xl.Workbooks.Open($Arq)
    $ws = $wb.Worksheets.Item('base FINAL')
    if ($ws.AutoFilterMode) { $ws.AutoFilterMode = $false }
    $ult = $ws.UsedRange.Row + $ws.UsedRange.Rows.Count - 1
    if ($ult -ge 2) { $ws.Range("A2:O$ult").ClearContents() | Out-Null }
    $ws.Range('N1').Copy($ws.Range('O1')) | Out-Null
    $ws.Range('O1').Value2 = 'REDE (LISTA)'
    $fim = $qtd + 1
    foreach ($col in 'A','B','C','D','E','F','G','H','I','J','K','M','N','O') { $ws.Range("${col}2:${col}$fim").NumberFormat = '@' }
    $ws.Range("L2:L$fim").NumberFormatLocal = 'dd/mm/aaaa'
    $ws.Range("A2:O$fim").Value2 = $mat
    $ws.Range("A1:O$fim").AutoFilter() | Out-Null
    $ws.Columns.Item(15).ColumnWidth = 34
    $ws.Activate(); $ws.Range('A2').Select() | Out-Null
    $wb.Save()
    $wb.Close($false)
    Write-Output "gravadas $qtd linhas"
} finally {
    $xl.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null
}
