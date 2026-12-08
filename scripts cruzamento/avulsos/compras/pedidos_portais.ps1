# Inclui os pedidos dos portais (coluna Ped_Portais da Table1) na compra de 3 meses (AT, AV, AX), numa COPIA do arquivo.
#   powershell -ExecutionPolicy Bypass -File pedidos_portais.ps1 -Xlsx C:\...\copia.xlsx
# O pedido do portal sai do saldo de hoje (Saldo - Ped_Portais) e a regra continua: voltar ao PontoPedido (2 meses).
# Os R$ (AU, AW, AY), o trimestre (CJ, CK) e a Situacao compra (CL) acompanham sozinhos.
# Depois: atualiza as dinamicas da Table1. Rodar devolve_layout.py em seguida e conferir com confere_portais.py.
# Arquivo em UTF-8 com BOM (tem acentos nos nomes das colunas).
param([Parameter(Mandatory = $true)][string]$Xlsx)
$ErrorActionPreference = 'Stop'
if ((Split-Path $Xlsx -Leaf) -eq 'Relatorio Revenda atualizado.xlsx') { throw 'este script nao mexe no arquivo original' }

$modelo = 'Table1[[#This Row],[{0}]]'
$ponto = $modelo -f ' PontoPedido'
$media = $modelo -f ' MedContr'
$saldo = $modelo -f 'Saldo hoje (Disp-VendProt+Comprado)'
$portal = $modelo -f 'Ped_Portais'
$vigente = $modelo -f 'Compra mês vigente QTD'
$proximo = $modelo -f 'Compra próximo mês QTD'

$formulas = [ordered]@{
    'Compra mês vigente QTD'     = "=IF($ponto=0,MAX(0,$portal-$saldo),MAX(0,$ponto-($saldo-$portal)))"
    'Compra próximo mês QTD'     = "=IF($ponto=0,0,MAX(0,$ponto-($saldo-$portal+$vigente-$media)))"
    'Compra mês subsequente QTD' = "=IF($ponto=0,0,MAX(0,$ponto-($saldo-$portal+$vigente+$proximo-2*$media)))"
}

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.ScreenUpdating = $false; $xl.EnableEvents = $false
$wb = $null
try {
    $wb = $xl.Workbooks.Open($Xlsx, 0, $false)
    $aba = $null; foreach ($ws in $wb.Worksheets) { if ($ws.Name -like 'Geral (arq.*)') { $aba = $ws; break } }
    if (-not $aba) { throw 'aba "Geral (arq. ...)" nao encontrada' }
    $tabela = $aba.ListObjects.Item('Table1')
    if ($tabela.AutoFilter -and $tabela.AutoFilter.FilterMode) { throw 'Table1 esta filtrada: tirar o filtro antes' }
    $null = $tabela.ListColumns.Item('Ped_Portais')
    $dinAntes = 0; foreach ($ws in $wb.Worksheets) { $dinAntes += $ws.PivotTables().Count }

    foreach ($nome in $formulas.Keys) {
        $tabela.ListColumns.Item($nome).DataBodyRange.Formula = $formulas[$nome]
        "formula gravada: $nome"
    }
    $xl.CalculateFull()
    $caches = 0
    foreach ($cache in $wb.PivotCaches()) { if ([string]$cache.SourceData -eq 'Table1') { $cache.Refresh(); $caches++ } }
    $xl.CalculateFull()
    $dinDepois = 0; foreach ($ws in $wb.Worksheets) { $dinDepois += $ws.PivotTables().Count }
    "caches da Table1 atualizadas: $caches | dinamicas antes $dinAntes, depois $dinDepois"
    if ($dinAntes -ne $dinDepois) { throw 'numero de dinamicas mudou' }
    $wb.Save()
    'ok'
}
finally {
    if ($wb) { $wb.Close($false) }
    $xl.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null
}
