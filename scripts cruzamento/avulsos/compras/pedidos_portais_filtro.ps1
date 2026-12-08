# Faz os filtros de "comprar agora" enxergarem os pedidos dos portais (usar depois do pedidos_portais.ps1), numa COPIA.
#   powershell -ExecutionPolicy Bypass -File pedidos_portais_filtro.ps1 -Xlsx C:\...\copia.xlsx
# - "AUX plano de açao (comprar)" (filtro da PLANO de AÇAO e de outras dinamicas) e "AUX COMPRAR" (contagem de SKUs)
#   passam a olhar a "Compra mês vigente QTD" em vez do "Comprar." do TOTVS. A ruptura continua igual.
# - As anotacoes digitadas ao lado da dinamica da PLANO de AÇAO (colunas R a V) acompanham o mesmo produto.
# Arquivo em UTF-8 com BOM.
param([Parameter(Mandatory = $true)][string]$Xlsx)
$ErrorActionPreference = 'Stop'
if ((Split-Path $Xlsx -Leaf) -eq 'Relatorio Revenda atualizado.xlsx') { throw 'este script nao mexe no arquivo original' }

$modelo = 'Table1[[#This Row],[{0}]]'
$ruptura = $modelo -f ' Ruptura'
$vigente = $modelo -f 'Compra mês vigente QTD'
$formulas = [ordered]@{
    'AUX plano de açao (comprar)' = "=IF($ruptura<0,`"SIM`",IF($vigente>0,`"sim`",`"`"))"
    'AUX COMPRAR'                 = "=IF($vigente>0,`"SIM`",`"NAO`")"
}

# linhas da dinamica: produto (coluna D) ou, no subtotal, comprador + rotulo (colunas B e C)
function Ler-Chaves($aba) {
    $dados = $aba.Range('B8:D2000').Value2
    $mapa = @{}
    for ($i = 1; $i -le 1993; $i++) {
        $codigo = ([string]$dados[$i, 3]).Trim()
        $rotulo = ([string]$dados[$i, 2]).Trim()
        if ($codigo) { $mapa[$i + 7] = "P|$codigo" }
        elseif ($rotulo) { $mapa[$i + 7] = "S|$(([string]$dados[$i, 1]).Trim())|$rotulo" }
    }
    $mapa
}

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.ScreenUpdating = $false; $xl.EnableEvents = $false
$wb = $null
try {
    $wb = $xl.Workbooks.Open($Xlsx, 0, $false)
    $geral = $null; foreach ($ws in $wb.Worksheets) { if ($ws.Name -like 'Geral (arq.*)') { $geral = $ws; break } }
    $tabela = $geral.ListObjects.Item('Table1')
    if ($tabela.AutoFilter -and $tabela.AutoFilter.FilterMode) { throw 'Table1 esta filtrada: tirar o filtro antes' }
    $plano = $wb.Worksheets.Item('PLANO de AÇAO')
    $dinAntes = 0; foreach ($ws in $wb.Worksheets) { $dinAntes += $ws.PivotTables().Count }

    # anotacoes ao lado da dinamica, com a chave da linha
    $chaves = Ler-Chaves $plano
    $produtosAntes = @($chaves.Values | Where-Object { $_ -like 'P|*' }).Count
    $notas = @()
    foreach ($linha in 8..2000) {
        foreach ($coluna in 18..22) {
            if ([string]$plano.Cells.Item($linha, $coluna).Formula) {
                if (-not $chaves.ContainsKey($linha)) { throw "anotacao na linha $linha sem produto ao lado" }
                $notas += [pscustomobject]@{ Linha = $linha; Coluna = $coluna; Chave = $chaves[$linha] }
            }
        }
    }
    "anotacoes ao lado da dinamica: $($notas.Count)"
    if ($xl.WorksheetFunction.CountA($plano.Range('HJ1:HN2000')) -ne 0) { throw 'area temporaria nao esta vazia' }

    foreach ($nome in $formulas.Keys) {
        $coluna = $null; foreach ($c in $tabela.ListColumns) { if ($c.Name.Trim() -eq $nome) { $coluna = $c; break } }
        if (-not $coluna) { throw "coluna $nome nao encontrada" }
        $coluna.DataBodyRange.Formula = $formulas[$nome]
        "formula gravada: $nome"
    }
    # duas voltas: a lista de marcas da aba consultas alimenta uma coluna da propria Table1
    foreach ($volta in 1..2) {
        $xl.CalculateFull()
        foreach ($cache in $wb.PivotCaches()) { if ([string]$cache.SourceData -eq 'Table1') { $cache.Refresh() } }
    }
    $xl.CalculateFull()

    # anotacoes voltam para o mesmo produto
    $novas = Ler-Chaves $plano
    $porChave = @{}; foreach ($k in $novas.Keys) { $porChave[$novas[$k]] = $k }
    foreach ($n in $notas) {
        if (-not $porChave.ContainsKey($n.Chave)) { throw "produto da anotacao sumiu da dinamica: $($n.Chave)" }
        [void]$plano.Cells.Item($n.Linha, $n.Coluna).Cut($plano.Cells.Item($n.Linha, $n.Coluna + 200))
    }
    foreach ($n in $notas) {
        $destino = $porChave[$n.Chave]
        [void]$plano.Cells.Item($n.Linha, $n.Coluna + 200).Cut($plano.Cells.Item($destino, $n.Coluna))
        "  anotacao da linha $($n.Linha) -> linha $destino"
    }
    $dinDepois = 0; foreach ($ws in $wb.Worksheets) { $dinDepois += $ws.PivotTables().Count }
    "produtos na PLANO de AÇAO: $produtosAntes -> $(@($novas.Values | Where-Object { $_ -like 'P|*' }).Count) | dinamicas $dinAntes -> $dinDepois"
    if ($dinAntes -ne $dinDepois) { throw 'numero de dinamicas mudou' }
    $wb.Save()
    'ok'
}
finally {
    if ($wb) { $wb.Close($false) }
    $xl.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null
}
