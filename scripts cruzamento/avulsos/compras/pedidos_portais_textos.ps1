# Atualiza os textos explicativos da versao "(PEDIDOS PORTAIS)" (abas LEIA-ME COMPRAS e PROGRAMACAO TRIMESTRE),
# numa COPIA. So muda texto e a calculadora da LEIA-ME; nao mexe em dados, dinamicas nem na conta de compra.
#   powershell -ExecutionPolicy Bypass -File pedidos_portais_textos.ps1 -Xlsx C:\...\copia.xlsx
# - LEIA-ME: linha nova "Pedidos dos portais" na calculadora (as secoes de baixo ficam nas mesmas linhas),
#   leitura do TOTVS sem "nao comprar", formulas escritas com os portais e exemplos sem sinal fixo.
# - PROGRAMACAO TRIMESTRE: "como ler" com os portais.
# Rodar uma vez so (para se a linha dos portais ja existir). Arquivo em UTF-8 com BOM.
param([Parameter(Mandatory = $true)][string]$Xlsx)
$ErrorActionPreference = 'Stop'
if ((Split-Path $Xlsx -Leaf) -eq 'Relatorio Revenda atualizado.xlsx') { throw 'este script nao mexe no arquivo original' }

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.ScreenUpdating = $false; $xl.EnableEvents = $false
$wb = $null
try {
    $wb = $xl.Workbooks.Open($Xlsx, 0, $false)
    $leia = $wb.Worksheets.Item('LEIA-ME COMPRAS')
    $prog = $wb.Worksheets.Item('PROGRAMACAO TRIMESTRE')
    $geral = $null; foreach ($ws in $wb.Worksheets) { if ($ws.Name -like 'Geral (arq.*)') { $geral = $ws; break } }
    $portais = $null
    foreach ($c in $geral.ListObjects.Item('Table1').ListColumns) { if ($c.Name.Trim() -eq 'Ped_Portais') { $portais = $c.Name; break } }
    if ($portais -ne 'Ped_Portais') { throw 'coluna Ped_Portais nao encontrada na Table1' }

    # confere que o layout e o esperado antes de mexer
    if ($leia.Range('B19').Text -ne 'Leitura') { throw 'B19 nao e a Leitura (ja foi rodado?)' }
    if ($leia.Range('B35').Text -notlike '3. PROGRAMA*') { throw 'secao 3 fora do lugar' }
    if ($xl.WorksheetFunction.CountA($leia.Range('A25:Z26')) -ne 0) { throw 'linhas 25-26 nao estao vazias' }
    if ($leia.Range('B3').Text) { throw 'B3 nao esta vazia' }
    if ($prog.Range('A18').Text -notlike 'Como ler*') { throw 'A18 da PROGRAMACAO TRIMESTRE mudou' }

    # linha nova na calculadora (insere na 20 e tira uma linha vazia depois, para o resto nao andar)
    [void]$leia.Rows.Item(20).Insert()
    if ($xl.WorksheetFunction.CountA($leia.Rows.Item(27)) -ne 0) { throw 'linha 27 deveria estar vazia' }
    [void]$leia.Rows.Item(27).Delete()
    [void]$leia.Range('B15:E15').Copy($leia.Range('B20:E20'))
    $leia.Range('B20').Value2 = 'Pedidos dos portais (DH)'
    foreach ($col in 'C', 'D') {
        $modelo = $leia.Range("${col}14").Formula2
        $nova = $modelo.Replace('Table1[[ VendProt]]', 'Table1[Ped_Portais]')
        if ($nova -eq $modelo) { throw 'formula modelo diferente do esperado' }
        $leia.Range("${col}20").Formula2 = $nova
        $leia.Range("${col}19").Formula2 = "=IF(${col}18>0,`"FALTA `"&FIXED(${col}18,0),IF(${col}18<0,`"SOBRA `"&FIXED(-${col}18,0),`"no ponto de pedido`"))"
    }
    $leia.Range('E20').Value2 = 'Pedidos dos clientes nos portais. O TOTVS não considera: saem do saldo na compra.'
    $leia.Range('B19').Value2 = 'Leitura do TOTVS (ainda sem os portais)'
    $leia.Range('E21').Value2 = 'Coluna AT: Comprar do TOTVS + pedidos dos portais (se a soma for negativa, zero).'
    $leia.Range('E6').Value2 = 'Dois exemplos para conferir a conta. Troque os códigos para ver qualquer item.'
    $leia.Range('B3').Value2 = 'VERSÃO COM OS PEDIDOS DOS PORTAIS: as colunas AT a AY consideram a coluna DH (aba PEDIDOS PORTAIS).'
    $leia.Range('B3').Font.Bold = $true

    $leia.Range('B32').Formula2 = '="No exemplo 2 (coluna D) é a mesma conta: "&FIXED(D9,0)&" − "&FIXED(D16,0)&" = "&FIXED(D17,0)&IF(D17>0,". Positivo = falta.",IF(D17<0,". Negativo = sobra.","."))'
    $leia.Range('B37').Value2 = 'Saldo hoje (coluna CI) = Disponível − VendProt + Comprado. Na compra, os pedidos dos portais (coluna DH) saem desse saldo.'
    $leia.Range('B38').Value2 = 'Mês vigente  =SE(PontoPedido=0; MÁXIMO(0; Ped_Portais − Saldo); MÁXIMO(0; PontoPedido − (Saldo − Ped_Portais)))'
    $leia.Range('B39').Value2 = '      É o Comprar do TOTVS + os pedidos dos portais, quando a soma é positiva. Com PontoPedido 0 só compra o que já foi vendido ou pedido sem estoque.'
    $leia.Range('B40').Value2 = 'Próximo mês  =SE(PontoPedido=0; 0; MÁXIMO(0; PontoPedido − (Saldo − Ped_Portais + Compra mês vigente − MedContr)))'
    $leia.Range('B41').Value2 = 'Mês subsequente  =SE(PontoPedido=0; 0; MÁXIMO(0; PontoPedido − (Saldo − Ped_Portais + Compra mês vigente + Compra próximo mês − 2 × MedContr)))'
    $leia.Range('B44').Value2 = 'Quando o SKU tem sobra, a compra começa no mês em que o saldo, descontados os pedidos dos portais e a venda, fica abaixo do ponto de pedido.'

    $prog.Range('A2').Value2 = 'Todos os SKUs da aba Geral, sem filtro. Mês vigente = mês de hoje. Regra: 2 meses de estoque, com os pedidos dos portais.'
    $prog.Range('A18').Value2 = 'Como ler: SKUs comprar agora = compra no mês vigente maior que zero (TOTVS + portais).'
    $prog.Range('A20').Value2 = 'No tracking (aba dinamicas), SKUs e marcas também contam os portais (nas marcas entram ainda as rupturas).'
    $prog.Range('A21').Value2 = 'Os dias anteriores, digitados à mão, são sem os portais: comparar com cuidado.'

    $xl.Calculate()
    foreach ($linha in 16..26) { '{0,2} | {1} | {2} | {3}' -f $linha, $leia.Cells.Item($linha, 2).Text, $leia.Cells.Item($linha, 3).Text, $leia.Cells.Item($linha, 4).Text }
    "secao 2 na linha 27: $($leia.Range('B27').Text)"
    "B32: $($leia.Range('B32').Text)"
    $wb.Save()
    'ok'
}
finally {
    if ($wb) { $wb.Close($false) }
    $xl.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null
}
