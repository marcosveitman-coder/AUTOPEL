# TRACKING do MAPA (01/12/2026) — passo 3: grava as 3 bases (abas TRACKING VENDAS / CLIENTES / LEADS, tabelas do Excel) e monta
# a aba TRACKING: tabelas dinâmicas no racional da "2024 vs 2025 (Visao Cliente)" do TRACKING AUTOPEL, com segmentação de dados.
# Pelo Excel (COM), numa CÓPIA. As abas entram depois da "evolução 2026" (a CONFIG DETALHE continua a última). Refaz se já existirem.
# Uso: powershell -File tracking_grava.ps1 -Arquivo "<copia.xlsm>" -Pasta "<pasta com vendas.tsv, clientes.tsv, leads.tsv>" -Ate "30/11/2026"
param([Parameter(Mandatory = $true)][string]$Arquivo, [Parameter(Mandatory = $true)][string]$Pasta, [string]$Ate = "")
$ErrorActionPreference = "Stop"
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.ScreenUpdating = $false; $xl.EnableEvents = $false; $xl.AutomationSecurity = 3
$inv = [Globalization.CultureInfo]::InvariantCulture

function Aba($wb, $nome, $depois) {
    foreach ($s in $wb.Worksheets) { if ($s.Name -eq $nome) { $s.Cells.Clear() | Out-Null; foreach ($o in @($s.Shapes)) { $o.Delete() }; return $s } }
    $ref = $wb.Worksheets.Item($depois)
    $s = $wb.Worksheets.Add([Type]::Missing, $ref); $s.Name = $nome; return $s
}

function GravaBase($ws, $arq, $numCols, $tabela, $textCols = @()) {
    $linhas = [IO.File]::ReadAllLines($arq, (New-Object Text.UTF8Encoding $false))
    $cab = $linhas[0].Split("`t"); $nc = $cab.Count; $n = $linhas.Count
    foreach ($j in $textCols) { $ws.Columns.Item($j + 1).NumberFormat = "@" }   # código e CNPJ como texto (zero à esquerda)
    $bloco = 20000
    for ($ini = 0; $ini -lt $n; $ini += $bloco) {
        $fim = [Math]::Min($ini + $bloco, $n); $m = New-Object 'object[,]' ($fim - $ini), $nc
        for ($i = $ini; $i -lt $fim; $i++) {
            $c = $linhas[$i].Split("`t")
            for ($j = 0; $j -lt $nc; $j++) {
                $v = $(if ($j -lt $c.Count) { $c[$j] } else { "" })
                if ($i -gt 0 -and $numCols -contains $j -and $v -ne "") { $m[($i - $ini), $j] = [double]::Parse($v, $inv) }
                elseif ($v -ne "") { $m[($i - $ini), $j] = $v }
            }
        }
        $ws.Range($ws.Cells.Item($ini + 1, 1), $ws.Cells.Item($fim, $nc)).Value2 = $m
    }
    $lo = $ws.ListObjects.Add(1, $ws.Range($ws.Cells.Item(1, 1), $ws.Cells.Item($n, $nc)), $null, 1)
    $lo.Name = $tabela; $lo.TableStyle = "TableStyleLight9"
    $ws.Rows.Item(1).Font.Bold = $true
    [void]$ws.Range($ws.Cells.Item(1, 1), $ws.Cells.Item(1, $nc)).EntireColumn.AutoFit()
    return $n - 1
}

try {
    $wb = $xl.Workbooks.Open((Resolve-Path $Arquivo).Path)
    $xl.Calculation = -4135
    $ativa = $wb.ActiveSheet
    # remove segmentações antigas do TRACKING (se for refazer)
    for ($i = $wb.SlicerCaches.Count; $i -ge 1; $i--) { $sc = $wb.SlicerCaches.Item($i); if ($sc.Name -like "Seg_TRK*") { $sc.Delete() } }
    $wsD = Aba $wb "TRACKING" "evolução 2026"
    $wsV = Aba $wb "TRACKING VENDAS" "TRACKING"
    $wsC = Aba $wb "TRACKING CLIENTES" "TRACKING VENDAS"
    $wsL = Aba $wb "TRACKING LEADS" "TRACKING CLIENTES"
    $wsR = Aba $wb "TRACKING CRM" "TRACKING LEADS"
    foreach ($s in @($wsV, $wsC, $wsL, $wsR)) { foreach ($lo in @($s.ListObjects)) { $lo.Delete() } }
    $nV = GravaBase $wsV (Join-Path $Pasta "vendas.tsv") @(0, 1, 19, 20) "tbTrkVendas" @(2, 6)
    $nC = GravaBase $wsC (Join-Path $Pasta "clientes.tsv") @(12, 13, 14, 17) "tbTrkClientes" @(0, 2)
    $nL = GravaBase $wsL (Join-Path $Pasta "leads.tsv") @(14, 16) "tbTrkLeads" @(1, 2, 11, 13)
    $nR = GravaBase $wsR (Join-Path $Pasta "crm.tsv") @(4, 5, 6, 7) "tbTrkCRM" @(0)
    $mil = $xl.International(4)
    $fmtRL = "R$ #" + $mil + "##0"
    $fmtR = $fmtRL; $fmtN = "#" + $mil + "##0"; $fmtP = "0" + $xl.International(3) + "0%"
    $wsV.ListObjects.Item(1).ListColumns.Item("VALOR (R$)").DataBodyRange.NumberFormatLocal = $fmtRL
    foreach ($c in @("VENDA 2025 (PERÍODO)", "VENDA 2026 (PERÍODO)")) { $wsC.ListObjects.Item(1).ListColumns.Item($c).DataBodyRange.NumberFormatLocal = $fmtRL }
    $wsL.ListObjects.Item(1).ListColumns.Item("VENDA 2026 (PERÍODO)").DataBodyRange.NumberFormatLocal = $fmtRL

    # ---------------- painel
    $wsD.Cells.Font.Name = "Verdana"; $wsD.Cells.Font.Size = 10
    $wsD.Range("A1").Value2 = "TRACKING – vendas, carteira e leads (2026 x 2025)"
    $wsD.Range("A1").Font.Size = 16; $wsD.Range("A1").Font.Bold = $true
    $wsD.Range("A2").Value2 = "Dados até $Ate. Período comparável = de 1º/jan até a mesma data nos dois anos. Racional da aba '2024 vs 2025 (Visao Cliente)' do TRACKING AUTOPEL v3: região/UF, segmento, família, vendedor, cliente, mês e últimas 10 semanas, com variação ano contra ano."
    $wsD.Range("A3").Value2 = "Clientes: status de hoje como o CRM (ativo até 290 dias, perdendo até 365, a trabalhar) e movimento 2025→2026 (novo, recuperado, mantido, perdido). Leads: exportação do CRM, ligados ao TOTVS pelo CNPJ. As segmentações de cada bloco filtram todas as tabelas daquele bloco."
    $pcV = $wb.PivotCaches().Create(1, "tbTrkVendas")
    $pcC = $wb.PivotCaches().Create(1, "tbTrkClientes")
    $pcL = $wb.PivotCaches().Create(1, "tbTrkLeads")
    $pcR = $wb.PivotCaches().Create(1, "tbTrkCRM")

    $script:pivots = @{}
    function NovaPivot($pc, $col, $lin, $nome, $titulo) {
        $wsD.Cells.Item($lin - 4, $col).Value2 = $titulo
        $wsD.Cells.Item($lin - 4, $col).Font.Bold = $true; $wsD.Cells.Item($lin - 4, $col).Font.Size = 11
        $wsD.Cells.Item($lin - 4, $col).Font.Color = 7884319
        $pt = $pc.CreatePivotTable($wsD.Cells.Item($lin, $col), $nome)
        $pt.RowAxisLayout(1)   # tabular
        $pt.ShowDrillIndicators = $true; $pt.HasAutoFormat = $false
        $script:pivots[$nome] = $pt
        return $pt
    }
    function Linha($pt, $campo, $pos) { $f = $pt.PivotFields($campo); $f.Orientation = 1; $f.Position = $pos; $f.Subtotals(1) = $false; return $f }
    function Coluna($pt, $campo) { $f = $pt.PivotFields($campo); $f.Orientation = 2; return $f }
    function Pagina($pt, $campo, $valor) { $f = $pt.PivotFields($campo); $f.Orientation = 3; $f.ClearAllFilters(); $f.CurrentPage = $valor }
    function Valor($pt, $campo, $nome, $fmt) {
        try { $d = $pt.AddDataField($pt.PivotFields($campo), $nome, -4157) } catch { throw "AddDataField '$nome' em $($pt.Name): $($_.Exception.Message)" }
        try { $d.NumberFormat = $fmt } catch { throw "NumberFormat '$fmt' em $($pt.Name): $($_.Exception.Message)" }
        return $d }
    function VarAno($pt, $nome) {
        $d = $pt.AddDataField($pt.PivotFields("VALOR (R$)"), $nome, -4157)
        $d.Calculation = 4; $d.BaseField = "ANO"; $d.BaseItem = "2025"; $d.NumberFormat = $fmtP
    }

    $L = 20   # linha das tabelas (título 4 linhas acima; filtro de página nas 2 linhas acima; segmentações no topo)
    # ---- bloco VENDAS
    $c = 1
    $p = NovaPivot $pcV $c $L "TRK_Regiao" "1. REGIÃO E UF – 2026 x 2025 (período comparável)"
    Pagina $p "PERÍODO COMPARÁVEL" "SIM"; [void](Linha $p "REGIÃO" 1); [void](Linha $p "UF" 2); [void](Coluna $p "ANO")
    [void](Valor $p "VALOR (R$)" "R$ " $fmtR); VarAno $p "Var. % ano"
    $c += 11
    $p = NovaPivot $pcV $c $L "TRK_Segmento" "2. SEGMENTO – 2026 x 2025 (período comparável)"
    Pagina $p "PERÍODO COMPARÁVEL" "SIM"; [void](Linha $p "SEGMENTO" 1); [void](Coluna $p "ANO")
    [void](Valor $p "VALOR (R$)" "R$  " $fmtR); VarAno $p "Var. % ano "
    $c += 10
    $p = NovaPivot $pcV $c $L "TRK_Familia" "3. FAMÍLIA DE PRODUTO POR SEGMENTO – % do segmento em 2026"
    Pagina $p "ANO" "2026"; [void](Linha $p "SEGMENTO" 1); [void](Coluna $p "FAMÍLIA")
    $d = Valor $p "VALOR (R$)" "Peso da família" $fmtP; $d.Calculation = 6; $p.ColumnGrand = $true; $p.RowGrand = $true
    $c += 10
    $p = NovaPivot $pcV $c $L "TRK_Vendedor" "4. VENDEDOR (CARTEIRA) – 2026 x 2025 (período comparável)"
    Pagina $p "PERÍODO COMPARÁVEL" "SIM"; [void](Linha $p "SUPERVISOR" 1); [void](Linha $p "VENDEDOR (CARTEIRA)" 2); [void](Coluna $p "ANO")
    [void](Valor $p "VALOR (R$)" "R$   " $fmtR); VarAno $p "Var. % ano  "
    $d = $p.AddDataField($p.PivotFields("VALOR (R$)"), "Peso no total", -4157); $d.Calculation = 8; $d.NumberFormat = $fmtP
    $c += 15
    $p = NovaPivot $pcV $c $L "TRK_VendNota" "4b. VENDEDOR DA NOTA (quem consta na nota fiscal) – 2026 x 2025"
    Pagina $p "PERÍODO COMPARÁVEL" "SIM"; [void](Linha $p "VENDEDOR DA NOTA" 1); [void](Coluna $p "ANO")
    [void](Valor $p "VALOR (R$)" "R$ nota" $fmtR); VarAno $p "Var. % ano nota"
    $c += 11
    $p = NovaPivot $pcV $c $L "TRK_Mes" "5. EVOLUÇÃO MÊS A MÊS – 2026 x 2025"
    [void](Linha $p "MÊS/ANO" 1); [void](Coluna $p "ANO")
    [void](Valor $p "VALOR (R$)" "R$    " $fmtR); VarAno $p "Var. % ano   "
    [void](Valor $p "PEDIDOS" "Nº de pedidos" $fmtN)
    $c += 13
    $p = NovaPivot $pcV $c $L "TRK_Semanas" "6. ÚLTIMAS 10 SEMANAS DE 2026 – R$ por vendedor"
    Pagina $p "ÚLTIMAS 10 SEMANAS" "SIM"; [void](Linha $p "VENDEDOR (CARTEIRA)" 1); [void](Coluna $p "SEMANA 2026")
    [void](Valor $p "VALOR (R$)" "R$ semana" $fmtR)
    $c += 15
    $p = NovaPivot $pcV $c $L "TRK_Clientes" "7. TOP 50 CLIENTES – 2026 x 2025 (período comparável)"
    Pagina $p "PERÍODO COMPARÁVEL" "SIM"; $f = Linha $p "CLIENTE" 1; [void](Linha $p "VENDEDOR (CARTEIRA)" 2); [void](Coluna $p "ANO")
    [void](Valor $p "VALOR (R$)" "R$     " $fmtR); VarAno $p "Var. % ano    "
    $f.AutoSort(2, "R$     "); [void]$f.PivotFilters.Add2(1, $p.DataFields(1), 50)
    $c += 11
    $p = NovaPivot $pcV $c $L "TRK_Pedidos" "8. PEDIDOS POR VENDEDOR – mês a mês em 2026"
    Pagina $p "ANO" "2026"; [void](Linha $p "VENDEDOR (CARTEIRA)" 1); [void](Coluna $p "MÊS/ANO")
    [void](Valor $p "PEDIDOS" "Nº pedidos (mês)" $fmtN)
    $fimV = $c + 16
    # ---- bloco CLIENTES
    $c = $fimV + 3
    $p = NovaPivot $pcC $c $L "TRK_CliStatus" "9. CARTEIRA POR VENDEDOR E STATUS (hoje)"
    [void](Linha $p "SUPERVISOR" 1); [void](Linha $p "VENDEDOR (CARTEIRA)" 2); [void](Coluna $p "STATUS CLIENTE")
    [void](Valor $p "CLIENTES" "Nº clientes" $fmtN)
    $c += 9
    $p = NovaPivot $pcC $c $L "TRK_CliSegmento" "10. CARTEIRA POR SEGMENTO E STATUS (hoje)"
    [void](Linha $p "SEGMENTO" 1); [void](Coluna $p "STATUS CLIENTE"); [void](Valor $p "CLIENTES" "Nº clientes " $fmtN)
    $c += 8
    $p = NovaPivot $pcC $c $L "TRK_CliAder" "11. NO / FORA DO SEGMENTO (Aderência do CRM) x STATUS"
    [void](Linha $p "VENDEDOR (CARTEIRA)" 1); [void](Coluna $p "ADERÊNCIA"); [void](Coluna $p "STATUS CLIENTE")
    [void](Valor $p "CLIENTES" "Nº clientes  " $fmtN)
    $c += 19
    $p = NovaPivot $pcC $c $L "TRK_CliMov" "12. MOVIMENTO 2025→2026 POR VENDEDOR (nº de clientes e R$)"
    [void](Linha $p "VENDEDOR (CARTEIRA)" 1); [void](Coluna $p "MOVIMENTO 2025→2026"); [void](Valor $p "CLIENTES" "Nº clientes   " $fmtN)
    $fimC = $c + 11
    # ---- bloco LEADS
    $c = $fimC + 3
    $p = NovaPivot $pcL $c $L "TRK_Leads" "13. LEADS DO CRM POR VENDEDOR – viraram cliente? compraram em 2026?"
    [void](Linha $p "VENDEDOR (CRM)" 1); [void](Coluna $p "COMPROU EM 2026")
    [void](Valor $p "LEADS" "Nº de leads" $fmtN); [void](Valor $p "VENDA 2026 (PERÍODO)" "R$ 2026 dos leads" $fmtR)
    $c += 11
    $p = NovaPivot $pcL $c $L "TRK_LeadsMes" "14. CONVERSÃO DE LEADS – mês da 1ª compra em 2026"
    Pagina $p "COMPROU EM 2026" "SIM"; [void](Linha $p "MÊS DA 1ª COMPRA 2026" 1); [void](Valor $p "LEADS" "Leads que compraram" $fmtN)
    $c += 5
    $p = NovaPivot $pcL $c $L "TRK_LeadsSeg" "15. LEADS POR SEGMENTO E STATUS NO TOTVS"
    [void](Linha $p "SEGMENTO DO LEAD" 1); [void](Coluna $p "STATUS CLIENTE"); [void](Valor $p "LEADS" "Nº leads " $fmtN)
    $fimL = $c + 10
    $c = $fimL + 3
    $p = NovaPivot $pcR $c $L "TRK_CRM" "16. LIGAÇÕES E COMENTÁRIOS NO CRM – por vendedor e mês (histórico desde dez/2026)"
    [void](Linha $p "SUPERVISOR" 1); [void](Linha $p "VENDEDOR" 2); [void](Coluna $p "MÊS/ANO")
    [void](Valor $p "LIGAÇÕES" "Nº ligações" $fmtN); [void](Valor $p "COMENTÁRIOS (OBSERVAÇÕES)" "Nº comentários" $fmtN)

    foreach ($pt in $script:pivots.Values) {
        $pt.ErrorString = ""; $pt.DisplayErrorString = $true; $pt.NullString = ""
        $temAno = $false; foreach ($f in $pt.ColumnFields()) { if ($f.Name -eq "ANO") { $temAno = $true } }
        if ($temAno) { $pt.RowGrand = $false }; $pt.ColumnGrand = $true
    }
    [void]$wsD.UsedRange.Columns.AutoFit()
    foreach ($col in $wsD.UsedRange.Columns) { if ($col.ColumnWidth -gt 38) { $col.ColumnWidth = 38 } elseif ($col.ColumnWidth -lt 10) { $col.ColumnWidth = 10 } }
    $wsD.Columns.Item(1).ColumnWidth = 16
    # ---------------- segmentações (uma por campo e por bloco; cada uma liga todas as dinâmicas do bloco)
    function Segmenta($pc, $nomesPt, $campo, $col, $titulo, [ref]$x) {
        $pt0 = $script:pivots[$nomesPt[0]]
        $sc = $wb.SlicerCaches.Add2($pt0, $campo, ("Seg_TRK_" + ($titulo -replace '[^A-Za-z0-9]', '')))
        for ($i = 1; $i -lt $nomesPt.Count; $i++) { try { $sc.PivotTables.AddPivotTable($script:pivots[$nomesPt[$i]]) } catch {} }
        $sl = $sc.Slicers.Add($wsD, [Type]::Missing, ("Seg_TRK_" + ($titulo -replace '[^A-Za-z0-9]', '') + "_s"), $titulo, $wsD.Cells.Item(5, 1).Top, $x.Value, 118, 128)
        $x.Value += 122
    }
    $ptsV = @("TRK_Regiao", "TRK_Segmento", "TRK_Familia", "TRK_Vendedor", "TRK_VendNota", "TRK_Mes", "TRK_Semanas", "TRK_Clientes", "TRK_Pedidos")
    $ptsC = @("TRK_CliStatus", "TRK_CliSegmento", "TRK_CliAder", "TRK_CliMov")
    $ptsL = @("TRK_Leads", "TRK_LeadsMes", "TRK_LeadsSeg")
    $ptsR = @("TRK_CRM")
    $x = $wsD.Cells.Item(5, 1).Left
    foreach ($par in @(@("SEGMENTO", "Segmento (vendas)"), @("SUPERVISOR", "Supervisor (vendas)"), @("VENDEDOR (CARTEIRA)", "Vendedor (vendas)"),
                       @("REGIÃO", "Região (vendas)"), @("UF", "UF (vendas)"), @("FAMÍLIA", "Família (vendas)"), @("STATUS CLIENTE", "Status (vendas)"),
                       @("ADERÊNCIA", "Aderência (vendas)"), @("MOVIMENTO 2025→2026", "Movimento (vendas)"), @("VEIO DE LEAD CRM", "Lead CRM (vendas)"),
                       @("NO ORGANOGRAMA", "Organograma (vendas)"), @("VENDEDOR DA NOTA", "Vendedor da nota (vendas)"))) { Segmenta $pcV $ptsV $par[0] 0 $par[1] ([ref]$x) }
    $x = $wsD.Cells.Item(5, $fimV + 3).Left
    foreach ($par in @(@("SEGMENTO", "Segmento (clientes)"), @("SUPERVISOR", "Supervisor (clientes)"), @("VENDEDOR (CARTEIRA)", "Vendedor (clientes)"),
                       @("REGIÃO", "Região (clientes)"), @("UF", "UF (clientes)"), @("STATUS CLIENTE", "Status (clientes)"), @("ADERÊNCIA", "Aderência (clientes)"),
                       @("MOVIMENTO 2025→2026", "Movimento (clientes)"), @("VEIO DE LEAD CRM", "Lead CRM (clientes)"), @("NO ORGANOGRAMA", "Organograma (clientes)"))) {
        Segmenta $pcC $ptsC $par[0] 0 $par[1] ([ref]$x) }
    $x = $wsD.Cells.Item(5, $fimC + 3).Left
    foreach ($par in @(@("VENDEDOR (CRM)", "Vendedor (leads)"), @("SUPERVISOR", "Supervisor (leads)"), @("SEGMENTO DO LEAD", "Segmento (leads)"),
                       @("ORIGEM", "Origem (leads)"), @("UF", "UF (leads)"), @("CADASTRADO NO TOTVS", "Cadastrado (leads)"), @("COMO LIGOU AO TOTVS", "Como ligou (leads)"), @("NO ORGANOGRAMA", "Organograma (leads)"))) {
        Segmenta $pcL $ptsL $par[0] 0 $par[1] ([ref]$x) }
    $x = $wsD.Cells.Item(5, $fimL + 3).Left
    foreach ($par in @(@("SUPERVISOR", "Supervisor (CRM)"), @("VENDEDOR", "Vendedor (CRM)"), @("MÊS/ANO", "Mês (CRM)"))) { Segmenta $pcR $ptsR $par[0] 0 $par[1] ([ref]$x) }
    # títulos dos blocos
    foreach ($b in @(@(1, "VENDAS (base: TRACKING VENDAS)"), @(($fimV + 3), "CARTEIRA DE CLIENTES (base: TRACKING CLIENTES)"), @(($fimC + 3), "LEADS DO CRM (base: TRACKING LEADS)"), @(($fimL + 3), "ATIVIDADE NO CRM (base: TRACKING CRM)"))) {
        $cel = $wsD.Range($wsD.Cells.Item(4, $b[0]), $wsD.Cells.Item(4, $b[0] + 7)); $cel.Merge(); $cel.Value2 = $b[1]; $cel.Font.Bold = $true; $cel.Font.Size = 12; $cel.Font.Color = 16777215; $cel.Interior.Color = 7884319
    }
    $wsD.Activate(); $xl.ActiveWindow.FreezePanes = $false; [void]$wsD.Range("A16").Select(); $xl.ActiveWindow.FreezePanes = $true
    $xl.ActiveWindow.DisplayGridlines = $false
    $ativa.Activate()
    $xl.Calculation = -4105
    $wb.Save()
    "bases: vendas $nV, clientes $nC, leads $nL, crm $nR | dinâmicas $($script:pivots.Count) | segmentações $($wb.SlicerCaches.Count)"
} catch { "ERRO linha $($_.InvocationInfo.ScriptLineNumber): $($_.InvocationInfo.Line.Trim()) -> $($_.Exception.Message)"; throw } finally {
    if ($wb) { $wb.Close($false) }
    $xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
}
