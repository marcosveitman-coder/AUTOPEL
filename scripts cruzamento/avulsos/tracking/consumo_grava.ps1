# Aba CONSUMO (HISTORICO) do MAPA (02/12/2026) — passo 2: grava a base (aba CONSUMO (BASE), tabela tbConsumo, logo depois da
# CONSUMO (HISTORICO)) e monta na CONSUMO (HISTORICO) as dinâmicas de quantidade por segmento > macro família > micro família
# (drill down com +/-), mais as segmentações. Pelo Excel (COM), numa CÓPIA. Refaz se já existir. A aba do usuário é limpa.
# Uso: powershell -File consumo_grava.ps1 -Arquivo "<copia.xlsm>" -Tsv "<consumo.tsv>" -Ate "DD/MM/AAAA"
param([Parameter(Mandatory = $true)][string]$Arquivo, [Parameter(Mandatory = $true)][string]$Tsv, [string]$Ate = "")
$ErrorActionPreference = "Stop"
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.ScreenUpdating = $false; $xl.EnableEvents = $false; $xl.AutomationSecurity = 3
$inv = [Globalization.CultureInfo]::InvariantCulture
try {
    $wb = $xl.Workbooks.Open((Resolve-Path $Arquivo).Path)
    $xl.Calculation = -4135
    $ativa = $wb.ActiveSheet
    for ($i = $wb.SlicerCaches.Count; $i -ge 1; $i--) { $sc = $wb.SlicerCaches.Item($i); if ($sc.Name -like "Seg_CONS*") { $sc.Delete() } }
    $wsD = $wb.Worksheets.Item("CONSUMO (HISTORICO)")
    foreach ($pt in @($wsD.PivotTables())) { $pt.TableRange2.Clear() | Out-Null }
    foreach ($o in @($wsD.Shapes)) { $o.Delete() }
    [void]$wsD.Cells.Clear()
    $wsB = $null; foreach ($s in $wb.Worksheets) { if ($s.Name -eq "CONSUMO (BASE)") { $wsB = $s } }
    if ($wsB) { foreach ($lo in @($wsB.ListObjects)) { $lo.Delete() }; [void]$wsB.Cells.Clear() }
    else { $wsB = $wb.Worksheets.Add([Type]::Missing, $wsD); $wsB.Name = "CONSUMO (BASE)" }
    # ---- base
    $linhas = [IO.File]::ReadAllLines($Tsv, (New-Object Text.UTF8Encoding $false))
    $nc = $linhas[0].Split("`t").Count; $n = $linhas.Count
    foreach ($j in @(2, 5)) { $wsB.Columns.Item($j + 1).NumberFormat = "@" }   # MÊS/ANO e UF como texto
    $num = @(0, 1, 8, 9, 10)
    $m = New-Object 'object[,]' $n, $nc
    for ($i = 0; $i -lt $n; $i++) {
        $c = $linhas[$i].Split("`t")
        for ($j = 0; $j -lt $nc; $j++) {
            $v = $c[$j]
            if ($i -gt 0 -and $num -contains $j -and $v -ne "") { $m[$i, $j] = [double]::Parse($v, $inv) } elseif ($v -ne "") { $m[$i, $j] = $v }
        }
    }
    $wsB.Range($wsB.Cells.Item(1, 1), $wsB.Cells.Item($n, $nc)).Value2 = $m
    $lo = $wsB.ListObjects.Add(1, $wsB.Range($wsB.Cells.Item(1, 1), $wsB.Cells.Item($n, $nc)), $null, 1)
    $lo.Name = "tbConsumo"; $lo.TableStyle = "TableStyleLight9"
    $mil = $xl.International(4)
    $lo.ListColumns.Item("QUANTIDADE").DataBodyRange.NumberFormatLocal = "#" + $mil + "##0"
    $lo.ListColumns.Item("VALOR (R$)").DataBodyRange.NumberFormatLocal = "R$ #" + $mil + "##0"
    [void]$wsB.UsedRange.Columns.AutoFit()
    # ---- painel
    $wsD.Cells.Font.Name = "Verdana"; $wsD.Cells.Font.Size = 10
    $wsD.Range("A1").Value2 = "CONSUMO (HISTÓRICO) – quantidade por segmento e família de produto (2025 e 2026)"
    $wsD.Range("A1").Font.Size = 16; $wsD.Range("A1").Font.Bold = $true
    $wsD.Range("A2").Value2 = "Fonte: faturamento 2025 (jan_jun e jul_dez) e 2026 (jan_jul e ago_ontem) do TOTVS, colunas DESC_FAMILIA (AC) e QUANT (R); dados até $Ate. Macro família = BOBINAS, ETIQUETAS e TAG pelo começo da DESC_FAMILIA; micro família = a própria DESC_FAMILIA."
    $wsD.Range("A3").Value2 = "Clique no + / - ao lado do segmento e da macro família para abrir as micro famílias. A quantidade está na unidade de venda de cada produto (rolo, pacote, milheiro…): compare dentro da mesma micro família. Abre com 'Período comparável' = SIM (1º/jan até $Ate nos dois anos, para a variação ser justa); para ver 2025 inteiro, limpe essa segmentação."
    $pc = $wb.PivotCaches().Create(1, "tbConsumo")
    $fmtN = "#" + $mil + "##0"; $fmtP = "0" + $xl.International(3) + "0%"
    $script:pts = @()
    function Nova($col, $lin, $nome, $titulo) {
        $t = $wsD.Cells.Item($lin - 4, $col); $t.Value2 = $titulo; $t.Font.Bold = $true; $t.Font.Size = 11; $t.Font.Color = 7884319
        $pt = $pc.CreatePivotTable($wsD.Cells.Item($lin, $col), $nome)
        $pt.HasAutoFormat = $false; $pt.ShowDrillIndicators = $true; $pt.ErrorString = ""; $pt.DisplayErrorString = $true
        $script:pts += $pt; return $pt
    }
    function Campo($pt, $nome, $ori, $pos) { $f = $pt.PivotFields($nome); $f.Orientation = $ori; if ($pos) { $f.Position = $pos }; return $f }
    function Qtd($pt, $rot) { $d = $pt.AddDataField($pt.PivotFields("QUANTIDADE"), $rot, -4157); $d.NumberFormat = $fmtN; return $d }
    $L = 20
    # 1. principal: segmento > macro > micro, por ano
    $p = Nova 1 $L "CONS_Segmento" "1. CONSUMO POR SEGMENTO › MACRO FAMÍLIA › MICRO FAMÍLIA (clique no +/- para abrir)"
    $p.RowAxisLayout(2)   # estrutura de tópicos: cada nível numa coluna, com +/-
    [void](Campo $p "SEGMENTO" 1 1); [void](Campo $p "MACRO FAMÍLIA" 1 2); [void](Campo $p "MICRO FAMÍLIA" 1 3); [void](Campo $p "ANO" 2 0)
    [void](Qtd $p "Qtd. vendida")
    $d = $p.AddDataField($p.PivotFields("QUANTIDADE"), "Var. % 2026 x 2025", -4157); $d.Calculation = 4; $d.BaseField = "ANO"; $d.BaseItem = "2025"; $d.NumberFormat = $fmtP
    $p.RowGrand = $false
    foreach ($it in $p.PivotFields("MACRO FAMÍLIA").PivotItems()) { $it.ShowDetail = $false }   # abre fechado na macro família
    # 2. consumo geral por família (sem segmento)
    $p = Nova 9 $L "CONS_Familia" "2. CONSUMO GERAL › MACRO FAMÍLIA › MICRO FAMÍLIA"
    $p.RowAxisLayout(2)
    [void](Campo $p "MACRO FAMÍLIA" 1 1); [void](Campo $p "MICRO FAMÍLIA" 1 2); [void](Campo $p "ANO" 2 0)
    [void](Qtd $p "Qtd. vendida ")
    $d = $p.AddDataField($p.PivotFields("QUANTIDADE"), "Var. % 2026 x 2025 ", -4157); $d.Calculation = 4; $d.BaseField = "ANO"; $d.BaseItem = "2025"; $d.NumberFormat = $fmtP
    $p.RowGrand = $false
    # 3. matriz segmento x macro família (participação do segmento em cada família)
    $p = Nova 16 $L "CONS_Matriz" "3. SEGMENTO × MACRO FAMÍLIA – quantidade e % de cada segmento na família"
    $p.RowAxisLayout(1)
    [void](Campo $p "SEGMENTO" 1 1); [void](Campo $p "MACRO FAMÍLIA" 2 0)
    [void](Qtd $p "Qtd.")
    $d = $p.AddDataField($p.PivotFields("QUANTIDADE"), "% na família", -4157); $d.Calculation = 7; $d.NumberFormat = $fmtP
    # 4. mês a mês por macro família
    $p = Nova 26 $L "CONS_Mes" "4. MÊS A MÊS – quantidade por macro família"
    $p.RowAxisLayout(1)
    [void](Campo $p "ANO" 1 1); [void](Campo $p "MÊS/ANO" 1 2); [void](Campo $p "MACRO FAMÍLIA" 2 0)
    [void](Qtd $p "Qtd. mês")
    $p.PivotFields("ANO").Subtotals(1) = $true
    foreach ($pt in $script:pts) { $pt.ColumnGrand = $true }
    [void]$wsD.UsedRange.Columns.AutoFit()
    foreach ($col in $wsD.UsedRange.Columns) { if ($col.ColumnWidth -gt 45) { $col.ColumnWidth = 45 } elseif ($col.ColumnWidth -lt 9) { $col.ColumnWidth = 9 } }
    $wsD.Columns.Item(1).ColumnWidth = 30
    # ---- segmentações (ligadas às 4 dinâmicas)
    $x = $wsD.Cells.Item(5, 1).Left
    foreach ($par in @(@("SEGMENTO", "Segmento"), @("MACRO FAMÍLIA", "Macro família"), @("MICRO FAMÍLIA", "Micro família"), @("ANO", "Ano"),
                       @("PERÍODO COMPARÁVEL", "Período comparável"), @("MÊS/ANO", "Mês"), @("UF", "UF"))) {
        $nm = "Seg_CONS_" + ($par[1] -replace '[^A-Za-z0-9]', '')
        $sc = $wb.SlicerCaches.Add2($script:pts[0], $par[0], $nm)
        for ($i = 1; $i -lt $script:pts.Count; $i++) { try { $sc.PivotTables.AddPivotTable($script:pts[$i]) } catch {} }
        [void]$sc.Slicers.Add($wsD, [Type]::Missing, $nm + "_s", $par[1], $wsD.Cells.Item(5, 1).Top, $x, 150, 120)
        if ($par[0] -eq "PERÍODO COMPARÁVEL") { $sc.SlicerItems("NÃO").Selected = $false }   # abre comparando os dois anos no mesmo período
        $x += 156
    }
    $wsD.Activate(); $xl.ActiveWindow.FreezePanes = $false; [void]$wsD.Range("A16").Select(); $xl.ActiveWindow.FreezePanes = $true
    $xl.ActiveWindow.DisplayGridlines = $false
    $ativa.Activate()
    $xl.Calculation = -4105
    $wb.Save()
    "base: $($n - 1) linhas | dinâmicas $($script:pts.Count) | segmentações $($wb.SlicerCaches.Count)"
} catch { "ERRO linha $($_.InvocationInfo.ScriptLineNumber): $($_.InvocationInfo.Line.Trim()) -> $($_.Exception.Message)"; throw }
finally {
    if ($wb) { $wb.Close($false) }
    $xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
}
