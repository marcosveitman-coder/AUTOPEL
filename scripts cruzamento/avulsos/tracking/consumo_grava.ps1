# Aba CONSUMO (HISTORICO) do MAPA (02/12/2026) — passo 2: grava a base (aba CONSUMO (BASE), tabela tbConsumo, logo depois da
# CONSUMO (HISTORICO)) e monta na CONSUMO (HISTORICO) as dinâmicas de quantidade por segmento > macro família > micro família
# (drill down com +/-), mais as segmentações. Pelo Excel (COM), numa CÓPIA. Refaz se já existir. A aba do usuário é limpa.
# 2º pedido (02/12): cliente como último nível de todas as dinâmicas, porte do cliente (curva ABC no segmento), média mês de
# 2025 e 2026 e a tabela pronta de média mensal por cliente (segmento × porte × macro), que vem do consumo_base.py.
# 4º pedido (02/12): nível EMPRESA (raiz do CNPJ) antes do CLIENTE, juntando os códigos da mesma empresa; porte e médias por empresa.
# Uso: powershell -File consumo_grava.ps1 -Arquivo "<copia.xlsm>" -Tsv "<base.tsv>" -Medias "<medias.tsv>" -Ate "DD/MM/AAAA"
param([Parameter(Mandatory = $true)][string]$Arquivo, [Parameter(Mandatory = $true)][string]$Tsv, [Parameter(Mandatory = $true)][string]$Medias, [string]$Ate = "")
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
    foreach ($j in @(2, 6, 9, 10)) { $wsB.Columns.Item($j + 1).NumberFormat = "@" }   # MÊS/ANO, UF, EMPRESA e CLIENTE como texto
    $num = @(0, 1, 11, 12, 13, 14)
    $m = New-Object 'object[,]' $n, $nc
    for ($i = 0; $i -lt $n; $i++) {
        $c = $linhas[$i].Split("`t")
        for ($j = 0; $j -lt $nc; $j++) {
            $v = $c[$j]
            if ($i -gt 0 -and $num -contains $j -and $v -ne "") { $m[$i, $j] = [double]::Parse($v, $inv) } elseif ($v -ne "") { $m[$i, $j] = $v }
        }
    }
    try { $wsB.Range($wsB.Cells.Item(1, 1), $wsB.Cells.Item($n, $nc)).Value2 = $m } catch { $wsB.Range($wsB.Cells.Item(1, 1), $wsB.Cells.Item($n, $nc)).Value = $m }
    $lo = $wsB.ListObjects.Add(1, $wsB.Range($wsB.Cells.Item(1, 1), $wsB.Cells.Item($n, $nc)), $null, 1)
    $lo.Name = "tbConsumo"; $lo.TableStyle = "TableStyleLight9"
    $mil = $xl.International(4)
    $lo.ListColumns.Item("QUANTIDADE").DataBodyRange.NumberFormatLocal = "#" + $mil + "##0"
    $lo.ListColumns.Item("MÉDIA MÊS").DataBodyRange.NumberFormatLocal = "#" + $mil + "##0" + $xl.International(3) + "0"
    $lo.ListColumns.Item("VALOR (R$)").DataBodyRange.NumberFormatLocal = "R$ #" + $mil + "##0"
    [void]$wsB.UsedRange.Columns.AutoFit()
    # ---- painel
    $wsD.Cells.Font.Name = "Verdana"; $wsD.Cells.Font.Size = 10
    $wsD.Range("A1").Value2 = "CONSUMO (HISTÓRICO) – quantidade por segmento e família de produto (2025 e 2026)"
    $wsD.Range("A1").Font.Size = 16; $wsD.Range("A1").Font.Bold = $true
    $wsD.Range("A2").Value2 = "Fonte: faturamento 2025 (jan_jun e jul_dez) e 2026 (jan_jul e ago_ontem) do TOTVS, colunas DESC_FAMILIA (AC) e QUANT (R); dados até $Ate. Macro família = BOBINAS, ETIQUETAS e TAG pelo começo da DESC_FAMILIA; micro família = a própria DESC_FAMILIA."
    $wsD.Range("A3").Value2 = "Clique no + / - para abrir segmento › macro família › micro família › empresa › código do cliente. Empresa = raiz do CNPJ (junta os códigos do TOTVS da mesma empresa; sem CNPJ, o próprio código). Média mês = quantidade ÷ meses com dados (2025: 12; 2026: 1º/jan a $Ate); a variação % compara as médias mês, então 2025 inteiro × 2026 até hoje é justo. A quantidade está na unidade de venda de cada produto (rolo, pacote, milheiro…): compare dentro da mesma micro família. 'Período comparável' = SIM corta 2025 no mesmo dia (use para a Qtd. vendida; com ele a média mês de 2025 fica subestimada)."
    $wsD.Range("A4").Value2 = "Porte do cliente = curva ABC dentro do segmento pelo valor total comprado em 2025 e 2026 (todos os produtos), por empresa (todos os códigos juntos): A = empresas que fazem os primeiros 80% do valor do segmento, B = os 15% seguintes, C = os 5% finais."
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
    function Med($pt, $rot) { $d = $pt.AddDataField($pt.PivotFields("MÉDIA MÊS"), $rot, -4157); $d.NumberFormat = $fmtN; return $d }
    function VarMed($pt, $rot) { $d = $pt.AddDataField($pt.PivotFields("MÉDIA MÊS"), $rot, -4157); $d.Calculation = 4; $d.BaseField = "ANO"; $d.BaseItem = "2025"; $d.NumberFormat = $fmtP; return $d }
    function Fecha($pt, $campo) { $f = $pt.PivotFields($campo); try { $f.ShowDetail = $false } catch { foreach ($it in $f.PivotItems()) { $it.ShowDetail = $false } } }
    # ---- 0. tabela pronta: média mensal por cliente (segmento × porte × macro)
    $lm = [IO.File]::ReadAllLines($Medias, (New-Object Text.UTF8Encoding $false))
    $T0 = 22
    $tt = $wsD.Cells.Item($T0 - 2, 1); $tt.Value2 = "0. MÉDIA MENSAL POR EMPRESA (CLIENTE) – segmento × porte do cliente × macro família (tabela pronta: não segue as segmentações)"
    $tt.Font.Bold = $true; $tt.Font.Size = 11; $tt.Font.Color = 7884319
    $cabM = $lm[0].Split("`t"); $ncm = $cabM.Count; $nm = $lm.Count
    $mm = New-Object 'object[,]' ($nm + 1), $ncm
    $mm[0, 0] = "SEGMENTO"; $mm[0, 1] = "PORTE DO CLIENTE"; $mm[1, 0] = "SEGMENTO"; $mm[1, 1] = "PORTE DO CLIENTE"
    for ($j = 2; $j -lt $ncm; $j++) { $pp = $cabM[$j].Split("|"); $mm[0, $j] = $pp[0].Trim(); $mm[1, $j] = $pp[1].Trim() }
    for ($i = 1; $i -lt $nm; $i++) {
        $c = $lm[$i].Split("`t")
        for ($j = 0; $j -lt $ncm; $j++) { if ($j -lt 2) { $mm[($i + 1), $j] = $c[$j] } elseif ($c[$j] -ne "") { $mm[($i + 1), $j] = [double]::Parse($c[$j], $inv) } }
    }
    $rgM = $wsD.Range($wsD.Cells.Item($T0, 1), $wsD.Cells.Item($T0 + $nm, $ncm)); $rgM.Value2 = $mm
    $fmtD = "#" + $mil + "##0" + $xl.International(3) + "0"
    for ($k = 0; $k -lt 3; $k++) {
        $c0 = 3 + 5 * $k
        $g = $wsD.Range($wsD.Cells.Item($T0, $c0), $wsD.Cells.Item($T0, $c0 + 4)); $g.Merge(); $g.HorizontalAlignment = -4108
        $wsD.Range($wsD.Cells.Item($T0 + 2, $c0), $wsD.Cells.Item($T0 + $nm, $c0 + 1)).NumberFormatLocal = "#" + $mil + "##0"
        $wsD.Range($wsD.Cells.Item($T0 + 2, $c0 + 2), $wsD.Cells.Item($T0 + $nm, $c0 + 3)).NumberFormatLocal = $fmtD
        $rv = $wsD.Range($wsD.Cells.Item($T0 + 2, $c0 + 4), $wsD.Cells.Item($T0 + $nm, $c0 + 4)); $rv.NumberFormatLocal = "0" + $xl.International(3) + "0%"
        $fc = $rv.FormatConditions.Add(1, 5, "=0"); $fc.Font.Color = 32768
        $fc = $rv.FormatConditions.Add(1, 6, "=0"); $fc.Font.Color = 255
        $wsD.Range($wsD.Cells.Item($T0, $c0), $wsD.Cells.Item($T0 + $nm, $c0)).Borders.Item(7).Weight = 2
    }
    $hd = $wsD.Range($wsD.Cells.Item($T0, 1), $wsD.Cells.Item($T0 + 1, $ncm)); $hd.Font.Bold = $true; $hd.Interior.Color = 15921906; $hd.WrapText = $true; $hd.VerticalAlignment = -4108
    $wsD.Range($wsD.Cells.Item($T0, 1), $wsD.Cells.Item($T0 + 1, 1)).Merge(); $wsD.Range($wsD.Cells.Item($T0, 2), $wsD.Cells.Item($T0 + 1, 2)).Merge()
    for ($i = 1; $i -lt $nm; $i++) {
        $r = $T0 + 1 + $i
        if ($mm[($i + 1), 1] -eq "TODOS OS PORTES") { $x = $wsD.Range($wsD.Cells.Item($r, 1), $wsD.Cells.Item($r, $ncm)); $x.Font.Bold = $true; $x.Borders.Item(8).Weight = 2 }
        else { $wsD.Cells.Item($r, 1).Font.Color = 10921638 }
    }
    $wsD.Cells.Item($T0 + $nm + 1, 1).Value2 = "Empresas = empresas (raiz do CNPJ, com todos os seus códigos) que compraram a família no ano. Média mês por empresa = quantidade do ano ÷ meses com dados ÷ empresas. Var. % = média 2026 × média 2025."
    $wsD.Cells.Item($T0 + $nm + 1, 1).Font.Italic = $false; $wsD.Cells.Item($T0 + $nm + 1, 1).Font.Size = 10
    $L = $T0 + $nm + 9
    $script:prox = 1
    # 1. principal: segmento > macro > micro, por ano
    $p = Nova $script:prox $L "CONS_Segmento" "1. CONSUMO POR SEGMENTO › MACRO FAMÍLIA › MICRO FAMÍLIA › EMPRESA › CLIENTE (clique no +/- para abrir)"
    $p.RowAxisLayout(2)   # estrutura de tópicos: cada nível numa coluna, com +/-
    [void](Campo $p "SEGMENTO" 1 1); [void](Campo $p "MACRO FAMÍLIA" 1 2); [void](Campo $p "MICRO FAMÍLIA" 1 3); [void](Campo $p "EMPRESA" 1 4); [void](Campo $p "CLIENTE" 1 5); [void](Campo $p "ANO" 2 0)
    [void](Qtd $p "Qtd. vendida"); [void](Med $p "Qtd. média mês"); [void](VarMed $p "Var. % média mês 2026 x 2025")
    $p.RowGrand = $false
    Fecha $p "EMPRESA"; Fecha $p "MICRO FAMÍLIA"; Fecha $p "MACRO FAMÍLIA"   # abre fechado na macro família
    $script:prox = $p.TableRange2.Column + $p.TableRange2.Columns.Count + 1
    # 2. consumo geral por família (sem segmento)
    $p = Nova $script:prox $L "CONS_Familia" "2. CONSUMO GERAL › MACRO FAMÍLIA › MICRO FAMÍLIA › EMPRESA › CLIENTE"
    $p.RowAxisLayout(2)
    [void](Campo $p "MACRO FAMÍLIA" 1 1); [void](Campo $p "MICRO FAMÍLIA" 1 2); [void](Campo $p "EMPRESA" 1 3); [void](Campo $p "CLIENTE" 1 4); [void](Campo $p "ANO" 2 0)
    [void](Qtd $p "Qtd. vendida "); [void](Med $p "Qtd. média mês "); [void](VarMed $p "Var. % média mês 2026 x 2025 ")
    $p.RowGrand = $false
    Fecha $p "EMPRESA"; Fecha $p "MICRO FAMÍLIA"
    $script:prox = $p.TableRange2.Column + $p.TableRange2.Columns.Count + 1
    # 3. matriz segmento x macro família (participação do segmento em cada família)
    $p = Nova $script:prox $L "CONS_Matriz" "3. SEGMENTO › PORTE DO CLIENTE › EMPRESA › CLIENTE × MACRO FAMÍLIA – quantidade, média mês e % na família"
    $p.RowAxisLayout(2)
    [void](Campo $p "SEGMENTO" 1 1); [void](Campo $p "PORTE DO CLIENTE" 1 2); [void](Campo $p "EMPRESA" 1 3); [void](Campo $p "CLIENTE" 1 4); [void](Campo $p "MACRO FAMÍLIA" 2 0)
    [void](Qtd $p "Qtd."); [void](Med $p "Qtd. média mês  ")
    $d = $p.AddDataField($p.PivotFields("QUANTIDADE"), "% na família", -4157); $d.Calculation = 7; $d.NumberFormat = $fmtP
    Fecha $p "EMPRESA"; Fecha $p "PORTE DO CLIENTE"
    $script:prox = $p.TableRange2.Column + $p.TableRange2.Columns.Count + 1
    # 4. mês a mês por macro família
    $p = Nova $script:prox $L "CONS_Mes" "4. MÊS A MÊS › EMPRESA › CLIENTE – quantidade por macro família"
    $p.RowAxisLayout(2)
    [void](Campo $p "ANO" 1 1); [void](Campo $p "MÊS/ANO" 1 2); [void](Campo $p "EMPRESA" 1 3); [void](Campo $p "CLIENTE" 1 4); [void](Campo $p "MACRO FAMÍLIA" 2 0)
    [void](Qtd $p "Qtd. mês")
    $p.PivotFields("ANO").Subtotals(1) = $true
    Fecha $p "EMPRESA"; Fecha $p "MÊS/ANO"
    foreach ($pt in $script:pts) { $pt.ColumnGrand = $true }
    [void]$wsD.UsedRange.Columns.AutoFit()
    foreach ($col in $wsD.UsedRange.Columns) { if ($col.ColumnWidth -gt 45) { $col.ColumnWidth = 45 } elseif ($col.ColumnWidth -lt 12) { $col.ColumnWidth = 12 } }
    $wsD.Columns.Item(1).ColumnWidth = 30; $wsD.Columns.Item(2).ColumnWidth = 28
    # ---- segmentações (ligadas às 4 dinâmicas)
    $x = $wsD.Cells.Item(5, 1).Left
    foreach ($par in @(@("SEGMENTO", "Segmento"), @("PORTE DO CLIENTE", "Porte do cliente"), @("MACRO FAMÍLIA", "Macro família"), @("MICRO FAMÍLIA", "Micro família"), @("ANO", "Ano"),
                       @("PERÍODO COMPARÁVEL", "Período comparável"), @("MÊS/ANO", "Mês"), @("UF", "UF"))) {
        $nm = "Seg_CONS_" + ($par[1] -replace '[^A-Za-z0-9]', '')
        $sc = $wb.SlicerCaches.Add2($script:pts[0], $par[0], $nm)
        for ($i = 1; $i -lt $script:pts.Count; $i++) { try { $sc.PivotTables.AddPivotTable($script:pts[$i]) } catch {} }
        [void]$sc.Slicers.Add($wsD, [Type]::Missing, $nm + "_s", $par[1], $wsD.Cells.Item(6, 1).Top, $x, 150, 120)
        $x += 156
    }
    $wsD.Activate(); $xl.ActiveWindow.FreezePanes = $false; [void]$wsD.Range("A17").Select(); $xl.ActiveWindow.FreezePanes = $true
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
