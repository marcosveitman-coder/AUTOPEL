# Grava a aba de decisores (grade do decisores_mapa.py) no fim de uma CÓPIA do MAPA, pelo Excel (07/12/2026).
# Cada nível (CEO/sócio, diretoria, gerência, coordenação/comprador) tem Nome | Cargo | LinkedIn; o link é hiperlink.
# Uso: powershell -File decisores_grava.ps1 -Copia <MAPA copia.xlsm> -Grade <grade.tsv> -Aba "DECISORES 07.12.2026" -Data "07/12/2026"
param([string]$Copia, [string]$Grade, [string]$Aba, [string]$Data)
$ErrorActionPreference = 'Stop'
$linhas = Get-Content -LiteralPath $Grade -Encoding UTF8 | Where-Object { $_ -ne '' }
$nLin = $linhas.Count; $nCol = 16
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.EnableEvents = $false
$xl.AutomationSecurity = 3
try {
  $wb = $xl.Workbooks.Open($Copia)
  foreach ($s in $wb.Worksheets) { if ($s.Name -eq $Aba) { throw "A aba '$Aba' já existe" } }
  $ativa = $wb.ActiveSheet.Name
  $ws = $wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count))
  $ws.Name = $Aba

  $ws.Range('A1').Value2 = "DECISORES - 15 REDES DE FARMÁCIA (pesquisa de $Data)"
  $ws.Range('A2').Value2 = 'Uma linha por rede; quando há mais de uma pessoa no mesmo nível, a rede repete na linha de baixo. Clique no link para abrir o perfil.'
  $ws.Range('A3').Value2 = 'Sem marca = cargo atual conferido no LinkedIn. [conferir] = cargo lido no resultado da busca pública (pode estar desatualizado). [notícia; conferir] = nome tirado de matéria, perfil não achado. [já no MAPA] = já estava na Alessandra Dayan VF.'
  $grupos = @('CEO / SÓCIO', 'DIRETORIA', 'GERÊNCIA', 'COORDENAÇÃO / COMPRADOR')
  $ws.Range('A5').Value2 = 'REDE'
  $ws.Range('A5:D5').Merge()
  for ($g = 0; $g -lt 4; $g++) {
    $c1 = 5 + 3 * $g
    $r = $ws.Range($ws.Cells.Item(5, $c1), $ws.Cells.Item(5, $c1 + 2))
    $r.Merge(); $r.Value2 = $grupos[$g]
  }
  $cab = @('PRIORIDADE', 'REDE', 'Nº DE LOJAS', 'UF / REGIÃO')
  foreach ($g in $grupos) { $cab += @('NOME', 'CARGO', 'LINKEDIN') }
  for ($c = 0; $c -lt $nCol; $c++) { $ws.Cells.Item(6, $c + 1).Value2 = $cab[$c] }

  $arr = New-Object 'object[,]' $nLin, $nCol
  for ($i = 0; $i -lt $nLin; $i++) {
    $p = $linhas[$i].Split("`t")
    for ($c = 0; $c -lt $nCol; $c++) {
      $v = if ($c -lt $p.Count) { $p[$c] } else { '' }
      if ($c -eq 2 -and $v -match '^\d+$') { $arr[$i, $c] = [double]$v } else { $arr[$i, $c] = $v }
    }
  }
  $dados = $ws.Range($ws.Cells.Item(7, 1), $ws.Cells.Item(6 + $nLin, $nCol))
  $dados.Value = $arr

  # hiperlinks nas colunas LINKEDIN (G, J, M, P)
  $nLinks = 0
  foreach ($col in @(7, 10, 13, 16)) {
    for ($i = 0; $i -lt $nLin; $i++) {
      $cel = $ws.Cells.Item(7 + $i, $col)
      $u = [string]$cel.Value2
      if ($u -like 'http*') { [void]$ws.Hyperlinks.Add($cel, $u, [Type]::Missing, 'Abrir o perfil no LinkedIn', $u); $nLinks++ }
    }
  }

  # formatação
  $ws.Cells.Font.Name = 'Calibri'; $ws.Cells.Font.Size = 10
  $ws.Range('A1').Font.Size = 14; $ws.Range('A1').Font.Bold = $true
  $ws.Range('A2:A3').Font.Italic = $false; $ws.Range('A2:A3').Font.Color = 0x595959
  $cores = @(0xC6E0B4, 0xBDD7EE, 0xFFE699, 0xD9D9D9)   # BGR: verde, azul, amarelo, cinza
  $ws.Range('A5:D6').Interior.Color = 0x7F3F1F; $ws.Range('A5:D6').Font.Color = 0xFFFFFF
  for ($g = 0; $g -lt 4; $g++) {
    $c1 = 5 + 3 * $g
    $ws.Range($ws.Cells.Item(5, $c1), $ws.Cells.Item(6, $c1 + 2)).Interior.Color = $cores[$g]
  }
  $cabR = $ws.Range($ws.Cells.Item(5, 1), $ws.Cells.Item(6, $nCol))
  $cabR.Font.Bold = $true; $cabR.HorizontalAlignment = -4108; $cabR.VerticalAlignment = -4108; $cabR.WrapText = $true
  $tudo = $ws.Range($ws.Cells.Item(5, 1), $ws.Cells.Item(6 + $nLin, $nCol))
  $tudo.Borders.LineStyle = 1; $tudo.Borders.Color = 0xBFBFBF
  $dados.VerticalAlignment = -4160; $dados.WrapText = $true
  foreach ($col in @(7, 10, 13, 16)) {
    $lk = $ws.Range($ws.Cells.Item(7, $col), $ws.Cells.Item(6 + $nLin, $col))
    $lk.Font.Name = 'Calibri'; $lk.Font.Size = 9; $lk.Font.Color = 0xC1660E; $lk.Font.Underline = 2; $lk.WrapText = $false
  }
  $larg = @(10, 22, 8, 14, 20, 30, 18, 20, 30, 18, 20, 30, 18, 20, 30, 18)
  for ($c = 0; $c -lt $nCol; $c++) { $ws.Columns.Item($c + 1).ColumnWidth = $larg[$c] }
  # linha separando as redes
  for ($i = 1; $i -lt $nLin; $i++) {
    if ($linhas[$i].Split("`t")[1] -ne $linhas[$i - 1].Split("`t")[1]) {
      $ws.Range($ws.Cells.Item(7 + $i, 1), $ws.Cells.Item(7 + $i, $nCol)).Borders.Item(8).Weight = -4138
      $ws.Range($ws.Cells.Item(7 + $i, 1), $ws.Cells.Item(7 + $i, $nCol)).Borders.Item(8).Color = 0x595959
    }
  }
  [void]$ws.Range($ws.Cells.Item(6, 1), $ws.Cells.Item(6 + $nLin, $nCol)).AutoFilter()
  $ws.Activate()
  $xl.ActiveWindow.SplitRow = 0; $xl.ActiveWindow.SplitColumn = 0
  $ws.Range('C7').Select(); $xl.ActiveWindow.FreezePanes = $true
  $ws.Range('A1').Select()
  $wb.Worksheets.Item($ativa).Activate()
  $wb.Save()
  "aba '$Aba' gravada: $nLin linhas, $nLinks links; abas no arquivo: $($wb.Worksheets.Count)"
  $wb.Close($false)
} finally {
  $xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
}
