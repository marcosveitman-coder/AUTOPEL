# Grava um TSV (UTF-8, 1ª linha = cabeçalho) como aba no fim de uma CÓPIA do MAPA, pelo Excel (09/12/2026).
# Layout das abas de decisores: título em A1, notas em A2:A3, cabeçalho na linha 5, dados a partir da 6, filtro e
# painel congelado. Usado para a aba de lojas associadas de uma rede (associadas_rede.py + socios).
# -Depois "ABA": cria a aba nova logo depois dessa (senão, no fim).
# -Larguras "12,30,40": largura de cada coluna (opcional). -Substituir: regrava a aba se ela já existir.
# Uso: powershell -File aba_de_tsv.ps1 -Copia <copia.xlsm> -Tsv <arquivo.tsv> -Aba "NOME" -Titulo "..." -Nota1 "..." -Nota2 "..."
param([string]$Copia, [string]$Tsv, [string]$Aba, [string]$Titulo, [string]$Nota1 = '', [string]$Nota2 = '',
      [string]$Larguras = '', [string]$Depois = '', [switch]$Substituir)
$ErrorActionPreference = 'Stop'
$todas = @(Get-Content -LiteralPath $Tsv -Encoding UTF8 | Where-Object { $_ -ne '' })
$cab = $todas[0].Split("`t")
$linhas = @($todas | Select-Object -Skip 1)
$nLin = $linhas.Count; $nCol = $cab.Count

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.EnableEvents = $false
$xl.AutomationSecurity = 3
try {
  $wb = $xl.Workbooks.Open($Copia)
  $ws = $null
  foreach ($s in $wb.Worksheets) { if ($s.Name -eq $Aba) { $ws = $s } }
  if ($ws -and -not $Substituir) { throw "A aba '$Aba' já existe (use -Substituir para regravar)" }
  $ativa = $wb.ActiveSheet.Name
  if ($ws) {
    $ws.Activate()
    if ($ws.AutoFilterMode) { try { $ws.AutoFilterMode = $false } catch { [void]$ws.AutoFilter.Range.AutoFilter() } }
    $ws.Hyperlinks.Delete(); $ws.Cells.Clear()
    $xl.ActiveWindow.FreezePanes = $false
  } else {
    # -Depois "ABA": cria logo depois dessa aba. 09/12: criar depois da última aba derrubou o Excel (RPC 0x800706BE).
    # (não usar "$ref = if (...) {...}": o PowerShell desmonta o objeto e o Excel cria várias abas vazias)
    $nomeRef = $Depois
    if ($nomeRef -eq '') { $nomeRef = $wb.Worksheets.Item($wb.Worksheets.Count).Name }
    $ws = $wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($nomeRef), 1)
    $ws.Name = $Aba
  }
  $ws.Range('A1').Value2 = $Titulo
  $ws.Range('A2').Value2 = $Nota1
  $ws.Range('A3').Value2 = $Nota2
  for ($c = 0; $c -lt $nCol; $c++) { $ws.Cells.Item(5, $c + 1).Value2 = $cab[$c] }
  $arr = New-Object 'object[,]' $nLin, $nCol
  for ($i = 0; $i -lt $nLin; $i++) {
    $p = $linhas[$i].Split("`t")
    for ($c = 0; $c -lt $nCol; $c++) { $arr[$i, $c] = if ($c -lt $p.Count) { "'" + $p[$c] } else { '' } }
  }
  $dados = $ws.Range($ws.Cells.Item(6, 1), $ws.Cells.Item(5 + $nLin, $nCol))
  $dados.Value = $arr

  $ws.Cells.Font.Name = 'Calibri'; $ws.Cells.Font.Size = 10
  $ws.Range('A1').Font.Size = 14; $ws.Range('A1').Font.Bold = $true
  $ws.Range('A2:A3').Font.Color = 0x595959
  $cabR = $ws.Range($ws.Cells.Item(5, 1), $ws.Cells.Item(5, $nCol))
  $cabR.Interior.Color = 0x7F3F1F; $cabR.Font.Color = 0xFFFFFF; $cabR.Font.Bold = $true
  $cabR.HorizontalAlignment = -4108; $cabR.VerticalAlignment = -4108; $cabR.WrapText = $true
  $tudo = $ws.Range($ws.Cells.Item(5, 1), $ws.Cells.Item(5 + $nLin, $nCol))
  $tudo.Borders.LineStyle = 1; $tudo.Borders.Color = 0xBFBFBF
  $dados.VerticalAlignment = -4160; $dados.WrapText = $true
  if ($Larguras -ne '') {
    $lg = $Larguras.Split(',')
    for ($c = 0; $c -lt [Math]::Min($nCol, $lg.Count); $c++) { $ws.Columns.Item($c + 1).ColumnWidth = [double]$lg[$c] }
  }
  [void]$tudo.AutoFilter()
  $ws.Activate()
  $xl.ActiveWindow.SplitRow = 0; $xl.ActiveWindow.SplitColumn = 0
  $ws.Range('D6').Select(); $xl.ActiveWindow.FreezePanes = $true
  $ws.Range('A1').Select()
  $wb.Worksheets.Item($ativa).Activate()
  $wb.Save()
  "aba '$Aba' gravada: $nLin linhas, $nCol colunas; abas no arquivo: $($wb.Worksheets.Count)"
  $wb.Close($false)
} catch {
  "ERRO: $($_.Exception.Message) (linha $($_.InvocationInfo.ScriptLineNumber))"; throw
} finally {
  try { $xl.Quit() } catch { }
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
}
