# Acrescenta redes no fim da aba de decisores já existente numa CÓPIA do MAPA, pelo Excel (08/12/2026).
# Entrada: grade do decisores_mapa.py com o 3º argumento (17 colunas: as 16 da aba, de B a Q, + o modelo, que vai na A).
# Layout da aba desde 07/12: A = lojas próprias ou franquia/associação (coluna do usuário), B PRIORIDADE, C REDE, D Nº DE LOJAS,
# E UF, F-H CEO/sócio, I-K diretoria, L-N gerência, O-Q coordenação/comprador (nome | cargo | link). Cabeçalho na linha 6.
# -Extra (opcional): TSV rede | nome | cargo | link de pessoas a pôr num espaço vazio de COORDENAÇÃO de uma rede que já está na aba.
# Uso: powershell -File decisores_anexa.ps1 -Copia <copia.xlsm> -Grade <grade.tsv> -Aba "DECISORES 07.12.2026" [-Extra <extra.tsv>] [-Titulo "..."]
param([string]$Copia, [string]$Grade, [string]$Aba, [string]$Extra = '', [string]$Titulo = '')
$ErrorActionPreference = 'Stop'
$linhas = @(Get-Content -LiteralPath $Grade -Encoding UTF8 | Where-Object { $_ -ne '' })
$nLin = $linhas.Count
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.EnableEvents = $false
$xl.AutomationSecurity = 3
try {
  $wb = $xl.Workbooks.Open($Copia)
  $ws = $wb.Worksheets.Item($Aba)
  if ([string]$ws.Range('C6').Value2 -ne 'REDE') { throw "C6 não é 'REDE': layout diferente do esperado" }
  $ult = $ws.Cells.Item($ws.Rows.Count, 3).End(-4162).Row
  "última linha com rede: $ult ($([string]$ws.Cells.Item($ult, 3).Value2))"
  $ini = $ult + 1; $fim = $ult + $nLin

  # valores: B..Q (16) e A (modelo)
  $arr = New-Object 'object[,]' $nLin, 16
  $arrA = New-Object 'object[,]' $nLin, 1
  for ($i = 0; $i -lt $nLin; $i++) {
    $p = $linhas[$i].Split("`t")
    for ($c = 0; $c -lt 16; $c++) {
      $v = if ($c -lt $p.Count) { $p[$c] } else { '' }
      if ($c -eq 2 -and $v -match '^\d+$') { $arr[$i, $c] = [double]$v } else { $arr[$i, $c] = $v }
    }
    $arrA[$i, 0] = if ($p.Count -gt 16) { $p[16] } else { '' }
  }
  $dados = $ws.Range($ws.Cells.Item($ini, 2), $ws.Cells.Item($fim, 17))
  $dados.Value = $arr
  $colA = $ws.Range($ws.Cells.Item($ini, 1), $ws.Cells.Item($fim, 1))
  $colA.Value = $arrA

  # formatação igual à das linhas de 07/12
  $tudo = $ws.Range($ws.Cells.Item($ini, 1), $ws.Cells.Item($fim, 17))
  $tudo.Font.Name = 'Calibri'; $tudo.Font.Size = 10
  $tudo.Borders.LineStyle = 1; $tudo.Borders.Color = 0xBFBFBF
  $tudo.VerticalAlignment = -4160; $tudo.WrapText = $true
  $colA.Font.Size = 9
  $nLinks = 0
  foreach ($col in @(8, 11, 14, 17)) {
    for ($i = 0; $i -lt $nLin; $i++) {
      $cel = $ws.Cells.Item($ini + $i, $col)
      $u = [string]$cel.Value2
      if ($u -like 'http*') { [void]$ws.Hyperlinks.Add($cel, $u, [Type]::Missing, 'Abrir o perfil no LinkedIn', $u); $nLinks++ }
    }
    $lk = $ws.Range($ws.Cells.Item($ini, $col), $ws.Cells.Item($fim, $col))
    $lk.Font.Name = 'Calibri'; $lk.Font.Size = 9; $lk.Font.Color = 0xC1660E; $lk.Font.Underline = 2; $lk.WrapText = $false
  }
  # linha grossa entre redes (e entre a última rede de 07/12 e a primeira nova)
  $ant = [string]$ws.Cells.Item($ult, 3).Value2
  for ($i = 0; $i -lt $nLin; $i++) {
    $rede = $linhas[$i].Split("`t")[1]
    if ($rede -ne $ant) {
      $b = $ws.Range($ws.Cells.Item($ini + $i, 1), $ws.Cells.Item($ini + $i, 17)).Borders.Item(8)
      $b.Weight = -4138; $b.Color = 0x595959
    }
    $ant = $rede
  }

  # pessoas extras em redes que já estavam na aba (coluna O-Q vazia)
  $nExtra = 0
  if ($Extra -ne '') {
    foreach ($e in @(Get-Content -LiteralPath $Extra -Encoding UTF8 | Where-Object { $_ -ne '' })) {
      $q = $e.Split("`t")
      $alvo = 0
      for ($r = 7; $r -le $ult; $r++) {
        if ([string]$ws.Cells.Item($r, 3).Value2 -eq $q[0] -and [string]$ws.Cells.Item($r, 15).Value2 -eq '') { $alvo = $r; break }
      }
      if ($alvo -eq 0) { throw "sem espaço vazio na coordenação da rede '$($q[0])'" }
      $ws.Cells.Item($alvo, 15).Value2 = $q[1]; $ws.Cells.Item($alvo, 16).Value2 = $q[2]
      $cel = $ws.Cells.Item($alvo, 17); $cel.Value2 = $q[3]
      [void]$ws.Hyperlinks.Add($cel, $q[3], [Type]::Missing, 'Abrir o perfil no LinkedIn', $q[3])
      $cel.Font.Name = 'Calibri'; $cel.Font.Size = 9; $cel.Font.Color = 0xC1660E; $cel.Font.Underline = 2; $cel.WrapText = $false
      "extra: $($q[1]) na linha $alvo ($($q[0]))"; $nExtra++
    }
  }

  # filtro passa a cobrir as linhas novas
  $ws.AutoFilterMode = $false
  [void]$ws.Range($ws.Cells.Item(6, 2), $ws.Cells.Item($fim, 17)).AutoFilter()
  if ($Titulo -ne '') { $ws.Range('B1').Value2 = $Titulo }
  $wb.Save()
  "gravado: linhas $ini a $fim ($nLin), $nLinks links, $nExtra extra(s); filtro B6:Q$fim"
  $wb.Close($false)
} finally {
  $xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
}
