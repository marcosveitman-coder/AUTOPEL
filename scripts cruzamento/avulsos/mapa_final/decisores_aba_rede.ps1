# Cria uma aba com os decisores de UMA rede (lista do TSV) no fim de uma CÓPIA do MAPA, pelo Excel (08/12/2026).
# TSV (UTF-8, com cabeçalho): nivel | nome | cargo | link | fonte | ja_no_mapa (sim/nao) [| conferencia]
# A 7ª coluna (opcional) vira a coluna H "CONFERÊNCIA DA EMPRESA ATUAL" (buscador/Jina, 08/12).
# -Tipo "texto" (opcional, 08/12): última coluna "TIPO DA REDE" (lojas próprias / franquia / associação ou cooperativa),
#   repetida em todas as linhas para aparecer no filtro.
# -Substituir: se a aba já existe, limpa e regrava no mesmo lugar (senão, para com erro).
# Ordem e cor por nível: diretoria, gerencia, coordenacao, compradores. Coluna "FOCO AUTOPEL" marca quem compra
# suprimentos / não medicamentos / logística (quem decide bobina, etiqueta e embalagem).
# Uso: powershell -File decisores_aba_rede.ps1 -Copia <MAPA copia.xlsm> -Lista <rede.tsv> -Aba "DROGAL" -Rede "REDE DROGAL" -Data "08/12/2026"
param([string]$Copia, [string]$Lista, [string]$Aba, [string]$Rede, [string]$Data, [string]$Tipo = '', [switch]$Substituir)
$ErrorActionPreference = 'Stop'
$linhas = @(Get-Content -LiteralPath $Lista -Encoding UTF8 | Where-Object { $_ -ne '' } | Select-Object -Skip 1)
$nLin = $linhas.Count
$temConf = ($linhas[0].Split("`t").Count -ge 7)
$nCol = if ($temConf) { 8 } else { 7 }
$cTipo = 0
if ($Tipo -ne '') { $nCol++; $cTipo = $nCol }
$rotulo = @{ 'diretoria' = 'DIRETORIA'; 'gerencia' = 'GERÊNCIA'; 'coordenacao' = 'COORDENAÇÃO'; 'compradores' = 'COMPRADORES' }
$cor = @{ 'diretoria' = 0xC6E0B4; 'gerencia' = 0xBDD7EE; 'coordenacao' = 0xFFE699; 'compradores' = 0xE2E2E2 }  # BGR
# 14/12: + manutenção, facilities, almoxarifado, centro de distribuição e transporte (compram ou usam etiqueta, bobina e embalagem)
$foco = 'suprimentos|não medicamento|nao medicamento|logística|logistica|despesas|indiretas|supply|central de compras|procurement|manutenção|manutencao|facilities|almoxarifado|centro de distribuição|transporte'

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
    # 09/12: depois de o usuário salvar o arquivo, "AutoFilterMode = false" passou a dar erro; o AutoFilter() liga/desliga
    if ($ws.AutoFilterMode) { try { $ws.AutoFilterMode = $false } catch { [void]$ws.AutoFilter.Range.AutoFilter() } }
    $ws.Hyperlinks.Delete(); $ws.Cells.Clear()
    $xl.ActiveWindow.FreezePanes = $false
  } else {
    $ws = $wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count))
    $ws.Name = $Aba
  }

  $ws.Range('A1').Value2 = "$Rede - COMPRADORES E DECISORES (pesquisa de $Data)"
  $ws.Range('A2').Value2 = 'Fonte: busca pública de perfis do LinkedIn e base de pessoas por empresa (Firecrawl). O cargo foi lido no resumo do perfil ou na base: confirmar no LinkedIn antes da abordagem. Clique no link para abrir o perfil.'
  $ws.Range('A3').Value2 = 'FOCO AUTOPEL = compra suprimentos, não medicamentos ou cuida da logística (quem decide bobinas, etiquetas e embalagens). JÁ NA DECISORES = a pessoa já está na aba DECISORES 07.12.2026.'
  $cab = @('NÍVEL', 'NOME', 'CARGO', 'LINKEDIN', 'FOCO AUTOPEL', 'JÁ NA DECISORES', 'FONTE', 'CONFERÊNCIA DA EMPRESA ATUAL')
  if ($temConf) { $ws.Range('A4').Value2 = "CONFERÊNCIA = em $Data, a empresa atual de cada pessoa foi conferida no resumo do perfil (Firecrawl), no buscador ou na base de pessoas por empresa. NÃO CONFIRMADO = não achamos prova de que a pessoa segue na rede." }
  if ($cTipo) { $cab = @($cab[0..($cTipo - 2)]) + @('TIPO DA REDE') }
  for ($c = 0; $c -lt $nCol; $c++) { $ws.Cells.Item(5, $c + 1).Value2 = $cab[$c] }

  $arr = New-Object 'object[,]' $nLin, $nCol
  for ($i = 0; $i -lt $nLin; $i++) {
    $p = $linhas[$i].Split("`t")
    $link = if ($p[3] -like 'http*') { $p[3] } else { 'perfil não localizado' }
    $arr[$i, 0] = $rotulo[$p[0]]
    $arr[$i, 1] = $p[1]
    $arr[$i, 2] = $p[2]
    $arr[$i, 3] = $link
    $arr[$i, 4] = if ($p[2] -match $foco) { 'SIM' } else { '' }
    $arr[$i, 5] = if ($p[5] -eq 'sim') { 'SIM' } else { '' }
    $arr[$i, 6] = $p[4]
    if ($temConf) { $arr[$i, 7] = $p[6] }
    if ($cTipo) { $arr[$i, ($cTipo - 1)] = $Tipo }
  }
  $dados = $ws.Range($ws.Cells.Item(6, 1), $ws.Cells.Item(5 + $nLin, $nCol))
  $dados.Value = $arr

  $nLinks = 0
  for ($i = 0; $i -lt $nLin; $i++) {
    $cel = $ws.Cells.Item(6 + $i, 4)
    $u = [string]$cel.Value2
    if ($u -like 'http*') { [void]$ws.Hyperlinks.Add($cel, $u, [Type]::Missing, 'Abrir o perfil no LinkedIn', $u); $nLinks++ }
  }

  $ws.Cells.Font.Name = 'Calibri'; $ws.Cells.Font.Size = 10
  $ws.Range('A1').Font.Size = 14; $ws.Range('A1').Font.Bold = $true
  $ws.Range('A2:A4').Font.Color = 0x595959
  $cabR = $ws.Range($ws.Cells.Item(5, 1), $ws.Cells.Item(5, $nCol))
  $cabR.Interior.Color = 0x7F3F1F; $cabR.Font.Color = 0xFFFFFF; $cabR.Font.Bold = $true
  $cabR.HorizontalAlignment = -4108; $cabR.VerticalAlignment = -4108; $cabR.WrapText = $true
  for ($i = 0; $i -lt $nLin; $i++) {
    $niv = $linhas[$i].Split("`t")[0]
    $ws.Cells.Item(6 + $i, 1).Interior.Color = $cor[$niv]
    $ws.Cells.Item(6 + $i, 1).Font.Bold = $true
  }
  $tudo = $ws.Range($ws.Cells.Item(5, 1), $ws.Cells.Item(5 + $nLin, $nCol))
  $tudo.Borders.LineStyle = 1; $tudo.Borders.Color = 0xBFBFBF
  for ($i = 1; $i -lt $nLin; $i++) {
    if ($linhas[$i].Split("`t")[0] -ne $linhas[$i - 1].Split("`t")[0]) {
      $b = $ws.Range($ws.Cells.Item(6 + $i, 1), $ws.Cells.Item(6 + $i, $nCol)).Borders.Item(8)
      $b.Weight = -4138; $b.Color = 0x595959
    }
  }
  $dados.VerticalAlignment = -4160; $dados.WrapText = $true
  $ws.Range($ws.Cells.Item(6, 5), $ws.Cells.Item(5 + $nLin, 6)).HorizontalAlignment = -4108
  for ($i = 0; $i -lt $nLin; $i++) { if ($arr[$i, 4] -eq 'SIM') { $ws.Cells.Item(6 + $i, 5).Interior.Color = 0x99E6FF; $ws.Cells.Item(6 + $i, 5).Font.Bold = $true } }
  $lk = $ws.Range($ws.Cells.Item(6, 4), $ws.Cells.Item(5 + $nLin, 4))
  $lk.Font.Name = 'Calibri'; $lk.Font.Size = 9; $lk.Font.Color = 0xC1660E; $lk.Font.Underline = 2; $lk.WrapText = $false
  if ($temConf) {
    for ($i = 0; $i -lt $nLin; $i++) {
      if ([string]$arr[$i, 7] -like 'NÃO*') { $ws.Cells.Item(6 + $i, 8).Interior.Color = 0xCCC7FF; $ws.Cells.Item(6 + $i, 8).Font.Color = 0x06009C }
      elseif ([string]$arr[$i, 7] -ne '') { $ws.Cells.Item(6 + $i, 8).Interior.Color = 0xCEEFC6; $ws.Cells.Item(6 + $i, 8).Font.Color = 0x006100 }
    }
  }
  $larg = @(14, 28, 44, 58, 10, 12, 34, 44)
  if ($cTipo) { $larg = @($larg[0..($cTipo - 2)]) + @(40) }
  for ($c = 0; $c -lt $nCol; $c++) { $ws.Columns.Item($c + 1).ColumnWidth = $larg[$c] }
  if ($cTipo) { $ct = $ws.Range($ws.Cells.Item(6, $cTipo), $ws.Cells.Item(5 + $nLin, $cTipo)); $ct.Interior.Color = 0xF2F2F2; $ct.Font.Bold = $true }
  [void]$ws.Range($ws.Cells.Item(5, 1), $ws.Cells.Item(5 + $nLin, $nCol)).AutoFilter()
  $ws.Activate()
  $xl.ActiveWindow.SplitRow = 0; $xl.ActiveWindow.SplitColumn = 0
  $ws.Range('C6').Select(); $xl.ActiveWindow.FreezePanes = $true
  $ws.Range('A1').Select()
  $wb.Worksheets.Item($ativa).Activate()
  $wb.Save()
  "aba '$Aba' gravada: $nLin linhas, $nLinks links; abas no arquivo: $($wb.Worksheets.Count)"
  $wb.Close($false)
} finally {
  $xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
}
