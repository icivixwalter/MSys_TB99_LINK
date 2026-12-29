<#
 CREA_TB99_HELP.ps1 - mette in TB99 il punto ? che spiega il campo scelto e le linguette colorate e numerate.
 Carica TB99_HELP.txt in Msys_TB99_Tbl24_HELP, crea la finestra MSY_TB99_T11FRM_M03_HELP, ricarica i moduli G02, G03 e G04,
 collega le colonne delle griglie S01-S12 e cambia le linguette di M01 (navigatore) e di FrmM02 (finestra di TB99).
 Si può rilanciare: se è già tutto installato aggiorna testi, moduli e finestra.
 Uso:  .\CREA_TB99_HELP.ps1 [-File <copia di TB99>] [-SoloTesti]
 Senza -File lavora su TB99 vero (chiuso): copia di sicurezza in MDB\BACKUP_CLAUDE_<data>_HELP e testi in OBJECT.
#>
param([string]$File = '', [switch]$SoloTesti)
$ErrorActionPreference = 'Stop'
$Tb99 = (Resolve-Path (Join-Path $PSScriptRoot '..\..')).Path; $vero = -not $File
if ($vero) { $File = Join-Path $Tb99 'MDB\MSys_TB99_LINK.mdb' }
if (Test-Path -LiteralPath ($File -replace '\.mdb$', '.ldb')) { 'ERRORE: TB99 e'' aperto, chiuderlo e rilanciare'; exit 2 }
$FORM = 'MSY_TB99_T11FRM_M03_HELP'; $TAB = 'Msys_TB99_Tbl24_HELP'; $NAV = 'MSY_TB99_T11FRM_M01_ALBERO'; $GE = 'Msys_TB99_LINK_FrmM02_GE_LINK'
$MODULI = 'MSY_TB99_T11MDL_G02_FORM_ALBERO', 'MSY_TB99_T11MDL_G03_ESPLORA', 'MSY_TB99_T11MDL_G04_HELP'
$GRIGLIE = [ordered]@{ S01_DATABASE = 'subDatabase'; S02_PROPRIETARI = 'subProprietari'; S03_CLIENTI_TABELLA = 'subClientiTab'; S04_OGGETTI_TABELLA = 'subOggettiTab'; S05_LINK = 'subLink'; S06_OGGETTI = 'subOggetti'
  S07_STORICO = 'subStorico'; S08_MICROPROGETTI = 'subMicro'; S09_TABELLE_FISICHE = 'subMicroTab'; S10_SERVIZI = 'subMicroSer'; S11_CLIENTI_COD = 'subMicroCli'; S12_SERVIZI_CLIENTE = 'subMicroCliSer' }
$PAGINE = 'Albero', 'Microprogetti', 'Proprietari', 'Clienti', 'Oggetti di servizio', 'Storico', 'Guida'
$BLU = 8210719; $AZZURRO = 15652797; $CHIARO = 15921906; $BIANCO = 16777215; $GIALLO = 14745599; $NERO = 2105376
function cm($x) { [int]($x * 567) }

# ---- testi: si leggono e si controllano prima di aprire Access
$voci = @(); $v = $null
foreach ($r in [IO.File]::ReadAllLines((Join-Path $PSScriptRoot 'TB99_HELP.txt'), [Text.Encoding]::UTF8)) {
  if ($r.StartsWith('@@')) { $p = @($r.Substring(2).Split('|') | ForEach-Object { $_.Trim() }); if ($p.Count -ne 4) { "ERRORE: riga sbagliata in TB99_HELP.txt: $r"; exit 2 }
    $v = @{ g = $p[0].Split(','); c = $p[1]; v = $p[2]; t = $p[3]; testo = @(); riga = @(); inRiga = $false }; $voci += $v }
  elseif ($null -eq $v) { continue } elseif ($r -eq '@RIGA') { $v.inRiga = $true } elseif ($v.inRiga) { $v.riga += $r } else { $v.testo += $r }
}
if ($vero) { $bk = Join-Path $Tb99 ('MDB\BACKUP_CLAUDE_{0:yyyy_MM_dd_HHmmss}_HELP' -f (Get-Date)); New-Item -ItemType Directory $bk | Out-Null; Copy-Item -LiteralPath $File $bk; "copia di sicurezza: $bk" }

$acc = New-Object -ComObject Access.Application; $passo = 'apertura'; $esito = 0
try {
  $acc.Visible = $true; $acc.AutomationSecurity = 3; $acc.OpenCurrentDatabase($File)   # 3 = codice spento
  foreach ($o in @($acc.CurrentProject.AllForms | Where-Object IsLoaded | ForEach-Object Name)) { $acc.DoCmd.Close(2, $o, 2) }
  $db = $acc.CurrentDb()
  $passo = 'testi'
  if (@($db.TableDefs | ForEach-Object Name) -notcontains $TAB) {
    $db.Execute("CREATE TABLE $TAB (ID_HELP LONG CONSTRAINT PK_HELP PRIMARY KEY, GRIGLIA_s TEXT(30), CAMPO_s TEXT(50), VALORE_s TEXT(50), TITOLO_s TEXT(100), TESTO_m MEMO, RIGA_m MEMO)", 128); $db.TableDefs.Refresh()
  }
  $db.Execute("DELETE FROM $TAB", 128); $rs = $db.OpenRecordset($TAB, 2); $n = 0
  foreach ($g in @('subDatabase', 'subMicro', 'subMicroTab', 'subMicroSer', 'subMicroCli', 'subMicroCliSer', 'subProprietari', 'subClientiTab', 'subOggettiTab', 'subLink', 'subOggetti', 'subStorico', 'lstGuida')) {
    # stesso ordine per tutti: la griglia, poi ogni campo seguito dai suoi valori
    $mie = @($voci | Where-Object { $_.g -contains $g }); $campi = @($mie | ForEach-Object { $_.c } | Select-Object -Unique)
    foreach ($c in $campi) { foreach ($x in @($mie | Where-Object { $_.c -eq $c -and -not $_.v }) + @($mie | Where-Object { $_.c -eq $c -and $_.v })) {
      $n++; $rs.AddNew(); $rs.Fields.Item('ID_HELP').Value = [int]$n; $rs.Fields.Item('GRIGLIA_s').Value = [string]$g; $rs.Fields.Item('TITOLO_s').Value = [string]$x.t
      if ($x.c) { $rs.Fields.Item('CAMPO_s').Value = [string]$x.c }; if ($x.v) { $rs.Fields.Item('VALORE_s').Value = [string]$x.v }
      $rs.Fields.Item('TESTO_m').Value = [string]($x.testo -join "`r`n").Trim(); $t = ($x.riga -join "`r`n").Trim(); if ($t) { $rs.Fields.Item('RIGA_m').Value = [string]$t }
      $rs.Update() } }
  }
  $rs.Close(); $rs = $null
  $db.Execute("UPDATE Msys_TB99_Tbl16_FUNZIONI SET FUNZIONE_s='7. Guida' WHERE FUNZIONE_s='Guida'", 128)
  $db.Execute('DELETE FROM Msys_TB99_Tbl17_GUIDA WHERE ID_GUIDA=107', 128)
  $t = ($voci | Where-Object { $_.g -contains 'lstGuida' } | Select-Object -First 1).testo -join "`r`n"
  $rs = $db.OpenRecordset('Msys_TB99_Tbl17_GUIDA', 2); $rs.AddNew(); $rs.Fields.Item('ID_GUIDA').Value = 107; $rs.Fields.Item('ARGOMENTO_s').Value = 'Il punto ?: spiega il campo'; $rs.Fields.Item('TESTO_m').Value = $t.Trim(); $rs.Update(); $rs.Close(); $rs = $null
  "testi caricati: $n"
  if (-not $SoloTesti) {
    $passo = 'moduli'
    foreach ($m in $MODULI) {
      if (@($acc.CurrentProject.AllModules | ForEach-Object Name) -contains $m) { $acc.DoCmd.DeleteObject(5, $m) }
      $acc.LoadFromText(5, $m, (Join-Path $Tb99 "OBJECT\MODULES\$m.bas"))
    }
    function Ctl($f, $tipo, $sez, $nome, $x, $y, $l, $a) { $c = $acc.CreateControl($f, $tipo, $sez, '', '', $x, $y, $l, $a); $c.Name = $nome; , $c }
    function Togli($f, $m, $filtro) { foreach ($k in @($m.Controls | ForEach-Object Name | Where-Object { $_ -match $filtro })) { $acc.DeleteControl($f, $k) } }
    # etichetta che fa da linguetta: carattere 14 grassetto, blu scuro quella attiva
    function Linguetta($f, $sez, $nome, [string]$testo, $azione, $x, $y, $l, $a, $attiva) {
      $c = Ctl $f 100 $sez $nome $x $y $l $a; $c.Caption = $testo; $c.FontName = 'Calibri'; $c.FontSize = 14; $c.FontBold = $true; $c.TextAlign = 2; $c.TopMargin = 30; $c.BackStyle = 1; $c.BorderStyle = 1; $c.BorderColor = $BLU; $c.OnClick = $azione
      if ($attiva) { $c.BackColor = $BLU; $c.ForeColor = $BIANCO } else { $c.BackColor = $AZZURRO; $c.ForeColor = $BLU }
    }
    function Cambia($m, $prima, $dopo) { for ($i = 1; $i -le $m.CountOfLines; $i++) { $r = $m.Lines($i, 1); if ($r.Contains($prima)) { $m.ReplaceLine($i, $r.Replace($prima, $dopo)); return } }; if (-not $m.Lines(1, $m.CountOfLines).Contains($dopo)) { throw "riga non trovata: $prima" } }

    $passo = 'finestra di aiuto'
    if (@($acc.CurrentProject.AllForms | ForEach-Object Name) -contains $FORM) { $acc.DoCmd.DeleteObject(2, $FORM) }
    $f = $acc.CreateForm(); $n = $f.Name
    $f.Caption = 'TB99 - Spiega il campo'; $f.DefaultView = 0; $f.Width = cm 27; $f.AutoCenter = $true; $f.AutoResize = $true; $f.RecordSelectors = $false; $f.NavigationButtons = $false; $f.DividingLines = $false; $f.ScrollBars = 0
    $f.PopUp = $true; $f.Modal = $false; $f.MinMaxButtons = 0; $acc.DoCmd.RunCommand(36)
    $f.Section(1).BackColor = $BLU; $f.Section(1).Height = cm 1.3; $f.Section(2).Height = 0; $f.Section(0).BackColor = $CHIARO; $f.Section(0).Height = cm 14.7
    $c = Ctl $n 100 1 'lblCampo' (cm 0.3) (cm 0.25) (cm 22.5) (cm 0.85); $c.Caption = ' '; $c.FontSize = 16; $c.FontBold = $true; $c.ForeColor = $BIANCO
    $c = Ctl $n 104 1 'cmdChiudi' (cm 23.6) (cm 0.25) (cm 3) (cm 0.8); $c.Caption = 'Chiudi'; $c.FontSize = 11; $c.Cancel = $true; $c.OnClick = '=NAVHLP_Chiudi()'
    $c = Ctl $n 100 0 'lblGriglia' (cm 0.3) (cm 0.25) (cm 7.8) (cm 0.55); $c.Caption = 'Pagina e griglia'; $c.FontSize = 11; $c.FontBold = $true; $c.ForeColor = $BLU
    $c = Ctl $n 111 0 'cboGriglia' (cm 0.3) (cm 0.85) (cm 8.6) (cm 0.65); $c.RowSourceType = 'Table/Query'; $c.RowSource = "SELECT GRIGLIA_s, TITOLO_s FROM $TAB WHERE CAMPO_s Is Null ORDER BY TITOLO_s, ID_HELP;"
    $c.ColumnCount = 2; $c.BoundColumn = 1; $c.ColumnWidths = "0;$(cm 11)"; $c.ListWidth = cm 11; $c.ListRows = 13; $c.LimitToList = $true; $c.FontSize = 10; $c.AfterUpdate = '=NAVHLP_Griglia()'
    $c = Ctl $n 100 0 'lblVoci' (cm 0.3) (cm 1.7) (cm 8.6) (cm 0.55); $c.Caption = 'Campi e codici'; $c.FontSize = 11; $c.FontBold = $true; $c.ForeColor = $BLU
    $c = Ctl $n 110 0 'lstVoci' (cm 0.3) (cm 2.3) (cm 8.6) (cm 12.1); $c.RowSourceType = 'Table/Query'
    $c.RowSource = "SELECT ID_HELP, IIf(CAMPO_s Is Null,'Che cos''è questa griglia',IIf(VALORE_s Is Null,TITOLO_s,'        ' & VALORE_s)) AS V FROM $TAB WHERE GRIGLIA_s=Forms!$FORM!cboGriglia ORDER BY ID_HELP;"
    $c.ColumnCount = 2; $c.BoundColumn = 1; $c.ColumnWidths = "0;$(cm 8)"; $c.FontSize = 11; $c.AfterUpdate = '=NAVHLP_Mostra()'
    $c = Ctl $n 109 0 'txtTesto' (cm 9.2) (cm 0.25) (cm 17.4) (cm 9.8); $c.Locked = $true; $c.ScrollBars = 2; $c.FontSize = 12; $c.ForeColor = $NERO; $c.EnterKeyBehavior = $true
    $c = Ctl $n 100 0 'lblRiga' (cm 9.2) (cm 10.25) (cm 17.4) (cm 0.55); $c.Caption = 'NELLA RIGA CHE HAI SCELTO'; $c.FontSize = 11; $c.FontBold = $true; $c.ForeColor = $BLU
    $c = Ctl $n 109 0 'txtRiga' (cm 9.2) (cm 10.85) (cm 17.4) (cm 3.55); $c.Locked = $true; $c.ScrollBars = 2; $c.FontSize = 11; $c.ForeColor = $NERO; $c.BackColor = $GIALLO; $c.EnterKeyBehavior = $true
    $c = $null; $f = $null; $acc.DoCmd.Close(2, $n, 1); $acc.DoCmd.Rename($FORM, 2, $n)

    foreach ($g in $GRIGLIE.Keys) {
      $passo = "colonne di $g"; $n = "MSY_TB99_T11FRM_$g"; $acc.DoCmd.OpenForm($n, 1, '', '', 1, 1); $f = $acc.Forms.Item($n); $k = 0
      foreach ($c in $f.Controls) { if ($c.ControlType -in 106, 109) {
        if (-not @($voci | Where-Object { $_.g -contains $GRIGLIE[$g] -and $_.c -eq $c.Name })) { throw "manca la spiegazione di $($GRIGLIE[$g]).$($c.Name) in TB99_HELP.txt" }
        $a = "`"$($GRIGLIE[$g])`",`"$($c.Name)`""; $c.OnGotFocus = "=NAVHLP_Campo($a)"; $c.OnDblClick = "=NAVHLP_Cella($a)"; $k++ } }
      $c = $null; $f = $null; $acc.DoCmd.Close(2, $n, 1)
    }

    $passo = 'linguette del navigatore'
    $acc.DoCmd.OpenForm($NAV, 1, '', '', 1, 1); $f = $acc.Forms.Item($NAV); Togli $NAV $f '^(linPagina\d|cmdSpiega)$'
    # spostando il riquadro Access sposta anche ciò che contiene: ogni controllo torna dov'era
    $t = $f.Controls.Item('tabAlbero'); if ($t.Style -ne 2 -or [math]::Abs($t.Top - 940) -gt 20 -or [math]::Abs($t.Height - 6664) -gt 20) {   # gia' a posto: non si tocca, ogni spostamento arrotonda
    $alto = @{}; for ($i = 0; $i -lt 7; $i++) { foreach ($c in $t.Pages.Item($i).Controls) { $alto[$c.Name] = $c.Top } }
    $t.Style = 2; $t.Top = 940; $t.Height = 6664; foreach ($k in $alto.Keys) { $f.Controls.Item($k).Top = $alto[$k] }
    $t.Top = 940; $t.Height = 6664; foreach ($k in $alto.Keys) { $o = $f.Controls.Item($k).Top; if ([math]::Abs($o - $alto[$k]) -gt 20) { throw "posizione cambiata: $k da $($alto[$k]) a $o" } }   # 20 twip = arrotondamento al pixel
    }
    $x = 3600; $larg = 1700, 2350, 2050, 1650, 2950, 1750, 1650; $larg = $larg | ForEach-Object { $_ + 157 }
    for ($i = 0; $i -lt 7; $i++) { $f.Controls.Item('tabAlbero').Pages.Item($i).Caption = "$($i+1) $($PAGINE[$i])"; Linguetta $NAV 0 "linPagina$i" "$($i+1) $($PAGINE[$i])" "=NAVFRM_Linguetta($i)" $x 520 $larg[$i] 400 ($i -eq 0); $x += $larg[$i] }
    foreach ($g in $GRIGLIE.Values) { $f.Controls.Item($g).OnEnter = "=NAVHLP_Entra(`"$g`")" }
    $c = $f.Controls.Item('txtRadice'); $c.Width = 4300; $c = $f.Controls.Item('txtEsito'); $c.Left = 9900; $c.Width = 6200; $c.Tag = ''
    $c = Ctl $NAV 104 0 'cmdSpiega' 16200 50 2600 430; $c.Caption = '?  Spiega il campo'; $c.FontSize = 11; $c.FontBold = $true; $c.OnClick = '=NAVHLP_Apri()'; $c.ControlTipText = 'Fai clic su una casella di una griglia, poi qui: spiega il campo, il valore e che cosa fare'
    $m = $f.Module; Cambia $m '.Height < 7040 + dy Then .Height = 7040 + dy' '.Height < 6664 + dy Then .Height = 6664 + dy'; Cambia $m 'tabAlbero.Height = 7040 + dy' 'tabAlbero.Height = 6664 + dy'
    $m = $null; $c = $null; $t = $null; $f = $null; $acc.DoCmd.Close(2, $NAV, 1)

    $passo = 'linguette di TB99'
    $acc.DoCmd.OpenForm($GE, 1, '', '', 1, 1); $f = $acc.Forms.Item($GE); Togli $GE $f '^linTB99\d$'
    $f.Section(1).Height = 910; $t = $f.Controls.Item('TabCtl_01'); $t.Style = 2; $t.Height = 8010; $f.Section(0).Height = 8070
    $x = 60; $i = 0
    foreach ($p in 'A  PROGETTO', 'B  COLLEGAMENTI', 'C  NAVIGA MICROPROGETTO') { $l = 2600, 3200, 4600; Linguetta $GE 1 "linTB99$i" $p "=NAVFRM_LinguettaTB99($i)" $x 490 $l[$i] 400 ($i -eq 0); $x += $l[$i]; $i++ }
    $m = $f.Module; Cambia $m 'TAB_H_MIN As Long = 8460' 'TAB_H_MIN As Long = 8010'
    if (-not $m.Lines(1, $m.CountOfLines).Contains('NAVFRM_ColoraTB99')) { Cambia $m '    AggiornaPagina 0' "    AggiornaPagina 0`r`n    NAVFRM_ColoraTB99"; Cambia $m '    AggiornaPagina Me!TabCtl_01.Value' "    AggiornaPagina Me!TabCtl_01.Value`r`n    NAVFRM_ColoraTB99" }
    Cambia $m "Case `"Pg_04`": Me!SottoForm_PROGETTO.Form!tabAlbero = 6      ' la guida del navigatore" "Case `"Pg_04`": NAVHLP_Apri      ' spiega il campo scelto (la guida e' la pagina 7)"
    $m = $null; $c = $null; $t = $null; $f = $null; $acc.DoCmd.Close(2, $GE, 1)
  }
  $passo = 'descrizioni'
  function Descrivi($cont, $nome, $v) { $d = $db.Containers.Item($cont).Documents.Item($nome); try { $d.Properties.Item('Description').Value = $v } catch { $d.Properties.Append($d.CreateProperty('Description', 10, $v)) } }
  $db.Containers.Refresh(); Descrivi 'Tables' $TAB 'Testi del punto ?: campi e codici delle griglie. Si scrivono in TB99_HELP.txt.'
  if (-not $SoloTesti) {
    Descrivi 'Forms' $FORM 'Punto ?: spiega il campo e il valore scelti nelle griglie del navigatore.'
    Descrivi 'Modules' $MODULI[0] 'Comandi della maschera MSY_TB99_T11FRM_M01_ALBERO.'
    Descrivi 'Modules' $MODULI[1] 'Punto ?: trova la spiegazione del campo scelto e la riempie con i valori della riga.'
  }
  $passo = 'compilazione'; $acc.DoCmd.RunCommand(126); if (-not $acc.IsCompiled) { throw 'il codice non compila' }
  if ($vero -and -not $SoloTesti) { $passo = 'esportazione'; foreach ($o in @($FORM, $NAV, $GE) + @($GRIGLIE.Keys | ForEach-Object { "MSY_TB99_T11FRM_$_" })) { $acc.SaveAsText(2, $o, (Join-Path $Tb99 "OBJECT\FORMS\$o.txt")) } }
  'OK  codice compilato'
} catch { "ERRORE  passo $passo - $($_.Exception.Message) (riga $($_.InvocationInfo.ScriptLineNumber))"; $esito = 2 }
finally { $db = $null; $rs = $null; $c = $null; $f = $null; $t = $null; $m = $null; try { $acc.CloseCurrentDatabase() } catch {}; try { $acc.Quit(2) } catch {}; [void][Runtime.InteropServices.Marshal]::ReleaseComObject($acc); $acc = $null; [GC]::Collect(); [GC]::WaitForPendingFinalizers() }
exit $esito
