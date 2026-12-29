<#
 CREA_TB99_ESPLORA.ps1 - mette in TB99 la finestra MSY_TB99_T11FRM_M02_ESPLORA (pulsante Esplora l'albero): albero di cartelle e
 file con l'avanzamento. Crea la tabella di lavoro Msys_TB99_Tbl23_ESPLORA e ricarica da OBJECT\MODULES i moduli G01, G02 e G03.
 Uso:  .\CREA_TB99_ESPLORA.ps1 [-File <copia di TB99>]
 Senza -File lavora su TB99 vero (chiuso): copia di sicurezza in MDB\BACKUP_CLAUDE_<data>_ESPLORA e testi in OBJECT.
#>
param([string]$File = '')
$ErrorActionPreference = 'Stop'
$Tb99 = (Resolve-Path (Join-Path $PSScriptRoot '..\..')).Path; $vero = -not $File
if ($vero) { $File = Join-Path $Tb99 'MDB\MSys_TB99_LINK.mdb' }
if (Test-Path -LiteralPath ($File -replace '\.mdb$', '.ldb')) { 'ERRORE: TB99 e'' aperto, chiuderlo e rilanciare'; exit 2 }
if ($vero) { $bk = Join-Path $Tb99 ('MDB\BACKUP_CLAUDE_{0:yyyy_MM_dd_HHmmss}_ESPLORA' -f (Get-Date)); New-Item -ItemType Directory $bk | Out-Null; Copy-Item -LiteralPath $File $bk; "copia di sicurezza: $bk" }
$FORM = 'MSY_TB99_T11FRM_M02_ESPLORA'; $TAB = 'Msys_TB99_Tbl23_ESPLORA'
$MODULI = 'MSY_TB99_T11MDL_G01_ALBERO', 'MSY_TB99_T11MDL_G02_FORM_ALBERO', 'MSY_TB99_T11MDL_G03_ESPLORA'
$BLU = 8210719; $CHIARO = 15921906; $BIANCO = 16777215; $VERDE = 5287936
function cm($x) { [int]($x * 567) }
$acc = New-Object -ComObject Access.Application; $passo = 'apertura'; $esito = 0
try {
  $acc.Visible = $true; $acc.AutomationSecurity = 3; $acc.OpenCurrentDatabase($File)   # 3 = codice spento
  foreach ($o in @($acc.CurrentProject.AllForms | Where-Object IsLoaded | ForEach-Object Name)) { $acc.DoCmd.Close(2, $o, 2) }
  $db = $acc.CurrentDb()
  $passo = 'tabella'
  if (@($db.TableDefs | ForEach-Object Name) -notcontains $TAB) {
    $db.Execute("CREATE TABLE $TAB (ID_ESP LONG CONSTRAINT PK_ESP PRIMARY KEY, PADRE_n LONG, LIVELLO_n INTEGER, TIPO_s TEXT(1), NOME_s TEXT(255), PERCORSO_m MEMO, APERTA_b YESNO, VISTA_b YESNO, CONDB_b YESNO, STATO_s TEXT(30), ESITO_s TEXT(255))", 128)
    $db.TableDefs.Refresh()
  }
  $passo = 'moduli'
  foreach ($m in $MODULI) {
    if (@($acc.CurrentProject.AllModules | ForEach-Object Name) -contains $m) { $acc.DoCmd.DeleteObject(5, $m) }
    $acc.LoadFromText(5, $m, (Join-Path $Tb99 "OBJECT\MODULES\$m.bas"))
  }
  $passo = 'maschera'
  if (@($acc.CurrentProject.AllForms | ForEach-Object Name) -contains $FORM) { $acc.DoCmd.DeleteObject(2, $FORM) }
  $f = $acc.CreateForm(); $n = $f.Name
  $f.Caption = "TB99 - Esplora l'albero"; $f.DefaultView = 0; $f.Width = cm 27; $f.AutoCenter = $true; $f.AutoResize = $true
  $f.RecordSelectors = $false; $f.NavigationButtons = $false; $f.DividingLines = $false; $f.ScrollBars = 0
  $f.PopUp = $true; $f.Modal = $true; $f.MinMaxButtons = 0; $f.CloseButton = $false
  $acc.DoCmd.RunCommand(36)                      # intestazione e pie' di pagina
  $f.Section(1).BackColor = $BLU; $f.Section(1).Height = cm 1.1; $f.Section(2).Height = 0
  $f.Section(0).BackColor = $CHIARO; $f.Section(0).Height = cm 15.2
  function Ctl($tipo, $sez, $nome, $x, $y, $l, $a) { $c = $acc.CreateControl($n, $tipo, $sez, '', '', (cm $x), (cm $y), (cm $l), (cm $a)); $c.Name = $nome; , $c }
  function Scritta($sez, $nome, [string]$t, $x, $y, $l, $a, $dim) { $c = Ctl 100 $sez $nome $x $y $l $a; $c.Caption = $t; $c.FontSize = $dim; , $c }
  function Pulsante([string]$nome, [string]$t, $azione, $x, $l) { $c = Ctl 104 1 $nome $x 0.2 $l 0.7; $c.Caption = $t; $c.OnClick = $azione; $c.FontSize = 9; , $c }
  $c = Scritta 1 'lblTitolo' "ESPLORA L'ALBERO DEL PROGETTO" 0.3 0.2 13 0.7 14; $c.FontBold = $true; $c.ForeColor = $BIANCO
  [void](Pulsante 'cmdDiNuovo' 'Esplora di nuovo' '=NAVESP_Avvia()' 16.4 3.6)
  [void](Pulsante 'cmdInterrompi' 'Interrompi' '=NAVESP_Interrompi()' 20.2 3)
  [void](Pulsante 'cmdChiudi' 'Chiudi' '=NAVESP_Chiudi()' 23.4 3)
  $c = Scritta 0 'lblRadice' 'Cartella:' 0.3 0.25 1.8 0.55 10; $c.FontBold = $true
  $c = Ctl 109 0 'txtRadice' 2.2 0.2 19 0.6; $c.Locked = $true; $c.TabStop = $false; $c.BorderStyle = 0; $c.BackStyle = 0; $c.FontSize = 10
  $c = Ctl 106 0 'chkSoloDb' 21.8 0.3 0.5 0.45; $c.DefaultValue = 'False'; $c.AfterUpdate = '=NAVESP_SoloDb()'
  [void](Scritta 0 'lblSoloDb' 'Solo i database' 22.4 0.25 4 0.55 10)
  $c = Scritta 0 'lblPasso' ' ' 0.3 0.95 24 0.6 11; $c.FontBold = $true; $c.ForeColor = $BLU
  $c = Ctl 101 0 'boxFondo' 0.3 1.6 24.6 0.55; $c.BackStyle = 1; $c.BackColor = $BIANCO; $c.SpecialEffect = 0
  $c = Ctl 101 0 'boxBarra' 0.3 1.6 0 0.55; $c.BackStyle = 1; $c.BackColor = $VERDE; $c.SpecialEffect = 0; $c.BorderStyle = 0; $c.Width = 0
  $c = Scritta 0 'lblPerc' '0%' 25.1 1.55 1.7 0.65 12; $c.FontBold = $true
  [void](Scritta 0 'lblCorrente' ' ' 0.3 2.25 26.4 0.5 9)
  [void](Scritta 0 'lblConta' ' ' 0.3 2.75 26.4 0.5 10)
  $c = Ctl 110 0 'lstAlbero' 0.3 3.35 26.4 9.7; $c.RowSourceType = 'Table/Query'
  $c.RowSource = "SELECT ID_ESP, Space(5*LIVELLO_n) & IIf(TIPO_s='C',IIf(APERTA_b,ChrW(9660),ChrW(9654)),IIf(TIPO_s='D',ChrW(9632),'  ')) & ' ' & NOME_s AS [Cartelle e file], STATO_s AS Stato, ESITO_s AS [Che cosa contiene] FROM $TAB WHERE VISTA_b=True ORDER BY ID_ESP;"
  $c.ColumnCount = 4; $c.ColumnHeads = $true; $c.BoundColumn = 1; $c.ColumnWidths = "0;$(cm 13.2);$(cm 3);$(cm 9.4)"; $c.FontSize = 9; $c.OnDblClick = '=NAVESP_ApriCartella()'
  $c = Ctl 109 0 'txtEsito' 0.3 13.2 26.4 1.8; $c.Locked = $true; $c.ScrollBars = 2; $c.FontSize = 10
  $f.OnLoad = '=NAVESP_Carica()'; $f.OnTimer = '=NAVESP_Avvia()'; $f.OnUnload = '=NAVESP_Scarica()'
  $c = $null; $f = $null; $acc.DoCmd.Close(2, $n, 1); $acc.DoCmd.Rename($FORM, 2, $n)
  $passo = 'descrizioni'
  function Descrivi($cont, $nome, $v) { $d = $db.Containers.Item($cont).Documents.Item($nome); try { $d.Properties.Item('Description').Value = $v } catch { $d.Properties.Append($d.CreateProperty('Description', 10, $v)) } }
  $db.Containers.Refresh()
  Descrivi 'Forms' $FORM 'Esplora l''albero: cartelle e file del progetto, avanzamento della lettura e stato di ogni database.'
  Descrivi 'Modules' $MODULI[0] 'Motore del navigatore: lettura dell''albero, proprietari, clienti, sistemazione, catalogo, ripristino.'
  Descrivi 'Modules' $MODULI[1] 'Comandi della maschera MSY_TB99_T11FRM_M01_ALBERO.'
  Descrivi 'Modules' $MODULI[2] 'Finestra Esplora l''albero: comandi e avanzamento.'
  Descrivi 'Tables' $TAB 'Tabella di lavoro della finestra Esplora: cartelle e file dell''ultima lettura.'
  $passo = 'compilazione'; $acc.DoCmd.RunCommand(126)
  if (-not $acc.IsCompiled) { throw 'il codice non compila' }
  if ($vero) { $passo = 'testi'; $acc.SaveAsText(2, $FORM, (Join-Path $Tb99 "OBJECT\FORMS\$FORM.txt")) }
  'OK  finestra creata, codice compilato'
} catch { "ERRORE  passo $passo - $($_.Exception.Message)"; $esito = 2 }
finally { $db = $null; $c = $null; $f = $null; try { $acc.CloseCurrentDatabase() } catch {}; try { $acc.Quit(2) } catch {}; [void][Runtime.InteropServices.Marshal]::ReleaseComObject($acc); $acc = $null; [GC]::Collect(); [GC]::WaitForPendingFinalizers() }
exit $esito
