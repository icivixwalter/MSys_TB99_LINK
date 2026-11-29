' =============================================================================
' FUNZIONE: EsportaDati_Backup
' SCOPO:
'   1 - Legge le tabelle LINK dal DB sorgente
'   2 - Crea tabelle FISICHE nel DB backup con TIMESTAMP nel nome
'   3 - Copia TUTTI i dati dai link sorgente alle tabelle fisiche del backup
'   4 - Formato nome tabella: YYYY_MM_DD_HHNN_NomeTabellaOriginale
' =============================================================================

' 01_INIZIO_FUNZIONE            =    Attiva error handling
' 02_DICHIARAZIONE_VARIABILI    =    Dim variabili
' 03_CONFIGURAZIONE_INIZIALE    =    Percorso, DB, timer
' 04_RECUPERO_TABELLE           =    Recupera tabelle LINK dalla query
' 05_PREPARAZIONE_CONTATORI     =    Setup progresso
' 06_INIZIO_CICLO_ESPORTAZIONE  =    Start loop DO WHILE
'    07_PREPARA_TABELLA         =    Legge nome tabella link
'    08_GENERA_TIMESTAMP         =    Crea suffisso con data/ora
'    09_CREA_NOME_TABELLA_BACKUP =    Unisce timestamp + nome originale
'    10_ELIMINA_VECCHIA_FISICA   =    DeleteObject su DB backup (opzionale)
'    11_CREA_TABELLA_FISICA      =    Crea struttura nel backup
'    12_COPIA_DATI               =    INSERT INTO...SELECT * FROM link
'    13_VERIFICA_RECORD          =    Conta record copiati
'    14_AGGIORNA_TOTALI          =    Accumula record e aggiorna progresso
'    15_PROSSIMA_TABELLA         =    MoveNext
' 16_FINE_CICLO_ESPORTAZIONE    =    End Loop
' 17_CALCOLO_STATISTICHE        =    Timer, formato messaggio
' 18_LOG_SU_DATABASE            =    CREATE/INSERT log
' 19_PULISCI_BARRA              =    SysCmd clear
' 20_MOSTRA_MESSAGGIO           =    MsgBox report
' 21_CLEANUP_NORMALE            =    Close recordset
' 22_USCITA_NORMALE             =    Exit Sub
' 23_GESTIONE_ERRORI            =    MsgBox errore
' 24_FINE_FUNZIONE              =    End Sub

'// EsportaDati_Backup                    *** inizio ***
'// ========================================================================================================== //
'//NOTE: crea tabelle

Public Sub EsportaDati_Backup()
    
    ' 01_INIZIO_FUNZIONE            =    Attiva error handling
    On Error GoTo lbl_GestioneErrori
    
    ' 02_DICHIARAZIONE_VARIABILI    =    Dim variabili
    Dim db As DAO.Database
    Dim dbBackup As DAO.Database
    Dim rs As DAO.Recordset
    Dim rsDati As DAO.Recordset
    Dim strBackupDB As String
    Dim strLinkTableName As String
    Dim strPhysicalTableName As String
    Dim strTimeStamp As String
    Dim strSQL As String
    Dim strCreateSQL As String
    Dim intCounter As Integer
    Dim intTotal As Integer
    Dim lngRecordsCopied As Long
    Dim lngTotalRecords As Long
    Dim dblStartTime As Double
    Dim dblEndTime As Double
    Dim strStatistics As String
    Dim fld As DAO.Field
    
    ' 03_CONFIGURAZIONE_INIZIALE    =    Percorso, DB, timer
    strBackupDB = "c:\CASA\LINGUAGGI\ACCESS\PROGETTI_MDB\MSYS_OGGETTI\MSYS\MDB\MSys_TB99_LINK\BACKUP\MSys_TB99_LINK_Backup.mdb"
    Set db = CurrentDb()
    dblStartTime = Timer
    
    ' 04_RECUPERO_TABELLE           =    Recupera tabelle LINK dalla query
    strSQL = "SELECT Name FROM Msys_TB99_LINK_Qry99_01_SELECT_BackUp"
    Set rs = db.OpenRecordset(strSQL, dbOpenSnapshot)
    
    If rs.EOF Then
        MsgBox "Nessuna tabella LINK trovata nella query!", vbExclamation, "Backup"
        GoTo lbl_CleanupNormale
    End If
    
    ' 05_PREPARAZIONE_CONTATORI     =    Setup progresso
    rs.MoveLast
    intTotal = rs.RecordCount
    rs.MoveFirst
    intCounter = 0
    lngTotalRecords = 0
    lngRecordsCopied = 0
    
    ' 06_GENERA_TIMESTAMP_GLOBALE   =    Timestamp unico per tutta l'esecuzione
    ' Formato: YYYY_MM_DD_HHNN (es: 2026_01_15_1430)
    strTimeStamp = Format(Now, "yyyy_mm_dd_hhnn")
    
    ' Apri (o crea) il database di backup
    On Error Resume Next
    Set dbBackup = OpenDatabase(strBackupDB)
    If Err.Number <> 0 Then
        Err.Clear
        Dim wrk As Workspace
        Set wrk = DBEngine.Workspaces(0)
        Set dbBackup = wrk.CreateDatabase(strBackupDB, dbLangGeneral)
    End If
    On Error GoTo lbl_GestioneErrori
    
    ' Inizializza il meter
    On Error Resume Next
    SysCmd acSysCmdRemoveMeter
    SysCmd acSysCmdInitMeter, "Creazione backup progressivi con timestamp...", intTotal
    On Error GoTo lbl_GestioneErrori
    
    ' 07_INIZIO_CICLO_ESPORTAZIONE  =    Start loop DO WHILE
    Do While Not rs.EOF
        
        ' 08_PREPARA_TABELLA         =    Legge nome tabella link
        strLinkTableName = rs!Name
        
        ' 09_CREA_NOME_TABELLA_BACKUP =    Unisce timestamp + nome originale
        ' Esempio: 2026_01_15_1430_MSys_DF01_COMANDI
        strPhysicalTableName = strTimeStamp & "_" & strLinkTableName
        
        intCounter = intCounter + 1
        SysCmd acSysCmdSetStatus, "Elaborazione (" & intCounter & "/" & intTotal & "): " & strLinkTableName & " ? " & strPhysicalTableName
        
        ' 10_ELIMINA_VECCHIA_FISICA  =    NON elimino le vecchie (backup progressivi)
        ' Commentato per preservare i backup precedenti
        ' On Error Resume Next
        ' dbBackup.TableDefs.Delete strPhysicalTableName
        ' On Error GoTo lbl_GestioneErrori
        
        ' 11_CREA_TABELLA_FISICA     =    Crea struttura nel backup
        ' Legge la struttura del link
        Set rsDati = db.OpenRecordset(strLinkTableName, dbOpenSnapshot)
        
        ' Costruisce SQL CREATE TABLE
        strCreateSQL = "CREATE TABLE [" & strPhysicalTableName & "] ("
        For Each fld In rsDati.Fields
            Select Case fld.Type
                Case dbText: strCreateSQL = strCreateSQL & "[" & fld.Name & "] TEXT(" & fld.size & "), "
                Case dbLong: strCreateSQL = strCreateSQL & "[" & fld.Name & "] LONG, "
                Case dbInteger: strCreateSQL = strCreateSQL & "[" & fld.Name & "] INTEGER, "
                Case dbCurrency: strCreateSQL = strCreateSQL & "[" & fld.Name & "] CURRENCY, "
                Case dbSingle: strCreateSQL = strCreateSQL & "[" & fld.Name & "] SINGLE, "
                Case dbDouble: strCreateSQL = strCreateSQL & "[" & fld.Name & "] DOUBLE, "
                Case dbDate: strCreateSQL = strCreateSQL & "[" & fld.Name & "] DATETIME, "
                Case dbBoolean: strCreateSQL = strCreateSQL & "[" & fld.Name & "] YESNO, "
                Case dbMemo: strCreateSQL = strCreateSQL & "[" & fld.Name & "] MEMO, "
                Case Else: strCreateSQL = strCreateSQL & "[" & fld.Name & "] TEXT(255), "
            End Select
        Next fld
        ' Rimuove ultima virgola e chiude parentesi
        strCreateSQL = Left(strCreateSQL, Len(strCreateSQL) - 2) & ")"
        
        ' Esegue CREATE TABLE nel database di backup
        dbBackup.Execute strCreateSQL
        
        ' 12_COPIA_DATI              =    INSERT INTO...SELECT * FROM link
        strSQL = "INSERT INTO [" & strPhysicalTableName & "] IN '" & strBackupDB & "' SELECT * FROM [" & strLinkTableName & "]"
        db.Execute strSQL
        
        ' 13_VERIFICA_RECORD         =    Conta record copiati
        Dim rsCount As DAO.Recordset
        Set rsCount = dbBackup.OpenRecordset("SELECT COUNT(*) AS Totale FROM [" & strPhysicalTableName & "]", dbOpenSnapshot)
        Dim lngCopied As Long
        lngCopied = rsCount!Totale
        rsCount.Close
        
        ' 14_AGGIORNA_TOTALI         =    Accumula record
        lngRecordsCopied = lngRecordsCopied + lngCopied
        lngTotalRecords = lngTotalRecords + lngCopied
        
        ' Aggiorna barra progresso
        On Error Resume Next
        SysCmd acSysCmdUpdateMeter, intCounter
        If Err.Number = 7952 Then
            Err.Clear
            SysCmd acSysCmdRemoveMeter
            SysCmd acSysCmdInitMeter, "Creazione backup progressivi...", intTotal
            SysCmd acSysCmdUpdateMeter, intCounter
        End If
        On Error GoTo lbl_GestioneErrori
        
        ' Chiudi recordset
        rsDati.Close
        
        ' 15_PROSSIMA_TABELLA        =    MoveNext
        rs.MoveNext
        
    Loop
    
    ' 16_FINE_CICLO_ESPORTAZIONE    =    End Loop
    
    ' 17_CALCOLO_STATISTICHE        =    Timer, formato messaggio
    dblEndTime = Timer
    Dim dblElapsedSeconds As Double
    dblElapsedSeconds = dblEndTime - dblStartTime
    
    strStatistics = "========== STATISTICHE BACKUP PROGRESSIVO ==========" & vbCrLf & vbCrLf & _
                    "Backup completato con successo!" & vbCrLf & vbCrLf & _
                    "TIMESTAMP BACKUP: " & strTimeStamp & vbCrLf & vbCrLf & _
                    "DATI GENERALI:" & vbCrLf & _
                    "   - Tabelle LINK elaborate: " & intTotal & vbCrLf & _
                    "   - Tabelle FISICHE create: " & intTotal & vbCrLf & _
                    "   - Record totali copiati: " & Format(lngTotalRecords, "#,##0") & vbCrLf & vbCrLf & _
                    "TEMPI:" & vbCrLf & _
                    "   - Tempo impiegato: " & Format(dblElapsedSeconds, "0.00") & " secondi" & vbCrLf & _
                    "   - Velocita media: " & Format(lngTotalRecords / dblElapsedSeconds, "0") & " record/sec" & vbCrLf & vbCrLf & _
                    "DESTINAZIONE:" & vbCrLf & _
                    "   - Database backup: " & strBackupDB & vbCrLf & _
                    "   - Formato tabelle: " & strTimeStamp & "_NomeTabellaOriginale" & vbCrLf & _
                    "   - Tipo tabelle: FISICHE (con dati)" & vbCrLf & vbCrLf & _
                    "OPERAZIONI:" & vbCrLf & _
                    "   1 - Letta struttura dei LINK sorgente" & vbCrLf & _
                    "   2 - Create tabelle FISICHE nel backup (con timestamp)" & vbCrLf & _
                    "   3 - Copiati tutti i dati" & vbCrLf & _
                    "   4 - Backup precedenti preservati" & vbCrLf & _
                    "   - Operazione riuscita: SI"
    
    ' 18_LOG_SU_DATABASE            =    CREATE/INSERT log
    Dim rsLog As DAO.Recordset
    Dim strLogTable As String
    strLogTable = "Backup_Log"
    
    On Error Resume Next
    Dim tdfLog As DAO.TableDef
    Dim blnLogExists As Boolean
    blnLogExists = False
    For Each tdfLog In dbBackup.TableDefs
        If tdfLog.Name = strLogTable Then
            blnLogExists = True
            Exit For
        End If
    Next tdfLog
    
    If Not blnLogExists Then
        dbBackup.Execute "CREATE TABLE " & strLogTable & " (" & _
                         "ID AUTOINCREMENT PRIMARY KEY, " & _
                         "TimeStamp TEXT(20), " & _
                         "DataOra DATETIME, " & _
                         "TabelleElaborate NUMBER, " & _
                         "RecordTotali NUMBER, " & _
                         "TempoImpiegato NUMBER, " & _
                         "DatabaseDestinazione TEXT(255))"
    End If
    
    Set rsLog = dbBackup.OpenRecordset(strLogTable, dbOpenDynaset)
    rsLog.AddNew
    rsLog!TimeStamp = strTimeStamp
    rsLog!dataOra = Now()
    rsLog!TabelleElaborate = intTotal
    rsLog!RecordTotali = lngTotalRecords
    rsLog!TempoImpiegato = dblElapsedSeconds
    rsLog!DatabaseDestinazione = strBackupDB
    rsLog.Update
    rsLog.Close
    On Error GoTo lbl_GestioneErrori
    
    ' 19_PULISCI_BARRA              =    SysCmd clear
    On Error Resume Next
    SysCmd acSysCmdClearStatus
    SysCmd acSysCmdRemoveMeter
    On Error GoTo lbl_GestioneErrori
    
    ' 20_MOSTRA_MESSAGGIO           =    MsgBox report
    MsgBox strStatistics, vbInformation, "Report Backup Progressivo - " & Format(Date, "dd/mm/yyyy") & " " & Format(Time, "hh:mm:ss")
    
    ' 21_CLEANUP_NORMALE            =    Close recordset
lbl_CleanupNormale:
    On Error Resume Next
    If Not rs Is Nothing Then
        rs.Close
        Set rs = Nothing
    End If
    If Not dbBackup Is Nothing Then
        dbBackup.Close
        Set dbBackup = Nothing
    End If
    Set db = Nothing
    SysCmd acSysCmdClearStatus
    SysCmd acSysCmdRemoveMeter
    
    ' 22_USCITA_NORMALE             =    Exit Sub
    Exit Sub
    
    ' 23_GESTIONE_ERRORI            =    MsgBox errore
lbl_GestioneErrori:
    On Error Resume Next
    SysCmd acSysCmdClearStatus
    SysCmd acSysCmdRemoveMeter
    MsgBox "ERRORE durante il backup!" & vbCrLf & _
           "Tabella LINK: " & strLinkTableName & vbCrLf & _
           "Tabella Backup: " & strPhysicalTableName & vbCrLf & _
           "Errore: " & Err.Number & " - " & Err.Description & vbCrLf & vbCrLf & _
           "Operazione interrotta. Tabelle elaborate: " & intCounter, _
           vbCritical, "Errore Backup"
    
    Resume lbl_CleanupNormale
    
    ' 24_FINE_FUNZIONE              =    End Sub
End Sub

'// EsportaDati_Backup                    *** FINE ***
'// ========================================================================================================== //





'//flusso
'+-------------------------------------------------------------------------------------+
'¦                            PROCEDURA: EsportaDati_Backup                            ¦
'+-------------------------------------------------------------------------------------+
'                                          ¦
'                                          ?
'+-------------------------------------------------------------------------------------+
'¦ 01_INIZIO_FUNZIONE                                                                    ¦
'¦ +---------------------------------------------------------------------------------+ ¦
'¦ ¦ • Attiva gestione errori: On Error GoTo lbl_GestioneErrori                      ¦ ¦
'¦ +---------------------------------------------------------------------------------+ ¦
'+-------------------------------------------------------------------------------------+
'                                          ¦
'                                          ?
'+-------------------------------------------------------------------------------------+
'¦ 02_DICHIARAZIONE_VARIABILI                                                            ¦
'¦ +---------------------------------------------------------------------------------+ ¦
'¦ ¦ • db As DAO.Database           (database sorgente)                              ¦ ¦
'¦ ¦ • dbBackup As DAO.Database     (database backup)                                ¦ ¦
'¦ ¦ • rs As DAO.Recordset          (recordset nomi tabelle)                         ¦ ¦
'¦ ¦ • rsDati As DAO.Recordset      (recordset dati tabelle)                         ¦ ¦
'¦ ¦ • strBackupDB As String        (percorso DB backup)                             ¦ ¦
'¦ ¦ • strLinkTableName As String   (nome tabella LINK sorgente)                     ¦ ¦
'¦ ¦ • strPhysicalTableName As String (nome tabella FISICA backup)                   ¦ ¦
'¦ ¦ • strTimeStamp As String       (timestamp per nome tabella)                     ¦ ¦
'¦ ¦ • intCounter, intTotal As Integer (contatori)                                   ¦ ¦
'¦ ¦ • lngRecordsCopied, lngTotalRecords As Long (record copiati)                    ¦ ¦
'¦ ¦ • dblStartTime, dblEndTime As Double (tempi)                                    ¦ ¦
'¦ +---------------------------------------------------------------------------------+ ¦
'+-------------------------------------------------------------------------------------+
'                                          ¦
'                                          ?
'+-------------------------------------------------------------------------------------+
'¦ 03_CONFIGURAZIONE_INIZIALE                                                            ¦
'¦ +---------------------------------------------------------------------------------+ ¦
'¦ ¦ • strBackupDB = "c:\...\MSys_TB99_LINK_Backup.mdb"                              ¦ ¦
'¦ ¦ • Set db = CurrentDb()                                                          ¦ ¦
'¦ ¦ • dblStartTime = Timer                                                          ¦ ¦
'¦ +---------------------------------------------------------------------------------+ ¦
'+-------------------------------------------------------------------------------------+
'                                          ¦
'                                          ?
'+-------------------------------------------------------------------------------------+
'¦ 04_RECUPERO_TABELLE_LINK                                                              ¦
'¦ +---------------------------------------------------------------------------------+ ¦
'¦ ¦ • strSQL = "SELECT Name FROM Msys_TB99_LINK_Qry99_01_SELECT_BackUp"             ¦ ¦
'¦ ¦ • Set rs = db.OpenRecordset(strSQL, dbOpenSnapshot)                             ¦ ¦
'¦ ¦                                                                                  ¦ ¦
'¦ ¦                    QUERY RESTITUISCE:                                            ¦ ¦
'¦ ¦         +-------------------------------------+                                 ¦ ¦
'¦ ¦         ¦ Name                                 ¦                                 ¦ ¦
'¦ ¦         +-------------------------------------¦                                 ¦ ¦
'¦ ¦         ¦ Msys_DF11_COD_PROGETTO               ¦                                 ¦ ¦
'¦ ¦         ¦ Msys_DF12_ObjProgetti                ¦                                 ¦ ¦
'¦ ¦         ¦ Msys_DF13_DLL_PROGETTO               ¦                                 ¦ ¦
'¦ ¦         ¦ Msys_DF14_DLL_LIBRERIE               ¦                                 ¦ ¦
'¦ ¦         ¦ Msys_TB01_PROGETTI                   ¦                                 ¦ ¦
'¦ ¦         ¦ Msys_TB02_TIPO_OGGETTI               ¦                                 ¦ ¦
'¦ ¦         +-------------------------------------+                                 ¦ ¦
'¦ ¦                                                                                  ¦ ¦
'¦ ¦ • IF rs.EOF THEN ? Messaggio errore ? Vai a CLEANUP                             ¦ ¦
'¦ +---------------------------------------------------------------------------------+ ¦
'+-------------------------------------------------------------------------------------+
'                                          ¦
'                                          ?
'+-------------------------------------------------------------------------------------+
'¦ 05_PREPARAZIONE_CONTATORI                                                             ¦
'¦ +---------------------------------------------------------------------------------+ ¦
'¦ ¦ • rs.MoveLast: intTotal = rs.RecordCount (es: 6 tabelle)                        ¦ ¦
'¦ ¦ • rs.MoveFirst                                                                  ¦ ¦
'¦ ¦ • intCounter = 0                                                                ¦ ¦
'¦ ¦ • lngTotalRecords = 0                                                           ¦ ¦
'¦ ¦ • lngRecordsCopied = 0                                                          ¦ ¦
'¦ +---------------------------------------------------------------------------------+ ¦
'+-------------------------------------------------------------------------------------+
'                                          ¦
'                                          ?
'+-------------------------------------------------------------------------------------+
'¦ 06_GENERA_TIMESTAMP_GLOBALE                                                           ¦
'¦ +---------------------------------------------------------------------------------+ ¦
'¦ ¦ • strTimeStamp = Format(Now, "yyyy_mm_dd_hhnn")                                 ¦ ¦
'¦ ¦                                                                                  ¦ ¦
'¦ ¦                    ESEMPI TIMESTAMP:                                             ¦ ¦
'¦ ¦         +-------------------------------------------------+                     ¦ ¦
'¦ ¦         ¦ Data/Ora           ¦ Timestamp                   ¦                     ¦ ¦
'¦ ¦         +-------------------------------------------------¦                     ¦ ¦
'¦ ¦         ¦ 15/01/2026 09:30   ¦ 2026_01_15_0930             ¦                     ¦ ¦
'¦ ¦         ¦ 15/01/2026 14:45   ¦ 2026_01_15_1445             ¦                     ¦ ¦
'¦ ¦         ¦ 16/01/2026 08:15   ¦ 2026_01_16_0815             ¦                     ¦ ¦
'¦ ¦         +-------------------------------------------------+                     ¦ ¦
'¦ +---------------------------------------------------------------------------------+ ¦
'+-------------------------------------------------------------------------------------+
'                                          ¦
'                                          ?
'+-------------------------------------------------------------------------------------+
'¦ 07_APERTURA_DATABASE_BACKUP                                                           ¦
'¦ +---------------------------------------------------------------------------------+ ¦
'¦ ¦ • On Error Resume Next                                                          ¦ ¦
'¦ ¦ • Set dbBackup = OpenDatabase(strBackupDB)                                      ¦ ¦
'¦ ¦ • IF Errore THEN ? Crea nuovo database backup                                   ¦ ¦
'¦ ¦ • On Error GoTo lbl_GestioneErrori                                              ¦ ¦
'¦ +---------------------------------------------------------------------------------+ ¦
'+-------------------------------------------------------------------------------------+
'                                          ¦
'                                          ?
'+-------------------------------------------------------------------------------------+
'¦ 08_INIZIALIZZA_BARRA_PROGRESSO                                                        ¦
'¦ +---------------------------------------------------------------------------------+ ¦
'¦ ¦ • SysCmd acSysCmdInitMeter, "Creazione backup progressivi...", intTotal         ¦ ¦
'¦ ¦                                                                                  ¦ ¦
'¦ ¦   +-------------------------------------------------------------------------+   ¦ ¦
'¦ ¦   ¦ ¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦ ¦   ¦ ¦
'¦ ¦   ¦                         Creazione backup progressivi...                    ¦   ¦ ¦
'¦ ¦   +-------------------------------------------------------------------------+   ¦ ¦
'¦ +---------------------------------------------------------------------------------+ ¦
'+-------------------------------------------------------------------------------------+
'                                          ¦
'                                          v
'+-------------------------------------------------------------------------------------+
'¦ 09_INIZIO_CICLO_ESPORTAZIONE (DO WHILE NOT rs.EOF)                                    ¦
'¦ +---------------------------------------------------------------------------------+ ¦
'¦ ¦                                                                                  ¦ ¦
'¦ ¦  +-------------------------------------------------------------------------+    ¦ ¦
'¦ ¦  ¦                    CICLO PER OGNI TABELLA LINK                           ¦    ¦ ¦
'¦ ¦  +-------------------------------------------------------------------------+    ¦ ¦
'¦ ¦                                                                                  ¦ ¦
'¦ +---------------------------------------------------------------------------------+ ¦
'+-------------------------------------------------------------------------------------+
'                                          ¦
'                                          v
'+-------------------------------------------------------------------------------------+
'¦ 10_PREPARA_TABELLA_CORRENTE (per ogni iterazione)                                     ¦
'¦ +---------------------------------------------------------------------------------+ ¦
'¦ ¦ • strLinkTableName = rs!Name                                                    ¦ ¦
'¦ ¦   Esempio: "Msys_DF11_COD_PROGETTO"                                             ¦ ¦
'¦ ¦                                                                                  ¦ ¦
'¦ ¦ • strPhysicalTableName = strTimeStamp & "_" & strLinkTableName                  ¦ ¦
'¦ ¦   Esempio: "2026_01_15_0930_Msys_DF11_COD_PROGETTO"                             ¦ ¦
'¦ ¦                                                                                  ¦ ¦
'¦ ¦ • intCounter = intCounter + 1                                                   ¦ ¦
'¦ ¦                                                                                  ¦ ¦
'¦ ¦ • SysCmd acSysCmdSetStatus: "Elaborazione (1/6): Msys_DF11_COD_PROGETTO"        ¦ ¦
'¦ +---------------------------------------------------------------------------------+ ¦
'+-------------------------------------------------------------------------------------+
'                                          ¦
'                                          v
'+-------------------------------------------------------------------------------------+
'¦ 11_CREA_TABELLA_FISICA_NEL_BACKUP                                                     ¦
'¦ +---------------------------------------------------------------------------------+ ¦
'¦ ¦                                                                                  ¦ ¦
'¦ ¦  PASSO 11a: LEGGI STRUTTURA DAL LINK SORGENTE                                    ¦ ¦
'¦ ¦  +-------------------------------------------------------------------------+    ¦ ¦
'¦ ¦  ¦ Set rsDati = db.OpenRecordset(strLinkTableName, dbOpenSnapshot)         ¦    ¦ ¦
'¦ ¦  ¦                                                                          ¦    ¦ ¦
'¦ ¦  ¦ For Each fld In rsDati.Fields                                           ¦    ¦ ¦
'¦ ¦  ¦     Leggi: Nome campo, Tipo campo, Dimensione                           ¦    ¦ ¦
'¦ ¦  ¦ Next fld                                                                ¦    ¦ ¦
'¦ ¦  +-------------------------------------------------------------------------+    ¦ ¦
'¦ ¦                                                                                  ¦ ¦
'¦ ¦  PASSO 11b: COSTRUISCI SQL CREATE TABLE                                          ¦ ¦
'¦ ¦  +-------------------------------------------------------------------------+    ¦ ¦
'¦ ¦  ¦ strCreateSQL = "CREATE TABLE [" & strPhysicalTableName & "] ("          ¦    ¦ ¦
'¦ ¦  ¦                                                                          ¦    ¦ ¦
'¦ ¦  ¦ Esempio:                                                                ¦    ¦ ¦
'¦ ¦  ¦ CREATE TABLE [2026_01_15_0930_Msys_DF11_COD_PROGETTO] (                 ¦    ¦ ¦
'¦ ¦  ¦     [ID_COD_PROGETTO] LONG,                                             ¦    ¦ ¦
'¦ ¦  ¦     [COD_PROGETTO] TEXT(50),                                            ¦    ¦ ¦
'¦ ¦  ¦     [DESCRIZIONE] TEXT(255),                                            ¦    ¦ ¦
'¦ ¦  ¦     [DATA_CREAZIONE] DATETIME,                                          ¦    ¦ ¦
'¦ ¦  ¦     [ATTIVO] YESNO                                                      ¦    ¦ ¦
'¦ ¦  ¦ )                                                                        ¦    ¦ ¦
'¦ ¦  +-------------------------------------------------------------------------+    ¦ ¦
'¦ ¦                                                                                  ¦ ¦
'¦ ¦  PASSO 11c: ESEGUI CREATE TABLE                                                  ¦ ¦
'¦ ¦  +-------------------------------------------------------------------------+    ¦ ¦
'¦ ¦  ¦ dbBackup.Execute strCreateSQL                                           ¦    ¦ ¦
'¦ ¦  +-------------------------------------------------------------------------+    ¦ ¦
'¦ ¦                                                                                  ¦ ¦
'¦ +---------------------------------------------------------------------------------+ ¦
'+-------------------------------------------------------------------------------------+
'                                          ¦
'                                          v
'+-------------------------------------------------------------------------------------+
'¦ 12_COPIA_DATI_DAL_LINK_AL_BACKUP                                                      ¦
'¦ +---------------------------------------------------------------------------------+ ¦
'¦ ¦                                                                                  ¦ ¦
'¦ ¦  strSQL = "INSERT INTO [" & strPhysicalTableName & "] IN '" & strBackupDB & "' "¦ ¦
'¦ ¦          "SELECT * FROM [" & strLinkTableName & "]"                              ¦ ¦
'¦ ¦                                                                                  ¦ ¦
'¦ ¦  db.Execute strSQL                                                               ¦ ¦
'¦ ¦                                                                                  ¦ ¦
'¦ ¦  +-------------------------------------------------------------------------+    ¦ ¦
'¦ ¦  ¦                                                                          ¦    ¦ ¦
'¦ ¦  ¦   DB SORGENTE (LINK)              DB BACKUP (TABELLA FISICA)             ¦    ¦ ¦
'¦ ¦  ¦   +---------------------+         +---------------------------------+    ¦    ¦ ¦
'¦ ¦  ¦   ¦ Msys_DF11_COD_PROGETTO¦  ---> ¦ 2026_01_15_0930_Msys_DF11_...   ¦    ¦    ¦ ¦
'¦ ¦  ¦   ¦ (collegamento)       ¦  COPY  ¦ (tabella fisica con dati)       ¦    ¦    ¦ ¦
'¦ ¦  ¦   ¦                      ¦         ¦                                ¦    ¦    ¦ ¦
'¦ ¦  ¦   ¦ +-----------------+  ¦         ¦ +-----------------------------+¦    ¦    ¦ ¦
'¦ ¦  ¦   ¦ ¦ Record 1        ¦  ¦  --->  ¦ ¦ Record 1                    ¦ ¦    ¦    ¦ ¦
'¦ ¦  ¦   ¦ ¦ Record 2        ¦  ¦  --->  ¦ ¦ Record 2                    ¦ ¦    ¦    ¦ ¦
'¦ ¦  ¦   ¦ ¦ Record 3        ¦  ¦  --->  ¦ ¦ Record 3                    ¦ ¦    ¦    ¦ ¦
'¦ ¦  ¦   ¦ ¦ ...             ¦  ¦  --->  ¦ ¦ ...                         ¦ ¦    ¦    ¦ ¦
'¦ ¦  ¦   ¦ ¦ Record N        ¦  ¦  --->  ¦ ¦ Record N                    ¦ ¦    ¦    ¦ ¦
'¦ ¦  ¦   ¦ +-----------------+  ¦        ¦ +-----------------------------+ ¦    ¦    ¦ ¦
'¦ ¦  ¦   +---------------------+         +---------------------------------+    ¦    ¦ ¦
'¦ ¦  +-------------------------------------------------------------------------+    ¦ ¦
'¦ ¦                                                                                  ¦ ¦
'¦ +---------------------------------------------------------------------------------+ ¦
'+-------------------------------------------------------------------------------------+
'                                          ¦
'                                          v
'+-------------------------------------------------------------------------------------+
'¦ 13_VERIFICA_RECORD_COPIATI                                                            ¦
'¦ +---------------------------------------------------------------------------------+ ¦
'¦ ¦ • Set rsCount = dbBackup.OpenRecordset("SELECT COUNT(*) FROM [" &               ¦ ¦
'¦ ¦                                          strPhysicalTableName & "]")            ¦ ¦
'¦ ¦ • lngCopied = rsCount!Totale                                                     ¦ ¦
'¦ ¦ • rsCount.Close                                                                  ¦ ¦
'¦ +---------------------------------------------------------------------------------+ ¦
'+-------------------------------------------------------------------------------------+
'                                          ¦
'                                          v
'+-------------------------------------------------------------------------------------+
'¦ 14_AGGIORNA_TOTALI_E_BARRA_PROGRESSO                                                  ¦
'¦ +---------------------------------------------------------------------------------+ ¦
'¦ ¦ • lngRecordsCopied = lngRecordsCopied + lngCopied                               ¦ ¦
'¦ ¦ • lngTotalRecords = lngTotalRecords + lngCopied                                 ¦ ¦
'¦ ¦ • SysCmd acSysCmdUpdateMeter, intCounter                                        ¦ ¦
'¦ ¦                                                                                  ¦ ¦
'¦ ¦   +-------------------------------------------------------------------------+   ¦ ¦
'¦ ¦   ¦ ¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦ ¦   ¦ ¦
'¦ ¦   ¦                         Elaborazione (2/6)...                            ¦   ¦ ¦
'¦ ¦   +-------------------------------------------------------------------------+   ¦ ¦
'¦ +---------------------------------------------------------------------------------+ ¦
'+-------------------------------------------------------------------------------------+
'                                          ¦
'                                          v
'+-------------------------------------------------------------------------------------+
'¦ 15_PROSSIMA_TABELLA (MoveNext)                                                        ¦
'¦ +---------------------------------------------------------------------------------+ ¦
'¦ ¦ • rs.MoveNext                                                                    ¦ ¦
'¦ ¦ • Torna al passo 10 per la prossima tabella                                      ¦ ¦
'¦ +---------------------------------------------------------------------------------+ ¦
'+-------------------------------------------------------------------------------------+
'                                          ¦
'                                          v
'+-------------------------------------------------------------------------------------+
'¦ 16_FINE_CICLO_ESPORTAZIONE (Loop terminato)                                           ¦
'+-------------------------------------------------------------------------------------+
'                                          ¦
'                                          v
'+-------------------------------------------------------------------------------------+
'¦ 17_CALCOLO_STATISTICHE_FINALI                                                         ¦
'¦ +---------------------------------------------------------------------------------+ ¦
'¦ ¦ • dblEndTime = Timer                                                             ¦ ¦
'¦ ¦ • dblElapsedSeconds = dblEndTime - dblStartTime                                  ¦ ¦
'¦ ¦ • Costruzione messaggio statistiche                                              ¦ ¦
'¦ +---------------------------------------------------------------------------------+ ¦
'+-------------------------------------------------------------------------------------+
'                                          ¦
'                                          v
'+-------------------------------------------------------------------------------------+
'¦ 18_LOG_SU_DATABASE_BACKUP                                                             ¦
'¦ +---------------------------------------------------------------------------------+ ¦
'¦ ¦ • Verifica esistenza tabella "Backup_Log"                                       ¦ ¦
'¦ ¦ • Se non esiste ? CREATE TABLE Backup_Log                                        ¦ ¦
'¦ ¦ • Inserisci record con:                                                          ¦ ¦
'¦ ¦   - TimeStamp                                                                    ¦ ¦
'¦ ¦   - DataOra                                                                      ¦ ¦
'¦ ¦   - TabelleElaborate                                                             ¦ ¦
'¦ ¦   - RecordTotali                                                                 ¦ ¦
'¦ ¦   - TempoImpiegato                                                               ¦ ¦
'¦ ¦   - DatabaseDestinazione                                                         ¦ ¦
'¦ +---------------------------------------------------------------------------------+ ¦
'+-------------------------------------------------------------------------------------+
'                                          ¦
'                                          v
'+-------------------------------------------------------------------------------------+
'¦ 19_PULISCI_BARRA_DI_STATO                                                             ¦
'¦ +---------------------------------------------------------------------------------+ ¦
'¦ ¦ • SysCmd acSysCmdClearStatus                                                     ¦ ¦
'¦ ¦ • SysCmd acSysCmdRemoveMeter                                                     ¦ ¦
'¦ +---------------------------------------------------------------------------------+ ¦
'+-------------------------------------------------------------------------------------+
'                                          ¦
'                                          v
'+-------------------------------------------------------------------------------------+
'¦ 20_MOSTRA_MESSAGGIO_FINALE                                                            ¦
'¦ +---------------------------------------------------------------------------------+ ¦
'¦ ¦                                                                                  ¦ ¦
'¦ ¦   +--------------------------------------------------------------------------+  ¦ ¦
'¦ ¦   ¦              ========== STATISTICHE BACKUP PROGRESSIVO ==========         ¦  ¦ ¦
'¦ ¦   ¦                                                                           ¦  ¦ ¦
'¦ ¦   ¦              Backup completato con successo!                              ¦  ¦ ¦
'¦ ¦   ¦                                                                           ¦  ¦ ¦
'¦ ¦   ¦              TIMESTAMP BACKUP: 2026_01_15_0930                            ¦  ¦ ¦
'¦ ¦   ¦                                                                           ¦  ¦ ¦



'//=====================================================================================================================//
'// TB99 - COLLEGAMENTI DEL CATALOGO  (aggiunto il 22/11/2026)
'//   Sostituiscono il modulo Msys_TB99_LINK_ Mdl01_RICOSTRUICI_LINK_TABELLE (cancellato).
'//   Il lavoro lo fa la classe MSys_TB12_Cls03_DATABASE:
'//     RicostruisciDaCatalogo (#11#)  = ricrea i link dal catalogo e scrive l'esito in Verifica_s
'//     CancellaCollegamenti   (#09.04#) = cancella i link (non le tabelle vere)
'//   Qui ci sono solo controlli, conferma e messaggi. Le richiamano:
'//     form  Msys_TB99_LINK_FrmS01_ESPORTA_DATI_BACKUP, Msys_TB99_LINK_FrmS02_IMPORTA_NOMI_OGGETTI
'//     macro COLLEGA_Mcr01_Msys_TB99_LINK_ Mdl01_RICOSTRUICI_LINK_TABELLE, CANCELLA_Mcr01_MSys_TB99_UTIL_DeleteTuttiLinkTABLES
'//   Log: <cartella del database>\Logs\MSys_TB12_Cls03_DATABASE_AAAA_MM_GG.txt
'//   #TB99.01# TB99_RicostruisciLink_pf   #TB99.02# TB99_CancellaLink_pf   #TB99.03# TB99_QueryEsiste_pf
'//=====================================================================================================================//

Public Function TB99_RicostruisciLink_pf(Optional ByVal bChiedi As Boolean = True) As Long
'//#TB99.01# ricostruzione dei link dalla query catalogo Msys_TB99_LINK_Qry99_01_SELECT_Archivio.
'//          Restituisce i link OK, 0 se annullata o nulla da fare, -1 in caso di errore
Const CATALOGO As String = "Msys_TB99_LINK_Qry99_01_SELECT_Archivio"
Const TITOLO As String = "TB99 - Ricostruzione link"
Dim oDb As MSys_TB12_Cls03_DATABASE, n As Long, r As Long
    Set oDb = New MSys_TB12_Cls03_DATABASE
    If Not oDb.QueryEsiste(CATALOGO) Then
        MsgBox "Query " & CATALOGO & " non trovata.", vbCritical, TITOLO
        TB99_RicostruisciLink_pf = -1
        Exit Function
    End If
    n = oDb.ContaRecord(CATALOGO)
    If n <= 0 Then
        MsgBox "NESSUN LINK DA RICOSTRUIRE" & vbCrLf & vbCrLf & "La query " & CATALOGO & " non contiene record.", vbInformation, TITOLO
        Exit Function
    End If
    If bChiedi Then
        If MsgBox("Ricostruire " & n & " link tabelle dal catalogo TB99?", vbYesNo + vbQuestion, TITOLO) = vbNo Then Exit Function
    End If
    DoCmd.Hourglass True
    r = oDb.RicostruisciDaCatalogo(CATALOGO)
    DoCmd.Hourglass False
    MsgBox IIf(r < 0, "Ricostruzione link INTERROTTA", "Ricostruzione link completata!") & vbCrLf & vbCrLf & _
           oDb.UltimoReport & vbCrLf & vbCrLf & "Log: " & oDb.CartellaLog, IIf(r < 0, vbCritical, vbInformation), TITOLO
    TB99_RicostruisciLink_pf = r
End Function

Public Function TB99_CancellaLink_pf(Optional ByVal bChiedi As Boolean = True) As Boolean
'//#TB99.02# cancella TUTTI i link (tabelle collegate) del database corrente; le tabelle vere restano.
'//          True se completata (anche se non c'era nulla da cancellare), False se annullata o in errore
Const TITOLO As String = "TB99 - Cancellazione link"
Dim oDb As MSys_TB12_Cls03_DATABASE, n As Long, r As Long
    Set oDb = New MSys_TB12_Cls03_DATABASE
    n = oDb.ElencoCollegamenti().Count
    If n = 0 Then
        MsgBox "NESSUN LINK DA CANCELLARE" & vbCrLf & vbCrLf & "Il database corrente non contiene tabelle collegate.", vbInformation, TITOLO
        TB99_CancellaLink_pf = True
        Exit Function
    End If
    If bChiedi Then
        If MsgBox("ATTENZIONE! Verranno cancellati " & n & " link tabelle del database corrente." & vbCrLf & vbCrLf & _
                  "Le tabelle vere NON vengono cancellate, solo i collegamenti." & vbCrLf & vbCrLf & "Procedere?", _
                  vbYesNo + vbExclamation + vbDefaultButton2, TITOLO) = vbNo Then Exit Function
    End If
    DoCmd.Hourglass True
    r = oDb.CancellaCollegamenti()
    DoCmd.Hourglass False
    MsgBox IIf(r < 0, "Cancellazione link INTERROTTA", "Cancellazione link completata!") & vbCrLf & vbCrLf & _
           oDb.UltimoReport & vbCrLf & vbCrLf & "Log: " & oDb.CartellaLog, IIf(r < 0, vbCritical, vbInformation), TITOLO
    TB99_CancellaLink_pf = (r >= 0)
End Function

Public Function TB99_QueryEsiste_pf(ByVal nomeQuery As String) As Boolean
'//#TB99.03# True se la query esiste nel database corrente (ex QUERYExists del modulo Mdl01)
Dim oDb As MSys_TB12_Cls03_DATABASE
    Set oDb = New MSys_TB12_Cls03_DATABASE
    TB99_QueryEsiste_pf = oDb.QueryEsiste(nomeQuery)
End Function