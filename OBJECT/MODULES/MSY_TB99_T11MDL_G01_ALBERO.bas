Option Compare Database
Option Explicit
'==================================================================================================
' MSY_TB99_T11MDL_G01_ALBERO  -  navigatore dell'albero del progetto
'  COSA FA : esplora tutte le cartelle del progetto e risponde a due domande:
'              1) CHI POSSIEDE : quale database contiene la tabella vera di ogni collegamento
'              2) CHI USA      : quali database collegano quella tabella o ne usano gli oggetti
'            Poi, a richiesta, ricrea i collegamenti e invia le query di servizio che mancano.
'  PROGETTO: riga attiva di Msys_TB99_Tbl10_PROGETTI. CARTELLA_s può essere relativa a questo database.
'  REGOLE  : la lettura non modifica niente; prima di ogni scrittura si crea BACKUP_TB99_<data>;
'            un oggetto già presente non viene mai sovrascritto; form e moduli li trasferisce TB30 (R3).
'  LOG     : MSys_TB12_Cls01_LOG -> <cartella di TB99>\Logs\
'  INDICE  : #01# NAVPROG_Censisci_pf  #02# NAVPROG_Sistema_pf  #03# NAVPROG_AllineaCatalogo_pf
'            #04# NAVPROG_Ripristina_pf  #05# NAVPROG_Assegna_pf  #06# NAVPROG_CartellaMaster_pf  #07# microprogetti  #90# privati
'==================================================================================================
Private Const NOME_MODULO As String = "MSY_TB99_T11MDL_G01_ALBERO"
Private Const LIV_MAX As Integer = 8
Private Const SEP As String = "|"
Private Const SENZA_COD As String = "(senza)"

Private m_Esito As String
Private dTab As Object      'percorso -> (tabella -> Connect)
Private dSrc As Object      'percorso -> (tabella collegata -> tabella di origine)
Private dQry As Object      'percorso -> (query -> SQL)
Private dSq As Object       'percorso -> (origini di form e report -> SQL)
Private dDoc As Object      'percorso -> (TIPO|nome)
Private dLoc As Object      'tabella -> database che la contengono davvero
Private dNomi As Object     'tutti i nomi di tabelle e query
Private dProp As Object     'nome del collegamento -> proprietario|tabella di origine
Private dCodN As Object     'nome -> codice del microprogetto (memoria di lavoro)
Private dScelte As Object   'codici e proprietari scelti a mano (Msys_TB99_Tbl20_SCELTE)
Private dCand As Object     'codice -> database che contengono sue tabelle vere
Private dServ As Object     'codice -> (TIPO|nome) dei suoi oggetti di servizio
Private m_Prog As Long       'progetto che si sta leggendo
Private vPref As Variant    'inizio dei nomi che portano il codice (MSYS, MSSYS, MSY)
Private dFuori As Object    'database fuori dall'albero già controllati

Public Function NAVPROG_Esito_pf() As String
    NAVPROG_Esito_pf = m_Esito
End Function

'#01# ============================================================================ esplorazione
Public Function NAVPROG_Censisci_pf() As Long
    Dim ws As Object, dbQ As Object, rs As Object, cDb As Collection, v As Variant, k As Variant, w As Variant
    Dim nProg As Long, sRadice As String, sEscl As String, sMaster As String, s As String, bTrans As Boolean
    Dim dAttive As Object, dUsati As Object, dId As Object, dVer As Object, dOwnQ As Object, dPunti As Object, dManca As Object, dT As Object
    Dim sProp As String, sNota As String, sE As String, sC As String, sSrc As String, a As Variant, sFalliti As String
    Dim nId As Long, nOk As Long, nRic As Long, nCrea As Long, nDec As Long, nSenza As Long, nAltri As Long, nQry As Long, nDiv As Long, nLoc As Long, nP As Long
    On Error GoTo ERRORE
    NAVPROG_Censisci_pf = -1: m_Esito = ""
    Set dbQ = CurrentDb: Set ws = DBEngine.Workspaces(0)

    Set rs = dbQ.OpenRecordset("SELECT * FROM Msys_TB99_Tbl10_PROGETTI WHERE ATTIVO_b=True", 4)
    If rs.EOF Then m_Esito = "Nessun progetto attivo in Msys_TB99_Tbl10_PROGETTI.": rs.Close: Exit Function
    nProg = rs!ID_PROG: m_Prog = nProg: vPref = Split(Nz(rs!PREFISSI_s, ""), ";"): sEscl = Nz(rs!ESCLUDI_s, ""): sMaster = Nz(rs!MASTER_s, "")
    sRadice = NAVPROG_Radice_pf()
    rs.Close
    If Len(sRadice) = 0 Then m_Esito = "La cartella del progetto non esiste: controlla CARTELLA_s in Msys_TB99_Tbl10_PROGETTI.": Exit Function

    Set dTab = Diz(): Set dSrc = Diz(): Set dQry = Diz(): Set dSq = Diz(): Set dDoc = Diz()
    Set dLoc = Diz(): Set dNomi = Diz(): Set dProp = Diz(): Set dFuori = Diz()
    Set dCodN = Diz(): Set dScelte = Diz(): Set dCand = Diz(): Set dServ = Diz(): Set dAttive = Diz()
    Set rs = dbQ.OpenRecordset("SELECT * FROM Msys_TB99_Tbl20_SCELTE WHERE ID_PROG=" & nProg, 4)
    Do Until rs.EOF: dScelte(rs!TIPO_s & SEP & rs!CHIAVE_s) = CStr(rs!VALORE_s): rs.MoveNext: Loop
    rs.Close
    Set rs = dbQ.OpenRecordset("SELECT CLIENTE_s, 'L' AS T, NOME_LINK_s AS N FROM Msys_TB99_Tbl12_LINK WHERE ESITO_s='DA_CREARE' AND SCEL_b=True " & _
        "UNION ALL SELECT CLIENTE_s, 'Q', NOME_OGGETTO_s FROM Msys_TB99_Tbl14_CLIENTI WHERE ESITO_s='DA_INVIARE' AND SCEL_b=True", 4)
    Do Until rs.EOF: dAttive(rs!CLIENTE_s & SEP & rs!t & SEP & rs!n) = 1: rs.MoveNext: Loop
    rs.Close
    DBEngine.SetOption 62, 200000        'molte righe in una sola transazione
    Set dUsati = Diz(): Set dId = Diz(): Set dVer = Diz(): Set dOwnQ = Diz(): Set dPunti = Diz()

    '--- 01.1 si percorre l'albero e si legge ogni database in sola lettura
    Set cDb = New Collection
    Esplora CreateObject("Scripting.FileSystemObject").GetFolder(sRadice), Split(sEscl, ";"), cDb, 0
    NAVESP_Elenco_pf
    For Each v In cDb
        If NAVESP_Ferma_pf() Then Exit For
        nP = nP + 1
        SysCmd 4, "Lettura " & nP & "/" & cDb.Count & ": " & SoloFile(v)
        NAVESP_Leggo_pf v, nP, cDb.Count
        sE = Leggi(v)
        If Len(sE) = 0 Then NAVESP_Letto_pf v, "", dTab(v).Count - dSrc(v).Count, dSrc(v).Count Else NAVESP_Letto_pf v, sE, 0, 0
        If Len(sE) > 0 Then sFalliti = sFalliti & vbCrLf & "Non letto: " & v & ": " & sE
    Next
    If NAVESP_Ferma_pf() Then            'interrotta dalla finestra Esplora: fin qui non si è scritto niente
        Set dTab = Nothing: Set dSrc = Nothing: Set dQry = Nothing: Set dSq = Nothing: Set dDoc = Nothing: Set dLoc = Nothing: Set dNomi = Nothing
        Set dProp = Nothing: Set dFuori = Nothing: Set dCodN = Nothing: Set dScelte = Nothing: Set dCand = Nothing: Set dServ = Nothing
        SysCmd 5
        m_Esito = "Lettura interrotta: resta valido l'elenco della lettura precedente."
        Scrivi "NAVPROG_Censisci_pf", "01.95", "INTERROTTA", m_Esito
        Exit Function
    End If
    For Each v In dTab.Keys
        For Each k In dTab(v).Keys
            If Len(dTab(v)(k)) = 0 Then
                If Not dLoc.Exists(k) Then dLoc.Add k, Diz()
                dLoc(k)(v) = 1
                If Vera(k) Then
                    sC = CodTabella(k)
                    If Len(sC) > 0 Then
                        If Not dCand.Exists(sC) Then dCand.Add sC, Diz()
                        dCand(sC)(v) = 1
                    End If
                End If
            End If
        Next
    Next

    '--- 01.2 CHI POSSIEDE: proprietario di ogni collegamento
    SysCmd 4, "Ricerca dei proprietari..."
    NAVESP_Passo_pf 3, "ricerca dei proprietari", 70
    ws.BeginTrans: bTrans = True
    For Each w In Array("Msys_TB99_Tbl11_DATABASE", "Msys_TB99_Tbl12_LINK", "Msys_TB99_Tbl13_OGGETTI", "Msys_TB99_Tbl14_CLIENTI")
        dbQ.Execute "DELETE FROM [" & w & "_TUTTI] WHERE ID_PROG=" & nProg, 128       'solo le righe di questo progetto: gli altri restano in memoria
    Next
    For Each v In dTab.Keys
        nId = nId + 1: dId(v) = nId
        For Each k In dTab(v).Keys
            If Len(dTab(v)(k)) > 0 Then
                sE = Risolvi(v, dTab(v)(k), dSrc(v)(k), sProp, sNota)
                If Len(sProp) > 0 And (sE = "LINK_OK" Or sE = "DA_RICREARE") Then
                    dUsati(sProp) = 1
                    If Not dProp.Exists(k) Then dProp(k) = sProp & SEP & dSrc(v)(k)
                End If
            End If
        Next
    Next

    '--- 01.3 proprietario di ogni oggetto: il database con la tabella vera, poi GE_*, poi gli altri
    For Each v In dQry.Keys
        For Each k In dQry(v).Keys
            nP = Peso(v, sMaster)
            For Each w In NAVPROG_Riferimenti_pf(dQry(v)(k), dNomi).Keys
                If dTab(v).Exists(w) Then If Len(dTab(v)(w)) = 0 Then nP = 300: Exit For
            Next
            sC = "QUERY" & SEP & k
            If Not dVer.Exists(sC) Then dVer.Add sC, Diz()
            dVer(sC)(Normale(dQry(v)(k))) = 1
            nP = nP + Uguali(k, v) + PesoCodice(CodNome(k), v, sRadice)
            If Not dPunti.Exists(sC) Then dPunti(sC) = -1
            If nP > dPunti(sC) Then dPunti(sC) = nP: dOwnQ(sC) = v
        Next
        For Each k In dDoc(v).Keys
            nP = IIf(dUsati.Exists(v), 300, Peso(v, sMaster)) + Uguali(Mid$(k, InStr(k, SEP) + 1), v) + PesoCodice(CodNome(Mid$(k, InStr(k, SEP) + 1)), v, sRadice)
            If Not dPunti.Exists(k) Then dPunti(k) = -1
            If nP > dPunti(k) Then dPunti(k) = nP: dOwnQ(k) = v
        Next
    Next
    Set rs = dbQ.OpenRecordset("Msys_TB99_Tbl13_OGGETTI", 2)
    For Each k In dOwnQ.Keys
        sC = Left$(k, InStr(k, SEP) - 1): s = Mid$(k, InStr(k, SEP) + 1)
        sNota = "": sProp = TabellaDi(sC, s, dOwnQ(k), sNota)
        rs.AddNew
        rs!ID_PROG = nProg: rs!TIPO_OGGETTO_s = sC: rs!NOME_OGGETTO_s = s
        rs!PROPRIETARIO_s = dOwnQ(k): rs!PROPR_DB_s = SoloFile(dOwnQ(k))
        If Len(sProp) > 0 Then rs!TABELLA_s = sProp: rs!LEGAME_s = sNota
        sE = CodNome(s): sNota = "NOME"
        If Len(sE) = 0 And Len(sProp) > 0 And Vera(s) Then       'senza codice nel nome: vale quello della sua tabella
            sNota = "TABELLA"
            If dSrc(dOwnQ(k)).Exists(sProp) Then sProp = dSrc(dOwnQ(k))(sProp)
            sE = CodTabella(sProp)
        End If
        If Len(sE) > 0 Then
            rs!COD_s = sE: rs!COD_DA_s = sNota
            If Not dServ.Exists(sE) Then dServ.Add sE, Diz()
            dServ(sE)(k) = 1
        ElseIf Vera(s) Then
            rs!COD_s = SENZA_COD
        End If
        rs!VERSIONI_n = 1: If dVer.Exists(k) Then rs!VERSIONI_n = dVer(k).Count
        rs.Update
    Next
    rs.Close

    '--- 01.4 CHI USA: collegamenti e oggetti di ogni database, presenti e mancanti
    SysCmd 4, "Ricerca dei clienti..."
    nId = 0
    For Each v In dTab.Keys
        s = v
        nId = nId + 1: NAVESP_Passo_pf 4, "ricerca dei clienti, database " & nId & " di " & dTab.Count, 80 + 12 * (nId - 1) / dTab.Count, s
        nOk = 0: nRic = 0: nCrea = 0: nDec = 0: nSenza = 0: nAltri = 0: nQry = 0: nDiv = 0: nLoc = 0
        For Each k In dTab(s).Keys
            If Len(dTab(s)(k)) = 0 Then
                nLoc = nLoc + 1
            Else
                sE = Risolvi(s, dTab(s)(k), dSrc(s)(k), sProp, sNota)
                Select Case sE
                    Case "LINK_OK": nOk = nOk + 1
                    Case "DA_RICREARE": nRic = nRic + 1
                    Case "DA_DECIDERE": nDec = nDec + 1
                    Case "SENZA_PROPRIETARIO": nSenza = nSenza + 1
                    Case Else: nAltri = nAltri + 1
                End Select
                ScriviLink dbQ, nProg, s, k, dSrc(s)(k), dTab(s)(k), sE, sProp, sNota
            End If
        Next
        Set dManca = Diz()
        For Each k In dQry(s).Keys: Mancanti s, dQry(s)(k), k, dManca: Next
        For Each k In dSq(s).Keys: Mancanti s, dSq(s)(k), "form o report", dManca: Next
        For Each k In dManca.Keys
            sProp = ""
            If dProp.Exists(k) Then
                a = Split(dProp(k), SEP): sProp = a(0): sSrc = a(1)
            ElseIf dLoc.Exists(k) Then
                If dLoc(k).Count = 1 Then sProp = dLoc(k).Keys()(0): sSrc = k
            End If
            If Len(sProp) > 0 And StrComp(sProp, s, 1) <> 0 Then
                nCrea = nCrea + 1
                ScriviLink dbQ, nProg, s, k, sSrc, "", "DA_CREARE", sProp, "serve a: " & dManca(k)
            ElseIf dOwnQ.Exists("QUERY" & SEP & k) Then
                sC = SenzaArchivio(k, dOwnQ("QUERY" & SEP & k), s, 1)
                If Len(sC) > 0 Then
                    sE = "NON_INVIABILE": sNota = "tabella senza proprietario: " & sC
                ElseIf dVer("QUERY" & SEP & k).Count > 1 Then
                    sE = "DA_DECIDERE": sNota = dVer("QUERY" & SEP & k).Count & " versioni diverse": nDec = nDec + 0
                Else
                    sE = "DA_INVIARE": sNota = "": nQry = nQry + 1
                End If
                ScriviCliente dbQ, nProg, s, "QUERY", k, dOwnQ("QUERY" & SEP & k), sE, "serve a: " & dManca(k) & IIf(Len(sNota) > 0, "; " & sNota, "")
            End If
        Next
        For Each k In dQry(s).Keys
            sC = dOwnQ("QUERY" & SEP & k)
            If StrComp(sC, s, 1) <> 0 Then
                sE = IIf(Normale(dQry(s)(k)) = Normale(dQry(sC)(k)), "PRESENTE", "DIVERSO")
                If sE = "DIVERSO" Then nDiv = nDiv + 1
                ScriviCliente dbQ, nProg, s, "QUERY", k, sC, sE, ""
            End If
        Next
        For Each k In dDoc(s).Keys
            If StrComp(dOwnQ(k), s, 1) <> 0 Then ScriviCliente dbQ, nProg, s, Left$(k, InStr(k, SEP) - 1), Mid$(k, InStr(k, SEP) + 1), dOwnQ(k), "PRESENTE", ""
        Next
        Set rs = dbQ.OpenRecordset("Msys_TB99_Tbl11_DATABASE", 2)
        rs.AddNew
        rs!ID_PROG = nProg: rs!PERCORSO_s = s: rs!Database_s = SoloFile(s)
        rs!CARTELLA_s = Mid$(SoloCartella(s), Len(sRadice) + 1)
        rs!RUOLO_s = Ruolo(s, dUsati, nOk + nRic + nDec + nSenza + nAltri, sMaster)
        rs!TABELLE_n = nLoc: rs!LINK_OK_n = nOk: rs!DA_RICREARE_n = nRic: rs!DA_CREARE_n = nCrea: rs!QUERY_n = nQry
        rs!DA_DECIDERE_n = nDec: rs!SENZA_PROPR_n = nSenza: rs!ALTRI_n = nAltri: rs!DIVERSI_n = nDiv: rs!ATTIVI_n = 0
        rs!MB_n = Round(FileLen(s) / 1048576, 1)
        rs!STATO_s = IIf(nRic > 0, "Da sistemare", IIf(nDec + nSenza > 0, "Da decidere", IIf(nCrea + nQry > 0, "Con proposte", "A posto")))
        rs.Update: rs.Close
    Next
    SysCmd 4, "Microprogetti..."
    NAVESP_Passo_pf 5, "microprogetti", 92
    s = "microprogetti": k = ""
    Microprogetti dbQ, sRadice, dOwnQ, dVer, sMaster
    dbQ.Execute "UPDATE Msys_TB99_Tbl10_PROGETTI SET DATA_LETTURA_d=Now() WHERE ID_PROG=" & nProg, 128
    ws.CommitTrans: bTrans = False
    For Each v In dAttive.Keys: RiattivaProposta v: Next      'le scelte dell'utente valgono anche dopo una nuova lettura
    SysCmd 5
    m_Esito = "Database letti: " & dTab.Count & "   Collegamenti: " & DCount("*", "Msys_TB99_Tbl12_LINK", "ESITO_s<>'DA_CREARE'") & _
        "   A posto: " & DCount("*", "Msys_TB99_Tbl12_LINK", "ESITO_s='LINK_OK'") & _
        "   Da ricreare: " & DCount("*", "Msys_TB99_Tbl12_LINK", "ESITO_s='DA_RICREARE'") & _
        "   Proposte: " & DCount("*", "Msys_TB99_Tbl12_LINK", "ESITO_s='DA_CREARE'") & _
        "   Senza proprietario: " & DCount("*", "Msys_TB99_Tbl12_LINK", "ESITO_s='SENZA_PROPRIETARIO'") & sFalliti
    NAVPROG_Censisci_pf = dTab.Count
    Scrivi "NAVPROG_Censisci_pf", "01.99", "OK", m_Esito
    Exit Function
ERRORE:
    m_Esito = "Lettura non riuscita. Errore " & Err.Number & ": " & Err.Description & " (" & s & " " & k & ")"
    If bTrans Then ws.Rollback
    SysCmd 5
    Scrivi "NAVPROG_Censisci_pf", "01.90", "ERRORE", m_Esito
End Function

'Cartella del progetto attivo, con la barra finale. Vuota se non esiste.
Public Function NAVPROG_Radice_pf() As String
    Dim s As String, fso As Object
    s = Nz(DLookup("CARTELLA_s", "Msys_TB99_Tbl10_PROGETTI", "ATTIVO_b=True"), "")
    If Len(s) = 0 Then Exit Function
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Mid$(s, 2, 1) <> ":" And Left$(s, 2) <> "\\" Then s = fso.GetAbsolutePathName(CurrentProject.Path & "\" & s)
    If fso.FolderExists(s) Then NAVPROG_Radice_pf = s & IIf(Right$(s, 1) = "\", "", "\")
End Function

Private Sub Esplora(oCart As Object, vEscl As Variant, cDb As Collection, ByVal nLiv As Integer)
    Dim o As Object, bDb As Boolean
    NAVESP_Voce_pf "C", oCart.Path, nLiv
    For Each o In oCart.Files
        If Not Escluso(o.Name, vEscl) Then
            bDb = (LCase$(o.Name) Like "*.mdb" Or LCase$(o.Name) Like "*.accdb")
            If bDb Then cDb.Add CStr(o.Path)
            NAVESP_Voce_pf IIf(bDb, "D", "F"), o.Path, nLiv + 1
        End If
    Next
    For Each o In oCart.SubFolders
        If NAVESP_Ferma_pf() Then Exit Sub
        If Not Escluso(o.Name, vEscl) Then Esplora o, vEscl, cDb, nLiv + 1
    Next
End Sub

Private Function Escluso(ByVal sNome As String, vEscl As Variant) As Boolean
    Dim v As Variant
    For Each v In vEscl
        If Len(Trim$(v)) > 0 Then If UCase$(sNome) Like UCase$(Trim$(v)) Then Escluso = True: Exit Function
    Next
End Function

'Legge un database; restituisce il motivo se non riesce
Private Function Leggi(ByVal s As String) As String
    Dim db As Object, o As Object, w As Variant, sTipo As String, bMio As Boolean
    On Error GoTo ERRORE
    bMio = (StrComp(s, CurrentDb.Name, 1) = 0)
    If bMio Then Set db = CurrentDb Else Set db = DBEngine.OpenDatabase(s, False, True)
    dTab.Add s, Diz(): dSrc.Add s, Diz(): dQry.Add s, Diz(): dSq.Add s, Diz(): dDoc.Add s, Diz()
    For Each o In db.TableDefs
        If (o.Attributes And &H80000002) = 0 And Left$(o.Name, 1) <> "~" Then
            dTab(s)(o.Name) = o.Connect: dNomi(o.Name) = 1
            If Len(o.Connect) > 0 Then dSrc(s)(o.Name) = o.SourceTableName
        End If
    Next
    For Each o In db.QueryDefs
        If Left$(o.Name, 4) = "~sq_" Then
            dSq(s)(o.Name) = o.sql
        ElseIf Left$(o.Name, 1) <> "~" Then
            dQry(s)(o.Name) = o.sql: dNomi(o.Name) = 1
        End If
    Next
    For Each w In Array("Forms", "Reports", "Modules", "Scripts")
        sTipo = Switch(w = "Forms", "FORMS", w = "Reports", "REPORTS", w = "Modules", "MODULES", w = "Scripts", "MACRO")
        If HaContenitore(db, w) Then        'un archivio creato da script non ha maschere, report e macro
        For Each o In db.Containers(w).Documents
            If Left$(o.Name, 1) <> "~" Then dDoc(s)(sTipo & SEP & o.Name) = 1
        Next
        End If
    Next
    If Not bMio Then db.Close
    Exit Function
ERRORE:
    Leggi = Err.Description
    On Error Resume Next
    If dTab.Exists(s) Then dTab.Remove s: dSrc.Remove s: dQry.Remove s: dSq.Remove s: dDoc.Remove s
    If Not bMio And Not db Is Nothing Then db.Close
End Function

'Trova il proprietario di un collegamento, anche se la cartella è stata spostata
Private Function Risolvi(ByVal sCli As String, ByVal sConn As String, ByVal sSrc As String, sProp As String, sNota As String) As String
    Dim p As Long, sP As String, v As Variant, n As Long, nMax As Long, nPari As Long, nStesso As Long, sBest As String
    sProp = "": sNota = ""
    p = InStr(1, sConn, "DATABASE=", 1)
    If p <> 1 And p <> 2 Then Risolvi = "ALTRO_TIPO": sNota = "non è un collegamento ad Access": Exit Function
    sP = Mid$(sConn, p + 9): If InStr(sP, ";") > 0 Then sP = Left$(sP, InStr(sP, ";") - 1)
    If dTab.Exists(sP) Then
        If dTab(sP).Exists(sSrc) Then If Len(dTab(sP)(sSrc)) = 0 Then sProp = sP: Risolvi = "LINK_OK": Exit Function
    ElseIf FuoriAlbero(sP, sSrc) Then
        sProp = sP: Risolvi = "ESTERNO": sNota = "funziona, ma il proprietario è fuori dall'albero"
        If dLoc.Exists(sSrc) Then sNota = sNota & "; la stessa tabella è anche in " & SoloFile(dLoc(sSrc).Keys()(0))
        Exit Function
    End If
    If Not dLoc.Exists(sSrc) Then Risolvi = "SENZA_PROPRIETARIO": sNota = "nessun database dell'albero contiene la tabella": Exit Function
    'stesso file in un'altra cartella: vince quello con più cartelle finali uguali
    nMax = -1
    For Each v In dLoc(sSrc).Keys
        If StrComp(v, sCli, 1) <> 0 Then
            If StrComp(SoloFile(v), SoloFile(sP), 1) = 0 Then
                nStesso = nStesso + 1: n = CodaUguale(v, sP)
                If n > nMax Then
                    nMax = n: nPari = 1: sBest = v
                ElseIf n = nMax Then
                    nPari = nPari + 1
                End If
            End If
        End If
    Next
    If nStesso > 0 And nPari = 1 Then
        sProp = sBest: Risolvi = "DA_RICREARE": sNota = "il proprietario è stato spostato"
    Else
        Risolvi = "DA_DECIDERE"
        For Each v In dLoc(sSrc).Keys
            If StrComp(v, sCli, 1) <> 0 Then sNota = sNota & IIf(Len(sNota) > 0, "; ", "") & SoloFile(v)
        Next
        If Len(sNota) = 0 Then
            Risolvi = "SENZA_PROPRIETARIO": sNota = "la tabella esiste solo in questo stesso database"
        Else
            sNota = Left$("possibili proprietari: " & sNota, 255)
        End If
    End If
End Function

Private Function HaContenitore(db As Object, ByVal sNome As String) As Boolean
    Dim c As Object
    For Each c In db.Containers
        If StrComp(c.Name, sNome, 1) = 0 Then HaContenitore = True: Exit Function
    Next
End Function

Private Function FuoriAlbero(ByVal sP As String, ByVal sT As String) As Boolean
    Dim db As Object, o As Object, d As Object
    If Not dFuori.Exists(sP) Then
        Set d = Diz()
        On Error Resume Next
        If Len(sP) > 0 Then
            If Len(Dir$(sP)) > 0 Then
                Set db = DBEngine.OpenDatabase(sP, False, True)
                If Not db Is Nothing Then
                    For Each o In db.TableDefs
                        If Len(o.Connect) = 0 Then d(o.Name) = 1
                    Next
                    db.Close
                End If
            End If
        End If
        On Error GoTo 0
        dFuori.Add sP, d
    End If
    FuoriAlbero = dFuori(sP).Exists(sT)
End Function

Private Function CodaUguale(ByVal a As String, ByVal b As String) As Long
    Dim x As Variant, y As Variant, i As Long
    x = Split(a, "\"): y = Split(b, "\")
    Do While i <= UBound(x) And i <= UBound(y)
        If StrComp(x(UBound(x) - i), y(UBound(y) - i), 1) <> 0 Then Exit Do
        i = i + 1
    Loop
    CodaUguale = i
End Function

Private Function EGestore(ByVal s As String) As Boolean
    s = UCase$(SoloFile(s))
    EGestore = (Left$(s, 3) = "GE_") Or (s Like "*_GE.*") Or (s Like "*_GESTIONE.*")
End Function

Private Function Peso(ByVal s As String, ByVal sMaster As String) As Long
    Peso = IIf(Escluso(SoloFile(s), Split(sMaster, ";")), 0, IIf(EGestore(s), 200, 100))
End Function

'Lettere iniziali in comune tra il nome dell'oggetto e il database: a parità di peso decide il nome
Private Function Uguali(ByVal sOgg As String, ByVal sDb As String) As Long
    Dim i As Long
    sDb = SoloFile(sDb): If EGestore(sDb) Then sDb = Mid$(sDb, 4)
    For i = 1 To Len(sOgg)
        If i > Len(sDb) Or i > 60 Then Exit For
        If StrComp(Mid$(sOgg, i, 1), Mid$(sDb, i, 1), 1) <> 0 Then Exit For
        Uguali = i
    Next
End Function

Private Function Ruolo(ByVal s As String, dUsati As Object, ByVal nLink As Long, ByVal sMaster As String) As String
    If Escluso(SoloFile(s), Split(sMaster, ";")) Then
        Ruolo = "MASTER"
    ElseIf EGestore(s) Then
        Ruolo = IIf(dUsati.Exists(s), "GESTORE+PROPRIETARIO", "GESTORE")
    ElseIf dUsati.Exists(s) Then
        Ruolo = "PROPRIETARIO"
    Else
        Ruolo = IIf(nLink > 0, "CLIENTE", "SENZA COLLEGAMENTI")
    End If
End Function

'Tabella con cui lavora un oggetto del proprietario
Private Function TabellaDi(ByVal sTipo As String, ByVal sNome As String, ByVal sDb As String, sLegame As String) As String
    Dim d As Object, w As Variant, k As Variant, n As Long
    Set d = Diz()
    If sTipo = "QUERY" Then
        TabelleUsate dQry(sDb)(sNome), sDb, d, 1
    ElseIf sTipo = "FORMS" Or sTipo = "REPORTS" Then
        For Each w In dSq(sDb).Keys
            If StrComp(w, "~sq_" & IIf(sTipo = "FORMS", "f", "r") & sNome, 1) = 0 _
               Or InStr(1, w, "~sq_" & IIf(sTipo = "FORMS", "c", "d") & sNome & "~sq_", 1) = 1 Then TabelleUsate dSq(sDb)(w), sDb, d, 1
        Next
    End If
    If d.Count > 0 Then TabellaDi = d.Keys()(0): sLegame = "SQL": Exit Function
    For Each k In dTab(sDb).Keys      'altrimenti la tabella il cui nome è scritto nel nome dell'oggetto
        If Len(k) > n And InStr(1, sNome, k, 1) > 0 Then n = Len(k): TabellaDi = k: sLegame = "NOME"
    Next
    If n > 0 Then Exit Function
    'schema dei nomi (regola 2.3): T<NN> dell'oggetto = tabella Tbl<NN> dello stesso microprogetto
    sTipo = CodNome(sNome): If Len(sTipo) = 0 Then Exit Function
    n = InStr(1, sNome, sTipo & "_T", 1): If n = 0 Then Exit Function
    sTipo = Mid$(sNome, n, Len(sTipo) + 2) & "bl" & Mid$(sNome, n + Len(sTipo) + 2, 2)
    If Not (Right$(sTipo, 2) Like "##") Then Exit Function
    For Each k In dTab(sDb).Keys
        If InStr(1, k, sTipo & "_", 1) > 0 Then TabellaDi = k: sLegame = "T" & Right$(sTipo, 2): Exit Function
    Next
End Function

Private Sub TabelleUsate(ByVal sSql As String, ByVal sDb As String, dEsito As Object, ByVal nLiv As Integer)
    Dim v As Variant
    If nLiv > LIV_MAX Then Exit Sub
    For Each v In NAVPROG_Riferimenti_pf(sSql, dNomi).Keys
        If dTab(sDb).Exists(v) Then
            dEsito(v) = 1
        ElseIf dQry(sDb).Exists(v) Then
            TabelleUsate dQry(sDb)(v), sDb, dEsito, nLiv + 1
        End If
    Next
End Sub

Private Sub Mancanti(ByVal s As String, ByVal sSql As String, ByVal sChi As String, dManca As Object)
    Dim v As Variant
    For Each v In NAVPROG_Riferimenti_pf(sSql, dNomi).Keys
        If Not dTab(s).Exists(v) And Not dQry(s).Exists(v) And Not dManca.Exists(v) Then dManca(v) = sChi
    Next
End Sub

'Prima tabella che manca al cliente e che nessuno può fornire
Private Function SenzaArchivio(ByVal sQ As String, ByVal sP As String, ByVal sCli As String, ByVal nLiv As Integer) As String
    Dim v As Variant, r As String
    If nLiv > LIV_MAX Then Exit Function
    For Each v In NAVPROG_Riferimenti_pf(dQry(sP)(sQ), dNomi).Keys
        If Not dTab(sCli).Exists(v) And Not dQry(sCli).Exists(v) Then
            If dQry(sP).Exists(v) Then
                r = SenzaArchivio(v, sP, sCli, nLiv + 1)
            ElseIf Not dProp.Exists(v) Then
                r = v
                If dLoc.Exists(v) Then If dLoc(v).Count = 1 Then r = ""
            End If
            If Len(r) > 0 Then SenzaArchivio = r: Exit Function
        End If
    Next
End Function

'Nomi di tabelle e query usati in una istruzione SQL, cercati solo dove si leggono le tabelle
Public Function NAVPROG_Riferimenti_pf(ByVal sSql As String, dN As Object) As Object
    Dim d As Object, i As Long, j As Long, n As Long, ch As String, tok As String, bPar As Boolean
    Dim bDentro As Boolean, bInsert As Boolean, bOn As Boolean
    Set d = Diz(): n = Len(sSql): i = 1
    Do While i <= n
        ch = Mid$(sSql, i, 1): tok = "": bPar = False
        If ch = "[" Then
            j = InStr(i, sSql, "]"): If j = 0 Then Exit Do
            tok = Mid$(sSql, i + 1, j - i - 1): i = j + 1: bPar = True
        ElseIf ch = """" Or ch = "'" Then
            j = InStr(i + 1, sSql, ch): If j = 0 Then Exit Do
            i = j + 1
        ElseIf ch Like "[A-Za-z_]" Then
            j = i
            Do While j <= n
                If Not (Mid$(sSql, j, 1) Like "[A-Za-z0-9_]") Then Exit Do
                j = j + 1
            Loop
            If j = i Then j = i + 1
            tok = Mid$(sSql, i, j - i): i = j
        Else
            If ch = "," And bOn Then bDentro = True: bOn = False
            i = i + 1
        End If
        If Len(tok) > 0 Then
            If bPar Then
                If bDentro And dN.Exists(tok) Then d(tok) = 1
            Else
                Select Case UCase$(tok)
                    Case "FROM", "JOIN", "UPDATE": bDentro = True: bOn = False
                    Case "INSERT": bInsert = True
                    Case "INTO": bDentro = bInsert: bInsert = False
                    Case "ON": bDentro = False: bOn = True
                    Case "SELECT", "WHERE", "GROUP", "ORDER", "HAVING", "SET", "UNION", "WITH", "VALUES", "PIVOT": bDentro = False: bOn = False
                    Case Else: If bDentro And dN.Exists(tok) Then d(tok) = 1
                End Select
            End If
        End If
    Loop
    Set NAVPROG_Riferimenti_pf = d
End Function

Private Sub ScriviLink(db As Object, ByVal nProg As Long, ByVal sCli As String, ByVal sNome As String, ByVal sSrc As String, _
                       ByVal sConn As String, ByVal sE As String, ByVal sProp As String, ByVal sNota As String)
    Dim rs As Object
    Set rs = db.OpenRecordset("Msys_TB99_Tbl12_LINK", 2)
    rs.AddNew
    rs!ID_PROG = nProg: rs!CLIENTE_s = sCli: rs!CLIENTE_DB_s = SoloFile(sCli): rs!NOME_LINK_s = sNome
    If Len(sSrc) > 0 Then rs!TABELLA_ORIGINE_s = sSrc
    If Len(sConn) > 0 Then rs!PRIMA_s = Left$(sConn, 255)
    rs!ESITO_s = sE: rs!Scel_b = (sE = "DA_RICREARE")     'le mancanze sono proposte: le attiva l'utente (R2)
    If Len(sProp) > 0 Then rs!PROPRIETARIO_s = sProp: rs!PROPR_DB_s = SoloFile(sProp)
    If Len(sNota) > 0 Then rs!NOTA_s = Left$(sNota, 255)
    rs.Update: rs.Close
End Sub

Private Sub ScriviCliente(db As Object, ByVal nProg As Long, ByVal sCli As String, ByVal sTipo As String, ByVal sNome As String, _
                          ByVal sProp As String, ByVal sE As String, ByVal sNota As String)
    Dim rs As Object
    Set rs = db.OpenRecordset("Msys_TB99_Tbl14_CLIENTI", 2)
    rs.AddNew
    rs!ID_PROG = nProg: rs!CLIENTE_s = sCli: rs!CLIENTE_DB_s = SoloFile(sCli)
    rs!TIPO_OGGETTO_s = sTipo: rs!NOME_OGGETTO_s = sNome: rs!PROPRIETARIO_s = sProp: rs!PROPR_DB_s = SoloFile(sProp): rs!ESITO_s = sE
    If Len(sNota) > 0 Then rs!NOTA_s = Left$(sNota, 255)
    rs.Update: rs.Close
End Sub

'#02# ================================================== ricrea i collegamenti e invia le query mancanti
'Restituisce quanti collegamenti e query sono stati sistemati, -1 se non è stato possibile
Public Function NAVPROG_Sistema_pf(ByVal sDb As String) As Long
    Dim dbQ As Object, db As Object, rs As Object, bMio As Boolean, sBk As String, sErr As String, sErrori As String
    Dim nOk As Long, nKo As Long, bOk As Boolean, sW As String
    On Error GoTo ERRORE
    NAVPROG_Sistema_pf = -1
    Set dbQ = CurrentDb
    sW = " WHERE CLIENTE_s='" & Apici(sDb) & "' AND ESITO_s "
    If Len(Dir$(sDb)) = 0 Then m_Esito = "Database non trovato: " & sDb: Exit Function
    bMio = (StrComp(sDb, dbQ.Name, 1) = 0)
    If Not bMio Then
        Set db = DBEngine.OpenDatabase(sDb, True, False)      'se qualcuno lo sta usando ci si ferma qui
        db.Close: Set db = Nothing
    End If
    sBk = Copia(sDb)
    If bMio Then Set db = dbQ Else Set db = DBEngine.OpenDatabase(sDb, True, False)

    Set rs = dbQ.OpenRecordset("SELECT * FROM Msys_TB99_Tbl12_LINK" & sW & "In ('DA_RICREARE','DA_CREARE') AND SCEL_b=True", 2)
    Do Until rs.EOF
        sErr = ""
        bOk = CreaLink(db, rs!NOME_LINK_s, rs!TABELLA_ORIGINE_s, rs!PROPRIETARIO_s, sErr)
        rs.Edit
        If bOk Then
            nOk = nOk + 1: rs!ESITO_s = "LINK_OK": rs!PRIMA_s = Left$(";DATABASE=" & rs!PROPRIETARIO_s, 255)
        Else
            nKo = nKo + 1: rs!ESITO_s = "ERRORE": rs!NOTA_s = Left$(sErr, 255)
            sErrori = sErrori & vbCrLf & rs!NOME_LINK_s & ": " & sErr
        End If
        rs.Update: rs.MoveNext
    Loop
    rs.Close
    Set rs = dbQ.OpenRecordset("SELECT * FROM Msys_TB99_Tbl14_CLIENTI" & sW & "='DA_INVIARE' AND SCEL_b=True", 2)
    Do Until rs.EOF
        sErr = ""
        bOk = InviaQuery(db, rs!NOME_OGGETTO_s, rs!PROPRIETARIO_s, sErr, 1)
        rs.Edit
        If bOk Then
            nOk = nOk + 1: rs!ESITO_s = "INVIATO"
        Else
            nKo = nKo + 1: rs!ESITO_s = "ERRORE": rs!NOTA_s = Left$(sErr, 255)
            sErrori = sErrori & vbCrLf & rs!NOME_OGGETTO_s & ": " & sErr
        End If
        rs.Update: rs.MoveNext
    Loop
    rs.Close
    If bMio Then Application.RefreshDatabaseWindow Else db.Close
    NAVPROG_Ricalcola_pf sDb
    If nKo > 0 Then dbQ.Execute "UPDATE Msys_TB99_Tbl11_DATABASE SET STATO_s='Con errori' WHERE PERCORSO_s='" & Apici(sDb) & "'", 128
    m_Esito = SoloFile(sDb) & ": sistemati " & nOk & ", errori " & nKo & sErrori
    Storico sDb, "Sistema", m_Esito, sBk
    Scrivi "NAVPROG_Sistema_pf", "02.99", IIf(nKo = 0, "OK", "AVVISO"), m_Esito & " - backup: " & sBk
    NAVPROG_Sistema_pf = nOk
    Exit Function
ERRORE:
    m_Esito = SoloFile(sDb) & ": errore " & Err.Number & ": " & Err.Description
    On Error Resume Next
    If Not bMio And Not db Is Nothing Then db.Close
    Storico sDb, "Sistema", m_Esito, sBk
    Scrivi "NAVPROG_Sistema_pf", "02.90", "ERRORE", m_Esito
End Function

'Riconta il lavoro da fare di un database dopo un cambio
Public Sub NAVPROG_Ricalcola_pf(ByVal sDb As String)
    Dim rs As Object, w As String
    w = "CLIENTE_s='" & Apici(sDb) & "' AND "
    Set rs = CurrentDb.OpenRecordset("SELECT * FROM Msys_TB99_Tbl11_DATABASE WHERE PERCORSO_s='" & Apici(sDb) & "'", 2)
    If Not rs.EOF Then
        rs.Edit
        rs!LINK_OK_n = DCount("*", "Msys_TB99_Tbl12_LINK", w & "ESITO_s='LINK_OK'")
        rs!DA_RICREARE_n = DCount("*", "Msys_TB99_Tbl12_LINK", w & "ESITO_s='DA_RICREARE'")
        rs!DA_CREARE_n = DCount("*", "Msys_TB99_Tbl12_LINK", w & "ESITO_s='DA_CREARE'")
        rs!QUERY_n = DCount("*", "Msys_TB99_Tbl14_CLIENTI", w & "ESITO_s='DA_INVIARE'")
        rs!DA_DECIDERE_n = DCount("*", "Msys_TB99_Tbl12_LINK", w & "ESITO_s='DA_DECIDERE'")
        rs!SENZA_PROPR_n = DCount("*", "Msys_TB99_Tbl12_LINK", w & "ESITO_s='SENZA_PROPRIETARIO'")
        rs!ATTIVI_n = DCount("*", "Msys_TB99_Tbl12_LINK", w & "ESITO_s='DA_CREARE' AND SCEL_b=True") + DCount("*", "Msys_TB99_Tbl14_CLIENTI", w & "ESITO_s='DA_INVIARE' AND SCEL_b=True")
        rs!STATO_s = IIf(rs!DA_RICREARE_n + rs!ATTIVI_n > 0, "Da sistemare", IIf(rs!DA_DECIDERE_n + rs!SENZA_PROPR_n > 0, "Da decidere", IIf(rs!DA_CREARE_n + rs!QUERY_n > 0, "Con proposte", "A posto")))
        rs.Update
    End If
    rs.Close
    'la pagina Microprogetti segue le stesse scelte
    CurrentDb.Execute "UPDATE Msys_TB99_Tbl22_SERVIZI_CLIENTE AS S INNER JOIN Msys_TB99_Tbl14_CLIENTI AS C ON (S.CLIENTE_s=C.CLIENTE_s) AND (S.NOME_OGGETTO_s=C.NOME_OGGETTO_s) AND (S.TIPO_OGGETTO_s=C.TIPO_OGGETTO_s) " & _
        "SET S.SCEL_b=C.SCEL_b, S.ESITO_s=IIf(C.ESITO_s='INVIATO','PRESENTE',S.ESITO_s) WHERE S.CLIENTE_s='" & Apici(sDb) & "' AND C.ESITO_s In ('DA_INVIARE','INVIATO')", 128
    Set rs = CurrentDb.OpenRecordset("SELECT * FROM Msys_TB99_Tbl21_CLIENTI_COD WHERE CLIENTE_s='" & Apici(sDb) & "'", 2)
    Do Until rs.EOF
        w = "CLIENTE_s='" & Apici(sDb) & "' AND COD_s='" & rs!COD_s & "' AND "
        rs.Edit
        rs!PRESENTI_n = DCount("*", "Msys_TB99_Tbl22_SERVIZI_CLIENTE", w & "ESITO_s In ('PRESENTE','DIVERSO')")
        rs!MANCANTI_n = DCount("*", "Msys_TB99_Tbl22_SERVIZI_CLIENTE", w & "ESITO_s Not In ('PRESENTE','DIVERSO')")
        rs.Update: rs.MoveNext
    Loop
    rs.Close
End Sub

'Crea il nuovo collegamento con un nome provvisorio e solo dopo toglie il vecchio
Private Function CreaLink(db As Object, ByVal sNome As String, ByVal sSrc As String, ByVal sProp As String, sErr As String) As Boolean
    Dim t As Object, o As Object, bVecchio As Boolean
    Const tmp As String = "zzLINK_PROVVISORIO"
    On Error GoTo ERRORE
    If Len(Dir$(sProp)) = 0 Then sErr = "proprietario non trovato: " & sProp: Exit Function
    db.TableDefs.Refresh
    For Each o In db.TableDefs
        If StrComp(o.Name, sNome, 1) = 0 Then
            If Len(o.Connect) = 0 Then sErr = "nel cliente c'è una tabella locale con questo nome": Exit Function
            bVecchio = True
        End If
    Next
    Set o = Nothing
    Set t = db.CreateTableDef(tmp)
    t.Connect = ";DATABASE=" & sProp: t.SourceTableName = sSrc
    db.TableDefs.Append t
    If bVecchio Then db.TableDefs.Delete sNome
    db.TableDefs(tmp).Name = sNome
    db.TableDefs.Refresh
    CreaLink = True
    Exit Function
ERRORE:
    sErr = Err.Description
    On Error Resume Next
    db.TableDefs.Delete tmp
End Function

Private Function InviaQuery(db As Object, ByVal sNome As String, ByVal sOrig As String, sErr As String, ByVal nLiv As Integer) As Boolean
    Dim dbO As Object, o As Object, rs As Object, d As Object, v As Variant, sSql As String, bMio As Boolean, bOk As Boolean, sP As String, sS As String
    On Error GoTo ERRORE
    If Esiste(db, sNome) Then InviaQuery = True: Exit Function
    If nLiv > LIV_MAX Then sErr = "troppe query concatenate": Exit Function
    bMio = (StrComp(sOrig, CurrentDb.Name, 1) = 0)
    If bMio Then Set dbO = CurrentDb Else Set dbO = DBEngine.OpenDatabase(sOrig, False, True)
    sSql = dbO.QueryDefs(sNome).sql
    Set d = Diz()
    Set rs = CurrentDb.OpenRecordset("SELECT DISTINCT NOME_LINK_s FROM Msys_TB99_Tbl12_LINK", 4)
    Do Until rs.EOF: d(CStr(rs!NOME_LINK_s)) = "L": rs.MoveNext: Loop
    rs.Close
    For Each o In dbO.TableDefs: d(o.Name) = IIf(Len(o.Connect) = 0, "T", "L"): Next
    For Each o In dbO.QueryDefs: d(o.Name) = "Q": Next
    If Not bMio Then dbO.Close
    For Each v In NAVPROG_Riferimenti_pf(sSql, d).Keys
        If Not Esiste(db, v) Then
            If d(v) = "Q" Then
                bOk = InviaQuery(db, v, sOrig, sErr, nLiv + 1)
            Else
                sP = "": sS = v
                If d(v) = "T" Then
                    sP = sOrig
                Else
                    Set rs = CurrentDb.OpenRecordset("SELECT PROPRIETARIO_s, TABELLA_ORIGINE_s FROM Msys_TB99_Tbl12_LINK WHERE NOME_LINK_s='" & Apici(v) & "' AND ESITO_s In ('LINK_OK','DA_RICREARE','DA_CREARE')", 4)
                    If Not rs.EOF Then sP = rs!PROPRIETARIO_s: sS = rs!TABELLA_ORIGINE_s
                    rs.Close
                End If
                bOk = CreaLink(db, v, sS, sP, sErr)
            End If
            If Not bOk Then sErr = "manca " & v & " (" & sErr & ")": Exit Function
        End If
    Next
    db.CreateQueryDef sNome, sSql
    db.QueryDefs.Refresh
    InviaQuery = True
    Exit Function
ERRORE:
    sErr = Err.Description
End Function

Private Function Esiste(db As Object, ByVal sNome As String) As Boolean
    Dim s As String
    On Error Resume Next
    s = db.TableDefs(sNome).Name
    If Len(s) = 0 Then Err.Clear: s = db.QueryDefs(sNome).Name
    Esiste = (Len(s) > 0)
End Function

'#03# ============================ aggiorna le tre tabelle del catalogo TB99 con ciò che è stato trovato
'Aggiorna i percorsi delle righe esistenti e aggiunge le nuove, disattivate. Non cancella righe.
Public Function NAVPROG_AllineaCatalogo_pf() As Long
    Dim db As Object, ws As Object, rs As Object, r2 As Object, dF As Object, v As Variant, bTrans As Boolean, sBk As String, sT As Variant
    Dim nAgg As Long, nNo As Long, nNuovi As Long, nOgg As Long, nCli As Long, sF As String
    On Error GoTo ERRORE
    NAVPROG_AllineaCatalogo_pf = -1
    Set db = CurrentDb: Set ws = DBEngine.Workspaces(0)
    If DCount("*", "Msys_TB99_Tbl11_DATABASE") = 0 Then m_Esito = "Premi prima Esplora l'albero.": Exit Function
    If InStr(1, db.Name, NAVPROG_Radice_pf(), 1) <> 1 Then m_Esito = "Il catalogo TB99 riguarda solo il progetto che contiene TB99 (MSYS).": Exit Function
    sBk = Copia(db.Name)
    ws.BeginTrans: bTrans = True

    '03.1 collegamenti già a catalogo: nuovo percorso del proprietario
    Set rs = db.OpenRecordset("SELECT * FROM Msys_TB99_LINK", 2)
    Do Until rs.EOF
        sF = ""
        Set r2 = db.OpenRecordset("SELECT PROPRIETARIO_s FROM Msys_TB99_Tbl12_LINK WHERE NOME_LINK_s='" & Apici(rs!Name) & _
            "' AND ESITO_s In ('LINK_OK','DA_RICREARE') ORDER BY IIf(CLIENTE_s='" & Apici(db.Name) & "',0,1)", 4)
        If Not r2.EOF Then sF = r2!PROPRIETARIO_s
        r2.Close
        rs.Edit
        If Len(sF) > 0 Then
            If StrComp(rs!Database_s & rs!Database, sF, 1) <> 0 Then
                nAgg = nAgg + 1
                rs!Connect = ";DATABASE=" & sF: rs!Database = SoloFile(sF): rs!Database_s = SoloCartella(sF): rs!DATAAGG_d = Now
            End If
            rs!Verifica_s = "OK"
        Else
            nNo = nNo + 1: rs!Verifica_s = "NON_TROVATO"
        End If
        rs.Update: rs.MoveNext
    Loop
    rs.Close

    '03.2 oggetti e destinazioni: la cartella nuova, se il file nell'albero è uno solo
    Set dF = Diz()
    Set rs = db.OpenRecordset("SELECT PERCORSO_s, Database_s FROM Msys_TB99_Tbl11_DATABASE", 4)
    Do Until rs.EOF
        dF(CStr(rs!Database_s)) = IIf(dF.Exists(CStr(rs!Database_s)), "", SoloCartella(rs!PERCORSO_s))
        rs.MoveNext
    Loop
    rs.Close
    For Each sT In Array("Msys_TB99_LINK_Object", "Msys_TB99_LINK_PATH_DB")
        For Each v In dF.Keys
            If Len(dF(v)) > 0 Then
                db.Execute "UPDATE [" & sT & "] SET Database_s='" & Apici(dF(v)) & "' WHERE [Database]='" & Apici(v) & "' AND Database_s<>'" & Apici(dF(v)) & "'", 128
                nAgg = nAgg + db.RecordsAffected
            End If
        Next
    Next

    '03.3 collegamenti, oggetti e clienti nuovi
    Set rs = db.OpenRecordset("SELECT L.NOME_LINK_s, First(L.PROPRIETARIO_s) AS P FROM Msys_TB99_Tbl12_LINK AS L LEFT JOIN Msys_TB99_LINK AS C ON L.NOME_LINK_s=C.[Name] " & _
        "WHERE C.[Name] Is Null AND L.ESITO_s In ('LINK_OK','DA_RICREARE') GROUP BY L.NOME_LINK_s", 4)
    Do Until rs.EOF
        db.Execute "INSERT INTO Msys_TB99_LINK ([Name],[Type],[Connect],[Database],Database_s,TIPO_OGGETTO_s,COD_PROGETTO_s,COD_SUB_PROGETTO_s,Verifica_s,DATAINS_d,DATAAGG_d) VALUES ('" & _
            Apici(rs!NOME_LINK_s) & "',6,';DATABASE=" & Apici(rs!p) & "','" & Apici(SoloFile(rs!p)) & "','" & Apici(SoloCartella(rs!p)) & "','TABLES_LINK','MSys_TB99_LINK','" & _
            Apici(Left$(Replace(SoloFile(rs!p), ".mdb", "", 1, -1, 1), 50)) & "','OK',Now(),Now())", 128
        nNuovi = nNuovi + 1
        rs.MoveNext
    Loop
    rs.Close
    'solo gli oggetti che stanno nello stesso database della tabella vera (regola del catalogo, 15/11/2026)
    db.Execute "INSERT INTO Msys_TB99_LINK_Object ([Name],NOME_OGGETTO_s,TIPO_OGGETTO_s,[Database],Database_s,Scel_b,DATAINS_d,DATAAGG_d) " & _
        "SELECT C.[Name],O.NOME_OGGETTO_s,O.TIPO_OGGETTO_s,C.[Database],C.Database_s,False,Now(),Now() " & _
        "FROM (Msys_TB99_Tbl13_OGGETTI AS O INNER JOIN Msys_TB99_LINK AS C ON O.TABELLA_s=C.[Name] AND O.PROPR_DB_s=C.[Database]) " & _
        "LEFT JOIN Msys_TB99_LINK_Object AS X ON O.NOME_OGGETTO_s=X.NOME_OGGETTO_s AND O.TIPO_OGGETTO_s=X.TIPO_OGGETTO_s WHERE X.ID_OBJ Is Null", 128
    nOgg = db.RecordsAffected
    Set rs = db.OpenRecordset("SELECT DISTINCT O.ID_OBJ, L.CLIENTE_s FROM Msys_TB99_LINK_Object AS O INNER JOIN Msys_TB99_Tbl12_LINK AS L ON O.[Name]=L.NOME_LINK_s " & _
        "WHERE L.ESITO_s In ('LINK_OK','DA_RICREARE') AND L.CLIENTE_DB_s Like 'GE_*'", 4)
    Do Until rs.EOF
        If DCount("*", "Msys_TB99_LINK_PATH_DB", "ID_OBJ=" & rs!ID_OBJ & " AND [Database]='" & Apici(SoloFile(rs!CLIENTE_s)) & "'") = 0 Then
            db.Execute "INSERT INTO Msys_TB99_LINK_PATH_DB (ID_OBJ,[Database],Database_s,Scel_b,Esito_s,Nota_s,DATAINS_d) VALUES (" & rs!ID_OBJ & ",'" & _
                Apici(SoloFile(rs!CLIENTE_s)) & "','" & Apici(SoloCartella(rs!CLIENTE_s)) & "',False,'DA_ATTIVARE','trovato dal navigatore',Now())", 128
            nCli = nCli + 1
        End If
        rs.MoveNext
    Loop
    rs.Close
    ws.CommitTrans: bTrans = False
    m_Esito = "Catalogo TB99 aggiornato. Percorsi corretti: " & nAgg & "   Nuovi collegamenti: " & nNuovi & "   Nuovi oggetti: " & nOgg & _
        "   Nuovi clienti: " & nCli & "   Collegamenti non trovati: " & nNo
    Storico db.Name, "Aggiorna catalogo", m_Esito, sBk
    Scrivi "NAVPROG_AllineaCatalogo_pf", "03.99", "OK", m_Esito
    NAVPROG_AllineaCatalogo_pf = nAgg + nNuovi
    Exit Function
ERRORE:
    m_Esito = "Catalogo non aggiornato, tutto è rimasto com'era. Errore " & Err.Number & ": " & Err.Description
    If bTrans Then ws.Rollback
    Scrivi "NAVPROG_AllineaCatalogo_pf", "03.90", "ERRORE", m_Esito
End Function

'#04# =========================================================================== ripristino
Public Function NAVPROG_Ripristina_pf(ByVal sDb As String, ByVal sBk As String) As Boolean
    Dim db As Object, sOra As String
    On Error GoTo ERRORE
    If StrComp(sDb, CurrentDb.Name, 1) = 0 Then m_Esito = "Questo è TB99, che adesso è aperto: chiudilo e ricopia a mano il backup:" & vbCrLf & sBk: Exit Function
    If Len(sBk) = 0 Then m_Esito = "Questa operazione non ha un backup.": Exit Function
    If Len(Dir$(sBk)) = 0 Then m_Esito = "Backup non trovato: " & sBk: Exit Function
    If Len(Dir$(sDb)) > 0 Then
        Set db = DBEngine.OpenDatabase(sDb, True, False): db.Close
        sOra = Copia(sDb)
    End If
    FileCopy sBk, sDb
    NAVPROG_Ripristina_pf = True
    m_Esito = "Ripristinato: " & sDb
    Storico sDb, "Ripristina", m_Esito, sOra
    Scrivi "NAVPROG_Ripristina_pf", "04.99", "OK", m_Esito & " da " & sBk
    Exit Function
ERRORE:
    m_Esito = "Ripristino non riuscito. Errore " & Err.Number & ": " & Err.Description
    Scrivi "NAVPROG_Ripristina_pf", "04.90", "ERRORE", m_Esito
End Function

'#05# ====================================== proprietario scelto a mano per un collegamento da decidere
Public Function NAVPROG_Assegna_pf(ByVal nIdLink As Long, ByVal sProp As String) As Boolean
    Dim db As Object, o As Object, rs As Object, bOk As Boolean, sCli As String
    On Error GoTo ERRORE
    Set rs = CurrentDb.OpenRecordset("SELECT * FROM Msys_TB99_Tbl12_LINK WHERE ID_LINK=" & nIdLink, 2)
    If rs.EOF Then m_Esito = "Collegamento non trovato.": Exit Function
    Set db = DBEngine.OpenDatabase(sProp, False, True)
    For Each o In db.TableDefs
        If StrComp(o.Name, rs!TABELLA_ORIGINE_s, 1) = 0 And Len(o.Connect) = 0 Then bOk = True
    Next
    db.Close
    If Not bOk Then m_Esito = SoloFile(sProp) & " non contiene la tabella " & rs!TABELLA_ORIGINE_s & ".": rs.Close: Exit Function
    sCli = rs!CLIENTE_s
    rs.Edit
    rs!PROPRIETARIO_s = sProp: rs!PROPR_DB_s = SoloFile(sProp): rs!ESITO_s = "DA_RICREARE": rs!Scel_b = True: rs!NOTA_s = "proprietario scelto a mano"
    rs.Update: rs.Close
    NAVPROG_Ricalcola_pf sCli
    m_Esito = "Proprietario assegnato. Ora premi Sistema il selezionato su " & SoloFile(sCli) & "."
    NAVPROG_Assegna_pf = True
    Exit Function
ERRORE:
    m_Esito = "Errore " & Err.Number & ": " & Err.Description
End Function

'#06# ======================================================== gestore delle cartelle: cartella master
'Sceglie la cartella da esplorare. Se contiene TB99 si salva relativa, così vale a casa e in ufficio.
Public Function NAVPROG_CartellaMaster_pf(ByVal sCart As String, Optional ByVal sCod As String = "") As Boolean
    Dim db As Object, rs As Object, fso As Object, sRel As String, sQui As String, nId As Long, sEscl As String
    On Error GoTo ERRORE
    Set db = CurrentDb: Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(sCart) Then m_Esito = "Cartella non trovata: " & sCart: Exit Function
    If fso.GetFolder(sCart).IsRootFolder Then m_Esito = "Scegli la cartella di un progetto, non un disco intero.": Exit Function
    If Right$(sCart, 1) = "\" Then sCart = Left$(sCart, Len(sCart) - 1)
    sRel = sCart: sQui = CurrentProject.Path
    If InStr(1, sQui & "\", sCart & "\", 1) = 1 Then
        sRel = ""
        Do While StrComp(sQui, sCart, 1) <> 0
            sRel = sRel & IIf(Len(sRel) > 0, "\", "") & ".."
            sQui = fso.GetParentFolderName(sQui)
        Loop
        If Len(sRel) = 0 Then sRel = "."
    End If
    Set rs = db.OpenRecordset("SELECT * FROM Msys_TB99_Tbl10_PROGETTI ORDER BY ID_PROG", 2)
    If Not rs.EOF Then sEscl = Nz(rs!ESCLUDI_s, "")
    If InStr(1, sEscl, "_BAK_", 1) = 0 Then sEscl = sEscl & ";*_BAK_*"
    rs.FindFirst "CARTELLA_s='" & Apici(sRel) & "'"
    If rs.NoMatch Then
        rs.AddNew
        rs!PROGETTO_s = Left$(IIf(Len(sCod) > 0, sCod, fso.GetFileName(sCart)), 50): rs!CARTELLA_s = sRel: rs!ESCLUDI_s = sEscl
        'cartella a livelli (08_LOTT): gli oggetti si chiamano P08_<micro>_...
        If fso.GetFileName(sCart) Like "##_*" Then rs!PREFISSI_s = "P" & Left$(fso.GetFileName(sCart), 2)
        rs.Update: rs.Bookmark = rs.LastModified
    End If
    nId = rs!ID_PROG: rs.Close
    db.Execute "UPDATE Msys_TB99_Tbl10_PROGETTI SET ATTIVO_b=(ID_PROG=" & nId & ")", 128
    m_Esito = "Cartella master: " & sCart
    Scrivi "NAVPROG_CartellaMaster_pf", "06.99", "OK", m_Esito
    NAVPROG_CartellaMaster_pf = True
    Exit Function
ERRORE:
    m_Esito = "Errore " & Err.Number & ": " & Err.Description
End Function

'#08# ============================================================ servizio per gli altri programmi
'Un altro progetto (LOTTO, CONDOMINIO, ...) chiama questa funzione e passa la sua cartella: TB99 la legge,
'la tiene in memoria con il suo codice e apre il navigatore. Restituisce l'esito. Non modifica i database letti.
Public Function TB99_Servizio_pf(ByVal sCart As String, Optional ByVal sCod As String = "", Optional ByVal bMostra As Boolean = True) As String
    If NAVPROG_CartellaMaster_pf(sCart, sCod) Then NAVPROG_Censisci_pf
    TB99_Servizio_pf = m_Esito
    If bMostra Then NAVFRM_Progetto_pf
End Function

'#07# =============================================================== microprogetti
'Per ogni codice (DF01, TB12, ...): tabelle fisiche, oggetti di servizio, clienti. Si chiama a lettura finita.
Private Sub Microprogetti(db As Object, ByVal sRadice As String, dOwnQ As Object, dVer As Object, ByVal sMaster As String)
    Dim rM As Object, rT As Object, rC As Object, rs As Object, v As Variant, k As Variant, x As Variant, q As Variant, w As Variant
    Dim dCod As Object, dCli As Object, dOwn As Object, sCod As String, sE As String, sP As String, sN As String, sProp As String, sT As String, sO As String
    Dim nTab As Long, nCli As Long, nRic As Long, nPre As Long, nMan As Long, nFuori As Long, a As Variant
    For Each w In Array("Msys_TB99_Tbl18_MICROPROGETTI", "Msys_TB99_Tbl19_TABELLE", "Msys_TB99_Tbl21_CLIENTI_COD", "Msys_TB99_Tbl22_SERVIZI_CLIENTE")
        db.Execute "DELETE FROM [" & w & "_TUTTI] WHERE ID_PROG=" & m_Prog, 128
    Next
    Set rM = db.OpenRecordset("Msys_TB99_Tbl18_MICROPROGETTI", 2): Set rT = db.OpenRecordset("Msys_TB99_Tbl19_TABELLE", 2)
    Set rC = db.OpenRecordset("Msys_TB99_Tbl21_CLIENTI_COD", 2): Set rs = db.OpenRecordset("Msys_TB99_Tbl22_SERVIZI_CLIENTE", 2)
    Set dCod = Diz(): Set dCli = Diz(): Set dOwn = Diz()
    For Each k In dCand.Keys: dCod(k) = 0: dOwn(k) = PropCodice(k, sRadice): Next
    For Each k In dServ.Keys: If Not dCod.Exists(k) Then dCod(k) = 0
    Next

    '07.1 tabelle fisiche
    For Each v In dTab.Keys
        For Each k In dTab(v).Keys
            If Len(dTab(v)(k)) = 0 And Vera(k) Then
                sCod = CodTabella(k)
                rT.AddNew
                rT!ID_PROG = m_Prog
                rT!TABELLA_s = k: rT!PROPR_DB_s = SoloFile(v): rT!PROPRIETARIO_s = v
                rT!COD_DA_s = IIf(dScelte.Exists("CODICE" & SEP & k), "A MANO", IIf(Len(sCod) > 0, "NOME", ""))
                If Len(sCod) = 0 Then sCod = SENZA_COD
                rT!COD_s = sCod
                If sCod <> SENZA_COD Then rT!PROPR_b = (StrComp(dOwn(sCod), v, 1) = 0)
                rT.Update
                dCod(sCod) = dCod(sCod) + 1
            ElseIf Len(dTab(v)(k)) > 0 And Vera(k) And StrComp(v, CurrentDb.Name, 1) <> 0 Then
                '07.2 tabella collegata: questo database e' un cliente (TB99 no: i suoi link servono al catalogo)
                sCod = CodTabella(dSrc(v)(k))
                If Len(sCod) > 0 Then
                    If Not Possiede(sCod, v) Then
                        If Not dCod.Exists(sCod) Then dCod(sCod) = 0
                        sE = Risolvi(v, dTab(v)(k), dSrc(v)(k), sP, sN)
                        If Not dCli.Exists(sCod) Then dCli.Add sCod, Diz()
                        a = Array(0, 0, 0): If dCli(sCod).Exists(v) Then a = dCli(sCod)(v)
                        a(0) = a(0) + 1
                        If sE = "DA_RICREARE" Then a(1) = a(1) + 1
                        If sE = "ESTERNO" Then a(2) = a(2) + 1
                        dCli(sCod)(v) = a
                    End If
                End If
            End If
        Next
    Next

    '07.3 clienti e servizi, presenti e mancanti
    For Each x In dCod.Keys
        sCod = x: nCli = 0: nRic = 0: nFuori = 0
        If Not dCli.Exists(sCod) Then dCli.Add sCod, Diz()
        nCli = dCli(sCod).Count
        If dServ.Exists(sCod) Then          'chi ha solo copie degli oggetti puo' essere un altro cliente
            For Each v In dTab.Keys
                If Not dCli(sCod).Exists(v) And Not Possiede(sCod, v) Then
                    For Each q In dServ(sCod).Keys
                        If StrComp(dOwnQ(q), v, 1) <> 0 Then If Ha(v, q) Then dCli(sCod)(v) = Array(0, 0, 0): Exit For
                    Next
                End If
            Next
        End If
        For Each v In dCli(sCod).Keys
            a = dCli(sCod)(v): nPre = 0: nMan = 0: nRic = nRic + a(1): nFuori = nFuori + a(2)
            If dServ.Exists(sCod) Then
                For Each q In dServ(sCod).Keys
                    sT = Left$(q, InStr(q, SEP) - 1): sO = Mid$(q, InStr(q, SEP) + 1): sProp = dOwnQ(q): sE = ""
                    If Ha(v, q) Then
                        sE = "PRESENTE": nPre = nPre + 1
                        If sT = "QUERY" Then If Normale(dQry(v)(sO)) <> Normale(dQry(sProp)(sO)) Then sE = "DIVERSO"
                    ElseIf a(0) > 0 Then
                        nMan = nMan + 1
                        If sT <> "QUERY" Then
                            sE = "CON_TB30"
                        ElseIf dVer(q).Count > 1 Then
                            sE = "DA_DECIDERE"
                        ElseIf Len(SenzaArchivio(sO, sProp, v, 1)) > 0 Then
                            sE = "NON_INVIABILE"
                        Else
                            sE = "MANCA"
                        End If
                    End If
                    If Len(sE) > 0 Then
                        rs.AddNew
                        rs!ID_PROG = m_Prog: rs!COD_s = sCod: rs!CLIENTE_s = v: rs!TIPO_OGGETTO_s = sT: rs!NOME_OGGETTO_s = sO: rs!ESITO_s = sE: rs!PROPRIETARIO_s = sProp
                        rs.Update
                    End If
                Next
            End If
            rC.AddNew
            rC!ID_PROG = m_Prog
            rC!COD_s = sCod: rC!CLIENTE_s = v: rC!CLIENTE_DB_s = SoloFile(v)
            rC!USO_s = IIf(a(0) = 0, "SOLO COPIE", IIf(Escluso(SoloFile(v), Split(sMaster, ";")), "MASTER", IIf(EGestore(v), "GESTORE", "CLIENTE")))
            rC!LINK_n = a(0): rC!DA_RICREARE_n = a(1): rC!FUORI_n = a(2): rC!PRESENTI_n = nPre: rC!MANCANTI_n = nMan
            rC.Update
        Next
        nTab = dCod(sCod): sP = "": If dOwn.Exists(sCod) Then sP = dOwn(sCod)
        rM.AddNew
        rM!ID_PROG = m_Prog
        rM!COD_s = sCod: rM!TABELLE_n = nTab: rM!CLIENTI_n = nCli
        rM!SERVIZI_n = 0: If dServ.Exists(sCod) Then rM!SERVIZI_n = dServ(sCod).Count
        If Len(sP) > 0 Then rM!PROPRIETARIO_s = sP: rM!PROPR_DB_s = SoloFile(sP)
        rM!STATO_s = IIf(sCod = SENZA_COD, "Senza codice", IIf(nTab = 0, "Senza tabelle", IIf(Len(sP) = 0, "Da scegliere", IIf(nRic > 0, "Da sistemare", IIf(nFuori > 0, "Link esterni", "A posto")))))
        rM.Update
    Next
    rM.Close: rT.Close: rC.Close: rs.Close
End Sub

Private Function Ha(ByVal sDb As String, ByVal sChiave As String) As Boolean
    If Left$(sChiave, 6) = "QUERY" & SEP Then Ha = dQry(sDb).Exists(Mid$(sChiave, 7)) Else Ha = dDoc(sDb).Exists(sChiave)
End Function

Private Function Possiede(ByVal sCod As String, ByVal sDb As String) As Boolean
    If dCand.Exists(sCod) Then Possiede = dCand(sCod).Exists(sDb)
End Function

'Database proprietario di un codice: quello scelto a mano, oppure l'unico che ne contiene le tabelle. Vuoto = da scegliere
Private Function PropCodice(ByVal sCod As String, ByVal sRadice As String) As String
    Dim s As String
    If Not dCand.Exists(sCod) Then Exit Function
    If dScelte.Exists("PROPRIETARIO" & SEP & sCod) Then s = sRadice & dScelte("PROPRIETARIO" & SEP & sCod)
    If dCand(sCod).Exists(s) Then PropCodice = s: Exit Function
    If dCand(sCod).Count = 1 Then PropCodice = dCand(sCod).Keys()(0): Exit Function
    'un gestore puo' avere tabelle locali sue: se tutti gli altri candidati sono gestori, il proprietario e' l'archivio
    Dim v As Variant, nA As Long
    For Each v In dCand(sCod).Keys
        If Not EGestore(v) Then nA = nA + 1: s = v
    Next
    If nA = 1 Then PropCodice = s
End Function

'Il codice decide il proprietario di un oggetto prima di ogni altro criterio
Private Function PesoCodice(ByVal sCod As String, ByVal sDb As String, ByVal sRadice As String) As Long
    Dim s As String
    If Len(sCod) = 0 Then Exit Function
    s = PropCodice(sCod, sRadice)
    If Len(s) > 0 Then PesoCodice = IIf(StrComp(s, sDb, 1) = 0, 1000, 0) Else PesoCodice = IIf(Possiede(sCod, sDb), 1000, 0)
End Function

Private Function CodTabella(ByVal sNome As String) As String
    If dScelte.Exists("CODICE" & SEP & sNome) Then CodTabella = dScelte("CODICE" & SEP & sNome) Else CodTabella = CodNome(sNome)
End Function

'Codice del microprogetto scritto nel nome: MSys_TB12_..., MSY_TB12_..., PROGETTI_Msys_TB01_... Vuoto se non c'e'
Private Function CodNome(ByVal s As String) As String
    Dim p As Variant, t As Variant, i As Long, j As Long, r As String
    If dCodN.Exists(s) Then CodNome = dCodN(s): Exit Function
    If Vera(s) Then
        For Each p In vPref
            i = 0: If Len(p) > 0 Then i = InStr(1, s, p, 1)
            Do While i > 0 And Len(r) = 0
                j = i + Len(p): If Mid$(s, j, 1) = "_" Then j = j + 1
                For Each t In Array("DF", "TB", "TAB", "UT")
                    If StrComp(Mid$(s, j, Len(t)), t, 1) = 0 And Mid$(s, j + Len(t), 2) Like "##" And Not (Mid$(s, j + Len(t) + 2, 1) Like "#") Then
                        r = IIf(t = "TAB", "TB", t) & Mid$(s, j + Len(t), 2): Exit For
                    End If
                Next
                i = InStr(i + 1, s, p, 1)
            Loop
            'progetti a livelli (P08_AMB_TB01_...): il codice e' livello + micro, per esempio 08_AMB
            If Len(r) = 0 And p Like "P##" And StrComp(Left$(s, Len(p) + 1), p & "_", 1) = 0 Then
                t = Split(s, "_")
                If UBound(t) >= 2 Then r = Mid$(p, 2) & "_" & UCase$(t(1))
            End If
            If Len(r) > 0 Then Exit For
        Next
    End If
    dCodN(s) = r: CodNome = r
End Function

'Falso per i separatori (-----, =====, @@@@@) e per le tabelle di Access (errori, log, sistema)
Private Function Vera(ByVal s As String) As Boolean
    Vera = InStr(s, "-----") = 0 And InStr(s, "=====") = 0 And InStr(s, "@@@@@") = 0 And Not (s Like "Errori di *") And Not (s Like "Log di *") And Not (s Like "MSys[!_]*")
End Function

'Codice assegnato a mano a una tabella che non lo ha nel nome. Codice vuoto = toglie l'assegnazione
Public Function NAVPROG_Codice_pf(ByVal nIdTab As Long, ByVal sCod As String) As Boolean
    Dim sT As String, i As Integer
    sT = Nz(DLookup("TABELLA_s", "Msys_TB99_Tbl19_TABELLE", "ID_TAB=" & nIdTab), "")
    If Len(sT) = 0 Then m_Esito = "Tabella non trovata.": Exit Function
    sCod = UCase$(Trim$(sCod))
    If Len(sCod) > 0 Then
        If Not (sCod Like "[A-Z][A-Z0-9]*") Or Len(sCod) > 10 Then m_Esito = "Codice non valido: usa da 2 a 10 lettere o cifre, per esempio TB12.": Exit Function
        For i = 1 To Len(sCod)
            If Not (Mid$(sCod, i, 1) Like "[A-Z0-9]") Then m_Esito = "Codice non valido: usa solo lettere e cifre, per esempio TB12.": Exit Function
        Next
    End If
    NAVPROG_Codice_pf = Scelta("CODICE", sT, sCod)
    If NAVPROG_Codice_pf Then m_Esito = IIf(Len(sCod) > 0, "Codice " & sCod & " assegnato a " & sT & ".", "Tolto il codice assegnato a mano a " & sT & ".")
End Function

'Il database della tabella indicata diventa il proprietario del suo codice
Public Function NAVPROG_PropCodice_pf(ByVal nIdTab As Long) As Boolean
    Dim rs As Object, sC As String, sP As String
    Set rs = CurrentDb.OpenRecordset("SELECT COD_s, PROPRIETARIO_s FROM Msys_TB99_Tbl19_TABELLE WHERE ID_TAB=" & nIdTab, 4)
    If rs.EOF Then m_Esito = "Tabella non trovata.": Exit Function
    sC = rs!COD_s: sP = rs!PROPRIETARIO_s: rs.Close
    If sC = SENZA_COD Then m_Esito = "Prima assegna un codice a questa tabella.": Exit Function
    If DCount("*", "Msys_TB99_Tbl19_TABELLE", "COD_s='" & sC & "' AND PROPRIETARIO_s<>'" & Apici(sP) & "'") = 0 Then m_Esito = sC & " ha un solo database: è già il proprietario.": Exit Function
    NAVPROG_PropCodice_pf = Scelta("PROPRIETARIO", sC, Mid$(sP, Len(NAVPROG_Radice_pf()) + 1))
    If NAVPROG_PropCodice_pf Then m_Esito = SoloFile(sP) & " è il proprietario di " & sC & "."
End Function

Private Function Scelta(ByVal sTipo As String, ByVal sChiave As String, ByVal sVal As String) As Boolean
    Dim rs As Object, nProg As Long
    On Error GoTo ERRORE
    nProg = Nz(DLookup("ID_PROG", "Msys_TB99_Tbl10_PROGETTI", "ATTIVO_b=True"), 0)
    CurrentDb.Execute "DELETE FROM Msys_TB99_Tbl20_SCELTE WHERE ID_PROG=" & nProg & " AND TIPO_s='" & sTipo & "' AND CHIAVE_s='" & Apici(sChiave) & "'", 128
    If Len(sVal) > 0 Then
        Set rs = CurrentDb.OpenRecordset("Msys_TB99_Tbl20_SCELTE", 2)
        rs.AddNew
        rs!ID_PROG = nProg: rs!TIPO_s = sTipo: rs!CHIAVE_s = sChiave: rs!VALORE_s = sVal: rs!DATA_d = Now
        rs.Update: rs.Close
    End If
    Scrivi "Scelta", "07.99", "OK", sTipo & " " & sChiave & " = " & sVal
    Scelta = True
    Exit Function
ERRORE:
    m_Esito = "Errore " & Err.Number & ": " & Err.Description
End Function

'Attiva o disattiva l'invio di un servizio che manca al cliente. Lo invia poi Sistema
Public Function NAVPROG_AttivaServizio_pf(ByVal nIdServ As Long) As Boolean
    Dim rs As Object, db As Object, w As String, sCli As String, bNuovo As Boolean
    On Error GoTo ERRORE
    Set db = CurrentDb
    Set rs = db.OpenRecordset("SELECT * FROM Msys_TB99_Tbl22_SERVIZI_CLIENTE WHERE ID_SERV=" & nIdServ, 2)
    If rs.EOF Then m_Esito = "Servizio non trovato.": Exit Function
    Select Case rs!ESITO_s
        Case "MANCA"
        Case "CON_TB30": m_Esito = "Form, report, macro e moduli si trasferiscono con TB30.": Exit Function
        Case "DA_DECIDERE": m_Esito = "Di questa query esistono versioni diverse: prima va deciso quale è quella giusta.": Exit Function
        Case "NON_INVIABILE": m_Esito = "Questa query usa una tabella che nessuno possiede: non si può inviare.": Exit Function
        Case Else: m_Esito = "Il cliente ha già questo oggetto: non viene sovrascritto.": Exit Function
    End Select
    sCli = rs!CLIENTE_s: bNuovo = Not rs!Scel_b
    w = "CLIENTE_s='" & Apici(sCli) & "' AND TIPO_OGGETTO_s='QUERY' AND NOME_OGGETTO_s='" & Apici(rs!NOME_OGGETTO_s) & "'"
    If DCount("*", "Msys_TB99_Tbl14_CLIENTI", w) = 0 Then ScriviCliente db, Nz(DLookup("ID_PROG", "Msys_TB99_Tbl10_PROGETTI", "ATTIVO_b=True"), 0), sCli, "QUERY", rs!NOME_OGGETTO_s, rs!PROPRIETARIO_s, "DA_INVIARE", "servizio di " & rs!COD_s & ", scelto a mano"
    rs.Close
    db.Execute "UPDATE Msys_TB99_Tbl14_CLIENTI SET SCEL_b=" & IIf(bNuovo, "True", "False") & " WHERE " & w & " AND ESITO_s='DA_INVIARE'", 128
    NAVPROG_Ricalcola_pf sCli
    NAVPROG_AttivaServizio_pf = True
    Exit Function
ERRORE:
    m_Esito = "Errore " & Err.Number & ": " & Err.Description
End Function

Private Sub RiattivaProposta(ByVal sChiave As String)
    Dim a As Variant, db As Object, n As Long
    a = Split(sChiave, SEP): Set db = CurrentDb
    If a(1) = "L" Then
        db.Execute "UPDATE Msys_TB99_Tbl12_LINK SET SCEL_b=True WHERE ESITO_s='DA_CREARE' AND CLIENTE_s='" & Apici(a(0)) & "' AND NOME_LINK_s='" & Apici(a(2)) & "'", 128
    Else
        db.Execute "UPDATE Msys_TB99_Tbl14_CLIENTI SET SCEL_b=True WHERE ESITO_s='DA_INVIARE' AND CLIENTE_s='" & Apici(a(0)) & "' AND NOME_OGGETTO_s='" & Apici(a(2)) & "'", 128
        If db.RecordsAffected = 0 Then
            n = Nz(DLookup("ID_SERV", "Msys_TB99_Tbl22_SERVIZI_CLIENTE", "ESITO_s='MANCA' AND CLIENTE_s='" & Apici(a(0)) & "' AND NOME_OGGETTO_s='" & Apici(a(2)) & "'"), 0)
            If n > 0 Then NAVPROG_AttivaServizio_pf n
            Exit Sub
        End If
    End If
    NAVPROG_Ricalcola_pf a(0)
End Sub

'#90# ============================================================================== privati
Private Function Diz() As Object
    Set Diz = CreateObject("Scripting.Dictionary")
    Diz.CompareMode = 1
End Function

Private Function SoloFile(ByVal s As String) As String
    SoloFile = Mid$(s, InStrRev(s, "\") + 1)
End Function

Private Function SoloCartella(ByVal s As String) As String
    SoloCartella = Left$(s, InStrRev(s, "\"))
End Function

Private Function Apici(ByVal s As String) As String
    Apici = Replace(s, "'", "''")
End Function

Private Function Normale(ByVal s As String) As String
    s = Replace(Replace(Replace(s, vbCr, " "), vbLf, " "), vbTab, " ")
    Do While InStr(s, "  ") > 0: s = Replace(s, "  ", " "): Loop
    Normale = UCase$(Trim$(s))
End Function

'Copia di sicurezza in <cartella>\BACKUP_TB99_<data>\ (le cartelle BACKUP_* restano fuori da GitHub)
Private Function Copia(ByVal sDb As String) As String
    Dim fso As Object, sC As String, i As Integer
    Set fso = CreateObject("Scripting.FileSystemObject")
    sC = SoloCartella(sDb) & "BACKUP_TB99_" & Format$(Now, "yyyy_mm_dd_hh_nn_ss")
    Do While fso.FolderExists(sC & IIf(i = 0, "", "_" & i)): i = i + 1: Loop
    sC = sC & IIf(i = 0, "", "_" & i)
    fso.CreateFolder sC
    fso.CopyFile sDb, sC & "\" & SoloFile(sDb), False
    Copia = sC & "\" & SoloFile(sDb)
End Function

Private Sub Storico(ByVal sDb As String, ByVal sOp As String, ByVal sEsito As String, ByVal sBk As String)
    Dim rs As Object
    On Error Resume Next
    Set rs = CurrentDb.OpenRecordset("Msys_TB99_Tbl15_STORICO", 2)
    rs.AddNew
    rs!DATA_ORA_d = Now: rs!Database_s = sDb: rs!OPERAZIONE_s = sOp: rs!ESITO_m = sEsito
    If Len(sBk) > 0 Then rs!BACKUP_s = sBk
    rs.Update: rs.Close
End Sub

Private Sub Scrivi(ByVal funz As String, ByVal pos As String, ByVal Esito As String, ByVal Testo As String)
    Dim lg As Object
    On Error Resume Next
    Set lg = New MSys_TB12_Cls01_LOG
    lg.NomeBase = NOME_MODULO
    lg.Scrivi funz, pos, Esito, Testo
    Set lg = Nothing
End Sub