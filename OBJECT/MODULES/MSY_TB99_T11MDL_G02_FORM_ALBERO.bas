Option Compare Database
Option Explicit
'==================================================================================================
' MSY_TB99_T11MDL_G02_FORM_ALBERO  -  comandi della form MSY_TB99_T11FRM_M01_ALBERO
'  La form sta nella prima pagina (PROGETTO) di Msys_TB99_LINK_FrmM02_GE_LINK; si può aprire anche da sola.
'  Qui ci sono solo pulsanti, filtri, messaggi e aiuto: il lavoro lo fa MSY_TB99_T11MDL_G01_ALBERO.
'==================================================================================================
Private Const FRM_GE As String = "Msys_TB99_LINK_FrmM02_GE_LINK"
Private Const FRM_ALB As String = "MSY_TB99_T11FRM_M01_ALBERO"
Private Const FRM_ESP As String = "MSY_TB99_T11FRM_M02_ESPLORA"
Private Const DA_FARE As String = "STATO_s='Da sistemare'"
Private m_Letta(0 To 6) As String     'lettura mostrata in ogni pagina: se nel frattempo ce n'è una nuova, la pagina si ricarica
Private m_Forza As Boolean            'vero mentre si ricarica: i filtri si rimettono anche se sono uguali

Private Function Frm() As Object
    On Error Resume Next
    Set Frm = Forms(FRM_GE)!SottoForm_PROGETTO.Form
    If Frm Is Nothing Then Set Frm = Forms(FRM_ALB)
End Function

'La maschera del navigatore, per il modulo dell'aiuto
Public Function NAVFRM_Form_pf() As Object
    Set NAVFRM_Form_pf = Frm()
End Function

Public Function NAVFRM_Apri()
    On Error Resume Next
    Colora Frm(), "linPagina", 7, Frm!tabAlbero
    Frm!txtRadice = NAVPROG_Radice_pf()
    Frm!cboProgetto.Requery
    Frm!cboProgetto = DLookup("ID_PROG", "Msys_TB99_Tbl10_PROGETTI", "ATTIVO_b=True")
    If DCount("*", "Msys_TB99_Tbl11_DATABASE") = 0 Then
        Frm!txtEsito = "Premi Esplora l'albero: legge tutti i database del progetto senza modificarli."
    Else
        Frm!txtEsito = "Ultima lettura: " & Format$(DLookup("DATA_LETTURA_d", "Msys_TB99_Tbl10_PROGETTI", "ATTIVO_b=True"), "dd/mm/yyyy hh:nn") & _
            ".  Da sistemare: " & DCount("*", "Msys_TB99_Tbl11_DATABASE", DA_FARE) & " database su " & DCount("*", "Msys_TB99_Tbl11_DATABASE") & "."
    End If
End Function

'---------------------------------------------------------------- navigatore
Public Function NAVFRM_Mostra()
    On Error Resume Next
    With Frm!subNavigatore.Form
        Frm!txtAiuto = !AIUTO_m
    End With
End Function

Public Function NAVFRM_Vai()
    On Error Resume Next
    Frm!tabAlbero = Frm!subNavigatore.Form!PAGINA_n
    NAVFRM_DaPagina
End Function

'---------------------------------------------------------------- linguette colorate
'Sono etichette: le linguette di Access, in un .mdb, restano grigie e non mostrano bene quella attiva
Public Function NAVFRM_Linguetta(ByVal n As Integer)
    On Error Resume Next
    Frm!tabAlbero = n
    NAVFRM_DaPagina
End Function

Public Function NAVFRM_LinguettaTB99(ByVal n As Integer)
    On Error Resume Next
    Forms(FRM_GE)!TabCtl_01 = n
    NAVFRM_ColoraTB99
End Function

Public Function NAVFRM_ColoraTB99()
    On Error Resume Next
    Colora Forms(FRM_GE), "linTB99", 3, Forms(FRM_GE)!TabCtl_01
End Function

'Attiva: blu scuro con scritta bianca. Le altre: azzurro con scritta blu
Private Sub Colora(ByVal f As Object, ByVal sNome As String, ByVal nTot As Integer, ByVal nAttiva As Integer)
    Dim i As Integer
    For i = 0 To nTot - 1
        With f.Controls(sNome & i)
            .BackColor = IIf(i = nAttiva, RGB(31, 73, 125), RGB(189, 215, 238))
            .ForeColor = IIf(i = nAttiva, vbWhite, RGB(31, 73, 125))
        End With
    Next
End Sub

Public Function NAVFRM_DaPagina()
    Dim rs As Object
    On Error Resume Next
    Colora Frm(), "linPagina", 7, Frm!tabAlbero
    If m_Letta(Frm!tabAlbero) <> Lettura() Then Ricarica Frm!tabAlbero
    Set rs = Frm!subNavigatore.Form.RecordsetClone
    rs.FindFirst "PAGINA_n=" & Frm!tabAlbero
    If Not rs.NoMatch Then Frm!subNavigatore.Form.Bookmark = rs.Bookmark
    If Frm!tabAlbero = 6 And IsNull(Frm!lstGuida) Then Frm!lstGuida = Frm!lstGuida.ItemData(0): NAVFRM_Guida
    NAVFRM_Mostra
    NAVHLP_Pagina_pf                              'per ultimo: riempire le griglie muove il cursore
End Function

Public Function NAVFRM_Cartella()
    Dim s As String
    s = ScegliCartella()
    If Len(s) = 0 Then Exit Function
    If Not NAVPROG_CartellaMaster_pf(s) Then Avvisa NAVPROG_Esito_pf(): Exit Function
    NAVFRM_Apri
    If Chiedi("Cartella master impostata:" & vbCrLf & s & vbCrLf & vbCrLf & "Esploro subito l'albero? È una lettura, non modifica niente.") Then NAVFRM_Esplora
End Function

'Progetto scelto nella casella: si vede subito la sua ultima lettura
Public Function NAVFRM_CambiaProgetto()
    If IsNull(Frm!cboProgetto) Then Exit Function
    CurrentDb.Execute "UPDATE Msys_TB99_Tbl10_PROGETTI SET ATTIVO_b=(ID_PROG=" & CLng(Frm!cboProgetto) & ")", 128
    TogliFiltri
    Aggiorna
    PrimoMicro
End Function

'Apre il navigatore (se serve) sul progetto attivo: lo usa TB99_Servizio_pf
Public Function NAVFRM_Progetto_pf()
    If Frm() Is Nothing Then DoCmd.OpenForm FRM_ALB
    TogliFiltri
    Aggiorna
    PrimoMicro
End Function

'Dopo un cambio di progetto si parte dal suo primo microprogetto
Private Sub PrimoMicro()
    On Error Resume Next
    Frm!subMicro.Form.Recordset.MoveFirst
    DoEvents
    NAVFRM_Micro
End Sub

'I filtri di Che cosa cambia valgono per un database del progetto di prima
Private Sub TogliFiltri()
    On Error Resume Next
    Frm!subLink.Form.FilterOn = False
    Frm!subOggetti.Form.FilterOn = False
    Frm!cboEsito = Null
    Frm!cboOggetti = Null
End Sub

'---------------------------------------------------------------- pagina 1: albero
'Apre la finestra con l'albero e l'avanzamento: legge da sola, l'esito resta lì. 3 = si aspetta la sua chiusura
Public Function NAVFRM_Esplora()
    DoCmd.OpenForm FRM_ESP, , , , , 3
    Aggiorna
End Function

'Chiamata dalla finestra Esplora appena finita la lettura: le griglie dietro si aggiornano senza aspettare la chiusura
Public Sub NAVFRM_DopoLettura_pf()
    Aggiorna
End Sub

'Dopo una lettura o una modifica: ricarica la pagina a video; le altre si ricaricano quando si aprono
Private Sub Aggiorna()
    Dim i As Integer
    On Error Resume Next
    For i = 0 To 6: m_Letta(i) = "": Next
    Ricarica Frm!tabAlbero
    m_Letta(Frm!tabAlbero) = ""         'al prossimo passaggio si ricarica anche questa
    NAVFRM_Apri
End Sub

'Quale lettura c'è adesso in archivio: progetto attivo, data e primo ID (cambia a ogni lettura)
Private Function Lettura() As String
    Lettura = "L " & DLookup("ID_PROG", "Msys_TB99_Tbl10_PROGETTI", "ATTIVO_b=True") & " " & _
        DLookup("DATA_LETTURA_d", "Msys_TB99_Tbl10_PROGETTI", "ATTIVO_b=True") & " " & DMin("ID_LINK", "Msys_TB99_Tbl12_LINK")
End Function

'Rilegge le griglie di una pagina: senza, dopo una lettura mostrano #Eliminato
Private Sub Ricarica(ByVal nPag As Integer)
    Dim v As Variant
    On Error Resume Next
    DBEngine.Idle 8                 '8 = dbRefreshCache: le maschere vedono subito ciò che ha scritto il motore
    For Each v In Split(Array("subDatabase", "subMicro,subMicroTab,subMicroSer,subMicroCli,subMicroCliSer", "subProprietari,subClientiTab,subOggettiTab", _
        "subLink", "subOggetti", "subStorico", "")(nPag), ",")
        Frm.Controls(v).Form.Requery
    Next
    m_Forza = True
    If nPag = 1 Then NAVFRM_Micro
    If nPag = 2 Then NAVFRM_Tabella
    m_Forza = False
    m_Letta(nPag) = Lettura()
End Sub

'Mette il filtro. Access ignora un filtro uguale a quello di prima, anche se la griglia non lo applica: per forzarlo il testo cambia
Private Sub Filtra(ByVal f As Object, ByVal s As String)
    Const SEMPRE As String = " AND True"
    If f.FilterOn And Not m_Forza And (f.Filter = s Or f.Filter = s & SEMPRE) Then Exit Sub
    If f.Filter = s Then s = s & SEMPRE
    f.Filter = s
    f.FilterOn = True
End Sub

Private Function DbScelto() As String
    On Error Resume Next
    DbScelto = Nz(Frm!subDatabase.Form!PERCORSO_s, "")
    If Len(DbScelto) = 0 Then Avvisa "Premi prima Esplora l'albero, poi seleziona un database."
End Function

Public Function NAVFRM_Simula()
    Dim s As String
    s = DbScelto(): If Len(s) = 0 Then Exit Function
    Frm!cboEsito = Null
    With Frm!subLink.Form
        .Filter = "CLIENTE_s='" & Replace(s, "'", "''") & "' AND ESITO_s<>'LINK_OK'": .FilterOn = True
    End With
    With Frm!subOggetti.Form
        .Filter = "CLIENTE_s='" & Replace(s, "'", "''") & "' AND ESITO_s<>'PRESENTE'": .FilterOn = True
    End With
    Frm!tabAlbero = 3
    NAVFRM_DaPagina
End Function

Public Function NAVFRM_SistemaUno()
    Dim s As String, n As Long
    s = DbScelto(): If Len(s) = 0 Then Exit Function
    With Frm!subDatabase.Form
        n = !DA_RICREARE_n + !ATTIVI_n
        If n = 0 Then Avvisa "In questo database non c'è niente da sistemare." & IIf(!DA_CREARE_n + !QUERY_n > 0, vbCrLf & "Ci sono delle proposte: premi Che cosa cambia e attiva quelle che servono.", ""): Exit Function
        If Not Chiedi("Sistemo questo database?" & vbCrLf & s & vbCrLf & vbCrLf & "Collegamenti da ricreare: " & !DA_RICREARE_n & vbCrLf & _
            "Proposte attivate da aggiungere: " & !ATTIVI_n & vbCrLf & vbCrLf & _
            "Prima viene creato un backup. Nessun oggetto viene sovrascritto.") Then Exit Function
    End With
    DoCmd.Hourglass True
    NAVPROG_Sistema_pf s
    DoCmd.Hourglass False
    Aggiorna
    Avvisa NAVPROG_Esito_pf()
End Function

Public Function NAVFRM_SistemaTutti()
    Dim rs As Object, n As Long, nOk As Long, sNo As String
    n = DCount("*", "Msys_TB99_Tbl11_DATABASE", DA_FARE)
    If n = 0 Then Avvisa "Nessun database da sistemare. Premi Esplora l'albero per aggiornare l'elenco.": Exit Function
    If Not Chiedi("Sistemo tutti i " & n & " database segnati Da sistemare?" & vbCrLf & vbCrLf & _
        "Collegamenti da ricreare: " & DSum("DA_RICREARE_n", "Msys_TB99_Tbl11_DATABASE", DA_FARE) & vbCrLf & _
        "Proposte attivate da aggiungere: " & DSum("ATTIVI_n", "Msys_TB99_Tbl11_DATABASE", DA_FARE) & vbCrLf & vbCrLf & _
        "Ogni database avrà il suo backup: servono circa " & Round(DSum("MB_n", "Msys_TB99_Tbl11_DATABASE", DA_FARE)) & " MB liberi." & vbCrLf & _
        "I database aperti vengono saltati.") Then Exit Function
    DoCmd.Hourglass True
    Set rs = CurrentDb.OpenRecordset("SELECT PERCORSO_s FROM Msys_TB99_Tbl11_DATABASE WHERE " & DA_FARE & " ORDER BY MB_n", 4)
    Do Until rs.EOF
        SysCmd 4, "Sistemo " & rs!PERCORSO_s
        If NAVPROG_Sistema_pf(rs!PERCORSO_s) >= 0 Then nOk = nOk + 1 Else sNo = sNo & vbCrLf & NAVPROG_Esito_pf()
        rs.MoveNext
    Loop
    rs.Close
    SysCmd 5
    DoCmd.Hourglass False
    Aggiorna
    Avvisa "Database sistemati: " & nOk & " su " & n & sNo & vbCrLf & "I dettagli sono nello Storico."
End Function

Public Function NAVFRM_Catalogo()
    If Not Chiedi("Aggiorno il catalogo TB99 (pagina COLLEGAMENTI) con ciò che è stato trovato nell'albero?" & vbCrLf & vbCrLf & _
        "Corregge i percorsi e aggiunge le righe nuove, non attive." & vbCrLf & "Non cancella righe. Prima viene creato un backup di TB99.") Then Exit Function
    DoCmd.Hourglass True
    NAVPROG_AllineaCatalogo_pf
    DoCmd.Hourglass False
    Aggiorna
    Avvisa NAVPROG_Esito_pf()
End Function

'---------------------------------------------------------------- pagina 2: proprietari
Public Function NAVFRM_Tabella()
    Dim sP As String, sT As String
    On Error Resume Next
    sP = Replace(Nz(Frm!subProprietari.Form!PROPRIETARIO_s, ""), "'", "''")
    sT = Replace(Nz(Frm!subProprietari.Form!TABELLA_ORIGINE_s, ""), "'", "''")
    Filtra Frm!subClientiTab.Form, "PROPRIETARIO_s='" & sP & "' AND TABELLA_ORIGINE_s='" & sT & "'"
    Filtra Frm!subOggettiTab.Form, "PROPRIETARIO_s='" & sP & "' AND TABELLA_s='" & sT & "'"
End Function

'---------------------------------------------------------------- pagine 3 e 4: clienti e oggetti
Public Function NAVFRM_FiltraLink()
    With Frm!subLink.Form
        Select Case Nz(Frm!cboEsito, "Tutti")
            Case "Da ricreare": .Filter = "ESITO_s='DA_RICREARE'"
            Case "Proposte": .Filter = "ESITO_s='DA_CREARE'"
            Case "Da decidere": .Filter = "ESITO_s='DA_DECIDERE'"
            Case "Senza proprietario": .Filter = "ESITO_s='SENZA_PROPRIETARIO'"
            Case "Esterni": .Filter = "ESITO_s In ('ESTERNO','ALTRO_TIPO')"
            Case "Errori": .Filter = "ESITO_s='ERRORE'"
            Case Else: .FilterOn = False: Exit Function
        End Select
        .FilterOn = True
    End With
End Function

Public Function NAVFRM_FiltraOggetti()
    With Frm!subOggetti.Form
        Select Case Nz(Frm!cboOggetti, "Tutti")
            Case "Proposte": .Filter = "ESITO_s='DA_INVIARE'"
            Case "Da decidere": .Filter = "ESITO_s='DA_DECIDERE'"
            Case "Diversi dal proprietario": .Filter = "ESITO_s='DIVERSO'"
            Case "Non inviabili": .Filter = "ESITO_s='NON_INVIABILE'"
            Case Else: .FilterOn = False: Exit Function
        End Select
        .FilterOn = True
    End With
End Function

'Attiva o disattiva una proposta: solo quelle attive vengono create da Sistema
Public Function NAVFRM_Attiva(ByVal sSub As String)
    Dim nId As Long, sE As String, sCli As String, sTab As String, sCampo As String, bOra As Boolean, rs As Object
    sTab = IIf(sSub = "subLink", "Msys_TB99_Tbl12_LINK", "Msys_TB99_Tbl14_CLIENTI"): sCampo = IIf(sSub = "subLink", "ID_LINK", "ID_CLI")
    On Error Resume Next
    With Frm.Controls(sSub).Form
        nId = Nz(.Controls(sCampo), 0): If nId = 0 Then nId = Nz(.Recordset.Fields(sCampo), 0)
        sE = Nz(!ESITO_s, ""): sCli = Nz(!CLIENTE_s, ""): bOra = Nz(!Scel_b, False)
    End With
    On Error GoTo 0
    If nId = 0 Then Avvisa "Seleziona prima una riga.": Exit Function
    If sE <> "DA_CREARE" And sE <> "DA_INVIARE" Then Avvisa "Si attivano solo le proposte: DA_CREARE e DA_INVIARE.": Exit Function
    CurrentDb.Execute "UPDATE [" & sTab & "] SET SCEL_b=" & IIf(bOra, "False", "True") & " WHERE " & sCampo & "=" & nId, 128
    NAVPROG_Ricalcola_pf sCli
    Frm.Controls(sSub).Form.Requery
    Set rs = Frm.Controls(sSub).Form.RecordsetClone
    rs.FindFirst sCampo & "=" & nId
    If Not rs.NoMatch Then Frm.Controls(sSub).Form.Bookmark = rs.Bookmark
    Frm!subDatabase.Form.Requery
End Function

Public Function NAVFRM_Assegna()
    Dim nId As Long, sE As String, s As String
    On Error Resume Next
    nId = Nz(Frm!subLink.Form.Recordset.Fields("ID_LINK"), 0): sE = Nz(Frm!subLink.Form!ESITO_s, "")
    On Error GoTo 0
    If nId = 0 Then Avvisa "Seleziona prima un collegamento.": Exit Function
    If sE <> "DA_DECIDERE" And sE <> "SENZA_PROPRIETARIO" Then Avvisa "Questo collegamento ha già un proprietario.": Exit Function
    s = Sfoglia()
    If Len(s) = 0 Then Exit Function
    NAVPROG_Assegna_pf nId, s
    Aggiorna
    Avvisa NAVPROG_Esito_pf()
End Function

'---------------------------------------------------------------- pagina 5: storico
Public Function NAVFRM_Ripristina()
    Dim sDb As String, sBk As String
    On Error Resume Next
    sDb = Nz(Frm!subStorico.Form!Database_s, ""): sBk = Nz(Frm!subStorico.Form!BACKUP_s, "")
    On Error GoTo 0
    If Len(sDb) = 0 Then Avvisa "Seleziona prima una riga dello storico.": Exit Function
    If Not Chiedi("Riporto questo database a prima dell'operazione?" & vbCrLf & sDb & vbCrLf & vbCrLf & _
        "Le modifiche fatte dopo, anche ai dati, si perdono." & vbCrLf & "Prima viene salvata la versione attuale.") Then Exit Function
    NAVPROG_Ripristina_pf sDb, sBk
    Aggiorna
    Avvisa NAVPROG_Esito_pf()
End Function

Public Function NAVFRM_Guida()
    On Error Resume Next
    Frm!txtGuida = DLookup("TESTO_m", "Msys_TB99_Tbl17_GUIDA", "ID_GUIDA=" & Nz(Frm!lstGuida, 0))
End Function

'---------------------------------------------------------------- pagina 2: microprogetti
Private Function MicroScelto() As String
    On Error Resume Next
    MicroScelto = Nz(Frm!subMicro.Form!COD_s, "")
    If Len(MicroScelto) > 0 Then Exit Function
    With Frm!subMicro.Form.RecordsetClone      'appena riletta, la griglia può non avere ancora una riga corrente: vale la prima
        .MoveFirst
        MicroScelto = Nz(.Fields("COD_s"), "")
    End With
End Function

'Mostra tabelle, servizi e clienti del microprogetto scelto a sinistra
Public Function NAVFRM_Micro()
    Dim s As String, v As Variant
    On Error Resume Next
    s = MicroScelto(): If Len(s) = 0 Then Exit Function
    For Each v In Array("subMicroTab", "subMicroSer", "subMicroCli")
        Filtra Frm.Controls(v).Form, "COD_s='" & s & "'"
    Next
    If s = "(senza)" Then s = "nessun microprogetto"
    Frm!lblM1.Caption = "Tabelle fisiche di " & s
    Frm!lblM2.Caption = "Servizi di " & s
    Frm!lblM3.Caption = "Clienti di " & s
    NAVFRM_MicroCliente
End Function

Public Function NAVFRM_MicroCliente()
    Dim s As String, f As Object
    On Error Resume Next
    Set f = Frm!subMicroCli.Form
    s = Nz(f.Recordset.Fields("CLIENTE_s"), "")
    Filtra Frm!subMicroCliSer.Form, "COD_s='" & MicroScelto() & "' AND CLIENTE_s='" & Replace(s, "'", "''") & "'"
    Frm!lblM4.Caption = IIf(Len(s) = 0, "Servizi nel cliente", "Servizi in " & Mid$(s, InStrRev(s, "\") + 1))
End Function

Private Function IdRiga(ByVal sSub As String, ByVal sCampo As String) As Long
    On Error Resume Next
    IdRiga = Nz(Frm.Controls(sSub).Form.Recordset.Fields(sCampo), 0)
End Function

Private Sub VaiMicro(ByVal sCod As String)
    Dim rs As Object
    On Error Resume Next
    Set rs = Frm!subMicro.Form.RecordsetClone
    rs.FindFirst "COD_s='" & sCod & "'"
    If Not rs.NoMatch Then Frm!subMicro.Form.Bookmark = rs.Bookmark
    NAVFRM_Micro
End Sub

Public Function NAVFRM_AssegnaCodice()
    Dim nId As Long, sT As String, sC As String
    nId = IdRiga("subMicroTab", "ID_TAB")
    If nId = 0 Then Avvisa "Seleziona prima una tabella fisica.": Exit Function
    If DLookup("COD_DA_s", "Msys_TB99_Tbl19_TABELLE", "ID_TAB=" & nId) = "NOME" Then Avvisa "Questa tabella ha già il codice nel nome.": Exit Function
    sT = DLookup("TABELLA_s", "Msys_TB99_Tbl19_TABELLE", "ID_TAB=" & nId)
    sC = ChiediTesto("Codice del microprogetto per la tabella" & vbCrLf & sT & vbCrLf & vbCrLf & "Esempio: TB12. Scrivi - per togliere il codice assegnato a mano.")
    If Len(sC) = 0 Then Exit Function
    If sC = "-" Then sC = ""
    If Not NAVPROG_Codice_pf(nId, sC) Then Avvisa NAVPROG_Esito_pf(): Exit Function
    Rileggi UCase$(Trim$(sC))
End Function

Public Function NAVFRM_PropCodice()
    Dim nId As Long, sC As String
    nId = IdRiga("subMicroTab", "ID_TAB")
    If nId = 0 Then Avvisa "Seleziona prima una tabella: il suo database diventa il proprietario.": Exit Function
    sC = MicroScelto()
    If Not NAVPROG_PropCodice_pf(nId) Then Avvisa NAVPROG_Esito_pf(): Exit Function
    Rileggi sC
End Function

'Dopo una scelta si rilegge l'albero: è una lettura e le proposte attivate restano
Private Sub Rileggi(ByVal sCod As String)
    Dim s As String
    s = NAVPROG_Esito_pf()
    DoCmd.Hourglass True
    If NAVPROG_Censisci_pf() < 0 Then s = NAVPROG_Esito_pf()
    DoCmd.Hourglass False
    Aggiorna
    VaiMicro sCod
    Avvisa s
End Sub

Public Function NAVFRM_AttivaServizio()
    Dim nId As Long, rs As Object
    nId = IdRiga("subMicroCliSer", "ID_SERV")
    If nId = 0 Then Avvisa "Seleziona prima un servizio del cliente, in basso a destra.": Exit Function
    If Not NAVPROG_AttivaServizio_pf(nId) Then Avvisa NAVPROG_Esito_pf(): Exit Function
    Frm!subMicroCliSer.Form.Requery
    Set rs = Frm!subMicroCliSer.Form.RecordsetClone
    rs.FindFirst "ID_SERV=" & nId
    If Not rs.NoMatch Then Frm!subMicroCliSer.Form.Bookmark = rs.Bookmark
    Frm!subDatabase.Form.Requery: Frm!subOggetti.Form.Requery
End Function

'<DIALOGHI>
Private Function Chiedi(ByVal s As String) As Boolean
    Chiedi = (MsgBox(s, vbQuestion + vbYesNo + vbDefaultButton2, "TB99 - navigatore del progetto") = vbYes)
End Function

Private Sub Avvisa(ByVal s As String)
    MsgBox s, vbInformation, "TB99 - navigatore del progetto"
End Sub

Private Function Sfoglia() As String
    With Application.fileDialog(3)
        .Title = "Scegli il database proprietario"
        .allowMultiSelect = False
        .InitialFileName = NAVPROG_Radice_pf()
        If .Show Then Sfoglia = .SelectedItems(1)
    End With
End Function
Private Function ScegliCartella() As String
    With Application.fileDialog(4)
        .Title = "Scegli la cartella master del progetto"
        .InitialFileName = NAVPROG_Radice_pf()
        If .Show Then ScegliCartella = .SelectedItems(1)
    End With
End Function
Private Function ChiediTesto(ByVal s As String) As String
    ChiediTesto = Trim$(InputBox(s, "TB99 - navigatore del progetto"))
End Function
'</DIALOGHI>