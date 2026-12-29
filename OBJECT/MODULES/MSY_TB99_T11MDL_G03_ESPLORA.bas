Option Compare Database
Option Explicit
'==================================================================================================
' MSY_TB99_T11MDL_G03_ESPLORA  -  finestra MSY_TB99_T11FRM_M02_ESPLORA (pulsante Esplora l'albero)
'  COSA FA : mostra l'albero delle cartelle e dei file del progetto e, durante la lettura, l'avanzamento:
'            passo, percentuale, database in lettura, tempo. Alla fine lo stato di ogni database.
'  CHI LAVORA: la lettura la fa NAVPROG_Censisci_pf (MSY_TB99_T11MDL_G01_ALBERO), che chiama qui le funzioni #02#.
'            Se la finestra è chiusa quelle funzioni non fanno niente: la lettura va anche da sola.
'  TABELLA : Msys_TB99_Tbl23_ESPLORA, di lavoro: si riscrive a ogni lettura.
'  INDICE  : #01# comandi della finestra  #02# avanzamento, chiamate dal motore  #90# privati
'==================================================================================================
Private Const FRM_ESP As String = "MSY_TB99_T11FRM_M02_ESPLORA"
Private Const TBL_ESP As String = "Msys_TB99_Tbl23_ESPLORA"
Private Const PASSI As Integer = 5

Private m_InCorso As Boolean     'lettura in corso: la finestra non si chiude
Private m_Ferma As Boolean       'premuto Interrompi
Private m_Fermabile As Boolean   'solo nei passi 1 e 2: dopo si scrive l'elenco
Private m_Inizio As Date
Private m_Db As Object
Private m_Rs As Object           'righe della tabella di lavoro, durante il passo 1
Private m_Id As Object           'percorso -> ID_ESP
Private m_Righe As Long, m_Cart As Long, m_File As Long, m_Letti As Long, m_NonLetti As Long

'#01# ============================================================================ comandi della finestra
Public Function NAVESP_Carica()
    On Error Resume Next
    m_InCorso = False
    F!txtRadice = NAVPROG_Radice_pf()
    F!lblPasso.Caption = "Preparo la lettura..."
    F!lblCorrente.Caption = " ": F!lblConta.Caption = " ": F!txtEsito = Null
    Barra 0
    F.TimerInterval = 200           'la lettura parte quando la finestra è già a video
End Function

Public Function NAVESP_Avvia()
    Dim n As Long
    If m_InCorso Or Not Aperta() Then Exit Function
    F.TimerInterval = 0
    m_InCorso = True: m_Ferma = False: m_Fermabile = True: m_Inizio = Now
    m_Righe = 0: m_Cart = 0: m_File = 0: m_Letti = 0: m_NonLetti = 0
    F!cmdInterrompi.Enabled = True: F!cmdInterrompi.SetFocus
    F!cmdChiudi.Enabled = False: F!cmdDiNuovo.Enabled = False: F!chkSoloDb.Enabled = False
    F!txtEsito = Null: F!txtEsito.BackColor = RGB(255, 255, 255)
    F!lblConta.Caption = " "
    Set m_Db = CurrentDb: Set m_Id = CreateObject("Scripting.Dictionary"): m_Id.CompareMode = 1
    m_Db.Execute "DELETE FROM " & TBL_ESP, 128
    F!lstAlbero.Requery
    Set m_Rs = m_Db.OpenRecordset(TBL_ESP, 2)

    n = NAVPROG_Censisci_pf()

    On Error Resume Next
    m_Rs.Close: Set m_Rs = Nothing
    If n >= 0 Then
        Stati
        Barra 100
        F!lblPasso.Caption = "Lettura finita"
    Else
        F!lblPasso.Caption = IIf(m_Ferma, "Lettura interrotta", "Lettura non riuscita")
        m_Db.Execute "UPDATE " & TBL_ESP & " SET STATO_s=Null WHERE STATO_s='in attesa' OR STATO_s='in lettura'", 128
        Vista
    End If
    F!lblCorrente.Caption = " "
    F!txtEsito = NAVPROG_Esito_pf()
    F!txtEsito.BackColor = IIf(n >= 0 And m_NonLetti = 0, RGB(226, 240, 217), RGB(255, 242, 204))
    Conta
    m_InCorso = False: m_Fermabile = False
    F!cmdChiudi.Enabled = True: F!cmdDiNuovo.Enabled = True: F!chkSoloDb.Enabled = True
    F!cmdChiudi.SetFocus
    F!cmdInterrompi.Enabled = False
    NAVFRM_DopoLettura_pf
End Function

Public Function NAVESP_Interrompi()
    If Not m_InCorso Or Not m_Fermabile Then Exit Function
    m_Ferma = True
    F!lblPasso.Caption = "Mi fermo dopo il database in lettura..."
End Function

Public Function NAVESP_Chiudi()
    If m_InCorso Then Exit Function
    DoCmd.Close 2, FRM_ESP, 2
End Function

'Alla chiusura: durante la lettura non si chiude
Public Function NAVESP_Scarica()
    If m_InCorso Then DoCmd.CancelEvent
End Function

'Doppio clic: apre o chiude la cartella
Public Function NAVESP_ApriCartella()
    Dim nId As Long
    If m_InCorso Or IsNull(F!lstAlbero) Then Exit Function
    nId = F!lstAlbero
    CurrentDb.Execute "UPDATE " & TBL_ESP & " SET APERTA_b=Not APERTA_b WHERE TIPO_s='C' AND ID_ESP=" & nId, 128
    Vista
    F!lstAlbero = nId
End Function

'Solo database: nasconde gli altri file e le cartelle che non ne contengono
Public Function NAVESP_SoloDb()
    If m_InCorso Then Exit Function
    Vista
End Function

'#02# ============================================================================ avanzamento, chiamate dal motore
'Vero se si è premuto Interrompi: il motore si ferma prima di scrivere
Public Function NAVESP_Ferma_pf() As Boolean
    NAVESP_Ferma_pf = m_InCorso And m_Ferma
End Function

'Passo 1: una riga per ogni cartella (C), database (D) o altro file (F)
Public Sub NAVESP_Voce_pf(ByVal sTipo As String, ByVal sPerc As String, ByVal nLiv As Integer)
    Dim sPadre As String, nPadre As Long
    If Not m_InCorso Then Exit Sub
    If Right$(sPerc, 1) = "\" Then sPerc = Left$(sPerc, Len(sPerc) - 1)
    m_Righe = m_Righe + 1
    m_Id(sPerc) = m_Righe
    sPadre = Left$(sPerc, InStrRev(sPerc, "\") - 1)
    If m_Righe > 1 Then If m_Id.Exists(sPadre) Then nPadre = m_Id(sPadre)
    m_Rs.AddNew
    m_Rs!ID_ESP = m_Righe: m_Rs!PADRE_n = nPadre: m_Rs!LIVELLO_n = nLiv: m_Rs!TIPO_s = sTipo
    m_Rs!NOME_s = Left$(Mid$(sPerc, InStrRev(sPerc, "\") + 1), 255): m_Rs!PERCORSO_m = sPerc
    m_Rs!APERTA_b = (m_Righe = 1): m_Rs!VISTA_b = (nLiv <= 1): m_Rs!CONDB_b = (sTipo = "D")
    If sTipo = "D" Then m_Rs!STATO_s = "in attesa"
    m_Rs.Update
    If sTipo = "C" Then m_Cart = m_Cart + 1 Else m_File = m_File + 1
    If sTipo = "C" Then
        F!lblPasso.Caption = "Passo 1 di " & PASSI & ": elenco di cartelle e file"
        F!lblCorrente.Caption = Corto(sPerc)
        Conta
        DoEvents
    End If
End Sub

'Fine del passo 1: si aprono le cartelle che contengono database
Public Sub NAVESP_Elenco_pf()
    Dim rs As Object, k As Long, d As Object
    If Not m_InCorso Then Exit Sub
    Set d = CreateObject("Scripting.Dictionary")
    Set rs = m_Db.OpenRecordset("SELECT ID_ESP, PADRE_n, CONDB_b, APERTA_b FROM " & TBL_ESP & " ORDER BY ID_ESP DESC", 2)
    Do Until rs.EOF             'dal fondo: i figli vengono sempre prima del padre
        k = rs!ID_ESP
        If d.Exists(k) Then rs.Edit: rs!CONDB_b = True: rs!APERTA_b = True: rs.Update
        If rs!CONDB_b Then d(CLng(rs!PADRE_n)) = 1
        rs.MoveNext
    Loop
    rs.Close
    Vista
    Barra 5
    DoEvents
End Sub

'Passo 2, prima di ogni database
Public Sub NAVESP_Leggo_pf(ByVal sPerc As String, ByVal n As Long, ByVal nTot As Long)
    If Not m_InCorso Then Exit Sub
    F!lblPasso.Caption = "Passo 2 di " & PASSI & ": lettura del database " & n & " di " & nTot
    F!lblCorrente.Caption = Corto(sPerc)
    Barra 5 + 65 * (n - 1) / nTot
    Stato sPerc, "in lettura", ""
    F!lstAlbero.Requery
    If m_Id.Exists(sPerc) Then F!lstAlbero = m_Id(sPerc)      'l'elenco segue il database in lettura
    Conta
    DoEvents
End Sub

'Passo 2, dopo ogni database
Public Sub NAVESP_Letto_pf(ByVal sPerc As String, ByVal sErr As String, ByVal nTab As Long, ByVal nLink As Long)
    If Not m_InCorso Then Exit Sub
    If Len(sErr) = 0 Then
        m_Letti = m_Letti + 1
        Stato sPerc, "letto", nTab & " tabelle, " & nLink & " collegamenti"
    Else
        m_NonLetti = m_NonLetti + 1
        Stato sPerc, "NON LETTO", sErr
    End If
End Sub

'Passi 3, 4 e 5: ricerca di proprietari, clienti e microprogetti. nPerc = percentuale raggiunta
Public Sub NAVESP_Passo_pf(ByVal nPasso As Integer, ByVal sTesto As String, ByVal nPerc As Double, Optional ByVal sCosa As String = "")
    If Not m_InCorso Then Exit Sub
    If m_Fermabile Then                   'da qui si scrive l'elenco: non ci si ferma a metà
        m_Fermabile = False
        F!lstAlbero.Requery
        F!lstAlbero.SetFocus
        F!cmdInterrompi.Enabled = False
    End If
    F!lblPasso.Caption = "Passo " & nPasso & " di " & PASSI & ": " & sTesto
    F!lblCorrente.Caption = IIf(Len(sCosa) = 0, " ", Corto(sCosa))
    Barra nPerc
    Conta
    DoEvents
End Sub

'#90# ============================================================================ privati
Private Function Aperta() As Boolean
    Aperta = CurrentProject.AllForms(FRM_ESP).IsLoaded
End Function

Private Function F() As Object
    Set F = Forms(FRM_ESP)
End Function

Private Sub Barra(ByVal nPerc As Double)
    F!boxBarra.Width = CLng(F!boxFondo.Width * nPerc / 100)
    F!lblPerc.Caption = Format$(nPerc, "0") & "%"
    F.Repaint
End Sub

Private Sub Conta()
    F!lblConta.Caption = "Cartelle: " & m_Cart & "    File: " & m_File & "    Database letti: " & m_Letti & _
        IIf(m_NonLetti > 0, "    Non letti: " & m_NonLetti, "") & "    Tempo: " & Format$(Now - m_Inizio, "nn:ss")
End Sub

Private Function Corto(ByVal s As String) As String
    Dim r As String
    r = Nz(F!txtRadice, "")
    If Len(r) > 0 And Len(s) > Len(r) And StrComp(Left$(s, Len(r)), r, 1) = 0 Then s = Mid$(s, Len(r) + 1)
    If Len(s) > 130 Then s = "..." & Right$(s, 127)
    Corto = Replace(s, "&", "&&")
End Function

Private Sub Stato(ByVal sPerc As String, ByVal sStato As String, ByVal sEsito As String)
    If Not m_Id.Exists(sPerc) Then Exit Sub
    m_Db.Execute "UPDATE " & TBL_ESP & " SET STATO_s='" & sStato & "', ESITO_s=" & _
        IIf(Len(sEsito) = 0, "Null", "'" & Replace(Left$(sEsito, 250), "'", "''") & "'") & " WHERE ID_ESP=" & m_Id(sPerc), 128
End Sub

'Alla fine: per ogni database lo stato calcolato dal motore, lo stesso della pagina Albero
Private Sub Stati()
    Dim rs As Object
    Set rs = m_Db.OpenRecordset("SELECT * FROM Msys_TB99_Tbl11_DATABASE", 4)
    Do Until rs.EOF
        Stato rs!PERCORSO_s, rs!STATO_s, rs!TABELLE_n & " tabelle, " & rs!LINK_OK_n & " collegamenti a posto" & _
            IIf(rs!DA_RICREARE_n > 0, ", " & rs!DA_RICREARE_n & " da ricreare", "") & _
            IIf(rs!DA_DECIDERE_n + rs!SENZA_PROPR_n > 0, ", " & (rs!DA_DECIDERE_n + rs!SENZA_PROPR_n) & " da decidere", "") & _
            IIf(rs!DA_CREARE_n + rs!QUERY_n > 0, ", " & (rs!DA_CREARE_n + rs!QUERY_n) & " proposte", "")
        rs.MoveNext
    Loop
    rs.Close
    F!lstAlbero = Null
    F!lstAlbero.Requery
End Sub

'Righe visibili: quelle con tutte le cartelle sopra aperte. Una passata sola: il padre viene sempre prima dei figli
Private Sub Vista()
    Dim rs As Object, d As Object, bVista As Boolean, bSolo As Boolean
    bSolo = Nz(F!chkSoloDb, False)
    Set d = CreateObject("Scripting.Dictionary")
    d(0&) = True
    Set rs = CurrentDb.OpenRecordset("SELECT ID_ESP, PADRE_n, APERTA_b, VISTA_b, CONDB_b FROM " & TBL_ESP & " ORDER BY ID_ESP", 2)
    Do Until rs.EOF
        bVista = d.Exists(CLng(rs!PADRE_n)) And (rs!CONDB_b Or Not bSolo)
        If bVista And rs!APERTA_b Then d(CLng(rs!ID_ESP)) = True
        If rs!VISTA_b <> bVista Then rs.Edit: rs!VISTA_b = bVista: rs.Update
        rs.MoveNext
    Loop
    rs.Close
    F!lstAlbero.Requery
End Sub
