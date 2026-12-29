Option Compare Database
Option Explicit
'==================================================================================================
' MSY_TB99_T11MDL_G04_HELP  -  il punto ? di TB99: spiega il campo e il valore scelti nelle griglie
'  COME SI USA : clic su una casella e ? Spiega il campo, oppure doppio clic sulla casella
'  TESTI       : Msys_TB99_Tbl24_HELP, caricata da MASTER_PLAN\STRUMENTI\TB99_HELP.txt con CREA_TB99_HELP.ps1
'                GRIGLIA_s = nome della sottomaschera; CAMPO_s vuoto = la griglia; VALORE_s vuoto = la colonna
'  FINESTRA    : MSY_TB99_T11FRM_M03_HELP, può restare aperta mentre si lavora
'  Solo lettura: non modifica niente
'==================================================================================================
Private Const FRM_HLP As String = "MSY_TB99_T11FRM_M03_HELP"
Private Const TBL_HLP As String = "Msys_TB99_Tbl24_HELP"
Private Const MAX_CASI As Integer = 5

Private m_Sub As String       'griglia dell'ultima casella toccata
Private m_Campo As String     'colonna dell'ultima casella toccata

'Ogni colonna delle griglie la chiama quando riceve il cursore: così si sa che cosa spiegare
Public Function NAVHLP_Campo(ByVal sSub As String, ByVal sCampo As String)
    m_Sub = sSub: m_Campo = sCampo
End Function

'Ingresso in una griglia: se la sua casella era già attiva, la colonna non riceve l'evento del cursore
Public Function NAVHLP_Entra(ByVal sSub As String)
    Dim c As Object
    m_Sub = sSub: m_Campo = ""
    On Error Resume Next
    m_Campo = NAVFRM_Form_pf().Controls(sSub).Form.ActiveControl.Name
    If Len(m_Campo) = 0 Then              'mai usata: il cursore va sulla prima colonna
        For Each c In NAVFRM_Form_pf().Controls(sSub).Form.Controls
            If c.ControlType = acTextBox Or c.ControlType = acCheckBox Then If c.TabIndex = 0 Then m_Campo = c.Name: Exit For
        Next
    End If
End Function

'Doppio clic su una casella
Public Function NAVHLP_Cella(ByVal sSub As String, ByVal sCampo As String)
    m_Sub = sSub: m_Campo = sCampo
    NAVHLP_Apri
End Function

'Cambio di pagina: la casella di prima non vale più
Public Sub NAVHLP_Pagina_pf()
    m_Sub = "": m_Campo = ""
End Sub

'Punto ?: apre la finestra sul campo scelto; senza una casella scelta spiega la pagina
Public Function NAVHLP_Apri()
    Dim n As Long, s As String
    On Error GoTo ERRORE
    s = m_Sub
    If Len(s) = 0 Then
        m_Campo = ""
        s = Array("subDatabase", "subMicro", "subProprietari", "subLink", "subOggetti", "subStorico", "lstGuida")(Nz(NAVFRM_Form_pf()!tabAlbero, 0))
        m_Sub = s
    End If
    n = Voce(s, m_Campo, Codice(m_Campo, Valore(m_Campo)))
    DoCmd.OpenForm FRM_HLP
    With Forms(FRM_HLP)
        !cboGriglia = s
        !lstVoci.Requery
        !lstVoci = n
        !lstVoci.SetFocus
    End With
    NAVHLP_Mostra
    Exit Function
ERRORE:
    MsgBox "Aiuto non disponibile. Errore " & Err.Number & ": " & Err.Description, vbExclamation, "TB99 - aiuto"
End Function

'La voce più precisa: valore, altrimenti colonna, altrimenti griglia
Private Function Voce(ByVal s As String, ByVal sCampo As String, ByVal sVal As String) As Long
    Dim w As String
    w = "GRIGLIA_s='" & s & "' AND CAMPO_s"
    If Len(sCampo) > 0 Then
        Voce = Nz(DLookup("ID_HELP", TBL_HLP, w & "='" & sCampo & "' AND VALORE_s='" & Replace(sVal, "'", "''") & "'"), 0)
        If Voce = 0 Then Voce = Nz(DLookup("ID_HELP", TBL_HLP, w & "='" & sCampo & "' AND VALORE_s Is Null"), 0)
    End If
    If Voce = 0 Then Voce = Nz(DLookup("ID_HELP", TBL_HLP, w & " Is Null"), 0)
End Function

'Come il valore è scritto nei testi: vuoto = (vuoto), T01 e T11 = T<NN>
Private Function Codice(ByVal sCampo As String, ByVal sVal As String) As String
    Codice = IIf(Len(sVal) = 0, "(vuoto)", sVal)
    If sCampo = "LEGAME_s" And sVal Like "T##" Then Codice = "T<NN>"
End Function

'Griglia cambiata nella casella in alto
Public Function NAVHLP_Griglia()
    With Forms(FRM_HLP)
        !lstVoci.Requery
        !lstVoci = Voce(Nz(!cboGriglia, ""), "", "")
    End With
    NAVHLP_Mostra
End Function

'Scrive la spiegazione della voce scelta e, se è quella della casella, che cosa succede in quella riga
Public Function NAVHLP_Mostra()
    Dim rs As Object, f As Object, s As String, sV As String
    On Error GoTo ERRORE
    Set f = Forms(FRM_HLP)
    Set rs = CurrentDb.OpenRecordset("SELECT * FROM " & TBL_HLP & " WHERE ID_HELP=" & Nz(f!lstVoci, 0), 4)
    If rs.EOF Then rs.Close: Exit Function
    f!lblCampo.Caption = Replace(rs!TITOLO_s, "&", "&&")
    f!txtTesto = rs!TESTO_m
    s = ""
    If rs!GRIGLIA_s = m_Sub And Len(Nz(rs!RIGA_m, "")) > 0 Then
        If Righe() = 0 Then
            s = "La griglia è vuota: non c'è una riga scelta."
        ElseIf Not IsNull(rs!VALORE_s) Then
            sV = Valore(rs!CAMPO_s)
            If StrComp(Codice(rs!CAMPO_s, sV), rs!VALORE_s, 1) <> 0 Then s = "Nella riga scelta il valore è un altro: " & IIf(Len(sV) = 0, "vuoto", sV) & "."
        End If
        If Len(s) = 0 Then s = Riempi(rs!RIGA_m)
    End If
    f!txtRiga = IIf(Len(s) = 0, "Questa voce spiega il significato in generale: non riguarda una riga in particolare.", s)
    rs.Close
    Exit Function
ERRORE:
    MsgBox "Aiuto non disponibile. Errore " & Err.Number & ": " & Err.Description, vbExclamation, "TB99 - aiuto"
End Function

Public Function NAVHLP_Chiudi()
    DoCmd.Close acForm, FRM_HLP, acSaveNo
End Function

'------------------------------------------------------------------------------------------ privati
Private Function Righe() As Long
    On Error Resume Next
    Righe = NAVFRM_Form_pf().Controls(m_Sub).Form.Recordset.RecordCount
End Function

'Valore di un campo nella riga scelta. Per i collegamenti cerca anche i campi che la griglia non mostra
Private Function Valore(ByVal sCampo As String) As String
    Dim r As Object, v As Variant
    If Len(sCampo) = 0 Or Len(m_Sub) = 0 Then Exit Function
    On Error Resume Next
    Set r = NAVFRM_Form_pf().Controls(m_Sub).Form.Recordset
    v = Null
    v = r.Fields(sCampo).Value
    If Err.Number <> 0 And m_Sub = "subClientiTab" Then
        Err.Clear
        v = DLookup(sCampo, "Msys_TB99_Tbl12_LINK", "CLIENTE_s='" & Apici(r!CLIENTE_s) & "' AND NOME_LINK_s='" & Apici(r!NOME_LINK_s) & "'")
    End If
    If VarType(v) = vbBoolean Then
        Valore = IIf(v, "Sì", "No")
    Else
        Valore = Nz(v, "")
    End If
    If sCampo = "PRIMA_s" And InStr(1, Valore, "DATABASE=", 1) > 0 Then Valore = Mid$(Valore, InStr(1, Valore, "DATABASE=", 1) + 9)
    If sCampo = "PROPR_b" Then Valore = IIf(Valore = "0" Or Valore = "No" Or Len(Valore) = 0, "No", "Sì")
End Function

'Mette i valori della riga al posto di {CAMPO}, {LINK:esito} e {QUERY:esito}
Private Function Riempi(ByVal s As String) As String
    Dim i As Long, j As Long, sNome As String, r As String
    i = InStr(s, "{")
    Do While i > 0
        j = InStr(i, s, "}"): If j = 0 Then Exit Do
        sNome = Mid$(s, i + 1, j - i - 1)
        If Left$(sNome, 5) = "LINK:" Then
            r = Casi("Msys_TB99_Tbl12_LINK", "NOME_LINK_s", Mid$(sNome, 6))
        ElseIf Left$(sNome, 6) = "QUERY:" Then
            r = Casi("Msys_TB99_Tbl14_CLIENTI", "NOME_OGGETTO_s", Mid$(sNome, 7))
        Else
            r = Valore(sNome): If Len(r) = 0 Then r = "(vuoto)"
        End If
        s = Left$(s, i - 1) & r & Mid$(s, j + 1)
        i = InStr(i + Len(r), s, "{")
    Loop
    Riempi = s
End Function

'I primi casi del database scelto con un certo esito, uno per riga
Private Function Casi(ByVal sTab As String, ByVal sCampo As String, ByVal sE As String) As String
    Dim rs As Object, w As String, n As Long, i As Integer
    w = " WHERE ESITO_s='" & sE & "' AND CLIENTE_s='" & Apici(Valore("PERCORSO_s")) & "'"
    n = DCount("*", sTab, Mid$(w, 8))
    If n = 0 Then Exit Function
    Set rs = CurrentDb.OpenRecordset("SELECT " & sCampo & " AS N, PROPR_DB_s, NOTA_s FROM " & sTab & w & " ORDER BY " & sCampo, 4)
    Do Until rs.EOF Or i = MAX_CASI
        i = i + 1
        Casi = Casi & vbCrLf & "- " & rs!n & IIf(IsNull(rs!PROPR_DB_s), "", ", sta in " & rs!PROPR_DB_s) & IIf(IsNull(rs!NOTA_s), "", " (" & rs!NOTA_s & ")")
        rs.MoveNext
    Loop
    rs.Close
    If n > i Then Casi = Casi & vbCrLf & "- e altri " & (n - i)
End Function

Private Function Apici(ByVal s As String) As String
    Apici = Replace(s, "'", "''")
End Function
